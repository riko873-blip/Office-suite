/**
 * MS-OVBA: compression of VBA source and the layout of a VBA project
 * (the "dir" stream, module streams, and the PROJECT stream).
 */
import { CompoundFile } from "./cfb";

/** Decompress a CompressedContainer (MS-OVBA 2.4.1). */
export function decompress(data: Uint8Array, start = 0): Uint8Array {
  if (data[start] !== 0x01) throw new Error("Invalid compressed container signature");
  const out: number[] = [];
  let pos = start + 1;
  while (pos < data.length) {
    if (pos + 2 > data.length) break;
    const header = data[pos] | (data[pos + 1] << 8);
    const chunkSize = (header & 0x0fff) + 3;
    const compressed = (header & 0x8000) !== 0;
    const chunkEnd = Math.min(pos + chunkSize, data.length);
    pos += 2;
    const chunkStart = out.length;
    if (!compressed) {
      // Raw chunk: always 4096 bytes.
      for (let i = 0; i < 4096 && pos < data.length; i++) out.push(data[pos++]);
      continue;
    }
    while (pos < chunkEnd) {
      const flags = data[pos++];
      for (let bit = 0; bit < 8 && pos < chunkEnd; bit++) {
        if ((flags & (1 << bit)) === 0) {
          out.push(data[pos++]);
        } else {
          if (pos + 1 >= chunkEnd + 1) break;
          const token = data[pos] | (data[pos + 1] << 8);
          pos += 2;
          const dpos = out.length - chunkStart;
          let bitCount = 4;
          while (1 << bitCount < dpos) bitCount++;
          if (bitCount > 12) bitCount = 12;
          const lengthMask = 0xffff >> bitCount;
          const length = (token & lengthMask) + 3;
          const offset = (token >> (16 - bitCount)) + 1;
          const src = out.length - offset;
          if (src < chunkStart) throw new Error("Corrupt compressed data: copy before chunk start");
          for (let i = 0; i < length; i++) out.push(out[src + i]);
        }
      }
    }
    pos = chunkEnd;
  }
  return Uint8Array.from(out);
}

export type ModuleKind = "standard" | "class" | "document" | "form";

export interface VbaModule {
  name: string;
  kind: ModuleKind;
  /** Stream name inside the VBA storage. */
  streamName: string;
  /** Full source text, including Attribute lines, with CRLF line endings. */
  source: string;
}

export interface VbaProjectInfo {
  name: string;
  codePage: number;
  modules: VbaModule[];
}

function decoderFor(codePage: number): TextDecoder {
  const label = codePage === 65001 ? "utf-8" : codePage === 1200 ? "utf-16le" : `windows-${codePage}`;
  try {
    return new TextDecoder(label);
  } catch {
    return new TextDecoder("windows-1252");
  }
}

/** Parse a vbaProject.bin (from xl/vbaProject.bin inside an .xlsm). */
export function readVbaProject(bin: Uint8Array): VbaProjectInfo {
  const cf = new CompoundFile(bin);
  const dirRaw = cf.stream("VBA/dir");
  if (!dirRaw) throw new Error("vbaProject.bin has no VBA/dir stream");
  const dir = decompress(dirRaw);
  const dv = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);

  let codePage = 1252;
  let projectName = "";
  type Pending = { name?: string; nameUnicode?: string; stream?: string; offset?: number; typeRecord?: number };
  const pending: Pending[] = [];
  let cur: Pending | undefined;
  const latin = new TextDecoder("latin1");
  let p = 0;
  while (p + 6 <= dir.length) {
    const id = dv.getUint16(p, true);
    let size = dv.getUint32(p + 2, true);
    p += 6;
    // PROJECTVERSION's Size field says 4 but 6 bytes of data follow.
    if (id === 0x0009) size = 6;
    const body = dir.subarray(p, p + size);
    switch (id) {
      case 0x0003:
        codePage = dv.getUint16(p, true);
        break;
      case 0x0004:
        projectName = latin.decode(body);
        break;
      case 0x0019:
        cur = { name: decoderFor(codePage).decode(body) };
        pending.push(cur);
        break;
      case 0x0047:
        if (cur) cur.nameUnicode = new TextDecoder("utf-16le").decode(body);
        break;
      case 0x001a:
        if (cur) cur.stream = decoderFor(codePage).decode(body);
        break;
      case 0x0031:
        if (cur) cur.offset = dv.getUint32(p, true);
        break;
      case 0x0021:
      case 0x0022:
        if (cur) cur.typeRecord = id;
        break;
      case 0x002b:
        cur = undefined;
        break;
    }
    p += size;
    if (id === 0x0010) break; // dir stream terminator
  }

  // The PROJECT stream tells us document vs class vs form modules.
  const kinds = new Map<string, ModuleKind>();
  const projStream = cf.stream("PROJECT");
  if (projStream) {
    for (const line of decoderFor(codePage).decode(projStream).split(/\r?\n/)) {
      const m = /^(Document|Module|Class|BaseClass|Package)=([^/\r\n]+)/.exec(line);
      if (!m) continue;
      const kind: ModuleKind =
        m[1] === "Document" ? "document" : m[1] === "Module" ? "standard" : m[1] === "BaseClass" ? "form" : "class";
      kinds.set(m[2].toLowerCase(), kind);
    }
  }

  const dec = decoderFor(codePage);
  const modules: VbaModule[] = [];
  for (const m of pending) {
    const name = m.nameUnicode || m.name || "";
    const streamName = m.stream || name;
    const raw = cf.stream("VBA/" + streamName);
    if (!raw) continue;
    const source = dec.decode(decompress(raw, m.offset ?? 0));
    const kind = kinds.get(name.toLowerCase()) ?? (m.typeRecord === 0x0021 ? "standard" : "class");
    modules.push({ name, kind, streamName, source });
  }
  return { name: projectName, codePage, modules };
}

/** Strip the "Attribute VB_..." header lines that the VBA editor hides. */
export function visibleCode(source: string): string {
  return source
    .split(/\r?\n/)
    .filter((l) => !/^Attribute VB_/i.test(l))
    .join("\r\n");
}
