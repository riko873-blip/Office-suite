/**
 * Minimal reader for Compound File Binary (OLE2) containers, per [MS-CFB].
 * vbaProject.bin is one of these. Read-only; writing comes with the macro editor.
 */

const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const ENDOFCHAIN = 0xfffffffe;
const FREESECT = 0xffffffff;
const NOSTREAM = 0xffffffff;

export interface CfbEntry {
  name: string;
  /** 1 = storage, 2 = stream, 5 = root */
  type: number;
  /** Full path from the root, e.g. "VBA/dir" (root itself is ""). */
  path: string;
  size: number;
  startSector: number;
  children: CfbEntry[];
}

export class CompoundFile {
  readonly root: CfbEntry;
  private readonly bytes: Uint8Array;
  private readonly view: DataView;
  private readonly sectorSize: number;
  private readonly miniSectorSize: number;
  private readonly miniCutoff: number;
  private readonly fat: Uint32Array;
  private readonly miniFat: Uint32Array;
  private readonly miniStream: Uint8Array;
  private readonly byPath = new Map<string, CfbEntry>();

  constructor(bytes: Uint8Array) {
    this.bytes = bytes;
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    for (let i = 0; i < 8; i++) {
      if (bytes[i] !== SIGNATURE[i]) throw new Error("Not a compound file (bad signature)");
    }
    const v = this.view;
    this.sectorSize = 1 << v.getUint16(0x1e, true);
    this.miniSectorSize = 1 << v.getUint16(0x20, true);
    const numFatSectors = v.getUint32(0x2c, true);
    const firstDirSector = v.getUint32(0x30, true);
    this.miniCutoff = v.getUint32(0x38, true);
    const firstMiniFat = v.getUint32(0x3c, true);
    const numMiniFat = v.getUint32(0x40, true);
    let difatSector = v.getUint32(0x44, true);

    // DIFAT: first 109 entries in the header, the rest chained.
    const fatSectors: number[] = [];
    for (let i = 0; i < 109 && fatSectors.length < numFatSectors; i++) {
      const s = v.getUint32(0x4c + i * 4, true);
      if (s !== FREESECT) fatSectors.push(s);
    }
    const perSector = this.sectorSize / 4;
    let guard = 0;
    while (difatSector !== ENDOFCHAIN && difatSector !== FREESECT && fatSectors.length < numFatSectors) {
      if (guard++ > 1_000_000) throw new Error("DIFAT chain loop");
      const off = this.sectorOffset(difatSector);
      for (let i = 0; i < perSector - 1 && fatSectors.length < numFatSectors; i++) {
        const s = v.getUint32(off + i * 4, true);
        if (s !== FREESECT) fatSectors.push(s);
      }
      difatSector = v.getUint32(off + (perSector - 1) * 4, true);
    }

    this.fat = new Uint32Array(fatSectors.length * perSector);
    fatSectors.forEach((s, i) => {
      const off = this.sectorOffset(s);
      for (let j = 0; j < perSector; j++) this.fat[i * perSector + j] = v.getUint32(off + j * 4, true);
    });

    const dirBytes = this.readChain(firstDirSector);
    const miniFatBytes = numMiniFat > 0 ? this.readChain(firstMiniFat) : new Uint8Array(0);
    this.miniFat = new Uint32Array(miniFatBytes.byteLength / 4);
    const mfv = new DataView(miniFatBytes.buffer, miniFatBytes.byteOffset, miniFatBytes.byteLength);
    for (let i = 0; i < this.miniFat.length; i++) this.miniFat[i] = mfv.getUint32(i * 4, true);

    // Directory entries (128 bytes each), organised as red-black trees of siblings.
    const dv = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
    const count = dirBytes.byteLength / 128;
    const raw: { name: string; type: number; left: number; right: number; child: number; start: number; size: number }[] = [];
    for (let i = 0; i < count; i++) {
      const o = i * 128;
      const nameLen = dv.getUint16(o + 0x40, true);
      let name = "";
      for (let j = 0; j + 2 < nameLen; j += 2) name += String.fromCharCode(dv.getUint16(o + j, true));
      raw.push({
        name,
        type: dv.getUint8(o + 0x42),
        left: dv.getUint32(o + 0x44, true),
        right: dv.getUint32(o + 0x48, true),
        child: dv.getUint32(o + 0x4c, true),
        start: dv.getUint32(o + 0x74, true),
        // Upper 32 bits of size are ignored for v3 files and irrelevant at our sizes.
        size: dv.getUint32(o + 0x78, true),
      });
    }
    if (!raw.length || raw[0].type !== 5) throw new Error("Compound file has no root entry");

    const build = (idx: number, parentPath: string, seen: Set<number>): CfbEntry => {
      const r = raw[idx];
      const path = r.type === 5 ? "" : parentPath ? parentPath + "/" + r.name : r.name;
      const entry: CfbEntry = { name: r.name, type: r.type, path, size: r.size, startSector: r.start, children: [] };
      this.byPath.set(path.toLowerCase(), entry);
      const walk = (i: number) => {
        if (i === NOSTREAM || i >= raw.length || seen.has(i)) return;
        seen.add(i);
        walk(raw[i].left);
        entry.children.push(build(i, path, seen));
        walk(raw[i].right);
      };
      walk(r.child);
      return entry;
    };
    this.root = build(0, "", new Set([0]));
    this.miniStream = this.root.startSector === ENDOFCHAIN ? new Uint8Array(0) : this.readChain(this.root.startSector, this.root.size);
  }

  private sectorOffset(s: number): number {
    return (s + 1) * this.sectorSize;
  }

  private readChain(start: number, size?: number): Uint8Array {
    const chunks: number[] = [];
    let s = start;
    let guard = 0;
    while (s !== ENDOFCHAIN && s !== FREESECT) {
      if (guard++ > this.fat.length + 1) throw new Error("FAT chain loop");
      chunks.push(s);
      s = this.fat[s];
    }
    const out = new Uint8Array(chunks.length * this.sectorSize);
    chunks.forEach((c, i) => {
      const off = this.sectorOffset(c);
      out.set(this.bytes.subarray(off, Math.min(off + this.sectorSize, this.bytes.byteLength)), i * this.sectorSize);
    });
    return size === undefined ? out : out.subarray(0, size);
  }

  private readMiniChain(start: number, size: number): Uint8Array {
    const out = new Uint8Array(Math.ceil(size / this.miniSectorSize) * this.miniSectorSize);
    let s = start;
    let i = 0;
    while (s !== ENDOFCHAIN && s !== FREESECT && i * this.miniSectorSize < size) {
      const off = s * this.miniSectorSize;
      out.set(this.miniStream.subarray(off, off + this.miniSectorSize), i * this.miniSectorSize);
      s = this.miniFat[s];
      i++;
    }
    return out.subarray(0, size);
  }

  entry(path: string): CfbEntry | undefined {
    return this.byPath.get(path.toLowerCase());
  }

  /** Read a stream by path (case-insensitive), e.g. "VBA/dir". */
  stream(path: string): Uint8Array | undefined {
    const e = this.entry(path);
    if (!e || e.type !== 2) return undefined;
    if (e.size === 0) return new Uint8Array(0);
    return e.size < this.miniCutoff ? this.readMiniChain(e.startSector, e.size) : this.readChain(e.startSector, e.size);
  }
}
