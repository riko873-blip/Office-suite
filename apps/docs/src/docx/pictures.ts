/**
 * Pictures inserted in the editor. Their bytes live here until save, when the
 * exporter adds them to the package as word/media parts with relationships.
 */
import { NS, REL, escapeAttr, type OpcPackage } from "@office/ooxml";

export interface NewPicture {
  bytes: Uint8Array;
  ext: string; // png, jpeg, gif, bmp, webp
  name: string;
}

const store = new Map<string, NewPicture>();
let seq = 0;

export function addPicture(p: NewPicture): string {
  const id = `pic${Date.now().toString(36)}${++seq}`;
  store.set(id, p);
  return id;
}

export function getPicture(id: string): NewPicture | undefined {
  return store.get(id);
}

export const IMAGE_MIME: Record<string, string> = {
  png: "image/png",
  jpeg: "image/jpeg",
  jpg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  webp: "image/webp",
};

export function sniffExt(bytes: Uint8Array, fallback = "png"): string {
  if (bytes[0] === 0x89 && bytes[1] === 0x50) return "png";
  if (bytes[0] === 0xff && bytes[1] === 0xd8) return "jpeg";
  if (bytes[0] === 0x47 && bytes[1] === 0x49) return "gif";
  if (bytes[0] === 0x42 && bytes[1] === 0x4d) return "bmp";
  if (bytes[8] === 0x57 && bytes[9] === 0x45 && bytes[10] === 0x42 && bytes[11] === 0x50) return "webp";
  return fallback;
}

export const EMU_PER_PX = 9525;

/** Adds the picture to the package and returns its <w:drawing> XML. */
export function writeNewPicture(pkg: OpcPackage, mainPath: string, pic: NewPicture, widthPx: number, heightPx: number, docPrId: number, alt: string): string {
  const ext = pic.ext === "jpg" ? "jpeg" : pic.ext;
  let n = 1;
  while (pkg.has(`word/media/image${n}.${ext}`)) n++;
  const part = `word/media/image${n}.${ext}`;
  pkg.setBytes(part, pic.bytes);
  pkg.ensureDefault(ext, IMAGE_MIME[ext] ?? "application/octet-stream");
  const rId = pkg.addRel(mainPath, REL.image, `media/image${n}.${ext}`);
  const cx = Math.round(widthPx * EMU_PER_PX);
  const cy = Math.round(heightPx * EMU_PER_PX);
  const name = escapeAttr(pic.name || `Picture ${docPrId}`);
  const descr = escapeAttr(alt);
  return (
    `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="${NS.wp}">` +
    `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${docPrId}" name="${name}" descr="${descr}"/>` +
    `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${NS.a}" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic xmlns:a="${NS.a}"><a:graphicData uri="${NS.pic}">` +
    `<pic:pic xmlns:pic="${NS.pic}"><pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rId}" xmlns:r="${NS.r}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`
  );
}

/** Rewrites the size of an existing drawing when the user resized it. */
export function resizeDrawingXml(xml: string, cx: number, cy: number): string {
  return xml
    .replace(/(<wp:extent\b[^>]*\bcx=")\d+("[^>]*\bcy=")\d+/, `$1${cx}$2${cy}`)
    .replace(/(<a:ext\b[^>]*\bcx=")\d+("[^>]*\bcy=")\d+/, `$1${cx}$2${cy}`);
}
