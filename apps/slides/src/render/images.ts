import type { PptxDocument } from "../model/presentation";

const MIME: Record<string, string> = {
  png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp",
  svg: "image/svg+xml", webp: "image/webp", tif: "image/tiff", tiff: "image/tiff",
};

/** Blob URLs for every media part of a presentation, created once per document. */
export class ImageStore {
  private urls = new Map<string, string>();

  async loadAll(doc: PptxDocument) {
    const parts = doc.pkg.partNames().filter((p) => /^\/ppt\/media\//i.test(p));
    await Promise.all(parts.map((p) => this.add(doc, p)));
  }

  async add(doc: PptxDocument, part: string) {
    if (this.urls.has(part)) return;
    const ext = part.substring(part.lastIndexOf(".") + 1).toLowerCase();
    const mime = MIME[ext];
    if (!mime) return;
    const data = await doc.pkg.getBinary(part);
    if (data) this.urls.set(part, URL.createObjectURL(new Blob([data as BlobPart], { type: mime })));
  }

  url(part: string): string | undefined {
    return this.urls.get(part);
  }

  dispose() {
    for (const u of this.urls.values()) URL.revokeObjectURL(u);
    this.urls.clear();
  }
}
