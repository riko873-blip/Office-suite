/**
 * Round-trips every .docx/.docm in $DOCX_CORPUS (unchanged, then with an
 * edit) and writes the results to $DOCX_CORPUS_OUT for schema validation.
 * Skipped unless DOCX_CORPUS is set.
 */
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { setXmlImplementation } from "@office/ooxml";
import { describe, expect, it } from "vitest";
import { exportDocx } from "../src/docx/export";
import { importDocx } from "../src/docx/import";
import { schema } from "../src/docx/schema";

const dir = process.env.DOCX_CORPUS;
const out = process.env.DOCX_CORPUS_OUT ?? "/tmp/docx-corpus-out";
setXmlImplementation({ DOMParser: DOMParser as never, XMLSerializer: XMLSerializer as never });

const files = dir ? readdirSync(dir).filter((f) => /\.(docx|docm)$/i.test(f)).map((f) => join(dir, f)) : [];

describe.skipIf(!dir)("corpus round-trip", () => {
  mkdirSync(out, { recursive: true });
  for (const f of files) {
    it(basename(f), () => {
      const bytes = new Uint8Array(readFileSync(f));
      if (/strict/i.test(f)) {
        expect(() => importDocx(bytes)).toThrow(/Strict Open XML/);
        return;
      }
      const d = importDocx(bytes);
      const same = exportDocx(d, d.doc);
      const d2 = importDocx(same);
      expect(d2.doc.textContent).toBe(d.doc.textContent);
      writeFileSync(join(out, basename(f)), same);
      const edited = d.doc.copy(d.doc.content.addToEnd(schema.nodes.paragraph.create(null, schema.text("Added by test", [schema.marks.bold.create()]))));
      const e = exportDocx(d, edited);
      expect(importDocx(e).doc.textContent).toContain("Added by test");
      writeFileSync(join(out, "edited-" + basename(f)), e);
    });
  }
});
