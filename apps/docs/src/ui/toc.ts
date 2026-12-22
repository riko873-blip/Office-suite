import type { Node as PMNode } from "prosemirror-model";
import type { Command } from "prosemirror-state";
import { schema } from "../docx/schema";
import type { StyleInfo } from "../docx/styles";

/**
 * References > Table of Contents. Inserts a real Word TOC field (so Word's
 * "Update Field" works) whose cached result lists the document's headings.
 */

export interface Heading {
  level: number;
  text: string;
  pos: number;
}

export function headingLevel(styles: StyleInfo, styleId: string | null): number | null {
  if (!styleId) return null;
  const m = styleId.match(/^Heading([1-9])$/i);
  if (m) return Number(m[1]);
  const name = styles.paragraph.find((s) => s.id === styleId)?.name ?? "";
  const n = name.match(/^heading ([1-9])$/i);
  return n ? Number(n[1]) : null;
}

export function headings(doc: PMNode, styles: StyleInfo, maxLevel = 9): Heading[] {
  const out: Heading[] = [];
  doc.descendants((n, pos) => {
    if (n.type !== schema.nodes.paragraph) return true;
    const level = headingLevel(styles, n.attrs.styleId);
    if (level && level <= maxLevel && n.textContent.trim()) out.push({ level, text: n.textContent.trim(), pos });
    return false;
  });
  return out;
}

const fld = (xml: string, kind: string) => schema.nodes.opaque_inline.create({ xml, text: "", kind });

/** Paragraphs that make up a TOC field. pageOf gives the page a document position is on. */
export function tocNodes(doc: PMNode, styles: StyleInfo, pageOf: (pos: number) => number, levels = 3): PMNode[] {
  const hs = headings(doc, styles, levels).filter((h) => !isTocPara(doc.resolve(h.pos).nodeAfter));
  const hasStyle = (id: string) => styles.paragraph.some((s) => s.id === id);
  const begin = fld(`<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-${levels}" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`, "tocBegin");
  const end = fld(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`, "tocEnd");
  const titleStyled = hasStyle("TOCHeading")
    ? schema.nodes.paragraph.create({ styleId: "TOCHeading" }, schema.text("Contents"))
    : schema.nodes.paragraph.create(null, schema.text("Contents", [schema.marks.bold.create(), schema.marks.fontSize.create({ hp: 32 })]));
  if (!hs.length) {
    return [titleStyled, schema.nodes.paragraph.create(null, [begin, schema.text("No table of contents entries found."), end])];
  }
  const rows = hs.map((h, i) => {
    const content: PMNode[] = [];
    if (i === 0) content.push(begin);
    content.push(schema.text(h.text), schema.nodes.tab.create(), schema.text(String(pageOf(h.pos))));
    if (i === hs.length - 1) content.push(end);
    const styleId = hasStyle(`TOC${h.level}`) ? `TOC${h.level}` : null;
    // Without TOC styles, indent by level and put a right tab with dot leader at the text edge.
    const pPr: [string, string][] = styleId ? [] : [["tabs", '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs>'], ["ind", `<w:ind w:left="${(h.level - 1) * 220}"/>`], ["spacing", '<w:spacing w:after="100"/>']];
    return schema.nodes.paragraph.create({ styleId, pPr }, content);
  });
  return [titleStyled, ...rows];
}

function isTocPara(n: PMNode | null | undefined): boolean {
  return !!n && n.type === schema.nodes.paragraph && /^TOC\d$/.test(n.attrs.styleId ?? "");
}

/** Find an existing TOC field (from its begin to its end paragraph). */
export function findToc(doc: PMNode): { from: number; to: number } | null {
  let from = -1;
  let to = -1;
  doc.forEach((n, offset) => {
    if (to >= 0) return;
    let hasBegin = false;
    let hasEnd = false;
    n.descendants((c) => {
      if (c.type === schema.nodes.opaque_inline) {
        const x = c.attrs.xml as string;
        if (/instrText[^>]*>\s*TOC\b/.test(x)) hasBegin = true;
        if (from >= 0 || hasBegin) if (c.attrs.kind === "tocEnd" || (/fldCharType="end"/.test(x) && from >= 0)) hasEnd = true;
      }
      return true;
    });
    if (hasBegin && from < 0) from = offset;
    if (from >= 0 && hasEnd) to = offset + n.nodeSize;
  });
  return from >= 0 && to > from ? { from, to } : null;
}

export function insertToc(nodes: PMNode[]): Command {
  return (state, dispatch) => {
    if (dispatch) {
      const $p = state.selection.$from;
      const at = $p.depth > 0 ? $p.before(1) : 0;
      dispatch(state.tr.insert(at, nodes).scrollIntoView());
    }
    return true;
  };
}

export function updateToc(build: (doc: PMNode) => PMNode[]): Command {
  return (state, dispatch) => {
    const t = findToc(state.doc);
    if (!t) return false;
    if (dispatch) {
      // Keep the "Contents" title paragraph just above the field when there is one.
      const nodes = build(state.doc).slice(1);
      dispatch(state.tr.replaceWith(t.from, t.to, nodes).scrollIntoView());
    }
    return true;
  };
}
