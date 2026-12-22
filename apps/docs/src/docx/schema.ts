import { Schema, type NodeSpec, type MarkSpec } from "prosemirror-model";
import { tableNodes } from "prosemirror-tables";
import { fontStack } from "./styles";
import { pPrCss } from "./ppr";

/**
 * Document model for the editor.
 *
 * Every node and mark that maps to a WordprocessingML element keeps the
 * properties we don't edit yet as raw XML ("extra" lists of [localName, xml]
 * pairs, or a whole raw element). The exporter writes those back unchanged, so
 * a document we open and save keeps formatting we don't support yet.
 */

/** [localName, serialized element] pairs, in their original order. */
export type PropList = [string, string][];

const tables = tableNodes({
  tableGroup: "block",
  cellContent: "block+",
  cellAttributes: {
    tcPr: { default: [] as PropList, getFromDOM: () => [], setDOMAttr: () => {} },
  },
});

tables.table = {
  ...tables.table,
  attrs: { tblPr: { default: null }, tblGrid: { default: null }, extra: { default: [] } },
};
tables.table_row = {
  ...tables.table_row,
  attrs: { trPr: { default: null }, extra: { default: [] } },
};

const nodes: Record<string, NodeSpec> = {
  doc: { content: "block+" },

  paragraph: {
    group: "block",
    content: "inline*",
    attrs: {
      styleId: { default: null },
      align: { default: null },
      numId: { default: null },
      ilvl: { default: 0 },
      /** Unmanaged <w:pPr> children. */
      pPr: { default: [] as PropList },
      /** Raw attributes on <w:p> (rsid etc.), kept verbatim. */
      pAttrs: { default: "" },
    },
    parseDOM: [
      { tag: "p", getAttrs: (d) => ({ align: (d as HTMLElement).style.textAlign || null }) },
      ...[1, 2, 3, 4, 5, 6].map((l) => ({ tag: `h${l}`, attrs: { styleId: `Heading${l}` } })),
    ],
    toDOM(node) {
      const a = node.attrs;
      const attrs: Record<string, string> = { class: "w-p" };
      if (a.styleId) attrs["data-style"] = a.styleId;
      const style: string[] = [];
      if (a.align) style.push(`text-align:${a.align === "both" ? "justify" : a.align === "center" ? "center" : a.align === "right" || a.align === "end" ? "right" : "left"}`);
      const own = pPrCss(a.pPr, !!a.numId);
      if (own) style.push(own);
      if (style.length) attrs.style = style.join(";");
      const sect = (a.pPr as PropList).find(([n]) => n === "sectPr")?.[1];
      if (sect) attrs["data-sect"] = sect.match(/<w:type w:val="(\w+)"/)?.[1] ?? "nextPage";
      if (a.numId) {
        attrs["data-num"] = String(a.numId);
        attrs["data-ilvl"] = String(a.ilvl);
      }
      return ["p", attrs, 0];
    },
  },

  /** A body-level element we don't model (content controls, custom XML...). */
  opaque_block: {
    group: "block",
    atom: true,
    selectable: true,
    attrs: { xml: { default: "" }, label: { default: "" } },
    toDOM: (node) => ["div", { class: "w-opaque-block", title: "Preserved content" }, node.attrs.label || "[preserved content]"],
  },

  ...tables,

  text: { group: "inline" },

  tab: {
    group: "inline",
    inline: true,
    atom: true,
    leafText: () => "\t",
    toDOM: () => ["span", { class: "w-tab" }, "\u00a0"],
    parseDOM: [{ tag: "span.w-tab" }],
  },

  hard_break: {
    group: "inline",
    inline: true,
    atom: true,
    selectable: false,
    attrs: { type: { default: null } },
    toDOM: (node) =>
      node.attrs.type === "page"
        ? ["span", { class: "w-page-break", contenteditable: "false" }]
        : ["br"],
    parseDOM: [{ tag: "br" }, { tag: "span.w-page-break", attrs: { type: "page" } }],
  },

  image: {
    group: "inline",
    inline: true,
    atom: true,
    draggable: true,
    attrs: {
      /** Serialized <w:drawing>/<w:pict> element. */
      xml: { default: "" },
      src: { default: "" },
      /** Display size in px (96 dpi). */
      width: { default: null },
      height: { default: null },
      /** Size in EMU as imported, so an unresized picture is written back unchanged. */
      cx: { default: null },
      cy: { default: null },
      /** Key into the new-picture store for pictures inserted in this editor. */
      newId: { default: null },
      alt: { default: "" },
    },
    toDOM: (node) => [
      "img",
      {
        src: node.attrs.src,
        class: "w-image",
        style: node.attrs.width ? `width:${node.attrs.width}px;height:${node.attrs.height}px` : "",
      },
    ],
  },

  /**
   * An inline run element we keep verbatim (field codes, footnote refs,
   * tracked insertions/deletions, bookmarks...). `text` is what we display.
   */
  opaque_inline: {
    group: "inline",
    inline: true,
    atom: true,
    attrs: { xml: { default: "" }, text: { default: "" }, kind: { default: "" } },
    leafText: (node) => node.attrs.text,
    toDOM: (node) => ["span", { class: `w-opaque w-opaque-${node.attrs.kind}`, contenteditable: "false" }, node.attrs.text],
  },
};

const marks: Record<string, MarkSpec> = {
  link: {
    attrs: { href: { default: null }, rId: { default: null }, anchor: { default: null }, hAttrs: { default: "" } },
    inclusive: false,
    toDOM: (m) => ["a", { href: m.attrs.href ?? (m.attrs.anchor ? `#${m.attrs.anchor}` : "#"), class: "w-link" }, 0],
    parseDOM: [{ tag: "a[href]", getAttrs: (d) => ({ href: (d as HTMLElement).getAttribute("href") }) }],
  },
  bold: {
    toDOM: () => ["strong", 0],
    parseDOM: [{ tag: "strong" }, { tag: "b" }, { style: "font-weight", getAttrs: (v) => /^(bold(er)?|[6-9]\d{2,})$/.test(v as string) && null }],
  },
  italic: { toDOM: () => ["em", 0], parseDOM: [{ tag: "em" }, { tag: "i" }, { style: "font-style=italic" }] },
  underline: {
    attrs: { val: { default: "single" }, xml: { default: null } },
    toDOM: (m) => ["u", { style: m.attrs.val === "double" ? "text-decoration-style:double" : "" }, 0],
    parseDOM: [{ tag: "u" }],
  },
  strike: { toDOM: () => ["s", 0], parseDOM: [{ tag: "s" }, { tag: "del" }] },
  vertAlign: {
    attrs: { val: { default: "superscript" } },
    toDOM: (m) => [m.attrs.val === "subscript" ? "sub" : "sup", 0],
    parseDOM: [{ tag: "sup", attrs: { val: "superscript" } }, { tag: "sub", attrs: { val: "subscript" } }],
  },
  fontFamily: {
    attrs: { name: {}, xml: { default: null } },
    toDOM: (m) => ["span", { style: `font-family:${fontStack(m.attrs.name)}` }, 0],
  },
  /** Size in half-points, like w:sz. */
  fontSize: {
    attrs: { hp: {} },
    toDOM: (m) => ["span", { style: `font-size:${m.attrs.hp / 2}pt` }, 0],
  },
  color: {
    attrs: { val: {}, xml: { default: null } },
    toDOM: (m) => ["span", { style: m.attrs.val === "auto" ? "" : `color:#${m.attrs.val}` }, 0],
  },
  highlight: {
    attrs: { val: {} },
    toDOM: (m) => ["span", { style: `background-color:${HIGHLIGHT_CSS[m.attrs.val] ?? "yellow"}` }, 0],
  },
  /** Tracked insertion (<w:ins>). */
  insertion: {
    attrs: { id: { default: null }, author: { default: "" }, date: { default: null } },
    inclusive: false,
    excludes: "insertion deletion",
    toDOM: (m) => ["ins", { class: "w-ins", title: `Inserted by ${m.attrs.author || "unknown"}${m.attrs.date ? ", " + new Date(m.attrs.date).toLocaleString() : ""}`, "data-author": m.attrs.author }, 0],
  },
  /** Tracked deletion (<w:del>); the text stays in the document until accepted. */
  deletion: {
    attrs: { id: { default: null }, author: { default: "" }, date: { default: null } },
    inclusive: false,
    excludes: "insertion deletion",
    toDOM: (m) => ["del", { class: "w-del", title: `Deleted by ${m.attrs.author || "unknown"}${m.attrs.date ? ", " + new Date(m.attrs.date).toLocaleString() : ""}`, "data-author": m.attrs.author }, 0],
  },
  /** A comment's range; several comments can overlap. */
  comment: {
    attrs: { id: {} },
    inclusive: false,
    excludes: "",
    toDOM: (m) => ["span", { class: "w-comment", "data-comment": String(m.attrs.id) }, 0],
  },
  /** Run properties we don't edit, kept verbatim. */
  rPrExtra: {
    attrs: { items: { default: [] as PropList } },
    toDOM: () => ["span", 0],
  },
};

export const HIGHLIGHT_CSS: Record<string, string> = {
  yellow: "#ffff00",
  green: "#00ff00",
  cyan: "#00ffff",
  magenta: "#ff00ff",
  blue: "#0000ff",
  red: "#ff0000",
  darkBlue: "#000080",
  darkCyan: "#008080",
  darkGreen: "#008000",
  darkMagenta: "#800080",
  darkRed: "#800000",
  darkYellow: "#808000",
  darkGray: "#808080",
  lightGray: "#c0c0c0",
  black: "#000000",
  white: "#ffffff",
};

export const schema = new Schema({ nodes, marks });
