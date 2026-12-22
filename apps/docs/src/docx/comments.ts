import { NS, type OpcPackage, childElements, escapeAttr, escapeText, parseXml } from "@office/ooxml";

/**
 * Comments live in word/comments.xml; replies and "resolved" live in
 * word/commentsExtended.xml (keyed by the w14:paraId of each comment's last
 * paragraph). We keep each comment's original XML and only rebuild the parts
 * when comments were added, changed or removed in the editor.
 */

export interface DocComment {
  id: string;
  author: string;
  initials: string;
  date: string | null;
  text: string;
  /** w14:paraId of the comment's last paragraph (links replies and resolved state). */
  paraId: string | null;
  /** paraId of the comment this one replies to. */
  parentParaId: string | null;
  done: boolean;
  /** Original <w:comment> XML; null for comments made in the editor or edited. */
  xml: string | null;
}

export interface CommentStore {
  list: DocComment[];
  /** Set when the editor changed comments, so the parts get rewritten. */
  dirty: boolean;
}

const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
const REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const REL_COMMENTS_EX = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
const CT_COMMENTS = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
const CT_COMMENTS_EX = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml";

function partPath(pkg: OpcPackage, mainPath: string, type: string): string | undefined {
  const rel = pkg.getRels(mainPath).find((r) => r.type === type);
  return rel ? pkg.resolveTarget(mainPath, rel.target) : undefined;
}

export function readComments(pkg: OpcPackage, mainPath: string): CommentStore {
  const store: CommentStore = { list: [], dirty: false };
  const path = partPath(pkg, mainPath, REL_COMMENTS);
  const text = path ? pkg.getText(path) : undefined;
  if (!text) return store;
  const doc = parseXml(text);
  // Raw XML of each comment, sliced from the source so it round-trips exactly.
  const raws = [...text.matchAll(/<w:comment\b[\s\S]*?<\/w:comment>/g)].map((m) => m[0]);
  const els = childElements(doc.documentElement).filter((e) => e.localName === "comment");
  els.forEach((el, i) => {
    const paras = Array.from(el.getElementsByTagNameNS(NS.w, "p"));
    const last = paras[paras.length - 1];
    store.list.push({
      id: el.getAttributeNS(NS.w, "id") ?? el.getAttribute("w:id") ?? String(i),
      author: el.getAttributeNS(NS.w, "author") ?? "",
      initials: el.getAttributeNS(NS.w, "initials") ?? "",
      date: el.getAttributeNS(NS.w, "date"),
      text: paras.map((p) => Array.from(p.getElementsByTagNameNS(NS.w, "t")).map((t) => t.textContent).join("")).join("\n"),
      paraId: last?.getAttributeNS(W14, "paraId") ?? null,
      parentParaId: null,
      done: false,
      xml: raws[i] ?? null,
    });
  });
  const exPath = partPath(pkg, mainPath, REL_COMMENTS_EX);
  const ex = exPath ? pkg.getText(exPath) : undefined;
  if (ex) {
    const exDoc = parseXml(ex);
    for (const c of Array.from(exDoc.getElementsByTagNameNS(W15, "commentEx"))) {
      const pid = c.getAttributeNS(W15, "paraId");
      const target = store.list.find((x) => x.paraId === pid);
      if (!target) continue;
      target.parentParaId = c.getAttributeNS(W15, "paraIdParent");
      target.done = c.getAttributeNS(W15, "done") === "1";
    }
  }
  return store;
}

export function newParaId(): string {
  // w14:paraId must be below 0x80000000.
  return Math.floor(Math.random() * 0x7fffffff).toString(16).toUpperCase().padStart(8, "0");
}

export function nextCommentId(store: CommentStore): string {
  return String(Math.max(-1, ...store.list.map((c) => Number(c.id)).filter(Number.isFinite)) + 1);
}

export function initialsOf(name: string): string {
  return name.split(/\s+/).filter(Boolean).map((w) => w[0]!.toUpperCase()).join("").slice(0, 3);
}

function commentXml(c: DocComment): string {
  const lines = c.text.split("\n");
  const paras = lines
    .map((line, i) => {
      const pid = i === lines.length - 1 ? c.paraId ?? newParaId() : newParaId();
      const ref = i === 0 ? '<w:r><w:annotationRef/></w:r>' : "";
      return `<w:p w14:paraId="${pid}" w14:textId="77777777">${ref}<w:r><w:t xml:space="preserve">${escapeText(line)}</w:t></w:r></w:p>`;
    })
    .join("");
  return `<w:comment w:id="${escapeAttr(c.id)}" w:author="${escapeAttr(c.author)}"${c.date ? ` w:date="${escapeAttr(c.date)}"` : ""} w:initials="${escapeAttr(c.initials)}">${paras}</w:comment>`;
}

/**
 * Rewrite comments.xml and commentsExtended.xml from the store, keeping only
 * comments still anchored in the document (`used`).
 */
export function writeComments(pkg: OpcPackage, mainPath: string, store: CommentStore, used: Set<string>): void {
  if (!store.dirty) return;
  const keep = store.list.filter((c) => used.has(c.id));
  let path = partPath(pkg, mainPath, REL_COMMENTS);
  const old = path ? pkg.getText(path) : undefined;
  if (!path) {
    path = mainPath.replace(/[^/]+$/, "comments.xml");
    pkg.addRel(mainPath, REL_COMMENTS, "comments.xml");
    pkg.setOverride(path, CT_COMMENTS);
  }
  // Keep the original root element (its namespace declarations) when there is one.
  let root = old?.match(/<w:comments\b[^>]*>/)?.[0] ?? `<w:comments xmlns:w="${NS.w}" xmlns:w14="${W14}" xmlns:r="${NS.r}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14">`;
  if (!/xmlns:w14=/.test(root)) root = root.replace(/>$/, ` xmlns:w14="${W14}">`);
  for (const c of keep) {
    const linked = c.done || keep.some((r) => r.parentParaId && r.parentParaId === c.paraId);
    if (!c.paraId && linked) c.xml = null; // regenerate so the new paraId is written into it
    if (!c.paraId) c.paraId = newParaId();
  }
  const body = keep.map((c) => c.xml ?? commentXml(c)).join("");
  pkg.setText(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${root}${body}</w:comments>`);

  // commentsExtended: replies and resolved state.
  const needEx = keep.some((c) => c.parentParaId || c.done);
  let exPath = partPath(pkg, mainPath, REL_COMMENTS_EX);
  if (!exPath && !needEx) return;
  if (!exPath) {
    exPath = mainPath.replace(/[^/]+$/, "commentsExtended.xml");
    pkg.addRel(mainPath, REL_COMMENTS_EX, "commentsExtended.xml");
    pkg.setOverride(exPath, CT_COMMENTS_EX);
  }
  const items = keep
    .filter((c) => c.paraId)
    .map((c) => `<w15:commentEx w15:paraId="${c.paraId}"${c.parentParaId ? ` w15:paraIdParent="${c.parentParaId}"` : ""} w15:done="${c.done ? 1 : 0}"/>`)
    .join("");
  pkg.setText(
    exPath,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w15:commentsEx xmlns:w15="${W15}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15">${items}</w15:commentsEx>`,
  );
}
