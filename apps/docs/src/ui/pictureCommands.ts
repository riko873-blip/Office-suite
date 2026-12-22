import { NodeSelection, type Command, type EditorState } from "prosemirror-state";
import { schema } from "../docx/schema";
import { addPicture, IMAGE_MIME, sniffExt } from "../docx/pictures";
import type { PickedImage } from "./files";

function naturalSize(url: string): Promise<{ w: number; h: number }> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve({ w: img.naturalWidth, h: img.naturalHeight });
    img.onerror = () => reject(new Error("That file isn't a picture this app can show."));
    img.src = url;
  });
}

/** Builds an insert command for a picked picture, scaled to fit `maxWidth` px. */
export async function pictureInsertCommand(pic: PickedImage, maxWidth: number): Promise<Command> {
  const ext = sniffExt(pic.bytes, pic.name.split(".").pop()?.toLowerCase() ?? "png");
  const src = URL.createObjectURL(new Blob([pic.bytes as BlobPart], { type: IMAGE_MIME[ext] ?? "image/png" }));
  const { w, h } = await naturalSize(src);
  const scale = Math.min(1, maxWidth / w);
  const width = Math.max(1, Math.round(w * scale));
  const height = Math.max(1, Math.round(h * scale));
  const newId = addPicture({ bytes: pic.bytes, ext, name: pic.name });
  return (state, dispatch) => {
    const node = schema.nodes.image.create({ src, width, height, newId, alt: "" });
    if (dispatch) dispatch(state.tr.replaceSelectionWith(node).scrollIntoView());
    return true;
  };
}

export function selectedImage(state: EditorState) {
  const sel = state.selection;
  return sel instanceof NodeSelection && sel.node.type === schema.nodes.image ? sel : null;
}

/** Scale the selected picture, keeping its proportions. `fit` sizes it to the text width. */
export function resizePicture(factor: number | "fit", maxWidth: number): Command {
  return (state, dispatch) => {
    const sel = selectedImage(state);
    if (!sel) return false;
    const { width, height } = sel.node.attrs;
    if (!width || !height) return false;
    const target = factor === "fit" ? maxWidth : Math.min(maxWidth, width * factor);
    const w = Math.max(16, Math.round(target));
    const h = Math.max(1, Math.round((height * w) / width));
    if (dispatch) {
      const tr = state.tr.setNodeMarkup(sel.from, undefined, { ...sel.node.attrs, width: w, height: h });
      tr.setSelection(NodeSelection.create(tr.doc, sel.from));
      dispatch(tr);
    }
    return true;
  };
}
