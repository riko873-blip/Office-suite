/**
 * File access. In the installed app this uses Tauri's native dialogs and
 * filesystem; when run in a plain browser (dev) it falls back to an <input>
 * picker and a download.
 */
import { invoke } from "@tauri-apps/api/core";
import { ask, open, save } from "@tauri-apps/plugin-dialog";
import { readFile, writeFile } from "@tauri-apps/plugin-fs";
import { openUrl as tauriOpenUrl } from "@tauri-apps/plugin-opener";

export const isTauri = typeof window !== "undefined" && "__TAURI_INTERNALS__" in window;
export const isMobile = typeof navigator !== "undefined" && /Android|iPhone|iPad/i.test(navigator.userAgent);

export interface OpenedFile {
  name: string;
  path: string | null;
  bytes: Uint8Array;
}

const FILTERS = [
  { name: "Word documents", extensions: ["docx", "docm"] },
  { name: "All files", extensions: ["*"] },
];

export function baseName(path: string): string {
  // Android gives content:// URIs whose last segment is an encoded id like "primary%3ADocuments%2Fa.docx".
  let p = path;
  if (/^content:/i.test(p)) {
    try {
      p = decodeURIComponent(p);
    } catch {
      /* keep as is */
    }
  }
  const name = p.split(/[\\/:]/).pop() || p;
  return /\.(docx|docm)$/i.test(name) ? name : name ? `${name}.docx` : "Document.docx";
}

export async function pickAndOpen(): Promise<OpenedFile | null> {
  if (isTauri) {
    const path = await open({ multiple: false, directory: false, filters: FILTERS });
    if (!path || Array.isArray(path)) return null;
    return { name: baseName(path), path, bytes: await readFile(path) };
  }
  return new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = ".docx,.docm";
    input.onchange = async () => {
      const f = input.files?.[0];
      if (!f) return resolve(null);
      resolve({ name: f.name, path: null, bytes: new Uint8Array(await f.arrayBuffer()) });
    };
    input.click();
  });
}

export async function openPath(path: string): Promise<OpenedFile> {
  return { name: baseName(path), path, bytes: await readFile(path) };
}

/** Writes to `path`, or asks for one. Returns the path written (null in browser mode). */
export async function saveBytes(bytes: Uint8Array, path: string | null, suggestedName: string, macroEnabled: boolean): Promise<string | null | false> {
  const ext = macroEnabled ? "docm" : "docx";
  if (isTauri) {
    let target = path;
    if (!target) {
      const chosen = await save({
        defaultPath: suggestedName,
        filters: [{ name: macroEnabled ? "Word Macro-Enabled Document" : "Word Document", extensions: [ext] }],
      });
      if (!chosen) return false;
      target = /\.(docx|docm)$/i.test(chosen) ? chosen : `${chosen}.${ext}`;
    }
    if (/^content:/i.test(target) || isMobile) {
      // Android document URIs can't be renamed; write in place. If the app only
      // got read access to the file it opened, ask where to save instead.
      try {
        await writeFile(target, bytes);
        return target;
      } catch (e) {
        if (!path) throw e;
        return saveBytes(bytes, null, suggestedName, macroEnabled);
      }
    }
    // Write to a temp file first so a failed save never corrupts the original.
    const tmp = `${target}.saving`;
    await writeFile(tmp, bytes);
    await invoke("replace_file", { from: tmp, to: target });
    return target;
  }
  const blob = new Blob([bytes as BlobPart], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = suggestedName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 10_000);
  return null;
}

export async function confirmDiscard(name: string): Promise<boolean> {
  const msg = `Discard unsaved changes to ${name}?`;
  if (isTauri) return ask(msg, { title: "Unsaved changes", kind: "warning", okLabel: "Discard", cancelLabel: "Cancel" });
  return window.confirm(msg);
}

export async function startupFile(): Promise<string | null> {
  if (!isTauri) return null;
  return invoke<string | null>("startup_file");
}

export interface PickedImage {
  name: string;
  bytes: Uint8Array;
}

function pickWithInput(capture: boolean): Promise<PickedImage | null> {
  return new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = "image/*";
    if (capture) input.setAttribute("capture", "environment");
    input.onchange = async () => {
      const f = input.files?.[0];
      if (!f) return resolve(null);
      resolve({ name: f.name, bytes: new Uint8Array(await f.arrayBuffer()) });
    };
    input.click();
  });
}

/** Pick a picture from files / the phone's gallery, or take one with the camera. */
export async function pickImage(camera = false): Promise<PickedImage | null> {
  if (isTauri && !camera) {
    const path = await open({
      multiple: false,
      directory: false,
      filters: [{ name: "Pictures", extensions: ["png", "jpg", "jpeg", "gif", "bmp", "webp"] }],
    });
    if (!path || Array.isArray(path)) return null;
    return { name: baseName(path).replace(/\.docx$/i, ""), bytes: await readFile(path) };
  }
  return pickWithInput(camera);
}

/** Open a link in the system browser / mail app. */
export async function openExternal(url: string): Promise<void> {
  if (!/^(https?|mailto|tel):/i.test(url)) throw new Error("Only web, email and phone links can be opened.");
  if (isTauri) await tauriOpenUrl(url);
  else window.open(url, "_blank", "noopener");
}
