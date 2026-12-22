/**
 * File open/save that works both inside the Tauri desktop app (native dialogs,
 * local disk) and in a plain browser during development (file picker, download).
 */
export interface FileFilter {
  name: string;
  extensions: string[];
}

export interface OpenedFile {
  /** Full path on disk (Tauri) or just the file name (browser). */
  path: string;
  name: string;
  data: Uint8Array;
}

export function isTauri(): boolean {
  return typeof window !== "undefined" && "__TAURI_INTERNALS__" in window;
}

export function baseName(path: string): string {
  return path.split(/[\\/]/).pop() ?? path;
}

export async function openFile(filters: FileFilter[]): Promise<OpenedFile | null> {
  if (isTauri()) {
    const { open } = await import("@tauri-apps/plugin-dialog");
    const { readFile } = await import("@tauri-apps/plugin-fs");
    const path = await open({ multiple: false, directory: false, filters });
    if (!path || Array.isArray(path)) return null;
    return { path, name: baseName(path), data: await readFile(path) };
  }
  return new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = filters.flatMap((f) => f.extensions.map((e) => "." + e)).join(",");
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) return resolve(null);
      resolve({ path: file.name, name: file.name, data: new Uint8Array(await file.arrayBuffer()) });
    };
    input.click();
  });
}

/** Read a file given a path (Tauri only, e.g. "open with" from Explorer). */
export async function readPath(path: string): Promise<OpenedFile> {
  const { readFile } = await import("@tauri-apps/plugin-fs");
  return { path, name: baseName(path), data: await readFile(path) };
}

/**
 * Save bytes. If `path` is given (and we're in Tauri) writes straight to it;
 * otherwise asks for a location. Returns the path written, or null if cancelled.
 */
export async function saveFile(data: Uint8Array, opts: { path?: string; defaultName: string; filters: FileFilter[] }): Promise<string | null> {
  if (isTauri()) {
    const { save } = await import("@tauri-apps/plugin-dialog");
    const { writeFile } = await import("@tauri-apps/plugin-fs");
    const target = opts.path ?? (await save({ defaultPath: opts.defaultName, filters: opts.filters }));
    if (!target) return null;
    await writeFile(target, data);
    return target;
  }
  const blob = new Blob([data as BlobPart]);
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = opts.path ? baseName(opts.path) : opts.defaultName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  return a.download;
}
