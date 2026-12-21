/**
 * Services the VBA engine calls synchronously: MsgBox, InputBox, the
 * GetOpenFilename / GetSaveAsFilename dialogs and file reads/writes.
 *
 * VBA code runs on the page's script thread and expects an answer before the
 * next line runs, so in the installed app these go to the Rust side as
 * *synchronous* XMLHttpRequests on the custom "vbahost" protocol, which shows
 * the native dialog and replies when the user is done. In a plain browser
 * (development and tests) they fall back to alert/confirm/prompt.
 */
import { VbaError } from "@office/vba";
import type { ExcelServices, Worksheet } from "@office/sheets";

export const isTauri = typeof window !== "undefined" && "__TAURI_INTERNALS__" in window;

function hostUrl(cmd: string): string {
  // Tauri serves custom protocols as http://<scheme>.localhost on Windows and
  // Android, and as <scheme>://localhost elsewhere.
  const ua = navigator.userAgent;
  const base = /Windows|Android/i.test(ua) ? "http://vbahost.localhost/" : "vbahost://localhost/";
  return base + cmd;
}

interface HostReply {
  status: number;
  text: string;
  bytes(): Uint8Array;
}

function call(cmd: string, body: string | Uint8Array, query = ""): HostReply {
  const xhr = new XMLHttpRequest();
  xhr.open("POST", hostUrl(cmd) + query, false);
  // Read the reply as raw bytes (the classic synchronous-XHR binary trick).
  xhr.overrideMimeType("text/plain; charset=x-user-defined");
  xhr.send(body as XMLHttpRequestBodyInit);
  const raw = xhr.responseText;
  return {
    status: xhr.status,
    bytes() {
      const out = new Uint8Array(raw.length);
      for (let i = 0; i < raw.length; i++) out[i] = raw.charCodeAt(i) & 0xff;
      return out;
    },
    get text() {
      return new TextDecoder().decode(this.bytes());
    },
  };
}

/** "Text (*.txt;*.csv),*.txt;*.csv,All (*.*),*.*" -> dialog filters. */
export function parseVbaFilter(filter: string): { name: string; extensions: string[] }[] {
  const parts = filter.split(",").map((s) => s.trim());
  const out: { name: string; extensions: string[] }[] = [];
  for (let i = 0; i + 1 < parts.length; i += 2) {
    const exts = parts[i + 1]
      .split(";")
      .map((e) => e.trim().replace(/^\*\.?/, ""))
      .filter((e) => e.length > 0);
    out.push({ name: parts[i], extensions: exts.length ? exts : ["*"] });
  }
  return out;
}

export interface HostHooks {
  setStatus(text: string | false): void;
  /** Called when a macro asks for a PDF; the job runs after the macro returns. */
  queuePdf?(sheets: Worksheet[], path: string, openAfter: boolean): void;
}

/** Test/dev override: `window.__sheetsHost = { readFile: ... }` replaces individual services. */
declare global {
  interface Window {
    __sheetsHost?: Partial<ExcelServices>;
  }
}

export function makeServices(hooks: HostHooks): ExcelServices {
  const native: ExcelServices = {
    msgBox(prompt, buttons, title) {
      if (isTauri) {
        try {
          const r = call("msgbox", JSON.stringify({ prompt, buttons, title }));
          if (r.status === 200) return Number(r.text) || 1;
        } catch {
          /* fall through to the browser dialog */
        }
      }
      const style = buttons & 7;
      const text = title ? `${title}\n\n${prompt}` : prompt;
      if (style === 0) {
        window.alert(text);
        return 1;
      }
      const yes = window.confirm(text);
      if (style === 3 || style === 4) return yes ? 6 : 7;
      if (style === 5) return yes ? 4 : 2;
      return yes ? 1 : 2;
    },
    inputBox(prompt, title, def) {
      const r = window.prompt(title ? `${title}\n\n${prompt}` : prompt, def);
      return r ?? "";
    },
    getOpenFilename(filter, title) {
      if (!isTauri) {
        const p = window.prompt(`${title}\n\nType the path of the file to open:`, "");
        return p ? p : false;
      }
      const r = call("open", JSON.stringify({ title, filters: parseVbaFilter(filter) }));
      return r.status === 200 && r.text ? r.text : false;
    },
    getSaveAsFilename(initialName, filter, title) {
      if (!isTauri) {
        const p = window.prompt(`${title}\n\nSave as:`, initialName);
        return p ? p : false;
      }
      const filters = parseVbaFilter(filter);
      const r = call("save", JSON.stringify({ title, default_path: initialName, filters }));
      if (r.status !== 200 || !r.text) return false;
      let path = r.text;
      // Add the filter's extension when the user didn't type one.
      const ext = filters[0]?.extensions[0];
      if (ext && ext !== "*" && !/\.[A-Za-z0-9]{1,5}$/.test(path)) path += `.${ext}`;
      return path;
    },
    readFile(path) {
      if (!isTauri) throw new VbaError(53, `File not found: ${path}`);
      const r = call("read", JSON.stringify({ path }));
      if (r.status !== 200) throw new VbaError(53, `Couldn't open ${path}: ${r.text}`);
      return r.bytes();
    },
    writeFile(path, data) {
      if (!isTauri) {
        downloadBytes(data, path.split(/[\\/]/).pop() || "Book1.xlsx");
        return;
      }
      const r = call("write", data, `?path=${encodeURIComponent(path)}`);
      if (r.status !== 200) throw new VbaError(75, `Couldn't save ${path}: ${r.text}`);
    },
    exportPdf(sheets, path, opts) {
      if (!hooks.queuePdf) throw new VbaError(1004, "PDF export is not available yet");
      hooks.queuePdf(sheets, path, opts.openAfter);
    },
    statusBar(text) {
      hooks.setStatus(text);
    },
    environ(name) {
      const k = name.toUpperCase();
      if (k === "USERNAME") return "User";
      return "";
    },
    userName: "User",
    pathSeparator: /Windows/i.test(navigator.userAgent) ? "\\" : "/",
  };
  const override = typeof window !== "undefined" ? window.__sheetsHost : undefined;
  return override ? { ...native, ...override } : native;
}

export function downloadBytes(data: Uint8Array, name: string, type = "application/octet-stream"): void {
  const blob = new Blob([data as BlobPart], { type });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 10_000);
}
