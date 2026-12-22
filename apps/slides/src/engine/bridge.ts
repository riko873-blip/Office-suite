import { definePptxPlugin, type PptxPluginSelection, type PptxPluginContext } from "@betteroffice/pptx-react";
import { PptxDocument } from "../model/presentation";

/** What the app shell needs to know about the editor, pushed from the engine through a plugin. */
export interface EngineView {
  version: string;
  selection: PptxPluginSelection;
  /** One-based slide number shown in the editor. */
  slide: number;
  slideId: string | null;
  /** The resolved zoom (1 = 100%), including "fit". */
  zoom: number | null;
}

export interface Bridge {
  plugin: ReturnType<typeof definePptxPlugin>;
  /** The latest plugin context, for navigation (selecting a shape we just inserted). */
  context(): PptxPluginContext<object> | null;
}

/**
 * A read-only plugin that reports the current slide, selection and document version
 * to the app shell (our ribbon and phone layout live outside the editor).
 */
export function createBridge(onView: (v: EngineView) => void): Bridge {
  let latest: PptxPluginContext<object> | null = null;
  const emit = (ctx: PptxPluginContext<object>) => {
    latest = ctx;
    const s = ctx.snapshot;
    onView({
      version: s.version,
      selection: s.selection,
      slide: s.selection?.slide ?? s.layout?.slide ?? 1,
      slideId: s.selection?.slideId ?? s.layout?.slideId ?? null,
      zoom: s.layout?.zoom ?? null,
    });
  };
  const plugin = definePptxPlugin<object>({
    id: "office-bridge",
    createState: () => ({}),
    initialize: emit,
    onEvent: (ctx) => emit(ctx),
  });
  return { plugin, context: () => latest };
}

/** Applies a change the engine has no command for, using our own OOXML model, and returns the new bytes. */
export async function transformBytes(bytes: Uint8Array, fn: (doc: PptxDocument) => void): Promise<Uint8Array> {
  const doc = await PptxDocument.load(bytes);
  fn(doc);
  return doc.pkg.save();
}

export function toBase64(data: Uint8Array): string {
  let s = "";
  for (let i = 0; i < data.length; i += 0x8000) s += String.fromCharCode(...data.subarray(i, i + 0x8000));
  return btoa(s);
}
