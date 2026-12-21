import { Runtime, VbaError, readVbaProject, type Value } from "@office/vba";
import { Workbook, type Shape, type Worksheet } from "./model";
import { readXlsx } from "./read";
import { writeXlsx } from "./write";
import { ExcelApp, type ExcelServices } from "./om/app";
import { RangeObj } from "./om/range";
import type { RangeRef } from "./address";

export interface MacroResult {
  ok: boolean;
  value?: Value;
  error?: { number: number; message: string };
  /** Milliseconds the macro took. */
  ms: number;
}

/** A workbook together with its VBA project and Excel object model. */
export class WorkbookSession {
  readonly app: ExcelApp;
  readonly runtime?: Runtime;
  readonly loadError?: string;

  constructor(readonly workbook: Workbook, services: ExcelServices = {}) {
    this.app = new ExcelApp(workbook, services);
    if (workbook.vbaProject) {
      try {
        const proj = readVbaProject(workbook.vbaProject);
        this.runtime = new Runtime(proj.modules.map((m) => ({ name: m.name, kind: m.kind, source: m.source })), this.app);
      } catch (e) {
        this.loadError = e instanceof Error ? e.message : String(e);
      }
    }
    this.app.runMacro = (name, args) => this.runtime?.run(stripBook(name), args);
  }

  static open(bytes: Uint8Array, fileName: string, services: ExcelServices = {}): WorkbookSession {
    return new WorkbookSession(readXlsx(bytes, fileName), services);
  }

  /** Macros shown in the Macros dialog. */
  macros(): { module: string; name: string }[] {
    return this.runtime?.listMacros() ?? [];
  }

  run(name: string, args: Value[] = [], caller?: Value): MacroResult {
    const t0 = Date.now();
    if (!this.runtime) return { ok: false, error: { number: 0, message: this.loadError ?? "This workbook has no macros" }, ms: 0 };
    this.app.caller = caller;
    try {
      const value = this.runtime.run(stripBook(name), args);
      return { ok: true, value, ms: Date.now() - t0 };
    } catch (e) {
      const err = e instanceof VbaError ? { number: e.number, message: e.message } : { number: 0, message: e instanceof Error ? e.message : String(e) };
      return { ok: false, error: err, ms: Date.now() - t0 };
    } finally {
      this.app.caller = undefined;
      this.app.screenUpdating = true;
    }
  }

  /** Fire Workbook_Open (Excel does this when macros are enabled). */
  fireOpen(): MacroResult | undefined {
    if (!this.runtime || !this.app.enableEvents) return undefined;
    const t0 = Date.now();
    try {
      const fired = this.runtime.fireEvent(this.workbook.codeName, "Workbook_Open");
      return fired ? { ok: true, ms: Date.now() - t0 } : undefined;
    } catch (e) {
      return { ok: false, error: e instanceof VbaError ? { number: e.number, message: e.message } : { number: 0, message: String(e) }, ms: Date.now() - t0 };
    }
  }

  /**
   * Fire a worksheet event handler such as Worksheet_Change(Target) or
   * Worksheet_SelectionChange(Target), plus the matching Workbook_Sheet* handler.
   * Returns undefined when macros are off or no handler exists.
   */
  fireSheetEvent(ws: Worksheet, event: "Change" | "SelectionChange" | "Activate" | "Deactivate", target?: RangeRef[]): MacroResult | undefined {
    if (!this.runtime || !this.app.enableEvents) return undefined;
    const t0 = Date.now();
    const args = target ? [new RangeObj(this.app, ws, target.map((a) => ({ ...a })))] : [];
    try {
      let fired = ws.codeName ? this.runtime.fireEvent(ws.codeName, `Worksheet_${event}`, args) : false;
      const wbArgs = [this.app.wrapSheet(ws), ...args];
      if (this.runtime.fireEvent(this.workbook.codeName, `Workbook_Sheet${event}`, wbArgs)) fired = true;
      return fired ? { ok: true, ms: Date.now() - t0 } : undefined;
    } catch (e) {
      return { ok: false, error: e instanceof VbaError ? { number: e.number, message: e.message } : { number: 0, message: String(e) }, ms: Date.now() - t0 };
    }
  }

  /** Workbook_BeforeSave. Returns true when the handler set Cancel. */
  fireBeforeSave(): boolean {
    if (!this.runtime || !this.app.enableEvents) return false;
    const args: Value[] = [false, false]; // SaveAsUI, Cancel (ByRef)
    try {
      this.runtime.fireEvent(this.workbook.codeName, "Workbook_BeforeSave", args);
    } catch {
      return false; // a failing handler doesn't block saving
    }
    return args[1] === true;
  }

  /** A shape or button was clicked: run its assigned macro. */
  clickShape(ws: Worksheet, shape: Shape): MacroResult | undefined {
    if (!shape.macro) return undefined;
    return this.run(shape.macro, [], shape.name);
  }

  save(): Uint8Array {
    return writeXlsx(this.workbook);
  }
}

/** "'Book.xlsm'!Module.Macro" -> "Module.Macro" */
function stripBook(name: string): string {
  return name.replace(/^'[^']*'!/, "").replace(/^[^!']+\.xls[xmb]?!/i, "");
}
