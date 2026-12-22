/**
 * Excel-style ribbon, right-click menus and the command list for the search
 * box. Everything here calls into the actions App provides.
 */
import type { Style, Worksheet } from "@office/sheets";
import { ColorGrid, Icon as UiIcon, RibbonButton, RibbonGroup, RibbonRow, RibbonSelect, RibbonStack, iconNames, type CommandDef, type MenuEntry, type RibbonTabDef } from "@office/ui";
import { Icon } from "./office/icons";
import { FN_CATEGORIES, MORE_CATEGORIES } from "./fncats";

export type BorderKind = "all" | "outline" | "inside" | "none" | "bottom" | "top" | "left" | "right" | "thickOutline" | "thickBottom" | "doubleBottom";
export type ClearKind = "all" | "formats" | "contents";
export type FreezeKind = "panes" | "top" | "first" | "none";
export type AggFn = "SUM" | "AVERAGE" | "COUNT" | "MAX" | "MIN";

export interface Actions {
  ws: Worksheet;
  style: Style;
  fillRgb?: string;
  canUndo: boolean;
  canRedo: boolean;
  macrosEnabled: boolean;
  hasMacros: boolean;
  showingFormulas: boolean;
  formulaBarOn: boolean;
  zoomPct: number;
  numberFormats: { label: string; fmt: string }[];
  swatches: string[];

  undo(): void; redo(): void;
  editNote(): void; deleteNotes(): void; hasNote: boolean; spellCheck(): void; group(on: boolean): void; outlineDetail(show: boolean): void; defineName(): void; insertCells(del: boolean): void;
  copy(cut: boolean): void; paste(): void; pasteValues(): void;
  setFontName(n: string): void; setFontSize(n: number): void; growFont(d: number): void;
  toggleFont(k: "bold" | "italic" | "strike"): void; toggleUnderline(kind?: "single" | "double"): void;
  setFill(hex: string | null): void; setFontColor(hex: string | null): void; setBorders(k: BorderKind): void;
  setAlign(h: "left" | "center" | "right"): void; setVAlign(v: "top" | "center" | "bottom"): void; indent(d: number): void;
  toggleWrap(): void; merge(kind: "center" | "across" | "cells" | "unmerge"): void;
  setNumFmt(f: string): void; decimals(d: number): void; formatCells(tab?: string): void;
  cellStyle(name: string): void;
  insertDelete(axis: "row" | "col", del: boolean): void; addSheet(): void; deleteSheet(): void; renameSheet(): void;
  hideSheet(): void; unhideSheet(): void; tabColor(hex: string | null): void;
  rowHeight(): void; colWidth(): void; autofit(axis: "row" | "col"): void; hide(axis: "row" | "col", on: boolean): void;
  autoSum(fn: AggFn): void; fill(dir: "down" | "right"): void; clear(k: ClearKind): void; sort(desc: boolean): void;
  find(replace: boolean): void; goTo(): void;
  insertFunction(name?: string): void; calcNow(): void; toggleShowFormulas(): void; nameManager(): void;
  removeDuplicates(): void; insertNow(kind: "date" | "time"): void;
  orientation(o: "portrait" | "landscape"): void; margins(kind: "normal" | "wide" | "narrow"): void; paperSize(n: number): void;
  togglePrintGridlines(): void; exportPdf(): void;
  workbookStats(): void;
  toggleGridlines(): void; toggleHeadings(): void; toggleFormulaBar(): void;
  setZoom(p: number): void; zoomDialog(): void; zoomToSelection(): void; freeze(k: FreezeKind): void;
  macros(): void; enableMacros(): void; macroSecurity(): void;
  newBook(): void; open(): void; save(as?: boolean): void; backstage(page?: string): void;
  shortcuts(): void; about(): void;
}

/** Shared icon names for Sheets commands that the shared set draws. */
const SHARED: Record<string, string> = {
  autosum: "sum", sortFilter: "sort", filter: "filter", insertCells: "insertRow", deleteCells: "deleteRow", merge: "merge", borderBottom: "borders",
  currency: "currency", percent: "percent", comma: "comma", decInc: "decimalUp", decDec: "decimalDown", freeze: "freeze", condFormat: "conditional",
  cellStyles: "cellStyles", fx: "function", macros: "macro", growFont: "grow", shrinkFont: "shrink", indentInc: "indent", indentDec: "outdent",
  clear: "clearFormat", stats: "info", normalView: "normalView", gridlines: "gridlines", rename: "name", painter: "formatPainter",
};
const shared = new Set(iconNames);
/** An icon from the shared set when it has one, otherwise from Sheets' own spreadsheet icons. */
export const I = (name: string, size = 18) => {
  const n = SHARED[name] ?? name;
  return shared.has(n) ? <UiIcon name={n} size={size} /> : <Icon name={name} size={size} />;
};
const iconName = (name: string) => { const n = SHARED[name] ?? name; return shared.has(n) ? n : undefined; };
const FONTS = ["Aptos", "Aptos Narrow", "Arial", "Calibri", "Cambria", "Candara", "Century Gothic", "Consolas", "Courier New", "Georgia", "Segoe UI", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana"];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

export const CELL_STYLES: { name: string; group: string; fill?: string; color?: string; bold?: boolean; size?: number; italic?: boolean; border?: "bottomThick" | "bottomDouble" | "topBottom" }[] = [
  { name: "Normal", group: "Good, Bad and Neutral" },
  { name: "Bad", group: "Good, Bad and Neutral", fill: "FFC7CE", color: "9C0006" },
  { name: "Good", group: "Good, Bad and Neutral", fill: "C6EFCE", color: "006100" },
  { name: "Neutral", group: "Good, Bad and Neutral", fill: "FFEB9C", color: "9C5700" },
  { name: "Note", group: "Data and Model", fill: "FFFFCC" },
  { name: "Input", group: "Data and Model", fill: "FFCC99", color: "3F3F76" },
  { name: "Output", group: "Data and Model", fill: "F2F2F2", color: "3F3F3F", bold: true },
  { name: "Warning Text", group: "Data and Model", color: "FF0000" },
  { name: "Explanatory Text", group: "Data and Model", color: "7F7F7F", italic: true },
  { name: "Title", group: "Titles and Headings", size: 18, color: "44546A" },
  { name: "Heading 1", group: "Titles and Headings", size: 15, bold: true, color: "44546A", border: "bottomThick" },
  { name: "Heading 2", group: "Titles and Headings", size: 13, bold: true, color: "44546A", border: "bottomThick" },
  { name: "Heading 3", group: "Titles and Headings", bold: true, color: "44546A", border: "bottomThick" },
  { name: "Total", group: "Titles and Headings", bold: true, border: "topBottom" },
];

const COLOR_NAMES: Record<string, string> = {
  FFFFFF: "White", "000000": "Black", E7E6E6: "Light grey", "44546A": "Blue-grey", "4472C4": "Blue", ED7D31: "Orange", A5A5A5: "Grey", FFC000: "Gold",
  "5B9BD5": "Light blue", "70AD47": "Green", FF0000: "Red", FFFF00: "Yellow", C6EFCE: "Light green", FFC7CE: "Light red", FFEB9C: "Light yellow", DDEBF7: "Pale blue",
};
const colorName = (c: string) => COLOR_NAMES[c] ?? `#${c}`;

export function desktopTabs(x: Actions): RibbonTabDef[] {
  const st = x.style;
  const al = st.alignment;
  const fontName = st.font.name || "Calibri";
  const numLabel = x.numberFormats.find((f) => f.fmt === st.numFmt)?.label ?? (st.numFmt === "General" ? "General" : "Custom");
  const fnMenu = (cats: typeof FN_CATEGORIES): MenuEntry[] => cats.map((c) => ({ label: c.name, icon: I(c.icon), submenu: c.fns.map((f) => ({ label: f, onClick: () => x.insertFunction(f) })) }));
  const catButton = (c: (typeof FN_CATEGORIES)[number]) => (
    <RibbonButton key={c.name} large icon={I(c.icon, 32)} label={c.name} menu={() => c.fns.map((f) => ({ label: f, onClick: () => x.insertFunction(f) }))} />
  );
  const sumMenu: MenuEntry[] = [
    { label: "Sum", icon: I("autosum"), onClick: () => x.autoSum("SUM") },
    { label: "Average", onClick: () => x.autoSum("AVERAGE") },
    { label: "Count Numbers", onClick: () => x.autoSum("COUNT") },
    { label: "Max", onClick: () => x.autoSum("MAX") },
    { label: "Min", onClick: () => x.autoSum("MIN") },
    "separator",
    { label: "More Functions…", icon: I("fx"), onClick: () => x.insertFunction() },
  ];
  const freezeMenu: MenuEntry[] = [
    x.ws.view.frozenRows || x.ws.view.frozenCols
      ? { label: "Unfreeze Panes", icon: I("freeze"), onClick: () => x.freeze("none") }
      : { label: "Freeze Panes", icon: I("freeze"), onClick: () => x.freeze("panes") },
    { label: "Freeze Top Row", icon: I("freezeTop"), onClick: () => x.freeze("top") },
    { label: "Freeze First Column", icon: I("freezeFirst"), onClick: () => x.freeze("first") },
  ];
  const sortMenu: MenuEntry[] = [
    { label: "Sort A to Z", icon: I("sortAZ"), onClick: () => x.sort(false) },
    { label: "Sort Z to A", icon: I("sortZA"), onClick: () => x.sort(true) },
    "separator",
    { label: "Remove Duplicates", icon: I("deleteCells"), onClick: x.removeDuplicates },
  ];

  return [
    {
      id: "home", label: "Home", content: (
        <>
          <RibbonGroup label="Clipboard">
            <RibbonButton large split icon={I("paste", 32)} label="Paste" onClick={x.paste} menu={[
              { label: "Paste", icon: I("paste"), shortcut: "Ctrl+V", onClick: x.paste },
              { label: "Paste Values", icon: I("comma"), onClick: x.pasteValues },
            ]} />
            <RibbonStack>
              <RibbonButton icon={I("cut")} label="Cut" title="Cut (Ctrl+X)" onClick={() => x.copy(true)} />
              <RibbonButton icon={I("copy")} label="Copy" title="Copy (Ctrl+C)" onClick={() => x.copy(false)} />
            </RibbonStack>
          </RibbonGroup>

          <RibbonGroup label="Font" onLauncher={() => x.formatCells("font")}>
            <RibbonStack rows={2}>
              <RibbonRow>
                <select className="ox-select" style={{ width: 128 }} value={fontName} title="Font" onChange={(e) => x.setFontName(e.target.value)}>
                  {[...new Set([fontName, ...FONTS])].sort().map((f) => <option key={f} value={f} style={{ fontFamily: f }}>{f}</option>)}
                </select>
                <select className="ox-select" style={{ width: 48 }} value={st.font.size} title="Font size" onChange={(e) => x.setFontSize(Number(e.target.value))}>
                  {[...new Set([...SIZES, st.font.size])].sort((a, b) => a - b).map((s) => <option key={s} value={s}>{s}</option>)}
                </select>
                <RibbonButton iconOnly icon={I("growFont")} label="Increase Font Size" onClick={() => x.growFont(1)} />
                <RibbonButton iconOnly icon={I("shrinkFont")} label="Decrease Font Size" onClick={() => x.growFont(-1)} />
              </RibbonRow>
              <RibbonRow>
                <RibbonButton iconOnly icon={I("bold")} label="Bold (Ctrl+B)" pressed={!!st.font.bold} onClick={() => x.toggleFont("bold")} />
                <RibbonButton iconOnly icon={I("italic")} label="Italic (Ctrl+I)" pressed={!!st.font.italic} onClick={() => x.toggleFont("italic")} />
                <RibbonButton iconOnly split icon={I("underline")} label="Underline (Ctrl+U)" pressed={!!st.font.underline} onClick={() => x.toggleUnderline()} menu={[
                  { label: "Underline", icon: I("underline"), onClick: () => x.toggleUnderline("single") },
                  { label: "Double Underline", icon: I("underline"), onClick: () => x.toggleUnderline("double") },
                ]} />
                <span className="ox-vsep" />
                <RibbonButton iconOnly split icon={I("borderBottom")} label="Borders" onClick={() => x.setBorders("bottom")} menu={[
                  { label: "Bottom Border", icon: I("borderBottom"), onClick: () => x.setBorders("bottom") },
                  { label: "Top Border", icon: I("borderOutline"), onClick: () => x.setBorders("top") },
                  { label: "Left Border", icon: I("borderOutline"), onClick: () => x.setBorders("left") },
                  { label: "Right Border", icon: I("borderOutline"), onClick: () => x.setBorders("right") },
                  "separator",
                  { label: "No Border", icon: I("borderNone"), onClick: () => x.setBorders("none") },
                  { label: "All Borders", icon: I("borderAll"), onClick: () => x.setBorders("all") },
                  { label: "Outside Borders", icon: I("borderOutline"), onClick: () => x.setBorders("outline") },
                  { label: "Thick Outside Borders", icon: I("borderOutline"), onClick: () => x.setBorders("thickOutline") },
                  "separator",
                  { label: "Bottom Double Border", icon: I("borderBottom"), onClick: () => x.setBorders("doubleBottom") },
                  { label: "Thick Bottom Border", icon: I("borderThickBottom"), onClick: () => x.setBorders("thickBottom") },
                  "separator",
                  { label: "More Borders…", icon: I("borderAll"), onClick: () => x.formatCells("border") },
                ]} />
                <span className="ox-vsep" />
                <RibbonButton iconOnly split icon="fill" swatch={x.fillRgb ? `#${x.fillRgb}` : "#ffe600"} label="Fill Color" onClick={() => x.setFill(x.fillRgb ?? "FFFF00")}
                  menuContent={(close) => <ColorGrid noneLabel="No Fill" onPick={(c) => { close(); x.setFill(c ? c.slice(1).toUpperCase() : null); }} />} />
                <RibbonButton iconOnly split icon="fontColor" swatch={x.style.font.color?.rgb ? `#${x.style.font.color.rgb.slice(-6)}` : "#d13438"} label="Font Color" onClick={() => x.setFontColor("D13438")}
                  menuContent={(close) => <ColorGrid automaticLabel="Automatic" onPick={(c) => { close(); x.setFontColor(c ? c.slice(1).toUpperCase() : null); }} />} />
                            </RibbonRow>
            </RibbonStack>
          </RibbonGroup>

          <RibbonGroup label="Alignment" onLauncher={() => x.formatCells("alignment")}>
            <RibbonStack rows={2}>
              <RibbonRow>
                <RibbonButton iconOnly icon={I("alignTop")} label="Top Align" pressed={al.vertical === "top"} onClick={() => x.setVAlign("top")} />
                <RibbonButton iconOnly icon={I("alignMiddle")} label="Middle Align" pressed={al.vertical === "center"} onClick={() => x.setVAlign("center")} />
                <RibbonButton iconOnly icon={I("alignBottom")} label="Bottom Align" pressed={!al.vertical || al.vertical === "bottom"} onClick={() => x.setVAlign("bottom")} />
                <span className="ox-vsep" />
                <RibbonButton icon={I("wrap")} label="Wrap Text" pressed={!!al.wrapText} onClick={x.toggleWrap} />
              </RibbonRow>
              <RibbonRow>
                <RibbonButton iconOnly icon={I("alignLeft")} label="Align Left" pressed={al.horizontal === "left"} onClick={() => x.setAlign("left")} />
                <RibbonButton iconOnly icon={I("alignCenter")} label="Center" pressed={al.horizontal === "center"} onClick={() => x.setAlign("center")} />
                <RibbonButton iconOnly icon={I("alignRight")} label="Align Right" pressed={al.horizontal === "right"} onClick={() => x.setAlign("right")} />
                <span className="ox-vsep" />
                <RibbonButton iconOnly icon={I("indentDec")} label="Decrease Indent" onClick={() => x.indent(-1)} />
                <RibbonButton iconOnly icon={I("indentInc")} label="Increase Indent" onClick={() => x.indent(1)} />
                <span className="ox-vsep" />
                <RibbonButton split icon={I("merge")} label="Merge & Center" onClick={() => x.merge("center")} menu={[
                  { label: "Merge & Center", icon: I("merge"), onClick: () => x.merge("center") },
                  { label: "Merge Across", icon: I("merge"), onClick: () => x.merge("across") },
                  { label: "Merge Cells", icon: I("merge"), onClick: () => x.merge("cells") },
                  { label: "Unmerge Cells", icon: I("merge"), onClick: () => x.merge("unmerge") },
                ]} />
              </RibbonRow>
            </RibbonStack>
          </RibbonGroup>

          <RibbonGroup label="Number" onLauncher={() => x.formatCells("number")}>
            <RibbonStack rows={2}>
              <RibbonRow>
                <RibbonSelect width={150} title="Number Format" value={x.numberFormats.some((f) => f.fmt === st.numFmt) ? st.numFmt : ""} placeholder={numLabel}
                  options={x.numberFormats.map((f) => ({ value: f.fmt, label: f.label }))} onChange={x.setNumFmt} />
              </RibbonRow>
              <RibbonRow>
                <RibbonButton iconOnly split icon={I("currency")} label="Accounting Number Format" onClick={() => x.setNumFmt(x.numberFormats[3].fmt)} menu={[
                  { label: "$ English (United States)", onClick: () => x.setNumFmt('_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)') },
                  { label: "£ English (United Kingdom)", onClick: () => x.setNumFmt('_-[$£-809]* #,##0.00_-;-[$£-809]* #,##0.00_-;_-[$£-809]* "-"??_-;_-@_-') },
                  { label: "€ Euro", onClick: () => x.setNumFmt('_-[$€-x-euro2] * #,##0.00_-;-[$€-x-euro2] * #,##0.00_-;_-[$€-x-euro2] * "-"??_-;_-@_-') },
                  { label: "¥ Japanese", onClick: () => x.setNumFmt('_-[$¥-411]* #,##0_-;-[$¥-411]* #,##0_-;_-[$¥-411]* "-"_-;_-@_-') },
                ]} />
                <RibbonButton iconOnly icon={I("percent")} label="Percent Style (Ctrl+Shift+%)" onClick={() => x.setNumFmt("0%")} />
                <RibbonButton iconOnly icon={I("comma")} label="Comma Style" onClick={() => x.setNumFmt('_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)')} />
                <span className="ox-vsep" />
                <RibbonButton iconOnly icon={I("decInc")} label="Increase Decimal" onClick={() => x.decimals(1)} />
                <RibbonButton iconOnly icon={I("decDec")} label="Decrease Decimal" onClick={() => x.decimals(-1)} />
              </RibbonRow>
            </RibbonStack>
          </RibbonGroup>

          <RibbonGroup label="Styles">
            <RibbonStack>
              <RibbonButton icon={I("cellStyles")} label="Cell Styles" menu={() => cellStyleMenu(x)} />
              <RibbonButton icon={I("formatCells")} label="Format Cells…" onClick={() => x.formatCells()} />
            </RibbonStack>
          </RibbonGroup>

          <RibbonGroup label="Cells">
            <RibbonStack>
              <RibbonButton split icon={I("insertCells")} label="Insert" onClick={() => x.insertDelete("row", false)} menu={[
                { label: "Insert Sheet Rows", icon: I("insertCells"), onClick: () => x.insertDelete("row", false) },
                { label: "Insert Sheet Columns", icon: I("insertCells"), onClick: () => x.insertDelete("col", false) },
                "separator",
                { label: "Insert Sheet", icon: I("newSheet"), shortcut: "Shift+F11", onClick: x.addSheet },
              ]} />
              <RibbonButton split icon={I("deleteCells")} label="Delete" onClick={() => x.insertDelete("row", true)} menu={[
                { label: "Delete Sheet Rows", icon: I("deleteCells"), onClick: () => x.insertDelete("row", true) },
                { label: "Delete Sheet Columns", icon: I("deleteCells"), onClick: () => x.insertDelete("col", true) },
                "separator",
                { label: "Delete Sheet", icon: I("deleteCells"), onClick: x.deleteSheet },
              ]} />
              <RibbonButton icon={I("formatCells")} label="Format" menu={() => formatMenu(x)} />
            </RibbonStack>
          </RibbonGroup>

          <RibbonGroup label="Editing">
            <RibbonStack>
              <RibbonButton split icon={I("autosum")} label="AutoSum" onClick={() => x.autoSum("SUM")} menu={sumMenu} />
              <RibbonButton icon={I("fillDown")} label="Fill" menu={[
                { label: "Down", icon: I("fillDown"), shortcut: "Ctrl+D", onClick: () => x.fill("down") },
                { label: "Right", icon: I("fillDown"), shortcut: "Ctrl+R", onClick: () => x.fill("right") },
              ]} />
              <RibbonButton icon={I("clear")} label="Clear" menu={[
                { label: "Clear All", icon: I("clear"), onClick: () => x.clear("all") },
                { label: "Clear Formats", icon: I("formatCells"), onClick: () => x.clear("formats") },
                { label: "Clear Contents", icon: I("clear"), shortcut: "Delete", onClick: () => x.clear("contents") },
              ]} />
            </RibbonStack>
            <RibbonButton large icon={I("sortFilter", 32)} label="Sort & Filter" menu={sortMenu} />
            <RibbonButton large icon={I("find", 32)} label="Find & Select" menu={[
              { label: "Find…", icon: I("find"), shortcut: "Ctrl+F", onClick: () => x.find(false) },
              { label: "Replace…", icon: I("replace"), shortcut: "Ctrl+H", onClick: () => x.find(true) },
              { label: "Go To…", icon: I("goto"), shortcut: "Ctrl+G", onClick: x.goTo },
            ]} />
          </RibbonGroup>
        </>
      ),
    },
    {
      id: "insert", label: "Insert", content: (
        <>
          <RibbonGroup label="Cells">
            <RibbonButton large icon={I("rows", 32)} label="Rows" onClick={() => x.insertDelete("row", false)} />
            <RibbonButton large icon={I("cols", 32)} label="Columns" onClick={() => x.insertDelete("col", false)} />
            <RibbonButton large icon={I("newSheet", 32)} label="Sheet" onClick={x.addSheet} />
          </RibbonGroup>
          <RibbonGroup label="Functions">
            <RibbonButton large icon={I("fx", 32)} label="Function" onClick={() => x.insertFunction()} />
            <RibbonButton large split icon={I("autosum", 32)} label="AutoSum" onClick={() => x.autoSum("SUM")} menu={sumMenu} />
          </RibbonGroup>
          <RibbonGroup label="Text">
            <RibbonStack>
              <RibbonButton icon={I("date")} label="Today's Date" title="Insert today's date (Ctrl+;)" onClick={() => x.insertNow("date")} />
              <RibbonButton icon={I("recent")} label="Current Time" title="Insert the current time (Ctrl+Shift+;)" onClick={() => x.insertNow("time")} />
            </RibbonStack>
          </RibbonGroup>
        </>
      ),
    },
    {
      id: "page", label: "Page Layout", content: (
        <>
          <RibbonGroup label="Page Setup">
            <RibbonButton large icon={I("margins", 32)} label="Margins" menu={[
              { label: "Normal", icon: I("margins"), onClick: () => x.margins("normal") },
              { label: "Wide", icon: I("margins"), onClick: () => x.margins("wide") },
              { label: "Narrow", icon: I("margins"), onClick: () => x.margins("narrow") },
            ]} />
            <RibbonButton large icon={I("orientationPage", 32)} label="Orientation" menu={() => [
              { label: "Portrait", icon: I("portrait"), checked: x.ws.pageSetup.orientation !== "landscape", onClick: () => x.orientation("portrait") },
              { label: "Landscape", icon: I("landscape"), checked: x.ws.pageSetup.orientation === "landscape", onClick: () => x.orientation("landscape") },
            ]} />
            <RibbonButton large icon={I("size", 32)} label="Size" menu={() => [
              { label: "Letter  8.5\" × 11\"", checked: (x.ws.pageSetup.paperSize ?? 1) === 1, onClick: () => x.paperSize(1) },
              { label: "Legal  8.5\" × 14\"", checked: x.ws.pageSetup.paperSize === 5, onClick: () => x.paperSize(5) },
              { label: "A4  21 cm × 29.7 cm", checked: x.ws.pageSetup.paperSize === 9, onClick: () => x.paperSize(9) },
              { label: "A3  29.7 cm × 42 cm", checked: x.ws.pageSetup.paperSize === 8, onClick: () => x.paperSize(8) },
            ]} />
            <RibbonButton large icon={I("pdf", 32)} label="Export PDF" onClick={x.exportPdf} />
          </RibbonGroup>
          <RibbonGroup label="Sheet Options">
            <div className="ox-checkgrid">
              <span />
              <b>Gridlines</b>
              <b>Headings</b>
              <span>View</span>
              <input type="checkbox" checked={x.ws.view.showGridLines} onChange={x.toggleGridlines} aria-label="View gridlines" />
              <input type="checkbox" checked={x.ws.view.showHeaders !== false} onChange={x.toggleHeadings} aria-label="View headings" />
              <span>Print</span>
              <input type="checkbox" checked={!!x.ws.pageSetup.printGridlines} onChange={x.togglePrintGridlines} aria-label="Print gridlines" />
              <span />
            </div>
          </RibbonGroup>
        </>
      ),
    },
    {
      id: "formulas", label: "Formulas", content: (
        <>
          <RibbonGroup label="Function Library">
            <RibbonButton large icon={I("fx", 32)} label="Insert Function" onClick={() => x.insertFunction()} />
            <RibbonButton large split icon={I("autosum", 32)} label="AutoSum" onClick={() => x.autoSum("SUM")} menu={sumMenu} />
            {FN_CATEGORIES.filter((c) => c.name !== "Information").map(catButton)}
            <RibbonButton large icon={I("moreFns", 32)} label="More Functions" menu={() => fnMenu([...MORE_CATEGORIES, ...FN_CATEGORIES.filter((c) => c.name === "Information")])} />
          </RibbonGroup>
          <RibbonGroup label="Defined Names">
            <RibbonButton large icon={I("nameManager", 32)} label="Name Manager" onClick={x.nameManager} />
            <RibbonButton large icon={I("name", 32)} label="Define Name" onClick={x.defineName} />
          </RibbonGroup>
          <RibbonGroup label="Formula Auditing">
            <RibbonButton large icon={I("showFormulas", 32)} label="Show Formulas" pressed={x.showingFormulas} onClick={x.toggleShowFormulas} />
          </RibbonGroup>
          <RibbonGroup label="Calculation">
            <RibbonButton large icon={I("calcNow", 32)} label="Calculate Now" title="Calculate Now (F9)" onClick={x.calcNow} />
          </RibbonGroup>
        </>
      ),
    },
    {
      id: "data", label: "Data", content: (
        <>
          <RibbonGroup label="Queries & Connections">
            <RibbonButton large icon={I("calcNow", 32)} label="Refresh All" onClick={x.calcNow} />
          </RibbonGroup>
          <RibbonGroup label="Sort & Filter">
            <RibbonStack>
              <RibbonButton iconOnly icon={I("sortAZ")} label="Sort A to Z" onClick={() => x.sort(false)} />
              <RibbonButton iconOnly icon={I("sortZA")} label="Sort Z to A" onClick={() => x.sort(true)} />
            </RibbonStack>
          </RibbonGroup>
          <RibbonGroup label="Data Tools">
            <RibbonButton large icon={I("deleteCells", 32)} label="Remove Duplicates" onClick={x.removeDuplicates} />
          </RibbonGroup>
          <RibbonGroup label="Outline">
            <RibbonButton large icon={I("group", 32)} label="Group" onClick={() => x.group(true)} />
            <RibbonButton large icon={I("group", 32)} label="Ungroup" onClick={() => x.group(false)} />
            <RibbonStack>
              <RibbonButton icon={I("plus")} label="Show Detail" onClick={() => x.outlineDetail(true)} />
              <RibbonButton icon={I("minus")} label="Hide Detail" onClick={() => x.outlineDetail(false)} />
            </RibbonStack>
          </RibbonGroup>
        </>
      ),
    },
    {
      id: "review", label: "Review", content: (
        <>
          <RibbonGroup label="Proofing">
            <RibbonButton large icon={I("check", 32)} label="Spelling" onClick={x.spellCheck} />
            <RibbonButton large icon={I("stats", 32)} label="Workbook Statistics" onClick={x.workbookStats} />
          </RibbonGroup>
          <RibbonGroup label="Notes">
            <RibbonButton large icon={I("comment", 32)} label={x.hasNote ? "Edit Note" : "New Note"} onClick={x.editNote} />
            <RibbonButton large icon={I("delete", 32)} label="Delete Note" disabled={!x.hasNote} onClick={x.deleteNotes} />
          </RibbonGroup>
        </>
      ),
    },
    {
      id: "view", label: "View", content: (
        <>
          <RibbonGroup label="Workbook Views">
            <RibbonButton large icon={I("normalView", 32)} label="Normal" pressed onClick={() => {}} />
          </RibbonGroup>
          <RibbonGroup label="Show">
            <div className="ox-checks">
              <label><input type="checkbox" checked={x.formulaBarOn} onChange={x.toggleFormulaBar} /> Formula Bar</label>
              <label><input type="checkbox" checked={x.ws.view.showGridLines} onChange={x.toggleGridlines} /> Gridlines</label>
              <label><input type="checkbox" checked={x.ws.view.showHeaders !== false} onChange={x.toggleHeadings} /> Headings</label>
            </div>
          </RibbonGroup>
          <RibbonGroup label="Zoom">
            <RibbonButton large icon={I("zoom", 32)} label="Zoom" onClick={x.zoomDialog} />
            <RibbonButton large icon={I("zoom100", 32)} label="100%" onClick={() => x.setZoom(100)} />
            <RibbonButton large icon={I("zoomSel", 32)} label="Zoom to Selection" onClick={x.zoomToSelection} />
          </RibbonGroup>
          <RibbonGroup label="Window">
            <RibbonButton large icon={I("freeze", 32)} label="Freeze Panes" menu={() => freezeMenu} />
          </RibbonGroup>
          <RibbonGroup label="Macros">
            <RibbonButton large icon={I("macros", 32)} label="Macros" title="View Macros (Alt+F8)" onClick={x.macros} />
          </RibbonGroup>
        </>
      ),
    },
    {
      id: "dev", label: "Developer", content: (
        <RibbonGroup label="Code">
          <RibbonButton large icon={I("macros", 32)} label="Macros" title="Macros (Alt+F8)" onClick={x.macros} />
          {x.hasMacros && !x.macrosEnabled && <RibbonButton large icon={I("shield", 32)} label="Enable Macros" onClick={x.enableMacros} />}
          <RibbonButton large icon={I("shield", 32)} label="Macro Security" onClick={x.macroSecurity} />
        </RibbonGroup>
      ),
    },
    {
      id: "help", label: "Help", content: (
        <RibbonGroup label="Help">
          <RibbonButton large icon={I("keyboard", 32)} label="Keyboard Shortcuts" onClick={x.shortcuts} />
          <RibbonButton large icon={I("info", 32)} label="About Sheets" onClick={x.about} />
        </RibbonGroup>
      ),
    },
  ];
}

function cellStyleMenu(x: Actions): MenuEntry[] {
  const out: MenuEntry[] = [];
  let group = "";
  for (const s of CELL_STYLES) {
    if (s.group !== group) {
      if (group) out.push("separator");
      group = s.group;
    }
    out.push({
      label: s.name,
      icon: <span className="ox-stylechip" style={{ background: s.fill ? `#${s.fill}` : "#fff", color: s.color ? `#${s.color}` : undefined, fontWeight: s.bold ? 700 : undefined }}>Aa</span>,
      onClick: () => x.cellStyle(s.name),
    });
  }
  return out;
}

function formatMenu(x: Actions): MenuEntry[] {
  return [
    { label: "Row Height…", icon: I("rowHeight"), onClick: x.rowHeight },
    { label: "AutoFit Row Height", icon: I("autofit"), onClick: () => x.autofit("row") },
    { label: "Column Width…", icon: I("colWidth"), onClick: x.colWidth },
    { label: "AutoFit Column Width", icon: I("autofit"), onClick: () => x.autofit("col") },
    "separator",
    { label: "Hide & Unhide", icon: I("hide"), submenu: [
      { label: "Hide Rows", onClick: () => x.hide("row", true) },
      { label: "Hide Columns", onClick: () => x.hide("col", true) },
      { label: "Hide Sheet", onClick: x.hideSheet },
      "separator",
      { label: "Unhide Rows", onClick: () => x.hide("row", false) },
      { label: "Unhide Columns", onClick: () => x.hide("col", false) },
      { label: "Unhide Sheet…", onClick: x.unhideSheet },
    ] },
    "separator",
    { label: "Rename Sheet", icon: I("rename"), onClick: x.renameSheet },
    { label: "Tab Color", icon: I("tabColor"), submenu: [
      { label: "No Color", icon: I("borderNone"), onClick: () => x.tabColor(null) },
      "separator",
      ...x.swatches.filter((c) => c !== "FFFFFF").map((c) => ({ label: colorName(c), icon: <span className="ox-sw" style={{ background: `#${c}` }} />, onClick: () => x.tabColor(c) })),
    ] },
    "separator",
    { label: "Format Cells…", icon: I("formatCells"), shortcut: "Ctrl+1", onClick: () => x.formatCells() },
  ];
}

/** Right-click menu for cells, row headers and column headers. */
export function cellMenu(x: Actions, where: "cell" | "colHeader" | "rowHeader" | "corner"): MenuEntry[] {
  const axis = where === "colHeader" ? "col" : "row";
  const common: MenuEntry[] = [
    { label: "Cut", icon: I("cut"), shortcut: "Ctrl+X", onClick: () => x.copy(true) },
    { label: "Copy", icon: I("copy"), shortcut: "Ctrl+C", onClick: () => x.copy(false) },
    { label: "Paste", icon: I("paste"), shortcut: "Ctrl+V", onClick: x.paste },
    { label: "Paste Values", icon: I("comma"), onClick: x.pasteValues },
    "separator",
  ];
  if (where === "colHeader" || where === "rowHeader") {
    return [
      ...common,
      { label: "Insert", icon: I("insertCells"), onClick: () => x.insertDelete(axis, false) },
      { label: "Delete", icon: I("deleteCells"), onClick: () => x.insertDelete(axis, true) },
      { label: "Clear Contents", icon: I("clear"), onClick: () => x.clear("contents") },
      "separator",
      { label: "Format Cells…", icon: I("formatCells"), onClick: () => x.formatCells() },
      axis === "col" ? { label: "Column Width…", icon: I("colWidth"), onClick: x.colWidth } : { label: "Row Height…", icon: I("rowHeight"), onClick: x.rowHeight },
      { label: "Hide", icon: I("hide"), onClick: () => x.hide(axis, true) },
      { label: "Unhide", onClick: () => x.hide(axis, false) },
    ];
  }
  return [
    ...common,
    { label: "Insert…", icon: I("insertCells"), shortcut: "Ctrl+Shift++", onClick: () => x.insertCells(false) },
    { label: "Delete…", icon: I("deleteCells"), shortcut: "Ctrl+-", onClick: () => x.insertCells(true) },
    { label: "Clear Contents", icon: I("clear"), onClick: () => x.clear("contents") },
    "separator",
    { label: "Sort", icon: I("sortFilter"), submenu: [
      { label: "Sort A to Z", icon: I("sortAZ"), onClick: () => x.sort(false) },
      { label: "Sort Z to A", icon: I("sortZA"), onClick: () => x.sort(true) },
    ] },
    "separator",
    { label: x.hasNote ? "Edit Note" : "New Note", icon: I("comment"), shortcut: "Shift+F2", onClick: x.editNote },
    ...(x.hasNote ? [{ label: "Delete Note", icon: I("delete"), onClick: x.deleteNotes }] : []),
    "separator",
    { label: "Format Cells…", icon: I("formatCells"), shortcut: "Ctrl+1", onClick: () => x.formatCells() },
    { label: "Define Name…", icon: I("name"), shortcut: "Ctrl+F3", onClick: x.defineName },
    { label: "Insert Function…", icon: I("fx"), shortcut: "Shift+F3", onClick: () => x.insertFunction() },
  ];
}

/** Right-click menu for sheet tabs. */
export function tabMenu(x: Actions): MenuEntry[] {
  return [
    { label: "Insert Sheet", icon: I("newSheet"), onClick: x.addSheet },
    { label: "Delete", icon: I("deleteCells"), onClick: x.deleteSheet },
    { label: "Rename", icon: I("rename"), onClick: x.renameSheet },
    { label: "Tab Color", icon: I("tabColor"), submenu: [
      { label: "No Color", icon: I("borderNone"), onClick: () => x.tabColor(null) },
      "separator",
      ...x.swatches.filter((c) => c !== "FFFFFF").map((c) => ({ label: colorName(c), icon: <span className="ox-sw" style={{ background: `#${c}` }} />, onClick: () => x.tabColor(c) })),
    ] },
    "separator",
    { label: "Hide", icon: I("hide"), onClick: x.hideSheet },
    { label: "Unhide…", onClick: x.unhideSheet },
  ];
}

/** Everything the title-bar search box can find. */
export function commandList(x: Actions): CommandDef[] {
  const c = (label: string, run: () => void, icon?: string, keywords?: string): CommandDef => ({ label, run, icon: icon ? iconName(icon) : undefined, keywords });
  const list: CommandDef[] = [
    c("New workbook", x.newBook, "newDoc"), c("Open", x.open, "open"), c("Save", () => x.save(), "save"), c("Save As", () => x.save(true), "saveAs"),
    c("Export to PDF", x.exportPdf, "pdf", "print"), c("Undo", x.undo, "undo"), c("Redo", x.redo, "redo"),
    c("Cut", () => x.copy(true), "cut"), c("Copy", () => x.copy(false), "copy"), c("Paste", x.paste, "paste"), c("Paste Values", x.pasteValues, "paste"),
    c("Bold", () => x.toggleFont("bold"), "bold"), c("Italic", () => x.toggleFont("italic"), "italic"), c("Underline", () => x.toggleUnderline(), "underline"),
    c("Strikethrough", () => x.toggleFont("strike"), "strike"),
    c("Increase Font Size", () => x.growFont(1), "growFont"), c("Decrease Font Size", () => x.growFont(-1), "shrinkFont"),
    c("All Borders", () => x.setBorders("all"), "borderAll"), c("Outside Borders", () => x.setBorders("outline"), "borderOutline"), c("No Border", () => x.setBorders("none"), "borderNone"),
    c("Fill Color: Yellow", () => x.setFill("FFFF00"), "fill", "highlight background"), c("No Fill", () => x.setFill(null), "fill", "background"),
    c("Align Left", () => x.setAlign("left"), "alignLeft"), c("Center", () => x.setAlign("center"), "alignCenter"), c("Align Right", () => x.setAlign("right"), "alignRight"),
    c("Top Align", () => x.setVAlign("top"), "alignTop"), c("Middle Align", () => x.setVAlign("center"), "alignMiddle"), c("Bottom Align", () => x.setVAlign("bottom"), "alignBottom"),
    c("Wrap Text", x.toggleWrap, "wrap"), c("Merge & Center", () => x.merge("center"), "merge"), c("Unmerge Cells", () => x.merge("unmerge"), "merge"),
    c("Increase Indent", () => x.indent(1), "indentInc"), c("Decrease Indent", () => x.indent(-1), "indentDec"),
    c("Percent Style", () => x.setNumFmt("0%"), "percent"), c("Comma Style", () => x.setNumFmt('_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'), "comma"),
    c("Increase Decimal", () => x.decimals(1), "decInc"), c("Decrease Decimal", () => x.decimals(-1), "decDec"), c("Format Cells", () => x.formatCells(), "formatCells", "number font alignment border"),
    ...x.numberFormats.map((f) => c(`Number Format: ${f.label}`, () => x.setNumFmt(f.fmt), "currency")),
    ...CELL_STYLES.map((s) => c(`Cell Style: ${s.name}`, () => x.cellStyle(s.name), "cellStyles")),
    c("Insert Rows", () => x.insertDelete("row", false), "insertCells"), c("Insert Columns", () => x.insertDelete("col", false), "insertCells"),
    c("Delete Rows", () => x.insertDelete("row", true), "deleteCells"), c("Delete Columns", () => x.insertDelete("col", true), "deleteCells"),
    c("Insert Sheet", x.addSheet, "newSheet", "new tab worksheet"), c("Delete Sheet", x.deleteSheet, "deleteCells", "worksheet tab"), c("Rename Sheet", x.renameSheet, "rename", "tab"),
    c("Hide Sheet", x.hideSheet, "hide"), c("Unhide Sheet", x.unhideSheet, "hide"),
    c("Row Height", x.rowHeight, "rowHeight"), c("Column Width", x.colWidth, "colWidth"), c("AutoFit Column Width", () => x.autofit("col"), "autofit"), c("AutoFit Row Height", () => x.autofit("row"), "autofit"),
    c("Hide Rows", () => x.hide("row", true), "hide"), c("Hide Columns", () => x.hide("col", true), "hide"), c("Unhide Rows", () => x.hide("row", false), "hide"), c("Unhide Columns", () => x.hide("col", false), "hide"),
    c("AutoSum", () => x.autoSum("SUM"), "autosum", "sum total"), c("Average", () => x.autoSum("AVERAGE"), "autosum"), c("Count Numbers", () => x.autoSum("COUNT"), "autosum"),
    c("Max", () => x.autoSum("MAX"), "autosum"), c("Min", () => x.autoSum("MIN"), "autosum"),
    c("Fill Down", () => x.fill("down"), "fillDown"), c("Fill Right", () => x.fill("right"), "fillDown"),
    c("Clear All", () => x.clear("all"), "clear"), c("Clear Formats", () => x.clear("formats"), "clear"), c("Clear Contents", () => x.clear("contents"), "clear", "delete"),
    c("Sort A to Z", () => x.sort(false), "sortAZ", "ascending"), c("Sort Z to A", () => x.sort(true), "sortZA", "descending"), c("Remove Duplicates", x.removeDuplicates, "deleteCells"),
    c("Find", () => x.find(false), "find", "search"), c("Replace", () => x.find(true), "replace"), c("Go To", x.goTo, "goto", "jump cell reference"),
    c("Insert Function", () => x.insertFunction(), "fx", "formula"), c("Calculate Now", x.calcNow, "calcNow", "recalculate refresh"),
    c("Show Formulas", x.toggleShowFormulas, "showFormulas"), c("Name Manager", x.nameManager, "nameManager", "defined names range"),
    c("Insert Today's Date", () => x.insertNow("date"), "date"), c("Insert Current Time", () => x.insertNow("time"), "recent"),
    c("Orientation: Portrait", () => x.orientation("portrait"), "portrait", "page"), c("Orientation: Landscape", () => x.orientation("landscape"), "landscape", "page"),
    c("Margins: Normal", () => x.margins("normal"), "margins"), c("Margins: Wide", () => x.margins("wide"), "margins"), c("Margins: Narrow", () => x.margins("narrow"), "margins"),
    c("Print Gridlines", x.togglePrintGridlines, "gridlines"), c("Workbook Statistics", x.workbookStats, "stats", "count"),
    c("Gridlines", x.toggleGridlines, "gridlines", "show hide"), c("Headings", x.toggleHeadings, "headings", "show hide"), c("Formula Bar", x.toggleFormulaBar, "formulaBar", "show hide"),
    c("Zoom", x.zoomDialog, "zoom"), c("Zoom 100%", () => x.setZoom(100), "zoom100"), c("Zoom to Selection", x.zoomToSelection, "zoomSel"),
    c("Freeze Panes", () => x.freeze("panes"), "freeze"), c("Freeze Top Row", () => x.freeze("top"), "freezeTop"), c("Freeze First Column", () => x.freeze("first"), "freezeFirst"),
    c("Unfreeze Panes", () => x.freeze("none"), "freeze"),
    c("Macros", x.macros, "macros", "vba run"), c("Macro Security", x.macroSecurity, "shield", "trust enable"),
    c("Keyboard Shortcuts", x.shortcuts, "keyboard", "help"), c("About Sheets", x.about, "info", "version license"),
  ];
  for (const cat of [...FN_CATEGORIES, ...MORE_CATEGORIES]) for (const f of cat.fns) list.push(c(`${f} function`, () => x.insertFunction(f), "fx", cat.name));
  return list;
}

