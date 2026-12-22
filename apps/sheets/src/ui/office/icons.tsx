/**
 * Line icons for the Office-style chrome. Drawn for this project (24×24 grid,
 * stroke = currentColor, accents use the app colour) — not Microsoft artwork.
 */
import type { ReactNode } from "react";

const A = "var(--accent)";
const BLUE = "#2f6fbf";
const RED = "#c4314b";
const AMBER = "#d89a1a";

const s = (d: string, extra?: ReactNode) => (
  <>
    <path d={d} />
    {extra}
  </>
);

const ICONS: Record<string, ReactNode> = {
  paste: s("M8 4h8v3H8zM6 6H4.5v15h8M16 6h1.5v3", <rect x="11" y="10" width="9" height="11" rx="1" fill="#fff" stroke={A} />),
  cut: s("M7 4l10 11M17 4 7 15", <><circle cx="6.5" cy="18" r="2.5" /><circle cx="17.5" cy="18" r="2.5" /></>),
  copy: s("M8 8h11v13H8zM5 16V3h11"),
  painter: s("M5 4h12v5H5zM17 6.5h2v5h-8v3", <rect x="9.5" y="14.5" width="3" height="7" rx="1" fill={AMBER} stroke="none" />),
  bold: <text x="12" y="18" textAnchor="middle" fontSize="16" fontWeight="700" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">B</text>,
  italic: <text x="12" y="18" textAnchor="middle" fontSize="16" fontStyle="italic" fill="currentColor" stroke="none" fontFamily="Georgia, serif">I</text>,
  underline: <><text x="12" y="16" textAnchor="middle" fontSize="15" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">U</text><path d="M6 20h12" /></>,
  strike: <><text x="12" y="17.5" textAnchor="middle" fontSize="15" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">S</text><path d="M5 12h14" /></>,
  borderAll: s("M4 4h16v16H4zM12 4v16M4 12h16"),
  borderOutline: s("M4 4h16v16H4z", <path d="M12 6v12M6 12h12" strokeDasharray="1 2" />),
  borderNone: <path d="M4 4h16v16H4zM12 4v16M4 12h16" strokeDasharray="1 2" />,
  borderBottom: <><path d="M4 4h16v16M4 4v16M12 4v16M4 12h16" strokeDasharray="1 2" /><path d="M3 20h18" strokeWidth="2.2" /></>,
  borderThickBottom: <><path d="M4 4h16v16M4 4v16" strokeDasharray="1 2" /><path d="M3 19.5h18" strokeWidth="3" /></>,
  fill: <><path d="M5 11 11 5l7 7-6 6z" /><path d="M18 14s2 2.5 2 3.5a2 2 0 0 1-4 0c0-1 2-3.5 2-3.5z" /><rect x="3" y="20" width="18" height="3" fill="var(--fill-swatch, #ffe600)" stroke="none" /></>,
  fontColor: <><path d="M7 16 12 4l5 12M9 11.5h6" /><rect x="3" y="19" width="18" height="3.5" fill="var(--font-swatch, #d13438)" stroke="none" /></>,
  growFont: <><text x="9" y="18" textAnchor="middle" fontSize="15" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">A</text><path d="M17 8l2.5-3L22 8" /></>,
  shrinkFont: <><text x="9" y="18" textAnchor="middle" fontSize="12" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">A</text><path d="M17 5l2.5 3L22 5" /></>,
  alignTop: s("M4 4h16M8 8h8M8 11h8M8 14h8", undefined),
  alignMiddle: s("M4 12h16M8 8h8M8 16h8"),
  alignBottom: s("M4 20h16M8 10h8M8 13h8M8 16h8"),
  alignLeft: s("M4 5h16M4 9h10M4 13h16M4 17h10"),
  alignCenter: s("M4 5h16M7 9h10M4 13h16M7 17h10"),
  alignRight: s("M4 5h16M10 9h10M4 13h16M10 17h10"),
  indentDec: s("M4 5h16M11 9h9M11 13h9M4 17h16M8 9l-3 2 3 2"),
  indentInc: s("M4 5h16M11 9h9M11 13h9M4 17h16M5 9l3 2-3 2"),
  orientation: <><text x="10" y="16" fontSize="10" transform="rotate(-45 12 12)" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">ab</text><path d="M15 19l4-4M19 19v-4h-4" /></>,
  wrap: s("M4 6h16M4 12h13a3 3 0 0 1 0 6h-5M14 15.5 11.5 18l2.5 2.5M4 18h4"),
  merge: <><path d="M3 6h18v12H3z" /><path d="M6 12h12M9 9.5 6 12l3 2.5M15 9.5l3 2.5-3 2.5" stroke={A} /></>,
  currency: <><rect x="3" y="7" width="18" height="10" rx="1" /><text x="12" y="15.5" textAnchor="middle" fontSize="9" fill={A} stroke="none" fontFamily="Segoe UI, Arial" fontWeight="700">$</text></>,
  percent: s("M6 18 18 6", <><circle cx="7" cy="7" r="2.2" /><circle cx="17" cy="17" r="2.2" /></>),
  comma: <text x="12" y="17" textAnchor="middle" fontSize="18" fontWeight="700" fill="currentColor" stroke="none" fontFamily="Georgia, serif">,</text>,
  decInc: <><text x="1" y="11" fontSize="8" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">.0</text><text x="9" y="21" fontSize="8" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">.00</text><path d="M18 7H8M10 5 8 7l2 2" stroke={BLUE} /></>,
  decDec: <><text x="1" y="11" fontSize="8" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">.00</text><text x="12" y="21" fontSize="8" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">.0</text><path d="M12 15h9M19 13l2 2-2 2" stroke={BLUE} /></>,
  condFormat: <><path d="M3 4h18v16H3zM3 9.3h18M3 14.6h18M10 4v16" /><rect x="11" y="5.5" width="8" height="2.5" fill={RED} stroke="none" /><rect x="11" y="10.8" width="5" height="2.5" fill={AMBER} stroke="none" /><rect x="11" y="16" width="3" height="2.5" fill={A} stroke="none" /></>,
  table: <><path d="M3 4h18v16H3zM3 9h18M3 14h18M9 4v16M15 4v16" /><rect x="3" y="4" width="18" height="5" fill={BLUE} opacity=".35" stroke="none" /></>,
  cellStyles: <><rect x="3" y="5" width="8" height="6" fill={A} opacity=".45" /><rect x="13" y="5" width="8" height="6" fill={AMBER} opacity=".45" /><rect x="3" y="13" width="8" height="6" /><rect x="13" y="13" width="8" height="6" fill={BLUE} opacity=".35" /></>,
  insertCells: <><path d="M3 4h12v12H3zM3 10h12M9 4v12" /><path d="M18 14v8M14 18h8" stroke={A} strokeWidth="2" /></>,
  deleteCells: <><path d="M3 4h12v12H3zM3 10h12M9 4v12" /><path d="m15 15 6 6M21 15l-6 6" stroke={RED} strokeWidth="2" /></>,
  formatCells: <><path d="M3 4h12v12H3zM3 10h12M9 4v12" /><path d="M16 21l5-5-2-2-5 5v2z" stroke={BLUE} /></>,
  autosum: s("M18 5H6l6 7-6 7h12"),
  fillDown: <><path d="M4 3h16v18H4z" /><path d="M12 7v9M8.5 12.5 12 16l3.5-3.5" stroke={BLUE} /></>,
  clear: <><path d="M14 4l6 6-9 9H7l-3-3z" /><path d="M9.5 8.5l6 6" /><path d="M11 21h10" /></>,
  sortFilter: <><text x="2" y="10" fontSize="8" fill={BLUE} stroke="none" fontFamily="Segoe UI, Arial">A</text><text x="2" y="21" fontSize="8" fill={BLUE} stroke="none" fontFamily="Segoe UI, Arial">Z</text><path d="M10 4v15M7.5 16.5 10 19l2.5-2.5" /><path d="M13 5h9l-3.5 5v6l-2-1v-5z" /></>,
  sortAZ: <><text x="2" y="10" fontSize="8" fill={BLUE} stroke="none" fontFamily="Segoe UI, Arial">A</text><text x="2" y="21" fontSize="8" fill={BLUE} stroke="none" fontFamily="Segoe UI, Arial">Z</text><path d="M15 4v15M12.5 16.5 15 19l2.5-2.5" /></>,
  sortZA: <><text x="2" y="10" fontSize="8" fill={BLUE} stroke="none" fontFamily="Segoe UI, Arial">Z</text><text x="2" y="21" fontSize="8" fill={BLUE} stroke="none" fontFamily="Segoe UI, Arial">A</text><path d="M15 4v15M12.5 16.5 15 19l2.5-2.5" /></>,
  sortCustom: <><path d="M3 5h10M3 10h7M3 15h4" /><path d="M17 4v15M14.5 16.5 17 19l2.5-2.5" /></>,
  filter: s("M3 5h18l-7 8v7l-4-2v-5z"),
  find: <><circle cx="10" cy="10" r="6" /><path d="M14.5 14.5 21 21" strokeWidth="2" /></>,
  replace: <><path d="M4 8h11l-3-3M20 16H9l3 3" /></>,
  goto: <><path d="M4 12h12M12 7l5 5-5 5M20 4v16" /></>,
  save: <><path d="M4 4h13l3 3v13H4z" /><path d="M8 4v5h8V4M7 20v-6h10v6" /></>,
  saveAs: <><path d="M4 4h13l3 3v6M4 4v16h8" /><path d="M8 4v5h8V4" /><path d="M14 21v-2l5-5 2 2-5 5z" stroke={BLUE} /></>,
  undo: s("M9 14 4 9l5-5M4 9h10a6 6 0 0 1 0 12h-3"),
  redo: s("M15 14l5-5-5-5M20 9H10a6 6 0 0 0 0 12h3"),
  search: <><circle cx="10.5" cy="10.5" r="6" /><path d="m15 15 5.5 5.5" /></>,
  fx: <text x="12" y="17" textAnchor="middle" fontSize="15" fontStyle="italic" fill="currentColor" stroke="none" fontFamily="Georgia, 'Times New Roman', serif">fx</text>,
  freeze: <><path d="M3 4h18v16H3zM3 9h18M9 4v16" /><path d="M3 9h18M9 4v16" stroke={BLUE} strokeWidth="2" /></>,
  freezeTop: <><path d="M3 4h18v16H3z" /><path d="M3 9h18" stroke={BLUE} strokeWidth="2" /></>,
  freezeFirst: <><path d="M3 4h18v16H3z" /><path d="M9 4v16" stroke={BLUE} strokeWidth="2" /></>,
  gridlines: s("M3 4h18v16H3zM3 9.3h18M3 14.6h18M9 4v16M15 4v16"),
  headings: <><path d="M3 4h18v16H3zM3 8h18M7 4v16" /><text x="14" y="7.3" fontSize="4" textAnchor="middle" fill="currentColor" stroke="none">A</text></>,
  formulaBar: <><rect x="3" y="7" width="18" height="10" rx="1" /><text x="7.5" y="14.5" textAnchor="middle" fontSize="7" fontStyle="italic" fill="currentColor" stroke="none" fontFamily="Georgia, serif">fx</text><path d="M11 7v10" /></>,
  zoom: <><circle cx="10.5" cy="10.5" r="6" /><path d="m15 15 5.5 5.5M8 10.5h5M10.5 8v5" /></>,
  zoom100: <text x="12" y="15" textAnchor="middle" fontSize="9" fontWeight="700" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">100</text>,
  zoomSel: <><path d="M3 4h12v10H3z" strokeDasharray="2 1.5" /><circle cx="15" cy="15" r="4" /><path d="m18 18 3 3" /></>,
  macros: <><rect x="3" y="4" width="18" height="16" rx="1" /><path d="M10 9v6l5-3z" fill={A} stroke={A} /></>,
  record: <><rect x="3" y="4" width="18" height="16" rx="1" /><circle cx="12" cy="12" r="3" fill={RED} stroke="none" /></>,
  vba: <><rect x="3" y="4" width="18" height="16" rx="1" /><path d="M9 9l-3 3 3 3M15 9l3 3-3 3" stroke={A} /></>,
  shield: <><path d="M12 3 4 6v6c0 5 4 8 8 9 4-1 8-4 8-9V6z" /><path d="m8.5 12 2.5 2.5L16 9.5" stroke={A} /></>,
  sheet: <><path d="M5 3h10l4 4v14H5z" /><path d="M8 11h8M8 14h8M8 17h8M11 11v6" stroke={A} /></>,
  newSheet: <><path d="M5 3h10l4 4v14H5z" /><path d="M12 10v7M8.5 13.5h7" stroke={A} strokeWidth="2" /></>,
  rows: <><path d="M3 5h18v14H3zM3 12h18" /><path d="M12 8.5v0" /></>,
  cols: <><path d="M3 5h18v14H3zM12 5v14" /></>,
  rowHeight: <><path d="M3 8h13M3 16h13" /><path d="M20 4v16M18 6l2-2 2 2M18 18l2 2 2-2" /></>,
  colWidth: <><path d="M8 3v13M16 3v13" /><path d="M4 20h16M6 18l-2 2 2 2M18 18l2 2-2 2" /></>,
  autofit: <><path d="M8 3v18M16 3v18" /><path d="M10 12h4M11 10l-1.5 2 1.5 2M13 10l1.5 2-1.5 2" stroke={A} /></>,
  hide: <><path d="M2 12s4-6 10-6 10 6 10 6-4 6-10 6S2 12 2 12z" /><path d="M4 20 20 4" /></>,
  rename: <><path d="M3 8h18v8H3z" /><path d="M7 10v4M15 6v12M13 6h4M13 18h4" /></>,
  tabColor: <><path d="M3 18h18" /><path d="M5 16V8h8l2 2v6" /><rect x="3" y="19" width="18" height="3" fill={A} stroke="none" /></>,
  orientationPage: <><path d="M5 3h9v13H5z" /><path d="M10 11h11v9H10z" stroke={A} /></>,
  portrait: <path d="M7 3h10v18H7z" />,
  landscape: <path d="M3 7h18v10H3z" />,
  margins: <><path d="M5 3h14v18H5z" /><path d="M5 7h14M5 17h14M9 3v18M15 3v18" strokeDasharray="1 1.5" /></>,
  size: <><path d="M6 3h12v18H6z" /><path d="M9 7h6M9 10h6" /></>,
  print: <><path d="M7 9V3h10v6M7 17H4v-8h16v8h-3" /><path d="M7 14h10v7H7z" /></>,
  pdf: <><path d="M5 3h10l4 4v14H5z" /><text x="12" y="17" textAnchor="middle" fontSize="6" fontWeight="700" fill={RED} stroke="none" fontFamily="Segoe UI, Arial">PDF</text></>,
  calcNow: <><rect x="5" y="3" width="14" height="18" rx="1.5" /><path d="M8 6h8v3H8z" /><path d="M8.5 13h1M12 13h0M15.5 13h0M8.5 17h0M12 17h0M15.5 17h0" strokeWidth="2" strokeLinecap="round" /></>,
  calcOptions: <><rect x="5" y="3" width="14" height="18" rx="1.5" /><path d="M8 6h8v3H8z" /><circle cx="15" cy="16" r="3" stroke={A} /></>,
  showFormulas: <><path d="M3 5h18v14H3z" /><text x="12" y="15.5" textAnchor="middle" fontSize="8" fontStyle="italic" fill={A} stroke="none" fontFamily="Georgia, serif">fx</text></>,
  nameManager: <><path d="M3 5h18v14H3zM3 10h18" /><text x="6" y="9" fontSize="4.5" fill="currentColor" stroke="none">Name</text></>,
  traceArrows: <><circle cx="6" cy="6" r="2" /><circle cx="18" cy="18" r="2" /><path d="M7.5 7.5 16 16M16 12v4h-4" stroke={BLUE} /></>,
  financial: <text x="12" y="17" textAnchor="middle" fontSize="15" fontWeight="600" fill={A} stroke="none" fontFamily="Segoe UI, Arial">$</text>,
  logical: <text x="12" y="17" textAnchor="middle" fontSize="15" fontWeight="600" fill={BLUE} stroke="none" fontFamily="Segoe UI, Arial">?</text>,
  textFn: <text x="12" y="17" textAnchor="middle" fontSize="15" fontWeight="600" fill="currentColor" stroke="none" fontFamily="Segoe UI, Arial">A</text>,
  date: <><rect x="3" y="5" width="18" height="16" rx="1" /><path d="M3 10h18M8 3v4M16 3v4" /><circle cx="12" cy="15" r="1.4" fill={RED} stroke="none" /></>,
  lookup: <><path d="M3 4h12v14H3zM3 9h12M9 4v14" /><circle cx="16" cy="15" r="3.5" stroke={BLUE} /><path d="m18.5 17.5 3 3" stroke={BLUE} /></>,
  math: <text x="12" y="17" textAnchor="middle" fontSize="15" fontWeight="600" fill={BLUE} stroke="none" fontFamily="Georgia, serif">θ</text>,
  moreFns: <><path d="M5 5h14v14H5z" /><path d="M8.5 12h0M12 12h0M15.5 12h0" strokeWidth="2.4" strokeLinecap="round" /></>,
  recent: <><circle cx="12" cy="12" r="8.5" /><path d="M12 7v5l3.5 2" /></>,
  stats: <><path d="M4 20V10M10 20V4M16 20v-7M2 20h20" /></>,
  help: <><circle cx="12" cy="12" r="9" /><path d="M9.5 9.5a2.5 2.5 0 1 1 3.5 2.3c-.7.3-1 .9-1 1.7v.5" /><path d="M12 17.5h0" strokeWidth="2.2" strokeLinecap="round" /></>,
  keyboard: <><rect x="2" y="6" width="20" height="12" rx="1.5" /><path d="M6 10h0M9 10h0M12 10h0M15 10h0M18 10h0M7 14h10" strokeWidth="1.8" strokeLinecap="round" /></>,
  info: <><circle cx="12" cy="12" r="9" /><path d="M12 11v6M12 7.5h0" strokeWidth="1.8" strokeLinecap="round" /></>,
  home: s("M3 11 12 3l9 8M5 9.5V21h5v-6h4v6h5V9.5"),
  newDoc: <><path d="M5 3h10l4 4v14H5z" /><path d="M15 3v4h4" /></>,
  open: <><path d="M3 6h7l2 2h9v11H3z" /><path d="M3 19 6 11h17l-3 8" /></>,
  close: s("M6 6l12 12M18 6 6 18"),
  options: <><circle cx="12" cy="12" r="3" /><path d="M12 2v3M12 19v3M2 12h3M19 12h3M4.9 4.9l2.1 2.1M17 17l2.1 2.1M4.9 19.1 7 17M17 7l2.1-2.1" /></>,
  comment: <path d="M4 5h16v11H9l-5 4z" />,
  lock: <><rect x="5" y="10" width="14" height="11" rx="1" /><path d="M8 10V7a4 4 0 0 1 8 0v3" /></>,
  check: s("m5 12 5 5L20 7"),
  chevronDown: s("m6 9 6 6 6-6"),
  chevronUp: s("m6 15 6-6 6 6"),
  chevronLeft: s("m15 6-6 6 6 6"),
  chevronRight: s("m9 6 6 6-6 6"),
  caretRight: <path d="M9 6l7 6-7 6z" fill="currentColor" />,
  plus: s("M12 5v14M5 12h14"),
  minus: s("M5 12h14"),
  more: <path d="M6 12h0M12 12h0M18 12h0" strokeWidth="2.6" strokeLinecap="round" />,
  winMin: s("M6 12h12"),
  winMax: <rect x="6" y="6" width="12" height="12" />,
  winRestore: <><path d="M6 9h9v9H6z" /><path d="M9 9V6h9v9h-3" /></>,
  normalView: s("M3 4h18v16H3zM3 9.3h18M3 14.6h18M9 4v16M15 4v16"),
  pageLayoutView: <><path d="M3 3h18v18H3z" /><path d="M6 6h12v12H6z" /></>,
  pageBreakView: <><path d="M3 3h18v18H3z" /><path d="M12 3v18M3 12h18" stroke={BLUE} strokeDasharray="2 1.5" /></>,
  share: s("M12 15V3M8 7l4-4 4 4M5 12v8h14v-8"),
  menu: s("M4 6h16M4 12h16M4 18h16"),
  keyboardHide: <><rect x="2" y="4" width="20" height="10" rx="1.5" /><path d="m9 18 3 3 3-3" /></>,
  edit: <path d="M4 20h4l11-11-4-4L4 16z" />,
  check2: s("M5 12l5 5L20 7"),
  cross: s("M6 6l12 12M18 6 6 18"),
};

export type IconName = keyof typeof ICONS;

export function Icon({ name, size = 16, className }: { name: string; size?: number; className?: string }) {
  const body = ICONS[name];
  if (!body) return <span className={className} style={{ width: size, height: size, display: "inline-block" }} />;
  return (
    <svg
      className={"ox-svg" + (className ? " " + className : "")}
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={size >= 28 ? 1.3 : 1.6}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      {body}
    </svg>
  );
}

export const hasIcon = (name: string) => name in ICONS;
