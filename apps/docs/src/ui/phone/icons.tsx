/** Small line icons for the phone UI (our own set, 24px grid, currentColor). */
import type { ReactNode } from "react";

const S = (d: ReactNode, vb = "0 0 24 24") => (
  <svg viewBox={vb} width="24" height="24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
    {d}
  </svg>
);
const T = (text: string, style: React.CSSProperties = {}) => (
  <span className="ic-text" style={style} aria-hidden="true">{text}</span>
);

export const Icon = {
  calendar: S(<><rect x="4" y="5" width="16" height="15" rx="1.5" /><path d="M4 10h16M8 3v4M16 3v4" /></>),
  margins: S(<><rect x="5" y="3" width="14" height="18" /><path d="M8 3v18M16 3v18M5 6h14M5 18h14" strokeDasharray="1.5 1.5" /></>),
  orientation: S(<><rect x="4" y="3" width="10" height="14" /><rect x="10" y="12" width="11" height="8" /></>),
  pageSize: S(<><path d="M6 3h9l4 4v14H6z" /><path d="M15 3v4h4" /><path d="M9 12h7M9 16h7" /></>),
  columns: S(<><rect x="3" y="4" width="18" height="16" /><path d="M12 4v16M6 8h3M6 11h3M6 14h3M15 8h3M15 11h3M15 14h3" /></>),
  menu: S(<path d="M4 6h16M4 12h16M4 18h16" />),
  back: S(<path d="M15 5l-7 7 7 7" />),
  undo: S(<path d="M9 14L4 9l5-5M4 9h10a6 6 0 010 12h-3" />),
  redo: S(<path d="M15 14l5-5-5-5M20 9H10a6 6 0 000 12h3" />),
  save: S(<><path d="M5 4h11l3 3v13H5z" /><path d="M8 4v5h7V4M8 20v-6h8v6" /></>),
  chevronUp: S(<path d="M6 15l6-6 6 6" />),
  chevronDown: S(<path d="M6 9l6 6 6-6" />),
  bold: T("B", { fontWeight: 800 }),
  italic: T("I", { fontStyle: "italic", fontFamily: "Georgia, serif" }),
  underline: T("U", { textDecoration: "underline" }),
  strike: T("S", { textDecoration: "line-through" }),
  sup: T("x²"),
  sub: T("x₂"),
  bullets: S(<><circle cx="5" cy="7" r="1.2" fill="currentColor" /><circle cx="5" cy="12" r="1.2" fill="currentColor" /><circle cx="5" cy="17" r="1.2" fill="currentColor" /><path d="M9 7h11M9 12h11M9 17h11" /></>),
  numbering: S(<><path d="M9 7h11M9 12h11M9 17h11" /><text x="2.5" y="9" fontSize="6" fill="currentColor" stroke="none">1</text><text x="2.5" y="14" fontSize="6" fill="currentColor" stroke="none">2</text><text x="2.5" y="19" fontSize="6" fill="currentColor" stroke="none">3</text></>),
  outdent: S(<path d="M11 6h9M11 12h9M11 18h9M7 9l-3 3 3 3" />),
  indent: S(<path d="M11 6h9M11 12h9M11 18h9M4 9l3 3-3 3" />),
  alignLeft: S(<path d="M4 6h16M4 10h10M4 14h16M4 18h10" />),
  alignCenter: S(<path d="M4 6h16M7 10h10M4 14h16M7 18h10" />),
  alignRight: S(<path d="M4 6h16M10 10h10M4 14h16M10 18h10" />),
  justify: S(<path d="M4 6h16M4 10h16M4 14h16M4 18h16" />),
  table: S(<><rect x="4" y="5" width="16" height="14" rx="1" /><path d="M4 10h16M4 15h16M10 5v14M15 5v14" /></>),
  rowAdd: S(<><rect x="4" y="5" width="16" height="8" rx="1" /><path d="M12 16v5M9.5 18.5h5" /></>),
  colAdd: S(<><rect x="4" y="4" width="8" height="16" rx="1" /><path d="M15.5 12h5M18 9.5v5" /></>),
  rowDel: S(<><rect x="4" y="5" width="16" height="8" rx="1" /><path d="M9.5 18.5h5" /></>),
  colDel: S(<><rect x="4" y="4" width="8" height="16" rx="1" /><path d="M15.5 12h5" /></>),
  pageBreak: S(<><path d="M6 3v6h12V3M6 21v-6h12v6" /><path d="M3 12h3M9 12h2M13 12h2M18 12h3" /></>),
  lineBreak: S(<path d="M20 5v6a3 3 0 01-3 3H6M9 10l-4 4 4 4" />),
  color: S(<><path d="M7 16l5-12 5 12M9 12h6" /><path d="M4 20h16" strokeWidth="3" stroke="var(--ic-color, #c00000)" /></>),
  highlight: S(<><path d="M14 4l6 6-8 8H6v-6z" /><path d="M4 21h16" strokeWidth="3" stroke="#ffd400" /></>),
  read: S(<><path d="M3 5h7a2 2 0 012 2v12a2 2 0 00-2-2H3zM21 5h-7a2 2 0 00-2 2v12a2 2 0 012-2h7z" /></>),
  edit: S(<path d="M4 20h4L19 9l-4-4L4 16zM14 6l4 4" />),
  newDoc: S(<><path d="M6 3h8l4 4v14H6z" /><path d="M14 3v4h4M12 11v6M9 14h6" /></>),
  open: S(<path d="M3 7h6l2 2h10v10H3zM3 7V5h6l2 2" />),
  saveAs: S(<><path d="M5 4h11l3 3v6M5 4v16h7" /><path d="M8 4v5h7V4M16 21l5-5-2-2-5 5v2z" /></>),
  recent: S(<><circle cx="12" cy="12" r="8" /><path d="M12 8v4l3 2" /></>),
  more: S(<><circle cx="6" cy="12" r="1.3" fill="currentColor" /><circle cx="12" cy="12" r="1.3" fill="currentColor" /><circle cx="18" cy="12" r="1.3" fill="currentColor" /></>),
  pages: S(<><rect x="3" y="3" width="8" height="11" rx="1" /><rect x="13" y="3" width="8" height="11" rx="1" /><path d="M5 17h14M5 20h10" /></>),
  search: S(<><circle cx="10.5" cy="10.5" r="6" /><path d="M15 15l5 5" /></>),
  link: S(<><path d="M10 14a4 4 0 005.7 0l3-3a4 4 0 00-5.7-5.7l-1 1" /><path d="M14 10a4 4 0 00-5.7 0l-3 3a4 4 0 005.7 5.7l1-1" /></>),
  picture: S(<><rect x="3" y="5" width="18" height="14" rx="2" /><circle cx="9" cy="10" r="1.8" /><path d="M21 16l-5-5-8 8" /></>),
  camera: S(<><path d="M4 8h3l2-3h6l2 3h3v11H4z" /><circle cx="12" cy="13" r="3.5" /></>),
  close: S(<path d="M6 6l12 12M18 6L6 18" />),
  up: S(<path d="M6 15l6-6 6 6" />),
  down: S(<path d="M6 9l6 6 6-6" />),
  zoomIn: S(<><circle cx="10.5" cy="10.5" r="6" /><path d="M15 15l5 5M8 10.5h5M10.5 8v5" /></>),
  zoomOut: S(<><circle cx="10.5" cy="10.5" r="6" /><path d="M15 15l5 5M8 10.5h5" /></>),
  replace: S(<><path d="M4 7h9M4 7l3-3M4 7l3 3" /><path d="M20 17h-9M20 17l-3-3M20 17l-3 3" /></>),
  paste: S(<><rect x="5" y="4" width="14" height="17" rx="2" /><path d="M9 4V3h6v1M9 4h6v3H9z" /></>),
  cut: S(<><circle cx="7" cy="17" r="3" /><circle cx="17" cy="17" r="3" /><path d="M9 15L18 4M15 15L6 4" /></>),
  copy: S(<><rect x="8" y="8" width="12" height="13" rx="2" /><path d="M16 8V5a2 2 0 00-2-2H6a2 2 0 00-2 2v10a2 2 0 002 2h2" /></>),
  zoom100: T("1:1", { fontSize: 15, fontWeight: 600 }),
  spell: S(<><path d="M4 15l3.5-10L11 15M5.3 11.5h4.4" /><path d="M13 14l3 3 5-6" /></>),
  wordCount: S(<><path d="M5 4h10l4 4v12H5z" /><path d="M8 11h8M8 14h8M8 17h5" /></>),
  clear: S(<path d="M6 18L18 6M8 6h10l-2 4M10 18H6" />),
};
