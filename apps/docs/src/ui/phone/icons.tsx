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
  clear: S(<path d="M6 18L18 6M8 6h10l-2 4M10 18H6" />),
};
