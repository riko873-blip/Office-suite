import type { ReactNode } from "react";

export interface AppShellProps {
  appName: string;
  docName?: string;
  dirty?: boolean;
  ribbon: ReactNode;
  status?: ReactNode;
  children: ReactNode;
}

export function AppShell({ appName, docName, dirty, ribbon, status, children }: AppShellProps) {
  return (
    <div className="os-shell">
      <div className="os-titlebar">
        <span className="os-app-name">{appName}</span>
        {docName && <span className={"os-doc-name" + (dirty ? " os-dirty" : "")}>{docName}</span>}
      </div>
      {ribbon}
      <div className="os-body">{children}</div>
      <div className="os-statusbar">{status}</div>
    </div>
  );
}
