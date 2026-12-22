/**
 * Print-layout view: the document drawn as real pages (headers, footers,
 * footnotes, comments, tracked changes) by BetterOffice's DOCX engine
 * (Apache-2.0, https://github.com/openooxml/betteroffice). Read-only: editing
 * stays in our own editor so saves remain lossless and the phone keyboard works.
 */
import { DocxEditor } from "@betteroffice/docx-react";
import "@betteroffice/docx-react/styles.css";

export default function PageView({ bytes, name, onError }: { bytes: Uint8Array; name: string; onError: (msg: string) => void }) {
  return (
    <div className="page-view">
      <DocxEditor
        documentBuffer={bytes}
        documentName={name}
        mode="viewing"
        readOnly
        showToolbar={false}
        showRuler={false}
        showZoomControl
        downloadOnSave={false}
        trackedChanges={{ appearance: "word" }}
        onError={(e) => onError(`Page view couldn't draw this document: ${e.message}`)}
      />
    </div>
  );
}
