"use client";

import React, { useEffect, useMemo, useState } from "react";
import { X, Mail, Paperclip, Loader2 } from "lucide-react";

// Popup for one row of a prompt result table.
// - Email rows (from the mail_data table: an `id` plus mail columns) load the
//   complete email from /outlook/api/messages?id=… (mail_data.id = messages.id)
//   and show it like an inbox view, with the original HTML body.
// - Any other row (or if the email can't be loaded) shows every column in full.

type Recipient = { name?: string; email?: string };
type FullMessage = {
  id: number;
  mailbox?: string;
  folder?: string;
  subject?: string | null;
  from_name?: string | null;
  from_email?: string | null;
  to_recipients?: Recipient[];
  cc_recipients?: Recipient[];
  bcc_recipients?: Recipient[];
  received_at?: string | null;
  sent_at?: string | null;
  body?: string | null;
  body_content_type?: string | null;
  has_attachments?: boolean;
  is_read?: boolean;
};

const MAIL_HINT_COLS = ["subject", "from_email", "from_name", "mailbox_email", "body_text", "to_recipients"];

const fmtPeople = (list?: Recipient[]) =>
  (list ?? [])
    .map((r) => (r.name && r.email ? `${r.name} <${r.email}>` : r.email || r.name || ""))
    .filter(Boolean)
    .join(", ");

const fmtDate = (v?: string | null) => {
  if (!v) return "";
  const d = new Date(v);
  return isNaN(+d) ? String(v) : d.toLocaleString();
};

// Plain-text bodies are escaped and shown with line breaks kept.
const escapeHtml = (s: string) =>
  s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

export default function RowDetailModal({
  columns,
  row,
  onClose,
}: {
  columns: string[];
  row: unknown[];
  onClose: () => void;
}) {
  // column name (lower-case) -> cell value
  const record = useMemo(() => {
    const r: Record<string, unknown> = {};
    columns.forEach((c, i) => (r[String(c).toLowerCase()] = row[i]));
    return r;
  }, [columns, row]);

  const mailId = useMemo(() => {
    const id = Number(record["id"]);
    const looksLikeMail = MAIL_HINT_COLS.some((c) => c in record);
    return looksLikeMail && Number.isInteger(id) && id > 0 ? id : null;
  }, [record]);

  const [mail, setMail] = useState<FullMessage | null>(null);
  const [loading, setLoading] = useState(!!mailId);

  useEffect(() => {
    if (!mailId) return;
    let cancelled = false;
    setLoading(true);
    fetch(`/outlook/api/messages?id=${mailId}`)
      .then((res) => (res.ok ? res.json() : null))
      .then((m: FullMessage | null) => {
        if (cancelled) return;
        // Guard against an id from a different table: if the row has a subject
        // and it doesn't match, fall back to the plain row view.
        const rowSubject = record["subject"];
        if (m && rowSubject != null && String(m.subject ?? "") !== String(rowSubject)) m = null;
        setMail(m);
      })
      .catch(() => !cancelled && setMail(null))
      .finally(() => !cancelled && setLoading(false));
    return () => {
      cancelled = true;
    };
  }, [mailId, record]);

  // Close on Escape
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => e.key === "Escape" && onClose();
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose]);

  const bodyDoc = useMemo(() => {
    if (!mail) return "";
    const isHtml = (mail.body_content_type ?? "").toLowerCase() === "html";
    const content = isHtml
      ? mail.body ?? ""
      : `<pre style="white-space:pre-wrap;font-family:inherit;margin:0">${escapeHtml(mail.body ?? "")}</pre>`;
    // <base target=_blank> so links open in a new tab instead of inside the frame
    return `<!doctype html><html><head><meta charset="utf-8"><base target="_blank"><style>body{font-family:Arial,sans-serif;font-size:14px;color:#1f2937;margin:16px;word-wrap:break-word}img{max-width:100%;height:auto}</style></head><body>${content}</body></html>`;
  }, [mail]);

  return (
    <div
      className="fixed inset-0 z-[10000] flex items-center justify-center bg-black/50 backdrop-blur-sm p-4"
      onClick={onClose}
    >
      <div
        className="flex max-h-[90vh] w-full max-w-4xl flex-col overflow-hidden rounded-2xl bg-white shadow-2xl"
        onClick={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
      >
        {/* Header */}
        <div className="flex items-start justify-between gap-3 border-b border-gray-100 bg-gradient-to-r from-blue-50 to-indigo-50 px-5 py-4">
          <div className="flex min-w-0 items-start gap-2.5">
            <Mail className="mt-0.5 h-5 w-5 flex-shrink-0 text-blue-600" />
            <h3 className="text-base font-bold text-gray-800 [overflow-wrap:anywhere]">
              {mail ? mail.subject || "(no subject)" : String(record["subject"] ?? "Row details")}
            </h3>
          </div>
          <button
            onClick={onClose}
            title="Close"
            className="flex-shrink-0 rounded-full p-1 text-gray-400 transition-colors hover:bg-white hover:text-gray-700"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {loading ? (
          <div className="flex h-64 flex-col items-center justify-center gap-3 text-gray-500">
            <Loader2 className="h-8 w-8 animate-spin text-blue-600" />
            <span className="text-sm">Loading email...</span>
          </div>
        ) : mail ? (
          <>
            {/* Email meta */}
            <div className="space-y-1.5 border-b border-gray-100 px-5 py-3 text-sm">
              <MetaRow label="From" value={mail.from_name && mail.from_email ? `${mail.from_name} <${mail.from_email}>` : mail.from_email || mail.from_name || ""} />
              <MetaRow label="To" value={fmtPeople(mail.to_recipients)} />
              <MetaRow label="CC" value={fmtPeople(mail.cc_recipients)} />
              <MetaRow label="Date" value={fmtDate(mail.received_at || mail.sent_at)} />
              <MetaRow label="Mailbox" value={[mail.mailbox, mail.folder].filter(Boolean).join(" · ")} />
              {mail.has_attachments && (
                <p className="flex items-center gap-1.5 pt-0.5 text-xs font-medium text-gray-500">
                  <Paperclip className="h-3.5 w-3.5" /> Has attachments
                </p>
              )}
            </div>
            {/* Body: sandboxed (no scripts) so email HTML can't run code or touch the app */}
            <iframe
              title="Email body"
              sandbox="allow-popups allow-popups-to-escape-sandbox"
              srcDoc={bodyDoc}
              className="min-h-[50vh] w-full flex-1 border-0"
            />
          </>
        ) : (
          // Generic row view: every column, full text
          <div className="overflow-y-auto px-5 py-4">
            <dl className="divide-y divide-gray-100">
              {columns.map((c, i) => (
                <div key={i} className="grid grid-cols-1 gap-1 py-2.5 sm:grid-cols-[200px_1fr] sm:gap-4">
                  <dt className="text-xs font-bold uppercase tracking-wide text-gray-500 [overflow-wrap:anywhere]">{c}</dt>
                  <dd className="whitespace-pre-wrap text-sm text-gray-800 [overflow-wrap:anywhere]">
                    {row[i] === null || row[i] === undefined || row[i] === "" ? (
                      <span className="italic text-gray-300">—</span>
                    ) : (
                      String(row[i])
                    )}
                  </dd>
                </div>
              ))}
            </dl>
          </div>
        )}
      </div>
    </div>
  );
}

function MetaRow({ label, value }: { label: string; value: string }) {
  if (!value) return null;
  return (
    <div className="flex gap-2">
      <span className="w-16 flex-shrink-0 font-semibold text-gray-500">{label}</span>
      <span className="min-w-0 text-gray-800 [overflow-wrap:anywhere]">{value}</span>
    </div>
  );
}
