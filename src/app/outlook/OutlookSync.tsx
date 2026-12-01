"use client";

import { useCallback, useEffect, useRef, useState } from "react";
import { olFontVars } from "./fonts";
import {
  FiAlertCircle,
  FiBell,
  FiCheck,
  FiDatabase,
  FiInbox,
  FiMail,
  FiPaperclip,
  FiPlus,
  FiRefreshCw,
  FiSearch,
  FiSend,
  FiTrash2,
  FiX,
} from "react-icons/fi";

type Mailbox = {
  id: number;
  email: string;
  display_name: string | null;
  last_synced_at: string | null;
  last_error: string | null;
  message_count: number;
  pending_count: number;
};
type Recipient = { name: string | null; email: string | null };
type Msg = {
  id: number | string; // number = saved in DB, "p12" = fetched but not saved yet
  mailbox: string;
  folder: string;
  subject: string | null;
  from_name: string | null;
  from_email: string | null;
  to_recipients: Recipient[];
  cc_recipients: Recipient[];
  received_at: string | null;
  has_attachments: boolean;
  is_read: boolean;
  body_preview: string | null;
};

// ---- Shared Tailwind class strings (presentation only) ----
const focusRing = "focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ol-primary focus-visible:ring-offset-2";
// Every button shows a soft outline ring on hover (colour set per variant);
// disabled buttons don't get it.
const btnBase = `inline-flex h-[42px] items-center justify-center gap-2 whitespace-nowrap rounded-[11px] px-4 text-sm font-bold transition-[color,background-color,box-shadow] duration-150 hover:ring-2 disabled:hover:ring-0 disabled:cursor-not-allowed disabled:opacity-50 ${focusRing}`;
const btnPrimary = `${btnBase} bg-ol-primary text-white hover:bg-ol-primary-hover hover:ring-ol-primary/35 disabled:hover:bg-ol-primary`;
const btnSoft = `${btnBase} bg-ol-tint text-ol-primary hover:bg-[#DAE5FB] hover:ring-ol-primary/35 disabled:hover:bg-ol-tint`;
const btnDanger = `${btnBase} bg-ol-danger-soft text-ol-danger hover:bg-[#FADDE2] hover:ring-ol-danger/35 disabled:hover:bg-ol-danger-soft`;
const btnOutline = `${btnBase} border border-ol-line bg-white text-ol-primary hover:bg-ol-tint hover:ring-ol-primary/35 disabled:hover:bg-white`;
const card = "rounded-[20px] border border-ol-line bg-white p-[22px]";
// Inputs/dropdowns: blue border + light ring on hover, stronger ring on focus.
const inputCls = "h-[44px] rounded-[11px] border border-ol-line bg-white px-3 text-sm text-ol-ink placeholder:text-ol-muted/70 transition-[border-color,box-shadow] duration-150 hover:border-ol-primary hover:ring-2 hover:ring-ol-primary/15 focus:border-ol-primary focus:outline-none focus:ring-2 focus:ring-ol-primary/30";
const selectCls = `${inputCls} cursor-pointer pr-8`;
const h2Cls = "m-0 font-ol-display text-lg font-bold text-ol-navy";
const thCls = "bg-ol-tint px-3 py-2.5 text-left text-xs font-bold uppercase tracking-wide text-ol-navy";
const tdCls = "border-b border-[#EDF2FB] px-3 py-2.5 align-top text-sm [overflow-wrap:anywhere]";

// Fetch JSON without crashing on empty/HTML error responses.
async function getJson(url: string, init?: RequestInit): Promise<any> {
  const res = await fetch(url, init);
  const text = await res.text();
  let data: any = null;
  try {
    data = text ? JSON.parse(text) : null;
  } catch {}
  if (!res.ok) throw new Error(data?.error || `${res.status} ${res.statusText}`);
  return data;
}

function Spinner({ size = 14, color = "currentColor" }: { size?: number; color?: string }) {
  return (
    <span
      aria-hidden="true"
      className="inline-block shrink-0 animate-spin rounded-full border-2 align-[-2px] motion-reduce:[animation-duration:1.6s]"
      style={{ width: size, height: size, borderColor: color, borderRightColor: "transparent" }}
    />
  );
}

// How long an email has been waiting, from its received time: "today", "1 day", "12 days"
function daysSince(iso: string | null): string | null {
  if (!iso) return null;
  const days = Math.floor((Date.now() - new Date(iso).getTime()) / 86400_000);
  if (days < 1) return "today";
  return days === 1 ? "1 day" : `${days} days`;
}

function ReadBadge({ read, receivedAt }: { read: boolean; receivedAt?: string | null }) {
  const age = !read ? daysSince(receivedAt ?? null) : null;
  return (
    <span
      title={read ? "Seen (read in Outlook)" : `Unseen (not read yet)${age ? ` — waiting ${age === "today" ? "since today" : age}` : ""}`}
      className={
        read
          ? "inline-flex items-center gap-1.5 whitespace-nowrap rounded-full border border-[#CBD3E3] bg-white px-2.5 py-0.5 text-xs font-semibold text-ol-muted"
          : "inline-flex items-center gap-1.5 whitespace-nowrap rounded-full bg-ol-tint px-2.5 py-0.5 text-xs font-semibold text-ol-primary-hover"
      }
    >
      {!read && <span className="h-1.5 w-1.5 rounded-full bg-ol-primary" />}
      {read ? "Seen" : "Unseen"}
      {age && <span className="font-medium opacity-[.85]">· {age}</span>}
    </span>
  );
}

// "YYYY-MM-DD" (local) helpers for the date pickers
const ymd = (d: Date) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const startOfDayIso = (s: string) => new Date(`${s}T00:00:00`).toISOString();
const nextDayIso = (s: string) => {
  const d = new Date(`${s}T00:00:00`);
  d.setDate(d.getDate() + 1);
  return d.toISOString();
};

// Small tag shown before the subject so you can tell Sent / Junk mail apart in "All folders"
const FOLDER_TAG: Record<string, { label: string; className: string }> = {
  sentitems: { label: "Sent", className: "bg-[#E4F4EA] text-ol-success" },
  junkemail: { label: "Junk", className: "bg-ol-warn-soft text-ol-warn" },
};

// Sortable columns of the email table: [key sent to the API, header label]
type SortKey = "received" | "mailbox" | "from" | "to" | "cc" | "subject" | "status";
const SORT_COLUMNS: [SortKey, string][] = [
  ["received", "Received"], ["from", "From"], ["to", "To"],
  ["cc", "CC"], ["subject", "Subject"], ["status", "Status"],
];

const fmtRecips =(r: Recipient[]) => r.map((x) => x.name || x.email).join(", ");

// Unseen-mail alert: if emails stay unread longer than "target days", an alert email is sent
// automatically to every target email (checked hourly by the server, max one alert per day). See src/lib/alerts.ts.
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

function AlertPanel() {
  const [targets, setTargets] = useState<string[]>([]);
  const [draft, setDraft] = useState("");
  const [days, setDays] = useState("30");
  const [enabled, setEnabled] = useState(true);
  const [info, setInfo] = useState<{ last_sent_at: string | null; last_result: string | null } | null>(null);
  const [msg, setMsg] = useState<{ text: string; ok: boolean } | null>(null);
  const [busy, setBusy] = useState<"save" | "send" | null>(null);

  useEffect(() => {
    getJson("/outlook/api/alerts")
      .then((s) => {
        if (!s) return;
        setTargets((s.target_email ?? "").split(/[\s,;]+/).filter(Boolean));
        setDays(String(s.target_days ?? 30));
        setEnabled(s.enabled !== false);
        setInfo(s);
      })
      .catch((e) => setMsg({ text: "Could not load alert settings: " + e.message, ok: false }));
  }, []);

  async function save(list = targets, okText?: string): Promise<boolean> {
    setBusy("save");
    setMsg(null);
    try {
      const s = await getJson("/outlook/api/alerts", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ target_emails: list, target_days: Number(days), enabled }),
      });
      setInfo(s);
      const soon = s?.willSendSoon ? " Alert will be sent automatically in about 2 minutes." : "";
      setMsg({
        text:
          (okText ??
          (!list.length
            ? "Saved. Add at least one target email to receive alerts."
            : enabled
            ? `Saved. Alert goes to ${list.length} email${list.length > 1 ? "s" : ""} when mail stays unseen over ${days} days.`
            : "Saved. Automatic alerts are off.")) + soon,
        ok: true,
      });
      return true;
    } catch (e: any) {
      setMsg({ text: e.message, ok: false });
      return false;
    } finally {
      setBusy(null);
    }
  }

  // Add one or more addresses from the input (comma/space separated), then save
  async function addTargets() {
    const parts = draft.split(/[\s,;]+/).map((x) => x.trim().toLowerCase()).filter(Boolean);
    if (!parts.length) return;
    const bad = parts.filter((p) => !EMAIL_RE.test(p));
    if (bad.length) {
      setMsg({ text: `Not a valid email: ${bad.join(", ")}`, ok: false });
      return;
    }
    const next = [...new Set([...targets, ...parts])];
    setTargets(next);
    setDraft("");
    await save(next, `Added. Alerts go to ${next.length} email${next.length > 1 ? "s" : ""}.`);
  }

  async function removeTarget(email: string) {
    const next = targets.filter((t) => t !== email);
    setTargets(next);
    await save(next, `Removed ${email}.`);
  }

  async function sendNow() {
    if (draft.trim()) await addTargets();
    if (!(await save())) return;
    setBusy("send");
    setMsg({ text: "Checking Outlook for unseen mail...", ok: true });
    try {
      const r = await getJson("/outlook/api/alerts?action=send", { method: "POST" });
      setMsg({ text: r.reason + (r.errors?.length ? ` (problems: ${r.errors.join("; ")})` : ""), ok: !r.errors?.length && (r.sent || r.total === 0) });
      setInfo(await getJson("/outlook/api/alerts"));
    } catch (e: any) {
      setMsg({ text: "Send failed: " + e.message, ok: false });
    } finally {
      setBusy(null);
    }
  }

  return (
    <div className="rounded-[20px] border border-[#F3D9B5] bg-gradient-to-b from-ol-warn-soft to-white p-[22px]">
      {/* Title + auto-alert switch */}
      <div className="mb-5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3">
          <span className="grid h-10 w-10 place-items-center rounded-xl bg-white text-ol-warn shadow-sm ring-1 ring-[#F3D9B5]">
            <FiBell size={20} aria-hidden="true" />
          </span>
          <h2 className="m-0 font-ol-display text-lg font-bold text-ol-warn">Unseen mail alert</h2>
        </div>
        <label className="relative flex cursor-pointer select-none items-center gap-2.5 text-sm font-semibold text-ol-ink">
          <input
            type="checkbox"
            role="switch"
            aria-checked={enabled}
            checked={enabled}
            onChange={(e) => setEnabled(e.target.checked)}
            className="peer sr-only"
          />
          <span
            aria-hidden="true"
            className="relative h-6 w-11 rounded-full bg-[#CBD3E3] transition-colors peer-checked:bg-ol-primary peer-focus-visible:ring-2 peer-focus-visible:ring-ol-primary peer-focus-visible:ring-offset-2 after:absolute after:left-0.5 after:top-0.5 after:h-5 after:w-5 after:rounded-full after:bg-white after:shadow after:transition-transform peer-checked:after:translate-x-5"
          />
          {enabled ? "Auto alert on" : "Auto alert off"}
        </label>
      </div>

      <div className="grid gap-6 md:grid-cols-2">
        {/* Left: target emails */}
        <div className="min-w-0">
          <div className="mb-2 text-sm font-bold text-ol-navy">Send alert to</div>
          <div className="mb-3 flex min-h-[32px] flex-wrap gap-2">
            {targets.map((t) => (
              <span
                key={t}
                className="inline-flex max-w-full items-center gap-1.5 rounded-full border border-ol-line bg-white py-1 pl-3 pr-1 text-sm text-ol-ink"
              >
                <span className="truncate">{t}</span>
                <button
                  onClick={() => removeTarget(t)}
                  disabled={!!busy}
                  title={`Remove ${t}`}
                  aria-label={`Remove ${t}`}
                  className={`grid h-6 w-6 shrink-0 place-items-center rounded-full bg-ol-tint text-ol-primary hover:bg-ol-danger-soft hover:text-ol-danger disabled:opacity-50 ${focusRing}`}
                >
                  <FiX size={13} aria-hidden="true" />
                </button>
              </span>
            ))}
            {!targets.length && <span className="self-center text-sm font-medium text-ol-warn">No target email yet. Add one below.</span>}
          </div>
          <div className="flex gap-2">
            <input
              type="text"
              value={draft}
              onChange={(e) => setDraft(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === "Enter" || e.key === ",") {
                  e.preventDefault();
                  addTargets();
                }
              }}
              placeholder="Add target email, press Enter"
              aria-label="Add target email"
              className={`${inputCls} min-w-0 flex-1`}
            />
            <button className={btnSoft} disabled={!!busy || !draft.trim()} onClick={addTargets}>
              <FiPlus size={16} aria-hidden="true" /> Add
            </button>
          </div>
        </div>

        {/* Right: target days + actions */}
        <div className="min-w-0">
          <label htmlFor="alert-target-days" className="mb-2 block text-sm font-bold text-ol-navy">Target days</label>
          <input
            id="alert-target-days"
            type="number"
            min={1}
            max={3650}
            value={days}
            onChange={(e) => setDays(e.target.value)}
            className={`${inputCls} w-32`}
          />
          <p className="mb-4 mt-1.5 text-xs text-ol-muted">Alert when an email stays unseen longer than this many days.</p>
          <div className="flex flex-wrap gap-2">
            <button className={btnPrimary} disabled={!!busy} onClick={() => save()}>
              {busy === "save" ? <><Spinner /> Saving</> : "Save"}
            </button>
            <button
              className={btnOutline}
              disabled={!!busy || (!targets.length && !draft.trim())}
              onClick={sendNow}
              title="Check now and send the alert email if there are overdue unseen mails"
            >
              {busy === "send" ? <><Spinner /> Sending</> : <><FiSend size={15} aria-hidden="true" /> Send now</>}
            </button>
          </div>
        </div>
      </div>

      <div className="mt-5 text-xs leading-relaxed text-ol-muted" aria-live="polite">
        {msg ? (
          <span className={msg.ok ? "font-medium text-ol-success" : "font-medium text-ol-danger"}>{msg.text}</span>
        ) : (
          <>Sent automatically ~2 min after you change these settings, then checked every hour (max one alert per day). {info?.last_sent_at ? `Last alert sent: ${new Date(info.last_sent_at).toLocaleString()}.` : "No alert sent yet."}</>
        )}
      </div>
    </div>
  );
}

type Tab = "mailboxes" | "emails" | "alert";

// embedded = shown inside another page (e.g. the Container "Mail Extraction" tab):
// the header does not stick to the top and the page does not force full screen height.
export default function OutlookSync({ embedded = false }: { embedded?: boolean }) {
  const [mailboxes, setMailboxes] = useState<Mailbox[]>([]);
  const [messages, setMessages] = useState<Msg[]>([]);
  const [emailsText, setEmailsText] = useState("");
  const [filterMailbox, setFilterMailbox] = useState("");
  const [search, setSearch] = useState("");
  const [readFilter, setReadFilter] = useState("");
  const [folderFilter, setFolderFilter] = useState(""); // "" = all folders, "inbox", "sentitems", "junkemail"
  const [fromDate, setFromDate] = useState(""); // YYYY-MM-DD
  const [toDate, setToDate] = useState("");
  const [limit, setLimit] = useState("100");
  const [total, setTotal] = useState(0);
  const [unseenTotal, setUnseenTotal] = useState(0); // unseen emails for the current tab + filters (ignores Seen/Unseen dropdown)
  const [status, setStatus] = useState("");
  const [busy, setBusy] = useState(false);
  const [detail, setDetail] = useState<any>(null);
  const [detailOpen, setDetailOpen] = useState(false);
  const [detailLoading, setDetailLoading] = useState(false);
  const [loadingMessages, setLoadingMessages] = useState(false);
  const [syncingId, setSyncingId] = useState<number | "all" | null>(null);
  const reqSeq = useRef(0);
  const [selected, setSelected] = useState<Set<number | string>>(new Set());
  const [removing, setRemoving] = useState(false);
  const [view, setView] = useState<"pending" | "saved">("saved"); // which emails section 3 shows
  const [moving, setMoving] = useState(false);
  const [sortKey, setSortKey] = useState<SortKey>("received");
  const [sortDir, setSortDir] = useState<"asc" | "desc">("desc");
  const [activeTab, setActiveTab] = useState<Tab>("mailboxes"); // UI only: which section is visible
  const tabRefs = useRef<Record<Tab, HTMLButtonElement | null>>({ mailboxes: null, emails: null, alert: null });

  // Click a header: sort by it; click the same header again to reverse.
  function toggleSort(k: SortKey) {
    if (k === sortKey) setSortDir((d) => (d === "asc" ? "desc" : "asc"));
    else {
      setSortKey(k);
      setSortDir(k === "received" ? "desc" : "asc"); // dates: newest first; text: A→Z; status: Unseen first
    }
  }
  const apiBase = view === "pending" ? "/outlook/api/pending" : "/outlook/api/messages";
  const pendingTotal = mailboxes.reduce((n, m) => n + (m.pending_count ?? 0), 0);

  const loadMailboxes = useCallback(async () => {
    try {
      setMailboxes((await getJson("/outlook/api/mailboxes")) ?? []);
    } catch (e: any) {
      setStatus("Could not load mailboxes: " + e.message);
    }
  }, []);

  const loadMessages = useCallback(async () => {
    const p = new URLSearchParams();
    if (filterMailbox) p.set("mailboxId", filterMailbox);
    if (search) p.set("q", search);
    if (readFilter) p.set("read", readFilter);
    if (folderFilter) p.set("folder", folderFilter);
    if (fromDate) p.set("from", startOfDayIso(fromDate));
    if (toDate) p.set("to", nextDayIso(toDate));
    p.set("limit", limit);
    p.set("sort", sortKey);
    p.set("dir", sortDir);
    const seq = ++reqSeq.current; // ignore responses from older searches
    setLoadingMessages(true);
    try {
      const res = await fetch(`${apiBase}?${p}`);
      const text = await res.text();
      const json = text ? JSON.parse(text) : null;
      if (!res.ok) throw new Error(json?.error || `${res.status} ${res.statusText}`);
      const data = json ?? [];
      if (seq === reqSeq.current) {
        setMessages(data);
        setTotal(Number(res.headers.get("X-Total-Count") ?? data.length));
        setUnseenTotal(Number(res.headers.get("X-Unseen-Count") ?? 0));
        // keep only selections that are still visible
        setSelected((prev) => new Set(data.filter((m: Msg) => prev.has(m.id)).map((m: Msg) => m.id)));
      }
    } catch (e: any) {
      if (seq === reqSeq.current) setStatus("Could not load messages: " + e.message);
    } finally {
      if (seq === reqSeq.current) setLoadingMessages(false);
    }
  }, [apiBase, filterMailbox, folderFilter, search, readFilter, fromDate, toDate, limit, sortKey, sortDir]);

  useEffect(() => {
    loadMailboxes();
  }, [loadMailboxes]);
  useEffect(() => {
    // small delay so we don't query on every keystroke
    const t = setTimeout(loadMessages, 350);
    return () => clearTimeout(t);
  }, [loadMessages]);

  // Toast auto-hides 8s after a finished action (stays while sync/save/remove is running; X closes it any time)
  useEffect(() => {
    if (!status || busy || moving || removing) return;
    const t = setTimeout(() => setStatus(""), 8000);
    return () => clearTimeout(t);
  }, [status, busy, moving, removing]);

  const closeDetail = useCallback(() => {
    setDetailOpen(false);
    setDetail(null);
  }, []);

  useEffect(() => {
    if (!detailOpen) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") closeDetail();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [detailOpen, closeDetail]);

  async function addMailboxes() {
    const emails = emailsText.split(/[\s,;]+/).filter(Boolean);
    if (!emails.length) return;
    try {
      const res = await getJson("/outlook/api/mailboxes", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ emails }) });
      setStatus(`Added: ${res?.added?.length ?? 0}. Failed: ${res?.failed?.length ?? 0}`);
    } catch (e: any) {
      setStatus("Add failed: " + e.message);
    }
    setEmailsText("");
    loadMailboxes();
  }

  async function sync(mailboxId?: number) {
    setBusy(true);
    setSyncingId(mailboxId ?? "all");
    setStatus(
      fromDate || toDate
        ? `Syncing mail from ${fromDate || "the beginning"} to ${toDate || "today"}... this can take a while`
        : "Syncing new mail... this can take a while for large mailboxes"
    );
    try {
      const sp = new URLSearchParams();
      if (mailboxId) sp.set("mailboxId", String(mailboxId));
      if (fromDate) sp.set("from", startOfDayIso(fromDate));
      if (toDate) sp.set("to", nextDayIso(toDate));
      const res = await fetch(`/outlook/api/sync${sp.toString() ? `?${sp}` : ""}`, {
        method: "POST",
        headers: { "x-requested-with": "dashboard" },
      });
      const text = await res.text();
      const json = text ? JSON.parse(text) : { ok: false, error: `${res.status} ${res.statusText}` };
      const results = Array.isArray(json) ? json : [json];
      setStatus(
        results
          .map((r: any) => (r.ok ? `${r.email}: fetched ${Object.entries(r.perFolder).map(([f, n]) => `${f} ${n}`).join(", ")}` : `${r.email ?? ""} ERROR ${r.error}`))
          .join(" | ") + ' — not saved yet. Click "Move to DB" to save.'
      );
      setView("pending");
      setActiveTab("emails"); // show the fetched emails once sync finishes
    } catch (e: any) {
      setStatus("Sync failed: " + e.message);
    }
    setBusy(false);
    setSyncingId(null);
    loadMailboxes();
    loadMessages();
  }

  async function remove(id: number) {
    if (!confirm("Remove this mailbox and its stored emails from the database?")) return;
    await fetch(`/outlook/api/mailboxes?id=${id}`, { method: "DELETE" });
    loadMailboxes();
    loadMessages();
  }

  function setRange(kind: "thisMonth" | "lastMonth" | "last3" | "clear") {
    const now = new Date();
    if (kind === "clear") {
      setFromDate("");
      setToDate("");
    } else if (kind === "thisMonth") {
      setFromDate(ymd(new Date(now.getFullYear(), now.getMonth(), 1)));
      setToDate(ymd(now));
    } else if (kind === "lastMonth") {
      setFromDate(ymd(new Date(now.getFullYear(), now.getMonth() - 1, 1)));
      setToDate(ymd(new Date(now.getFullYear(), now.getMonth(), 0)));
    } else {
      setFromDate(ymd(new Date(now.getFullYear(), now.getMonth() - 2, 1)));
      setToDate(ymd(now));
    }
  }

  function pickMonth(v: string) {
    // v = "YYYY-MM"
    if (!v) return;
    const [y, m] = v.split("-").map(Number);
    setFromDate(ymd(new Date(y, m - 1, 1)));
    setToDate(ymd(new Date(y, m, 0)));
  }

  const allChecked = messages.length > 0 && messages.every((m) => selected.has(m.id));

  function toggleOne(id: number | string) {
    setSelected((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  }

  function toggleAll() {
    setSelected(allChecked ? new Set() : new Set(messages.map((m) => m.id)));
  }

  async function removeSelected() {
    const ids = Array.from(selected);
    if (!ids.length) return;
    const plural = ids.length > 1 ? "s" : "";
    const question =
      view === "pending"
        ? `Discard ${ids.length} fetched email${plural}? They will NOT be saved to the database.`
        : `Remove ${ids.length} email${plural} from the dashboard? (They stay saved in the database.)`;
    if (!confirm(question)) return;
    setRemoving(true);
    try {
      const res = await getJson(apiBase, {
        method: "DELETE",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ ids }),
      });
      setMessages((prev) => prev.filter((m) => !selected.has(m.id)));
      setSelected(new Set());
      setStatus(view === "pending" ? `Discarded ${res?.removed ?? ids.length} fetched email(s).` : `Removed ${res?.removed ?? ids.length} email(s) from the dashboard.`);
      loadMailboxes();
      loadMessages();
    } catch (e: any) {
      setStatus("Remove failed: " + e.message);
    } finally {
      setRemoving(false);
    }
  }

  // "Move to DB": save fetched emails (the ticked ones, or all if none ticked) to PostgreSQL
  async function moveToDb() {
    const ids = view === "pending" && selected.size ? Array.from(selected).map(String) : undefined;
    setMoving(true);
    setStatus(ids ? `Saving ${ids.length} email(s) to the database...` : `Saving ${pendingTotal} email(s) to the database...`);
    try {
      const res = await getJson("/outlook/api/pending", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(ids ? { ids } : {}),
      });
      setStatus(`Saved ${res?.saved ?? 0} email(s) to the database.${res?.remaining ? ` ${res.remaining} still not saved.` : ""}`);
      setSelected(new Set());
      if (!res?.remaining) setView("saved");
    } catch (e: any) {
      setStatus("Move to DB failed: " + e.message);
    } finally {
      setMoving(false);
      loadMailboxes();
      loadMessages();
    }
  }

  async function openMessage(id: number | string) {
    setDetail(null);
    setDetailOpen(true);
    setDetailLoading(true);
    try {
      setDetail(await getJson(`${apiBase}?id=${encodeURIComponent(String(id))}`));
    } catch (e: any) {
      setStatus("Could not open message: " + e.message);
      setDetailOpen(false);
    } finally {
      setDetailLoading(false);
    }
  }

  // ---- Presentation-only derived values ----
  // Toast look: error messages in red, in-progress ones with a spinner
  const toastBusy = busy || moving || removing;
  const toastIsError = /failed|could not|error/i.test(status);

  // Mailbox currently chosen in the Emails filter (undefined = "All mailboxes")
  // With "All mailboxes", work out which mailbox(es) the listed emails actually come from.
  const picked = mailboxes.find((m) => String(m.id) === filterMailbox);
  const shownEmails = new Set(messages.map((m) => m.mailbox.toLowerCase()).filter(Boolean));
  const viewedMailboxes = picked
    ? [picked]
    : shownEmails.size
    ? mailboxes.filter((m) => shownEmails.has(m.email.toLowerCase()))
    : mailboxes;
  const viewedLabel = viewedMailboxes.length
    ? viewedMailboxes.map((m) => m.email).join(", ")
    : "No mailbox";
  const viewedSavedCount = viewedMailboxes.reduce((n, m) => n + (m.message_count ?? 0), 0);
  const TABS: { id: Tab; label: string; count: number; strong?: boolean }[] = [
    { id: "mailboxes", label: "Mailboxes", count: mailboxes.length },
    { id: "emails", label: "Emails", count: total },
    { id: "alert", label: "Unseen alert", count: unseenTotal, strong: true },
  ];

  // Arrow-key navigation between tabs (WAI-ARIA tabs pattern)
  function onTabKeyDown(e: React.KeyboardEvent<HTMLButtonElement>) {
    const ids = TABS.map((t) => t.id);
    const i = ids.indexOf(activeTab);
    let next: Tab | null = null;
    if (e.key === "ArrowRight") next = ids[(i + 1) % ids.length];
    else if (e.key === "ArrowLeft") next = ids[(i - 1 + ids.length) % ids.length];
    else if (e.key === "Home") next = ids[0];
    else if (e.key === "End") next = ids[ids.length - 1];
    if (!next) return;
    e.preventDefault();
    setActiveTab(next);
    tabRefs.current[next]?.focus();
  }

  // Date range inputs + quick buttons, shown in both the Mailboxes and Emails tabs (same fromDate/toDate state)
  const monthValue = fromDate && toDate && fromDate.slice(0, 7) === toDate.slice(0, 7) ? fromDate.slice(0, 7) : "";
  // compact = narrower inputs/buttons so it fits on one line next to the Not saved / Saved switch
  const renderDateRange = (compact = false) => {
    const btnTight = compact ? " h-[44px] px-3 text-[13px]" : "";
    return (
      <>
        <label className="flex flex-col gap-1 text-xs font-semibold text-ol-muted">
          From
          <input type="date" value={fromDate} max={toDate || undefined} onChange={(e) => setFromDate(e.target.value)} className={`${inputCls}${compact ? " w-[150px]" : ""}`} />
        </label>
        <label className="flex flex-col gap-1 text-xs font-semibold text-ol-muted">
          To
          <input type="date" value={toDate} min={fromDate || undefined} onChange={(e) => setToDate(e.target.value)} className={`${inputCls}${compact ? " w-[150px]" : ""}`} />
        </label>
        <label className="flex flex-col gap-1 text-xs font-semibold text-ol-muted">
          or Month
          <input type="month" value={monthValue} onChange={(e) => pickMonth(e.target.value)} className={`${inputCls}${compact ? " w-[170px]" : ""}`} />
        </label>
        <div className="flex flex-wrap gap-2">
          <button className={btnSoft + btnTight} onClick={() => setRange("thisMonth")}>This month</button>
          <button className={btnSoft + btnTight} onClick={() => setRange("lastMonth")}>Last month</button>
          <button className={btnSoft + btnTight} onClick={() => setRange("last3")}>Last 3 months</button>
          {(fromDate || toDate) && <button className={btnDanger + btnTight} onClick={() => setRange("clear")}>Clear</button>}
        </div>
      </>
    );
  };

  const emptyHint = search
    ? `No emails match "${search}".`
    : view === "pending"
    ? "Nothing waiting to be saved. Click Sync to fetch emails from Outlook."
    : "No emails saved yet. Click Sync, then Move to DB.";

  return (
    // `relative` is required: hidden sr-only elements inside (absolute) would
    // otherwise be positioned against the whole page, escape the host page's
    // scroll box and add an extra page-level scrollbar with blank space.
    <div className={`${olFontVars} relative overflow-x-clip bg-ol-page font-ol-sans text-ol-ink ${embedded ? "rounded-[20px] border border-ol-line" : "min-h-screen"}`}>
      {/* ---------- Header + tab bar (sticky only on the standalone page) ---------- */}
      <header className={`border-b border-ol-line bg-ol-header ${embedded ? "rounded-t-[20px]" : "sticky top-0 z-30"}`}>
        <div className="mx-auto max-w-[1280px] px-4 sm:px-6">
          <div className="flex items-center justify-between gap-4 pt-4 pb-3">
            <div className="flex min-w-0 items-center gap-3">
              <span className="grid h-11 w-11 shrink-0 place-items-center rounded-[13px] bg-ol-primary text-white shadow-[0_6px_16px_-6px_rgba(37,99,235,.7)]">
                <FiMail size={22} aria-hidden="true" />
              </span>
              <div className="min-w-0">
                <h1 className="m-0 truncate font-ol-display text-lg font-bold leading-tight text-ol-navy sm:text-[22px]">
                  Outlook <span className="text-ol-primary">→</span> PostgreSQL Sync
                </h1>
                <p className="m-0 truncate text-xs text-ol-muted sm:text-sm">Pull employee Outlook mail into PostgreSQL, review it and get alerts for unseen mail.</p>
              </div>
            </div>
            <span className="inline-flex shrink-0 items-center gap-2 rounded-full border border-ol-line bg-white px-3 py-1.5 text-xs font-bold text-ol-success">
              <span className="h-2 w-2 rounded-full bg-ol-success" aria-hidden="true" />
              <span className="hidden sm:inline">Auto sync on</span>
              <span className="sm:hidden">Auto</span>
            </span>
          </div>

          <div role="tablist" aria-label="Sections" className="scrollbar-hide -mb-px flex gap-1 overflow-x-auto">
            {TABS.map((t) => {
              const active = activeTab === t.id;
              return (
                <button
                  key={t.id}
                  ref={(el) => {
                    tabRefs.current[t.id] = el;
                  }}
                  role="tab"
                  id={`tab-${t.id}`}
                  aria-selected={active}
                  aria-controls={`panel-${t.id}`}
                  tabIndex={active ? 0 : -1}
                  onClick={() => setActiveTab(t.id)}
                  onKeyDown={onTabKeyDown}
                  className={`relative inline-flex shrink-0 items-center gap-2 rounded-t-xl border-b-[3px] px-4 py-2.5 text-sm font-bold transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-ol-primary ${
                    active ? "border-ol-primary bg-white text-ol-primary" : "border-transparent text-ol-muted hover:bg-white/60 hover:text-ol-navy"
                  }`}
                >
                  {t.label}
                  <span
                    className={`rounded-full px-2 py-0.5 text-[11px] font-bold tabular-nums ${
                      t.strong ? "bg-ol-primary text-white" : "bg-ol-tint text-ol-primary"
                    }`}
                  >
                    {t.count.toLocaleString()}
                  </span>
                </button>
              );
            })}
          </div>
        </div>
      </header>

      <main className="mx-auto max-w-[1280px] space-y-5 px-4 py-6 sm:px-6">
        {/* ---------- Mailboxes tab ---------- */}
        <section id="panel-mailboxes" role="tabpanel" aria-labelledby="tab-mailboxes" hidden={activeTab !== "mailboxes"} className="space-y-5">
          <div className={card}>
            <h2 className={h2Cls}>Add employee mailboxes</h2>
            <p className="mb-3 mt-1 text-sm text-ol-muted">Enter work email addresses (one per line or comma-separated).</p>
            <textarea
              value={emailsText}
              onChange={(e) => setEmailsText(e.target.value)}
              placeholder={"john@yourcompany.com\npriya@yourcompany.com"}
              rows={3}
              aria-label="Employee email addresses"
              className="block w-full resize-y rounded-[11px] border border-ol-line bg-white p-3 text-sm text-ol-ink placeholder:text-ol-muted/70 focus:border-ol-primary focus:outline-none focus:ring-2 focus:ring-ol-primary/30"
            />
            <div className="mt-3 flex justify-end">
              <button className={btnPrimary} onClick={addMailboxes}>
                <FiPlus size={16} aria-hidden="true" /> Add mailboxes
              </button>
            </div>
          </div>

          <div className={card}>
            <div className="flex flex-wrap items-center justify-between gap-3">
              <h2 className={h2Cls}>Mailboxes</h2>
              <button className={btnPrimary} disabled={busy || !mailboxes.length} onClick={() => sync()}>
                {syncingId === "all" ? <><Spinner /> Syncing...</> : <><FiRefreshCw size={15} aria-hidden="true" /> {fromDate || toDate ? "Sync all (date range)" : "Sync all now"}</>}
              </button>
            </div>

            {/* Date range */}
            <div className="mt-4 rounded-2xl border border-ol-line bg-ol-page p-4">
              <div className="flex flex-wrap items-end gap-3">
                <span className="w-full text-sm font-bold text-ol-navy sm:w-auto sm:self-center">Date range:</span>
                {renderDateRange()}
              </div>
              <p className="mb-0 mt-3 text-xs text-ol-muted">
                {fromDate || toDate
                  ? "Sync will download mail received in this range, and the list below shows only this range."
                  : "No range: Sync downloads new mail only. Pick dates to download older mail for that period."}
              </p>
            </div>

            {/* Mailbox table */}
            <div className="mt-4 overflow-x-auto rounded-[14px] border border-ol-line">
              <table className="w-full min-w-[820px] border-collapse">
                <thead>
                  <tr>
                    <th className={thCls}>Email</th>
                    <th className={thCls}>Name</th>
                    <th className={`${thCls} text-right`}>Saved in DB</th>
                    <th className={`${thCls} text-right`}>Not saved yet</th>
                    <th className={thCls}>Last synced</th>
                    <th className={thCls}>Error</th>
                    <th className={thCls}><span className="sr-only">Actions</span></th>
                  </tr>
                </thead>
                <tbody>
                  {mailboxes.map((m) => (
                    <tr key={m.id} className="transition-colors hover:bg-[#F3F7FE]">
                      <td className={`${tdCls} font-semibold text-ol-navy`}>{m.email}</td>
                      <td className={tdCls}>{m.display_name ?? "-"}</td>
                      <td className={`${tdCls} text-right tabular-nums`}>{m.message_count}</td>
                      <td className={`${tdCls} text-right tabular-nums ${m.pending_count ? "font-bold text-ol-warn" : ""}`}>{m.pending_count ?? 0}</td>
                      <td className={`${tdCls} whitespace-nowrap text-ol-muted`}>{m.last_synced_at ? new Date(m.last_synced_at).toLocaleString() : "never"}</td>
                      <td className={`${tdCls} max-w-[260px] text-xs text-ol-danger`}>{m.last_error ?? ""}</td>
                      <td className={`${tdCls} whitespace-nowrap text-right`}>
                        <div className="inline-flex gap-2">
                          <button className={btnSoft} disabled={busy} onClick={() => sync(m.id)} aria-label={`Sync ${m.email}`}>
                            {syncingId === m.id ? <><Spinner /> Syncing...</> : <><FiRefreshCw size={14} aria-hidden="true" /> Sync</>}
                          </button>
                          <button className={btnDanger} onClick={() => remove(m.id)} aria-label={`Remove ${m.email}`}>
                            <FiTrash2 size={14} aria-hidden="true" /> Remove
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                  {!mailboxes.length && (
                    <tr>
                      <td className={`${tdCls} py-10 text-center text-ol-muted`} colSpan={7}>No mailboxes yet.</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </section>

        {/* ---------- Emails tab ---------- */}
        <section id="panel-emails" role="tabpanel" aria-labelledby="tab-emails" hidden={activeTab !== "emails"}>
          <div className={card}>
            <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
              <h2 className={h2Cls}>
                Emails{" "}
                <span className="font-ol-sans text-sm font-normal text-ol-muted">
                  (showing {messages.length} of {total}
                  {fromDate || toDate ? `, ${fromDate || "…"} to ${toDate || "today"}` : ""})
                </span>
              </h2>
              {/* Which mailbox is being viewed + how many of its emails are saved in DB */}
              <div className="flex min-w-0 flex-wrap items-center gap-2">
                <div className="flex h-[42px] min-w-0 max-w-full items-center gap-2 rounded-[11px] border border-ol-line bg-ol-page px-3" title={viewedLabel}>
                  <FiMail size={15} aria-hidden="true" className="shrink-0 text-ol-primary" />
                  <span className="text-xs font-semibold text-ol-muted">Viewing</span>
                  <span className="max-w-[360px] truncate text-sm font-bold text-ol-navy">{viewedLabel}</span>
                </div>
                <div className="flex h-[42px] items-center gap-2 rounded-[11px] border border-ol-line bg-ol-page px-3" title="Emails of this mailbox saved in the database">
                  <FiDatabase size={15} aria-hidden="true" className="shrink-0 text-ol-success" />
                  <span className="text-xs font-semibold text-ol-muted">Saved in DB</span>
                  <span className="text-sm font-bold tabular-nums text-ol-navy">{viewedSavedCount.toLocaleString()}</span>
                </div>
              </div>
              <div className="flex flex-wrap items-center gap-2 sm:ml-auto">
                <button
                  onClick={() => setReadFilter(readFilter === "unread" ? "" : "unread")}
                  title={readFilter === "unread" ? "Showing unseen only. Click to show all." : "Click to show only unseen emails"}
                  aria-pressed={readFilter === "unread"}
                  className={`inline-flex h-[42px] items-center gap-2 whitespace-nowrap rounded-full border px-4 text-sm font-bold text-ol-primary-hover transition-[color,background-color,box-shadow] hover:ring-2 hover:ring-ol-primary/35 ${focusRing} ${
                    readFilter === "unread" ? "border-ol-primary bg-[#DAE5FB]" : "border-[#C9D8FB] bg-ol-tint hover:bg-[#DAE5FB]"
                  }`}
                >
                  <span className="h-2 w-2 rounded-full bg-ol-primary" aria-hidden="true" />
                  Total Unseen Mails: {unseenTotal.toLocaleString()}
                </button>
                <button
                  className={btnPrimary}
                  disabled={!pendingTotal || moving}
                  onClick={moveToDb}
                  title="Save the fetched emails to the PostgreSQL database"
                >
                  {moving ? <><Spinner /> Saving...</> : <><FiDatabase size={15} aria-hidden="true" /> {view === "pending" && selected.size ? `Move selected to DB (${selected.size})` : `Move to DB${pendingTotal ? ` (${pendingTotal})` : ""}`}</>}
                </button>
              </div>
            </div>

            <div className="mb-4 flex flex-wrap items-end gap-3">
            {/* Segmented control: Not saved yet | Saved in DB */}
            <div role="group" aria-label="Which emails to show" className="inline-flex h-[44px] shrink-0 items-center rounded-[11px] border border-ol-line bg-ol-tint p-1">
              {([["pending", `Not saved yet (${pendingTotal})`], ["saved", "Saved in DB"]] as const).map(([v, label]) => (
                <button
                  key={v}
                  aria-pressed={view === v}
                  onClick={() => { setView(v); setSelected(new Set()); }}
                  className={`h-[34px] whitespace-nowrap rounded-[8px] px-3 text-[13px] font-bold transition-[color,background-color,box-shadow] hover:ring-2 hover:ring-ol-primary/35 ${focusRing} ${
                    view === v ? "bg-ol-primary text-white shadow-sm" : "text-ol-primary hover:bg-white/70"
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>

            {/* Date range filter (same range as the Mailboxes tab) */}
            <div role="group" aria-label="Date range" className="flex flex-wrap items-end gap-2 xl:ml-auto">
              {renderDateRange(true)}
            </div>
            </div>

            {/* Filters */}
            <div className="mb-4 flex flex-wrap gap-2">
              <select value={filterMailbox} onChange={(e) => setFilterMailbox(e.target.value)} className={`${selectCls} max-w-full`} aria-label="Mailbox">
                <option value="">All mailboxes</option>
                {mailboxes.map((m) => <option key={m.id} value={m.id}>{m.email}</option>)}
              </select>
              <select value={folderFilter} onChange={(e) => setFolderFilter(e.target.value)} className={selectCls} title="Which folder to show" aria-label="Folder">
                <option value="">All folders</option>
                <option value="inbox">Inbox</option>
                <option value="sentitems">Sent</option>
                <option value="junkemail">Junk</option>
              </select>
              <select value={readFilter} onChange={(e) => setReadFilter(e.target.value)} className={selectCls} aria-label="Seen or unseen">
                <option value="">Seen + Unseen</option>
                <option value="unread">Unseen only</option>
                <option value="read">Seen only</option>
              </select>
              <select value={limit} onChange={(e) => setLimit(e.target.value)} className={selectCls} title="How many emails to show" aria-label="How many emails to show">
                <option value="100">Show 100</option>
                <option value="500">Show 500</option>
                <option value="1000">Show 1000</option>
                <option value="all">Show all</option>
              </select>
              <button className={btnDanger} disabled={!selected.size || removing} onClick={removeSelected}>
                {removing ? <><Spinner /> Removing...</> : <><FiTrash2 size={14} aria-hidden="true" /> {`${view === "pending" ? "Discard" : "Remove"}${selected.size ? ` (${selected.size})` : ""}`}</>}
              </button>
              <div className="relative min-w-[220px] flex-1">
                <FiSearch size={16} aria-hidden="true" className="pointer-events-none absolute left-3 top-1/2 -translate-y-1/2 text-ol-muted" />
                <input
                  value={search}
                  onChange={(e) => setSearch(e.target.value)}
                  placeholder="Search by name, email, subject or text"
                  aria-label="Search emails"
                  type="search"
                  className={`${inputCls} w-full pl-9`}
                />
              </div>
            </div>

            {/* Scrolls on its own so the header row (sticky) stays visible */}
            <div className="max-h-[70vh] overflow-auto rounded-[14px] border border-ol-line">
              <table className="w-full min-w-[860px] table-fixed border-collapse">
                <colgroup>
                  <col style={{ width: 44 }} />
                  <col style={{ width: 120 }} />
                  <col style={{ width: 150 }} />
                  <col style={{ width: 170 }} />
                  <col style={{ width: 120 }} />
                  <col />
                  <col style={{ width: 160 }} />
                </colgroup>
                <thead className="sticky top-0 z-10">
                  <tr>
                    <th className={`${thCls} shadow-[inset_0_-1px_0_#DCE5F5]`}>
                      <input
                        type="checkbox"
                        checked={allChecked}
                        onChange={toggleAll}
                        title="Select all"
                        aria-label="Select all"
                        className={`h-4 w-4 cursor-pointer rounded accent-ol-primary ${focusRing}`}
                      />
                    </th>
                    {SORT_COLUMNS.map(([k, label]) => {
                      const active = sortKey === k;
                      return (
                        <th
                          key={k}
                          aria-sort={active ? (sortDir === "asc" ? "ascending" : "descending") : "none"}
                          className={`${thCls} p-0 shadow-[inset_0_-1px_0_#DCE5F5]`}
                        >
                          <button
                            onClick={() => toggleSort(k)}
                            title={`Sort by ${label}`}
                            className={`flex w-full items-center gap-1.5 whitespace-nowrap px-3 py-2.5 text-left text-xs font-bold uppercase tracking-wide ${active ? "text-ol-primary" : "text-ol-navy"} focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-ol-primary`}
                          >
                            {label}
                            <span aria-hidden="true" className={`text-[10px] ${active ? "text-ol-primary" : "text-[#A9B6D3]"}`}>{active ? (sortDir === "asc" ? "▲" : "▼") : "↕"}</span>
                          </button>
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody className={`transition-opacity ${loadingMessages && messages.length ? "opacity-50" : ""}`}>
                  {loadingMessages && (
                    <tr>
                      <td className={`${tdCls} text-ol-primary`} colSpan={7}>
                        <span className="inline-flex items-center gap-2"><Spinner /> Searching...</span>
                      </td>
                    </tr>
                  )}
                  {messages.map((m) => {
                    const isSel = selected.has(m.id);
                    return (
                      <tr
                        key={m.id}
                        onClick={() => openMessage(m.id)}
                        className={`cursor-pointer transition-colors ${m.is_read ? "font-normal" : "font-semibold"} ${
                          isSel ? "bg-[#E3ECFD] hover:bg-[#D9E5FC]" : m.is_read ? "hover:bg-[#F3F7FE]" : "bg-[#F8FAFF] hover:bg-[#F0F5FE]"
                        }`}
                      >
                        <td className={tdCls} onClick={(e) => e.stopPropagation()}>
                          <input
                            type="checkbox"
                            checked={isSel}
                            onChange={() => toggleOne(m.id)}
                            aria-label={`Select email: ${m.subject ?? "(no subject)"}`}
                            className={`h-4 w-4 cursor-pointer rounded accent-ol-primary ${focusRing}`}
                          />
                        </td>
                        <td className={`${tdCls} text-ol-muted`}>{m.received_at ? new Date(m.received_at).toLocaleString() : "-"}</td>
                        <td className={tdCls}>{m.from_name || m.from_email}</td>
                        <td className={tdCls}>{fmtRecips(m.to_recipients)}</td>
                        <td className={tdCls}>{fmtRecips(m.cc_recipients)}</td>
                        <td className={`${tdCls} text-ol-navy`}>
                          {m.folder !== "inbox" && FOLDER_TAG[m.folder] && (
                            <span className={`mr-1.5 inline-block rounded-full px-2 py-px text-[11px] font-bold ${FOLDER_TAG[m.folder].className}`}>
                              {FOLDER_TAG[m.folder].label}
                            </span>
                          )}
                          {m.has_attachments ? <FiPaperclip size={13} aria-label="Has attachment" className="mr-1 inline align-[-1px] text-ol-muted" /> : ""}
                          {m.subject}
                        </td>
                        <td className={tdCls}><ReadBadge read={m.is_read} receivedAt={m.received_at} /></td>
                      </tr>
                    );
                  })}
                  {!messages.length && !loadingMessages && (
                    <tr>
                      <td colSpan={7} className="px-4 py-16 text-center">
                        <div className="mx-auto mb-3 grid h-12 w-12 place-items-center rounded-2xl bg-ol-tint text-ol-primary">
                          <FiInbox size={22} aria-hidden="true" />
                        </div>
                        <div className="font-ol-display text-base font-bold text-ol-navy">No emails found</div>
                        <div className="mt-1 text-sm text-ol-muted">{emptyHint}</div>
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </section>

        {/* ---------- Unseen alert tab ---------- */}
        {/* Kept mounted (only hidden) so its settings load once and are not lost when switching tabs */}
        <section id="panel-alert" role="tabpanel" aria-labelledby="tab-alert" hidden={activeTab !== "alert"}>
          <AlertPanel />
        </section>
      </main>

      {/* ---------- Toast (top right): shows the status of the last action ---------- */}
      <div aria-live="polite" className="pointer-events-none fixed inset-x-4 top-4 z-[60] flex justify-end sm:left-auto sm:right-6 sm:top-6">
        {status && (
          <div
            key={status}
            role={toastIsError ? "alert" : "status"}
            className={`pointer-events-auto flex w-full max-w-[420px] animate-ol-toast-in items-start gap-3 rounded-[14px] border border-l-4 bg-white py-3 pl-4 pr-2 text-sm text-ol-ink shadow-[0_12px_32px_-12px_rgba(20,32,61,.35)] motion-reduce:animate-none ${
              toastIsError ? "border-[#F5C6CE] border-l-ol-danger" : "border-ol-line border-l-ol-primary"
            }`}
          >
            <span className={`mt-0.5 grid h-7 w-7 shrink-0 place-items-center rounded-full ${toastIsError ? "bg-ol-danger-soft text-ol-danger" : toastBusy ? "bg-ol-tint text-ol-primary" : "bg-[#E4F4EA] text-ol-success"}`}>
              {toastBusy ? <Spinner size={13} /> : toastIsError ? <FiAlertCircle size={15} aria-hidden="true" /> : <FiCheck size={15} aria-hidden="true" />}
            </span>
            <span className="min-w-0 flex-1 self-center leading-snug [overflow-wrap:anywhere]">{status}</span>
            <button
              onClick={() => setStatus("")}
              aria-label="Close message"
              title="Close"
              className={`grid h-8 w-8 shrink-0 place-items-center rounded-[9px] text-ol-muted hover:bg-ol-tint hover:text-ol-primary ${focusRing}`}
            >
              <FiX size={16} aria-hidden="true" />
            </button>
          </div>
        )}
      </div>

      {/* ---------- Email detail dialog ---------- */}
      {detailOpen && (
        <div onClick={closeDetail} className="fixed inset-0 z-50 flex items-center justify-center bg-[#14203D]/50 p-4 sm:p-5">
          <div
            onClick={(e) => e.stopPropagation()}
            role="dialog"
            aria-modal="true"
            aria-label={detail?.subject || "Email"}
            className="flex max-h-[85vh] w-full max-w-[800px] flex-col overflow-hidden rounded-[20px] border border-ol-line bg-white shadow-2xl"
          >
            <div className="flex items-start gap-3 border-b border-ol-line px-5 py-4">
              <h3 className="m-0 flex-1 font-ol-display text-lg font-bold text-ol-navy [overflow-wrap:anywhere]">{detailLoading ? "Loading email..." : detail?.subject || "(no subject)"}</h3>
              <button
                onClick={closeDetail}
                aria-label="Close"
                title="Close (Esc)"
                className={`grid h-9 w-9 shrink-0 place-items-center rounded-[11px] bg-ol-tint text-ol-primary hover:bg-[#DAE5FB] ${focusRing}`}
              >
                <FiX size={18} aria-hidden="true" />
              </button>
            </div>
            <div className="overflow-auto p-5">
              {detailLoading || !detail ? (
                <div className="flex items-center justify-center gap-2.5 py-16 text-ol-muted">
                  <Spinner size={22} color="#2563EB" /> Loading email...
                </div>
              ) : (
                <>
                  <dl className="m-0 grid grid-cols-[auto_1fr] gap-x-4 gap-y-1.5 text-sm">
                    <dt className="font-bold text-ol-navy">From:</dt>
                    <dd className="m-0 text-ol-muted [overflow-wrap:anywhere]">{detail.from_name} &lt;{detail.from_email}&gt;</dd>
                    <dt className="font-bold text-ol-navy">To:</dt>
                    <dd className="m-0 text-ol-muted [overflow-wrap:anywhere]">{fmtRecips(detail.to_recipients)}</dd>
                    <dt className="font-bold text-ol-navy">CC:</dt>
                    <dd className="m-0 text-ol-muted [overflow-wrap:anywhere]">{fmtRecips(detail.cc_recipients)}</dd>
                    <dt className="font-bold text-ol-navy">Received:</dt>
                    <dd className="m-0 text-ol-muted">{detail.received_at ? new Date(detail.received_at).toLocaleString() : "-"}</dd>
                    <dt className="font-bold text-ol-navy">Status:</dt>
                    <dd className="m-0"><ReadBadge read={!!detail.is_read} receivedAt={detail.received_at} /></dd>
                  </dl>
                  <hr className="my-4 border-ol-line" />
                  {detail.body_content_type === "html" ? (
                    <iframe sandbox="" srcDoc={detail.body ?? ""} className="h-[400px] w-full border-0" />
                  ) : (
                    <pre className="whitespace-pre-wrap font-ol-sans text-sm">{detail.body}</pre>
                  )}
                  <button className={`${btnPrimary} mt-4`} onClick={closeDetail}>Close</button>
                </>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
