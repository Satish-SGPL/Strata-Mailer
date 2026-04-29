export { StrataMailer as MailMergeStudio } from "@/components/strata-mailer";
/*
"use client";

import {
  AlertTriangle,
  ArrowRight,
  Check,
  CheckCircle2,
  Copy,
  Download,
  Eye,
  FileSpreadsheet,
  LayoutTemplate,
  MailCheck,
  Send,
  ShieldCheck,
  Sparkles,
  Upload,
  Users,
} from "lucide-react";
import { startTransition, useDeferredValue, useState, type ChangeEvent } from "react";

import {
  applyMergeTemplate,
  csvTemplateColumns,
  csvTemplatePreviewRows,
  defaultMessageTemplate,
  defaultRecipientsInput,
  defaultSubjectTemplate,
  importRecipientsFromCsv,
  parseRecipientLines,
  type MergeRecipient,
} from "@/lib/outlook/mail-merge";

type ProfileSummary = {
  id: string;
  displayName: string;
  userPrincipalName: string;
  mail?: string | null;
};

type Props = {
  errorMessage?: string;
  isConnected: boolean;
  missingEnvVars: string[];
  profile?: ProfileSummary;
  statusMessage?: string;
};

const presets = [
  {
    id: "intro",
    title: "Quick Intro",
    subject: "Quick note for {{company}} from {{name}}",
    message: defaultMessageTemplate,
  },
  {
    id: "follow-up",
    title: "Follow-up",
    subject: "Following up with {{company}}",
    message: "Hello {{firstName}},\n\nI wanted to follow up on my earlier note and see if {{company}} would be open to a short conversation.\n\nRegards,\nStrata Team",
  },
  {
    id: "update",
    title: "Product Update",
    subject: "A new update for {{company}}",
    message: "Hello {{firstName}},\n\nWe have a new update that may be useful for {{company}} and I wanted to share it with you directly.\n\nThanks,\nStrata Team",
  },
] as const;

const csvTemplateHref = "/templates/mail-merge-template.csv";
const mergeTags = ["{{name}}", "{{firstName}}", "{{email}}", "{{company}}"];
const csvTemplateText = [csvTemplateColumns.join(","), ...csvTemplatePreviewRows.map((row) => row.join(","))].join(
  "\n",
);

function fallbackRecipient(profile?: ProfileSummary): MergeRecipient {
  return {
    company: "Northwind Geology",
    email: profile?.mail ?? profile?.userPrincipalName ?? "alex@example.com",
    lineNumber: 1,
    name: profile?.displayName ?? "Alex Rivera",
  };
}
*/

export function MailMergeStudio({
  errorMessage,
  isConnected,
  missingEnvVars,
  profile,
  statusMessage,
}: Props) {
  const [recipientsInput, setRecipientsInput] = useState(defaultRecipientsInput);
  const [subjectTemplate, setSubjectTemplate] = useState(defaultSubjectTemplate);
  const [messageTemplate, setMessageTemplate] = useState(defaultMessageTemplate);
  const [activePresetId, setActivePresetId] = useState<(typeof presets)[number]["id"]>(presets[0].id);
  const [csvStatus, setCsvStatus] = useState<string>();
  const [csvError, setCsvError] = useState<string>();
  const [templateCopied, setTemplateCopied] = useState(false);

  const deferredRecipients = useDeferredValue(recipientsInput);
  const deferredSubject = useDeferredValue(subjectTemplate);
  const deferredMessage = useDeferredValue(messageTemplate);
  const audience = parseRecipientLines(deferredRecipients);
  const previewRecipient = audience.recipients[0] ?? fallbackRecipient(profile);
  const previewSubject = applyMergeTemplate(deferredSubject, previewRecipient);
  const previewMessage = applyMergeTemplate(deferredMessage, previewRecipient);
  const sender = profile?.mail ?? profile?.userPrincipalName ?? "Not connected";
  const sendDisabled = !isConnected || missingEnvVars.length > 0 || audience.recipients.length === 0 || audience.invalidLineNumbers.length > 0;

  function handlePresetSelect(id: string) {
    const preset = presets.find((item) => item.id === id);
    if (!preset) return;
    setActivePresetId(preset.id);
    startTransition(() => {
      setSubjectTemplate(preset.subject);
      setMessageTemplate(preset.message);
    });
  }

  async function handleCopyTemplate() {
    try {
      await navigator.clipboard.writeText(csvTemplateText);
      setTemplateCopied(true);
      window.setTimeout(() => setTemplateCopied(false), 1600);
    } catch (error) {
      console.error("Failed to copy CSV template.", error);
      setCsvError("The CSV template could not be copied. Use the download button instead.");
    }
  }

  async function handleCsvUpload(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) return;
    try {
      const result = importRecipientsFromCsv(await file.text());
      if (result.importedCount === 0) {
        setCsvStatus(undefined);
        setCsvError("No valid recipient rows were found in that CSV file.");
      } else {
        startTransition(() => setRecipientsInput(result.recipientLines));
        setCsvError(undefined);
        const headerSuffix = result.usedHeader ? " Header row detected." : " Imported without a header row.";
        const skippedSuffix =
          result.skippedRowNumbers.length > 0
            ? ` Skipped invalid rows: ${result.skippedRowNumbers.join(", ")}.`
            : "";
        setCsvStatus(
          `Imported ${result.importedCount} recipient${result.importedCount === 1 ? "" : "s"} from CSV.${headerSuffix}${skippedSuffix}`,
        );
      }
    } catch (error) {
      console.error("Failed to import CSV.", error);
      setCsvStatus(undefined);
      setCsvError("The CSV file could not be read. Save it as a standard UTF-8 CSV and try again.");
    }
    event.target.value = "";
  }

  return (
    <main className="min-h-screen px-4 py-6 sm:px-6 lg:px-8">
      <div className="mx-auto max-w-7xl space-y-6">
        <section className="surface-card overflow-hidden bg-slate-950 text-white">
          <div className="bg-[radial-gradient(circle_at_top_left,rgba(34,211,238,0.22),transparent_30%),radial-gradient(circle_at_bottom_right,rgba(168,85,247,0.18),transparent_34%)] px-6 py-8 sm:px-8">
            <div className="grid gap-6 xl:grid-cols-[1.2fr_0.8fr]">
              <div className="space-y-5">
                <div className="chip border-white/15 bg-white/10 text-slate-100"><Sparkles className="h-4 w-4 text-cyan-300" /> Outlook Mail Merge Studio</div>
                <div className="space-y-3">
                  <h1 className="text-4xl font-semibold tracking-tight sm:text-5xl">A clearer, more modern Outlook mail-merge workspace.</h1>
                  <p className="max-w-3xl text-base leading-8 text-slate-300">Upload a CSV, pick a preset, preview the first merged email, and send through Microsoft Graph while tokens stay on the server.</p>
                </div>
                <div className="flex flex-wrap gap-3">
                  <div className="chip border-white/15 bg-white/10 text-slate-100"><ShieldCheck className="h-4 w-4 text-emerald-300" /> Server-side OAuth</div>
                  <div className="chip border-white/15 bg-white/10 text-slate-100"><FileSpreadsheet className="h-4 w-4 text-cyan-300" /> CSV import + template</div>
                </div>
              </div>
              <div className="grid gap-3 sm:grid-cols-3 xl:grid-cols-1">
                <div className="rounded-3xl border border-white/10 bg-white/10 p-5"><p className="text-xs uppercase tracking-[0.18em] text-slate-300">Mailbox</p><p className="mt-2 text-2xl font-semibold">{isConnected ? "Connected" : "Waiting"}</p></div>
                <div className="rounded-3xl border border-white/10 bg-white/10 p-5"><p className="text-xs uppercase tracking-[0.18em] text-slate-300">Recipients</p><p className="mt-2 text-2xl font-semibold">{audience.recipients.length}</p></div>
                <div className="rounded-3xl border border-white/10 bg-white/10 p-5"><p className="text-xs uppercase tracking-[0.18em] text-slate-300">Invalid Rows</p><p className="mt-2 text-2xl font-semibold">{audience.invalidLineNumbers.length}</p></div>
              </div>
            </div>
          </div>
        </section>

        <div className="grid gap-6 xl:grid-cols-[340px_minmax(0,1fr)]">
          <aside className="space-y-6 xl:sticky xl:top-6 xl:self-start">
            <section className="surface-card p-6">
              <div className="mb-4 flex items-center gap-3"><div className="flex h-11 w-11 items-center justify-center rounded-2xl bg-cyan-500/10 text-cyan-700"><MailCheck className="h-5 w-5" /></div><div><p className="text-xs font-semibold uppercase tracking-[0.18em] text-slate-500">Sender</p><h2 className="text-xl font-semibold text-slate-950">Outlook mailbox</h2></div></div>
              <div className="rounded-3xl border border-slate-200 bg-slate-50 p-4"><p className="font-semibold text-slate-950">{profile?.displayName ?? "Connect Outlook"}</p><p className="mt-1 break-all text-sm text-slate-600">{sender}</p></div>
              <div className="mt-4 flex flex-wrap gap-3">
                {!isConnected ? <form action="/api/outlook/connect" method="get"><button className="rounded-full bg-slate-950 px-5 py-3 text-sm font-semibold text-white disabled:cursor-not-allowed disabled:opacity-60" disabled={missingEnvVars.length > 0} type="submit">Connect Outlook</button></form> : <form action="/api/outlook/disconnect" method="post"><button className="rounded-full border border-slate-200 bg-white px-5 py-3 text-sm font-semibold text-slate-900" type="submit">Disconnect</button></form>}
              </div>
            </section>

            <section className="surface-card p-6">
              <div className="mb-4 flex items-center gap-3"><div className="flex h-11 w-11 items-center justify-center rounded-2xl bg-emerald-500/10 text-emerald-700"><FileSpreadsheet className="h-5 w-5" /></div><div><p className="text-xs font-semibold uppercase tracking-[0.18em] text-slate-500">CSV Template</p><h2 className="text-xl font-semibold text-slate-950">Expected format</h2></div></div>
              <div className="grid gap-3 rounded-3xl border border-slate-200 bg-slate-50 p-4 text-sm text-slate-700">
                <div className="flex items-start gap-3 rounded-2xl bg-white px-4 py-3"><CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" /><p>Recommended header row: <span className="font-semibold text-slate-950">name,email,company</span></p></div>
                <div className="flex items-start gap-3 rounded-2xl bg-white px-4 py-3"><CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" /><p>Required field: <span className="font-semibold text-slate-950">email</span></p></div>
                <div className="flex items-start gap-3 rounded-2xl bg-white px-4 py-3"><CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" /><p>Optional fields: <span className="font-semibold text-slate-950">name</span> and <span className="font-semibold text-slate-950">company</span></p></div>
              </div>
              <div className="mt-4 overflow-hidden rounded-3xl border border-slate-200 bg-slate-950 text-slate-100">
                <div className="grid grid-cols-3 border-b border-white/10 bg-white/5 px-4 py-3 text-xs font-semibold uppercase tracking-[0.16em] text-slate-300">{csvTemplateColumns.map((column) => <span key={column}>{column}</span>)}</div>
                {csvTemplatePreviewRows.map((row) => <div className="grid grid-cols-3 gap-3 border-b border-white/10 px-4 py-3 text-sm text-slate-200 last:border-b-0" key={row.join("-")}>{row.map((value) => <span className="truncate" key={value}>{value}</span>)}</div>)}
              </div>
              <pre className="mt-4 overflow-x-auto rounded-3xl bg-slate-900 px-4 py-4 text-xs leading-6 text-cyan-200">{csvTemplateText}</pre>
              <div className="mt-4 flex flex-wrap gap-3">
                <a className="inline-flex items-center gap-2 rounded-full bg-cyan-600 px-5 py-3 text-sm font-semibold text-white" download href={csvTemplateHref}><Download className="h-4 w-4" /> Download template</a>
                <button className="inline-flex items-center gap-2 rounded-full border border-slate-200 bg-white px-5 py-3 text-sm font-semibold text-slate-900" onClick={handleCopyTemplate} type="button">{templateCopied ? <Check className="h-4 w-4" /> : <Copy className="h-4 w-4" />}{templateCopied ? "Copied" : "Copy sample"}</button>
              </div>
            </section>

            <section className="surface-card p-6">
              <p className="text-xs font-semibold uppercase tracking-[0.18em] text-slate-500">Merge tags</p>
              <div className="mt-4 flex flex-wrap gap-2">{mergeTags.map((tag) => <span className="chip" key={tag}>{tag}</span>)}</div>
            </section>
          </aside>

          <form action="/api/outlook/send-email" className="grid gap-6" method="post">
            <section className="surface-card p-6">
              <div className="flex flex-wrap items-center justify-between gap-4">
                <div><p className="text-xs font-semibold uppercase tracking-[0.18em] text-slate-500">Campaign</p><h2 className="mt-2 text-2xl font-semibold text-slate-950">Build, preview, and send</h2></div>
                <div className="chip bg-cyan-50 text-cyan-800"><ShieldCheck className="h-4 w-4" /> Server-only delivery</div>
              </div>
              <div className="mt-4 grid gap-3">
                {missingEnvVars.length > 0 ? <div className="inline-flex items-start gap-3 rounded-3xl border border-rose-200 bg-rose-50 px-4 py-4 text-rose-800"><AlertTriangle className="mt-0.5 h-5 w-5 shrink-0" /><p>Missing environment variables: {missingEnvVars.join(", ")}.</p></div> : null}
                {statusMessage ? <div className="inline-flex items-start gap-3 rounded-3xl border border-emerald-200 bg-emerald-50 px-4 py-4 text-emerald-800"><CheckCircle2 className="mt-0.5 h-5 w-5 shrink-0" /><p>{statusMessage}</p></div> : null}
                {errorMessage ? <div className="inline-flex items-start gap-3 rounded-3xl border border-rose-200 bg-rose-50 px-4 py-4 text-rose-800"><AlertTriangle className="mt-0.5 h-5 w-5 shrink-0" /><p>{errorMessage}</p></div> : null}
              </div>
            </section>

            <div className="grid gap-6 2xl:grid-cols-[1.08fr_0.92fr]">
              <div className="grid gap-6">
                <section className="surface-card p-6">
                  <div className="mb-4 flex flex-wrap items-center justify-between gap-3"><div><p className="text-xs font-semibold uppercase tracking-[0.18em] text-slate-500">Step 1</p><h2 className="mt-2 text-2xl font-semibold text-slate-950">Audience</h2></div><div className="flex gap-2"><button className="rounded-full border border-slate-200 bg-white px-4 py-2 text-sm font-medium text-slate-700" onClick={() => setRecipientsInput(defaultRecipientsInput)} type="button">Use sample</button><button className="rounded-full border border-slate-200 bg-white px-4 py-2 text-sm font-medium text-slate-700" onClick={() => setRecipientsInput("")} type="button">Clear</button></div></div>
                  <div className="mb-4 grid gap-3 rounded-[28px] border border-slate-200 bg-[linear-gradient(135deg,#f8fafc_0%,#eef6ff_100%)] p-5">
                    <div className="flex items-center gap-3"><div className="flex h-10 w-10 items-center justify-center rounded-2xl bg-white text-cyan-700 shadow-sm"><Upload className="h-5 w-5" /></div><div><p className="font-semibold text-slate-950">Import recipients from CSV</p><p className="text-sm text-slate-600">Use the template in the sidebar so the system reads your columns correctly.</p></div></div>
                    <div className="flex flex-wrap gap-3">
                      <label className="inline-flex cursor-pointer items-center gap-2 rounded-full bg-slate-950 px-4 py-3 text-sm font-semibold text-white"><Upload className="h-4 w-4" /> Upload CSV<input accept=".csv,text/csv" className="hidden" onChange={handleCsvUpload} type="file" /></label>
                      <a className="inline-flex items-center gap-2 rounded-full border border-slate-200 bg-white px-4 py-3 text-sm font-semibold text-slate-900" download href={csvTemplateHref}><Download className="h-4 w-4" /> Get CSV template</a>
                    </div>
                  </div>
                  <textarea className="soft-field min-h-[240px] resize-y" name="recipients" onChange={(event) => setRecipientsInput(event.target.value)} placeholder="Asha Patel,asha@example.com,Northwind Geology" required rows={10} value={recipientsInput} />
                  <div className="mt-4 grid gap-3 md:grid-cols-3">
                    <div className="rounded-3xl border border-slate-200 bg-slate-50 px-4 py-4"><p className="text-xs font-semibold uppercase tracking-[0.16em] text-slate-500">Accepted row</p><p className="mt-2 text-sm text-slate-700">`name,email,company`</p></div>
                    <div className="rounded-3xl border border-slate-200 bg-slate-50 px-4 py-4"><p className="text-xs font-semibold uppercase tracking-[0.16em] text-slate-500">Also works</p><p className="mt-2 text-sm text-slate-700">`email` or `name,email`</p></div>
                    <div className="rounded-3xl border border-slate-200 bg-slate-50 px-4 py-4"><p className="text-xs font-semibold uppercase tracking-[0.16em] text-slate-500">Current state</p><p className="mt-2 text-sm text-slate-700">{audience.recipients.length} valid / {audience.invalidLineNumbers.length} invalid</p></div>
                  </div>
                  {csvStatus ? <div className="mt-4 inline-flex items-start gap-3 rounded-3xl border border-emerald-200 bg-emerald-50 px-4 py-4 text-emerald-800"><CheckCircle2 className="mt-0.5 h-5 w-5 shrink-0" /><p>{csvStatus}</p></div> : null}
                  {csvError ? <div className="mt-4 inline-flex items-start gap-3 rounded-3xl border border-rose-200 bg-rose-50 px-4 py-4 text-rose-800"><AlertTriangle className="mt-0.5 h-5 w-5 shrink-0" /><p>{csvError}</p></div> : null}
                  {audience.invalidLineNumbers.length > 0 ? <div className="mt-4 inline-flex items-start gap-3 rounded-3xl border border-amber-200 bg-amber-50 px-4 py-4 text-amber-800"><AlertTriangle className="mt-0.5 h-5 w-5 shrink-0" /><p>Fix invalid audience rows: {audience.invalidLineNumbers.join(", ")}.</p></div> : null}
                </section>

                <section className="surface-card p-6">
                  <div className="mb-4 flex items-center gap-3"><div className="flex h-11 w-11 items-center justify-center rounded-2xl bg-fuchsia-500/10 text-fuchsia-700"><LayoutTemplate className="h-5 w-5" /></div><div><p className="text-xs font-semibold uppercase tracking-[0.18em] text-slate-500">Step 2</p><h2 className="text-2xl font-semibold text-slate-950">Template + content</h2></div></div>
                  <div className="grid gap-3 lg:grid-cols-3">{presets.map((preset) => <button className={`rounded-3xl border p-4 text-left transition ${activePresetId === preset.id ? "border-cyan-300 bg-cyan-50 shadow-[0_14px_30px_rgba(6,182,212,0.10)]" : "border-slate-200 bg-white hover:border-cyan-200 hover:bg-slate-50"}`} key={preset.id} onClick={() => handlePresetSelect(preset.id)} type="button"><div className="flex items-center justify-between gap-3"><p className="font-semibold text-slate-950">{preset.title}</p>{activePresetId === preset.id ? <CheckCircle2 className="h-4 w-4 text-cyan-700" /> : null}</div></button>)}</div>
                  <div className="mt-5 grid gap-4">
                    <input className="soft-field" name="subject" onChange={(event) => setSubjectTemplate(event.target.value)} placeholder="Email subject" required type="text" value={subjectTemplate} />
                    <textarea className="soft-field min-h-[240px] resize-y" name="message" onChange={(event) => setMessageTemplate(event.target.value)} placeholder="Write your message with merge tags" required rows={10} value={messageTemplate} />
                  </div>
                </section>
              </div>

              <div className="grid gap-6">
                <section className="surface-card p-6">
                  <div className="mb-4 flex items-center gap-3"><div className="flex h-11 w-11 items-center justify-center rounded-2xl bg-cyan-500/10 text-cyan-700"><Eye className="h-5 w-5" /></div><div><p className="text-xs font-semibold uppercase tracking-[0.18em] text-slate-500">Step 3</p><h2 className="text-2xl font-semibold text-slate-950">Live preview</h2></div></div>
                  <div className="flex flex-wrap gap-2"><span className="chip"><Users className="h-4 w-4" /> {previewRecipient.name}</span><span className="chip"><FileSpreadsheet className="h-4 w-4" /> {previewRecipient.company || "No company"}</span></div>
                  <div className="mt-4 rounded-[28px] border border-slate-200 bg-[linear-gradient(180deg,rgba(255,255,255,0.98),rgba(241,245,249,0.92))] p-5"><p className="text-xs font-semibold uppercase tracking-[0.18em] text-slate-500">Subject</p><h3 className="mt-3 text-xl font-semibold text-slate-950">{previewSubject}</h3><p className="mt-6 text-xs font-semibold uppercase tracking-[0.18em] text-slate-500">Message</p><pre className="mt-3 whitespace-pre-wrap font-sans text-sm leading-7 text-slate-700">{previewMessage}</pre></div>
                </section>

                <section className="surface-card p-6">
                  <div className="mb-4 flex items-center gap-3"><div className="flex h-11 w-11 items-center justify-center rounded-2xl bg-emerald-500/10 text-emerald-700"><Send className="h-5 w-5" /></div><div><p className="text-xs font-semibold uppercase tracking-[0.18em] text-slate-500">Step 4</p><h2 className="text-2xl font-semibold text-slate-950">Launch</h2></div></div>
                  <ul className="grid gap-3 text-sm leading-6 text-slate-600"><li className="rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3">Ready recipients: <span className="font-semibold text-slate-900">{audience.recipients.length}</span></li><li className="rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3">Invalid rows: <span className="font-semibold text-slate-900">{audience.invalidLineNumbers.length}</span></li><li className="rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3">Sender: <span className="font-semibold text-slate-900">{sender}</span></li></ul>
                  <div className="mt-5 flex items-center justify-between gap-4 rounded-3xl border border-slate-200 bg-slate-50 px-5 py-5"><div><p className="font-semibold text-slate-950">Send up to 25 personalized emails in this run.</p><p className="mt-1 text-sm text-slate-600">Fix invalid rows before the button becomes active.</p></div><button className="inline-flex items-center gap-2 rounded-full bg-slate-950 px-5 py-3 text-sm font-semibold text-white disabled:cursor-not-allowed disabled:opacity-60" disabled={sendDisabled} type="submit">Send Personalized Emails<ArrowRight className="h-4 w-4" /></button></div>
                </section>
              </div>
            </div>
          </form>
        </div>
      </div>
    </main>
  );
}
