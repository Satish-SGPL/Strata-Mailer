"use client";

import Image from "next/image";
import {
  AlertTriangle,
  Bold,
  Check,
  Copy,
  Download,
  FileSignature,
  FileStack,
  ImagePlus,
  Italic,
  Link2,
  Loader2,
  LogIn,
  LogOut,
  Mail,
  Paperclip,
  PenLine,
  Send,
  ShieldCheck,
  Sparkles,
  Tags,
  Underline,
  Upload,
  Users,
} from "lucide-react";
import { useEffect, useRef, useState, type ChangeEvent, type FormEvent } from "react";

import {
  csvTemplateText,
  importRecipientsFromCsv,
  parseManualRecipients,
  stripHtml,
  validateTemplateTags,
} from "@/lib/outlook/mail-merge";
import { getMailerErrorMessage } from "@/lib/outlook/mailer-error-messages";
import {
  formatBytes,
  maxAttachmentBytes,
  maxAttachmentCount,
  maxAttachmentSizeLabel,
  maxTotalAttachmentBytes,
  maxTotalAttachmentSizeLabel,
} from "@/lib/outlook/mailer-limits";

type ProfileSummary = {
  id: string;
  displayName: string;
  userPrincipalName: string;
  mail?: string | null;
};

type Props = {
  dailySendLimit: number;
  dailySentCount: number;
  errorMessage?: string;
  isConnected: boolean;
  missingEnvVars: string[];
  profile?: ProfileSummary;
  statusMessage?: string;
};

const csvTemplateHref = "/templates/mail-merge-template.csv";

const sendStatusPhases = [
  "Preparing personalized messages…",
  "Connecting to your Outlook mailbox…",
  "Sending through Microsoft Graph…",
] as const;

const transitionInteractive = "cursor-pointer transition-all duration-200 ease-out";

const toolbarButtonClassName = [
  "inline-flex h-10 w-10 cursor-pointer items-center justify-center rounded-sm border border-strata-line bg-white text-strata-navy shadow-sm",
  transitionInteractive,
  "hover:border-strata-lime hover:bg-strata-lime/10 hover:text-strata-navy-deep hover:shadow",
  "active:scale-[0.96]",
].join(" ");

const toggleTrackClass =
  "flex gap-1 rounded-sm border border-strata-line bg-strata-cream p-1 shadow-[inset_0_1px_0_rgba(19,63,97,0.06)]";

function toggleSegmentClass(active: boolean) {
  if (active) {
    return `${transitionInteractive} rounded-sm px-4 py-2 text-sm font-semibold bg-strata-navy text-white shadow-sm hover:bg-strata-navy-muted hover:shadow`;
  }
  return `${transitionInteractive} rounded-sm px-4 py-2 text-sm font-semibold text-strata-navy-muted hover:bg-white hover:text-strata-navy hover:shadow-sm`;
}

function escapeHtml(value: string) {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function buildSuggestedSignature(profile?: ProfileSummary) {
  const senderEmail = profile?.mail ?? profile?.userPrincipalName ?? "";
  const identityLines = [
    profile?.displayName ? `<strong>${escapeHtml(profile.displayName)}</strong>` : "",
    senderEmail ? `<a href="mailto:${escapeHtml(senderEmail)}">${escapeHtml(senderEmail)}</a>` : "",
  ].filter(Boolean);

  if (identityLines.length === 0) {
    return "";
  }

  return `<p>Regards,</p><p>${identityLines.join("<br />")}</p>`;
}

function getSignatureStorageKey(sender: string) {
  return `strata-mailer-signature:${sender.trim().toLowerCase() || "default"}`;
}

function getAttachmentKey(file: File) {
  return `${file.name}-${file.size}-${file.lastModified}`;
}

function mergeAttachments(currentFiles: File[], nextFiles: File[]) {
  const merged = new Map(currentFiles.map((file) => [getAttachmentKey(file), file]));

  nextFiles.forEach((file) => {
    merged.set(getAttachmentKey(file), file);
  });

  return Array.from(merged.values());
}

function getAttachmentValidationMessage(files: File[]) {
  if (files.length > maxAttachmentCount) {
    return `Attach up to ${maxAttachmentCount} files at a time.`;
  }

  if (files.some((file) => file.size > maxAttachmentBytes)) {
    return `Each attachment must be ${maxAttachmentSizeLabel} or smaller.`;
  }

  const totalBytes = files.reduce((sum, file) => sum + file.size, 0);

  if (totalBytes > maxTotalAttachmentBytes) {
    return `Attachments combined must stay within ${maxTotalAttachmentSizeLabel} per email.`;
  }

  return undefined;
}

export function StrataMailer({
  dailySendLimit,
  dailySentCount,
  errorMessage,
  isConnected,
  missingEnvVars,
  profile,
  statusMessage,
}: Props) {
  const sender = profile?.mail ?? profile?.userPrincipalName ?? "Not connected";
  const suggestedSignature = buildSuggestedSignature(profile);
  const signatureStorageKey = getSignatureStorageKey(sender);
  const [csvData, setCsvData] = useState("");
  const [csvFileName, setCsvFileName] = useState("");
  const [csvMessage, setCsvMessage] = useState<string>();
  const [csvError, setCsvError] = useState<string>();
  const [audienceMode, setAudienceMode] = useState<"csv" | "manual">("csv");
  const [manualRecipients, setManualRecipients] = useState("");
  const [subject, setSubject] = useState("");
  const [htmlBody, setHtmlBody] = useState("");
  const [signatureHtml, setSignatureHtml] = useState(() => {
    if (typeof window === "undefined") {
      return suggestedSignature;
    }

    return window.localStorage.getItem(signatureStorageKey) ?? suggestedSignature;
  });
  const [attachments, setAttachments] = useState<File[]>([]);
  const [templateCopied, setTemplateCopied] = useState(false);
  const [activeField, setActiveField] = useState<"subject" | "body">("body");
  const [composerMode, setComposerMode] = useState<"visual" | "html">("visual");
  const [importResult, setImportResult] = useState<ReturnType<typeof importRecipientsFromCsv>>();
  const [connectSubmitting, setConnectSubmitting] = useState(false);
  const [sendSubmitting, setSendSubmitting] = useState(false);
  const [sendClientError, setSendClientError] = useState<string | undefined>();
  const [sendingRecipientCount, setSendingRecipientCount] = useState(0);
  const [sendPhaseIndex, setSendPhaseIndex] = useState(0);

  const subjectInputRef = useRef<HTMLInputElement>(null);
  const editorRef = useRef<HTMLDivElement>(null);
  const signatureEditorRef = useRef<HTMLDivElement>(null);
  const htmlTextareaRef = useRef<HTMLTextAreaElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);
  const attachmentInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!editorRef.current) {
      return;
    }

    if (editorRef.current.innerHTML !== htmlBody) {
      editorRef.current.innerHTML = htmlBody;
    }
  }, [htmlBody]);

  useEffect(() => {
    if (!signatureEditorRef.current) {
      return;
    }

    if (signatureEditorRef.current.innerHTML !== signatureHtml) {
      signatureEditorRef.current.innerHTML = signatureHtml;
    }
  }, [signatureHtml]);

  useEffect(() => {
    const input = attachmentInputRef.current;

    if (!input) {
      return;
    }

    if (attachments.length === 0) {
      input.value = "";
      return;
    }

    if (typeof DataTransfer === "undefined") {
      return;
    }

    const dataTransfer = new DataTransfer();

    attachments.forEach((file) => {
      dataTransfer.items.add(file);
    });

    input.files = dataTransfer.files;
  }, [attachments]);

  const manualResult = parseManualRecipients(manualRecipients);
  const activeAudience = audienceMode === "manual" ? manualResult : importResult;
  const tagDefinitions = activeAudience?.tagDefinitions ?? [];
  const subjectValidation = tagDefinitions.length > 0 ? validateTemplateTags(subject, tagDefinitions) : { invalidTags: [], usedTags: [] };
  const bodyValidation = tagDefinitions.length > 0 ? validateTemplateTags(htmlBody, tagDefinitions) : { invalidTags: [], usedTags: [] };
  const signatureValidation = tagDefinitions.length > 0 ? validateTemplateTags(signatureHtml, tagDefinitions) : { invalidTags: [], usedTags: [] };
  const invalidTags = Array.from(new Set([...subjectValidation.invalidTags, ...bodyValidation.invalidTags, ...signatureValidation.invalidTags]));
  const bodyIsEmpty = stripHtml(htmlBody).length === 0;
  const signatureIsEmpty = stripHtml(signatureHtml).length === 0;
  const recipientsReadyCount = activeAudience?.importedCount ?? 0;
  const projectedDailyTotal = dailySentCount + recipientsReadyCount;
  const remainingDailyQuota = Math.max(0, dailySendLimit - dailySentCount);
  const batchExceedsDailyLimit = recipientsReadyCount > remainingDailyQuota;
  const dailyQuotaPercent = Math.min(100, dailySendLimit > 0 ? (dailySentCount / dailySendLimit) * 100 : 0);
  const attachmentBytesTotal = attachments.reduce((sum, file) => sum + file.size, 0);
  const attachmentError = getAttachmentValidationMessage(attachments);
  const manualInputMode = !manualRecipients.trim()
    ? "Email list or email-first rows"
    : manualResult.usedHeader
      ? "Header row detected"
      : manualResult.tagDefinitions.length > 1
        ? "Email-first row format"
        : "Email list";

  useEffect(() => {
    if (typeof window === "undefined") {
      return;
    }

    if (stripHtml(signatureHtml)) {
      window.localStorage.setItem(signatureStorageKey, signatureHtml);
      return;
    }

    window.localStorage.removeItem(signatureStorageKey);
  }, [signatureHtml, signatureStorageKey]);

  const sendDisabled =
    sendSubmitting ||
    !isConnected ||
    missingEnvVars.length > 0 ||
    !activeAudience ||
    activeAudience.importedCount === 0 ||
    (audienceMode === "csv" ? Boolean(importResult && importResult.skippedRowNumbers.length > 0) : manualResult.invalidEntries.length > 0) ||
    Boolean(attachmentError) ||
    invalidTags.length > 0 ||
    !subject.trim() ||
    bodyIsEmpty ||
    batchExceedsDailyLimit ||
    dailySentCount >= dailySendLimit;

  useEffect(() => {
    setSendClientError(undefined);
  }, [subject, htmlBody, signatureHtml, manualRecipients, audienceMode, csvData, attachments]);

  useEffect(() => {
    if (!sendSubmitting) {
      return;
    }

    const previousOverflow = document.body.style.overflow;
    document.body.style.overflow = "hidden";

    return () => {
      document.body.style.overflow = previousOverflow;
    };
  }, [sendSubmitting]);

  useEffect(() => {
    if (!sendSubmitting) {
      return;
    }

    const intervalId = window.setInterval(() => {
      setSendPhaseIndex((index) => (index + 1) % sendStatusPhases.length);
    }, 2600);

    return () => window.clearInterval(intervalId);
  }, [sendSubmitting]);

  async function handleSendFormSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const form = event.currentTarget;

    setSendClientError(undefined);
    setSendingRecipientCount(recipientsReadyCount);
    setSendPhaseIndex(0);
    setSendSubmitting(true);

    try {
      const formData = new FormData(form);
      const response = await fetch("/api/outlook/send-email", {
        method: "POST",
        body: formData,
        credentials: "same-origin",
        headers: { Accept: "application/json" },
      });

      let payload: { ok?: boolean; error?: string; redirect?: string } = {};

      try {
        payload = (await response.json()) as typeof payload;
      } catch {
        setSendClientError(getMailerErrorMessage("email_send_failed"));
        return;
      }

      if (payload.ok && payload.redirect) {
        window.location.assign(payload.redirect);
        return;
      }

      setSendClientError(getMailerErrorMessage(payload.error ?? "email_send_failed"));
    } catch {
      setSendClientError(getMailerErrorMessage("email_send_failed"));
    } finally {
      setSendSubmitting(false);
    }
  }

  function syncEditor() {
    setHtmlBody(editorRef.current?.innerHTML ?? "");
  }

  function syncSignatureEditor() {
    setSignatureHtml(signatureEditorRef.current?.innerHTML ?? "");
  }

  function runEditorCommand(command: string, value?: string) {
    editorRef.current?.focus();
    setActiveField("body");
    document.execCommand(command, false, value);
    syncEditor();
  }

  function handleBoldClick() {
    runEditorCommand("bold");
  }

  function handleItalicClick() {
    runEditorCommand("italic");
  }

  function handleUnderlineClick() {
    runEditorCommand("underline");
  }

  function handleBulletClick() {
    runEditorCommand("insertUnorderedList");
  }

  function handleLinkClick() {
    const url = window.prompt("Enter a link URL");

    if (url) {
      runEditorCommand("createLink", url);
    }
  }

  function handleImagePickerClick() {
    imageInputRef.current?.click();
  }

  function insertTag(tagKey: string) {
    const token = `{{${tagKey}}}`;

    if (activeField === "subject" && subjectInputRef.current) {
      const input = subjectInputRef.current;
      const start = input.selectionStart ?? subject.length;
      const end = input.selectionEnd ?? subject.length;
      const nextValue = `${subject.slice(0, start)}${token}${subject.slice(end)}`;

      setSubject(nextValue);
      requestAnimationFrame(() => {
        input.focus();
        const cursor = start + token.length;
        input.setSelectionRange(cursor, cursor);
      });
      return;
    }

    if (composerMode === "html" && htmlTextareaRef.current) {
      const textarea = htmlTextareaRef.current;
      const start = textarea.selectionStart ?? htmlBody.length;
      const end = textarea.selectionEnd ?? htmlBody.length;
      const nextValue = `${htmlBody.slice(0, start)}${token}${htmlBody.slice(end)}`;

      setHtmlBody(nextValue);
      requestAnimationFrame(() => {
        textarea.focus();
        const cursor = start + token.length;
        textarea.setSelectionRange(cursor, cursor);
      });
      return;
    }

    runEditorCommand("insertText", token);
  }

  async function handleCopyTemplate() {
    await navigator.clipboard.writeText(csvTemplateText);
    setTemplateCopied(true);
    window.setTimeout(() => setTemplateCopied(false), 1400);
  }

  async function handleCsvUpload(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];

    if (!file) {
      return;
    }

    const nextCsvData = await file.text();
    const result = importRecipientsFromCsv(nextCsvData);

    setCsvData(nextCsvData);
    setCsvFileName(file.name);
    setImportResult(result);

    if (!result.usedHeader) {
      setCsvMessage(undefined);
      setCsvError("CSV header not found. Use the Strata template so the file includes an email column header.");
    } else if (result.skippedRowNumbers.length > 0) {
      setCsvMessage(undefined);
      setCsvError(`Fix invalid email rows in the CSV: ${result.skippedRowNumbers.join(", ")}.`);
    } else {
      setCsvError(undefined);
      setCsvMessage(`Loaded ${result.importedCount} recipients from ${file.name}.`);
    }

    event.target.value = "";
  }

  async function handleInlineImage(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];

    if (!file) {
      return;
    }

    const dataUrl = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result ?? ""));
      reader.onerror = () => reject(reader.error);
      reader.readAsDataURL(file);
    });

    runEditorCommand(
      "insertHTML",
      `<img src="${dataUrl}" alt="${file.name}" style="max-width:100%;height:auto;border-radius:16px;margin:12px 0;" />`,
    );
    event.target.value = "";
  }

  function handleAttachmentChange(event: ChangeEvent<HTMLInputElement>) {
    const selectedFiles = Array.from(event.target.files ?? []);

    if (selectedFiles.length === 0) {
      return;
    }

    setAttachments((currentFiles) => mergeAttachments(currentFiles, selectedFiles));
    event.target.value = "";
  }

  function handleAttachmentRemove(fileKey: string) {
    setAttachments((currentFiles) => currentFiles.filter((file) => getAttachmentKey(file) !== fileKey));
  }

  function restoreSuggestedSignature() {
    setSignatureHtml(suggestedSignature);
  }

  return (
    <main className="px-4 py-8 sm:px-6 lg:px-10">
      <div className="mx-auto grid max-w-7xl gap-8 xl:grid-cols-[minmax(0,300px)_minmax(0,1fr)]">
        <aside className="space-y-6 xl:sticky xl:top-8 xl:self-start">
          <section className="overflow-hidden rounded-sm border border-white/10 bg-strata-navy-deep text-white shadow-md">
            <div className="space-y-6 bg-[linear-gradient(180deg,#133f61_0%,#0f2f4a_100%)] p-6">
              <div className="flex flex-col gap-5">
                <div className="rounded-sm border border-white/15 bg-white p-4 shadow-sm">
                  <Image
                    alt="Strata"
                    className="h-auto w-full max-h-[52px] object-contain object-left"
                    height={52}
                    priority
                    src="/strata-logo.png"
                    width={220}
                  />
                </div>
                <div>
                  <p className="text-[10px] font-semibold uppercase tracking-[0.32em] text-strata-lime">Mail merge</p>
                  <h2 className="font-heading mt-2 text-3xl font-semibold tracking-tight text-white">Internal sender</h2>
                  <p className="mt-3 text-sm leading-relaxed text-white/78">
                    Upload a CSV or build your audience manually, use column headers as merge tags, compose once, and send from Outlook.
                  </p>
                </div>
              </div>

              <div className="rounded-sm border border-white/15 bg-white/[0.06] p-4">
                <div className="flex items-center gap-2 text-white">
                  <Mail className="h-4 w-4 shrink-0 text-strata-lime" aria-hidden />
                  <p className="text-[10px] font-semibold uppercase tracking-[0.28em] text-white/85">Connected mailbox</p>
                </div>
                <p className="mt-2 font-semibold text-white">{profile?.displayName ?? "Connect Outlook"}</p>
                <p className="mt-1 break-all text-sm text-white/70">{sender}</p>
              </div>

              <div className="grid gap-3 text-sm text-white/90">
                <div className="rounded-sm border border-white/15 bg-white/[0.06] p-4">
                  <div className="flex items-center gap-2">
                    <FileStack className="h-4 w-4 text-strata-lime" aria-hidden />
                    <p className="font-semibold text-white">CSV template</p>
                  </div>
                  <p className="mt-2 text-white/72">Start with a header row like <span className="text-white/95">name, email, company</span>.</p>
                  <div className="mt-4 flex flex-wrap gap-2">
                    <a
                      className="strata-btn-cta inline-flex items-center gap-2 no-underline active:scale-[0.98]"
                      download
                      href={csvTemplateHref}
                    >
                      <Download className="h-4 w-4" aria-hidden />
                      Download
                    </a>
                    <button
                      className="inline-flex cursor-pointer items-center gap-2 rounded-none border border-white/35 bg-transparent px-4 py-3 text-[10px] font-semibold uppercase tracking-[0.2em] text-white transition-colors hover:border-white hover:bg-white/10 active:scale-[0.98]"
                      onClick={handleCopyTemplate}
                      type="button"
                    >
                      {templateCopied ? <Check className="h-4 w-4" aria-hidden /> : <Copy className="h-4 w-4" aria-hidden />}
                      {templateCopied ? "Copied" : "Copy"}
                    </button>
                  </div>
                </div>

                <div className="rounded-sm border border-white/15 bg-white/[0.06] p-4">
                  <div className="flex items-center gap-2 text-strata-lime">
                    <ShieldCheck className="h-4 w-4 shrink-0" aria-hidden />
                    <span className="font-semibold text-white">Server-side OAuth</span>
                  </div>
                  <p className="mt-2 text-white/72">Tokens stay on the server. Only your form content is posted from the browser.</p>
                </div>

                <div className="rounded-sm border border-white/15 bg-white/[0.06] p-4">
                  <p className="text-[10px] font-semibold uppercase tracking-[0.28em] text-white/60">Daily sent (this tool)</p>
                  <p className="font-heading mt-2 text-3xl font-semibold tabular-nums text-white">
                    {dailySentCount}
                    <span className="ml-1 text-xl font-semibold text-white/50">/ {dailySendLimit}</span>
                  </p>
                  <p className="mt-2 text-sm text-white/72">Count resets daily; limit applies per mailbox signed into this app.</p>
                </div>
              </div>
            </div>
          </section>
        </aside>

        <div className="grid gap-6">
          <section className="surface-card p-6 sm:p-8">
            <div className="flex flex-wrap items-start justify-between gap-4">
              <div className="flex items-start gap-3">
                <span className="strata-section-icon border border-strata-line shadow-sm">
                  <Sparkles className="h-5 w-5" aria-hidden />
                </span>
                <div>
                  <p className="strata-label-caps">Workspace</p>
                  <h2 className="font-heading mt-2 text-3xl font-semibold tracking-tight text-strata-navy sm:text-[2rem]">Mail merge studio</h2>
                  <p className="mt-2 max-w-xl text-sm text-strata-navy-muted">Connect once, then build your audience and send a personalized campaign from your Outlook mailbox.</p>
                  <div className="mt-5 max-w-md">
                    <div className="flex items-baseline justify-between gap-2 text-sm">
                      <span className="font-semibold text-strata-navy">Sent today (this tool)</span>
                      <span className="tabular-nums text-strata-navy-muted">
                        <span className="font-heading text-lg font-semibold text-strata-navy">{dailySentCount}</span>
                        <span className="mx-1 text-strata-navy/50">/</span>
                        <span>{dailySendLimit}</span>
                      </span>
                    </div>
                    <div className="mt-2 h-2 w-full overflow-hidden bg-strata-cream">
                      <div
                        className="h-full bg-strata-lime transition-[width] duration-300"
                        style={{ width: `${dailyQuotaPercent}%` }}
                      />
                    </div>
                    <p className="mt-1.5 text-xs text-strata-navy-muted">
                      {remainingDailyQuota} remaining today. Resets overnight ({dailySendLimit} max per mailbox).
                    </p>
                  </div>
                </div>
              </div>
              {!isConnected ? (
                <form
                  action="/api/outlook/connect"
                  method="get"
                  onSubmit={() => setConnectSubmitting(true)}
                >
                  <button
                    className="strata-btn-cta inline-flex items-center justify-center gap-2 disabled:pointer-events-none min-w-[200px]"
                    disabled={connectSubmitting || missingEnvVars.length > 0}
                    type="submit"
                  >
                    {connectSubmitting ? (
                      <>
                        <Loader2 className="h-4 w-4 animate-spin" aria-hidden />
                        Connecting…
                      </>
                    ) : (
                      <>
                        <LogIn className="h-4 w-4" aria-hidden />
                        Connect Outlook
                      </>
                    )}
                  </button>
                </form>
              ) : (
                <form action="/api/outlook/disconnect" method="post">
                  <button
                    className="inline-flex cursor-pointer items-center gap-2 rounded-none border border-strata-navy/30 bg-white px-5 py-3 text-[10px] font-semibold uppercase tracking-[0.2em] text-strata-navy shadow-sm transition-all hover:border-strata-navy hover:bg-strata-cream active:scale-[0.98]"
                    type="submit"
                  >
                    <LogOut className="h-4 w-4" aria-hidden />
                    Disconnect
                  </button>
                </form>
              )}
            </div>

            <div className="mt-6 grid gap-3">
              {missingEnvVars.length > 0 ? (
                <div className="rounded-sm border border-rose-200/80 bg-rose-50/90 px-4 py-4 text-sm text-rose-900">
                  Missing environment variables: {missingEnvVars.join(", ")}.
                </div>
              ) : null}
              {statusMessage ? (
                <div className="flex gap-3 rounded-sm border border-emerald-200/90 bg-emerald-50/90 px-4 py-4 text-sm text-emerald-900">
                  <Check className="mt-0.5 h-5 w-5 shrink-0 text-emerald-700" aria-hidden />
                  <span>{statusMessage}</span>
                </div>
              ) : null}
              {(sendClientError ?? errorMessage) ? (
                <div className="flex gap-3 rounded-sm border border-rose-200/80 bg-rose-50/90 px-4 py-4 text-sm text-rose-900">
                  <AlertTriangle className="mt-0.5 h-5 w-5 shrink-0 text-rose-600" aria-hidden />
                  <span>{sendClientError ?? errorMessage}</span>
                </div>
              ) : null}
            </div>
          </section>

          <form className="grid gap-6" encType="multipart/form-data" method="post" onSubmit={handleSendFormSubmit}>
            <input name="audienceMode" type="hidden" value={audienceMode} />
            <input name="csvData" type="hidden" value={csvData} />
            <input name="manualRecipients" type="hidden" value={manualRecipients} />
            <input name="htmlBody" type="hidden" value={htmlBody} />
            <input name="signatureHtml" type="hidden" value={signatureHtml} />

          <section className="surface-card p-6 sm:p-8">
            <div className="flex flex-wrap items-start justify-between gap-4">
              <div className="flex items-start gap-3">
                <span className="strata-section-icon border border-strata-line shadow-sm">
                  <Users className="h-5 w-5" aria-hidden />
                </span>
                <div>
                  <h3 className="font-heading text-xl font-semibold text-strata-navy">Recipients</h3>
                  <p className="mt-1 text-sm text-strata-navy-muted">Upload a CSV or paste rows manually—email first, with optional name, company, and custom columns.</p>
                </div>
              </div>
              <div className={toggleTrackClass} role="group" aria-label="Recipient input mode">
                <button className={toggleSegmentClass(audienceMode === "csv")} onClick={() => setAudienceMode("csv")} type="button">
                  CSV
                </button>
                <button className={toggleSegmentClass(audienceMode === "manual")} onClick={() => setAudienceMode("manual")} type="button">
                  Manual
                </button>
              </div>
            </div>

            {audienceMode === "csv" ? (
              <>
                <div className="mt-5 flex flex-wrap items-center justify-between gap-4">
                  <p className="text-sm text-strata-navy-muted">Upload one CSV file. The column names become your valid merge tags.</p>
                  <label
                    className={`inline-flex items-center gap-2 rounded-none bg-strata-navy px-5 py-3 text-[10px] font-semibold uppercase tracking-[0.2em] text-white shadow-sm hover:bg-strata-navy-muted hover:shadow-md active:scale-[0.98] ${transitionInteractive}`}
                  >
                    <Upload className="h-4 w-4" aria-hidden />
                    Upload CSV
                    <input accept=".csv,text/csv" className="hidden" onChange={handleCsvUpload} type="file" />
                  </label>
                </div>

                <div className="mt-5 grid gap-3 md:grid-cols-3">
                  <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4">
                    <p className="text-xs font-semibold uppercase tracking-[0.16em] text-strata-navy-muted">File</p>
                    <p className="mt-2 text-sm text-strata-navy-deep">{csvFileName || "No CSV uploaded yet"}</p>
                  </div>
                  <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4">
                    <p className="text-xs font-semibold uppercase tracking-[0.16em] text-strata-navy-muted">Recipients</p>
                    <p className="font-heading mt-2 text-lg font-semibold tabular-nums text-strata-navy">{importResult?.importedCount ?? 0}</p>
                  </div>
                  <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4">
                    <p className="text-xs font-semibold uppercase tracking-[0.16em] text-strata-navy-muted">Columns</p>
                    <p className="font-heading mt-2 text-lg font-semibold tabular-nums text-strata-navy">{importResult?.tagDefinitions.length ?? 0}</p>
                  </div>
                </div>

                {csvMessage ? <div className="mt-4 rounded-sm border border-emerald-200/90 bg-emerald-50/90 px-4 py-4 text-sm text-emerald-900">{csvMessage}</div> : null}
                {csvError ? <div className="mt-4 rounded-sm border border-rose-200/80 bg-rose-50/90 px-4 py-4 text-sm text-rose-900">{csvError}</div> : null}
              </>
            ) : (
              <>
                <textarea
                  className="soft-field mt-5 min-h-[180px] resize-y"
                  onChange={(event) => setManualRecipients(event.target.value)}
                  placeholder={"email,name,company,designation\nsatish@example.com,Satish Prajapati,Strata,Manager\nteam@example.com,Support Team,Northwind,Operations"}
                  rows={8}
                  value={manualRecipients}
                />
                <div className="mt-4 grid gap-3 md:grid-cols-2">
                  <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4 text-sm text-strata-navy-deep">
                    <p className="text-xs font-semibold uppercase tracking-[0.16em] text-strata-navy-muted">Simple list</p>
                    <p className="mt-2">
                      Use one email per line if you only need the <code className="rounded-md bg-white px-1.5 py-0.5 font-mono text-sm font-semibold text-strata-navy">{`{{email}}`}</code> tag.
                    </p>
                  </div>
                  <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4 text-sm text-strata-navy-deep">
                    <p className="text-xs font-semibold uppercase tracking-[0.16em] text-strata-navy-muted">Structured rows</p>
                    <p className="mt-2">Use <code className="font-mono text-xs">email,name,company</code> or a header row so each column becomes a merge tag.</p>
                  </div>
                </div>
                <div className="mt-5 grid gap-3 md:grid-cols-3">
                  <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4">
                    <p className="text-xs font-semibold uppercase tracking-[0.16em] text-strata-navy-muted">Input</p>
                    <p className="mt-2 text-sm text-strata-navy-deep">{manualInputMode}</p>
                  </div>
                  <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4">
                    <p className="text-xs font-semibold uppercase tracking-[0.16em] text-strata-navy-muted">Recipients</p>
                    <p className="font-heading mt-2 text-lg font-semibold tabular-nums text-strata-navy">{manualResult.importedCount}</p>
                  </div>
                  <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4">
                    <p className="text-xs font-semibold uppercase tracking-[0.16em] text-strata-navy-muted">Available tags</p>
                    <p className="font-heading mt-2 text-lg font-semibold tabular-nums text-strata-navy">{manualResult.tagDefinitions.length}</p>
                  </div>
                </div>
                {manualResult.invalidEntries.length > 0 ? (
                  <div className="mt-4 rounded-sm border border-rose-200/80 bg-rose-50/90 px-4 py-4 text-sm text-rose-900">
                    {manualResult.invalidLineNumbers.length > 0
                      ? `Fix invalid manual rows: ${manualResult.invalidLineNumbers.join(", ")}.`
                      : `Invalid entries: ${manualResult.invalidEntries.join(", ")}`}
                  </div>
                ) : null}
              </>
            )}
          </section>

          <section className="surface-card p-6 sm:p-8">
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div className="flex items-start gap-3">
                <span className="strata-section-icon border border-strata-line shadow-sm">
                  <Tags className="h-5 w-5" aria-hidden />
                </span>
                <div>
                  <h3 className="font-heading text-xl font-semibold text-strata-navy">Merge tags</h3>
                  <p className="mt-1 text-sm text-strata-navy-muted">Click a tag to insert it into the subject line or body.</p>
                </div>
              </div>
            </div>

            <div className="mt-5 flex flex-wrap gap-3">
              {tagDefinitions.length === 0 ? (
                <p className="text-sm text-strata-navy-muted">
                  {audienceMode === "manual"
                    ? "Add manual rows to generate merge tags from the header or email-first column order."
                    : "Upload a CSV to generate tags from its column headers."}
                </p>
              ) : (
                tagDefinitions.map((tag) => (
                  <button
                    className={`chip cursor-pointer border-strata-line shadow-sm hover:-translate-y-px hover:border-strata-lime hover:bg-white hover:text-strata-navy hover:shadow-md active:scale-[0.98] ${transitionInteractive}`}
                    key={tag.key}
                    onClick={() => insertTag(tag.key)}
                    title={tag.header}
                    type="button"
                  >
                    {`{{${tag.key}}}`}
                  </button>
                ))
              )}
            </div>

            {invalidTags.length > 0 ? (
              <div className="mt-4 rounded-sm border border-rose-200/80 bg-rose-50/90 px-4 py-4 text-sm text-rose-900">
                <div className="flex items-start gap-3">
                  <AlertTriangle className="mt-0.5 h-5 w-5 shrink-0" />
                  <div>
                    <p className="font-semibold">Invalid merge tag detected</p>
                    <div className="mt-3 flex flex-wrap gap-2">
                      {invalidTags.map((tag) => (
                        <span className="rounded-sm border border-rose-200/90 bg-white px-3 py-1.5 text-xs font-semibold uppercase tracking-[0.14em] text-rose-900" key={tag}>
                          {tag}
                        </span>
                      ))}
                    </div>
                  </div>
                </div>
              </div>
            ) : null}
          </section>

          <section className="surface-card p-6 sm:p-8">
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div className="flex items-start gap-3">
                <span className="strata-section-icon border border-strata-line shadow-sm">
                  <PenLine className="h-5 w-5" aria-hidden />
                </span>
                <div>
                  <h3 className="font-heading text-xl font-semibold text-strata-navy">Compose email</h3>
                  <p className="mt-1 text-sm text-strata-navy-muted">Rich visual editor or raw HTML when you need full control.</p>
                </div>
              </div>
              <div className={toggleTrackClass} role="group" aria-label="Composer mode">
                <button className={toggleSegmentClass(composerMode === "visual")} onClick={() => setComposerMode("visual")} type="button">
                  Visual
                </button>
                <button className={toggleSegmentClass(composerMode === "html")} onClick={() => setComposerMode("html")} type="button">
                  HTML
                </button>
              </div>
            </div>
            <div className="mt-5 grid gap-4">
              <input
                className="soft-field"
                name="subject"
                onChange={(event) => setSubject(event.target.value)}
                onFocus={() => setActiveField("subject")}
                placeholder="Email subject"
                ref={subjectInputRef}
                required
                type="text"
                value={subject}
              />

              {composerMode === "visual" ? (
                <div className="rounded-sm border border-strata-line bg-strata-cream/50 p-4">
                  <div className="mb-4 flex flex-wrap gap-2">
                    <button className={toolbarButtonClassName} onClick={handleBoldClick} type="button"><Bold className="h-4 w-4" /></button>
                    <button className={toolbarButtonClassName} onClick={handleItalicClick} type="button"><Italic className="h-4 w-4" /></button>
                    <button className={toolbarButtonClassName} onClick={handleUnderlineClick} type="button"><Underline className="h-4 w-4" /></button>
                        <button className={`${toolbarButtonClassName} px-3 font-semibold tabular-nums`} onClick={handleBulletClick} type="button">
                          UL
                        </button>
                    <button className={toolbarButtonClassName} onClick={handleLinkClick} type="button"><Link2 className="h-4 w-4" /></button>
                    <button className={toolbarButtonClassName} onClick={handleImagePickerClick} type="button"><ImagePlus className="h-4 w-4" /></button>
                  </div>

                  <div className="relative min-h-[280px] rounded-sm border border-strata-line bg-white px-4 py-4 shadow-[inset_0_1px_0_rgba(255,255,255,0.8)]">
                    {bodyIsEmpty ? <p className="pointer-events-none absolute left-4 top-4 text-sm text-strata-navy-muted/70">Write your email body here...</p> : null}
                    <div
                      className="min-h-[248px] outline-none [&_a]:font-medium [&_a]:text-strata-navy-muted [&_a]:underline decoration-strata-lime/70 [&_a]:underline-offset-2"
                      contentEditable
                      onFocus={() => setActiveField("body")}
                      onInput={syncEditor}
                      ref={editorRef}
                      suppressContentEditableWarning
                    />
                  </div>
                  <input accept="image/*" className="hidden" onChange={handleInlineImage} ref={imageInputRef} type="file" />
                </div>
              ) : (
                <textarea
                  className="soft-field min-h-[320px] resize-y font-mono text-[13px]"
                  onChange={(event) => setHtmlBody(event.target.value)}
                  onFocus={() => setActiveField("body")}
                  placeholder="<p>Hello {{email}}</p>"
                  ref={htmlTextareaRef}
                  rows={14}
                  value={htmlBody}
                />
              )}
            </div>
          </section>

          <section className="surface-card p-6 sm:p-8">
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div className="flex items-start gap-3">
                <span className="strata-section-icon border border-strata-line shadow-sm">
                  <FileSignature className="h-5 w-5" aria-hidden />
                </span>
                <div>
                  <h3 className="font-heading text-xl font-semibold text-strata-navy">Signature</h3>
                  <p className="mt-1 text-sm text-strata-navy-muted">Prefilled from the connected profile—edit before you send.</p>
                </div>
              </div>
              <div className="flex flex-wrap gap-2">
                <button
                  className="cursor-pointer rounded-sm border border-strata-line bg-white px-4 py-2 text-sm font-semibold text-strata-navy shadow-sm transition-all duration-200 hover:border-strata-navy/20 hover:bg-strata-cream hover:shadow-md active:scale-[0.98] disabled:cursor-not-allowed disabled:opacity-50 disabled:hover:shadow-sm"
                  disabled={!suggestedSignature}
                  onClick={restoreSuggestedSignature}
                  type="button"
                >
                  Use profile
                </button>
                <button
                  className="cursor-pointer rounded-sm border border-strata-line bg-white px-4 py-2 text-sm font-semibold text-strata-navy-muted transition-all duration-200 hover:border-strata-navy/20 hover:bg-strata-cream hover:text-strata-navy hover:shadow-md active:scale-[0.98]"
                  onClick={() => setSignatureHtml("")}
                  type="button"
                >
                  Clear
                </button>
              </div>
            </div>

            <div className="mt-5 rounded-sm border border-strata-line bg-strata-cream/50 p-4">
              <div className="relative min-h-[180px] rounded-sm border border-strata-line bg-white px-4 py-4">
                {signatureIsEmpty ? (
                  <p className="pointer-events-none absolute left-4 top-4 text-sm text-strata-navy-muted/70">Add your email signature here...</p>
                ) : null}
                <div
                  className="min-h-[148px] outline-none [&_a]:font-medium [&_a]:text-strata-navy-muted [&_a]:underline decoration-strata-lime/70 [&_a]:underline-offset-2"
                  contentEditable
                  onInput={syncSignatureEditor}
                  ref={signatureEditorRef}
                  suppressContentEditableWarning
                />
              </div>
            </div>

            <p className="mt-4 text-sm text-strata-navy-muted">
              Outlook&apos;s saved signature is not available here. This block is prefilled from the connected profile; edits are stored in this browser per sender.               Pasted logos are sent as real attachments when possible. If a picture still appears empty for recipients, insert it with the{" "}
              <strong className="text-strata-navy">image</strong> button in the compose toolbar (upload from disk) instead of copying from Outlook.
            </p>
          </section>

          <section className="surface-card p-6 sm:p-8">
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div className="flex items-start gap-3">
                <span className="strata-section-icon border border-strata-line shadow-sm">
                  <Paperclip className="h-5 w-5" aria-hidden />
                </span>
                <div>
                  <h3 className="font-heading text-xl font-semibold text-strata-navy">Attachments</h3>
                  <p className="mt-1 text-sm text-strata-navy-muted">
                    Add files before send. Total size limit {maxTotalAttachmentSizeLabel} per message (proof-of-concept guardrail).
                  </p>
                </div>
              </div>
              <label className={`inline-flex items-center gap-2 rounded-sm border border-strata-line bg-white px-4 py-3 text-sm font-semibold text-strata-navy shadow-sm hover:border-strata-navy/20 hover:bg-strata-cream hover:shadow-md active:scale-[0.98] ${transitionInteractive}`}>
                <Paperclip className="h-4 w-4" aria-hidden />
                Add files
                <input
                  className="hidden"
                  multiple
                  name="attachments"
                  onChange={handleAttachmentChange}
                  ref={attachmentInputRef}
                  type="file"
                />
              </label>
            </div>

            <div className="mt-5 grid gap-3 md:grid-cols-3">
              <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4 text-sm text-strata-navy-deep">
                Files selected: <span className="font-semibold text-strata-navy">{attachments.length}</span>
              </div>
              <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4 text-sm text-strata-navy-deep">
                Total size: <span className="font-semibold text-strata-navy">{formatBytes(attachmentBytesTotal)}</span>
              </div>
              <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4 text-sm text-strata-navy-deep">
                Limit:{" "}
                <span className="font-semibold text-strata-navy">
                  {maxAttachmentCount} files / {maxTotalAttachmentSizeLabel}
                </span>
              </div>
            </div>

            {attachmentError ? <div className="mt-4 rounded-sm border border-rose-200/80 bg-rose-50/90 px-4 py-4 text-sm text-rose-900">{attachmentError}</div> : null}

            <div className="mt-5 grid gap-3">
              {attachments.length === 0 ? (
                <p className="text-sm text-strata-navy-muted">No attachments selected.</p>
              ) : (
                attachments.map((file) => (
                  <div
                    className="flex flex-wrap items-center justify-between gap-3 rounded-sm border border-strata-line bg-strata-cream/40 px-4 py-4"
                    key={getAttachmentKey(file)}
                  >
                    <div className="flex min-w-0 items-center gap-3">
                      <Paperclip className="h-4 w-4 shrink-0 text-strata-navy-muted" aria-hidden />
                      <div className="min-w-0">
                        <p className="truncate text-sm font-semibold text-strata-navy">{file.name}</p>
                        <p className="text-xs text-strata-navy-muted">{formatBytes(file.size)}</p>
                      </div>
                    </div>
                    <button
                      className="cursor-pointer rounded-sm border border-strata-line bg-white px-3 py-2 text-xs font-semibold uppercase tracking-[0.14em] text-strata-navy transition-all duration-200 hover:border-strata-navy/25 hover:bg-strata-cream hover:shadow-sm active:scale-[0.97]"
                      onClick={() => handleAttachmentRemove(getAttachmentKey(file))}
                      type="button"
                    >
                      Remove
                    </button>
                  </div>
                ))
              )}
            </div>
          </section>

          <section className="surface-card relative overflow-hidden border-l-4 border-l-strata-lime p-6 sm:p-8">
            <div className="relative flex flex-wrap items-center justify-between gap-4">
              <div className="flex items-start gap-3">
                <span className="strata-section-icon border border-strata-line bg-white shadow-sm">
                  <Send className="h-5 w-5" aria-hidden />
                </span>
                <div>
                  <p className="strata-label-caps">Ready to send</p>
                  <h3 className="font-heading mt-1 text-2xl font-semibold text-strata-navy">Send campaign</h3>
                  <p className="mt-1 max-w-xl text-sm text-strata-navy-muted">
                    One personalized message per recipient row, delivered from your connected Outlook mailbox.
                  </p>
                </div>
              </div>
              <button
                className="strata-btn-cta inline-flex items-center justify-center gap-2 disabled:pointer-events-none min-w-[160px]"
                disabled={sendDisabled}
                type="submit"
              >
                Send now
                <Send className="h-4 w-4" aria-hidden />
              </button>
            </div>

            {batchExceedsDailyLimit || dailySentCount >= dailySendLimit ? (
              <div className="relative mt-4 rounded-sm border border-amber-200/90 bg-amber-50 px-4 py-3 text-sm text-amber-950">
                {dailySentCount >= dailySendLimit ? (
                  <>Daily limit of {dailySendLimit} emails for this mailbox has been reached. Sending is blocked until the counter resets.</>
                ) : (
                  <>
                    This batch has {recipientsReadyCount} recipient{recipientsReadyCount === 1 ? "" : "s"}, but only {remainingDailyQuota}{" "}
                    send{remainingDailyQuota === 1 ? "" : "s"} left today. Shrink the list or try again tomorrow.
                  </>
                )}
              </div>
            ) : null}

            <div className="relative mt-6 grid gap-3 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-6">
              <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4 text-sm text-strata-navy-deep">
                Mailbox: <span className="font-semibold text-strata-navy">{isConnected ? "Connected" : "Not connected"}</span>
              </div>
              <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4 text-sm text-strata-navy-deep">
                Sent today:{" "}
                <span className="font-heading font-semibold tabular-nums text-strata-navy">
                  {dailySentCount} / {dailySendLimit}
                </span>
              </div>
              <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4 text-sm text-strata-navy-deep">
                This batch: <span className="font-heading font-semibold tabular-nums text-strata-navy">{recipientsReadyCount}</span>
              </div>
              <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4 text-sm text-strata-navy-deep">
                After send:{" "}
                <span
                  className={`font-heading font-semibold tabular-nums ${projectedDailyTotal > dailySendLimit ? "text-rose-700" : "text-strata-navy"}`}
                >
                  {projectedDailyTotal} / {dailySendLimit}
                </span>
              </div>
              <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4 text-sm text-strata-navy-deep">
                Remaining: <span className="font-heading font-semibold tabular-nums text-strata-navy">{remainingDailyQuota}</span>
              </div>
              <div className="rounded-sm border border-strata-line bg-strata-cream/60 px-4 py-4 text-sm text-strata-navy-deep">
                Invalid tags: <span className="font-heading font-semibold tabular-nums text-strata-navy">{invalidTags.length}</span>
              </div>
            </div>
          </section>
          </form>
        </div>
      </div>

      {sendSubmitting ? (
        <div
          aria-labelledby="strata-sending-title"
          aria-modal="true"
          className="fixed inset-0 z-[300] flex items-center justify-center p-4 sm:p-6"
          role="dialog"
        >
          <div aria-hidden className="absolute inset-0 bg-strata-navy-deep/80 backdrop-blur-md" />
          <div className="relative w-full max-w-md overflow-hidden rounded-sm border border-white/15 bg-white/95 shadow-[0_32px_80px_rgba(12,26,46,0.35)]">
            <div className="absolute inset-x-0 top-0 h-1 bg-gradient-to-r from-transparent via-strata-lime to-transparent opacity-90" />
            <div className="px-8 pb-8 pt-10 text-center sm:px-10">
              <div className="relative mx-auto flex h-[5.5rem] w-[5.5rem] items-center justify-center">
                <div
                  aria-hidden
                  className="absolute inset-0 rounded-full border-2 border-strata-lime/25 border-t-strata-lime border-r-transparent animate-spin"
                  style={{ animationDuration: "0.95s" }}
                />
                <Send className="relative z-[1] h-10 w-10 text-strata-navy" aria-hidden />
              </div>
              <p className="mt-6 text-[10px] font-semibold uppercase tracking-[0.35em] text-strata-navy-muted">Sending campaign</p>
              <h2 className="font-heading mt-2 text-2xl font-semibold tracking-tight text-strata-navy" id="strata-sending-title">
                Delivering your mail merge
              </h2>
              <p className="mt-6 text-4xl font-semibold tabular-nums tracking-tight text-strata-navy sm:text-5xl">{sendingRecipientCount}</p>
              <p className="mt-1 text-sm font-medium text-strata-navy-muted">
                recipient{sendingRecipientCount === 1 ? "" : "s"} in this batch
              </p>
              <div className="mt-6 grid grid-cols-2 gap-3 text-left text-xs text-strata-navy-deep sm:text-sm">
                <div className="rounded-sm border border-strata-line bg-strata-cream/80 px-3 py-2.5">
                  <p className="text-[10px] font-semibold uppercase tracking-wider text-strata-navy-muted">Sent today (before)</p>
                  <p className="font-heading mt-1 text-lg font-semibold tabular-nums text-strata-navy">{dailySentCount}</p>
                </div>
                <div className="rounded-sm border border-strata-line bg-strata-cream/80 px-3 py-2.5">
                  <p className="text-[10px] font-semibold uppercase tracking-wider text-strata-navy-muted">Daily limit</p>
                  <p className="font-heading mt-1 text-lg font-semibold tabular-nums text-strata-navy">{dailySendLimit}</p>
                </div>
              </div>
              <div className="strata-send-shimmer-track mt-7">
                <div className="strata-send-shimmer-fill" />
              </div>
              <p className="mt-5 min-h-[2.75rem] text-sm leading-relaxed text-strata-navy-muted transition-opacity duration-300">
                {sendStatusPhases[sendPhaseIndex]}
              </p>
              <p className="mt-2 flex items-center justify-center gap-2 text-xs text-strata-navy-muted/80">
                <Loader2 className="h-3.5 w-3.5 animate-spin shrink-0 text-strata-lime" aria-hidden />
                Please keep this tab open until finished.
              </p>
            </div>
          </div>
        </div>
      ) : null}
    </main>
  );
}
