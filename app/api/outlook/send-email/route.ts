import { NextResponse } from "next/server";

import { buildHomeUrl } from "@/lib/outlook/app-url";
import {
  maxAttachmentBytes,
  maxAttachmentCount,
  maxTotalAttachmentBytes,
} from "@/lib/outlook/mailer-limits";
import {
  applyMergeTemplate,
  appendSignatureHtml,
  importRecipientsFromCsv,
  parseManualRecipients,
  stripHtml,
  validateTemplateTags,
} from "@/lib/outlook/mail-merge";
import { promoteDataUriImagesToInlineAttachments } from "@/lib/outlook/inline-images";
import { sendEmail } from "@/lib/outlook/oauth";
import {
  canSendEmailBatch,
  getMailboxIdentifier,
  incrementDailySentCount,
} from "@/lib/outlook/send-stats";
import { applyStatsMailboxCookie } from "@/lib/outlook/stats-mailbox-cookie";
import { getSessionFromRequestCookies } from "@/lib/outlook/session";

export const runtime = "nodejs";

/** Min/max gap between successive sends (ms). Avoids blasting Graph in one burst. */
const INTER_SEND_GAP_MIN_MS = 15_000;
const INTER_SEND_GAP_MAX_MS = 20_000;

function sleep(ms: number) {
  return new Promise<void>((resolve) => {
    setTimeout(resolve, ms);
  });
}

function randomInterSendDelayMs() {
  const span = INTER_SEND_GAP_MAX_MS - INTER_SEND_GAP_MIN_MS;
  return INTER_SEND_GAP_MIN_MS + Math.floor(Math.random() * (span + 1));
}

function wantsJsonResponse(request: Request) {
  return request.headers.get("Accept")?.includes("application/json") === true;
}

type JsonErrorBody = { ok: false; error: string };
type JsonSuccessBody = { ok: true; redirect: string; count: string };

function jsonError(error: string, status = 400) {
  return NextResponse.json({ ok: false, error } satisfies JsonErrorBody, { status });
}

function jsonSuccess(redirect: string, count: number, sessionProfile: NonNullable<
  Awaited<ReturnType<typeof getSessionFromRequestCookies>>
>["profile"]) {
  const response = NextResponse.json({
    ok: true,
    count: String(count),
    redirect,
  } satisfies JsonSuccessBody);
  if (sessionProfile) {
    applyStatsMailboxCookie(response, sessionProfile);
  }
  return response;
}

function redirectError(request: Request, error: string) {
  return NextResponse.redirect(buildHomeUrl(request.url, { error }).href, 303);
}

function getStringField(formData: FormData, key: string) {
  const value = formData.get(key);

  if (typeof value !== "string") {
    return "";
  }

  return value;
}

export async function POST(request: Request) {
  const jsonMode = wantsJsonResponse(request);
  const session = await getSessionFromRequestCookies();

  if (!session?.accessToken || !session.profile) {
    if (jsonMode) {
      return jsonError("not_connected", 401);
    }
    return redirectError(request, "not_connected");
  }

  const formData = await request.formData();
  const audienceMode = getStringField(formData, "audienceMode").trim() === "manual" ? "manual" : "csv";
  const csvData = getStringField(formData, "csvData");
  const manualRecipients = getStringField(formData, "manualRecipients");
  const subject = getStringField(formData, "subject").trim();
  const htmlBody = getStringField(formData, "htmlBody");
  const signatureHtml = getStringField(formData, "signatureHtml");
  const attachmentFiles = formData
    .getAll("attachments")
    .filter((value): value is File => value instanceof File && value.size > 0);

  const fail = (code: string) => (jsonMode ? jsonError(code) : redirectError(request, code));

  if (!subject || !stripHtml(htmlBody)) {
    return fail("compose_incomplete");
  }

  let parsedAudience:
    | ReturnType<typeof importRecipientsFromCsv>
    | ReturnType<typeof parseManualRecipients>;

  if (audienceMode === "manual") {
    if (!manualRecipients.trim()) {
      return fail("missing_recipients");
    }

    parsedAudience = parseManualRecipients(manualRecipients);

    if (parsedAudience.invalidEntries.length > 0 || parsedAudience.recipients.length === 0) {
      return fail("audience_invalid");
    }
  } else {
    if (!csvData) {
      return fail("missing_csv");
    }

    parsedAudience = importRecipientsFromCsv(csvData);

    if (
      !parsedAudience.usedHeader ||
      parsedAudience.skippedRowNumbers.length > 0 ||
      parsedAudience.recipients.length === 0
    ) {
      return fail("audience_invalid");
    }
  }

  const mailboxKey = getMailboxIdentifier(session.profile);

  if (!canSendEmailBatch(mailboxKey, parsedAudience.recipients.length)) {
    return fail("daily_send_limit_exceeded");
  }

  const subjectValidation = validateTemplateTags(subject, parsedAudience.tagDefinitions);
  const bodyValidation = validateTemplateTags(htmlBody, parsedAudience.tagDefinitions);
  const signatureValidation = validateTemplateTags(signatureHtml, parsedAudience.tagDefinitions);

  if (
    subjectValidation.invalidTags.length > 0 ||
    bodyValidation.invalidTags.length > 0 ||
    signatureValidation.invalidTags.length > 0
  ) {
    return fail("invalid_tags");
  }

  if (attachmentFiles.length > maxAttachmentCount) {
    return fail("too_many_attachments");
  }

  if (attachmentFiles.some((file) => file.size > maxAttachmentBytes)) {
    return fail("attachment_too_large");
  }

  const totalAttachmentBytes = attachmentFiles.reduce((sum, file) => sum + file.size, 0);

  if (totalAttachmentBytes > maxTotalAttachmentBytes) {
    return fail("attachments_total_too_large");
  }

  try {
    const attachments = await Promise.all(
      attachmentFiles.map(async (file) => ({
        contentBytes: Buffer.from(await file.arrayBuffer()),
        contentType: file.type || "application/octet-stream",
        name: file.name,
        size: file.size,
      })),
    );

    const recipients = parsedAudience.recipients;
    for (let i = 0; i < recipients.length; i++) {
      const recipient = recipients[i];
      const mergedHtml = appendSignatureHtml(
        applyMergeTemplate(htmlBody, recipient),
        applyMergeTemplate(signatureHtml, recipient),
      );
      const { html: htmlForSend, inlineAttachments } = promoteDataUriImagesToInlineAttachments(mergedHtml);

      await sendEmail({
        accessToken: session.accessToken,
        attachments,
        htmlBody: htmlForSend,
        inlineImages: inlineAttachments,
        recipientAddress: recipient.email,
        subject: applyMergeTemplate(subject, recipient),
      });

      incrementDailySentCount(session.profile);

      if (i < recipients.length - 1) {
        await sleep(randomInterSendDelayMs());
      }
    }

    const redirect = buildHomeUrl(request.url, {
      count: String(parsedAudience.recipients.length),
      status: "merge-sent",
    }).href;

    if (jsonMode) {
      return jsonSuccess(redirect, parsedAudience.recipients.length, session.profile);
    }

    const response = NextResponse.redirect(redirect, 303);
    applyStatsMailboxCookie(response, session.profile);

    return response;
  } catch (error) {
    console.error("Failed to send Outlook email.", error);
    return fail("email_send_failed");
  }
}
