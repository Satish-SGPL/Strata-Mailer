import { NextResponse } from "next/server";

import { buildHomeUrl } from "@/lib/outlook/app-url";
import { sendEmail } from "@/lib/outlook/oauth";
import { canSendEmailBatch, getMailboxIdentifier, incrementDailySentCount } from "@/lib/outlook/send-stats";
import { applyStatsMailboxCookie } from "@/lib/outlook/stats-mailbox-cookie";
import { getSessionFromRequestCookies } from "@/lib/outlook/session";

export const runtime = "nodejs";

export async function POST(request: Request) {
  const session = await getSessionFromRequestCookies();

  if (!session?.accessToken || !session.profile) {
    return NextResponse.redirect(buildHomeUrl(request.url, { error: "not_connected" }), 303);
  }

  const recipientAddress = session.profile.mail ?? session.profile.userPrincipalName;

  if (!recipientAddress) {
    return NextResponse.redirect(buildHomeUrl(request.url, { error: "email_send_failed" }), 303);
  }

  const mailboxKey = getMailboxIdentifier(session.profile);

  if (!canSendEmailBatch(mailboxKey, 1)) {
    return NextResponse.redirect(buildHomeUrl(request.url, { error: "daily_send_limit_exceeded" }), 303);
  }

  try {
    await sendEmail({
      accessToken: session.accessToken,
      htmlBody: `<p>This is a test email from the Next.js Outlook OAuth proof of concept for ${session.profile.displayName}.</p>`,
      recipientAddress,
      subject: "Outlook OAuth POC Test Email",
    });

    incrementDailySentCount(session.profile);

    const response = NextResponse.redirect(buildHomeUrl(request.url, { status: "email-sent" }), 303);
    applyStatsMailboxCookie(response, session.profile);

    return response;
  } catch (error) {
    console.error("Failed to send Outlook test email.", error);
    return NextResponse.redirect(buildHomeUrl(request.url, { error: "email_send_failed" }), 303);
  }
}
