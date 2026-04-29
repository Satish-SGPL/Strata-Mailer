import {
  dailySendEmailLimit,
  maxAttachmentCount,
  maxAttachmentSizeLabel,
  maxTotalAttachmentSizeLabel,
} from "@/lib/outlook/mailer-limits";

const messages: Record<string, string> = {
  config_missing: "Missing Microsoft environment variables. Add them to .env.local before starting the OAuth flow.",
  oauth_failed: "Microsoft login did not complete successfully.",
  session_missing: "The OAuth callback could not find a matching server-side session. Start the login flow again.",
  missing_code: "Microsoft returned to the callback without an authorization code.",
  invalid_state: "The OAuth state check failed. Start the login flow again.",
  token_exchange_failed: "The authorization code could not be exchanged for an access token.",
  profile_fetch_failed: "The signed-in user profile could not be loaded from Microsoft Graph.",
  not_connected: "Connect an Outlook account before sending email.",
  compose_incomplete: "Enter a subject and email body before sending.",
  invalid_recipient: "Enter a valid email address for the recipient.",
  missing_recipients: "Upload a CSV or add manual recipients before sending.",
  missing_csv: "Upload a CSV file before sending.",
  audience_invalid: "Fix the recipient list before sending. Use a valid CSV header or a valid manual email-first format.",
  invalid_tags: "Fix the invalid merge tags. Use only tags created from the uploaded CSV or your manual recipient format.",
  too_many_attachments: `Attach up to ${maxAttachmentCount} files at a time.`,
  attachment_too_large: `Each attachment must be ${maxAttachmentSizeLabel} or smaller.`,
  attachments_total_too_large: `Attachments combined must stay within ${maxTotalAttachmentSizeLabel} per email.`,
  email_send_failed: "Microsoft Graph rejected the send mail request.",
  daily_send_limit_exceeded: `This mailbox has reached the daily limit of ${dailySendEmailLimit} emails sent through this tool. Try again tomorrow or raise the limit with DAILY_SEND_EMAIL_LIMIT.`,
};

export function getMailerErrorMessage(code: string | undefined) {
  if (!code) {
    return "Something went wrong.";
  }

  return messages[code] ?? code;
}
