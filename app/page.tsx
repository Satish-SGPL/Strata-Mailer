import { StrataMailer } from "@/components/strata-mailer";
import { getMissingMicrosoftEnvVars } from "@/lib/outlook/config";
import { dailySendEmailLimit } from "@/lib/outlook/mailer-limits";
import { getMailerErrorMessage } from "@/lib/outlook/mailer-error-messages";
import { getDailySentCountByMailboxKey, getMailboxIdentifier } from "@/lib/outlook/send-stats";
import { getSessionFromRequestCookies } from "@/lib/outlook/session";
import { readStatsMailboxFromCookies } from "@/lib/outlook/stats-mailbox-cookie";

export const dynamic = "force-dynamic";

type SearchParams = Record<string, string | string[] | undefined>;

type HomePageProps = {
  searchParams?: Promise<SearchParams>;
};

function getStatusMessage(
  status: string | undefined,
  count: string | undefined,
  dailySentCount: number,
) {
  if (!status) {
    return undefined;
  }

  if (status === "merge-sent") {
    const recipientCount = Number(count);

    if (Number.isFinite(recipientCount) && recipientCount > 0) {
      return `Mail merge completed successfully for ${recipientCount} recipient${recipientCount === 1 ? "" : "s"}. Sent today: ${dailySentCount}.`;
    }

    return `Mail merge completed successfully. Sent today: ${dailySentCount}.`;
  }

  const statusMessages: Record<string, string> = {
    connected: "Outlook connected. The Microsoft Graph profile is loaded and ready to send email.",
    disconnected: "Outlook has been disconnected from this browser session.",
    "email-sent": `Email sent successfully from the signed-in Outlook mailbox. Sent today: ${dailySentCount}.`,
  };

  return statusMessages[status] ?? status;
}

function pickFirst(value: string | string[] | undefined) {
  if (Array.isArray(value)) {
    return value[0];
  }

  return value;
}

export default async function Home({ searchParams }: HomePageProps) {
  const params = (await searchParams) ?? {};
  const status = pickFirst(params.status);
  const count = pickFirst(params.count);
  const error = pickFirst(params.error);

  const missingEnvVars = getMissingMicrosoftEnvVars();
  const session = await getSessionFromRequestCookies();
  const isConnected = Boolean(session?.accessToken && session.profile);
  const profile = isConnected ? session?.profile : undefined;
  const statsMailboxKey = getMailboxIdentifier(profile) || (await readStatsMailboxFromCookies());
  const dailySentCount = getDailySentCountByMailboxKey(statsMailboxKey);

  return (
    <StrataMailer
      dailySendLimit={dailySendEmailLimit}
      dailySentCount={dailySentCount}
      errorMessage={error ? getMailerErrorMessage(error) : undefined}
      isConnected={isConnected}
      missingEnvVars={missingEnvVars}
      profile={profile}
      statusMessage={getStatusMessage(status, count, dailySentCount)}
    />
  );
}
