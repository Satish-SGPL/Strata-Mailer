import { cookies } from "next/headers";
import type { NextResponse } from "next/server";

import { getMailboxIdentifier } from "@/lib/outlook/send-stats";
import type { OutlookProfile } from "@/lib/outlook/session";

export const statsMailboxCookieName = "strata_stats_mailbox";

const maxAgeSeconds = 60 * 60 * 24 * 400;

function cookieBaseOptions() {
  return {
    httpOnly: true,
    sameSite: "lax" as const,
    secure: process.env.NODE_ENV === "production",
    path: "/",
    maxAge: maxAgeSeconds,
  };
}

export function applyStatsMailboxCookie(response: NextResponse, profile: OutlookProfile | undefined) {
  const mailbox = getMailboxIdentifier(profile);

  if (!mailbox) {
    return;
  }

  response.cookies.set({
    name: statsMailboxCookieName,
    value: mailbox,
    ...cookieBaseOptions(),
  });
}

export async function readStatsMailboxFromCookies() {
  const store = await cookies();
  const raw = store.get(statsMailboxCookieName)?.value?.trim().toLowerCase() ?? "";

  return raw;
}
