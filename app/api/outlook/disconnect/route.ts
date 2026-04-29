import { NextResponse } from "next/server";

import { buildHomeUrl } from "@/lib/outlook/app-url";
import { applyStatsMailboxCookie } from "@/lib/outlook/stats-mailbox-cookie";
import {
  clearSessionCookie,
  destroySession,
  getSessionFromRequestCookies,
  readSessionIdFromRequestCookies,
} from "@/lib/outlook/session";

export const runtime = "nodejs";

export async function POST(request: Request) {
  const session = await getSessionFromRequestCookies();
  const profile = session?.profile;
  const sessionId = await readSessionIdFromRequestCookies();
  destroySession(sessionId);

  const response = NextResponse.redirect(buildHomeUrl(request.url, { status: "disconnected" }), 303);
  if (profile) {
    applyStatsMailboxCookie(response, profile);
  }
  clearSessionCookie(response);

  return response;
}
