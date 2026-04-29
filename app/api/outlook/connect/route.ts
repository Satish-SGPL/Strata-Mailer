import { NextResponse } from "next/server";

import { buildHomeUrl } from "@/lib/outlook/app-url";
import { buildAuthorizeUrl, createPkcePair, createStateToken } from "@/lib/outlook/oauth";
import {
  applySessionCookie,
  getOrCreateSession,
  readSessionIdFromRequestCookies,
} from "@/lib/outlook/session";

export const runtime = "nodejs";

export async function GET(request: Request) {
  try {
    const existingSessionId = await readSessionIdFromRequestCookies();
    const session = getOrCreateSession(existingSessionId);
    const state = createStateToken();
    const { codeChallenge, codeVerifier } = createPkcePair();

    session.oauthState = state;
    session.codeVerifier = codeVerifier;

    const response = NextResponse.redirect(buildAuthorizeUrl({ codeChallenge, state }));
    applySessionCookie(response, session.sessionId);

    return response;
  } catch (error) {
    console.error("Failed to start Outlook OAuth flow.", error);
    return NextResponse.redirect(buildHomeUrl(request.url, { error: "config_missing" }));
  }
}
