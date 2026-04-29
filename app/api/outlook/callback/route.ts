import { NextResponse } from "next/server";

import { buildHomeUrl } from "@/lib/outlook/app-url";
import { exchangeCodeForToken, fetchSignedInUser } from "@/lib/outlook/oauth";
import { applyStatsMailboxCookie } from "@/lib/outlook/stats-mailbox-cookie";
import {
  applySessionCookie,
  clearPendingOAuthRequest,
  getSession,
  readSessionIdFromRequestCookies,
} from "@/lib/outlook/session";

export const runtime = "nodejs";

export async function GET(request: Request) {
  const requestUrl = new URL(request.url);
  const oauthError = requestUrl.searchParams.get("error");

  if (oauthError) {
    return NextResponse.redirect(buildHomeUrl(request.url, { error: "oauth_failed" }));
  }

  const code = requestUrl.searchParams.get("code");
  const state = requestUrl.searchParams.get("state");

  if (!code) {
    return NextResponse.redirect(buildHomeUrl(request.url, { error: "missing_code" }));
  }

  const sessionId = await readSessionIdFromRequestCookies();
  const session = getSession(sessionId);

  if (!session || !session.oauthState || !session.codeVerifier) {
    return NextResponse.redirect(buildHomeUrl(request.url, { error: "session_missing" }));
  }

  if (!state || session.oauthState !== state) {
    clearPendingOAuthRequest(session);
    return NextResponse.redirect(buildHomeUrl(request.url, { error: "invalid_state" }));
  }

  let tokenResult;

  try {
    tokenResult = await exchangeCodeForToken({
      code,
      codeVerifier: session.codeVerifier,
    });
  } catch (error) {
    console.error("Failed to exchange authorization code for token.", error);
    clearPendingOAuthRequest(session);
    return NextResponse.redirect(buildHomeUrl(request.url, { error: "token_exchange_failed" }));
  }

  try {
    session.profile = await fetchSignedInUser(tokenResult.accessToken);
  } catch (error) {
    console.error("Failed to fetch signed-in Outlook profile.", error);
    clearPendingOAuthRequest(session);
    return NextResponse.redirect(buildHomeUrl(request.url, { error: "profile_fetch_failed" }));
  }

  session.accessToken = tokenResult.accessToken;
  session.accessTokenExpiresAt = tokenResult.expiresAt;
  clearPendingOAuthRequest(session);

  const response = NextResponse.redirect(buildHomeUrl(request.url, { status: "connected" }));
  applySessionCookie(response, session.sessionId);
  applyStatsMailboxCookie(response, session.profile);

  return response;
}
