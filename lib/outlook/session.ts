import crypto from "node:crypto";

import { cookies } from "next/headers";
import type { NextResponse } from "next/server";

export const outlookSessionCookieName = "outlook_session";

export type OutlookProfile = {
  id: string;
  displayName: string;
  userPrincipalName: string;
  mail?: string | null;
};

export type OutlookSession = {
  sessionId: string;
  oauthState?: string;
  codeVerifier?: string;
  accessToken?: string;
  accessTokenExpiresAt?: number;
  profile?: OutlookProfile;
};

declare global {
  var __outlookSessionStore: Map<string, OutlookSession> | undefined;
}

const sessionStore = globalThis.__outlookSessionStore ?? new Map<string, OutlookSession>();
globalThis.__outlookSessionStore = sessionStore;

function createSessionId() {
  return crypto.randomUUID();
}

function clearExpiredAccessToken(session: OutlookSession) {
  if (session.accessTokenExpiresAt && session.accessTokenExpiresAt <= Date.now()) {
    delete session.accessToken;
    delete session.accessTokenExpiresAt;
    delete session.profile;
  }

  return session;
}

export function getSession(sessionId: string | undefined) {
  if (!sessionId) {
    return undefined;
  }

  const session = sessionStore.get(sessionId);

  return session ? clearExpiredAccessToken(session) : undefined;
}

export function getOrCreateSession(sessionId: string | undefined) {
  const existingSession = getSession(sessionId);

  if (existingSession) {
    return existingSession;
  }

  const nextSession: OutlookSession = {
    sessionId: createSessionId(),
  };

  sessionStore.set(nextSession.sessionId, nextSession);
  return nextSession;
}

export function clearPendingOAuthRequest(session: OutlookSession) {
  delete session.oauthState;
  delete session.codeVerifier;
}

export async function readSessionIdFromRequestCookies() {
  const cookieStore = await cookies();
  return cookieStore.get(outlookSessionCookieName)?.value;
}

export async function getSessionFromRequestCookies() {
  const sessionId = await readSessionIdFromRequestCookies();
  return getSession(sessionId);
}

export function destroySession(sessionId: string | undefined) {
  if (!sessionId) {
    return;
  }

  sessionStore.delete(sessionId);
}

export function applySessionCookie(response: NextResponse, sessionId: string) {
  response.cookies.set({
    name: outlookSessionCookieName,
    value: sessionId,
    httpOnly: true,
    sameSite: "lax",
    secure: process.env.NODE_ENV === "production",
    path: "/",
  });
}

export function clearSessionCookie(response: NextResponse) {
  response.cookies.set({
    name: outlookSessionCookieName,
    value: "",
    httpOnly: true,
    sameSite: "lax",
    secure: process.env.NODE_ENV === "production",
    path: "/",
    maxAge: 0,
  });
}
