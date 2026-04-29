import crypto from "node:crypto";

import { getMicrosoftConfig } from "@/lib/outlook/config";
import type { OutlookProfile } from "@/lib/outlook/session";

const authorizeBaseUrl = "https://login.microsoftonline.com";
const graphBaseUrl = "https://graph.microsoft.com/v1.0";
const scope = "openid profile email User.Read Mail.Send";

type TokenResult = {
  accessToken: string;
  expiresAt: number;
};

type ExchangeCodeParams = {
  code: string;
  codeVerifier: string;
};

type EmailAttachment = {
  contentBytes: Buffer;
  contentType: string;
  name: string;
  size: number;
};

type GraphFileAttachment = {
  "@odata.type": string;
  contentBytes: string;
  contentType: string;
  name: string;
  isInline?: boolean;
  contentId?: string;
};

type InlineImageForSend = {
  contentBytes: Buffer;
  contentId: string;
  contentType: string;
  name: string;
};

type SendEmailParams = {
  accessToken: string;
  attachments?: EmailAttachment[];
  htmlBody: string;
  inlineImages?: InlineImageForSend[];
  recipientAddress: string;
  subject: string;
};

function toBase64Url(buffer: Buffer) {
  return buffer
    .toString("base64")
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/g, "");
}

async function getResponseError(response: Response) {
  const body = await response.text();

  if (!body) {
    return `Request failed with status ${response.status}.`;
  }

  try {
    const parsed = JSON.parse(body) as {
      error?: string | { message?: string };
      error_description?: string;
    };

    if (parsed.error_description) {
      return parsed.error_description;
    }

    if (typeof parsed.error === "string") {
      return parsed.error;
    }

    if (parsed.error && typeof parsed.error === "object" && parsed.error.message) {
      return parsed.error.message;
    }
  } catch {
    return body;
  }

  return `Request failed with status ${response.status}.`;
}

function buildMessagePayload({
  attachments,
  htmlBody,
  inlineImages,
  recipientAddress,
  subject,
}: {
  attachments?: EmailAttachment[];
  htmlBody: string;
  inlineImages?: InlineImageForSend[];
  recipientAddress: string;
  subject: string;
}) {
  const inlineAsGraph: GraphFileAttachment[] =
    inlineImages?.map((image) => ({
      "@odata.type": "#microsoft.graph.fileAttachment",
      contentBytes: image.contentBytes.toString("base64"),
      contentType: image.contentType,
      name: image.name,
      isInline: true,
      contentId: image.contentId,
    })) ?? [];

  const fileAsGraph: GraphFileAttachment[] =
    attachments?.map((attachment) => ({
      "@odata.type": "#microsoft.graph.fileAttachment",
      contentBytes: attachment.contentBytes.toString("base64"),
      contentType: attachment.contentType,
      name: attachment.name,
    })) ?? [];

  const allAttachments = [...inlineAsGraph, ...fileAsGraph];

  return {
    subject,
    body: {
      contentType: "HTML",
      content: htmlBody,
    },
    toRecipients: [
      {
        emailAddress: {
          address: recipientAddress,
        },
      },
    ],
    ...(allAttachments.length > 0 ? { attachments: allAttachments } : {}),
  };
}

export function createStateToken() {
  return toBase64Url(crypto.randomBytes(24));
}

export function createPkcePair() {
  const codeVerifier = toBase64Url(crypto.randomBytes(64));
  const codeChallenge = toBase64Url(crypto.createHash("sha256").update(codeVerifier).digest());

  return { codeVerifier, codeChallenge };
}

export function buildAuthorizeUrl({
  codeChallenge,
  state,
}: {
  codeChallenge: string;
  state: string;
}) {
  const config = getMicrosoftConfig();
  const url = new URL(`${authorizeBaseUrl}/${config.tenantId}/oauth2/v2.0/authorize`);

  url.searchParams.set("client_id", config.clientId);
  url.searchParams.set("response_type", "code");
  url.searchParams.set("redirect_uri", config.redirectUri);
  url.searchParams.set("response_mode", "query");
  url.searchParams.set("scope", scope);
  url.searchParams.set("state", state);
  url.searchParams.set("code_challenge", codeChallenge);
  url.searchParams.set("code_challenge_method", "S256");

  return url;
}

export async function exchangeCodeForToken({
  code,
  codeVerifier,
}: ExchangeCodeParams): Promise<TokenResult> {
  const config = getMicrosoftConfig();
  const tokenUrl = `${authorizeBaseUrl}/${config.tenantId}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    client_id: config.clientId,
    client_secret: config.clientSecret,
    code,
    code_verifier: codeVerifier,
    grant_type: "authorization_code",
    redirect_uri: config.redirectUri,
    scope,
  });

  const response = await fetch(tokenUrl, {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded",
    },
    body,
    cache: "no-store",
  });

  if (!response.ok) {
    throw new Error(await getResponseError(response));
  }

  const payload = (await response.json()) as {
    access_token?: string;
    expires_in?: number;
  };

  if (!payload.access_token || !payload.expires_in) {
    throw new Error("Microsoft token response did not include an access token.");
  }

  return {
    accessToken: payload.access_token,
    expiresAt: Date.now() + payload.expires_in * 1000,
  };
}

export async function fetchSignedInUser(accessToken: string): Promise<OutlookProfile> {
  const response = await fetch(
    `${graphBaseUrl}/me?$select=id,displayName,userPrincipalName,mail`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
      cache: "no-store",
    },
  );

  if (!response.ok) {
    throw new Error(await getResponseError(response));
  }

  const payload = (await response.json()) as OutlookProfile;

  if (!payload.id || !payload.displayName || !payload.userPrincipalName) {
    throw new Error("Microsoft Graph /me response was incomplete.");
  }

  return payload;
}

export async function sendEmail({
  accessToken,
  attachments,
  htmlBody,
  inlineImages,
  recipientAddress,
  subject,
}: SendEmailParams) {
  const response = await fetch(`${graphBaseUrl}/me/sendMail`, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${accessToken}`,
      "Content-Type": "application/json",
    },
    cache: "no-store",
    body: JSON.stringify({
      message: buildMessagePayload({
        attachments,
        htmlBody,
        inlineImages,
        recipientAddress,
        subject,
      }),
      saveToSentItems: true,
    }),
  });

  if (!response.ok) {
    throw new Error(await getResponseError(response));
  }
}
