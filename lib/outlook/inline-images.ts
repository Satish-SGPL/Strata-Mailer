import crypto from "node:crypto";

import { maxAttachmentBytes } from "@/lib/outlook/mailer-limits";

export type InlineImageAttachment = {
  contentBytes: Buffer;
  contentId: string;
  contentType: string;
  name: string;
};

function extensionForSubtype(subtype: string) {
  const normalized = subtype.toLowerCase().split(";")[0]?.trim() ?? "png";

  if (normalized === "jpeg") {
    return "jpg";
  }

  if (normalized === "svg+xml") {
    return "svg";
  }

  return normalized.replace(/[^a-z0-9]/g, "") || "img";
}

/**
 * Outlook / Exchange (and Graph sendMail) often strip or block data-URI images in HTML.
 * Convert <img src="data:image/...;base64,..."> to cid: references and return matching
 * inline file attachments for Microsoft Graph.
 */
export function promoteDataUriImagesToInlineAttachments(html: string): {
  html: string;
  inlineAttachments: InlineImageAttachment[];
} {
  const inlineAttachments: InlineImageAttachment[] = [];
  const dedupeByPayload = new Map<string, string>();
  let counter = 0;

  const nextContentId = () => {
    counter += 1;
    return `strata_inline_${counter}_${crypto.randomBytes(4).toString("hex")}`;
  };

  const replaced = html.replace(
    /src\s*=\s*(["'])(data:image\/([^;]+);base64,)((?:(?!\1).)*)\1/gi,
    (fullAttribute, quote: string, _dataUriPrefix: string, subtype: string, rawBase64: string) => {
      const normalizedBase64 = rawBase64.replace(/\s+/g, "");
      const dedupeKey = `${subtype.toLowerCase()}:${normalizedBase64}`;

      try {
        const buffer = Buffer.from(normalizedBase64, "base64");

        if (buffer.length === 0 || buffer.length > maxAttachmentBytes) {
          return fullAttribute;
        }

        let contentId = dedupeByPayload.get(dedupeKey);

        if (!contentId) {
          contentId = nextContentId();
          dedupeByPayload.set(dedupeKey, contentId);
          inlineAttachments.push({
            contentBytes: buffer,
            contentId,
            contentType: `image/${subtype.toLowerCase()}`,
            name: `${contentId}.${extensionForSubtype(subtype)}`,
          });
        }

        return `src=${quote}cid:${contentId}${quote}`;
      } catch {
        return fullAttribute;
      }
    },
  );

  return { html: replaced, inlineAttachments };
}
