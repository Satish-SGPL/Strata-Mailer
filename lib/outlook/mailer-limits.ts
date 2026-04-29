const parsedDailyLimit = Number(process.env.DAILY_SEND_EMAIL_LIMIT ?? "1500");

export const dailySendEmailLimit =
  Number.isFinite(parsedDailyLimit) && parsedDailyLimit > 0 ? Math.floor(parsedDailyLimit) : 1500;

export const maxAttachmentCount = 10;
export const maxAttachmentBytes = 15 * 1024 * 1024;
export const maxTotalAttachmentBytes = 15 * 1024 * 1024;

export function formatBytes(bytes: number) {
  if (bytes >= 1024 * 1024) {
    const value = bytes / (1024 * 1024);
    return `${value % 1 === 0 ? value.toFixed(0) : value.toFixed(1)} MB`;
  }

  if (bytes >= 1024) {
    const value = bytes / 1024;
    return `${value % 1 === 0 ? value.toFixed(0) : value.toFixed(1)} KB`;
  }

  return `${bytes} B`;
}

export const maxAttachmentSizeLabel = formatBytes(maxAttachmentBytes);
export const maxTotalAttachmentSizeLabel = formatBytes(maxTotalAttachmentBytes);
