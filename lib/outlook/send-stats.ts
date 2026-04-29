import fs from "node:fs";
import path from "node:path";

import { dailySendEmailLimit } from "@/lib/outlook/mailer-limits";
import type { OutlookProfile } from "@/lib/outlook/session";

type SendStatsEntry = {
  count: number;
};

declare global {
  var __outlookDailySendStatsStore: Map<string, SendStatsEntry> | undefined;
  var __outlookDailySendStatsLoaded: boolean | undefined;
}

const dailySendStatsStore =
  globalThis.__outlookDailySendStatsStore ?? new Map<string, SendStatsEntry>();
globalThis.__outlookDailySendStatsStore = dailySendStatsStore;

const defaultStatsTimeZone = process.env.DAILY_STATS_TIMEZONE?.trim() || "Asia/Kolkata";

const statsFilePath = path.join(process.cwd(), ".data", "daily-send-stats.json");

function ensureDataDir() {
  fs.mkdirSync(path.dirname(statsFilePath), { recursive: true });
}

function loadPersistedStats() {
  if (globalThis.__outlookDailySendStatsLoaded) {
    return;
  }

  globalThis.__outlookDailySendStatsLoaded = true;

  try {
    if (!fs.existsSync(statsFilePath)) {
      return;
    }

    const raw = fs.readFileSync(statsFilePath, "utf8");
    const parsed = JSON.parse(raw) as Record<string, SendStatsEntry>;

    for (const [key, entry] of Object.entries(parsed)) {
      if (typeof entry?.count === "number" && entry.count >= 0) {
        dailySendStatsStore.set(key, { count: entry.count });
      }
    }
  } catch (error) {
    console.error("Failed to load daily send stats from disk.", error);
  }
}

function persistStatsToDisk() {
  try {
    ensureDataDir();
    const obj: Record<string, SendStatsEntry> = {};

    dailySendStatsStore.forEach((value, key) => {
      obj[key] = value;
    });

    fs.writeFileSync(statsFilePath, JSON.stringify(obj), "utf8");
  } catch (error) {
    console.error("Failed to persist daily send stats.", error);
  }
}

function getDayKey(date = new Date()) {
  return new Intl.DateTimeFormat("en-CA", {
    day: "2-digit",
    month: "2-digit",
    timeZone: defaultStatsTimeZone,
    year: "numeric",
  }).format(date);
}

function getStatsKey(mailbox: string, dayKey: string) {
  return `${dayKey}:${mailbox}`;
}

export function getMailboxIdentifier(profile: OutlookProfile | undefined) {
  const mailbox = profile?.mail?.trim() || profile?.userPrincipalName?.trim() || "";

  return mailbox.toLowerCase();
}

export function getDailySentCountByMailboxKey(mailboxKey: string) {
  loadPersistedStats();
  const mailbox = mailboxKey.trim().toLowerCase();

  if (!mailbox) {
    return 0;
  }

  return dailySendStatsStore.get(getStatsKey(mailbox, getDayKey()))?.count ?? 0;
}

export function getDailySentCount(profile: OutlookProfile | undefined) {
  return getDailySentCountByMailboxKey(getMailboxIdentifier(profile));
}

export function getDailySendLimit() {
  return dailySendEmailLimit;
}

export function canSendEmailBatch(mailboxKey: string, batchSize: number) {
  if (batchSize <= 0) {
    return true;
  }

  const current = getDailySentCountByMailboxKey(mailboxKey);

  return current + batchSize <= dailySendEmailLimit;
}

export function incrementDailySentCount(profile: OutlookProfile | undefined, count = 1) {
  loadPersistedStats();
  const mailbox = getMailboxIdentifier(profile);

  if (!mailbox || count <= 0) {
    return 0;
  }

  const key = getStatsKey(mailbox, getDayKey());
  const current = dailySendStatsStore.get(key)?.count ?? 0;
  const nextCount = current + count;

  dailySendStatsStore.set(key, { count: nextCount });
  persistStatsToDisk();

  return nextCount;
}
