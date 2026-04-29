export type MergeRecipient = {
  email: string;
  lineNumber: number;
  values: Record<string, string>;
};

export type MergeTagDefinition = {
  header: string;
  key: string;
};

const emailHeaderAliases = [
  "email",
  "emailaddress",
  "mail",
  "recipientemail",
  "to",
  "toemail",
] as const;

export const csvTemplateColumns = ["name", "email", "company"] as const;
export const manualTemplateColumns = ["email", "name", "company"] as const;

export const csvTemplatePreviewRows = [
  ["Asha Patel", "asha.patel@example.com", "Northwind Geology"],
  ["Rohan Singh", "rohan.singh@example.com", "Helix Drilling"],
  ["Meera Shah", "meera.shah@example.com", "Atlas Survey"],
] as const;

export const csvTemplateText = [csvTemplateColumns.join(","), ...csvTemplatePreviewRows.map((row) => row.join(","))].join(
  "\n",
);

export const defaultSubjectTemplate = "";
export const defaultMessageTemplate = "";

function isValidEmail(value: string) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value);
}

function normalizeHeaderLookup(value: string) {
  return value.toLowerCase().replace(/[^a-z0-9]/g, "");
}

export function normalizeTagKey(value: string) {
  return value
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "");
}

function deriveTagKey(value: string, usedKeys: Set<string>, index: number) {
  const base = normalizeTagKey(value) || `column_${index + 1}`;
  let candidate = base;
  let counter = 2;

  while (usedKeys.has(candidate)) {
    candidate = `${base}_${counter}`;
    counter += 1;
  }

  usedKeys.add(candidate);
  return candidate;
}

function deriveNameFromEmail(email: string) {
  const localPart = email.split("@")[0] ?? "";
  return localPart
    .split(/[._-]+/)
    .filter(Boolean)
    .map((piece) => piece.charAt(0).toUpperCase() + piece.slice(1))
    .join(" ");
}

export function stripHtml(value: string) {
  return value
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function parseCsvRows(rawInput: string) {
  const rows: string[][] = [];
  let currentCell = "";
  let currentRow: string[] = [];
  let inQuotes = false;

  for (let index = 0; index < rawInput.length; index += 1) {
    const char = rawInput[index];
    const nextChar = rawInput[index + 1];

    if (char === '"') {
      if (inQuotes && nextChar === '"') {
        currentCell += '"';
        index += 1;
      } else {
        inQuotes = !inQuotes;
      }

      continue;
    }

    if (char === "," && !inQuotes) {
      currentRow.push(currentCell.trim());
      currentCell = "";
      continue;
    }

    if ((char === "\n" || char === "\r") && !inQuotes) {
      if (char === "\r" && nextChar === "\n") {
        index += 1;
      }

      currentRow.push(currentCell.trim());
      currentCell = "";

      if (currentRow.some((cell) => cell !== "")) {
        rows.push(currentRow);
      }

      currentRow = [];
      continue;
    }

    currentCell += char;
  }

  if (currentCell !== "" || currentRow.length > 0) {
    currentRow.push(currentCell.trim());

    if (currentRow.some((cell) => cell !== "")) {
      rows.push(currentRow);
    }
  }

  return rows;
}

function buildDefaultTags(columnCount: number, baseColumns: readonly string[] = csvTemplateColumns) {
  const columns: string[] = [...baseColumns];

  while (columns.length < columnCount) {
    columns.push(`column_${columns.length + 1}`);
  }

  return columns.map((column) => ({
    header: column,
    key: column,
  }));
}

function buildHeaderTags(headerRow: string[]) {
  const usedKeys = new Set<string>();

  return headerRow.map((header, index) => ({
    header: header.trim() || `Column ${index + 1}`,
    key: deriveTagKey(header, usedKeys, index),
  }));
}

function findEmailTagIndex(tags: MergeTagDefinition[]) {
  return tags.findIndex((tag) =>
    emailHeaderAliases.some((alias) => alias === normalizeHeaderLookup(tag.header)),
  );
}

export function importRecipientsFromCsv(rawInput: string) {
  const rows = parseCsvRows(rawInput);

  if (rows.length === 0) {
    return {
      importedCount: 0,
      recipients: [] as MergeRecipient[],
      skippedRowNumbers: [] as number[],
      tagDefinitions: [] as MergeTagDefinition[],
      usedHeader: false,
    };
  }

  const firstRow = rows[0] ?? [];
  const headerTags = buildHeaderTags(firstRow);
  const detectedEmailIndex = findEmailTagIndex(headerTags);
  const usedHeader = detectedEmailIndex >= 0;
  const tagDefinitions = usedHeader ? headerTags : buildDefaultTags(firstRow.length);
  const emailTagIndex = usedHeader ? detectedEmailIndex : 1;
  const dataRows = usedHeader ? rows.slice(1) : rows;
  const skippedRowNumbers: number[] = [];
  const recipients: MergeRecipient[] = [];

  dataRows.forEach((row, index) => {
    const rowNumber = usedHeader ? index + 2 : index + 1;
    const values: Record<string, string> = {};

    tagDefinitions.forEach((tag, columnIndex) => {
      values[tag.key] = row[columnIndex]?.trim() ?? "";
    });

    const email = values[tagDefinitions[emailTagIndex]?.key ?? "email"] ?? "";

    if (!isValidEmail(email)) {
      skippedRowNumbers.push(rowNumber);
      return;
    }

    if (!values.name) {
      values.name = deriveNameFromEmail(email);
    }

    recipients.push({
      email,
      lineNumber: rowNumber,
      values,
    });
  });

  return {
    importedCount: recipients.length,
    recipients,
    skippedRowNumbers,
    tagDefinitions,
    usedHeader,
  };
}

export function parseManualRecipients(rawInput: string) {
  const emailListValues = rawInput
    .split(/[\r\n,;]+/)
    .map((value) => value.trim())
    .filter(Boolean);

  if (emailListValues.length === 0) {
    return {
      importedCount: 0,
      invalidEntries: [] as string[],
      invalidLineNumbers: [] as number[],
      recipients: [] as MergeRecipient[],
      tagDefinitions: [{ header: "email", key: "email" }] as MergeTagDefinition[],
      usedHeader: false,
    };
  }

  if (emailListValues.every((email) => isValidEmail(email))) {
    const recipients: MergeRecipient[] = [];

    emailListValues.forEach((email, index) => {
      recipients.push({
        email,
        lineNumber: index + 1,
        values: {
          email,
        },
      });
    });

    return {
      importedCount: recipients.length,
      invalidEntries: [] as string[],
      invalidLineNumbers: [] as number[],
      recipients,
      tagDefinitions: [{ header: "email", key: "email" }] as MergeTagDefinition[],
      usedHeader: false,
    };
  }

  const rows = parseCsvRows(rawInput);

  if (rows.length === 0) {
    return {
      importedCount: 0,
      invalidEntries: [] as string[],
      invalidLineNumbers: [] as number[],
      recipients: [] as MergeRecipient[],
      tagDefinitions: [{ header: "email", key: "email" }] as MergeTagDefinition[],
      usedHeader: false,
    };
  }

  const firstRow = rows[0] ?? [];
  const headerTags = buildHeaderTags(firstRow);
  const detectedEmailIndex = findEmailTagIndex(headerTags);
  const usedHeader = detectedEmailIndex >= 0 && !firstRow.some((cell) => isValidEmail(cell.trim()));
  const widestRowLength = rows.reduce((max, row) => Math.max(max, row.length), firstRow.length);
  const tagDefinitions = usedHeader ? headerTags : buildDefaultTags(widestRowLength, manualTemplateColumns);
  const emailTagIndex = usedHeader ? detectedEmailIndex : 0;
  const dataRows = usedHeader ? rows.slice(1) : rows;
  const recipients: MergeRecipient[] = [];
  const invalidEntries: string[] = [];
  const invalidLineNumbers: number[] = [];

  dataRows.forEach((row, index) => {
    const rowNumber = usedHeader ? index + 2 : index + 1;
    const values: Record<string, string> = {};

    tagDefinitions.forEach((tag, columnIndex) => {
      values[tag.key] = row[columnIndex]?.trim() ?? "";
    });

    const email = values[tagDefinitions[emailTagIndex]?.key ?? "email"] ?? "";

    if (!isValidEmail(email)) {
      invalidEntries.push(row.join(", "));
      invalidLineNumbers.push(rowNumber);
      return;
    }

    if (!values.name) {
      values.name = deriveNameFromEmail(email);
    }

    recipients.push({
      email,
      lineNumber: rowNumber,
      values,
    });
  });

  return {
    importedCount: recipients.length,
    invalidEntries,
    invalidLineNumbers,
    recipients,
    tagDefinitions,
    usedHeader,
  };
}

export function extractTemplateTags(template: string) {
  return Array.from(template.matchAll(/{{\s*([^{}]+?)\s*}}/g)).map((match) => ({
    key: normalizeTagKey(match[1] ?? ""),
    raw: match[0],
  }));
}

export function validateTemplateTags(template: string, tagDefinitions: MergeTagDefinition[]) {
  const allowedKeys = new Set(tagDefinitions.map((tag) => tag.key));
  const usedKeys = new Set<string>();
  const invalidKeys = new Set<string>();

  for (const tag of extractTemplateTags(template)) {
    if (!tag.key) {
      invalidKeys.add(tag.raw);
      continue;
    }

    if (allowedKeys.has(tag.key)) {
      usedKeys.add(tag.key);
    } else {
      invalidKeys.add(tag.raw);
    }
  }

  return {
    invalidTags: Array.from(invalidKeys),
    usedTags: Array.from(usedKeys),
  };
}

export function applyMergeTemplate(template: string, recipient: MergeRecipient) {
  return template.replace(/{{\s*([^{}]+?)\s*}}/g, (match, token) => {
    const key = normalizeTagKey(String(token));
    return recipient.values[key] ?? match;
  });
}

export function appendSignatureHtml(htmlBody: string, signatureHtml: string) {
  if (!stripHtml(signatureHtml)) {
    return htmlBody;
  }

  const wrappedSignature = `<div data-strata-signature="true" style="margin-top:24px;">${signatureHtml}</div>`;

  if (/<\/body>/i.test(htmlBody)) {
    return htmlBody.replace(/<\/body>/i, `${wrappedSignature}</body>`);
  }

  return `${htmlBody}${wrappedSignature}`;
}
