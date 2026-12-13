// Pure logic for the Google Sheets add-on: planning, deduplication, row formatting and summary text.
// Shared contract with @zorynto/kiten-client so column labels, values and L1-L5 review rules match Excel & kintone.
import {
  DEFAULT_REVIEW_BELOW,
  FIELD_BY_ID,
  OUTPUT_FIELDS,
  needsReview,
  type FieldId,
  type Level,
  type Outcome,
} from "./kiten-client/index.ts";

export const MAX_ROWS = 2_000;
export const SLICE = 50;

export const SHEETS_DEFAULT_FIELDS: readonly FieldId[] = [
  "normalized",
  "prefecture",
  "city",
  "town",
  "block",
  "building",
  "zip",
  "lat",
  "lon",
  "level",
  "fingerprint",
  "parcelFingerprint",
  "review",
];

export interface SheetSelection {
  rangeA1: string;
  rows: number;
  cols: number;
  values: unknown[][];
}

export interface SheetPlan {
  hasHeader: boolean;
  dataRows: number;
  distinct: number;
  blanks: number;
  inputs: string[];
  fields: FieldId[];
}

const HEADER_WORDS = /^(住所|所在地|配送先|お届け先|address|addr)/i;
export const looksLikeHeader = (v: unknown): boolean => HEADER_WORDS.test(String(v ?? "").trim());

export function orderFields(ids: readonly FieldId[]): FieldId[] {
  const set = new Set(ids);
  return OUTPUT_FIELDS.map((f) => f.id).filter((id) => set.has(id));
}

export function planSheetRun(sel: SheetSelection, fields: readonly FieldId[], hasHeader: boolean): SheetPlan | string {
  if (sel.cols !== 1) return "住所が入っている列を、1列だけ選んでください。";
  const ordered = orderFields(fields);
  if (!ordered.length) return "書き込む列を、1つ以上選んでください。";

  const start = hasHeader ? 1 : 0;
  const inputs: string[] = [];
  const uniq = new Set<string>();
  let blanks = 0;

  for (let i = start; i < sel.rows; i++) {
    const raw = String(sel.values[i]?.[0] ?? "").trim();
    inputs.push(raw);
    if (!raw) blanks++;
    else uniq.add(raw);
  }

  if (inputs.length > MAX_ROWS) return `1回の実行は ${MAX_ROWS.toLocaleString("ja-JP")} 行までです。範囲を分けて実行してください。`;
  if (uniq.size === 0) return "送る住所がありません。住所が入っているセルを選んでください。";

  return { hasHeader, dataRows: inputs.length, distinct: uniq.size, blanks, inputs, fields: ordered };
}

export function headerRow(fields: readonly FieldId[]): string[] {
  return fields.map((id) => FIELD_BY_ID[id].label);
}

/** Number formats for each output column: "@" for text so "1-2" never becomes a date in Sheets. */
export function columnFormats(fields: readonly FieldId[]): string[] {
  return fields.map((id) => (FIELD_BY_ID[id].kind === "number" ? "0.000000" : "@"));
}

export function formatOutcomeRow(o: Outcome, fields: readonly FieldId[], reviewBelow: Level = DEFAULT_REVIEW_BELOW): (string | number)[] {
  if (o.status !== "ok") return fields.map(() => "");
  return fields.map((id) => {
    const v = FIELD_BY_ID[id].get(o.address, reviewBelow);
    return v === null ? "" : v;
  });
}

export function countReviews(outcomes: readonly Outcome[], reviewBelow: Level = DEFAULT_REVIEW_BELOW): { ok: number; review: number; failed: number } {
  let ok = 0;
  let review = 0;
  let failed = 0;
  for (const o of outcomes) {
    if (o.status === "ok") {
      ok++;
      if (needsReview(o.address, reviewBelow)) review++;
    } else if (o.status === "error") {
      failed++;
    }
  }
  return { ok, review, failed };
}
