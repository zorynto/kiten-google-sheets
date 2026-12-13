import assert from "node:assert/strict";
import test from "node:test";
import { adapt } from "../src/kiten-client/index.ts";
import {
  SHEETS_DEFAULT_FIELDS,
  columnFormats,
  countReviews,
  formatOutcomeRow,
  headerRow,
  looksLikeHeader,
  planSheetRun,
} from "../src/sheets-logic.ts";

const SAMPLE_OK = adapt(
  {
    success: true,
    raw_address: "東京都品川区東品川2-2-20",
    normalized: "東京都品川区東品川2丁目2番20号",
    components: { prefecture: "東京都", city: "品川区", daiji: "東品川", block: "2-2-20", building: "天王洲スクエア" },
    metadata: { jis_code: "13109", zip_code: "1400002", parcel_fingerprint: "p1111222233334444" },
    coordinates: { lat: 35.6213, lon: 139.746, precision: "abr_meter", matched: true },
    quality: { validity_level: 5, validity_reason: "full_hierarchy" },
    fingerprint: "u9999888877776666",
  },
  "東京都品川区東品川2-2-20",
);

test("sheets: plan rejects multi-column selection and deduplicates identical addresses", () => {
  const bad = planSheetRun({ rangeA1: "A1:B3", rows: 3, cols: 2, values: [["a", "b"]] }, SHEETS_DEFAULT_FIELDS, false);
  assert.equal(typeof bad, "string");

  const plan = planSheetRun(
    {
      rangeA1: "A1:A5",
      rows: 5,
      cols: 1,
      values: [["住所"], ["東京都品川区東品川2-2-20"], [""], ["東京都品川区東品川2-2-20"], ["大阪府大阪市北区梅田2-5-25"]],
    },
    SHEETS_DEFAULT_FIELDS,
    true,
  );
  assert.equal(typeof plan, "object");
  if (typeof plan !== "string") {
    assert.equal(plan.dataRows, 4);
    assert.equal(plan.distinct, 2);
    assert.equal(plan.blanks, 1);
  }
});

test("sheets: header guess and @ text formatting prevent date conversion", () => {
  assert.equal(looksLikeHeader("配送先住所"), true);
  assert.equal(looksLikeHeader("東京都品川区東品川2-2-20"), false);

  const fmts = columnFormats(["block", "lat", "fingerprint"]);
  assert.deepEqual(fmts, ["@", "0.000000", "@"]);
  assert.deepEqual(headerRow(["normalized", "fingerprint", "parcelFingerprint"]), [
    "正規化した住所",
    "住所の指紋",
    "地番の指紋",
  ]);
});

test("sheets: formats outcome row including both fingerprints and counts reviews by L1-L5", () => {
  const row = formatOutcomeRow({ status: "ok", input: "x", address: SAMPLE_OK }, [
    "normalized",
    "zip",
    "lat",
    "fingerprint",
    "parcelFingerprint",
    "review",
  ]);
  assert.deepEqual(row, [
    "東京都品川区東品川2丁目2番20号",
    "1400002",
    35.6213,
    "u9999888877776666",
    "p1111222233334444",
    "",
  ]);

  const counts = countReviews([
    { status: "ok", input: "a", address: SAMPLE_OK },
    { status: "ok", input: "b", address: { ...SAMPLE_OK, level: 3 } },
  ]);
  assert.deepEqual(counts, { ok: 2, review: 1, failed: 0 });
});
