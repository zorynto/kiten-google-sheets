/**
 * Zorynto Kiten 住所整形 — Google スプレッドシート用 Apps Script
 *
 * 特徴:
 * - 選んだ列の住所を Kiten API (POST /v1/parse) で分解・検証・座標化・指紋化し、右の列に書き込みます。
 * - API キーは UserProperties（ご利用者個人の領域）に保管し、スプレッドシート内には保存しません。
 * - 同じ住所は1回にまとめて送信します。空のセルは送信しません。
 * - 文字列列は書き込み前に書式を「書式なしテキスト（@）」へ設定するため、「1-2」が日付に変わりません。
 * - Zorynto は入力された住所テキストをサーバーに保存しません（Zero-Retention）。
 *
 * ライセンス: MIT (Zorynto)
 */

var ZORYNTO_DEFAULT_BASE_URL = "https://api.zorynto.com";
var ZORYNTO_MAX_ROWS = 2000;
var ZORYNTO_SAMPLE_ADDRESS = "東京都千代田区永田町1-7-1";

var ZORYNTO_PROP_KEY = "zorynto_kiten_api_key";
var ZORYNTO_PROP_BASE = "zorynto_kiten_base_url";
var ZORYNTO_PROP_REVIEW = "zorynto_kiten_review_below";
var ZORYNTO_PROP_FIELDS = "zorynto_kiten_fields";

var ZORYNTO_FIELDS = [
  { id: "normalized", label: "正規化した住所", kind: "text" },
  { id: "prefecture", label: "都道府県", kind: "text" },
  { id: "city", label: "市区町村", kind: "text" },
  { id: "ward", label: "区", kind: "text" },
  { id: "town", label: "町字", kind: "text" },
  { id: "block", label: "丁目・番地・号", kind: "text" },
  { id: "building", label: "建物名", kind: "text" },
  { id: "floor", label: "階", kind: "text" },
  { id: "room", label: "部屋", kind: "text" },
  { id: "zip", label: "郵便番号", kind: "text" },
  { id: "jis", label: "全国地方公共団体コード", kind: "text" },
  { id: "lat", label: "緯度", kind: "number" },
  { id: "lon", label: "経度", kind: "number" },
  { id: "precision", label: "座標の精度", kind: "text" },
  { id: "approx", label: "座標の種類", kind: "text" },
  { id: "level", label: "検証レベル", kind: "text" },
  { id: "reason", label: "検証の理由", kind: "text" },
  { id: "fingerprint", label: "住所の指紋", kind: "text" },
  { id: "parcelFingerprint", label: "地番の指紋", kind: "text" },
  { id: "review", label: "要確認", kind: "text" }
];

var ZORYNTO_DEFAULT_FIELD_IDS = [
  "normalized", "prefecture", "city", "town", "block", "building",
  "zip", "lat", "lon", "level", "fingerprint", "parcelFingerprint", "review"
];

var ZORYNTO_REASON_JA = {
  full_hierarchy: "都道府県から町字まで一致",
  town_unverified: "町字を地図データで確認できません",
  plausible_unverified: "形は妥当ですが、確認できていません",
  hierarchy_conflict: "都道府県・市区町村・町字の組み合わせが一致しません"
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Zorynto")
    .addItem("住所を整える（サイドバー）", "zoryntoOpenSidebar")
    .addItem("API キーを削除", "zoryntoForgetKey")
    .addToUi();
}

function zoryntoOpenSidebar() {
  var html = HtmlService.createHtmlOutput(zoryntoBuildSidebarHtml_())
    .setTitle("Zorynto Kiten 住所整形")
    .setWidth(320);
  SpreadsheetApp.getUi().showSidebar(html);
}

function zoryntoForgetKey() {
  PropertiesService.getUserProperties().deleteProperty(ZORYNTO_PROP_KEY);
  SpreadsheetApp.getUi().alert("このアカウントに保存されていた API キーを削除しました。");
}

function zoryntoLoadState() {
  var props = PropertiesService.getUserProperties();
  var key = props.getProperty(ZORYNTO_PROP_KEY) || "";
  var baseUrl = props.getProperty(ZORYNTO_PROP_BASE) || ZORYNTO_DEFAULT_BASE_URL;
  var reviewBelow = Number(props.getProperty(ZORYNTO_PROP_REVIEW) || "4");
  var savedFields = ZORYNTO_DEFAULT_FIELD_IDS;
  try {
    var raw = props.getProperty(ZORYNTO_PROP_FIELDS);
    if (raw) {
      var parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length) savedFields = parsed;
    }
  } catch (e) {}

  return {
    hasKey: Boolean(key),
    baseUrl: baseUrl,
    reviewBelow: reviewBelow,
    fields: ZORYNTO_FIELDS,
    selectedFields: savedFields,
    selection: zoryntoReadSelectionInfo_()
  };
}

function zoryntoReadSelectionInfo_() {
  var range = SpreadsheetApp.getActiveRange();
  if (!range) return { ok: false, text: "住所の列を選んでください。" };
  var rows = range.getNumRows();
  var cols = range.getNumColumns();
  var a1 = range.getA1Notation();
  var first = String(range.getCell(1, 1).getValue() || "").trim();
  var guessHeader = /^(住所|所在地|配送先|お届け先|address|addr)/i.test(first);
  return {
    ok: cols === 1 && rows > 0,
    a1: a1,
    rows: rows,
    cols: cols,
    guessHeader: guessHeader,
    text: cols === 1
      ? "選択中：" + a1 + "（" + rows + "行）"
      : "1列だけ選んでください（現在 " + cols + " 列を選択中）。"
  };
}

function zoryntoCleanKey_(raw) {
  return String(raw || "").trim().replace(/^["'`]+|["'`]+$/g, "").replace(/^bearer\s+/i, "").trim();
}

function zoryntoCheckBaseUrl_(raw) {
  var u = String(raw || ZORYNTO_DEFAULT_BASE_URL).trim().replace(/\/+$/, "");
  if (!/^https:\/\//i.test(u)) throw new Error("接続先は https:// で始まる正しい URL にしてください。");
  return u;
}

function zoryntoCallParse_(address, key, baseUrl) {
  var res = UrlFetchApp.fetch(baseUrl + "/v1/parse", {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: "Bearer " + key },
    payload: JSON.stringify({ address: address }),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  if (code === 401) throw new Error("API キーが正しくありません（401）。");
  if (code === 402) throw new Error("月間の上限に達しました（402）。ダッシュボードでプランをご確認ください。");
  if (code === 403) throw new Error("現在のプランではこの機能を利用できません（403）。");
  if (code === 429) throw new Error("短時間に多くのリクエストが送られました（429）。少し待ってから再実行してください。");
  if (code < 200 || code >= 300) throw new Error("API との通信に失敗しました（HTTP " + code + "）。");
  return JSON.parse(res.getContentText());
}

function zoryntoExtract_(raw, reviewBelow) {
  var c = raw && raw.components ? raw.components : {};
  var m = raw && raw.metadata ? raw.metadata : {};
  var co = raw && raw.coordinates ? raw.coordinates : {};
  var q = raw && raw.quality ? raw.quality : {};
  var level = typeof q.validity_level === "number" ? q.validity_level : null;
  var ok = raw && raw.success !== false;
  var hasPoint = co && co.matched !== false && co.precision && co.precision !== "none" &&
    typeof co.lat === "number" && typeof co.lon === "number" && !(co.lat === 0 && co.lon === 0);
  var reason = !ok ? "解析できませんでした" : (ZORYNTO_REASON_JA[q.validity_reason] || q.validity_reason || "");
  var review = (!ok || level === null || level < reviewBelow) ? "要確認" : "";

  return {
    normalized: raw.normalized || raw.raw_address || "",
    prefecture: c.prefecture || "",
    city: c.city || "",
    ward: c.ward || "",
    town: c.daiji || "",
    block: c.block || "",
    building: c.building || "",
    floor: c.floor || "",
    room: c.room || "",
    zip: m.zip_code || m.zip_inferred || "",
    jis: m.jis_code || "",
    lat: hasPoint ? co.lat : "",
    lon: hasPoint ? co.lon : "",
    precision: hasPoint ? co.precision : "",
    approx: hasPoint && co.precision === "centroid" ? "代表点" : "",
    level: level === null ? "" : "L" + level,
    reason: reason,
    fingerprint: raw.fingerprint || "",
    parcelFingerprint: m.parcel_fingerprint || "",
    review: review,
    isReview: Boolean(review)
  };
}

function zoryntoTestConnection(opts) {
  var props = PropertiesService.getUserProperties();
  var key = zoryntoCleanKey_(opts.apiKey) || (props.getProperty(ZORYNTO_PROP_KEY) || "");
  if (!key) return { ok: false, message: "API キーを入力してください。" };
  var baseUrl;
  try {
    baseUrl = zoryntoCheckBaseUrl_(opts.baseUrl);
  } catch (e) {
    return { ok: false, message: e.message };
  }
  try {
    var raw = zoryntoCallParse_(ZORYNTO_SAMPLE_ADDRESS, key, baseUrl);
    var parsed = zoryntoExtract_(raw, 4);
    return { ok: true, message: "接続できました。サンプル住所の検証レベルは " + (parsed.level || "不明") + " でした。" };
  } catch (e) {
    return { ok: false, message: e.message };
  }
}

function zoryntoRunSelection(opts) {
  var props = PropertiesService.getUserProperties();
  var typedKey = zoryntoCleanKey_(opts.apiKey);
  var key = typedKey || (props.getProperty(ZORYNTO_PROP_KEY) || "");
  if (!key) return { ok: false, message: "API キーを入力してください。" };

  var baseUrl;
  try {
    baseUrl = zoryntoCheckBaseUrl_(opts.baseUrl);
  } catch (e) {
    return { ok: false, message: e.message };
  }

  var fieldIds = Array.isArray(opts.fieldIds) ? opts.fieldIds : [];
  var fieldMap = {};
  ZORYNTO_FIELDS.forEach(function (f) { fieldMap[f.id] = f; });
  var chosen = ZORYNTO_FIELDS.filter(function (f) { return fieldIds.indexOf(f.id) !== -1; });
  if (!chosen.length) return { ok: false, message: "書き込む列を、1つ以上選んでください。" };

  var reviewBelow = Number(opts.reviewBelow) || 4;
  if (opts.remember && typedKey) props.setProperty(ZORYNTO_PROP_KEY, typedKey);
  props.setProperty(ZORYNTO_PROP_BASE, baseUrl);
  props.setProperty(ZORYNTO_PROP_REVIEW, String(reviewBelow));
  props.setProperty(ZORYNTO_PROP_FIELDS, JSON.stringify(chosen.map(function (f) { return f.id; })));

  var sheet = SpreadsheetApp.getActiveSheet();
  var range = SpreadsheetApp.getActiveRange();
  if (!range || range.getNumColumns() !== 1) return { ok: false, message: "住所が入っている列を、1列だけ選んでください。" };

  var numRows = range.getNumRows();
  var hasHeader = Boolean(opts.hasHeader);
  var startOffset = hasHeader ? 1 : 0;
  var dataRows = numRows - startOffset;
  if (dataRows <= 0) return { ok: false, message: "処理する行がありません。" };
  if (dataRows > ZORYNTO_MAX_ROWS) return { ok: false, message: "1回の実行は " + ZORYNTO_MAX_ROWS + " 行までです。" };

  var values = range.getValues();
  var cache = {};
  var outValues = [];
  var okCount = 0;
  var reviewCount = 0;
  var apiCalls = 0;

  if (hasHeader) {
    outValues.push(chosen.map(function (f) { return f.label; }));
  }

  for (var i = startOffset; i < numRows; i++) {
    var text = String(values[i][0] || "").trim();
    if (!text) {
      outValues.push(chosen.map(function () { return ""; }));
      continue;
    }
    if (!cache[text]) {
      try {
        cache[text] = zoryntoExtract_(zoryntoCallParse_(text, key, baseUrl), reviewBelow);
        apiCalls++;
      } catch (e) {
        return { ok: false, message: (i + 1) + "行目で停止しました：" + e.message };
      }
    }
    var item = cache[text];
    okCount++;
    if (item.isReview) reviewCount++;
    outValues.push(chosen.map(function (f) { return item[f.id]; }));
  }

  var dest = sheet.getRange(range.getRow(), range.getColumn() + 1, outValues.length, chosen.length);
  var formats = chosen.map(function (f) { return f.kind === "number" ? "0.000000" : "@"; });
  var fmtGrid = [];
  for (var r = 0; r < outValues.length; r++) fmtGrid.push(formats);
  dest.setNumberFormats(fmtGrid);
  dest.setValues(outValues);

  return {
    ok: true,
    message: okCount + "件を整形しました（API送信：" + apiCalls + "件 / 要確認：" + reviewCount + "件）。"
  };
}

function zoryntoBuildSidebarHtml_() {
  return [
    '<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8">',
    '<style>',
    ':root{--ink:#1D1918;--umber:#4A403D;--stone:#B8AEA9;--bone:#F1ECE8;--paper:#FBF9F7;--akane:#8F3A35}',
    '*{box-sizing:border-box}',
    'body{margin:0;background:var(--paper);color:var(--ink);font:500 13px/1.65 "Yu Gothic UI","Meiryo UI","Hiragino Sans",sans-serif}',
    '.zk{padding:16px 14px 40px}',
    '.brand{font-weight:900;font-size:16px;letter-spacing:-.02em;margin-bottom:4px}',
    '.brand i{display:inline-block;width:4px;height:4px;margin-left:2px;border-radius:99px;background:var(--akane)}',
    'h1{margin:0 0 4px;font-size:18px;font-weight:900}',
    'h2{margin:18px 0 6px;padding-top:10px;border-top:1px solid var(--stone);font-size:13px;font-weight:900}',
    '.note{margin:4px 0 0;color:var(--umber);font-size:12px}',
    'label{display:block;margin:8px 0 4px;font-weight:700;font-size:12px}',
    'input[type=password],input[type=url],select{width:100%;height:32px;padding:0 8px;border:1px solid var(--stone);border-radius:10px;background:var(--paper);color:var(--ink);font:inherit}',
    '.chk{display:flex;align-items:center;gap:6px;margin:6px 0}',
    '.chk label{margin:0;font-weight:500}',
    '.fields{display:grid;grid-template-columns:1fr 1fr;gap:0 6px}',
    '.row{display:flex;gap:8px;margin:10px 0;flex-wrap:wrap}',
    '.btn{height:32px;padding:0 14px;border:1px solid var(--ink);border-radius:999px;background:var(--paper);color:var(--ink);font:700 12px inherit;cursor:pointer}',
    '.btn--primary{background:var(--ink);color:var(--paper)}',
    '.btn--akane{background:var(--akane);border-color:var(--akane);color:var(--paper)}',
    '.btn:disabled{background:var(--bone);color:var(--stone);border-color:var(--stone);cursor:default}',
    '.sel{padding:8px 10px;border:1px solid var(--stone);border-radius:10px;background:var(--bone);font-size:12px;font-weight:700;margin:8px 0}',
    '.status{margin-top:12px;font-weight:700;font-size:12px;white-space:pre-line}',
    '</style></head><body><main class="zk">',
    '<div class="brand">Zorynto<i></i></div>',
    '<h1>住所を整える</h1>',
    '<p class="note">選んだ1列を Kiten で分解・照合し、右の列に書き込みます。住所はサーバーに保存されません。</p>',
    '<div class="sel" id="sel">読み込み中…</div>',
    '<div class="chk"><input type="checkbox" id="hdr"><label for="hdr">先頭行を見出しとして扱う</label></div>',
    '<h2>API キー</h2>',
    '<label for="key">Kiten API キー</label>',
    '<input type="password" id="key" placeholder="kiten_...">',
    '<div class="chk"><input type="checkbox" id="rem" checked><label for="rem">このアカウントにキーを保存（シートには保存しません）</label></div>',
    '<label for="base">接続先 URL</label>',
    '<input type="url" id="base" value="https://api.zorynto.com">',
    '<div class="row"><button type="button" class="btn" id="test">接続を確かめる</button></div>',
    '<h2>書き込む列</h2>',
    '<div class="fields" id="fields"></div>',
    '<label for="rev">「要確認」の基準</label>',
    '<select id="rev"><option value="5">L5 未満</option><option value="4" selected>L4 未満（標準）</option><option value="3">L3 未満</option></select>',
    '<div class="row"><button type="button" class="btn btn--akane" id="run">選択列を整える</button></div>',
    '<div class="status" id="status"></div>',
    '</main><script>',
    'function $(id){return document.getElementById(id)}',
    'function say(m){$("status").textContent=m}',
    'function init(st){',
    '  $("sel").textContent=st.selection.text;',
    '  $("hdr").checked=Boolean(st.selection.guessHeader);',
    '  $("base").value=st.baseUrl;',
    '  $("rev").value=String(st.reviewBelow||4);',
    '  if(st.hasKey){$("key").placeholder="保存済みです（変更するときのみ入力）"}',
    '  var box=$("fields"); box.textContent="";',
    '  st.fields.forEach(function(f){',
    '    var d=document.createElement("div"); d.className="chk";',
    '    var i=document.createElement("input"); i.type="checkbox"; i.id="f-"+f.id; i.value=f.id;',
    '    i.checked=st.selectedFields.indexOf(f.id)!==-1;',
    '    var l=document.createElement("label"); l.setAttribute("for",i.id); l.textContent=f.label;',
    '    d.appendChild(i); d.appendChild(l); box.appendChild(d);',
    '  });',
    '}',
    'function payload(){',
    '  var ids=[]; var els=$("fields").querySelectorAll("input:checked");',
    '  for(var i=0;i<els.length;i++) ids.push(els[i].value);',
    '  return {apiKey:$("key").value,baseUrl:$("base").value,remember:$("rem").checked,hasHeader:$("hdr").checked,reviewBelow:Number($("rev").value),fieldIds:ids};',
    '}',
    '$("test").addEventListener("click",function(){',
    '  $("test").disabled=true; say("確認しています…");',
    '  google.script.run.withSuccessHandler(function(r){$("test").disabled=false; say(r.message)}).withFailureHandler(function(e){$("test").disabled=false; say(e.message)}).zoryntoTestConnection(payload());',
    '});',
    '$("run").addEventListener("click",function(){',
    '  $("run").disabled=true; say("処理しています…");',
    '  google.script.run.withSuccessHandler(function(r){$("run").disabled=false; say(r.message)}).withFailureHandler(function(e){$("run").disabled=false; say(e.message)}).zoryntoRunSelection(payload());',
    '});',
    'google.script.run.withSuccessHandler(init).zoryntoLoadState();',
    '</script></body></html>'
  ].join("");
}
