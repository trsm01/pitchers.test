// 庄和高校野球部投手陣 体力測定：サイト内入力フォーム → スプレッドシート保存用
// このスプレッドシートに紐付けた Apps Script として設置し、
// ウェブアプリ（実行ユーザー：自分／アクセスできるユーザー：全員）としてデプロイする。

var SPREADSHEET_ID = "17ftU8aJBh_cvGESaqN4E9NaJWKYRLsgJWrF_TyOGg5A";
var TARGET_SHEET_GID = 915344858;
var ROSTER_SHEET_NAME = "選手名簿";
// 目標ライン（キロライン）の候補。名簿タブB列「目標ライン」に保存する
var TARGET_LINES = [115, 120, 125, 130, 140, 150];
// 管理画面パスワードのSHA-256ハッシュ（平文はコードに残さない）
var ADMIN_PASSWORD_SHA256 = "a642f95e8e9cf002f1fdac808380be6c70ff4db0eaa1531e0049affb906e0b61";
var EVENT_COLUMNS = [
  "除脂肪指数", "垂直跳び", "三段跳び", "5kgMB", "DL 速度",
  "BSQ", "BP", "KWテスト", "10m", "30m",
  "ブリッジ", "90:90", "開脚", "股関節外旋", "立位前屈",
  "足首", "胸郭回旋", "広背筋"
];
// 体重・体脂肪率（除脂肪指数は身長と合わせて自動計算する）
var BODY_COLUMNS = ["体重", "体脂肪率"];
var CATEGORY_VALUES = {
  "KWテスト": ["支持あり困難", "支持あり不可", "支持あり可能", "支持なし可能"],
  "ブリッジ": ["×", "△", "〇", "◎"],
  "90:90": ["×", "△", "〇", "◎"],
  "開脚": ["×", "△", "〇", "◎"],
  "股関節外旋": ["×", "△", "〇", "◎"],
  "立位前屈": ["×", "△", "〇", "◎"],
  "足首": ["×", "△", "〇", "◎"],
  "胸郭回旋": ["×", "△", "〇", "◎"],
  "広背筋": ["×", "△", "〇", "◎"]
};

function doGet(e) {
  var callback = (e && e.parameter && e.parameter.callback) || "";
  var result;
  try {
    var action = (e && e.parameter && e.parameter.action) || "";
    if (action === "submit") {
      result = submitRecord_(JSON.parse(e.parameter.data || "{}"));
    } else if (action === "players") {
      result = { ok: true, players: getRosterNames_(), targets: getRosterTargets_(), heights: getRosterHeights_() };
    } else if (action === "admin") {
      result = adminAction_(JSON.parse(e.parameter.data || "{}"));
    } else {
      result = { ok: true, message: "pitchers.test input endpoint" };
    }
  } catch (err) {
    result = { ok: false, code: "error", message: String(err && err.message || err) };
  }
  var json = JSON.stringify(result);
  var body = callback ? callback + "(" + json + ");" : json;
  return ContentService
    .createTextOutput(body)
    .setMimeType(callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

function submitRecord_(payload) {
  var month = String(payload.month || "").trim();
  var name = String(payload.name || "").trim();
  if (!/^\d{4}-\d{2}$/.test(month)) {
    return { ok: false, code: "validation", message: "測定月の形式が不正です" };
  }
  if (!name || name.length > 50) {
    return { ok: false, code: "validation", message: "氏名が不正です" };
  }

  var checked = validateValues_(payload.values || {});
  if (!checked.ok) return checked;
  var rowValues = checked.rowValues;
  if (checked.filled === 0) {
    return { ok: false, code: "validation", message: "入力された種目がありません" };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = getTargetSheet_();
    ensureBodyColumns_(sheet);
    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
      .map(function (h) { return normalizeHeader_(h); });
    var colIndex = {};
    headers.forEach(function (h, idx) { colIndex[h] = idx; });

    var required = ["タイムスタンプ", "測定月", "氏名"].concat(EVENT_COLUMNS).concat(BODY_COLUMNS);
    for (var r = 0; r < required.length; r++) {
      if (colIndex[required[r]] === undefined) {
        return { ok: false, code: "sheet", message: "シートに列がありません：" + required[r] };
      }
    }

    // 名簿に1人以上登録されている場合は、名簿外の氏名を受け付けない
    var roster = getRosterNames_();
    if (roster.length > 0 && roster.indexOf(name) === -1) {
      return { ok: false, code: "not_in_roster",
        message: "この選手は名簿に登録されていません。指導者に確認してください" };
    }

    var data = sheet.getDataRange().getValues();
    var monthCol = colIndex["測定月"];
    var nameCol = colIndex["氏名"];
    var existingRow = -1;
    for (var d = 1; d < data.length; d++) {
      if (normalizeMonth_(data[d][monthCol]) === month &&
          String(data[d][nameCol]).trim() === name) {
        existingRow = d + 1;
        break;
      }
    }
    applyLeanIndex_(name, rowValues);

    // 既存記録がある場合：空欄は上書きせず、値が変わる種目だけ確認を返す
    if (existingRow !== -1 && !payload.overwrite) {
      var existing = data[existingRow - 1];
      var changes = [];
      EVENT_COLUMNS.concat(BODY_COLUMNS).forEach(function (col) {
        var next = rowValues[col];
        if (next === "" || next === undefined) return;
        var prev = existing[colIndex[col]];
        if (String(prev === undefined || prev === null ? "" : prev) !== String(next)) {
          changes.push({ event: col, from: (prev === undefined || prev === null ? "" : prev), to: next });
        }
      });
      // 変わる種目が無ければ、空欄を埋めるだけなのでそのまま保存する
      if (changes.length > 0) {
        return { ok: false, code: "duplicate",
          message: "同じ選手・測定月の記録があります", changes: changes };
      }
    }

    var row = existingRow !== -1
      ? data[existingRow - 1].slice()
      : new Array(headers.length).fill("");
    while (row.length < headers.length) row.push("");
    row[colIndex["タイムスタンプ"]] = new Date();
    row[colIndex["測定月"]] = month;
    row[colIndex["氏名"]] = name;
    EVENT_COLUMNS.concat(BODY_COLUMNS).forEach(function (col) {
      // 空欄では既存の値を消さない（複数回に分けた送信に対応）
      if (rowValues[col] !== "" && rowValues[col] !== undefined) {
        row[colIndex[col]] = rowValues[col];
      } else if (existingRow === -1) {
        row[colIndex[col]] = "";
      }
    });

    if (existingRow !== -1) {
      sheet.getRange(existingRow, 1, 1, headers.length).setValues([row]);
      return { ok: true, mode: "overwrite", row: existingRow };
    }
    sheet.appendRow(row);
    return { ok: true, mode: "append", row: sheet.getLastRow() };
  } finally {
    lock.releaseLock();
  }
}

// ===== 選手名簿・管理画面 =====

function adminAction_(payload) {
  if (sha256Hex_(String(payload.password || "")) !== ADMIN_PASSWORD_SHA256) {
    return { ok: false, code: "password", message: "パスワードが違います" };
  }
  var op = String(payload.op || "");
  var name = String(payload.name || "").trim();

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = ensureRosterSheet_();
    var entries = readRosterEntries_(sheet);
    var names = entries.map(function (e) { return e.name; });

    if (op === "list") {
      if (names.length === 0) {
        names = seedRosterFromRecords_(sheet);
        entries = readRosterEntries_(sheet);
      }
      return { ok: true, players: names, targets: targetsFromEntries_(entries), heights: heightsFromEntries_(entries) };
    }
    if (op === "add") {
      if (!name || name.length > 50) {
        return { ok: false, code: "validation", message: "氏名が不正です" };
      }
      if (names.indexOf(name) !== -1) {
        return { ok: false, code: "duplicate_name", message: "その選手は既に名簿に登録されています" };
      }
      sheet.appendRow([name, "", ""]); // 目標ライン（B列）・身長（C列）は未設定で追加
      entries = readRosterEntries_(sheet);
      return { ok: true, players: names.concat([name]), targets: targetsFromEntries_(entries), heights: heightsFromEntries_(entries) };
    }
    if (op === "delete") {
      var idx = names.indexOf(name);
      if (idx === -1) {
        return { ok: false, code: "not_found", message: "その選手は名簿にいません" };
      }
      sheet.deleteRow(entries[idx].row); // 目標ラインごと行を削除
      names.splice(idx, 1);
      entries = readRosterEntries_(sheet);
      return { ok: true, players: names, targets: targetsFromEntries_(entries), heights: heightsFromEntries_(entries) };
    }
    if (op === "setTarget") {
      var tidx = names.indexOf(name);
      if (tidx === -1) {
        return { ok: false, code: "not_found", message: "その選手は名簿にいません" };
      }
      var raw = payload.target;
      var target = null;
      if (raw !== undefined && raw !== null && String(raw).trim() !== "") {
        target = normalizeTargetLine_(raw);
        if (target === null) {
          return { ok: false, code: "validation",
            message: "目標ラインは115・120・125・130・140・150キロラインのいずれか、または未設定にしてください" };
        }
      }
      sheet.getRange(entries[tidx].row, 2).setValue(target === null ? "" : target);
      entries = readRosterEntries_(sheet);
      return { ok: true, players: names, targets: targetsFromEntries_(entries), heights: heightsFromEntries_(entries) };
    }
    if (op === "setHeight") {
      var hidx = names.indexOf(name);
      if (hidx === -1) {
        return { ok: false, code: "not_found", message: "その選手は名簿にいません" };
      }
      var hRaw = payload.height;
      var height = null;
      if (hRaw !== undefined && hRaw !== null && String(hRaw).trim() !== "") {
        height = normalizeHeight_(hRaw);
        if (height === null) {
          return { ok: false, code: "validation", message: "身長は100〜220cmの範囲で入力してください" };
        }
      }
      sheet.getRange(entries[hidx].row, 3).setValue(height === null ? "" : height);
      entries = readRosterEntries_(sheet);
      return { ok: true, players: names, targets: targetsFromEntries_(entries), heights: heightsFromEntries_(entries) };
    }
    if (op === "updateRecord") {
      return updateRecord_(payload, names, entries);
    }
    return { ok: false, code: "validation", message: "不明な操作です" };
  } finally {
    lock.releaseLock();
  }
}

// 名簿タブが無ければ作成し、見出しを用意して返す
function ensureRosterSheet_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(ROSTER_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(ROSTER_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1).setValue("氏名");
  }
  // B列見出し「目標ライン」（空欄のときだけ入れる。既存のB列は壊さない）
  if (String(sheet.getRange(1, 2).getValue() || "").trim() === "") {
    sheet.getRange(1, 2).setValue("目標ライン");
  }
  // C列見出し「身長(cm)」
  if (String(sheet.getRange(1, 3).getValue() || "").trim() === "") {
    sheet.getRange(1, 3).setValue("身長(cm)");
  }
  return sheet;
}

// 名簿の氏名一覧（タブが無い・空なら空配列。タブは作らない）
function getRosterNames_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(ROSTER_SHEET_NAME);
  if (!sheet) return [];
  return readRosterNames_(sheet);
}

function readRosterNames_(sheet) {
  return readRosterEntries_(sheet).map(function (e) { return e.name; });
}

// 名簿の行一覧（氏名・目標ライン・シート上の行番号）。B列が空欄・不正値なら目標ライン未設定
function readRosterEntries_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  var entries = [];
  values.forEach(function (row, i) {
    var name = String(row[0] || "").trim();
    if (name) {
      entries.push({ name: name, target: normalizeTargetLine_(row[1]),
        height: normalizeHeight_(row[2]), row: i + 2 });
    }
  });
  return entries;
}

// 目標ライン値の正規化（115/120/125/130/140/150 の数値だけ有効。それ以外・空欄は null）
function normalizeTargetLine_(value) {
  if (value === undefined || value === null || String(value).trim() === "") return null;
  var m = String(value).trim().match(/^(\d+)(?:キロライン|キロ|k)?$/i);
  if (!m) return null;
  var num = parseInt(m[1], 10);
  return TARGET_LINES.indexOf(num) !== -1 ? num : null;
}

function targetsFromEntries_(entries) {
  var targets = {};
  entries.forEach(function (e) {
    if (e.target !== null) targets[e.name] = e.target;
  });
  return targets;
}

// 選手名→目標ラインの対応（タブが無い・空なら空オブジェクト。タブは作らない）
function getRosterTargets_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(ROSTER_SHEET_NAME);
  if (!sheet) return {};
  return targetsFromEntries_(readRosterEntries_(sheet));
}

// 名簿が空のとき、既存記録の氏名から初期投入する
function seedRosterFromRecords_(rosterSheet) {
  var sheet = getTargetSheet_();
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(function (h) { return normalizeHeader_(h); });
  var nameCol = headers.indexOf("氏名");
  if (nameCol === -1) return [];
  var data = sheet.getDataRange().getValues();
  var names = [];
  for (var d = 1; d < data.length; d++) {
    var name = String(data[d][nameCol] || "").trim();
    if (name && names.indexOf(name) === -1) names.push(name);
  }
  if (names.length > 0) {
    rosterSheet.getRange(2, 1, names.length, 1)
      .setValues(names.map(function (n) { return [n]; }));
  }
  return names;
}


// 身長(cm)の正規化（100〜220の数値だけ有効。それ以外・空欄は null）
function normalizeHeight_(value) {
  if (value === undefined || value === null || String(value).trim() === "") return null;
  var num = Number(String(value).trim());
  if (!isFinite(num) || num < 100 || num > 220) return null;
  return Math.round(num * 10) / 10;
}

function heightsFromEntries_(entries) {
  var heights = {};
  entries.forEach(function (e) {
    if (e.height !== null && e.height !== undefined) heights[e.name] = e.height;
  });
  return heights;
}

function getRosterHeights_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(ROSTER_SHEET_NAME);
  if (!sheet) return {};
  return heightsFromEntries_(readRosterEntries_(sheet));
}

// 入力値の検証（種目＋体重・体脂肪率）
function validateValues_(values) {
  var rowValues = {};
  var filled = 0;
  var cols = EVENT_COLUMNS.concat(BODY_COLUMNS);
  for (var i = 0; i < cols.length; i++) {
    var col = cols[i];
    var raw = values[col];
    if (raw === undefined || raw === null || String(raw).trim() === "") {
      rowValues[col] = "";
      continue;
    }
    filled++;
    if (CATEGORY_VALUES[col]) {
      var cat = String(raw).trim();
      if (CATEGORY_VALUES[col].indexOf(cat) === -1) {
        return { ok: false, code: "validation", message: col + " の値が不正です" };
      }
      rowValues[col] = cat;
    } else {
      var num = Number(String(raw).replace(/[０-９．]/g, function (s) {
        return String.fromCharCode(s.charCodeAt(0) - 0xFEE0);
      }));
      if (!isFinite(num) || num < 0 || num > 10000) {
        return { ok: false, code: "validation", message: col + " の数値が不正です" };
      }
      if (col === "体重" && (num <= 0 || num > 300)) {
        return { ok: false, code: "validation", message: "体重の数値が不正です" };
      }
      if (col === "体脂肪率" && (num < 0 || num > 70)) {
        return { ok: false, code: "validation", message: "体脂肪率の数値が不正です" };
      }
      rowValues[col] = num;
    }
  }
  return { ok: true, rowValues: rowValues, filled: filled };
}

// 体重・体脂肪率・身長から除脂肪指数を自動計算して rowValues に入れる
// 除脂肪指数 = 除脂肪体重(kg) / 身長(m)^2、除脂肪体重 = 体重 × (1 - 体脂肪率/100)
function applyLeanIndex_(name, rowValues) {
  var weight = rowValues["体重"];
  var fat = rowValues["体脂肪率"];
  if (weight === "" || weight === undefined || fat === "" || fat === undefined) return;
  var heightCm = getRosterHeights_()[name];
  if (!heightCm) return; // 身長未登録なら計算できない（体重・体脂肪率だけ保存）
  var leanMass = weight * (1 - fat / 100);
  var heightM = heightCm / 100;
  rowValues["除脂肪指数"] = Math.round((leanMass / (heightM * heightM)) * 100) / 100;
}

// 回答シートに体重・体脂肪率の列が無ければ末尾に追加する
function ensureBodyColumns_(sheet) {
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(function (h) { return normalizeHeader_(h); });
  BODY_COLUMNS.forEach(function (col) {
    if (headers.indexOf(col) === -1) {
      sheet.getRange(1, sheet.getLastColumn() + 1).setValue(col);
      headers.push(col);
    }
  });
}

// 管理画面からの記録編集（同じ選手・測定月の行を上書きする）
function updateRecord_(payload, names, entries) {
  var name = String(payload.name || "").trim();
  var month = String(payload.month || "").trim();
  if (!/^\d{4}-\d{2}$/.test(month)) {
    return { ok: false, code: "validation", message: "測定月の形式が不正です" };
  }
  var checked = validateValues_(payload.values || {});
  if (!checked.ok) return checked;
  var rowValues = checked.rowValues;
  applyLeanIndex_(name, rowValues);

  var sheet = getTargetSheet_();
  ensureBodyColumns_(sheet);
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(function (h) { return normalizeHeader_(h); });
  var colIndex = {};
  headers.forEach(function (h, idx) { colIndex[h] = idx; });

  var data = sheet.getDataRange().getValues();
  var monthCol = colIndex["測定月"];
  var nameCol = colIndex["氏名"];
  for (var d = 1; d < data.length; d++) {
    if (normalizeMonth_(data[d][monthCol]) === month &&
        String(data[d][nameCol]).trim() === name) {
      var row = data[d].slice();
      while (row.length < headers.length) row.push("");
      EVENT_COLUMNS.concat(BODY_COLUMNS).forEach(function (col) {
        if (colIndex[col] !== undefined) row[colIndex[col]] = rowValues[col];
      });
      sheet.getRange(d + 1, 1, 1, headers.length).setValues([row]);
      return { ok: true, players: names, targets: targetsFromEntries_(entries),
        heights: heightsFromEntries_(entries), mode: "updated", row: d + 1 };
    }
  }
  return { ok: false, code: "not_found", message: "その選手・測定月の記録が見つかりません" };
}

function sha256Hex_(text) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b + 256) % 256;
    return ("0" + v.toString(16)).slice(-2);
  }).join("");
}

function getTargetSheet_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId() === TARGET_SHEET_GID) return sheets[i];
  }
  for (var j = 0; j < sheets.length; j++) {
    var headers = sheets[j].getRange(1, 1, 1, Math.max(1, sheets[j].getLastColumn()))
      .getValues()[0].map(function (h) { return normalizeHeader_(h); });
    if (headers.indexOf("測定月") !== -1 && headers.indexOf("氏名") !== -1 &&
        headers.indexOf("除脂肪指数") !== -1) {
      return sheets[j];
    }
  }
  throw new Error("対象シートが見つかりません");
}

function normalizeHeader_(header) {
  var h = String(header || "").trim().replace(/[Ａ-Ｚａ-ｚ０-９．：ｍ]/g, function (s) {
    return String.fromCharCode(s.charCodeAt(0) - 0xFEE0);
  });
  if (h.indexOf("10m") !== -1) return "10m";
  if (h.indexOf("30m") !== -1) return "30m";
  if (h.indexOf("5kg") !== -1) return "5kgMB";
  if (h.indexOf("DL") !== -1) return "DL 速度";
  return h;
}

function normalizeMonth_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, "Asia/Tokyo", "yyyy-MM");
  }
  var parts = String(value || "").trim().split(/[-\/]/);
  if (parts.length >= 2) {
    return parts[0] + "-" + ("0" + parts[1]).slice(-2);
  }
  return String(value || "").trim();
}

