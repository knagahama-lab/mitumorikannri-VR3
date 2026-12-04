// ============================================================
// 61_assembly_master.gs
// 組立費マスタ（枠構成 × 基板種別 ごとの 原価・公表単価）
//
//   価格表 → 基板価格表 の頭文字の選択に「組立費」を追加し、そこから開く。
//   1行 = 枠構成（PFK25 など）× 基板種別（主基板・液晶演出(AG5) など）× 費目
//     費目：組立費（通常）／エコリユースの基板で発生する 解体費・ICT検査費・FCT検査費
//   単価の列 = 見本機／数量帯6区分（1～1,000 … 10,001～）／中古基板使用 を、原価と公表単価のそれぞれに持つ
//     値は 数値・「-」（対象外）・空欄（未設定）
//   ・金額を変えるときは変更理由が必須（シート「組立費マスタ_履歴」に残す）
//   ・提出見積書・コスト査定表・仕入見積書を添付できる（Drive に保存。版は残す）
//     ロット数（見本機・数量帯・中古基板使用）ごとに添付できる。1つのファイルを複数のロット数に付けてもよい
//     最新の添付のリンクは「組立費マスタ」シートの右端の列にも出す
//   ・初期データは「組立費_単価表_整形版.xlsx」（2026/11）の内容
//   シート: 組立費マスタ / 組立費マスタ_履歴 / 組立費マスタ_添付
// ============================================================

var AM_SHEET = '組立費マスタ';
var AM_HIST_SHEET = '組立費マスタ_履歴';
var AM_DOC_SHEET = '組立費マスタ_添付';
var AM_FOLDER_NAME = '組立費マスタ_添付';
var AM_PROP_FOLDER_ID = 'AM_DOC_FOLDER_ID';
var AM_BANDS = ['見本機', '1～1,000', '1,001～2,500', '2,501～3,500', '3,501～5,000', '5,001～10,000', '10,001～', '中古基板使用'];
var AM_DOC_KINDS = ['提出見積書', 'コスト査定表', '仕入見積書'];
var AM_ITEMS = ['組立費', '解体費', 'ICT検査費', 'FCT検査費'];   // 解体費・ICT検査費・FCT検査費 = エコリユース（中古基板の再利用）
var AM_HEADERS = (function () {
  var h = ['ID', '枠構成', '基板種別'];
  AM_BANDS.forEach(function (b) { h.push('原価_' + b); });
  AM_BANDS.forEach(function (b) { h.push('販売単価_' + b); });
  return h.concat(['見積No', '備考', '状態', '登録日時', '更新日時', '更新者'], AM_DOC_KINDS.map(function (k) { return k + '（最新）'; }), ['費目']);
})();
var AM_C = { ID: 1, FRAME: 2, KIND: 3, COST: 4, SALE: 12, QUOTE: 20, NOTE: 21, STATUS: 22, CREATED: 23, UPDATED: 24, UPDATER: 25, DOC: 26, ITEM: 29 };   // 費目は後から足した列（末尾）
var AM_NCOLS = AM_HEADERS.length;   // 29
var AM_HIST_HEADERS = ['日時', '行ID', '枠構成', '基板種別', '項目', '変更前', '変更後', '差額', '適用日', '理由', '入力者'];
var AM_DOC_HEADERS = ['書類ID', '行ID', '枠構成', '基板種別', '区分', 'ファイル名', 'URL', 'メモ', '登録者', '登録日時', 'ロット数'];   // ロット数：空欄＝全体、複数は「、」区切り

// 初期データ（組立費_単価表_整形版.xlsx。結合セル＝全数量帯で一律の単価は各数量帯に展開済み）
var AM_SEED = [{"frame":"PFK20","kind":"主基板","cost":["-",354.48,354.48,354.48,354.48,354.48,354.48,""],"sale":["","","","","","","",""],"note":""},{"frame":"PFK20","kind":"液晶演出(AG5)","cost":[650.11,445.97,445.97,445.97,445.97,445.97,445.97,""],"sale":["","","","","","","",""],"note":""},{"frame":"PFK20","kind":"枠制御","cost":["","","","","","","",""],"sale":["","","","","","","",""],"note":""},{"frame":"PFK25","kind":"主基板","cost":["-",354.48,354.48,354.48,354.48,354.48,354.48,""],"sale":["",562,562,562,562,562,562,612],"note":""},{"frame":"PFK25","kind":"液晶演出(AG5)","cost":[650.11,445.97,445.97,445.97,445.97,445.97,445.97,1188],"sale":[1188,1118,1118,1118,1118,1118,1118,1488],"note":""},{"frame":"PFK25","kind":"液晶演出(AG6R)","cost":["","","","","","","",""],"sale":[2275,"","","","","","",1567],"note":""},{"frame":"PFK25","kind":"枠制御(ケース含む)","cost":[1568.81,958.86,958.86,958.86,958.86,958.86,958.86,""],"sale":["","","","","","","",""],"note":""},{"frame":"PFK30","kind":"主基板","cost":["-",459.7,416.3,389.59,362.9,297.81,286.96,""],"sale":["",482,482,482,482,482,482,""],"note":""},{"frame":"PFK30","kind":"液晶演出(AG5)","cost":[1241.41,827.6,739.88,696.04,652.17,520.6,498.67,""],"sale":["","","","","","","",""],"note":""},{"frame":"PFK30","kind":"液晶演出(AG6R)　クランプあり／ハーネスなし","cost":["",780.41,708.66,672.79,"",529.24,511.31,""],"sale":["",1924,1924,1924,1924,1924,1924,""],"note":""},{"frame":"PFK30","kind":"液晶演出(AG6R)　クランプなし／ハーネスあり","cost":[975.26,672.4,609.85,573.56,537.27,443.43,427.77,""],"sale":["",1602,1602,1602,1602,1602,1602,""],"note":""},{"frame":"PFK30","kind":"枠制御","cost":[2355.98,1570.64,1474.29,1426.15,1377.98,1233.46,1209.38,""],"sale":["",1643,1643,1643,1643,1643,1643,""],"note":""},{"frame":"SFK15","kind":"主基板","cost":["-",473.94,473.94,473.94,473.94,473.94,473.94,708],"sale":["",708,708,708,708,708,708,""],"note":""},{"frame":"SFK15","kind":"液晶演出(AG5)","cost":[620,425.96,425.96,425.96,425.96,425.96,425.96,""],"sale":["","","","","","","",1244],"note":""},{"frame":"SFK15","kind":"メダル数制御","cost":["-",490.11,490.11,490.11,490.11,490.11,490.11,""],"sale":["",740,740,740,740,740,740,790],"note":""},{"frame":"SFK18","kind":"主基板","cost":["","","","","","","",""],"sale":["",708,708,708,708,708,708,""],"note":"eDとしては、台数別見積りをしたい"},{"frame":"SFK18","kind":"液晶演出(AG5)","cost":["","","","","","","",1244],"sale":["",1244,1244,1244,1244,1244,1244,""],"note":"eDとしては、台数別見積りをしたい"},{"frame":"SFK18","kind":"メダル数制御","cost":[1634.9,1089.93,983.48,930.26,877.03,717.33,690.7,""],"sale":["",740,740,740,740,740,740,790],"note":""}];

function _amSheets() {
  var ss = getSpreadsheet();
  var main = ss.getSheetByName(AM_SHEET), created = false;
  if (!main) {
    main = ss.insertSheet(AM_SHEET);
    created = true;
  }
  if (main.getMaxColumns() < AM_NCOLS) main.insertColumnsAfter(main.getMaxColumns(), AM_NCOLS - main.getMaxColumns());
  if (main.getRange(1, 1, 1, AM_NCOLS).getValues()[0].join('\t') !== AM_HEADERS.join('\t')) {
    main.getRange(1, 1, 1, AM_NCOLS).setValues([AM_HEADERS]).setFontWeight('bold').setBackground('#E3F2FD').setWrap(true);
    main.getRange(1, AM_C.SALE, 1, AM_BANDS.length).setBackground('#FEF08A');
    main.getRange(1, AM_C.DOC, 1, AM_DOC_KINDS.length).setBackground('#E8F5E9');
    main.setFrozenRows(1); main.setFrozenColumns(3);
    main.getRange(2, AM_C.CREATED, main.getMaxRows() - 1, 2).setNumberFormat('@');
  }
  var hist = ss.getSheetByName(AM_HIST_SHEET);
  if (!hist) { hist = ss.insertSheet(AM_HIST_SHEET); hist.getRange(1, 1, 1, AM_HIST_HEADERS.length).setValues([AM_HIST_HEADERS]).setFontWeight('bold').setBackground('#FFF3E0'); hist.setFrozenRows(1); hist.getRange(2, 1, hist.getMaxRows() - 1, 1).setNumberFormat('@'); hist.getRange(2, 9, hist.getMaxRows() - 1, 1).setNumberFormat('@'); }
  var doc = ss.getSheetByName(AM_DOC_SHEET);
  if (!doc) { doc = ss.insertSheet(AM_DOC_SHEET); doc.getRange(1, 1, 1, AM_DOC_HEADERS.length).setValues([AM_DOC_HEADERS]).setFontWeight('bold').setBackground('#E8F5E9'); doc.setFrozenRows(1); doc.getRange(2, 10, doc.getMaxRows() - 1, 1).setNumberFormat('@'); }
  if (String(doc.getRange(1, AM_DOC_HEADERS.length).getValue()) !== AM_DOC_HEADERS[AM_DOC_HEADERS.length - 1]) {
    if (doc.getMaxColumns() < AM_DOC_HEADERS.length) doc.insertColumnsAfter(doc.getMaxColumns(), AM_DOC_HEADERS.length - doc.getMaxColumns());
    doc.getRange(1, 1, 1, AM_DOC_HEADERS.length).setValues([AM_DOC_HEADERS]).setFontWeight('bold').setBackground('#E8F5E9');
  }
  if (created) _amSeed(main);
  return { main: main, hist: hist, doc: doc };
}

/** 初回だけ、単価表の内容を入れる */
function _amSeed(main) {
  var now = nowJST(), user = _bpUser();
  var rows = AM_SEED.map(function (s, i) {
    var r = [Utilities.formatString('AM-%03d', i + 1), s.frame, s.kind].concat(s.cost, s.sale, ['', s.note || '', '現行', now, now, user + '（単価表から取込）']);
    while (r.length < AM_NCOLS) r.push('');
    return r;
  });
  if (rows.length) main.getRange(2, 1, rows.length, AM_NCOLS).setValues(rows);
}

/** 単価の値：数値 / '-'（対象外）/ ''（未設定） */
function _amVal(v) {
  if (v === null || v === undefined) return '';
  var s = String(v).normalize('NFKC').replace(/[,¥円\s]/g, '');
  if (s === '') return '';
  if (/^[-‐−ー]$/.test(s)) return '-';
  var n = Number(s);
  return isNaN(n) ? null : Math.round(n * 100) / 100;
}
function _amFmt(v) { return v === '' ? '（空）' : v === '-' ? '-' : String(v); }

function _amRowObj(r, rowNum) {
  return {
    row: rowNum, id: String(r[0]), frame: String(r[AM_C.FRAME - 1] || ''), kind: String(r[AM_C.KIND - 1] || ''),
    cost: r.slice(AM_C.COST - 1, AM_C.COST - 1 + AM_BANDS.length).map(function (v) { var x = _amVal(v); return x === null ? String(v) : x; }),
    sale: r.slice(AM_C.SALE - 1, AM_C.SALE - 1 + AM_BANDS.length).map(function (v) { var x = _amVal(v); return x === null ? String(v) : x; }),
    quoteNo: String(r[AM_C.QUOTE - 1] || ''), note: String(r[AM_C.NOTE - 1] || ''), status: String(r[AM_C.STATUS - 1] || '現行'),
    updatedAt: String(r[AM_C.UPDATED - 1] || ''), updater: String(r[AM_C.UPDATER - 1] || ''),
    item: String(r[AM_C.ITEM - 1] || '') || '組立費',
  };
}

/** 添付の「ロット数」欄 → ロット数の配列（空欄＝全体なので []） */
function _amBandsOf(v) {
  return String(v || '').split(/[、,]/).map(function (x) { return x.trim(); }).filter(function (x) { return AM_BANDS.indexOf(x) >= 0; });
}

/** API：一覧（添付の最新・件数つき） */
function apiAsmList() {
  try {
    var sh = _amSheets(), last = sh.main.getLastRow();
    var data = last > 1 ? sh.main.getRange(2, 1, last - 1, AM_NCOLS).getValues() : [];
    var docs = {}, bandDocs = {};
    var put = function (m, k, d) { var cur = m[k] || { count: 0 }; cur.count++; cur.url = String(d[6]); cur.name = String(d[5]); cur.date = String(d[9] || ''); m[k] = cur; };
    var dl = sh.doc.getLastRow();
    if (dl > 1) sh.doc.getRange(2, 1, dl - 1, AM_DOC_HEADERS.length).getValues().forEach(function (d) {
      if (!d[0]) return;
      put(docs, d[1] + '|' + d[4], d);
      _amBandsOf(d[10]).forEach(function (b) { put(bandDocs, d[1] + '|' + d[4] + '|' + b, d); });
    });
    var hc = {};
    var hl = sh.hist.getLastRow();
    if (hl > 1) sh.hist.getRange(2, 2, hl - 1, 1).getValues().forEach(function (h) { var k = String(h[0]); if (k) hc[k] = (hc[k] || 0) + 1; });
    var rows = [];
    data.forEach(function (r, i) {
      if (!r[0]) return;
      var o = _amRowObj(r, i + 2);
      o.docs = {}; o.bandDocs = {};
      AM_DOC_KINDS.forEach(function (k) {
        o.docs[k] = docs[o.id + '|' + k] || null;
        o.bandDocs[k] = AM_BANDS.map(function (b) { return bandDocs[o.id + '|' + k + '|' + b] || null; });
      });
      o.histCount = hc[o.id] || 0;
      rows.push(o);
    });
    return { success: true, rows: rows, bands: AM_BANDS, docKinds: AM_DOC_KINDS };
  } catch (e) {
    Logger.log('[apiAsmList] ' + e.message + '\n' + e.stack);
    return { success: false, error: e.message };
  }
}

/**
 * API：保存（追加・変更）
 *   p: { id?, frame, kind, cost:[8], sale:[8], quoteNo, note, status, reason, date('yyyy/MM/dd') }
 *   既存の金額を変えるときは reason と date が必須
 */
function apiAsmSave(p) {
  var lock = LockService.getScriptLock();
  try {
    p = p || {};
    var frame = String(p.frame || '').trim(), kind = String(p.kind || '').trim(), item = String(p.item || '組立費');
    if (!frame || !kind) return { success: false, error: '枠構成と基板種別を入力してください' };
    if (AM_ITEMS.indexOf(item) < 0) return { success: false, error: '費目を選んでください' };
    var cost = [], sale = [];
    for (var i = 0; i < AM_BANDS.length; i++) {
      var c = _amVal((p.cost || [])[i]), s = _amVal((p.sale || [])[i]);
      if (c === null) return { success: false, error: '原価（' + AM_BANDS[i] + '）は数値か「-」で入力してください' };
      if (s === null) return { success: false, error: '販売単価（' + AM_BANDS[i] + '）は数値か「-」で入力してください' };
      cost.push(c); sale.push(s);
    }
    if (!lock.tryLock(20000)) return { success: false, error: 'ほかの処理が実行中です。少し待ってからもう一度お試しください' };
    var sh = _amSheets(), last = sh.main.getLastRow();
    var data = last > 1 ? sh.main.getRange(2, 1, last - 1, AM_NCOLS).getValues() : [];
    var now = nowJST(), user = _bpUser();
    var key = function (f, k, it) { return _bpNormName(f) + '|' + _bpNormName(k) + '|' + (String(it || '') || '組立費'); };
    var idx = -1;
    data.forEach(function (r, j) { if (p.id && String(r[0]) === String(p.id)) idx = j; });
    var dup = data.some(function (r, j) { return j !== idx && r[0] && key(r[1], r[2], r[AM_C.ITEM - 1]) === key(frame, kind, item); });
    if (dup) return { success: false, error: frame + ' × ' + kind + ' の ' + item + ' はすでに登録されています' };
    var kindLabel = item === '組立費' ? kind : kind + '／' + item;   // 履歴・添付に書く名前

    if (idx < 0) {
      if (p.id) return { success: false, error: '対象の行が見つかりません（再読み込みしてください）' };
      var nums = data.map(function (r) { var m = String(r[0]).match(/^AM-(\d+)$/); return m ? Number(m[1]) : 0; });
      var id = Utilities.formatString('AM-%03d', (nums.length ? Math.max.apply(null, nums) : 0) + 1);
      var nr = [id, frame, kind].concat(cost, sale, [String(p.quoteNo || ''), String(p.note || ''), String(p.status || '現行'), now, now, user]);
      while (nr.length < AM_NCOLS) nr.push('');
      nr[AM_C.ITEM - 1] = item;
      sh.main.getRange(sh.main.getLastRow() + 1, 1, 1, AM_NCOLS).setValues([nr]);
      return { success: true, id: id, created: true };
    }

    var cur = data[idx], hist = [];
    var date = String(p.date || '').replace(/-/g, '/'), reason = String(p.reason || '').trim();
    var check = function (label, before, after) {
      var b = _amVal(before); if (b === null) b = String(before);
      if (String(b) === String(after)) return;
      hist.push([now, cur[0], frame, kindLabel, label, _amFmt(b), _amFmt(after),
        (typeof b === 'number' && typeof after === 'number') ? Math.round((after - b) * 100) / 100 : '', date, reason, user]);
    };
    for (var k = 0; k < AM_BANDS.length; k++) {
      check('原価_' + AM_BANDS[k], cur[AM_C.COST - 1 + k], cost[k]);
      check('販売単価_' + AM_BANDS[k], cur[AM_C.SALE - 1 + k], sale[k]);
    }
    if (hist.length && (!reason || !date)) return { success: false, error: '金額を変更するので「変更理由」と「適用日」を入力してください（履歴に残ります）' };
    if (String(cur[1]) !== frame) hist.push([now, cur[0], frame, kindLabel, '枠構成', String(cur[1]), frame, '', date, reason, user]);
    if (String(cur[2]) !== kind) hist.push([now, cur[0], frame, kindLabel, '基板種別', String(cur[2]), kind, '', date, reason, user]);
    var curItem = String(cur[AM_C.ITEM - 1] || '') || '組立費';
    if (curItem !== item) hist.push([now, cur[0], frame, kindLabel, '費目', curItem, item, '', date, reason, user]);
    var upd = [frame, kind].concat(cost, sale, [String(p.quoteNo || ''), String(p.note || ''), String(p.status || '現行')]);
    var rowNum = idx + 2;
    sh.main.getRange(rowNum, 2, 1, upd.length).setValues([upd]);
    sh.main.getRange(rowNum, AM_C.UPDATED, 1, 2).setValues([[now, user]]);
    sh.main.getRange(rowNum, AM_C.ITEM).setValue(item);
    if (hist.length) sh.hist.getRange(sh.hist.getLastRow() + 1, 1, hist.length, AM_HIST_HEADERS.length).setValues(hist);
    return { success: true, id: String(cur[0]), historyAdded: hist.length };
  } catch (e) {
    Logger.log('[apiAsmSave] ' + e.message + '\n' + e.stack);
    return { success: false, error: e.message };
  } finally { try { lock.releaseLock(); } catch (e2) {} }
}

/** API：変更履歴  p: { id } */
function apiAsmHistory(p) {
  try {
    var sh = _amSheets(), last = sh.hist.getLastRow(), id = String((p || {}).id || '');
    var rows = last > 1 ? sh.hist.getRange(2, 1, last - 1, AM_HIST_HEADERS.length).getValues() : [];
    var out = rows.filter(function (h) { return String(h[1]) === id; }).map(function (h) {
      return { at: String(h[0]), field: String(h[4]), before: String(h[5]), after: String(h[6]), diff: h[7] === '' ? '' : Number(h[7]), date: String(h[8]), reason: String(h[9]), user: String(h[10]) };
    });
    out.reverse();
    return { success: true, rows: out };
  } catch (e) { return { success: false, error: e.message }; }
}

// ------------------------------------------------------------
// 添付（提出見積書・コスト査定表・仕入見積書）
// ------------------------------------------------------------
function _amDocFolder() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(AM_PROP_FOLDER_ID);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var parent = DriveApp.getFolderById(CONFIG.WEB_UPLOAD_FOLDER_ID);
  var it = parent.getFoldersByName(AM_FOLDER_NAME);
  var folder = it.hasNext() ? it.next() : parent.createFolder(AM_FOLDER_NAME);
  props.setProperty(AM_PROP_FOLDER_ID, folder.getId());
  return folder;
}

/** 組立費マスタの行の右端に、区分ごとの最新の添付のリンクを書く */
function _amWriteDocLinks(sh, rowId) {
  var last = sh.main.getLastRow(); if (last < 2) return;
  var ids = sh.main.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); });
  var i = ids.indexOf(String(rowId)); if (i < 0) return;
  var latest = {}, dl = sh.doc.getLastRow();
  if (dl > 1) sh.doc.getRange(2, 1, dl - 1, AM_DOC_HEADERS.length).getValues().forEach(function (d) { if (d[0] && String(d[1]) === String(rowId)) latest[String(d[4])] = d; });
  var cells = AM_DOC_KINDS.map(function (k) { var d = latest[k]; return d ? _bpLinkFormula(String(d[6]), String(d[5])) : ''; });
  sh.main.getRange(i + 2, AM_C.DOC, 1, cells.length).setValues([cells]);
}

function apiAsmDocUpload(p) {
  try {
    p = p || {};
    if (!p.base64Data || !p.fileName) return { success: false, error: 'ファイルデータが不足しています' };
    if (AM_DOC_KINDS.indexOf(p.kind) < 0) return { success: false, error: '区分を選んでください' };
    var sh = _amSheets(), last = sh.main.getLastRow();
    var row = (last > 1 ? sh.main.getRange(2, 1, last - 1, AM_NCOLS).getValues() : []).filter(function (r) { return String(r[0]) === String(p.id); })[0];
    if (row && row[AM_C.ITEM - 1] && row[AM_C.ITEM - 1] !== '組立費') row = [row[0], row[1], row[2] + '／' + row[AM_C.ITEM - 1]];
    if (!row) return { success: false, error: '対象の行が見つかりません' };
    var safe = function (s) { return String(s).replace(/[\/\\:*?"<>|]/g, '_'); };
    var stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
    var blob = Utilities.newBlob(Utilities.base64Decode(p.base64Data), p.mimeType || 'application/octet-stream',
      safe(row[1] + '_' + row[2]) + '_' + p.kind + '_' + stamp + '_' + safe(p.fileName));
    var bands = (p.bands || []).filter(function (b) { return AM_BANDS.indexOf(b) >= 0; });
    var file = _amDocFolder().createFile(blob);
    sh.doc.appendRow([_bpId('AD'), String(p.id), row[1], row[2], p.kind, String(p.fileName), file.getUrl(), String(p.memo || ''), _bpUser(), nowJST(), bands.join('、')]);
    _amWriteDocLinks(sh, p.id);
    return { success: true, url: file.getUrl() };
  } catch (e) {
    Logger.log('[apiAsmDocUpload] ' + e.message);
    return { success: false, error: e.message };
  }
}

function apiAsmDocList(p) {
  try {
    var sh = _amSheets(), last = sh.doc.getLastRow(), id = String((p || {}).id || '');
    var rows = last > 1 ? sh.doc.getRange(2, 1, last - 1, AM_DOC_HEADERS.length).getValues() : [];
    var out = rows.filter(function (d) { return d[0] && String(d[1]) === id; }).map(function (d) {
      return { docId: String(d[0]), kind: String(d[4]), fileName: String(d[5]), url: String(d[6]), memo: String(d[7] || ''), user: String(d[8] || ''), at: String(d[9] || ''), bands: _amBandsOf(d[10]) };
    });
    out.reverse();
    return { success: true, rows: out };
  } catch (e) { return { success: false, error: e.message }; }
}

/** 添付リンクを外す（Drive上のファイルは消さない） */
function apiAsmDocDelete(p) {
  try {
    var sh = _amSheets(), last = sh.doc.getLastRow();
    if (last <= 1) return { success: false, error: '添付がありません' };
    var v = sh.doc.getRange(2, 1, last - 1, 2).getValues();
    for (var i = 0; i < v.length; i++) {
      if (String(v[i][0]) === String((p || {}).docId)) {
        var rowId = String(v[i][1]);
        sh.doc.deleteRow(i + 2);
        _amWriteDocLinks(sh, rowId);
        return { success: true };
      }
    }
    return { success: false, error: '添付が見つかりません' };
  } catch (e) { return { success: false, error: e.message }; }
}
