// ============================================================
// 61_assembly_master.gs
// 組立費マスタ（枠構成 × 基板種別 ごとの 原価・公表単価）
//
//   価格表 → 基板価格表 の頭文字の選択に「組立費」を追加し、そこから開く。
//   1行 = 枠構成（PFK25 など）× 基板種別（主基板・液晶演出(AG5) など）× 費目
//     費目：組立費（通常）／エコリユースの基板で発生する 解体費・ICT検査費・FCT検査費
//   対象機種：空欄＝共通／頭文字（NA・A・D・C・E）／機種コード（A85 など）。組立費は機種の頭文字ごとに見積を提出するため
//     ある機種の単価は 機種専用 → 頭文字 → 共通 の順に、登録があるものを使う
//   単価の列 = 見本機／数量帯6区分（1～1,000 … 10,001～）／ALL中古基板使用／D基板中古使用 を、原価と公表単価のそれぞれに持つ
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
var AM_BANDS = ['見本機', '1～1,000', '1,001～2,500', '2,501～3,500', '3,501～5,000', '5,001～10,000', '10,001～', 'ALL中古基板使用', 'D基板中古使用', 'アフター用（ハーネス無）', '主基板（基板入力）'];
var AM_BAND_ALIAS = { '中古基板使用': 'ALL中古基板使用' };   // 旧名（添付・機種の構成に保存済みのものを読み替える）
var AM_BASE_BANDS = 8;   // シートで左側に並ぶ列の数。9番目以降（D基板中古使用・アフター用・主基板）は後から足したので右端に「原価・販売単価」の2列ずつある
var AM_DOC_KINDS = ['提出見積書', 'コスト査定表', '仕入見積書'];
var AM_ITEMS = ['組立費', '解体費', 'ICT検査費', 'FCT検査費'];   // 解体費・ICT検査費・FCT検査費 = エコリユース（中古基板の再利用）
var AM_HEADERS = (function () {
  var h = ['ID', '枠構成', '基板種別'];
  var base = AM_BANDS.slice(0, AM_BASE_BANDS);
  base.forEach(function (b) { h.push('原価_' + b); });
  base.forEach(function (b) { h.push('販売単価_' + b); });
  return h.concat(['見積No', '備考', '状態', '登録日時', '更新日時', '更新者'], AM_DOC_KINDS.map(function (k) { return k + '（最新）'; }), ['費目', '対象機種'], [].concat.apply([], AM_BANDS.slice(AM_BASE_BANDS).map(function (b) { return ['原価_' + b, '販売単価_' + b]; })));
})();
var AM_C = { ID: 1, FRAME: 2, KIND: 3, COST: 4, SALE: 12, QUOTE: 20, NOTE: 21, STATUS: 22, CREATED: 23, UPDATED: 24, UPDATER: 25, DOC: 26, ITEM: 29, TARGET: 30, COST2: 31, SALE2: 32 };   // 費目より右は後から足した列
var AM_NCOLS = AM_HEADERS.length;   // 36（9番目以降の区分は 31列目から原価・販売単価の2列ずつ）
var AM_INITIAL_ORDER = ['NA', 'A', 'D', 'C', 'E'];   // 頭文字の並び順（一覧は 52_assembly_quotes.gs の設定を使う）
var AM_HIST_HEADERS = ['日時', '行ID', '枠構成', '基板種別', '項目', '変更前', '変更後', '差額', '適用日', '理由', '入力者'];
var AM_DOC_HEADERS = ['書類ID', '行ID', '枠構成', '基板種別', '区分', 'ファイル名', 'URL', 'メモ', '登録者', '登録日時', 'ロット数'];   // ロット数：空欄＝全体、複数は「、」区切り

// 初期データ（組立費_単価表_整形版.xlsx。結合セル＝全数量帯で一律の単価は各数量帯に展開済み）
var AM_SEED = [{"frame":"PFK20","kind":"主基板","cost":["-",354.48,354.48,354.48,354.48,354.48,354.48,""],"sale":["","","","","","","",""],"note":""},{"frame":"PFK20","kind":"液晶演出(AG5)","cost":[650.11,445.97,445.97,445.97,445.97,445.97,445.97,""],"sale":["","","","","","","",""],"note":""},{"frame":"PFK20","kind":"枠制御","cost":["","","","","","","",""],"sale":["","","","","","","",""],"note":""},{"frame":"PFK25","kind":"主基板","cost":["-",354.48,354.48,354.48,354.48,354.48,354.48,""],"sale":["",562,562,562,562,562,562,612],"note":""},{"frame":"PFK25","kind":"液晶演出(AG5)","cost":[650.11,445.97,445.97,445.97,445.97,445.97,445.97,1188],"sale":[1188,1118,1118,1118,1118,1118,1118,1488],"note":""},{"frame":"PFK25","kind":"液晶演出(AG6R)","cost":["","","","","","","",""],"sale":[2275,"","","","","","",1567],"note":""},{"frame":"PFK25","kind":"枠制御(ケース含む)","cost":[1568.81,958.86,958.86,958.86,958.86,958.86,958.86,""],"sale":["","","","","","","",""],"note":""},{"frame":"PFK30","kind":"主基板","cost":["-",459.7,416.3,389.59,362.9,297.81,286.96,""],"sale":["",482,482,482,482,482,482,""],"note":""},{"frame":"PFK30","kind":"液晶演出(AG5)","cost":[1241.41,827.6,739.88,696.04,652.17,520.6,498.67,""],"sale":["","","","","","","",""],"note":""},{"frame":"PFK30","kind":"液晶演出(AG6R)　クランプあり／ハーネスなし","cost":["",780.41,708.66,672.79,"",529.24,511.31,""],"sale":["",1924,1924,1924,1924,1924,1924,""],"note":""},{"frame":"PFK30","kind":"液晶演出(AG6R)　クランプなし／ハーネスあり","cost":[975.26,672.4,609.85,573.56,537.27,443.43,427.77,""],"sale":["",1602,1602,1602,1602,1602,1602,""],"note":""},{"frame":"PFK30","kind":"枠制御","cost":[2355.98,1570.64,1474.29,1426.15,1377.98,1233.46,1209.38,""],"sale":["",1643,1643,1643,1643,1643,1643,""],"note":""},{"frame":"SFK15","kind":"主基板","cost":["-",473.94,473.94,473.94,473.94,473.94,473.94,708],"sale":["",708,708,708,708,708,708,""],"note":""},{"frame":"SFK15","kind":"液晶演出(AG5)","cost":[620,425.96,425.96,425.96,425.96,425.96,425.96,""],"sale":["","","","","","","",1244],"note":""},{"frame":"SFK15","kind":"メダル数制御","cost":["-",490.11,490.11,490.11,490.11,490.11,490.11,""],"sale":["",740,740,740,740,740,740,790],"note":""},{"frame":"SFK18","kind":"主基板","cost":["","","","","","","",""],"sale":["",708,708,708,708,708,708,""],"note":"eDとしては、台数別見積りをしたい"},{"frame":"SFK18","kind":"液晶演出(AG5)","cost":["","","","","","","",1244],"sale":["",1244,1244,1244,1244,1244,1244,""],"note":"eDとしては、台数別見積りをしたい"},{"frame":"SFK18","kind":"メダル数制御","cost":[1634.9,1089.93,983.48,930.26,877.03,717.33,690.7,""],"sale":["",740,740,740,740,740,740,790],"note":""}];

/** 使える頭文字（NA・A・D・C・E … の順。組立費見積の「⚙ 設定」で足した頭文字は後ろに付く） */
function _amInitials() {
  var all = _aqInitials();
  return AM_INITIAL_ORDER.filter(function (x) { return all.indexOf(x) >= 0; }).concat(all.filter(function (x) { return AM_INITIAL_ORDER.indexOf(x) < 0; }));
}
/** 対象機種をそろえる：''＝共通／'A'／'A85'。使えない値は null */
function _amTarget(v) {
  var t = String(v == null ? '' : v).normalize('NFKC').toUpperCase().replace(/\s/g, '');
  if (t === '' || t === '共通') return '';
  if (_amInitials().indexOf(t) >= 0) return t;
  return t.length <= 20 && _aqMachineInitial(t) ? t : null;
}
function _amTargetInitial(t) { return !t ? '' : _amInitials().indexOf(t) >= 0 ? t : _aqMachineInitial(t); }
/** 履歴・添付・ファイル名に書く枠構成（対象機種つき） */
function _amFrameLabel(target, frame) { return (target ? target + ' ' : '') + frame; }
/** 行の単価（9区分）を並び順どおりに取り出す */
function _amPrices(r, col, col2) { var x = r.slice(col - 1, col - 1 + AM_BASE_BANDS); for (var i = AM_BASE_BANDS; i < AM_BANDS.length; i++) { var v = r[col2 - 1 + (i - AM_BASE_BANDS) * 2]; x.push(v === undefined ? '' : v); } return x; }
/** 9番目以降の区分を右端の列に書く形（原価・販売単価の交互） */
function _amExtra(cost, sale) { var o = []; for (var i = AM_BASE_BANDS; i < AM_BANDS.length; i++) o.push(cost[i] === undefined ? '' : cost[i], sale[i] === undefined ? '' : sale[i]); return o; }
/** 1行分の配列を作る（AM_HEADERS の並び） */
function _amBuildRow(o) {
  var r = [o.id, o.frame, o.kind].concat(o.cost.slice(0, AM_BASE_BANDS), o.sale.slice(0, AM_BASE_BANDS), [o.quoteNo || '', o.note || '', o.status || '現行', o.now, o.now, o.user]);
  while (r.length < AM_NCOLS) r.push('');
  r[AM_C.ITEM - 1] = o.item || '組立費'; r[AM_C.TARGET - 1] = o.target || '';
  _amExtra(o.cost, o.sale).forEach(function (v, i) { r[AM_C.COST2 - 1 + i] = v; });
  return r;
}
function _amKey(target, f, k, it) { return [String(target || ''), _bpNormName(f), _bpNormName(k), String(it || '') || '組立費'].join('|'); }
function _amNextNum(data) { return data.reduce(function (m, r) { var x = String(r[0]).match(/^AM-(\d+)$/); return x ? Math.max(m, Number(x[1])) : m; }, 0) + 1; }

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
    main.getRange(1, AM_C.SALE, 1, AM_BASE_BANDS).setBackground('#FEF08A');
    for (var si = AM_C.SALE2; si <= AM_NCOLS; si += 2) main.getRange(1, si).setBackground('#FEF08A');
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
    cost: _amPrices(r, AM_C.COST, AM_C.COST2).map(function (v) { var x = _amVal(v); return x === null ? String(v) : x; }),
    sale: _amPrices(r, AM_C.SALE, AM_C.SALE2).map(function (v) { var x = _amVal(v); return x === null ? String(v) : x; }),
    quoteNo: String(r[AM_C.QUOTE - 1] || ''), note: String(r[AM_C.NOTE - 1] || ''), status: String(r[AM_C.STATUS - 1] || '現行'),
    updatedAt: String(r[AM_C.UPDATED - 1] || ''), updater: String(r[AM_C.UPDATER - 1] || ''),
    item: String(r[AM_C.ITEM - 1] || '') || '組立費', target: _amTarget(r[AM_C.TARGET - 1]) || '',
  };
}

/** 添付の「ロット数」欄 → ロット数の配列（空欄＝全体なので []） */
function _amBandsOf(v) {
  return String(v || '').split('、').map(function (x) { x = x.trim(); return AM_BAND_ALIAS[x] || x; }).filter(function (x) { return AM_BANDS.indexOf(x) >= 0; });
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
    return { success: true, rows: rows, bands: AM_BANDS, docKinds: AM_DOC_KINDS, initials: _amInitials() };
  } catch (e) {
    Logger.log('[apiAsmList] ' + e.message + '\n' + e.stack);
    return { success: false, error: e.message };
  }
}

/**
 * API：保存（追加・変更）
 *   p: { id?, target('' | 'A' | 'A85'), frame, kind, cost:[9], sale:[9], quoteNo, note, status, reason, date('yyyy/MM/dd') }
 *   既存の金額を変えるときは reason と date が必須
 */
function apiAsmSave(p) {
  var lock = LockService.getScriptLock();
  try {
    p = p || {};
    var frame = String(p.frame || '').trim(), kind = String(p.kind || '').trim(), item = String(p.item || '組立費');
    if (!frame || !kind) return { success: false, error: '枠構成と基板種別を入力してください' };
    var target = _amTarget(p.target);
    if (target === null) return { success: false, error: '対象機種は 空欄（共通）・頭文字（' + _amInitials().join('・') + '）・機種コード（例 A85）で入力してください' };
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
    var idx = -1;
    data.forEach(function (r, j) { if (p.id && String(r[0]) === String(p.id)) idx = j; });
    var dup = data.some(function (r, j) { return j !== idx && r[0] && _amKey(_amTarget(r[AM_C.TARGET - 1]), r[1], r[2], r[AM_C.ITEM - 1]) === _amKey(target, frame, kind, item); });
    if (dup) return { success: false, error: (target || '共通') + '：' + frame + ' × ' + kind + ' の ' + item + ' はすでに登録されています（見えないときは「廃止も表示」を確認してください）' };
    var frameLabel = _amFrameLabel(target, frame);
    var kindLabel = item === '組立費' ? kind : kind + '／' + item;   // 履歴・添付に書く名前

    if (idx < 0) {
      if (p.id) return { success: false, error: '対象の行が見つかりません（再読み込みしてください）' };
      var id = Utilities.formatString('AM-%03d', _amNextNum(data));
      var nr = _amBuildRow({ id: id, target: target, frame: frame, kind: kind, item: item, cost: cost, sale: sale, quoteNo: String(p.quoteNo || ''), note: String(p.note || ''), status: String(p.status || '現行'), now: now, user: user });
      sh.main.getRange(sh.main.getLastRow() + 1, 1, 1, AM_NCOLS).setValues([nr]);
      return { success: true, id: id, created: true };
    }

    var cur = data[idx], hist = [];
    var date = String(p.date || '').replace(/-/g, '/'), reason = String(p.reason || '').trim();
    var check = function (label, before, after) {
      var b = _amVal(before); if (b === null) b = String(before);
      if (String(b) === String(after)) return;
      hist.push([now, cur[0], frameLabel, kindLabel, label, _amFmt(b), _amFmt(after),
        (typeof b === 'number' && typeof after === 'number') ? Math.round((after - b) * 100) / 100 : '', date, reason, user]);
    };
    var curCost = _amPrices(cur, AM_C.COST, AM_C.COST2), curSale = _amPrices(cur, AM_C.SALE, AM_C.SALE2);
    for (var k = 0; k < AM_BANDS.length; k++) {
      check('原価_' + AM_BANDS[k], curCost[k], cost[k]);
      check('販売単価_' + AM_BANDS[k], curSale[k], sale[k]);
    }
    if (hist.length && (!reason || !date)) return { success: false, error: '金額を変更するので「変更理由」と「適用日」を入力してください（履歴に残ります）' };
    if (String(cur[1]) !== frame) hist.push([now, cur[0], frameLabel, kindLabel, '枠構成', String(cur[1]), frame, '', date, reason, user]);
    if (String(cur[2]) !== kind) hist.push([now, cur[0], frameLabel, kindLabel, '基板種別', String(cur[2]), kind, '', date, reason, user]);
    var curTarget = _amTarget(cur[AM_C.TARGET - 1]) || '';
    if (curTarget !== target) hist.push([now, cur[0], frameLabel, kindLabel, '対象機種', curTarget || '共通', target || '共通', '', date, reason, user]);
    var curItem = String(cur[AM_C.ITEM - 1] || '') || '組立費';
    if (curItem !== item) hist.push([now, cur[0], frameLabel, kindLabel, '費目', curItem, item, '', date, reason, user]);
    var upd = [frame, kind].concat(cost.slice(0, AM_BASE_BANDS), sale.slice(0, AM_BASE_BANDS), [String(p.quoteNo || ''), String(p.note || ''), String(p.status || '現行')]);
    var rowNum = idx + 2;
    sh.main.getRange(rowNum, 2, 1, upd.length).setValues([upd]);
    sh.main.getRange(rowNum, AM_C.UPDATED, 1, 2).setValues([[now, user]]);
    sh.main.getRange(rowNum, AM_C.ITEM, 1, AM_NCOLS - AM_C.ITEM + 1).setValues([[item, target].concat(_amExtra(cost, sale))]);
    if (hist.length) sh.hist.getRange(sh.hist.getLastRow() + 1, 1, hist.length, AM_HIST_HEADERS.length).setValues(hist);
    return { success: true, id: String(cur[0]), historyAdded: hist.length };
  } catch (e) {
    Logger.log('[apiAsmSave] ' + e.message + '\n' + e.stack);
    return { success: false, error: e.message };
  } finally { try { lock.releaseLock(); } catch (e2) {} }
}

/**
 * API：いま使っている単価を、頭文字・機種用にまとめて複製する（すでに登録がある組み合わせは作らない）
 *   p: { target: 'A' | 'A85', frames: ['PFK25', …] }   複製元：機種なら 頭文字の単価 → 無ければ共通
 */
function apiAsmCopyTarget(p) {
  var lock = LockService.getScriptLock();
  try {
    p = p || {};
    var target = _amTarget(p.target), frames = (p.frames || []).map(_bpNormName);
    if (!target) return { success: false, error: '作成する頭文字か機種コードを指定してください' };
    if (!frames.length) return { success: false, error: '枠構成を選んでください' };
    if (!lock.tryLock(20000)) return { success: false, error: 'ほかの処理が実行中です。少し待ってからもう一度お試しください' };
    var sh = _amSheets(), last = sh.main.getLastRow();
    var data = last > 1 ? sh.main.getRange(2, 1, last - 1, AM_NCOLS).getValues() : [];
    var rows = data.filter(function (r) { return r[0]; }).map(function (r) { return _amRowObj(r); }), has = {};
    rows.forEach(function (o) { has[_amKey(o.target, o.frame, o.kind, o.item)] = true; });
    var ini = _amTargetInitial(target), num = _amNextNum(data), now = nowJST(), user = _bpUser(), out = [], skipped = 0;
    (ini !== target ? [ini, ''] : ['']).forEach(function (src) {
      rows.forEach(function (o) {
        if (o.target !== src || o.status === '廃止' || frames.indexOf(_bpNormName(o.frame)) < 0) return;
        if (!o.cost.concat(o.sale).some(function (v) { return typeof v === 'number'; })) return;   // 単価が1つも無い行は作らない
        var k = _amKey(target, o.frame, o.kind, o.item);
        if (has[k]) { if (has[k] === true) skipped++; return; }
        has[k] = 'new';
        out.push(_amBuildRow({ id: Utilities.formatString('AM-%03d', num++), target: target, frame: o.frame, kind: o.kind, item: o.item, cost: o.cost, sale: o.sale, note: o.note, now: now, user: user }));
      });
    });
    if (out.length) sh.main.getRange(sh.main.getLastRow() + 1, 1, out.length, AM_NCOLS).setValues(out);
    return { success: true, created: out.length, skipped: skipped };
  } catch (e) {
    Logger.log('[apiAsmCopyTarget] ' + e.message);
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
    if (!row) return { success: false, error: '対象の行が見つかりません' };
    var it = String(row[AM_C.ITEM - 1] || '');
    row = [row[0], _amFrameLabel(_amTarget(row[AM_C.TARGET - 1]), row[1]), row[2] + (it && it !== '組立費' ? '／' + it : '')];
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
