// ============================================================
// 66_cpm_order_qty.gs
// 客先マスタに「発注数」を載せる
//
//   ・客先品番マスタ（システム）：空欄の「前回発注数」を注文書から補い、25列目に「累計発注数」を書く
//   ・共有スプレッドシートの客先マスタ（CQ_EXT_ID / CQ_EXT_GID）：見出しから部品コードの列を探し、
//     「前回の発注数」「累計発注数」「前回の発注日」の列に書く。列が無ければ右端に追加する（既存の列・行は変更しない）
//     そのシートが IMPORTRANGE で客先品番マスタを映している場合は、値ではなく「累計発注数」の列を映す関数を右隣に足す
//   ・数えるのは有効な注文書だけ（キャンセル・再発行前・数量訂正前の行は除く。65 の _diOrders と同じ）
//   1時間ごと（cpmDedupeHourly の後）と、客先部品コード画面の「🔢 発注数を更新」で実行
// ============================================================

var CQ_COL_TOTAL = 25, CQ_HEAD_TOTAL = '累計発注数';
var CQ_EXT_ID = '1oQs-gg_vQ7oauwxMOM_7DcPLue7lT0rfwn-6J6HfREk', CQ_EXT_GID = 1373495978;
var CQ_EXT_HEADS = ['前回の発注数', '累計発注数', '前回の発注日'];

/** 注文の一覧 → { last, date, orderNo, price, mgmtId, total }（同じ注文書に同じ品番が複数行あれば合計） */
function _cqSum(list) {
  var v = list.filter(function (o) { return !o.kind && o.qty; }); if (!v.length) return null;
  var top = v.slice().sort(function (a, b) { return String(b.date).localeCompare(String(a.date)) || b.row - a.row; })[0];
  var add = function (t, o) { return t + o.qty; };
  return { last: v.filter(function (o) { return o.mgmtId === top.mgmtId; }).reduce(add, 0), total: v.reduce(add, 0), date: top.date, orderNo: top.orderNo || top.no, price: top.price, mgmtId: top.mgmtId };
}
function _cqTotals() {
  var by = _diOrders(), code = {}, names = {}, name = {};
  Object.keys(by).forEach(function (c) {
    var s = _cqSum(by[c]); if (s) code[c] = s;
    by[c].forEach(function (o) { var k = _cpNameKey(o.name); if (k) (names[k] = names[k] || []).push(o); });
  });
  Object.keys(names).forEach(function (k) { var s = _cqSum(names[k]); if (s) name[k] = s; });
  return { code: code, name: name };
}

/** 客先品番マスタ */
function _cqMaster(T) {
  var sh = _cpmSheet(), last = sh.getLastRow(), filled = 0; if (last < 2) return { rows: 0, filled: 0 };
  if (sh.getMaxColumns() < CQ_COL_TOTAL) sh.insertColumnsAfter(sh.getMaxColumns(), CQ_COL_TOTAL - sh.getMaxColumns());
  if (String(sh.getRange(1, CQ_COL_TOTAL).getValue()) !== CQ_HEAD_TOTAL) sh.getRange(1, CQ_COL_TOTAL).setValue(CQ_HEAD_TOTAL).setFontWeight('bold').setBackground('#DCFCE7');
  var rows = sh.getRange(2, 1, last - 1, CPM_HEADERS.length).getValues();
  var tot = rows.map(function (r, i) {
    var t = T.code[_cpmCode(r[CPM.CODE])]; if (!t) return [''];
    if (!_cpmNum(r[CPM.LAST_QTY])) {   // 見積・構成表から登録しただけの行は、前回の注文が空のまま残っている
      var no = String(r[CPM.LAST_ORDER_NO] || '');
      if (!no) sh.getRange(i + 2, CPM.LAST_PRICE + 1, 1, 5).setValues([[t.price, t.last, t.date, t.orderNo, t.mgmtId]]);
      else sh.getRange(i + 2, CPM.LAST_QTY + 1).setValue(t.last);
      filled++;
    }
    return [t.total];
  });
  sh.getRange(2, CQ_COL_TOTAL, tot.length, 1).setNumberFormat('#,##0').setValues(tot);
  return { rows: tot.filter(function (x) { return x[0] !== ''; }).length, filled: filled };
}

/**
 * 客先品番マスタを IMPORTRANGE で映しているシート：累計発注数の列も同じ関数で映す
 *   前回数量・前回発注日は元の範囲（A:T）に入っているので足さない。値で書くと行の増減でずれるため関数にする
 */
function _cqImportRange(sh, width) {
  var top = Math.min(5, sh.getLastRow()), fs = sh.getRange(1, 1, top, width).getFormulas(), src = null, done = false;
  var letter = 'Y', want = CPM_SHEET + '!' + letter + ':' + letter;   // CQ_COL_TOTAL（25列目）
  fs.forEach(function (r, i) { r.forEach(function (f, c) {
    if (!/IMPORTRANGE/i.test(f) || f.indexOf(CPM_SHEET) < 0) return;
    if (f.indexOf(want) >= 0) done = true;
    else if (!src) src = { r: i + 1, c: c + 1, f: f };
  }); });
  if (!src && !done) return null;
  if (!done) {
    var m = src.f.match(/IMPORTRANGE\(\s*"([^"]+)"/i); if (!m) throw new Error('共有シート「' + sh.getName() + '」の IMPORTRANGE を読み取れません: ' + src.f);
    // 前の版が値で書いた列（見出しがこちらの3つ）があれば消す
    var head = sh.getRange(src.r, 1, 1, width).getValues()[0], rows = sh.getMaxRows() - src.r + 1;
    var old = head.map(function (h, c) { return CQ_EXT_HEADS.indexOf(String(h)) >= 0 ? c + 1 : 0; }).filter(Number);
    old.forEach(function (c) { sh.getRange(src.r, c, rows, 1).clearContent(); });
    var at = old.length ? old[0] : width + 1;
    if (sh.getMaxColumns() < at) sh.insertColumnsAfter(sh.getMaxColumns(), at - sh.getMaxColumns());
    var like = src.c + CPM.LAST_QTY;   // 「前回数量」の列の見た目に合わせる
    sh.getRange(src.r, like, rows, 1).copyTo(sh.getRange(src.r, at, rows, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(src.r + 1, at, rows - 1, 1).setNumberFormat('#,##0');
    sh.getRange(src.r, at).setFormula('=IMPORTRANGE("' + m[1] + '", "' + want + '")');
    sh.setColumnWidth(at, 80);
    SpreadsheetApp.flush();
  }
  return { name: sh.getName(), rows: sh.getLastRow() - 1, formula: true };
}

/** 共有スプレッドシートの客先マスタ */
function _cqExternal(T) {
  var sh = SpreadsheetApp.openById(CQ_EXT_ID).getSheets().filter(function (s) { return s.getSheetId() === CQ_EXT_GID; })[0];
  if (!sh) throw new Error('共有スプレッドシートに対象のシート（gid=' + CQ_EXT_GID + '）がありません');
  var last = sh.getLastRow(), width = sh.getLastColumn(), tag = '共有シート「' + sh.getName() + '」';
  if (last < 2) throw new Error(tag + 'にデータがありません');
  var im = _cqImportRange(sh, width); if (im) return im;
  var v = sh.getRange(1, 1, last, width).getValues(), hi = -1, cc = -1, nc = -1;
  var norm = function (x) { return String(x == null ? '' : x).normalize('NFKC').replace(/\s/g, ''); };
  var find = function (row, re) { for (var c = 0; c < row.length; c++) if (re.test(norm(row[c]))) return c; return -1; };
  for (var i = 0; i < Math.min(v.length, 15) && hi < 0; i++) {
    cc = find(v[i], /^(客先|お客様|藤商事)?(部品コード|部品番号|品番コード|品番|コード)$/);
    if (cc >= 0) { hi = i; nc = find(v[i], /^(客先)?(品名|部品名)$/); }
  }
  if (hi < 0) throw new Error(tag + 'で「客先部品コード」の見出しが見つかりません');
  // 列を探す。無ければ右端に足す
  var cols = CQ_EXT_HEADS.map(function (h) { return v[hi].map(norm).indexOf(h); }), at = width;
  if (cols[0] < 0) {   // 見出しだけあって中が空の「発注数」「数量」の列があれば、そこに入れる
    var e = v[hi].map(norm).map(function (t, c) { return /^(前回)?(発注数|発注数量|数量)$/.test(t) && v.slice(hi + 1).every(function (r) { return norm(r[c]) === ''; }) ? c : -1; }).filter(function (c) { return c >= 0; });
    if (e.length) cols[0] = e[0];
  }
  cols = cols.map(function (c) { return c >= 0 ? c : at++; });
  if (sh.getMaxColumns() < at) sh.insertColumnsAfter(sh.getMaxColumns(), at - sh.getMaxColumns());
  var hit = 0, n = last - hi - 1; if (n < 1) return { name: sh.getName(), rows: 0, hit: 0 };
  var out = v.slice(hi + 1).map(function (r) {
    var t = T.code[_cpmCode(r[cc])];
    if (!t && !_cpmCode(r[cc]) && nc >= 0) t = T.name[_cpNameKey(r[nc])];   // コードが空の行だけ品名で探す
    if (!t) return ['', '', ''];
    hit++; return [t.last, t.total, t.date];
  });
  if (!hit) throw new Error(tag + 'の部品コードに一致する注文書がありません（シートは変更していません）');
  cols.forEach(function (c, k) {
    if (c >= width) {   // 追加した列は、部品コード列の見出し・本文の見た目に合わせる
      sh.getRange(hi + 1, cc + 1).copyTo(sh.getRange(hi + 1, c + 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      sh.getRange(hi + 2, cc + 1, n, 1).copyTo(sh.getRange(hi + 2, c + 1, n, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      sh.getRange(hi + 1, c + 1).setNumberFormat('@').setValue(CQ_EXT_HEADS[k]);
      sh.setColumnWidth(c + 1, 95);
    }
    var same = c < width && v.slice(hi + 1).every(function (r, i) { return (k === 2 ? _cpDate(r[c]) : String(r[c])) === String(out[i][k]); });
    if (same) return;
    sh.getRange(hi + 2, c + 1, n, 1).setNumberFormat(k === 2 ? '@' : '#,##0').setHorizontalAlignment(k === 2 ? 'center' : 'right').setValues(out.map(function (o) { return [o[k]]; }));
  });
  return { name: sh.getName(), rows: n, hit: hit };
}

/** API：客先マスタの発注数を更新する */
function apiCpmQtySync() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { success: false, error: 'ほかの処理が動いています。1分ほど待ってからもう一度押してください' };
  try {
    var T = _cqTotals(), m = _cqMaster(T), ext = null, warn = '';
    try { ext = _cqExternal(T); } catch (e) { warn = e.message; Logger.log('[CQ external] ' + e.message); }
    return { success: true, master: m, ext: ext, warn: warn };
  } catch (e2) { Logger.log('[apiCpmQtySync] ' + e2.message + '\n' + e2.stack); return { success: false, error: e2.message }; }
  finally { lock.releaseLock(); }
}
