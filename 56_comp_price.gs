// ============================================================
// 56_comp_price.gs
// 構成表（54）× 客先品番マスタ（34）× 注文書 の単価管理
//
//   ① 構成表の各品番を「部品コード」で客先品番マスタ・注文書に紐づける（品名が変わっても追える）
//   ② 各品番に 現行単価（最新の注文の単価）／新単価（価格改定の予定）／次回の想定単価 を出す
//   ③ 注文書が来たら、部品コードでその注文を見つけ、単価が想定どおりかを自動でチェックする
//        想定単価 = 新単価（その注文の納入日・発注日が適用日以降なら）→ 1つ前の注文の単価 → 見積単価
//   ④ 価格UPの前に、提出した見積書の単価を「新単価（適用日つき）」として品番マスタに登録しておく
//
//   新単価は 客先品番マスタ の 21〜23列目（新単価／新単価適用日／新単価見積No）に保存する。
//   34 の処理は 20列目までしか書かないので、ここの値を上書きしない。
// ============================================================

var CP_COL_PRICE = 21, CP_COL_DATE = 22, CP_COL_QUOTE = 23;   // 客先品番マスタの列（1始まり）
var CP_HEADERS = ['新単価', '新単価適用日', '新単価見積No'];

function _cpStr(v) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy/MM/dd');
  return String(v).trim();
}
function _cpNum(v) {
  if (v === '' || v === null || v === undefined) return null;
  var n = Number(String(v).normalize('NFKC').replace(/[,¥円\s]/g, ''));
  return isNaN(n) ? null : Math.round(n * 100) / 100;
}
function _cpDate(v) { var s = _cpStr(v).replace(/-/g, '/'), m = s.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})/); return m ? m[1] + '/' + ('0' + m[2]).slice(-2) + '/' + ('0' + m[3]).slice(-2) : ''; }
function _cpToday() { return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd'); }
/** 品名の比較用（全角半角・空白・カッコの違いをならす） */
function _cpNameKey(s) { return String(s || '').normalize('NFKC').toUpperCase().replace(/[\s　]+/g, '').replace(/[（]/g, '(').replace(/[）]/g, ')'); }
function _cpOurs(supplierCode, supplier) { return String(supplierCode).trim() === '9' || /サン電子/.test(String(supplier || '')); }
function _cpClientKey() { return _cpmClientKey('株式会社藤商事'); }

/** 客先品番マスタ：部品コード → { row, client, name, quoteNo, quotePrice, lastPrice, newPrice, newDate, newQuoteNo } （藤商事を優先） */
function _cpMaster() {
  var sh = _cpmSheet(), last = sh.getLastRow(), out = {}, fuji = _cpClientKey();
  if (last < 2) return out;
  var v = sh.getRange(2, 1, last - 1, CP_COL_QUOTE).getValues();
  v.forEach(function (r, i) {
    var code = _cpmCode(r[CPM.CODE]); if (!code) return;
    if (out[code] && out[code].client === fuji && String(r[CPM.CLIENT]) !== fuji) return;
    out[code] = { row: i + 2, client: String(r[CPM.CLIENT]), code: code, name: _cpStr(r[CPM.NAME]), quoteNo: _cpStr(r[CPM.QUOTE_NO]),
                  quoteMgmtId: _cpStr(r[CPM.QUOTE_ID]),
                  quotePrice: _cpNum(r[CPM.QUOTE_PRICE]), lastPrice: _cpNum(r[CPM.LAST_PRICE]), lastDate: _cpDate(r[CPM.LAST_DATE]),
                  newPrice: _cpNum(r[CP_COL_PRICE - 1]), newDate: _cpDate(r[CP_COL_DATE - 1]), newQuoteNo: _cpStr(r[CP_COL_QUOTE - 1]) };
  });
  return out;
}

/** 客先品番マスタの品名索引：品名 → 前回発注日が一番新しい品番（客先コードは機種ごとに変わるため、品名でも単価を引く） */
function _cpMasterByName(master) {
  var out = {};
  Object.keys(master).forEach(function (code) {
    var m = master[code], k = _cpNameKey(m.name); if (!k || !_cpHasPrice(m)) return;
    var cur = out[k];
    if (!cur || String(m.lastDate || '') > String(cur.lastDate || '')) out[k] = m;
  });
  return out;
}
function _cpHasPrice(m) { return !!m && ((m.lastPrice !== null && m.lastPrice !== undefined) || (m.quotePrice !== null && m.quotePrice !== undefined) || (m.newPrice !== null && m.newPrice !== undefined)); }

/** 注文書の明細：部品コード別・品名別（新しい順） */
function _cpOrders() {
  var lines = _cpmOrderLines(), byCode = {}, byName = {};
  if (!lines.length) return { byCode: byCode, byName: byName };
  var os = getSpreadsheet().getSheetByName(CONFIG.SHEET_ORDERS);
  var del = os.getRange(2, ORDER_COLS.FIRST_DELIVERY, os.getLastRow() - 1, 1).getValues();
  var slip = os.getRange(2, ORDER_COLS.ORDER_SLIP_NO, os.getLastRow() - 1, 1).getValues();
  lines.forEach(function (l) {
    if (!l.orderNo && !l.price) return;
    var o = { orderNo: l.orderNo, slipNo: _cpStr(slip[l.row - 2][0]), date: l.orderDate, delivery: _cpDate(del[l.row - 2][0]), qty: l.qty, price: l.price,
              model: l.modelCode, pdfUrl: l.orderPdfUrl, name: l.name };
    var c = _cpmCode(l.code); if (c) (byCode[c] = byCode[c] || []).push(o);
    var n = _cpNameKey(l.name); if (n) (byName[n] = byName[n] || []).push(o);
  });
  var sort = function (m) {
    Object.keys(m).forEach(function (k) {
      var seen = {};
      m[k] = m[k].sort(function (a, b) { return String(b.delivery || b.date).localeCompare(String(a.delivery || a.date)) || String(b.orderNo).localeCompare(String(a.orderNo)); })
        .filter(function (o) { var x = o.orderNo + '|' + o.delivery + '|' + o.price; if (seen[x]) return false; seen[x] = 1; return true; });
    });
  };
  sort(byCode); sort(byName);
  return { byCode: byCode, byName: byName };
}

/** 1品番の単価の見立て */
function _cpJudge(m, orders, today) {
  var latest = orders[0] || null, prev = orders[1] || null;
  var np = m && m.newPrice, nd = m && m.newDate;
  var cur = latest ? latest.price : (m && m.lastPrice) || null;
  var curSrc = latest ? '最新の注文' : (m && m.lastPrice) ? '前回の注文' : '';
  var next = null, nextSrc = '';
  if (np !== null && np !== undefined && (!nd || nd <= today)) { next = np; nextSrc = '新単価（' + (nd ? nd + '〜' : '適用中') + '）'; }
  else if (cur) { next = cur; nextSrc = curSrc; }
  else if (m && m.quotePrice) { next = m.quotePrice; nextSrc = '見積単価' + (m.quoteNo ? '（' + m.quoteNo + '）' : ''); }
  var check = '', expect = null, expSrc = '';
  if (latest) {
    var base = latest.delivery || latest.date;
    if (np !== null && np !== undefined && (!nd || base >= nd)) { expect = np; expSrc = '新単価'; }
    else if (prev) { expect = prev.price; expSrc = '前回の注文（' + prev.orderNo + '）'; }
    else if (m && m.quotePrice) { expect = m.quotePrice; expSrc = '見積単価'; }
    if (expect === null) check = '比較なし';
    else check = Math.abs(latest.price - expect) < 0.005 ? '一致' : '不一致';
  }
  return { cur: cur, curSrc: curSrc, next: next, nextSrc: nextSrc, check: check, expect: expect, expSrc: expSrc,
           diff: (check === '不一致') ? Math.round((latest.price - expect) * 100) / 100 : null,
           future: (np !== null && np !== undefined && nd && nd > today) ? { price: np, date: nd } : null };
}

/** API：構成表の各品番の単価・注文チェック */
function apiCpList(p) {
  try {
    var rows = _csReadLines(), master = _cpMaster(), od = _cpOrders(), today = _cpToday(), mByName = _cpMasterByName(master);
    var lines = rows.map(function (r) {
      var code = _cpmCode(r[6]), name = _cpStr(r[7]), m0 = master[code] || null;
      // ★ コードで単価が取れない時は、同じ品名の品番（別の機種のコード）の単価を使う
      var m = _cpHasPrice(m0) ? m0 : (mByName[_cpNameKey(name)] || m0), nameRef = (m && m !== m0) ? m.code : '';
      var byCode = code ? (od.byCode[code] || []) : [], orders = byCode.length ? byCode : (od.byName[_cpNameKey(name)] || []);
      var j = _cpJudge(m, orders, today), o = orders[0] || null;
      return {
        model: _cpStr(r[0]), ver: _cpStr(r[1]), seq: Number(r[2]) || 0, level: Number(r[3]) || 1, supplierCode: _cpStr(r[4]), supplier: _cpStr(r[5]),
        code: code, name: name, dest: _cpStr(r[8]), unitQty: _cpNum(r[9]), note: _cpStr(r[14]),
        ours: _cpOurs(r[4], r[5]), inMaster: !!m0, masterName: m ? m.name : '', nameRef: nameRef,
        quoteNo: m ? m.quoteNo : '', quotePrice: m ? m.quotePrice : null,
        newPrice: m ? m.newPrice : null, newDate: m ? m.newDate : '', newQuoteNo: m ? m.newQuoteNo : '',
        cur: j.cur, curSrc: j.curSrc, next: j.next, nextSrc: j.nextSrc, future: j.future,
        order: o ? { orderNo: o.orderNo, slipNo: o.slipNo, date: o.date, delivery: o.delivery, qty: o.qty, price: o.price, pdfUrl: o.pdfUrl, by: byCode.length ? 'コード' : '品名' } : null,
        orderCount: orders.length, check: j.check, expect: j.expect, expSrc: j.expSrc, diff: j.diff,
      };
    });
    var models = {};
    lines.forEach(function (l) {
      var g = models[l.model] || (models[l.model] = { model: l.model, ver: l.ver, ours: 0, noMaster: 0, ordered: 0, mismatch: 0, future: 0, noPrice: 0 });
      if (!l.ours) return;
      g.ours++;
      if (!l.inMaster) g.noMaster++;
      if (l.order) g.ordered++;
      if (l.check === '不一致') g.mismatch++;
      if (l.future) g.future++;
      if (l.next === null) g.noPrice++;
    });
    return { success: true, today: today, lines: lines, models: Object.keys(models).sort().map(function (k) { return models[k]; }) };
  } catch (e) {
    Logger.log('[apiCpList] ' + e.message + '\n' + e.stack);
    return { success: false, error: e.message };
  }
}

/** 客先品番マスタの新単価の列見出し */
function _cpEnsureHeader(sh) {
  var h = sh.getRange(1, CP_COL_PRICE, 1, 3).getValues()[0];
  if (String(h[0]) !== CP_HEADERS[0]) {
    sh.getRange(1, CP_COL_PRICE, 1, 3).setValues([CP_HEADERS]).setFontWeight('bold').setBackground('#FEF08A');
    sh.getRange(2, CP_COL_DATE, Math.max(1, sh.getMaxRows() - 1), 2).setNumberFormat('@');
  }
}

/**
 * 新単価の登録・品番マスタへの登録
 *   p.items: [{ code, name, model, price, date, quoteNo }]   price 空 = 品番マスタへの登録だけ
 *   p.clear: true … 新単価を消す
 */
function apiCpSetPrice(p) {
  try {
    p = p || {};
    var items = (p.items || []).filter(function (x) { return _cpmCode(x.code); });
    if (!items.length) return { success: false, error: '部品コードがありません' };
    var sh = _cpmSheet(); _cpEnsureHeader(sh);
    var master = _cpMaster(), fuji = _cpClientKey(), now = nowJST(), add = [], upd = 0, reg = 0;
    items.forEach(function (x) {
      var code = _cpmCode(x.code), price = p.clear ? null : _cpNum(x.price), date = p.clear ? '' : _cpDate(x.date), q = p.clear ? '' : _cpStr(x.quoteNo);
      if (!p.clear && x.price !== '' && x.price !== null && x.price !== undefined && price === null) throw new Error('単価は数値で入力してください（' + code + '）');
      if (!p.clear && x.date && !date) throw new Error('適用日が正しくありません（' + code + '）');
      var m = master[code];
      if (m) {
        if (p.clear || price !== null) {
          sh.getRange(m.row, CP_COL_PRICE, 1, 3).setNumberFormat('@').setValues([[price === null ? '' : String(price), date, q]]);
          sh.getRange(m.row, CPM.UPDATED_AT + 1).setValue(now);
          upd++;
        }
        return;
      }
      var r = new Array(CP_COL_QUOTE).fill('');
      r[CPM.CLIENT] = fuji; r[CPM.CODE] = code; r[CPM.NAME] = _cpStr(x.name); r[CPM.MODEL] = _cpStr(x.model);
      r[CPM.COUNT] = 0; r[CPM.CONFIRMED] = 'TRUE'; r[CPM.NOTE] = '構成表から登録'; r[CPM.UPDATED_AT] = now;
      r[CP_COL_PRICE - 1] = price === null ? '' : String(price); r[CP_COL_DATE - 1] = date; r[CP_COL_QUOTE - 1] = q;
      master[code] = { row: -1 };
      add.push(r); reg++; if (price !== null) upd++;
    });
    if (add.length) {
      var lock = LockService.getScriptLock(), got = false;
      try { got = lock.tryLock(1500); } catch (e) {}
      if (got) {
        try { var at = sh.getLastRow() + 1; sh.getRange(at, 1, add.length, CP_COL_QUOTE).setNumberFormat('@').setValues(add); SpreadsheetApp.flush(); }
        finally { lock.releaseLock(); }
      } else {
        add.forEach(function (r) { sh.appendRow([r[0]]); sh.getRange(sh.getLastRow(), 1, 1, CP_COL_QUOTE).setNumberFormat('@').setValues([r]); });
      }
    }
    return { success: true, registered: reg, updated: upd };
  } catch (e) {
    Logger.log('[apiCpSetPrice] ' + e.message + '\n' + e.stack);
    return { success: false, error: e.message };
  }
}

/** 見積書の明細と、構成表（機種）の品番の対応候補  p: { quoteNo, model } */
function apiCpQuoteLines(p) {
  try {
    p = p || {};
    var no = _cpNameKey(p.quoteNo);
    if (!no) return { success: false, error: '見積番号を入れてください' };
    var qs = getSpreadsheet().getSheetByName(CONFIG.SHEET_QUOTES), out = [], date = '', client = '', realNo = '';
    if (qs && qs.getLastRow() > 1) {
      qs.getRange(2, 1, qs.getLastRow() - 1, Math.max(QUOTE_COLS.PDF_URL, qs.getLastColumn())).getValues().forEach(function (r) {
        if (_cpNameKey(r[QUOTE_COLS.QUOTE_NO - 1]) !== no) return;
        realNo = realNo || _cpStr(r[QUOTE_COLS.QUOTE_NO - 1]);
        date = date || _cpDate(r[QUOTE_COLS.ISSUE_DATE - 1]); client = client || _cpStr(r[QUOTE_COLS.DEST_COMPANY - 1]);
        var name = _cpStr(r[QUOTE_COLS.ITEM_NAME - 1]), spec = _cpStr(r[QUOTE_COLS.SPEC - 1]);
        if (!name && !spec) return;
        out.push({ name: name, spec: spec, qty: _cpNum(r[QUOTE_COLS.QTY - 1]), price: _cpNum(r[QUOTE_COLS.UNIT_PRICE - 1]), pdfUrl: _cpStr(r[QUOTE_COLS.PDF_URL - 1]) });
      });
    }
    // 見積に紐づけ済みの部品コード（見積書一覧の「客先部品コード」）
    var linked = [];
    _cpmRows().forEach(function (r) { if (_cpNameKey(r[CPM.QUOTE_NO]) === no) linked.push({ code: _cpmCode(r[CPM.CODE]), name: _cpStr(r[CPM.NAME]) }); });
    // 構成表の品番（その機種の自社分）
    var cand = _csReadLines().filter(function (r) { return (!p.model || _cpStr(r[0]) === p.model) && _cpOurs(r[4], r[5]) && _cpmCode(r[6]); })
      .map(function (r) { return { code: _cpmCode(r[6]), name: _cpStr(r[7]), model: _cpStr(r[0]) }; });
    var seen = {}; cand = cand.filter(function (c) { var k = c.model + '|' + c.code; if (seen[k]) return false; seen[k] = 1; return true; });
    out.forEach(function (l) {
      var best = null, bs = 0;
      cand.forEach(function (c) { var s = _cpScore(l.name + ' ' + l.spec, c.name); if (s > bs) { bs = s; best = c; } });
      if (!best || bs < 60) {
        linked.forEach(function (c) { var s = _cpScore(l.name + ' ' + l.spec, c.name); if (s > bs) { bs = s; best = c; } });
      }
      l.match = bs >= 60 ? best.code : ''; l.score = bs;
    });
    return { success: true, quoteNo: realNo || _cpStr(p.quoteNo), date: date, client: client, lines: out, candidates: cand, linked: linked };
  } catch (e) {
    Logger.log('[apiCpQuoteLines] ' + e.message + '\n' + e.stack);
    return { success: false, error: e.message };
  }
}
/** 見積の品名と構成表の品名の近さ（100=同じ） */
function _cpScore(a, b) {
  var x = _cpNameKey(a), y = _cpNameKey(b);
  if (!x || !y) return 0;
  if (x === y || x.indexOf(y) >= 0 || y.indexOf(x) >= 0) return x === y ? 100 : 85;
  var bx = _aqBoards(a), by = _aqBoards(b);
  if (!bx.length || bx.slice().sort().join() !== by.slice().sort().join()) return 0;
  var pcb = /PCB/.test(x) === /PCB/.test(y), done = /\(完\)/.test(x) === /\(完\)/.test(y);
  return pcb && done ? 70 : 30;
}

// ------------------------------------------------------------
// 共有スプレッド（構成表 管理表）への転記：シート「単価・注文チェック」
//   54 の apiCompExport から呼ぶ。見る・共有する用（こちらで編集しても見積管理には戻らない）
//   毎朝6時にも自動で転記する（compExportDaily。初回の転記でトリガーを作る）
// ------------------------------------------------------------
var CP_EXPORT_HEADERS = ['機種', '階層', '部品コード', '品名', '発注先', '自社発注', '品番マスタ', '現行単価', '現行単価の出どころ',
  '新単価', '新単価適用日', '新単価見積No', '次回の想定単価', '想定単価の出どころ', '最新の注文No', '納入日', '発注日', '数量', '注文単価', '注文の金額',
  '単価チェック', '比べた単価', '比べた単価の出どころ', '差額', '注文の照合', '見積No', '見積単価'];
function _cpExportSheet(ss, now) {
  var r = apiCpList({});
  if (!r.success) throw new Error('単価・注文チェックを作れませんでした：' + r.error);
  var v = function (x) { return x === null || x === undefined ? '' : x; };
  var rows = r.lines.map(function (l) {
    var o = l.order || {};
    return [l.model, l.level, l.code, l.name, l.supplier, l.ours ? '○' : '', l.ours ? (l.inMaster ? '登録済' : '未登録') + (l.nameRef ? '（品名で ' + l.nameRef + ' の単価）' : '') : '', v(l.cur), l.curSrc,
      v(l.newPrice), l.newDate, l.newQuoteNo, v(l.next), l.nextSrc, o.orderNo || '', o.delivery || '', o.date || '', v(o.qty), v(o.price),
      o.qty && o.price ? Math.round(o.qty * o.price * 100) / 100 : '',
      l.check, v(l.expect), l.expSrc, v(l.diff), o.by ? o.by + 'で照合' : '', l.quoteNo, v(l.quotePrice)];
  });
  var H = CP_EXPORT_HEADERS, sh = ss.getSheetByName('単価・注文チェック') || ss.insertSheet('単価・注文チェック');
  sh.clear();
  var f = sh.getFilter(); if (f) f.remove();
  sh.getRange(1, 1, 1, H.length).setValues([H]).setBackground('#FEF9C3').setFontWeight('bold').setFontSize(10).setWrap(true);
  if (rows.length) {
    sh.getRange(2, 1, rows.length, H.length).setNumberFormat('@');
    [8, 10, 13, 18, 19, 20, 22, 24, 27].forEach(function (c) { sh.getRange(2, c, rows.length, 1).setNumberFormat('#,##0.##'); });
    sh.getRange(2, 1, rows.length, H.length).setValues(rows);
    sh.getRange(1, 1, rows.length + 1, H.length).createFilter();
    var col = function (c) { return sh.getRange(2, c, rows.length, 1); };
    var rule = function (rng, text, bg, fg) { return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(text).setBackground(bg).setFontColor(fg).setRanges([rng]).build(); };
    sh.setConditionalFormatRules([
      rule(col(21), '不一致', '#FEE2E2', '#B91C1C'), rule(col(21), '一致', '#DCFCE7', '#166534'),
      rule(col(7), '未登録', '#FEE2E2', '#B91C1C'),
      SpreadsheetApp.newConditionalFormatRule().whenTextContains('品名で').setBackground('#FFEDD5').setFontColor('#9A3412').setRanges([col(7)]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$F2=""').setFontColor('#94A3B8').setRanges([sh.getRange(2, 1, rows.length, H.length)]).build(),
    ]);
    col(13).setBackground('#FEF9C3').setFontWeight('bold');
    sh.getRange(2, 10, rows.length, 3).setBackground('#EFF6FF');
  }
  sh.setFrozenRows(1); sh.setFrozenColumns(4);
  [70, 40, 95, 280, 140, 50, 70, 80, 90, 80, 90, 90, 90, 130, 80, 80, 80, 60, 80, 90, 80, 80, 140, 70, 80, 90, 80].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange(1, H.length + 2).setValue('最終更新: ' + now + '（見積管理VR3からの転記。こちらで編集しても戻りません。毎朝6時に自動更新）');
  try {
    if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'compExportDaily'; })) {
      ScriptApp.newTrigger('compExportDaily').timeBased().everyDays(1).atHour(6).create();
    }
  } catch (e) { Logger.log('[cpExport trigger] ' + e.message); }
  return rows.length;
}
// ------------------------------------------------------------
// 発注書一覧シートを共有スプレッドシートに書き出す
//   客先コード × 注文書ごとに1行。納品指示書スプレッド側で
//   VLOOKUP / IMPORTRANGE で注文番号・単価・数量・発行日を引ける
// ------------------------------------------------------------
var CP_ORD_HEADERS = ['客先部品コード', '品名', '注文書番号', '注文単価', '弊社売価', '単価チェック', '発注数量', '発注日', '納入日', '機種コード', '見積No', '見積書', '注文PDF', '管理ID', '伝票番号'];
function _cpOrderExportSheet(ss, now) {
  var lines = _cpmOrderLines();
  // 有効な注文書だけ（キャンセル等は除く）
  var dead = { 'キャンセル': 1, 'ボツ': 1, '旧見積': 1, '失注': 1 };
  var master = _cpMaster();
  // 見積管理IDから見積書PDF URLを引くマップ
  var mgmtPdf = {};
  try {
    getAllMgmtData().forEach(function (r) {
      var o = _rowToObject(r);
      if (o.id && o.quotePdfUrl) mgmtPdf[o.id] = o.quotePdfUrl;
      if (o.id && o.quoteNo) mgmtPdf['no:' + o.quoteNo] = mgmtPdf['no:' + o.quoteNo] || o.quotePdfUrl || '';
    });
  } catch (e) { Logger.log('[cpOrderExport mgmt] ' + e.message); }
  var rows = [];
  lines.forEach(function (l) {
    if (dead[l.status]) return;
    if (!l.code && !l.name) return;
    var code = l.code || '';
    var m = code ? master[code] : null;
    var quoteNo = m ? (m.newQuoteNo || m.quoteNo || '') : (l.linkedQuote || '');
    var sellPrice = m ? (m.newPrice || m.quotePrice || m.lastPrice || '') : '';
    var orderPrice = l.price || '';
    var priceCheck = '';
    if (sellPrice && orderPrice) {
      priceCheck = Number(sellPrice) === Number(orderPrice) ? '一致' : '不一致';
    } else if (orderPrice && !sellPrice) {
      priceCheck = '価格表なし';
    }
    // 見積書PDF URL: CPMの見積管理IDから引く → なければ見積Noから引く
    var quotePdfUrl = '';
    if (m && m.quoteMgmtId && mgmtPdf[m.quoteMgmtId]) quotePdfUrl = mgmtPdf[m.quoteMgmtId];
    else if (quoteNo && mgmtPdf['no:' + quoteNo]) quotePdfUrl = mgmtPdf['no:' + quoteNo];
    rows.push([
      code,                                    // 客先部品コード
      l.name || '',                            // 品名
      l.orderNo || '',                         // 注文書番号
      orderPrice,                              // 注文単価
      sellPrice,                               // 弊社売価（価格表から）
      priceCheck,                              // 単価チェック
      l.qty || '',                             // 発注数量
      l.orderDate || '',                       // 発注日
      l.delivery ? _cpDate(l.delivery) : '',   // 納入日
      l.modelCode || '',                       // 機種コード
      quoteNo,                                 // 見積No
      quotePdfUrl,                             // 見積書PDF
      l.orderPdfUrl || '',                     // 注文PDF
      l.mgmtId || '',                          // 管理ID
      l.slipNo || '',                          // 伝票番号
    ]);
  });
  // 発注日の新しい順
  rows.sort(function (a, b) { return String(b[5]).localeCompare(String(a[5])) || String(b[2]).localeCompare(String(a[2])); });

  var H = CP_ORD_HEADERS, sh = ss.getSheetByName('発注書一覧') || ss.insertSheet('発注書一覧');
  sh.clear();
  var f = sh.getFilter(); if (f) f.remove();
  sh.getRange(1, 1, 1, H.length).setValues([H]).setBackground('#E0F2FE').setFontWeight('bold').setFontSize(10).setWrap(true);
  if (rows.length) {
    sh.getRange(2, 1, rows.length, H.length).setNumberFormat('@');
    sh.getRange(2, 4, rows.length, 2).setNumberFormat('#,##0');   // 注文単価・弊社売価
    sh.getRange(2, 7, rows.length, 1).setNumberFormat('#,##0');   // 数量
    sh.getRange(2, 1, rows.length, H.length).setValues(rows);
    sh.getRange(1, 1, rows.length + 1, H.length).createFilter();
    // 条件付き書式
    var chkRng = sh.getRange(2, 6, rows.length, 1);
    var sellRng = sh.getRange(2, 5, rows.length, 1);
    sh.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('不一致').setBackground('#FEE2E2').setFontColor('#B91C1C').setRanges([chkRng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('一致').setBackground('#DCFCE7').setFontColor('#166534').setRanges([chkRng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('価格表なし').setBackground('#FEF9C3').setFontColor('#92400E').setRanges([chkRng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenCellEmpty().setBackground('#FEE2E2').setRanges([sellRng]).build(),
    ]);
  }
  sh.setFrozenRows(1); sh.setFrozenColumns(2);
  [120, 280, 100, 80, 80, 70, 80, 90, 90, 80, 90, 60, 60, 60, 80].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  // 見積No列を見積書PDFへのリンクにする ＋ 見積書PDF・注文PDF列にHYPERLINK
  if (rows.length) {
    rows.forEach(function (r, i) {
      var qNo = r[10], qPdf = r[11]; // 見積No, 見積書PDF URL
      if (qNo && qPdf && /^https?:/.test(qPdf)) {
        sh.getRange(i + 2, 11).setFormula('=HYPERLINK("' + qPdf.replace(/"/g, '""') + '","' + String(qNo).replace(/"/g, '""') + '")');
      }
    });
    [12, 13].forEach(function (pdfCol) {
      rows.forEach(function (r, i) {
        if (r[pdfCol - 1] && /^https?:/.test(r[pdfCol - 1])) {
          var label = pdfCol === 12 ? '📄見積書' : '📄注文書';
          sh.getRange(i + 2, pdfCol).setFormula('=HYPERLINK("' + r[pdfCol - 1].replace(/"/g, '""') + '","' + label + '")');
        }
      });
    });
  }
  sh.getRange(1, H.length + 2).setValue('最終更新: ' + now + '（見積管理VR3からの転記。こちらで編集しても戻りません。毎朝6時に自動更新）');
  return rows.length;
}

/** 毎朝の自動転記（共有スプレッドが設定済みの時だけ） */
function compExportDaily() {
  if (!_csCfg().shareSsId) return;
  var r = apiCompExport();
  if (!r.success) Logger.log('[compExportDaily] ' + r.error);
}
