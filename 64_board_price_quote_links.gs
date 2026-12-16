// ============================================================
// 64_board_price_quote_links.gs
// 基板価格表：弊社（サン電子）見積書（仕掛・PCB）のリンクを、登録済みの見積書から自動で付ける
//
//   リンクの決め方（上ほど優先）
//     ① 📎 で手動で付けた「サン電子提出見積書」
//     ② 見積書の明細に基板名があり、単価が 基板価格表の売価（合計金額／PCB売価）と同じもの（新しい順）
//     ③ 明細に基板名がある最新の見積書（単価が違うので「単価違い」と表示）
//     ④ 基板PCB価格マスタの 仕掛公表単価／PCB公表単価 に張られているリンク
//   結果は画面と、スプレッドシート「基板価格表」の資料リンク列の両方に出す。
//   シートに手で入力・貼り付けたセルは書き換えない。
// ============================================================

var BPQ_KIND_MAT = '提出見積_仕掛';
var BPQ_KIND_PCB = '提出見積_PCB';
var BPQ_MASTER_COL = { '提出見積_仕掛': '仕掛公表単価', '提出見積_PCB': 'PCB公表単価' };

function _bpqText(s) { return String(s == null ? '' : s).normalize('NFKC').toUpperCase().replace(/[\s　]/g, ''); }

/** 基板コードを探す用：空白は残す（「M2401A PCB」の区切りになるため）。＋の前後の空白だけ詰める */
function _bpqCodeText(s) { return String(s == null ? '' : s).normalize('NFKC').toUpperCase().replace(/[\s　]*\+[\s　]*/g, '+'); }

/** 明細の文字に基板コードが「単独で」含まれるか（DE2101A と DE2101A1、FJ+ と JJ+ を取り違えない） */
function _bpqHasCode(text, code) {
  if (!code || code.length < 4) return false;
  for (var i = text.indexOf(code); i >= 0; i = text.indexOf(code, i + 1)) {
    var before = text.substring(0, i), after = text.substring(i + code.length);
    if (/[A-Z0-9]$/.test(before) && !/FJ$/.test(before)) continue;
    if (/^[A-Z0-9]/.test(after) && !/^PCB/.test(after)) continue;
    var brand = before.match(/([A-Z]+)\+$/);
    if (brand && !/FJ$/.test(brand[1])) continue;
    if (brand && /JFJ$/.test(brand[1])) continue;
    return true;
  }
  return false;
}

/** 明細が 仕掛 か PCB か。文字で分からなければ '' */
function _bpqKind(text) {
  if (/組立|設計費|改造|治具|メタルマスク|イニシャル|型代|書込|運賃|送料/.test(text)) return null;   // 基板単価の明細ではない
  var t = text.replace(/PCB(単価|代)?(は|を)?(除|含|別|抜|支給|無償)[^、。,)]*/g, '');             // 「PCB含まず」「PCB別途」は仕掛の注記
  if (/PCB|プリント基板|プリント配線板|生基板/.test(t)) return BPQ_KIND_PCB;
  if (/仕掛/.test(t)) return BPQ_KIND_MAT;
  return '';
}

/**
 * 基板ごとに、明細に基板名がある登録済み見積書を集める
 * @param boards [{ id, name, calc }]
 * @return { 基板ID: [{ kind, mgmtId, quoteNo, date, item, price, match, url }] }（単価一致 → 新しい順）
 */
function _bpqCollect(boards) {
  var out = {};
  boards.forEach(function (b) { out[b.id] = []; });
  var qs = getSpreadsheet().getSheetByName(CONFIG.SHEET_QUOTES);
  if (!qs || qs.getLastRow() <= 1) return out;
  var mg = {};
  getAllMgmtData().forEach(function (r) {
    var st = String(r[MGMT_COLS.STATUS - 1] || '');
    mg[String(r[MGMT_COLS.ID - 1])] = { dead: st === 'キャンセル' || st === '失注' || ARCHIVE_STATUSES.indexOf(st) >= 0,
      url: String(r[MGMT_COLS.QUOTE_PDF_URL - 1] || ''), no: String(r[MGMT_COLS.QUOTE_NO - 1] || ''), date: r[MGMT_COLS.QUOTE_DATE - 1] };
  });
  var codes = boards.map(function (b) { return { b: b, code: _bpmCode(b.name) }; });
  qs.getRange(2, 1, qs.getLastRow() - 1, QUOTE_COLS.FOLDER_URL).getValues().forEach(function (r) {
    var id = String(r[QUOTE_COLS.MGMT_ID - 1] || ''), m = mg[id];
    if (!m || m.dead) return;
    var url = m.url || String(r[QUOTE_COLS.PDF_URL - 1] || '');
    if (!/^https?:\/\//.test(url)) return;
    var item = String(r[QUOTE_COLS.ITEM_NAME - 1] || '').trim(), spec = String(r[QUOTE_COLS.SPEC - 1] || '').trim();
    var text = _bpqText(item + ' ' + spec);
    if (!text) return;
    var codeText = _bpqCodeText(item + ' ' + spec);
    var kind0 = null, done = false;
    codes.forEach(function (c) {
      if (!_bpqHasCode(codeText, c.code)) return;
      if (!done) { kind0 = _bpqKind(text); done = true; }
      if (kind0 === null) return;
      var price = Number(r[QUOTE_COLS.UNIT_PRICE - 1]) || 0, qty = Number(r[QUOTE_COLS.QTY - 1]) || 0, amt = Number(r[QUOTE_COLS.AMOUNT - 1]) || 0;
      if (!price && amt) price = qty > 1 ? Math.round(amt / qty * 100) / 100 : amt;
      var same = function (x) { return x != null && price > 0 && Math.abs(x - price) < 1; };
      var kind = kind0;
      if (!kind) kind = same(c.b.calc.total) ? BPQ_KIND_MAT : same(c.b.calc.pcbTotal) ? BPQ_KIND_PCB : '';
      if (!kind) return;
      out[c.b.id].push({ kind: kind, mgmtId: id, quoteNo: String(r[QUOTE_COLS.QUOTE_NO - 1] || '') || m.no, date: _ptDateKey(r[QUOTE_COLS.ISSUE_DATE - 1]) || _ptDateKey(m.date),
        item: item, price: price || null, match: same(kind === BPQ_KIND_MAT ? c.b.calc.total : c.b.calc.pcbTotal), url: url });
    });
  });
  Object.keys(out).forEach(function (k) {
    var seen = {};
    out[k] = out[k].sort(function (a, b) { return (b.match ? 1 : 0) - (a.match ? 1 : 0) || b.date.localeCompare(a.date) || b.quoteNo.localeCompare(a.quoteNo); })
      .filter(function (x) { var s = x.kind + '|' + (x.quoteNo || x.mgmtId); if (seen[s]) return false; seen[s] = 1; return true; });
  });
  return out;
}

/** 基板PCB価格マスタに張られているリンク { 基板コード: { 仕掛公表単価: url, … } } */
function _bpqMasterLinks() {
  var map = {}, sheet = getSpreadsheet().getSheetByName(MASTER_BOARD_PRICE_SHEET);
  if (!sheet || sheet.getLastRow() <= 1 || sheet.getMaxColumns() < MASTER_BOARD_PRICE_LINKS_COL) return map;
  var cc = MASTER_BOARD_PRICE_HEADERS.indexOf('基板コード');
  sheet.getRange(2, 1, sheet.getLastRow() - 1, MASTER_BOARD_PRICE_LINKS_COL).getValues().forEach(function (r) {
    var code = _bpmCode(r[cc]), links = {};
    if (!code) return;
    try { links = JSON.parse(r[MASTER_BOARD_PRICE_LINKS_COL - 1] || '{}'); } catch (e) { return; }
    var m = map[code] = map[code] || {};
    Object.keys(links).forEach(function (h) { if (!m[h]) m[h] = links[h]; });
  });
  return map;
}

/** 基板ごとの自動リンク { '基板ID|区分': { url, name, date, quoteNo, price, match, source } } */
function _bpqAutoLinks(boards) {
  var out = {}, hits = _bpqCollect(boards), master = null;
  boards.forEach(function (b) {
    [BPQ_KIND_MAT, BPQ_KIND_PCB].forEach(function (kind) {
      var h = hits[b.id].filter(function (x) { return x.kind === kind; })[0];
      if (h) {
        out[b.id + '|' + kind] = { url: h.url, name: h.quoteNo || h.item, date: h.date, quoteNo: h.quoteNo, price: h.price, match: h.match, source: 'quote', count: 1 };
        return;
      }
      if (!master) master = _bpqMasterLinks();
      var u = (master[_bpmCode(b.name)] || {})[BPQ_MASTER_COL[kind]];
      if (u) out[b.id + '|' + kind] = { url: u, name: 'マスタのリンク', date: '', quoteNo: '', price: null, match: null, source: 'master', count: 1 };
    });
  });
  return out;
}

/** シートのセルに出す文字 */
function _bpqLabel(a) {
  if (a.source === 'master') return '見積書（価格マスタのリンク）';
  return a.name + (a.date ? '（' + a.date + '）' : '') + (a.match ? '' : ' ※単価違い' + (a.price ? ' ' + a.price + '円' : ''));
}

/** 見積の取込後などに、シートのリンクを最新にする */
function _bpqRefreshSheet() {
  if (!getSpreadsheet().getSheetByName(BP_SHEET)) return;
  _bpWriteDocLinks(_bpInitSheets());
}

/** 登録済みの見積書を、この基板の 仕掛／PCB の見積書として固定する */
function apiBoardPriceDocLink(payload) {
  var lock = LockService.getScriptLock();
  try {
    payload = payload || {};
    lock.waitLock(20000);
    if ([BPQ_KIND_MAT, BPQ_KIND_PCB].indexOf(payload.kind) < 0) return { success: false, error: '区分を選んでください' };
    var b = _bpBoardsLite().filter(function (x) { return x.id === String(payload.boardId); })[0];
    if (!b) return { success: false, error: '基板が見つかりません' };
    var h = _bpqCollect([b])[b.id].filter(function (x) { return x.mgmtId === String(payload.mgmtId); })[0];
    if (!h) return { success: false, error: '見積書が見つかりません' };
    var sh = _bpInitSheets();
    sh.doc.appendRow([_bpId('BD'), b.id, b.name, payload.kind, (h.quoteNo || h.item) + (h.date ? '（' + h.date + '）' : ''), h.url, '見積書一覧から選択', _bpUser(), nowJST()]);
    try { _bpWriteDocLinks(sh); } catch (le) { Logger.log('[BP doc links] ' + le.message); }
    return { success: true };
  } catch (e) { return { success: false, error: e.message }; }
  finally { try { lock.releaseLock(); } catch (e2) {} }
}
