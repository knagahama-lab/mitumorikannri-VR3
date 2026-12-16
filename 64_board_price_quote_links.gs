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
  var boards = _bpBoardsLite(), auto = _bpqAutoLinks(boards);
  _bpWriteDocLinks(_bpInitSheets(), auto);
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;   // 保存中なら次回（15分後）に回す
  try { _bpqUpdateMasterLinks(boards, auto, false); } finally { lock.releaseLock(); }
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

// ------------------------------------------------------------
// 基板PCB価格マスタ（と元の外部スプレッドシート）の 仕掛公表単価／PCB公表単価 のリンクを、弊社見積書に張り替える
//   ・単価が基板価格表の売価と一致した見積書だけ。セルの金額も同じときだけ張り替える（金額は変えない）
//   ・手動で別の見積書を付けた基板は対象外
//   ・張り替える前のリンクは「基板PCB価格_リンク変更履歴」に残す
// ------------------------------------------------------------
var BPQ_LOG_SHEET = '基板PCB価格_リンク変更履歴';

/** セルの金額・文字を変えずにリンクだけ張り替える。戻り値 { st: '変更'|'同じ'|'対象外', old, note } */
function _bpqSetLink(cell, price, url) {
  var v = cell.getValue(), f = cell.getFormula(), n = Number(String(v).normalize('NFKC').replace(/[,¥\\\s円]/g, ''));
  if (v === '' || isNaN(n) || Math.abs(n - price) >= 1) return { st: '対象外', old: '', note: 'セルの金額（' + v + '）が見積書の単価（' + price + '）と違う' };
  var isLink = /^=HYPERLINK\(/i.test(f), old = '';
  if (f && !isLink) return { st: '対象外', old: '', note: 'セルが計算式' };
  if (isLink) { var m = f.match(/^=HYPERLINK\(\s*"([^"]*)"/i); old = m ? m[1] : f; }
  else { var rt = cell.getRichTextValue(); old = (rt && rt.getLinkUrl()) || ''; }
  if (old === url) return { st: '同じ', old: old, note: '' };
  // 数値のセルは HYPERLINK 式にする（文字リンクにすると数値でなくなり、合計などの計算に入らなくなるため）
  if (typeof v === 'number') cell.setFormula('=HYPERLINK("' + url.replace(/"/g, '""') + '",' + v + ')');
  else cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(String(v)).setLinkUrl(url).build());
  return { st: '変更', old: old, note: '' };
}

/**
 * @param force true = マスタ側が変更済みでも、外部シートを確認し直す（「マスタへ反映」ボタン）
 * @return { changed, extChanged, notes: [] }
 */
function _bpqUpdateMasterLinks(boards, auto, force) {
  var res = { changed: 0, extChanged: 0, notes: [] };
  var ss = getSpreadsheet(), sheet = ss.getSheetByName(MASTER_BOARD_PRICE_SHEET);
  if (!sheet || sheet.getLastRow() <= 1 || sheet.getMaxColumns() < MASTER_BOARD_PRICE_LINKS_COL) return res;
  var manual = {}, doc = ss.getSheetByName(BP_DOC_SHEET);
  if (doc && doc.getLastRow() > 1) doc.getRange(2, 1, doc.getLastRow() - 1, BP_DOC_HEADERS.length).getValues().forEach(function (d) { if (d[0]) manual[d[1] + '|' + d[3]] = String(d[5]); });

  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, MASTER_BOARD_PRICE_LINKS_COL).getValues();
  var cc = MASTER_BOARD_PRICE_HEADERS.indexOf('基板コード'), logs = [], ext = null, extErr = '';
  var openExt = function () {
    if (ext || extErr) return ext;
    try {
      ext = SpreadsheetApp.openById(MASTER_PRICE_EXTERNAL_SHEET_ID).getSheets().filter(function (x) { return x.getSheetId() === MASTER_PRICE_EXTERNAL_GID; })[0] || null;
      if (!ext) extErr = '元のスプレッドシートのタブが見つかりません';
    } catch (e) { extErr = '元のスプレッドシートを開けません: ' + e.message; }
    return ext;
  };
  boards.forEach(function (b) {
    var code = _bpmCode(b.name); if (!code) return;
    [BPQ_KIND_MAT, BPQ_KIND_PCB].forEach(function (kind) {
      var key = b.id + '|' + kind, a = auto[key];
      if (!a || a.source !== 'quote' || !a.match) return;
      if (manual[key] && manual[key] !== a.url) return;
      var h = BPQ_MASTER_COL[kind], col = MASTER_BOARD_PRICE_HEADERS.indexOf(h) + 1;
      data.forEach(function (r, i) {
        if (_bpmCode(r[cc]) !== code) return;
        var links = {};
        try { links = JSON.parse(r[MASTER_BOARD_PRICE_LINKS_COL - 1] || '{}'); } catch (pe) { return; }
        var was = links[h] || '';
        if (was === a.url && !force) return;
        var x = _bpqSetLink(sheet.getRange(i + 2, col), a.price, a.url);
        if (x.st === '対象外') { if (force) res.notes.push(b.name + ' ' + h + '：' + x.note); return; }
        if (was !== a.url) {
          links[h] = a.url;
          r[MASTER_BOARD_PRICE_LINKS_COL - 1] = JSON.stringify(links);
          sheet.getRange(i + 2, MASTER_BOARD_PRICE_LINKS_COL).setValue(r[MASTER_BOARD_PRICE_LINKS_COL - 1]);
        }
        var localChanged = x.st === '変更' || was !== a.url;
        if (localChanged) res.changed++;
        // 元の外部スプレッドシート：行がずれていないか 基板コードで確かめてから
        var extRow = Number(r[MASTER_BOARD_PRICE_EXTROW_COL - 1]) || 0, e = { st: '対象外', old: '', note: '元の行なし' };
        if (extRow) {
          var es = openExt();
          if (!es) e.note = extErr;
          else {
            try {
              if (_bpmCode(es.getRange(extRow, cc + 1).getValue()) !== code) e.note = '行がずれている（' + extRow + '行目の基板コードが違う）';
              else e = _bpqSetLink(es.getRange(extRow, col), a.price, a.url);
            } catch (ee) { e.note = ee.message; }
          }
          if (e.st === '変更') res.extChanged++;
          else if (e.st === '対象外') res.notes.push(b.name + ' ' + h + '（元のスプレッドシート）：' + e.note);
        }
        if (localChanged || e.st === '変更') logs.push([nowJST(), b.name, h, a.quoteNo, a.price, a.url, i + 2, was || x.old, extRow || '', e.st + (e.note ? '：' + e.note : ''), e.old]);
      });
    });
  });
  if (logs.length) {
    var lg = ss.getSheetByName(BPQ_LOG_SHEET);
    if (!lg) {
      lg = ss.insertSheet(BPQ_LOG_SHEET);
      _bpSetHeader(lg, ['変更日時', '基板名', '項目', '見積No', '単価', '新しいリンク', 'マスタの行', 'マスタの元のリンク', '元シートの行', '元シートの結果', '元シートの元のリンク'], '#FFF3E0');
    }
    lg.getRange(lg.getLastRow() + 1, 1, logs.length, logs[0].length).setValues(logs);
  }
  return res;
}
