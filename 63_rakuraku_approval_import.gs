// ============================================================
// 63_rakuraku_approval_import.gs
// 楽楽販売の「【最終承認完了報告】」メールから、サン電子の見積書PDFを自動で取り込む
//
//   見積書送付メール（送信済みトレイ）からの自動取込に漏れがあるため、
//   承認が終わった時点で必ず届く 楽楽販売の承認完了メールも取込元にする。
//   ・メールの添付は3つ（サン電子の見積書／仕入先の見積書／コスト査定.pdf）。
//     取り込むのは本文の [件名] と同じ名前、または「P2026150_…」のように見積番号で始まる PDF だけ。
//   ・同じ見積番号が管理シートにあれば取り込まない（送付メール側で取込済み・転送メールの重複を防ぐ）。
//   ・processNewEmails（15分ごと）の最後に呼ばれる。1回の実行は時間上限まで。過去120日分を順に取り込む。
// ============================================================

// Gmail のフィルタで「見積管理システム読み込み用」ラベルが付く（件名に 最終承認完了報告）。ラベルが外れても件名で拾う
var RKA_QUERY = '{label:見積管理システム読み込み用 subject:最終承認完了報告} has:attachment filename:pdf newer_than:120d';
var RKA_CODES_KEY = 'RKA_IMPORTED_CODES';
var RKA_CODE_RE = /^([A-Z]{1,2}\d{7}(?:-\d+)?)_/;

function _rkaNorm(s) { return String(s || '').toUpperCase().replace(/[^0-9A-Z]/g, ''); }

/** 見積番号 P2026150 / M2026130-1 → 照合キー（英字＋数字 と 数字部分） */
function _rkaKeys(code) {
  var n = _rkaNorm(code), d = n.replace(/^[A-Z]+/, '');
  return d.length >= 7 ? [n, d] : [n];
}

/** 管理シートに登録済みの見積番号（正規化）＋このしくみで取り込んだ番号 */
function _rkaKnown() {
  var known = {};
  try {
    var sh = getSpreadsheet().getSheetByName(CONFIG.SHEET_MANAGEMENT), last = sh.getLastRow();
    if (last > 1) sh.getRange(2, MGMT_COLS.QUOTE_NO, last - 1, 1).getValues().forEach(function (r) {
      var n = _rkaNorm(r[0]); if (!n) return;
      known[n] = 1;
      var d = n.replace(/^[A-Z]+/, ''); if (d.length >= 7) known[d] = 1;
    });
  } catch (e) { Logger.log('[RKA known] ' + e.message); }
  try { JSON.parse(PropertiesService.getScriptProperties().getProperty(RKA_CODES_KEY) || '[]').forEach(function (c) { _rkaKeys(c).forEach(function (k) { known[k] = 1; }); }); } catch (e) {}
  return known;
}

function _rkaIsKnown(known, code) { return _rkaKeys(code).some(function (k) { return known[k]; }); }

function _rkaRemember(code) {
  var p = PropertiesService.getScriptProperties(), arr = [];
  try { arr = JSON.parse(p.getProperty(RKA_CODES_KEY) || '[]'); } catch (e) {}
  if (arr.indexOf(code) < 0) arr.push(code);
  if (arr.length > 1500) arr = arr.slice(arr.length - 1500);
  p.setProperty(RKA_CODES_KEY, JSON.stringify(arr));
}

/** 本文から [件名]：xxx.pdf と [見積書説明] を取り出す */
function _rkaParseBody(body) {
  body = String(body || '');
  var m = body.match(/\[件名\]\s*[：:]\s*([^\r\n]+?\.pdf)/i);
  return { fileName: m ? m[1].trim() : '' };
}

/** 添付から サン電子の見積書PDF を選ぶ */
function _rkaPickQuote(atts, fileName) {
  var pdfs = atts.filter(function (a) { return /\.pdf$/i.test(a.getName()); });
  if (fileName) {
    var exact = pdfs.filter(function (a) { return a.getName() === fileName; })[0];
    if (exact) return exact;
  }
  return pdfs.filter(function (a) { return RKA_CODE_RE.test(a.getName()); })[0] || null;
}

/** 件名（見積番号_件名_日付_宛先.pdf）から 件名部分 を取り出す */
function _rkaTitle(name) {
  var base = String(name || '').replace(/\.pdf$/i, '').replace(RKA_CODE_RE, '');
  return base.replace(/_\d{8}_[^_]*$/, '') || base;
}

/**
 * 承認完了メールを取り込む（processNewEmails から呼ばれる）
 * @param {number} deadlineMs これを過ぎたら新しいPDFの取込を始めない
 * @return {{imported:number, skipped:number, failed:number}}
 */
function _rkaImportApprovalMails(deadlineMs) {
  var res = { imported: 0, skipped: 0, failed: 0, busy: false };
  deadlineMs = deadlineMs || (Date.now() + 5 * 60 * 1000);
  // 同時に2つ動かない（自動取込と「今すぐ取込」ボタン）。スクリプトロックは他の保存を止めるので使わない
  var cache = CacheService.getScriptCache();
  if (cache.get('RKA_RUNNING')) { res.busy = true; return res; }
  cache.put('RKA_RUNNING', '1', Math.ceil((deadlineMs - Date.now()) / 1000) + 120);
  try {
  var threads = GmailApp.search(RKA_QUERY, 0, 200);
  if (!threads.length) return res;
  var known = null;
  // ★ 新しい順に処理（以前は古い順で、過去分の取込に時間を使い切り 当日の承認分が後回しになっていた）
  for (var i = 0; i < threads.length; i++) {
    var msgs = threads[i].getMessages();
    for (var j = 0; j < msgs.length; j++) {
      if (Date.now() > deadlineMs) { Logger.log('[RKA] 時間上限のため次回に続きます ' + JSON.stringify(res)); return res; }
      var msg = msgs[j], msgId = msg.getId();
      if (_gmDone(msgId)) continue;
      var subject = msg.getSubject();
      if (subject.indexOf('最終承認完了報告') < 0) { _gmMark(msgId, true, subject); continue; }
      var parsed = _rkaParseBody(msg.getPlainBody());
      var att = _rkaPickQuote(msg.getAttachments(), parsed.fileName);
      if (!att) { _gmMark(msgId, true, subject); res.skipped++; continue; }   // 見積書の添付なし（返信・転送の本文だけ等）
      var cm = att.getName().match(RKA_CODE_RE), code = cm ? cm[1] : '';
      if (known === null) known = _rkaKnown();
      if (code && _rkaIsKnown(known, code)) { _gmMark(msgId, true, subject); res.skipped++; continue; }
      try {
        var mgmtId = _processQuotePdf(att, msg, msgId, { quoteNo: code, subject: _rkaTitle(att.getName()) });
        if (!mgmtId) throw new Error('読み取り（OCR）に失敗しました');
        if (code) { _rkaRemember(code); _rkaKeys(code).forEach(function (k) { known[k] = 1; }); }
        _gmMark(msgId, true, subject);
        res.imported++;
        Logger.log('[RKA IMPORT] ' + att.getName() + ' → ' + mgmtId);
      } catch (e) {
        _gmMark(msgId, false, subject);
        res.failed++;
        Logger.log('[RKA ERROR] ' + att.getName() + ': ' + e.message);
      }
    }
  }
  Logger.log('[RKA] ' + JSON.stringify(res));
  return res;
  } finally { cache.remove('RKA_RUNNING'); }
}

/** 管理画面などから手動で実行する用（今すぐ取り込む） */
function apiRakurakuApprovalImport() {
  try {
    var r = _rkaImportApprovalMails(Date.now() + 4 * 60 * 1000);
    if (r.busy) return { success: false, error: '自動取込が実行中です。数分後にもう一度押してください' };
    return { success: true, imported: r.imported, skipped: r.skipped, failed: r.failed };
  } catch (e) { return { success: false, error: e.message }; }
}
