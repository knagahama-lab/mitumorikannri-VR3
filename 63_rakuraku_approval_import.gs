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
    var urls = last > 1 ? sh.getRange(2, MGMT_COLS.QUOTE_PDF_URL, last - 1, 1).getValues() : [];
    if (last > 1) sh.getRange(2, MGMT_COLS.QUOTE_NO, last - 1, 1).getValues().forEach(function (r, i) {
      var n = _rkaNorm(r[0]); if (!n) return;
      if (!String(urls[i][0] || '').trim()) return;   // ★ 注文書に書かれた見積番号だけの行（見積書PDFなし）は登録済みとみなさない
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

/** 本文から [件名]：xxx.pdf を取り出す */
function _rkaParseBody(body) {
  var m = String(body || '').match(/\[件名\]\s*[：:]\s*([^\r\n]+?\.pdf)/i);
  return { fileName: m ? m[1].trim() : '' };
}

/**
 * 添付から サン電子の見積書PDF を選ぶ（1通に複数あれば全部）
 *   ① 見積番号で始まる名前（P2026150_…）・本文の [件名] と同じ名前
 *   ② ①がなく、社内から送ったメールなら「見積」を含む名前（仕入先の見積・コスト査定・注文書は除く）
 */
function _rkaPickQuotes(atts, fileName, fromSelf) {
  var pdfs = atts.filter(function (a) { return /\.pdf$/i.test(a.getName()); });
  var a1 = pdfs.filter(function (a) { return RKA_CODE_RE.test(a.getName()) || (fileName && a.getName() === fileName); });
  if (a1.length || !fromSelf) return a1;
  return pdfs.filter(function (a) { return /見積/.test(a.getName()) && !/サン電子(株式会社)?(様|御中)|コスト査定|査定表|注文|発注|依頼/.test(a.getName()); });
}

/** ファイル名（見積番号_件名_日付_宛先.pdf）を分解する */
function _rkaParseName(name) {
  var base = String(name || '').replace(/\.pdf$/i, ''), cm = base.match(RKA_CODE_RE);
  var rest = base.replace(RKA_CODE_RE, ''), m = rest.match(/^(.*)_(\d{4})(\d{2})(\d{2})_([^_]*)$/);
  return { code: cm ? cm[1] : '', title: m ? m[1] : rest, date: m ? m[2] + '/' + m[3] + '/' + m[4] : '', client: m ? m[5].trim() : '' };
}

/**
 * ラベル「見積管理システム読み込み用」・承認完了報告のメールを取り込む
 * @param {number} deadlineMs これを過ぎたら新しいPDFの取込を始めない
 * @param {boolean} recheck   true = 直近30日は処理済みの記録があっても見直す（「今すぐ取込」ボタン）
 */
function _rkaImportApprovalMails(deadlineMs, recheck) {
  var res = { imported: 0, skipped: 0, failed: 0, busy: false, timeUp: false, log: [] };
  deadlineMs = deadlineMs || (Date.now() + 5 * 60 * 1000);
  // 同時に2つ動かない（自動取込と「今すぐ取込」ボタン）。スクリプトロックは他の保存を止めるので使わない
  var cache = CacheService.getScriptCache();
  if (cache.get('RKA_RUNNING')) { res.busy = true; return res; }
  cache.put('RKA_RUNNING', '1', Math.ceil((deadlineMs - Date.now()) / 1000) + 120);
  try {
    var threads = GmailApp.search(RKA_QUERY, 0, 200);
    var known = null, processed = null, recent = Date.now() - 30 * 86400000, list = [];
    // ★ 新しいメールから処理（当日分を優先）
    threads.forEach(function (th) { th.getMessages().forEach(function (m) { list.push({ m: m, t: m.getDate().getTime() }); }); });
    list.sort(function (a, b) { return b.t - a.t; });
    for (var i = 0; i < list.length; i++) {
      if (Date.now() > deadlineMs) { res.timeUp = true; break; }
      var msg = list[i].m, msgId = msg.getId(), rid = 'R:' + msgId;   // 'R:' … この取込だけの記録（送信済みの取込とは別）
      if (!(recheck && list[i].t > recent) && _gmDone(rid)) continue;
      var subject = msg.getSubject(), day = Utilities.formatDate(msg.getDate(), 'Asia/Tokyo', 'MM/dd HH:mm');
      var picks = _rkaPickQuotes(msg.getAttachments(), _rkaParseBody(msg.getPlainBody()).fileName, /@sun-denshi\.co\.jp/i.test(msg.getFrom()));
      if (!picks.length) {
        _gmMark(rid, true, subject);
        res.log.push({ day: day, name: subject, st: '対象外', note: '見積書PDFの添付なし' });
        continue;
      }
      if (known === null) { known = _rkaKnown(); processed = _processedMessageIds(); }
      var allOk = true;
      for (var k = 0; k < picks.length; k++) {
        if (Date.now() > deadlineMs) { allOk = false; res.timeUp = true; break; }
        var name = picks[k].getName(), f = _rkaParseName(name), aid = rid + ':' + k;
        var dup = f.code ? _rkaIsKnown(known, f.code) : (processed[msgId] || _gmTries(aid) === 0 && _gmDone(aid));
        if (dup) { res.skipped++; res.log.push({ day: day, name: name, st: '登録済み', note: '' }); continue; }
        try {
          // 2回目以降の読み取り失敗は、ファイル名の情報だけで登録して一覧に出す
          var fb = (f.code && _gmTries(rid) >= 1) ? { documentNo: f.code, subject: f.title, issueDate: f.date, destCompany: f.client, lineItems: [] } : null;
          var mgmtId = _processQuotePdf(picks[k], msg, msgId, { quoteNo: f.code, subject: f.title, fallbackOcr: fb });
          if (!mgmtId) throw new Error('PDFの読み取り（OCR）に失敗。30分後以降にやり直します');
          if (f.code) { _rkaRemember(f.code); _rkaKeys(f.code).forEach(function (x) { known[x] = 1; }); }
          else _gmMark(aid, true, subject);
          res.imported++;
          res.log.push({ day: day, name: name, st: '取込', note: '' });
        } catch (e) {
          allOk = false; res.failed++;
          res.log.push({ day: day, name: name, st: '失敗', note: e.message });
          Logger.log('[RKA ERROR] ' + name + ': ' + e.message);
        }
      }
      if (allOk) { _gmMark(rid, true, subject); _gmMark(msgId, true, subject); }   // 送信済み側の取込で二重に登録しない
      else if (!res.timeUp) _gmMark(rid, false, subject);
    }
    Logger.log('[RKA] 取込' + res.imported + ' 登録済み' + res.skipped + ' 失敗' + res.failed + (res.timeUp ? '（時間上限・次回に続き）' : ''));
    return res;
  } finally { cache.remove('RKA_RUNNING'); }
}

/** 「📥 承認済み見積を取込」ボタン：今すぐ取り込み、直近30日のメールごとの結果を返す */
function apiRakurakuApprovalImport() {
  try {
    var r = _rkaImportApprovalMails(Date.now() + 4 * 60 * 1000, true);
    if (r.busy) return { success: false, error: '自動取込が実行中です。数分後にもう一度押してください' };
    return { success: true, imported: r.imported, skipped: r.skipped, failed: r.failed, timeUp: r.timeUp, log: r.log.slice(0, 150) };
  } catch (e) { return { success: false, error: e.message }; }
}
