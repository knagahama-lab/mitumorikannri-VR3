// ============================================================
// 60_gmail_done.gs
// メール添付の自動取込：処理したメールの記録（同じメールを何度も取り込み直さない）
//
//   これまでは「管理シートに受信メールIDが書かれているか」で処理済みを判断していたため、
//   ・読み取り（OCR）に失敗したメール
//   ・既に登録済みの注文の上書き（再取込）になったメール
//   は処理済みにならず、5分ごとに読み取り・PDFのコピーを繰り返していた。
//   ここで、メールごとに結果を記録する。
//     成功 → 以後は処理しない
//     失敗 → 30分以上あけて、合計3回までやり直す。3回失敗したら自動取込をやめ、OCR処理ログに残す
// ============================================================

var GM_DONE_KEY = 'GMAIL_DONE_IDS';
var GM_MAX_TRIES = 3;
var GM_RETRY_MS = 30 * 60 * 1000;
var GM_KEEP = 1500;

function _gmLoad() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(GM_DONE_KEY) || '{}'); } catch (e) { return {}; }
}
function _gmSave(m) {
  var keys = Object.keys(m);
  if (keys.length > GM_KEEP) {
    keys.sort(function (a, b) { return (m[a].t || 0) - (m[b].t || 0); }).slice(0, keys.length - GM_KEEP).forEach(function (k) { delete m[k]; });
  }
  PropertiesService.getScriptProperties().setProperty(GM_DONE_KEY, JSON.stringify(m));
}

/** 処理しなくてよいメールか（成功済み・あきらめた・やり直しまでの待ち時間中） */
function _gmDone(msgId) {
  var e = _gmLoad()[msgId];
  if (!e) return false;
  if (e.ok || e.n >= GM_MAX_TRIES) return true;
  return Date.now() - (e.t || 0) < GM_RETRY_MS;
}

/** 結果を記録する */
function _gmMark(msgId, ok, subject) {
  try {
    var m = _gmLoad(), e = m[msgId] || { n: 0 };
    e.t = Date.now();
    if (ok) e.ok = 1;
    else {
      e.n = (e.n || 0) + 1;
      if (e.n >= GM_MAX_TRIES) {
        try { _logOcrResult(String(subject || msgId), 'ocr_failed', null, 'メール添付の読み取りに' + GM_MAX_TRIES + '回失敗したため自動取込を止めました。「＋ PDF登録」から登録してください。'); } catch (le) {}
      }
    }
    m[msgId] = e;
    _gmSave(m);
  } catch (err) { Logger.log('[_gmMark] ' + err.message); }
}
