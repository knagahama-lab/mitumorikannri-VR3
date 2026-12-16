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

// ★ スクリプトプロパティは1つ9KBまで（約180件で満杯になり、以降は記録できなかった）→ 16個に分けて保存する
var GM_SHARDS = 16;
var _GM_OLD = null;      // 分割前の記録（読むだけ）
var _GM_CACHE = {};      // この実行中だけの控え

function _gmShardKey(id) {
  var h = 0; id = String(id);
  for (var i = 0; i < id.length; i++) h = (h * 31 + id.charCodeAt(i)) >>> 0;
  return GM_DONE_KEY + '_S' + (h % GM_SHARDS);
}
function _gmReadShard(key) {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(key) || '{}'); } catch (e) { return {}; }
}
function _gmEntry(id) {
  var key = _gmShardKey(id);
  if (!_GM_CACHE[key]) _GM_CACHE[key] = _gmReadShard(key);
  if (_GM_CACHE[key][id]) return _GM_CACHE[key][id];
  if (!_GM_OLD) _GM_OLD = _gmReadShard(GM_DONE_KEY);
  return _GM_OLD[id] || null;
}
function _gmSaveShard(key, m) {
  var ids = Object.keys(m).sort(function (a, b) { return (m[a].t || 0) - (m[b].t || 0); });
  while (ids.length && JSON.stringify(m).length > 8000) ids.splice(0, 10).forEach(function (k) { delete m[k]; });   // 古い記録から消す
  PropertiesService.getScriptProperties().setProperty(key, JSON.stringify(m));
  _GM_CACHE[key] = m;
}

/** これまでに失敗した回数 */
function _gmTries(msgId) { var e = _gmEntry(msgId); return e && !e.ok ? (e.n || 0) : 0; }

/** 処理しなくてよいメールか（成功済み・あきらめた・やり直しまでの待ち時間中） */
function _gmDone(msgId) {
  var e = _gmEntry(msgId);
  if (!e) return false;
  if (e.ok || e.n >= GM_MAX_TRIES) return true;
  return Date.now() - (e.t || 0) < GM_RETRY_MS;
}

/** 結果を記録する */
function _gmMark(msgId, ok, subject) {
  try {
    var key = _gmShardKey(msgId), prev = _gmEntry(msgId);
    var m = _gmReadShard(key), e = m[msgId] || prev || { n: 0 };
    e.t = Date.now();
    if (ok) e.ok = 1;
    else {
      e.n = (e.n || 0) + 1;
      if (e.n >= GM_MAX_TRIES) {
        try { _logOcrResult(String(subject || msgId), 'ocr_failed', null, 'メール添付の読み取りに' + GM_MAX_TRIES + '回失敗したため自動取込を止めました。「＋ PDF登録」から登録してください。'); } catch (le) {}
      }
    }
    m[msgId] = e;
    _gmSaveShard(key, m);
  } catch (err) { Logger.log('[_gmMark] ' + err.message); }
}
