// ============================================================
// 65_delivery_instruction.gs
// 納入指示書（お客様の xlsx）⇔ 注文書 の台数照合
//
//   ・納入指示書シートから「仕入先＝サン電子」の行だけを読み、客先部品コードごとに集計する
//       発注累計   … お客様が発注した（することにした）台数 ＝ 注文書が来ているはずの台数
//       納入指示累計 … 納入日ごとの指示の合計
//       繰越/注残  … 前の機種などから残っている注文
//   ・システムの注文書を 客先部品コード で集計し、発注累計と比べて「注文書が来ているか」を判定する
//   ・数えるのは「集計開始日以降・同じ機種コード」の注文書。機種が ＊＊＊（共通）の注文書は、前の注文の残りを
//     単価改定でまとめ直したものが混ざるため自動では数えず「要確認」にする（画面で含める／除外を選べる）
//   ・結果はシート「納入指示_注文照合」に書き出す（1時間ごと・取込や変更のたびに更新）
// ============================================================

var DI_META = '納入指示書_取込';
var DI_META_HEAD = ['機種', '機種名', 'ファイル名', '指示書の日付', '集計開始日', '注文書の機種コード', '取込日時', '取込者', '品番数', '前回のファイル', '状態', '発注の判断日(JSON)'];
var DI_DATA = '納入指示書_明細';
var DI_DATA_HEAD = ['機種', '客先部品コード', '品名', 'ユニット', '納入先', '繰越注残', '発注累計', '納入指示累計', '発注の内訳(JSON)', '日別の指示(JSON)', '行の内訳(JSON)', '前回の発注累計', '前回の納入指示累計', '注文書の選択(JSON)', 'メモ'];
var DI_OUT = '納入指示_注文照合';
var DI_DEAD = { 'キャンセル': 1, 'ボツ': 1, '旧見積': 1, '失注': 1 };

// ── シート ──
function _diSheet(name, head) {
  var ss = getSpreadsheet(), sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');   // 部品コード・日付の自動変換を防ぐ
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#DBEAFE');
  sh.setFrozenRows(1);
  return sh;
}
function _diRows(name, head) {
  var sh = _diSheet(name, head), last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, head.length).getValues() : [];
}
function _diJson(s, def) { try { return s ? JSON.parse(s) : def; } catch (e) { return def; } }
function _diHead(s) { return String(s == null ? '' : s).normalize('NFKC').replace(/[\s\/]/g, ''); }
function _diNum(v) { var n = Number(String(v == null ? '' : v).replace(/,/g, '')); return isNaN(n) ? 0 : n; }
/** 日付：Date／Excelのシリアル値／文字 → yyyy/MM/dd */
function _diDate(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? '' : Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy/MM/dd');
  var n = Number(v);
  if (v !== '' && v !== null && !isNaN(n)) return (n > 40000 && n < 60000) ? new Date(Date.UTC(1899, 11, 30) + Math.floor(n) * 86400000).toISOString().slice(0, 10).replace(/-/g, '/') : '';
  return _cpDate(v);
}
function _diModelKey(s) { return String(s || '').normalize('NFKC').toUpperCase().replace(/\s/g, ''); }

// ============================================================
// xlsx を読む
// ============================================================
/** シートのXML → 2次元配列（保存時の計算結果をそのまま読む） */
function _diXmlGrid(xml, shared) {
  var grid = [], re = /<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, m, colNo = {};
  var un = function (s) { return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, function (a, d) { return String.fromCharCode(Number(d)); }).replace(/&amp;/g, '&'); };
  while ((m = re.exec(xml))) {
    if (!m[4]) continue;
    var t = (m[3].match(/ t="(\w+)"/) || [])[1] || '', v;
    if (t === 'e') continue;
    if (t === 'inlineStr') { v = un((m[4].match(/<t[^>]*>[\s\S]*?<\/t>/g) || []).join('').replace(/<[^>]+>/g, '')); }
    else {
      var vm = m[4].match(/<v[^>]*>([\s\S]*?)<\/v>/); if (!vm) continue;
      v = t === 's' ? shared[Number(vm[1])] : t === 'str' ? un(vm[1]) : Number(vm[1]);
    }
    if (v === '' || v === undefined) continue;
    var c = colNo[m[1]];
    if (c === undefined) { c = 0; for (var i = 0; i < m[1].length; i++) c = c * 26 + m[1].charCodeAt(i) - 64; colNo[m[1]] = --c; }
    var r = Number(m[2]) - 1;
    (grid[r] = grid[r] || [])[c] = v;
  }
  return grid;
}
function _diShared(xml) {
  return (xml.match(/<si>[\s\S]*?<\/si>|<si\/>/g) || []).map(function (s) {
    return (s.replace(/<rPh[\s\S]*?<\/rPh>/g, '').match(/<t[^>]*>[\s\S]*?<\/t>/g) || []).join('').replace(/<[^>]+>/g, '')
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, function (a, d) { return String.fromCharCode(Number(d)); }).replace(/&amp;/g, '&');
  });
}
function _diIsTarget(name) { return /納入指示/.test(String(name).normalize('NFKC')); }

function _diReadXlsx(base64, fileName) {
  var bytes = Utilities.base64Decode(base64);
  if ((bytes[0] & 255) === 0xD0 && (bytes[1] & 255) === 0xCF) throw new Error('パスワード付き、または古い形式（xls）のファイルです。パスワードを外した xlsx を選んでください');
  try {
    var by = {};
    Utilities.unzip(Utilities.newBlob(bytes, 'application/zip', 'a.zip')).forEach(function (b) { by[b.getName().replace(/^\//, '')] = b; });
    var wb = by['xl/workbook.xml'].getDataAsString('UTF-8'), rel = by['xl/_rels/workbook.xml.rels'].getDataAsString('UTF-8'), rid = '';
    (wb.match(/<sheet [^>]*>/g) || []).forEach(function (s) { var n = (s.match(/ name="([^"]*)"/) || [])[1] || ''; if (!rid && _diIsTarget(n)) rid = (s.match(/ r:id="([^"]*)"/) || [])[1]; });
    if (!rid) throw new Error('「納入指示書」シートがありません');
    var tag = (rel.match(/<Relationship [^>]*>/g) || []).filter(function (s) { return s.indexOf(' Id="' + rid + '"') >= 0; })[0];
    var target = tag.match(/ Target="([^"]*)"/)[1].replace(/^\/?(xl\/)?/, 'xl/');
    var ss = by['xl/sharedStrings.xml'];
    return _diXmlGrid(by[target].getDataAsString('UTF-8'), ss ? _diShared(ss.getDataAsString('UTF-8')) : []);
  } catch (e) {
    if (/シートがありません/.test(e.message)) throw e;
    Logger.log('[DI unzip] ' + e.message + ' → Drive で変換して読みます');
  }
  var conv = Drive.Files.create({ name: '[納入指示書] ' + (fileName || ''), mimeType: MimeType.GOOGLE_SHEETS }, Utilities.newBlob(bytes, MimeType.MICROSOFT_EXCEL, fileName || 'a.xlsx'));
  try {
    var sh = SpreadsheetApp.openById(conv.id).getSheets().filter(function (s) { return _diIsTarget(s.getName()); })[0];
    if (!sh) throw new Error('「納入指示書」シートがありません');
    return sh.getDataRange().getValues();
  } finally { try { Drive.Files.update({ trashed: true }, conv.id); } catch (e2) {} }
}

/** 2次元配列 → { model, title, docDate, start, rounds, items } */
function _diParse(grid, fileName) {
  var hi = -1, H = [];
  for (var i = 0; i < Math.min(grid.length, 40) && hi < 0; i++) {
    var h = []; for (var k = 0; k < (grid[i] || []).length; k++) h[k] = _diHead(grid[i][k]);
    if (h.indexOf('部品コード') >= 0 && h.indexOf('仕入先名') >= 0) { hi = i; H = h; }
  }
  if (hi < 0) throw new Error('見出し行（部品コード・仕入先名）が見つかりません');
  var col = function (n) { return H.indexOf(n); }, at = function (r, c) { return c >= 0 && grid[r] && grid[r][c] !== undefined && grid[r][c] !== null ? grid[r][c] : ''; };
  var C = { code: col('部品コード'), name: col('部品名'), sc: col('仕入先コード'), sn: col('仕入先名'), unit: col('ユニット'), dest: col('納入先倉庫名'), note: col('備考'),
            carry: col('繰越注残'), total: col('発注累計'), ins: col('納入指示累計') };
  if (C.total < 0 || C.ins < 0) throw new Error('「発注累計」「納入指示累計」の列が見つかりません');
  // 発注1〜n の列と、その判断日
  var rounds = [], judgeRow = -1;
  for (var r0 = 0; r0 < hi; r0++) for (var c0 = 0; c0 < C.total; c0++) if (_diHead(at(r0, c0)) === '判断日') judgeRow = r0;
  H.forEach(function (t, c) { var m = String(t || '').match(/^発注(\d+)$/); if (m) rounds.push({ n: Number(m[1]), c: c, date: judgeRow >= 0 ? _diDate(at(judgeRow, c)) : '' }); });
  // 日別の指示の列：見出しの1行上が日付
  var days = [], width = Math.max(H.length, (grid[hi - 1] || []).length);
  for (var d = C.ins + 1; d < width; d++) { var dt = _diDate(at(hi - 1, d)); if (dt) days.push({ c: d, d: dt }); }

  var by = {}, order = [];
  for (var r = hi + 1; r < grid.length; r++) {
    var code = _cpmCode(at(r, C.code));
    if (!code || !_cpOurs(at(r, C.sc), at(r, C.sn))) continue;
    var it = by[code];
    if (!it) { it = by[code] = { code: code, name: String(at(r, C.name)).replace(/\s+/g, ' ').trim(), unit: String(at(r, C.unit)), dests: [], carry: 0, total: 0, ins: 0, rounds: {}, days: {}, parts: [], seen: {} }; order.push(code); }
    var dest = String(at(r, C.dest)), kind = C.code > 0 ? String(at(r, 0)).normalize('NFKC') : '', tot = _diNum(at(r, C.total)), ins = _diNum(at(r, C.ins));
    if (/^\d*$/.test(kind)) kind = '';   // 先頭列が「表示するしない」の様式
    if (dest && it.dests.indexOf(dest) < 0) it.dests.push(dest);
    it.carry = Math.max(it.carry, _diNum(at(r, C.carry)));
    it.ins += ins;
    days.forEach(function (x) { var q = _diNum(at(r, x.c)); if (q) it.days[x.d] = (it.days[x.d] || 0) + q; });
    // 発注数：見本機・アフター・量産で行が分かれていても、同じ納入先・同じ発注数なら「同じ発注」を重ねて表示しているだけなので1回だけ数える
    var rs = rounds.map(function (x) { return _diNum(at(r, x.c)); }), sig = dest + '|' + rs.join(',') + '|' + tot, dup = !!it.seen[sig];
    if (!dup) { it.seen[sig] = 1; it.total += tot; rounds.forEach(function (x, j) { if (rs[j]) it.rounds[x.n] = (it.rounds[x.n] || 0) + rs[j]; }); }
    if (tot || ins) it.parts.push({ k: kind || '量産', dest: dest, total: tot, ins: ins, dup: dup && tot ? 1 : 0, note: String(at(r, C.note)).replace(/\s+/g, ' ').trim() });
  }
  if (!order.length) throw new Error('仕入先が「サン電子」の行がありません');

  var fn = String(fileName || '').normalize('NFKC'), model = '', title = '';
  for (var t = 0; t < Math.min(hi, 4) && !model; t++) { var mv = String(at(t, C.code)).normalize('NFKC').trim(); if (/^[A-Z]+\d+[A-Z0-9]*$/i.test(mv)) { model = mv.toUpperCase(); title = String(at(t, C.name)).replace(/\s+/g, ' ').trim(); } }
  if (!model) model = ((fn.match(/[A-Z]{1,4}\d{2,3}[A-Z0-9]*/i) || [])[0] || '').toUpperCase();
  var dm = fn.match(/(20\d{2})(\d{2})(\d{2})/) || fn.match(/(?:^|\D)(\d{2})(\d{2})(\d{2})(?:\D|$)/);
  var rd = rounds.map(function (x) { return x.date; }).filter(String).sort();
  return {
    model: model, title: title, docDate: dm ? (dm[1].length === 2 ? '20' + dm[1] : dm[1]) + '/' + dm[2] + '/' + dm[3] : '', start: rd[0] || '',
    rounds: rounds.map(function (x) { return { n: x.n, date: x.date }; }),
    items: order.map(function (c) { var x = by[c]; delete x.seen; x.dest = x.dests.join('／'); delete x.dests; return x; }),
  };
}

// ============================================================
// 注文書との照合
// ============================================================
/** 注文書の明細：客先部品コード → [明細]。再発行（枝番）・取消線の行・キャンセルに印を付ける */
function _diOrders() {
  var by = {}, groups = {}, lines = _cpmOrderLines();
  var list = lines.map(function (l) {
    var no = String(l.slipNo || l.orderNo || '').normalize('NFKC').replace(/\s/g, ''), b = no.match(/^(\d{5,7})(?:-(\d))?$/);
    var o = { row: l.row, code: _cpmCode(l.code), no: no || l.mgmtId, orderNo: l.orderNo, line: l.lineNo, date: l.orderDate || '', delivery: _cpDate(l.delivery), dest: String(l.dest || ''), model: String(l.modelCode || ''),
              qty: l.qty, price: l.price, url: l.orderPdfUrl, name: l.name, mgmtId: l.mgmtId, dead: DI_DEAD[l.status] ? l.status : '' };
    o.key = o.no + '#' + o.line;
    if (b) { var g = groups[b[1]] = groups[b[1]] || { rank: -1, id: '' }, rank = Number(b[2] || 0) * 1e6 + l.row; o.base = b[1]; if (!o.dead && rank > g.rank) { g.rank = rank; g.id = l.mgmtId; } }
    return o;
  });
  list.forEach(function (o) {
    if (!o.code) return;
    if (o.dead) o.kind = 'cancel';
    else if (o.base && groups[o.base].id !== o.mgmtId) o.kind = 'old';
    (by[o.code] = by[o.code] || []).push(o);
  });
  // 同じ注文書に同じ品番・納入先・納入日・単価の行が2つ＝数量訂正で線を引いた行が混ざっている → 後の行だけを数える
  Object.keys(by).forEach(function (c) {
    var last = {};
    by[c].forEach(function (o) { if (!o.kind) { var k = [o.mgmtId, o.dest, o.delivery, o.price].join('|'); if (last[k]) last[k].kind = 'struck'; last[k] = o; } });
  });
  return by;
}

/** 1品番の判定 */
function _diJudge(it, meta, orders, master) {
  var sel = it.sel || {}, own = meta.alias, start = meta.start || '';
  var list = (orders[it.code] || []).map(function (o) {
    var mk = _diModelKey(o.model), kind = o.kind;
    if (!kind) {
      if (start && o.date && o.date < start) kind = 'before';
      else if (!mk || /^[*※\-]+$/.test(mk)) kind = 'common';
      else kind = mk.split(/[,、\/・]/).some(function (x) { return own.indexOf(x) >= 0; }) ? 'own' : 'other';
    }
    var s = sel[o.key], on = s === 1 ? 1 : s === 0 ? 0 : kind === 'own' ? 1 : 0;
    return { key: o.key, no: o.no, date: o.date, delivery: o.delivery, dest: o.dest, model: o.model, qty: o.qty, price: o.price, url: o.url || '', kind: kind, on: on, manual: s === 0 || s === 1 ? 1 : 0 };
  }).sort(function (a, b) { return String(b.date).localeCompare(String(a.date)) || String(b.no).localeCompare(String(a.no)); });
  var sum = function (f) { return list.filter(f).reduce(function (t, o) { return t + o.qty; }, 0); };
  var got = sum(function (o) { return o.on; }), maybe = sum(function (o) { return !o.on && !o.manual && o.kind === 'common'; }), other = sum(function (o) { return !o.on && !o.manual && o.kind === 'other'; });

  var need = it.total, onlyIns = false, judge;
  if (!need && it.ins > it.carry) { need = it.ins - it.carry; onlyIns = true; }
  if (!need) judge = '対象外';
  else if (got >= need) judge = '注文書あり';
  else if (got + maybe >= need) judge = '要確認';
  else if (onlyIns && !got) judge = '指示のみ';
  else judge = got ? '不足' : '注文書なし';

  // 発注1〜n のどこまで注文書が来ているか（古い発注から順に当てる）
  var rest = got, rounds = Object.keys(it.rounds).map(Number).sort(function (a, b) { return a - b; }).map(function (n) {
    var q = it.rounds[n], c = Math.min(Math.max(rest, 0), q); rest -= q;
    var md = (meta.rounds.filter(function (x) { return x.n === n; })[0] || {}).date || '';
    return { n: n, date: md, qty: q, got: c };
  });
  // 何日の納入から注文書が足りなくなるか
  var acc = 0, from = '', can = got + it.carry;
  Object.keys(it.days).sort().forEach(function (d) { acc += it.days[d]; if (!from && acc > can) from = d; });

  var hint = [], m = master[it.code];
  if (judge === '要確認') hint.push('機種共通（＊＊＊）の注文書 ' + maybe.toLocaleString() + ' を含めれば足ります。この機種の分か確認してください');
  else if (judge !== '注文書あり' && judge !== '対象外') {
    if (maybe) hint.push('機種共通（＊＊＊）の注文書が ' + maybe.toLocaleString() + ' あります');
    if (other) hint.push('他機種の注文書が ' + other.toLocaleString() + ' あります');
    if (!got && !maybe && it.code.length >= 10) {
      var near = Object.keys(orders).filter(function (c) { return c !== it.code && c.length === it.code.length && c.slice(0, 8) === it.code.slice(0, 8) && orders[c].some(function (o) { return !o.kind && (!start || !o.date || o.date >= start); }); });
      if (near.length) hint.push('版違いのコード ' + near.slice(0, 3).join('、') + ' に注文書があります');
    }
  }
  if (onlyIns) hint.push('発注数の記載がなく、納入指示だけがあります（解体品・支給品の可能性）');
  if (it.ins > it.total + it.carry && it.total) hint.push('納入指示が発注数＋注残を ' + (it.ins - it.total - it.carry).toLocaleString() + ' 超えています（追加の注文書が必要）');
  return {
    code: it.code, name: it.name, unit: it.unit, dest: it.dest, carry: it.carry, total: it.total, ins: it.ins, prevTotal: it.prevTotal, prevIns: it.prevIns, parts: it.parts, days: it.days, memo: it.memo,
    need: need, got: got, diff: need ? got - need : 0, maybe: maybe, judge: judge, rounds: rounds, shortFrom: from, hint: hint, orders: list,
    inMaster: m ? 1 : 0, quoteNo: m ? (m.newQuoteNo || m.quoteNo || '') : '',
    quotePrice: m ? (m.newPrice || m.quotePrice || '') : '',
    lastPrice: m ? (m.lastPrice || '') : '',
    lastDate: m ? (m.lastDate || '') : '',
    orderPrice: got && list.length ? list.filter(function (o) { return o.on; }).map(function (o) { return o.price; }).filter(Number)[0] || '' : '',
  };
}

function _diMetas() {
  return _diRows(DI_META, DI_META_HEAD).map(function (r, i) {
    return { row: i + 2, model: String(r[0]), title: String(r[1]), fileName: String(r[2]), docDate: _diDate(r[3]), start: _diDate(r[4]), aliasText: String(r[5]), importedAt: _cpStr(r[6]), by: String(r[7]),
             prevFile: String(r[9]), state: String(r[10]), rounds: _diJson(r[11], []), alias: String(r[5] || r[0]).split(/[,、\/\s]+/).map(_diModelKey).filter(String) };
  });
}
function _diItems() {
  return _diRows(DI_DATA, DI_DATA_HEAD).map(function (r, i) {
    return { row: i + 2, model: String(r[0]), code: _cpmCode(r[1]), name: String(r[2]), unit: String(r[3]), dest: String(r[4]), carry: _diNum(r[5]), total: _diNum(r[6]), ins: _diNum(r[7]),
             rounds: _diJson(r[8], {}), days: _diJson(r[9], {}), parts: _diJson(r[10], []), prevTotal: String(r[11]), prevIns: String(r[12]), sel: _diJson(r[13], {}), memo: String(r[14] || '') };
  });
}
/** 全機種の照合結果 */
function _diBuild() {
  var metas = _diMetas().filter(function (m) { return m.state !== '終了'; });
  if (!metas.length) return [];
  var items = _diItems(), orders = _diOrders(), master = _cpMaster();
  return metas.map(function (m) {
    var list = items.filter(function (x) { return x.model === m.model; }).map(function (x) { return _diJudge(x, m, orders, master); }), sum = {};
    list.forEach(function (x) { sum[x.judge] = (sum[x.judge] || 0) + 1; });
    return { model: m.model, title: m.title, fileName: m.fileName, docDate: m.docDate, start: m.start, alias: m.aliasText || m.model, importedAt: m.importedAt, prevFile: m.prevFile, items: list, summary: sum };
  }).sort(function (a, b) { return String(b.docDate).localeCompare(String(a.docDate)); });
}

// ============================================================
// スプレッドシート「納入指示_注文照合」
// ============================================================
function _diWriteSheet(models) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return '';
  try {
    var ss = getSpreadsheet(), sh = ss.getSheetByName(DI_OUT) || ss.insertSheet(DI_OUT), N = 18;
    var h1 = ['判定', '客先部品コード', '品名', '納入先', '納入指示書', '', '', '注文書', '', '', '', '単価', '', '', '確認', '', '', ''];
    var h2 = ['', '', '', '', '発注累計', '納入指示累計', '繰越注残', '注文書の台数', '過不足', '共通の注文書（未確定）', '注文書番号（台数）', '見積単価', '注文単価', '前回発注日', '注文不足になる納入日', '弊社見積No', '確認すること', 'メモ'];
    var rows = [['納入指示書 ⇔ 注文書 照合（' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm') + ' 更新）　※自動で書き直すシートです。メモや注文書の選択はシステムの画面で入力してください'].concat(new Array(N - 1).fill('')), h1, h2];
    var section = [], links = [], bad = [], colors = { '注文書あり': '#DCFCE7', '要確認': '#FEF9C3', '不足': '#FEE2E2', '注文書なし': '#FECACA', '指示のみ': '#FFEDD5', '対象外': '#F1F5F9' }, judgeBg = [];
    models.forEach(function (m) {
      section.push(rows.length + 1);
      rows.push(['■ ' + m.model + '　' + m.title + '　（' + m.fileName + '／集計開始日 ' + (m.start || '指定なし') + '）'].concat(new Array(N - 1).fill('')));
      m.items.forEach(function (x) {
        var on = x.orders.filter(function (o) { return o.on; }), r = rows.length + 1;
        if (on.length) links.push({ r: r, list: on });
        if (x.judge === '不足' || x.judge === '注文書なし' || x.judge === '要確認' || x.judge === '指示のみ') bad.push(r);
        judgeBg.push({ r: r, c: colors[x.judge] });
        rows.push([x.judge, x.code, x.name, x.dest, x.total, x.ins, x.carry, x.got, x.need ? x.diff : '', x.maybe || '', '',
          x.quotePrice || x.lastPrice || '', x.orderPrice || '', x.lastDate || '',
          x.shortFrom && x.need ? x.shortFrom : '', x.quoteNo || (x.inMaster ? '' : 'マスタ未登録'), x.hint.join('\n'), x.memo]);
      });
    });
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    sh.clear();
    if (sh.getMaxColumns() < N) sh.insertColumnsAfter(sh.getMaxColumns(), N - sh.getMaxColumns());
    if (sh.getMaxRows() < rows.length) sh.insertRowsAfter(sh.getMaxRows(), rows.length - sh.getMaxRows());
    var all = sh.getRange(1, 1, rows.length, N);
    [2, 11, 14, 15, 16].forEach(function (c) { sh.getRange(1, c, rows.length, 1).setNumberFormat('@'); });
    sh.getRange(1, 5, rows.length, 6).setNumberFormat('#,##0;[Red]-#,##0');
    sh.getRange(1, 12, rows.length, 2).setNumberFormat('#,##0');
    all.setValues(rows).setFontSize(10).setVerticalAlignment('middle').setWrap(true);
    sh.getRange(1, 1, 1, N).setWrap(false).setFontWeight('bold').setFontSize(11);
    sh.getRange(2, 1, rows.length - 1, N).setBorder(true, true, true, true, true, true, '#94A3B8', SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(2, 1, 2, N).setFontWeight('bold').setBackground('#1E3A8A').setFontColor('#FFFFFF').setHorizontalAlignment('center');
    [1, 2, 3, 4].forEach(function (c) { sh.getRange(2, c, 2, 1).mergeVertically(); });
    sh.getRange(2, 5, 1, 3).merge(); sh.getRange(2, 8, 1, 4).merge(); sh.getRange(2, 12, 1, 3).merge(); sh.getRange(2, 15, 1, 4).merge();
    section.forEach(function (r) { sh.getRange(r, 1, 1, N).setBackground('#DBEAFE').setFontWeight('bold').setWrap(false); });
    bad.forEach(function (r) { sh.getRange(r, 8, 1, 2).setBackground('#FFFF00'); });
    judgeBg.forEach(function (x) { sh.getRange(x.r, 1).setBackground(x.c).setFontWeight('bold').setHorizontalAlignment('center'); });
    // 単価不一致のハイライト（見積単価 ≠ 注文単価）
    if (rows.length <= 3) sh.setConditionalFormatRules([]);
    else {
      var priceRng = sh.getRange(4, 12, rows.length - 3, 2);
      sh.setConditionalFormatRules([   // システムだけが書くシートなので毎回置き換える（足し続けると毎時ルールが増える）
        SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($L4<>"",$M4<>"",$L4<>$M4)').setBackground('#FEE2E2').setFontColor('#B91C1C').setRanges([priceRng]).build(),
      ]);
    }
    links.forEach(function (l) {
      var text = '', pos = [];
      l.list.forEach(function (o) { if (text) text += '\n'; var s = text.length; text += o.no + '（' + o.qty.toLocaleString() + '）'; if (/^https?:/.test(o.url)) pos.push([s, text.length, o.url]); });
      var b = SpreadsheetApp.newRichTextValue().setText(text);
      pos.forEach(function (p) { b.setLinkUrl(p[0], p[1], p[2]); });
      sh.getRange(l.r, 11).setRichTextValue(b.build());
    });
    sh.setFrozenRows(3);
    [90, 105, 280, 130, 75, 85, 75, 90, 70, 95, 150, 80, 80, 90, 110, 100, 320, 160].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
    return ss.getUrl() + '#gid=' + sh.getSheetId();
  } finally { lock.releaseLock(); }
}
/** 1時間ごとの更新（autoMatchNewOrders から） */
function _diRefreshSheet() {
  if (!getSpreadsheet().getSheetByName(DI_META)) return;
  var models = _diBuild(); if (!models.length) return;
  // 結果が変わった時だけ書き直す
  var sig = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(models), Utilities.Charset.UTF_8)), props = PropertiesService.getScriptProperties();
  if (props.getProperty('DI_SIG') === sig) return;
  if (_diWriteSheet(models)) props.setProperty('DI_SIG', sig);
}
function _diOutUrl() { var ss = getSpreadsheet(), sh = ss.getSheetByName(DI_OUT); return sh ? ss.getUrl() + '#gid=' + sh.getSheetId() : ''; }

// ============================================================
// API
// ============================================================
function apiDiList() {
  try { return { success: true, models: _diBuild(), sheetUrl: _diOutUrl() }; }
  catch (e) { Logger.log('[apiDiList] ' + e.message + '\n' + e.stack); return { success: false, error: e.message }; }
}
function _diAfter(extra) {
  var models = _diBuild(), url = '', warn = '';
  try { url = _diWriteSheet(models); } catch (e) { warn = 'シートの書き出しに失敗しました: ' + e.message; Logger.log('[DI sheet] ' + e.message + '\n' + e.stack); }
  var out = { success: true, models: models, sheetUrl: url || _diOutUrl(), warn: warn };
  Object.keys(extra || {}).forEach(function (k) { out[k] = extra[k]; });
  return out;
}

/** 納入指示書を取り込む。p = { base64, fileName, model（任意） }。同じ機種は最新の内容に置き換え、注文書の選択・メモは引き継ぐ */
function apiDiImport(p) {
  try {
    if (!p || !p.base64) return { success: false, error: 'ファイルがありません' };
    var d = _diParse(_diReadXlsx(p.base64, p.fileName), p.fileName);
    var model = String(p.model || d.model || '').normalize('NFKC').trim().toUpperCase();
    if (!model) return { success: false, needModel: true, error: '機種コードが読み取れませんでした。「機種」欄に入れてから選び直してください' };
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var ms = _diSheet(DI_META, DI_META_HEAD), ds = _diSheet(DI_DATA, DI_DATA_HEAD);
      var old = _diMetas().filter(function (m) { return m.model === model; })[0];
      if (old && old.docDate && d.docDate && d.docDate < old.docDate && !p.force) return { success: false, older: true, error: model + ' は ' + old.docDate + ' 版が取込済みです。選んだファイルは ' + d.docDate + ' 版で、それより古いものです' };
      var all = _diRows(DI_DATA, DI_DATA_HEAD), prev = {};
      all.forEach(function (r) { if (String(r[0]) === model) prev[_cpmCode(r[1])] = r; });
      var same = old && old.fileName === String(p.fileName || '');   // 同じファイルの取り直しでは「前回」の数字を動かさない
      var mine = d.items.map(function (x) {
        var o = prev[x.code];
        return [model, x.code, x.name, x.unit, x.dest, x.carry, x.total, x.ins, JSON.stringify(x.rounds), JSON.stringify(x.days), JSON.stringify(x.parts),
                o ? (same ? o[11] : o[6]) : '', o ? (same ? o[12] : o[7]) : '', o ? o[13] : '', o ? o[14] : ''].map(String);
      });
      var rows = all.filter(function (r) { return String(r[0]) !== model; }).map(function (r) { return r.map(function (v) { return _cpStr(v); }); }).concat(mine);
      if (ds.getMaxRows() < rows.length + 1) ds.insertRowsAfter(ds.getMaxRows(), rows.length + 1 - ds.getMaxRows());
      ds.getRange(2, 1, rows.length, DI_DATA_HEAD.length).setNumberFormat('@').setValues(rows);
      var extra = ds.getLastRow() - rows.length - 1;
      if (extra > 0) ds.getRange(rows.length + 2, 1, extra, DI_DATA_HEAD.length).clearContent();
      var meta = [model, d.title || (old ? old.title : ''), p.fileName || '', d.docDate, old && old.start ? old.start : d.start, old ? old.aliasText : model, nowJST(), Session.getActiveUser().getEmail() || '', d.items.length,
                  old ? (same ? old.prevFile : old.fileName) : '', '', JSON.stringify(d.rounds)].map(String);
      ms.getRange(old ? old.row : ms.getLastRow() + 1, 1, 1, meta.length).setNumberFormat('@').setValues([meta]);
      SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }
    return _diAfter({ model: model, count: d.items.length, docDate: d.docDate });
  } catch (e) { Logger.log('[apiDiImport] ' + e.message + '\n' + e.stack); return { success: false, error: e.message }; }
}

/** 注文書の選択・メモ。p = { model, code, sel?: { key: 1|0|'' }, memo? }（'' は自動判定に戻す） */
function apiDiItemSave(p) {
  try {
    var it = _diItems().filter(function (x) { return x.model === String(p.model) && x.code === _cpmCode(p.code); })[0];
    if (!it) return { success: false, error: '対象の品番が見つかりません。画面を開き直してください' };
    var sh = _diSheet(DI_DATA, DI_DATA_HEAD);
    if (p.sel) {
      Object.keys(p.sel).forEach(function (k) { if (p.sel[k] === 1 || p.sel[k] === 0) it.sel[k] = p.sel[k]; else delete it.sel[k]; });
      sh.getRange(it.row, 14).setValue(Object.keys(it.sel).length ? JSON.stringify(it.sel) : '');
    }
    if (p.memo !== undefined) sh.getRange(it.row, 15).setValue(String(p.memo));
    SpreadsheetApp.flush();
    return _diAfter();
  } catch (e) { return { success: false, error: e.message }; }
}

/** 機種の設定。p = { model, start?, alias?, close? } */
function apiDiMetaSave(p) {
  try {
    var m = _diMetas().filter(function (x) { return x.model === String(p.model); })[0];
    if (!m) return { success: false, error: '対象の機種が見つかりません' };
    var sh = _diSheet(DI_META, DI_META_HEAD);
    if (p.start !== undefined) sh.getRange(m.row, 5).setValue(_cpDate(p.start));
    if (p.alias !== undefined) sh.getRange(m.row, 6).setValue(String(p.alias).trim() || m.model);
    if (p.close) sh.getRange(m.row, 11).setValue('終了');
    SpreadsheetApp.flush();
    return _diAfter();
  } catch (e) { return { success: false, error: e.message }; }
}
