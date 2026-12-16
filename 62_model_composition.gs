// ============================================================
// 62_model_composition.gs
// 機種の構成（仕掛基板・PCB・組立費）と価格の合計
//
//   47_model_board_set.gs（機種 × 基板）に、組立費マスタ（61）の行を機種に紐づける機能を足す。
//     仕掛基板 … 基板価格表の 合計金額（売値）／原価（仕掛原価＋実装費原価）
//     PCB      … 同じ基板の PCB売価 ／ PCB原価
//     組立費   … 組立費マスタの 販売単価 ／ 原価（選んだロット数の列）。エコリユースの解体費・検査費も選べる
//   シート: 機種_組立費
// ============================================================

var MC_SHEET = '機種_組立費';
var MC_HEADERS = ['行ID', '機種コード', '組立費ID', '枠構成', '基板種別', '費目', 'ロット数', '数量', '並び順', '更新日時', '更新者'];
var MC_DEFAULT_BAND = '1～1,000';

function _mcSheet() {
  var ss = getSpreadsheet(), sh = ss.getSheetByName(MC_SHEET);
  if (!sh) {
    sh = ss.insertSheet(MC_SHEET);
    sh.getRange(1, 1, 1, MC_HEADERS.length).setValues([MC_HEADERS]).setBackground('#EDE7F6').setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(2, 7, sh.getMaxRows() - 1, 1).setNumberFormat('@');
    sh.getRange(2, 10, sh.getMaxRows() - 1, 1).setNumberFormat('@');
  }
  return sh;
}

/** 組立費マスタ：ID → 行 */
function _mcAsmIndex() {
  var sh = _amSheets(), last = sh.main.getLastRow(), byId = {};
  if (last < 2) return byId;
  sh.main.getRange(2, 1, last - 1, AM_NCOLS).getValues().forEach(function (r, i) { if (r[0]) byId[String(r[0])] = _amRowObj(r, i + 2); });
  return byId;
}

function _mcReadAll() {
  var sh = _mcSheet(), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, MC_HEADERS.length).getValues().filter(function (r) { return r[0] && r[1]; }).map(function (r) {
    return { id: String(r[0]), modelCode: String(r[1]), asmId: String(r[2]), frame: String(r[3]), kind: String(r[4]), item: String(r[5] || '組立費'),
             band: AM_BAND_ALIAS[String(r[6])] || String(r[6] || MC_DEFAULT_BAND), qty: Number(r[7]) || 1, order: Number(r[8]) || 0, updatedAt: String(r[9] || '') };
  });
}

/** 組立費1行の金額（選んだロット数の列。数値でなければ null） */
function _mcAsmLineCalc(line, row) {
  var q = Number(line.qty); if (!(q > 0)) q = 1;
  var bi = AM_BANDS.indexOf(line.band); if (bi < 0) bi = AM_BANDS.indexOf(MC_DEFAULT_BAND);
  var num = function (v) { return typeof v === 'number' && !isNaN(v) ? v : null; };
  var c = row ? num(row.cost[bi]) : null, s = row ? num(row.sale[bi]) : null;
  return {
    asmId: row ? row.id : String(line.asmId || ''), frame: row ? row.frame : line.frame, kind: row ? row.kind : line.kind, item: row ? (row.item || '組立費') : line.item, target: row ? row.target : '',
    band: AM_BANDS[bi], qty: q, resolved: !!row, unitSale: s, unitCost: c,
    sale: s === null ? null : _bpRound(s * q, 2), cost: c === null ? null : _bpRound(c * q, 2),
    profit: (s !== null && c !== null) ? _bpRound((s - c) * q, 2) : null, complete: s !== null && c !== null,
  };
}

function _mcAsmFor(all, modelCode, idx) {
  return all.filter(function (l) { return l.modelCode === modelCode; }).sort(function (a, b) { return a.order - b.order; })
    .map(function (l) { return _mcAsmLineCalc(l, idx[l.asmId] || null); });
}

/** 仕掛基板・PCB・組立費・総合計 の 売値／原価／実利益 */
function _mcSummary(boardCalcs, asmCalcs) {
  var part = function (list, f) {
    var sale = 0, sN = 0, cost = 0, cN = 0, inc = 0;
    list.forEach(function (x) {
      var v = f(x); if (!v) return;
      if (v.sale !== null && v.sale !== undefined) { sale += v.sale; sN++; }
      if (v.cost !== null && v.cost !== undefined) { cost += v.cost; cN++; }
      if (v.sale === null || v.sale === undefined || v.cost === null || v.cost === undefined) inc++;
    });
    var s = sN ? _bpRound(sale, 2) : null, c = cN ? _bpRound(cost, 2) : null;
    var p = (s !== null && c !== null) ? _bpRound(s - c, 2) : null;
    return { sale: s, cost: c, profit: p, rate: (p !== null && s > 0) ? _bpRound(p / s * 100, 1) : null, inverted: p !== null && p < 0, incomplete: inc };
  };
  var mat = part(boardCalcs, function (l) { return { sale: l.sale, cost: l.cost }; });
  var pcb = part(boardCalcs.filter(function (l) { return l.pcb && (l.pcb.sale !== null || l.pcb.cost !== null); }), function (l) { return l.pcb; });
  var asm = part(asmCalcs, function (l) { return { sale: l.sale, cost: l.cost }; });
  var add = function (k) { var v = [mat[k], pcb[k], asm[k]].filter(function (x) { return x !== null; }); return v.length ? _bpRound(v.reduce(function (a, b) { return a + b; }, 0), 2) : null; };
  var gs = add('sale'), gc = add('cost'), gp = (gs !== null && gc !== null) ? _bpRound(gs - gc, 2) : null;
  return { mat: mat, pcb: pcb, asm: asm,
           all: { sale: gs, cost: gc, profit: gp, rate: (gp !== null && gs > 0) ? _bpRound(gp / gs * 100, 1) : null, inverted: gp !== null && gp < 0,
                  incomplete: mat.incomplete + pcb.incomplete + asm.incomplete } };
}

/** 機種の組立費の紐づけを保存（その機種の分を丸ごと置き換え） */
function _mcAsmSave(modelCode, raw, idx) {
  var now = nowJST(), user = _bpUser(), rows = [];
  (raw || []).forEach(function (l, i) {
    if (!l || !l.asmId) return;
    var r = idx[String(l.asmId)];
    if (!r) throw new Error('組立費 ' + (i + 1) + '行目: 組立費マスタに見つかりません（再読み込みしてください）');
    var band = AM_BANDS.indexOf(String(l.band)) >= 0 ? String(l.band) : MC_DEFAULT_BAND;
    var q = (l.qty === '' || l.qty == null) ? 1 : Number(l.qty);
    if (!(q > 0) || q > 999) throw new Error('組立費 ' + (i + 1) + '行目: 数量は 1〜999 で入力してください');
    rows.push([_bpId('MA'), modelCode, r.id, r.frame, r.kind, r.item || '組立費', band, q, rows.length + 1, now, user]);
  });
  var sh = _mcSheet(), last = sh.getLastRow();
  var keep = last > 1 ? sh.getRange(2, 1, last - 1, MC_HEADERS.length).getValues().filter(function (r) { return r[0] && String(r[1]) !== modelCode; }) : [];
  if (last > 1) sh.getRange(2, 1, last - 1, MC_HEADERS.length).clearContent();
  var all = keep.concat(rows);
  if (all.length) sh.getRange(2, 1, all.length, MC_HEADERS.length).setValues(all);
  return rows.length;
}
