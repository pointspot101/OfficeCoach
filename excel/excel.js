// @ts-check
/// <reference types="office-js" />
// 엑셀과 연결하는 부분. 연습은 항상 새 시트에서 하고, 다른 시트의 내용은 읽지도 쓰지도 않는다
import { cellsOf } from './grade.js';
const COLS = 'ABCDEFGHI', NR = 20;
const plain = (/** @type {string} */ a) => a.replace(/'(?:[^']|'')*'!|[^,!]*!/g, '').replace(/\$/g, '');

/** 과정의 처음 표를 새 시트에 넣고 시트 이름을 돌려준다 @param {any} l */
export async function begin(l) {
  return Excel.run(async ctx => {
    const list = ctx.workbook.worksheets; list.load('items/name'); await ctx.sync();
    const used = new Set(list.items.map(s => s.name.toLowerCase())), base = ('연습 ' + l.N.replace(/[\\/?*[\]:]/g, '')).slice(0, 26);
    let name = base; for (let n = 2; used.has(name.toLowerCase()); n++) name = `${base} (${n})`;
    const ws = list.add(name), rows = (l.D || '').split('\n').map((/** @type {string} */ r) => r.split('|').map(x => x.trim())), w = Math.max(...rows.map((/** @type {any[]} */ r) => r.length));
    // 2024-015 같은 번호가 날짜로 바뀌지 않게 글자로 둔다
    rows.forEach((/** @type {string[]} */ r, /** @type {number} */ i) => r.forEach((t, j) => { if (/^\d{4}-\d{3}$/.test(t)) ws.getRange(COLS[j] + (i + 1)).numberFormat = [['@']]; }));
    const r = ws.getRange('A1').getResizedRange(rows.length - 1, w - 1);
    r.values = rows.map((/** @type {string[]} */ x) => Array.from({ length: w }, (_, i) => { const v = x[i] ?? ''; return v !== '' && !isNaN(+v) ? +v : v; }));
    r.format.columnWidth = 82; ws.activate(); ws.getRange('A1').select();
    await ctx.sync(); return name;
  });
}

/** 연습 시트의 상태. 시트가 없으면 gone, 다른 시트를 보고 있으면 away @param {string} sheet @param {any} l */
export async function read(sheet, l) {
  try { return await look(sheet, l, true); }
  // 차트나 도형을 고른 동안에는 고른 칸을 물을 수 없다. 그때는 빼고 읽는다
  catch { return look(sheet, l, false); }
}
/** @param {string} sheet @param {any} l @param {boolean} withSel @returns {Promise<any>} */
async function look(sheet, l, withSel) {
  return Excel.run(async ctx => {
    const ws = ctx.workbook.worksheets.getItemOrNullObject(sheet), act = ctx.workbook.worksheets.getActiveWorksheet();
    ws.load('name'); act.load('name'); await ctx.sync();
    if (ws.isNullObject) return { gone: true };
    if (act.name !== sheet) return { away: true };
    const need = (/** @type {string} */ n) => l.S.some((/** @type {any} */ s) => (s.A || '').split(' ; ').some((/** @type {string} */ x) => x.startsWith(n)));
    const r = ws.getRange(`A1:${COLS[COLS.length - 1]}${NR}`), sel = withSel ? ctx.workbook.getSelectedRanges() : null;
    r.load('values,formulas,numberFormat'); sel?.load('address'); ws.autoFilter.load('enabled'); ws.charts.load('items/chartType');
    const props = r.getCellProperties({ format: { font: { bold: true, size: true }, fill: { color: true }, borders: { style: true }, horizontalAlignment: true } });
    const hid = need('show') || need('filter') ? Array.from({ length: NR }, (_, i) => { const x = ws.getRange(`${i + 1}:${i + 1}`); x.load('rowHidden'); return x; }) : [];
    const merge = r.getMergedAreasOrNullObject(), ice = ws.freezePanes.getLocationOrNullObject(); merge.load('address'); ice.load('rowIndex,rowCount,columnCount');
    const lists = [...new Set(l.S.flatMap((/** @type {any} */ s) => (s.A || '').split(' ; ').filter((/** @type {string} */ x) => x.startsWith('dv ')).map((/** @type {string} */ x) => x.split(' ')[1])))].map(a => { const v = ws.getRange(/** @type {string} */ (a)).dataValidation; v.load('type,rule'); return { a, v }; });
    const cf = need('cond') ? ws.getRange().conditionalFormats : null; cf?.load('items/type');
    await ctx.sync();
    const rules = (cf?.items || []).map(c => {
      const at = c.getRanges(), t = c.textComparisonOrNullObject, v = c.cellValueOrNullObject, u = c.customOrNullObject;
      at.load('address'); t.load('rule'); v.load('rule'); u.load('rule/formula'); return { at, t, v, u };
    });
    const ch = ws.charts.items.map(c => { c.series.load('items/name'); return c; });
    if (rules.length || ch.length) await ctx.sync();
    const src = Office.context.requirements.isSetSupported('ExcelApi', '1.15');
    const lines = need('chart') ? ch.map(c => c.series.items.map(s => ({ name: s.name, v: src ? s.getDimensionDataSourceString('Values') : s.getDimensionValues('Values'), c: src ? s.getDimensionDataSourceString('Categories') : s.getDimensionValues('Categories') }))) : [];
    if (lines.length) await ctx.sync();

    const at = (/** @type {string} */ a) => [+a.slice(1) - 1, COLS.indexOf(a[0])], g = (/** @type {any[][]} */ m, /** @type {string} */ a) => { const [y, x] = at(a); return m[y]?.[x]; };
    const fmt = (/** @type {string} */ a) => g(props.value, a)?.format, edge = (/** @type {string} */ a, /** @type {string} */ k) => { const b = /** @type {any} */ (fmt(a)?.borders)?.[k]?.style; return !!b && b !== 'None'; };
    // 이웃한 두 칸은 선 하나를 나눠 쓴다
    const near = (/** @type {string} */ a, /** @type {string} */ k) => { const [y, x] = at(a), [dy, dx, o] = /** @type {any} */ ({ top: [-1, 0, 'bottom'], bottom: [1, 0, 'top'], left: [0, -1, 'right'], right: [0, 1, 'left'] })[k], n = COLS[x + dx]; return n && y + dy >= 0 && y + dy < NR ? edge(n + (y + dy + 1), o) : false; };
    const covers = (/** @type {string} */ area, /** @type {string} */ want) => { const h = area.split(',').map(plain); return cellsOf(want).every(w => h.some(p => { const m = /^([A-Z]+)?(\d+)?(?::([A-Z]+)?(\d+)?)?$/.exec(p.trim()); if (!m) return false; const c = COLS.indexOf(w[0]), y = +w.slice(1), n = (/** @type {string} */ s) => s.length > 1 ? 99 : COLS.indexOf(s) < 0 ? 99 : COLS.indexOf(s); const c1 = m[1] ? n(m[1]) : 0, c2 = m[3] ? n(m[3]) : m[1] && !m[3] ? c1 : 99, r1 = m[2] ? +m[2] : 1, r2 = m[4] ? +m[4] : m[2] && !p.includes(':') ? r1 : 1e7; return c >= c1 && c <= c2 && y >= r1 && y <= r2; })); };
    const strip = (/** @type {any} */ f) => String(f ?? '').replace(/^=/, '').replace(/^"|"$/g, '');
    const v = (/** @type {string} */ a) => { const x = g(r.values, a) ?? ''; return typeof x === 'boolean' ? String(x).toUpperCase() : x; };
    return {
      // 안내를 띄울지 정할 때 쓰는 지금 모습. 고른 칸은 넣지 않는다
      sig: JSON.stringify([r.formulas, r.numberFormat, props.value, merge.isNullObject ? '' : merge.address, rules.map(c => c.at.address), lists.map(x => x.v.rule), ch.map(c => c.chartType), ice.isNullObject ? 0 : [ice.rowCount, ice.columnCount]]),
      v, f: (/** @type {string} */ a) => String(g(r.formulas, a) ?? '').replace(/\s/g, ''), nf: (/** @type {string} */ a) => String(g(r.numberFormat, a) ?? ''),
      bold: (/** @type {string} */ a) => fmt(a)?.font?.bold === true, size: (/** @type {string} */ a) => fmt(a)?.font?.size ?? 0,
      fill: (/** @type {string} */ a) => { const c = fmt(a)?.fill?.color; return !!c && c.toUpperCase() !== '#FFFFFF'; },
      center: (/** @type {string} */ a) => fmt(a)?.horizontalAlignment === 'Center', line: (/** @type {string} */ a, /** @type {string} */ k) => edge(a, k) || near(a, k),
      merged: (/** @type {string} */ a) => !merge.isNullObject && merge.address.split(',').some(x => plain(x).trim() === a),
      freeze: !ice.isNullObject, freezeTop: !ice.isNullObject && ice.rowIndex === 0 && ice.rowCount === 1 && ice.columnCount > 1000,
      sel: sel ? sel.address.split(',').map(plain).join(',') : '', filter: ws.autoFilter.enabled === true, hidden: (/** @type {number} */ n) => hid[n - 1]?.rowHidden === true,
      dv: lists.some(x => x.v.type === 'List') ? 'List' : '', dvList: (/** @type {string} */ a) => { const x = lists.find(q => q.a === a); return x && x.v.type === 'List' ? String(x.v.rule?.list?.source ?? '') : null; },
      cond: rules.length > 0, condOn: (/** @type {string} */ a, /** @type {string} */ text) => rules.some(c => covers(c.at.address, a) && (
        !c.t.isNullObject && c.t.rule.operator !== 'NotContains' && strip(c.t.rule.text) === text || !c.v.isNullObject && c.v.rule.operator === 'EqualTo' && strip(c.v.rule.formula1) === text
        || !c.u.isNullObject && String(c.u.rule.formula).includes(`"${text}"`) && String(c.u.rule.formula).includes(a[0]))),
      charts: ch.map(c => String(c.chartType)),
      chartOn: (/** @type {string} */ range) => lines.some(ss => {
        const cs = cellsOf(range), want = cs.slice(1), names = new Set(ss.map(s => String(s.name))), have = new Set();
        if (src) ss.forEach(s => [s.v.value, s.c.value].forEach(q => String(q).split(',').forEach(p => { const m = /(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)\)?$/.exec(p.trim()); if (m) cellsOf(m[1].replace(/\$/g, '')).forEach(x => have.add(x)); })));
        else { const all = new Set(ss.flatMap(s => [.../** @type {any[]} */ (/** @type {any} */ (s.v).value), .../** @type {any[]} */ (/** @type {any} */ (s.c).value)]).map(String)); want.forEach(x => { if (all.has(String(v(x)))) have.add(x); }); if (all.size > want.length) return false; }
        have.delete(cs[0]); return ss.length > 0 && [...have].every(x => want.includes(x)) && want.every(x => have.has(x) || names.has(String(v(x))));
      }),
      macroButton: false
    };
  });
}
/** @param {string} sheet @param {string} a */
export const go = (sheet, a) => Excel.run(async ctx => { const ws = ctx.workbook.worksheets.getItem(sheet); ws.activate(); ws.getRange(a).select(); await ctx.sync(); });
/** 완성본을 지금 통합 문서의 맨 뒤 시트로 넣는다 @param {string} url */
export async function sample(url) {
  const res = await fetch(url); if (!res.ok) throw new Error('완성본 파일을 받지 못했습니다.');
  const b = new Uint8Array(await res.arrayBuffer()); let s = ''; for (let i = 0; i < b.length; i += 8192) s += String.fromCharCode(...b.subarray(i, i + 8192));
  return Excel.run(async ctx => { const ids = ctx.workbook.insertWorksheetsFromBase64(btoa(s), { positionType: 'End' }); await ctx.sync(); const ws = ctx.workbook.worksheets.getItem(ids.value[0]); ws.activate(); await ctx.sync(); });
}
