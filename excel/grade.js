// 채점. 결과 숫자만 보지 않고, 요구한 함수, 참조 범위, 규칙, 위치가 맞는지 본다 (데스크톱판 Core.cs, Grade.cs 와 같은 규칙)
export const L = (...a) => a;
export const Rows = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => a + i);
export const Rx = (re, s) => new RegExp(re).test(s ?? '');
export const Near = (a, b) => typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) < 1e-6;
// 오늘 날짜의 엑셀 일련번호
export const today = () => { const n = new Date(); return Math.round(Date.UTC(n.getFullYear(), n.getMonth(), n.getDate()) / 864e5) + 25569; };
export const IsToday = v => typeof v === 'number' && Math.abs(Math.floor(v) - today()) <= 1;
// 수식으로 구했고 값이 맞는지
export const Fx = (d, a, v, re) => d.f(a).startsWith('=') && (typeof v === 'number' ? Near(d.v(a), v) : d.v(a) === v) && (!re || Rx(re, d.f(a)));
// 마지막 글자의 받침에 따라 조사를 고른다
export const eul = (w, a, b) => {
  const c = (String(w).match(/[\p{L}\p{N}]/gu) || ['']).pop();
  return (c >= '가' && c <= '힣' ? (c.charCodeAt(0) - 0xac00) % 28 !== 0 : c !== '' && '013678LMNRlmnr'.includes(c)) ? a : b;
};

const col = s => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const a1 = (c, r) => { let s = ''; while (c > 0) { s = String.fromCharCode(65 + (c - 1) % 26) + s; c = Math.floor((c - 1) / 26); } return s + r; };
const at = a => { const m = /([A-Z]+)(\d+)/.exec(a); return [col(m[1]), +m[2]]; };
export function cellsOf(range) {
  const p = range.split(':'), [c1, r1] = at(p[0]), [c2, r2] = at(p[p.length - 1]), out = [];
  for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) out.push(a1(c, r));
  return out;
}
const bare = f => f.toUpperCase().replaceAll('_XLFN.', '').replaceAll(' ', '').replace(/"[^"]*"/g, '""');
const REF = /(?<![A-Z0-9_.])\$?([A-Z]{1,2})\$?(\d{1,5})(?::\$?([A-Z]{1,2})\$?(\d{1,5}))?(?![A-Z0-9(_])/g;
const COLS = /(?<![A-Z0-9_.])\$?([A-Z]{1,2}):\$?([A-Z]{1,2})(?![A-Z0-9])/g;
const refs = f => new Set([...bare(f).matchAll(REF)].flatMap(m => cellsOf(m[1] + m[2] + (m[3] ? ':' + m[3] + m[4] : ''))));
const funs = f => [...new Set([...bare(f).matchAll(/([A-Z][A-Z0-9.]*)\(/g)].map(m => m[1]))];
const lits = f => [...bare(f).replace(REF, '@').matchAll(/(?<![A-Z$0-9.])\d+(?:\.\d+)?%?(?![A-Z0-9:.])/g)].map(m => m[0].endsWith('%') ? parseFloat(m[0]) / 100 : +m[0]);
// 채우기 핸들로 끌었을 때처럼 참조를 옮긴다
export const shift = (f, dc, dr) => f.split(/("[^"]*")/).map((p, i) => i % 2 ? p : p.replace(/(\$?)([A-Z])(\$?)(\d+)(?![\d(])/g, (_, a, c, b, r) => a + (a ? c : String.fromCharCode(c.charCodeAt(0) + dc)) + b + (b ? r : +r + dr))).join('');
function span(list) {
  const c = list.map(at); if (c.length === 1) return a1(...c[0]);
  const x = c.map(k => k[0]), y = c.map(k => k[1]), x1 = Math.min(...x), x2 = Math.max(...x), y1 = Math.min(...y), y2 = Math.max(...y);
  return (x2 - x1 + 1) * (y2 - y1 + 1) === c.length ? a1(x1, y1) + '부터 ' + a1(x2, y2) : list.join(', ');
}
// 수식이 맞으면 null, 빈 칸이면 빈 글, 아니면 어디를 다시 봐야 하는지
export function formula(cell, f, v, want) {
  if (f === '') return '';
  if (!f.startsWith('=')) return /^\(*([A-Z]+\(|[A-Z]\d+[-*+/&])/i.test(f) ? `[${cell}]의 수식은 맨 앞에 = 가 있어야 합니다.` : `[${cell}]에 계산 결과를 직접 넣으셨어요. = 로 시작하는 수식으로 바꿔 주세요. 그래야 원래 숫자가 바뀔 때 함께 바뀝니다.`;
  const have = refs(f), need = [...refs(want)], miss = funs(want).filter(x => !funs(f).includes(x));
  if (have.size === 0 && need.length) return `[${cell}]의 수식에 칸 주소가 없습니다. 숫자 대신 [${span(need)}]${eul(span(need), '을', '를')} 넣어 주세요.`;
  if (miss.length) return `[${cell}]에 [${miss[0]}] 함수를 써 주세요. 답이 같아도 이 과정에서는 이 함수를 연습합니다.`;
  for (const m of bare(f).matchAll(COLS)) if (funs(want).some(x => x === 'VLOOKUP' || x.endsWith('IF'))) for (const n of need) { const c = at(n)[0]; if (c >= col(m[1]) && c <= col(m[2])) have.add(n); }
  const no = need.find(x => !have.has(x)); if (no) return `[${cell}]의 수식에서 [${no}]${eul(no, '이', '가')} 빠졌습니다. 필요한 칸은 [${span(need)}]입니다.` + (want.includes('$') ? ' 움직이면 안 되는 칸에는 $를 붙이세요.' : '');
  const over = [...have].find(x => !need.includes(x)); if (over) return `[${cell}]의 수식에 필요 없는 [${over}]까지 들어갔습니다. 필요한 칸은 [${span(need)}]입니다.`;
  if (typeof v === 'number' && lits(f).some(x => Math.abs(x - v) < 1e-9 && Math.abs(x) > 1) && !lits(want).some(x => Math.abs(x - v) < 1e-9)) return `[${cell}]의 수식에 계산 결과 숫자가 그대로 들어 있습니다. 칸 주소로만 계산해 주세요.`;
  return null;
}
const parts = a => (a || '').split(' ; ').map(x => x.trim()).filter(Boolean);
const assign = op => { const i = op.indexOf(':='); return i > 0 ? [cellsOf(op.slice(0, i).trim()), op.slice(i + 2).trim()] : null; };
const moved = (cs, c, val) => { const [x, y] = at(c), [x0, y0] = at(cs[0]); return shift(val, x - x0, y - y0); };
const clean = s => s.replace(/[\s"]/g, '').replaceAll(';', ',');
// 한 단계 전체를 본다. null 이면 맞음, 빈 글이면 아직 하지 않은 것
export function check(d, answer) {
  for (const op of parts(answer)) {
    const set = assign(op);
    if (set) {
      const [cs, val] = set; if (!val.startsWith('=')) continue;
      for (const c of cs) { const w = moved(cs, c, val), why = formula(c, d.f(c), d.v(c), w); if (why === '') return stray(d, c, w); if (why !== null) return why; }
      continue;
    }
    const [n, r = '', ...z] = op.split(' '), rest = z.join(' '), to = r.replaceAll(':', ']부터 ['), full = c => String(d.v(c)) !== '';
    if (n === 'cond' && !d.condOn(r, rest)) return d.cond ? `규칙이 다른 칸이나 다른 글자에 걸려 있습니다. [${to}]까지 선택하고 "${rest}"${eul(rest, '을', '를')} 넣어 주세요. 조건부 서식의 규칙 관리에서 범위를 볼 수 있습니다.` : '';
    if (n === 'dv') { const l = d.dvList(r); if (!l || clean(l) !== clean(rest)) return l ? `목록의 항목이 다릅니다. [${to}]까지 선택하고 원본 칸에 "${rest}"${eul(rest, '을', '를')} 넣어 주세요.` : ''; }
    if (n === 'freeze' && !d.freezeTop) return d.freeze ? '다른 곳이 고정됐습니다. 틀 고정 취소를 누른 뒤 [첫 행 고정]을 골라 주세요.' : '';
    if (n === 'chart' && !d.chartOn(r)) return d.charts.length ? `차트가 다른 칸으로 만들어졌습니다. 차트를 지우고 [${to}]까지 선택한 뒤 다시 넣어 주세요.` : '';
    let c;
    if (n === 'bold' && (c = cellsOf(r).find(x => !d.bold(x) && full(x)))) return `[${c}]${eul(c, '이', '가')} 아직 굵지 않습니다. [${to}]까지 선택해 주세요.`;
    if (n === 'fill' && (c = cellsOf(r).find(x => !d.fill(x)))) return `[${c}]에 아직 채우기 색이 없습니다. [${to}]까지 선택해 주세요.`;
    if (n === 'center' && (c = cellsOf(r).find(x => !d.center(x) && full(x)))) return `[${c}]${eul(c, '이', '가')} 아직 가운데가 아닙니다.`;
    if (n === 'grid' && (c = cellsOf(r).find(x => !d.line(x, 'bottom') && !d.line(x, 'right') && full(x)))) return `[${c}]에 테두리가 빠졌습니다. [${to}]까지 선택하고 모든 테두리를 넣어 주세요.`;
    const kind = rest.includes('%') ? '%' : rest.includes('#,##0') ? '#,##0' : '';
    if (n === 'nf' && kind && (c = cellsOf(r).find(x => typeof d.v(x) === 'number' && !d.nf(x).includes(kind)))) return `[${c}]의 표시 형식이 아직 바뀌지 않았습니다. [${to}]까지 선택해 주세요.`;
  }
  return null;
}
// 칸 주소와 함수는 맞는데 숫자나 계산 기호가 보기와 다른 것
function unlike(cell, f, want) {
  if (!f.startsWith('=') || formula(cell, f, '', want) !== null) return null;
  const a = lits(f), no = lits(want).filter(x => { const i = a.indexOf(x); if (i >= 0) a.splice(i, 1); return i < 0; });
  if (no.length) return `[${cell}]의 수식에서 [${no[0]}]${eul(no[0], '이', '가')} 빠졌거나 다릅니다. 보기의 수식과 한 글자씩 견주어 보세요.`;
  const ops = x => [...bare(x.replace(/^=\+/, '='))].filter(c => '+-*/'.includes(c)).sort().join('');
  return ops(f) !== ops(want) ? `[${cell}]의 수식에서 계산 기호 + - * / 가 보기와 다릅니다. 한 글자씩 견주어 보세요.` : null;
}
// 이미 쓴 수식 가운데 틀린 첫 칸과 까닭
export function wrong(d, answer) {
  for (const op of parts(answer)) {
    const set = assign(op); if (!set || !set[1].startsWith('=')) continue;
    for (const c of set[0]) { const f = d.f(c); if (f === '') continue; const w = moved(set[0], c, set[1]), v = d.v(c); if (typeof v === 'string' && /^#(NAME|REF|DIV|VALUE|NUM|NULL|N\/A|SPILL|CALC)/.test(v)) return [c, `[${c}]에 ${v} 오류가 났습니다. 함수 이름, 괄호, 쉼표, 큰따옴표를 확인하세요.`]; const why = formula(c, f, v, w) || unlike(c, f, w); if (why) return [c, why]; }
  }
  return null;
}
// 맞는 수식이 엉뚱한 칸에 들어갔는지 방금 쓰던 칸 둘레에서 찾는다
function stray(d, cell, want) {
  if (!/^[A-Z]+\d+$/.test(d.sel)) return '';
  const [c, r] = at(d.sel);
  for (const a of [a1(c, r), r > 1 ? a1(c, r - 1) : '', c > 1 ? a1(c - 1, r) : '']) if (a && a !== cell && d.f(a).startsWith('=') && formula(a, d.f(a), d.v(a), want) === null) return `수식은 맞는데 [${a}]에 들어갔습니다. 그 칸은 지우고 [${cell}]에 넣어 주세요.`;
  return '';
}
export const pass = (s, d) => !!s.C(d) && check(d, s.A) === null;
export const hint = (s, d) => { const h = check(d, s.A); if (h) return h; const w = wrong(d, s.A); return w ? w[1] : ''; };

// 지금 손이 가야 할 칸. go 는 [그 칸으로 가기]를 눌러도 되는 경우(그 단계가 칸 고르기 연습이 아닐 때)
const has = (now, want) => now === want || /^[A-Z]+\d+(:[A-Z]+\d+)?$/.test(now) && (h => cellsOf(want).every(x => h.has(x)))(new Set(cellsOf(now)));
const same = (v, val) => val !== '' && !isNaN(+val) ? Near(v, +val) : /^\d+[-:]|%$/.test(val) ? typeof v === 'number' : String(v).replace(/\s/g, '') === val.replace(/\s/g, '');
export function where(s, d) {
  const keys = /\[(Ctrl|Alt|F5)/.test(s.Q);
  for (const op of parts(s.A)) {
    const set = assign(op), path = s.P && !s.P[0].startsWith('또는 ');
    if (set && !path) {
      const [cs, val] = set, fx = val.startsWith('='), end = cs[cs.length - 1]; let i = cs.findIndex(c => fx ? !d.f(c).startsWith('=') : !same(d.v(c), val));
      if (fx) { const w = wrong(d, op); if (w) return d.sel === w[0] ? { t: `[${w[0]}]의 수식을 다시 입력하고 Enter를 누르세요.` } : { t: `[${w[0]}] 칸의 수식을 고쳐야 합니다.`, go: w[0] }; }
      if (i < 0) continue;
      if (keys && cs.length > 1) return has(d.sel, cs[0] + ':' + end) ? null : { t: `[${cs[0]}]부터 [${end}]까지 끌어서 선택하세요.` };
      if (i > 0) return { t: `[${cs[i - 1]}] 오른쪽 아래의 작은 네모를 [${end}]까지 끌어 주세요.`, go: d.sel === cs[i - 1] ? '' : cs[i - 1] };
      return d.sel === cs[0] ? { t: `지금 고른 [${cs[0]}]에 입력하고 Enter를 누르세요.` } : { t: `[${cs[0]}] 칸을 누르세요.`, go: cs[0] };
    }
    const m = /^(bold|fill|center|nf|grid|outer|merge|size|cond|dv|chart|clear|sel|today) ([A-Z]+\d+(?::[A-Z]+\d+)?)/.exec(op);
    if (!m || m[1] === 'sel' && keys) return null;
    if (has(d.sel, m[2])) return m[1] === 'today' ? { t: '[Ctrl + ;]을 누르고 Enter를 누르세요. 안 되면 오늘 날짜를 직접 입력해도 됩니다.' } : null;
    return m[2].includes(':') ? { t: `[${m[2].replace(':', ']부터 [')}]까지 끌어서 선택하세요.` } : { t: `[${m[2]}] 칸을 누르세요.`, go: m[1] === 'sel' ? '' : m[2] };
  }
  return null;
}
