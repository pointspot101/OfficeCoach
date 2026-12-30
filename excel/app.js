import { EXCEL } from './lessons.js';
import { pass as ok, hint, where, eul } from './grade.js';
import * as xl from './excel.js';
import { GUIDES, ICONS, GLYPHS, WEEKS, SAMPLES } from './data.js';

// 매크로 과정은 뺀다. 추가 기능은 매크로를 읽을 수 없고 웹용 엑셀에는 매크로 기능이 없다
const LS = EXCEL.filter(l => l.U !== '매크로'), units = [...new Set(LS.map(l => l.U))];
const COLOR = [['#0a5cff', '#fff'], ['#ffb400', '#111'], ['#007f48', '#fff'], ['#d3201a', '#fff'], ['#111', '#fff']];
const $ = q => document.querySelector(q), app = $('#app');
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
const rich = s => esc(s).replace(/\[((?:[^[\]]|\[[^\]]*\])+)\]/g, (_, x) => `<span class="chip${x.length < 20 ? ' s' : ''}">${x}</span>`).replace(/\n/g, '<br>');

// ---- 저장. 막힌 환경에서는 창이 열려 있는 동안만 기억한다
const KEY = 'officecoach.addin.v1';
let DB = { guide: '', size: 100, hc: false, voice: true, rate: 1, done: {}, last: '' };
try { DB = { ...DB, ...JSON.parse(localStorage.getItem(KEY) || '{}') }; } catch { /* 저장 없음 */ }
const save = () => { try { localStorage.setItem(KEY, JSON.stringify(DB)); } catch { /* 저장 없음 */ } };
const looks = () => { const r = document.documentElement; r.style.fontSize = DB.size + '%'; r.classList.toggle('hc', DB.hc); };
const me = () => GUIDES.find(g => g.id === DB.guide) || GUIDES[0];

// ---- 음성. 컴퓨터에 설치된 한국어 음성만 쓴다. 온라인 음성은 글을 밖으로 보내므로 쓰지 않는다
const koVoice = () => { try { return speechSynthesis.getVoices().find(v => /^ko/i.test(v.lang) && v.localService); } catch { return null; } };
const spoken = s => s.replace(/\[=(?:[^[\]])*\]/g, '화면에 보이는 수식').replace(/Ctrl/g, '컨트롤').replace(/Shift/g, '시프트').replace(/Alt/g, '알트').replace(/Enter/g, '엔터').replace(/Delete/g, '딜리트').replace(/ \+ /g, ' ').replace(/[[\]"“”()]/g, ' ').replace(/▼/g, '화살표 단추');
function hush() { try { speechSynthesis.cancel(); } catch { /* 음성 없음 */ } }
function say(t) {
  hush(); const v = koVoice(); if (!DB.voice || !v || !t) return;
  const u = new SpeechSynthesisUtterance(spoken(t)); u.voice = v; u.lang = v.lang; u.rate = [.75, 1, 1.3][DB.rate]; u.pitch = 1 + me().pitch / 20; speechSynthesis.speak(u);
}

// ---- 상태
let page = 'list', tab = 0, L = 0, step = 0, on = false, log = [], good = '', bad = '', sheet = '', state = null, spot = null, hold = false, busy = false, fails = 0, cheer = 0, typed = '', pos = 0, pose = -1, before = '';
const cur = () => on ? LS[L].S[step] : null;
const typing = s => !s ? '' : s.T ?? (s.K ? [...s.Q.matchAll(/\[((?:[^[\]]|\[[^\]]*\])+)\]/g)].map(m => m[1]).filter(x => !/^[A-I]\d+$/.test(x) && !/^(Ctrl|Alt|F\d)/.test(x)).pop() || '' : '');
const icon = t => { const i = GLYPHS.indexOf(ICONS[t]); return i < 0 ? '' : `<i class="ic" style="background-position:${i % 12 * 100 / 11}% ${Math.floor(i / 12) * 100 / Math.max(1, Math.ceil(GLYPHS.length / 12) - 1)}%"></i>`; };
const btn = (x, t, c = '') => `<button class="b ${c}" data-x="${x}">${t}</button>`;
const face = (g, n = 0) => `<div class="who ${g.id}" style="background-position:${-(g.pose[n] % 8) * 120}px ${-Math.floor(g.pose[n] / 8) * 170}px"></div>`;
const title = t => `<div class="top"><h1>${t}</h1>${btn(page === 'set' || page === 'keys' ? 'back' : 'set', page === 'set' || page === 'keys' ? '닫기' : '설정')}</div>`;
const tabs = () => `<div class="tabs">${['사용법', '서류 양식', '8주 과정'].map((t, i) => `<button class="b${i === tab ? ' on' : ''}" data-tab="${i}" aria-pressed="${i === tab}">${t}</button>`).join('')}</div>`;
const row = l => { const i = LS.indexOf(l), d = DB.done[l.N]; return `<button class="row" data-l="${i}"><i>${i + 1}</i><span>${esc(l.N)}</span><i>${d ? '완료 ' + d.slice(5).replace('-', '/') : ''}</i></button>`; };
const FOOT = '직접 하면 자동으로 확인하고 다음으로 넘어갑니다. 셀 입력은 Enter를 눌러야 확인됩니다. 문서 내용은 이 창 안에서만 확인하며 밖으로 보내지 않습니다.';

function draw() {
  looks(); const g = me(); pose = -1;
  if (page === 'choose') app.innerHTML = `<div class="top"><h1>누구와 배울까요?</h1></div><div class="pad"><div class="cast">${GUIDES.map(x => `<button data-g="${x.id}">${face(x)}<strong>${x.name}</strong><small>${x.intro}</small></button>`).join('')}</div><p class="foot">안내자는 언제든 바꿀 수 있고 진도는 그대로 이어집니다.</p></div>`;
  else if (page === 'set') {
    const pick = (k, h, a) => `<div class="set"><strong>${h}</strong><div>${a.map(([v, t]) => `<button class="b${DB[k] === v ? ' on' : ''}" data-set="${k}" data-v='${JSON.stringify(v)}' aria-pressed="${DB[k] === v}">${t}</button>`).join('')}</div></div>`;
    app.innerHTML = title('설정') + `<div class="pad">${pick('size', '글자 크기', [[100, '100%'], [125, '125%'], [150, '150%'], [200, '200%']])}${pick('hc', '색', [[false, '보통'], [true, '고대비']])}${pick('voice', '음성', [[true, '켜기'], [false, '끄기']])}${koVoice() ? '' : '<p class="foot">이 컴퓨터에 설치된 한국어 음성을 찾지 못해 소리가 나지 않습니다. 글과 그림 안내는 그대로 쓸 수 있습니다.</p>'}${pick('rate', '읽는 속도', [[0, '느리게'], [1, '보통'], [2, '빠르게']])}${pick('guide', '안내자', GUIDES.map(x => [x.id, x.name]))}<div class="tools">${btn('keys', '단축키 모음')}${btn('wipe', '학습 기록 지우기')}</div><p class="foot"><a href="privacy.html" target="_blank" rel="noopener">개인정보처리방침</a> · <a href="terms.html" target="_blank" rel="noopener">이용 약관</a> · <a href="support.html" target="_blank" rel="noopener">도움말과 문의</a><br>판 1.0.0. 정보원, 안보원 캐릭터와 그림 © 2026 Pointspot101. Microsoft와 관련 없는 별도의 추가 기능입니다.</p></div>`;
  } else if (page === 'keys') app.innerHTML = title('단축키 모음') + `<div class="pad"><dl>${KEYS.map(k => `<div><dt>${k[0]}</dt><dd>${k[1]}</dd></div>`).join('')}</dl><p class="foot">웹용 엑셀에서는 브라우저가 먼저 쓰는 키가 있어 일부가 듣지 않을 수 있습니다. 그때는 메뉴를 쓰세요.</p></div>`;
  else if (page === 'list') {
    const list = tab === 2 ? WEEKS.map(w => `<h2>${w.no}주. ${esc(w.title)}</h2>${w.l.map(n => row(LS.find(l => l.N === n))).join('')}<p class="foot">집에서: ${esc(w.home)}</p>`).join('') : units.filter(u => LS.find(l => l.U === u).Form === true === (tab === 1)).map(u => `<h2>${u}</h2>${LS.filter(l => l.U === u).map(row).join('')}`).join('');
    app.innerHTML = title(`${g.name}${eul(g.name, '과', '와')} 엑셀`) + tabs() + `<div class="pad"><div>${list}</div>${tab === 2 ? '<p class="foot">8주 교육과정 가운데 엑셀을 배우는 주만 모았습니다.</p>' : ''}<p class="foot">${FOOT}</p></div>`;
  } else {
    app.innerHTML = title(`${g.name}${eul(g.name, '과', '와')} 엑셀`) + tabs() + `<section id="card"><div class="prog"></div><p class="good" aria-live="polite"></p><p class="say" aria-live="polite"></p><p class="why"></p><p class="bad" role="alert"></p><div class="acts"></div></section><section class="coach"><div id="who" class="who ${g.id}" role="img" aria-label="안내하는 ${g.name}"></div><div class="side"><p id="cap"></p><div class="type"></div><div class="path"></div></div></section><div class="now"><p id="here"></p><div id="goto"></div></div><div class="pad"><div class="tools">${koVoice() ? btn('voice', DB.voice ? '음성 끄기' : '음성 켜기') + (DB.voice ? btn('again', '다시 듣기') : '') : ''}${btn('keys', '단축키 모음')}</div><p class="foot">${FOOT}</p></div>`;
    before = ''; paint();
  }
}
const put = (q, h) => { const e = $(q); if (!e) return; if (e.dataset.h !== h) { e.innerHTML = h; e.dataset.h = h; } e.hidden = h === ''; };
function paint() {
  if (page !== 'lesson') return;
  const l = LS[L], s = cur(), end = on && !s, [c, t] = COLOR[l.Form ? 4 : units.indexOf(l.U) % 4], left = log.filter(x => x === 'X').length;
  $('#card').style.setProperty('--c', c); $('#card').style.setProperty('--t', t);
  put('.prog', l.S.map((_, i) => `<i class="${on && (i < step || log[i] === 'O') ? 'd' : ''}"></i>`).join(''));
  put('.good', on ? esc(good) : ''); put('.bad', rich(bad));
  const q = end ? (left ? `${l.N}을 마쳤습니다. 건너뛴 단계가 ${left}개 있습니다.`.replace(l.N + '을', l.N + eul(l.N, '을', '를')) : `${l.N} 완료!`) : s ? s.Q : l.N;
  const w = end ? l.E : s ? s.W || '' : '시작하면 연습용 새 시트가 생깁니다. 쓰던 시트는 건드리지 않습니다.' + (l.Solo ? ' 혼자 하는 과제라 메뉴 위치는 [힌트 보기]를 눌러야 나옵니다.' : '');
  put('.say', rich(q)); put('.why', rich(w));
  const next = L < LS.length - 1 ? btn('next', '다음 과정', left ? '' : 'm') : '';
  put('.acts', end ? (left ? btn('left', '건너뛴 단계 하기', 'm') : '') + next + (l.Form ? btn('sample', '완성본과 비교') : '') + btn('go', '다시 하기')
    : s ? (s.Manual ? btn('ok', '해 봤어요', 'm') : '') + btn('skip', '건너뛰기') + (step ? btn('prev', '이전') : '') + btn('go', '처음부터') + (hold && !s.Manual ? btn('fwd', '다음', 'm') : '')
      : btn('go', '시작하기', 'm') + (l.Form ? btn('sample', '완성본 먼저 보기') : ''));
  const path = s?.P && !(l.Solo && !showHint) ? s.P.map(x => `<span>${icon(x)}${esc(x)}</span>`).join('→') : '';
  put('.path', path || (s && l.Solo && s.P && !showHint ? btn('hint', '힌트 보기') : ''));
  put('#here', s && state ? `지금 고른 칸: <span class="chip s">${esc(state.sel || '칸이 아닌 곳')}</span>${spot && !hold ? '<br>다음: ' + rich(spot.t) : ''}` : '');
  put('#goto', s && spot?.go && !hold && !(l.Solo && !showHint) ? `<button class="b" data-go="${spot.go}">${spot.go} 칸으로 가기</button>` : '');
  coach(); const key = [L, step, on, bad].join('|'); if (key !== before) { const first = before === ''; before = key; if (!first || on) say(bad || (good && s ? good + ' ' : '') + q); }
}
let showHint = false;
function coach() {
  const s = cur(), g = me(), t = typing(s); if (page !== 'lesson') return;
  const P = g.pose; let n = P[0], c = g.hello;
  if (bad) { n = P[4]; c = g.wrong; } else if (on && !s) { n = P[1]; c = g.end; } else if (Date.now() < cheer) { n = P[2]; c = g.cheer[step % g.cheer.length]; } else if (s) { if (t) { n = P[7]; c = g.type; } else if (s.P && !LS[L].Solo) { n = P[6]; c = g.menu; } else { n = P[5]; c = '하시는 동안 보고 있겠습니다.'; } }
  if (n !== pose) { pose = n; const w = $('#who'); w.style.backgroundPosition = `${-(n % 8) * 120}px ${-Math.floor(n / 8) * 170}px`; w.classList.remove('hop'); void w.offsetWidth; w.classList.add('hop'); }
  put('#cap', esc((t && s.At && c === g.type ? s.At + '에 ' : t && s.K && c === g.type ? s.K + '에 ' : '') + c)); if (t !== typed) { typed = t; pos = 0; } write();
}
function write() { const n = matchMedia('(prefers-reduced-motion:reduce)').matches ? typed.length : Math.min(pos, typed.length); put('.type', typed ? `<u>${esc(typed.slice(0, n))}</u><s>${esc(typed.slice(n))}</s>` : ''); }

// ---- 진행
const fresh = () => { good = bad = ''; hold = false; spot = null; state = null; fails = 0; cheer = 0; showHint = false; };
async function start() {
  busy = true; fresh(); put('.acts', '');
  try { sheet = await xl.begin(LS[L]); step = 0; base = null; on = true; log = LS[L].S.map(() => '.'); DB.last = LS[L].N; save(); }
  catch (e) { on = false; bad = '시작하지 못했습니다. 칸에 입력하는 중이면 Enter나 Esc를 누르고, 문서가 "보기" 모드면 "편집"으로 바꾼 뒤 다시 눌러 주세요. (' + (e?.message || e) + ')'; }
  busy = false; paint(); tick();
}
function move(n) { step = n; base = null; showHint = false; spot = null; const s = cur(); if (!s && on && !log.includes('X')) { const d = new Date(); DB.done[LS[L].N] = [d.getFullYear(), d.getMonth() + 1, d.getDate()].map(x => String(x).padStart(2, '0')).join('-'); save(); } }
function passed() { log[step] = 'O'; good = cur().O || '잘했습니다.'; bad = ''; cheer = Date.now() + 1800; let n = step + 1; if (redo) { n = log.indexOf('X'); if (n < 0) { n = log.length; redo = false; } } move(n); }
let redo = false, base = null; // base: 단계를 시작할 때의 모습. 아직 아무것도 하지 않았으면 틀렸다고 하지 않는다
async function tick() {
  if (!on || busy || document.hidden || page !== 'lesson') return;
  busy = true; const at = L, was = step;
  try {
    const x = await xl.read(sheet, LS[L]); if (!on || at !== L || was !== step) return;
    fails = 0; let s = cur();
    if (x.gone) { on = false; bad = '연습하던 시트가 없습니다. [시작하기]를 눌러 다시 시작해 주세요.'; }
    else if (x.away) { bad = `아래쪽 시트 탭에서 [${sheet}]${eul(sheet, '을', '를')} 눌러 주세요. 연습하던 시트로 돌아갑니다.`; spot = null; }
    else {
      state = x; bad = '';
      if (hold && s && !s.Manual && !ok(s, x)) hold = false;
      while (!hold && (s = cur()) && !s.Manual && ok(s, x)) passed();
      s = cur(); if (s && !s.Manual && !hold) { base ??= x.sig; bad = x.sig === base ? '' : hint(s, x); spot = where(s, x); } else spot = null;
    }
  } catch { if (++fails === 15) bad = '엑셀이 답하지 않습니다. 칸에 입력하는 중이면 Enter를 누르고, 계속되면 이 창을 닫았다가 다시 여세요.'; }
  finally { busy = false; paint(); }
}
const ACT = {
  set: () => { page = 'set'; draw(); }, keys: () => { page = 'keys'; draw(); }, back: () => { page = on || opened ? 'lesson' : 'list'; draw(); tick(); }, go: start, next: () => { L++; tab = LS[L].Form ? 1 : 0; on = false; draw(); return start(); },
  ok: () => { passed(); paint(); }, skip: () => { if (log[step] !== 'O') log[step] = 'X'; let n = step + 1; if (redo) { n = log.indexOf('X', step + 1); if (n < 0) { n = log.length; redo = false; } } good = '이 단계는 건너뛰었습니다.'; bad = ''; hold = false; move(n); paint(); tick(); },
  prev: () => { redo = false; move(step - 1); hold = true; bad = ''; good = '앞 단계로 왔습니다. 다시 해 보거나, 그대로 두려면 [다음]을 누르세요.'.replace(/[[\]]/g, ''); paint(); }, fwd: () => { hold = false; good = ''; log[step] = 'O'; move(step + 1); paint(); tick(); },
  left: () => { redo = true; hold = false; good = '건너뛰었던 단계입니다.'; move(log.indexOf('X')); paint(); tick(); }, hint: () => { showHint = true; paint(); },
  voice: () => { DB.voice = !DB.voice; save(); hush(); draw(); }, again: () => say(bad || (cur() ? cur().Q + ' ' + (cur().W || '') : LS[L].E)),
  wipe: () => { const b = $('[data-x="wipe"]'); if (!b.dataset.sure) { b.dataset.sure = '1'; b.textContent = '한 번 더 누르면 모두 지웁니다'; return; } DB.done = {}; save(); page = 'list'; draw(); },
  sample: async () => { busy = true; try { await xl.sample(SAMPLES[LS[L].N]); if (!on) good = ''; } catch (e) { bad = '완성본을 열지 못했습니다. (' + (e?.message || e) + ')'; } busy = false; paint(); }
};
let opened = false;
app.addEventListener('click', async e => {
  const b = e.target.closest('button'); if (!b) return; const d = b.dataset;
  if (d.g) { DB.guide = d.g; save(); page = 'list'; draw(); }
  else if (d.tab) { tab = +d.tab; page = 'list'; opened = on = false; hush(); draw(); scrollTo(0, 0); }
  else if (d.l) { L = +d.l; on = false; opened = true; page = 'lesson'; fresh(); draw(); scrollTo(0, 0); }
  else if (d.set) { DB[d.set] = JSON.parse(d.v); save(); if (d.set === 'voice') hush(); draw(); $(`[data-set="${d.set}"].on`)?.focus(); }
  else if (d.go) { try { await xl.go(sheet, d.go); } catch { /* 입력하는 중이면 옮기지 않는다 */ } tick(); }
  else if (d.x && !(busy && ['go', 'next', 'sample'].includes(d.x))) await ACT[d.x]();
});
const KEYS = [['Ctrl + Z / Y', '되돌리기 / 다시 하기'], ['Ctrl + C / X / V', '복사 / 잘라내기 / 붙여넣기'], ['Ctrl + 방향키', '데이터 끝으로 이동'], ['Ctrl + Shift + 방향키', '끝까지 선택'], ['Ctrl + Home', '첫 칸으로'], ['Ctrl + A', '전체 선택'], ['F2', '셀 내용 고치기'], ['F4', '셀 고정 $ (수식 입력 중)'], ['Ctrl + D', '아래로 채우기'], ['Alt + =', '자동 합계'], ['Ctrl + ;', '오늘 날짜'], ['Alt + Enter', '칸 안에서 줄 바꿈'], ['Ctrl + B', '굵게'], ['Ctrl + 1', '셀 서식'], ['Ctrl + Shift + 1', '천 단위 쉼표'], ['Ctrl + Shift + 5', '백분율'], ['Ctrl + Shift + 7', '바깥쪽 테두리'], ['Ctrl + Shift + L', '필터 켜기, 끄기'], ['Ctrl + F / H', '찾기 / 바꾸기'], ['Ctrl + P', '인쇄']];

function message(h, t) { looks(); app.innerHTML = `<div class="doc"><h1>${h}</h1><p>${t}</p><p><a href="support.html">설치 방법과 도움말</a></p></div>`; }
if (typeof Office === 'undefined') message('연결하지 못했습니다', '인터넷 연결을 확인하고 이 창을 다시 열어 주세요.');
else Office.onReady(i => {
  if (i.host !== Office.HostType.Excel) return message('정보원·안보원의 문서 교실', '이 페이지는 엑셀 안에서 추가 기능으로 열어야 합니다.');
  if (!Office.context.requirements.isSetSupported('ExcelApi', '1.13')) return message('이 버전에서는 쓸 수 없습니다', '웹용 엑셀, Microsoft 365, 또는 엑셀 2021 이상에서 열어 주세요.');
  try { speechSynthesis.onvoiceschanged = () => { if (page === 'lesson') draw(); }; } catch { /* 음성 없음 */ }
  const k = LS.findIndex(l => l.N === DB.last); if (k >= 0) tab = LS[k].Form ? 1 : 0;
  page = DB.guide ? 'list' : 'choose'; draw(); setInterval(tick, window.OC_TICK || 1000); setInterval(() => { if (page === 'lesson') { if (typed) { pos = pos > typed.length + 18 ? 0 : pos + 1; if (pos <= typed.length) write(); } } }, 140); setInterval(coach, 600);
});
