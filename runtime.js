// 獨立網頁用的小型資料層：讀取 data/ 內的檔案，條件改變時重新計算並重畫。
const DEF = { g: 'h2', county: '', sector: '', prog: '', dept: '', km: '', town: '', q: '', sort: '' };
let params = { ...DEF }, cache = {}, queued = false;
const src = {}, failed = {}, calcs = {}, draws = {}, listeners = [];
const dash = {
  colors: ['var(--rm-hue)'],
  params: () => ({ ...params }),
  setParams(o) { Object.assign(params, o); run(); },
  resetParams() { params = { ...DEF }; run(); },
  calc(id, o) { calcs[id] = o; },
  data(id) {
    if (cache[id]) return cache[id];
    let r;
    if (calcs[id]) {
      const inp = calcs[id].inputs.map((x) => dash.data(x)), bad = inp.find((x) => x.status !== 'ok');
      r = bad ? { status: bad.status, data: null } : { status: 'ok', data: calcs[id].fn(...inp.map((x) => x.data)) };
    } else r = src[id] ? { status: 'ok', data: src[id] } : { status: failed[id] ? 'error' : 'loading', data: [] };
    return (cache[id] = r);
  },
  draw(n, f) { if (f) draws[n] = f; document.querySelectorAll('[data-draw="' + n + '"]').forEach((e) => draws[n](e)); },
  onData(f) { listeners.push(f); f(); },
};
function run() {
  cache = {};
  if (queued) return;
  queued = true;
  queueMicrotask(() => { queued = false; listeners.forEach((f) => f()); Object.keys(draws).forEach((n) => dash.draw(n)); });
}
const load = (id, p) => p.then((d) => { src[id] = d; }, () => { failed[id] = true; }).then(run);
// 預設年級：新資料公布後到 7 月看高三，8 月升級後看高二，都是下一屆四技新生。
load('status', d3.json('data/status.json', { cache: 'no-cache' }).then((s) => {
  const t = new Date(), cur = t.getFullYear() - 1911 - (t.getMonth() < 7 ? 1 : 0);
  if (cur === s.year) { if (params.g === DEF.g) params.g = 'h3'; DEF.g = 'h3'; }
  return s;
}));
load('students', d3.csv('data/students.csv', { cache: 'no-cache' }));
load('history', d3.csv('data/history.csv', { cache: 'no-cache' }));
load('schools', d3.csv('data/schools.csv', { cache: 'no-cache' }));
load('towns', d3.json('data/towns.json'));
load('outlines', d3.json('data/outlines.json'));
let w = innerWidth;
addEventListener('resize', () => { if (innerWidth !== w) { w = innerWidth; run(); } });

// 網頁開著時，每小時及切回分頁時檢查一次；資料有更新就重新載入。
let lastCheck = Date.now();
async function refreshIfNew() {
  if (document.hidden || !src.status || Date.now() - lastCheck < 10 * 60e3) return;
  lastCheck = Date.now();
  try {
    const s = await d3.json('data/status.json', { cache: 'no-cache' });
    if (s.year !== src.status.year || s.updated !== src.status.updated) location.reload();
    else if (s.checked !== src.status.checked) { src.status = s; run(); }
  } catch { /* 離線時保留現有畫面 */ }
}
document.addEventListener('visibilitychange', refreshIfNew);
setInterval(refreshIfNew, 60 * 60e3);
