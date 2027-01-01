const $ = id => document.getElementById(id);
const load = (k, d) => { try { return JSON.parse(localStorage.getItem(k)) || d; } catch { return d; } };
let data = load('habits', { habits: {}, checks: {} });
let cfg = load('habitsCfg', { url: '', key: '' });
let timer, busy = false;

const save = () => localStorage.setItem('habits', JSON.stringify(data));
const ymd = d => [d.getFullYear(), d.getMonth() + 1, d.getDate()].map(n => String(n).padStart(2, '0')).join('-');
const daysAgo = n => { const d = new Date(); d.setHours(12, 0, 0, 0); d.setDate(d.getDate() - n); return d; };
const done = (id, n) => !!data.checks[id + '|' + ymd(daysAgo(n))]?.done;

function streak(id) {
  let n = done(id, 0) ? 0 : 1, count = 0;
  while (done(id, n)) { count++; n++; }
  return count;
}

function el(tag, props = {}, ...kids) {
  const e = Object.assign(document.createElement(tag), props);
  e.append(...kids);
  return e;
}

function render() {
  const days = [6, 5, 4, 3, 2, 1, 0];
  const head = el('div', { className: 'row head' }, el('span', { className: 'name' }),
    ...days.map(n => el('span', {}, daysAgo(n).toLocaleDateString(undefined, { weekday: 'short', day: 'numeric' }))));
  const rows = Object.entries(data.habits).filter(([, h]) => !h.deleted).map(([id, h]) => {
    const name = el('button', { textContent: h.name, onclick: () => edit(id) });
    const dots = days.map(n => {
      const b = el('button', { className: 'dot', onclick: () => toggle(id, n) });
      b.setAttribute('aria-pressed', done(id, n));
      b.setAttribute('aria-label', h.name + ', ' + ymd(daysAgo(n)));
      return b;
    });
    return el('div', { className: 'row' }, el('div', { className: 'name' }, name, el('small', {}, 'Streak: ' + streak(id))), ...dots);
  });
  $('grid').replaceChildren(head, ...(rows.length ? rows : [el('div', { className: 'row' }, el('div', { className: 'name' }, 'Add your first habit below.'))]));
}

function changed() { save(); render(); clearTimeout(timer); timer = setTimeout(sync, 800); }

function toggle(id, n) {
  data.checks[id + '|' + ymd(daysAgo(n))] = { done: !done(id, n), t: Date.now() };
  changed();
}

function edit(id) {
  const h = data.habits[id];
  const name = prompt('Rename the habit, or clear the box to delete it.', h.name);
  if (name === null) return;
  data.habits[id] = { name: name.trim() || h.name, deleted: !name.trim(), t: Date.now() };
  changed();
}

// Newest change wins, item by item
function merge(remote) {
  for (const part of ['habits', 'checks'])
    for (const [k, v] of Object.entries(remote[part] || {}))
      if (!data[part][k] || v.t > data[part][k].t) data[part][k] = v;
}

async function sync() {
  if (!cfg.url || !cfg.key) return;
  if (busy) { clearTimeout(timer); timer = setTimeout(sync, 1000); return; }
  busy = true;
  $('status').textContent = 'Syncing…';
  try {
    // text/plain avoids a CORS preflight, which Apps Script cannot answer
    const res = await fetch(cfg.url, { method: 'POST', headers: { 'Content-Type': 'text/plain' }, body: JSON.stringify({ key: cfg.key, data }) });
    const out = await res.json();
    if (out.error) throw new Error(out.error);
    merge(out.data); save(); render();
    $('status').textContent = 'Synced at ' + new Date().toLocaleTimeString();
  } catch (e) {
    $('status').textContent = 'Not synced (' + e.message + '). Changes are saved on this device.';
  }
  busy = false;
}

$('add').onsubmit = e => {
  e.preventDefault();
  const name = $('new').value.trim();
  if (!name) return;
  data.habits[Date.now().toString(36) + Math.random().toString(36).slice(2, 6)] = { name, deleted: false, t: Date.now() };
  $('new').value = '';
  changed();
};
$('url').value = cfg.url; $('key').value = cfg.key;
$('cfg').onsubmit = e => {
  e.preventDefault();
  cfg = { url: $('url').value.trim(), key: $('key').value };
  localStorage.setItem('habitsCfg', JSON.stringify(cfg));
  sync();
};
document.addEventListener('visibilitychange', () => { if (!document.hidden) { render(); sync(); } });
window.addEventListener('online', sync);
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js');
render(); sync();
