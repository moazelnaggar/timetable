/* Timetable desk – sharing a view and the start guide. Nothing is sent to any server. */
'use strict';
{
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const PREFIX = 'TTSHARE1.';
const WA_LIMIT = 60000;
const KEY = 'ttdesk.project.v1';
// while a shared view is open, never overwrite the work saved in this browser
const setItem = Storage.prototype.setItem;
Storage.prototype.setItem = function (k, v) { if (window.TT_VIEW && k === KEY) return; return setItem.call(this, k, v); };

async function pack(obj) {
  const gz = new Blob([JSON.stringify(obj)]).stream().pipeThrough(new CompressionStream('gzip'));
  const bytes = new Uint8Array(await new Response(gz).arrayBuffer());
  let bin = ''; for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return PREFIX + btoa(bin);
}
async function unpack(text) {
  const t = String(text || '').replace(/\s+/g, '');
  const i = t.indexOf(PREFIX); if (i < 0) throw new Error('no code');
  const bin = atob(t.slice(i + PREFIX.length)), bytes = new Uint8Array(bin.length);
  for (let k = 0; k < bin.length; k++) bytes[k] = bin.charCodeAt(k);
  const out = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'));
  return JSON.parse(await new Response(out).text());
}

/* ---------- dialog ---------- */
const dlg = document.createElement('dialog'); dlg.id = 'share-dlg'; document.body.appendChild(dlg);
const close = () => dlg.close();
function show(html) { dlg.innerHTML = html; dlg.showModal(); dlg.querySelector('[data-close]')?.addEventListener('click', close); }

async function openShareDialog() {
  const P = TT.P, ids = Object.keys(P.sch);
  if (!ids.length) { TT.flash('Upload a schedule first – there is nothing to share yet.', true); return; }
  const name = localStorage.getItem('ttdesk.myname') || '';
  show(`<h2>Share what I see</h2>
    <p class="h">The other person opens the app, chooses <b>Project → Open shared view</b> and pastes the code (or opens the file). They see this timetable, view and checks. Nothing is uploaded anywhere.</p>
    <label>Your name (shown to them)<input type="text" id="sh-name" value="${esc(name)}"></label>
    <fieldset><legend>What to share</legend>
      <label class="chk"><input type="radio" name="sh-what" value="one" checked> Only the open schedule (“${esc(P.active)}”)</label>
      <label class="chk"><input type="radio" name="sh-what" value="all" ${ids.length < 2 ? 'disabled' : ''}> All ${ids.length} schedules, so they can use Compare too</label>
    </fieldset>
    <p><button class="btn primary" id="sh-make">Make share code</button> <button class="btn" data-close>Cancel</button></p>
    <div id="sh-out"></div>`);
  $('sh-make').onclick = async () => {
    const by = $('sh-name').value.trim(); localStorage.setItem('ttdesk.myname', by);
    const all = dlg.querySelector('[name=sh-what]:checked').value === 'all';
    const keep = all ? ids : [P.active];
    const sch = {}; for (const id of keep) { const S = P.sch[id]; sch[id] = Object.assign({}, S, { rows: [] }); }
    const payload = { kind: 'timetable-share', v: 1, by, at: new Date().toISOString(), view: TT.view(), P: { setup: P.setup, sch, active: P.active, ver: P.ver } };
    $('sh-out').innerHTML = '<p>Making the code…</p>';
    const code = await pack(payload);
    const long = code.length > WA_LIMIT;
    $('sh-out').innerHTML = `<p><b>Ready.</b> ${code.length.toLocaleString()} characters.${long ? ' <span class="warnt">Too long for one WhatsApp message – send the file instead, or share only one schedule.</span>' : ''}</p>
      <p><button class="btn primary" id="sh-copy">Copy code</button> <button class="btn" id="sh-file">Download share file</button> <button class="btn" data-close2>Done</button></p>`;
    $('sh-copy').onclick = async () => { try { await navigator.clipboard.writeText(code); TT.flash('Share code copied. Paste it in an email or a message.'); } catch (_) { TT.flash('Copy did not work here – use Download share file.', true); } };
    $('sh-file').onclick = () => { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([code], { type: 'text/plain' })); a.download = `Timetable share ${new Date().toLocaleDateString('en-CA')}.ttshare`; a.click(); };
    dlg.querySelector('[data-close2]').onclick = close;
  };
}

function openReceiveDialog() {
  show(`<h2>Open shared view</h2>
    <p class="h">Paste the share code you received, or open the share file. Your own saved work is not changed.</p>
    <textarea id="rc-code" rows="5" placeholder="TTSHARE1.…"></textarea>
    <p><label class="btn">Open share file<input type="file" id="rc-file" accept=".ttshare,.txt" hidden></label></p>
    <p><button class="btn primary" id="rc-go">Show it</button> <button class="btn" data-close>Cancel</button></p>`);
  const go = async text => {
    try { const d = await unpack(text); if (d.kind !== 'timetable-share' || !d.P?.sch) throw 0; close(); enterView(d); }
    catch (_) { TT.flash('That is not a share code from this app (it may be cut off – try the file).', true); }
  };
  $('rc-go').onclick = () => go($('rc-code').value);
  $('rc-file').onchange = async e => { const f = e.target.files[0]; if (f) go(await f.text()); };
}

/* ---------- shared view ---------- */
const bar = document.createElement('div'); bar.id = 'share-bar'; bar.hidden = true;
document.querySelector('header').after(bar);
function enterView(d) {
  window.TT_VIEW = { by: d.by, at: d.at };
  TT.P = d.P; TT.setView(d.view); TT.renderAll(); TT.tab(d.view?.tab || 'grid');
  const when = new Date(d.at).toLocaleString('en-GB', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' });
  bar.innerHTML = `<span>Shared by <b>${esc(d.by || 'someone')}</b> – ${esc(when)} – <b>view only</b>: changes here are not saved.</span>
    <button class="btn" id="sv-copy">Make my own copy</button> <button class="btn primary" id="sv-leave">Back to my own work</button>`;
  bar.hidden = false; guide.hidden = true;
  $('sv-leave').onclick = () => location.reload();
  $('sv-copy').onclick = () => {
    const b = $('sv-copy');
    if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = 'Click again – this replaces the work saved in this browser'; return; }
    const old = localStorage.getItem(KEY); if (old) localStorage.setItem('ttdesk.backup.before-copy', old);
    window.TT_VIEW = null; TT.save(); bar.hidden = true; TT.flash('Saved as your own copy. Your previous work is kept as a backup in this browser.');
  };
}
// while viewing, block actions that would mix the shared view with your own files
document.addEventListener('click', e => {
  if (!window.TT_VIEW) return;
  const t = e.target.closest('#up, label:has(#up), label:has(#open-proj), #reset-all, #save-proj, #export');
  if (t) { e.preventDefault(); e.stopPropagation(); TT.flash('You are looking at a shared view. Press “Back to my own work” first.', true); }
}, true);

/* ---------- menu items ---------- */
const menu = document.querySelector('details.more .menu');
const add = (label, fn, first) => { const b = document.createElement('button'); b.textContent = label; b.onclick = fn; first ? menu.prepend(b) : menu.insertBefore(b, $('reset-all')); return b; };
add('Show the start guide', () => { localStorage.removeItem('ttdesk.guide.hidden'); updateGuide(true); });
add('Open shared view', openReceiveDialog, true);
add('Share what I see', openShareDialog, true);

/* ---------- start guide ---------- */
const guide = document.createElement('section'); guide.id = 'guide'; guide.hidden = true;
bar.after(guide);
const STEPS = [
  ['College, days and hours', 'Type your college name, teaching days and hours.', P => !!P.setup.college, () => { TT.tab('setup'); setTimeout(() => $('s-col')?.focus(), 50); }, 'Open setup'],
  ['Plans and level codes', 'Upload your academic plans or type them (for example PD1…PD10).', P => P.setup.plans.length > 0, () => TT.tab('setup'), 'Add plans'],
  ['Data from instructors', 'Download the template, send it to instructors, then upload what they fill in.', P => Object.values(P.setup.restr).some(e => e.type === 'teacher') || Object.keys(P.setup.demand).length > 0, () => { TT.tab('setup'); setTimeout(() => $('t-blank')?.click(), 50); }, 'Download template'],
  ['Upload the schedule', 'Your college schedule or the university system’s report.', P => Object.keys(P.sch).length > 0, () => document.querySelector('#up')?.click(), 'Upload Excel files'],
  ['Review the problems', 'Open Checks and fix the serious ones first.', () => localStorage.getItem('ttdesk.guide.checks') === '1', () => { localStorage.setItem('ttdesk.guide.checks', '1'); TT.tab('checks'); updateGuide(); }, 'Open checks'],
];
function updateGuide(force) {
  if (window.TT_VIEW) { guide.hidden = true; return; }
  const P = TT.P, done = STEPS.map(s => s[2](P)), n = done.filter(Boolean).length;
  if (!force && (localStorage.getItem('ttdesk.guide.hidden') || n === STEPS.length)) { guide.hidden = true; return; }
  const sig = done.join() + n;
  if (guide.dataset.sig === sig && !guide.hidden) return;
  guide.dataset.sig = sig;
  guide.innerHTML = `<div class="g-head"><h2>Get started – ${n} of ${STEPS.length} done</h2>
      <span><button class="linkish" id="g-recv">Got a share code? Open it</button> · <button class="linkish" id="g-hide">Hide this guide</button></span></div>
    <ol class="g-steps">${STEPS.map(([t, d, , , b], i) => `<li class="${done[i] ? 'done' : ''}"><span class="g-n">${done[i] ? '✓' : i + 1}</span><div><b>${t}</b><small>${d}</small></div><button class="small-btn ${done[i] ? '' : 'go'}" data-g="${i}">${done[i] ? 'Open again' : b}</button></li>`).join('')}</ol>`;
  guide.hidden = false;
  guide.querySelectorAll('[data-g]').forEach(b => b.onclick = () => STEPS[+b.dataset.g][3]());
  $('g-hide').onclick = () => { localStorage.setItem('ttdesk.guide.hidden', '1'); guide.hidden = true; };
  $('g-recv').onclick = openReceiveDialog;
}
document.querySelector('#tabs').addEventListener('click', e => { if (e.target.closest('[data-tab=checks]')) { localStorage.setItem('ttdesk.guide.checks', '1'); } });
updateGuide(); setInterval(updateGuide, 1500);
}
