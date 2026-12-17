// Friday Dev Call: shared agenda page. Open items and past weeks are saved in this Sheet.
// Deploy: Deploy > New deployment > Web app; Execute as: Me; Who has access: Anyone within Blossom.
const SHEET_ID = '12z-SBswCjT-Li9wrE3IBuldHctgCVBk8EknkYTjbXtM';

function doGet() {
  return HtmlService.createHtmlOutput(PAGE)
    .setTitle('Friday Dev Call')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sh_(name) { return SpreadsheetApp.openById(SHEET_ID).getSheetByName(name); }

function data_() {
  const rows = sh_('Open items').getDataRange().getValues().slice(1).filter(r => String(r[0]) !== '');
  const items = rows.map(r => ({ id: String(r[0]), text: String(r[1]), checked: r[2] === true || String(r[2]).toUpperCase() === 'TRUE' }));
  const history = {};
  sh_('History').getDataRange().getValues().slice(1).filter(r => String(r[0]) !== '').forEach(r => {
    try {
      history[String(r[0])] = { week: String(r[0]), label: String(r[1]), savedAt: Number(r[2]) || 0,
        done: Number(r[3]) || 0, total: Number(r[4]) || 0, items: JSON.parse(String(r[5]) || '[]') };
    } catch (e) {}
  });
  return { items: items, history: history };
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { fn(); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  return data_();
}

function rowOf_(sheet, id) {
  const last = sheet.getLastRow();
  if (last < 2) return -1;
  const ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function safe_(text) {
  text = String(text || '').trim().slice(0, 1000);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function apiGet() { return data_(); }

function apiAdd(text) {
  if (!String(text || '').trim()) return data_();
  return locked_(() => {
    sh_('Open items').appendRow(['o' + Date.now(), safe_(text), false,
      Utilities.formatDate(new Date(), 'America/New_York', 'yyyy-MM-dd')]);
  });
}

function apiCheck(id, on) {
  return locked_(() => {
    const s = sh_('Open items'); const r = rowOf_(s, id);
    if (r > 0) s.getRange(r, 3).setValue(!!on);
  });
}

function apiRemove(id) {
  return locked_(() => {
    const s = sh_('Open items'); const r = rowOf_(s, id);
    if (r > 0) s.deleteRow(r);
  });
}

function apiFinish(entry) {
  return locked_(() => {
    const h = sh_('History');
    const row = [String(entry.week), String(entry.label), Number(entry.savedAt) || Date.now(),
      Number(entry.done) || 0, Number(entry.total) || 0, JSON.stringify(entry.items || [])];
    const r = rowOf_(h, entry.week);
    if (r > 0) h.getRange(r, 1, 1, 6).setValues([row]); else h.appendRow(row);
    const s = sh_('Open items');
    const last = s.getLastRow();
    if (last >= 2) {
      const vals = s.getRange(2, 1, last - 1, 3).getValues();
      for (let i = vals.length - 1; i >= 0; i--) {
        if (vals[i][2] === true || String(vals[i][2]).toUpperCase() === 'TRUE') s.deleteRow(i + 2);
      }
    }
  });
}

const PAGE = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="robots" content="noindex, nofollow">
<title>Friday Dev Call</title>
<link rel="icon" href="https://blossom-ag.github.io/blossom-friday-dev-call/blossom-logomark.svg">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,500;9..144,600&family=Inter:wght@400;500;600;700&display=swap">
<style>
  :root{
    --bg:#f3f6f1; --surface:#ffffff; --surface-2:#f5faf3;
    --ink:#18271c; --muted:#586a5c; --faint:#8ea192;
    --line:#e3ebe0; --line-strong:#d3decf;
    --accent:#006838; --accent-soft:#e4f1e8;
    --done:#2e9e46; --done-soft:#e5f4e9;
    --btn-bg:#006838; --btn-done:#2e9e46;
    --focus:#006838;
    --shadow:0 1px 2px rgba(20,40,25,.05), 0 6px 18px rgba(20,40,25,.06);
  }
  @media (prefers-color-scheme: dark){
    :root:not([data-theme="light"]){
      --bg:#111512; --surface:#1a201b; --surface-2:#151a16;
      --ink:#e9f1e9; --muted:#9db0a1; --faint:#748978;
      --line:#29332b; --line-strong:#384437;
      --accent:#5fce7c; --accent-soft:#17271c;
      --done:#5fce7c; --done-soft:#182a1d;
      --btn-bg:#1f7a45; --btn-done:#2e8b4c;
      --focus:#5fce7c;
      --shadow:0 1px 2px rgba(0,0,0,.3), 0 8px 22px rgba(0,0,0,.35);
    }
  }
  :root[data-theme="dark"]{
    --bg:#111512; --surface:#1a201b; --surface-2:#151a16;
    --ink:#e9f1e9; --muted:#9db0a1; --faint:#748978;
    --line:#29332b; --line-strong:#384437;
    --accent:#5fce7c; --accent-soft:#17271c;
    --done:#5fce7c; --done-soft:#182a1d;
    --btn-bg:#1f7a45; --btn-done:#2e8b4c;
    --focus:#5fce7c;
    --shadow:0 1px 2px rgba(0,0,0,.3), 0 8px 22px rgba(0,0,0,.35);
  }
  *{box-sizing:border-box}
  html,body{margin:0}
  img{max-width:100%}
  [hidden]{display:none!important}
  body{background:var(--bg);color:var(--ink);
    font-family:"Inter",system-ui,-apple-system,Segoe UI,Roboto,sans-serif;
    -webkit-font-smoothing:antialiased;line-height:1.5}
  .wrap{max-width:660px;margin:0 auto;
    padding-left:max(18px,env(safe-area-inset-left));
    padding-right:max(18px,env(safe-area-inset-right));
    padding-block:22px 64px}

  header{position:sticky;top:0;z-index:5;
    background:linear-gradient(var(--bg) 78%, transparent);
    padding-top:max(6px,env(safe-area-inset-top));padding-bottom:12px;margin-bottom:8px}
  .brand{display:flex;align-items:center;gap:9px;margin-bottom:3px}
  .brand img{display:block;height:26px;width:auto}
  .eyebrow{font-size:11px;letter-spacing:.14em;text-transform:uppercase;
    color:var(--accent);font-weight:700}
  .titlerow{display:flex;align-items:baseline;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-top:3px}
  h1{font-family:"Fraunces",Georgia,serif;font-weight:600;font-size:29px;
    line-height:1.05;margin:0;letter-spacing:-.01em;text-wrap:balance}
  .week{font-size:12.5px;color:var(--muted);white-space:nowrap;
    font-variant-numeric:tabular-nums;padding-top:4px}
  .bar{display:flex;align-items:center;gap:12px;margin-top:14px}
  .track{flex:1;height:8px;border-radius:99px;background:var(--line);overflow:hidden}
  .fill{height:100%;width:0;border-radius:99px;
    background:linear-gradient(90deg,#006838,#39b54a,#d7df23);
    transition:width .35s cubic-bezier(.4,0,.2,1)}
  .count{font-size:12.5px;color:var(--muted);font-variant-numeric:tabular-nums;
    font-weight:600;white-space:nowrap;min-width:38px;text-align:right}
  .reset{appearance:none;border:1px solid var(--line-strong);background:var(--surface);
    color:var(--muted);font:inherit;font-size:12px;font-weight:600;
    padding:5px 11px;border-radius:8px;cursor:pointer}
  .reset:hover{color:var(--ink);border-color:var(--muted)}
  .reset:focus-visible{outline:2px solid var(--focus);outline-offset:2px}

  .sec{margin-top:22px}
  .sec-head{display:flex;align-items:baseline;gap:8px;margin:0 2px 9px}
  .sec-head .k{font-size:11px;letter-spacing:.14em;text-transform:uppercase;
    font-weight:700;color:var(--muted)}
  .sec-head .sub{font-size:12px;color:var(--faint)}

  ul{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:8px}

  .item{display:block;background:var(--surface);border:1px solid var(--line);
    border-radius:13px;box-shadow:var(--shadow);cursor:pointer;
    transition:border-color .15s, background .15s}
  .item:hover{border-color:var(--line-strong)}
  .item:focus-within{outline:2px solid var(--focus);outline-offset:2px}
  .item input{position:absolute;opacity:0;width:1px;height:1px;pointer-events:none}
  .row{display:grid;grid-template-columns:auto auto 1fr;gap:12px;align-items:start;padding:14px 15px}
  .box{margin-top:1px;width:23px;height:23px;border-radius:7px;flex:none;
    border:2px solid var(--line-strong);background:var(--surface-2);
    display:grid;place-items:center;transition:.15s}
  .box svg{width:14px;height:14px;stroke:#fff;stroke-width:3.4;fill:none;
    stroke-linecap:round;stroke-linejoin:round;
    stroke-dasharray:22;stroke-dashoffset:22;transition:stroke-dashoffset .2s ease .02s}
  .num{width:23px;height:23px;border-radius:7px;flex:none;display:grid;place-items:center;
    font-size:12.5px;font-weight:700;color:var(--accent);background:var(--accent-soft);
    font-variant-numeric:tabular-nums}
  .no-num{visibility:hidden}
  .body .t,.body .d{display:block}
  .body .t{font-weight:600;font-size:15px;letter-spacing:-.005em}
  .body .d{color:var(--muted);font-size:13px;line-height:1.45;margin-top:3px}
  .body .d b{color:var(--ink);font-weight:600}
  .chip{display:inline-flex;align-items:center;gap:4px;
    background:var(--surface-2);border:1px solid var(--line);border-radius:6px;
    padding:1px 7px;font-size:12px;font-weight:600;color:var(--ink);
    white-space:nowrap;line-height:1.7}

  .item.done{background:var(--surface-2)}
  .item.done .box{background:var(--done);border-color:var(--done)}
  .item.done .box svg{stroke-dashoffset:0}
  .item.done .body .t{color:var(--faint);text-decoration:line-through;text-decoration-color:var(--line-strong)}
  .item.done .body .d{opacity:.55}
  .item.done .num{background:var(--done-soft);color:var(--done)}

  .scale{margin-top:22px;background:var(--surface);border:1px solid var(--line);
    border-radius:13px;box-shadow:var(--shadow);padding:15px 16px}
  .scale h2{font-family:"Fraunces",Georgia,serif;font-weight:600;font-size:16px;margin:0 0 3px}
  .scale .lead{font-size:12.5px;color:var(--muted);margin:0 0 12px}
  .scale dl{display:flex;flex-direction:column;gap:1px;margin:0}
  .scale .r{display:grid;grid-template-columns:30px 1fr;gap:12px;
    padding:7px 0;border-top:1px solid var(--line);align-items:baseline}
  .scale .r:first-child{border-top:0}
  .scale dt{font-family:"Fraunces",Georgia,serif;font-weight:600;font-size:17px;
    color:var(--accent);font-variant-numeric:tabular-nums}
  .scale dd{margin:0;font-size:13px;color:var(--ink)}
  .scale .r.split dt,.scale .r.split dd{color:var(--muted)}

  .finish{display:flex;align-items:center;justify-content:center;gap:9px;
    width:100%;margin-top:22px;padding:15px;border-radius:13px;border:0;
    background:var(--btn-bg);color:#fff;font:inherit;font-weight:700;font-size:15px;
    cursor:pointer;box-shadow:var(--shadow);transition:background .2s, filter .15s}
  .finish:hover{filter:brightness(1.06)}
  .finish:active{transform:translateY(1px)}
  .finish:focus-visible{outline:2px solid var(--focus);outline-offset:2px}
  .finish.saved{background:var(--btn-done)}
  .finish svg{width:18px;height:18px;fill:none;stroke:#fff;stroke-width:2.6;
    stroke-linecap:round;stroke-linejoin:round}

  .hist{margin-top:20px}
  details{margin:0}
  summary{list-style:none;cursor:pointer}
  summary::-webkit-details-marker{display:none}
  .hist>summary{display:flex;align-items:center;gap:8px;padding:8px 2px;
    font-size:12px;letter-spacing:.06em;text-transform:uppercase;font-weight:700;color:var(--muted)}
  .caret{display:inline-block;width:8px;height:8px;border-right:2px solid var(--faint);
    border-bottom:2px solid var(--faint);transform:rotate(-45deg);transition:transform .15s;margin-right:2px}
  details[open]>summary .caret{transform:rotate(45deg)}
  .entry{background:var(--surface);border:1px solid var(--line);border-radius:11px;
    margin-top:8px;box-shadow:var(--shadow)}
  .entry>summary{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:12px 14px}
  .entry .lbl{color:var(--ink);font-weight:600;font-size:14px}
  .entry .cnt{font-size:12px;color:var(--muted);font-variant-numeric:tabular-nums;white-space:nowrap}
  .entry .items{padding:2px 14px 13px;display:flex;flex-direction:column;gap:7px;
    border-top:1px solid var(--line);margin-top:0}
  .hi{display:grid;grid-template-columns:16px 1fr;gap:9px;font-size:13px;align-items:start}
  .hi .m{color:var(--done);font-weight:800;line-height:1.35}
  .hi .m.off{color:var(--faint)}
  .hi .tx{color:var(--muted)}
  .hi.on .tx{color:var(--ink)}
  .empty{font-size:13px;color:var(--faint);padding:6px 2px}

  footer{margin-top:22px;text-align:center;color:var(--faint);font-size:11.5px;line-height:1.6}

  @media (prefers-reduced-motion:reduce){*{transition:none!important}}
  .sec-head .k.lead-k{color:var(--accent)}
  .addrow{display:flex;gap:8px;margin-top:10px}
  .addrow input{flex:1;min-width:0;font:inherit;font-size:14px;color:var(--ink);
    background:var(--surface);border:1px solid var(--line-strong);border-radius:10px;padding:10px 12px}
  .addrow input:focus-visible{outline:2px solid var(--focus);outline-offset:1px}
  .addrow button{appearance:none;border:0;border-radius:10px;background:var(--btn-bg);color:#fff;
    font:inherit;font-weight:700;font-size:14px;padding:0 16px;cursor:pointer}
  .addrow button:focus-visible{outline:2px solid var(--focus);outline-offset:2px}
  .x{appearance:none;border:0;background:none;color:var(--faint);font-size:18px;line-height:1;
    cursor:pointer;padding:0 2px;margin-left:auto;align-self:start}
  .x:hover{color:var(--ink)}
  .row.open{grid-template-columns:auto auto 1fr auto}
  .body .why{display:block;margin-top:5px;font-size:12.5px;font-style:italic;color:var(--faint)}
  .item.done .body .why{opacity:.55}
  .hint{font-size:12px;color:var(--faint);margin:8px 2px 0}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <div class="brand"><img src="https://blossom-ag.github.io/blossom-friday-dev-call/blossom-logomark.svg" alt="Blossom" width="30" height="27"><span class="eyebrow">Blossom &middot; Weekly</span></div>
    <div class="titlerow">
      <h1>Friday Dev Call</h1>
      <span class="week" id="week">&mdash;</span>
    </div>
    <div class="bar">
      <div class="track"><div class="fill" id="fill"></div></div>
      <span class="count" id="count">0/0</span>
      <button class="reset" id="reset" type="button">Reset</button>
    </div>
  </header>

  <section class="sec">
    <div class="sec-head"><span class="k lead-k">1 &middot; Stand-up</span><span class="sub">each developer, ~2 min</span></div>
    <ul id="standup"></ul>
    <p class="hint">Anything blocking? Add it to Open items below so it gets worked today.</p>
  </section>

  <section class="sec">
    <div class="sec-head"><span class="k lead-k">2 &middot; Every week</span><span class="sub">run top&#8209;to&#8209;bottom</span></div>
    <ul id="routine"></ul>
  </section>

  <section class="sec">
    <div class="sec-head"><span class="k lead-k">3 &middot; Open items</span><span class="sub">added during the week</span></div>
    <ul id="open"></ul>
    <div class="addrow">
      <input id="newitem" type="text" placeholder="Add an item for this Friday&hellip;" aria-label="New open item" maxlength="500">
      <button id="additem" type="button">Add</button>
    </div>
    <p class="hint">Unchecked items carry over to next Friday. Checked ones are archived when you tap Finish &amp; save.</p>
  </section>

  <div class="scale">
    <h2>Estimate scale</h2>
    <p class="lead">Fibonacci &middot; anchor to one known issue &middot; round up when unsure &middot; estimate leaves, not epics.</p>
    <dl>
      <div class="r"><dt>1</dt><dd>Trivial, no unknowns &mdash; ~an hour</dd></div>
      <div class="r"><dt>2</dt><dd>Small &amp; well understood &mdash; up to ~half a day</dd></div>
      <div class="r"><dt>3</dt><dd>Moderate &mdash; roughly a day</dd></div>
      <div class="r"><dt>5</dt><dd>Substantial &mdash; multi&#8209;day, some unknowns</dd></div>
      <div class="r"><dt>8</dt><dd>Large &mdash; most of a week, real complexity</dd></div>
      <div class="r split"><dt>13</dt><dd>Very large &mdash; plan to split it</dd></div>
      <div class="r split"><dt>21</dt><dd>Too big &mdash; break it down first</dd></div>
    </dl>
  </div>

  <button class="finish" id="finish" type="button">
    <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M20 7L9.5 17.5 4 12"/></svg>
    <span id="finishlbl">Finish &amp; save this week</span>
  </button>

  <details class="hist" id="hist">
    <summary><span class="caret"></span><span id="histlbl">Past weeks</span></summary>
    <div id="histlist"></div>
  </details>

  <footer>Saves on this device &middot; checks clear each new week; open items stay until done.<br>Monday prep lives at <a href="https://blossom-ag.github.io/blossom-monday-checklist/" style="color:inherit">Monday Prep</a>.</footer>
</div>

<script>
(function(){
  var SU = '<b>Yesterday</b> &mdash; what I finished &middot; <b>Today</b> &mdash; what I&rsquo;m working on &middot; <b>Blockers</b> &mdash; anything in my way';
  var STANDUP = [
    {id:'s1', t:'Frans', d:SU},
    {id:'s2', t:'Jeremy', d:SU}
  ];
  var ROUTINE = [
    {id:'m1', t:'Clear Triage',
     d:'Accept or decline each support@ email and Help&nbsp;Center ticket. On accept, set <b>project &middot; assignee &middot; labels</b>.<span class="why">Why: Customers get a timely answer, and nothing they report gets lost.</span>'},
    {id:'m2', t:'Review work in flight',
     d:'<span class="chip">&#128269; Active work by developer</span> <span class="chip">&#128269; Stalled</span> Rebalance anyone overloaded or idle. Anything stalled over a week: <b>unblock, re-scope or drop</b>.<span class="why">Why: Keeps work moving and the load fair.</span>'},
    {id:'m3', t:'Clear the review queue',
     d:'<span class="chip">&#128269; Review queue</span> Merge the oldest reviews <b>before</b> starting new work.<span class="why">Why: Finished work only helps once it ships.</span>'},
    {id:'m4', t:'Plan next cycle',
     d:'Pull in <b>10&ndash;15</b> issues. Decide carryover first: <b>keep, re-scope or drop</b>.<span class="why">Why: Everyone knows what they&rsquo;re doing next week.</span>'},
    {id:'m5', t:'Complete every cycle issue',
     d:'Each needs <b>estimate &middot; assignee &middot; project &middot; priority</b>. Get <span class="chip">&#128269; Cycle: missing estimate</span> to zero.<span class="why">Why: Complete issues make our planning and scorecard numbers accurate.</span>'},
    {id:'m6', t:'Check statuses',
     d:'Link PRs so status moves itself; move non-code issues by hand. <b>Never skip straight to Done.</b><span class="why">Why: Linear only shows real progress if statuses are honest.</span>'},
    {id:'m7', t:'Check initiative and project health',
     d:'<span class="chip">Initiatives &rarr; Projects</span> Are the health colours and target dates still right? Fix any that drifted.<span class="why">Why: Catches slipping deadlines while there&rsquo;s still time to act.</span>'},
    {id:'m8', t:'Close out',
     d:'Confirm new issues have required fields. Glance at <span class="chip">&#128269; Insights</span> for throughput and cycle-time trends.<span class="why">Why: Leaves next week starting clean, and shows whether we&rsquo;re speeding up or slowing down.</span>'}
  ];

  var KEY = 'blossom-friday-checklist';

  function isoWeek(dt){
    var d = new Date(Date.UTC(dt.getFullYear(), dt.getMonth(), dt.getDate()));
    var day = d.getUTCDay() || 7;
    d.setUTCDate(d.getUTCDate() + 4 - day);
    var ys = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
    var wn = Math.ceil((((d - ys) / 86400000) + 1) / 7);
    return d.getUTCFullYear() + '-W' + String(wn).padStart(2, '0');
  }
  function fridayLabel(dt){
    var x = new Date(dt); var off = (x.getDay() + 6) % 7;
    x.setDate(x.getDate() - off + 4);
    return 'Friday ' + x.toLocaleDateString(undefined, {month:'short', day:'numeric', year:'numeric'});
  }
  function esc(s){ return String(s).replace(/[&<>"']/g, function(c){ return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }

  var now = new Date();
  var wk = isoWeek(now);
  var state = {};
  var openItems = [];
  var hist = {};
  var busy = 0;

  function load(){
    try{
      var raw = localStorage.getItem(KEY);
      if(raw){ var o = JSON.parse(raw); if(o && o.week === wk && o.checked) state = o.checked; }
    }catch(e){ state = {}; }
  }
  function save(){ try{ localStorage.setItem(KEY, JSON.stringify({week:wk, checked:state})); }catch(e){} }
  function loadHist(){ return hist; }

  // Shared list: open items and past weeks live in the Google Sheet.
  var statusEl = document.createElement('div');
  statusEl.id = 'syncstatus';
  statusEl.style.cssText = 'position:fixed;right:16px;bottom:16px;padding:8px 12px;border-radius:8px;font:500 13px Inter,system-ui,sans-serif;background:#1f2a22;color:#cfe8d2;box-shadow:0 2px 10px rgba(0,0,0,.35);display:none;z-index:50;max-width:320px';
  document.body.appendChild(statusEl);
  function setStatus(msg, bad){
    if(!msg){ statusEl.style.display = 'none'; return; }
    statusEl.textContent = msg;
    statusEl.style.background = bad ? '#5a1f1f' : '#1f2a22';
    statusEl.style.color = bad ? '#ffd9d9' : '#cfe8d2';
    statusEl.style.display = 'block';
  }
  function apply(d){
    if(!d) return;
    openItems = (d.items || []).map(function(o){ return {id:o.id, t:esc(o.text)}; });
    (d.items || []).forEach(function(o){ if(o.checked) state[o.id] = 1; else delete state[o.id]; });
    hist = d.history || {};
    buildOpen(); render(); renderHistory();
  }
  function call(fn, args, msg){
    busy++;
    setStatus(msg || 'Saving to the shared list…');
    var r = google.script.run
      .withSuccessHandler(function(d){ busy--; if(!busy) setStatus(''); apply(d); })
      .withFailureHandler(function(e){ busy--; setStatus('Couldn\\'t reach the shared list: ' + (e && e.message ? e.message : e) + '. Reload the page and try again.', true); });
    r[fn].apply(r, args || []);
  }
  function refresh(){ if(!busy) call('apiGet', [], 'Loading the shared list…'); }
  function isOpen(id){ return openItems.some(function(o){ return o.id === id; }); }

  var CHECK = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 12.5l5 5L20 6"/></svg>';

  function makeItem(it, numbered, n, removable){
    var li = document.createElement('li');
    var label = document.createElement('label');
    label.className = 'item';
    label.setAttribute('for', it.id);
    var numHtml = numbered ? '<span class="num">'+n+'</span>' : '<span class="num no-num"></span>';
    var dHtml = it.d ? '<span class="d">'+it.d+'</span>' : '';
    var xHtml = removable ? '<button class="x" type="button" aria-label="Remove item">&times;</button>' : '';
    label.innerHTML =
      '<input type="checkbox" id="'+it.id+'">' +
      '<div class="row'+(removable?' open':'')+'"><span class="box">'+CHECK+'</span>'+numHtml+
      '<span class="body"><span class="t">'+it.t+'</span>'+dHtml+'</span>'+xHtml+'</div>';
    var input = label.querySelector('input');
    input.checked = !!state[it.id];
    if(input.checked) label.classList.add('done');
    input.addEventListener('change', function(){
      if(input.checked){ state[it.id] = 1; label.classList.add('done'); }
      else { delete state[it.id]; label.classList.remove('done'); }
      save(); render(); unmarkSaved();
      if(removable) call('apiCheck', [it.id, input.checked]);
    });
    if(removable){
      label.querySelector('.x').addEventListener('click', function(ev){
        ev.preventDefault(); ev.stopPropagation();
        openItems = openItems.filter(function(o){ return o.id !== it.id; });
        delete state[it.id]; save(); buildOpen(); render(); unmarkSaved();
        call('apiRemove', [it.id]);
      });
    }
    li.appendChild(label);
    return li;
  }

  function all(){ return STANDUP.concat(ROUTINE, openItems); }

  function build(){
    var su = document.getElementById('standup');
    STANDUP.forEach(function(it){ su.appendChild(makeItem(it, false)); });
    var ro = document.getElementById('routine');
    ROUTINE.forEach(function(it, i){ ro.appendChild(makeItem(it, true, i+1)); });
    buildOpen();
  }
  function buildOpen(){
    var op = document.getElementById('open');
    op.innerHTML = '';
    if(!openItems.length){ op.innerHTML = '<li class="empty">Nothing added yet.</li>'; return; }
    openItems.forEach(function(it){ op.appendChild(makeItem(it, false, 0, true)); });
  }
  function render(){
    var A = all();
    var done = A.filter(function(it){ return state[it.id]; }).length;
    document.getElementById('count').textContent = done + '/' + A.length;
    document.getElementById('fill').style.width = (A.length ? done/A.length*100 : 0) + '%';
  }

  function addItem(){
    var inp = document.getElementById('newitem');
    var v = inp.value.trim();
    if(!v) return;
    openItems.push({id:'pending' + Date.now(), t: esc(v)});
    buildOpen(); render(); unmarkSaved();
    call('apiAdd', [v]);
    inp.value = ''; inp.focus();
  }
  document.getElementById('additem').addEventListener('click', addItem);
  document.getElementById('newitem').addEventListener('keydown', function(e){ if(e.key === 'Enter'){ e.preventDefault(); addItem(); } });

  var finishBtn = document.getElementById('finish');
  var finishLbl = document.getElementById('finishlbl');
  function unmarkSaved(){
    if(finishBtn.classList.contains('saved')){
      finishBtn.classList.remove('saved');
      finishLbl.textContent = 'Finish & save this week';
    }
  }

  function renderHistory(){
    var h = loadHist();
    var keys = Object.keys(h).sort().reverse();
    document.getElementById('histlbl').textContent = 'Past weeks' + (keys.length ? ' ('+keys.length+')' : '');
    var wrap = document.getElementById('histlist');
    wrap.innerHTML = '';
    if(!keys.length){ wrap.innerHTML = '<div class="empty">No saved weeks yet &mdash; finish a call and tap the button above.</div>'; return; }
    keys.forEach(function(k){
      var e = h[k];
      var det = document.createElement('details');
      det.className = 'entry';
      var items = (e.items||[]).map(function(it){
        return '<div class="hi '+(it.done?'on':'')+'"><span class="m '+(it.done?'':'off')+'">'+(it.done?'✓':'–')+'</span><span class="tx">'+it.t+'</span></div>';
      }).join('');
      det.innerHTML =
        '<summary><span class="lbl">'+e.label+'</span><span class="cnt">'+e.done+'/'+e.total+' done</span></summary>' +
        '<div class="items">'+items+'</div>';
      wrap.appendChild(det);
    });
  }

  finishBtn.addEventListener('click', function(){
    var A = all();
    var h = loadHist();
    var done = A.filter(function(it){ return state[it.id]; }).length;
    h[wk] = {
      week: wk, label: fridayLabel(now), savedAt: Date.now(),
      done: done, total: A.length,
      items: A.map(function(it){ return {t: it.t, done: !!state[it.id]}; })
    };
    var keep = openItems.filter(function(o){ return !state[o.id]; });
    openItems.forEach(function(o){ if(state[o.id]) delete state[o.id]; });
    openItems = keep; save(); buildOpen(); render();
    renderHistory();
    call('apiFinish', [h[wk]]);
    finishBtn.classList.add('saved');
    finishLbl.textContent = 'Saved to History ✓';
    try{ document.getElementById('hist').open = true; }catch(e){}
  });

  document.getElementById('reset').addEventListener('click', function(){
    Object.keys(state).forEach(function(k){ if(!isOpen(k)) delete state[k]; }); save();
    var boxes = document.querySelectorAll('.item input');
    for(var i=0;i<boxes.length;i++){ if(isOpen(boxes[i].id)) continue; boxes[i].checked = false; boxes[i].closest('.item').classList.remove('done'); }
    render(); unmarkSaved();
  });

  load();
  document.getElementById('week').textContent = fridayLabel(now);
  build();
  render();
  renderHistory();
  refresh();
  window.addEventListener('focus', refresh);
  setInterval(refresh, 60000);
})();
</script>
</body>
</html>
`;
