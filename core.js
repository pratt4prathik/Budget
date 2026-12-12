/* Budget planner core: pure functions shared by the page (and testable in node). */
(function (root) {
  const R = (cat, kw, head) => ({ cat: cat || '', kw: kw || '', head: head || '' });
  const C = (id, name, group, rules, extra) => Object.assign({ id, name, group, prio: 'ess', lock: null, rules }, extra || {});
  const DEFAULTS = {
    v: 1, salary: 0, cushion: 500, maxCut: 50,
    cats: [
      C('mortgage', 'Mortgage', 'fixed', [R('Bank'), R('Rent'), R('Housing', 'emi|mortgage')]),
      C('daycare', 'Daycare', 'fixed', [R('Child care', 'daycare|montessori|preschool|tuition')]),
      C('carloan', 'Car loan', 'fixed', [R('Car', 'loan')]),
      C('electric', 'Electricity', 'fixed', [R('Electricity')]),
      C('carins', 'Car insurance', 'fixed', [R('Car insurance'), R('Car', 'insurance')]),
      C('water', 'Water', 'fixed', [R('Water')]),
      C('parentsins', 'Parents insurance', 'fixed', [R('Insurance', 'parent')]),
      C('subs', 'Subscriptions + gym', 'fixed', [R('Subscription'), R('Gym'), R('Electronics'), R('Work', 'claude|anthropic|chatgpt'), R('', 'google drive')]),
      C('phone', 'Phone', 'fixed', [R('Telephone')]),
      C('hoa', 'HOA', 'fixed', [R('Housing', 'hoa'), R('Maintenance', 'hoa')]),
      C('pest', 'Pest control', 'fixed', [R('', 'pest')]),
      C('internet', 'Internet', 'fixed', [R('Internet')]),
      C('charity', 'Charity', 'fixed', [R('Charity'), R('Community')]),
      C('trash', 'Trash', 'fixed', [R('Trash')]),
      C('taxes', 'Taxes (prep)', 'fixed', [R('Taxes')]),
      C('groceries', 'Groceries', 'flex', [R('Groceries')]),
      C('travel', 'Travel', 'flex', [R('Vacation'), R('Travel'), R('Flight')], { prio: 'disc' }),
      C('dining', 'Dining out', 'flex', [R('Food')], { prio: 'disc' }),
      C('home', 'Home & maintenance', 'flex', [R('Home supplies'), R('Maintenance'), R('Housing'), R('Insurance')], { prio: 'disc' }),
      C('online', 'Online shopping', 'flex', [R('Online Shopping')], { prio: 'disc' }),
      C('clothes', 'Clothes, gifts & misc', 'flex', [R('Clothes'), R('Gift'), R('Miscellaneous')], { prio: 'disc' }),
      C('fuel', 'Fuel', 'flex', [R('Car', 'valero|gas|shell|she’ll|buc')]),
      C('kids', 'Kid supplies', 'flex', [R('Child care')]),
      C('carupkeep', 'Car upkeep', 'flex', [R('Car')]),
      C('health', 'Health & personal care', 'flex', [R('Health'), R('Lifestyle')]),
      C('movies', 'Movies & outings', 'flex', [R('Cinema'), R('Entertainment'), R('Sports')], { prio: 'disc' }),
      C('buffer', 'Buffer / one-offs', 'flex', [R('Work'), R('Taxi'), R('Transportation'), R('Education'), R('Office expenses')], { prio: 'disc' }),
      C('savings', 'Savings', 'save', [], { lock: 0 })
    ]
  };

  const low = s => String(s || '').toLowerCase().trim();
  const ruleHits = (r, row) => {
    if (r.cat && low(r.cat) !== low(row[2])) return false;
    if (r.head && low(r.head) !== low(row[1])) return false;
    if (r.kw) { const n = low(row[3]); if (!r.kw.split('|').some(k => k.trim() && n.includes(low(k)))) return false; }
    return !!(r.cat || r.head || r.kw);
  };
  // Rules with a keyword are checked before broad category-only rules; newer categories (later in the list) win ties.
  function buildMatcher(cats) {
    const spec = [], broad = [];
    cats.forEach((c, ci) => { if (c.group === 'save') return; (c.rules || []).forEach(r => (r.kw ? spec : broad).push({ r, id: c.id, ci })); });
    const ord = (a, b) => b.ci - a.ci;
    spec.sort(ord); broad.sort(ord);
    const all = spec.concat(broad), byName = {};
    cats.forEach(c => { if (c.group !== 'save') byName[low(c.name)] = c.id; });
    // Last resort: a row whose category is one of our own category names (e.g. a file this planner exported).
    return row => { for (const x of all) if (ruleHits(x.r, row)) return x.id; return byName[low(row[2])] || 'other'; };
  }
  // Money coming in is income; savings transfers and investments are not spending.
  const special = row => row[4] >= 0 ? 'income' : (low(row[1]) === 'savings' || low(row[1]) === 'income' || low(row[2]) === 'investments') ? 'skip' : null;
  const isSkipped = row => !!special(row);
  const SPECIAL = new Set(['skip', 'income']);

  // Merge base rows, imported batches (each replaces its own date range) and manual entries.
  function assemble(base, imports, manual) {
    let rows = base.map((r, i) => ({ id: 'b' + i, d: r[0], h: r[1], c: r[2], n: r[3], a: r[4], src: 'base' }));
    imports.slice().sort((a, b) => a.at - b.at).forEach(b => {
      rows = rows.filter(x => x.d < b.from || x.d > b.to);
      b.rows.forEach((r, i) => rows.push({ id: 'i' + b.batch + '.' + i, d: r[0], h: r[1], c: r[2], n: r[3], a: r[4], src: 'import' }));
    });
    manual.forEach(m => rows.push({ id: 'm' + m.id, d: m.d, h: '', c: '', n: m.note || '', a: (m.cat === 'income' || m.kind === 'income' ? 1 : -1) * Math.abs(+m.amt || 0), src: 'manual', cat: m.cat, mid: m.id, rec: m.rec || null }));
    rows.sort((a, b) => (a.d < b.d ? 1 : a.d > b.d ? -1 : 0));
    return rows;
  }

  function categorize(rows, cats, overrides) {
    const match = buildMatcher(cats), ids = new Set(cats.map(c => c.id));
    rows.forEach(x => {
      const row = [x.d, x.h, x.c, x.n, x.a];
      x.auto = x.src === 'manual' ? null : special(row) || match(row);
      let k = overrides[x.id] || (x.src === 'manual' ? x.cat : null);
      if (k && !SPECIAL.has(k) && !ids.has(k)) k = null;
      x.k = k || x.auto || 'other';
    });
    return rows;
  }

  const days = (a, b) => Math.round((Date.UTC(+b.slice(0, 4), +b.slice(5, 7) - 1, +b.slice(8, 10)) - Date.UTC(+a.slice(0, 4), +a.slice(5, 7) - 1, +a.slice(8, 10))) / 864e5) + 1;
  const ceil5 = x => Math.ceil(Math.round(x * 100) / 500) * 5;
  const floor5 = x => Math.max(0, Math.floor(x / 5) * 5);

  // Whole calendar months count exactly; any other span counts its days.
  function monthsIn(from, to) {
    const y1 = +from.slice(0, 4), m1 = +from.slice(5, 7), y2 = +to.slice(0, 4), m2 = +to.slice(5, 7);
    const end = new Date(Date.UTC(y2, m2, 0)).getUTCDate();
    if (from.slice(8) === '01' && +to.slice(8) === end) return (y2 - y1) * 12 + m2 - m1 + 1;
    return Math.max(days(from, to), 1) / 30.4375;
  }

  function compute(st, rows, from, to) {
    const months = monthsIn(from, to);
    const sum = {}, byMonth = {};
    const grp = {}; st.cats.forEach(c => (grp[c.id] = c.group));
    grp.other = 'flex';
    rows.forEach(x => {
      if (SPECIAL.has(x.k) || x.d < from || x.d > to) return;
      const m = x.d.slice(0, 7), g = grp[x.k] || 'flex';
      if (g === 'save' || g === 'inc') return; // savings and income are not spending
      sum[x.k] = (sum[x.k] || 0) - x.a;
      byMonth[m] = byMonth[m] || { fixed: 0, flex: 0 };
      byMonth[m][g === 'fixed' ? 'fixed' : 'flex'] -= x.a;
    });
    const cats = st.cats.slice();
    if (sum.other) cats.push({ id: 'other', name: 'Uncategorized', group: 'flex', prio: 'disc', lock: null, rules: [], virtual: true });
    const out = cats.map(c => ({ c, avg: c.group === 'save' || c.group === 'inc' ? 0 : (sum[c.id] || 0) / months, limit: 0, cut: false }));
    const lockOf = c => (c.lock === null || c.lock === undefined || c.lock === '' ? null : +c.lock);
    let fixed = 0, save = 0, lockedFlex = 0;
    out.forEach(o => {
      const L = lockOf(o.c);
      if (o.c.group === 'save') { o.limit = L || 0; save += o.limit; }
      else if (o.c.group === 'fixed') { o.limit = L !== null ? L : ceil5(o.avg); fixed += o.limit; }
      else if (o.c.group === 'flex' && L !== null) { o.limit = L; lockedFlex += L; }
    });
    const free = out.filter(o => o.c.group === 'flex' && lockOf(o.c) === null);
    const room = st.salary - save - fixed - st.cushion - lockedFlex;
    const need = free.reduce((s, o) => s + o.avg, 0);
    const disc = free.filter(o => o.c.prio === 'disc'), ess = free.filter(o => o.c.prio !== 'disc');
    const dSum = disc.reduce((s, o) => s + o.avg, 0), eSum = ess.reduce((s, o) => s + o.avg, 0);
    let fd = 0, fe = 0;
    if (need > room) {
      const short = need - Math.max(room, 0), maxD = dSum * st.maxCut / 100;
      if (short <= maxD) fd = dSum ? short / dSum : 0;
      else { fd = st.maxCut / 100; fe = eSum ? Math.min(1, (short - maxD) / eSum) : 0; }
      if (room <= 0) { fd = 1; fe = 1; }
    }
    free.forEach(o => {
      const f = o.c.prio === 'disc' ? fd : fe;
      o.cut = f > 0.0001;
      o.limit = o.cut ? floor5(o.avg * (1 - f)) : ceil5(o.avg);
    });
    const flex = out.filter(o => o.c.group === 'flex').reduce((s, o) => s + o.limit, 0);
    const paceFixed = out.filter(o => o.c.group === 'fixed').reduce((s, o) => s + o.avg, 0);
    const paceFlex = out.filter(o => o.c.group === 'flex').reduce((s, o) => s + o.avg, 0);
    const short = Math.max(0, -(st.salary - save - fixed - lockedFlex));
    return {
      months, out, fixed, flex, save, room, short,
      left: st.salary - fixed - flex - save,
      paceFixed, paceFlex, paceLeft: st.salary - paceFixed - paceFlex - save,
      byMonth, cutD: fd, cutE: fe
    };
  }

  // CSV: auto-detects ; or , and quoted fields. Returns [[date, head, cat, note, amount], ...]
  function parseCsv(text) {
    text = text.replace(/^﻿/, '');
    const first = text.split(/\r?\n/, 1)[0] || '';
    const sep = (first.match(/;/g) || []).length >= (first.match(/,/g) || []).length ? ';' : ',';
    const recs = []; let rec = [], f = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) { if (ch === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += ch; }
      else if (ch === '"') q = true;
      else if (ch === sep) { rec.push(f); f = ''; }
      else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; rec.push(f); recs.push(rec); rec = []; f = ''; }
      else f += ch;
    }
    if (f || rec.length) { rec.push(f); recs.push(rec); }
    const head = (recs.shift() || []).map(low);
    const col = names => head.findIndex(h => names.includes(h));
    const iD = col(['date']), iH = col(['head category', 'head']), iC = col(['category']), iN = col(['note', 'notes', 'description']), iA = col(['amount']);
    if (iD < 0 || iA < 0) throw new Error('Could not find the Date and Amount columns.');
    const out = [];
    recs.forEach(r => {
      const d = normDate(r[iD]); const a = parseFloat(String(r[iA] || '').replace(/[$,\s]/g, ''));
      if (!d || !isFinite(a)) return;
      out.push([d, (r[iH] || '').trim(), (r[iC] || '').trim(), (r[iN] || '').trim(), a]);
    });
    out.sort((a, b) => (a[0] < b[0] ? -1 : 1));
    return out;
  }
  function normDate(s) {
    s = String(s || '').trim(); let m;
    if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return m[1] + '-' + m[2].padStart(2, '0') + '-' + m[3].padStart(2, '0');
    if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/))) { const y = m[3].length === 2 ? '20' + m[3] : m[3]; return y + '-' + m[1].padStart(2, '0') + '-' + m[2].padStart(2, '0'); }
    return null;
  }

  root.BudgetCore = { DEFAULTS, buildMatcher, assemble, categorize, compute, parseCsv, days, ceil5, monthsIn };
  if (typeof module !== 'undefined') module.exports = root.BudgetCore;
})(typeof window !== 'undefined' ? window : globalThis);
