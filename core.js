/* Облік виробів: розрахунки. Чиста логіка без екрана та сховища. */
(function (root) {
  'use strict';
  const MAX = 1e7;
  const round2 = x => Math.round((x + Math.sign(x) * 1e-9) * 100) / 100;
  const pad = n => String(n).padStart(2, '0');

  /* Дати всюди рядком РРРР-ММ-ДД, щоб часовий пояс нічого не зсував */
  const toUTC = d => { const [y, m, x] = d.split('-').map(Number); return new Date(Date.UTC(y, m - 1, x)); };
  const fromUTC = t => `${t.getUTCFullYear()}-${pad(t.getUTCMonth() + 1)}-${pad(t.getUTCDate())}`;
  const today = () => { const t = new Date(); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}-${pad(t.getDate())}`; };
  const validDate = d => typeof d === 'string' && /^20\d\d-\d\d-\d\d$/.test(d) && fromUTC(toUTC(d)) === d;
  const addDays = (d, n) => { const t = toUTC(d); t.setUTCDate(t.getUTCDate() + n); return fromUTC(t); };
  const addMonths = (ym, n) => { const [y, m] = ym.split('-').map(Number); const i = y * 12 + m - 1 + n; return `${Math.floor(i / 12)}-${pad(i % 12 + 1)}`; };
  const weekday = d => (toUTC(d).getUTCDay() + 6) % 7; // 0 = понеділок
  const weekStart = d => addDays(d, -weekday(d));
  const monthOf = d => d.slice(0, 7);
  const daysInMonth = ym => { const [y, m] = ym.split('-').map(Number); return new Date(Date.UTC(y, m, 0)).getUTCDate(); };
  const monthEnd = ym => `${ym}-${pad(daysInMonth(ym))}`;

  const empty = () => ({ v: 1, rev: 0, rates: [], days: {}, goals: {}, settings: { remind: 7, lastBackup: null, changes: 0 } });

  /* Тариф діє лише в межах свого місяця: кожен місяць треба підтвердити окремо */
  function rateFor(s, date) {
    const ym = monthOf(date);
    const list = s.rates.filter(r => monthOf(r.from) === ym).sort((a, b) => a.from < b.from ? -1 : 1);
    let hit = list[0] || null;
    for (const r of list) if (r.from <= date) hit = r;
    return hit;
  }
  const monthReady = (s, ym) => s.rates.some(r => monthOf(r.from) === ym);
  function previousRate(s, ym) {
    return s.rates.filter(r => monthOf(r.from) < ym).sort((a, b) => a.from < b.from ? 1 : -1)[0] || null;
  }

  const isInt = n => Number.isInteger(n) && n >= 0 && n <= MAX;
  const has = v => v !== null && v !== undefined && v !== '';

  function rowQty(r) {
    let n = 0;
    if (has(r.from)) n = has(r.to) ? r.to - r.from + 1 : 1;
    return n + (r.adj || 0);
  }
  const rowBlank = r => !has(r.series) && !has(r.from) && !has(r.to) && !has(r.adj) && !has(r.price);

  function rowError(r, pay) {
    if (has(r.from) && !isInt(r.from)) return '«Від» має бути цілим числом';
    if (has(r.to) && !isInt(r.to)) return '«До» має бути цілим числом';
    if (!has(r.from) && has(r.to)) return 'Вкажіть «Від»';
    if (!has(r.from) && pay !== 's') return 'Вкажіть «Від»';
    if (has(r.to) && r.to < r.from) return '«До» менше, ніж «Від»';
    if (has(r.adj) && (!Number.isInteger(r.adj) || Math.abs(r.adj) > MAX)) return '«± шт» має бути цілим числом';
    if (has(r.price) && !(r.price >= 0 && r.price <= MAX)) return 'Перевірте свій тариф';
    if (rowQty(r) < 0) return 'Виходить менше нуля виробів';
    return null;
  }

  /* Розпочатий день (open): є лише початок, у підсумки не входить, доки його не завершено */
  function dayErrors(s, date, day) {
    const e = [];
    if (!validDate(date)) return ['Перевірте дату'];
    const rate = rateFor(s, date);
    if (!rate) return ['Немає тарифів на цей місяць'];
    if (!day.open && day.pay !== 'v' && day.pay !== 's') e.push('Оберіть тип оплати');
    if (!isInt(day.repairs || 0)) e.push('Кількість ремонтів має бути цілим числом');
    day.rows.forEach((r, i) => {
      const x = rowError(r, day.open ? 's' : day.pay) || (rate.kinds.some(k => k.name === r.kind) ? null : `Немає тарифу для виду «${r.kind}»`);
      if (x) e.push((day.rows.length > 1 ? `Діапазон ${i + 1}: ` : '') + x);
    });
    if (day.open && !day.rows.length) e.push('Вкажіть, з якого номера починаєте');
    if (!day.open && day.pay === 'v' && !day.rows.length && !day.repairs) e.push('Додайте вироби або ремонти');
    return e;
  }

  function calcDay(s, date, day) {
    const rate = rateFor(s, date);
    if (!rate) return null;
    const wd = weekday(date);
    const c = wd === 5 ? rate.sat : wd === 6 ? rate.sun : 1;
    const cv = rate.onPieces ? c : 1, cs = rate.onDay ? c : 1, cr = rate.onRepairs ? c : 1;
    const byKind = {};
    let pcs = 0, v = 0;
    const rows = day.rows.map(r => {
      /* На ставці або в розпочатий день без «До» кількість невідома, тому 0, а не 1 */
      const noEnd = (day.open || day.pay === 's') && has(r.from) && !has(r.to);
      const qty = rowError(r, day.open ? 's' : day.pay) ? 0 : noEnd ? Math.max(0, r.adj || 0) : rowQty(r);
      const k = rate.kinds.find(k => k.name === r.kind);
      const price = has(r.price) ? r.price : k ? k.price : 0;
      const sum = round2(qty * price * cv);
      pcs += qty; v += sum; byKind[r.kind] = (byKind[r.kind] || 0) + qty;
      return { qty, price, sum };
    });
    v = round2(v);
    const rep = round2((day.repairs || 0) * rate.repair * cr);
    const st = round2(rate.day * cs);
    const isS = day.pay === 's';
    return {
      rate, coef: c, rows, pcs, byKind, isS,
      pieces: isS ? 0 : v, repairs: isS ? 0 : rep, fixed: isS ? st : 0,
      total: isS ? st : round2(v + rep),
      asPieces: round2(v + rep), asFixed: st,
      worked: isS || pcs > 0 || (day.repairs || 0) > 0
    };
  }

  function sum(s, from, to) {
    const a = { total: 0, pieces: 0, repairs: 0, fixed: 0, days: 0, daysV: 0, daysS: 0, pcs: 0, pcsV: 0, pcsS: 0, repairsN: 0, kinds: {}, kindDays: {}, lost: 0, lostDays: 0 };
    for (const d of Object.keys(s.days)) {
      if ((from && d < from) || (to && d > to)) continue;
      const day = s.days[d];
      if (day.open) continue;
      const c = calcDay(s, d, day);
      if (!c) continue;
      a.total += c.total; a.pieces += c.pieces; a.repairs += c.repairs; a.fixed += c.fixed;
      a.pcs += c.pcs; a.repairsN += day.repairs || 0;
      if (c.worked) a.days++;
      if (c.isS) {
        a.daysS++; a.pcsS += c.pcs;
        if (c.asPieces > c.asFixed) { a.lost += c.asPieces - c.asFixed; a.lostDays++; }
      } else {
        if (c.worked) a.daysV++;
        a.pcsV += c.pcs;
        for (const k in c.byKind) if (c.byKind[k] > 0) { a.kinds[k] = (a.kinds[k] || 0) + c.byKind[k]; a.kindDays[k] = (a.kindDays[k] || 0) + 1; }
      }
    }
    for (const k of ['total', 'pieces', 'repairs', 'fixed', 'lost']) a[k] = round2(a[k]);
    a.avg = a.days ? round2(a.total / a.days) : 0;
    return a;
  }

  function range(period, d) {
    if (period === 'day') return [d, d];
    if (period === 'week') return [weekStart(d), addDays(weekStart(d), 6)];
    if (period === 'month') return [monthOf(d) + '-01', monthEnd(monthOf(d))];
    if (period === 'year') return [d.slice(0, 4) + '-01-01', d.slice(0, 4) + '-12-31'];
    return [null, null];
  }

  /* Чи є ці номери в інших записах тієї самої серії */
  function overlaps(s, date, rows, skipDate) {
    const out = [], span = r => [r.from, has(r.to) ? r.to : r.from];
    const ok = r => has(r.series) && has(r.from) && !rowError(r, 'v');
    rows.forEach((r, i) => {
      if (!ok(r)) return;
      const [a, b] = span(r);
      const test = (q, d) => {
        if (!ok(q) || String(q.series) !== String(r.series)) return;
        const [x, y] = span(q);
        if (a <= y && x <= b) out.push({ i, date: d, from: Math.max(a, x), to: Math.min(b, y), kind: q.kind });
      };
      rows.slice(0, i).forEach(q => test(q, date));
      for (const d in s.days) if (d !== skipDate && d !== date) s.days[d].rows.forEach(q => test(q, d));
    });
    return out;
  }

  /* Прогноз: зароблене + середнє за день × скільки днів лишилося */
  function forecast(s, ym, now) {
    const a = sum(s, ym + '-01', monthEnd(ym)), g = s.goals[ym] || {};
    const cur = monthOf(now);
    let left = 0;
    if (ym === cur) {
      const dayN = Number(now.slice(8)), dim = daysInMonth(ym);
      left = g.days ? Math.max(0, g.days - a.days) : Math.round(a.days / dayN * (dim - dayN));
    }
    return { a, goal: g.sum || 0, plan: g.days || 0, left, current: ym === cur, value: a.days >= 3 ? round2(a.total + a.avg * left) : null };
  }

  const api = { round2, pad, toUTC, fromUTC, today, validDate, addDays, addMonths, weekday, weekStart, monthOf, monthEnd, daysInMonth, empty, rateFor, monthReady, previousRate, has, isInt, rowQty, rowBlank, rowError, dayErrors, calcDay, sum, range, overlaps, forecast };
  root.Core = api;
  if (typeof module !== 'undefined') module.exports = api;
})(typeof self !== 'undefined' ? self : globalThis);
