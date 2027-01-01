/* Облік виробів: екрани та дії. */
(function () {
  'use strict';
  const C = self.Core, St = self.Store, X = self.Excel;
  const DEMO = !!self.OBLIK_DEMO, VERSION = '1.4.0';
  const $ = id => document.getElementById(id);
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const nf = (n, d = 0) => new Intl.NumberFormat('uk-UA', { minimumFractionDigits: d, maximumFractionDigits: 2 }).format(n);
  const money = n => nf(n, 2), uah = n => money(n) + '\u00a0грн';
  const short = n => n >= 1e6 ? nf(Math.round(n / 1e4) / 100) + ' млн' : n >= 1e4 ? nf(Math.round(n / 1000)) + ' тис' : nf(Math.round(n));
  const plural = (n, a, b, c) => { const x = Math.abs(n) % 100, y = x % 10; return x > 10 && x < 20 ? c : y === 1 ? a : y > 1 && y < 5 ? b : c; };
  const days = n => `${n} ${plural(n, 'день', 'дні', 'днів')}`;
  const WD = ['пн', 'вт', 'ср', 'чт', 'пт', 'сб', 'нд'];
  const WDF = ['понеділок', 'вівторок', 'середа', 'четвер', 'пʼятниця', 'субота', 'неділя'];
  const MON = ['січень', 'лютий', 'березень', 'квітень', 'травень', 'червень', 'липень', 'серпень', 'вересень', 'жовтень', 'листопад', 'грудень'];
  const MG = ['січня', 'лютого', 'березня', 'квітня', 'травня', 'червня', 'липня', 'серпня', 'вересня', 'жовтня', 'листопада', 'грудня'];
  const MS = ['Січ', 'Лют', 'Бер', 'Кві', 'Тра', 'Чер', 'Лип', 'Сер', 'Вер', 'Жов', 'Лис', 'Гру'];
  const mIdx = d => Number(d.slice(5, 7)) - 1;
  const cap = s => s[0].toUpperCase() + s.slice(1);
  const mName = ym => `${cap(MON[mIdx(ym)])} ${ym.slice(0, 4)}`;
  const dName = d => `${Number(d.slice(8))} ${MG[mIdx(d)]}`;
  const dNum = d => `${d.slice(8)}.${d.slice(5, 7)}.${d.slice(0, 4)}`;
  const ser = s => /^\d+$/.test(s) ? 'Prod' + s : s;
  const P = {
    plus: 'M12 5v14M5 12h14', minus: 'M5 12h14', left: 'M15 5l-7 7 7 7', right: 'M9 5l7 7-7 7', close: 'M6 6l12 12M18 6L6 18',
    home: 'M4 11l8-7 8 7v9h-5v-6H9v6H4z', list: 'M8 6h12M8 12h12M8 18h12M4 6h.01M4 12h.01M4 18h.01', chart: 'M5 20v-7M12 20V5M19 20v-10',
    more: 'M4 7h9M17 7h3M4 17h3M11 17h9M15 5v4M9 15v4', trash: 'M5 7h14M10 7V4h4v3M7 7l1 13h8l1-13', back: 'M20 6H9l-6 6 6 6h11zM12 10l4 4M16 10l-4 4', face: 'M4 8V4h4M16 4h4v4M20 16v4h-4M8 20H4v-4M9 10v1M15 10v1M9 15c2 1.5 4 1.5 6 0'
  };
  P.check = 'M5 13l5 5 9-11'; P.down = 'M6 9l6 6 6-6'; P.cal = 'M5 6h14v14H5zM5 10h14M9 3v4M15 3v4';
  const ic = n => `<svg class="i" viewBox="0 0 24 24" aria-hidden="true"><path d="${P[n]}"/></svg>`;
  const num = v => { const t = String(v ?? '').replace(/[\s\u00a0\u202f]/g, '').replace(',', '.'); if (t === '') return null; const n = Number(t); return Number.isFinite(n) ? n : NaN; };
  const big = n => { const [a, b] = money(n).split(','); return `${a}<i>,${b} грн</i>`; };
  const val = v => C.has(v) && !Number.isNaN(v) ? String(v).replace('.', ',') : '';
  const clone = o => JSON.parse(JSON.stringify(o));
  const standalone = () => matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;
  const iOS = /iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);

  let S = null;                       // збережений стан
  let ui = { tab: 'home', period: 'month', date: C.today(), month: C.monthOf(C.today()), gran: 'day', metric: 'money', end: C.today(), sel: null };
  let sheet = null, under = [];       // відкрите вікно та вікна під ним
  let tabs = ['home'];                // пройдені розділи, щоб «назад» повертало на попередній
  let real = null, waiting = null, installEvt = null, lockInfo = null, locked = false, hiddenAt = 0, busy = false;

  /* ---------- Збереження ---------- */
  async function commit(fn, opt = {}) {
    if (busy) return false;
    busy = true;
    const n = clone(S), prev = S.rev;
    try {
      fn(n); n.rev = prev + 1;
      if (!opt.quiet) n.settings.changes = (n.settings.changes || 0) + 1;
      if (!real) await St.save(n, prev, opt.snap);
      S = n; return true;
    } catch (e) {
      if (e.code === 'conflict') { S = await St.get('state') || C.empty(); dropSheets(); render(); toast('Дані змінено в іншому вікні. Показую свіжі, повторіть дію.'); }
      else ask('Не вдалося зберегти', e.name === 'QuotaExceededError' ? 'На телефоні закінчилося місце. Звільніть памʼять і спробуйте ще раз.' : 'Телефон не записав дані. Введене лишилося на екрані, спробуйте ще раз.', [['Зрозуміло', 1, 'main']]);
      return false;
    } finally { busy = false; }
  }

  /* ---------- Повідомлення ---------- */
  let tt;
  function toast(text, label, act) {
    clearTimeout(tt);
    $('toast').innerHTML = `<div><span>${esc(text)}</span>${label ? `<button>${esc(label)}</button>` : ''}</div>`;
    if (label) $('toast').querySelector('button').onclick = () => { $('toast').innerHTML = ''; act(); };
    tt = setTimeout(() => { $('toast').innerHTML = ''; }, label ? 8000 : 4000);
  }
  let askDone = null;
  function ask(title, text, buttons) {
    if (askDone) askDone(null);
    return new Promise(ok => {
      const back = document.activeElement;
      $('ask').innerHTML = `<div role="alertdialog" aria-modal="true" aria-labelledby="aT"><h3 id="aT">${esc(title)}</h3><p>${esc(text)}</p>${buttons.map((b, i) => `<button class="btn w ${b[2] || ''}" data-i="${i}">${esc(b[0])}</button>`).join('')}</div>`;
      $('ask').hidden = false;
      askDone = v => { askDone = null; $('ask').hidden = true; $('ask').innerHTML = ''; if (back && back.isConnected) back.focus({ preventScroll: true }); ok(v); };
      $('ask').onclick = e => { const b = e.target.closest('[data-i]'); if (b) askDone(buttons[b.dataset.i][1]); };
      $('ask').querySelector('button').focus();
    });
  }

  /* ---------- Екрани ---------- */
  const TABS = [['home', 'Підсумок', 'home'], ['days', 'Записи', 'list'], null, ['stats', 'Історія', 'chart'], ['more', 'Ще', 'more']];
  function render() {
    syncNav();
    if (!S.rates.length) { $('tabs').hidden = true; $('app').innerHTML = welcome(); return; }
    $('tabs').hidden = false;
    $('tabs').innerHTML = TABS.map(t => t ? `<button data-a="tab" data-v="${t[0]}"${ui.tab === t[0] ? ' aria-current="page"' : ''}>${ic(t[2])}${t[1]}</button>` : S.days[C.today()] && S.days[C.today()].open ? `<button class="add" data-a="add" aria-label="Завершити день">${ic('check')}</button>` : `<button class="add" data-a="add" aria-label="Додати запис">${ic('plus')}</button>`).join('');
    $('app').innerHTML = { home, days: daysView, stats, more }[ui.tab]();
    if (ui.tab === 'stats') drawChart();
  }

  function installNote(first) {
    if (standalone() || DEMO || real) return '';
    return `<div class="note"><h3>Спершу додайте на головний екран</h3><p>${iOS ? 'На iPhone застосунок з головного екрана має власне сховище. Записи, зроблені тут, у браузері, туди не перейдуть.' : 'Так дані зберігатимуться надійніше, а застосунок відкриватиметься без інтернету.'}</p><div class="row"><button class="btn" data-a="install">Як це зробити</button></div></div>`;
  }
  function welcome() {
    return `<div class="top"><h1>Облік виробів</h1><p style="margin-top:8px;max-width:34em">Вироби, ремонти й заробіток за кожен день. Усе зберігається лише на вашому телефоні.</p></div>
    <div class="pad">${installNote()}<h2>З чого почати</h2><p>Вкажіть свої тарифи на ${esc(MON[mIdx(C.today())])}. Без них заробіток не порахувати.</p>
    <button class="btn main w" data-a="rates" data-v="${C.monthOf(C.today())}">Вказати тарифи</button>
    <button class="btn w" data-a="import">Відновити з файлу Excel</button>
    ${DEMO ? '<button class="btn w" data-a="sample">Заповнити вигаданим прикладом</button>' : '<button class="btn w" data-a="demoOn">Подивитися демо</button>'}${waiting ? '<button class="btn w" data-a="update">Оновити застосунок</button>' : ''}<p class="mut" style="margin-top:24px">Версія ${VERSION}</p></div>`;
  }

  const PER = [['day', 'День'], ['week', 'Тиждень'], ['month', 'Місяць'], ['year', 'Рік'], ['all', 'Усе']];
  function periodName(p, d) {
    if (p === 'day') return `${dName(d)}, ${WD[C.weekday(d)]}`;
    if (p === 'week') { const [a, b] = C.range('week', d); return `${Number(a.slice(8))}${a.slice(5, 7) === b.slice(5, 7) ? '' : ' ' + MG[mIdx(a)]} – ${dName(b)}`; }
    if (p === 'month') return mName(C.monthOf(d));
    if (p === 'year') return d.slice(0, 4) + ' рік';
    return 'Весь період';
  }
  const move = (p, d, n) => p === 'day' ? C.addDays(d, n) : p === 'week' ? C.addDays(d, 7 * n) : (() => { const m = C.addMonths(C.monthOf(d), p === 'year' ? 12 * n : n); return m + '-' + C.pad(Math.min(Number(d.slice(8)), C.daysInMonth(m))); })();

  function backupDue() {
    const s = S.settings, n = Object.keys(S.days).length;
    if (!s.remind || !s.changes || !n || DEMO || real) return null;
    if (!s.lastBackup) return n >= 2 ? 'Копії ще немає' : null;
    const ago = Math.round((C.toUTC(C.today()) - C.toUTC(s.lastBackup)) / 864e5);
    return ago >= s.remind ? `Остання копія: ${dName(s.lastBackup)}` : null;
  }

  function home() {
    const [f, t] = C.range(ui.period, ui.date), a = C.sum(S, f, t), mix = [['v', 'Вироби', a.pieces], ['r', 'Ремонти', a.repairs], ['s', 'Ставка', a.fixed]];
    let tail = '';
    const due = backupDue(), ym = C.monthOf(C.today());
    const kinds = Object.keys(a.kinds).sort((x, y) => a.kinds[y] - a.kinds[x]);
    let h = `<div class="top"><h1>Підсумок</h1><div class="seg" role="group" aria-label="Період">${PER.map(p => `<button data-a="period" data-v="${p[0]}" aria-pressed="${ui.period === p[0]}">${p[1]}</button>`).join('')}</div>
      ${ui.period === 'all' ? '' : `<div class="nav"><button data-a="shift" data-v="-1" aria-label="Назад">${ic('left')}</button><b>${esc(periodName(ui.period, ui.date))}<input type="date" data-c="homeDate" value="${ui.date}" aria-label="Обрати дату"></b><button data-a="shift" data-v="1" aria-label="Вперед">${ic('right')}</button></div>`}
      <div class="big">${big(a.total)}</div><p>${a.days ? `${days(a.days)} роботи${a.days > 1 ? `, у середньому ${uah(a.avg)}` : ''}` : 'Завершених днів ще немає'}</p></div><div class="pad">`;
    if (due) tail += `<div class="note"><h3>Час зробити копію</h3><p>${esc(due)}. Якщо видалити застосунок або втратити телефон, записи зникнуть.</p><div class="row"><button class="btn" data-a="export">Зберегти копію</button></div></div>`;
    h += openCards();
    if (!C.monthReady(S, ym)) h += `<div class="note"><h3>Новий місяць: ${esc(MON[mIdx(ym)])}</h3><p>Підтвердіть тарифи, щоб додавати записи.</p><div class="row"><button class="btn" data-a="rates" data-v="${ym}">Вказати тарифи</button></div></div>`;
    if (a.days) {
      h += `<div class="mix" aria-hidden="true">${mix.filter(m => m[2] > 0).map(m => `<i class="${m[0]}" style="flex:${m[2]}"></i>`).join('')}</div>
      <ul class="list">${mix.map(m => `<li><i class="dot ${m[0]}"></i><span>${m[1]}${m[0] === 'r' && a.repairsN ? ` <small>${a.repairsN} шт</small>` : m[0] === 's' && a.daysS ? ` <small>${days(a.daysS)}</small>` : ''}</span><b>${uah(m[2])}</b></li>`).join('')}</ul>
      <h2>Вироби</h2><ul class="list">${kinds.map(k => `<li><span>${esc(k)} <small>${days(a.kindDays[k])}${a.kindDays[k] > 1 ? `, по ${nf(Math.round(a.kinds[k] / a.kindDays[k] * 10) / 10)} за день` : ''}</small></span><b>${nf(a.kinds[k])} шт</b></li>`).join('')}
      ${a.pcsS ? `<li><span>У дні ставки <small>${days(a.daysS)}</small></span><b>${nf(a.pcsS)} шт</b></li>` : ''}<li><span>Разом</span><b>${nf(a.pcs)} шт</b></li></ul>`;
      if (a.lost > 0) h += `<div class="note"><h3>За виробіток вийшло б більше</h3><p>${days(a.lostDays)} на ставці: різниця ${uah(a.lost)}. Рахую за внесеними виробами й ремонтами.</p></div>`;
    }
    if (ui.period === 'month') h += goalCard(C.monthOf(ui.date));
    h += tail;
    if (!Object.keys(S.days).length) h += `<div class="empty"><h3>Записів ще немає</h3><p>Натисніть жовту кнопку «+», коли починаєте роботу.</p></div>`;
    return h + '</div>';
  }

  const startText = x => x.rows.map(r => `${esc(r.kind)} ${C.has(r.series) ? esc(ser(r.series)) : ''} ${C.has(r.from) ? `від ${r.from}${C.has(r.to) ? ` до ${r.to}` : ''}` : ''}`.replace(/\s+/g, ' ').trim()).join('; ');
  const openDays = () => Object.keys(S.days).filter(d => S.days[d].open).sort();
  function openCards() {
    return openDays().map(d => `<div class="note sunny"><h3>${d === C.today() ? 'Робочий день триває' : `${cap(dName(d))}: день не завершено`}</h3><p>${startText(S.days[d])}</p><div class="row"><button class="btn" data-a="open" data-v="${d}">Завершити день</button></div></div>`).join('');
  }

  function goalCard(ym) {
    const f = C.forecast(S, ym, C.today());
    if (!f.goal && !(f.current && f.value !== null)) return f.current || ym > C.monthOf(C.today()) ? `<h2>Ціль</h2><p class="mut">Задайте суму на місяць, і тут буде видно, скільки лишилося.</p><button class="btn w" data-a="goal" data-v="${ym}">Задати ціль</button>` : '';
    const p = f.goal ? Math.min(100, f.a.total / f.goal * 100) : 0, rest = Math.max(0, C.round2(f.goal - f.a.total));
    let h = `<h2>${f.goal ? 'Ціль і прогноз' : 'Прогноз'}</h2>`;
    if (f.goal) h += `<b>${rest ? `Лишилося ${uah(rest)}` : 'Ціль виконано'}</b><div class="bar" role="img" aria-label="Виконано ${Math.round(p)}%"><i style="width:${p}%"></i></div><p class="mut">${Math.round(f.a.total / f.goal * 100)}% від ${uah(f.goal)}</p>`;
    if (f.current) {
      const l = [];
      if (f.value !== null) l.push(`<li><span>Прогноз на кінець місяця</span><b>${uah(f.value)}</b></li>`);
      if (f.value !== null || f.plan) l.push(`<li><span>Робочих днів попереду${f.plan ? '' : ' <small>за вашим темпом</small>'}</span><b>${f.left}</b></li>`);
      if (rest && f.left) l.push(`<li><span>Потрібно на день</span><b>${uah(C.round2(rest / f.left))}</b></li>`);
      if (f.value === null) l.push('<li><span class="mut">Прогноз зʼявиться після трьох робочих днів</span></li>');
      h += `<ul class="list">${l.join('')}</ul>`;
    }
    return h + `<button class="btn w" data-a="goal" data-v="${ym}">${f.goal ? 'Змінити ціль' : 'Задати ціль'}</button>`;
  }

  function daysView() {
    const ym = ui.month, a = C.sum(S, ym + '-01', C.monthEnd(ym)), first = C.weekday(ym + '-01'), now = C.today();
    const ds = Object.keys(S.days).filter(d => C.monthOf(d) === ym).sort().reverse();
    let cells = '<i></i>'.repeat(first);
    for (let i = 1; i <= C.daysInMonth(ym); i++) {
      const d = `${ym}-${C.pad(i)}`, x = S.days[d], c = x && C.calcDay(S, d, x);
      cells += `<button data-a="open" data-v="${d}" class="${x ? (x.open ? 'iso' : c.isS ? 'iss' : 'isv') : ''}${d === now ? ' now' : d > now ? ' fut' : ''}" aria-label="${dName(d)}${!x ? ', немає запису' : x.open ? ', не завершено' : `, ${c.isS ? 'ставка' : 'виробіток'}, ${uah(c.total)}`}">${i}${x ? `<em>${x.open ? '…' : nf(Math.round(c.total))}</em>` : ''}</button>`;
    }
    return `<div class="top"><h1>Записи</h1><div class="nav"><button data-a="month" data-v="-1" aria-label="Попередній місяць">${ic('left')}</button><b>${esc(mName(ym))}</b><button data-a="month" data-v="1" aria-label="Наступний місяць">${ic('right')}</button></div><p style="text-align:center;margin-top:6px">${days(a.days)}, ${uah(a.total)}</p></div>
    <div class="pad"><div class="cal">${WD.map(w => `<small>${w}</small>`).join('')}${cells}</div><div class="key"><span><i class="dot v"></i>Виробіток</span><span><i class="dot s"></i>Ставка</span><span><i class="dot o"></i>Не завершено</span></div>
    ${ds.length ? [...new Set(ds.map(C.weekStart))].map(w => { const f = w < ym + '-01' ? ym + '-01' : w, e = C.addDays(w, 6), t = e > C.monthEnd(ym) ? C.monthEnd(ym) : e; return `<div class="wk"><h2>${Number(f.slice(8))}${f === t ? '' : '–' + Number(t.slice(8))} ${MG[mIdx(ym)]}</h2><b>${uah(C.sum(S, f, t).total)}</b></div>${ds.filter(d => C.weekStart(d) === w).map(dayRow).join('')}`; }).join('') : `<div class="empty"><h3>Цього місяця порожньо</h3><p>Торкніться дня в календарі, щоб додати запис.</p></div>`}</div>`;
  }
  function rowText(r, c, many) {
    const q = C.has(r.from) ? `${r.from}${C.has(r.to) && r.to !== r.from ? '–' + r.to : ''}` : '';
    if (C.has(r.from) && !C.has(r.to) && !c.qty) return `${esc(r.kind)} ${C.has(r.series) ? `<strong>${esc(ser(r.series))}</strong> ` : ''}від ${r.from}`;
    return `${[esc(r.kind), C.has(r.series) ? `<strong>${esc(ser(r.series))}</strong>` : '', q && `<span class="nb">${q}</span>`].filter(Boolean).join(' ')}${c.qty || q ? `, <span class="nb">${nf(c.qty)} шт</span>` : ''}`;
  }
  function dayRow(d) {
    const x = S.days[d], c = C.calcDay(S, d, x);
    if (x.open) return `<button class="day" data-a="open" data-v="${d}"><span class="d o">${Number(d.slice(8))}<small>${WD[C.weekday(d)]}</small></span><span class="m"><span>${startText(x)}</span>${x.repairs ? `<span>Ремонти: ${x.repairs}</span>` : ''}${x.note ? `<span>${esc(x.note)}</span>` : ''}</span><span class="g"><small>не завершено</small></span></button>`;
    return `<button class="day" data-a="open" data-v="${d}"><span class="d ${c.isS ? 's' : 'v'}">${Number(d.slice(8))}<small>${WD[C.weekday(d)]}</small></span><span class="m">${x.rows.map((r, i) => `<span>${rowText(r, c.rows[i])}</span>`).join('')}${x.repairs ? `<span>Ремонти: ${x.repairs}${c.isS ? ', входять у ставку' : ''}</span>` : ''}${!x.rows.length && !x.repairs ? '<span>Без виробів</span>' : ''}${x.note ? `<span>${esc(x.note)}</span>` : ''}</span><span class="g">${money(c.total)}<br><small>${c.isS ? 'ставка' : 'виробіток'}${c.coef !== 1 ? ' ×' + nf(c.coef) : ''}</small></span></button>`;
  }

  /* ---------- Історія ---------- */
  const GR = { day: ['Дні', 31], week: ['Тижні', 26], month: ['Місяці', 24] };
  function series() {
    const out = [], n = GR[ui.gran][1];
    for (let i = n - 1; i >= 0; i--) {
      let f, t, name, tick;
      if (ui.gran === 'day') { f = t = C.addDays(ui.end, -i); name = `${dName(f)}, ${WD[C.weekday(f)]}`; tick = `${f.slice(8)}.${f.slice(5, 7)}`; }
      else if (ui.gran === 'week') { [f, t] = C.range('week', C.addDays(ui.end, -7 * i)); name = periodName('week', f); tick = `${f.slice(8)}.${f.slice(5, 7)}`; }
      else { const m = C.addMonths(C.monthOf(ui.end), -i); [f, t] = C.range('month', m + '-01'); name = mName(m); tick = MS[mIdx(m)]; }
      const a = C.sum(S, f, t);
      out.push({ f, name, tick, a, parts: ui.metric === 'money' ? [['v', a.pieces], ['r', a.repairs], ['s', a.fixed]] : [['v', a.pcsV], ['s', a.pcsS]], total: ui.metric === 'money' ? a.total : a.pcs });
    }
    return out;
  }
  function stats() {
    const d = series(), m = ui.metric === 'money', live = [...d].reverse().filter(x => x.a.days);
    return `<div class="top"><h1>Історія</h1><div class="seg" role="group" aria-label="Крок">${Object.keys(GR).map(k => `<button data-a="gran" data-v="${k}" aria-pressed="${ui.gran === k}">${GR[k][0]}</button>`).join('')}</div>
    <div class="nav"><button data-a="window" data-v="-1" aria-label="Раніше">${ic('left')}</button><b>${esc(ui.gran === 'month' ? `${MS[mIdx(d[0].f)]} ${d[0].f.slice(0, 4)} – ${MS[mIdx(ui.end)]} ${ui.end.slice(0, 4)}` : `${dNum(d[0].f).slice(0, 5)} – ${dNum(ui.end)}`)}</b><button data-a="window" data-v="1" aria-label="Пізніше"${ui.end >= C.today() ? ' disabled' : ''}>${ic('right')}</button></div></div>
    <div class="pad"><div class="seg" style="margin-top:16px" role="group" aria-label="Показник"><button data-a="metric" data-v="money" aria-pressed="${m}">Заробіток</button><button data-a="metric" data-v="pcs" aria-pressed="${!m}">Вироби</button></div>
    <div class="read" id="read" aria-live="polite"></div><div class="chart" id="chart"></div>
    <div class="key">${(m ? [['v', 'Вироби'], ['r', 'Ремонти'], ['s', 'Ставка']] : [['v', 'У дні виробітку'], ['s', 'У дні ставки']]).map(k => `<span><i class="dot ${k[0]}"></i>${k[1]}</span>`).join('')}</div>
    ${live.length ? `<table class="hist"><thead><tr><th scope="col">${{ day: 'День', week: 'Тиждень з', month: 'Місяць' }[ui.gran]}</th>${ui.gran === 'day' ? '' : '<th scope="col">Дні</th>'}<th scope="col">Шт</th><th scope="col">Грн</th></tr></thead><tbody>${live.map(x => `<tr><td>${ui.gran === 'month' ? `${MS[mIdx(x.f)]} ${x.f.slice(0, 4)}` : ui.gran === 'week' ? dNum(x.f) : `${dNum(x.f).slice(0, 5)}, ${WD[C.weekday(x.f)]}`}</td>${ui.gran === 'day' ? '' : `<td>${x.a.days}</td>`}<td>${nf(x.a.pcs)}</td><td>${money(x.a.total)}</td></tr>`).join('')}</tbody></table>` : '<div class="empty"><h3>Записів за цей час немає</h3></div>'}</div>`;
  }
  function drawChart() {
    const box = $('chart'); if (!box) return;
    const d = series(), W = box.clientWidth, H = 230, top = 10, bot = 26, base = H - bot, n = d.length, max = Math.max(...d.map(x => x.total), 1);
    const mag = 10 ** Math.floor(Math.log10(max)), st = [1, 2, 2.5, 5, 10].map(k => k * mag / 2).find(k => max / k <= 4) || mag, hi = Math.ceil(max / st) * st;
    const L = 52, sw = (W - L) / n, bw = Math.min(24, Math.max(3, sw - 2)), y = v => base - v / hi * (base - top);
    let s = '';
    const at = ui.sel !== null && d[ui.sel] ? ui.sel : d.reduce((a, x, i) => x.a.days ? i : a, -1);
    if (at >= 0) s += `<rect class="sel" x="${L + at * sw}" y="0" width="${sw}" height="${base}"/>`;
    for (let v = 0; v <= hi + 1e-9; v += st) s += `<line x1="${L}" x2="${W}" y1="${y(v)}" y2="${y(v)}" stroke="var(--line)"/><text x="${L - 8}" y="${y(v) + 4}" text-anchor="end">${v >= 1000 ? nf(v / 1000) + ' тис' : nf(v)}</text>`;
    const every = Math.ceil(56 / sw);
    d.forEach((x, i) => {
      const bx = L + i * sw + (sw - bw) / 2; let acc = 0; const ps = x.parts.filter(p => p[1] > 0);
      ps.forEach((p, j) => {
        const y0 = y(acc) - (j ? 2 : 0), y1 = y(acc += p[1]), h = Math.max(1, y0 - y1), last = j === ps.length - 1, r = last ? Math.min(4, bw / 2, h) : 0;
        s += `<path fill="var(--${p[0]})" d="M${bx} ${y1 + h}V${y1 + r}q0 ${-r} ${r} ${-r}h${bw - 2 * r}q${r} 0 ${r} ${r}V${y1 + h}z"/>`;
      });
      if ((n - 1 - i) % every === 0) s += `<text x="${Math.min(W - 18, L + i * sw + sw / 2)}" y="${H - 6}" text-anchor="middle">${x.tick}</text>`;
      s += `<rect class="hit" data-a="bar" data-v="${i}" x="${L + i * sw}" y="0" width="${sw}" height="${H}"/>`;
    });
    box.innerHTML = `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Графік: ${ui.metric === 'money' ? 'заробіток' : 'вироби'}. Ті самі числа в таблиці нижче.">${s}</svg>`;
    const x = d[at];
    $('read').innerHTML = x ? `<small>${esc(x.name)}</small><br><b>${ui.metric === 'money' ? uah(x.total) : nf(x.total) + ' шт'}</b>${ui.metric === 'money' ? '' : ` <small>${Object.keys(x.a.kinds).map(k => `${esc(k)}: ${nf(x.a.kinds[k])}`).join(', ')}</small>`}` : '';
  }

  /* ---------- Ще ---------- */
  function more() {
    const s = S.settings, go = (a, t, d, v = '') => `<button class="go" data-a="${a}" data-v="${v}"><span>${t}<small>${d}</small></span>${ic('right')}</button>`;
    return `<div class="top"><h1>Ще</h1></div><div class="pad">${installNote()}
    <h2>Копія даних</h2><p class="mut">${s.lastBackup ? `Остання копія: ${dName(s.lastBackup)} ${s.lastBackup.slice(0, 4)}` : 'Копії ще немає'}. Файл Excel без пароля, зберігайте його в надійному місці.</p>
    <button class="btn main w" data-a="export">Зберегти копію в Excel</button><button class="btn w" data-a="import">Завантажити з Excel</button>
    ${go('remind', 'Нагадування про копію', s.remind ? `Раз на ${s.remind} ${plural(s.remind, 'день', 'дні', 'днів')}` : 'Вимкнено')}
    ${go('snaps', 'Автоматичні точки відновлення', 'Повернути дані, якщо щось видалили помилково')}
    <h2>Розрахунок</h2>${go('rateList', 'Тарифи', 'Вироби, ремонти, ставка, вихідні')}${go('goal', 'Ціль на місяць', 'Сума й кількість робочих днів', C.monthOf(C.today()))}
    <h2>Захист</h2>${go('security', 'PIN-код і Face ID', lockInfo ? (lockInfo.cred ? 'PIN і біометрію ввімкнено' : 'PIN увімкнено') : 'Вимкнено')}
    <h2>Застосунок</h2>${waiting ? go('update', 'Оновити застосунок', 'Є нова версія, записи залишаться') : ''}${standalone() ? '' : go('install', 'Додати на головний екран', 'Інструкція для iPhone та Android')}${go('help', 'Як користуватися', 'Записи, тарифи, копії')}${DEMO ? '' : real ? go('demoOff', 'Вийти з демо', 'Повернутися до своїх записів') : go('demoOn', 'Демо', 'Вигадані дані, ваші записи не зміняться')}
    <button class="go red" data-a="wipe"><span style="color:var(--err)">Стерти всі дані<small>З цього телефона, без можливості повернути</small></span></button><p class="mut" style="margin-top:20px">Версія ${VERSION}</p></div>`;
  }

  /* ---------- Вікна ---------- */
  let lastFocus = null;
  function openSheet(o) { $('toast').innerHTML = ''; if (!sheet) lastFocus = document.activeElement; else under.push(sheet); sheet = o; $('sheet').style.transform = ''; $('sheet').hidden = false; drawSheet(); document.body.style.overflow = 'hidden'; $('sheet').classList.remove('in'); void $('sheet').offsetWidth; $('sheet').classList.add('in'); const f = o.focus && $(o.focus()); (f || $('sheet').querySelector('h1')).focus({ preventScroll: true }); syncNav(); }
  function drawSheet() {
    const keep = $('sheet').querySelector('.sb'), y = keep ? keep.scrollTop : 0;
    $('sheet').innerHTML = `<div class="sh"><h1 tabindex="-1" id="shT">${sheet.over ? `<small>${sheet.over()}</small>` : ''}${esc(sheet.title())}${sheet.date ? `${ic('cal')}<input type="date" data-f="date" id="f-date" value="${sheet.date()}" min="2000-01-01" max="2099-12-31" aria-label="Змінити дату">` : ''}</h1><button data-a="close" aria-label="Закрити">${ic('close')}</button></div><div class="sb">${sheet.body()}</div>${sheet.foot ? `<div class="sf">${sheet.foot()}</div>` : ''}`;
    $('sheet').setAttribute('role', 'dialog'); $('sheet').setAttribute('aria-modal', 'true'); $('sheet').setAttribute('aria-labelledby', 'shT');
    $('sheet').querySelector('.sb').scrollTop = y;
    if (sheet.after) sheet.after();
  }
  async function closeSheet(force) {
    if (!sheet) return;
    const it = sheet;
    if (!force && it.dirty && it.dirty() && !await ask('Закрити без збереження?', 'Внесені зміни зникнуть.', [['Продовжити редагування', 0, 'main'], ['Закрити', 1, 'red']])) return syncNav();
    if (sheet !== it) return;
    if (it.date) draft(null);
    if (under.length) { sheet = under.pop(); $('sheet').style.transform = ''; drawSheet(); $('sheet').querySelector('h1').focus({ preventScroll: true }); return syncNav(); }
    dropSheets();
    if (lastFocus && lastFocus.isConnected) lastFocus.focus({ preventScroll: true });
    syncNav();
  }
  function dropSheets() { sheet = null; under = []; $('sheet').hidden = true; $('sheet').innerHTML = ''; $('sheet').style.transform = ''; document.body.style.overflow = ''; }
  const draft = v => { if (real) return; try { v ? localStorage.setItem('oblik-draft', JSON.stringify(v)) : localStorage.removeItem('oblik-draft'); } catch (e) { /* сховище недоступне */ } };
  const field = (label, key, v, o = {}) => `<label class="f${o.opt ? ' opt' : ''}">${label}<input data-f="${key}" id="f-${key}" value="${esc(o.raw ? v ?? '' : val(v))}" type="${o.type || 'text'}" ${o.type ? '' : `inputmode="${o.mode || 'numeric'}"`} autocomplete="off" placeholder="${esc(o.ph || ' ')}" ${o.extra || ''}>${o.hint ? `<em>${o.hint}</em>` : ''}</label>`;

  /* ---------- День ---------- */
  function openDay(d, recovered) {
    const old = S.days[d];
    let D = recovered || { date: d, orig: old ? d : null, open: !!(old && old.open), begin: !old && d === C.today(), pay: old ? old.pay : null, repairs: old ? old.repairs || null : null, note: old ? old.note || '' : '', rows: old ? clone(old.rows) : [] };
    const newRow = () => { const rt = C.rateFor(S, D.date); return { kind: rt ? rt.kinds[0].name : '', series: '', from: null, to: null, adj: null, price: null }; };
    if (!D.rows.length && !old) D.rows = [newRow()];
    if (old && !old.open && old.pay === 'v') D.rows.forEach(r => { if (C.has(r.from) && !C.has(r.to)) r.to = r.from; });
    const start = JSON.stringify(D), open = new Set();
    const clean = () => ({ ...(D.begin ? { open: true } : {}), pay: D.begin ? null : D.pay, repairs: D.repairs || 0, note: D.note.trim(), rows: D.rows.filter(r => !C.rowBlank(r)).map(r => ({ ...r, series: String(r.series || '').trim() })) });
    const recent = () => { const o = []; for (const k of Object.keys(S.days).sort().reverse()) { for (const r of S.days[k].rows) if (r.series && !o.includes(r.series)) o.push(r.series); if (o.length > 2) break; } return o.slice(0, 3); };
    let tried = false;
    const live = () => {
      const date = D.date, rate = C.validDate(date) ? C.rateFor(S, date) : null, x = clean(), c = rate ? C.calcDay(S, date, { ...x, rows: D.rows }) : null;
      const over = rate ? C.overlaps(S, date, D.rows, D.orig) : [];
      D.rows.forEach((r, i) => {
        const noEnd = D.pay !== 's' && C.has(r.from) && !C.has(r.to);
        if (D.begin) { const o = over.find(q => q.i === i), el = $('calc' + i); if (el) el.innerHTML = o ? `<div class="msg w">Номер ${o.from} вже внесено ${dName(o.date)}. Почати можна, але перевірте.</div>` : ''; return; }
        const e = C.rowBlank(r) ? null : C.rowError(r, D.pay) || (noEnd ? 'Вкажіть «До»' : null), typing = e && !tried && (noEnd || !C.has(r.from) || (C.has(r.to) && C.has(r.from)));
        const o = over.find(q => q.i === i), el = $('calc' + i); if (!el) return;
        el.innerHTML = `<div class="calc"><span>${c && !e ? nf(c.rows[i].qty) + ' шт' : '– шт'}</span><span>${!c || e ? '' : c.isS ? 'входить у ставку' : uah(c.rows[i].sum)}</span></div>${e && !typing ? `<div class="msg e">${esc(e)}</div>` : ''}${o ? `<div class="msg w">Номери ${o.from === o.to ? o.from : o.from + '–' + o.to} вже внесено ${o.date === date ? 'в іншому діапазоні цього дня' : dName(o.date)}. Зберегти можна, але перевірте.</div>` : ''}`;
      });
      const cmp = $('cmp');
      if (cmp) {
        const diff = c ? C.round2(c.asPieces - c.asFixed) : 0;
        $('payV').textContent = c ? uah(c.asPieces) : ''; $('payS').textContent = c ? uah(c.asFixed) : '';
        cmp.textContent = !c || !c.asPieces ? '' : diff === 0 ? 'Суми однакові' : diff > 0 ? `Виробіток вигідніший на ${uah(diff)}` : `Ставка вигідніша на ${uah(-diff)}`;
      }
      const errs = C.dayErrors(S, date, x);
      if (D.begin && !x.rows.some(r => C.has(r.from)) && !errs.length) errs.push('Вкажіть, з якого номера починаєте');
      if (!D.begin && D.pay !== 's') x.rows.forEach((r, i) => { if (C.has(r.from) && !C.has(r.to)) errs.push(`${x.rows.length > 1 ? `Діапазон ${i + 1}: ` : ''}Вкажіть «До»`); });
      const f = $('dayTotal');
      if (f) f.innerHTML = `<small>${c && c.coef !== 1 ? `Коефіцієнт ×${nf(c.coef)}` : 'За день'}</small><strong>${c && D.pay ? uah(c.total) : '–'}</strong>`; if (f && !D.pay) f.innerHTML = '<small>Оберіть тип оплати,<br>щоб завершити</small>'; if (f && !D.pay && !D.open) f.innerHTML = '<small>Оберіть<br>тип оплати</small>';
      const er = $('dayErr'); if (er) er.innerHTML = tried && errs.length ? errs.map(e => `<div class="msg e">${esc(e)}</div>`).join('') : '';
      if (JSON.stringify(D) !== start) draft(D);
      return errs;
    };
    openSheet({
      title: () => C.validDate(D.date) ? `${dName(D.date)}, ${WDF[C.weekday(D.date)]}` : 'Запис',
      over: () => D.open ? 'Завершення дня' : D.begin ? 'Початок дня' : D.orig ? 'Запис' : 'Новий запис', date: () => D.date,
      focus: () => { const i = D.rows.findIndex(r => C.has(r.from) && !C.has(r.to)); return D.open && i >= 0 ? `f-to.${i}` : D.begin ? 'f-series.0' : ''; },
      dirty: () => JSON.stringify(D) !== start,
      body: () => {
        const ok = C.validDate(D.date), rate = ok ? C.rateFor(S, D.date) : null;
        let h = '';
        if (!ok) return h + '<div class="msg e">Оберіть дату</div>';
        if (!D.orig && S.days[D.date]) return h + `<div class="note"><h3>За цей день уже є запис</h3><p>Один день, один запис. Відкрийте його, щоб додати діапазон.</p><div class="row"><button class="btn" data-a="dayGo" data-v="${D.date}">Відкрити запис</button></div></div>`;
        if (D.orig && D.orig !== D.date && S.days[D.date]) return h + `<div class="msg e">За ${dName(D.date)} вже є інший запис. Оберіть іншу дату.</div>`;
        if (!rate) return h + `<div class="note sunny"><h3>${cap(MON[mIdx(D.date)])}: тарифи ще не вказано</h3><p>Спершу підтвердіть тарифи на цей місяць.</p><div class="row"><button class="btn" data-a="dayRates">Вказати тарифи</button></div></div>`;
        if (!D.orig) h += `<div class="seg" role="group" aria-label="Що вносите"><button data-a="mode" data-v="1" aria-pressed="${!!D.begin}">Починаю день</button><button data-a="mode" data-v="" aria-pressed="${!D.begin}">Увесь день</button></div>`;
        const payBox = `<h2>Оплата за день</h2><div class="pay" role="group" aria-label="Тип оплати"><button class="pv" data-a="pay" data-v="v" aria-pressed="${D.pay === 'v'}">Виробіток<small id="payV"></small></button><button class="ps" data-a="pay" data-v="s" aria-pressed="${D.pay === 's'}">Ставка<small id="payS"></small></button></div><div id="cmp" class="cmp" role="status"></div>`;
        h += D.rows.map((r, i) => {
          const kinds = rate.kinds.map(k => k.name), more = !D.begin && (open.has(i) || C.has(r.adj) || C.has(r.price));
          if (r.kind && !kinds.includes(r.kind)) kinds.push(r.kind);
          return `<section class="box" aria-label="Діапазон ${i + 1}"><header><div class="chips" role="group" aria-label="Вид роботи">${kinds.map(k => `<button class="chip" data-a="kind" data-i="${i}" data-v="${esc(k)}" aria-pressed="${r.kind === k}">${esc(k)}</button>`).join('')}</div>${D.rows.length > 1 || (D.pay === 's' && !D.begin) ? `<button data-a="delRow" data-i="${i}" aria-label="Прибрати діапазон" style="width:44px;height:44px;display:grid;place-items:center">${ic('trash')}</button>` : ''}</header>
          <div class="${D.begin ? 'g2' : 'g3'}">${field('Серія', `series.${i}`, r.series, { raw: 1, extra: 'maxlength="30"' })}${field(D.begin ? 'З якого номера' : 'Від', `from.${i}`, r.from)}${D.begin ? '' : field('До', `to.${i}`, r.to)}</div>
          ${!r.series && recent().length ? `<div class="chips" style="margin-top:10px">${recent().map(s => `<button class="chip sm" data-a="series" data-i="${i}" data-v="${esc(s)}">${esc(ser(s))}</button>`).join('')}</div>` : ''}
          ${more ? `<div class="g2">${field('± шт', `adj.${i}`, r.adj, { mode: 'text', hint: 'брак: -2', opt: 1 })}${field('Свій тариф', `price.${i}`, r.price, { mode: 'decimal', hint: 'лише для цього рядка', opt: 1 })}</div>` : ''}
          <div id="calc${i}"></div>${D.begin ? '' : `<div class="key" style="margin-top:6px">${more ? '' : `<button class="link" data-a="moreRow" data-i="${i}">± шт або свій тариф</button>`}<button class="link" data-a="one" data-i="${i}">Один виріб</button></div>`}</section>`;
        }).join('');
        if (D.begin) return h + `<label class="f">Нотатка<textarea data-f="note" id="f-note" maxlength="2000">${esc(D.note)}</textarea></label><p class="mut" style="margin-top:14px">Решту внесете, коли закінчите: останній номер, ремонти й тип оплати. До того день у підсумки не входить.</p><div id="dayErr" role="alert"></div>`;
        h += `<button class="btn w" data-a="addRow">${ic('plus')} Додати діапазон</button>
        <div class="step" style="margin-top:20px"><button data-a="rep" data-v="-1" aria-label="Менше ремонтів">${ic('minus')}</button>${field('Ремонти, шт', 'repairs', D.repairs, { ph: '0' })}<button data-a="rep" data-v="1" aria-label="Більше ремонтів">${ic('plus')}</button></div>${payBox}
        <label class="f">Нотатка<textarea data-f="note" id="f-note" maxlength="2000">${esc(D.note)}</textarea></label><div id="dayErr" role="alert"></div>`;
        if (D.open) h += `<button class="btn w" data-a="keepOpen">Зберегти, день ще триває</button>`;
        if (D.orig) h += `<button class="btn red w" data-a="delDay">Видалити запис</button>`;
        return h;
      },
      foot: () => D.begin ? `<button class="btn main" style="flex:1" data-a="saveDay">Почати день</button>` : `<div id="dayTotal"></div><button class="btn main" data-a="saveDay">${D.open ? 'Завершити' : 'Зберегти'}</button>`,
      after: live,
      input: (k, v, el) => {
        const [f, i] = k.split('.');
        if (f === 'note') D.note = v; else if (f === 'repairs') D.repairs = num(v); else if (f === 'series') D.rows[i].series = v.trim(); else if (f === 'adj') D.rows[i].adj = num(v.replace('−', '-')); else if (f !== 'date') D.rows[i][f] = num(v);
        if (f !== 'date') live();
      },
      change: (k, v) => { if (k === 'date' && v) { D.date = v; const rt = C.validDate(v) && C.rateFor(S, v); if (rt) D.rows.forEach(r => { if (!r.kind) r.kind = rt.kinds[0].name; }); drawSheet(); } },
      acts: {
        mode: e => { D.begin = !!e.dataset.v; drawSheet(); }, one: e => { const r = D.rows[e.dataset.i]; if (C.has(r.from)) { r.to = r.from; drawSheet(); } else $(`f-from.${e.dataset.i}`).focus(); },
        keepOpen: async () => {
          const x = { ...clean(), open: true }, errs = C.dayErrors(S, D.date, x);
          if (D.date !== D.orig && S.days[D.date]) return;
          if (errs.length) { $('dayErr').innerHTML = errs.map(e => `<div class="msg e">${esc(e)}</div>`).join(''); return; }
          if (await commit(s => { delete s.days[D.orig]; s.days[D.date] = x; })) { await closeSheet(true); render(); toast('Збережено, день триває'); }
        },
        pay: e => { D.pay = e.dataset.v; drawSheet(); }, kind: e => { D.rows[e.dataset.i].kind = e.dataset.v; drawSheet(); },
        series: e => { D.rows[e.dataset.i].series = e.dataset.v; drawSheet(); $(`f-from.${e.dataset.i}`).focus(); },
        addRow: () => { const l = D.rows[D.rows.length - 1], r = newRow(); if (l) r.kind = l.kind; D.rows.push(r); drawSheet(); $(`f-series.${D.rows.length - 1}`).focus(); },
        delRow: e => { D.rows.splice(e.dataset.i, 1); open.clear(); drawSheet(); }, moreRow: e => { open.add(Number(e.dataset.i)); drawSheet(); $(`f-adj.${e.dataset.i}`).focus(); },
        rep: e => { D.repairs = Math.max(0, (Number(D.repairs) || 0) + Number(e.dataset.v)) || null; $('f-repairs').value = val(D.repairs); live(); },
        dayGo: e => { draft(null); sheet = null; openDay(e.dataset.v); }, dayRates: () => openRates(C.monthOf(D.date), null, () => { const k = C.rateFor(S, D.date).kinds[0].name; D.rows.forEach(r => { if (!r.kind) r.kind = k; }); drawSheet(); const f = D.begin && $('f-series.0'); if (f) f.focus({ preventScroll: true }); }),
        saveDay: async () => {
          tried = true; const errs = live();
          if (!C.validDate(D.date) || (D.date !== D.orig && S.days[D.date])) return;
          if (errs.length) { const x = $('dayErr'); if (x) x.scrollIntoView({ block: 'center' }); return; }
          const x = clean();
          if (await commit(s => { if (D.orig && D.orig !== D.date) delete s.days[D.orig]; s.days[D.date] = x; })) { ui.month = C.monthOf(D.date); await closeSheet(true); render(); toast(D.begin ? 'День розпочато' : D.open ? `День завершено: ${uah(C.calcDay(S, D.date, x).total)}` : 'Збережено'); persist(); }
        },
        delDay: async () => {
          const d = D.orig, old = clone(S.days[d]);
          if (!await ask(`Видалити запис за ${dName(d)}?`, old.open ? 'День ще не завершено, у підсумки він не входив.' : `Це ${uah(C.calcDay(S, d, old).total)} у підсумках.`, [['Не видаляти', 0, 'main'], ['Видалити', 1, 'red']])) return;
          if (await commit(s => { delete s.days[d]; })) { await closeSheet(true); render(); toast('Запис видалено', 'Повернути', async () => { if (S.days[d]) return; if (await commit(s => { s.days[d] = old; })) render(); }); }
        }
      }
    });
  }

  /* ---------- Тарифи ---------- */
  function openRates(ym, from, then) {
    const cur = from ? S.rates.find(r => r.from === from) : null, prev = cur ? null : C.previousRate(S, ym), same = S.rates.filter(r => C.monthOf(r.from) === ym).sort((a, b) => a.from < b.from ? 1 : -1)[0];
    const mid = !cur && !!same, src = cur || (mid ? same : null), first = !S.rates.length;
    const names = (src || prev || { kinds: [{ name: 'П' }, { name: 'К' }] }).kinds;
    const R = src ? { ...clone(src), from: cur ? cur.from : '' } : { from: ym + '-01', repair: null, day: null, sat: 1, sun: 1, onPieces: true, onDay: true, onRepairs: true, kinds: names.map(k => ({ name: k.name, price: null })) };
    const g = S.goals[ym] || {}; let goal = g.sum || null, plan = g.days || null, err = '', showW = R.sat !== 1 || R.sun !== 1, openW = showW, openG = false;
    const start = JSON.stringify([R, goal, plan]), isFirst = cur && !S.rates.some(r => C.monthOf(r.from) === ym && r.from < cur.from);
    const was = v => prev && C.has(v) ? `минулого місяця ${money(v)}` : '';
    openSheet({
      title: () => mid ? 'Новий тариф з дати' : `Тарифи: ${MON[mIdx(ym)]} ${ym.slice(0, 4)}`, dirty: () => JSON.stringify([R, goal, plan]) !== start,
      body: () => {
        let h = '';
        if (prev) h += `<div class="note" style="margin-top:0"><h3>Тарифи не змінилися?</h3><p class="mut">${prev.kinds.map(k => `${esc(k.name)} ${money(k.price)}`).join(', ')}, ремонт ${money(prev.repair)}, ставка ${money(prev.day)}</p><div class="row"><button class="btn" data-a="keep">Залишити як були</button></div></div>`;
        if (mid) h += field('Діє з', 'from', R.from, { type: 'date', raw: 1, extra: `min="${ym}-02" max="${C.monthEnd(ym)}"`, hint: 'Записи до цієї дати не зміняться' });
        if (cur) h += `<p class="mut">Діє з ${dNum(cur.from)}. Зміна перерахує записи ${isFirst ? 'цього місяця' : 'з цієї дати до кінця місяця'}, на які поширюється тариф.</p>`;
        h += `<h2 style="margin-top:${h ? 24 : 4}px">За виріб, грн</h2>`;
        h += R.kinds.map((k, i) => `<div class="g2" style="grid-template-columns:1fr 1.4fr 44px">${field('Вид', `kn.${i}`, k.name, { raw: 1, mode: 'text', extra: 'maxlength="20"' })}${field('Тариф', `kp.${i}`, k.price, { mode: 'decimal', ph: '0,00' })}<button data-a="delKind" data-i="${i}" aria-label="Прибрати вид" style="height:50px;display:grid;place-items:center"${R.kinds.length < 2 ? ' disabled' : ''}>${ic('trash')}</button></div>${was(prev && (prev.kinds.find(q => q.name === k.name) || {}).price) ? `<small>${was((prev.kinds.find(q => q.name === k.name) || {}).price)}</small>` : ''}`).join('');
        h += `<button class="btn w" data-a="addKind">${ic('plus')} Додати вид роботи</button><p class="mut" style="margin-top:8px">${first ? 'П — звичайна робота, К — другий вид. Назви можна змінити, зайвий вид прибрати.' : ''}</p>
        <h2>Ремонт і ставка, грн</h2><div class="g2">${field('Ремонт, за одиницю', 'repair', R.repair, { mode: 'decimal', ph: '0,00', hint: was(prev && prev.repair) })}${field('Ставка, за день', 'day', R.day, { mode: 'decimal', ph: '0,00', hint: was(prev && prev.day) })}</div><p class="mut" style="margin-top:8px">Якщо чогось немає, впишіть 0.</p>
        ${openW ? `<h2>Вихідні</h2><p class="mut">1 означає як у звичайний день, 1,5 у півтора раза більше.</p><div class="g2">${field('Субота, коефіцієнт', 'sat', R.sat, { mode: 'decimal' })}${field('Неділя, коефіцієнт', 'sun', R.sun, { mode: 'decimal' })}</div>` : `<button class="go" style="margin-top:20px" data-a="openW"><span>Вихідні<small>Оплата як у звичайний день</small></span>${ic('down')}</button>`}`;
        if (showW) h += [['onPieces', 'Множити вироби'], ['onRepairs', 'Множити ремонти'], ['onDay', 'Множити ставку']].map(o => `<button class="sw" role="switch" aria-checked="${R[o[0]]}" data-a="on" data-v="${o[0]}"><span>${o[1]}</span><i></i></button>`).join('');
        if (!cur && !mid) h += !openG ? `<button class="go" data-a="openG"><span>Ціль на місяць<small>За бажанням, можна додати потім</small></span>${ic('down')}</button>` : `<h2>Ціль на місяць</h2><div class="g2">${field('Сума на місяць, грн', 'goal', goal, { mode: 'decimal' })}${field('Робочих днів', 'plan', plan)}</div>`;
        h += `<div id="rErr" role="alert">${err ? `<div class="msg e">${esc(err)}</div>` : ''}</div>`;
        if (cur && (!isFirst || !Object.keys(S.days).some(d => C.monthOf(d) === ym))) h += `<button class="btn red w" data-a="delRate">Видалити цей тариф</button>`;
        return h;
      },
      foot: () => `<button class="btn main" style="flex:1" data-a="saveRate">Зберегти тарифи</button>`,
      input: (k, v) => {
        const [f, i] = k.split('.');
        if (f === 'kn') R.kinds[i].name = v.trim(); else if (f === 'kp') R.kinds[i].price = num(v); else if (f === 'goal') goal = num(v); else if (f === 'plan') plan = num(v); else if (f === 'from') R.from = v; else R[f] = num(v);
      },
      change: k => { if (k === 'sat' || k === 'sun') { const w = R.sat !== 1 || R.sun !== 1; if (w !== showW) { showW = w; drawSheet(); } } },
      acts: {
        openW: () => { openW = true; drawSheet(); }, openG: () => { openG = true; drawSheet(); },
        keep: () => { const f = R.from; Object.assign(R, clone(prev), { from: f }); showW = R.sat !== 1 || R.sun !== 1; openW = openW || showW; drawSheet(); toast('Заповнено. Перевірте й збережіть.'); },
        addKind: () => { R.kinds.push({ name: '', price: null }); drawSheet(); $(`f-kn.${R.kinds.length - 1}`).focus(); }, delKind: e => { R.kinds.splice(e.dataset.i, 1); drawSheet(); },
        on: e => { R[e.dataset.v] = !R[e.dataset.v]; drawSheet(); },
        saveRate: async () => {
          const good = (n, m = 1e7) => typeof n === 'number' && n >= 0 && n <= m, names = R.kinds.map(k => k.name);
          err = '';
          if (mid && (!C.validDate(R.from) || C.monthOf(R.from) !== ym || R.from === ym + '-01')) err = `Оберіть дату в межах місяця: ${MON[mIdx(ym)]}, не перше число`;
          else if (!cur && S.rates.some(r => r.from === R.from)) err = 'На цю дату тариф уже є';
          else if (names.some(n => !n)) err = 'Назвіть кожен вид роботи';
          else if (new Set(names).size < names.length) err = 'Назви видів повторюються';
          else if (R.kinds.some(k => !good(k.price))) err = `Вкажіть тариф за виріб: ${names.filter((n, i) => !good(R.kinds[i].price)).join(', ')}. Якщо немає, впишіть 0 або приберіть вид.`;
          else if (!good(R.repair)) err = 'Вкажіть тариф за ремонт або 0';
          else if (!good(R.day)) err = 'Вкажіть ставку за день або 0';
          else if (!good(R.sat, 10) || !good(R.sun, 10)) err = 'Коефіцієнт має бути від 0 до 10';
          else if ((C.has(goal) && !good(goal)) || (C.has(plan) && !(C.isInt(plan) && plan <= 31))) err = 'Перевірте ціль і кількість днів';
          if (!err) {
            const t = { ...S, rates: [...S.rates.filter(r => r.from !== (cur ? cur.from : '')), R] };
            const lost = Object.keys(S.days).filter(d => C.monthOf(d) === ym).find(d => S.days[d].rows.some(r => !C.rateFor(t, d).kinds.some(k => k.name === r.kind)));
            if (lost) err = `Вид роботи із запису за ${dName(lost)} зник. Поверніть його або спершу змініть запис.`;
          }
          if (err) { drawSheet(); $('rErr').scrollIntoView({ block: 'center' }); return; }
          const ok = await commit(s => { s.rates = s.rates.filter(r => r.from !== (cur ? cur.from : '')); s.rates.push(clone(R)); if (!cur && !mid && (goal || plan)) s.goals[ym] = { sum: goal || 0, days: plan || 0 }; }, { snap: !!cur });
          if (ok) { await closeSheet(true); render(); persist(); if (then) then(); else toast('Тарифи збережено'); }
        },
        delRate: async () => { if (await ask('Видалити цей тариф?', isFirst ? 'Записів цього місяця немає, тож суми не зміняться.' : 'Записи з цієї дати порахуються за попереднім тарифом місяця.', [['Не видаляти', 0, 'main'], ['Видалити', 1, 'red']]) && await commit(s => { s.rates = s.rates.filter(r => r.from !== cur.from); }, { snap: true })) { await closeSheet(true); render(); } }
      }
    });
  }
  function rateList() {
    openSheet({
      title: () => 'Тарифи', body: () => {
        const ms = [...new Set(S.rates.map(r => C.monthOf(r.from)))].sort().reverse(), now = C.monthOf(C.today()), nx = C.addMonths(now, 1);
        const miss = [nx, now].filter(m => !ms.includes(m));
        return `<p class="mut">Кожен місяць має свої тарифи, тож минулі суми не змінюються.</p>${miss.map(m => `<button class="btn w" data-a="rates" data-v="${m}">Вказати на ${MON[mIdx(m)]} ${m.slice(0, 4)}</button>`).join('')}
        ${ms.map(m => `<h2>${esc(mName(m))}</h2>${S.rates.filter(r => C.monthOf(r.from) === m).sort((a, b) => a.from < b.from ? -1 : 1).map(r => `<button class="go" data-a="rateEdit" data-v="${r.from}"><span>З ${dNum(r.from)}<small>${r.kinds.map(k => `${esc(k.name)} ${money(k.price)}`).join(', ')}, ремонт ${money(r.repair)}, ставка ${money(r.day)}${r.sat !== 1 || r.sun !== 1 ? `, сб ×${nf(r.sat)}, нд ×${nf(r.sun)}` : ''}</small></span>${ic('right')}</button>`).join('')}<button class="link" data-a="rates" data-v="${m}">Тариф змінився посеред місяця</button>`).join('')}`;
      }, acts: { rateEdit: e => openRates(C.monthOf(e.dataset.v), e.dataset.v) }
    });
  }
  function openGoal(ym) {
    const g = S.goals[ym] || {}; let sum = g.sum || null, d = g.days || null, err = '';
    openSheet({
      title: () => `Ціль: ${mName(ym).toLowerCase()}`, body: () => `${field('Скільки хочете заробити, грн', 'sum', sum, { mode: 'decimal' })}${field('Скільки днів плануєте працювати', 'days', d, { hint: 'Необовʼязково. Якщо порожньо, прогноз рахується за вашим темпом.' })}${err ? `<div class="msg e">${err}</div>` : ''}`,
      foot: () => '<button class="btn main" style="flex:1" data-a="saveGoal">Зберегти ціль</button>', input: (k, v) => { k === 'sum' ? sum = num(v) : d = num(v); },
      acts: { saveGoal: async () => { if ((C.has(sum) && !(sum >= 0 && sum <= 1e9)) || (C.has(d) && !(C.isInt(d) && d <= 31))) { err = 'Перевірте числа'; return drawSheet(); } if (await commit(s => { if (sum || d) s.goals[ym] = { sum: sum || 0, days: d || 0 }; else delete s.goals[ym]; })) { await closeSheet(true); render(); } } }
    });
  }

  /* ---------- Копії ---------- */
  async function doExport() {
    if (DEMO) return ask('Це демо', 'У встановленому застосунку тут збережеться файл Excel з усіма записами й тарифами.', [['Зрозуміло', 1, 'main']]);
    let u8; try { u8 = X.exportState(S); X.importState(u8); } catch (e) { return ask('Не вдалося створити файл', String(e.message || e), [['Зрозуміло', 1, 'main']]); }
    const name = `Облік виробів ${C.today()}.xlsx`, type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', file = new File([u8], name, { type });
    let done = false;
    if (navigator.canShare && navigator.canShare({ files: [file] })) {
      try { await navigator.share({ files: [file] }); done = true; } catch (e) { if (e.name === 'AbortError') return toast('Копію не збережено'); }
    }
    if (!done) {
      const a = document.createElement('a'); a.href = URL.createObjectURL(file); a.download = name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
      if (!await ask('Файл збережено?', `Перевірте, чи зʼявився «${name}» у завантаженнях.`, [['Так, збережено', 1, 'main'], ['Ні', 0]])) return;
    }
    if (await commit(s => { s.settings.lastBackup = C.today(); s.settings.changes = 0; }, { quiet: true })) { render(); toast('Копію зроблено'); }
  }
  function doImport() {
    /* Поле стоїть у сторінці постійно: тимчасове iOS може прибрати раніше, ніж поверне файл.
       Фільтра за типом немає: на частині телефонів він робить .xlsx недоступним для вибору. */
    const i = $('file'); i.value = '';
    i.onchange = () => take(i).catch(fail);
    i.click();
  }
  async function take(i) {
      const f = i.files[0]; if (!f) return;
      toast('Читаю файл…');
      let r; try { if (f.size > 15e6) throw new Error('Файл завеликий'); r = X.importState(new Uint8Array(await f.arrayBuffer())); } catch (e) { return ask('Файл не підходить', String(e.message || e), [['Зрозуміло', 1, 'main']]); }
      if (r.errors.length) return ask('У файлі є помилки', `Нічого не змінено. Виправте й спробуйте ще раз:\n\n${r.errors.slice(0, 8).join('\n')}${r.errors.length > 8 ? `\nі ще ${r.errors.length - 8}` : ''}`, [['Зрозуміло', 1, 'main']]);
      const n = r.state, ds = Object.keys(n.days).sort(), a = C.sum(n, null, null), mine = Object.keys(S.days), same = ds.filter(d => S.days[d]).length;
      const info = ds.length ? `У файлі ${days(ds.length)}: ${dNum(ds[0])} – ${dNum(ds[ds.length - 1])}, разом ${uah(a.total)}.` : 'У файлі лише тарифи, без записів.';
      const how = mine.length ? await ask('Завантажити дані?', `${info}\n\nЗараз у застосунку ${days(mine.length)}.${same ? ` Збігаються дати: ${same}, їх буде замінено на записи з файлу.` : ''} Тарифи місяців із файлу теж буде взято з файлу.`, [['Додати до моїх записів', 'merge', 'main'], ['Замінити все файлом', 'all', 'red'], ['Скасувати', null]]) : await ask('Завантажити дані?', info, [['Завантажити', 'merge', 'main'], ['Скасувати', null]]);
      if (!how) return;
      const ok = await commit(s => {
        if (how === 'all') { s.rates = n.rates; s.days = n.days; s.goals = n.goals; return; }
        const ms = new Set(n.rates.map(q => C.monthOf(q.from))), kept = s.rates.filter(q => !ms.has(C.monthOf(q.from)));
        n.rates.forEach(q => s.rates.filter(o => C.monthOf(o.from) === C.monthOf(q.from)).forEach(o => o.kinds.forEach(k => { if (!q.kinds.some(z => z.name === k.name)) q.kinds.push(k); })));
        s.rates = [...kept, ...n.rates]; Object.assign(s.days, n.days); Object.assign(s.goals, n.goals);
      }, { snap: true });
      if (ok) { if (ds.length) { ui.date = ds[ds.length - 1]; ui.month = C.monthOf(ui.date); } ui.tab = 'home'; ui.period = 'month'; closeSheet(true); render(); scrollTo(0, 0); toast('Дані завантажено'); persist(); }
  }
  async function openSnaps() {
    const l = await St.snaps();
    openSheet({
      title: () => 'Точки відновлення', body: () => `<p class="mut">Застосунок сам зберігає стан раз на день, перед імпортом і зміною тарифів. Це захист від помилок, а не від втрати телефона.</p>${l.length ? l.map((s, i) => `<button class="go" data-a="snap" data-i="${i}"><span>${dName(s.key.slice(5, 15))}, ${new Date(Number(s.key.slice(16))).toLocaleTimeString('uk-UA', { hour: '2-digit', minute: '2-digit' })}<small>${days(Object.keys(s.state.days).length)}, ${uah(C.sum(s.state, null, null).total)}</small></span>${ic('right')}</button>`).join('') : '<div class="empty"><h3>Точок ще немає</h3></div>'}`,
      acts: { snap: async e => { const x = l[e.dataset.i].state; if (await ask('Повернутися до цієї точки?', 'Поточні записи заміняться. Їхній стан теж збережеться як точка відновлення.', [['Скасувати', 0], ['Повернутися', 1, 'main']]) && await commit(s => { s.rates = x.rates; s.days = x.days; s.goals = x.goals; }, { snap: true })) { await closeSheet(true); render(); toast('Відновлено'); } } }
    });
  }
  const persist = () => { try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {}); } catch (e) { /* не підтримується */ } };

  /* ---------- Замок ---------- */
  function pinPad(title, len, done, opt = {}) {
    let p = '', wait = false;
    $('lock').hidden = false;
    const draw = (msg = opt.msg || '') => {
      $('lock').innerHTML = `<h1>${esc(title)}</h1><div class="dots" aria-label="Введено ${p.length} з ${len}">${Array.from({ length: len }, (_, i) => `<i class="${i < p.length ? 'on' : ''}"></i>`).join('')}</div><p role="status">${esc(msg)}</p><div class="keys">${[1, 2, 3, 4, 5, 6, 7, 8, 9].map(n => `<button data-k="${n}">${n}</button>`).join('')}${opt.bio ? `<button class="t" data-k="bio" aria-label="Face ID або відбиток">${ic('face')}</button>` : opt.cancel ? '<button class="t" data-k="x">Скасувати</button>' : '<span></span>'}<button data-k="0">0</button><button class="t" data-k="del" aria-label="Стерти">${ic('back')}</button></div>${opt.forgot ? '<button class="link" data-k="forgot">Забули PIN?</button>' : ''}`;
    };
    const press = async k => {
      if (wait) return;
      if (k === 'x') { $('lock').hidden = true; return; }
      if (k === 'bio') return opt.bio();
      if (k === 'forgot') return opt.forgot();
      if (k === 'del') { p = p.slice(0, -1); return draw(); }
      if (p.length < len) p += k;
      draw();
      if (p.length === len) { wait = true; const m = await done(p); wait = false; p = ''; if (m) draw(m); }
    };
    $('lock').onclick = e => { const b = e.target.closest('[data-k]'); if (b) press(b.dataset.k); };
    pinPad.key = k => { if (/^\d$/.test(k)) press(k); else if (k === 'Backspace') press('del'); };
    draw();
  }
  function lockNow() {
    if (!lockInfo || locked) return;
    locked = true; document.body.style.overflow = 'hidden'; $('app').inert = $('tabs').inert = $('sheet').inert = true;
    const openUp = () => { locked = false; $('lock').hidden = true; $('lock').innerHTML = ''; $('app').inert = $('tabs').inert = $('sheet').inert = false; document.body.style.overflow = sheet ? 'hidden' : ''; if (!S) start(); };
    const bio = lockInfo.cred ? async () => { try { if (await St.useBio(lockInfo.cred)) openUp(); } catch (e) { /* скасовано: лишається PIN */ } } : null;
    pinPad('Введіть PIN', lockInfo.len, async p => { const r = await St.tryPin(p); if (r.ok) { openUp(); return ''; } return r.wait ? `Забагато спроб. Зачекайте ${r.wait} с` : 'Неправильний PIN'; }, {
      bio, forgot: async () => {
        if (!await ask('Забули PIN?', 'Скинути PIN без втрати даних не можна. Можна стерти дані на телефоні й завантажити свою останню копію Excel.', [['Спробувати ще раз', 0, 'main'], ['Стерти дані', 1, 'red']])) return;
        if (await ask('Точно стерти?', 'Усі записи з цього телефона зникнуть назавжди. Без копії їх не повернути.', [['Не стирати', 0, 'main'], ['Стерти назавжди', 1, 'red']])) { draft(null); await St.wipe(); location.reload(); }
      }
    });
    if (bio) bio();
  }
  async function security() {
    const can = await St.canBio();
    openSheet({
      title: () => 'PIN-код і Face ID', body: () => `<p class="mut">Захищає від тих, хто візьме ваш телефон у руки. Питає PIN під час запуску й після хвилини у фоні.</p>
      <button class="sw" role="switch" aria-checked="${!!lockInfo}" data-a="pin"><span>PIN-код на вхід</span><i></i></button>
      <button class="sw" role="switch" aria-checked="${!!(lockInfo && lockInfo.cred)}" data-a="bio"${lockInfo && can ? '' : ' disabled'}><span>Face ID або відбиток<br><small>${!can ? 'Телефон або браузер не підтримує' : lockInfo ? 'PIN лишається запасним' : 'Спершу ввімкніть PIN'}</small></span><i></i></button>
      ${lockInfo ? '<button class="btn w" data-a="pinNew">Змінити PIN</button>' : ''}<div class="note"><h3>PIN не можна відновити</h3><p>Якщо забудете, доведеться стерти дані й завантажити копію Excel. Сам файл копії PIN не захищає.</p></div>`,
      acts: {
        pin: () => lockInfo ? check(async () => { await St.del('lock'); lockInfo = null; drawSheet(); toast('PIN вимкнено'); }) : newPin(), pinNew: () => check(newPin),
        bio: async () => { if (lockInfo.cred) { const l = await St.get('lock'); l.cred = null; await St.put('lock', l); lockInfo = l; return drawSheet(); } try { await St.addBio(); lockInfo = await St.get('lock'); drawSheet(); toast('Увімкнено'); } catch (e) { toast('Не вдалося ввімкнути'); } }
      }
    });
    const check = ok => pinPad('Поточний PIN', lockInfo.len, async p => { const r = await St.tryPin(p); if (!r.ok) return r.wait ? `Зачекайте ${r.wait} с` : 'Неправильний PIN'; $('lock').hidden = true; ok(); return ''; }, { cancel: 1 });
    const newPin = msg => pinPad('Новий PIN', 4, async a => { setTimeout(() => pinPad('Повторіть PIN', 4, async b => { if (a !== b) { setTimeout(() => newPin('Не збіглося, спробуйте ще раз')); return ''; } await St.setPin(a); lockInfo = await St.get('lock'); $('lock').hidden = true; render(); drawSheet(); toast('PIN увімкнено'); return ''; }, { cancel: 1 })); return ''; }, { cancel: 1, msg: typeof msg === 'string' ? msg : '' });
  }

  /* ---------- Довідка ---------- */
  const info = (t, b) => openSheet({ title: () => t, body: () => b });
  function install() {
    if (installEvt) { installEvt.prompt(); installEvt = null; return; }
    info('Додати на головний екран', `<h2 style="margin-top:0">iPhone</h2><ol class="steps"><li>Відкрийте це посилання в Safari.</li><li>Натисніть «Поділитися» (квадрат зі стрілкою вгору).</li><li>Оберіть «На початковий екран» і «Додати».</li><li>Далі заходьте лише через нову іконку.</li></ol><h2>Android</h2><ol class="steps"><li>Відкрийте це посилання в Chrome.</li><li>Меню з трьома крапками, «Встановити застосунок» або «Додати на головний екран».</li></ol><div class="note"><h3>Дані в кожного свої</h3><p>Посиланням можна ділитися. Записи й тарифи з ним не передаються.</p></div>`);
  }
  const help = () => info('Як користуватися', `<ol class="steps"><li><b>Вранці.</b> Жовта кнопка «+», серія й номер, з якого починаєте, «Почати день».</li><li><b>Увечері.</b> «Завершити день» на екрані «Підсумок»: останній номер включно, ремонти, виробіток чи ставка. 150 і 189 це 40 шт.</li><li><b>Змінилася серія.</b> Закрийте перший діапазон номером «До», додайте новий і натисніть «Зберегти, день ще триває».</li><li><b>Забули вранці.</b> Оберіть «Увесь день» і внесіть усе одразу.</li><li><b>Один виріб.</b> Впишіть «Від» і натисніть «Один виріб».</li><li><b>Брак або пропуски.</b> «± шт», наприклад -2.</li><li><b>Кілька серій за день.</b> «Додати діапазон».</li><li><b>Ставка.</b> Фіксована сума за день. Вироби вносити не обовʼязково, ремонти окремо не оплачуються.</li><li><b>Новий місяць.</b> Застосунок попросить тарифи. Якщо не змінилися, натисніть «Залишити як були».</li><li><b>Свайпи.</b> Від лівого краю праворуч: назад. У вікні: праворуч або вниз за заголовок, щоб закрити. По календарю, графіку чи верхньому полю: інший місяць або період. По решті екрана: сусідній розділ.</li><li><b>Копія.</b> Раз на тиждень зберігайте файл Excel у «Файли» або хмару. З нього відновлюється все.</li><li><b>Спробувати без ризику.</b> «Ще», «Демо»: вигадані дані, на яких можна натискати все. Ваші записи не зміняться.</li><li><b>Новий телефон.</b> Збережіть копію на старому, установіть застосунок на новому, «Завантажити з Excel».</li></ol>`);

  async function remind() { const v = await ask('Нагадувати про копію', 'Нагадування зʼявляється на екрані «Підсумок», коли є нові записи.', [['Щодня', 1], ['Раз на 7 днів', 7, 'main'], ['Раз на 30 днів', 30], ['Не нагадувати', 0], ['Скасувати', null]]); if (v !== null && await commit(s => { s.settings.remind = v; }, { quiet: true })) render(); }
  async function wipe() {
    if (!await ask('Стерти всі дані?', `Записів: ${Object.keys(S.days).length}. Зникнуть також тарифи, PIN і точки відновлення.`, [['Не стирати', 0, 'main'], ['Далі', 1, 'red']])) return;
    if (await ask('Точно стерти?', 'Повернути дані можна буде лише з файлу Excel.', [['Не стирати', 0, 'main'], ['Стерти назавжди', 1, 'red']])) { draft(null); await St.wipe(); location.reload(); }
  }
  /* ---------- Демо ----------
     Вигадані дані живуть лише в памʼяті. Справжній стан відкладено в real і не змінюється. */
  function fillSample(s) {
    const t = C.today(), ms = [C.addMonths(C.monthOf(t), -1), C.monthOf(t)], first = ms[0] + '-01';
    ms.forEach(m => s.rates.push({ from: m + '-01', repair: 50, day: 1200, sat: 1.5, sun: 2, onPieces: true, onDay: true, onRepairs: true, kinds: [{ name: 'П', price: 50 }, { name: 'К', price: 10 }] }));
    let n = 1, ser = 200, i = 0;
    for (let d = first; d < t; d = C.addDays(d, 1)) {
      if (C.weekday(d) === 6) continue;
      const st = i % 7 === 3, k = i % 11 === 5, q = st ? 9 : k ? 150 : 24 + i * 7 % 19, rows = [];
      const add = c => { if (n + c - 1 > 400) { n = 1; ser++; } rows.push({ kind: k ? 'К' : 'П', series: String(ser), from: n, to: n + c - 1, adj: null, price: null }); n += c; };
      if (i % 9 === 4) { add(q - 8); n = 1; ser++; add(8); } else add(q);
      if (i % 10 === 6) rows[0].adj = -1;
      s.days[d] = { pay: st ? 's' : 'v', repairs: k || st ? 0 : i % 6, note: i % 12 === 3 ? 'Чекали на деталі' : '', rows }; i++;
    }
    ms.forEach(m => { s.goals[m] = { sum: 45000, days: 24 }; });
    ui = { ...ui, tab: 'home', period: 'month', gran: 'day', metric: 'money', end: t, sel: null, date: Number(t.slice(8)) < 8 ? C.addDays(ms[1] + '-01', -1) : t };
    ui.month = C.monthOf(ui.date);
  }
  const sample = async () => { await commit(fillSample); render(); };
  function demoOn() {
    if (real) return;
    clearTimeout(tt); $('toast').innerHTML = '';
    real = S; S = C.empty(); fillSample(S); demoBar(); render(); scrollTo(0, 0);
  }
  function demoOff() {
    if (!real) return;
    S = real; real = null; dropSheets();
    ui = { ...ui, tab: 'home', period: 'month', date: C.today(), month: C.monthOf(C.today()), end: C.today(), sel: null };
    demoBar(); render(); scrollTo(0, 0); toast('Демо закрито');
  }
  function demoBar() {
    const b = $('demoBar'); if (b) b.remove();
    if (real) document.body.insertAdjacentHTML('afterbegin', '<div class="demo live" id="demoBar"><span>Демо: дані вигадані й не зберігаються</span><button data-a="demoOff">Вийти</button></div>');
  }
  /* Дії, що стосуються справжніх даних або файлів, у демо недоступні */
  const REAL = ['export', 'import', 'snaps', 'security', 'wipe', 'remind'];
  async function demoStop() { if (await ask('У демо це вимкнено', 'Ця дія працює лише зі справжніми даними. Вийдіть із демо, щоб скористатися нею.', [['Залишитися в демо', 0, 'main'], ['Вийти з демо', 1]])) demoOff(); }

  /* ---------- Дії ---------- */
  const A = {
    tab: e => setTab(e.dataset.v), add: () => openDay(C.today()), open: e => openDay(e.dataset.v),
    period: e => { ui.period = e.dataset.v; render(); }, shift: e => { ui.date = move(ui.period, ui.date, Number(e.dataset.v)); render(); }, month: e => { ui.month = C.addMonths(ui.month, Number(e.dataset.v)); render(); },
    gran: e => { ui.gran = e.dataset.v; ui.sel = null; ui.end = C.today(); render(); }, metric: e => { ui.metric = e.dataset.v; render(); }, bar: e => { ui.sel = Number(e.dataset.v); drawChart(); },
    window: e => { const n = Number(e.dataset.v) * GR[ui.gran][1]; let d = ui.gran === 'day' ? C.addDays(ui.end, n) : ui.gran === 'week' ? C.addDays(ui.end, 7 * n) : C.addMonths(C.monthOf(ui.end), n) + '-01'; if (d > C.today()) d = C.today(); ui.end = d; ui.sel = null; render(); },
    close: () => closeSheet(), rates: e => openRates(e.dataset.v), rateList, goal: e => openGoal(e.dataset.v), export: doExport, import: doImport, snaps: openSnaps, security, install, help, remind, wipe, sample, demoOn, demoOff, update: () => waiting && waiting.postMessage('update')
  };
  document.addEventListener('click', e => { if (e.target.type === 'date' && e.target.showPicker) try { e.target.showPicker(); } catch (x) { /* відкриє сам телефон */ } });
  document.addEventListener('click', e => { const b = e.target.closest('[data-a]'); if (!b || b.disabled || locked) return; const f = (sheet && sheet.acts && $('sheet').contains(b) && sheet.acts[b.dataset.a]) || (real && REAL.includes(b.dataset.a) ? demoStop : A[b.dataset.a]); if (f) Promise.resolve(f(b)).catch(fail); });
  document.addEventListener('input', e => { const k = e.target.dataset && e.target.dataset.f; if (k && sheet && sheet.input) sheet.input(k, e.target.value, e.target); });
  document.addEventListener('change', e => { const t = e.target; if (t.dataset.c === 'homeDate' && C.validDate(t.value)) { ui.date = t.value; render(); } else if (t.dataset.f && sheet && sheet.change) sheet.change(t.dataset.f, t.value); });
  document.addEventListener('keydown', e => {
    if (!$('lock').hidden) return pinPad.key(e.key);
    if (e.key === 'Escape') { if (askDone) askDone(null); else closeSheet(); }
    if (e.key === 'Enter' && e.target.dataset.f && e.target.tagName === 'INPUT') { const l = [...$('sheet').querySelectorAll('input[data-f],textarea')], n = l[l.indexOf(e.target) + 1]; n ? n.focus() : e.target.blur(); }
  });
  document.addEventListener('visibilitychange', () => {
    if (document.hidden) { hiddenAt = Date.now(); if (lockInfo) $('curtain').hidden = false; }
    else { if (lockInfo && Date.now() - hiddenAt > 60000) lockNow(); $('curtain').hidden = true; if (S && !sheet && !locked) { if (ui.tab !== 'stats') render(); } }
  });
  let rz; addEventListener('resize', () => { clearTimeout(rz); rz = setTimeout(() => { if (ui.tab === 'stats' && S) drawChart(); }, 120); });
  addEventListener('beforeinstallprompt', e => { e.preventDefault(); installEvt = e; });
  addEventListener('unhandledrejection', e => fail(e.reason));
  const fail = e => { console.error(e); ask('Щось пішло не так', 'Дію не виконано, збережені записи на місці. Закрийте застосунок і відкрийте знову.', [['Зрозуміло', 1, 'main']]); };
  /* ---------- Навігація «назад» ----------
     Кожен розділ і кожне вікно мають свій запис в історії браузера, тому системний жест
     і кнопка «Назад» повертають на крок, а не закривають застосунок. */
  let going = null, lastSwipe = 0;
  const depth = () => (history.state && history.state.n) || 0;
  const level = () => tabs.length - 1 + (sheet ? under.length + 1 : 0);
  function syncNav() {
    if (tabs[tabs.length - 1] !== ui.tab) tabs = ui.tab === 'home' ? ['home'] : ['home', ui.tab];
    if (going !== null) return;
    const want = level();
    try {
      let have = depth();
      while (have < want) history.pushState({ n: ++have }, '');
      if (have > want) { going = want; history.go(want - have); setTimeout(() => { if (going !== null) { going = null; syncNav(); } }, 600); }
    } catch (e) { going = null; }
  }
  function setTab(v, side) {
    const i = tabs.indexOf(v);
    tabs = i >= 0 ? tabs.slice(0, i + 1) : [...tabs, v];
    ui.tab = v; ui.sel = null; render(); scrollTo(0, 0);
    if (side) slide($('app'), side);
  }
  function back() {
    if (askDone) askDone(null);
    else if (sheet) closeSheet();
    else if (tabs.length > 1 && S && S.rates.length) setTab(tabs[tabs.length - 2], 'l');
  }
  try {
    history.replaceState({ n: 0 }, '');
    addEventListener('popstate', () => {
      const n = depth();
      if (going !== null) { if (n === going) { going = null; syncNav(); } return; }
      if (locked || Date.now() - lastSwipe < 400) return syncNav();
      if (n < level()) back();
      if (!sheet) syncNav();
    });
  } catch (e) { /* історія недоступна: працюють кнопки та свайпи */ }

  /* ---------- Свайпи ---------- */
  function slide(el, side) {
    if (!el) return;
    el.classList.remove('inl', 'inr'); void el.offsetWidth; el.classList.add(side === 'l' ? 'inl' : 'inr');
    el.addEventListener('animationend', () => el.classList.remove('inl', 'inr'), { once: true });
  }
  const ORDER = ['home', 'days', 'stats', 'more'];
  /* dir: 1 = палець праворуч, -1 = ліворуч */
  function swipeAction(g, dir) {
    if (sheet) return dir > 0 ? { el: $('sheet'), full: 1, run: () => closeSheet() } : null;
    if (!S || !S.rates.length) return null;
    if (g.edge && dir > 0) return tabs.length > 1 ? { el: $('app'), run: back } : null;
    const step = -dir, pad = $('app').querySelector('.pad');
    if (g.zone && ui.tab === 'home' && ui.period !== 'all') return { el: pad, run: () => turn('shift', step) };
    if (g.zone && ui.tab === 'days') return { el: pad, run: () => turn('month', step) };
    if (g.zone && ui.tab === 'stats') return step > 0 && ui.end >= C.today() ? null : { el: pad, run: () => turn('window', step) };
    const to = ORDER[ORDER.indexOf(ui.tab) + step];
    return to ? { el: $('app'), run: () => setTab(to, dir > 0 ? 'l' : 'r') } : null;
  }
  const turn = (a, step) => { A[a]({ dataset: { v: step } }); slide($('app').querySelector('.pad'), step > 0 ? 'r' : 'l'); };
  let G = null;
  const calm = el => { el.style.transition = 'transform .18s ease-out'; el.style.transform = ''; setTimeout(() => { el.style.transition = ''; }, 200); };
  const drop = () => { if (G && G.act) calm(G.act.el); G = null; };
  document.addEventListener('touchstart', e => {
    if (G) drop();
    if (e.touches.length > 1 || locked || askDone || !$('lock').hidden) return;
    const t = e.touches[0], x = e.target;
    if (x === document.activeElement && /^(INPUT|TEXTAREA)$/.test(x.tagName)) return; // виділення тексту
    G = { x: t.clientX, y: t.clientY, dx: 0, dy: 0, at: Date.now(), edge: t.clientX < 30, zone: !!x.closest('.top,.cal,#chart'), head: !!x.closest('.sh'), act: null, mode: '' };
  }, { passive: true });
  document.addEventListener('touchmove', e => {
    if (!G) return;
    if (e.touches.length > 1) return drop();
    const t = e.touches[0]; G.dx = t.clientX - G.x; G.dy = t.clientY - G.y;
    if (!G.mode) {
      if (Math.abs(G.dx) < 10 && Math.abs(G.dy) < 10) return;
      if (Math.abs(G.dx) > Math.abs(G.dy) * 1.4) { G.mode = 'x'; G.dir = Math.sign(G.dx); G.act = swipeAction(G, G.dir); }
      else if (sheet && G.head && G.dy > 0) { G.mode = 'y'; G.act = { el: $('sheet'), full: 1, run: () => closeSheet() }; }
      if (!G.act) { G = null; return; }
      G.act.el.classList.remove('in', 'inl', 'inr');
    }
    if (e.cancelable) e.preventDefault();
    const d = G.mode === 'y' ? Math.max(0, G.dy) : G.dir * Math.max(0, G.dx * G.dir);
    G.act.el.style.transform = G.mode === 'y' ? `translateY(${d}px)` : `translateX(${G.act.full ? d : d * .4}px)`;
  }, { passive: false });
  document.addEventListener('touchend', () => {
    const g = G; if (!g) return; G = null;
    if (!g.act) return;
    const d = g.mode === 'y' ? g.dy : g.dx * g.dir, fast = d / Math.max(1, Date.now() - g.at) > .45;
    if (d > (g.act.full ? innerWidth * .33 : 70) || (fast && d > 30)) { lastSwipe = Date.now(); g.act.el.style.transform = ''; g.act.run(); }
    else calm(g.act.el);
  });
  document.addEventListener('touchcancel', drop); // жест перехопила система

  async function start() {
    S = await St.get('state') || C.empty();
    render();
    try { const d = JSON.parse(localStorage.getItem('oblik-draft')); if (d && C.validDate(d.date) && Array.isArray(d.rows) && S.rates.length) { openDay(d.date, d.orig && !S.days[d.orig] ? { ...d, orig: null } : d); toast('Відновлено незбережений запис'); } } catch (e) { draft(null); }
  }
  async function boot() {
    if (DEMO) document.body.insertAdjacentHTML('afterbegin', '<div class="demo">Демо для перегляду. Справжні записи тут не вносьте.</div>');
    lockInfo = await St.get('lock') || null;
    if (lockInfo) { $('app').innerHTML = ''; lockNow(); } else await start();
    if ('serviceWorker' in navigator && !DEMO) {
      let fresh = !navigator.serviceWorker.controller;
      navigator.serviceWorker.addEventListener('controllerchange', () => { if (fresh) { fresh = false; return; } location.reload(); });
      const reg = await navigator.serviceWorker.register('sw.js').catch(() => null);
      const offer = w => { if (!w || !navigator.serviceWorker.controller) return; waiting = w; if (S && !locked && !sheet) render(); toast('Є нова версія застосунку', 'Оновити', () => w.postMessage('update')); };
      if (reg) { document.addEventListener('visibilitychange', () => { if (!document.hidden) reg.update().catch(() => {}); }); offer(reg.waiting); reg.addEventListener('updatefound', () => { const w = reg.installing; w.addEventListener('statechange', () => { if (w.state === 'installed') offer(w); }); }); }
    }
  }
  boot().catch(e => { console.error(e); $('app').innerHTML = `<div class="empty"><h3>Не вдалося відкрити сховище</h3><p>Вийдіть із приватного режиму браузера або звільніть місце на телефоні й відкрийте знову. Дані не стерто.</p></div>`; });
})();
