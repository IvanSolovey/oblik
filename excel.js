/* Облік виробів: запис і читання файлів Excel. Потребує fflate.js та core.js. */
(function (root) {
  'use strict';
  const C = root.Core, F = root.fflate;
  const esc = s => String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const colName = i => { let s = ''; for (i++; i; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };
  const serial = d => Math.round(C.toUTC(d).getTime() / 864e5) + 25569;
  const X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

  /* Стилі: 0 звичайний, 1 шапка, 2 дата, 3 гроші */
  const STYLES = `${X}<styleSheet xmlns="${NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd\\.mm\\.yyyy"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Arial"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF2F4F4F"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

  function write(sheets) {
    const shared = [], idx = new Map();
    const str = s => { if (!idx.has(s)) { idx.set(s, shared.length); shared.push(s); } return idx.get(s); };
    const files = {};
    sheets.forEach((sh, n) => {
      const body = sh.rows.map((row, r) => `<row r="${r + 1}">` + row.map((c, i) => {
        if (c === null || c === undefined || c === '') return '';
        const ref = colName(i) + (r + 1);
        if (r === 0) return `<c r="${ref}" s="1" t="s"><v>${str(String(c))}</v></c>`;
        if (c.d) return `<c r="${ref}" s="2"><v>${serial(c.d)}</v></c>`;
        if (c.m !== undefined) return `<c r="${ref}" s="3"><v>${c.m}</v></c>`;
        if (typeof c === 'number') return `<c r="${ref}"><v>${c}</v></c>`;
        return `<c r="${ref}" t="s"><v>${str(String(c))}</v></c>`;
      }).join('') + '</row>').join('');
      files[`xl/worksheets/sheet${n + 1}.xml`] = `${X}<worksheet xmlns="${NS}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${sh.rows[0].map((h, i) => `<col min="${i + 1}" max="${i + 1}" width="${(sh.widths && sh.widths[i]) || Math.max(10, String(h).length + 3)}" customWidth="1"/>`).join('')}</cols><sheetData>${body}</sheetData></worksheet>`;
    });
    files['xl/sharedStrings.xml'] = `${X}<sst xmlns="${NS}" uniqueCount="${shared.length}">${shared.map(s => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join('')}</sst>`;
    files['xl/styles.xml'] = STYLES;
    files['xl/workbook.xml'] = `${X}<workbook xmlns="${NS}" xmlns:r="${RNS}"><sheets>${sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`;
    const rel = (id, type, t) => `<Relationship Id="${id}" Type="${RNS}/${type}" Target="${t}"/>`;
    const RP = 'http://schemas.openxmlformats.org/package/2006/relationships';
    files['xl/_rels/workbook.xml.rels'] = `${X}<Relationships xmlns="${RP}">${sheets.map((s, i) => rel('rId' + (i + 1), 'worksheet', `worksheets/sheet${i + 1}.xml`)).join('')}${rel('rIdS', 'styles', 'styles.xml')}${rel('rIdT', 'sharedStrings', 'sharedStrings.xml')}</Relationships>`;
    files['_rels/.rels'] = `${X}<Relationships xmlns="${RP}">${rel('rId1', 'officeDocument', 'xl/workbook.xml')}</Relationships>`;
    const ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
    files['[Content_Types].xml'] = `${X}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}sheet.main+xml"/>${sheets.map((s, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${ct}worksheet+xml"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="${ct}styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="${ct}sharedStrings+xml"/></Types>`;
    const order = ['[Content_Types].xml', '_rels/.rels', ...Object.keys(files).filter(k => k.startsWith('xl/'))];
    const z = {};
    for (const k of order) z[k] = F.strToU8(files[k]);
    return F.zipSync(z, { level: 6 });
  }

  function read(u8) {
    if (u8.length > 15e6) throw new Error('Файл завеликий');
    let total = 0, z;
    try {
      z = F.unzipSync(u8, { filter: f => { if (!/^xl\/.*\.(xml|rels)$/.test(f.name)) return false; total += f.originalSize; if (total > 120e6) throw new Error('big'); return true; } });
    } catch (e) { throw new Error('Це не файл Excel або він пошкоджений'); }
    const xml = name => {
      if (!z[name]) return null;
      const d = new DOMParser().parseFromString(F.strFromU8(z[name]), 'application/xml');
      if (d.getElementsByTagName('parsererror').length) throw new Error('Файл пошкоджений');
      return d;
    };
    const all = (n, t) => Array.from(n.getElementsByTagNameNS('*', t));
    const wb = xml('xl/workbook.xml');
    if (!wb) throw new Error('Це не файл Excel');
    const sst = xml('xl/sharedStrings.xml');
    const txt = n => all(n, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('');
    const shared = sst ? all(sst, 'si').map(txt) : [];
    const rels = {};
    all(xml('xl/_rels/workbook.xml.rels'), 'Relationship').forEach(r => { rels[r.getAttribute('Id')] = r.getAttribute('Target'); });
    const pr = all(wb, 'workbookPr')[0], shift = pr && /^(1|true)$/.test(pr.getAttribute('date1904') || '') ? 1462 : 0;
    const out = {};
    all(wb, 'sheet').forEach(s => {
      let t = rels[s.getAttributeNS(RNS, 'id') || s.getAttribute('r:id')] || '';
      t = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
      const doc = xml(t); if (!doc) return;
      const rows = [];
      all(doc, 'c').forEach(c => {
        const m = /^([A-Z]+)(\d+)$/.exec(c.getAttribute('r') || ''); if (!m) return;
        let col = 0; for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64;
        const r = Number(m[2]) - 1; if (r > 50000 || col > 200) return;
        const type = c.getAttribute('t'), vn = all(c, 'v')[0];
        let v = null;
        if (type === 's') v = vn ? shared[Number(vn.textContent)] : null;
        else if (type === 'inlineStr') v = txt(c);
        else if (vn) v = type === 'str' || type === 'e' ? vn.textContent : type === 'd' ? vn.textContent.slice(0, 10) : Number(vn.textContent);
        (rows[r] = rows[r] || [])[col - 1] = v;
      });
      out[s.getAttribute('name')] = { rows, shift };
    });
    return out;
  }

  const WD = ['пн', 'вт', 'ср', 'чт', 'пт', 'сб', 'нд'];
  const yn = b => b ? 'так' : 'ні';

  function exportState(s) {
    const rec = [['Дата', 'День', 'Тип оплати', 'Вид', 'Серія', 'Від', 'До', '± Шт', 'Свій тариф', 'Шт', 'Грн', 'Ремонти', 'Ремонти, грн', 'Разом за день', 'Нотатка', 'Стан']];
    const dates = Object.keys(s.days).sort();
    for (const d of dates) {
      const day = s.days[d], c = C.calcDay(s, d, day);
      (day.rows.length ? day.rows : [null]).forEach((r, i) => rec.push([
        { d }, WD[C.weekday(d)], day.pay === 's' ? 'Ставка' : day.pay === 'v' ? 'Виробіток' : null,
        r ? r.kind : null, r && C.has(r.series) ? (/^(0|[1-9]\d{0,8})$/.test(r.series) ? Number(r.series) : r.series) : null,
        r ? r.from : null, r ? r.to : null, r ? r.adj : null, r ? r.price : null,
        day.open ? null : r ? c.rows[i].qty : null, day.open ? null : c.isS ? (i ? null : { m: c.fixed }) : r ? { m: c.rows[i].sum } : null,
        i ? null : (day.repairs || null), i || day.open ? null : { m: c.repairs }, i || day.open ? null : { m: c.total }, i ? null : (day.note || null), i ? null : day.open ? 'Триває' : 'Завершено'
      ]));
    }
    const kinds = []; s.rates.forEach(r => r.kinds.forEach(k => { if (!kinds.includes(k.name)) kinds.push(k.name); }));
    const rates = [['Діє з', 'Ремонт', 'Ставка', 'Коеф. субота', 'Коеф. неділя', 'Коеф. на вироби', 'Коеф. на ставку', 'Коеф. на ремонти', ...kinds.map(k => 'Вид: ' + k)]];
    [...s.rates].sort((a, b) => a.from < b.from ? -1 : 1).forEach(r => rates.push([{ d: r.from }, r.repair, r.day, r.sat, r.sun, yn(r.onPieces), yn(r.onDay), yn(r.onRepairs), ...kinds.map(k => { const q = r.kinds.find(x => x.name === k); return q ? q.price : null; })]));
    const sum = [['Місяць', 'Робочих днів', 'З них ставка', 'Шт', 'Шт у дні ставки', 'Вироби, грн', 'Ставка, грн', 'Ремонти, грн', 'Разом, грн', 'Середнє за день']];
    [...new Set(dates.map(C.monthOf))].forEach(ym => { const a = C.sum(s, ym + '-01', C.monthEnd(ym)); sum.push([ym, a.days, a.daysS, a.pcs, a.pcsS, { m: a.pieces }, { m: a.fixed }, { m: a.repairs }, { m: a.total }, { m: a.avg }]); });
    const goals = [['Місяць', 'Ціль, грн', 'План днів']];
    Object.keys(s.goals).sort().forEach(m => goals.push([m, s.goals[m].sum || null, s.goals[m].days || null]));
    return write([{ name: 'Записи', rows: rec, widths: { 14: 34 } }, { name: 'Підсумок', rows: sum }, { name: 'Тарифи', rows: rates }, { name: 'Цілі', rows: goals }]);
  }

  function importState(u8) {
    const wb = read(u8), errors = [];
    if (!wb['Записи'] || !wb['Тарифи']) throw new Error('У файлі немає аркушів «Записи» і «Тарифи». Потрібен файл, збережений цим застосунком.');
    const table = name => {
      if (!wb[name]) return [];
      const { rows, shift } = wb[name], head = (rows[0] || []).map(h => String(h ?? '').trim());
      const list = [];
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i]; if (!r || !r.some(v => C.has(v) && String(v).trim() !== '')) continue;
        const o = { _n: i + 1, _s: shift };
        head.forEach((h, j) => { let v = r[j]; if (typeof v === 'string') v = v.trim(); if (h) o[h] = C.has(v) ? v : null; });
        list.push(o);
      }
      list.head = head; return list;
    };
    const fail = (sheet, o, t) => errors.push(`«${sheet}», рядок ${o._n}: ${t}`);
    const date = (v, o) => {
      if (typeof v === 'number') return C.fromUTC(new Date((Math.floor(v) + o._s - 25569) * 864e5));
      const m = /^(\d{1,2})\.(\d{1,2})\.(20\d\d)$/.exec(v || '');
      return m ? `${m[3]}-${C.pad(m[2])}-${C.pad(m[1])}` : String(v || '').slice(0, 10);
    };
    const num = (v, sheet, o, label) => {
      if (v === null || v === undefined) return null;
      const n = typeof v === 'number' ? v : Number(String(v).replace(/[\s\u00a0\u202f]/g, '').replace(',', '.'));
      if (!Number.isFinite(n)) { fail(sheet, o, `«${label}» не число`); return null; }
      return n;
    };
    const s = C.empty(), T = table('Тарифи');
    T.forEach(o => {
      const from = date(o['Діє з'], o), n = l => num(o[l], 'Тарифи', o, l);
      if (!C.validDate(from)) return fail('Тарифи', o, 'перевірте дату');
      if (s.rates.some(r => r.from === from)) return fail('Тарифи', o, 'така дата вже є');
      const kinds = T.head.filter(h => h.startsWith('Вид: ')).map(h => ({ name: h.slice(5).trim(), price: n(h) })).filter(k => k.name && k.price !== null);
      const on = l => String(o[l] ?? 'так').toLowerCase() !== 'ні';
      const r = { from, repair: n('Ремонт') ?? 0, day: n('Ставка') ?? 0, sat: n('Коеф. субота') ?? 1, sun: n('Коеф. неділя') ?? 1, onPieces: on('Коеф. на вироби'), onDay: on('Коеф. на ставку'), onRepairs: on('Коеф. на ремонти'), kinds };
      if ([r.repair, r.day, r.sat, r.sun, ...kinds.map(k => k.price)].some(x => !(x >= 0 && x <= 1e7))) return fail('Тарифи', o, 'тариф не може бути відʼємним або завеликим');
      if (!kinds.length) return fail('Тарифи', o, 'немає тарифу за виріб');
      s.rates.push(r);
    });
    const at = {};
    table('Записи').forEach(o => {
      const d = date(o['Дата'], o);
      if (!C.validDate(d)) return fail('Записи', o, 'перевірте дату');
      const pay = { 'ставка': 's', 'виробіток': 'v' }[String(o['Тип оплати'] || 'Виробіток').toLowerCase()];
      const live = String(o['Стан'] || '').toLowerCase() === 'триває';
      if (!pay) return fail('Записи', o, 'тип оплати має бути «Виробіток» або «Ставка»');
      const day = s.days[d] = s.days[d] || { pay: live && !o['Тип оплати'] ? null : pay, repairs: 0, note: '', rows: [], ...(live ? { open: true } : {}) };
      at[d] = at[d] || o;
      if (day.pay !== pay && !day.open) return fail('Записи', o, 'різні типи оплати в одному дні');
      const n = l => num(o[l], 'Записи', o, l);
      day.repairs += n('Ремонти') || 0;
      if (o['Нотатка']) day.note = (day.note ? day.note + '\n' : '') + String(o['Нотатка']).slice(0, 2000);
      const r = { kind: o['Вид'] ? String(o['Вид']) : null, series: C.has(o['Серія']) ? String(o['Серія']).replace(/^prod/i, '').slice(0, 30) : '', from: n('Від'), to: n('До'), adj: n('± Шт'), price: n('Свій тариф') };
      if (!C.rowBlank(r)) {
        if (!r.kind) { const rt = C.rateFor(s, d); r.kind = rt ? rt.kinds[0].name : ''; }
        day.rows.push(r);
      }
    });
    for (const d in s.days) C.dayErrors(s, d, s.days[d]).forEach(e => fail('Записи', at[d], e));
    table('Цілі').forEach(o => { const m = String(o['Місяць'] || ''); if (/^20\d\d-(0[1-9]|1[0-2])$/.test(m)) s.goals[m] = { sum: num(o['Ціль, грн'], 'Цілі', o, 'Ціль') || 0, days: num(o['План днів'], 'Цілі', o, 'План днів') || 0 }; });
    if (!errors.length && !s.rates.length) errors.push('У файлі немає жодного тарифу');
    return { state: s, errors };
  }

  root.Excel = { write, read, exportState, importState };
})(self);
