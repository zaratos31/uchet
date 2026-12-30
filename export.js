'use strict';
/* Выписка в PDF, Excel и Word. Файлы собираются прямо в телефоне, данные никуда не отправляются. */

/* ---------- содержание выписки ---------- */
const dmy = s => s.split('-').reverse().join('.');
const plain = n => (n < 0 ? '−' : '') + group(Math.abs(n));

function opText(o, e) {
  const p = o.people.find(x => x.id === e.person);
  const kind = { in: 'Приход', out: p ? (e.adv ? 'на расходы' : 'оплата') : 'Расход', back: 'возврат', use: '' }[e.type];
  const head = p ? [p.name, kind].filter(Boolean).join(', ') : '';
  if (e.type === 'back' && !p) return 'Возврат' + (e.note ? ': ' + e.note : '');
  return head ? head + (e.note ? ': ' + e.note : '') : e.note || kind || 'Трата';
}
/* цифры по одному объекту за период; возврат уменьшает расход, как и на экране объекта */
function statement(o, from, to) {
  const upTo = { ...o, ops: o.ops.filter(e => e.date <= to) };
  const delta = e => e.type === 'in' || e.type === 'back' ? e.sum : e.type === 'out' ? -e.sum : 0;
  const start = add(upTo.ops.filter(e => e.date < from), delta);
  const inside = upTo.ops.filter(e => e.date >= from).sort((a, b) => a.date.localeCompare(b.date) || a.at - b.at);
  let bal = start;
  const ops = inside.filter(e => e.type !== 'use').map(e => ({
    date: e.date, text: opText(o, e), in: e.type === 'in' ? e.sum : 0,
    out: e.type === 'out' ? e.sum : e.type === 'back' ? -e.sum : 0, bal: bal += delta(e) }));
  const people = o.people.map(p => ({ name: p.name, paid: given(upTo, p), owed: owed(upTo, p), adv: advanced(upTo, p),
    used: used(upTo, p), back: of(upTo, p, e => e.type === 'back'), hand: hand(upTo, p) }));
  return { name: o.name, start, came: add(ops, e => e.in), spent: add(ops, e => e.out), end: bal, ops, people,
    uses: inside.filter(e => e.type === 'use').map(e => ({ date: e.date, text: opText(o, e), sum: e.sum })),
    hand: add(people, p => Math.max(0, p.hand)), owed: add(people, p => p.owed) };
}
/* общая разметка для PDF и Word */
function blocks(list, period) {
  const L = (title, w) => ({ title, w }), R = (title, w) => ({ title, w, right: true });
  const many = list.length > 1, out = [
    { t: 'h1', text: many ? 'Выписка по всем объектам' : list[0].name },
    { t: 'p', text: `${many ? '' : 'Выписка '}${period}. Все суммы в тенге (₸).`.replace(/^./, c => c.toUpperCase()) }];
  if (many) out.push({ t: 'table', cols: [L('Объект', 30), R('Пришло', 17), R('Ушло', 17), R('Осталось', 18), R('Ещё отдать', 18)],
    rows: list.map(s => [s.name, plain(s.came), plain(s.spent), plain(s.end), plain(s.owed)]),
    total: ['Итого', ...['came', 'spent', 'end', 'owed'].map(k => plain(add(list, s => s[k])))] });
  for (const s of list) {
    if (many) out.push({ t: 'h2', text: s.name });
    out.push({ t: 'kv', rows: [['Остаток на начало', plain(s.start)], ['Пришло', plain(s.came)], ['Ушло', plain(s.spent)],
      ['Остаток на конец', plain(s.end), true], s.hand > 0 && ['Из ушедших на руках у людей', plain(s.hand)],
      s.owed > 0 && ['Ещё должны отдать', plain(s.owed)]].filter(Boolean) });
    if (s.ops.length) out.push({ t: 'table', cols: [L('Дата', 13), L('Описание', 39), R('Приход', 16), R('Расход', 16), R('Остаток', 16)],
      rows: s.ops.map(e => [dmy(e.date), e.text, e.in ? plain(e.in) : '', e.out ? plain(e.out) : '', plain(e.bal)]),
      total: ['', 'Итого', plain(s.came), plain(s.spent), plain(s.end)] });
    else out.push({ t: 'p', text: 'За этот период прихода и расхода не было.' });
    if (s.uses.length) out.push({ t: 'h3', text: 'Траты людей из выданных денег' }, { t: 'table',
      cols: [L('Дата', 13), L('Кто и за что', 71), R('Сумма', 16)], rows: s.uses.map(e => [dmy(e.date), e.text, plain(e.sum)]),
      total: ['', 'Итого', plain(add(s.uses, e => e.sum))] });
    if (s.people.length) out.push({ t: 'h3', text: 'Люди' }, { t: 'table',
      cols: [L('Имя', 22), R('Оплата', 13), R('Ещё отдать', 13), R('На расходы', 13), R('Потрачено', 13), R('Вернули', 13), R('На руках', 13)],
      rows: s.people.map(p => [p.name, ...['paid', 'owed', 'adv', 'used', 'back', 'hand'].map(k => plain(p[k]))]) });
  }
  return out;
}

/* ---------- zip без сжатия: внутри .xlsx и .docx лежит обычный zip ---------- */
const utf8 = s => new TextEncoder().encode(s);
const crcTable = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
function crc32(b) { let c = ~0; for (const x of b) c = crcTable[(c ^ x) & 255] ^ (c >>> 8); return ~c >>> 0; }
function zip(files) {
  const parts = [], dir = []; let pos = 0, dirSize = 0;
  const rec = (...f) => { const b = new Uint8Array(add(f, x => x[0])), v = new DataView(b.buffer); let i = 0;
    for (const [n, x] of f) { n === 2 ? v.setUint16(i, x, true) : v.setUint32(i, x, true); i += n; } return b; };
  for (const [name, text] of Object.entries(files)) {
    const n = utf8(name), d = utf8(text);
    const common = [[2, 20], [2, 0x800], [2, 0], [2, 0], [2, 0x21], [4, crc32(d)], [4, d.length], [4, d.length], [2, n.length], [2, 0]];
    dir.push(rec([4, 0x02014b50], [2, 20], ...common, [2, 0], [2, 0], [2, 0], [4, 0], [4, pos]), n);
    const head = rec([4, 0x04034b50], ...common);
    parts.push(head, n, d); pos += head.length + n.length + d.length; dirSize += 46 + n.length;
  }
  const count = Object.keys(files).length;
  return [...parts, ...dir, rec([4, 0x06054b50], [2, 0], [2, 0], [2, count], [2, count], [4, dirSize], [4, pos], [2, 0])];
}
const xml = s => String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships', OFF = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = list => `${XML}<Relationships xmlns="${RELS}">${list.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${OFF}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
const types = list => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${list.map(([p, t]) => `<Override PartName="/${p}" ContentType="application/vnd.openxmlformats-officedocument.${t}+xml"/>`).join('')}</Types>`;

/* ---------- Excel: суммы числами, остатки и итоги формулами, чтобы править на компьютере ---------- */
const S = { title: 1, head: 2, text: 3, date: 4, num: 5, numB: 6, textB: 7, note: 8, headR: 9 };
function xlsx(list, period) {
  const taken = new Set(), many = list.length > 1;
  const sheetName = n => {
    const base = n.replace(/[\[\]:*?\/\\'\x00-\x1f]/g, ' ').trim().slice(0, 31) || 'Объект';
    let r = base; for (let i = 2; taken.has(r.toLowerCase()); i++) r = base.slice(0, 27) + ' ' + i;
    taken.add(r.toLowerCase()); return r;
  };
  const t = (v, s = S.text) => ({ v, s }), n = (v, f, s = S.num) => ({ v, f, s, num: true });
  const day = d => ({ v: Math.round(Date.UTC(...d.split('-').map((x, i) => i === 1 ? x - 1 : +x)) / 864e5) + 25569, s: S.date, num: true });
  const heads = (...h) => h.map((x, i) => x && t(x, i > 1 ? S.headR : S.head));
  const sheets = [];
  const first = many && { name: sheetName('Сводка'), cols: [34, 18, 18, 18, 18, 18, 18] };
  if (first) sheets.push(first);
  for (const s of list) {
    const start = 9, last = start + s.ops.length, rows = [
      [t(s.name, S.title)], [t('Выписка ' + period + ', суммы в тенге', S.note)], [],
      [null, t('Остаток на начало'), n(s.start)],
      [null, t('Пришло'), n(s.came, s.ops.length && `SUM(C${start + 1}:C${last})`)],
      [null, t('Ушло'), n(s.spent, s.ops.length && `SUM(D${start + 1}:D${last})`)],
      [null, t('Остаток на конец', S.textB), n(s.end, 'C4+C5-C6', S.numB)], [],
      heads('Дата', 'Описание', 'Приход', 'Расход', 'Остаток'),
      ...s.ops.map((e, i) => { const r = start + 1 + i;
        return [day(e.date), t(e.text), e.in ? n(e.in) : t('', S.num), e.out ? n(e.out) : t('', S.num), n(e.bal, `${i ? 'E' + (r - 1) : 'C4'}+N(C${r})-N(D${r})`)]; })];
    if (s.uses.length) {
      rows.push([], [t('Траты людей из выданных денег', S.title)], heads('Дата', 'Кто и за что', 'Сумма'));
      const a = rows.length + 1;
      s.uses.forEach(e => rows.push([day(e.date), t(e.text), n(e.sum)]));
      rows.push([null, t('Итого', S.textB), n(add(s.uses, e => e.sum), `SUM(C${a}:C${rows.length})`, S.numB)]);
    }
    if (s.people.length) {
      rows.push([], [t('Люди', S.title)], heads(null, 'Имя', 'Оплата', 'Ещё отдать', 'На расходы', 'Потрачено', 'Вернули', 'На руках'));
      s.people.forEach(p => { const r = rows.length + 1;
        rows.push([null, t(p.name), n(p.paid), n(p.owed), n(p.adv), n(p.used), n(p.back), n(p.hand, `E${r}-F${r}-G${r}`)]); });
    }
    sheets.push({ name: sheetName(s.name), cols: [13, 44, 18, 18, 18, 18, 18, 18], rows });
  }
  if (first) {
    const end = 4 + list.length, sum = (k, c) => n(add(list, s => s[k]), `SUM(${c}5:${c}${end})`, S.numB);
    const h = heads('Объект', 'Остаток на начало', 'Пришло', 'Ушло', 'Осталось', 'На руках', 'Ещё отдать'); h[1].s = S.headR;
    first.rows = [[t('Все объекты', S.title)], [t('Выписка ' + period + ', суммы в тенге', S.note)], [], h,
      ...list.map((s, i) => { const q = `'${sheets[i + 1].name}'!`, r = 5 + i;
        return [t(s.name), n(s.start, q + 'C4'), n(s.came, q + 'C5'), n(s.spent, q + 'C6'), n(s.end, `B${r}+C${r}-D${r}`), n(s.hand), n(s.owed)]; }),
      [t('Итого', S.textB), sum('start', 'B'), sum('came', 'C'), sum('spent', 'D'), sum('end', 'E'), sum('hand', 'F'), sum('owed', 'G')]];
  }
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const cell = (c, r, i) => { if (!c) return ''; const ref = 'ABCDEFGH'[i] + r;
    if (c.num) return `<c r="${ref}" s="${c.s}">${c.f ? `<f>${xml(c.f)}</f>` : ''}<v>${c.v}</v></c>`;
    return c.v === '' ? `<c r="${ref}" s="${c.s}"/>` : `<c r="${ref}" s="${c.s}" t="inlineStr"><is><t xml:space="preserve">${xml(c.v)}</t></is></c>`; };
  const sheetXml = s => `${XML}<worksheet xmlns="${NS}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><cols>${s.cols.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${s.rows.map((r, i) => `<row r="${i + 1}">${r.map((c, j) => cell(c, i + 1, j)).join('')}</row>`).join('')}</sheetData><pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/></worksheet>`;
  const line = '<left style="thin"><color rgb="FFD0D8D5"/></left><right style="thin"><color rgb="FFD0D8D5"/></right><top style="thin"><color rgb="FFD0D8D5"/></top><bottom style="thin"><color rgb="FFD0D8D5"/></bottom><diagonal/>';
  const xf = (num, font, fill, border, align) => `<xf numFmtId="${num}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" ${align || ''}/></xf>`;
  const font = extra => `<font>${extra}<name val="Calibri"/><family val="2"/></font>`;
  const styles = `${XML}<styleSheet xmlns="${NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd\\.mm\\.yyyy"/></numFmts><fonts count="5">${font('<sz val="11"/>')}${font('<b/><sz val="15"/>')}${font('<b/><sz val="11"/><color rgb="FFFFFFFF"/>')}${font('<b/><sz val="11"/>')}${font('<sz val="11"/><color rgb="FF5A6963"/>')}</fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0B5A4A"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>${line}</border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="10">${[xf(0, 0, 0, 0), xf(0, 1, 0, 0), xf(0, 2, 2, 1), xf(0, 0, 0, 1, 'wrapText="1"'), xf(164, 0, 0, 1, 'horizontal="left"'), xf(3, 0, 0, 1), xf(3, 3, 0, 1), xf(0, 3, 0, 1), xf(0, 4, 0, 0), xf(0, 2, 2, 1, 'horizontal="right"')].join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  const files = {
    '[Content_Types].xml': types([['xl/workbook.xml', 'spreadsheetml.sheet.main'], ['xl/styles.xml', 'spreadsheetml.styles'], ...sheets.map((_, i) => [`xl/worksheets/sheet${i + 1}.xml`, 'spreadsheetml.worksheet'])]),
    '_rels/.rels': rels([['officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': `${XML}<workbook xmlns="${NS}" xmlns:r="${OFF}"><sheets>${sheets.map((s, i) => `<sheet name="${xml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`,
    'xl/_rels/workbook.xml.rels': rels([...sheets.map((_, i) => ['worksheet', `worksheets/sheet${i + 1}.xml`]), ['styles', 'styles.xml']]),
    'xl/styles.xml': styles };
  sheets.forEach((s, i) => { files[`xl/worksheets/sheet${i + 1}.xml`] = sheetXml(s); });
  return zip(files);
}

/* ---------- Word ---------- */
function docx(list, period) {
  const W = 9638;
  const run = (text, { b, size = 20, color } = {}) => `<w:r><w:rPr>${b ? '<w:b/>' : ''}${color ? `<w:color w:val="${color}"/>` : ''}<w:sz w:val="${size}"/></w:rPr><w:t xml:space="preserve">${xml(text)}</w:t></w:r>`;
  const par = (text, o = {}) => `<w:p><w:pPr>${o.style ? `<w:pStyle w:val="${o.style}"/>` : ''}${o.keep ? '<w:keepNext/>' : ''}<w:spacing w:before="${o.before || 0}" w:after="${o.after || 0}"/>${o.right ? '<w:jc w:val="right"/>' : ''}</w:pPr>${run(text, o)}</w:p>`;
  const td = (text, w, o = {}) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${o.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>` : ''}</w:tcPr>${par(text, o)}</w:tc>`;
  const table = (widths, body, lines) => `<w:tbl><w:tblPr><w:tblW w:w="${add(widths, x => x)}" w:type="dxa"/>${lines ? `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(k => `<w:${k} w:val="single" w:sz="4" w:space="0" w:color="D0D8D5"/>`).join('')}</w:tblBorders>` : ''}<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="50" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="50" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${widths.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${body}</w:tbl>`;
  const tr = (cells, head) => `<w:tr><w:trPr><w:cantSplit/>${head ? '<w:tblHeader/>' : ''}</w:trPr>${cells.join('')}</w:tr>`;
  const body = blocks(list, period).map(b => {
    if (b.t === 'h1') return par(b.text, { style: 'Heading1', b: true, size: 36, after: 60, keep: true });
    if (b.t === 'h2') return par(b.text, { style: 'Heading2', b: true, size: 28, before: 400, after: 100, keep: true });
    if (b.t === 'h3') return par(b.text, { style: 'Heading3', b: true, size: 22, before: 240, after: 100, keep: true });
    if (b.t === 'p') return par(b.text, { color: '5A6963', after: 160 });
    if (b.t === 'kv') return table([4200, 2600], b.rows.map(([k, v, bold]) => tr([td(k, 4200, { b: bold }), td(v, 2600, { b: bold, right: true })])).join('')) + par('', { after: 80 });
    const w = b.cols.map(c => Math.round(W * c.w / 100)), size = b.cols.length > 5 ? 16 : 18;
    const row = (cells, o) => tr(cells.map((x, i) => td(x, w[i], { ...o, size, right: b.cols[i].right })), o && o.fill);
    return table(w, row(b.cols.map(c => c.title), { b: true, color: 'FFFFFF', fill: '0B5A4A' }) + b.rows.map(r => row(r)).join('') + (b.total ? row(b.total, { b: true }) : ''), true) + par('');
  }).join('');
  const NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const headStyle = i => `<w:style w:type="paragraph" w:styleId="Heading${i}"><w:name w:val="heading ${i}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="${i - 1}"/></w:pPr></w:style>`;
  return zip({
    '[Content_Types].xml': types([['word/document.xml', 'wordprocessingml.document.main'], ['word/styles.xml', 'wordprocessingml.styles']]),
    '_rels/.rels': rels([['officeDocument', 'word/document.xml']]),
    'word/_rels/document.xml.rels': rels([['styles', 'styles.xml']]),
    'word/styles.xml': `${XML}<w:styles xmlns:w="${NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="20"/><w:lang w:val="ru-RU"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/></w:rPr></w:style>${[1, 2, 3].map(headStyle).join('')}</w:styles>`,
    'word/document.xml': `${XML}<w:document xmlns:w="${NS}"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>` });
}

/* ---------- PDF: А4, настоящий текст со встроенным шрифтом (казахские буквы и ₸ есть) ---------- */
let fontData = null;
const loadFont = () => fontData ||= fetch('font.json').then(r => { if (!r.ok) throw new Error('font'); return r.json(); }).catch(e => { fontData = null; throw e; });

function pdf(list, period, fonts) {
  const PW = 595, PH = 842, M = 40, W = PW - 2 * M, BOTTOM = 50;
  const chars = (s, f) => [...String(s).replace(/[\p{Extended_Pictographic}\p{Emoji_Modifier}\u{1f1e6}-\u{1f1ff}\u200d\ufe0f\x00-\x1f]/gu, '')].map(c => { const k = c.codePointAt(0); return fonts[f].cmap[k] != null ? k : 63; });
  const width = (s, f, size) => add(chars(s, f), k => fonts[f].w[fonts[f].cmap[k]]) * size / 1000;
  const wrap = (s, f, size, max) => {
    const lines = []; let cur = '';
    for (let word of String(s).split(/[ \n]+/)) {
      if (cur && width(cur + ' ' + word, f, size) <= max) { cur += ' ' + word; continue; }
      if (cur) lines.push(cur);
      while (width(word, f, size) > max && [...word].length > 1) { let n = [...word].length - 1; while (n > 1 && width([...word].slice(0, n).join(''), f, size) > max) n--;
        lines.push([...word].slice(0, n).join('')); word = [...word].slice(n).join(''); }
      cur = word;
    }
    return [...lines, cur];
  };
  const pages = []; let y = 0, page;
  const newPage = () => { pages.push(page = []); y = PH - M; };
  const text = (s, x, yy, f, size, color = '0.08 0.13 0.11') => page.push(`BT /${f} ${size} Tf ${color} rg ${x.toFixed(2)} ${yy.toFixed(2)} Td <${chars(s, f).map(k => fonts[f].cmap[k].toString(16).padStart(4, '0')).join('')}> Tj ET`);
  const rect = (x, yy, w, hh, color) => page.push(`${color} rg ${x.toFixed(2)} ${yy.toFixed(2)} ${w.toFixed(2)} ${hh.toFixed(2)} re f`);
  const need = n => { if (y - n < BOTTOM) newPage(); };
  const para = (s, f, size, before, after, color, keep = 0) => { const lines = wrap(s, f, size, W); need(before + lines.length * size * 1.3 + after + keep); y -= before;
    for (const l of lines) { y -= size * 1.3; text(l, M, y + size * .3, f, size, color); } y -= after; };
  newPage();
  for (const b of blocks(list, period)) {
    if (b.t === 'h1') para(b.text, 'b', 20, 0, 2);
    else if (b.t === 'h2') para(b.text, 'b', 15, 22, 6, undefined, 110);
    else if (b.t === 'h3') para(b.text, 'b', 11, 14, 5, undefined, 45);
    else if (b.t === 'p') para(b.text, 'r', 10, 0, 10, '0.35 0.41 0.39');
    else if (b.t === 'kv') { need(b.rows.length * 16 + 10);
      for (const [k, v, bold] of b.rows) { const f = bold ? 'b' : 'r'; y -= 16; text(k, M, y + 4, f, 10.5); text(v, M + 300 - width(v, f, 10.5), y + 4, f, 10.5); } y -= 10; }
    else {
      const size = b.cols.length > 5 ? 8 : 9, lh = size * 1.3, pad = 5, ws = b.cols.map(c => W * c.w / 100), xs = ws.map((_, i) => M + add(ws.slice(0, i), x => x));
      const row = (cells, f, head) => {
        const lines = cells.map((c, i) => wrap(c, f, size, ws[i] - 2 * pad)), all = Math.max(...lines.map(l => l.length)), hh = all * lh + 2 * pad;
        if (!head && y - hh < BOTTOM) { newPage(); row(b.cols.map(c => c.title), 'b', true); }
        if (head) rect(M, y - hh, W, hh, '0.043 0.353 0.29');
        lines.forEach((ls, i) => ls.forEach((l, j) => text(l, b.cols[i].right ? xs[i] + ws[i] - pad - width(l, f, size) : xs[i] + pad, y - pad - (j + 1) * lh + lh * .27, f, size, head ? '1 1 1' : undefined)));
        y -= hh; if (!head) rect(M, y, W, .5, '0.82 0.85 0.84');
      };
      need(60); row(b.cols.map(c => c.title), 'b', true); b.rows.forEach(r => row(r, 'r')); if (b.total) row(b.total, 'b'); y -= 8;
    }
  }
  pages.forEach((p, i) => { page = p; const s = `${i + 1} из ${pages.length}`; text(s, PW - M - width(s, 'r', 8), 28, 'r', 8, '0.35 0.41 0.39'); });

  /* сборка файла */
  const parts = [], offsets = []; let pos = 0;
  const put = x => { const u = typeof x === 'string' ? Uint8Array.from(x, c => c.charCodeAt(0) & 255) : x; parts.push(u); pos += u.length; };
  const obj = (id, dict, stream) => { offsets[id] = pos; put(`${id} 0 obj\n`);
    if (stream) { const d = typeof stream === 'string' ? utf8(stream) : stream; put(`<<${dict}/Length ${d.length}>>\nstream\n`); put(d); put('\nendstream'); } else put(dict);
    put('\nendobj\n'); };
  const hex16 = s => [...s].flatMap(c => c.length > 1 ? [c.charCodeAt(0), c.charCodeAt(1)] : [c.charCodeAt(0)]).map(k => k.toString(16).padStart(4, '0')).join('');
  put('%PDF-1.5\n%\xe2\xe3\xcf\xd3\n');
  obj(1, '<</Type/Catalog/Pages 2 0 R/Lang(ru)>>');
  obj(2, `<</Type/Pages/Count ${pages.length}/Kids[${pages.map((_, i) => `${20 + i * 2} 0 R`).join(' ')}]>>`);
  obj(3, `<</Title<feff${hex16(list.length > 1 ? 'Выписка по всем объектам' : 'Выписка: ' + list[0].name)}>>>`);
  ['r', 'b'].forEach((k, i) => {
    const f = fonts[k], id = 4 + i * 5, name = k === 'r' ? 'AAAAAA+NotoSans-Regular' : 'AAAAAB+NotoSans-Bold';
    obj(id, `<</Type/Font/Subtype/Type0/BaseFont/${name}/Encoding/Identity-H/DescendantFonts[${id + 1} 0 R]/ToUnicode ${id + 4} 0 R>>`);
    obj(id + 1, `<</Type/Font/Subtype/CIDFontType2/BaseFont/${name}/CIDSystemInfo<</Registry(Adobe)/Ordering(Identity)/Supplement 0>>/FontDescriptor ${id + 2} 0 R/CIDToGIDMap/Identity/DW 600/W[0[${f.w.join(' ')}]]>>`);
    obj(id + 2, `<</Type/FontDescriptor/FontName/${name}/Flags 4/FontBBox[${f.bbox.join(' ')}]/ItalicAngle 0/Ascent ${f.asc}/Descent ${f.desc}/CapHeight ${f.cap}/StemV ${k === 'r' ? 80 : 140}/FontFile2 ${id + 3} 0 R>>`);
    const ttf = Uint8Array.from(atob(f.ttf), c => c.charCodeAt(0));
    obj(id + 3, `/Length1 ${ttf.length}`, ttf);
    const seen = new Set(), map = Object.entries(f.cmap).filter(([, g]) => !seen.has(g) && seen.add(g)).map(([c, g]) => `<${g.toString(16).padStart(4, '0')}> <${(+c).toString(16).padStart(4, '0')}>`), groups = [];
    for (let j = 0; j < map.length; j += 100) { const m = map.slice(j, j + 100); groups.push(`${m.length} beginbfchar\n${m.join('\n')}\nendbfchar`); }
    obj(id + 4, '', `/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo <</Registry(Adobe)/Ordering(UCS)/Supplement 0>> def\n/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<0000> <ffff>\nendcodespacerange\n${groups.join('\n')}\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend`);
  });
  pages.forEach((p, i) => {
    obj(20 + i * 2, `<</Type/Page/Parent 2 0 R/MediaBox[0 0 ${PW} ${PH}]/Resources<</Font<</r 4 0 R/b 9 0 R>>>>/Contents ${21 + i * 2} 0 R>>`);
    obj(21 + i * 2, '', p.join('\n'));
  });
  const xref = pos, size = offsets.length;
  put(`xref\n0 ${size}\n0000000000 65535 f \n`);
  for (let i = 1; i < size; i++) put(offsets[i] == null ? '0000000000 00000 f \n' : `${String(offsets[i]).padStart(10, '0')} 00000 n \n`);
  put(`trailer\n<</Size ${size}/Root 1 0 R/Info 3 0 R>>\nstartxref\n${xref}\n%%EOF\n`);
  return parts;
}

/* ---------- экран «Выписка» ---------- */
const FORMATS = {
  pdf: ['PDF', 'отправить или распечатать', 'application/pdf'],
  xlsx: ['Excel', 'править на компьютере', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'],
  docx: ['Word', 'вставить в документ', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'],
};
function statementSheet(o) {
  const objects = o ? [o] : db.objects, dates = objects.flatMap(x => x.ops.map(e => e.date)).sort();
  let fonts = null; loadFont().then(f => { fonts = f; }, () => {}); // заранее, чтобы окно «Поделиться» открылось сразу
  const from = h('input', { type: 'date' }), to = h('input', { type: 'date' });
  const set = (a, b) => { from.value = a; to.value = b; };
  const month = k => { const d = new Date(); return [today(new Date(d.getFullYear(), d.getMonth() + k, 1)), today(new Date(d.getFullYear(), d.getMonth() + k + 1, 0))]; };
  const all = () => set(dates[0] || today(), [dates[dates.length - 1] || '', today()].sort().pop());
  const chip = (label, f) => h('button', { type: 'button', onclick: f }, label);
  all();
  async function make(kind) {
    document.querySelectorAll('.err').forEach(e => e.remove());
    if (!from.value || !to.value) return fail(from.value ? to : from, 'Выберите дату');
    if (from.value > to.value) return fail(to, 'Эта дата раньше начала периода');
    let parts;
    try {
      const period = `с ${dmy(from.value)} по ${dmy(to.value)}`, list = objects.map(x => statement(x, from.value, to.value));
      if (kind === 'pdf') parts = pdf(list, period, fonts || await loadFont());
      else parts = (kind === 'xlsx' ? xlsx : docx)(list, period);
    } catch (e) { console.warn(e); toast('Не получилось создать файл. Подключите интернет и попробуйте ещё раз'); return; }
    const name = (o ? o.name : 'все объекты').replace(/[\/\\:*?"<>|\x00-\x1f]/g, ' ').trim().slice(0, 60);
    await giveFile(new File(parts, `Выписка ${name} ${dmy(from.value)}-${dmy(to.value)}.${kind}`, { type: FORMATS[kind][2] }));
  }
  sheet('Выписка', [
    h('p', { style: 'margin:0 4px 16px;font-weight:600;overflow-wrap:anywhere' }, o ? o.name : 'Все объекты'),
    h('div', { cls: 'chips', style: 'margin-top:0' }, chip('Всё время', all), chip('Этот месяц', () => set(...month(0))), chip('Прошлый месяц', () => set(...month(-1)))),
    field('С какого числа', from), field('По какое число', to),
    h('div', { cls: 'day' }, 'Выберите формат'),
    h('div', { cls: 'list' }, Object.entries(FORMATS).map(([k, [label, hint]]) => h('button', { type: 'button', cls: 'row', onclick: () => make(k) },
      h('span', null, h('b', null, label), h('small', null, hint)), h('span', { cls: 'link', style: 'min-height:0' }, 'Сохранить')))),
  ]);
}
