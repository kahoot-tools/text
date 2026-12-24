/* 從題庫檔案讀出題目：Excel、CSV、Word、PDF、純文字。全部在瀏覽器裡處理，檔案不會上傳。
   QuizImport.fromFile(file) / fromText(text) → [{no, text, text2}]，text 是題目，text2 是翻譯 */
(() => {
const HAN = /[\u3400-\u9fff\uf900-\ufaff]/, KANA = /[\u3040-\u30ff]/;
const err = m => Object.assign(new Error(m), {user: true});

/* ---------- zip（xlsx、docx 都是 zip） ---------- */
async function unzip(buf) {
  const v = new DataView(buf), u = new Uint8Array(buf);
  let e = buf.byteLength - 22;
  while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw err('這個檔案打不開，可能已經損壞或有設密碼');
  const files = {}, n = v.getUint16(e + 10, true); let p = v.getUint32(e + 16, true);
  for (let i = 0; i < n && v.getUint32(p, true) === 0x02014b50; i++) {
    const nl = v.getUint16(p + 28, true), name = new TextDecoder().decode(u.subarray(p + 46, p + 46 + nl));
    files[name] = {m: v.getUint16(p + 10, true), size: v.getUint32(p + 20, true), at: v.getUint32(p + 42, true)};
    p += 46 + nl + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  return {names: Object.keys(files), async xml(name) {
    const f = files[name]; if (!f) return null;
    const s = f.at + 30 + v.getUint16(f.at + 26, true) + v.getUint16(f.at + 28, true), raw = u.subarray(s, s + f.size);
    let t;
    if (f.m === 0) t = new TextDecoder().decode(raw);
    else {
      if (typeof DecompressionStream === 'undefined') throw err('這個瀏覽器太舊，讀不了 Excel 和 Word，請更新瀏覽器或改用貼上文字');
      t = await new Response(new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
    }
    return new DOMParser().parseFromString(t, 'application/xml');
  }};
}
const els = (n, t) => Array.from(n.getElementsByTagNameNS('*', t));
const kids = (n, t) => Array.from(n.children).filter(c => c.localName === t);
const attr = (n, k) => { for (const a of n.attributes) if (a.localName === k) return a.value; return null; };

/* ---------- Excel ---------- */
async function xlsx(buf) {
  const z = await unzip(buf);
  if (!z.names.includes('xl/workbook.xml')) throw err('這個檔案不是 Excel 的 xlsx 格式');
  const txt = n => els(n, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('');
  const ss = await z.xml('xl/sharedStrings.xml'), shared = ss ? els(ss, 'si').map(txt) : [];
  const rel = await z.xml('xl/_rels/workbook.xml.rels'), map = {};
  if (rel) els(rel, 'Relationship').forEach(r => { map[r.getAttribute('Id')] = r.getAttribute('Target'); });
  const tables = [];
  for (const s of els(await z.xml('xl/workbook.xml'), 'sheet')) {
    if ((s.getAttribute('state') || 'visible') !== 'visible') continue;
    const t = map[Array.from(s.attributes).filter(a => a.localName === 'id').map(a => a.value)[0]]; if (!t) continue;
    const d = await z.xml(t.startsWith('/') ? t.slice(1) : 'xl/' + t); if (!d) continue;
    const rows = [];
    for (const r of els(d, 'row')) {
      const row = [];
      for (const c of kids(r, 'c')) {
        const ref = (c.getAttribute('r') || '').replace(/\d+/g, '');
        const i = ref ? [...ref].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1 : row.length;
        const ty = c.getAttribute('t'), val = kids(c, 'v')[0];
        row[i] = ty === 's' ? shared[+(val || {}).textContent] || '' : ty === 'inlineStr' ? txt(c) : ty === 'e' ? '' : val ? val.textContent : '';
      }
      rows.push(Array.from(row, x => x || ''));
    }
    tables.push(rows);
  }
  return tables;
}
function csv(t) {
  const first = t.split('\n')[0], sep = (first.match(/\t/g) || []).length > (first.match(/,/g) || []).length ? '\t' : ',';
  const rows = [[]]; let cell = '', q = false;
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (q) { if (c === '"') { if (t[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
    else if (c === '"' && !cell) q = true;
    else if (c === sep) { rows[rows.length - 1].push(cell); cell = ''; }
    else if (c === '\n') { rows[rows.length - 1].push(cell); cell = ''; rows.push([]); }
    else if (c !== '\r') cell += c;
  }
  rows[rows.length - 1].push(cell);
  return rows;
}

/* ---------- Word：自動編號的「1.」「A.」不在文字裡，要照編號設定補回來 ---------- */
async function docx(buf) {
  const z = await unzip(buf), d = await z.xml('word/document.xml');
  if (!d) throw err('這個檔案不是 Word 的 docx 格式');
  const nx = await z.xml('word/numbering.xml'), abs = {}, num = {}, cnt = {};
  if (nx) {
    els(nx, 'abstractNum').forEach(a => { const L = abs[attr(a, 'abstractNumId')] = {}; kids(a, 'lvl').forEach(l => {
      const g = (t, dv) => { const k = kids(l, t)[0]; return k ? attr(k, 'val') : dv; };
      L[attr(l, 'ilvl')] = {fmt: g('numFmt', 'decimal'), text: g('lvlText', ''), start: +g('start', 1)}; }); });
    els(nx, 'num').forEach(n => { const a = kids(n, 'abstractNumId')[0]; if (a) num[attr(n, 'numId')] = attr(a, 'val'); });
  }
  const sx = await z.xml('word/styles.xml'), sty = {};
  if (sx) els(sx, 'style').forEach(t => { const p = kids(t, 'pPr')[0], n = p && kids(p, 'numPr')[0]; if (n) sty[attr(t, 'styleId')] = n; });
  const para = p => {
    let s = '';
    const walk = n => { for (const c of n.children) {
      if (c.localName === 't') s += c.textContent; else if (c.localName === 'tab') { if (n.localName === 'r') s += '\t'; }
      else if (c.localName === 'br' || c.localName === 'cr') s += '\n';
      else if (!['pPr', 'rPr', 'del', 'rt', 'txbxContent', 'Fallback'].includes(c.localName)) walk(c); } };
    walk(p);
    const pr = kids(p, 'pPr')[0], ps = pr && kids(pr, 'pStyle')[0], np = pr && (kids(pr, 'numPr')[0] || (ps && sty[attr(ps, 'val')]));
    if (np && s.trim()) {
      const id = attr(kids(np, 'numId')[0] || np, 'val'), lk = kids(np, 'ilvl')[0], lv = lk ? +attr(lk, 'val') : 0, L = (abs[num[id]] || {})[lv];
      if (L) {
        const C = cnt[num[id]] || (cnt[num[id]] = {}); C[lv] = C[lv] === undefined ? L.start : C[lv] + 1;
        for (const k of Object.keys(C)) if (+k > lv) delete C[k];
        const n = C[lv], f = L.fmt;
        if (/^decimal/.test(f)) s = n + '. ' + s;
        else if (f === 'upperLetter' || f === 'lowerLetter') s = String.fromCharCode(64 + n) + '. ' + s;
        else if (f === 'bullet') { if (s.length < 30) s = '• ' + s; }
      }
    }
    return s;
  };
  const tables = [], lines = [];
  const body = n => { for (const c of n.children) {
    if (c.localName === 'p') lines.push(...para(c).split('\n'));
    else if (c.localName === 'tbl') {
      const rows = kids(c, 'tr').map(r => kids(r, 'tc').map(tc => els(tc, 'p').map(para).join('\n')));
      tables.push(rows); rows.forEach(r => r.forEach(x => lines.push(...x.split('\n'))));
    } else if (c.localName === 'sdt' || c.localName === 'sdtContent') body(c);
  } };
  body(els(d, 'body')[0]);
  return {tables, lines};
}

/* ---------- PDF ---------- */
let pdfP = null;
function pdfLib() {
  const base = new URL('pdf/', document.baseURI).href;
  return pdfP || (pdfP = (async () => { const [lib] = await Promise.all([import(base + 'pdf.js'), import(base + 'pdf.worker.js')]); return {lib, base}; })().catch(e => { pdfP = null; throw err('PDF 讀取元件載入失敗，請重新整理再試，或改用貼上文字'); }));
}
async function pdf(buf, onStep) {
  const {lib, base} = await pdfLib(); let doc;
  try { doc = await lib.getDocument({data: new Uint8Array(buf), cMapUrl: base + 'cmaps/', cMapPacked: true, isEvalSupported: false}).promise; }
  catch (e) { throw err(e && e.name === 'PasswordException' ? '這份 PDF 有密碼，請先解除密碼' : '這份 PDF 打不開，可能已經損壞'); }
  const pages = [];
  for (let i = 1; i <= doc.numPages; i++) {
    if (onStep) onStep(i, doc.numPages);
    const it = (await (await doc.getPage(i)).getTextContent()).items.filter(t => t.str && t.str.trim());
    const rows = [];
    for (const t of it) {
      const x = t.transform[4], y = t.transform[5], h = Math.hypot(t.transform[2], t.transform[3]) || 10;
      let r = rows.find(r => Math.abs(r.y - y) < Math.min(r.h, h) * .45);
      if (!r) rows.push(r = {y, h, a: []});
      r.a.push({x, w: t.width, s: t.str, h});
    }
    rows.sort((a, b) => b.y - a.y);
    pages.push(rows.map(r => { r.a.sort((a, b) => a.x - b.x); let s = '', end = null;
      for (const t of r.a) { if (end !== null) { const g = t.x - end; if (g > t.h * 1.5) s += '   '; else if (g > t.h * .18 && !/\s$/.test(s) && !/^\s/.test(t.s)) s += ' '; } s += t.s; end = t.x + t.w; }
      return s.trim(); }));
  }
  /* 每頁重複的頁首、頁尾不是題目 */
  const seen = {}, key = l => l.replace(/\d+/g, '#');
  pages.forEach(p => new Set([...p.slice(0, 2), ...p.slice(-2)].map(key)).forEach(k => { seen[k] = (seen[k] || 0) + 1; }));
  const edge = (p, i) => i < 2 || i >= p.length - 2;
  const lines = pages.flatMap(p => p.filter((l, i) => !(edge(p, i) && pages.length > 2 && seen[key(l)] >= Math.max(3, pages.length * .6))));
  if (lines.join('').length < 10) throw err('這份 PDF 裡沒有可以讀取的文字，可能是掃描檔或圖片');
  return lines;
}

/* ---------- 文字 → 題目 ---------- */
const FOOT = /^\s*(?:.{0,80}\s)?(?:page\s*\d+\s*(?:of|\/)\s*\d+|第\s*\d+\s*頁(?:\s*[,，\/]?\s*共\s*\d+\s*頁)?)\s*$/i;
const ANS = /^\s*(?:[（(【\[]\s*)?(?:正確答案|正確解答|參考答案|標準答案|答案|解答|解析|說明|選項|秒數|時間|answers?\b|correct answer|đáp án|jawaban|options?\b)\s*(?:[:：】\]）)|]|$)/i;
const OPT = /^\s*(?:[（(]\s*[A-FＡ-Ｆa-f1-6]\s*[)）]|[A-FＡ-Ｆ]\s*[.．、:：)）]|[a-f]\s*[.)]|[①-⑥Ⓐ-Ⓕⓐ-ⓕ]|[•●○◯□■▲◆▢☐☑✓✔]\s*)/;
const INL = /\s*(?:[（(]\s*[AＡ1]\s*[)）]|(?:^|\s)[AＡ]\s*[.．、:：)）]|[①Ⓐ])\s*\S.*?(?:[（(]\s*[BＢ2]\s*[)）]|\s[BＢ]\s*[.．、:：)）]|[②Ⓑ]).*$/;
const QN = /^\s*(?:[（(]\s*[A-Fa-f1-6]?\s*[)）]\s*)?(?:第\s*(\d{1,3})\s*題|(?:Q|題目|問題|question)\s*(\d{1,3})(?!\d)|(\d{1,3})(?=\s*[.．、:：)）]))\s*[.．、:：)）]?\s*(.*)$/i;
const kind = l => KANA.test(l) ? 'j' : HAN.test(l) ? 'c' : 'l';

/* 一題裡的幾行字分成題目和翻譯；wrapped：PDF 會把長句拆行，要接回去 */
function split(lines, wrapped) {
  const G = [];
  for (let l of lines) {
    l = l.replace(/[\t ]+/g, ' ').trim(); if (!l) continue;
    const m = HAN.test(l) && !KANA.test(l) && l.match(/^(.*[\u3400-\u9fff].*?)\s*[\/／|｜]\s*([^\u3400-\u9fff]{6,})$/);
    for (const s of m ? [m[1], m[2]] : [l]) {
      const k = kind(s), g = G[G.length - 1];
      if (g && (g.k === k || (g.k === 'j' && k === 'c'))) {
        const p = g.t[g.t.length - 1];
        if (wrapped) g.t[g.t.length - 1] = p + (/[A-Za-z0-9\u00c0-\u024f\u1e00-\u1eff,.;:%)"'-]$/.test(p) && /^[A-Za-z0-9\u00c0-\u024f\u1e00-\u1eff("'-]/.test(s) || /[\uac00-\ud7a3]/.test(p) ? ' ' : '') + s; else g.t.push(s);
      } else G.push({k, t: [s]});
    }
  }
  return {text: G.length ? G[0].t.join('\n') : '', text2: G.slice(1).map(g => g.t.join('\n')).join('\n')};
}
function fromLines(lines, wrapped) {
  const out = []; let q = null, prev = 0;
  lines = lines.map(l => l.replace(/\u00a0/g, ' ')).filter(l => !FOOT.test(l));
  const nums = lines.map(l => { const m = !/^\s*[（(]\s*\d+\s*[)）]\s*\S/.test(l) || /^\s*[（(]\s*\d\s*[)）]\s*\d+\s*[.．、]/.test(l) ? l.match(QN) : null; return m ? {n: +(m[1] || m[2] || m[3]), t: m[4]} : null; });
  const ones = nums.filter(x => x && x.n === 1).length, seq = nums.filter(Boolean), plain = ones > 2 || (seq.length > 2 && seq[0].n === 1 && seq[1].n === 1);
  /* 只接受照順序往下數的題號。選項也寫成 1. 2. 3. 時，後面接著「1.」的才是題目 */
  lines.forEach((l, i) => {
    const m = nums[i];
    if (m) {
      const nx = nums.slice(i + 1).find(Boolean);
      const ok = plain ? m.n === prev + 1 && (!nx || nx.n === 1)
        : !q ? m.n <= 1 || seq.length === 1 || !ones : m.n === prev + 1 || (q.done && m.n > prev && m.n <= prev + 3);
      if (ok) { q = {no: String(m.n), l: [], done: false}; out.push(q); prev = m.n; l = m.t; }
      else if (plain && q) { q.done = true; return; }
    }
    if (!q || q.done) return;
    if (OPT.test(l) || ANS.test(l)) { if (q.l.join('').trim()) q.done = true; return; }
    const c = l.replace(INL, ''); if (c !== l) { if (c.trim()) q.l.push(c); q.done = true; return; }
    q.l.push(l);
  });
  let r = out.map(o => ({no: o.no, ...split(o.l, wrapped)})).filter(o => o.text);
  if (r.length) return r;
  /* 沒有題號：空行分題，或一行一題 */
  const blocks = []; let b = null, done = false;
  for (const l of lines) {
    if (!l.trim()) { b = null; continue; }
    if (OPT.test(l) || ANS.test(l)) { done = true; continue; }
    if (!b || done) { blocks.push(b = []); done = false; }
    const c = l.replace(INL, ''); if (c !== l) done = true; if (c.trim()) b.push(c);
  }
  const each = blocks.length > 1 ? blocks.filter(x => x.length) : (() => { const g = []; for (const l of blocks.flat()) { const p = g[g.length - 1]; if (p && HAN.test(p[0]) && !HAN.test(l) && !KANA.test(l) && p.length < 3) p.push(l); else g.push([l]); } return g; })();
  return each.map((b, i) => ({no: '', ...split(b, wrapped)})).filter(o => o.text);
}

/* ---------- 表格 → 題目 ---------- */
const HQ = /^\s*(?:題目|問題|題幹|question|soal|câu hỏi|pertanyaan|質問|문제)/i, HNQ = /題號|編號|題型|類型|圖片|數量|type|number|image|^\s*題目\s*(?:數|順序)/i;
const HT = /翻譯|譯文|第二語言|補充|translation|英文|英語|越南?文|越語|印尼|泰文|日文|韓文|english/i, HN = /^\s*(?:no\.?|#|序號?|題號|編號|number|第幾題)\s*$/i;
function fromTable(rows) {
  let h = -1, qc = -1;
  for (let i = 0; i < Math.min(rows.length, 15) && h < 0; i++) { const c = rows[i].findIndex(x => x && x.length < 60 && HQ.test(x) && !HNQ.test(x.split('\n')[0])); if (c >= 0 && rows[i].filter(Boolean).length > 1) { h = i; qc = c; } }
  if (h < 0) return null;
  const nc = rows[h].findIndex(x => x && HN.test(x.split('\n')[0])), tc = rows[h].findIndex((x, i) => x && i !== qc && x.length < 40 && HT.test(x) && !/選項|答案|option|answer/i.test(x));
  const out = [];
  for (const r of rows.slice(h + 1)) {
    const t = (r[qc] || '').trim(); if (!t) continue;
    const m = t.match(/^\s*(\d{1,3})\s*[.．、]\s*(?=\D)([\s\S]+)$/), s = split((m ? m[2] : t).split(/\r?\n/), false);
    const n = nc >= 0 ? (r[nc] || '').trim() : '', x = tc >= 0 ? (r[tc] || '').trim() : '';
    out.push({no: /^\d+(\.0+)?$/.test(n) ? String(parseInt(n, 10)) : m ? m[1] : '', text: s.text, text2: [s.text2, x].filter(Boolean).join('\n')});
  }
  return out;
}
/* 沒有標題列的表格：平均字數最多的那一欄當題目 */
function guessTable(rows) {
  const n = Math.max(0, ...rows.map(r => r.length)); let best = -1, len = 0;
  for (let c = 0; c < n; c++) { const v = rows.map(r => r[c] || '').filter(x => x && !/^[\d.,\s]+$/.test(x)); const a = v.length > rows.length * .4 ? v.join('').length / v.length : 0; if (a > len) { len = a; best = c; } }
  if (best < 0) return [];
  return fromTable([['題目', 'x'], ...rows.map(r => [r[best] || '', ''])]) || [];
}
const fromTables = ts => { const r = ts.map(fromTable).filter(Boolean).flat(); return r.length ? r : null; };
const decode = buf => { try { return new TextDecoder('utf-8', {fatal: true}).decode(buf); } catch (e) { const u = new Uint8Array(buf); return new TextDecoder(u[0] === 255 && u[1] === 254 ? 'utf-16le' : 'big5').decode(buf); } };
const number = r => r.map((o, i) => ({...o, no: o.no || String(i + 1)}));

function fromText(t) {
  t = t.replace(/\r\n?/g, '\n').normalize('NFC');
  if (/\t/.test(t)) { const r = fromTables([csv(t)]); if (r) return number(r); }
  return number(fromLines(t.split('\n'), false));
}
async function fromFile(f, onStep) {
  const ext = (f.name.match(/\.([^.]+)$/) || ['', ''])[1].toLowerCase(), buf = await f.arrayBuffer(); let r;
  if (ext === 'xlsx' || ext === 'xlsm') { const t = await xlsx(buf); r = fromTables(t) || t.map(guessTable).find(x => x.length) || []; }
  else if (ext === 'docx') { const d = await docx(buf); r = fromTables(d.tables) || fromLines(d.lines, false); }
  else if (ext === 'pdf') r = fromLines(await pdf(buf, onStep), true);
  else if (ext === 'csv' || ext === 'tsv') { const t = csv(decode(buf)); r = fromTables([t]) || guessTable(t); }
  else if (ext === 'txt' || ext === 'md') return fromText(decode(buf));
  else throw err(ext === 'doc' || ext === 'xls' ? `舊版的 .${ext} 讀不了，請另存成 .${ext}x 再上傳` : '請上傳 Excel、Word、PDF、CSV 或純文字檔');
  return number(r).map(o => ({...o, text: o.text.normalize('NFC'), text2: o.text2.normalize('NFC')}));
}
window.QuizImport = {fromFile, fromText};
})();
