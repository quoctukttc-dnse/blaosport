/* PKL builder core – SCAVI / B'Lao Arena packing list tool
 * Reads DHCT, PKL MẪU, TT đặc biệt from an .xlsx (via JSZip), appends new packing lists
 * per Destination sheet by editing the sheet XML directly (keeps pivots, links, styles intact).
 * Works in browser (window.PKL) and Node (globalThis.PKL).
 */
(function (root) {
  'use strict';

  const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

  // ---------- small helpers ----------
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const unesc = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (m, d) => String.fromCharCode(+d)).replace(/&#x([0-9a-f]+);/gi, (m, h) => String.fromCharCode(parseInt(h, 16))).replace(/&amp;/g, '&');
  const colNum = L => { let n = 0; for (const ch of L) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
  const colLet = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const splitRef = ref => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return { col: m[1], row: +m[2] }; };
  const norm = v => { if (v === null || v === undefined) return ''; let s = String(v).trim(); if (/^\d+(\.0+)?$/.test(s)) return String(parseInt(s, 10)); return s.toUpperCase(); };
  const normName = s => String(s || '').trim().toUpperCase();
  const attr = (a, name) => { const m = new RegExp('\\b' + name + '="([^"]*)"').exec(a); return m ? m[1] : null; };

  // ---------- shared strings ----------
  function parseSST(xml) {
    const out = [];
    if (!xml) return out;
    const re = /<si>([\s\S]*?)<\/si>/g; let m;
    while ((m = re.exec(xml))) {
      let txt = ''; const tr = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g; let t;
      // ignore phonetic runs
      const body = m[1].replace(/<rPh[\s\S]*?<\/rPh>/g, '');
      while ((t = tr.exec(body))) txt += unesc(t[1]);
      out.push(txt);
    }
    return out;
  }

  // ---------- sheet XML parsing ----------
  // returns {head, rows:[{r, attrs, xml, cells:{COL:{s,t,f,v,raw}}}], tail}
  function parseSheet(xml, sst) {
    const i0 = xml.indexOf('<sheetData');
    let sdOpenEnd, sdClose;
    if (/<sheetData\s*\/>/.test(xml)) {
      const m = /<sheetData\s*\/>/.exec(xml);
      return { head: xml.slice(0, m.index), rows: [], tail: xml.slice(m.index + m[0].length), selfClosed: true };
    }
    sdOpenEnd = xml.indexOf('>', i0) + 1;
    sdClose = xml.indexOf('</sheetData>');
    const head = xml.slice(0, sdOpenEnd - 0).replace(/<sheetData[^>]*>$/, '');
    const body = xml.slice(sdOpenEnd, sdClose);
    const tail = xml.slice(sdClose + '</sheetData>'.length);
    const rows = [];
    const rre = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g; let m;
    while ((m = rre.exec(body))) {
      const attrs = m[1]; const r = +attr(attrs, 'r');
      const cells = {};
      if (m[2]) {
        const cre = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let c;
        while ((c = cre.exec(m[2]))) {
          const ca = c[1]; const ref = attr(ca, 'r'); if (!ref) continue;
          const col = splitRef(ref).col;
          const t = attr(ca, 't'); const s = attr(ca, 's');
          let f = null, v = null;
          if (c[2]) {
            const fm = /<f\b[^>]*?(?:\/>|>([\s\S]*?)<\/f>)/.exec(c[2]);
            if (fm) f = fm[1] !== undefined ? unesc(fm[1]) : '';
            const vm = /<v>([\s\S]*?)<\/v>/.exec(c[2]);
            if (vm) v = unesc(vm[1]);
            if (t === 'inlineStr') { const im = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/.exec(c[2]); v = im ? unesc(im[1]) : ''; }
          }
          let val = v;
          if (t === 's' && v !== null) val = sst[+v];
          else if ((t === null || t === 'n') && v !== null && v !== '') val = +v;
          cells[col] = { s, t, f, v: val, hasContent: f !== null || v !== null };
        }
      }
      rows.push({ r, attrs, xml: m[0], cells });
    }
    return { head, rows, tail };
  }

  const cellVal = (row, col) => (row && row.cells[col]) ? row.cells[col].v : null;

  // ---------- workbook map ----------
  async function loadWorkbook(zip) {
    const wbXml = await zip.file('xl/workbook.xml').async('string');
    const relsXml = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    const sstFile = zip.file('xl/sharedStrings.xml');
    const sst = parseSST(sstFile ? await sstFile.async('string') : '');
    const rels = {};
    relsXml.replace(/<Relationship\b([^>]*)\/?>/g, (m, a) => { rels[attr(a, 'Id')] = { target: attr(a, 'Target'), type: attr(a, 'Type') }; });
    const sheets = [];
    wbXml.replace(/<sheet\b([^>]*)\/>/g, (m, a) => {
      const rid = /r:id="([^"]+)"/.exec(a)[1];
      let target = rels[rid].target.replace(/^\/?xl\//, '').replace(/^\//, '');
      sheets.push({ name: unesc(attr(a, 'name')), sheetId: +attr(a, 'sheetId'), rid, path: 'xl/' + target, state: attr(a, 'state') });
    });
    return { wbXml, relsXml, sst, sheets };
  }

  function findSheet(wb, name) {
    const n = normName(name);
    return wb.sheets.find(s => normName(s.name) === n) || null;
  }

  // ---------- size ordering ----------
  const LETTER = ['XXXS', '3XS', 'XXS', '2XS', 'XS', 'S', 'M', 'L', 'XL', 'XXL', '2XL', 'XXXL', '3XL', '4XL', '5XL'];
  function sizeKey(sz) {
    const s = String(sz).trim().toUpperCase();
    const m = /^(\d+(?:\.\d+)?)/.exec(s);
    if (m) return [0, parseFloat(m[1]), s];
    const i = LETTER.indexOf(s);
    if (i >= 0) return [1, i, s];
    return [2, 0, s];
  }
  function cmpSize(a, b) { const x = sizeKey(a), y = sizeKey(b); for (let i = 0; i < 3; i++) { if (x[i] < y[i]) return -1; if (x[i] > y[i]) return 1; } return 0; }

  // ---------- read inputs ----------
  function readDHCT(parsed) {
    // find header row containing "Destination"
    let hdr = null;
    for (const r of parsed.rows) {
      for (const [col, c] of Object.entries(r.cells)) if (typeof c.v === 'string' && /^destination/i.test(c.v.trim())) { hdr = r; break; }
      if (hdr) break;
    }
    if (!hdr) throw new Error('Không tìm thấy dòng tiêu đề (cột "Destination") trong sheet DHCT');
    const map = {};
    for (const [col, c] of Object.entries(hdr.cells)) if (c.v !== null) map[String(c.v).trim().toLowerCase()] = col;
    const pick = (...names) => { for (const n of names) { for (const k in map) if (k === n || k.startsWith(n)) return map[k]; } return null; };
    const C = {
      dest: pick('destination'), doc: pick('document'), cust: pick('customer'), po: pick('purch.doc', 'po', 'order'),
      style: pick('style'), color: pick('color'), desc: pick('correct color_desc', 'color_desc', 'color desc'),
      size: pick('size'), qty: pick('sum of deliv', 'deliv. datqty', 'qty', 'quantity')
    };
    // color: ensure exact "color" not desc
    for (const k in map) if (k === 'color') C.color = map[k];
    for (const k of ['dest', 'po', 'style', 'color', 'size', 'qty']) if (!C[k]) throw new Error('Sheet DHCT thiếu cột: ' + k);
    const lines = []; const skippedLines = [];
    for (const r of parsed.rows) {
      if (r.r <= hdr.r) continue;
      const dest = cellVal(r, C.dest); const qty = cellVal(r, C.qty);
      if (dest === null || dest === '' || typeof qty !== 'number' || !(qty > 0)) continue;
      if (/total/i.test(String(dest))) continue;
      if (/^#|^\(blank\)$/i.test(String(dest).trim())) { skippedLines.push({ row: r.r, dest: String(dest), qty }); continue; }
      lines.push({
        row: r.r, dest: String(dest).trim(), doc: cellVal(r, C.doc), cust: cellVal(r, C.cust),
        po: String(cellVal(r, C.po) ?? '').trim(), style: String(cellVal(r, C.style) ?? '').trim(),
        color: String(cellVal(r, C.color) ?? '').trim(), desc: String(cellVal(r, C.desc) ?? '').trim(),
        size: String(cellVal(r, C.size) ?? '').trim(), qty
      });
    }
    lines.skipped = skippedLines;
    return lines;
  }

  function readSpecial(parsed) {
    // header row 1: Purch.Doc. (E), Style (G), Color (I), Material (K), Qty in outer box (Q), Lenght/Width/Height (T,U,V)
    const out = { bySize: {}, byColor: {} };
    if (!parsed) return out;
    let hdr = parsed.rows.find(r => Object.values(r.cells).some(c => typeof c.v === 'string' && /purch/i.test(c.v)));
    if (!hdr) return out;
    const map = {}; for (const [col, c] of Object.entries(hdr.cells)) if (c.v !== null) map[String(c.v).trim().toLowerCase()] = col;
    const find = re => { for (const k in map) if (re.test(k)) return map[k]; return null; };
    const C = { po: find(/^purch/), style: find(/^style$/), color: find(/^color$/), mat: find(/^material/), cap: find(/outer\s*box|pcs per carton/), L: find(/^len/), W: find(/^width/), H: find(/^height/) };
    if (!C.po || !C.style || !C.color || !C.cap) return out;
    for (const r of parsed.rows) {
      if (r.r <= hdr.r) continue;
      const po = cellVal(r, C.po); if (po === null || po === '') continue;
      const cap = +cellVal(r, C.cap); if (!(cap > 0)) continue;
      const L = +cellVal(r, C.L) || 0, W = +cellVal(r, C.W) || 0, H = +cellVal(r, C.H) || 0;
      const toCm = x => { const v = x >= 100 ? x / 10 : x; return Math.round(v * 10) / 10; };
      const carton = (L > 0 && W > 0 && H > 0) ? `${toCm(L)}*${toCm(W)}*${toCm(H)}` : null;
      const spec = { cap, carton, row: r.r };
      const key = [norm(po), norm(cellVal(r, C.style)), norm(cellVal(r, C.color))].join('|');
      if (!out.byColor[key]) out.byColor[key] = spec;
      const mat = C.mat ? String(cellVal(r, C.mat) ?? '') : '';
      const parts = mat.split('_');
      if (parts.length >= 3) out.bySize[key + '|' + norm(parts.slice(2).join('_'))] = spec;
    }
    return out;
  }

  // ---------- template styles from PKL MẪU ----------
  function readTemplate(parsed) {
    // locate first header row ("ORDER" in column C)
    const hdrRow = parsed.rows.find(r => typeof cellVal(r, 'C') === 'string' && cellVal(r, 'C').trim().toUpperCase() === 'ORDER');
    if (!hdrRow) throw new Error('PKL MẪU: không tìm thấy dòng tiêu đề (ORDER)');
    const H = hdrRow.r;
    const byR = {}; parsed.rows.forEach(r => byR[r.r] = r);
    // title row: row with "PACKING LIST" above header
    let titleR = H - 6;
    for (let r = H - 1; r >= 1; r--) { const row = byR[r]; if (row && Object.values(row.cells).some(c => typeof c.v === 'string' && /PACKING LIST/i.test(c.v))) { titleR = r; break; } }
    // total row: first row after header with SUM in column I
    let totalR = null;
    for (let r = H + 1; r < H + 200; r++) { const row = byR[r]; if (row && row.cells.I && row.cells.I.f && /^SUM\(/i.test(row.cells.I.f)) { totalR = r; break; } }
    if (!totalR) throw new Error('PKL MẪU: không tìm thấy dòng tổng');
    const styleOf = r => { const row = byR[r]; const st = {}; if (row) for (const [c, v] of Object.entries(row.cells)) st[c] = v.s; const ht = row ? attr(row.attrs, 'ht') : null; const ch = row ? attr(row.attrs, 'customHeight') : null; return { st, ht, ch }; };
    const tpl = {
      titleR, headerR: H, totalR,
      pre: [1, 2].map(styleOf),               // rows before first block on a new sheet
      top: [], header: styleOf(H), first: styleOf(H + 1), data: styleOf(H + 2), total: styleOf(totalR),
      gap: [styleOf(totalR + 1), styleOf(totalR + 2)],
      texts: {}, carTable: [], headerCells: {}
    };
    for (let r = titleR; r < H; r++) tpl.top.push(styleOf(r));
    // texts
    for (let r = titleR; r < H; r++) {
      const row = byR[r]; if (!row) continue;
      for (const [c, v] of Object.entries(row.cells)) if (v.v !== null && !v.f && c !== 'T' && c !== 'U') tpl.texts[(r - titleR) + ':' + c] = v.v;
      if (row.cells.T && row.cells.T.v !== null) tpl.carTable.push({ off: r - titleR, carton: String(row.cells.T.v), w: row.cells.U ? row.cells.U.v : null });
      // keep Q/R/S formulas pattern of carton table rows
    }
    for (const [c, v] of Object.entries(hdrRow.cells)) if (v.v !== null) tpl.headerCells[c] = v.v;
    // CF dxf ids
    const gt = /<cfRule[^>]*dxfId="(\d+)"[^>]*operator="greaterThan"/.exec(parsed.tail) || /<cfRule[^>]*operator="greaterThan"[^>]*dxfId="(\d+)"/.exec(parsed.tail);
    const lt = /<cfRule[^>]*dxfId="(\d+)"[^>]*operator="lessThan"/.exec(parsed.tail) || /<cfRule[^>]*operator="lessThan"[^>]*dxfId="(\d+)"/.exec(parsed.tail);
    tpl.dxfGt = gt ? gt[1] : null; tpl.dxfLt = lt ? lt[1] : null;
    tpl.title = tpl.texts['0:F'] || 'PACKING LIST';
    return tpl;
  }

  // ---------- packing ----------
  function cartonForQty(q, rules) {
    for (const r of rules) if (q <= r.max) return r.carton;
    return rules[rules.length - 1].carton;
  }

  // sizes: [{size, qty}] sorted. returns boxes rows: [{kind:'full'|'mix', count, items:[{size,qty}], carton}]
  function packGroup(sizes, cap, cartonFn) {
    const fulls = [], bins = [];
    for (const s of sizes) {
      const n = Math.floor(s.qty / cap), rem = s.qty - n * cap;
      if (n > 0) fulls.push({ kind: 'full', count: n, items: [{ size: s.size, qty: cap }], total: cap });
      if (rem > 0) {
        let b = bins.find(b => b.total + rem <= cap);
        if (!b) { b = { kind: 'mix', count: 1, items: [], total: 0 }; bins.push(b); }
        b.items.push({ size: s.size, qty: rem }); b.total += rem;
      }
    }
    const boxes = fulls.concat(bins);
    boxes.forEach(b => b.carton = cartonFn(b.total));
    return boxes;
  }

  // ---------- XML row builders ----------
  function cellXml(ref, s, val) {
    const sa = (s !== null && s !== undefined) ? ` s="${s}"` : '';
    if (val === undefined || val === null || val === '') return `<c r="${ref}"${sa}/>`;
    if (typeof val === 'object' && val.f !== undefined) return `<c r="${ref}"${sa}><f>${esc(val.f)}</f></c>`;
    if (typeof val === 'number') return `<c r="${ref}"${sa}><v>${val}</v></c>`;
    return `<c r="${ref}"${sa} t="inlineStr"><is><t xml:space="preserve">${esc(val)}</t></is></c>`;
  }
  function rowXml(r, style, values) {
    const cols = new Set(Object.keys(style.st).concat(Object.keys(values)));
    const list = [...cols].sort((a, b) => colNum(a) - colNum(b));
    let a = `<row r="${r}"`;
    if (style.ht) a += ` ht="${style.ht}"` + (style.ch ? ` customHeight="1"` : '');
    a += '>';
    for (const c of list) a += cellXml(c + r, style.st[c], values[c]);
    return a + '</row>';
  }
  const F = f => ({ f });

  // Build one PKL block starting at title row T. prevBoxRow: row of previous box (for CTN numbering) or null
  function buildBlock(T, grp, tpl, opts, prevBoxRow) {
    const rows = []; const merges = []; const cf = [];
    const top = tpl.top; const nTop = top.length; // title .. row before header
    // carton lookup table (template + extra special cartons)
    const table = tpl.carTable.map(x => ({ off: x.off, carton: x.carton, w: x.w }));
    const known = new Set(table.map(x => x.carton));
    const extra = [...new Set(grp.boxes.map(b => b.carton))].filter(c => !known.has(c));
    let nextOff = table.length ? Math.max(...table.map(t => t.off)) + 1 : 0;
    for (const c of extra) { if (nextOff < nTop) table.push({ off: nextOff++, carton: c, w: null, added: true }); }
    const tStart = T + Math.min(...table.map(t => t.off)), tEnd = T + Math.max(...table.map(t => t.off));
    for (let i = 0; i < nTop; i++) {
      const r = T + i; const v = {};
      for (const k in tpl.texts) { const [off, c] = k.split(':'); if (+off === i) v[c] = tpl.texts[k]; }
      if (i === 0) v.F = opts.title;
      const tb = table.find(t => t.off === i);
      if (tb) {
        v.T = tb.carton; if (tb.w !== null && tb.w !== undefined) v.U = tb.w;
        v.Q = F(`LEFT(T${r},2)*MID(T${r},4,2)*RIGHT(T${r},2)/1000000*O${r}`); v.R = F(`+V${r}*O${r}`); v.S = F(`W${r}*O${r}`);
      }
      // customer / country / document / customer code rows
      for (const k in tpl.texts) {
        const [off, c] = k.split(':'); if (+off !== i) continue;
        const t = String(tpl.texts[k]).toUpperCase();
        if (/^COUNTRY/.test(t)) v[colLet(colNum(c) + 1)] = opts.country;
        if (/^DOCUMENT/.test(t) && grp.doc) v[colLet(colNum(c) + 1)] = grp.doc;
        if (/^CUSTOMER CODE/.test(t) && grp.cust) v[colLet(colNum(c) + 1)] = grp.cust;
      }
      const st = { ...top[i] }; st.st = { ...top[i].st };
      if (tb && tb.added) { st.st.T = top[0].st.T || st.st.T; st.st.U = top[0].st.U || st.st.U; }
      rows.push(rowXml(r, st, v));
    }
    const Hr = T + nTop;
    rows.push(rowXml(Hr, tpl.header, tpl.headerCells));
    // data rows
    const d0 = Hr + 1;
    const dataLines = [];
    grp.boxes.forEach(b => b.items.forEach((it, idx) => dataLines.push({ b, it, first: idx === 0 })));
    const nData = Math.max(dataLines.length, grp.sizes.length);
    const d1 = d0 + nData - 1;
    const tblRef = `$T$${tStart}:$U$${tEnd}`;
    let lastBox = prevBoxRow; let boxRow = null; let firstLine = true;
    for (let k = 0; k < nData; k++) {
      const r = d0 + k; const v = {}; const L = dataLines[k];
      if (L) {
        if (L.first) {
          boxRow = r;
          v.A = lastBox ? F(`B${lastBox}+1`) : 1;
          v.B = F(`+A${r}+I${r}-1`);
          v.I = L.b.count;
          v.K = F(`LEFT(N${r},2)*MID(N${r},4,2)*RIGHT(N${r},2)/1000000*I${r}`);
          v.L = F(`+P${r}*I${r}`); v.M = F(`+Q${r}*I${r}`);
          v.N = L.b.carton;
          v.P = F(`Q${r}-(VLOOKUP(N${r},${tblRef},2,0))`); v.Q = 0;
          lastBox = r;
          if (L.b.items.length > 1) merges.push(`I${r}:I${r + L.b.items.length - 1}`);
        }
        if (firstLine) { v.C = grp.po; v.D = grp.style; v.E = grp.color; v.F = grp.desc; firstLine = false; }
        v.G = L.it.size; v.H = L.it.qty;
        v.J = F(`+I${boxRow}*H${r}`);
      }
      const sz = grp.sizes[k];
      if (sz) {
        v.R = sz.size; v.S = sz.qty;
        v.V = F(`SUMIF($G$${d0}:$G$${d1},R${r},$J$${d0}:$J$${d1})`);
        v.W = F(`+S${r}-V${r}`);
      }
      rows.push(rowXml(r, k === 0 ? tpl.first : tpl.data, v));
    }
    const Tr = d1 + 1;
    const tv = {};
    for (const c of ['I', 'J', 'K', 'L', 'M', 'S', 'T', 'U', 'V', 'W']) tv[c] = F(`SUM(${c}${d0}:${c}${d1})`);
    rows.push(rowXml(Tr, tpl.total, tv));
    rows.push(rowXml(Tr + 1, tpl.gap[0], {}));
    rows.push(rowXml(Tr + 2, tpl.gap[1], {}));
    cf.push({ sqref: `W${d0}:W${d1}`, op: 'greaterThan', dxf: tpl.dxfGt });
    cf.push({ sqref: `W${d0}:W${d1}`, op: 'lessThan', dxf: tpl.dxfLt });
    return { rows, merges, cf, nextT: Tr + 3, lastBox, firstRow: T, lastRow: Tr + 2, boxes: grp.boxes.reduce((a, b) => a + b.count, 0) };
  }

  // ---------- existing keys in a destination sheet ----------
  function existingKeys(parsed) {
    const full = new Set(), sc = new Set();
    for (const r of parsed.rows) {
      const C = cellVal(r, 'C'), D = cellVal(r, 'D'), E = cellVal(r, 'E');
      if (C === null || D === null) continue;
      const nc = norm(C), nd = norm(D), ne = norm(E);
      if (E !== null) full.add(nc + '|' + nd + '|' + ne);
      if (String(C).trim().length < 8) sc.add(nc + '|' + nd); // shifted layout (no PO)
    }
    return { has: (po, st, co) => full.has(norm(po) + '|' + norm(st) + '|' + norm(co)) || sc.has(norm(st) + '|' + norm(co)) };
  }

  // Find where real (filled) packing lists end. Empty pre-made template blocks after that are replaced.
  function sheetEnd(parsed) {
    const rows = parsed.rows;
    let lastData = 0;
    for (const r of rows) {
      const g = r.cells.G, h = r.cells.H;
      if (g && g.v !== null && g.v !== '' && h && typeof h.v === 'number' && h.v > 0 && !h.f) lastData = Math.max(lastData, r.r);
    }
    if (!lastData) return { T: 3, lastBox: null, empty: true };
    let totalRow = lastData;
    for (const r of rows) {
      if (r.r <= lastData) continue;
      if (r.cells.I && r.cells.I.f && /^SUM\(/i.test(r.cells.I.f)) { totalRow = r.r; break; }
      if (r.r > lastData + 60) break;
    }
    let lastBox = null;
    for (const r of rows) {
      if (r.r > lastData) break;
      const a = r.cells.A; if (!a || !a.hasContent) continue;
      if (!a.f && typeof a.v !== 'number') continue;
      if (r.cells.B && r.cells.B.f !== null) lastBox = r.r;
    }
    return { T: totalRow + 3, lastBox, empty: false };
  }

  // ---------- sheet writers ----------
  function insertCF(tail, cfs, prioStart) {
    if (!cfs.length) return tail;
    let p = prioStart; let x = '';
    for (const c of cfs) { if (c.dxf === null) continue; x += `<conditionalFormatting sqref="${c.sqref}"><cfRule type="cellIs" dxfId="${c.dxf}" priority="${p++}" operator="${c.op}"><formula>0</formula></cfRule></conditionalFormatting>`; }
    const lastCF = tail.lastIndexOf('</conditionalFormatting>');
    if (lastCF >= 0) { const i = lastCF + '</conditionalFormatting>'.length; return tail.slice(0, i) + x + tail.slice(i); }
    const anchors = ['<dataValidations', '<hyperlinks', '<printOptions', '<pageMargins', '<pageSetup', '<headerFooter', '<rowBreaks', '<colBreaks', '<customProperties', '<ignoredErrors', '<drawing', '<legacyDrawing', '<picture', '<oleObjects', '<controls', '<webPublishItems', '<tableParts', '<extLst', '</worksheet>'];
    for (const a of anchors) { const i = tail.indexOf(a); if (i >= 0) return tail.slice(0, i) + x + tail.slice(i); }
    return tail + x;
  }
  function insertMerges(tail, merges) {
    if (!merges.length) return tail;
    const x = merges.map(m => `<mergeCell ref="${m}"/>`).join('');
    const m = /<mergeCells count="(\d+)">/.exec(tail);
    if (m) {
      return tail.replace(/<mergeCells count="(\d+)">/, `<mergeCells count="${+m[1] + merges.length}">`).replace('</mergeCells>', x + '</mergeCells>');
    }
    const block = `<mergeCells count="${merges.length}">${x}</mergeCells>`;
    const anchors = ['<phoneticPr', '<conditionalFormatting', '<dataValidations', '<hyperlinks', '<printOptions', '<pageMargins', '<pageSetup', '<headerFooter', '<drawing', '<legacyDrawing', '<tableParts', '<extLst', '</worksheet>'];
    for (const a of anchors) { const i = tail.indexOf(a); if (i >= 0) return tail.slice(0, i) + block + tail.slice(i); }
    return tail + block;
  }
  const maxPriority = xml => { let m = 0; xml.replace(/priority="(\d+)"/g, (a, p) => { m = Math.max(m, +p); }); return m; };
  function setDimension(head, lastRow) {
    return head.replace(/<dimension ref="([^"]*)"\/>/, (m, ref) => {
      const end = ref.split(':').pop(); const em = /^([A-Z]+)(\d+)$/.exec(end);
      const lastCol = em && colNum(em[1]) > 24 ? em[1] : 'X';
      const lr = em ? Math.max(+em[2], lastRow) : lastRow;
      return `<dimension ref="A1:${lastCol}${lr}"/>`;
    });
  }

  // ---------- main ----------
  async function process(zip, options) {
    const opts = Object.assign({
      cap: 80,
      cartonRules: [{ max: 10, carton: '40*30*10' }, { max: 40, carton: '40*30*20' }, { max: 80, carton: '60*40*20' }],
      title: null, onlyDest: null
    }, options || {});
    const log = [];
    const wb = await loadWorkbook(zip);
    const shDHCT = findSheet(wb, opts.dhctSheet || 'DHCT'); if (!shDHCT) throw new Error('Không tìm thấy sheet DHCT');
    const shTpl = wb.sheets.find(s => /^PKL\s*M[ẪÂA]U$/i.test(s.name.normalize('NFC').trim())) || findSheet(wb, 'PKL MẪU');
    if (!shTpl) throw new Error('Không tìm thấy sheet PKL MẪU');
    const shSpec = wb.sheets.find(s => /^TT\s*đặc\s*biệt$/i.test(s.name.normalize('NFC').trim()));
    const readP = async sh => parseSheet(await zip.file(sh.path).async('string'), wb.sst);
    const dhct = readDHCT(await readP(shDHCT));
    const tplParsed = await readP(shTpl);
    const tpl = readTemplate(tplParsed);
    const title = opts.title || tpl.title;
    const special = readSpecial(shSpec ? await readP(shSpec) : null);

    // group DHCT -> dest -> PO|style|color
    const dests = new Map();
    for (const l of dhct) {
      if (!dests.has(l.dest)) dests.set(l.dest, new Map());
      const g = dests.get(l.dest);
      const key = norm(l.po) + '|' + norm(l.style) + '|' + norm(l.color);
      if (!g.has(key)) g.set(key, { key, po: l.po, style: l.style, color: l.color, desc: l.desc, doc: (l.doc && !/blank/i.test(String(l.doc))) ? String(l.doc) : '', cust: (l.cust && !/blank/i.test(String(l.cust))) ? String(l.cust) : '', sizeMap: new Map() });
      const grp = g.get(key);
      grp.sizeMap.set(l.size, (grp.sizeMap.get(l.size) || 0) + l.qty);
    }

    // drop calcChain (Excel rebuilds it) & force full recalculation
    let relsXml = wb.relsXml, wbXml = wb.wbXml;
    let ctXml = await zip.file('[Content_Types].xml').async('string');
    if (zip.file('xl/calcChain.xml')) {
      zip.remove('xl/calcChain.xml');
      relsXml = relsXml.replace(/<Relationship\b[^>]*Target="calcChain\.xml"[^>]*\/>/, '');
      ctXml = ctXml.replace(/<Override\b[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/, '');
    }
    if (/<calcPr\b/.test(wbXml)) wbXml = wbXml.replace(/<calcPr\b([^>]*?)\/>/, (m, a) => '<calcPr' + a.replace(/\sfullCalcOnLoad="[^"]*"/, '') + ' fullCalcOnLoad="1"/>');
    else wbXml = wbXml.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');

    // template sheet xml (for new sheets)
    const tplXml = await zip.file(shTpl.path).async('string');
    let maxSheetId = Math.max(...wb.sheets.map(s => s.sheetId));
    let maxRid = 0; relsXml.replace(/Id="rId(\d+)"/g, (m, n) => { maxRid = Math.max(maxRid, +n); });
    let sheetFileN = 0; zip.forEach(p => { const m = /^xl\/worksheets\/sheet(\d+)\.xml$/.exec(p); if (m) sheetFileN = Math.max(sheetFileN, +m[1]); });

    const summary = [];
    for (const [dest, groups] of dests) {
      if (opts.onlyDest && !opts.onlyDest.includes(dest)) continue;
      let sheetName = dest.toUpperCase().replace(/[\[\]:*?\/\\]/g, ' ').trim().slice(0, 31);
      const existing = findSheet(wb, sheetName) || findSheet(wb, sheetName.replace(/^THE\s+/, ''));
      let parsed, isNew = false;
      if (existing) parsed = await readP(existing);
      const ek = existing ? existingKeys(parsed) : { has: () => false };
      const todo = [], skipped = [];
      for (const g of groups.values()) (ek.has(g.po, g.style, g.color) ? skipped : todo).push(g);
      const rec = { dest, sheet: existing ? existing.name : sheetName, isNew: !existing, added: [], skipped: skipped.map(g => `${g.po} / ${g.style} / ${g.color}`), boxes: 0, qty: 0 };
      summary.push(rec);
      if (!todo.length) continue;

      // country label
      let country = dest.toUpperCase();
      rec.warnings = [];
      if (existing) {
        for (const r of parsed.rows) { const c = cellVal(r, 'C'); if (typeof c === 'string' && /^COUNTRY/i.test(c.trim())) { const d = cellVal(r, 'D'); if (d && normName(d).slice(0, 4) === normName(dest).replace(/^THE\s+/, '').slice(0, 4)) { country = String(d); break; } } }
        const endT = sheetEnd(parsed).T;
        if (parsed.rows.some(r => r.r < endT && r.cells.A && r.cells.A.f && /#REF!/.test(r.cells.A.f))) rec.warnings.push('Sheet có sẵn công thức CTN lỗi #REF! – số thùng nối tiếp sẽ lỗi theo, cần sửa ô CTN From đầu tiên bị #REF!');
      }

      // build blocks
      let T, prevBox, keepRows, head, tail;
      if (existing) {
        const se = sheetEnd(parsed);
        T = se.T; prevBox = se.lastBox;
        rec.replacedEmptyFrom = parsed.rows.some(r => r.r >= T && Object.values(r.cells).some(c => c.hasContent)) ? T : null;
        keepRows = parsed.rows.filter(r => r.r < T).map(r => r.xml);
        head = parsed.head; tail = parsed.tail;
        // drop merges in the cleared area
        tail = tail.replace(/<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"\/>/g, (m, a, r1) => (+r1 >= T ? '' : m));
        const mc = (tail.match(/<mergeCell /g) || []).length;
        tail = tail.replace(/<mergeCells count="\d+">/, `<mergeCells count="${mc}">`).replace(/<mergeCells count="0"><\/mergeCells>/, '');
      } else {
        isNew = true;
        const tp = parseSheet(tplXml, wb.sst);
        T = 3; prevBox = null;
        keepRows = [rowXml(1, tpl.pre[0], {}), rowXml(2, tpl.pre[1], {})];
        head = tp.head.replace(/\s*xr:uid="[^"]*"/, '').replace(/<selection [^>]*\/>/g, '').replace(/ tabSelected="1"/, '');
        tail = tp.tail
          .replace(/<autoFilter\b[\s\S]*?(?:\/>|<\/autoFilter>)/, '')
          .replace(/<conditionalFormatting\b[\s\S]*?<\/conditionalFormatting>/g, '')
          .replace(/<mergeCells\b[\s\S]*?<\/mergeCells>/, '')
          .replace(/<pageSetup([^>]*?)\s+r:id="[^"]*"([^>]*)\/>/, '<pageSetup$1$2/>')
          .replace(/<(drawing|legacyDrawing|legacyDrawingHF|picture)\b[^>]*\/>/g, '')
          .replace(/<tableParts\b[\s\S]*?<\/tableParts>/, '');
      }
      const newRows = [], merges = [], cfs = [];
      let lastRow = T;
      for (const g of todo) {
        const sizes = [...g.sizeMap.entries()].map(([size, qty]) => ({ size, qty })).sort((a, b) => cmpSize(a.size, b.size));
        const spColor = special.byColor[g.key];
        let boxes = [];
        let note = '';
        if (spColor) {
          // special packing; per-size capacity if defined
          const bySizeGroups = new Map();
          for (const s of sizes) {
            const sp = special.bySize[g.key + '|' + norm(s.size)] || spColor;
            const k = sp.cap + '#' + (sp.carton || '');
            if (!bySizeGroups.has(k)) bySizeGroups.set(k, { sp, sizes: [] });
            bySizeGroups.get(k).sizes.push(s);
          }
          for (const { sp, sizes: ss } of bySizeGroups.values()) {
            boxes = boxes.concat(packGroup(ss, sp.cap, q => sp.carton || cartonForQty(q, opts.cartonRules)));
          }
          note = 'Quy cách đặc biệt: ' + [...bySizeGroups.values()].map(x => `${x.sp.cap} pcs/thùng` + (x.sp.carton ? `, thùng ${x.sp.carton}` : ', thùng theo SL')).join('; ');
        } else {
          boxes = packGroup(sizes, opts.cap, q => cartonForQty(q, opts.cartonRules));
        }
        // full-box rows first (size order), then mixed
        const blk = buildBlock(T, { ...g, sizes, boxes }, tpl, { title, country }, prevBox);
        newRows.push(...blk.rows); merges.push(...blk.merges); cfs.push(...blk.cf);
        prevBox = blk.lastBox; T = blk.nextT; lastRow = blk.lastRow;
        const qty = sizes.reduce((a, s) => a + s.qty, 0);
        rec.added.push({ po: g.po, style: g.style, color: g.color, desc: g.desc, sizes: sizes.length, boxes: blk.boxes, qty, special: !!spColor, note, row: blk.firstRow });
        rec.boxes += blk.boxes; rec.qty += qty;
      }
      head = setDimension(head, lastRow);
      tail = insertMerges(tail, merges);
      tail = insertCF(tail, cfs, maxPriority(tail) + 1);
      const xml = head + '<sheetData>' + keepRows.join('') + newRows.join('') + '</sheetData>' + tail;
      if (existing) {
        zip.file(existing.path, xml);
      } else {
        sheetFileN++; maxRid++; maxSheetId++;
        const path = `xl/worksheets/sheet${sheetFileN}.xml`;
        zip.file(path, xml);
        relsXml = relsXml.replace('</Relationships>', `<Relationship Id="rId${maxRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${sheetFileN}.xml"/></Relationships>`);
        wbXml = wbXml.replace('</sheets>', `<sheet name="${esc(sheetName)}" sheetId="${maxSheetId}" r:id="rId${maxRid}"/></sheets>`);
        ctXml = ctXml.replace('</Types>', `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
        wb.sheets.push({ name: sheetName, sheetId: maxSheetId, rid: 'rId' + maxRid, path });
      }
    }
    zip.file('xl/workbook.xml', wbXml);
    zip.file('xl/_rels/workbook.xml.rels', relsXml);
    zip.file('[Content_Types].xml', ctXml);
    return { summary, dhctLines: dhct.length, badDest: dhct.skipped, title, templateCartons: tpl.carTable.map(x => x.carton) };
  }

  root.PKL = { process, packGroup, cmpSize, parseSheet, parseSST };
})(typeof window !== 'undefined' ? window : globalThis);
