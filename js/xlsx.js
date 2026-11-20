/* Viabilidade de Projetos — leitura e escrita de .xlsx no browser (zip + XML), sem dependências. */
(function(root){
'use strict';
const {colToNum, parseA1} = root.FX;
const td = new TextDecoder(), te = new TextEncoder();

/* ---------- zip ---------- */
async function inflateRaw(bytes){
  const ds = new DecompressionStream('deflate-raw');
  const out = new Response(new Blob([bytes]).stream().pipeThrough(ds));
  return new Uint8Array(await out.arrayBuffer());
}
async function unzip(buf){
  const u8 = new Uint8Array(buf), dv = new DataView(buf); let eocd = -1;
  for(let i = u8.length - 22; i >= Math.max(0, u8.length - 70000); i--) if(dv.getUint32(i, true) === 0x06054b50){ eocd = i; break; }
  if(eocd < 0) throw new Error('O ficheiro não é um .xlsx válido (zip sem diretório central).');
  const n = dv.getUint16(eocd + 10, true); let p = dv.getUint32(eocd + 16, true); const files = new Map();
  for(let k = 0; k < n; k++){
    if(dv.getUint32(p, true) !== 0x02014b50) throw new Error('Zip corrompido.');
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    const name = td.decode(u8.subarray(p + 46, p + 46 + nlen));
    const lnlen = dv.getUint16(off + 26, true), lxlen = dv.getUint16(off + 28, true), start = off + 30 + lnlen + lxlen;
    files.set(name, {method, data: u8.subarray(start, start + csize)});
    p += 46 + nlen + xlen + clen;
  }
  return {
    has: f => files.has(f), names: () => [...files.keys()],
    async bytes(f){ const e = files.get(f); if(!e) return null; if(e.method === 0) return e.data; if(e.method === 8) return inflateRaw(e.data); throw new Error('Compressão zip não suportada: ' + e.method); },
    async text(f){ const b = await this.bytes(f); return b ? td.decode(b) : null; }
  };
}
const CRC = (() => { const t = new Uint32Array(256); for(let n=0;n<256;n++){ let c = n; for(let k=0;k<8;k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(u8){ let c = 0xFFFFFFFF; for(let i=0;i<u8.length;i++) c = CRC[(c ^ u8[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
function zipStore(entries){ // [{name, data:Uint8Array}] → Blob (sem compressão)
  const parts = [], central = []; let off = 0;
  for(const e of entries){ const nm = te.encode(e.name), crc = crc32(e.data), h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true); h.setUint32(14, crc, true); h.setUint32(18, e.data.length, true); h.setUint32(22, e.data.length, true); h.setUint16(26, nm.length, true);
    parts.push(new Uint8Array(h.buffer), nm, e.data);
    const c = new DataView(new ArrayBuffer(46)); c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint32(16, crc, true); c.setUint32(20, e.data.length, true); c.setUint32(24, e.data.length, true); c.setUint16(28, nm.length, true); c.setUint32(42, off, true);
    central.push(new Uint8Array(c.buffer), nm); off += 30 + nm.length + e.data.length; }
  const csize = central.reduce((s,x)=>s + x.length, 0), end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, entries.length, true); end.setUint16(10, entries.length, true); end.setUint32(12, csize, true); end.setUint32(16, off, true);
  return new Blob([...parts, ...central, new Uint8Array(end.buffer)], {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}

/* ---------- xml ---------- */
const xml = s => new DOMParser().parseFromString(s, 'application/xml');
const kids = (el, tag) => Array.from(el.getElementsByTagName(tag));
function txt(si){ const ts = kids(si, 't'); return ts.map(t => t.textContent).join(''); }
function resolve(base, target){ if(target.startsWith('/')) return target.slice(1); const parts = base.split('/'); parts.pop(); for(const seg of target.split('/')){ if(seg === '..') parts.pop(); else if(seg !== '.') parts.push(seg); } return parts.join('/'); }

/* lê o livro: devolve {book, sheets:[{name, path}], zip, meta} */
async function readXlsx(buf){
  const zip = await unzip(buf);
  const wbXml = xml(await zip.text('xl/workbook.xml'));
  const relsXml = xml(await zip.text('xl/_rels/workbook.xml.rels')), rels = {};
  kids(relsXml, 'Relationship').forEach(r => rels[r.getAttribute('Id')] = r.getAttribute('Target'));
  const sst = []; const sstText = await zip.text('xl/sharedStrings.xml');
  if(sstText) kids(xml(sstText), 'si').forEach(si => sst.push(txt(si)));
  const book = new root.VP.Book(), sheets = [];
  // formatos numéricos (para saber se um valor é percentagem ou euros)
  const xfKind = []; const stText = await zip.text('xl/styles.xml');
  if(stText){ const st = xml(stText), codes = {};
    kids(st, 'numFmt').forEach(n => codes[n.getAttribute('numFmtId')] = n.getAttribute('formatCode') || '');
    const cx = st.getElementsByTagName('cellXfs')[0];
    if(cx) Array.from(cx.childNodes).filter(n => n.nodeName === 'xf' || n.localName === 'xf').forEach(xf => { const id = +xf.getAttribute('numFmtId'), code = codes[id] || '';
      xfKind.push(id === 9 || id === 10 || /%/.test(code.replace(/"[^"]*"/g, '')) ? 'pct' : (id >= 5 && id <= 8) || id === 44 || /€|EUR/.test(code) ? 'eur' : id === 1 || id === 3 || /^#,##0(;|$)|^0(;|$)/.test(code) ? 'int' : null); }); }
  for(const s of kids(wbXml, 'sheet')){
    const name = s.getAttribute('name'), hidden = /hidden/i.test(s.getAttribute('state') || ''), rid = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    const path = resolve('xl/workbook.xml', rels[rid]); sheets.push({name, path, hidden}); if(hidden) book.hidden = (book.hidden || new Set()).add(name);
    if(!/worksheets\//.test(path) || !zip.has(path)){ book.sheet(name); continue; }
    const doc = xml(await zip.text(path)); book.sheet(name); const shared = {};
    for(const c of kids(doc, 'c')){
      const ref = parseA1(c.getAttribute('r')); if(!ref) continue; const t = c.getAttribute('t');
      const vEl = c.getElementsByTagName('v')[0], fEl = c.getElementsByTagName('f')[0];
      let v = vEl ? vEl.textContent : null;
      if(t === 's') v = sst[+v]; else if(t === 'b') v = v === '1'; else if(t === 'e') v = new root.FX.XErr(v); else if(t === 'inlineStr'){ const isEl = c.getElementsByTagName('is')[0]; v = isEl ? txt(isEl) : (v == null ? '' : v); } else if(t === 'str') v = v == null ? '' : v; else if(v != null) v = parseFloat(v);
      if(fEl){
        const ft = fEl.getAttribute('t'), si = fEl.getAttribute('si'); let text = fEl.textContent;
        if(ft === 'dataTable'){ const rg = (fEl.getAttribute('ref') || '').split(':').map(parseA1); if(rg[0]) book.dataTables.push({sheet:name, r1:rg[0].r, c1:rg[0].c, r2:(rg[1] || rg[0]).r, c2:(rg[1] || rg[0]).c}); text = ''; }
        if(ft === 'shared'){
          if(text){ shared[si] = {text, r:ref.r, c:ref.c}; book.setFormula(name, ref.r, ref.c, text, v); }
          else if(shared[si]){ const m = shared[si]; book.setFormula(name, ref.r, ref.c, m.text, v, ref.r - m.r, ref.c - m.c); }
          else book.setValue(name, ref.r, ref.c, v);
        } else if(text) book.setFormula(name, ref.r, ref.c, text, v);
        else book.setValue(name, ref.r, ref.c, v);
      } else if(v != null) book.setValue(name, ref.r, ref.c, v);
      const sx = c.getAttribute('s'); if(sx != null && xfKind[+sx]){ const cell = book.getCell(name, ref.r, ref.c); if(cell) cell.nf = xfKind[+sx]; }
    }
  }
  for(const d of kids(wbXml, 'definedName')){ const nm = d.getAttribute('name'); if(nm.startsWith('_xlnm')) continue; const ls = d.getAttribute('localSheetId');
    const key = nm.toUpperCase(); if(!book.names.has(key) || ls == null) book.names.set(key, {text:d.textContent, sheet: ls != null && sheets[+ls] ? sheets[+ls].name : null}); }
  return {book, sheets, zip};
}

/* escreve uma cópia do livro com novos valores de entrada: changes = [{sheet, r, c, v}] */
async function writeXlsx(src, changes, valueOf){
  const bySheet = new Map(); changes.forEach(ch => { const s = src.sheets.find(x => x.name === ch.sheet); if(!s) return; if(!bySheet.has(s.path)) bySheet.set(s.path, []); bySheet.get(s.path).push(ch); });
  const entries = [];
  const sheetByPath = new Map(src.sheets.map(s => [s.path, s.name]));
  for(const name of src.zip.names()){
    let data = await src.zip.bytes(name);
    if(sheetByPath.has(name) && (bySheet.has(name) || valueOf)){
      const doc = xml(td.decode(data)), sd = doc.getElementsByTagName('sheetData')[0], ns = doc.documentElement.namespaceURI;
      for(const ch of (bySheet.get(name) || [])){
        const a = root.FX.addr(ch.r, ch.c); let cell = kids(doc, 'c').find(c => c.getAttribute('r') === a);
        if(!cell){ let row = kids(doc, 'row').find(r => +r.getAttribute('r') === ch.r); if(!row){ row = doc.createElementNS(ns, 'row'); row.setAttribute('r', ch.r); sd.appendChild(row); } cell = doc.createElementNS(ns, 'c'); cell.setAttribute('r', a); row.appendChild(cell); }
        while(cell.firstChild) cell.removeChild(cell.firstChild); cell.removeAttribute('t');
        if(typeof ch.v === 'number'){ const v = doc.createElementNS(ns, 'v'); v.textContent = String(ch.v); cell.appendChild(v); }
        else if(typeof ch.v === 'boolean'){ cell.setAttribute('t', 'b'); const v = doc.createElementNS(ns, 'v'); v.textContent = ch.v ? '1' : '0'; cell.appendChild(v); }
        else if(ch.v != null && ch.v !== ''){ cell.setAttribute('t', 'inlineStr'); const is = doc.createElementNS(ns, 'is'), t = doc.createElementNS(ns, 't'); t.textContent = String(ch.v); is.appendChild(t); cell.appendChild(is); }
      }
      // guardar também os resultados recalculados nas células com fórmula, para o ficheiro abrir já certo
      if(valueOf){ const sh = sheetByPath.get(name);
        for(const cell of kids(doc, 'c')){ const f = cell.getElementsByTagName('f')[0]; if(!f) continue; const a = parseA1(cell.getAttribute('r')); if(!a) continue;
          const val = valueOf(sh, a.r, a.c); let v = cell.getElementsByTagName('v')[0]; if(!v){ v = doc.createElementNS(ns, 'v'); cell.appendChild(v); }
          if(typeof val === 'number' && isFinite(val)){ cell.removeAttribute('t'); v.textContent = String(val); }
          else if(typeof val === 'boolean'){ cell.setAttribute('t', 'b'); v.textContent = val ? '1' : '0'; }
          else if(val instanceof root.FX.XErr){ cell.setAttribute('t', 'e'); v.textContent = val.e === '#CICLO!' ? '#VALUE!' : val.e; }
          else { cell.setAttribute('t', 'str'); v.textContent = val == null ? '' : String(val); } } }
      data = te.encode(new XMLSerializer().serializeToString(doc));
    }
    if(name === 'xl/workbook.xml'){ const doc = xml(td.decode(data)), ns = doc.documentElement.namespaceURI; let cp = doc.getElementsByTagName('calcPr')[0];
      if(!cp){ cp = doc.createElementNS(ns, 'calcPr'); doc.documentElement.appendChild(cp); } cp.setAttribute('fullCalcOnLoad', '1'); data = te.encode(new XMLSerializer().serializeToString(doc)); }
    if(name === 'xl/calcChain.xml') continue;
    entries.push({name, data});
  }
  // remover a referência à calcChain no [Content_Types].xml e nas relações, para o Excel não reclamar
  for(const e of entries){ if(e.name === '[Content_Types].xml' || e.name === 'xl/_rels/workbook.xml.rels'){ let s = td.decode(e.data); s = s.replace(/<Override[^>]*calcChain[^>]*\/>/g, '').replace(/<Relationship[^>]*calcChain[^>]*\/>/g, ''); e.data = te.encode(s); } }
  return zipStore(entries);
}
root.VP = Object.assign(root.VP || {}, {readXlsx, writeXlsx, unzip, zipStore});
})(typeof window !== 'undefined' ? window : globalThis);
