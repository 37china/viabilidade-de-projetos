/* Viabilidade de Projetos — leitura do contrato (folhas Parametros, Resultados, Cenarios, Series). */
(function(root){
'use strict';
const norm = s => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
const PALETTE = ['#D85A30','#1D9E75','#3B6FD8','#8B6B3E','#7F77DD','#2F8FB0','#B8457A','#C2662A','#4A7A8C','#6A8F2E','#A0522D','#9A7FD1'];

function findHeader(book, sheet, must){
  const s = book.findSheet(sheet); if(!s) return null;
  for(let r=1;r<=Math.min(s.maxR, 30);r++){ const cols = {};
    for(let c=1;c<=s.maxC;c++){ const v = book.value(s.name, r, c); if(typeof v === 'string' && v.trim()) cols[norm(v)] = c; }
    if(must.every(m => Object.keys(cols).some(k => k === m || k.startsWith(m)))) return {sheet:s.name, row:r, cols, s};
  }
  return null;
}
const col = (h, ...keys) => { for(const k of keys){ const hit = Object.keys(h.cols).find(x => x === k || x.startsWith(k)); if(hit) return h.cols[hit]; } return null; };
function parseRef(t){ // "Pressupostos!C12", "'Custo do capital'!$C$9"
  const m = /^\s*=?\s*(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Za-z]{1,3})\$?(\d+)\s*$/.exec(String(t == null ? '' : t)); if(!m) return null;
  let c = 0; for(const ch of m[3].toUpperCase()) c = c*26 + ch.charCodeAt(0) - 64;
  return {sheet:(m[1] ? m[1].replace(/''/g, "'") : m[2]).trim(), r:+m[4], c}; }
function parseOptions(u){ // "1=Venda; 2=Perpetuidade"
  const out = []; String(u || '').split(/[;|]/).forEach(p => { const m = /^\s*(-?\d+(?:[.,]\d+)?)\s*[=:]\s*(.+)$/.exec(p); if(m) out.push({v:parseFloat(m[1].replace(',','.')), label:m[2].trim()}); }); return out; }

function readContract(book){
  const warn = [], M = {params:[], results:[], scen:null, series:null, warn};
  // Parametros
  const hp = findHeader(book, 'Parametros', ['id','base']) || findHeader(book, 'Parâmetros', ['id','base']);
  if(!hp) throw new Error('Não encontrei a folha "Parametros" com as colunas ID e Base.');
  const C = {id:col(hp,'id'), nome:col(hp,'nome'), grupo:col(hp,'grupo'), base:col(hp,'base'), min:col(hp,'min'), max:col(hp,'max'), passo:col(hp,'passo'), unid:col(hp,'unidade'), tipo:col(hp,'tipo'), fonte:col(hp,'fonte'), conc:col(hp,'conceito'), papel:col(hp,'papel'), celula:col(hp,'celula')};
  const get = (r, c) => c ? book.value(hp.sheet, r, c) : null;
  let k = 0;
  for(let r=hp.row+1;r<=hp.s.maxR;r++){
    const id = get(r, C.id); if(id == null || id === ''){ if(M.params.length) break; continue; }
    // coluna Célula (opcional): a barra altera a célula indicada (ex.: Pressupostos!C12) em vez da coluna Base
    let target = {sheet:hp.sheet, r, c:C.base};
    const ref = C.celula ? parseRef(get(r, C.celula)) : null;
    if(ref && book.findSheet(ref.sheet)) target = {sheet:book.findSheet(ref.sheet).name, r:ref.r, c:ref.c};
    else if(C.celula && get(r, C.celula)) warn.push('Parâmetro ' + id + ': a coluna Célula não tem um endereço válido (uso a coluna Base).');
    const base = book.value(target.sheet, target.r, target.c); if(typeof base !== 'number'){ warn.push('Parâmetro ' + id + ': a coluna Base não tem um número (ignorado).'); continue; }
    const cellBase = book.getCell(target.sheet, target.r, target.c); if(cellBase && cellBase.text){ warn.push('Parâmetro ' + id + ': a célula ' + target.sheet + '!' + root.FX.addr(target.r, target.c) + ' tem uma fórmula; a app vai substituí-la por um valor quando mexeres na barra.'); }
    const unid = String(get(r, C.unid) || ''), papel = norm(get(r, C.papel)), opts = papel === 'opcoes' ? parseOptions(unid) : null;
    let min = get(r, C.min), max = get(r, C.max), step = get(r, C.passo);
    const p = {id:String(id), nome:String(get(r, C.nome) || id), grupo:String(get(r, C.grupo) || 'Parâmetros'), cell:target, base, file:base,
      min: typeof min === 'number' ? min : null, max: typeof max === 'number' ? max : null, step: typeof step === 'number' && step > 0 ? step : null,
      unid: opts ? '' : unid, tipo: norm(get(r, C.tipo)), fonte:String(get(r, C.fonte) || ''), conceito:String(get(r, C.conc) || ''), papel, opts, col: PALETTE[k++ % PALETTE.length]};
    if(opts && opts.length){ p.min = Math.min(...opts.map(o=>o.v)); p.max = Math.max(...opts.map(o=>o.v)); p.step = 1; }
    // sem Mín e Máx: intervalo automático à volta do valor do ficheiro (±30%, ±50% nas percentagens), para a barra existir na mesma
    if((p.min == null || p.max == null) && !opts && base !== 0){
      const pct = /%/.test(unid), d = pct ? 0.5 : 0.3, hz = papel === 'horizonte' && Number.isInteger(base);
      if(hz){ p.min = Math.max(2, Math.round(base/2)); p.max = base + Math.max(3, Math.round(base/2)); p.step = 1; }
      else { if(p.min == null) p.min = base > 0 ? base*(1-d) : base*(1+d); if(p.max == null) p.max = base > 0 ? base*(1+d) : base*(1-d);
        if(!p.step){ const raw = (p.max - p.min)/100, m = Math.pow(10, Math.floor(Math.log10(raw))), f = raw/m; p.step = (f < 1.5 ? 1 : f < 3.5 ? 2 : f < 7.5 ? 5 : 10)*m; }
        if(Number.isInteger(base) && Math.abs(base) >= 1 && p.step < 1 && !pct){ p.step = 1; } p.min = Math.floor(p.min/p.step)*p.step; p.max = Math.ceil(p.max/p.step)*p.step; }
      p.autoRange = true; p.fonte = (p.fonte ? p.fonte + ' · ' : '') + 'Intervalo automático (' + (hz ? 'metade a uma vez e meia' : pct ? '±50%' : '±30%') + '): escrevam o Mín e o Máx na folha Parâmetros.';
    }
    if(p.min == null || p.max == null || !(p.max > p.min)){ p.fixo = true; warn.push('Parâmetro ' + id + ': sem Mín e Máx válidos, fica fixo (sem barra).'); }
    if(!p.step && !p.fixo) p.step = (p.max - p.min)/100;
    M.params.push(p);
  }
  if(!M.params.length) throw new Error('A folha Parametros não tem nenhum parâmetro com ID e Base numérica.');
  const nAuto = M.params.filter(p => p.autoRange).length;
  if(nAuto) warn.push(nAuto + ' parâmetro' + (nAuto > 1 ? 's' : '') + ' sem Mín e Máx na folha Parâmetros: usei um intervalo automático (±30%, ±50% nas percentagens) à volta do valor do ficheiro. Para a apresentação, escrevam intervalos justificados.');
  // Resultados
  const hr = findHeader(book, 'Resultados', ['id','valor']);
  if(!hr) throw new Error('Não encontrei a folha "Resultados" com as colunas ID e Valor.');
  const R = {id:col(hr,'id'), nome:col(hr,'nome'), val:col(hr,'valor'), fmt:col(hr,'formato'), papel:col(hr,'papel')};
  for(let r=hr.row+1;r<=hr.s.maxR;r++){
    const id = book.value(hr.sheet, r, R.id); if(id == null || id === '') continue;
    M.results.push({id:String(id), nome:String(book.value(hr.sheet, r, R.nome) || id), cell:{sheet:hr.sheet, r, c:R.val}, fmt:norm(R.fmt ? book.value(hr.sheet, r, R.fmt) : 'num') || 'num', papel:norm(R.papel ? book.value(hr.sheet, r, R.papel) : 'kpi') || 'kpi'});
  }
  M.principal = M.results.find(x => x.papel === 'principal') || M.results[0];
  M.tir = M.results.find(x => x.papel === 'tir') || null;
  M.taxa = M.results.find(x => x.papel === 'taxa') || null;
  M.restr = M.results.filter(x => x.papel === 'restricao');
  M.kpis = M.results.filter(x => !['restricao'].includes(x.papel));
  M.horizonte = M.params.find(p => p.papel === 'horizonte' && !p.fixo) || null;
  M.opcoes = M.params.find(p => p.papel === 'opcoes' && p.opts && p.opts.length) || null;
  // Cenarios (opcional)
  const hc = findHeader(book, 'Cenarios', ['id']) || findHeader(book, 'Cenários', ['id']);
  if(hc){ const idc = col(hc, 'id'), names = [], cols = [];
    for(let c=1;c<=hc.s.maxC;c++){ if(c === idc) continue; const v = book.value(hc.sheet, hc.row, c); if(typeof v === 'string' && v.trim()){ names.push(v.trim()); cols.push(c); } }
    const sc = {names, desc:names.map(()=>''), prob:names.map(()=>1/names.length), values:{}};
    for(let r=hc.row+1;r<=hc.s.maxR;r++){ const id = book.value(hc.sheet, r, idc); if(id == null || id === '') break; const nid = norm(id);
      const row = cols.map(c => book.value(hc.sheet, r, c));
      if(nid.startsWith('prob')) sc.prob = row.map(x => typeof x === 'number' ? x : 0);
      else if(nid.startsWith('descr')) sc.desc = row.map(x => x == null ? '' : String(x));
      else if(M.params.some(p => p.id === String(id))) sc.values[String(id)] = row;
      else warn.push('Cenários: o ID ' + id + ' não existe na folha Parametros (ignorado).'); }
    if(names.length) M.scen = sc; }
  // Series (opcional): linha 1 com os rótulos dos períodos; cada linha seguinte = nome + valores
  const ss = book.findSheet('Series') || book.findSheet('Séries');
  if(ss){ const labels = [], rows = [];
    for(let c=2;c<=ss.maxC;c++) labels.push(book.value(ss.name, 1, c));
    for(let r=2;r<=ss.maxR;r++){ const nm = book.value(ss.name, r, 1); if(nm == null || nm === '') continue; const cells = []; for(let c=2;c<=ss.maxC;c++) cells.push({sheet:ss.name, r, c}); rows.push({nome:String(nm), cells}); }
    if(rows.length) M.series = {labels, rows}; }
  return M;
}
root.VP = Object.assign(root.VP || {}, {readContract, norm});
})(typeof window !== 'undefined' ? window : globalThis);
