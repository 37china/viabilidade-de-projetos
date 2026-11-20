/* Viabilidade de Projetos — deteção automática: cria o simulador a partir de um Excel qualquer,
   sem folhas Parametros/Resultados. Encontra o VAL, a TIR e a taxa pelos rótulos e pelas funções,
   segue as fórmulas do VAL até aos valores escritos à mão (os pressupostos) e ordena-os pelo impacto. */
(function(root){
'use strict';
const {isErr, addr, parse} = root.FX;
const norm = s => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
const PALETTE = ['#D85A30','#1D9E75','#3B6FD8','#8B6B3E','#7F77DD','#2F8FB0','#B8457A','#C2662A','#4A7A8C','#6A8F2E','#A0522D','#9A7FD1'];
const KEY = (s, r, c) => s + '\u0001' + r + '\u0001' + c;
const unkey = k => { const [s, r, c] = k.split('\u0001'); return {sheet:s, r:+r, c:+c}; };

// tipos de resultado reconhecidos pelo rótulo (a ordem conta: TIRM antes de TIR, APV antes de VAL)
const KINDS = [
  {k:'tirm', re:/\btirm\b|\bmirr\b|tir modificada/, fmt:'pct', nome:'TIRM'},
  {k:'tir', re:/\btir\b|\birr\b|taxa interna de rend/, fmt:'pct', nome:'TIR'},
  {k:'apv', re:/\bapv\b|\bval ajustado\b/, fmt:'eur', nome:'APV'},
  {k:'val', re:/\bval\b|\bvpl\b|\bnpv\b|\bvan\b|valor a(c)?tual(izado)? liquido/, fmt:'eur', nome:'VAL'},
  {k:'irp', re:/\birp\b|indice de rend|indice de rentab|profitability index/, fmt:'num', nome:'IRP'},
  {k:'pri', re:/\b(pri|pria|prc|pbp|dpbp|prid)\b|payback|periodo de recupera|prazo de recupera|recuperacao do (investimento|capital)/, fmt:'anos', nome:'Período de recuperação'},
  {k:'wacc', re:/\bwacc\b|\bcmpc\b|custo medio ponderado/, fmt:'pct', nome:'WACC'},
  {k:'ku', re:/\bku\b|\bk u\b|custo do capital (economico|nao alavancado|do ativo|do projeto)|taxa de a(c)?tualiza|taxa de desconto|custo de oportunidade do capital/, fmt:'pct', nome:'Ku'},
  {k:'ke', re:/\bke\b|custo do capital proprio/, fmt:'pct', nome:'Ke'}
];
const RATE_KINDS = ['ku', 'wacc', 'ke'];
const SHEET_RES = /aval|result|criter|indicad|resumo|sintese|dashboard|decis|rentab|viabil/;
const SHEET_IN = /press|input|dado|param|hipot|assump|variav|premiss/;
const SHEET_AUX = /sensib|cenar|tabela|graf|anexo|notas|verific|indice/;
const LBL_FIN = /acionist|fcfe|equity|financeir|capital proprio|alavanc|\bke\b|wacc|apv|divida/;
const LBL_ECO = /econom|projeto|fcff|\bku\b|free cash|cash.?flow (do|de) projeto|operacional/;

function analyzeBook(book){
  const dt = book.dataTables || [];
  const inDT = (s, r, c) => dt.some(d => d.sheet === s && r >= d.r1 && r <= d.r2 && c >= d.c1 && c <= d.c2);
  const hidden = book.hidden || new Set();
  const cellOf = k => { const o = unkey(k); return book.getCell(o.sheet, o.r, o.c); };
  const str = (s, r, c) => { const v = book.value(s, r, c); return typeof v === 'string' && v.trim() ? v.trim() : null; };
  const isNumC = (s, r, c) => { const cl = book.getCell(s, r, c); return cl && cl.text == null && typeof cl.v === 'number'; };

  /* ---------- precedências (estáticas) ---------- */
  const astOf = (s, cl) => { if(!cl.ast){ try { cl.ast = parse(cl.text, s, cl.dr, cl.dc); } catch(e){ cl.ast = {t:'err', v:'#NAME?'}; } } return cl.ast; };
  const refsCache = new Map();
  function refsIn(n, sh, out){ if(!n || typeof n !== 'object') return out;
    if(n.t === 'ref') out.push({sheet:n.sheet, r1:n.r, c1:n.c, r2:n.r, c2:n.c});
    else if(n.t === 'range') out.push({sheet:n.sheet, r1:n.r1, c1:n.c1, r2:n.r2, c2:n.c2});
    else if(n.t === 'call' && (n.fn === 'OFFSET' || n.fn === 'INDIRECT')){ try { const v = book.refOf(n, sh); if(v) out.push({sheet:v.sheet, r1:v.r1, c1:v.c1, r2:v.r2, c2:v.c2}); } catch(e){} }
    else if(n.t === 'name'){ const d = book.names.get(String(n.v).toUpperCase()); if(d){ try { refsIn(parse(d.text, d.sheet || sh), d.sheet || sh, out); } catch(e){} } }
    for(const k of ['a','b']) if(n[k]) refsIn(n[k], sh, out); if(n.args) n.args.forEach(a => refsIn(a, sh, out)); return out; }
  function directPrecs(k){ if(refsCache.has(k)) return refsCache.get(k); const o = unkey(k), cl = book.getCell(o.sheet, o.r, o.c); let out = [];
    if(cl && cl.text != null && !(cl.ast && cl.ast.t === 'frozen')){ const ast = astOf(o.sheet, cl); if(ast.t !== 'frozen'){
      for(const rg of refsIn(ast, o.sheet, [])){ const s = book.findSheet(rg.sheet); if(!s) continue;
        const r2 = Math.min(rg.r2, s.maxR), c2 = Math.min(rg.c2, s.maxC);
        if((r2 - rg.r1 + 1)*(c2 - rg.c1 + 1) > 20000){ for(const [kk] of s.cells){ const r = Math.floor(kk/16384), c = kk % 16384; if(r >= rg.r1 && r <= r2 && c >= rg.c1 && c <= c2) out.push(KEY(s.name, r, c)); } }
        else for(let r=rg.r1;r<=r2;r++) for(let c=rg.c1;c<=c2;c++) if(s.cells.has(r*16384 + c)) out.push(KEY(s.name, r, c)); } } }
    refsCache.set(k, out); return out; }
  function closure(starts){ const seen = new Set(), st = starts.slice(); let n = 0;
    while(st.length && n < 400000){ const k = st.pop(); if(seen.has(k)) continue; seen.add(k); n++; for(const p of directPrecs(k)) if(!seen.has(p)) st.push(p); }
    return seen; }
  // segue "=X" simples até à célula de origem (cantos de tabelas de dados, resumos)
  function resolveAlias(k){ for(let i=0;i<8;i++){ const cl = cellOf(k); if(!cl || cl.text == null) return k; const t = cl.text.trim(); const ps = directPrecs(k);
      if(ps.length === 1 && /^[+]?(?:'[^']+'|[\w.À-ɏ]+!)?\$?[A-Za-z]{1,3}\$?\d+$/.test(t)) k = ps[0]; else return k; } return k; }

  /* ---------- rótulos ---------- */
  const isUnit = s => s.length <= 10 && /^(€|eur|%|un|t|kg|anos?|meses|dias|h|kwh|mwh|€\/.+|.+\/(t|ano|mes|h|un|kg|l|mwh|kwh))$/i.test(s.trim());
  // rótulo da linha: o texto mais descritivo à esquerda (nomes são mais compridos do que IDs, grupos e unidades)
  function rowLabel(s, r, c){ let unit = null, best = null;
    for(let cc=c-1, n=0; cc>=1 && n<14; cc--, n++){ const t = str(s, r, cc); if(!t) continue; if(isUnit(t)){ if(!unit) unit = t; continue; }
      if(!best || t.length > best.length + 2) best = t; }
    return {lbl:best, unit}; }
  function unitRight(s, r, c){ for(let cc=c+1; cc<=c+2; cc++){ const t = str(s, r, cc); if(t && isUnit(t)) return t; } return null; }
  function colHeader(s, r, c){ for(let rr=r-1; rr>=Math.max(1, r-20); rr--){ const v = book.value(s, rr, c); if(typeof v === 'string' && v.trim()) return v.trim(); if(typeof v === 'number' && Number.isInteger(v) && v >= 1990 && v <= 2100) return String(v); } return null; }
  function labelOf(s, r, c){ const rl = rowLabel(s, r, c), rowNums = [c-1, c+1, c+2].filter(cc => cc >= 1 && typeof book.value(s, r, cc) === 'number').length;
    const ch = colHeader(s, r, c); let lbl = rl.lbl;
    const generic = ch && /^(base|valor(es)?|value|input|montante|quantia|total|unidade|un|min|max|minimo|maximo|pressupostos?|dados|hipoteses?|cenario base|base case|caso base)$/.test(norm(ch));
    if(lbl && ch && !generic && rowNums > 0 && norm(ch) !== norm(lbl) && ch.length <= 30 && (/\d/.test(ch) || rowNums > 1)) lbl += ' · ' + ch; else if(!lbl) lbl = ch;
    return {lbl: lbl || (s + '!' + addr(r, c)), unit: rl.unit || unitRight(s, r, c), row:rl.lbl}; }

  /* ---------- resultados: rótulos reconhecidos com um número ao lado ou por baixo ---------- */
  const cands = [];
  function addCand(kind, k, lbl, how){ const cl = cellOf(k), o = unkey(k); if(!cl) return; const v = book.value(o.sheet, o.r, o.c); if(typeof v !== 'number' || !isFinite(v)) return;
    if(inDT(o.sheet, o.r, o.c)) return; if(kind.fmt === 'pct' && Math.abs(v) > 20) return;
    const fk = resolveAlias(k), fo = unkey(fk), txt = (cellOf(fk) || {}).text || '';
    cands.push({kind:kind.k, fmt:kind.fmt, key:fk, at:k, lbl, how, sheet:o.sheet, isF: cl.text != null, txt, base:kind}); }
  for(const [sn, s] of book.sheets){ if(sn === '__app') continue;
    for(const [kk, cl] of s.cells){ const v = cl.text == null ? cl.v : null; if(typeof v !== 'string') continue; const t = norm(v); if(!t || t.length > 70) continue;
      const kind = KINDS.find(K => K.re.test(t)); if(!kind) continue; const r = Math.floor(kk/16384), c = kk % 16384;
      if(inDT(sn, r, c)) continue;
      let found = null;
      for(let cc=c+1; cc<=c+8; cc++){ const x = book.getCell(sn, r, cc); if(!x) continue; const xv = book.value(sn, r, cc); if(typeof xv === 'string' && xv.trim()){ if(isUnit(xv)) continue; break; } if(typeof xv === 'number'){ found = {k:KEY(sn, r, cc), how:'right'}; break; } }
      if(!found) for(let rr=r+1; rr<=r+2; rr++){ const x = book.getCell(sn, rr, c); if(x && typeof book.value(sn, rr, c) === 'number'){ found = {k:KEY(sn, rr, c), how:'below'}; break; } }
      if(found) addCand(kind, found.k, v.trim(), found.how); } }
  // sem rótulos: fórmulas com VAL/TIR
  for(const [sn, s] of book.sheets) for(const [kk, cl] of s.cells){ if(cl.text == null) continue; const T = cl.text.toUpperCase(); const r = Math.floor(kk/16384), c = kk % 16384;
    const kind = /\bMIRR\(/.test(T) ? KINDS[0] : /\b(X?IRR)\(/.test(T) ? KINDS[1] : /\b(X?NPV)\(/.test(T) ? KINDS[3] : null;
    if(kind && !cands.some(x => x.at === KEY(sn, r, c))) addCand(kind, KEY(sn, r, c), labelOf(sn, r, c).lbl, 'fn'); }

  // pontuação e eliminação de repetidos (a mesma célula pode aparecer por vários rótulos)
  const score = x => { const L = norm(x.lbl), S = norm(x.sheet); let sc = 0;
    if(x.base.k === 'val' && /\bNPV\(|SUMPRODUCT|\/\(1\+/i.test(x.txt)) sc += 3;
    if(x.base.k === 'tir' && /IRR\(/i.test(x.txt)) sc += 3;
    if(SHEET_RES.test(S)) sc += 2; if(SHEET_AUX.test(S)) sc -= 2; if(hidden.has(x.sheet)) sc -= 3;
    if(new RegExp('^' + (x.base.k === 'pri' ? 'pr' : x.base.k)).test(L)) sc += 1;
    if(LBL_ECO.test(L)) sc += 2; if(LBL_FIN.test(L)) sc -= 2;
    if(x.how === 'below') sc -= 1; if(x.how === 'fn') sc -= 1; if(!x.isF) sc -= 4;
    return sc; };
  const byKey = new Map();
  cands.forEach(x => { x.sc = score(x); const prev = byKey.get(x.key); if(!prev || x.sc > prev.sc) byKey.set(x.key, x); });
  const res = [...byKey.values()].filter(x => (cellOf(x.key) || {}).text != null || RATE_KINDS.includes(x.kind));
  return {res, closure, directPrecs, labelOf, rowLabel, colHeader, inDT, resolveAlias, isNumC, cellOf, str};
}

/* precedências de cada candidato principal: um VAL a sério depende de muitas células */
function rankPrincipal(A, list){ list.forEach(x => { x.np = A.closure([x.key]).size; x.sc2 = x.sc + Math.log10(1 + x.np); }); return list.sort((a, b) => b.sc2 - a.sc2); }

const timeline = (A, book, s, r, c, v) => { if(!Number.isInteger(v)) return false;
  for(const [dr, dc] of [[0,-1],[0,1],[-1,0],[1,0]]){ const w = book.getCell(s, r+dr, c+dc); if(w && w.text == null && typeof w.v === 'number' && Math.abs(w.v - v) === 1) return true;
    if(w && w.text != null){ const x = book.value(s, r+dr, c+dc); if(typeof x === 'number' && Math.abs(x - v) === 1 && v >= 1900 && v <= 2100) return true; } }
  return v >= 1990 && v <= 2100 && /ano|year|data|periodo/i.test(norm((A.rowLabel(s, r, c).lbl || '') + ' ' + (A.colHeader(s, r, c) || ''))); };

/* ---------- análise completa (assíncrona, para não bloquear a página) ---------- */
async function analyze(book, opt){
  opt = opt || {}; const prog = opt.onProgress || (() => {}), tick = () => new Promise(r => setTimeout(r, 0));
  const A = analyzeBook(book); prog('A procurar o VAL e a TIR…', 0.05); await tick();
  const vals = rankPrincipal(A, A.res.filter(x => x.kind === 'val' || x.kind === 'apv'));
  if(!vals.length) throw new Error('Não encontrei nenhum VAL no ficheiro: nem uma célula com o rótulo VAL (ou NPV/VPL) nem uma fórmula com VAL()/NPV().');
  const principal = (opt.principal && A.res.find(x => x.key === opt.principal)) || vals[0];
  const po = unkey(principal.key);
  // taxa: o primeiro argumento do VAL(), se houver; senão um Ku/WACC/Ke que alimente o VAL
  const pClos = A.closure([principal.key]);
  let taxa = null; const pc = A.cellOf(principal.key);
  if(pc && pc.ast){ const f = (function find(n){ if(!n || typeof n !== 'object') return null; if(n.t === 'call' && (n.fn === 'NPV' || n.fn === 'XNPV') && n.args[0] && n.args[0].t === 'ref') return n.args[0]; for(const k of ['a','b']){ const x = find(n[k]); if(x) return x; } if(n.args) for(const a of n.args){ const x = find(a); if(x) return x; } return null; })(pc.ast);
    if(f){ const k = A.resolveAlias(KEY(f.sheet, f.r, f.c)); taxa = A.res.find(x => x.key === k && RATE_KINDS.includes(x.kind)) || {kind:'ku', fmt:'pct', key:k, lbl:A.labelOf(f.sheet, f.r, f.c).lbl, sheet:f.sheet}; } }
  if(!taxa){ const rates = A.res.filter(x => RATE_KINDS.includes(x.kind) && pClos.has(x.key)); rates.sort((a, b) => RATE_KINDS.indexOf(a.kind) - RATE_KINDS.indexOf(b.kind) || b.sc - a.sc); taxa = rates[0] || null; }
  // TIR: a da mesma folha e mais perto do VAL, de preferência sobre os mesmos cash-flows
  const tirs = A.res.filter(x => x.kind === 'tir'); const pRanges = new Set(A.directPrecs(principal.key));
  tirs.forEach(x => { const o = unkey(x.key), ov = A.directPrecs(x.key).filter(k => pRanges.has(k)).length; x.sc3 = x.sc + (o.sheet === po.sheet ? 2 : 0) - Math.min(3, Math.abs(o.r - po.r)/10) + Math.min(3, ov); });
  tirs.sort((a, b) => b.sc3 - a.sc3); const tir = tirs[0] || null;

  /* pressupostos: valores escritos à mão de que o VAL depende */
  prog('A seguir as fórmulas do VAL até aos pressupostos…', 0.15); await tick();
  const seeds = [principal.key].concat(tir ? [tir.key] : []), clos = A.closure(seeds), singles = [];
  let zeros = 0, times = 0;
  // interruptores: índices de ESCOLHER()/CHOOSE e células «cenário ativo»
  const sw = new Map();
  for(const k of clos){ const o = unkey(k), cl = book.getCell(o.sheet, o.r, o.c); if(!cl || cl.text == null || !cl.ast) continue;
    (function walk(n){ if(!n || typeof n !== 'object') return;
      if(n.t === 'call' && n.fn === 'CHOOSE' && n.args[0] && n.args[0].t === 'ref'){ const kk = KEY(n.args[0].sheet, n.args[0].r, n.args[0].c), c0 = book.getCell(n.args[0].sheet, n.args[0].r, n.args[0].c);
        if(c0 && c0.text == null && typeof c0.v === 'number' && !sw.has(kk)) sw.set(kk, {n:n.args.length - 1, labels:n.args.slice(1).map(a => a.t === 'ref' ? (A.colHeader(a.sheet, a.r, a.c) || A.labelOf(a.sheet, a.r, a.c).lbl) : null)}); }
      for(const q of ['a','b']) walk(n[q]); if(n.args) n.args.forEach(walk); })(cl.ast); }
  for(const k of clos){ const o = unkey(k), cl = book.getCell(o.sheet, o.r, o.c); if(!cl || cl.text != null || typeof cl.v !== 'number' || sw.has(k)) continue;
    if(Number.isInteger(cl.v) && cl.v >= 0 && cl.v <= 10 && /cenario|scenario/.test(norm(A.labelOf(o.sheet, o.r, o.c).lbl))) sw.set(k, {n:null, labels:[]}); }
  const switches = [];
  for(const [k, d] of sw){ const o = unkey(k), cl = book.getCell(o.sheet, o.r, o.c), v0 = cl.v; const opts = [];
    const vals = d.n ? Array.from({length:d.n}, (_, i) => i + 1) : [0,1,2,3,4,5];
    for(const v of vals){ book.input(o.sheet, o.r, o.c, v); const x = book.value(po.sheet, po.r, po.c); if(typeof x === 'number' && isFinite(x)) opts.push({v, val:x, label: (d.labels && d.labels[v-1]) || (v === 0 ? 'Base' : 'Cenário ' + v)}); }
    book.input(o.sheet, o.r, o.c, v0);
    if(opts.length >= 2 && new Set(opts.map(x => Math.round(x.val))).size > 1){ if(!opts.some(x => x.v === v0)) continue;
      switches.push({key:k, cell:o, sheet:o.sheet, base:v0, opts, lbl:A.labelOf(o.sheet, o.r, o.c).lbl, sw:true}); } }
  book.invalidate();
  for(const k of clos){ const o = unkey(k), cl = book.getCell(o.sheet, o.r, o.c); if(!cl || cl.text != null || typeof cl.v !== 'number' || o.sheet === '__app' || sw.has(k)) continue;
    if(A.inDT(o.sheet, o.r, o.c)) continue; if(cl.v === 0){ zeros++; continue; } if(timeline(A, book, o.sheet, o.r, o.c, cl.v)){ times++; continue; }
    const L = A.labelOf(o.sheet, o.r, o.c); singles.push({key:k, cell:o, sheet:o.sheet, base:cl.v, nf:cl.nf || null, lbl:L.lbl, row:L.row, unit:L.unit}); }
  // valores na mesma linha com o mesmo rótulo (ex.: preço por ano) passam a um só parâmetro de variação
  const rowsMap = new Map(); singles.forEach(x => { if(!x.row) return; const g = x.cell.sheet + '\u0001' + x.cell.r + '\u0001' + x.row; if(!rowsMap.has(g)) rowsMap.set(g, []); rowsMap.get(g).push(x); });
  const cands = []; const grouped = new Set();
  const periodHdr = xs => xs.filter(x => { const h = colHeaderOf(x); return h && /\d/.test(h); }).length >= xs.length*0.6;
  const colHeaderOf = x => A.colHeader(x.cell.sheet, x.cell.r, x.cell.c);
  for(const [g, xs] of rowsMap){ if(xs.length < 3 || !(xs.length >= 5 || periodHdr(xs))) continue; xs.forEach(x => grouped.add(x.key)); xs.sort((a, b) => a.cell.c - b.cell.c);
    cands.push({group:true, key:'G:' + g, members:xs.map(x => ({sheet:x.cell.sheet, r:x.cell.r, c:x.cell.c, base:x.base})), lbl:xs[0].row, sheet:xs[0].cell.sheet, nf:xs[0].nf, unit:xs[0].unit, n:xs.length}); }
  singles.forEach(x => { if(!grouped.has(x.key)) cands.push(x); });

  /* impacto de +10% em cada candidato sobre o VAL (o que não mexe no VAL não vale uma barra) */
  const valOf = () => { const v = book.value(po.sheet, po.r, po.c); return typeof v === 'number' ? v : NaN; };
  const setAll = (c, f) => { if(c.group) c.members.forEach(m => book.input(m.sheet, m.r, m.c, m.base*f)); else book.input(c.cell.sheet, c.cell.r, c.cell.c, c.base*f); };
  const V0 = valOf(); let t0 = performance.now(); valOf(); book.invalidate(); valOf(); const t1 = Math.max(0.05, performance.now() - t0);
  const budget = opt.budget || 7000, maxN = Math.max(30, Math.floor(budget/(t1*1.1)));
  const pre = c => (SHEET_IN.test(norm(c.sheet)) ? 3 : 0) + (c.lbl && !/!/.test(c.lbl) ? 2 : 0) + (c.group ? 1 : 0) - (SHEET_AUX.test(norm(c.sheet)) ? 2 : 0) - ((book.hidden || new Set()).has(c.sheet) ? 2 : 0);
  let pool = cands.slice(); if(pool.length > maxN){ pool.sort((a, b) => pre(b) - pre(a)); pool = pool.slice(0, maxN); }
  let last = performance.now();
  for(let i=0;i<pool.length;i++){ const c = pool[i]; setAll(c, 1.1); const v = valOf(); setAll(c, 1); c.imp = isFinite(v) && isFinite(V0) ? v - V0 : 0;
    if(performance.now() - last > 60){ prog('A medir o impacto de cada pressuposto (' + (i+1) + ' de ' + pool.length + ')…', 0.2 + 0.75*(i+1)/pool.length); await tick(); last = performance.now(); } }
  book.invalidate();
  const tol = Math.max(1e-6, Math.abs(V0)*1e-7);
  const live = pool.filter(c => Math.abs(c.imp) > tol).sort((a, b) => Math.abs(b.imp) - Math.abs(a.imp));
  const info = {switches:switches.length, V0, t1, total:cands.length, tested:pool.length, dead:pool.length - live.length, zeros, times, frozen:book.frozen.size, cycles:book.cycles.size};
  return {A, principal, tir, taxa, vals, res:A.res, inputs:live, switches, info};
}

/* ---------- do resultado da análise ao modelo que a app usa ---------- */
const nice = x => { if(!(x > 0)) return 1; const m = Math.pow(10, Math.floor(Math.log10(x))), f = x/m; return (f < 1.5 ? 1 : f < 3.5 ? 2 : f < 7.5 ? 5 : 10)*m; };
const PCT_LBL = /\bku\b|\bke\b|\bkd\b|\bwacc\b|\brf\b|custo (do capital|da divida|de oportunidade)|d\/v|d\/e|e\/v|taxa|%|percent|cresciment|inflac|margem|imposto|\birc\b|\biva\b|derrama|juro|premio|beta|rate|utilizac|quota|peso|desconto|spread|rendimento|perdas|quebra|humidade|eficien/;
const HORIZ = /horizonte|duracao do projeto|vida do projeto|n\.?o de anos (do projeto|de exploracao|de analise)|numero de anos (do projeto|de exploracao|de analise)|anos de (exploracao|projeto|analise)|periodo de analise/;
const INT_LBL = /\bn\.?o\b|numero|trabalhador|funcionari|turno|dias|meses|anos|linhas|maquinas|camioes|unidades/;

// desfaz os parâmetros agrupados (as células voltam a ter o valor do ficheiro)
function resetGroups(book, an){ if(!book.findSheet('__app')) return; for(const c of an.inputs) if(c.group) c.members.forEach(m => book.setValue(m.sheet, m.r, m.c, m.base)); book.sheets.delete('__app'); book.order = book.order.filter(x => x !== '__app'); book.invalidate(); }
function buildModel(book, an, chosen){
  const warn = [], params = []; let k = 0;
  resetGroups(book, an);
  const sel = chosen && chosen.length ? an.inputs.filter(c => chosen.includes(c.key)) : an.inputs.slice(0, 12);
  sel.forEach((c, i) => {
    const L = norm(c.lbl), id = 'P' + (i+1), col = PALETTE[k++ % PALETTE.length], grupo = c.sheet;
    if(c.group){
      const r = i + 1; book.setValue('__app', r, 1, 0);
      c.members.forEach(m => book.setFormula(m.sheet, m.r, m.c, '(' + m.base + ')*(1+__app!A' + r + ')', m.base));
      params.push({id, nome:c.lbl + ' (todos os períodos)', grupo, cell:{sheet:'__app', r, c:1}, base:0, file:0, min:-0.3, max:0.3, step:0.01, unid:'%', tipo:'', papel:'', opts:null, col,
        fonte:'Variação aplicada às ' + c.members.length + ' células da linha ' + c.members[0].r + ' de ' + c.sheet + ' (' + addr(c.members[0].r, c.members[0].c) + ':' + addr(c.members[0].r, c.members[c.members.length-1].c) + ').', conceito:'', members:c.members, auto:c.key});
      return; }
    const b = c.base, isPct = c.nf === 'pct' || (c.nf !== 'eur' && Math.abs(b) < 1 && !Number.isInteger(b) && (PCT_LBL.test(L) || c.unit === '%'));
    const horiz = HORIZ.test(L) && Number.isInteger(b) && b >= 2 && b <= 60;
    const isInt = horiz || (Number.isInteger(b) && Math.abs(b) >= 1 && Math.abs(b) <= 400 && INT_LBL.test(L));
    let min, max, step;
    if(horiz){ min = Math.max(2, Math.round(b/2)); max = b + Math.max(3, Math.round(b/2)); step = 1; }
    else if(isInt){ min = Math.max(b > 0 ? 1 : -Infinity, Math.floor(b*0.5)); max = Math.ceil(b*1.5); step = 1; if(min === max) max = min + 1; }
    else { const d = isPct ? 0.5 : 0.3; min = b > 0 ? b*(1-d) : b*(1+d); max = b > 0 ? b*(1+d) : b*(1-d); step = nice((max - min)/100); min = Math.floor(min/step)*step; max = Math.ceil(max/step)*step; }
    const unid = isPct ? '%' : c.nf === 'eur' ? '€' : (c.unit && c.unit !== '%' ? c.unit : '');
    params.push({id, nome:c.lbl, grupo, cell:c.cell, base:b, file:b, min, max, step, unid, tipo:'', papel: horiz ? 'horizonte' : '', int: horiz || isInt, opts:null, col,
      fonte:'Valor escrito em ' + c.cell.sheet + '!' + addr(c.cell.r, c.cell.c) + '. Intervalo da barra: ' + (horiz || isInt ? 'metade a uma vez e meia o valor' : (isPct ? '±50%' : '±30%')) + ' do valor do ficheiro.', conceito:'', auto:c.key});
  });
  // interruptores (cenário ativo, método…): botões em vez de barra; o primeiro alimenta o separador Cenários
  let scen = null;
  (an.switches || []).forEach(w => { const id = 'S' + (params.length + 1), col = PALETTE[k++ % PALETTE.length];
    params.push({id, nome:w.lbl, grupo:w.sheet, cell:w.cell, base:w.base, file:w.base, min:Math.min(...w.opts.map(o => o.v)), max:Math.max(...w.opts.map(o => o.v)), step:1, unid:'', tipo:'', papel:'', col,
      opts:w.opts.map(o => ({v:o.v, label:o.label})), fonte:'Interruptor em ' + w.cell.sheet + '!' + addr(w.cell.r, w.cell.c) + ' (cada opção muda o VAL).', conceito:'', auto:w.key, sw:true});
    if(!scen && w.opts.length >= 2 && w.opts.length <= 6) scen = {names:w.opts.map(o => o.label), desc:w.opts.map(() => ''), prob:w.opts.map(() => 1/w.opts.length), values:{[id]:w.opts.map(o => o.v)}}; });
  book.invalidate();
  // resultados
  const mk = (x, papel, i) => ({id:'R' + i, nome:x.lbl.length > 42 ? x.base ? x.base.nome : x.lbl.slice(0, 40) : x.lbl, cell:unkey(x.key), fmt:x.fmt || 'num', papel, key:x.key, kind:x.kind});
  const results = [], seen = new Set(); let i = 0;
  const push = (x, papel) => { if(!x || seen.has(x.key)) return null; seen.add(x.key); const r = mk(x, papel, ++i); results.push(r); return r; };
  const principal = push(an.principal, 'principal'), tir = push(an.tir, 'tir'), taxa = push(an.taxa, 'taxa');
  const order = ['val','apv','tirm','irp','pri','wacc','ku','ke','tir'];
  an.res.filter(x => !seen.has(x.key)).sort((a, b) => order.indexOf(a.kind) - order.indexOf(b.kind) || b.sc - a.sc).slice(0, 8).forEach(x => push(x, 'kpi'));
  // séries: os intervalos que o VAL e a TIR leem (os cash-flows)
  const series = seriesOf(book, an, principal, tir);
  // avisos
  const I = an.info;
  if(book.frozen.size){ const fx = new Map(); for(const [, why] of book.frozen) fx.set(why, (fx.get(why) || 0) + 1);
    warn.push(book.frozen.size + ' fórmulas ficam com o valor que o Excel guardou e não reagem às barras (' + [...fx].map(([w, n]) => w + ': ' + n).join('; ') + '). O que depender delas fica parado.'); }
  if(book.cycles.size) warn.push('Há referências circulares (' + book.cycles.size + ' células). A app usa o último valor guardado pelo Excel para fechar o ciclo; os resultados podem diferir ligeiramente do Excel.');
  if((book.dataTables || []).length) warn.push('O ficheiro tem ' + book.dataTables.length + ' tabela(s) de dados. Ficam com os valores guardados; a sensibilidade e os valores críticos são calculados pela app.');
  if(I.tested < I.total) warn.push('O VAL depende de ' + I.total + ' valores escritos à mão; por tempo, só medi o impacto de ' + I.tested + ' (escolhidos pela folha e pelo rótulo).');
  warn.push('Simulador criado automaticamente: ' + an.inputs.length + ' pressupostos mexem no ' + (principal ? principal.nome : 'VAL') + '; ' + params.length + ' estão no simulador. ' + (I.dead ? I.dead + ' valores não mexem no VAL e ficaram de fora. ' : '') + 'Escolhe outros em Mais → Simulador.');
  if(scen) warn.push('Cenários vindos do interruptor «' + scen.names.join(' / ') + '», com probabilidades iguais. Ajusta-as no separador Cenários.');
  const M = {params, results, scen, series, warn, principal, tir, taxa, restr:[], kpis:results.slice(),
    horizonte: params.find(p => p.papel === 'horizonte') || null, opcoes:null, auto:an};
  return M;
}

function seriesOf(book, an, principal, tir){
  const out = [], used = new Set();
  for(const r of [principal, tir]){ if(!r) continue; const cl = book.getCell(r.cell.sheet, r.cell.r, r.cell.c); if(!cl || !cl.ast) continue;
    const refs = []; (function walk(n){ if(!n || typeof n !== 'object') return; if(n.t === 'ref' || n.t === 'range') refs.push(n); for(const k of ['a','b']) walk(n[k]); if(n.args) n.args.forEach(walk); })(cl.ast);
    for(const g of refs.filter(n => n.t === 'range')){ const horiz = g.r1 === g.r2 && g.c2 - g.c1 >= 2, vert = g.c1 === g.c2 && g.r2 - g.r1 >= 2; if(!horiz && !vert) continue;
      let r1 = g.r1, c1 = g.c1; const r2 = g.r2, c2 = g.c2;
      // VAL = célula do ano 0 + VAL(taxa; anos 1..n): juntar a célula do ano 0
      if(refs.some(n => n.t === 'ref' && n.sheet === g.sheet && (horiz ? n.r === g.r1 && n.c === g.c1 - 1 : n.c === g.c1 && n.r === g.r1 - 1))){ if(horiz) c1--; else r1--; }
      const id = g.sheet + '!' + r1 + ':' + c1 + ':' + r2 + ':' + c2; if(used.has(id)) continue; used.add(id);
      const cells = []; for(let rr=r1; rr<=r2; rr++) for(let cc=c1; cc<=c2; cc++) cells.push({sheet:g.sheet, r:rr, c:cc});
      const nome = an.A.rowLabel(g.sheet, horiz ? r1 : r1, horiz ? c1 : c1).lbl || (horiz ? an.A.colHeader(g.sheet, r1, c1) : an.A.colHeader(g.sheet, r1, c1)) || 'Cash-flow';
      out.push({nome, cells, horiz, r1, c1, r2, c2, sheet:g.sheet}); } }
  if(!out.length) return null;
  // rótulos dos períodos: uma linha (ou coluna) acima com anos ou "Ano n"
  const s0 = out[0], labels = [];
  let hdr = null;
  for(let k=1; k<=25 && !hdr; k++){ const vals = s0.cells.map(c => s0.horiz ? book.value(c.sheet, c.r - k, c.c) : book.value(c.sheet, c.r, c.c - k));
    const ok = vals.filter(v => (typeof v === 'number' && Number.isInteger(v)) || (typeof v === 'string' && /\d/.test(v))).length; if(ok >= vals.length*0.8) hdr = vals; }
  for(let i=0;i<s0.cells.length;i++) labels.push(hdr ? hdr[i] : i);
  return {labels, rows: out.slice(0, 4).map(x => ({nome:x.nome, cells:x.cells.slice(0, labels.length)}))};
}

root.VP = Object.assign(root.VP || {}, {autoAnalyze: analyze, autoBuild: buildModel, autoReset: resetGroups});
})(typeof window !== 'undefined' ? window : globalThis);
