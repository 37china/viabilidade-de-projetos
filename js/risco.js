/* Viabilidade de Projetos — perfil «folha Risco».
   Para modelos com uma folha Risco com a tabela de choques (colunas «Variável de risco» e «Choque manual»),
   como um FAP com análise de risco. Lê tudo pelos rótulos, sem endereços fixos:
   - cada linha de choque passa a uma barra (a célula «Choque manual»), com o intervalo da tabela de sensibilidade;
   - as colunas de cenário (Pessimista / Base / Otimista) e a linha «Probabilidade» passam aos Cenários;
   - o bloco «Resultados do modelo…» dá o critério principal, a TIR e os indicadores;
   - a célula «Modelo ativo» (=Pressupostos!D16&" linhas") revela o interruptor das linhas de prensagem;
   - o Ku vem do rótulo «Ku» nos pressupostos. */
(function(root){
'use strict';
const norm = s => String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toLowerCase();
const PALETTE = ['#D85A30','#1D9E75','#3B6FD8','#8B6B3E','#7F77DD','#2F8FB0','#B8457A','#C2662A','#4A7A8C','#6A8F2E','#A0522D','#9A7FD1'];

function findRow(book, sh, test, maxR){ const s = book.findSheet(sh); if(!s) return null;
  for(let r=1;r<=Math.min(s.maxR, maxR || s.maxR);r++) for(let c=1;c<=Math.min(s.maxC, 30);c++){ const v = book.value(s.name, r, c); if(typeof v === 'string' && test(norm(v))) return {r, c}; }
  return null; }
function parseRef(t){ const m = /(?:'((?:[^']|'')+)'|([A-Za-zÀ-ÿ0-9_. ]+))!\$?([A-Z]{1,3})\$?(\d+)/.exec(String(t || '')); if(!m) return null;
  let c = 0; for(const ch of m[3]) c = c*26 + ch.charCodeAt(0) - 64; return {sheet:(m[1] ? m[1].replace(/''/g, "'") : m[2]).trim(), r:+m[4], c}; }

function readRisco(book){
  const S = book.findSheet('Risco'); if(!S) return null; const sh = S.name;
  // cabeçalho da tabela de choques
  let H = null;
  for(let r=1;r<=Math.min(S.maxR, 40) && !H;r++){ const cols = {}; for(let c=1;c<=S.maxC;c++){ const v = book.value(sh, r, c); if(typeof v === 'string' && v.trim()) cols[norm(v)] = c; }
    const k = Object.keys(cols); if(k.some(x => x.startsWith('variavel de risco')) && k.some(x => x.startsWith('choque manual'))) H = {r, cols}; }
  if(!H) return null;
  const col = (...ks) => { for(const k of ks){ const hit = Object.keys(H.cols).find(x => x.startsWith(k)); if(hit) return H.cols[hit]; } return null; };
  const cN = col('variavel de risco'), cT = col('risco da matriz'), cD = col('choque manual'), cF = col('choque efetivo'), cU = col('unidade'), cJ = col('justificacao');
  const scCols = []; for(const [k, c] of Object.entries(H.cols)) if(c > cU && (!cJ || c < cJ)) scCols.push(c); scCols.sort((a, b) => a - b);
  const warn = [], M = {params:[], results:[], scen:null, series:null, warn, profile:'risco'};
  // sensibilidade: choques por variável (para o intervalo das barras)
  const sens = new Map(); const hs = findRow(book, sh, x => x === 'variavel', S.maxR);
  if(hs){ const cs = []; for(let c=hs.c+1;c<=S.maxC;c++){ const v = book.value(sh, hs.r, c); if(typeof v === 'string' && /^choque \d/.test(norm(v))) cs.push(c); }
    for(let r=hs.r+1;r<=S.maxR;r++){ const n = book.value(sh, r, hs.c); if(n == null || n === '') break; sens.set(norm(n), cs.map(c => book.value(sh, r, c)).filter(x => typeof x === 'number')); } }
  let prob = null, k = 0;
  for(let r=H.r+1;r<=S.maxR;r++){
    const nome = book.value(sh, r, cN); if(nome == null || nome === '') break; const nn = norm(nome);
    if(nn.startsWith('probabilidade')){ prob = scCols.map(c => book.value(sh, r, c)); break; }
    const base = book.value(sh, r, cD); if(typeof base !== 'number') continue;
    const u = norm(book.value(sh, r, cU)), tt = norm(book.value(sh, r, cT)), sc = scCols.map(c => book.value(sh, r, c));
    const kind = /p\.?p/.test(u) ? 'pp' : /dia/.test(u) ? 'dias' : 'pct';
    const sv = (sens.get(nn) || []).concat(sc.filter(x => typeof x === 'number')).concat([base]);
    let lo = Math.min(...sv), hi = Math.max(...sv);
    const unit = kind === 'pct' ? 0.10 : kind === 'pp' ? 0.005 : 15;           // choque típico (para o tornado e o passo)
    lo = Math.min(lo*1.5, -unit*2); hi = Math.max(hi*1.5, unit*2);
    const step = kind === 'pct' ? 0.005 : kind === 'pp' ? 0.0005 : 1;
    lo = Math.floor(lo/step)*step; hi = Math.ceil(hi/step)*step;
    const tipo = /mercado|abastec|financ/.test(tt) ? 'mercado' : /operac|comerc|liquidez/.test(tt) ? 'controlavel' : 'analista';
    const grupo = (String(book.value(sh, r, cT) || 'Risco').replace(/^[\d\s,e]+/i, '').split('/')[0].trim() || 'Risco');
    M.params.push({id:'R' + r, nome:String(nome), grupo: grupo.charAt(0).toUpperCase() + grupo.slice(1), cell:{sheet:sh, r, c:cD}, base, file:base, min:lo, max:hi, step,
      unid: kind === 'pct' ? '%' : kind === 'pp' ? 'p.p.' : 'dias', signed:true, dShock:unit, tipo,
      fonte:String(book.value(sh, r, cJ) || ''), conceito:'Choque da folha Risco (' + String(book.value(sh, r, cU) || '') + ')', papel:'', col:PALETTE[k++ % PALETTE.length],
      scen:sc, effCell: cF ? {sheet:sh, r, c:cF} : null});
  }
  if(!M.params.length) return null;
  // interruptor das linhas de prensagem: a fórmula de «Modelo ativo» aponta para ele
  const ma = findRow(book, sh, x => x.startsWith('modelo ativo'), 20);
  if(ma){ for(let c=ma.c+1;c<=ma.c+4;c++){ const cell = book.getCell(sh, ma.r, c); const ref = cell && cell.text ? parseRef(cell.text) : null;
      if(ref && book.findSheet(ref.sheet)){ const ts = book.findSheet(ref.sheet).name, v = book.value(ts, ref.r, ref.c);
        if(v === 2 || v === 3){ M.params.push({id:'LINHAS', nome:'Linhas de prensagem a partir do ano 4', grupo:'Expansão', cell:{sheet:ts, r:ref.r, c:ref.c}, base:v, file:v, min:2, max:3, step:1,
          unid:'', tipo:'controlavel', fonte:'Interruptor do modelo (' + ts + '!' + root.FX.addr(ref.r, ref.c) + '): 2 = sem 3.ª linha; 3 = com 3.ª linha.', conceito:'Opção de expansão (alínea h)', papel:'opcoes',
          opts:[{v:2, label:'2 linhas'}, {v:3, label:'3 linhas'}], col:'#5B5F66'}); M.linhas = 'LINHAS'; }
        break; } } }
  // cenário ativo do Excel: tem de estar a 0 para as barras serem os únicos choques
  const ca = findRow(book, sh, x => x.startsWith('cenario ativo'), 20);
  if(ca){ for(let c=ca.c+1;c<=ca.c+4;c++){ const v = book.value(sh, ca.r, c); if(typeof v === 'number'){ if(v !== 0) warn.push('Na folha Risco o «Cenário ativo» está a ' + v + ': os choques desse cenário somam-se às barras. Para a apresentação, guardem o ficheiro com 0.'); M.cenAtivo = {sheet:sh, r:ca.r, c}; break; } } }
  // resultados vivos
  const rr = findRow(book, sh, x => x.startsWith('resultados do modelo'), S.maxR);
  if(rr){ for(let r=rr.r+1;r<=S.maxR;r++){ const lab = book.value(sh, r, rr.c); if(lab == null || lab === ''){ if(M.results.length) break; continue; }
      let vc = null; for(let c=rr.c+1;c<=rr.c+5;c++){ const cell = book.getCell(sh, r, c); if(cell && (cell.text || typeof cell.v === 'number')){ vc = c; break; } } if(!vc) continue;
      const n = norm(lab), fmt = /^tir|\btir\b/.test(n) ? 'pct' : /anos/.test(n) ? 'anos' : /€|\(eur/.test(String(lab)) || /^val|vendas|nfm|fcf/.test(n) ? 'eur' : 'num';
      M.results.push({id:'X' + r, nome:String(lab).replace(/\s*\(€\)\s*$/, ''), cell:{sheet:sh, r, c:vc}, fmt, papel:'kpi'}); } }
  M.principal = M.results.find(x => /^val economico, com valor residual/.test(norm(x.nome))) || M.results.find(x => /^val/.test(norm(x.nome)));
  if(!M.principal) return null;
  M.principal.papel = 'principal'; M.principal.nome = 'VAL económico';
  M.tir = M.results.find(x => /^tir economica/.test(norm(x.nome))) || M.results.find(x => x.fmt === 'pct') || null; if(M.tir){ M.tir.papel = 'tir'; M.tir.nome = 'TIR económica'; }
  // Ku (taxa da ótica económica) e WACC
  for(const sn of ['Pressupostos', 'Calc auxiliar livre']){ const s = book.findSheet(sn); if(!s) continue;
    for(let r=1;r<=s.maxR && !M.taxa;r++) for(let c=1;c<=Math.min(s.maxC, 12);c++){ const v = book.value(s.name, r, c); if(typeof v !== 'string' || !/\(ku\)|^ku\b/.test(norm(v))) continue;
      for(let cc=c+1;cc<=c+4;cc++){ const x = book.value(s.name, r, cc); if(typeof x === 'number' && x > 0 && x < 0.5){ M.taxa = {id:'KU', nome:'Ku', cell:{sheet:s.name, r, c:cc}, fmt:'pct', papel:'taxa'}; break; } } if(M.taxa) break; } }
  for(const sn of ['Pressupostos']){ const s = book.findSheet(sn); if(!s) continue;
    for(let r=1;r<=s.maxR && !M.wacc;r++){ const v = book.value(s.name, r, 3); if(typeof v === 'string' && /^taxa de atualizacao wacc/.test(norm(v))){ const x = book.value(s.name, r, 4); if(typeof x === 'number') M.wacc = {id:'WACC', nome:'WACC', cell:{sheet:s.name, r, c:4}, fmt:'pct', papel:'kpi'}; } } }
  if(M.taxa) M.results.splice(2, 0, M.taxa); if(M.wacc) M.results.splice(3, 0, M.wacc);
  { const cp = book.findSheet('Capa'); if(cp) for(let r=1;r<=Math.min(cp.maxR, 30) && !M.titulo;r++) for(let c=1;c<=Math.min(cp.maxC, 12);c++){ const v = book.value(cp.name, r, c); if(typeof v === 'string' && v.trim().length > 3 && v.trim().length < 60){ M.titulo = v.trim(); break; } } }
  M.restr = []; M.kpis = M.results.slice(); M.horizonte = null; M.opcoes = null;
  // cenários da folha
  if(scCols.length && M.params.some(p => p.scen && p.scen.some(x => typeof x === 'number'))){
    const names = scCols.map(c => String(book.value(sh, H.r, c)));
    const pr = (prob || []).map(x => typeof x === 'number' ? x : 0); const tot = pr.reduce((a, b) => a + b, 0);
    const values = {}; M.params.filter(p => p.scen).forEach(p => values[p.id] = p.scen.map(x => typeof x === 'number' ? x : p.base));
    const desc = names.map((n, i) => { const parts = M.params.filter(p => p.scen && typeof p.scen[i] === 'number' && p.scen[i] !== 0).map(p => short(p.nome) + ' ' + fmtShock(p, p.scen[i])); return parts.length ? parts.join(', ') : 'Sem choques (caso base).'; });
    M.scen = {names, desc, prob: tot > 0 ? pr : names.map(() => 1/names.length), values}; }
  // séries: FCFF por ano (ótica económica, a Ku)
  const AF = book.findSheet('3. Avaliação Financeira') || [...book.sheets.values()].find(s => /avalia/i.test(s.name));
  if(AF){ let yr = null; for(let r=1;r<=12 && !yr;r++){ const a = book.value(AF.name, r, 5), b = book.value(AF.name, r, 6); if(typeof a === 'number' && a > 1990 && a < 2200 && b === a + 1) yr = r; }
    const rowsBy = re => { const out = []; for(let r=1;r<=AF.maxR;r++){ const v = book.value(AF.name, r, 3); if(typeof v === 'string' && re.test(norm(v))) out.push(r); } return out; };
    const pr = M.principal; const sec = pr && pr.cell ? null : null; void sec;
    const cf = rowsBy(/^fcff com vr$/), acc = rowsBy(/^fcff descontado acumulado vr$/);
    if(yr && cf.length){ const last = (() => { let c = 5; while(c < 60 && typeof book.value(AF.name, yr, c + 1) === 'number') c++; return c; })();
      const cells = r => { const o = []; for(let c=5;c<=last;c++) o.push({sheet:AF.name, r, c}); return o; };
      const labels = []; for(let c=5;c<=last;c++) labels.push(book.value(AF.name, yr, c));
      const rows = [{nome:'FCFF (ótica económica, com valor residual)', cells:cells(cf[cf.length > 1 ? 1 : 0])}];
      if(acc.length) rows.push({nome:'FCFF atualizado acumulado (a Ku)', cells:cells(acc[acc.length > 1 ? 1 : 0])});
      M.series = {labels, rows}; } }
  return M;
}
const short = s => String(s).replace(/\s*\(.*?\)\s*/g, ' ').replace(/\s+/g, ' ').trim().toLowerCase();
function fmtShock(p, v){ const sg = v > 0 ? '+' : v < 0 ? '−' : ''; const a = Math.abs(v);
  return p.unid === '%' ? sg + (Math.round(a*1000)/10).toString().replace('.', ',') + '%' : p.unid === 'p.p.' ? sg + (Math.round(a*10000)/100).toString().replace('.', ',') + ' p.p.' : sg + Math.round(a) + ' dias'; }

// depois de ler: confirma que cada choque mexe mesmo no modelo (uma folha Risco pode estar desligada do resto do modelo)
function checkWiring(book, M, value){
  const dead = []; const v0 = value();
  for(const p of M.params){ if(p.opts) continue; const x0 = book.value(p.cell.sheet, p.cell.r, p.cell.c);
    book.input(p.cell.sheet, p.cell.r, p.cell.c, x0 + p.dShock); const v1 = value(); book.input(p.cell.sheet, p.cell.r, p.cell.c, x0);
    p.wired = typeof v1 === 'number' && typeof v0 === 'number' ? Math.abs(v1 - v0) > 1e-6 : true;
    // choques financeiros (Euribor) não mexem no VAL económico mas podem mexer noutros indicadores: confirmar nos KPI
    if(!p.wired){ const others = M.results.filter(r => r !== M.principal); let moved = false;
      const before = others.map(r => book.value(r.cell.sheet, r.cell.r, r.cell.c)); book.input(p.cell.sheet, p.cell.r, p.cell.c, x0 + p.dShock);
      const after = others.map(r => book.value(r.cell.sheet, r.cell.r, r.cell.c)); book.input(p.cell.sheet, p.cell.r, p.cell.c, x0);
      moved = before.some((b, i) => typeof b === 'number' && typeof after[i] === 'number' && Math.abs(b - after[i]) > 1e-6); p.onlyKpi = moved; if(!moved) dead.push(p); } }
  return dead; }

root.VP = Object.assign(root.VP || {}, {readRisco, checkWiring, fmtShock});
})(typeof window !== 'undefined' ? window : globalThis);
