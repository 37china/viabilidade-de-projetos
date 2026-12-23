/* Viabilidade de Projetos — livro de cálculo em memória e avaliação das fórmulas. */
(function(root){
'use strict';
const {ERR, isErr, num, str, bool, cmpVals, parse, addr} = root.FX;

const sameM = (a, b) => { if(!a || !b || a.length !== b.length) return false; for(let i=0;i<a.length;i++){ const x = a[i], y = b[i]; if(x === y) continue; if(x.length !== y.length) return false;
  for(let j=0;j<x.length;j++){ const p = x[j], q = y[j]; if(p !== q && !(typeof p === 'number' && typeof q === 'number' && Math.abs(p - q) <= 1e-9*Math.max(1, Math.abs(p)))) return false; } } return true; };
class Book {
  constructor(){ this.sheets = new Map(); this.names = new Map(); this.gen = 1; this.order = []; this.frozen = new Map(); this.cycles = new Set(); this.dataTables = []; this.fmt = new Map(); this.cur = []; this.rcache = new Map(); this.scache = new Map(); this.cycleHits = 0; }
  sheet(name){ let s = this.sheets.get(name); if(!s){ s = {name, cells:new Map(), maxR:0, maxC:0}; this.sheets.set(name, s); this.order.push(name); this.scache.clear(); } return s; }
  findSheet(name){ const s = this.sheets.get(name); if(s) return s; const h = this.scache.get(name); if(h !== undefined) return h;
    const low = String(name).toLowerCase(); let out = null; for(const [k,v] of this.sheets) if(k.toLowerCase() === low){ out = v; break; } this.scache.set(name, out); return out; }
  setCell(sheet, r, c, cell){ const s = this.sheet(sheet); s.cells.set(r*16384 + c, cell); if(r > s.maxR) s.maxR = r; if(c > s.maxC) s.maxC = c; }
  getCell(sheet, r, c){ const s = this.findSheet(sheet); return s ? s.cells.get(r*16384 + c) : undefined; }
  // fórmula: guarda o texto e compila de forma preguiçosa
  setFormula(sheet, r, c, text, cached, dr, dc){ this.setCell(sheet, r, c, {text, dr:dr||0, dc:dc||0, ast:null, cached, gen:0, val:undefined, busy:false}); }
  setValue(sheet, r, c, v){ const cell = this.getCell(sheet, r, c); if(cell && cell.text){ cell.text = null; cell.ast = null; } this.setCell(sheet, r, c, {v}); }
  // recálculo incremental: ao mudar um valor, só se invalidam as células que dependem dele (dependências registadas ao calcular)
  input(sheet, r, c, v){ const cell = this.getCell(sheet, r, c);
    if(cell && !cell.text){ if(cell.v === v) return; cell.v = v; this.dirty(cell); }
    else { this.setCell(sheet, r, c, {v}); this.gen++; } }
  dirty(cell){ const st = cell.deps ? [...cell.deps] : []; while(st.length){ const d = st.pop(); if(d.gen === -1) continue; d.gen = -1; if(d.deps) for(const x of d.deps) st.push(x); } }
  invalidate(){ this.gen++; }
  // referências circulares: como o cálculo iterativo do Excel. Uma célula apanhada a meio do próprio cálculo devolve o valor da
  // iteração anterior (no início, o valor guardado no Excel); no fim repete-se até os valores do ciclo estabilizarem.
  value(sheet, r, c){
    if(this.cur.length || this.iterating) return this._value(sheet, r, c);
    const h0 = this.cycleHits; this.hits = new Map(); let v = this._value(sheet, r, c);
    if(this.cycleHits === h0) return v;
    this.iterating = true;
    try { // só se recalcula o ciclo em cada iteração; o resto (a jusante) fica marcado e é calculado uma vez no fim
      for(let it = 0; it < 100 && this.hits.size; it++){
        const hs = [...this.hits], before = hs.map(([x]) => x.m !== undefined ? x.m : x.val); this.hits = new Map();
        for(const [x] of hs){ x.gen = -1; this.dirty(x); }
        for(const [, a] of hs){ this.cur.length = 0; if(Array.isArray(a)) this._value(a[0], a[1], a[2]); else this.matrix(a); }
        let moved = false; hs.forEach(([x], i) => { if(x.m !== undefined){ if(x.m !== before[i] && !sameM(x.m, before[i])) moved = true; return; } const a = before[i], b = x.val; if(typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) > 1e-9*Math.max(1, Math.abs(a)) : a !== b) moved = true; });
        if(!moved) break; }
      this.cur.length = 0; v = this._value(sheet, r, c); }
    finally { this.iterating = false; this.hits = null; }
    return v; }
  _value(sheet, r, c){
    const cell = this.getCell(sheet, r, c); if(!cell) return null;
    const cur = this.cur; if(cur.length){ const top = cur[cur.length - 1].cell; (cell.deps || (cell.deps = new Set())).add(top); }
    if(cell.text == null) return cell.v === undefined ? null : cell.v;
    if(cell.gen === this.gen) return cell.val;
    const key = sheet + '!' + addr(r, c);
    if(cell.busy){ this.cycleHits++; this.cycles.add(key); if(this.hits && !this.hits.has(cell)) this.hits.set(cell, [sheet, r, c]); if(cell.val !== undefined) return cell.val; return cell.cached !== undefined && cell.cached !== null ? cell.cached : ERR.cycle; }
    if(!cell.ast){
      try { if(/\[\d+\]/.test(cell.text)) throw Object.assign(new Error('ext'), {ext:true}); cell.ast = parse(cell.text, sheet, cell.dr, cell.dc); const bad = unknownFns(cell.ast); if(bad.length){ cell.frozenWhy = 'função não suportada: ' + bad.join(', '); } }
      catch(e){ cell.ast = {t:'err', v:'#NAME?', msg:e.message}; cell.frozenWhy = e.ext ? 'ligação a outro ficheiro' : 'fórmula que a app não consegue ler'; }
      if(cell.frozenWhy && cell.cached !== undefined && cell.cached !== null){ this.frozen.set(key, cell.frozenWhy); cell.ast = {t:'frozen'}; }
    }
    if(cell.ast.t === 'frozen'){ cell.val = cell.cached; cell.gen = this.gen; return cell.cached; }
    cell.busy = true; this.cur.push({sheet, r, c, cell}); let v;
    try { v = this.ev(cell.ast, sheet); } catch(e){ v = ERR.value; }
    this.cur.pop(); cell.busy = false;
    if(v && v.t === 'rangeval') v = this.first(v);
    if(v === null || v === undefined) v = 0; // como no Excel: =A1 com A1 vazia dá 0
    cell.val = v; cell.gen = this.gen; return v;
  }
  first(rg){ return this.value(rg.sheet, rg.r1, rg.c1); }
  // coordenadas de uma referência (célula, intervalo, nome ou função que devolve um intervalo)
  refOf(n, sh){ if(!n) return null; if(n.t === 'ref') return {sheet:n.sheet, r1:n.r, c1:n.c, r2:n.r, c2:n.c}; if(n.t === 'range') return {sheet:n.sheet, r1:n.r1, c1:n.c1, r2:n.r2, c2:n.c2};
    const v = this.ev(n, sh); return v && v.t === 'rangeval' ? v : null; }
  nameValue(n){ const d = this.names.get(n.toUpperCase()); if(!d) return ERR.name; if(!d.ast){ try { d.ast = parse(d.text, d.sheet || null); } catch(e){ return ERR.name; } } return this.ev(d.ast, d.sheet); }
  ev(n, sh){
    switch(n.t){
      case 'num': case 'str': case 'bool': return n.v;
      case 'err': return {'#DIV/0!':ERR.div0, '#VALUE!':ERR.value, '#REF!':ERR.ref, '#NAME?':ERR.name, '#N/A':ERR.na, '#NUM!':ERR.num}[n.v] || ERR.value;
      case 'empty': return null;
      case 'ref': return this.value(n.sheet, n.r, n.c);
      case 'range': { if(n.r2 > 100000 || n.c2 > 1000){ const s = this.findSheet(n.sheet); return {t:'rangeval', sheet:n.sheet, r1:n.r1, c1:n.c1, r2:Math.min(n.r2, s ? Math.max(s.maxR, n.r1) : n.r1), c2:Math.min(n.c2, s ? Math.max(s.maxC, n.c1) : n.c1)}; } return {t:'rangeval', sheet:n.sheet, r1:n.r1, c1:n.c1, r2:n.r2, c2:n.c2}; }
      case 'name': return this.nameValue(n.v);
      case 'neg': { const a = num(this.scalar(this.ev(n.a, sh))); return isErr(a) ? a : -a; }
      case 'pct': { const a = num(this.scalar(this.ev(n.a, sh))); return isErr(a) ? a : a/100; }
      case 'bin': return this.bin(n.op, this.scalar(this.ev(n.a, sh)), this.scalar(this.ev(n.b, sh)));
      case 'call': return this.call(n, sh);
    }
    return ERR.value;
  }
  scalar(v){ return v && v.t === 'rangeval' ? this.first(v) : v; }
  // avaliação matricial (para SUMPRODUCT com expressões como 1/A1:A5 ou (A1:A3-B1)^2)
  arr(n, sh){
    const bc = (a, b, f) => { const R = Math.max(a.length, b.length), C = Math.max(a[0].length, b[0].length), o = [];
      for(let r=0;r<R;r++){ const row = []; for(let c=0;c<C;c++){ const x = (a[r] || a[0])[c] !== undefined ? (a[r] || a[0])[c] : a[0][0], y = (b[r] || b[0])[c] !== undefined ? (b[r] || b[0])[c] : b[0][0]; row.push(f(x, y)); } o.push(row); } return o; };
    switch(n.t){
      case 'range': return this.matrix(this.ev(n, sh));
      case 'neg': return this.arr(n.a, sh).map(r => r.map(x => { const v = num(x); return isErr(v) ? v : -v; }));
      case 'pct': return this.arr(n.a, sh).map(r => r.map(x => { const v = num(x); return isErr(v) ? v : v/100; }));
      case 'bin': { const a = this.arr(n.a, sh), b = this.arr(n.b, sh); return bc(a, b, (x, y) => this.bin(n.op, x == null && n.op !== '&' ? 0 : x, y == null && n.op !== '&' ? 0 : y)); }
      default: return this.matrix(this.ev(n, sh));
    }
  }
  bin(op, a, b){
    if(isErr(a)) return a; if(isErr(b)) return b;
    if(op === '&') return str(a) + str(b);
    if(['=','<>','<','>','<=','>='].includes(op)){ const c = cmpVals(a, b); return op==='=' ? c===0 : op==='<>' ? c!==0 : op==='<' ? c<0 : op==='>' ? c>0 : op==='<=' ? c<=0 : c>=0; }
    const x = num(a), y = num(b); if(isErr(x)) return x; if(isErr(y)) return y;
    switch(op){ case '+': return x+y; case '-': return x-y; case '*': return x*y;
      case '/': return y === 0 ? ERR.div0 : x/y;
      case '^': { const r = Math.pow(x, y); return isFinite(r) ? r : ERR.num; } }
    return ERR.value;
  }
  // lista de valores (para SUM, MIN, ...): intervalos ignoram texto e vazios; argumentos diretos são convertidos
  vals(args, sh, opts){ const out = []; opts = opts || {};
    for(const a of args){ const v = this.ev(a, sh);
      if(v && v.t === 'rangeval'){ const m = this.matrix(v); for(const row of m) for(const x of row){ if(isErr(x)) { if(!opts.skipErr) return x; continue; } if(typeof x === 'number') out.push(x); else if(opts.all) out.push(x); } }
      else { if(isErr(v)) return v; if(v == null && !opts.all) continue; const x = opts.all ? v : num(v); if(isErr(x)) return x; out.push(x); } }
    return out; }
  // intervalos guardados em memória: valem enquanto nenhuma célula deles mudar (as células registam o intervalo como dependente)
  matrix(v){ if(!(v && v.t === 'rangeval')) return [[v]];
    const key = v.sheet + '|' + v.r1 + '|' + v.c1 + '|' + v.r2 + '|' + v.c2, cur = this.cur, top = cur.length ? cur[cur.length - 1].cell : null;
    let rn = this.rcache.get(key); if(!rn){ rn = {gen:0, deps:new Set(), m:null, busy:false}; this.rcache.set(key, rn); }
    if(top) rn.deps.add(top);
    if(rn.gen === this.gen) return rn.m;
    // intervalo lido dentro de si próprio (referência circular): como numa célula, vale a leitura anterior e entra na iteração
    if(rn.busy && rn.m && this.hits){ this.cycleHits++; if(!this.hits.has(rn)) this.hits.set(rn, v); return rn.m; }
    const h0 = this.cycleHits, own = !rn.busy; if(own){ rn.busy = true; cur.push({sheet:v.sheet, r:v.r1, c:v.c1, cell:rn}); }
    // leitura rápida: valores diretos sem passar por value(); fórmulas pelo caminho normal
    const sh = this.findSheet(v.sheet), cells = sh ? sh.cells : null, m = [];
    const lastR = sh ? Math.min(v.r2, sh.maxR) : v.r1 - 1, blank = new Array(v.c2 - v.c1 + 1).fill(null);
    for(let r=v.r1;r<=v.r2;r++){ if(r > lastR){ m.push(blank); continue; } // linhas abaixo da última célula da folha: vazias, partilhadas
      const row = [], base = r*16384;
      for(let c=v.c1;c<=v.c2;c++){ const cell = cells && cells.get(base + c);
        if(!cell) row.push(null);
        else if(cell.text == null){ if(own) (cell.deps || (cell.deps = new Set())).add(rn); else if(top) (cell.deps || (cell.deps = new Set())).add(top); row.push(cell.v === undefined ? null : cell.v); }
        else row.push(this.value(v.sheet, r, c)); }
      m.push(row); }
    if(own){ cur.pop(); rn.busy = false; if(this.cycleHits === h0 || this.hits){ rn.m = m; rn.gen = this.gen; } else rn.gen = 0; } return m; } // 0: não guardado, mas a invalidação continua a passar por ele
  call(n, sh){
    const F = n.fn, A = n.args, E = i => this.scalar(this.ev(A[i], sh)), N = i => num(E(i));
    const lazy = FN_LAZY[F]; if(lazy) return lazy.call(this, A, sh);
    const f = FN[F]; if(!f) return ERR.name;
    return f.call(this, A, sh, E, N);
  }
}

/* critérios do tipo "<0", ">=10", "abc" */
function crit(c){ if(typeof c === 'number' || typeof c === 'boolean') return v => cmpVals(v, c) === 0;
  const m = /^(<=|>=|<>|<|>|=)?(.*)$/.exec(String(c)); const op = m[1] || '=', raw = m[2], x = raw !== '' && !isNaN(Number(raw)) ? Number(raw) : raw;
  // texto com * e ? (e ~ para os escapar), como no Excel: "Seg*", "?ab*"; sem distinguir maiúsculas
  if(typeof x === 'string' && (op === '=' || op === '<>') && /[*?]/.test(x)){
    const re = new RegExp('^' + x.replace(/~([*?~])|([*?])|([.+^${}()|[\]\\])/g, (m, e, w, sp) => e ? '\\' + e : w ? (w === '*' ? '[\\s\\S]*' : '[\\s\\S]') : '\\' + sp) + '$', 'i');
    return v => { const t = v == null ? '' : typeof v === 'string' ? v : null; const hit = t != null && re.test(t); return op === '=' ? hit : !hit; }; }
  return v => { if(v == null) v = typeof x === 'number' ? null : ''; if(v == null) return false; const k = cmpVals(v, x); return op==='=' ? k===0 : op==='<>' ? k!==0 : op==='<' ? k<0 : op==='>' ? k>0 : op==='<=' ? k<=0 : k>=0; }; }
// índice de igualdade sobre uma matriz guardada (SOMA.SE e CONTAR.SE com critério "=valor"): evita percorrer o intervalo em cada célula
function eqKey(v){ return typeof v === 'number' ? 'n' + v : typeof v === 'string' ? 's' + v.toLowerCase() : typeof v === 'boolean' ? 'b' + v : null; }
function eqIndex(m){ if(m.__idx) return m.__idx; const idx = new Map();
  for(let r=0;r<m.length;r++){ const row = m[r]; for(let c=0;c<row.length;c++){ const k = eqKey(row[c]); if(k == null) continue; let l = idx.get(k); if(!l){ l = []; idx.set(k, l); } l.push(r, c); } }
  Object.defineProperty(m, '__idx', {value:idx}); return idx; }
function eqCrit(c){ // a chave do critério quando é uma igualdade simples (sem operadores nem * ?); senão null
  let x = c; if(typeof c === 'string'){ if(/^(<=|>=|<>|<|>)/.test(c)) return null; const raw = c.replace(/^=/, ''); if(raw === '' || /[*?~]/.test(raw)) return null; x = !isNaN(Number(raw)) ? Number(raw) : raw; }
  else if(typeof c !== 'number' && typeof c !== 'boolean') return null;
  if(x === 0) return null; // o critério 0 também apanha células vazias: caminho normal
  return eqKey(x); }
function npv(r, xs){ let s = 0; for(let i=0;i<xs.length;i++) s += xs[i]/Math.pow(1+r, i+1); return s; }
function irr(xs, guess){
  const f = r => xs.reduce((s,x,t)=>s + x/Math.pow(1+r,t), 0);
  let r = guess == null ? 0.1 : guess;
  for(let k=0;k<60;k++){ const v = f(r), h = 1e-6, d = (f(r+h) - v)/h; if(!isFinite(v) || !isFinite(d) || d === 0) break; const nr = r - v/d; if(!isFinite(nr) || nr <= -0.999) break; if(Math.abs(nr - r) < 1e-12){ return nr; } r = nr; }
  let lo = -0.99, hi = 10, flo = f(lo), fhi = f(hi);
  if(!(flo*fhi < 0)) return ERR.num;
  for(let k=0;k<200;k++){ const m = (lo+hi)/2, fm = f(m); if(flo*fm <= 0){ hi = m; } else { lo = m; flo = fm; } }
  return (lo+hi)/2;
}
const ctx = {ERR, isErr, num, str, bool, cmpVals, crit: x => crit(x), irr: (a, g) => irr(a, g), npv: (r, a) => npv(r, a)};
const round = (x, d) => { const p = Math.pow(10, d); return Math.round(x*p + (x >= 0 ? 1e-9 : -1e-9))/p; };
const FN_LAZY = {
  IF(A, sh){ const c = bool(this.scalar(this.ev(A[0], sh))); if(isErr(c)) return c; return c ? (A[1] ? this.scalar(this.ev(A[1], sh)) : true) : (A[2] ? this.scalar(this.ev(A[2], sh)) : false); },
  IFERROR(A, sh){ const v = this.scalar(this.ev(A[0], sh)); return isErr(v) ? this.scalar(this.ev(A[1], sh)) : v; },
  CHOOSE(A, sh){ const i = num(this.scalar(this.ev(A[0], sh))); if(isErr(i)) return i; const k = Math.floor(i); if(k < 1 || k >= A.length) return ERR.value; return this.scalar(this.ev(A[k], sh)); }
};
const agg = fn => function(A, sh){ const xs = this.vals(A, sh); return isErr(xs) ? xs : fn(xs); };
const FN = {
  SUM: agg(xs => xs.reduce((a,b)=>a+b, 0)),
  MIN: agg(xs => xs.length ? Math.min(...xs) : 0),
  MAX: agg(xs => xs.length ? Math.max(...xs) : 0),
  AVERAGE: agg(xs => xs.length ? xs.reduce((a,b)=>a+b,0)/xs.length : ERR.div0),
  COUNT: function(A, sh){ const xs = this.vals(A, sh, {skipErr:true}); return isErr(xs) ? xs : xs.length; },
  PRODUCT: agg(xs => xs.reduce((a,b)=>a*b, 1)),
  AND: function(A, sh){ const xs = this.vals(A, sh, {all:true}); if(isErr(xs)) return xs; for(const x of xs){ const b = bool(x); if(isErr(b)) return b; if(!b) return false; } return true; },
  OR: function(A, sh){ const xs = this.vals(A, sh, {all:true}); if(isErr(xs)) return xs; for(const x of xs){ const b = bool(x); if(isErr(b)) return b; if(b) return true; } return false; },
  NOT: (A, sh, E) => { const b = bool(E(0)); return isErr(b) ? b : !b; },
  TRUE: () => true, FALSE: () => false,
  ABS: (A, sh, E, N) => { const x = N(0); return isErr(x) ? x : Math.abs(x); },
  SIGN: (A, sh, E, N) => { const x = N(0); return isErr(x) ? x : Math.sign(x); },
  SQRT: (A, sh, E, N) => { const x = N(0); return isErr(x) ? x : x < 0 ? ERR.num : Math.sqrt(x); },
  EXP: (A, sh, E, N) => { const x = N(0); return isErr(x) ? x : Math.exp(x); },
  LN: (A, sh, E, N) => { const x = N(0); return isErr(x) ? x : x <= 0 ? ERR.num : Math.log(x); },
  LOG10: (A, sh, E, N) => { const x = N(0); return isErr(x) ? x : x <= 0 ? ERR.num : Math.log10(x); },
  LOG: (A, sh, E, N) => { const x = N(0), b = A.length > 1 ? N(1) : 10; if(isErr(x)) return x; if(isErr(b)) return b; return Math.log(x)/Math.log(b); },
  POWER: (A, sh, E, N) => { const x = N(0), y = N(1); if(isErr(x)) return x; if(isErr(y)) return y; return Math.pow(x, y); },
  INT: (A, sh, E, N) => { const x = N(0); return isErr(x) ? x : Math.floor(x); },
  MOD: (A, sh, E, N) => { const x = N(0), y = N(1); if(isErr(x)) return x; if(isErr(y)) return y; if(y === 0) return ERR.div0; return x - y*Math.floor(x/y); },
  ROUND: (A, sh, E, N) => { const x = N(0), d = A.length > 1 ? N(1) : 0; if(isErr(x)) return x; return round(x, d); },
  ROUNDUP: (A, sh, E, N) => { const x = N(0), d = A.length > 1 ? N(1) : 0, p = Math.pow(10, d); if(isErr(x)) return x; return Math.sign(x)*Math.ceil(Math.abs(x)*p - 1e-9)/p; },
  ROUNDDOWN: (A, sh, E, N) => { const x = N(0), d = A.length > 1 ? N(1) : 0, p = Math.pow(10, d); if(isErr(x)) return x; return Math.sign(x)*Math.floor(Math.abs(x)*p + 1e-9)/p; },
  NPV: function(A, sh, E, N){ const r = N(0); if(isErr(r)) return r; const xs = this.vals(A.slice(1), sh); return isErr(xs) ? xs : npv(r, xs); },
  IRR: function(A, sh, E, N){ const xs = this.vals([A[0]], sh); if(isErr(xs)) return xs; const g = A.length > 1 ? N(1) : 0.1; return irr(xs, isErr(g) ? 0.1 : g); },
  MIRR: function(A, sh, E, N){ const xs = this.vals([A[0]], sh); if(isErr(xs)) return xs; const fr = N(1), rr = N(2); if(isErr(fr)) return fr; if(isErr(rr)) return rr;
    const n = xs.length; let pvn = 0, fvp = 0; xs.forEach((x, t) => { if(x < 0) pvn += x/Math.pow(1+fr, t); else fvp += x*Math.pow(1+rr, n-1-t); });
    if(pvn === 0 || fvp === 0 || n < 2) return ERR.div0; return Math.pow(-fvp/pvn, 1/(n-1)) - 1; },
  PMT: (A, sh, E, N) => { const r = N(0), n = N(1), pv = N(2), fv = A.length > 3 ? N(3) : 0, ty = A.length > 4 ? N(4) : 0;
    for(const x of [r,n,pv,fv,ty]) if(isErr(x)) return x; if(r === 0) return -(pv + fv)/n;
    const q = Math.pow(1+r, n); return -(r*(pv*q + fv))/((1 + r*ty)*(q - 1)); },
  PV: (A, sh, E, N) => { const r = N(0), n = N(1), pmt = N(2), fv = A.length > 3 ? N(3) : 0; for(const x of [r,n,pmt,fv]) if(isErr(x)) return x;
    if(r === 0) return -(pmt*n + fv); const q = Math.pow(1+r, n); return -(pmt*(q-1)/r + fv)/q; },
  SUMPRODUCT: function(A, sh){ const ms = A.map(a => this.arr(a, sh)); const R = ms[0].length, C = ms[0][0].length; let s = 0;
    for(const m of ms) if(m.length !== R || m[0].length !== C) return ERR.value;
    for(let r=0;r<R;r++) for(let c=0;c<C;c++){ let p = 1; for(const m of ms){ const v = m[r][c]; if(isErr(v)) return v; p *= typeof v === 'number' ? v : (typeof v === 'boolean' ? (v?1:0) : 0); } s += p; } return s; },
  SUMIF: function(A, sh, E){ const rg = this.matrix(this.ev(A[0], sh)), cv = E(1), sm = A.length > 2 ? this.matrix(this.ev(A[2], sh)) : rg; let s = 0;
    const ek = eqCrit(cv); if(ek != null && rg.length*rg[0].length > 16){ const l = eqIndex(rg).get(ek); if(l) for(let i=0;i<l.length;i+=2){ const v = sm[l[i]] && sm[l[i]][l[i+1]]; if(isErr(v)) return v; if(typeof v === 'number') s += v; } return s; }
    const test = crit(cv);
    for(let r=0;r<rg.length;r++) for(let c=0;c<rg[0].length;c++){ if(test(rg[r][c])){ const v = sm[r] && sm[r][c]; if(isErr(v)) return v; if(typeof v === 'number') s += v; } } return s; },
  COUNTIF: function(A, sh, E){ const rg = this.matrix(this.ev(A[0], sh)), cv = E(1), ek = eqCrit(cv); if(ek != null && rg.length*rg[0].length > 16){ const l = eqIndex(rg).get(ek); return l ? l.length/2 : 0; }
    const test = crit(cv); let s = 0; for(const row of rg) for(const v of row) if(test(v)) s++; return s; },
  INDEX: function(A, sh, E, N){ const m = this.matrix(this.ev(A[0], sh)); let r = A.length > 1 && A[1].t !== 'empty' ? N(1) : 1, c = A.length > 2 ? N(2) : 1;
    if(isErr(r)) return r; if(isErr(c)) return c; if(m.length === 1 && A.length === 2){ c = r; r = 1; }
    const row = m[r-1]; if(!row || row[c-1] === undefined) return ERR.ref; const v = row[c-1]; return v == null ? 0 : v; },
  MATCH: function(A, sh, E, N){ const x = E(0), m = this.matrix(this.ev(A[1], sh)), ty = A.length > 2 ? N(2) : 1, list = m.length === 1 ? m[0] : m.map(r => r[0]);
    if(ty === 0){ const i = list.findIndex(v => cmpVals(v, x) === 0); return i < 0 ? ERR.na : i+1; }
    let best = -1; for(let i=0;i<list.length;i++){ const k = cmpVals(list[i], x); if(ty > 0 ? k <= 0 : k >= 0) best = i; else break; } return best < 0 ? ERR.na : best+1; },
  VLOOKUP: function(A, sh, E, N){ const x = E(0), m = this.matrix(this.ev(A[1], sh)), col = N(2), approx = A.length > 3 ? bool(E(3)) : true;
    let k = -1; if(!approx){ k = m.findIndex(r => cmpVals(r[0], x) === 0); } else { for(let i=0;i<m.length;i++){ if(cmpVals(m[i][0], x) <= 0) k = i; else break; } }
    if(k < 0) return ERR.na; const v = m[k][col-1]; return v === undefined ? ERR.ref : (v == null ? 0 : v); },
  ISERROR: (A, sh, E) => isErr(E(0)), ISNUMBER: (A, sh, E) => typeof E(0) === 'number', ISBLANK: (A, sh, E) => E(0) == null,
  NA: () => ERR.na,
  CONCATENATE: (A, sh, E) => A.map((_, i) => str(E(i))).join(''),
  MINA: agg(xs => Math.min(...xs)), MAXA: agg(xs => Math.max(...xs))
};
Object.assign(FN, root.VP_EXTRA_FN ? root.VP_EXTRA_FN(ctx) : {});
Object.assign(FN_LAZY, root.VP_EXTRA_LAZY ? root.VP_EXTRA_LAZY(ctx) : {});
function unknownFns(n, out){ out = out || []; if(!n || typeof n !== 'object') return out; if(n.t === 'call' && !FN[n.fn] && !FN_LAZY[n.fn] && !out.includes(n.fn)) out.push(n.fn); for(const k of ['a','b']) if(n[k]) unknownFns(n[k], out); if(n.args) n.args.forEach(a => unknownFns(a, out)); return out; }
root.VP = Object.assign(root.VP || {}, {Book, irr, npv, unknownFns, FUNCOES: Object.keys(FN).concat(Object.keys(FN_LAZY)).sort()});
})(typeof window !== 'undefined' ? window : globalThis);
