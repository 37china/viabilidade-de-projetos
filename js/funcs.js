/* Viabilidade de Projetos — funções adicionais do Excel (carregado antes de engine.js). */
(function(root){
'use strict';
const DAY = 86400000, EPOCH = Date.UTC(1899, 11, 30);
const toDate = s => new Date(EPOCH + Math.floor(s)*DAY);
const serial = (y, m, d) => Math.round((Date.UTC(y, m, d) - EPOCH)/DAY);

root.VP_EXTRA_FN = X => {
  const {ERR, isErr, num, str, bool, cmpVals, crit} = X;
  const flat = m => m.length === 1 ? m[0] : m.map(r => r[0]);
  const nums = function(A, sh){ return this.vals(A, sh); };
  function ifs(A, sh, start){ // pares (intervalo, critério) a partir de start
    const conds = []; for(let i=start;i+1<A.length;i+=2) conds.push([this.matrix(this.ev(A[i], sh)), crit(this.scalar(this.ev(A[i+1], sh)))]);
    return (r, c) => conds.every(([m, t]) => t(m[r] ? m[r][c] : undefined)); }
  function pickIfs(A, sh, start, target){ const ok = ifs.call(this, A, sh, start), m = this.matrix(this.ev(target, sh)), out = [];
    for(let r=0;r<m.length;r++) for(let c=0;c<m[0].length;c++) if(ok(r, c)){ const v = m[r][c]; if(isErr(v)) return v; if(typeof v === 'number') out.push(v); } return out; }
  const fv = (r, n, pmt, pv, ty) => r === 0 ? -(pv + pmt*n) : -(pv*Math.pow(1+r, n) + pmt*(1 + r*ty)*(Math.pow(1+r, n) - 1)/r);
  const pmtF = (r, n, pv, f, ty) => { if(r === 0) return -(pv + f)/n; const q = Math.pow(1+r, n); return -(r*(pv*q + f))/((1 + r*ty)*(q - 1)); };
  function ipmt(r, per, n, pv, f, ty){ const p = pmtF(r, n, pv, f, ty); let i;
    if(per === 1) i = ty === 1 ? 0 : -pv; else i = ty === 1 ? fv(r, per-2, p, pv, 1) - p : fv(r, per-1, p, pv, 0); return i*r; }
  const args = (N, A, defs) => { const out = []; for(let i=0;i<defs.length;i++){ const v = i < A.length && A[i].t !== 'empty' ? N(i) : defs[i]; if(v === undefined) return ERR.value; if(isErr(v)) return v; out.push(v); } return out; };
  const mean = xs => xs.reduce((a,b)=>a+b, 0)/xs.length;
  const vari = (xs, s) => { if(xs.length < (s ? 2 : 1)) return ERR.div0; const m = mean(xs); return xs.reduce((a,x)=>a+(x-m)*(x-m), 0)/(xs.length - (s ? 1 : 0)); };
  const stat = f => function(A, sh){ const xs = this.vals(A, sh); return isErr(xs) ? xs : f(xs); };
  const dpart = f => (A, sh, E, N) => { const x = N(0); return isErr(x) ? x : f(toDate(x)); };
  function lookupIdx(list, x, mode){ // mode 0 exato, -1 exato ou o menor seguinte, 1 exato ou o maior seguinte
    let best = -1;
    for(let i=0;i<list.length;i++){ const k = cmpVals(list[i], x); if(k === 0) return i;
      if(mode === -1 && k < 0 && (best < 0 || cmpVals(list[i], list[best]) > 0)) best = i;
      if(mode === 1 && k > 0 && (best < 0 || cmpVals(list[i], list[best]) < 0)) best = i; }
    return best; }
  function textFmt(v, f){ if(typeof v !== 'number') return str(v); f = String(f || '');
    const dec = (/[0#](?:[.,]([0#]+))/.exec(f) || [])[1], d = dec ? dec.length : 0;
    if(f.includes('%')) return (v*100).toFixed(d).replace('.', ',') + '%';
    return v.toLocaleString('pt-PT', {minimumFractionDigits:d, maximumFractionDigits:d}); }
  const SUBT = {1:'AVERAGE', 2:'COUNT', 3:'COUNTA', 4:'MAX', 5:'MIN', 6:'PRODUCT', 7:'STDEV', 8:'STDEVP', 9:'SUM', 10:'VAR', 11:'VARP'};

  return {
    COUNTA(A, sh){ let n = 0; for(const a of A){ const v = this.ev(a, sh);
      if(v && v.t === 'rangeval'){ for(let r=v.r1;r<=v.r2;r++) for(let c=v.c1;c<=v.c2;c++){ const x = this.value(v.sheet, r, c); if(x != null && x !== '') n++; } } else if(v != null) n++; } return n; },
    COUNTBLANK(A, sh){ const m = this.matrix(this.ev(A[0], sh)); let n = 0; for(const row of m) for(const v of row) if(v == null || v === '') n++; return n; },
    SUMIFS(A, sh){ const xs = pickIfs.call(this, A, sh, 1, A[0]); return isErr(xs) ? xs : xs.reduce((a,b)=>a+b, 0); },
    COUNTIFS(A, sh){ const m = this.matrix(this.ev(A[0], sh)), ok = ifs.call(this, A, sh, 0); let n = 0; for(let r=0;r<m.length;r++) for(let c=0;c<m[0].length;c++) if(ok(r, c)) n++; return n; },
    AVERAGEIF(A, sh, E){ const m = this.matrix(this.ev(A[0], sh)), t = crit(E(1)), s = A.length > 2 ? this.matrix(this.ev(A[2], sh)) : m, xs = [];
      for(let r=0;r<m.length;r++) for(let c=0;c<m[0].length;c++) if(t(m[r][c])){ const v = s[r] && s[r][c]; if(isErr(v)) return v; if(typeof v === 'number') xs.push(v); } return xs.length ? mean(xs) : ERR.div0; },
    AVERAGEIFS(A, sh){ const xs = pickIfs.call(this, A, sh, 1, A[0]); return isErr(xs) ? xs : xs.length ? mean(xs) : ERR.div0; },
    MAXIFS(A, sh){ const xs = pickIfs.call(this, A, sh, 1, A[0]); return isErr(xs) ? xs : xs.length ? Math.max(...xs) : 0; },
    MINIFS(A, sh){ const xs = pickIfs.call(this, A, sh, 1, A[0]); return isErr(xs) ? xs : xs.length ? Math.min(...xs) : 0; },
    HLOOKUP(A, sh, E, N){ const x = E(0), m = this.matrix(this.ev(A[1], sh)), row = N(2), approx = A.length > 3 ? bool(E(3)) : true; if(isErr(row)) return row;
      const top = m[0]; let k = -1; if(!approx) k = top.findIndex(v => cmpVals(v, x) === 0); else { for(let i=0;i<top.length;i++){ if(cmpVals(top[i], x) <= 0) k = i; else break; } }
      if(k < 0) return ERR.na; const r = m[row-1]; if(!r) return ERR.ref; const v = r[k]; return v == null ? 0 : v; },
    LOOKUP(A, sh, E){ const x = E(0), look = flat(this.matrix(this.ev(A[1], sh))), res = A.length > 2 ? flat(this.matrix(this.ev(A[2], sh))) : look; let k = -1;
      for(let i=0;i<look.length;i++){ if(look[i] == null) continue; if(cmpVals(look[i], x) <= 0) k = i; else break; } if(k < 0) return ERR.na; const v = res[k]; return v == null ? 0 : v; },
    XLOOKUP(A, sh, E, N){ const x = E(0), look = flat(this.matrix(this.ev(A[1], sh))), ret = this.matrix(this.ev(A[2], sh)), mode = A.length > 4 && A[4].t !== 'empty' ? N(4) : 0;
      const k = lookupIdx(look, x, mode); if(k < 0) return A.length > 3 && A[3].t !== 'empty' ? E(3) : ERR.na;
      const v = ret.length === 1 ? ret[0][k] : (ret[k] ? ret[k][0] : undefined); return v === undefined ? ERR.ref : (v == null ? 0 : v); },
    ISERR: (A, sh, E) => { const v = E(0); return isErr(v) && v.e !== '#N/A'; },
    ISNA: (A, sh, E) => { const v = E(0); return isErr(v) && v.e === '#N/A'; },
    ISTEXT: (A, sh, E) => typeof E(0) === 'string', ISNONTEXT: (A, sh, E) => typeof E(0) !== 'string', ISLOGICAL: (A, sh, E) => typeof E(0) === 'boolean',
    ISEVEN: (A, sh, E, N) => { const x = N(0); return isErr(x) ? x : Math.floor(Math.abs(x)) % 2 === 0; }, ISODD: (A, sh, E, N) => { const x = N(0); return isErr(x) ? x : Math.floor(Math.abs(x)) % 2 === 1; },
    N: (A, sh, E) => { const v = E(0); return typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 1 : 0) : isErr(v) ? v : 0; },
    FV: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined, undefined, 0, 0]); return isErr(a) ? a : fv(a[0], a[1], a[2], a[3], a[4]); },
    IPMT: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined, undefined, undefined, 0, 0]); return isErr(a) ? a : ipmt(a[0], a[1], a[2], a[3], a[4], a[5]); },
    PPMT: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined, undefined, undefined, 0, 0]); return isErr(a) ? a : pmtF(a[0], a[2], a[3], a[4], a[5]) - ipmt(a[0], a[1], a[2], a[3], a[4], a[5]); },
    NPER: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined, undefined, 0, 0]); if(isErr(a)) return a; const [r, p, pv, f, ty] = a;
      if(r === 0) return p === 0 ? ERR.num : -(pv + f)/p; const x = (p*(1 + r*ty) - f*r)/(pv*r + p*(1 + r*ty)); return x > 0 ? Math.log(x)/Math.log(1+r) : ERR.num; },
    RATE: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined, undefined, 0, 0, 0.1]); if(isErr(a)) return a; const [n, p, pv, f, ty] = a; let r = a[5];
      const g = x => Math.abs(x) < 1e-12 ? pv + p*n + f : pv*Math.pow(1+x, n) + p*(1 + x*ty)*(Math.pow(1+x, n) - 1)/x + f;
      for(let k=0;k<100;k++){ const v = g(r), d = (g(r + 1e-7) - v)/1e-7; if(!isFinite(v) || !d) break; const nr = r - v/d; if(Math.abs(nr - r) < 1e-12) return nr; r = nr; } return isFinite(r) && Math.abs(g(r)) < 1e-6 ? r : ERR.num; },
    XNPV(A, sh, E, N){ const r = N(0); if(isErr(r)) return r; const v = this.vals([A[1]], sh), d = this.vals([A[2]], sh); if(isErr(v)) return v; if(isErr(d)) return d; if(v.length !== d.length || !v.length) return ERR.num;
      return v.reduce((s, x, i) => s + x/Math.pow(1+r, (d[i] - d[0])/365), 0); },
    XIRR(A, sh, E, N){ const v = this.vals([A[0]], sh), d = this.vals([A[1]], sh); if(isErr(v)) return v; if(isErr(d)) return d; if(v.length !== d.length || v.length < 2) return ERR.num;
      const f = r => v.reduce((s, x, i) => s + x/Math.pow(1+r, (d[i] - d[0])/365), 0); let lo = -0.99, hi = 10, flo = f(lo); if(!(flo*f(hi) < 0)) return ERR.num;
      for(let k=0;k<200;k++){ const m = (lo+hi)/2, fm = f(m); if(flo*fm <= 0) hi = m; else { lo = m; flo = fm; } } return (lo+hi)/2; },
    SLN: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined, undefined]); return isErr(a) ? a : a[2] === 0 ? ERR.div0 : (a[0] - a[1])/a[2]; },
    SYD: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined, undefined, undefined]); if(isErr(a)) return a; const [c, s, l, p] = a; return (c - s)*(l - p + 1)*2/(l*(l + 1)); },
    DDB: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined, undefined, undefined, 2]); if(isErr(a)) return a; const [c, s, l, p, fc] = a; let book = c, dep = 0;
      for(let i=1;i<=p;i++){ dep = Math.min(book*fc/l, Math.max(0, book - s)); book -= dep; } return dep; },
    DB: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined, undefined, undefined, 12]); if(isErr(a)) return a; const [c, s, l, p, mo] = a; if(c === 0) return 0;
      const rt = Math.round((1 - Math.pow(s/c, 1/l))*1000)/1000; let acc = 0, dep = 0;
      for(let i=1;i<=p;i++){ dep = i === 1 ? c*rt*mo/12 : i === Math.floor(l) + 1 ? (c - acc)*rt*(12 - mo)/12 : (c - acc)*rt; acc += dep; } return dep; },
    EFFECT: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined]); if(isErr(a)) return a; const n = Math.floor(a[1]); return Math.pow(1 + a[0]/n, n) - 1; },
    NOMINAL: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined]); if(isErr(a)) return a; const n = Math.floor(a[1]); return n*(Math.pow(1 + a[0], 1/n) - 1); },
    YEAR: dpart(d => d.getUTCFullYear()), MONTH: dpart(d => d.getUTCMonth() + 1), DAY: dpart(d => d.getUTCDate()),
    DATE: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined, undefined]); return isErr(a) ? a : serial(a[0], a[1] - 1, a[2]); },
    EDATE: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined]); if(isErr(a)) return a; const d = toDate(a[0]); return serial(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(a[1]), d.getUTCDate()); },
    EOMONTH: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined]); if(isErr(a)) return a; const d = toDate(a[0]); return serial(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(a[1]) + 1, 0); },
    DAYS: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined]); return isErr(a) ? a : Math.floor(a[0]) - Math.floor(a[1]); },
    YEARFRAC: (A, sh, E, N) => { const a = args(N, A, [undefined, undefined, 0]); return isErr(a) ? a : Math.abs(a[1] - a[0])/(a[2] === 1 || a[2] === 3 ? 365 : 360); },
    TODAY: () => Math.floor((Date.now() - EPOCH)/DAY),
    TRUNC: (A, sh, E, N) => { const x = N(0), d = A.length > 1 ? N(1) : 0; if(isErr(x)) return x; const p = Math.pow(10, d); return Math.trunc(x*p)/p; },
    CEILING: (A, sh, E, N) => { const x = N(0), s = A.length > 1 ? N(1) : 1; if(isErr(x)) return x; return s === 0 ? 0 : Math.ceil(x/s - 1e-12)*s; },
    'CEILING.MATH': (A, sh, E, N) => { const x = N(0), s = A.length > 1 ? Math.abs(N(1)) : 1; if(isErr(x)) return x; return s === 0 ? 0 : Math.ceil(x/s - 1e-12)*s; },
    FLOOR: (A, sh, E, N) => { const x = N(0), s = A.length > 1 ? N(1) : 1; if(isErr(x)) return x; return s === 0 ? ERR.div0 : Math.floor(x/s + 1e-12)*s; },
    'FLOOR.MATH': (A, sh, E, N) => { const x = N(0), s = A.length > 1 ? Math.abs(N(1)) : 1; if(isErr(x)) return x; return s === 0 ? 0 : Math.floor(x/s + 1e-12)*s; },
    MROUND: (A, sh, E, N) => { const x = N(0), m = N(1); if(isErr(x)) return x; if(isErr(m)) return m; return m === 0 ? 0 : Math.round(x/m)*m; },
    QUOTIENT: (A, sh, E, N) => { const x = N(0), y = N(1); if(isErr(x)) return x; if(isErr(y)) return y; return y === 0 ? ERR.div0 : Math.trunc(x/y); },
    PI: () => Math.PI,
    MEDIAN: stat(xs => { if(!xs.length) return ERR.num; const s = xs.slice().sort((a,b)=>a-b), m = s.length >> 1; return s.length % 2 ? s[m] : (s[m-1] + s[m])/2; }),
    STDEV: stat(xs => { const v = vari(xs, true); return isErr(v) ? v : Math.sqrt(v); }), 'STDEV.S': stat(xs => { const v = vari(xs, true); return isErr(v) ? v : Math.sqrt(v); }),
    STDEVP: stat(xs => { const v = vari(xs, false); return isErr(v) ? v : Math.sqrt(v); }), 'STDEV.P': stat(xs => { const v = vari(xs, false); return isErr(v) ? v : Math.sqrt(v); }),
    VAR: stat(xs => vari(xs, true)), 'VAR.S': stat(xs => vari(xs, true)), VARP: stat(xs => vari(xs, false)), 'VAR.P': stat(xs => vari(xs, false)),
    LARGE(A, sh, E, N){ const xs = this.vals([A[0]], sh), k = N(1); if(isErr(xs)) return xs; if(isErr(k)) return k; const s = xs.slice().sort((a,b)=>b-a); return s[k-1] === undefined ? ERR.num : s[k-1]; },
    SMALL(A, sh, E, N){ const xs = this.vals([A[0]], sh), k = N(1); if(isErr(xs)) return xs; if(isErr(k)) return k; const s = xs.slice().sort((a,b)=>a-b); return s[k-1] === undefined ? ERR.num : s[k-1]; },
    RANK(A, sh, E, N){ const x = N(0), xs = this.vals([A[1]], sh), asc = A.length > 2 ? N(2) : 0; if(isErr(x)) return x; if(isErr(xs)) return xs; if(!xs.includes(x)) return ERR.na; return xs.filter(v => asc ? v < x : v > x).length + 1; },
    'RANK.EQ'(A, sh, E, N){ return this.call({fn:'RANK', args:A}, sh); },
    AVERAGEA(A, sh){ const xs = this.vals(A, sh, {all:true}); if(isErr(xs)) return xs; const v = xs.map(x => typeof x === 'number' ? x : x === true ? 1 : 0); return v.length ? mean(v) : ERR.div0; },
    SUBTOTAL(A, sh, E, N){ const k = N(0); if(isErr(k)) return k; const f = SUBT[Math.floor(k) % 100]; return f ? this.call({fn:f, args:A.slice(1)}, sh) : ERR.value; },
    XOR(A, sh){ const xs = this.vals(A, sh, {all:true}); if(isErr(xs)) return xs; let n = 0; for(const x of xs){ const b = bool(x); if(isErr(b)) return b; if(b) n++; } return n % 2 === 1; },
    LEFT: (A, sh, E, N) => str(E(0)).slice(0, A.length > 1 ? N(1) : 1),
    RIGHT: (A, sh, E, N) => { const s = str(E(0)), n = A.length > 1 ? N(1) : 1; return n <= 0 ? '' : s.slice(-n); },
    MID: (A, sh, E, N) => { const s = str(E(0)), a = N(1), n = N(2); return s.substr(a - 1, n); },
    LEN: (A, sh, E) => str(E(0)).length, UPPER: (A, sh, E) => str(E(0)).toUpperCase(), LOWER: (A, sh, E) => str(E(0)).toLowerCase(),
    TRIM: (A, sh, E) => str(E(0)).trim().replace(/\s+/g, ' '),
    VALUE: (A, sh, E) => { const v = E(0); if(typeof v === 'number') return v; const x = Number(String(v).replace(/\s/g, '').replace(',', '.')); return isNaN(x) ? ERR.value : x; },
    TEXT: (A, sh, E) => textFmt(E(0), E(1)),
    CONCAT(A, sh){ const xs = this.vals(A, sh, {all:true}); return isErr(xs) ? xs : xs.map(str).join(''); },
    TEXTJOIN(A, sh, E){ const d = str(E(0)), skip = bool(E(1)), xs = this.vals(A.slice(2), sh, {all:true}); if(isErr(xs)) return xs; return xs.filter(x => !(skip && (x == null || x === ''))).map(str).join(d); },
    EXACT: (A, sh, E) => str(E(0)) === str(E(1)),
    FIND: (A, sh, E, N) => { const i = str(E(1)).indexOf(str(E(0)), (A.length > 2 ? N(2) : 1) - 1); return i < 0 ? ERR.value : i + 1; },
    SEARCH: (A, sh, E, N) => { const i = str(E(1)).toLowerCase().indexOf(str(E(0)).toLowerCase(), (A.length > 2 ? N(2) : 1) - 1); return i < 0 ? ERR.value : i + 1; },
    SUBSTITUTE: (A, sh, E) => str(E(0)).split(str(E(1))).join(str(E(2))),
    REPT: (A, sh, E, N) => str(E(0)).repeat(Math.max(0, Math.floor(N(1))))
  };
};

root.VP_EXTRA_LAZY = X => {
  const {ERR, isErr, num, str, bool, cmpVals} = X;
  const N = (b, a, sh) => num(b.scalar(b.ev(a, sh)));
  return {
    IFNA(A, sh){ const v = this.scalar(this.ev(A[0], sh)); return isErr(v) && v.e === '#N/A' ? this.scalar(this.ev(A[1], sh)) : v; },
    IFS(A, sh){ for(let i=0;i+1<A.length;i+=2){ const c = bool(this.scalar(this.ev(A[i], sh))); if(isErr(c)) return c; if(c) return this.scalar(this.ev(A[i+1], sh)); } return ERR.na; },
    SWITCH(A, sh){ const x = this.scalar(this.ev(A[0], sh)); let i = 1; for(; i+1<A.length; i+=2) if(cmpVals(x, this.scalar(this.ev(A[i], sh))) === 0) return this.scalar(this.ev(A[i+1], sh)); return i < A.length ? this.scalar(this.ev(A[i], sh)) : ERR.na; },
    OFFSET(A, sh){ const b = this.refOf(A[0], sh); if(!b) return ERR.ref; const dr = N(this, A[1], sh), dc = N(this, A[2], sh); if(isErr(dr)) return dr; if(isErr(dc)) return dc;
      const h = A.length > 3 && A[3].t !== 'empty' ? N(this, A[3], sh) : b.r2 - b.r1 + 1, w = A.length > 4 && A[4].t !== 'empty' ? N(this, A[4], sh) : b.c2 - b.c1 + 1; if(isErr(h)) return h; if(isErr(w)) return w;
      const r1 = b.r1 + Math.trunc(dr), c1 = b.c1 + Math.trunc(dc); if(r1 < 1 || c1 < 1 || h < 1 || w < 1) return ERR.ref;
      return {t:'rangeval', sheet:b.sheet, r1, c1, r2:r1 + Math.trunc(h) - 1, c2:c1 + Math.trunc(w) - 1}; },
    INDIRECT(A, sh){ const t = str(this.scalar(this.ev(A[0], sh))); try { const n = root.FX.parse(t, sh); if(n.t === 'ref' || n.t === 'range') return this.ev(n, sh); } catch(e){} return ERR.ref; },
    ROW(A, sh){ if(!A.length || A[0].t === 'empty'){ const c = this.cur[this.cur.length - 1]; return c ? c.r : ERR.value; } const b = this.refOf(A[0], sh); return b ? b.r1 : ERR.value; },
    COLUMN(A, sh){ if(!A.length || A[0].t === 'empty'){ const c = this.cur[this.cur.length - 1]; return c ? c.c : ERR.value; } const b = this.refOf(A[0], sh); return b ? b.c1 : ERR.value; },
    ROWS(A, sh){ const b = this.refOf(A[0], sh); return b ? b.r2 - b.r1 + 1 : 1; },
    COLUMNS(A, sh){ const b = this.refOf(A[0], sh); return b ? b.c2 - b.c1 + 1 : 1; }
  };
};
})(typeof window !== 'undefined' ? window : globalThis);
