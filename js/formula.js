/* Viabilidade de Projetos \u2014 motor de f\u00F3rmulas (subconjunto do Excel, sem depend\u00EAncias). */
(function(root){
'use strict';
class XErr { constructor(e){ this.e = e; } toString(){ return this.e; } }
const ERR = { div0:new XErr('#DIV/0!'), value:new XErr('#VALUE!'), ref:new XErr('#REF!'), name:new XErr('#NAME?'), na:new XErr('#N/A'), num:new XErr('#NUM!'), cycle:new XErr('#CICLO!') };
const isErr = v => v instanceof XErr;

/* ---------- endere\u00E7os ---------- */
function colToNum(s){ let n = 0; for(const ch of s.toUpperCase()) n = n*26 + (ch.charCodeAt(0) - 64); return n; }
function numToCol(n){ let s = ''; while(n > 0){ const m = (n-1) % 26; s = String.fromCharCode(65+m) + s; n = Math.floor((n-1)/26); } return s; }
function parseA1(a){ const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(a); return m ? {c:colToNum(m[1]), r:+m[2]} : null; }
const addr = (r, c) => numToCol(c) + r;

/* ---------- tokenizador ---------- */
const RE_REF = /^(?:(?:'((?:[^']|'')+)'|([A-Za-z_\u00C0-\u024F][\w.\u00C0-\u024F]*))!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?/;
function tokenize(src){
  const t = []; let i = 0; const s = src.replace(/_xlfn\.|_xlws\./g, '');
  while(i < s.length){
    const ch = s[i], rest = s.slice(i);
    if(/\s/.test(ch)){ i++; continue; }
    if(ch === '"'){ let j = i+1, out = ''; while(j < s.length){ if(s[j] === '"'){ if(s[j+1] === '"'){ out += '"'; j += 2; continue; } break; } out += s[j++]; } t.push({k:'str', v:out}); i = j+1; continue; }
    if(ch === '#'){ const m = /^#(DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|NULL!)/.exec(rest); if(m){ t.push({k:'err', v:m[0]}); i += m[0].length; continue; } }
    // colunas e linhas inteiras: A:A, $B:$D, Folha!3:3
    let m = /^(?:(?:'((?:[^']|'')+)'|([A-Za-z_\u00C0-\u024F][\w.\u00C0-\u024F]*))!)?\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![\w(])/.exec(rest);
    if(m){ t.push({k:'ref', sheet: m[1] ? m[1].replace(/''/g,"'") : (m[2] || null), a:{c:colToNum(m[3]), r:1, ac:true, ar:true}, b:{c:colToNum(m[4]), r:1048576, ac:true, ar:true}}); i += m[0].length; continue; }
    m = /^(?:(?:'((?:[^']|'')+)'|([A-Za-z_\u00C0-\u024F][\w.\u00C0-\u024F]*))!)?\$?(\d+):\$?(\d+)(?![\w(.])/.exec(rest);
    if(m){ t.push({k:'ref', sheet: m[1] ? m[1].replace(/''/g,"'") : (m[2] || null), a:{c:1, r:+m[3], ac:true, ar:true}, b:{c:16384, r:+m[4], ac:true, ar:true}}); i += m[0].length; continue; }
    m = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(rest);
    if(m && !/^[A-Za-z]/.test(rest.slice(m[0].length))){ t.push({k:'num', v:parseFloat(m[0])}); i += m[0].length; continue; }
    m = RE_REF.exec(rest);
    if(m && !/^[\w(]/.test(rest.slice(m[0].length))){
      t.push({k:'ref', sheet: m[1] ? m[1].replace(/''/g,"'") : (m[2] || null),
        a:{c:colToNum(m[4]), r:+m[6], ac:!!m[3], ar:!!m[5]},
        b: m[8] ? {c:colToNum(m[8]), r:+m[10], ac:!!m[7], ar:!!m[9]} : null});
      i += m[0].length; continue; }
    m = /^[A-Za-z_\\\u00C0-\u024F][\w.\u00C0-\u024F]*/.exec(rest);
    if(m){ const w = m[0]; i += w.length;
      if(s[i] === '(') t.push({k:'fn', v:w.toUpperCase()});
      else if(/^(TRUE|FALSE)$/i.test(w)) t.push({k:'bool', v:w.toUpperCase() === 'TRUE'});
      else t.push({k:'name', v:w});
      continue; }
    const two = s.slice(i, i+2);
    if(['<=','>=','<>'].includes(two)){ t.push({k:'op', v:two}); i += 2; continue; }
    if('+-*/^&=<>%(),;:'.includes(ch)){ t.push({k:'op', v: ch === ';' ? ',' : ch}); i++; continue; }
    throw new Error('Car\u00E1cter inesperado na f\u00F3rmula: ' + ch);
  }
  return t;
}

/* ---------- parser (preced\u00EAncia do Excel) ---------- */
function parse(src, ctxSheet, dr, dc){
  dr = dr || 0; dc = dc || 0;
  const t = tokenize(src); let p = 0;
  const peek = () => t[p], next = () => t[p++], isOp = v => t[p] && t[p].k === 'op' && t[p].v === v;
  const shift = (a) => ({r: a.ar ? a.r : a.r + dr, c: a.ac ? a.c : a.c + dc});
  function primary(){
    const k = next(); if(!k) throw new Error('F\u00F3rmula incompleta');
    if(k.k === 'num') return {t:'num', v:k.v};
    if(k.k === 'str') return {t:'str', v:k.v};
    if(k.k === 'bool') return {t:'bool', v:k.v};
    if(k.k === 'err') return {t:'err', v:k.v};
    if(k.k === 'ref'){ const sh = k.sheet || ctxSheet, a = shift(k.a);
      if(k.b){ const b = shift(k.b); return {t:'range', sheet:sh, r1:Math.min(a.r,b.r), c1:Math.min(a.c,b.c), r2:Math.max(a.r,b.r), c2:Math.max(a.c,b.c)}; }
      return {t:'ref', sheet:sh, r:a.r, c:a.c}; }
    if(k.k === 'name') return {t:'name', v:k.v};
    if(k.k === 'fn'){ next(); const args = [];
      if(!isOp(')')){ while(true){ if(isOp(',') ){ args.push({t:'empty'}); next(); continue; } args.push(cmp()); if(isOp(',')){ next(); if(isOp(')')) { args.push({t:'empty'}); } continue; } break; } }
      if(!isOp(')')) throw new Error('Falta ")" em ' + k.v); next(); return {t:'call', fn:k.v, args}; }
    if(k.k === 'op' && k.v === '('){ const e = cmp(); if(!isOp(')')) throw new Error('Falta ")"'); next(); return e; }
    if(k.k === 'op' && (k.v === '-' || k.v === '+')){ const e = unary(); return k.v === '-' ? {t:'neg', a:e} : e; }
    throw new Error('S\u00EDmbolo inesperado: ' + (k.v || k.k));
  }
  function postfix(){ let e = primary(); while(isOp('%')){ next(); e = {t:'pct', a:e}; } return e; }
  function unary(){ if(isOp('-')){ next(); return {t:'neg', a:unary()}; } if(isOp('+')){ next(); return unary(); } return postfix(); }
  function pow(){ let e = unary(); while(isOp('^')){ next(); e = {t:'bin', op:'^', a:e, b:unary()}; } return e; }
  function mul(){ let e = pow(); while(isOp('*') || isOp('/')){ const op = next().v; e = {t:'bin', op, a:e, b:pow()}; } return e; }
  function add(){ let e = mul(); while(isOp('+') || isOp('-')){ const op = next().v; e = {t:'bin', op, a:e, b:mul()}; } return e; }
  function cat(){ let e = add(); while(isOp('&')){ next(); e = {t:'bin', op:'&', a:e, b:add()}; } return e; }
  function cmp(){ let e = cat(); while(t[p] && t[p].k === 'op' && ['=','<>','<','>','<=','>='].includes(t[p].v)){ const op = next().v; e = {t:'bin', op, a:e, b:cat()}; } return e; }
  const ast = cmp(); if(p < t.length) throw new Error('Sobra texto na f\u00F3rmula'); return ast;
}

/* ---------- coer\u00E7\u00E3o ---------- */
function num(v){ if(typeof v === 'number') return v; if(v == null || v === '') return 0; if(typeof v === 'boolean') return v ? 1 : 0; if(isErr(v)) return v;
  if(typeof v === 'string'){ const x = Number(v.replace(',', '.')); return isNaN(x) ? ERR.value : x; } return ERR.value; }
function str(v){ if(v == null) return ''; if(typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; return String(v); }
function bool(v){ if(typeof v === 'boolean') return v; if(typeof v === 'number') return v !== 0; if(v == null || v === '') return false; if(typeof v === 'string'){ if(/^true$/i.test(v)) return true; if(/^false$/i.test(v)) return false; } return ERR.value; }
function cmpVals(a, b){ if(a == null) a = typeof b === 'string' ? '' : 0; if(b == null) b = typeof a === 'string' ? '' : 0;
  if(typeof a === typeof b){ if(typeof a === 'string'){ a = a.toLowerCase(); b = b.toLowerCase(); } return a < b ? -1 : a > b ? 1 : 0; }
  const rank = v => typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2; return rank(a) - rank(b); }

root.FX = {XErr, ERR, isErr, colToNum, numToCol, parseA1, addr, tokenize, parse, num, str, bool, cmpVals};
})(typeof window !== 'undefined' ? window : globalThis);
