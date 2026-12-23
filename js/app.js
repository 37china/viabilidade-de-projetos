/* Viabilidade de Projetos — interface. Tudo o que aparece vem do Excel importado.
   Ecrã principal: VAL | TIR no topo, o modelo ao meio, as barras em baixo; separadores fixos no fundo. */
(function(){
'use strict';
const $ = id => document.getElementById(id);
const {isErr, parse, addr} = FX;
const REDUCED = window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches;
let SRC = null, M = null, BOOK = null, FILE = '', TEVAL = 0.5, LAST = null;
const S = {metric:'p', view:'sup', tab:'modelo', grp:'*', focus:null, ax:{x:null, y:null}, tor:0.1, prob:[], cam:{yaw:-0.75, pitch:0.5}, anim:null, ser:0, serAcc:false, trace:[], verif:null};
let C = {}; // caches: só se recalcula o que mudou

/* ---------- formatação ---------- */
const nf = (x, d) => (typeof x === 'number' && isFinite(x) ? x : NaN).toLocaleString('pt-PT', {minimumFractionDigits:d, maximumFractionDigits:d});
const nfg = (x, d) => (typeof x === 'number' && isFinite(x) ? x : NaN).toLocaleString('pt-PT', {minimumFractionDigits:d, maximumFractionDigits:d, useGrouping:'always'});
const show = v => v == null ? '—' : isErr(v) ? v.e : typeof v === 'boolean' ? (v ? 'Sim' : 'Não') : typeof v === 'number' ? (isFinite(v) ? nf(v, Math.abs(v) < 1 ? 4 : 2) : '—') : String(v);
const meur = x => typeof x === 'number' && isFinite(x) ? (x = Math.abs(x) < 0.005 ? 0 : x, Math.abs(x) >= 1e6 ? nf(x/1e6, 2) + ' M€' : nfg(x, 2) + ' €') : show(x);
const pct = (x, d) => typeof x === 'number' && isFinite(x) ? nf(x*100, d == null ? 2 : d) + '%' : '—';
const pp = x => isFinite(x) ? (x >= 0 ? '+' : '') + nf(x*100, 2) + ' p.p.' : '—';
const decOf = s => s >= 1 ? 0 : Math.min(4, Math.max(0, Math.ceil(-Math.log10(s) - 1e-9)));
function fmtP(p, v){
  if(p.opts){ const o = p.opts.find(o => o.v === v); return o ? o.label : nf(v, 0); }
  const u = (p.unid || '').trim(), sg = p.signed && v > 1e-12 ? '+' : '';
  if(u === '%') return sg + nf(v*100, decOf((p.step || .01)*100)) + '%';
  if(u === 'p.p.') return sg + nf(v*100, 2) + ' p.p.';
  if(u === '€') return nfg(v, Math.abs(v) >= 1000 ? 0 : 2) + ' €';
  return sg + nf(v, decOf(p.step || 1)) + (u ? ' ' + u : '');
}
function fmtR(r, v){ if(isErr(v)) return v.e; if(typeof v === 'string') return v;
  switch(r.fmt){ case 'eur': return meur(v); case 'pct': return pct(v); case 'anos': return typeof v === 'number' && isFinite(v) ? nf(v, 2) + ' anos' : '—'; case 'bool': return v ? 'Sim' : 'Não'; default: return show(v); } }
const css = v => getComputedStyle(document.documentElement).getPropertyValue(v).trim();
function rgba(hex, a){ hex = hex.replace('#',''); if(hex.length === 3) hex = hex.split('').map(c=>c+c).join(''); const n = parseInt(hex,16); return 'rgba('+(n>>16&255)+','+(n>>8&255)+','+(n&255)+','+a+')'; }
const esc = s => String(s).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const clamp = (x, a, b) => Math.max(a, Math.min(b, x));
const short = (s, n) => s.length > n ? s.slice(0, n-1) + '…' : s;

/* ---------- acesso ao modelo ---------- */
const pv = p => BOOK.value(p.cell.sheet, p.cell.r, p.cell.c);
const setV = (p, v) => BOOK.input(p.cell.sheet, p.cell.r, p.cell.c, v);
const rv = r => r ? BOOK.value(r.cell.sheet, r.cell.r, r.cell.c) : null;
const P = id => M.params.find(p => p.id === id);
const nval = v => typeof v === 'number' ? v : NaN;
function withOv(ov, fn){ const old = []; for(const id in ov){ const p = P(id); old.push([p, pv(p)]); setV(p, ov[id]); }
  const out = fn(); for(let i = old.length-1; i >= 0; i--) setV(old[i][0], old[i][1]); return out; }
// uma avaliação dá VAL, TIR e taxa ao mesmo tempo (as células intermédias são partilhadas)
const ev = ov => withOv(ov || {}, () => ({v: nval(rv(M.principal)), t: M.tir ? nval(rv(M.tir)) : NaN, k: M.taxa ? nval(rv(M.taxa)) : 0}));
const TCL = [-0.15, 0.30];
const zOf = (e, m) => m === 'p' ? e.v : (isFinite(e.t - e.k) ? clamp(e.t - e.k, TCL[0], TCL[1]) : TCL[0]);
const sliders = () => M.params.filter(p => !p.fixo && !p.opts);
const snap = (p, x) => clamp(Math.round((x - p.min)/p.step)*p.step + p.min, p.min, p.max);
const keyEx = ids => M.params.map(p => ids.includes(p.id) ? '' : pv(p)).join('|');
const mName = m => m === 'p' ? M.principal.nome : M.tir.nome;

/* zonas de cada barra: amostras do critério ao longo do intervalo, com os outros parâmetros fixos */
function ZN(){ return clamp(Math.floor(300/(TEVAL*Math.max(1, sliders().length))), 6, 24); }
function zoneOf(p){
  const key = keyEx([p.id]), c = C['z:'+p.id]; if(c && c.key === key) return c;
  const n = ZN(), xs = [], es = [];
  for(let i=0;i<=n;i++){ let x = p.min + (p.max-p.min)*i/n; if(p === M.horizonte) x = snap(p, x); xs.push(x); es.push(ev({[p.id]:x})); }
  return C['z:'+p.id] = {key, xs, es};
}
function critical(p){
  const key = keyEx([p.id]), c = C['c:'+p.id]; if(c && c.key === key) return c.v;
  const z = zoneOf(p); let i = -1; for(let k=0;k<z.xs.length-1;k++) if((z.es[k].v < 0) !== (z.es[k+1].v < 0) && isFinite(z.es[k].v) && isFinite(z.es[k+1].v)){ i = k; break; }
  let out = null;
  if(i >= 0){
    if(p === M.horizonte){ let prev = null; for(let n = z.xs[i]; n <= z.xs[i+1] + 1e-9; n += p.step){ const v = ev({[p.id]:n}).v; if(prev && (prev.v < 0) !== (v < 0)){ out = v >= 0 ? n : prev.n; break; } prev = {n, v}; } }
    else { // regula falsi (Illinois): poucas avaliações num modelo quase linear, sem perder o enquadramento da bissecção
      let a = z.xs[i], b = z.xs[i+1], fa = z.es[i].v, fb = z.es[i+1].v, side = 0; const tol = Math.max(0.5, Math.abs(ev().v)*1e-9);
      for(let k=0;k<30;k++){ const m = fb !== fa ? b - fb*(b - a)/(fb - fa) : (a + b)/2, fm = ev({[p.id]:m}).v; out = m;
        if(!isFinite(fm) || Math.abs(fm) <= tol || Math.abs(b - a) <= Math.abs(p.step)*1e-4) break;
        if(fa*fm < 0){ b = m; fb = fm; if(side === -1) fa /= 2; side = -1; } else { a = m; fa = fm; if(side === 1) fb /= 2; side = 1; } } }
  }
  let far = false;
  if(out == null && p !== M.horizonte && z.es.length > 1){
    const f = x => ev({[p.id]:x}).v, tol = Math.max(0.5, Math.abs(ev().v)*1e-7), b0 = pv(p), lim = Math.abs(b0) + (p.dShock ? 10*p.dShock : 50*(p.max - p.min)); // choques: até 10 choques típicos (±100%, ±5 p.p., ±150 dias)
    let x0 = z.xs[0], f0 = z.es[0].v, x1 = z.xs[z.xs.length-1], f1 = z.es[z.es.length-1].v;
    for(let k=0;k<12 && isFinite(f0) && isFinite(f1) && f1 !== f0;k++){
      const x2 = x1 - f1*(x1 - x0)/(f1 - f0); if(!isFinite(x2) || Math.abs(x2) > lim || (b0 > 0 && x2 < 0) || (b0 < 0 && x2 > 0) || ((p.unid || '').trim() === '%' && b0 >= 0 && x2 > 1)) break;
      const f2 = f(x2); if(!isFinite(f2)) break; if(Math.abs(f2) <= tol){ out = x2; far = true; break; } x0 = x1; f0 = f1; x1 = x2; f1 = f2; }
  }
  C['c:'+p.id] = {key, v:out, far}; return out;
}
const critFar = p => { const c = C['c:'+p.id]; return !!(c && c.far); };

// estimativa rápida para as barras (interpolação entre amostras); o valor exato vem de critical()
function critApprox(p, z){ for(let k=0;k<z.xs.length-1;k++){ const a = z.es[k].v, b = z.es[k+1].v; if(isFinite(a) && isFinite(b) && (a < 0) !== (b < 0)){ const x = z.xs[k] + (z.xs[k+1]-z.xs[k])*a/(a-b); return p === M.horizonte ? snap(p, Math.ceil((x - p.min)/p.step)*p.step + p.min) : x; } } return null; }

/* ---------- importação ---------- */
async function load(file, opt){
  opt = opt || {}; $('err').hidden = true; busy('A ler o ficheiro…');
  try {
    const buf = await file.arrayBuffer(); await pause();
    const src = await VP.readXlsx(buf); LAST = file;
    SRC = src; BOOK = src.book; FILE = file.name.replace(/\.(xlsx|xlsm)$/i, ''); C = {};
    // verificação: recalcular tudo e comparar com o que o Excel guardou
    busy('A recalcular as fórmulas…'); await pause();
    let n = 0; const bad = [];
    for(const [name, s] of BOOK.sheets) for(const [k, cell] of s.cells){ if(cell.text == null) continue; n++; const r = Math.floor(k/16384), c = k % 16384;
      const v = BOOK.value(name, r, c), w = cell.cached;
      const ok = typeof w === 'number' ? (typeof v === 'number' && Math.abs(v - w) <= Math.max(0.01, 1e-7*Math.abs(w))) : w == null ? true : (isErr(w) ? isErr(v) && v.e === w.e : String(v) === String(w));
      if(!ok) bad.push({sheet:name, r, c, f:cell.text, v, w}); }
    const unk = new Set(); for(const [, why] of BOOK.frozen){ const m = /suportada: (.*)$/.exec(why); if(m) m[1].split(', ').forEach(f => unk.add(f)); }
    S.verif = {n, bad, unk:[...unk], frozen:BOOK.frozen.size, cycles:BOOK.cycles.size};
    let m = null;
    if(!opt.auto){ try { m = VP.readContract(BOOK); } catch(e){ if(!/Não encontrei a folha/.test(e.message)) throw e; } }
    if(m) m.hasContract = true;
    else if(!opt.auto && VP.readRisco && (m = VP.readRisco(BOOK))){
      busy('A confirmar os choques da folha Risco…'); await pause(); m.hasContract = false;
      const pc = m.principal.cell, dead = VP.checkWiring(BOOK, m, () => BOOK.value(pc.sheet, pc.r, pc.c));
      m.params.forEach(p => { if(p.onlyKpi) p.fonte = 'Não mexe no ' + m.principal.nome + ' (a Ku), só nos indicadores com dívida (VAL ao WACC e do investidor). ' + p.fonte; });
      if(dead.length === m.params.filter(p => !p.opts).length){ dead.forEach(p => p.fixo = true); m.scen = null;
        m.warn.unshift('Neste ficheiro a folha Risco não está ligada ao modelo: nenhum choque mexe no VAL. Nenhuma fórmula do modelo usa as células «Choque efetivo». As barras dos choques e os cenários ficam desligados.'); m.riscoDead = true; }
      else if(dead.length){ dead.forEach(p => p.fixo = true); m.warn.push('Choques sem efeito neste ficheiro (ficam sem barra): ' + dead.map(p => p.nome).join(', ') + '.'); }
      const ext = [...BOOK.frozen.values()].filter(w => /outro ficheiro/.test(w)).length; if(ext) m.warn.push(ext + ' célula' + (ext > 1 ? 's ligam' : ' liga') + ' a outro ficheiro Excel: a app usa o último valor guardado.');
    }
    else { const an = await VP.autoAnalyze(BOOK, {onProgress: (t) => busy(t)}); m = VP.autoBuild(BOOK, an); m.hasContract = hasContract(BOOK); }
    setup(m);
  } catch(e){ console.error(e); busy(null); $('err').textContent = 'Não consegui ler o ficheiro: ' + e.message; $('err').hidden = false; $('empty').hidden = false; $('appv').hidden = true; }
}
const hasContract = b => !!((b.findSheet('Parametros') || b.findSheet('Parâmetros')) && b.findSheet('Resultados'));
const pause = () => new Promise(r => setTimeout(r, 0));
function busy(t){ const b = $('busy'); if(!b) return; b.hidden = !t; if(t) b.textContent = t; }
function setup(m){
  M = m; C = {}; busy(null);
  M.params.forEach(p => p.base = pv(p)); M.base0 = null;
  const sp = sliders()[0], t0 = performance.now(); for(let i=0;i<10;i++) ev(sp ? {[sp.id]: sp.base + (i%2 ? sp.step : 0)} : {}); TEVAL = Math.max(0.05, (performance.now() - t0)/10);
  const sl = sliders(), nh = sl.filter(p => p !== M.horizonte);
  S.focus = (nh[0] || sl[0] || {}).id; S.ax.x = S.focus; S.ax.y = (nh[1] || sl.find(p => p.id !== S.focus) || {}).id;
  S.prob = M.scen ? M.scen.prob.map(x => Math.round(x*100)) : []; S.trace = [M.principal.cell]; S.ser = 0; S.grp = '*';
  if(!M.tir) S.metric = 'p';
  { const w = $('hlW'); if(w){ w.hidden = !M.riscoDead; if(M.riscoDead) w.innerHTML = '<b>A folha Risco deste ficheiro não está ligada ao modelo.</b>Nenhuma fórmula usa as células «Choque efetivo», por isso os choques e os cenários ficam desligados. Se houver uma versão do modelo com a folha Risco ligada, abre essa.'; } }
  $('empty').hidden = true; $('appv').hidden = false; $('fname').textContent = FILE + (M.auto ? ' · automático' : '');
  buildMetric(); buildParams(); buildAxes(); buildScen(); buildSeries(); buildTraceSel(); buildAuto(); measure(); $('seek').hidden = true; $('seekMsg').hidden = true;
  $('viewSel').querySelector('[data-v="tempo"]').hidden = !M.horizonte;
  $('viewSel').querySelector('[data-v="sup"]').hidden = $('viewSel').querySelector('[data-v="mapa"]').hidden = sl.length < 2;
  if(sl.length < 2 && (S.view === 'sup' || S.view === 'mapa')) S.view = 'perfil';
  $('tabbar').querySelector('[data-t="cen"]').hidden = !M.scen;
  M.base0 = ev();
  setTab(location.hash.slice(1) || 'modelo');
}

/* ---------- simulador automático: escolher o critério e os pressupostos ---------- */
function buildAuto(){
  const box = $('autoCfg'); if(!box) return;
  if(!M.auto){ box.innerHTML = '<p class="legend" style="margin:0 0 10px">O simulador segue as folhas Parametros e Resultados deste ficheiro.</p><div class="btns"><button class="btn" id="goAuto">Criar o simulador automaticamente</button></div><p class="legend">Ignora essas folhas e deteta sozinho o VAL, a TIR e os pressupostos.</p>';
    $('goAuto').onclick = () => load(LAST, {auto:true}); return; }
  const an = M.auto, on = new Set(M.params.map(p => p.auto)), V0 = an.info.V0;
  let h = '<label class="legend" for="autoPrin">Critério principal</label><select id="autoPrin" class="sel">' + an.vals.map(x => '<option value="'+esc(x.key)+'"'+(x.key === an.principal.key ? ' selected' : '')+'>'+esc(short(x.lbl, 50))+' · '+esc(x.sheet+'!'+addr(+x.key.split('\u0001')[1], +x.key.split('\u0001')[2]))+' · '+esc(meur(BOOK.value(x.sheet, +x.key.split('\u0001')[1], +x.key.split('\u0001')[2])))+'</option>').join('') + '</select>';
  h += '<p class="legend">Os pressupostos estão ordenados pelo efeito de +10% no ' + esc(M.principal.nome) + '. Marca os que queres com barra.</p><div class="tblwrap" style="max-height:420px;overflow:auto"><table id="autoTbl"><tr><th></th><th style="text-align:left">Pressuposto</th><th>Célula</th><th>Valor</th><th>+10% →</th></tr>';
  an.inputs.forEach((c, i) => { const cell = c.group ? c.members[0] : c.cell, ref = cell.sheet + '!' + addr(cell.r, cell.c) + (c.group ? ' (+' + (c.members.length - 1) + ')' : '');
    h += '<tr'+(i >= 40 ? ' class="more" hidden' : '')+'><td><input type="checkbox" data-k="'+esc(c.key)+'"'+(on.has(c.key) ? ' checked' : '')+'></td><td class="l">'+esc(short(c.lbl + (c.group ? ' (todos os períodos)' : ''), 60))+'</td><td>'+esc(ref)+'</td><td>'+esc(c.group ? '—' : c.nf === 'pct' ? pct(c.base) : show(c.base))+'</td><td class="'+(c.imp >= 0 ? 'pos' : 'neg')+'">'+esc((c.imp >= 0 ? '+' : '') + meur(c.imp))+'</td></tr>'; });
  h += '</table></div>' + (an.inputs.length > 40 ? '<p class="legend"><button class="btn" id="autoMore">Mostrar os ' + an.inputs.length + '</button></p>' : '');
  h += '<div class="btns"><button class="btn" id="autoApply">Aplicar</button><button class="btn" id="autoTop">Os 12 com mais impacto</button>' + (M.hasContract ? '<button class="btn" id="goContract">Usar as folhas Parametros e Resultados</button>' : '') + '</div>';
  const I = an.info; h += '<p class="legend">' + I.total + ' valores escritos à mão alimentam o ' + esc(M.principal.nome) + '; ' + an.inputs.length + ' mexem nele. ' + (I.zeros ? I.zeros + ' zeros e ' : '') + (I.times ? I.times + ' anos/períodos ' : '') + 'ficaram de fora.</p>';
  box.innerHTML = h;
  if($('autoMore')) $('autoMore').onclick = () => { box.querySelectorAll('tr.more').forEach(r => r.hidden = false); $('autoMore').remove(); };
  $('autoTop').onclick = () => { const top = new Set(an.inputs.slice(0, 12).map(c => c.key)); box.querySelectorAll('input[data-k]').forEach(x => x.checked = top.has(x.dataset.k)); };
  $('autoApply').onclick = () => rebuildAuto($('autoPrin').value, [...box.querySelectorAll('input[data-k]:checked')].map(x => x.dataset.k));
  if($('goContract')) $('goContract').onclick = () => load(LAST);
}
async function rebuildAuto(prin, keys){
  stopAnim(); M.params.forEach(p => setV(p, p.file)); let an = M.auto;
  if(prin !== an.principal.key){ VP.autoReset(BOOK, an); $('autoCfg').innerHTML = '<p class="legend" id="busy2">A medir o impacto no novo critério…</p>'; await pause(); an = await VP.autoAnalyze(BOOK, {principal:prin, onProgress: t => { const b = $('busy2'); if(b) b.textContent = t; }}); keys = null; }
  if(keys && !keys.length) keys = null;
  const m = VP.autoBuild(BOOK, an, keys); m.hasContract = M.hasContract; setup(m); go('modelo');
}
function collectFns(n, set){ if(!n || typeof n !== 'object') return; if(n.t === 'call') set.add(n.fn); for(const k of ['a','b']) if(n[k]) collectFns(n[k], set); if(n.args) n.args.forEach(a => collectFns(a, set)); }
['file','file2'].forEach(id => $(id).addEventListener('change', e => { if(e.target.files[0]) load(e.target.files[0]); e.target.value = ''; }));
const drop = $('drop');
['dragenter','dragover'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave','drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', e => { const f = e.dataTransfer.files[0]; if(f) load(f); });
$('fnlist').textContent = VP.FUNCOES.slice().sort().join('\n');
$('demoLav').addEventListener('click', async () => { const b = $('demoLav'); b.disabled = true;
  try { let u; if(window.VP_DEMO_B64){ const bin = atob(window.VP_DEMO_B64); u = new Uint8Array(bin.length); for(let i=0;i<bin.length;i++) u[i] = bin.charCodeAt(i); }
    else { const r = await fetch('exemplos/Lavandaria_HO_III.xlsx'); if(!r.ok) throw new Error('HTTP ' + r.status); u = new Uint8Array(await r.arrayBuffer()); }
    await load(new File([u], 'Lavandaria_HO_III.xlsx')); }
  catch(e){ $('err').hidden = false; $('err').textContent = 'Não consegui abrir o exemplo (' + e.message + ').'; }
  finally { b.disabled = false; } });
$('export').addEventListener('click', async () => {
  const changes = []; M.params.filter(p => pv(p) !== p.file).forEach(p => { if(p.members) p.members.forEach(m => changes.push({sheet:m.sheet, r:m.r, c:m.c, v:m.base*(1 + pv(p))})); else changes.push({sheet:p.cell.sheet, r:p.cell.r, c:p.cell.c, v:pv(p)}); });
  const blob = await VP.writeXlsx(SRC, changes, (s, r, c) => BOOK.value(s, r, c)), name = FILE + ' (valores da app).xlsx';
  // dentro do Claude a transferência passa pela confirmação do próprio Claude; fora dele, ligação normal
  const dl = window.claude && window.claude.use ? await window.claude.use('downloads').catch(() => null) : null;
  if(dl){ try { await dl.save({filename:name, data:blob}); } catch(e){ if(e && e.code !== 'declined') $('exportNote').textContent = 'Não foi possível transferir aqui (' + (e.code || e.message) + ').'; return; } }
  else { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000); }
  $('exportNote').textContent = changes.length ? changes.length + ' células de pressupostos alteradas; as fórmulas ficam como estavam e os valores vêm recalculados.' : 'Sem alterações face ao ficheiro: o Excel exportado é igual ao original.';
});
$('reset').addEventListener('click', () => { stopAnim(); M.params.forEach(p => setV(p, p.file)); full(); });
// fechar: recarregar a página sem o endereço do separador. Nada fica em memória, e a app não guarda nada no browser.
$('close').addEventListener('click', () => { stopAnim(); SRC = M = BOOK = null; C = {}; location.replace(location.pathname + location.search); });
function measure(){ const h = document.querySelector('.hdr'); if(h) document.documentElement.style.setProperty('--hdr', h.offsetHeight + 'px'); }

/* ---------- topo: VAL | TIR ---------- */
function buildMetric(){
  const b = $('metric').querySelectorAll('button'); b[0].textContent = M.principal.nome; b[1].textContent = M.tir ? M.tir.nome : ''; b[1].hidden = !M.tir;
  $('metric').classList.toggle('one', !M.tir);
}
$('metric').addEventListener('click', e => { const b = e.target.closest('[data-m]'); if(!b || !M) return; S.metric = b.dataset.m; $('seek').hidden = true; $('seekMsg').hidden = true; if(S.tab !== 'modelo') go('modelo'); full(); });

/* ---------- barras ---------- */
const TIPO = {'controlavel':'controlável', 'mercado':'mercado', 'analista':'escolha do analista'};
function buildParams(){
  const groups = [...new Set(M.params.map(p => p.grupo))];
  $('grpSel').innerHTML = (groups.length > 1 ? '<button data-g="*">Todos</button>' + groups.map(g => '<button data-g="'+esc(g)+'">'+esc(g)+'</button>').join('') : '');
  $('grpSel').hidden = groups.length < 2;
  let h = '';
  M.params.forEach(p => {
    h += '<div class="prm" id="prm-'+esc(p.id)+'" data-grp="'+esc(p.grupo)+'" style="--c:'+p.col+'"><div class="tp"><button class="nm" data-f="'+esc(p.id)+'" style="color:'+p.col+'">'+esc(p.nome)+'</button><span class="val" id="v-'+esc(p.id)+'"></span>'+(p.fixo || p.opts ? '' : '<button class="play" data-a="'+esc(p.id)+'" aria-label="Varrer '+esc(p.nome)+'">▶</button>')+'</div>';
    if(p.opts) h += '<div class="seg">'+p.opts.map(o => '<button data-o="'+esc(p.id)+'" data-v="'+o.v+'">'+esc(o.label)+'</button>').join('')+'</div>';
    else if(!p.fixo) h += '<div class="track"><input type="range" id="r-'+esc(p.id)+'" min="'+p.min+'" max="'+p.max+'" step="'+p.step+'" aria-label="'+esc(p.nome)+'"><span class="tick" style="left:calc('+((p.file-p.min)/(p.max-p.min)*100)+'% - 1px)" title="Valor do ficheiro"></span></div>';
    h += '<div class="meta"><span class="tipo">'+esc(TIPO[p.tipo] || p.tipo || (p.fixo ? 'fixo' : 'parâmetro'))+'</span><span id="c-'+esc(p.id)+'"></span></div>';
    if(p.fonte || p.conceito) h += '<div class="src">'+esc([p.fonte, p.conceito].filter(Boolean).join(' · '))+'</div>';
    h += '</div>';
  });
  $('params').innerHTML = h;
  sliders().forEach(p => { const el = $('r-'+p.id);
    ['pointerdown','focus'].forEach(t => el.addEventListener(t, () => { stopAnim(); if(S.focus !== p.id){ setFocus(p.id); update(); } }));
    el.addEventListener('input', e => { stopAnim(); setV(p, +e.target.value); update(); }); });
  setGroup(S.grp); setFocus(S.focus, true);
}
function setGroup(g){ S.grp = g; document.querySelectorAll('#grpSel button').forEach(b => b.classList.toggle('on', b.dataset.g === g));
  document.querySelectorAll('.prm').forEach(el => el.hidden = g !== '*' && el.dataset.grp !== g); }
$('grpSel').addEventListener('click', e => { const b = e.target.closest('[data-g]'); if(b) setGroup(b.dataset.g); });
$('params').addEventListener('click', e => {
  const f = e.target.closest('[data-f]'), a = e.target.closest('[data-a]'), o = e.target.closest('[data-o]');
  if(f){ const p = P(f.dataset.f); if(!p.fixo && !p.opts){ setFocus(p.id); full(); } else f.closest('.prm').classList.toggle('focus'); }
  if(a) animate(a.dataset.a);
  if(o){ setV(P(o.dataset.o), +o.dataset.v); full(); }
});
// a barra em que tocas passa a ser o eixo x do modelo; a anterior passa a y
function setFocus(id, keepAxes){
  const p = P(id); if(!p) return; S.focus = id;
  if(!keepAxes && !p.fixo && !p.opts && S.ax.x !== id){ S.ax.y = S.ax.x || S.ax.y; S.ax.x = id; if(S.ax.y === S.ax.x || !S.ax.y){ const o = sliders().find(q => q.id !== id); S.ax.y = o ? o.id : null; } }
  document.querySelectorAll('.prm').forEach(el => el.classList.toggle('focus', el.id === 'prm-'+id));
}
function paintParams(withZones){
  if(withZones){ ZQ = []; clearTimeout(ZT); }
  M.params.forEach(p => {
    $('v-'+p.id).textContent = fmtP(p, pv(p));
    if(p.opts){ document.querySelectorAll('[data-o="'+p.id+'"]').forEach(b => b.classList.toggle('on', +b.dataset.v === pv(p))); return; }
    if(p.fixo) return;
    const el = $('r-'+p.id); if(+el.value !== pv(p)) el.value = pv(p);
    if(!withZones) return;
    const c = C['z:'+p.id]; if(c && c.key === keyEx([p.id])) paintZone(p, c); else ZQ.push(p);
  });
  clearTimeout(ZT); if(ZQ.length) ZT = setTimeout(zoneStep, 0);
}
let ZQ = [], ZT = 0;
function zoneStep(){ const p = ZQ.shift(); if(!p || !M || !M.params.includes(p)) { ZQ = []; return; } paintZone(p, zoneOf(p)); if(ZQ.length) ZT = setTimeout(zoneStep, 0); }
function paintZone(p, z){ const good = rgba(css('--good'), .30), bad = rgba(css('--bad'), .50), el = $('r-'+p.id); if(!el) return;
  { const n = z.xs.length - 1, stops = [];
    for(let i=0;i<n;i++){ const col = (z.es[i].v + z.es[i+1].v)/2 >= 0 ? good : bad, a = (z.xs[i]-p.min)/(p.max-p.min)*100, b = (z.xs[i+1]-p.min)/(p.max-p.min)*100; stops.push(col+' '+a+'%', col+' '+b+'%'); }
    el.style.background = 'linear-gradient(90deg,'+stops.join(',')+')';
    const cr = critApprox(p, z), all = z.es.map(e => e.v);
    $('c-'+p.id).textContent = cr != null ? 'crítico ≈ ' + fmtP(p, cr) : all.every(v => v >= 0) ? 'sempre ≥ 0 no intervalo' : all.every(v => v < 0) ? 'sempre < 0 no intervalo' : '';
  }
}
function stopAnim(){ S.anim = null; }
function animate(id){
  const p = P(id); setFocus(id); if(S.tab !== 'modelo') go('modelo');
  if(REDUCED){ full(); return; }
  const start = pv(p), t0 = performance.now(), dur = 4200, L = (p.max-start) + (p.max-p.min) + (start-p.min); S.anim = id;
  function step(now){ if(S.anim !== id) return; const u = Math.min(1, (now-t0)/dur), s = u*L, a = p.max-start, b = p.max-p.min;
    let v = s < a ? start + s : (s < a+b ? p.max - (s-a) : p.min + (s-a-b)); if(u === 1) v = start;
    setV(p, snap(p, v)); quick(); if(u < 1) requestAnimationFrame(step); else { S.anim = null; full(); } }
  requestAnimationFrame(step);
}

/* ---------- veredicto ---------- */
function verdict(){
  const v = nval(rv(M.principal)), restrKo = M.restr.some(r => rv(r) !== true);
  return v < 0 || !isFinite(v) ? {col:css('--bad'), label:'Não avançar', sub:M.principal.nome + ' abaixo de zero'} : restrKo ? {col:css('--warn'), label:'Avançar com condições', sub:'cria valor; há restrições por cumprir'} : {col:css('--good'), label:'Avançar', sub:'cria valor e cumpre as restrições'};
}
// alínea h): o mesmo livro com o interruptor das linhas nos dois valores, com os choques atuais
function linhas(){ if(!M || !M.linhas) return null; const p = P(M.linhas), key = 'lin:' + keyEx([p.id]), c = C[key]; if(c) return c;
  const rows = M.results.filter(r => r !== M.principal && r !== M.tir && r !== M.taxa && r !== M.wacc && r.fmt !== 'pct').slice(0, 5);
  const one = v => withOv({[p.id]: v}, () => Object.assign(ev(), {x: rows.map(r => nval(rv(r)))}));
  const a = one(2), b = one(3); return C[key] = {a, b, cur: pv(p), rows: rows.map((r, i) => ({r, nome: r.nome, a: a.x[i], b: b.x[i]}))}; }
const isBase = () => M.params.every(p => pv(p) === p.base);
function resetBase(){ if(!M) return; stopAnim(); M.params.forEach(p => setV(p, p.base)); full(); }
function delta(e){ const b = M.base0; if(!b || isBase()) return null;
  return S.metric === 'p' ? {t:(e.v - b.v >= 0 ? '+' : '−') + meur(Math.abs(e.v - b.v)).replace(/^-/, ''), up:e.v >= b.v} : {t:pp(e.t - b.t), up:e.t >= b.t}; }
function headline(vd){
  const e = ev(), k = e.k, d = delta(e);
  $('hlD').hidden = !d; if(d){ $('hlDt').textContent = d.t + ' face ao caso base'; $('hlDt').className = d.up ? 'up' : 'dn'; }
  if(S.metric === 'p'){ $('hlL').textContent = M.principal.nome; $('hlV').textContent = fmtR(M.principal, rv(M.principal)); $('hlS').textContent = M.taxa ? 'à taxa de ' + pct(k) + (M.tir ? ' · ' + M.tir.nome + ' ' + pct(e.t) : '') : ''; }
  else { $('hlL').textContent = M.tir.nome; $('hlV').textContent = isFinite(e.t) ? pct(e.t) : 'não existe'; $('hlS').textContent = M.taxa ? M.taxa.nome + ' ' + pct(k) + ' · margem ' + pp(e.t - k) : ''; }
  $('hlV').style.color = (S.metric === 'p' ? e.v >= 0 : e.t >= k) ? css('--good') : css('--bad');
  $('verdict').innerHTML = '<span class="dot" style="background:'+vd.col+'"></span>' + esc(vd.label);
}
$('verdict').addEventListener('click', () => go('calc'));
$('hlR').addEventListener('click', resetBase);

/* ---------- escolher o VAL/TIR que se quer: um parâmetro ajusta-se sozinho (o «Atingir objetivo» do Excel) ---------- */
function parseNum(t){ let s = String(t).trim().toLowerCase().replace(/€|%|\s| /g, ''); let mul = 1;
  const m = /(m|mil|k)$/.exec(s); if(m){ mul = m[1] === 'm' ? 1e6 : 1e3; s = s.slice(0, -m[1].length); }
  if(s.includes(',') && s.includes('.')) s = s.replace(/\./g, '').replace(',', '.');
  else if(s.includes(',')) s = s.replace(',', '.');
  else if((s.match(/\./g) || []).length > 1 || /^-?\d{1,3}\.\d{3}$/.test(s)) s = s.replace(/\./g, '');
  const x = Number(s); return s !== '' && isFinite(x) ? x*mul : NaN; }
function openSeek(){ if(!M) return; const sl = sliders(); if(!sl.length) return;
  const f = P(S.focus), e = ev(), tir = S.metric === 't';
  $('seekP').innerHTML = sl.map(p => '<option value="'+esc(p.id)+'">'+esc(short(p.nome, 48))+'</option>').join('');
  $('seekP').value = (f && !f.fixo && !f.opts ? f : sl[0]).id;
  $('seekL').textContent = 'Quero ' + (tir ? M.tir.nome : M.principal.nome) + ' ='; $('seekU').textContent = tir ? '%' : (M.principal.fmt === 'eur' ? '€' : '');
  $('seekIn').value = tir ? nf((isFinite(e.k) ? e.k : 0)*100, 2) : '0'; $('seekIn').placeholder = tir ? 'ex.: 12' : 'ex.: 1,5M ou 500 000';
  $('seek').hidden = false; $('seekMsg').hidden = true; $('seekIn').focus(); $('seekIn').select(); }
$('hlV').addEventListener('click', openSeek);
$('seekX').addEventListener('click', () => { $('seek').hidden = true; });
$('seek').addEventListener('keydown', e => { if(e.key === 'Escape') $('seek').hidden = true; });
$('seek').addEventListener('submit', e => { e.preventDefault(); const tir = S.metric === 't';
  let target = parseNum($('seekIn').value); if(!isFinite(target)){ $('seekIn').focus(); return; } if(tir) target /= 100;
  stopAnim(); seekRun(P($('seekP').value), target, tir); });
function seekSolve(p, target, tir){
  const g = x => { const e = ev({[p.id]: x}), y = tir ? e.t : e.v; return isFinite(y) ? y - target : NaN; };
  const x0 = pv(p), span = (p.max - p.min) || Math.abs(x0) || 1; let best = null, ext = {lo:Infinity, hi:-Infinity};
  for(const w of [0, 1, 4, 15]){ const lo = p.min - span*w, hi = p.max + span*w, n = 48, xs = [], ys = [];
    for(let i=0;i<=n;i++){ const x = lo + (hi - lo)*i/n; xs.push(x); const y = g(x); ys.push(y); if(isFinite(y)){ ext.lo = Math.min(ext.lo, y + target); ext.hi = Math.max(ext.hi, y + target); } }
    for(let i=0;i<n;i++){ const a = ys[i], b = ys[i+1]; if(!isFinite(a) || !isFinite(b)) continue;
      if(a === 0 || (a < 0) !== (b < 0)){ const mid = (xs[i] + xs[i+1])/2; if(!best || Math.abs(mid - x0) < Math.abs(best.mid - x0)) best = {a:xs[i], b:xs[i+1], fa:a, mid}; } }
    if(best) break; }
  if(!best) return {x:null, ext};
  let {a, b, fa} = best; if(fa === 0) return {x:a, ext};
  for(let k=0;k<70;k++){ const m = (a + b)/2, fm = g(m); if(!isFinite(fm)) break; if(fa*fm <= 0) b = m; else { a = m; fa = fm; } }
  let x = g(a) >= 0 ? a : b; // o lado que cumpre o objetivo (VAL = 0 dá «Avançar», não −0,00 €)
  if(p === M.horizonte || p.int){ const lo = Math.floor(x), hi = Math.ceil(x); x = Math.abs(g(lo)) <= Math.abs(g(hi)) ? lo : hi; }
  return {x, ext};
}
// restrições do Excel depois do ajuste: as que deixam de se cumprir e as que já falhavam
function restrNote(okBefore){ if(!M.restr.length) return '';
  const ko = M.restr.filter(r => rv(r) !== true), novo = ko.filter(r => okBefore.has(r.id)), velho = ko.filter(r => !okBefore.has(r.id));
  if(!ko.length) return ' Todas as restrições continuam cumpridas.';
  return (novo.length ? ' <b>Com este valor deixam de se cumprir:</b> ' + novo.map(r => esc(r.nome)).join('; ') + '.' : '') + (velho.length ? ' Já falhavam antes: ' + velho.map(r => esc(r.nome)).join('; ') + '.' : ''); }
function seekRun(p, target, tir){
  const old = pv(p), crit = tir ? M.tir.nome : M.principal.nome, ft = v => tir ? pct(v) : fmtR(M.principal, v);
  const okBefore = new Set(M.restr.filter(r => rv(r) === true).map(r => r.id));
  const {x, ext} = seekSolve(p, target, tir), msg = $('seekMsg');
  if(x == null){ msg.className = 'seekmsg ko'; msg.hidden = false;
    msg.innerHTML = '<span>Nenhum valor de «' + esc(p.nome) + '» dá ' + esc(crit) + ' = ' + esc(ft(target)) + '. ' + (isFinite(ext.lo) ? 'Mexendo só neste parâmetro, o ' + esc(crit) + ' fica entre ' + esc(ft(ext.lo)) + ' e ' + esc(ft(ext.hi)) + '. ' : '') + 'Experimenta outro parâmetro.</span><button class="btn" type="button" id="seekOk">OK</button>';
    $('seekOk').onclick = () => { msg.hidden = true; }; return; }
  let widened = false; if(x < p.min || x > p.max){ const st = p.step || 1; if(x < p.min) p.min = Math.floor(x/st)*st; if(x > p.max) p.max = Math.ceil(x/st)*st; widened = true; }
  setV(p, x); $('seek').hidden = true; C = {};
  if(widened){ const keep = S.focus; buildParams(); S.focus = keep; }
  setFocus(p.id, true); full();
  let got = tir ? ev().t : ev().v; if(Math.abs(got) < (tir ? 5e-7 : 0.005)) got = 0; const d = old !== 0 ? (x - old)/Math.abs(old) : NaN, fine = Object.assign({}, p, {step: p.int ? 1 : (p.step || 1)/100});
  msg.className = 'seekmsg' + (M.restr.some(r => rv(r) !== true && okBefore.has(r.id)) ? ' warn' : ''); msg.hidden = false;
  msg.innerHTML = '<span>Para ' + esc(crit) + ' = ' + esc(ft(got)) + ', «<b>' + esc(p.nome) + '</b>» passa de ' + esc(fmtP(p, old)) + ' para <b>' + esc(fmtP(fine, x)) + '</b>' + (isFinite(d) ? ' (' + (d >= 0 ? '+' : '') + nf(d*100, 1) + '%)' : '') + '.' + (widened ? ' Fica fora do intervalo da barra, que alarguei.' : '') + (old*x < 0 ? ' <b>Atenção:</b> o valor muda de sinal; confirma se faz sentido.' : '') + restrNote(okBefore) + '</span><button class="btn" type="button" id="seekUndo">Desfazer</button>';
  $('seekUndo').onclick = () => { setV(p, old); C = {}; msg.hidden = true; full(); };
}

/* ---------- eixos: escolher os parâmetros de x e y ---------- */
function buildAxes(){ const o = sliders().map(p => '<option value="'+esc(p.id)+'">'+esc(short(p.nome, 44))+'</option>').join(''); $('axX').innerHTML = o; $('axY').innerHTML = o; }
function paintAxes(){ const sup = S.view === 'sup' || S.view === 'mapa', sl = sliders();
  $('axes').hidden = !(sup || S.view === 'perfil') || !sl.length; $('axYl').hidden = $('axSw').hidden = !sup || sl.length < 2;
  const fx = S.view === 'perfil' ? (P(S.focus) && !P(S.focus).fixo && !P(S.focus).opts ? S.focus : (sl[0] || {}).id) : S.ax.x;
  if(fx) $('axX').value = fx; if(S.ax.y) $('axY').value = S.ax.y;
  const cx = P(fx), cy = P(S.ax.y), lx = $('axX').closest('label').querySelector('span'), ly = $('axYl').querySelector('span');
  lx.style.color = cx ? cx.col : ''; ly.style.color = cy ? cy.col : '';
  $('axX').style.borderColor = cx ? rgba(cx.col, .55) : ''; $('axY').style.borderColor = cy ? rgba(cy.col, .55) : ''; }
$('axX').addEventListener('change', e => { const id = e.target.value; if(id === S.ax.y) S.ax.y = S.ax.x; S.ax.x = id; setFocus(id, true); quick(); full(); });
$('axY').addEventListener('change', e => { const id = e.target.value; if(id === S.ax.x) S.ax.x = S.ax.y; S.ax.y = id; if(S.focus !== S.ax.x) setFocus(S.ax.x, true); quick(); full(); });
$('axSw').addEventListener('click', () => { [S.ax.x, S.ax.y] = [S.ax.y, S.ax.x]; setFocus(S.ax.x, true); quick(); full(); });

/* ---------- canvas ---------- */
function ctxOf(cv, hh){ const dpr = window.devicePixelRatio || 1; if(hh) cv.dataset.h = hh; else if(!cv.dataset.h) cv.dataset.h = cv.getAttribute('height');
  const w = cv.clientWidth, h = +cv.dataset.h; cv.style.height = h + 'px'; cv.width = Math.round(w*dpr); cv.height = Math.round(h*dpr);
  const c = cv.getContext('2d'); c.setTransform(dpr,0,0,dpr,0,0); c.clearRect(0,0,w,h); c.font = '12px ' + css('--font'); return {c, w, h}; }
function ticks(a, b, n){ const span = b - a || 1, s0 = span/n, mag = Math.pow(10, Math.floor(Math.log10(s0))); const step = [1,2,2.5,5,10].map(m=>m*mag).find(s => span/s <= n) || 10*mag; const out = [];
  for(let v = Math.ceil(a/step)*step; v <= b + 1e-9; v += step) out.push(+v.toFixed(10)); return out; }
function axisFmt(r){ return v => r && r.fmt === 'pct' ? nf(v*100, 1) + '%' : (Math.abs(v) >= 1e6 ? nf(v/1e6, 1) + ' M' : Math.abs(v) >= 1e3 ? nf(v/1e3, 0) + ' mil' : nf(v, Number.isInteger(v) ? 0 : 1)); }
function lineChart(cv, xs, series, opt, hh){
  const {c, w, h} = ctxOf(cv, hh); const fy = opt.fy || (v => nf(v, 1));
  const all = series.flatMap(s => s.v).filter(isFinite).concat(opt.ref != null ? [opt.ref] : []);
  let lo = Math.min(...all), hi = Math.max(...all); if(!isFinite(lo)){ lo = 0; hi = 1; } const pad = (hi-lo)*.08 || Math.abs(hi)*.1 || 1; lo -= pad; hi += pad;
  const L = Math.ceil(Math.max(...ticks(lo, hi, 5).map(t => c.measureText(fy(t)).width))) + 12, Rr = 26, T = 12, B = opt.xlabel ? 40 : 28;
  const X = x => L + (x - xs[0])/((xs[xs.length-1] - xs[0]) || 1)*(w-L-Rr), Y = v => T + (hi - v)/(hi-lo)*(h-T-B);
  c.strokeStyle = css('--line'); c.fillStyle = css('--muted'); c.textAlign = 'right'; c.textBaseline = 'middle';
  ticks(lo, hi, 5).forEach(t => { const y = Y(t); c.beginPath(); c.moveTo(L, y); c.lineTo(w-Rr, y); c.stroke(); c.fillText(fy(t), L-6, y); });
  c.textAlign = 'center'; c.textBaseline = 'top'; const x0 = xs[0], x1 = xs[xs.length-1], intX = xs.every(Number.isInteger) && x1 - x0 <= (w < 420 ? 8 : 12);
  (intX ? Array.from({length: x1 - x0 + 1}, (_, i) => x0 + i) : ticks(x0, x1, w < 420 ? 4 : 6)).forEach(t => c.fillText(opt.fx ? opt.fx(t) : nf(t, 0), X(t), h-B+6));
  if(opt.xlabel) c.fillText(opt.xlabel, (w+L)/2, h-16);
  if(opt.neg){ c.fillStyle = rgba(css('--bad'), .12); const y0 = Y(opt.ref || 0); if(y0 < h-B) c.fillRect(L, Math.max(T, y0), w-L-Rr, h-B-Math.max(T, y0)); }
  if(opt.ref != null){ c.strokeStyle = css('--ink'); c.lineWidth = 1.2; c.beginPath(); c.moveTo(L, Y(opt.ref)); c.lineTo(w-Rr, Y(opt.ref)); c.stroke(); if(opt.refLab){ c.fillStyle = css('--ink'); c.textAlign = 'right'; c.textBaseline = 'bottom'; c.fillText(opt.refLab, w-Rr-4, Y(opt.ref)-3); } }
  series.forEach(s => { c.strokeStyle = s.col; c.lineWidth = s.w || 2.4; c.setLineDash(s.dash || []); c.beginPath(); let st = false;
    s.v.forEach((v,i) => { if(!isFinite(v)){ st = false; return; } st ? c.lineTo(X(xs[i]), Y(v)) : c.moveTo(X(xs[i]), Y(v)); st = true; }); c.stroke(); c.setLineDash([]); });
  return {c, w, h, X, Y, L, Rr, T, B, lo, hi};
}
const stageH = () => window.innerWidth >= 1000 ? 430 : Math.round(clamp(window.innerHeight*0.27, 170, 300));

/* ---------- O MODELO (ecrã principal) ---------- */
function surfData(){
  const dx = P(S.ax.x), dy = P(S.ax.y); if(!dx || !dy || dx === dy) return null;
  const key = dx.id + '/' + dy.id + '/' + keyEx([dx.id, dy.id]); if(C.surf && C.surf.key === key) return C.surf;
  const base = clamp(Math.floor(Math.sqrt(400/TEVAL)), TEVAL > 12 ? 6 : 8, 20);
  const grid = p => { const n = p === M.horizonte && (p.max-p.min)/p.step <= base*1.6 ? Math.round((p.max-p.min)/p.step) : base, g = [];
    for(let i=0;i<=n;i++){ let x = p.min + (p.max-p.min)*i/n; if(p === M.horizonte) x = snap(p, x); g.push(x); } return g; };
  const gx = grid(dx), gy = grid(dy), E = gx.map(x => gy.map(y => ev({[dx.id]:x, [dy.id]:y})));
  return C.surf = {key, dx, dy, gx, gy, nx:gx.length-1, ny:gy.length-1, E};
}
function tangent(){
  const dx = P(S.ax.x), dy = P(S.ax.y), key = M.params.map(pv).join('|') + '/' + S.ax.x + '/' + S.ax.y;
  if(C.tan && C.tan.key === key) return C.tan;
  const hOf = p => p === M.horizonte ? p.step : (p.max-p.min)/200;
  const d = p => { if(!p) return {p:NaN, t:NaN}; const h = hOf(p), x = pv(p), a = ev({[p.id]: x + h}), b = ev({[p.id]: x - h});
    return {p:(a.v - b.v)/(2*h), t:((a.t - a.k) - (b.t - b.k))/(2*h)}; };
  return C.tan = {key, e0:ev(), a:d(dx), b:d(dy)};
}
function drawStage(){
  document.querySelectorAll('#viewSel button').forEach(b => b.classList.toggle('on', b.dataset.v === S.view)); paintAxes();
  const cv = $('cMain'), H = stageH();
  if(S.view === 'sup' || S.view === 'mapa'){ const sd = surfData(); if(!sd){ S.view = 'perfil'; return drawStage(); }
    const tg = tangent(), ck = sd.dx.id + '/' + sd.dy.id + '/' + S.metric;
    if(C.camKey !== ck){ C.camKey = ck; const G = gridZ(sd), mx = Math.floor(sd.nx/2), my = Math.floor(sd.ny/2), gx = G[sd.nx][my] - G[0][my], gy = G[mx][sd.ny] - G[mx][0];
      // câmara de lado para a subida: o plano nunca aparece de perfil e a subida fica da esquerda para a direita
      if(Math.abs(gx) + Math.abs(gy) > 0) S.cam = {yaw: Math.atan2(gx, gy) - 0.5, pitch: 0.5}; }
    S.view === 'sup' ? draw3(cv, H, sd, tg) : draw2(cv, H, sd, tg); capSurface(sd, tg); }
  else if(S.view === 'perfil') drawProfile(cv, H);
  else drawTime(cv, H);
}
$('viewSel').addEventListener('click', e => { const b = e.target.closest('[data-v]'); if(b){ S.view = b.dataset.v; quick(); } });

// projeção ortográfica crua; o enquadramento (escala e centro) é calculado em draw3 para a caixa caber sempre no canvas
function rot3(v){ const {yaw, pitch} = S.cam, ca = Math.cos(yaw), sa = Math.sin(yaw), cp = Math.cos(pitch), sp = Math.sin(pitch);
  const x1 = v[0]*ca - v[1]*sa, y1 = v[0]*sa + v[1]*ca; return [y1, -(v[2]*cp - x1*sp), x1*cp + v[2]*sp]; }
let FIT = {s:1, ox:0, oy:0};
function proj3(v){ const r = rot3(v); return [FIT.ox + FIT.s*r[0], FIT.oy + FIT.s*r[1], r[2]]; }
function contour(G, nx, ny, map){ const seg = [], lerp = (p, q, a, b) => { const t = a/(a-b); return p.map((x,k)=>x + (q[k]-x)*t); };
  for(let i=0;i<nx;i++) for(let j=0;j<ny;j++){ const cs = [[i,j],[i+1,j],[i+1,j+1],[i,j+1]], vs = cs.map(([u,v])=>G[u][v]), pts = [];
    for(let k=0;k<4;k++){ const a = vs[k], b = vs[(k+1)%4]; if((a<0) !== (b<0)) pts.push(lerp(map(...cs[k]), map(...cs[(k+1)%4]), a, b)); }
    if(pts.length === 2) seg.push(pts); else if(pts.length === 4){ seg.push([pts[0],pts[1]]); seg.push([pts[2],pts[3]]); } } return seg; }
const gridZ = sd => sd.E.map(r => r.map(e => zOf(e, S.metric)));
const uOf = (p, x) => (x - p.min)/(p.max - p.min);
function draw3(cv, H, sd, tg, opt){ opt = opt || {};
  const {c, w, h} = ctxOf(cv, H), {nx, ny, dx, dy, gx, gy} = sd, G = gridZ(sd), m = S.metric, font = css('--font');
  let zlo = 0, zhi = 0; G.forEach(r => r.forEach(z => { if(isFinite(z)){ zlo = Math.min(zlo, z); zhi = Math.max(zhi, z); } }));
  if(zhi - zlo < 1e-9){ zhi = zlo + (m === 't' ? .05 : 1); }
  const ZB = -.75, ZT = .75, zs = (ZT - ZB)/(zhi - zlo), Zm = z => ZB + (z - zlo)*zs, z0 = Zm(0);
  const good = css('--good'), bad = css('--bad'), ink = css('--ink'), mut = css('--muted'), line = css('--line');
  // enquadrar a caixa: margens para os rótulos dos eixos
  const corners = []; for(const x of [-1,1]) for(const y of [-1,1]) for(const z of [ZB,ZT]) corners.push(rot3([x,y,z]));
  const bx0 = Math.min(...corners.map(q=>q[0])), bx1 = Math.max(...corners.map(q=>q[0])), by0 = Math.min(...corners.map(q=>q[1])), by1 = Math.max(...corners.map(q=>q[1]));
  // escala que não depende da rotação horizontal: a caixa não cresce nem encolhe nem salta quando se roda
  void bx0; void bx1; void by0; void by1;
  const pl = w < 500 ? 58 : 84, pr = w < 500 ? 62 : 70, pt = 22, pb = w < 500 ? 46 : 52, cpi = Math.cos(S.cam.pitch), spi = Math.sin(S.cam.pitch);
  const hx = Math.SQRT2, hy = ZT*cpi + Math.SQRT2*spi, sc = Math.min((w-pl-pr)/(2*hx), (h-pt-pb)/(2*hy));
  FIT = {s:sc, ox: pl + (w-pl-pr)/2, oy: pt + (h-pt-pb)/2};
  const ctr = proj3([0,0,ZB]);
  // chão (grelha) por baixo de tudo
  c.lineWidth = 1; c.strokeStyle = rgba(mut, .22); c.fillStyle = rgba(mut, .07);
  const fl = [[-1,-1],[1,-1],[1,1],[-1,1]].map(([x,y]) => proj3([x,y,ZB])); c.beginPath(); fl.forEach((q,k) => k ? c.lineTo(q[0],q[1]) : c.moveTo(q[0],q[1])); c.closePath(); c.fill();
  for(let k=0;k<=6;k++){ const t = -1 + k/3; let A = proj3([t,-1,ZB]), B = proj3([t,1,ZB]); c.beginPath(); c.moveTo(A[0],A[1]); c.lineTo(B[0],B[1]); c.stroke(); A = proj3([-1,t,ZB]); B = proj3([1,t,ZB]); c.beginPath(); c.moveTo(A[0],A[1]); c.lineTo(B[0],B[1]); c.stroke(); }
  // arestas da caixa, discretas, para a superfície não parecer solta
  c.strokeStyle = rgba(mut, .18); c.lineWidth = 1; c.setLineDash([2,3]);
  [[-1,-1],[1,-1],[1,1],[-1,1]].forEach(([x,y], k, a) => { const A = proj3([x,y,ZB]), B = proj3([x,y,ZT]), [x2,y2] = a[(k+1)%4], D = proj3([x2,y2,ZT]); c.beginPath(); c.moveTo(A[0],A[1]); c.lineTo(B[0],B[1]); c.lineTo(D[0],D[1]); c.stroke(); });
  c.setLineDash([]);
  // eixos nas arestas da frente do chão, com marcas e valores
  const front = cands => cands.map(e => ({e, y:(proj3(e[0])[1] + proj3(e[1])[1])/2})).sort((u,v) => v.y - u.y)[0].e;
  const ex = front([[[-1,-1,ZB],[1,-1,ZB]], [[-1,1,ZB],[1,1,ZB]]]), ey = front([[[-1,-1,ZB],[-1,1,ZB]], [[1,-1,ZB],[1,1,ZB]]]);
  const fit = (t, mw) => { if(c.measureText(t).width <= mw) return t; while(t.length > 4 && c.measureText(t + '…').width > mw) t = t.slice(0, -1); return t + '…'; };
  const axis = (e, p, idx) => { const A = proj3(e[0]), B = proj3(e[1]), M2 = [(A[0]+B[0])/2, (A[1]+B[1])/2];
    let ox = M2[0] - ctr[0], oy = M2[1] - ctr[1]; const n = Math.hypot(ox, oy) || 1; ox /= n; oy /= n;
    c.strokeStyle = p.col; c.lineWidth = 2; c.beginPath(); c.moveTo(A[0],A[1]); c.lineTo(B[0],B[1]); c.stroke();
    const al = ox > .35 ? 'left' : ox < -.35 ? 'right' : 'center', bl = oy > .35 ? 'top' : oy < -.35 ? 'bottom' : 'middle', small = w < 500;
    c.font = (small ? '10.5px ' : '11.5px ') + font;
    // marcas: sempre as pontas do intervalo visíveis; as do meio só se não se atropelarem quando a caixa roda
    let tk = ticks(p.min, p.max, 3); if(tk.length < 2) tk = [p.min, p.max];
    const pts = tk.map(t => { const u = uOf(p, t), v = e[0].map((x,k) => k === idx ? -1 + 2*u : x); return {t, Q:proj3(v), lab:fmtP(p, t)}; }).sort((a, b) => a.Q[0] - b.Q[0] || a.Q[1] - b.Q[1]);
    // prioridade às pontas (mostram o intervalo); as do meio só se couberem
    const order = pts.length > 2 ? [pts[0], pts[pts.length - 1], ...pts.slice(1, -1)] : pts, cosA = Math.abs(B[0]-A[0])/(Math.hypot(B[0]-A[0], B[1]-A[1]) || 1), keep = [];
    order.forEach(q => { const need = Math.max(16, c.measureText(q.lab).width*Math.max(.35, cosA) + 12); if(keep.every(k => Math.hypot(q.Q[0]-k.Q[0], q.Q[1]-k.Q[1]) >= need)) keep.push(q); });
    keep.forEach(({Q}) => { c.strokeStyle = p.col; c.lineWidth = 1.2; c.beginPath(); c.moveTo(Q[0],Q[1]); c.lineTo(Q[0]+ox*5, Q[1]+oy*5); c.stroke(); });
    later.push(() => { const tickTxt = []; // os valores pintam-se no fim, depois de ver se algum fica por baixo do nome do eixo
      c.font = (small ? '600 11px ' : '600 12px ') + font; c.textAlign = al; c.textBaseline = bl; const tw = Math.min(w*(small ? .5 : .42), 240), lab = fit(p.nome, tw), lw = c.measureText(lab).width;
      // o nome fica por fora dos valores das marcas, na direção em que eles se afastam do eixo
      c.font = (small ? '10.5px ' : '11.5px ') + font; const tmw = Math.max(0, ...keep.map(q => c.measureText(q.lab).width)); c.font = (small ? '600 11px ' : '600 12px ') + font;
      const off = 9 + Math.max(Math.abs(oy)*13, Math.abs(ox)*tmw) + 7;
      const lx = clamp(M2[0]+ox*off, 4 + (al === 'right' ? lw : al === 'center' ? lw/2 : 0), w - 4 - (al === 'left' ? lw : al === 'center' ? lw/2 : 0));
      const ly = clamp(M2[1]+oy*off, 8, h-8), box = (x, y, tw2, th) => { const x0 = al === 'right' ? x - tw2 : al === 'center' ? x - tw2/2 : x, y0 = bl === 'bottom' ? y - th : bl === 'middle' ? y - th/2 : y; return [x0 - 3, y0 - 2, x0 + tw2 + 3, y0 + th + 2]; };
      const tb = box(lx, ly, lw, 13); halo(lab, lx, ly, p.col);
      c.font = (small ? '10.5px ' : '11.5px ') + font; c.textAlign = al; c.textBaseline = bl;
      keep.forEach(({Q, lab: tl}) => { const x = Q[0]+ox*9, y = Q[1]+oy*9, r = box(x, y, c.measureText(tl).width, 12); if(r[0] < tb[2] && r[2] > tb[0] && r[1] < tb[3] && r[3] > tb[1]) return; halo(tl, x, y, mut); }); }); };
  const later = [], halo = (t, x, y, col) => { c.lineWidth = 3.2; c.lineJoin = 'round'; c.strokeStyle = rgba(css('--surface'), .9); c.strokeText(t, x, y); c.fillStyle = col; c.fillText(t, x, y); };
  axis(ex, dx, 0); axis(ey, dy, 1);
  // eixo vertical no canto do chão mais à esquerda
  const fc = [[-1,-1],[1,-1],[1,1],[-1,1]].map(([x,y]) => ({x, y, q:proj3([x,y,ZB])})).sort((u,v) => u.q[0] - v.q[0])[0];
  { const A = proj3([fc.x,fc.y,ZB]), B = proj3([fc.x,fc.y,ZT]), fz = m === 'p' ? axisFmt(M.principal) : (v => nf(v*100, 0) + ' p.p.');
    c.strokeStyle = rgba(ink, .55); c.lineWidth = 1.2; c.beginPath(); c.moveTo(A[0],A[1]); c.lineTo(B[0],B[1]); c.stroke();
    const zt = []; ticks(zlo, zhi, 4).map(t => ({t, Q:proj3([fc.x,fc.y,Zm(t)])})).forEach(q => { const pv0 = zt[zt.length - 1]; if(!pv0 || Math.abs(q.Q[1] - pv0.Q[1]) >= 14 || Math.abs(q.t) < 1e-12) { if(pv0 && Math.abs(q.Q[1] - pv0.Q[1]) < 14) zt.pop(); zt.push(q); } }); // vista de cima: menos valores, sem se encavalitarem
    zt.forEach(({Q}) => { c.strokeStyle = rgba(ink,.55); c.beginPath(); c.moveTo(Q[0],Q[1]); c.lineTo(Q[0]-5,Q[1]); c.stroke(); });
    later.push(() => { c.font = (w < 500 ? '10.5px ' : '11.5px ') + font; c.textAlign = 'right'; c.textBaseline = 'middle'; zt.forEach(({t, Q}) => halo(fz(t), Q[0]-8, Q[1], Math.abs(t) < 1e-12 ? ink : mut));
      c.font = '600 12px ' + font; c.textBaseline = 'bottom'; const zl = m === 'p' ? mName(m) : mName(m) + ' − taxa', zw = c.measureText(zl).width;
      void zw; c.textAlign = 'left'; c.textBaseline = 'top'; halo(zl, 6, 4, ink); }); } // nome do eixo vertical sempre no canto: não anda com a rotação
  // superfície e plano tangente (pintor)
  const polys = [], P3 = (i, j) => [-1 + 2*uOf(dx, gx[i]), -1 + 2*uOf(dy, gy[j]), Zm(G[i][j])];
  for(let i=0;i<nx;i++) for(let j=0;j<ny;j++){ const q = [P3(i,j), P3(i+1,j), P3(i+1,j+1), P3(i,j+1)], v = (G[i][j]+G[i+1][j]+G[i+1][j+1]+G[i][j+1])/4;
    const ux = [q[1][0]-q[0][0], q[1][1]-q[0][1], q[1][2]-q[0][2]], uy = [q[3][0]-q[0][0], q[3][1]-q[0][1], q[3][2]-q[0][2]];
    const nrm = [ux[1]*uy[2]-ux[2]*uy[1], ux[2]*uy[0]-ux[0]*uy[2], ux[0]*uy[1]-ux[1]*uy[0]], nl = Math.hypot(...nrm) || 1, lt = Math.abs((nrm[0]*-.35 + nrm[1]*.45 + nrm[2]*.82)/nl);
    polys.push({pts:q, fill:rgba(v >= 0 ? good : bad, .55 + .4*lt), stroke:rgba(css('--surface'), .35)}); }
  const xP = -1 + 2*uOf(dx, pv(dx)), yP = -1 + 2*uOf(dy, pv(dy)), zP = Zm(zOf(tg.e0, m));
  const da = tg.a[m], db = tg.b[m], an = isFinite(da) ? da*(dx.max-dx.min)/2*zs : 0, bn = isFinite(db) ? db*(dy.max-dy.min)/2*zs : 0;
  const hs = .3, mm = opt.noTan ? 0 : 4; for(let i=0;i<mm;i++) for(let j=0;j<mm;j++){ const u0 = -hs+2*hs*i/mm, u1 = -hs+2*hs*(i+1)/mm, v0 = -hs+2*hs*j/mm, v1 = -hs+2*hs*(j+1)/mm, pt = (u,v) => [xP+u, yP+v, zP + an*u + bn*v];
    polys.push({pts:[pt(u0,v0),pt(u1,v0),pt(u1,v1),pt(u0,v1)], fill:'rgba(240,196,40,.42)', stroke:'rgba(205,160,20,.55)', bias:.06}); }
  polys.forEach(p => { p.pp = p.pts.map(v => proj3(v)); p.z = p.pp.reduce((s,q)=>s+q[2],0)/p.pp.length + (p.bias||0); }); polys.sort((u,v) => u.z - v.z);
  polys.forEach(p => { c.beginPath(); p.pp.forEach((q,k) => k ? c.lineTo(q[0],q[1]) : c.moveTo(q[0],q[1])); c.closePath(); c.fillStyle = p.fill; c.fill(); c.strokeStyle = p.stroke; c.lineWidth = .7; c.stroke(); });
  c.strokeStyle = ink; c.lineWidth = 2.6; c.lineCap = 'round'; contour(G, nx, ny, (i,j) => [-1+2*uOf(dx, gx[i]), -1+2*uOf(dy, gy[j]), z0 + .004]).forEach(([p1,p2]) => { const A = proj3(p1), B = proj3(p2); c.beginPath(); c.moveTo(A[0],A[1]); c.lineTo(B[0],B[1]); c.stroke(); }); c.lineCap = 'butt';
  later.forEach(f => f()); c.lineJoin = 'miter';
  // P, a sua sombra no chão e as derivadas parciais
  const Pp = proj3([xP,yP,zP]), Pf = proj3([xP,yP,ZB]); c.setLineDash([3,3]); c.strokeStyle = rgba(ink,.45); c.lineWidth = 1; c.beginPath(); c.moveTo(Pp[0],Pp[1]); c.lineTo(Pf[0],Pf[1]); c.stroke(); c.setLineDash([]);
  c.fillStyle = rgba(ink,.35); c.beginPath(); c.arc(Pf[0],Pf[1],3,0,7); c.fill();
  const arr = (v, col, lab) => { const A = proj3([xP,yP,zP]), B = proj3([xP+v[0], yP+v[1], zP+v[2]]); if(Math.hypot(B[0]-A[0], B[1]-A[1]) < 8) return; c.strokeStyle = col; c.lineWidth = 3; c.beginPath(); c.moveTo(A[0],A[1]); c.lineTo(B[0],B[1]); c.stroke();
    const ang = Math.atan2(B[1]-A[1], B[0]-A[0]); c.fillStyle = col; c.beginPath(); c.moveTo(B[0],B[1]); c.lineTo(B[0]-10*Math.cos(ang-.4), B[1]-10*Math.sin(ang-.4)); c.lineTo(B[0]-10*Math.cos(ang+.4), B[1]-10*Math.sin(ang+.4)); c.closePath(); c.fill();
    c.font = '600 12px ' + font; c.textAlign = 'center'; c.textBaseline = 'middle'; let tx = B[0] + 16*Math.cos(ang), ty = B[1] + 16*Math.sin(ang);
    if(arrLab && Math.abs(tx - arrLab[0]) < 40 && Math.abs(ty - arrLab[1]) < 16){ ty = arrLab[1] + (ty >= arrLab[1] ? 16 : -16); } arrLab = [tx, ty]; // os dois rótulos não se tapam
    c.lineWidth = 3; c.strokeStyle = rgba(css('--surface'), .85); c.strokeText(lab, tx, ty); c.fillText(lab, tx, ty); };
  let arrLab = null; if(!opt.noTan){ arr([.42, 0, an*.42], dx.col, '∂/∂x'); arr([0, .42, bn*.42], dy.col, '∂/∂y'); }
  c.fillStyle = '#e5304d'; c.beginPath(); c.arc(Pp[0],Pp[1],5.5,0,7); c.fill(); c.strokeStyle = '#fff'; c.lineWidth = 1.5; c.stroke();
  c.font = '600 13px ' + font; c.textAlign = 'left'; c.textBaseline = 'middle'; c.lineWidth = 3; c.strokeStyle = rgba(css('--surface'), .85); c.strokeText('P', Pp[0]+9, Pp[1]-10); c.fillStyle = ink; c.fillText('P', Pp[0]+9, Pp[1]-10);
  C.pick = null; C.rot = true;
}
function draw2(cv, H, sd, tg){
  const {c, w, h} = ctxOf(cv, H), {nx, ny, dx, dy, gx, gy} = sd, G = gridZ(sd);
  let zmax = 1e-9; G.forEach(r => r.forEach(z => zmax = Math.max(zmax, Math.abs(z))));
  const lw = Math.max(...ticks(dy.min, dy.max, 5).map(t => c.measureText(fmtP(dy, t)).width)); const L = Math.ceil(lw) + 14, Rr = 26, T = 8, B = 30, good = css('--good'), bad = css('--bad'), ink = css('--ink'), mut = css('--muted');
  const X = x => L + uOf(dx, x)*(w-L-Rr), Y = y => T + (1 - uOf(dy, y))*(h-T-B);
  for(let i=0;i<nx;i++) for(let j=0;j<ny;j++){ const v = (G[i][j]+G[i+1][j]+G[i+1][j+1]+G[i][j+1])/4; c.fillStyle = rgba(v >= 0 ? good : bad, .15 + .55*Math.min(1, Math.abs(v)/zmax)); c.fillRect(X(gx[i]), Y(gy[j+1]), X(gx[i+1]) - X(gx[i]) + .5, Y(gy[j]) - Y(gy[j+1]) + .5); }
  c.strokeStyle = ink; c.lineWidth = 2.2; contour(G, nx, ny, (i,j) => [X(gx[i]), Y(gy[j])]).forEach(([p,q]) => { c.beginPath(); c.moveTo(p[0],p[1]); c.lineTo(q[0],q[1]); c.stroke(); });
  c.fillStyle = mut; c.textAlign = 'center'; c.textBaseline = 'top'; ticks(dx.min, dx.max, w < 420 ? 3 : 5).forEach(t => c.fillText(fmtP(dx, t), X(t), h-B+6));
  c.textAlign = 'right'; c.textBaseline = 'middle'; ticks(dy.min, dy.max, 5).forEach(t => c.fillText(fmtP(dy, t), L-6, Y(t)));
  c.strokeStyle = dx.col; c.lineWidth = 1.5; c.setLineDash([4,3]); c.beginPath(); c.moveTo(X(pv(dx)), T); c.lineTo(X(pv(dx)), h-B); c.stroke();
  c.strokeStyle = dy.col; c.beginPath(); c.moveTo(L, Y(pv(dy))); c.lineTo(w-Rr, Y(pv(dy))); c.stroke(); c.setLineDash([]);
  c.fillStyle = '#e5304d'; c.beginPath(); c.arc(X(pv(dx)), Y(pv(dy)), 6, 0, 7); c.fill(); c.strokeStyle = '#fff'; c.lineWidth = 1.5; c.stroke();
  C.rot = false; C.pick = e => { const r = cv.getBoundingClientRect(), fx = (e.clientX - r.left - L)/(w-L-Rr), fy = 1 - (e.clientY - r.top - T)/(h-T-B);
    setV(dx, snap(dx, dx.min + fx*(dx.max-dx.min))); setV(dy, snap(dy, dy.min + fy*(dy.max-dy.min))); };
}
function capSurface(sd, tg){
  const {dx, dy} = sd, m = S.metric, unit = p => fmtP(p, p.step).replace(/^1 anos$/, '1 ano');
  const fmtD = (d, p) => !isFinite(d) ? '—' : m === 'p' ? (d*p.step >= 0 ? '+' : '') + meur(d*p.step) : (d*p.step >= 0 ? '+' : '') + nf(d*p.step*100, 3) + ' p.p.';
  const cr = critical(dx), ref = m === 'p' ? M.principal.nome + ' = 0' : (M.taxa ? M.tir.nome + ' = taxa' : M.tir.nome + ' = 0');
  $('cap').innerHTML = '<b style="color:'+dx.col+'">∂/∂x</b> '+esc(fmtD(tg.a[m], dx))+' por '+esc(unit(dx))+' · <b style="color:'+dy.col+'">∂/∂y</b> '+esc(fmtD(tg.b[m], dy))+' por '+esc(unit(dy))+
    '<br>Linha escura: '+esc(ref)+(cr != null ? ' · crítico de x ≈ <b>'+esc(fmtP(dx, cr))+'</b>' : '')+'. '+(S.view === 'sup' ? 'Arrasta para rodar.' : 'Toca para mover P.');
}
function profData(p){
  const key = p.id + '/' + keyEx([p.id]); if(C.prof && C.prof.key === key) return C.prof;
  const n = p === M.horizonte ? Math.round((p.max-p.min)/p.step) : clamp(Math.floor(150/TEVAL), 12, 60), xs = [], es = [];
  for(let i=0;i<=n;i++){ let x = p.min + (p.max-p.min)*i/n; if(p === M.horizonte) x = snap(p, x); xs.push(x); es.push(ev({[p.id]:x})); }
  return C.prof = {key, xs, es};
}
function drawProfile(cv, H){
  const p = P(S.focus) && !P(S.focus).fixo && !P(S.focus).opts ? P(S.focus) : sliders()[0]; if(!p) return;
  const d = profData(p), m = S.metric, e0 = ev(), bad = css('--bad');
  const series = m === 'p' ? [{v:d.es.map(e => e.v), col:p.col, w:2.6}] : [{v:d.es.map(e => e.t), col:p.col, w:2.6}, {v:d.es.map(e => e.k), col:css('--ink'), w:1.4, dash:[5,4]}];
  const g = lineChart(cv, d.xs, series, m === 'p' ? {ref:0, neg:true, fy:axisFmt(M.principal), fx:t => fmtP(p, t)} : {fy:v => nf(v*100, 0) + '%', fx:t => fmtP(p, t)}, H);
  const cr = critical(p); if(cr != null && !critFar(p)){ g.c.setLineDash([5,4]); g.c.strokeStyle = bad; g.c.lineWidth = 1.4; g.c.beginPath(); g.c.moveTo(g.X(cr), g.T); g.c.lineTo(g.X(cr), g.h-g.B); g.c.stroke(); g.c.setLineDash([]);
    const right = g.X(cr) > g.w - 130; g.c.fillStyle = bad; g.c.textAlign = right ? 'right' : 'left'; g.c.textBaseline = 'top'; g.c.fillText('crítico ≈ ' + fmtP(p, cr), g.X(cr) + (right ? -6 : 6), g.T+2); }
  const yv = m === 'p' ? e0.v : e0.t; if(isFinite(yv)){ g.c.fillStyle = p.col; g.c.beginPath(); g.c.arc(g.X(pv(p)), g.Y(yv), 6, 0, 7); g.c.fill(); g.c.strokeStyle = css('--surface'); g.c.lineWidth = 2; g.c.stroke(); }
  C.rot = false; C.pick = e => { const r = cv.getBoundingClientRect(), f = (e.clientX - r.left - g.L)/(g.w - g.L - g.Rr); setV(p, snap(p, p.min + f*(p.max-p.min))); };
  const x = pv(p), mg = cr == null || x === 0 ? null : Math.abs((x - cr)/x);
  $('cap').innerHTML = '<b style="color:'+p.col+'">'+esc(mName(m))+' em função de '+esc(p.nome.toLowerCase())+'</b>, com os outros parâmetros fixos'+(m === 't' ? ' (tracejado: ' + esc(M.taxa ? M.taxa.nome.toLowerCase() : 'taxa') + ')' : '')+'.<br>'+
    (cr != null ? 'Valor crítico ≈ <b>' + esc(fmtP(p, cr)) + '</b>' + (mg != null ? ', a ' + nf(mg*100, 1) + '% do valor atual.' : '.') : 'Não cruza a fronteira dentro do intervalo.') + ' Toca no gráfico para mudar o valor.';
}
function timeData(){
  const hz = M.horizonte, key = keyEx([hz.id].concat(M.opcoes ? [M.opcoes.id] : [])); if(C.time && C.time.key === key) return C.time;
  const ns = []; for(let n = hz.min; n <= hz.max + 1e-9 && ns.length < 61; n += hz.step) ns.push(snap(hz, n));
  const opts = M.opcoes ? M.opcoes.opts : [null];
  return C.time = {key, ns, opts, E: opts.map(o => ns.map(n => ev(Object.assign({[hz.id]: n}, o ? {[M.opcoes.id]: o.v} : {}))))};
}
function drawTime(cv, H){
  if(!M.horizonte){ S.view = 'perfil'; return drawProfile(cv, H); }
  const hz = M.horizonte, d = timeData(), m = S.metric, pal = [css('--accent'), '#7F77DD', '#8B6B3E', css('--bad'), '#2F8FB0'];
  const curI = M.opcoes ? Math.max(0, d.opts.findIndex(o => o.v === pv(M.opcoes))) : 0;
  const series = d.E.map((row, i) => ({v: row.map(e => m === 'p' ? e.v : e.t - e.k), col: pal[i % pal.length], w: i === curI ? 3.2 : 1.8, dash: i === curI ? null : [6,4]}));
  const g = lineChart(cv, d.ns, series, {ref:0, neg:true, refLab: m === 'p' ? M.principal.nome + ' = 0' : M.tir.nome + ' = taxa', fy: m === 'p' ? axisFmt(M.principal) : (v => (v >= 0 ? '+' : '') + nf(v*100, 0) + ' p.p.'), fx: t => nf(t, 0)}, H);
  const xn = g.X(pv(hz)); g.c.strokeStyle = hz.col; g.c.lineWidth = 1.5; g.c.setLineDash([5,4]); g.c.beginPath(); g.c.moveTo(xn, g.T); g.c.lineTo(xn, g.h-g.B); g.c.stroke(); g.c.setLineDash([]);
  C.rot = false; C.pick = e => { const r = cv.getBoundingClientRect(), f = (e.clientX - r.left - g.L)/(g.w - g.L - g.Rr); setV(hz, snap(hz, hz.min + f*(hz.max-hz.min))); };
  const cur = d.E[curI], i0 = d.ns.indexOf(pv(hz)), i1 = Math.min(d.ns.length-1, i0+1), zf = e => m === 'p' ? e.v : e.t - e.k;
  const dl = i0 >= 0 ? zf(cur[i1]) - zf(cur[i0]) : NaN, iMin = cur.findIndex(e => zf(e) >= 0);
  $('cap').innerHTML = (M.opcoes ? d.opts.map((o, i) => '<b style="color:'+pal[i % pal.length]+'">'+esc(o.label)+'</b>').join(' · ') + '. ' : '') + 'Eixo x: ' + esc(hz.nome.toLowerCase()) + '.<br>' +
    'Mais um período: <b>' + (m === 'p' ? esc(meur(dl)) : esc(pp(dl))) + '</b>. ' + (iMin < 0 ? 'Não fica viável no intervalo.' : 'Mínimo para ser viável: <b>' + esc(fmtP(hz, d.ns[iMin])) + '</b>.') + ' Toca para mudar o horizonte.';
}
// interação com a imagem: rodar (3D) ou mover o ponto (mapa, perfil, tempo)
let drag = null;
$('cMain').addEventListener('pointerdown', e => { drag = [e.clientX, e.clientY]; $('cMain').setPointerCapture(e.pointerId); stopAnim(); if(C.pick){ C.pick(e); quick(); } });
$('cMain').addEventListener('pointermove', e => { if(!drag) return;
  if(C.rot){ S.cam.yaw += (e.clientX-drag[0])*.01; S.cam.pitch = clamp(S.cam.pitch + (e.clientY-drag[1])*.01, .12, 1.35); drag = [e.clientX, e.clientY]; const sd = surfData(); if(sd) draw3($('cMain'), stageH(), sd, tangent()); }
  else if(C.pick){ C.pick(e); quick(); } });
['pointerup','pointercancel'].forEach(t => $('cMain').addEventListener(t, () => { if(drag && !C.rot) full(); drag = null; }));

/* ---------- CÁLCULOS ---------- */
function rows(list){ return list.map(r => '<div class="row"><div class="f">'+r.f+(r.ref?'<span class="r">'+r.ref+'</span>':'')+'</div><div class="n">'+r.n+'</div></div>').join(''); }
function calc(){
  const e0 = ev(), v = e0.v, restr = M.restr.map(r => ({r, ok: rv(r) === true}));
  let tight = null; sliders().forEach(p => { const c = critical(p), x = pv(p); if(c == null || x === 0) return; const m = Math.abs((x - c)/x); if(!tight || m < tight.m) tight = {p, c, m}; });
  let txt = v >= 0 ? M.principal.nome + ' de ' + fmtR(M.principal, v) + ': o projeto cria valor.' : M.principal.nome + ' de ' + fmtR(M.principal, v) + ': nas condições atuais o projeto destrói valor.';
  if(tight) txt += v >= 0 ? ' A variável mais apertada é «' + tight.p.nome + '»: em ' + fmtP(tight.p, tight.c) + ' (a ' + nf(tight.m*100, 1) + '%) o ' + M.principal.nome + ' fica a zero.' : ' A condição mais próxima de o tornar viável: «' + tight.p.nome + '» em ' + fmtP(tight.p, tight.c) + '.';
  $('vtext').textContent = txt;
  const good = css('--good'), bad = css('--bad'), ck = [[v >= 0 ? good : bad, esc(M.principal.nome) + ' = ' + esc(fmtR(M.principal, v))]];
  if(M.tir) ck.push([e0.t >= e0.k ? good : bad, esc(M.tir.nome) + ' de ' + pct(e0.t) + (M.taxa ? ' face à taxa de ' + pct(e0.k) : '')]);
  M.kpis.filter(r => ![M.principal, M.tir, M.taxa].includes(r)).forEach(r => ck.push([css('--muted'), esc(r.nome) + ': ' + esc(fmtR(r, rv(r)))]));
  restr.forEach(x => ck.push([x.ok ? good : css('--warn'), esc(x.r.nome) + ': ' + (x.ok ? 'cumpre' : 'não cumpre')]));
  $('checks').innerHTML = ck.map(c => '<div class="ck"><span class="dot" style="background:'+c[0]+'"></span><span>'+c[1]+'</span></div>').join('');
  // leitura do modelo: plano tangente e valor crítico
  const sd = surfData(), out = [];
  if(sd){ const tg = tangent(), {dx, dy} = sd, unit = p => fmtP(p, p.step).replace(/^1 anos$/, '1 ano');
    const lin = tg.e0.v/tg.a.p, cr = critical(dx);
    out.push({f:'<b>P = (x₀, y₀)</b> = (' + esc(fmtP(dx, pv(dx))) + ', ' + esc(fmtP(dy, pv(dy))) + '), x = ' + esc(dx.nome.toLowerCase()) + ', y = ' + esc(dy.nome.toLowerCase()), n:esc(M.principal.nome) + '(P) = ' + esc(meur(tg.e0.v))});
    out.push({f:'<b>∂/∂x ≈ [f(x₀ + h, y₀) − f(x₀ − h, y₀)] ÷ 2h</b>', n:esc(meur(tg.a.p*dx.step)) + ' por ' + esc(unit(dx)), ref:'Derivada parcial: inclinação da superfície na direção de x, com y fixo'});
    out.push({f:'<b>∂/∂y ≈ [f(x₀, y₀ + h) − f(x₀, y₀ − h)] ÷ 2h</b>', n:esc(meur(tg.b.p*dy.step)) + ' por ' + esc(unit(dy))});
    out.push({f:'<b>Plano tangente: f ≈ f(P) + ∂f/∂x (x − x₀) + ∂f/∂y (y − y₀)</b>', n:'', ref:'É a análise de sensibilidade linear · HO VI, p. 182 a 187'});
    out.push({f:'<b>Valor crítico de x pela aproximação linear</b>: x₀ − f(P) ÷ ∂f/∂x', n:isFinite(lin) && tg.a.p !== 0 ? esc(fmtP(dx, pv(dx) - lin)) : '—'});
    out.push({f:'<b>Valor crítico de x exato</b> (procura no modelo; a diferença vem da curvatura)', n:cr == null ? 'não chega a zero' : esc(fmtP(dx, cr)) + (critFar(dx) ? ' (fora da barra)' : '')});
    if(M.tir) out.push({f:'<b>' + esc(M.tir.nome) + ' = taxa ⇔ ' + esc(M.principal.nome) + ' = 0</b>: as duas superfícies têm a mesma fronteira', n:'margem ' + esc(pp(tg.e0.t - tg.e0.k)), ref:'A TIR é o maior custo do capital que o projeto suporta · HO III, slide 22'}); }
  if(M.horizonte){ const d = timeData(), hz = M.horizonte, curI = M.opcoes ? Math.max(0, d.opts.findIndex(o => o.v === pv(M.opcoes))) : 0, cur = d.E[curI], iMin = cur.findIndex(e => e.v >= 0);
    out.push({f:'<b>Horizonte mínimo para ' + esc(M.principal.nome) + ' ≥ 0</b>' + (M.opcoes ? ' com «' + esc(d.opts[curI].label) + '»' : ''), n:iMin < 0 ? 'não chega no intervalo' : esc(fmtP(hz, d.ns[iMin])), ref:'Horizonte = vida útil = mín(vida técnica, vida económica) · HO III, slide 3'});
    if(M.opcoes) out.push({f:'Um fim tratado com perpetuidade bem normalizada quase não depende do horizonte: o valor de continuidade já conta os anos seguintes. Se essa curva oscilar muito, o último cash-flow não está normalizado.', n:'', ref:'Valor de continuidade · HO III, slides 16 e 17'}); }
  $('roModel').innerHTML = rows(out);
  trace(); if(M.series){ $('serBox').hidden = false; series(); } else $('serBox').hidden = true;
}
/* rastreio de fórmulas */
function buildTraceSel(){ $('traceSel').innerHTML = M.results.map(r => '<button data-t="'+esc(r.id)+'">'+esc(r.nome)+'</button>').join(''); }
$('traceSel').addEventListener('click', e => { const b = e.target.closest('[data-t]'); if(!b) return; S.trace = [M.results.find(r => r.id === b.dataset.t).cell]; trace(); });
function label(sheet, r, c){ let rowL = '', colL = '';
  for(let k=c-1;k>=1;k--){ const v = BOOK.value(sheet, r, k); if(typeof v === 'string' && v.trim()){ rowL = v; break; } }
  for(let k=r-1;k>=1;k--){ const v = BOOK.value(sheet, k, c); if((typeof v === 'string' && v.trim()) || (typeof v === 'number' && k === 1)){ colL = String(v); break; } }
  return [rowL, colL].filter(Boolean).join(' · '); }
const paramAt = (sheet, r, c) => M.params.find(p => p.cell.sheet === sheet && p.cell.r === r && p.cell.c === c);
function refsOf(n, out){ if(!n || typeof n !== 'object') return out; if(n.t === 'ref' || n.t === 'range') out.push(n); if(n.t === 'name'){ const d = BOOK.names.get(n.v.toUpperCase()); if(d){ try { refsOf(parse(d.text, d.sheet), out); } catch(e){} } }
  ['a','b'].forEach(k => refsOf(n[k], out)); (n.args || []).forEach(a => refsOf(a, out)); return out; }
function trace(){
  const cur = S.trace[S.trace.length-1]; if(!cur) return; const cell = BOOK.getCell(cur.sheet, cur.r, cur.c), v = BOOK.value(cur.sheet, cur.r, cur.c);
  document.querySelectorAll('#traceSel button').forEach(b => { const r = M.results.find(x => x.id === b.dataset.t); b.classList.toggle('on', S.trace.length === 1 && r.cell.sheet === cur.sheet && r.cell.r === cur.r && r.cell.c === cur.c); });
  let h = '<div class="trace"><div class="crumbs">' + S.trace.map((t, i) => (i ? '› ' : '') + '<button data-i="'+i+'">' + esc(t.sheet + '!' + addr(t.r, t.c)) + '</button>').join(' ') + '</div>';
  const pr = paramAt(cur.sheet, cur.r, cur.c);
  h += '<div class="head"><div><b>' + esc(label(cur.sheet, cur.r, cur.c) || (cur.sheet + '!' + addr(cur.r, cur.c))) + '</b> · ' + esc(cur.sheet + '!' + addr(cur.r, cur.c)) + '</div>';
  h += cell && cell.text ? '<div class="fx">=' + esc(cell.text) + (cell.dr || cell.dc ? ' (fórmula partilhada, deslocada)' : '') + '</div>' : '<div>' + (pr ? 'Parâmetro «' + esc(pr.nome) + '» · ' + esc(pr.fonte || 'sem fonte indicada') : 'Valor escrito no Excel') + '</div>';
  h += '<div class="fx">= ' + esc(show(v)) + '</div></div>';
  if(cell && cell.text && cell.ast){ const rs = refsOf(cell.ast, []), seen = new Set();
    h += '<div class="tblwrap"><table><tr><th>Referência</th><th style="text-align:left">O que é</th><th>Valor</th></tr>';
    rs.forEach(n => { const key = n.sheet + '!' + (n.t === 'ref' ? addr(n.r, n.c) : addr(n.r1, n.c1) + ':' + addr(n.r2, n.c2)); if(seen.has(key)) return; seen.add(key);
      if(n.t === 'ref'){ const p2 = paramAt(n.sheet, n.r, n.c), sub = BOOK.getCell(n.sheet, n.r, n.c);
        h += '<tr><td><button data-go="'+esc(n.sheet)+'|'+n.r+'|'+n.c+'">'+esc(key)+'</button></td><td class="l">'+esc(p2 ? 'Parâmetro: ' + p2.nome : label(n.sheet, n.r, n.c))+(sub && sub.text ? '' : ' <span class="legend" style="display:inline">(valor)</span>')+'</td><td>'+esc(p2 ? fmtP(p2, pv(p2)) : show(BOOK.value(n.sheet, n.r, n.c)))+'</td></tr>'; }
      else { let s = 0; for(let r=n.r1;r<=n.r2;r++) for(let c=n.c1;c<=n.c2;c++){ const x = BOOK.value(n.sheet, r, c); if(typeof x === 'number') s += x; }
        h += '<tr><td><button data-go="'+esc(n.sheet)+'|'+n.r1+'|'+n.c1+'">'+esc(key)+'</button></td><td class="l">'+esc(label(n.sheet, n.r1, n.c1))+' ('+((n.r2-n.r1+1)*(n.c2-n.c1+1))+' células)</td><td>soma '+esc(show(s))+'</td></tr>'; } });
    h += '</table></div>'; }
  $('trace').innerHTML = h + '</div>';
}
$('trace').addEventListener('click', e => { const g = e.target.closest('[data-go]'), i = e.target.closest('[data-i]');
  if(g){ const [s, r, c] = g.dataset.go.split('|'); S.trace.push({sheet:s, r:+r, c:+c}); trace(); }
  if(i){ S.trace = S.trace.slice(0, +i.dataset.i + 1); trace(); } });
/* séries */
function buildSeries(){ if(!M.series) return; $('serSel').innerHTML = M.series.rows.map((r, i) => '<button data-s="'+i+'">'+esc(r.nome)+'</button>').join(''); }
$('serSel').addEventListener('click', e => { const b = e.target.closest('[data-s]'); if(b){ S.ser = +b.dataset.s; series(); } });
$('serTg').addEventListener('click', e => { const b = e.target.closest('[data-k]'); if(b){ S.serAcc = !S.serAcc; b.classList.toggle('on', S.serAcc); series(); } });
function series(){
  const sr = M.series; document.querySelectorAll('#serSel button').forEach(b => b.classList.toggle('on', +b.dataset.s === S.ser));
  const row = sr.rows[S.ser]; let vals = row.cells.map(c => nval(BOOK.value(c.sheet, c.r, c.c))), labs = sr.labels.map(l => typeof l === 'number' && Number.isInteger(l) ? String(l) : show(l));
  // cortar os períodos depois do horizonte: colunas em que cada série é zero ou fica parada (acumulados), com pelo menos uma a zero
  const RV = sr.rows.map(rw => rw.cells.map(c => nval(BOOK.value(c.sheet, c.r, c.c)))), z = v => !isFinite(v) || Math.abs(v) < 1e-9;
  let last = vals.length - 1; while(last > 0 && RV.every(r => z(r[last]) || Math.abs(r[last] - r[last-1]) < 1e-9) && RV.some(r => z(r[last]))) last--;
  vals = vals.slice(0, last + 1); labs = labs.slice(0, last + 1);
  const {c, w, h} = ctxOf($('cSer')); const n = vals.length; let acc = 0; const A = vals.map(v => acc += isFinite(v) ? v : 0);
  const all = vals.concat(S.serAcc ? A : []).concat([0]).filter(isFinite); let lo = Math.min(...all), hi = Math.max(...all); const pad = (hi-lo)*.06 || 1; lo -= pad; hi += pad;
  const fy = axisFmt(null), L = Math.ceil(Math.max(...ticks(lo, hi, 5).map(t => c.measureText(fy(t)).width))) + 12, Rr = 12, T = 12, B = 30;
  const bw = (w-L-Rr)/n, X = i => L + bw*(i+.5), Y = v => T + (hi-v)/(hi-lo)*(h-T-B);
  c.strokeStyle = css('--line'); c.fillStyle = css('--muted'); c.textAlign = 'right'; c.textBaseline = 'middle'; ticks(lo, hi, 5).forEach(t => { c.beginPath(); c.moveTo(L, Y(t)); c.lineTo(w-Rr, Y(t)); c.stroke(); c.fillText(fy(t), L-6, Y(t)); });
  const every = Math.ceil(n / Math.max(4, Math.floor((w-L-Rr)/34)));
  c.textAlign = 'center'; c.textBaseline = 'top'; labs.forEach((l, i) => { if(i % every === 0) c.fillText(l, X(i), h-B+6); });
  c.strokeStyle = css('--ink'); c.beginPath(); c.moveTo(L, Y(0)); c.lineTo(w-Rr, Y(0)); c.stroke();
  vals.forEach((v, i) => { if(!isFinite(v)) return; c.fillStyle = rgba(v >= 0 ? css('--good') : css('--bad'), .75); c.fillRect(X(i)-bw*.32, Math.min(Y(0), Y(v)), bw*.64, Math.abs(Y(v)-Y(0))); });
  if(S.serAcc){ c.strokeStyle = css('--accent'); c.lineWidth = 2.4; c.beginPath(); A.forEach((v, i) => i ? c.lineTo(X(i), Y(v)) : c.moveTo(X(i), Y(v))); c.stroke(); }
}

/* ---------- SENSIBILIDADE ---------- */
function sens(){
  $('torTitle').textContent = 'Tornado: o que mais mexe no ' + M.principal.nome;
  document.querySelectorAll('#torSel button').forEach(b => b.classList.toggle('on', +b.dataset.d === S.tor));
  const dl = S.tor, v0 = ev().v, list = sliders().filter(p => p !== M.horizonte);
  const items = list.map(p => { const x = pv(p), d = p.dShock ? p.dShock*dl/0.1 : x === 0 ? dl*(p.max-p.min) : Math.abs(x)*dl; const lo = x - d, hi = x + d;
    return {p, lo, hi, a: ev({[p.id]:lo}).v, b: ev({[p.id]:hi}).v}; }).map(it => Object.assign(it, {span: Math.abs(it.b - it.a)})).sort((x,y) => y.span - x.span);
  const {c, w, h} = ctxOf($('cTor'), Math.max(160, 36 + items.length*30)); c.font = '12.5px ' + css('--font');
  const fit = (t, mw) => { if(c.measureText(t).width <= mw) return t; while(t.length > 4 && c.measureText(t + '…').width > mw) t = t.slice(0, -1); return t + '…'; };
  const L = Math.min(w*.42, Math.max(...items.map(it => c.measureText(it.p.nome).width)) + 14), Rr = 16, T = 22, rh = (h-T-8)/Math.max(1, items.length);
  const all = items.flatMap(i => [i.a, i.b]).concat([v0]).filter(isFinite); let mn = Math.min(...all), mx = Math.max(...all);
  // o zero só entra no eixo quando está perto; senão as barras ficavam espremidas num canto
  const z0 = (mn <= 0 && mx >= 0) || Math.min(Math.abs(mn), Math.abs(mx)) < (mx - mn)*0.6; if(z0){ mn = Math.min(mn, 0); mx = Math.max(mx, 0); }
  { const pd = (mx - mn)*0.04 || 1; if(!(z0 && mn === 0)) mn -= pd; if(!(z0 && mx === 0)) mx += pd; }
  const X = v => L + (v-mn)/((mx-mn)||1)*(w-L-Rr), ink = css('--ink');
  c.fillStyle = css('--muted'); c.textAlign = 'center'; c.textBaseline = 'top'; const fy = axisFmt(M.principal);
  ticks(mn, mx, w < 420 ? 3 : 5).forEach(t => { c.fillText(fy(t), X(t), 2); c.strokeStyle = css('--line'); c.beginPath(); c.moveTo(X(t), T-4); c.lineTo(X(t), h-4); c.stroke(); });
  if(z0){ c.strokeStyle = css('--bad'); c.lineWidth = 1.5; c.beginPath(); c.moveTo(X(0), T-4); c.lineTo(X(0), h-4); c.stroke(); c.lineWidth = 1; }
  c.strokeStyle = ink; c.setLineDash([4,3]); c.beginPath(); c.moveTo(X(v0), T-4); c.lineTo(X(v0), h-4); c.stroke(); c.setLineDash([]);
  items.forEach((it, k) => { const y = T + k*rh;
    c.fillStyle = rgba(it.p.col, .45); c.fillRect(X(Math.min(v0, it.a)), y+rh*.2, Math.abs(X(it.a)-X(v0)), rh*.6);
    c.fillStyle = it.p.col; c.fillRect(X(Math.min(v0, it.b)), y+rh*.2, Math.abs(X(it.b)-X(v0)), rh*.6);
    c.fillStyle = ink; c.textAlign = 'right'; c.textBaseline = 'middle'; c.font = '12.5px ' + css('--font'); c.fillText(fit(it.p.nome, L-12), L-8, y+rh/2); });
  $('torLeg').innerHTML = '<span>' + (M.profile === 'risco' ? 'Cor clara: choque negativo. Cor forte: choque positivo (' + (dl > 0.1 ? '±20%, ±1 p.p., ±30 dias' : '±10%, ±0,5 p.p., ±15 dias') + ').' : 'Cor clara: parâmetro −' + nf(dl*100, 0) + '%. Cor forte: +' + nf(dl*100, 0) + '% (se o valor atual é 0, ±' + nf(dl*100, 0) + '% do intervalo).') + '</span><span>Tracejado: valor atual' + (z0 ? '. Linha vermelha: zero' : ' (' + esc(fmtR(M.principal, v0)) + ')') + '.</span>';
  let tb = '<tr><th>Parâmetro</th><th>Atual</th><th>Crítico</th><th>Margem</th><th class="tp">Tipo</th></tr>';
  sliders().forEach(p => { const cr = critical(p), x = pv(p), m = cr == null ? null : p.dShock ? (x - cr)/p.dShock*0.1 : x === 0 ? null : (x - cr)/x;
    const tp = esc(TIPO[p.tipo] || p.tipo || '—');
    tb += '<tr><td><span style="color:'+p.col+';font-weight:600">'+esc(p.nome)+'</span><span class="tpm">'+tp+'</span></td><td>'+esc(fmtP(p, x))+'</td><td>'+(cr == null ? '<span class="muted">não chega a zero</span>' : esc(fmtP(p, cr)) + (critFar(p) ? ' <span class="far" title="Fora dos limites da barra">fora da barra</span>' : ''))+'</td><td class="'+(m == null ? '' : v0 >= 0 ? 'pos' : 'neg')+'">'+(m == null ? '—' : p.dShock ? esc(fmtP(p, Math.abs(cr - x)).replace(/^\+/, '')) : nf(Math.abs(m)*100, 1) + '%')+'</td><td class="tp">'+tp+'</td></tr>'; });
  $('tCrit').innerHTML = tb;
}
$('torSel').addEventListener('click', e => { const b = e.target.closest('[data-d]'); if(b){ S.tor = +b.dataset.d; sens(); } });

/* ---------- CENÁRIOS ---------- */
function buildScen(){ if(!M.scen){ $('scen').innerHTML = ''; return; } const sc = M.scen;
  $('scen').innerHTML = sc.names.map((n, i) => '<div class="card"><h3>'+esc(n)+'</h3>'+(sc.desc[i] ? '<div class="legend" style="margin:2px 0 0">'+esc(sc.desc[i])+'</div>' : '')+'<ul>'+Object.keys(sc.values).map(id => { const p = P(id), v = sc.values[id][i]; return typeof v === 'number' ? '<li>'+esc(p.nome)+': '+esc(fmtP(p, v))+'</li>' : ''; }).join('')+'</ul><label for="pr-'+i+'" class="legend" style="margin:0">Probabilidade</label><div class="pr"><input type="range" id="pr-'+i+'" min="0" max="100" step="5" value="'+S.prob[i]+'"><span id="pv-'+i+'"></span></div><button class="btn" data-ap="'+i+'" style="margin-top:8px">Aplicar às barras</button></div>').join('');
  sc.names.forEach((n, i) => $('pr-'+i).addEventListener('input', e => { S.prob[i] = +e.target.value; cenarios(); })); }
$('scen').addEventListener('click', e => { const b = e.target.closest('[data-ap]'); if(!b) return; const i = +b.dataset.ap;
  Object.keys(M.scen.values).forEach(id => { const v = M.scen.values[id][i]; if(typeof v === 'number') setV(P(id), v); }); go('modelo'); });
function cenarios(){
  const sc = M.scen; if(!sc) return; const tot = S.prob.reduce((a,b)=>a+b, 0) || 1, pr = S.prob.map(x => x/tot);
  const ext = M.kpis.filter(r => r !== M.principal && r !== M.taxa).slice(0, 3);
  const res = sc.names.map((n, i) => { const ov = {}; Object.keys(sc.values).forEach(id => { const v = sc.values[id][i]; if(typeof v === 'number') ov[id] = v; });
    return withOv(ov, () => ({v: nval(rv(M.principal)), x: ext.map(r => rv(r))})); });
  sc.names.forEach((n, i) => $('pv-'+i).textContent = nf(pr[i]*100, 0) + '%');
  const E = res.reduce((a, r, i) => a + pr[i]*r.v, 0), sd = Math.sqrt(res.reduce((a, r, i) => a + pr[i]*Math.pow(r.v - E, 2), 0)), pNeg = res.reduce((a, r, i) => a + (r.v < 0 ? pr[i] : 0), 0);
  let tb = '<tr><th>Cenário</th><th>Prob.</th><th>'+esc(M.principal.nome)+'</th>'+ext.map(r => '<th>'+esc(r.nome)+'</th>').join('')+'</tr>';
  res.forEach((r, i) => tb += '<tr><td>'+esc(sc.names[i])+'</td><td>'+nf(pr[i]*100, 0)+'%</td><td class="'+(r.v >= 0 ? 'pos' : 'neg')+'">'+esc(fmtR(M.principal, r.v))+'</td>'+r.x.map((x, k) => '<td>'+esc(fmtR(ext[k], x))+'</td>').join('')+'</tr>');
  $('tScen').innerHTML = tb;
  $('roScen').innerHTML = rows([
    {f:'<b>E[X] = Σ pᵢ × Xᵢ</b> = ' + res.map((r, i) => nf(pr[i], 2) + ' × ' + esc(meur(r.v))).join(' + '), n:esc(fmtR(M.principal, E)), ref:'HO VI, p. 190'},
    {f:'<b>σ = √[Σ pᵢ × (Xᵢ − E[X])²]</b>', n:esc(fmtR(M.principal, sd))},
    {f:'<b>Probabilidade de ficar abaixo de zero</b> = soma das probabilidades dos cenários negativos', n:nf(pNeg*100, 0) + '%'},
    {f:'<b>Coeficiente de variação = σ ÷ E[X]</b>', n:E !== 0 ? nf(sd/Math.abs(E), 2) : '—'} ]);
}

/* ---------- MAIS ---------- */
function mais(){
  const V = S.verif;
  $('roImp').innerHTML = rows([
    {f:'<b>Ficheiro</b>', n:esc(FILE)}, {f:'<b>Folhas</b>', n:esc([...BOOK.sheets.keys()].filter(x => x !== '__app').join(', '))},
    {f:'<b>Parâmetros</b> (com barra · fixos · escolhas)', n:sliders().length + ' · ' + M.params.filter(p => p.fixo).length + ' · ' + M.params.filter(p => p.opts).length},
    {f:'<b>Resultados</b> (critério principal: ' + esc(M.principal.nome) + ')', n:String(M.results.length)},
    {f:'<b>Horizonte</b>', n:M.horizonte ? esc(M.horizonte.nome) : 'não definido'}, {f:'<b>Cenários</b>', n:M.scen ? M.scen.names.length + '' : 'sem folha'}, {f:'<b>Séries</b>', n:M.series ? M.series.rows.length + '' : 'sem folha'},
    {f:'<b>Tempo de um recálculo</b> (define o detalhe das grelhas)', n:nf(TEVAL, 2) + ' ms'} ]);
  let h = V.bad.length ? '<p class="ko">' + V.bad.length + ' de ' + V.n + ' fórmulas dão um valor diferente do que o Excel guardou.</p>' : '<p class="ok">Todas as ' + V.n + ' fórmulas dão o mesmo valor que o Excel guardou.</p>';
  if(V.frozen) h += '<p class="ko">' + V.frozen + ' fórmulas ' + (V.unk.length ? 'usam funções que a app não calcula (' + esc(V.unk.join(', ')) + ')' : 'não puderam ser lidas') + '. Ficam com o valor que o Excel guardou e não reagem às barras.</p>';
  if(V.cycles) h += '<p class="ko">' + V.cycles + ' células têm referências circulares; a app fecha o ciclo com o último valor guardado pelo Excel.</p>';
  if(V.bad.length){ h += '<div class="tblwrap"><table><tr><th>Célula</th><th style="text-align:left">Fórmula</th><th>App</th><th>Excel</th></tr>' + V.bad.slice(0, 40).map(b => '<tr><td>'+esc(b.sheet+'!'+addr(b.r, b.c))+'</td><td class="l" style="font-family:var(--mono);font-size:12px">='+esc(b.f)+'</td><td>'+esc(show(b.v))+'</td><td>'+esc(show(b.w))+'</td></tr>').join('') + '</table></div>'; }
  $('verif').innerHTML = h;
  $('warns').innerHTML = M.warn.length ? '<ul>' + M.warn.map(w => '<li>' + esc(w) + '</li>').join('') + '</ul>' : '<p class="ok">Sem avisos.</p>';
}

/* ---------- separadores e ciclo ---------- */
const TABS = ['modelo','sens','cen','calc','mais'];
function go(t){ if(location.hash !== '#'+t) location.hash = t; else setTab(t); }
function setTab(t){ if(!M) return; if(!TABS.includes(t) || (t === 'cen' && !M.scen)) t = 'modelo'; S.tab = t;
  document.querySelectorAll('#tabbar button').forEach(b => b.classList.toggle('on', b.dataset.t === t));
  TABS.forEach(x => $('v-'+x).classList.toggle('on', x === t)); window.scrollTo(0, 0); measure(); full(); }
$('tabbar').addEventListener('click', e => { const b = e.target.closest('[data-t]'); if(b) go(b.dataset.t); });

/* ---------- processo produtivo dos pellets (simulador à parte, numa moldura) ---------- */
function prodTheme(){ const f = $('prodF'); if(f.contentWindow) f.contentWindow.postMessage({vpTheme: document.documentElement.dataset.theme || ''}, '*'); }
function openProd(){ const f = $('prodF');
  if(!f.dataset.on){ f.dataset.on = '1'; f.addEventListener('load', prodTheme); if(window.VP_PROD_HTML) f.srcdoc = window.VP_PROD_HTML; else f.src = 'prod/processo.html'; }
  $('prodv').hidden = false; document.body.style.overflow = 'hidden'; prodTheme(); $('prodX').focus(); }
function closeProd(){ $('prodv').hidden = true; document.body.style.overflow = ''; }
$('prodOpen').addEventListener('click', openProd);
$('tabProd').addEventListener('click', openProd);
$('prodX').addEventListener('click', closeProd);
document.addEventListener('keydown', e => { if(e.key === 'Escape' && !$('prodv').hidden) closeProd(); });
new MutationObserver(prodTheme).observe(document.documentElement, {attributes:true, attributeFilter:['data-theme']});
window.addEventListener('hashchange', () => setTab(location.hash.slice(1)));
// quick: só o que se vê enquanto arrastas; full: zonas das barras e o resto, quando paras
let raf = 0, idle = 0;
function quick(){ if(!M) return; paintParams(false); headline(verdict()); if(S.tab === 'modelo') drawStage(); if(window.VPP) VPP.quick(); }
function lineHint(){ const x = $('hlX'); if(!x) return; const c = linhas(); x.hidden = !c; if(!c) return; const d = c.b.v - c.a.v;
  x.innerHTML = 'Alínea h) · 2 linhas <b>' + esc(fmtR(M.principal, c.a.v)) + '</b> · 3 linhas <b>' + esc(fmtR(M.principal, c.b.v)) + '</b> · 3.ª linha <b class="' + (d >= 0 ? 'up' : 'dn') + '">' + (d >= 0 ? '+' : '−') + esc(meur(Math.abs(d))) + '</b>'; }
function full(){ if(!M) return; clearTimeout(idle); quick(); lineHint(); paintParams(true);
  if(S.tab === 'sens') sens(); else if(S.tab === 'cen') cenarios(); else if(S.tab === 'calc') calc(); else if(S.tab === 'mais') mais(); if(window.VPP) VPP.full(); }
function update(){ ZQ = []; clearTimeout(ZT); if(!raf) raf = requestAnimationFrame(() => { raf = 0; quick(); }); clearTimeout(idle); idle = setTimeout(full, TEVAL > 1 ? 260 : 120); }
if(window.matchMedia) matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => { if(M) full(); });
window.addEventListener('resize', () => { if(M){ measure(); quick(); } });

/* ---------- modelo embutido (versão para um projeto concreto) ---------- */
if(window.VP_EMBED){ try { const bin = atob(window.VP_EMBED), u = new Uint8Array(bin.length); for(let i=0;i<bin.length;i++) u[i] = bin.charCodeAt(i);
  $('empty').hidden = true; load({name: window.VP_EMBED_NAME || 'modelo.xlsx', arrayBuffer: async () => u.buffer}); } catch(e){ console.error(e); $('empty').hidden = false; } }
/* ---------- API para o modo apresentação (js/present.js) ---------- */
Object.defineProperties(window.VP, Object.getOwnPropertyDescriptors({ get M(){ return M }, get FILE(){ return FILE }, get BOOK(){ return BOOK }, S, get C(){ return C }, set C(x){ C = x }, $, ev, pv, setV, linhas, rv, P, nval, sliders, critical, critFar, zoneOf, critApprox,
  fmtP, fmtR, pct, pp, meur, nf, nfg, esc, css, rgba, short, TIPO, verdict, quick, full, update, go, setFocus, setGroup, surfData, tangent, draw3, draw2, gridZ, stopAnim,
  isBase, resetBase, withOv, axisFmt, ticks, ctxOf, openProd, snap }));
})();
