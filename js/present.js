/* Viabilidade de Projetos — modo apresentação, «E se…?» e ecrã (projetor/portátil).
   Os passos constroem-se a partir do modelo aberto: nada aqui é específico de um projeto,
   exceto o passo do processo produtivo, que só aparece quando a app traz esse simulador. */
(() => {
'use strict';
const V = window.VP; if(!V) return;
const $ = V.$, esc = V.esc;
let SL = [], cur = 0, open = false, ORDER = [], CRIT = null, askId = null, scr = 'portatil';
const strip = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
const typing = e => { const t = e.target; return t && (t.tagName === 'INPUT' && t.type !== 'range' || t.tagName === 'TEXTAREA' || t.tagName === 'SELECT' || t.isContentEditable); };
const projName = () => (V.M && V.M.titulo) || V.FILE.replace(/\.(xlsx|xlsm)$/i, '').replace(/[_]+/g, ' ').trim() || 'O projeto';

/* ---------- ecrã: projetor (claro, letra grande) ou portátil (tema do sistema) ---------- */
function setScreen(m){
  scr = m; const h = document.documentElement;
  if(m === 'projetor'){ h.dataset.theme = 'light'; h.classList.add('proj'); } else { delete h.dataset.theme; h.classList.remove('proj'); }
  $('scrL').textContent = m === 'projetor' ? 'Projetor' : 'Portátil';
  [$('scrBtn'), $('pScr')].forEach(b => { b.classList.toggle('on', m === 'projetor'); b.title = m === 'projetor' ? 'Ecrã: projetor (claro, letra grande). Clica para portátil' : 'Ecrã: portátil. Clica para projetor (claro, letra grande)'; });
  if(V.M){ V.full(); if(open) paint(true); }
}
$('scrBtn').addEventListener('click', () => setScreen(scr === 'projetor' ? 'portatil' : 'projetor'));
$('pScr').addEventListener('click', () => setScreen(scr === 'projetor' ? 'portatil' : 'projetor'));

/* ---------- números ---------- */
const M = () => V.M;
const valTxt = v => V.fmtR(M().principal, v);
function deltaTxt(e){ const b = M().base0; if(!b || V.isBase()) return '';
  const d = e.v - b.v; return '<span class="' + (d >= 0 ? 'up' : 'dn') + '">' + (d >= 0 ? '+' : '−') + esc(V.meur(Math.abs(d))) + '</span> face ao caso base'; }
function torItems(list, dl){ const v0 = V.ev().v;
  return list.map(p => { const x = V.pv(p), d = p.dShock ? p.dShock*dl/0.1 : x === 0 ? dl*(p.max-p.min) : Math.abs(x)*dl;
    return {p, x, lo: x - d, hi: x + d, a: V.ev({[p.id]: x - d}).v, b: V.ev({[p.id]: x + d}).v, v0}; }); }
function rankParams(){ const list = V.sliders().filter(p => p !== M().horizonte);
  return torItems(list, 0.1).map(it => Object.assign(it, {span: Math.abs(it.b - it.a)})).sort((x, y) => y.span - x.span).map(it => it.p); }
function crits(){ // valor crítico e margem dos parâmetros mais importantes (só nos recálculos completos)
  // choques (folha Risco): a margem é a distância ao valor crítico, medida em choques típicos (1 choque típico = 10%)
  return ORDER.slice(0, 8).map(p => { const cr = V.critical(p), x = V.pv(p), m = cr == null ? null : p.dShock ? (x - cr)/p.dShock*0.1 : x === 0 ? null : (x - cr)/x;
    return {p, x, cr, m, far: V.critFar(p), down: cr != null && cr < x}; }); }
const mTxt = c => c.m == null ? '—' : c.p.dShock ? V.fmtP(c.p, Math.abs(c.cr - c.x)).replace(/^\+/, '') : V.nf(Math.abs(c.m)*100, Math.abs(c.m) < 0.1 ? 1 : 0) + '%';
const tipoOf = p => p.tipo === 'controlavel' ? 'cond' : p.tipo === 'mercado' ? 'risk' : 'anl';

/* ---------- barra de cima: critério em direto ---------- */
function paintMet(){
  const e = V.ev(), m = M(), vd = V.verdict();
  $('pMet').innerHTML = '<div><span>' + esc(m.principal.nome) + '</span><b style="color:' + (e.v >= 0 ? V.css('--good') : V.css('--bad')) + '">' + esc(valTxt(e.v)) + '</b></div>' +
    (m.tir ? '<div><span>' + esc(m.tir.nome) + '</span><b>' + (isFinite(e.t) ? V.pct(e.t) : '—') + '</b></div>' : '') +
    '<div class="pv"><i style="background:' + vd.col + '"></i>' + esc(vd.label) + '</div>';
  $('pBase').disabled = V.isBase();
}

/* ---------- passos ---------- */
const SLIDES = {
  res: { t: 'Resultado', build(el){
      const m = M(), ks = (m.kpis || []).filter(r => r !== m.principal && r !== m.taxa && r !== m.tir).slice(0, 4);
      el.innerHTML = '<div class="s-res"><div class="eyebrow">Avaliação do projeto</div><h1>' + esc(projName()) + '</h1>' +
        '<div class="hero"><div class="lbl">' + esc(m.principal.nome) + '</div><div class="num" id="rV"></div><div class="dl" id="rD"></div></div>' +
        '<div class="tiles">' + (m.tir ? '<div class="tile"><span>' + esc(m.tir.nome) + '</span><b id="rT"></b><small id="rTs"></small></div>' : '') +
        (m.taxa ? '<div class="tile"><span>' + esc(m.taxa.nome) + '</span><b id="rK"></b><small>custo de oportunidade do capital</small></div>' : '') +
        ks.map((r, i) => '<div class="tile"><span>' + esc(r.nome) + '</span><b id="rX' + i + '"></b></div>').join('') + '</div>' +
        '<div class="vd" id="rVd"></div>' + (m.series && m.series.rows.length ? '<div class="rser"><div class="rst" id="rST"></div><div class="rsb" id="rSB"></div></div>' : '') + '</div>';
      el._ks = ks; },
    upd(el){ const e = V.ev(), m = M(), vd = V.verdict();
      $('rV').textContent = valTxt(e.v); $('rV').style.color = e.v >= 0 ? V.css('--good') : V.css('--bad');
      $('rD').innerHTML = deltaTxt(e) || (m.taxa ? 'à taxa de ' + V.pct(e.k) : '');
      if(m.tir){ $('rT').textContent = isFinite(e.t) ? V.pct(e.t) : 'não existe'; $('rTs').textContent = m.taxa && isFinite(e.t) ? 'margem de ' + V.pp(e.t - e.k) + ' sobre a taxa' : ''; }
      if(m.taxa) $('rK').textContent = V.pct(e.k);
      el._ks.forEach((r, i) => $('rX' + i).textContent = V.fmtR(r, V.rv(r)));
      $('rVd').innerHTML = '<i style="background:' + vd.col + '"></i><b>' + esc(vd.label) + '</b><span>' + esc(vd.sub) + '</span>';
      if($('rSB')){ const sr = m.series, row = sr.rows[0], B = V.BOOK; let vals = row.cells.map(c => V.nval(B.value(c.sheet, c.r, c.c))), labs = sr.labels.map(l => l == null ? '' : String(l)); if(new Set(labs).size < labs.length/2) labs = labs.map((_, i) => String(i));
        let last = vals.length - 1; while(last > 0 && !(Math.abs(vals[last]) > 1e-9)) last--; vals = vals.slice(0, last + 1); labs = labs.slice(0, last + 1);
        const mx = Math.max(1, ...vals.filter(isFinite).map(Math.abs)), f = V.axisFmt(m.principal);
        $('rST').textContent = row.nome; $('rSB').innerHTML = vals.map((v, i) => '<div class="rb"><div class="rbp"><i class="' + (v >= 0 ? 'up' : 'dn') + '" style="height:' + (Math.abs(v)/mx*34) + '%;' + (v >= 0 ? 'bottom:50%' : 'top:50%') + '"></i><em style="' + (v >= 0 ? 'bottom:calc(50% + ' + (Math.abs(v)/mx*34) + '% + 2px)' : 'top:calc(50% + ' + (Math.abs(v)/mx*34) + '% + 2px)') + '">' + esc(f(v)) + '</em></div><span>' + esc(labs[i]) + '</span></div>').join(''); } } },

  pesos: { t: 'O que mais pesa', build(el){
      const top = ORDER.slice(0, 6);
      el.innerHTML = '<div class="s-head"><h2>O que mais mexe no ' + esc(M().principal.nome) + '</h2><p>' + (M().profile === 'risco' ? 'Cada barra mostra o ' + esc(M().principal.nome) + ' com o choque da folha Risco nos dois sentidos: ±10% em preços, quantidades e CAPEX, ±0,5 p.p. nas taxas, ±15 dias no PMR' : 'Cada barra mostra o ' + esc(M().principal.nome) + ' com o pressuposto 10% abaixo (cor clara) e 10% acima (cor forte)') + '. Arrasta as barras da esquerda para testar ao vivo.</p></div>' +
        '<div class="tor">' + top.map(p => '<div class="trow" style="--c:' + p.col + '"><div class="tn"><b>' + esc(p.nome) + '</b><div class="tsl"><input type="range" data-p="' + esc(p.id) + '" min="' + p.min + '" max="' + p.max + '" step="' + p.step + '" aria-label="' + esc(p.nome) + '"><output data-o="' + esc(p.id) + '"></output></div></div>' +
          '<div class="tb" data-b="' + esc(p.id) + '"><i class="lo"></i><i class="hi"></i><span class="la"></span><span class="lb"></span></div></div>').join('') +
        '<div class="taxis"><span id="tAx0"></span><em id="tAxV"></em><span id="tAx1"></span></div></div>';
      bindRanges(el); },
    upd(el, heavy){ syncRanges(el); if(!heavy && el._items) return;
      const items = torItems(ORDER.slice(0, 6), 0.1); el._items = items; const v0 = V.ev().v;
      const all = items.flatMap(i => [i.a, i.b]).concat([v0]).filter(isFinite); let mn = Math.min(...all), mx = Math.max(...all);
      const z0 = mn <= 0 && mx >= 0; const pd = (mx - mn)*0.06 || 1; mn -= pd; mx += pd; const X = v => (v - mn)/((mx - mn) || 1)*100, f = V.axisFmt(M().principal);
      items.forEach(it => { const b = el.querySelector('[data-b="' + CSS.escape(it.p.id) + '"]'), lo = b.querySelector('.lo'), hi = b.querySelector('.hi');
        const seg = (n, v) => { n.style.left = Math.min(X(v), X(v0)) + '%'; n.style.width = Math.abs(X(v) - X(v0)) + '%'; };
        seg(lo, it.a); seg(hi, it.b);
        const la = b.querySelector('.la'), lb = b.querySelector('.lb'), left = it.a < it.b ? [la, it.a] : [lb, it.b], right = it.a < it.b ? [lb, it.b] : [la, it.a];
        left[0].style.left = ''; left[0].style.right = (100 - Math.min(X(it.a), X(it.b))) + '%'; left[0].textContent = f(left[1]); left[0].className = it.a < it.b ? 'la l' : 'lb l';
        right[0].style.right = ''; right[0].style.left = Math.max(X(it.a), X(it.b)) + '%'; right[0].textContent = f(right[1]); right[0].className = it.a < it.b ? 'lb r' : 'la r'; });
      el.style.setProperty('--x0', X(v0) + '%'); el.style.setProperty('--z', X(0) + '%'); el.querySelector('.tor').classList.toggle('noz', !z0);
      $('tAx0').textContent = f(mn + pd); $('tAx1').textContent = f(mx - pd); $('tAxV').textContent = 'atual: ' + valTxt(v0); $('tAxV').style.left = X(v0) + '%'; } },

  crit: { t: 'Até onde aguenta', build(el){
      el.innerHTML = '<div class="s-head"><h2>Até onde o projeto aguenta</h2><p>Para cada pressuposto: o valor que põe o ' + esc(M().principal.nome) + ' a zero, com os outros fixos. Do mais apertado para o mais folgado.</p></div><div class="crits" id="cGrid"></div>'; },
    upd(el, heavy){ if(!heavy && el._done) return; el._done = true; CRIT = crits();
      const list = CRIT.slice().sort((a, b) => (a.m == null ? 9 : Math.abs(a.m)) - (b.m == null ? 9 : Math.abs(b.m)));
      $('cGrid').innerHTML = list.map(c => { const p = c.p, k = tipoOf(p), mg = c.m == null ? null : Math.abs(c.m);
        const tag = k === 'cond' ? 'condição' : k === 'risk' ? 'risco' : 'escolha';
        const say = c.cr == null ? 'Não anula o ' + esc(M().principal.nome) + ' dentro de valores plausíveis.' :
          'O ' + esc(M().principal.nome) + ' fica a zero se ' + (c.down ? 'descer' : 'subir') + ' até <b>' + esc(V.fmtP(p, c.cr)) + '</b>' + (c.far ? ' (fora da barra)' : '') + '.';
        return '<div class="cc ' + k + '" style="--c:' + p.col + '"><div class="ch"><b>' + esc(p.nome) + '</b><span class="tg">' + tag + '</span></div>' +
          '<div class="cn"><div><span>hoje</span><b>' + esc(V.fmtP(p, c.x)) + '</b></div><div><span>margem</span><b class="' + (mg != null && mg < 0.15 ? 'dn' : '') + '">' + esc(mTxt(c)) + '</b></div></div>' +
          '<div class="cg"><i style="width:' + (mg == null ? 100 : Math.min(100, mg*100)) + '%"></i></div><p>' + say + '</p></div>'; }).join(''); } },

  lin: { t: 'A 3.ª linha', build(el){
      el.innerHTML = '<div class="s-head"><h2>Vale a pena a 3.ª linha de prensagem?</h2><p>O mesmo modelo calculado duas vezes, com os choques que estiverem nas barras: sem e com a 3.ª linha a partir do ano 4.</p></div>' +
        '<div class="s-lin"><div class="lc" id="l2"></div><div class="lop"><span>valor da opção</span><b id="lD"></b><small id="lDs"></small></div><div class="lc" id="l3"></div></div><div class="lrows" id="lR"></div>'; },
    upd(el){ const c = V.linhas(); if(!c) return; const m = M(), f = v => valTxt(v), cell = (id, k) => { const x = c[k];
        $(id).innerHTML = '<div class="ln">' + (k === 'a' ? '2 linhas' : '3 linhas') + (c.cur === (k === 'a' ? 2 : 3) ? ' <em>ativo</em>' : '') + '</div><div class="lv ' + (x.v >= 0 ? 'up' : 'dn') + '">' + esc(f(x.v)) + '</div>' + (m.tir ? '<div class="lt">' + esc(m.tir.nome) + ' ' + (isFinite(x.t) ? V.pct(x.t) : '—') + '</div>' : ''); };
      cell('l2', 'a'); cell('l3', 'b'); const d = c.b.v - c.a.v;
      $('lD').textContent = (d >= 0 ? '+' : '−') + V.meur(Math.abs(d)); $('lD').className = d >= 0 ? 'up' : 'dn';
      $('lDs').textContent = d >= 0 ? 'a 3.ª linha cria valor (VAL3 − VAL2)' : 'a 3.ª linha destrói valor (VAL3 − VAL2)';
      $('lR').innerHTML = c.rows.map(r => '<div><span>' + esc(r.nome) + '</span><b>' + esc(V.fmtR(r.r, r.a)) + '</b><b>' + esc(V.fmtR(r.r, r.b)) + '</b></div>').join(''); } },

  sup: { t: 'A superfície', build(el){
      const [x, y] = ORDER; el.innerHTML = '<div class="s-head"><h2>Os dois pressupostos que mais pesam, ao mesmo tempo</h2><p id="sCap"></p></div><div class="s-sup"><canvas id="pCv"></canvas>' +
        '<div class="ssl">' + [x, y].filter(Boolean).map((p, i) => '<label style="--c:' + p.col + '"><span>' + (i ? 'y' : 'x') + ' · ' + esc(p.nome) + '</span><input type="range" data-p="' + esc(p.id) + '" min="' + p.min + '" max="' + p.max + '" step="' + p.step + '"><output data-o="' + esc(p.id) + '"></output></label>').join('') + '</div></div>';
      bindRanges(el); const cv = $('pCv'); let drag = null;
      cv.addEventListener('pointerdown', e => { drag = [e.clientX, e.clientY]; cv.setPointerCapture(e.pointerId); });
      cv.addEventListener('pointermove', e => { if(!drag) return; V.S.cam.yaw += (e.clientX - drag[0])*.01; V.S.cam.pitch = Math.max(.12, Math.min(1.35, V.S.cam.pitch + (e.clientY - drag[1])*.01)); drag = [e.clientX, e.clientY]; drawSup(); });
      ['pointerup', 'pointercancel'].forEach(t => cv.addEventListener(t, () => drag = null)); },
    enter(){ const [x, y] = ORDER; if(x && y){ V.S.ax.x = x.id; V.S.ax.y = y.id; } camNew = true; },
    upd(el){ syncRanges(el); drawSup(); } },

  prod: { t: 'Processo produtivo', build(el){
      el.innerHTML = '<div class="s-prod"><iframe id="pProdF" title="Processo produtivo" loading="lazy"></iframe></div>';
      const f = $('pProdF'); f.addEventListener('load', () => f.contentWindow && f.contentWindow.postMessage({vpTheme: document.documentElement.dataset.theme || ''}, '*'));
      if(window.VP_PROD_HTML) f.srcdoc = window.VP_PROD_HTML; else f.src = 'prod/processo.html'; },
    upd(){} },

  cen: { t: 'Cenários', build(el){
      const sc = M().scen; el.innerHTML = '<div class="s-head"><h2>Cenários</h2><p>Cada cenário é uma combinação coerente de pressupostos. As probabilidades vêm do separador Cenários e podem ser mudadas lá.</p></div>' +
        '<div class="scs">' + sc.names.map((n, i) => '<div class="sc"><div class="sn">' + esc(n) + '</div><div class="sp" id="scP' + i + '"></div><div class="sv" id="scV' + i + '"></div>' + (sc.desc[i] ? '<p>' + esc(sc.desc[i]) + '</p>' : '') + '</div>').join('') + '</div>' +
        '<div class="sline" id="scLine"></div><div class="sstats" id="scSt"></div>'; },
    upd(el, heavy){ if(!heavy && el._done) return; el._done = true; const m = M(), sc = m.scen, tot = V.S.prob.reduce((a, b) => a + b, 0) || 1, pr = V.S.prob.map(x => x/tot);
      const res = sc.names.map((n, i) => { const ov = {}; Object.keys(sc.values).forEach(id => { const v = sc.values[id][i]; if(typeof v === 'number') ov[id] = v; }); return V.withOv(ov, () => V.nval(V.rv(m.principal))); });
      const E = res.reduce((a, v, i) => a + pr[i]*v, 0), sd = Math.sqrt(res.reduce((a, v, i) => a + pr[i]*Math.pow(v - E, 2), 0)), pN = res.reduce((a, v, i) => a + (v < 0 ? pr[i] : 0), 0);
      const big = m.principal.fmt === 'eur' && res.some(v => Math.abs(v) >= 1e6), vt = v => big ? V.nf(v/1e6, 2) + ' M€' : valTxt(v);
      res.forEach((v, i) => { $('scP' + i).textContent = V.nf(pr[i]*100, 0) + '% de probabilidade'; $('scV' + i).textContent = vt(v); $('scV' + i).className = 'sv ' + (v >= 0 ? 'up' : 'dn'); });
      const all = res.concat([E, 0]); let mn = Math.min(...all), mx = Math.max(...all); const pd = (mx - mn)*0.08 || 1; mn -= pd; mx += pd; const X = v => (v - mn)/(mx - mn)*100;
      $('scLine').innerHTML = '<i class="z" style="left:' + X(0) + '%"><span>' + esc(m.principal.nome) + ' = 0</span></i>' + '<em style="left:' + X(E) + '%"><span>valor esperado</span></em>' + res.map((v, i) => '<b class="' + (v >= 0 ? 'up' : 'dn') + '" style="left:' + X(v) + '%;--s:' + (0.8 + pr[i]*1.4) + '"><span>' + esc(sc.names[i]) + '<small>' + esc(V.axisFmt(m.principal)(v)) + '</small></span></b>').join('');
      $('scSt').innerHTML = '<div><span>Valor esperado</span><b class="' + (E >= 0 ? 'up' : 'dn') + '">' + esc(valTxt(E)) + '</b></div><div><span>Desvio-padrão</span><b>' + esc(valTxt(sd)) + '</b></div><div><span>Probabilidade de ' + esc(m.principal.nome) + ' &lt; 0</span><b class="' + (pN > 0 ? 'dn' : 'up') + '">' + V.nf(pN*100, 0) + '%</b></div><div><span>Coeficiente de variação</span><b>' + (E !== 0 ? V.nf(sd/Math.abs(E), 2) : '—') + '</b></div>'; } },

  dec: { t: 'Recomendação', build(el){
      el.innerHTML = '<div class="s-dec"><div class="dvd" id="dV"></div><div class="dcols"><div><h3>Avançar se</h3><ul id="dC"></ul></div><div><h3>Riscos a acompanhar</h3><ul id="dR"></ul></div></div><div class="drs" id="dS"></div></div>'; },
    upd(el, heavy){ const m = M(), e = V.ev(), vd = V.verdict();
      $('dV').innerHTML = '<i style="background:' + vd.col + '"></i><div><b>' + esc(vd.label) + '</b><span>' + esc(m.principal.nome) + ' de ' + esc(valTxt(e.v)) + (m.tir && isFinite(e.t) ? ' · ' + esc(m.tir.nome) + ' de ' + V.pct(e.t) : '') + '</span></div>';
      if(!heavy && el._done) return; el._done = true; if(!CRIT || heavy) CRIT = crits();
      const line = c => '<li style="--c:' + c.p.col + '"><b>' + esc(c.p.nome) + '</b> ' + (c.cr == null ? 'sem valor crítico plausível' : (c.down ? 'não abaixo de ' : 'não acima de ') + '<b>' + esc(V.fmtP(c.p, c.cr)) + '</b>') + (c.m != null ? ' <span>margem ' + esc(mTxt(c)) + '</span>' : '') + '</li>';
      const by = k => CRIT.filter(c => tipoOf(c.p) === k || (k === 'cond' && tipoOf(c.p) === 'anl')).sort((a, b) => (a.m == null ? 9 : Math.abs(a.m)) - (b.m == null ? 9 : Math.abs(b.m))).slice(0, 4);
      const typed = CRIT.some(c => tipoOf(c.p) !== 'anl'), cols = el.querySelector('.dcols');
      if(!typed){ // o modelo não diz o que é controlável e o que é de mercado: uma só lista
        cols.classList.add('one'); el.querySelector('.dcols h3').textContent = 'Para o ' + M().principal.nome + ' continuar positivo';
        const all = CRIT.filter(c => c.cr != null).sort((a, b) => (a.m == null ? 9 : Math.abs(a.m)) - (b.m == null ? 9 : Math.abs(b.m))).slice(0, 6);
        $('dC').innerHTML = all.map(line).join('') + '<li class="mut">Para separar condições de riscos, preenche a coluna Tipo (controlável ou mercado) na folha Parametros.</li>'; $('dR').innerHTML = ''; }
      else { const cs = by('cond'), rs = by('risk');
        $('dC').innerHTML = cs.length ? cs.map(line).join('') : '<li class="mut">Sem pressupostos controláveis marcados no modelo.</li>';
        $('dR').innerHTML = rs.length ? rs.map(line).join('') : '<li class="mut">Sem pressupostos de mercado marcados no modelo.</li>'; }
      $('dS').innerHTML = (m.restr || []).map(r => { const ok = V.rv(r) === true; return '<span class="' + (ok ? 'ok' : 'ko') + '">' + (ok ? '✓ ' : '✗ ') + esc(r.nome) + '</span>'; }).join(''); } }
};

/* barras dentro dos passos: mexem no modelo como as da app */
function bindRanges(el){ el.querySelectorAll('input[data-p]').forEach(r => { const p = V.P(r.dataset.p);
  r.addEventListener('input', () => { V.stopAnim(); V.setV(p, +r.value); V.update(); }); }); syncRanges(el); }
function syncRanges(el){ el.querySelectorAll('input[data-p]').forEach(r => { const p = V.P(r.dataset.p), x = V.pv(p); if(+r.value !== x) r.value = x;
  const o = el.querySelector('output[data-o="' + CSS.escape(p.id) + '"]'); if(o) o.textContent = V.fmtP(p, x); }); }
let camNew = false;
function drawSup(){ const cv = $('pCv'); if(!cv) return; const sd = V.surfData(); if(!sd) return;
  if(camNew){ camNew = false; const G = V.gridZ(sd), mx = Math.floor(sd.nx/2), my = Math.floor(sd.ny/2), gx = G[sd.nx][my] - G[0][my], gy = G[mx][sd.ny] - G[mx][0];
    if(Math.abs(gx) + Math.abs(gy) > 0) V.S.cam = {yaw: Math.atan2(gx, gy) - 0.5, pitch: 0.5}; }
  const h = Math.max(260, Math.min(cv.parentElement.clientHeight - 8, window.innerHeight - 260)); const tg = V.tangent(); V.draw3(cv, h, sd, tg, {noTan: true});
  const a = tg.a.p, b = tg.b.p, f = q => V.meur(q).replace(' €', ''); $('sCap').innerHTML = 'Cada ponto da superfície é o ' + esc(M().principal.nome) + ' para uma combinação de <b style="color:' + sd.dx.col + '">' + esc(sd.dx.nome) + '</b> e <b style="color:' + sd.dy.col + '">' + esc(sd.dy.nome) + '</b>. A linha escura é ' + esc(M().principal.nome) + ' = 0 e o ponto vermelho é o caso atual. Arrasta para rodar.'; }

/* ---------- navegação ---------- */
function slideList(){ const m = M(), l = ['res']; if(ORDER.length) l.push('pesos', 'crit');
  if(m.linhas) l.push('lin');
  if(ORDER.length >= 2) l.push('sup');
  if(window.VP_PROD_HTML || document.getElementById('prodF')) l.push('prod');
  if(m.scen) l.push('cen'); l.push('dec'); return l; }
function paint(heavy){ if(!open) return; const id = SL[cur], sd = SLIDES[id], el = $('pStage').querySelector('[data-s="' + id + '"]');
  if(!el._built){ sd.build(el); el._built = true; } paintMet(); sd.upd(el, heavy); }
function goSlide(i){ if(!open) return; cur = Math.max(0, Math.min(SL.length - 1, i));
  $('pStage').querySelectorAll('.slide').forEach((s, k) => s.classList.toggle('on', k === cur));
  $('pDots').querySelectorAll('button').forEach((b, k) => { b.classList.toggle('on', k === cur); b.setAttribute('aria-current', k === cur ? 'step' : 'false'); });
  $('pNum').textContent = (cur + 1) + ' / ' + SL.length; $('pTtl').textContent = SLIDES[SL[cur]].t;
  $('pPrev').disabled = cur === 0; $('pNext').disabled = cur === SL.length - 1;
  $('pres').classList.toggle('on-prod', SL[cur] === 'prod');
  const sd = SLIDES[SL[cur]]; if(sd.enter) sd.enter(); closeAsk(); paint(true); }
function openPres(){ if(!V.M) return; V.stopAnim(); ORDER = rankParams(); CRIT = null; SL = slideList(); open = true;
  $('pStage').innerHTML = SL.map(id => '<section class="slide" data-s="' + id + '"></section>').join('');
  $('pDots').innerHTML = SL.map((id, k) => '<button type="button" title="' + esc(SLIDES[id].t) + '" aria-label="' + (k + 1) + '. ' + esc(SLIDES[id].t) + '"></button>').join('');
  $('pres').hidden = false; document.body.classList.add('presenting');
  const fe = document.documentElement; if(fe.requestFullscreen && !document.fullscreenElement) fe.requestFullscreen().catch(() => {});
  goSlide(0); $('pNext').focus(); }
function closePres(){ open = false; $('pres').hidden = true; document.body.classList.remove('presenting'); closeAsk(); $('pStage').innerHTML = '';
  if(document.fullscreenElement && document.exitFullscreen) document.exitFullscreen().catch(() => {}); V.C = {}; V.full(); }
$('presBtn').addEventListener('click', openPres);
$('pX').addEventListener('click', closePres);
$('pPrev').addEventListener('click', () => goSlide(cur - 1));
$('pNext').addEventListener('click', () => goSlide(cur + 1));
$('pDots').addEventListener('click', e => { const b = e.target.closest('button'); if(b) goSlide([...$('pDots').children].indexOf(b)); });
$('pBase').addEventListener('click', () => { V.resetBase(); });
$('pAsk').addEventListener('click', () => openFind());
window.addEventListener('resize', () => { if(open && SL[cur] === 'sup') drawSup(); });

/* ---------- «E se…?»: procurar um pressuposto e mexer nele ---------- */
let FL = [], fi = 0;
function openFind(){ if(!V.M) return; $('find').hidden = false; $('findIn').value = ''; listFind(); setTimeout(() => $('findIn').focus(), 0); }
function closeFind(){ $('find').hidden = true; }
function listFind(){ const q = strip($('findIn').value.trim()), all = V.M.params.filter(p => !p.fixo);
  FL = (q ? all.filter(p => strip(p.nome + ' ' + (p.grupo || '') + ' ' + p.id).includes(q)) : (ORDER.length ? ORDER.concat(all.filter(p => !ORDER.includes(p))) : all)).slice(0, 12); fi = 0;
  $('findList').innerHTML = FL.length ? FL.map((p, i) => '<button type="button" role="option" data-i="' + i + '" style="--c:' + p.col + '"><b>' + esc(p.nome) + '</b><span>' + esc(V.fmtP(p, V.pv(p))) + '</span><small>' + esc((p.grupo && p.grupo !== 'Geral' ? p.grupo + ' · ' : '') + (V.TIPO[p.tipo] || p.tipo || 'parâmetro')) + '</small></button>').join('') : '<p class="none">Nenhum pressuposto com esse nome.</p>';
  hiFind(); }
function hiFind(){ $('findList').querySelectorAll('button').forEach((b, i) => { b.classList.toggle('on', i === fi); b.setAttribute('aria-selected', i === fi); if(i === fi) b.scrollIntoView({block: 'nearest'}); }); }
function pick(p){ closeFind(); if(!p) return;
  if(open){ openAsk(p); return; }
  V.go('modelo'); V.setGroup('*'); if(!p.opts) { V.setFocus(p.id); V.full(); }
  const el = document.getElementById('prm-' + p.id); if(el){ el.scrollIntoView({block: 'center', behavior: 'smooth'}); el.classList.add('flash'); setTimeout(() => el.classList.remove('flash'), 1600); const r = document.getElementById('r-' + p.id); if(r) setTimeout(() => r.focus({preventScroll: true}), 350); } }
$('findIn').addEventListener('input', listFind);
$('findIn').addEventListener('keydown', e => { if(e.key === 'ArrowDown'){ fi = Math.min(FL.length - 1, fi + 1); hiFind(); e.preventDefault(); } else if(e.key === 'ArrowUp'){ fi = Math.max(0, fi - 1); hiFind(); e.preventDefault(); } else if(e.key === 'Enter'){ pick(FL[fi]); e.preventDefault(); } });
$('findList').addEventListener('click', e => { const b = e.target.closest('[data-i]'); if(b) pick(FL[+b.dataset.i]); });
$('find').addEventListener('click', e => { if(e.target === $('find')) closeFind(); });
$('askBtn').addEventListener('click', openFind);

// cartão «E se…?» dentro da apresentação: uma barra grande e o efeito no critério
function openAsk(p){ askId = p.id; const b = $('pAskBox'); b.hidden = false; b.style.setProperty('--c', p.col);
  b.innerHTML = '<div class="ah"><b>E se… ' + esc(p.nome) + '?</b><button type="button" class="act" id="aX" aria-label="Fechar"><svg viewBox="0 0 24 24"><path d="M6 6l12 12M18 6L6 18"/></svg></button></div>' +
    (p.opts ? '<div class="aopts">' + p.opts.map(o => '<button type="button" data-v="' + o.v + '">' + esc(o.label) + '</button>').join('') + '</div>' :
      '<div class="arow"><span>' + esc(V.fmtP(p, p.min)) + '</span><input type="range" id="aR" min="' + p.min + '" max="' + p.max + '" step="' + p.step + '" aria-label="' + esc(p.nome) + '"><span>' + esc(V.fmtP(p, p.max)) + '</span></div>') +
    '<div class="aout"><div><span>' + esc(p.nome) + '</span><b id="aP"></b><small id="aPb"></small></div><div><span>' + esc(M().principal.nome) + '</span><b id="aV"></b><small id="aVd"></small></div>' + (M().tir ? '<div><span>' + esc(M().tir.nome) + '</span><b id="aT"></b></div>' : '') + '</div><p class="acr" id="aC"></p>';
  $('aX').addEventListener('click', closeAsk);
  if(p.opts) b.querySelectorAll('[data-v]').forEach(x => x.addEventListener('click', () => { V.setV(p, +x.dataset.v); V.full(); }));
  else $('aR').addEventListener('input', e => { V.stopAnim(); V.setV(p, +e.target.value); V.update(); });
  paintAsk(true); if($('aR')) $('aR').focus(); }
function closeAsk(){ askId = null; const b = $('pAskBox'); if(b){ b.hidden = true; b.innerHTML = ''; } }
function paintAsk(heavy){ if(!askId) return; const p = V.P(askId), x = V.pv(p), e = V.ev();
  if($('aR') && +$('aR').value !== x) $('aR').value = x;
  $('aP').textContent = V.fmtP(p, x); $('aPb').textContent = x === p.base ? 'caso base' : 'caso base: ' + V.fmtP(p, p.base);
  $('aV').textContent = valTxt(e.v); $('aV').style.color = e.v >= 0 ? V.css('--good') : V.css('--bad'); $('aVd').innerHTML = deltaTxt(e);
  if($('aT')) $('aT').textContent = isFinite(e.t) ? V.pct(e.t) : '—';
  if(heavy && !p.opts){ const cr = V.critical(p); $('aC').innerHTML = cr == null ? 'Sozinho, este pressuposto não põe o ' + esc(M().principal.nome) + ' a zero dentro de valores plausíveis.' : 'Sozinho, põe o ' + esc(M().principal.nome) + ' a zero em <b>' + esc(V.fmtP(p, cr)) + '</b>' + (V.critFar(p) ? ' (fora da barra)' : '') + '.'; }
  if(p.opts) $('pAskBox').querySelectorAll('[data-v]').forEach(o => o.classList.toggle('on', +o.dataset.v === x)); }

/* ---------- teclado ---------- */
document.addEventListener('keydown', e => {
  if(!$('find').hidden){ if(e.key === 'Escape'){ closeFind(); e.preventDefault(); } return; }
  if(e.key === '/' && !typing(e) && V.M && !e.ctrlKey && !e.metaKey){ openFind(); e.preventDefault(); return; }
  if(!open) return;
  if(e.key === 'Escape'){ if(askId) closeAsk(); else closePres(); e.preventDefault(); return; }
  if(typing(e)) return;
  if(e.target && e.target.type === 'range' && (e.key === 'ArrowLeft' || e.key === 'ArrowRight')) return;
  if(e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' '){ goSlide(cur + 1); e.preventDefault(); }
  else if(e.key === 'ArrowLeft' || e.key === 'PageUp'){ goSlide(cur - 1); e.preventDefault(); }
  else if(e.key === 'Home'){ goSlide(0); e.preventDefault(); } else if(e.key === 'End'){ goSlide(SL.length - 1); e.preventDefault(); }
  else if(e.key === 'b' || e.key === 'B'){ V.resetBase(); e.preventDefault(); }
});
document.addEventListener('fullscreenchange', () => { if(open && SL[cur] === 'sup') setTimeout(drawSup, 60); });

/* ---------- ganchos chamados pela app ---------- */
window.VPP = {
  quick(){ if(!open) return; paintMet(); paint(false); paintAsk(false); },
  full(){ if(!open) return; paintMet(); paint(true); paintAsk(true); },
  open: openPres, close: closePres, find: openFind, setScreen
};
})();
