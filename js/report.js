/* Reports: preview in the page, download as PDF (jsPDF), Word (docx) or Excel (SheetJS). */
(function () {
'use strict';
const X = window.FFS, $ = id => document.getElementById(id);
let RL = 'en';
const rt = (k, v) => { let s = (X.I18N[RL] && X.I18N[RL][k]) || X.I18N.en[k] || k; if (v) for (const x in v) s = s.split('{' + x + '}').join(v[x]); return s; };
const rtv = v => { if (RL === 'en' || !window.I18N_VALUES[RL]) return v; const d = window.I18N_VALUES[RL]; if (d[v]) return d[v]; const m = String(v).match(/^(.*) \(([A-Z]{3})\)$/); if (m && d[m[1]]) return d[m[1]] + ' (' + m[2] + ')'; return d[X.actKey(v)] || v; };
// sentences for the narrative sections of the report
const NARR = {
  en: { h_reach: 'Who was trained', h_act: 'How people were trained', h_where: 'Where the work took place', h_time: 'Change over time', h_part: 'Partners and funding', and: ' and ',
    reach_1: 'In total, {tr} people took part in FFS activities: {fem} women and {male} men.',
    reach_more: 'Women made up {pw} of participants, more than half.', reach_eq: 'Women and men took part in almost equal numbers (women: {pw}).',
    reach_less: 'Women made up {pw} of participants, so reaching more women remains an area to strengthen.',
    reach_tot: 'Alongside farmers, {n} facilitators and master trainers were trained, building the local capacity needed to run new schools.',
    act_1: 'Most people were reached through {a} ({n} individuals, {s} of everyone trained).', act_2: 'It was followed by {a} ({n} individuals).',
    act_ffs: 'Counting the schools themselves, {a} accounted for {n} FFS running ({s} of the total).',
    act_sec: 'By sector of production, {s1} accounted for {p1} of the people trained{rest}.', act_sec2: ', followed by {s2} ({p2})',
    where_g: 'Activities reached {ctry} countries and {dist} districts.', where_c: 'In {scope}, activities reached {a1} provinces or regions and {dist} districts.',
    where_2: 'The {lvl} with the most FFS running were {list}{share}.', where_sh: ', which together account for {sh} of all FFS', lvl_c: 'countries', lvl_a: 'provinces or regions',
    time_1: 'The number of FFS running went from {a} in {y0} to {b} in {y1}{chg}.', time_tr: 'Over the same years, the number of people trained went from {a} to {b}.',
    time_peak: 'Activity peaked in {y}, with {n} FFS running and {t} people trained.',
    part_1: 'The work was delivered through {proj} projects supported by {don} donors.', part_2: '{d} supported the largest number of people trained ({n}){more}.', part_2b: ', followed by {d} ({n})',
    part_ngo: '{i} international and {nn} national organizations worked as implementing partners.', part_proj: 'The project with the most FFS running was {p} ({t}), with {n} FFS.' },
  fr: { h_reach: 'Qui a été formé', h_act: 'Comment les personnes ont été formées', h_where: 'Où les activités ont eu lieu', h_time: 'Évolution dans le temps', h_part: 'Partenaires et financement', and: ' et ',
    reach_1: 'Au total, {tr} personnes ont participé aux activités des champs-écoles : {fem} femmes et {male} hommes.',
    reach_more: 'Les femmes représentent {pw} des participants, soit plus de la moitié.', reach_eq: 'Femmes et hommes ont participé en nombre presque égal (femmes : {pw}).',
    reach_less: 'Les femmes représentent {pw} des participants ; atteindre davantage de femmes reste un axe à renforcer.',
    reach_tot: 'En plus des producteurs, {n} facilitateurs et maîtres formateurs ont été formés, ce qui renforce les capacités locales pour ouvrir de nouveaux champs-écoles.',
    act_1: 'La plupart des personnes ont été atteintes par : {a} ({n} personnes, soit {s} de l’ensemble).', act_2: 'Vient ensuite : {a} ({n} personnes).',
    act_ffs: 'En nombre de champs-écoles, {a} compte {n} champs-écoles en cours ({s} du total).',
    act_sec: 'Par secteur de production, {s1} représente {p1} des personnes formées{rest}.', act_sec2: ', suivi de {s2} ({p2})',
    where_g: 'Les activités ont touché {ctry} pays et {dist} districts.', where_c: 'Au niveau de {scope}, les activités ont touché {a1} provinces ou régions et {dist} districts.',
    where_2: 'Les {lvl} comptant le plus de champs-écoles en cours sont {list}{share}.', where_sh: ', soit ensemble {sh} de tous les champs-écoles', lvl_c: 'pays', lvl_a: 'provinces ou régions',
    time_1: 'Le nombre de champs-écoles en cours est passé de {a} en {y0} à {b} en {y1}{chg}.', time_tr: 'Sur la même période, le nombre de personnes formées est passé de {a} à {b}.',
    time_peak: 'L’activité a culminé en {y}, avec {n} champs-écoles en cours et {t} personnes formées.',
    part_1: 'Le travail a été réalisé dans le cadre de {proj} projets soutenus par {don} bailleurs.', part_2: '{d} a soutenu le plus grand nombre de personnes formées ({n}){more}.', part_2b: ', suivi de {d} ({n})',
    part_ngo: '{i} organisations internationales et {nn} organisations nationales ont été partenaires de mise en œuvre.', part_proj: 'Le projet comptant le plus de champs-écoles est {p} ({t}), avec {n} champs-écoles.' },
  es: { h_reach: 'Quién se capacitó', h_act: 'Cómo se capacitó a las personas', h_where: 'Dónde se trabajó', h_time: 'Evolución en el tiempo', h_part: 'Socios y financiamiento', and: ' y ',
    reach_1: 'En total, {tr} personas participaron en actividades de escuelas de campo: {fem} mujeres y {male} hombres.',
    reach_more: 'Las mujeres representaron el {pw} de los participantes, más de la mitad.', reach_eq: 'Mujeres y hombres participaron en número casi igual (mujeres: {pw}).',
    reach_less: 'Las mujeres representaron el {pw} de los participantes; llegar a más mujeres sigue siendo un aspecto por reforzar.',
    reach_tot: 'Además de los agricultores, se capacitó a {n} facilitadores y formadores principales, lo que fortalece la capacidad local para abrir nuevas escuelas.',
    act_1: 'La mayoría de las personas se alcanzó mediante: {a} ({n} personas, el {s} del total).', act_2: 'Le siguió: {a} ({n} personas).',
    act_ffs: 'Contando las escuelas, {a} sumó {n} escuelas en curso ({s} del total).',
    act_sec: 'Por sector de producción, {s1} representó el {p1} de las personas capacitadas{rest}.', act_sec2: ', seguido de {s2} ({p2})',
    where_g: 'Las actividades llegaron a {ctry} países y {dist} distritos.', where_c: 'En {scope}, las actividades llegaron a {a1} provincias o regiones y {dist} distritos.',
    where_2: 'Los {lvl} con más escuelas en curso fueron {list}{share}.', where_sh: ', que juntos suman el {sh} de todas las escuelas', lvl_c: 'países', lvl_a: 'provincias o regiones',
    time_1: 'El número de escuelas en curso pasó de {a} en {y0} a {b} en {y1}{chg}.', time_tr: 'En los mismos años, el número de personas capacitadas pasó de {a} a {b}.',
    time_peak: 'La actividad alcanzó su punto máximo en {y}, con {n} escuelas en curso y {t} personas capacitadas.',
    part_1: 'El trabajo se realizó mediante {proj} proyectos apoyados por {don} donantes.', part_2: '{d} apoyó al mayor número de personas capacitadas ({n}){more}.', part_2b: ', seguido de {d} ({n})',
    part_ngo: '{i} organizaciones internacionales y {nn} nacionales actuaron como socios de ejecución.', part_proj: 'El proyecto con más escuelas en curso fue {p} ({t}), con {n} escuelas.' }
};
const nt = (k, v) => { let s = (NARR[RL] || NARR.en)[k] || NARR.en[k]; if (v) for (const x in v) s = s.split('{' + x + '}').join(v[x]); return s; };
const joinList = a => a.length < 2 ? a.join('') : a.slice(0, -1).join(', ') + nt('and') + a[a.length - 1];
function narrative(rows, o, s, scopeName, years, gy) {
  const out = [], pw = o.fem + o.male ? o.fem / (o.fem + o.male) : null;
  // who
  const r1 = [nt('reach_1', { tr: rn(o.tr), fem: rn(o.fem), male: rn(o.male) })];
  if (pw != null) r1.push(nt(pw >= 0.48 && pw <= 0.52 ? 'reach_eq' : pw > 0.5 ? 'reach_more' : 'reach_less', { pw: rp(pw) }));
  if (o.tot) r1.push(nt('reach_tot', { n: rn(o.tot) }));
  out.push({ h: nt('h_reach'), p: r1 });
  // how
  const ga = [...X.group(rows, r => r.act).entries()].sort((a, b) => b[1].trAll - a[1].trAll), all = ga.reduce((t, e) => t + e[1].trAll, 0), r2 = [];
  if (ga[0] && all) r2.push(nt('act_1', { a: rtv(ga[0][0]), n: rn(ga[0][1].trAll), s: rp(ga[0][1].trAll / all) }));
  if (ga[1] && ga[1][1].trAll) r2.push(nt('act_2', { a: rtv(ga[1][0]), n: rn(ga[1][1].trAll) }));
  const gf = ga.slice().sort((a, b) => b[1].ffs - a[1].ffs); if (gf[0] && o.ffs) r2.push(nt('act_ffs', { a: rtv(gf[0][0]), n: rn(gf[0][1].ffs), s: rp(gf[0][1].ffs / o.ffs) }));
  const gs = [...X.group(rows, r => r.sec).entries()].filter(e => e[1].tr > 0).sort((a, b) => b[1].tr - a[1].tr);
  if (gs[0] && o.tr) r2.push(nt('act_sec', { s1: rtv(gs[0][0]), p1: rp(gs[0][1].tr / o.tr), rest: gs[1] ? nt('act_sec2', { s2: rtv(gs[1][0]), p2: rp(gs[1][1].tr / o.tr) }) : '' }));
  if (r2.length) out.push({ h: nt('h_act'), p: r2, img: 'act' });
  // where
  const ctryScope = s.scope === 'country', r3 = [ctryScope ? nt('where_c', { scope: scopeName, a1: rn(o.a1.size), dist: rn(o.dist.size) }) : nt('where_g', { ctry: rn(o.ctry.size), dist: rn(o.dist.size) })];
  const gw = [...X.group(rows, ctryScope ? (r => r.a1 || null) : (r => r.ctry)).entries()].filter(e => e[1].ffs > 0).sort((a, b) => b[1].ffs - a[1].ffs).slice(0, 3);
  if (gw.length) { const sh = gw.reduce((t, e) => t + e[1].ffs, 0) / (o.ffs || 1);
    r3.push(nt('where_2', { lvl: nt(ctryScope ? 'lvl_a' : 'lvl_c'), list: joinList(gw.map(e => rtv(e[0]) + ' (' + rn(e[1].ffs) + ')')), share: gw.length > 1 ? nt('where_sh', { sh: rp(sh) }) : '' })); }
  out.push({ h: nt('h_where'), p: r3, img: 'map' });
  // when
  const yd = years.filter(y => gy.get(y) && (gy.get(y).ffs || gy.get(y).tr));   // first and last years with records
  if (yd.length > 1) {
    const g = y => gy.get(y) || X.total([]), a = yd[0], b = yd[yd.length - 1], fa = g(a).ffs, fb = g(b).ffs;
    const chg = fa ? ' (' + (fb >= fa ? '+' : '') + rp((fb - fa) / fa) + ')' : '';
    const r4 = [nt('time_1', { a: rn(fa), y0: a, b: rn(fb), y1: b, chg }), nt('time_tr', { a: rn(g(a).tr), b: rn(g(b).tr) })];
    const pk = yd.slice().sort((x, y) => g(y).ffs - g(x).ffs)[0]; if (g(pk).ffs) r4.push(nt('time_peak', { y: pk, n: rn(g(pk).ffs), t: rn(g(pk).tr) }));
    out.push({ h: nt('h_time'), p: r4, img: 'year' });
  }
  // who paid and who delivered
  const r5 = [nt('part_1', { proj: rn(o.proj.size), don: rn(o.donor.size) })];
  const gd = [...X.group(rows, r => r.donor).entries()].filter(e => e[0] !== 'Not specified' && e[1].tr > 0).sort((a, b) => b[1].tr - a[1].tr);
  if (gd[0]) r5.push(nt('part_2', { d: gd[0][0], n: rn(gd[0][1].tr), more: gd[1] ? nt('part_2b', { d: gd[1][0], n: rn(gd[1][1].tr) }) : '' }));
  if (o.ngoI.size || o.ngoN.size) r5.push(nt('part_ngo', { i: rn(o.ngoI.size), nn: rn(o.ngoN.size) }));
  const info = {}; rows.forEach(r => { if (r.proj) info[r.proj] = r.title; });
  const gp = [...X.group(rows, r => r.proj || null).entries()].sort((a, b) => b[1].ffs - a[1].ffs)[0];
  if (gp && gp[1].ffs) r5.push(nt('part_proj', { p: gp[0], t: String(info[gp[0]] || '').slice(0, 110), n: rn(gp[1].ffs) }));
  out.push({ h: nt('h_part'), p: r5 });
  return out;
}
const rloc = () => ({ en: 'en-GB', fr: 'fr-FR', es: 'es-ES' })[RL];
const rn = n => (n == null || isNaN(n)) ? '–' : Math.round(n).toLocaleString(rloc()).replace(/ /g, ' ');
const rp = n => (n == null || isNaN(n)) ? '–' : (n * 100).toLocaleString(rloc(), { maximumFractionDigits: 0 }).replace(/ /g, ' ') + (RL === 'en' ? '%' : ' %');

// the report follows the dashboard filters at the top of the page
function scopeOf() {
  const F = X.F, one = k => F[k].size === 1 ? [...F[k]][0] : null;
  if (F.country.size === 1) return { scope: 'country', which: one('country') };
  if (F.country.size > 1) return { scope: 'multi', which: [...F.country] };
  if (F.sub.size === 1) return { scope: 'sub', which: one('sub') };
  if (F.region.size === 1) return { scope: 'region', which: one('region') };
  if (F.region.size > 1) return { scope: 'multi', which: [...F.region] };
  return { scope: 'global', which: '' };
}
function filtersText() {
  const F = X.F, lab = { sector: 'f_sector', activity: 'f_activity', project: 'f_project', donor: 'f_donor', ptype: 'f_ptype' }, out = [];
  Object.keys(lab).forEach(k => { if (F[k].size) out.push(rt(lab[k]) + ': ' + [...F[k]].map(rtv).join(', ')); });
  if (F.sub.size && F.country.size) out.push(rt('f_sub') + ': ' + [...F.sub].map(rtv).join(', '));
  return out.join(' · ');
}
function scopeName(sc) {
  if (sc.scope === 'global') return rt('rep_scope_global');
  if (sc.scope === 'multi') return sc.which.length <= 4 ? sc.which.map(rtv).join(', ') : rt('rep_scope_sel', { n: sc.which.length });
  return rtv(sc.which);
}
function scopeLine() {
  if (!$('rScopeLine')) return;
  const keep = RL; RL = X.LANG; const sc = scopeOf(), f = filtersText();
  $('rScopeLine').innerHTML = `${X.esc(X.t('r_covers'))}: <b>${X.esc(scopeName(sc))}</b> · <b>${X.esc(perOf())}</b>${f ? ' · ' + X.esc(f) : ''}<br><span class="sub">${X.esc(X.t('r_change'))}</span>`;
  RL = keep;
}
function perOf() { const ys = X.selYears(), run = ys.every((y, i) => !i || y === ys[i - 1] + 1); return ys.length === 1 ? String(ys[0]) : run ? ys[0] + '–' + ys[ys.length - 1] : ys.join(', '); }
function init() {
  $('rLang').value = X.LANG;
  $('rPreview').onclick = preview;
  $('rPhotos').onchange = e => addPhotos(e.target.files);
  $('rHeader').onchange = e => addHeader(e.target.files[0]);
  $('rPdf').onclick = () => run(pdf); $('rDoc').onclick = () => run(word); $('rXls').onclick = () => run(xls);
  scopeLine();
}
// used by "Ask the data": set the dashboard filters, then the report follows them
function prefill(o) {
  const F = X.F; ['country', 'region', 'sub', 'activity', 'year'].forEach(k => F[k].clear());
  if (o.scope === 'country' && o.which) F.country.add(o.which);
  if (o.scope === 'region' && o.which) F.region.add(o.which);
  if (o.y0) X.META.years.filter(y => y >= o.y0 && y <= o.y1).forEach(y => F.year.add(y));
  (o.acts || []).forEach(a => F.activity.add(a));
  X.update();
}
function spec() {
  const sc = scopeOf(), ys = X.selYears();
  return Object.assign(sc, { rows: X.filtered(), years: ys, y0: ys[0], y1: ys[ys.length - 1], per: perOf(), lang: $('rLang').value });
}
const scopeOfName = s => scopeName(s);
function build(s) {
  RL = s.lang;
  const rows = s.rows;
  const o = X.total(rows), pw = X.mv(o, 'pw');
  const scopeName = scopeOfName(s), filt = filtersText();
  const years = s.years, gy = X.group(rows, r => r.y);
  const byYear = years.map(y => { const g = gy.get(y) || X.total([]); return [String(y), g.ffs, g.tr, X.mv(g, 'pw'), g.proj.size]; });
  const ga = [...X.group(rows, r => r.act).entries()].sort((a, b) => b[1].ffs - a[1].ffs || b[1].tr - a[1].tr);
  const byAct = ga.map(([k, g]) => [rtv(k), g.ffs, o.ffs ? g.ffs / o.ffs : null, g.trAll, g.fem + g.male ? g.fem / (g.fem + g.male) : null]);
  const areaKey = s.scope === 'country' ? (r => r.a1 || '–') : (r => r.ctry);
  const byArea = [...X.group(rows, areaKey).entries()].sort((a, b) => b[1].ffs - a[1].ffs || b[1].tr - a[1].tr).slice(0, 25).map(([k, g]) => [k, g.ffs, g.tr, X.mv(g, 'pw'), g.proj.size]);
  const pinfo = {}; rows.forEach(r => { if (r.proj) pinfo[r.proj] = [r.title, r.donor]; });
  const byProj = [...X.group(rows, r => r.proj || null).entries()].sort((a, b) => b[1].ffs - a[1].ffs || b[1].tr - a[1].tr).slice(0, 25).map(([k, g]) => [k, (pinfo[k][0] || '').slice(0, 90), pinfo[k][1], g.ffs, g.tr]);
  const per = s.per;
  const sum = [rt('rep_s1', { a: s.y0, b: s.y1, scope: scopeName, ffs: rn(o.ffs), tr: rn(o.tr), pw: rp(pw) }), rt('rep_s2', { ctry: rn(o.ctry.size), dist: rn(o.dist.size), proj: rn(o.proj.size) })];
  if (ga.length && o.ffs) sum.push(rt('rep_s3', { act: rtv(ga[0][0]), sh: rp(ga[0][1].ffs / o.ffs) }));
  const best = byYear.slice().sort((a, b) => b[1] - a[1])[0]; if (best && best[1] && years.length > 1) sum.push(rt('rep_s4', { y: best[0], n: rn(best[1]) }));
  if (o.tgt && o.tgtRep / o.tgt <= 2) sum.push(rt('rep_s5', { t: rn(o.tgt), r: rn(o.tgtRep), p: rp(o.tgtRep / o.tgt) }));
  const narr = narrative(rows, o, s, scopeName, years, gy);
  const today = new Date().toLocaleDateString(rloc(), { day: 'numeric', month: 'long', year: 'numeric' });
  return { s, rows, o, pw, scopeName, filt, per, byYear, byAct, byArea, byProj, sum, narr, today,
    kpi: [[rt('k_ffs'), rn(o.ffs)], [rt('k_fem'), rn(o.fem)], [rt('k_male'), rn(o.male)], [rt('k_tr'), rn(o.tr)]],
    areaLabel: s.scope === 'country' ? rt('d_admin1') : rt('d_country') };
}
// draw charts off screen and return PNG data URLs
function chartImg(cfg, w = 640, h = 300) {
  const c = document.createElement('canvas'); c.width = w; c.height = h; c.style.cssText = `width:${w}px;height:${h}px;position:fixed;left:-9999px`; document.body.appendChild(c);
  cfg.options = Object.assign({ responsive: false, animation: false, devicePixelRatio: 2.5 }, cfg.options || {});
  const fs = Chart.defaults.font.size; Chart.defaults.font.size = 13;
  cfg.plugins = [{ id: 'bg', beforeDraw: ch => { const x = ch.ctx; x.save(); x.fillStyle = '#fff'; x.fillRect(0, 0, ch.width, ch.height); x.restore(); } }];
  const ch = new Chart(c, cfg); const url = ch.toBase64Image('image/png'); ch.destroy(); c.remove(); Chart.defaults.font.size = fs; return url;
}
function charts(R) {
  const tk = v => Number(v).toLocaleString(rloc(), { notation: Math.abs(v) >= 1e4 ? 'compact' : 'standard' });
  const t1 = chartImg({ data: { labels: R.byYear.map(r => r[0]), datasets: [
    { type: 'bar', label: rt('m_ffs'), data: R.byYear.map(r => r[1]), backgroundColor: '#116AAB', yAxisID: 'y', borderRadius: 3 },
    { type: 'line', label: rt('m_tr'), data: R.byYear.map(r => r[2]), borderColor: '#F58320', backgroundColor: '#F58320', yAxisID: 'y1', tension: .25 }] },
    options: { plugins: { legend: { position: 'bottom' }, title: { display: true, text: rt('rep_by_year'), align: 'start', color: '#1C4767', font: { size: 15, weight: 'bold' } } },
      scales: { y: { ticks: { callback: tk } }, y1: { position: 'right', grid: { display: false }, ticks: { callback: tk } }, x: { grid: { display: false } } } } });
  const a = R.byAct.slice().sort((p, q) => q[3] - p[3]).slice(0, 8);
  const wrapL = (s, n) => { const out = ['']; String(s).split(' ').forEach(w => { if ((out[out.length - 1] + ' ' + w).trim().length > n && out[out.length - 1]) out.push(w); else out[out.length - 1] = (out[out.length - 1] + ' ' + w).trim(); }); return out; };
  const t2 = chartImg({ type: 'bar', data: { labels: a.map(r => wrapL(r[0], 44)), datasets: [
    { label: rt('m_trall'), data: a.map(r => r[3]), backgroundColor: '#F58320', borderRadius: 3, maxBarThickness: 22 }] },
    options: { indexAxis: 'y', plugins: { legend: { display: false }, title: { display: true, text: rt('c_act_tr'), align: 'start', color: '#1C4767', font: { size: 15, weight: 'bold' } } }, scales: { x: { ticks: { callback: tk } }, y: { grid: { display: false } } } } }, 640, 400);
  return [t1, t2];
}
function html(R, imgs) {
  const tb = (head, rows, fmt) => `<table class="tbl"><thead><tr>${head.map((h, i) => `<th class="${i ? 'n' : ''}">${X.esc(h)}</th>`).join('')}</tr></thead><tbody>${rows.map(r => '<tr>' + r.map((v, i) => `<td class="${i && typeof v !== 'string' ? 'n' : ''}">${X.esc(fmt ? fmt(v, i) : v)}</td>`).join('') + '</tr>').join('')}</tbody></table>`;
  const f = (v, i, pc) => typeof v === 'number' ? (pc.includes(i) ? rp(v) : rn(v)) : (v == null ? '–' : v);
  return `<div class="rep">${R.header ? `<img class="hdr-img" src="${R.header.url}" alt="">` : ''}<h1>${R.s.scope === 'country' && R.rows[0] ? X.flag(R.rows[0].iso, 22) + ' ' : ''}${X.esc(rt('rep_title'))}: ${X.esc(R.scopeName)}</h1><p class="meta">${X.esc(R.per)} · ${X.esc(rt('rep_gen', { d: R.today }))}${R.filt ? '<br>' + X.esc(rt('r_filters')) + ': ' + X.esc(R.filt) : ''}</p>
    <h2>${X.esc(rt('rep_summary'))}</h2><p>${X.esc(R.sum.join(' '))}</p>
    <h2>${X.esc(rt('rep_key'))}</h2><div class="rk">${R.kpi.map(k => `<div>${X.esc(k[0])}<b>${X.esc(k[1])}</b></div>`).join('')}</div>
    ${R.narr.map(n => `<h2>${X.esc(n.h)}</h2><p>${X.esc(n.p.join(' '))}</p>${n.img === 'map' && R.map ? `<img class="map" src="${R.map}" alt="${X.esc(rt('rep_map'))}"><p class="disclaimer">${X.esc(rt('map_discl'))}</p>` : n.img === 'year' ? `<img class="chart1" src="${imgs[0]}" alt="${X.esc(rt('rep_by_year'))}">` : n.img === 'act' ? `<img class="chart1" src="${imgs[1]}" alt="${X.esc(rt('rep_by_act'))}">` : ''}`).join('')}
    <h2>${X.esc(rt('rep_by_year'))}</h2>${tb([rt('year'), rt('m_ffs'), rt('m_tr'), rt('m_pw'), rt('m_proj')], R.byYear, (v, i) => f(v, i, [3]))}
    <h2>${X.esc(rt('rep_by_act'))}</h2>${tb([rt('d_activity'), rt('m_ffs'), rt('share'), rt('m_trall'), rt('m_pw')], R.byAct, (v, i) => f(v, i, [2, 4]))}
    <h2>${X.esc(rt('rep_by_area'))}</h2>${tb([R.areaLabel, rt('m_ffs'), rt('m_tr'), rt('m_pw'), rt('m_proj')], R.byArea, (v, i) => f(v, i, [3]))}
    <h2>${X.esc(rt('rep_by_proj'))}</h2>${tb([rt('project'), rt('title_col'), rt('donor'), rt('m_ffs'), rt('m_tr')], R.byProj, (v, i) => f(v, i, []))}
    <h2>${X.esc(rt('rep_notes'))}</h2><ul><li>${X.esc(rt('rep_n1'))}</li><li>${X.esc(rt('rep_n2', { n: rn(X.CFG.FLAG_LIMIT) }))}</li><li>${X.esc(rt('rep_n3'))}</li></ul>
    ${R.photos.length ? `<h2>${X.esc(rt('rep_annex'))}</h2><div class="photos">${R.photos.map(p => `<figure><img src="${p.url}" alt="${X.esc(p.cap)}"><figcaption>${X.esc(p.cap)}</figcaption></figure>`).join('')}</div>` : ''}</div>`;
}

// ---------- photos ----------
let PHOTOS = [];
function thumbs() {
  $('rThumbs').innerHTML = PHOTOS.map((p, i) => `<div class="thumb"><img src="${p.url}" alt=""><button data-i="${i}" aria-label="${X.esc(rt('remove'))}">×</button><input type="text" data-c="${i}" value="${X.esc(p.cap)}" placeholder="${X.esc(X.t('r_caption'))}"></div>`).join('');
  $('rThumbs').querySelectorAll('button').forEach(b => b.onclick = () => { PHOTOS.splice(+b.dataset.i, 1); thumbs(); });
  $('rThumbs').querySelectorAll('input').forEach(inp => inp.oninput = () => { PHOTOS[+inp.dataset.c].cap = inp.value; });
}
function addPhotos(files) {
  [...files].slice(0, 12 - PHOTOS.length).forEach(f => {
    if (!/^image\//.test(f.type)) return;
    const rd = new FileReader();
    rd.onload = () => { const im = new Image(); im.onload = () => {
      const k = Math.min(1, 1600 / Math.max(im.width, im.height)), c = document.createElement('canvas');
      c.width = Math.round(im.width * k); c.height = Math.round(im.height * k); const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(im, 0, 0, c.width, c.height);
      PHOTOS.push({ url: c.toDataURL('image/jpeg', 0.85), w: c.width, h: c.height, cap: f.name.replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' ') }); thumbs(); };
      im.src = rd.result; };
    rd.readAsDataURL(f);
  });
  $('rPhotos').value = '';
}
// header image: one picture across the top of the report
let HEADER = null;
function addHeader(f) {
  if (!f || !/^image\//.test(f.type)) return;
  const rd = new FileReader();
  rd.onload = () => { const im = new Image(); im.onload = () => {
    const k = Math.min(1, 2000 / im.width), c = document.createElement('canvas'); c.width = Math.round(im.width * k); c.height = Math.round(im.height * k);
    const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(im, 0, 0, c.width, c.height);
    HEADER = { url: c.toDataURL('image/jpeg', 0.88), w: c.width, h: c.height };
    $('rHeaderThumb').innerHTML = `<div class="thumb"><img src="${HEADER.url}" alt=""><button aria-label="${X.esc(rt('remove'))}">×</button></div>`;
    $('rHeaderThumb').querySelector('button').onclick = () => { HEADER = null; $('rHeaderThumb').innerHTML = ''; }; };
    im.src = rd.result; };
  rd.readAsDataURL(f); $('rHeader').value = '';
}

// ---------- map image for the report ----------
function bboxOf(geom, b) {
  const walk = a => { if (typeof a[0] === 'number') { b[0] = Math.min(b[0], a[0]); b[1] = Math.min(b[1], a[1]); b[2] = Math.max(b[2], a[0]); b[3] = Math.max(b[3], a[1]); } else a.forEach(walk); };
  walk(geom.coordinates); return b;
}
function mapImg(R) {
  const G = X.GEO, W = 1600, H = 820, c = document.createElement('canvas'); c.width = W; c.height = H; const x = c.getContext('2d');
  const country = R.s.scope === 'country' && R.rows.length > 0, iso = country ? R.rows[0].iso : null;
  let feats, vals = new Map(), lvl;
  const g1 = country ? X.group(R.rows.filter(r => r.p1), r => r.p1) : null;
  if (country && g1.size) { feats = G.admin1.features.filter(f => g1.has(f.properties.p)); g1.forEach((o, k) => vals.set(k, o.ffs)); lvl = rt('d_admin1'); }
  else { const gc = X.group(R.rows, r => r.iso); feats = G.countries.features.filter(f => gc.has(f.properties.iso)); gc.forEach((o, k) => vals.set(k, o.ffs)); lvl = rt('d_country'); }
  if (!feats.length) return null;
  const key = f => (country && g1.size) ? f.properties.p : f.properties.iso;
  let b = [180, 90, -180, -90]; const extent = (country && iso) ? G.countries.features.filter(f => f.properties.iso === iso) : feats;
  (extent.length ? extent : feats).forEach(f => bboxOf(f.geometry, b));
  const my = lat => Math.log(Math.tan(Math.PI / 4 + Math.max(-80, Math.min(80, lat)) * Math.PI / 360));
  let x0 = b[0], x1 = b[2], y0 = my(b[1]), y1 = my(b[3]);
  const padx = (x1 - x0) * 0.08 + 0.5, pady = (y1 - y0) * 0.08 + 0.01; x0 -= padx; x1 += padx; y0 -= pady; y1 += pady;
  const want = W / (H - 70); const sx = (x1 - x0) * Math.PI / 180, sy = y1 - y0;
  if (sx / sy > want) { const d = (sx / want - sy) / 2; y0 -= d; y1 += d; } else { const d = (sy * want - sx) / 2 * 180 / Math.PI; x0 -= d; x1 += d; }
  const px = lon => (lon - x0) / (x1 - x0) * W, py = lat => (y1 - my(lat)) / (y1 - y0) * (H - 70);
  const path = geom => { x.beginPath(); const polys = geom.type === 'Polygon' ? [geom.coordinates] : geom.coordinates;
    polys.forEach(p => p.forEach(ring => ring.forEach((pt, i) => i ? x.lineTo(px(pt[0]), py(pt[1])) : x.moveTo(px(pt[0]), py(pt[1]))))); };
  x.fillStyle = '#F7F8F9'; x.fillRect(0, 0, W, H);
  if (G.land) G.land.features.forEach(f => { path(f.geometry); x.fillStyle = '#E1E1E1'; x.fill('evenodd'); });
  G.countries.features.forEach(f => { path(f.geometry); x.fillStyle = '#E1E1E1'; x.fill('evenodd'); x.strokeStyle = '#FFFFFF'; x.lineWidth = 1.2; x.stroke(); });
  const br = X.breaks([...vals.values()]), col = v => !v ? '#CCCCCC' : X.SEQ[br.filter(q => v >= q).length];
  feats.forEach(f => { path(f.geometry); x.fillStyle = col(vals.get(key(f))); x.fill('evenodd'); x.strokeStyle = '#FFFFFF'; x.lineWidth = 1; x.stroke(); });
  if (country && iso) G.countries.features.filter(f => f.properties.iso === iso).forEach(f => { path(f.geometry); x.strokeStyle = '#1C4767'; x.lineWidth = 2; x.stroke(); });
  // disputed or undetermined boundaries: dotted line
  if (G.disputed) { x.save(); x.setLineDash([3, 5]); x.lineCap = 'round'; x.strokeStyle = '#545454'; x.lineWidth = 2;
    G.disputed.features.forEach(f => { const g = f.geometry, lines = g.type === 'LineString' ? [g.coordinates] : g.type === 'MultiLineString' ? g.coordinates : [];
      x.beginPath(); lines.forEach(l => l.forEach((pt, i) => i ? x.lineTo(px(pt[0]), py(pt[1])) : x.moveTo(px(pt[0]), py(pt[1])))); x.stroke(); }); x.restore(); }
  // legend strip
  x.fillStyle = '#FFFFFF'; x.fillRect(0, H - 70, W, 70);
  x.fillStyle = '#1C4767'; x.font = 'bold 24px Arial'; x.textBaseline = 'middle';
  const title = rt('rep_map_t', { m: rt('m_ffs'), lvl: lvl.toLowerCase() }); x.fillText(title, 20, H - 35);
  let lx = 40 + x.measureText(title).width; x.font = '20px Arial';
  const labs = X.SEQ.map((_, i) => i === 0 ? '< ' + X.kf(br[0]) : '≥ ' + X.kf(br[i - 1]));
  [['#CCCCCC', rt('zero_ffs')], ...X.SEQ.map((s, i) => [s, labs[i]])].forEach(([cl, lb]) => { x.fillStyle = cl; x.fillRect(lx, H - 47, 34, 24); x.fillStyle = '#545454'; x.fillText(lb, lx + 42, H - 35); lx += 54 + x.measureText(lb).width; });
  x.save(); x.setLineDash([3, 5]); x.lineCap = 'round'; x.strokeStyle = '#545454'; x.lineWidth = 2.5; x.beginPath(); x.moveTo(lx, H - 35); x.lineTo(lx + 40, H - 35); x.stroke(); x.restore();
  x.fillText(rt('map_disp'), lx + 50, H - 35);
  return c.toDataURL('image/png');
}

let LAST = null;
function make() { const s = spec(); const R = build(s); R.imgs = charts(R); R.map = $('rMap').checked ? mapImg(R) : null; R.photos = PHOTOS.slice(); R.header = HEADER; LAST = R; return R; }
function preview() {
  const R = make(); if (!R) return;
  $('rOut').innerHTML = R.rows.length ? html(R, R.imgs) : `<div class="answer"><p>${X.esc(rt('ask_no_data'))}</p></div>`;
  $('rOut').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
function run(fn) { const R = make(); if (R && R.rows.length) fn(R); else preview(); }
const fname = (R, ext) => ('FFS_report_' + R.scopeName + '_' + R.per).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^\w\-]+/g, '_') + '.' + ext;

function pdf(R) {
  const { jsPDF } = window.jspdf; const d = new jsPDF({ unit: 'mm', format: 'a4', compress: true });
  const W = 210, M = 16; let y = 0;
  d.setFillColor(28, 71, 103); d.rect(0, 0, W, 30, 'F');
  d.setTextColor(255); d.setFont('helvetica', 'bold'); d.setFontSize(16); d.text(rt('rep_title'), M, 13);
  d.setFont('helvetica', 'normal'); d.setFontSize(11); d.text(R.scopeName + ' · ' + R.per, M, 21);
  y = 34;
  if (R.header) { const hh = Math.min(70, (W - 2 * M) * R.header.h / R.header.w); d.addImage(R.header.url, 'JPEG', M, y, W - 2 * M, hh); y += hh + 4; }
  d.setTextColor(84, 84, 84); d.setFontSize(9); y += 4; d.text(rt('rep_gen', { d: R.today }), M, y);
  if (R.filt) { const fl = d.splitTextToSize(rt('r_filters') + ': ' + R.filt, W - 2 * M); d.text(fl, M, y + 4.5); y += fl.length * 4.2; }
  const h2 = s => { if (y > 260) { d.addPage(); y = 20; } y += 9; d.setTextColor(28, 71, 103); d.setFont('helvetica', 'bold'); d.setFontSize(12.5); d.text(s, M, y); y += 2; d.setDrawColor(221, 227, 234); d.line(M, y, W - M, y); y += 5; d.setFont('helvetica', 'normal'); d.setTextColor(38, 38, 38); d.setFontSize(10); };
  h2(rt('rep_summary'));
  const lines = d.splitTextToSize(R.sum.join(' '), W - 2 * M); d.text(lines, M, y); y += lines.length * 4.8 + 2;
  h2(rt('rep_key'));
  const bw = (W - 2 * M - 9) / 4; R.kpi.forEach((k, i) => { const x = M + i * (bw + 3); d.setFillColor(229, 236, 244); d.roundedRect(x, y, bw, 18, 2, 2, 'F'); d.setFontSize(8.5); d.setTextColor(84, 84, 84); d.text(k[0], x + 3, y + 6); d.setFontSize(14); d.setFont('helvetica', 'bold'); d.setTextColor(28, 71, 103); d.text(k[1], x + 3, y + 14); d.setFont('helvetica', 'normal'); });
  y += 24;
  R.narr.forEach(n => { h2(n.h); const l = d.splitTextToSize(n.p.join(' '), W - 2 * M); if (y + l.length * 4.8 > 285) { d.addPage(); y = 20; } d.text(l, M, y); y += l.length * 4.8 + 2;
    if (n.img === 'map' && R.map) { const mh = (W - 2 * M) * 820 / 1600; if (y + mh > 280) { d.addPage(); y = 20; } d.addImage(R.map, 'PNG', M, y, W - 2 * M, mh); y += mh + 3;
      d.setFontSize(7.5); d.setTextColor(84, 84, 84); const dl = d.splitTextToSize(rt('map_discl'), W - 2 * M); d.text(dl, M, y + 2); y += dl.length * 3.3 + 2; d.setFontSize(10); d.setTextColor(38, 38, 38); }
    if (n.img === 'year' || n.img === 'act') { const iw = 140, ih = iw * (n.img === 'act' ? 400 : 300) / 640; if (y + ih > 282) { d.addPage(); y = 20; } d.addImage(R.imgs[n.img === 'year' ? 0 : 1], 'PNG', (W - iw) / 2, y, iw, ih); y += ih + 2; } });
  const tbl = (title, head, body, pc, colStyles) => { h2(title); d.autoTable({ startY: y, head: [head], body: body.map(r => r.map((v, i) => typeof v === 'number' ? (pc.includes(i) ? rp(v) : rn(v)) : (v == null ? '–' : String(v)))),
    margin: { left: M, right: M }, styles: { fontSize: 8.5, cellPadding: 1.6 }, headStyles: { fillColor: [229, 236, 244], textColor: [28, 71, 103] }, columnStyles: colStyles || {},
    didParseCell: c => { if (c.column.index > 0 && c.section === 'body' && /^[\d\s.,%–-]+$/.test(c.cell.raw)) c.cell.styles.halign = 'right'; } }); y = d.lastAutoTable.finalY + 2; };
  tbl(rt('rep_by_year'), [rt('year'), rt('m_ffs'), rt('m_tr'), rt('m_pw'), rt('m_proj')], R.byYear, [3]);
  tbl(rt('rep_by_act'), [rt('d_activity'), rt('m_ffs'), rt('share'), rt('m_trall'), rt('m_pw')], R.byAct, [2, 4]);
  tbl(rt('rep_by_area'), [R.areaLabel, rt('m_ffs'), rt('m_tr'), rt('m_pw'), rt('m_proj')], R.byArea, [3]);
  tbl(rt('rep_by_proj'), [rt('project'), rt('title_col'), rt('donor'), rt('m_ffs'), rt('m_tr')], R.byProj, [], { 1: { cellWidth: 70 } });
  h2(rt('rep_notes')); d.setFontSize(9);
  [rt('rep_n1'), rt('rep_n2', { n: rn(X.CFG.FLAG_LIMIT) }), rt('rep_n3')].forEach(s => { const l = d.splitTextToSize('• ' + s, W - 2 * M); if (y + l.length * 4.3 > 285) { d.addPage(); y = 20; } d.text(l, M, y); y += l.length * 4.3 + 1.5; });
  d.setFontSize(10);
  if (R.photos.length) { d.addPage(); y = 14; h2(rt('rep_annex')); const pw = (W - 2 * M - 6) / 2;
    R.photos.forEach((p, i) => { const ph = Math.min(70, pw * p.h / p.w), pwi = ph * p.w / p.h, col = i % 2;
      if (col === 0 && y + ph + 10 > 285) { d.addPage(); y = 20; }
      const xx = M + col * (pw + 6) + (pw - pwi) / 2; d.addImage(p.url, 'JPEG', xx, y, pwi, ph);
      d.setFontSize(8.5); d.setTextColor(84, 84, 84); const cl = d.splitTextToSize(p.cap || '', pw); d.text(cl.slice(0, 2), M + col * (pw + 6), y + ph + 4);
      if (col === 1 || i === R.photos.length - 1) y += ph + 12; });
    d.setFontSize(10); d.setTextColor(38, 38, 38); }
  const n = d.getNumberOfPages(); for (let i = 1; i <= n; i++) { d.setPage(i); d.setFontSize(8); d.setTextColor(84, 84, 84); d.text('FAO · ' + rt('footer_ffs') + ' · © FAO 2026', M, 292); d.text(i + ' / ' + n, W - M, 292, { align: 'right' }); }
  d.save(fname(R, 'pdf'));
}

async function word(R) {
  const D = window.docx, F = 'Arial';
  const b64 = u => Uint8Array.from(atob(u.split(',')[1]), c => c.charCodeAt(0));
  const P = (text, o = {}) => new D.Paragraph({ spacing: { after: 120 }, ...o, children: [new D.TextRun({ text, font: F, size: o.size || 21, bold: o.bold, color: o.color })] });
  const H = text => new D.Paragraph({ spacing: { before: 280, after: 120 }, children: [new D.TextRun({ text, font: F, size: 26, bold: true, color: '1C4767' })] });
  const cell = (text, head, right) => new D.TableCell({ shading: head ? { fill: 'E5ECF4', type: D.ShadingType.CLEAR, color: 'auto' } : undefined, margins: { top: 50, bottom: 50, left: 80, right: 80 },
    children: [new D.Paragraph({ alignment: right ? D.AlignmentType.RIGHT : D.AlignmentType.LEFT, children: [new D.TextRun({ text: String(text), font: F, size: 18, bold: head, color: head ? '1C4767' : '262626' })] })] });
  const T = (head, rows, pc) => new D.Table({ width: { size: 100, type: D.WidthType.PERCENTAGE }, rows: [new D.TableRow({ tableHeader: true, children: head.map((h, i) => cell(h, true, i > 0)) }),
    ...rows.map(r => new D.TableRow({ children: r.map((v, i) => cell(typeof v === 'number' ? (pc.includes(i) ? rp(v) : rn(v)) : (v == null ? '–' : v), false, typeof v === 'number')) }))] });
  const img = (u, h = 281) => new D.Paragraph({ children: [new D.ImageRun({ data: b64(u), transformation: { width: 600, height: h } })] });
  const doc = new D.Document({ sections: [{ properties: { page: { margin: { top: 1000, bottom: 1000, left: 1000, right: 1000 } } }, children: [
    ...(R.header ? [new D.Paragraph({ children: [new D.ImageRun({ data: b64(R.header.url), transformation: { width: 620, height: Math.round(Math.min(260, 620 * R.header.h / R.header.w)) } })] })] : []),
    P(rt('rep_title'), { size: 36, bold: true, color: '1C4767' }), P(R.scopeName + ' · ' + R.per, { size: 26, color: '116AAB' }), P(rt('rep_gen', { d: R.today }), { size: 18, color: '545454' }),
    ...(R.filt ? [P(rt('r_filters') + ': ' + R.filt, { size: 18, color: '545454' })] : []),
    H(rt('rep_summary')), P(R.sum.join(' ')),
    H(rt('rep_key')), T(R.kpi.map(k => k[0]), [R.kpi.map(k => k[1])], []),
    ...R.narr.flatMap(n => [H(n.h), P(n.p.join(' ')),
      ...(n.img === 'map' && R.map ? [new D.Paragraph({ children: [new D.ImageRun({ data: b64(R.map), transformation: { width: 620, height: 318 } })] }), P(rt('map_discl'), { size: 15, color: '545454' })] : []),
      ...(n.img === 'year' ? [img(R.imgs[0])] : n.img === 'act' ? [img(R.imgs[1], 375)] : [])]),
    H(rt('rep_by_year')), T([rt('year'), rt('m_ffs'), rt('m_tr'), rt('m_pw'), rt('m_proj')], R.byYear, [3]),
    H(rt('rep_by_act')), T([rt('d_activity'), rt('m_ffs'), rt('share'), rt('m_trall'), rt('m_pw')], R.byAct, [2, 4]),
    H(rt('rep_by_area')), T([R.areaLabel, rt('m_ffs'), rt('m_tr'), rt('m_pw'), rt('m_proj')], R.byArea, [3]),
    H(rt('rep_by_proj')), T([rt('project'), rt('title_col'), rt('donor'), rt('m_ffs'), rt('m_tr')], R.byProj, []),
    H(rt('rep_notes')), ...[rt('rep_n1'), rt('rep_n2', { n: rn(X.CFG.FLAG_LIMIT) }), rt('rep_n3')].map(s => P('• ' + s, { size: 19 })),
    ...(R.photos.length ? [new D.Paragraph({ pageBreakBefore: true, children: [] }), H(rt('rep_annex')), ...R.photos.flatMap(p => { const w = 420, h = Math.round(w * p.h / p.w); return [new D.Paragraph({ children: [new D.ImageRun({ data: b64(p.url), transformation: { width: w, height: Math.min(h, 420) } })] }), P(p.cap || '', { size: 18, color: '545454' })]; })] : []),
    P('© FAO 2026', { size: 16, color: '545454' })] }] });
  X.download(await D.Packer.toBlob(doc), fname(R, 'docx'));
}

function xls(R) {
  const wb = XLSX.utils.book_new(), add = (name, head, rows) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([head, ...rows]), name.slice(0, 31));
  add('Summary', [rt('rep_title'), R.scopeName + ' ' + R.per], [[rt('rep_gen', { d: R.today })], ...(R.filt ? [[rt('r_filters') + ': ' + R.filt]] : []), [], ...R.sum.map(s => [s]), [], ...R.kpi, [], ...R.narr.flatMap(n => [[n.h], [n.p.join(' ')], []])]);
  add(rt('rep_by_year'), [rt('year'), rt('m_ffs'), rt('m_tr'), rt('m_pw'), rt('m_proj')], R.byYear);
  add(rt('rep_by_act'), [rt('d_activity'), rt('m_ffs'), rt('share'), rt('m_trall'), rt('m_pw')], R.byAct);
  add(rt('rep_by_area'), [R.areaLabel, rt('m_ffs'), rt('m_tr'), rt('m_pw'), rt('m_proj')], R.byArea);
  add(rt('rep_by_proj'), [rt('project'), rt('title_col'), rt('donor'), rt('m_ffs'), rt('m_tr')], R.byProj);
  add('Records', ['Year', 'Quarter', 'FAO region', 'Country', 'Admin 1', 'Admin 2', 'Project', 'Donor', 'Project type', 'Sector', 'Activity type', 'Commodity', 'Unit', 'FFS running', 'FFS target', 'Individuals trained (all)', 'People trained (excl. ToF, ToMT)', 'Female (excl. ToF, ToMT)', 'Male (excl. ToF, ToMT)', 'To check'],
    R.rows.map(r => [r.y, r.q ? 'Q' + r.q : '', r.reg, r.ctry, r.a1, r.a2, r.proj, r.donor, r.pt, r.sec, r.act, r.sp, r.unit, r.ffs, r.tgt, r.trAll, r.tr, r.fem, r.male, r.flag ? 'yes' : '']));
  XLSX.writeFile(wb, fname(R, 'xlsx'));
}

window.FFS_REPORT = { init, prefill, preview, refresh() { scopeLine(); }, lang() { $('rLang').value = X.LANG; scopeLine(); if (LAST && $('rOut').innerHTML) preview(); } };
})();
