/* Global Farmer Field School Dashboard — reads the PAID FFS Excel file and draws every tab. */
(function () {
'use strict';
const CFG = window.FFS_CONFIG;
const ISO3 = {"ABW":"AW","AFG":"AF","AGO":"AO","AIA":"AI","ALA":"AX","ALB":"AL","AND":"AD","ARE":"AE","ARG":"AR","ARM":"AM","ASM":"AS","ATA":"AQ","ATF":"TF","ATG":"AG","AUS":"AU","AUT":"AT","AZE":"AZ","BDI":"BI","BEL":"BE","BEN":"BJ","BES":"BQ","BFA":"BF","BGD":"BD","BGR":"BG","BHR":"BH","BHS":"BS","BIH":"BA","BLM":"BL","BLR":"BY","BLZ":"BZ","BMU":"BM","BOL":"BO","BRA":"BR","BRB":"BB","BRN":"BN","BTN":"BT","BVT":"BV","BWA":"BW","CAF":"CF","CAN":"CA","CCK":"CC","CHE":"CH","CHL":"CL","CHN":"CN","CIV":"CI","CMR":"CM","COD":"CD","COG":"CG","COK":"CK","COL":"CO","COM":"KM","CPV":"CV","CRI":"CR","CUB":"CU","CUW":"CW","CXR":"CX","CYM":"KY","CYP":"CY","CZE":"CZ","DEU":"DE","DJI":"DJ","DMA":"DM","DNK":"DK","DOM":"DO","DZA":"DZ","ECU":"EC","EGY":"EG","ERI":"ER","ESH":"EH","ESP":"ES","EST":"EE","ETH":"ET","FIN":"FI","FJI":"FJ","FLK":"FK","FRA":"FR","FRO":"FO","FSM":"FM","GAB":"GA","GBR":"GB","GEO":"GE","GGY":"GG","GHA":"GH","GIB":"GI","GIN":"GN","GLP":"GP","GMB":"GM","GNB":"GW","GNQ":"GQ","GRC":"GR","GRD":"GD","GRL":"GL","GTM":"GT","GUF":"GF","GUM":"GU","GUY":"GY","HKG":"HK","HMD":"HM","HND":"HN","HRV":"HR","HTI":"HT","HUN":"HU","IDN":"ID","IMN":"IM","IND":"IN","IOT":"IO","IRL":"IE","IRN":"IR","IRQ":"IQ","ISL":"IS","ISR":"IL","ITA":"IT","JAM":"JM","JEY":"JE","JOR":"JO","JPN":"JP","KAZ":"KZ","KEN":"KE","KGZ":"KG","KHM":"KH","KIR":"KI","KNA":"KN","KOR":"KR","KWT":"KW","LAO":"LA","LBN":"LB","LBR":"LR","LBY":"LY","LCA":"LC","LIE":"LI","LKA":"LK","LSO":"LS","LTU":"LT","LUX":"LU","LVA":"LV","MAC":"MO","MAF":"MF","MAR":"MA","MCO":"MC","MDA":"MD","MDG":"MG","MDV":"MV","MEX":"MX","MHL":"MH","MKD":"MK","MLI":"ML","MLT":"MT","MMR":"MM","MNE":"ME","MNG":"MN","MNP":"MP","MOZ":"MZ","MRT":"MR","MSR":"MS","MTQ":"MQ","MUS":"MU","MWI":"MW","MYS":"MY","MYT":"YT","NAM":"NA","NCL":"NC","NER":"NE","NFK":"NF","NGA":"NG","NIC":"NI","NIU":"NU","NLD":"NL","NOR":"NO","NPL":"NP","NRU":"NR","NZL":"NZ","OMN":"OM","PAK":"PK","PAN":"PA","PCN":"PN","PER":"PE","PHL":"PH","PLW":"PW","PNG":"PG","POL":"PL","PRI":"PR","PRK":"KP","PRT":"PT","PRY":"PY","PSE":"PS","PYF":"PF","QAT":"QA","REU":"RE","ROU":"RO","RUS":"RU","RWA":"RW","SAU":"SA","SDN":"SD","SEN":"SN","SGP":"SG","SGS":"GS","SHN":"SH","SJM":"SJ","SLB":"SB","SLE":"SL","SLV":"SV","SMR":"SM","SOM":"SO","SPM":"PM","SRB":"RS","SSD":"SS","STP":"ST","SUR":"SR","SVK":"SK","SVN":"SI","SWE":"SE","SWZ":"SZ","SXM":"SX","SYC":"SC","SYR":"SY","TCA":"TC","TCD":"TD","TGO":"TG","THA":"TH","TJK":"TJ","TKL":"TK","TKM":"TM","TLS":"TL","TON":"TO","TTO":"TT","TUN":"TN","TUR":"TR","TUV":"TV","TWN":"TW","TZA":"TZ","UGA":"UG","UKR":"UA","UMI":"UM","URY":"UY","USA":"US","UZB":"UZ","VAT":"VA","VCT":"VC","VEN":"VE","VGB":"VG","VIR":"VI","VNM":"VN","VUT":"VU","WLF":"WF","WSM":"WS","YEM":"YE","ZAF":"ZA","ZMB":"ZM","ZWE":"ZW","XKX":"XK"};
const REGIONS = { RAF: 'Africa', RAP: 'Asia and the Pacific', REU: 'Europe and Central Asia', RLC: 'Latin America and the Caribbean', RNE: 'Near East and North Africa' };
const SUBREG = { SFC: 'Central Africa', SFE: 'Eastern Africa', SFS: 'Southern Africa', SFW: 'West Africa', SNE: 'North Africa', SNG: 'GCC States and Yemen', SNO: 'Mashreq',
  SAP: 'Pacific Islands', SEC: 'Central Asia', SEU: 'Central and Eastern Europe', SLC: 'Caribbean', SLM: 'Mesoamerica', SLS: 'South America' };
const ACT_SHORT = [
  ['FFS_Farmer Field Schools', 'Farmer Field Schools'], ['FFS_Farmer Business Schools', 'Farmer Business Schools'],
  ['FFS_Training of Facilitators', 'Training of Facilitators (ToF)'], ['FFS_Training of Master Trainers', 'Training of Master Trainers (ToMT)'],
  ['FFS_Multi-sectoral', 'Multi-sectoral Farmer Field Schools'], ['FFS_Junior', 'Junior Farmer Field and Life Schools'],
  ['Complementary FFS group-based activities (IGAs', 'Complementary activities (IGAs, inputs)'], ['Complementary FFS group-based activities (finance', 'Complementary activities (finance, credit)']];
// activity names are shown exactly as in the database; this key is only used to look up French and Spanish names
const actKey = a => { a = String(a || ''); for (const [k, v] of ACT_SHORT) if (a.startsWith(k)) return v; return a; };
const TRAINER = /Training of (Facilitators|Master Trainers)/i;
const PAL = ['#116AAB', '#F58320', '#1C4767', '#5792C9', '#980000', '#999999', '#FBB87A', '#545454', '#A9C6E6', '#0E4E7E'];
const SEQ = ['#FDE7D2', '#FBC995', '#F9A85C', '#F58320', '#C8621A', '#8F4412'];   // map: FAO orange, as in the Tableau map
const BAR = '#1C4767', BAR2 = '#116AAB', FEM = '#FBC995', MALE = '#F58320';

// ---------- language and number formats ----------
let LANG = 'en';
try { LANG = localStorage.getItem('ffs_lang') || (navigator.language || 'en').slice(0, 2); } catch (e) {}
if (!I18N[LANG]) LANG = 'en';
const t = (k, v) => { let s = (I18N[LANG] && I18N[LANG][k]) || I18N.en[k] || k; if (v) for (const x in v) s = s.split('{' + x + '}').join(v[x]); return s; };
const tv = v => { if (LANG === 'en' || !I18N_VALUES[LANG]) return v; const d = I18N_VALUES[LANG]; if (d[v]) return d[v]; const m = String(v).match(/^(.*) \(([A-Z]{3})\)$/); if (m && d[m[1]]) return d[m[1]] + ' (' + m[2] + ')'; return d[actKey(v)] || v; };
const loc = () => ({ en: 'en-GB', fr: 'fr-FR', es: 'es-ES' })[LANG];
const nf = n => (n == null || isNaN(n)) ? '–' : Math.round(n).toLocaleString(loc());
// K for thousands, M for millions (as in Tableau): 131,654 -> 131.7K, 1,238,399 -> 1.2M
const kf = n => { if (n == null || isNaN(n)) return '–'; const a = Math.abs(n), f = (v, d) => v.toLocaleString(loc(), { maximumFractionDigits: d });
  return a >= 1e6 ? f(n / 1e6, 1) + 'M' : a >= 1e3 ? f(n / 1e3, 1) + 'K' : f(n, 0); };
const pf = (n, d = 0) => (n == null || isNaN(n)) ? '–' : (n * 100).toLocaleString(loc(), { maximumFractionDigits: d, minimumFractionDigits: d }) + '%';
const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const $ = id => document.getElementById(id);
const flag = (iso, h = 14) => iso ? `<img class="flag" src="lib/flags/${String(iso).toLowerCase()}.svg" alt="" style="height:${h}px" onerror="this.remove()">` : '';
const norm = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase()
  .replace(/\b(province|provincia|region|state|district|districto|governorate|gouvernorat|county|division|department|departement|departamento|municipality|city|wilaya|muhafazat|of|the|de|du|la|le)\b/g, ' ').replace(/[^a-z0-9]+/g, '');

// ---------- data ----------
let ROWS = [], GEO = { countries: null, admin1: null, admin2: null }, META = {};
const num = v => { if (v == null || v === '') return null; const n = typeof v === 'number' ? v : parseFloat(String(v).replace(/[, ]/g, '')); return isNaN(n) ? null : n; };
function actName(a) { a = String(a || '').trim().replace(/\s+/g, ' '); return a || 'Not specified'; }
function quarter(p) { const m = String(p || '').match(/(\d)/); return m && +m[1] >= 1 && +m[1] <= 4 ? +m[1] : null; }
const clean = v => { const s = String(v == null ? '' : v).trim(); return !s || /^(n\/?a|none|-)$/i.test(s) ? '' : s; };

function buildRows(master, lists) {
  const name2iso = {}, name2reg = {}, name2sub = {};
  lists.forEach(r => {
    const c = String(r.Country || '').trim().toLowerCase(); if (!c) return;
    let code = String(r.PcodeAdmin0 == null ? '' : r.PcodeAdmin0).trim();
    if (code.length === 3) code = ISO3[code] || '';
    if (code) name2iso[c] = code;
    const ro = String(r['FAO Regional Office'] || '').slice(0, 3); if (REGIONS[ro]) name2reg[c] = ro;
    const sr = String(r['Sub-Region'] || '').trim(); if (sr) name2sub[c] = sr;
  });
  name2iso["côte d'ivoire"] = name2iso["côte d'ivoire"] || 'CI'; name2iso["cote d'ivoire"] = 'CI';
  const out = [];
  master.forEach(r => {
    const ctry = String(r.country_name || '').trim(); const lc = ctry.toLowerCase();
    let iso = name2iso[lc] || null;
    if (!iso && r.admin0_pcode && ISO3[String(r.admin0_pcode).trim()]) iso = ISO3[String(r.admin0_pcode).trim()];
    const reg = REGIONS[r.fao_region_code] ? r.fao_region_code : (name2reg[lc] || null);
    const subc = String(r.fao_subregion_code || name2sub[lc] || '').trim();
    const unit = String(r.unit_of_measure || '').trim();
    const qty = num(r.quantity_implemented), tgt = num(r.quantity_target_annual);
    const ffs = unit === 'FFS' ? (qty || 0) : 0;
    let pt = r.project_type || r['Project classification']; if (!pt || pt === 0 || pt === '0') pt = 'Not specified';
    const y = num(r.reporting_year); if (!y) return;
    const act = actName(r.activity_type), trainer = TRAINER.test(act);
    const trAll = num(r.n_individuals_trained) || 0, femAll = num(r.n_female_trained) || 0, maleAll = num(r.n_male_trained) || 0;
    out.push({
      y, q: quarter(r.reporting_period), reg: reg ? REGIONS[reg] + ' (' + reg + ')' : 'Not specified', sub: subc ? (SUBREG[subc] ? SUBREG[subc] + ' (' + subc + ')' : subc) : 'Not specified',
      ctry: ctry || 'Not specified', iso, a1: String(r.admin_1_name || '').trim(), a2: String(r.admin_2_name || '').trim(),
      proj: String(r.project_symbol || '').trim(), title: String(r.project_title || '').trim(), donor: String(r.project_donor || r.Donor || '').trim() || 'Not specified',
      pt: String(pt).trim(), sec: String(r.sector_of_production || '').trim() || 'Not specified', act, trainer,
      sp: String(r.species_variety || '').trim() || 'Not specified', unit, ffs, tgt: unit === 'FFS' ? (tgt || 0) : 0,
      // people trained exclude trainings of facilitators and master trainers (ToF, ToMT), as in Tableau
      trAll, tr: trainer ? 0 : trAll, fem: trainer ? 0 : femAll, male: trainer ? 0 : maleAll, tot: trainer ? trAll : 0,
      ngoI: clean(r.implementing_partner_international), ngoN: clean(r.implementing_partner_national),
      flag: ffs >= CFG.FLAG_LIMIT
    });
  });
  return out;
}

// cache parsed rows in the browser so later visits open fast; re-read when the Excel changes
const idb = {
  open() { return new Promise((res, rej) => { try { const q = indexedDB.open('ffs_dashboard', 1); q.onupgradeneeded = () => q.result.createObjectStore('c'); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); } catch (e) { rej(e); } }); },
  async get(k) { try { const d = await this.open(); return await new Promise(r => { const q = d.transaction('c').objectStore('c').get(k); q.onsuccess = () => r(q.result); q.onerror = () => r(null); }); } catch (e) { return null; } },
  async put(k, v) { try { const d = await this.open(); d.transaction('c', 'readwrite').objectStore('c').put(v, k); } catch (e) {} }
};
async function loadData() {
  if (location.protocol === 'file:') throw new Error('file');
  let sig = '';
  try { const h = await fetch(CFG.DATA_FILE, { method: 'HEAD', cache: 'no-cache' }); if (h.status === 404) throw new Error('404'); sig = [h.headers.get('last-modified'), h.headers.get('content-length'), h.headers.get('etag')].join('|'); META.modified = h.headers.get('last-modified'); }
  catch (e) { if (e.message === '404') throw e; }
  const key = 'v5:' + new URL(CFG.DATA_FILE, location.href).href;
  if (sig) { const hit = await idb.get(key); if (hit && hit.sig === sig) return hit.rows; }
  const r = await fetch(CFG.DATA_FILE, { cache: 'no-cache' });
  if (!r.ok) throw new Error(r.status === 404 ? '404' : 'HTTP ' + r.status);
  if (!META.modified) META.modified = r.headers.get('last-modified');
  const wb = XLSX.read(await r.arrayBuffer(), { type: 'array', sheets: [CFG.SHEET, CFG.LISTS_SHEET] });
  const ws = wb.Sheets[CFG.SHEET]; if (!ws) throw new Error('Sheet "' + CFG.SHEET + '" not found');
  const master = XLSX.utils.sheet_to_json(ws, { defval: null });
  const lists = wb.Sheets[CFG.LISTS_SHEET] ? XLSX.utils.sheet_to_json(wb.Sheets[CFG.LISTS_SHEET], { defval: null }) : [];
  const rows = buildRows(master, lists);
  if (sig) idb.put(key, { sig, rows });
  return rows;
}
async function loadGeo() {
  const [c, a1, a2, dl, land] = await Promise.all(['geo/countries.json', 'geo/admin1.json', 'geo/admin2_points.json', 'geo/disputed.json', 'geo/land.json'].map(u => fetch(u).then(r => r.json())));
  GEO.countries = c; GEO.admin1 = a1; GEO.admin2 = a2; GEO.disputed = dl; GEO.land = land;
  GEO.a1idx = {}; a1.features.forEach(f => { const p = f.properties; (GEO.a1idx[p.iso] = GEO.a1idx[p.iso] || []).push({ k: norm(p.n), p: p.p, n: p.n }); });
  GEO.a2idx = {}; a2.forEach(([iso, p1, n, p, lat, lon]) => { (GEO.a2idx[iso] = GEO.a2idx[iso] || []).push({ k: norm(n), p1, p, n, lat, lon }); });
}
function pick(list, key) {
  if (!list || !key) return null;
  let m = list.filter(x => x.k === key); if (m.length) return m[0];
  if (key.length >= 4) { m = list.filter(x => x.k.length >= 4 && (x.k.startsWith(key) || key.startsWith(x.k))); if (m.length === 1) return m[0];
    m = list.filter(x => x.k.length >= 5 && (x.k.includes(key) || key.includes(x.k))); if (m.length === 1) return m[0]; }
  return null;
}
function matchAreas() {
  const cache = {};
  ROWS.forEach(r => {
    if (!r.iso) return;
    const ck = r.iso + '|' + r.a1 + '|' + r.a2;
    if (!(ck in cache)) {
      let a1 = pick(GEO.a1idx[r.iso], norm(r.a1)), a2 = null;
      const l2 = GEO.a2idx[r.iso];
      if (r.a2 && l2) { a2 = a1 ? pick(l2.filter(x => x.p1 === a1.p), norm(r.a2)) : null; if (!a2) a2 = pick(l2, norm(r.a2)); }
      if (a2 && (!a1 || a1.p !== a2.p1)) { const f = (GEO.a1idx[r.iso] || []).find(x => x.p === a2.p1); if (f) a1 = f; }
      cache[ck] = [a1 ? a1.p : null, a2 ? a2.p : null];
    }
    [r.p1, r.p2] = cache[ck];
  });
}

// ---------- filters (every filter allows several values; nothing ticked = all) ----------
const FILTERS = [
  ['year', 'f_years', r => r.y], ['region', 'f_region', r => r.reg], ['sub', 'f_sub', r => r.sub], ['country', 'f_country', r => r.ctry],
  ['sector', 'f_sector', r => r.sec], ['activity', 'f_activity', r => r.act], ['project', 'f_project', r => r.proj], ['donor', 'f_donor', r => r.donor], ['ptype', 'f_ptype', r => r.pt]];
const FK = Object.fromEntries(FILTERS.map(f => [f[0], f[2]]));
const F = { flag: true }; FILTERS.forEach(f => F[f[0]] = new Set());
function rowsFor(f, except) {
  const act = FILTERS.filter(x => x[0] !== except && f[x[0]].size);
  return ROWS.filter(r => (f.flag || !r.flag) && act.every(x => f[x[0]].has(x[2](r))));
}
const filtered = except => rowsFor(F, except);
const selYears = () => (F.year.size ? [...F.year] : META.years).slice().sort((a, b) => a - b);
const perLabel = () => { const ys = selYears(); if (!ys.length) return ''; const run = ys.every((y, i) => !i || y === ys[i - 1] + 1); return ys.length === 1 ? String(ys[0]) : run ? ys[0] + '–' + ys[ys.length - 1] : ys.join(', '); };
const uniq = (rows, k) => [...new Set(rows.map(r => r[k]))].filter(v => v != null && v !== '').sort((a, b) => String(tv(a)).localeCompare(String(tv(b)), loc()));
function fillSelect(el, values, allLabel, cur, label) {
  el.innerHTML = (allLabel ? `<option value="">${esc(allLabel)}</option>` : '') + values.map(v => `<option value="${esc(v)}">${esc(label ? label(v) : tv(v))}</option>`).join('');
  if (cur != null && [...el.options].some(o => o.value === String(cur))) el.value = cur;
}
// multi-select dropdown
let OPEN_MS = null;
function msBuild() {
  $('filters').innerHTML = FILTERS.map(([k, lab]) => `<div class="f"><label>${esc(t(lab))}</label><div class="ms" id="ms-${k}" data-k="${k}"><button type="button" class="ms-btn"></button><div class="ms-pop" hidden></div></div></div>`).join('') +
    `<div class="f chk"><label class="inline"><input type="checkbox" id="fflag" ${F.flag ? 'checked' : ''}> <span>${esc(t('f_flag'))}</span></label></div><button class="ghost" id="freset">${esc(t('reset'))}</button>`;
  $('filters').querySelectorAll('.ms').forEach(ms => {
    ms.querySelector('.ms-btn').onclick = e => { e.stopPropagation(); const pop = ms.querySelector('.ms-pop'); const was = !pop.hidden; closeMs(); if (!was) { msPop(ms.dataset.k); pop.hidden = false; OPEN_MS = ms; const s = pop.querySelector('input[type=search]'); if (s) s.focus(); } };
    ms.querySelector('.ms-pop').onclick = e => e.stopPropagation();
  });
  $('fflag').onchange = e => { F.flag = e.target.checked; update(); };
  $('freset').onclick = () => { FILTERS.forEach(f => F[f[0]].clear()); F.flag = true; $('fflag').checked = true; update(); };
  msLabels();
}
function closeMs() { if (OPEN_MS) { OPEN_MS.querySelector('.ms-pop').hidden = true; OPEN_MS = null; } }
document.addEventListener('click', closeMs);
function msOptions(k) {
  const rows = rowsFor(F, k), fn = FK[k];
  const vals = [...new Set((k === 'year' ? ROWS : rows).map(fn))].filter(v => v != null && v !== '' && !(k !== 'year' && v === 'Not specified' && k !== 'ptype'));
  F[k].forEach(v => { if (!vals.includes(v)) vals.push(v); });
  return k === 'year' ? vals.sort((a, b) => b - a) : vals.sort((a, b) => String(tv(a)).localeCompare(String(tv(b)), loc()));
}
function msPop(k) {
  const pop = $('ms-' + k).querySelector('.ms-pop'), opts = msOptions(k), many = opts.length > 8;
  pop.innerHTML = (many ? `<input type="search" placeholder="${esc(t('search'))}">` : '') +
    `<div class="ms-act"><button type="button" data-a="all">${esc(t('select_all'))}</button><button type="button" data-a="none">${esc(t('clear'))}</button></div>` +
    `<div class="ms-list">${opts.map(v => { const r = k === 'country' ? ROWS.find(x => x.ctry === v) : null; return `<label><input type="checkbox" value="${esc(v)}" ${F[k].has(v) ? 'checked' : ''}> ${k === 'country' && r ? flag(r.iso, 11) + ' ' : ''}<span>${esc(tv(v))}</span></label>`; }).join('')}</div>`;
  const conv = v => k === 'year' ? +v : v;
  pop.querySelectorAll('.ms-list input').forEach(i => i.onchange = () => { i.checked ? F[k].add(conv(i.value)) : F[k].delete(conv(i.value)); update(); });
  pop.querySelector('[data-a=all]').onclick = () => { pop.querySelectorAll('.ms-list label:not([hidden]) input').forEach(i => { i.checked = true; F[k].add(conv(i.value)); }); update(); };
  pop.querySelector('[data-a=none]').onclick = () => { F[k].clear(); pop.querySelectorAll('.ms-list input').forEach(i => i.checked = false); update(); };
  const s = pop.querySelector('input[type=search]'); if (s) s.oninput = () => { const q = norm(s.value); pop.querySelectorAll('.ms-list label').forEach(l => l.hidden = q && !norm(l.textContent).includes(q)); };
}
function msLabels() {
  FILTERS.forEach(([k]) => { const b = $('ms-' + k) && $('ms-' + k).querySelector('.ms-btn'); if (!b) return; const s = [...F[k]];
    b.innerHTML = `<span>${esc(!s.length ? t('all') : s.length === 1 ? tv(s[0]) : (k === 'year' ? s.sort().join(', ') : t('n_selected', { n: s.length })))}</span>`; b.classList.toggle('on', !!s.length); });
}
function setOnly(k, v) { F[k] = new Set([v]); if (k === 'country') { F.region.clear(); F.sub.clear(); } }

// ---------- aggregation ----------
const DIMS = {
  country: { k: r => r.ctry, l: 'd_country' }, region: { k: r => r.reg, l: 'd_region' }, sub: { k: r => r.sub, l: 'd_sub' }, activity: { k: r => r.act, l: 'd_activity' },
  sector: { k: r => r.sec, l: 'd_sector' }, ptype: { k: r => r.pt, l: 'd_ptype' }, year: { k: r => r.y, l: 'd_year' },
  donor: { k: r => r.donor, l: 'd_donor' }, admin1: { k: r => r.a1 ? r.a1 + ' (' + r.ctry + ')' : null, l: 'd_admin1' },
  project: { k: r => r.proj || null, l: 'd_project' }, species: { k: r => r.sp, l: 'd_species' }
};
const MEAS = {
  ffs: { l: 'm_ffs', v: o => o.ffs }, tr: { l: 'm_tr', v: o => o.tr }, fem: { l: 'm_fem', v: o => o.fem }, male: { l: 'm_male', v: o => o.male },
  pw: { l: 'm_pw', v: o => (o.fem + o.male) ? o.fem / (o.fem + o.male) : null, pct: true }, trAll: { l: 'm_trall', v: o => o.trAll }, tot: { l: 'm_tot', v: o => o.tot },
  proj: { l: 'm_proj', v: o => o.proj.size }, ctry: { l: 'm_ctry', v: o => o.ctry.size }, dist: { l: 'm_dist', v: o => o.dist.size }, rec: { l: 'm_rec', v: o => o.rec }, tgt: { l: 'm_tgt', v: o => o.tgt }
};
const blank = () => ({ ffs: 0, tr: 0, trAll: 0, tot: 0, fem: 0, male: 0, tgt: 0, tgtRep: 0, rec: 0, proj: new Set(), ctry: new Set(), dist: new Set(), a1: new Set(), donor: new Set(), ngoI: new Set(), ngoN: new Set() });
function add(o, r) { o.ffs += r.ffs; o.tr += r.tr; o.trAll += r.trAll; o.tot += r.tot; o.fem += r.fem; o.male += r.male; o.rec++; if (r.tgt > 0) { o.tgt += r.tgt; o.tgtRep += r.ffs; }
  if (r.proj) o.proj.add(r.proj); if (r.ctry && r.ctry !== 'Not specified') o.ctry.add(r.ctry); if (r.p2 || r.a2) o.dist.add(r.iso + '|' + (r.p2 || r.a2)); if (r.p1 || r.a1) o.a1.add(r.iso + '|' + (r.p1 || r.a1));
  if (r.donor && r.donor !== 'Not specified') o.donor.add(r.donor); if (r.ngoI) o.ngoI.add(r.ngoI); if (r.ngoN) o.ngoN.add(r.ngoN); }
function total(rows) { const o = blank(); rows.forEach(r => add(o, r)); return o; }
function group(rows, keyFn) { const m = new Map(); rows.forEach(r => { const k = keyFn(r); if (k == null || k === '') return; if (!m.has(k)) m.set(k, blank()); add(m.get(k), r); }); return m; }
const mv = (o, m) => MEAS[m].v(o);
const mfmt = (v, m) => MEAS[m].pct ? pf(v) : kf(v);
const mlabel = m => t(MEAS[m].l);
const dlabel = d => t(DIMS[d].l);

// ---------- charts ----------
Chart.defaults.font.family = '"Segoe UI",Roboto,Arial,sans-serif'; Chart.defaults.font.size = 12; Chart.defaults.color = '#545454';
Chart.defaults.plugins.legend.labels.boxWidth = 12; Chart.defaults.maintainAspectRatio = false; Chart.defaults.animation.duration = 300;
// value labels at the end of bars, as in Tableau
const valueLabels = { id: 'vl', afterDatasetsDraw(ch, a, o) { if (!o || !o.on) return; const x = ch.ctx; x.save(); x.font = '600 11.5px "Segoe UI",Arial'; x.fillStyle = '#262626'; x.textBaseline = 'middle';
  ch.data.datasets.forEach((ds, di) => { const meta = ch.getDatasetMeta(di); if (meta.hidden) return; meta.data.forEach((el, i) => { const v = ds.data[i]; if (v == null || v === 0 && !o.zero) return; const s = o.fmt ? o.fmt(v) : kf(v);
    if (ch.options.indexAxis === 'y') { x.textAlign = 'left'; x.fillText(s, el.x + 5, el.y); } else { x.textAlign = 'center'; x.fillText(s, el.x, el.y - 9); } }); }); x.restore(); } };
Chart.register(valueLabels);
const CH = {};
function chart(id, cfg) { if (CH[id]) CH[id].destroy(); const el = $(id); if (!el) return; CH[id] = new Chart(el, cfg); return CH[id]; }
const grid = { color: '#EEF1F4' };
function valTick(m) { return v => MEAS[m] && MEAS[m].pct ? pf(v) : kf(v); }
function hbar(id, labels, values, m, color, onClick, opts = {}) {
  const full = opts.full || labels;
  const wrapL = (s, n) => { const w = String(s).split(' '), out = ['']; w.forEach(x => { if ((out[out.length - 1] + ' ' + x).trim().length > n && out[out.length - 1]) out.push(x); else out[out.length - 1] = (out[out.length - 1] + ' ' + x).trim(); }); return out; };
  const nl = opts.wrap ? labels.map(l => wrapL(l, opts.wrap).length) : labels.map(() => 1);
  // long lists scroll inside the card, like Tableau
  const wrap = $(id).parentElement; if (wrap.classList.contains('scroll-in') || wrap.classList.contains('fit')) wrap.style.height = Math.max(200, nl.reduce((a, b) => a + 20 + b * 15, 0) + 30) + 'px';
  return chart(id, { type: 'bar', data: { labels, datasets: [{ data: values, backgroundColor: color || BAR, borderRadius: 2, maxBarThickness: 20, categoryPercentage: .8 }] },
    options: { indexAxis: 'y', layout: { padding: { right: 46 } }, plugins: { legend: { display: false }, vl: { on: true, zero: opts.zero }, tooltip: { callbacks: { title: it => full[it[0].dataIndex], label: c => ' ' + mlabel(m) + ': ' + nf(c.raw) } } },
      scales: { x: { display: false, grid: { display: false }, beginAtZero: true }, y: { grid: { display: false }, ticks: { autoSkip: false, color: '#262626', callback(v) { const s = this.getLabelForValue(v); return opts.wrap ? wrapL(s, opts.wrap) : s.length > 19 ? s.slice(0, 18) + '…' : s; } } } },
      onClick: onClick ? (e, el) => { if (el.length) onClick(el[0].index); } : undefined } });
}

// ---------- overview ----------
let MAPM = 'tr', MAPL = 'admin1', LMAP, LAYERS = {};
const ICON = {
  ffs: '<svg viewBox="0 0 64 64"><path d="M32 8 4 32h8v24h16V40h8v16h16V32h8z" fill="currentColor"/></svg>',
  fem: '<svg viewBox="0 0 64 64"><g fill="currentColor"><circle cx="20" cy="11" r="6"/><circle cx="44" cy="11" r="6"/><path d="M14 20h12l6 20h-6v18h-5V44h-2v14h-5V40H8zM38 20h12l6 20h-6v18h-5V44h-2v14h-5V40h-6z"/></g></svg>',
  male: '<svg viewBox="0 0 64 64"><g fill="currentColor"><circle cx="20" cy="10" r="6"/><circle cx="44" cy="10" r="6"/><path d="M13 19h14a4 4 0 0 1 4 4v15h-4v20h-5V42h-2v16h-5V38H11V23a4 4 0 0 1 2-4zM37 19h14a4 4 0 0 1 4 4v15h-4v20h-5V42h-2v16h-5V38h-4V23a4 4 0 0 1 2-4z"/></g></svg>',
  tr: '<svg viewBox="0 0 64 64"><g fill="currentColor"><circle cx="14" cy="12" r="6"/><path d="M8 21h10l8 10 6-4 3 4-9 7-6-6v26h-5V44h-2v14H8V32H5zM30 10h30v28H38v-4h18V14H30z"/><path d="M44 38l-6 18h4l4-12 4 12h4l-6-18z"/></g></svg>'
};
function kpis(rows) {
  const o = total(rows), per = perLabel();
  const big = [['ffs', t('k_ffs'), t('k_ffs_s', { p: per }), kf(o.ffs), nf(o.ffs)], ['fem', t('k_fem'), t('k_excl'), kf(o.fem), nf(o.fem)],
    ['male', t('k_male'), t('k_excl'), kf(o.male), nf(o.male)], ['tr', t('k_tr'), t('k_excl'), kf(o.tr), nf(o.tr)]];
  $('kpis').innerHTML = big.map(c => `<div class="kpi"><div class="ic">${ICON[c[0]]}</div><div class="kt"><div class="l">${esc(c[1])}</div><div class="s">${esc(c[2])}</div><div class="v" title="${esc(c[4])}">${esc(c[3])}</div></div></div>`).join('');
  const one = F.country.size === 1 ? [...F.country][0] : null, r1 = one && ROWS.find(r => r.ctry === one);
  $('kpis2').innerHTML = [[t('k_countries'), nf(o.ctry.size), one ? flag(r1 && r1.iso, 16) + ' ' + esc(one) : t('k_countries_s', { n: nf(o.dist.size) })], [t('k_projects'), nf(o.proj.size), ''], [t('k_donors'), nf(o.donor.size), ''],
    [t('k_ngo'), '', `${esc(t('k_ngo_i'))}: <b>${nf(o.ngoI.size)}</b> · ${esc(t('k_ngo_n'))}: <b>${nf(o.ngoN.size)}</b>`], [t('k_ach'), o.tgt ? pf(o.tgtRep / o.tgt) : '–', o.tgt ? esc(t('k_ach_s', { a: kf(o.tgtRep), b: kf(o.tgt) })) : '']]
    .map(c => `<div class="kpi2"><div class="l">${esc(c[0])}</div>${c[1] ? `<div class="v">${c[1]}</div>` : ''}<div class="s">${c[2]}</div></div>`).join('');
}
function breaks(vals) {
  const v = vals.filter(x => x > 0).sort((a, b) => a - b); if (!v.length) return [1, 2, 3, 4, 5];
  const q = p => v[Math.min(v.length - 1, Math.floor(p * v.length))];
  const nice = x => { if (x <= 10) return Math.max(1, Math.round(x)); const p = Math.pow(10, Math.floor(Math.log10(x))); return Math.round(x / p * 2) / 2 * p; };
  const b = [...new Set([0.2, 0.4, 0.6, 0.8, 0.95].map(p => nice(q(p))))].sort((a, b) => a - b);
  while (b.length < 5) b.push(b[b.length - 1] * 2 || 1);
  return b.slice(0, 5);
}
const colorFor = (v, b) => v == null || v <= 0 ? null : SEQ[b.filter(x => v >= x).length];
function drawMap(rows) {
  if (!LMAP) {
    LMAP = L.map('map', { zoomControl: true, attributionControl: false, minZoom: 1, maxZoom: 9, zoomSnap: 0.25 }).setView([12, 30], 2);
    LMAP.createPane('base'); LMAP.getPane('base').style.zIndex = 300;
    // land underneath, so areas left out of the shapefile countries (e.g. disputed areas) still show as land
    L.geoJSON(GEO.land, { pane: 'base', style: { fillColor: '#E1E1E1', fillOpacity: 1, stroke: false }, interactive: false }).addTo(LMAP);
    LAYERS.base = L.geoJSON(GEO.countries, { pane: 'base', style: { fillColor: '#E1E1E1', fillOpacity: 1, color: '#FFFFFF', weight: 0.6 }, interactive: false }).addTo(LMAP);
    // disputed and undetermined boundaries: dotted line on top of everything
    LMAP.createPane('disp'); LMAP.getPane('disp').style.zIndex = 450; LMAP.getPane('disp').style.pointerEvents = 'none';
    LAYERS.disp = L.geoJSON(GEO.disputed, { pane: 'disp', interactive: false, style: { color: '#545454', weight: 1.3, dashArray: '2 3', lineCap: 'round', opacity: 0.95 } }).addTo(LMAP);
  }
  ['data', 'pts', 'outline'].forEach(k => { if (LAYERS[k]) { LMAP.removeLayer(LAYERS[k]); LAYERS[k] = null; } });
  const m = MAPM, ml = mlabel(m), byC = group(rows, r => r.iso), isoName = {}; rows.forEach(r => { if (r.iso) isoName[r.iso] = r.ctry; });
  let vals = [], b;
  const tipHtml = (iso, name, o, extra) => `<div class="mt">${flag(iso, 14)} <b>${esc(name)}</b></div>${t('m_ffs')}: <b>${kf(o.ffs)}</b><br>${t('m_tr')}: <b>${kf(o.tr)}</b><br>${t('m_fem')}: ${kf(o.fem)} · ${t('m_male')}: ${kf(o.male)}<br>${t('m_proj')}: ${nf(o.proj.size)}${extra || ''}`;
  const dataStyle = v => ({ fillColor: colorFor(v, b) || '#BDBDBD', fillOpacity: 0.95, color: '#FFFFFF', weight: 0.6 });
  if (MAPL === 'country') {
    byC.forEach(o => vals.push(mv(o, m))); b = breaks(vals);
    LAYERS.data = L.geoJSON(GEO.countries, { filter: f => byC.has(f.properties.iso), style: f => dataStyle(mv(byC.get(f.properties.iso), m)),
      onEachFeature: (f, l) => { const iso = f.properties.iso, nm = isoName[iso]; l.bindTooltip(tipHtml(iso, nm, byC.get(iso)), { sticky: true }); l.on('click', () => { setOnly('country', nm); update(); }); } }).addTo(LMAP);
  } else if (MAPL === 'admin1') {
    const byA = group(rows.filter(r => r.p1), r => r.p1); byA.forEach(o => vals.push(mv(o, m)));
    const withA = new Set(rows.filter(r => r.p1).map(r => r.iso)), cOnly = new Map(); byC.forEach((o, iso) => { if (!withA.has(iso)) cOnly.set(iso, o); });
    cOnly.forEach(o => vals.push(mv(o, m))); b = breaks(vals);
    const names = {}, isoOf = {}; rows.forEach(r => { if (r.p1) { names[r.p1] = (r.a1 || '') + ', ' + r.ctry; isoOf[r.p1] = r.iso; } });
    LAYERS.data = L.featureGroup().addTo(LMAP);
    // countries with FFS: darker grey, like Tableau; then the areas reached in orange
    L.geoJSON(GEO.countries, { filter: f => withA.has(f.properties.iso), style: { fillColor: '#A6A6A6', fillOpacity: 1, color: '#FFFFFF', weight: 0.6 },
      onEachFeature: (f, l) => { const iso = f.properties.iso; l.bindTooltip(tipHtml(iso, isoName[iso], byC.get(iso)), { sticky: true }); l.on('click', () => { setOnly('country', isoName[iso]); update(); }); } }).addTo(LAYERS.data);
    L.geoJSON(GEO.countries, { filter: f => cOnly.has(f.properties.iso), style: f => Object.assign(dataStyle(mv(cOnly.get(f.properties.iso), m)), { fillOpacity: 0.6, color: '#545454', weight: 0.8, dashArray: '3 3' }),
      onEachFeature: (f, l) => { const iso = f.properties.iso; l.bindTooltip(tipHtml(iso, isoName[iso], cOnly.get(iso), '<br><i>' + esc(t('lvl_country')) + '</i>'), { sticky: true }); l.on('click', () => { setOnly('country', isoName[iso]); update(); }); } }).addTo(LAYERS.data);
    L.geoJSON(GEO.admin1, { filter: f => byA.has(f.properties.p), style: f => Object.assign(dataStyle(mv(byA.get(f.properties.p), m)), { color: '#8F4412', weight: 0.4 }),
      onEachFeature: (f, l) => { const p = f.properties.p; l.bindTooltip(tipHtml(isoOf[p], names[p] || f.properties.n, byA.get(p)), { sticky: true }); l.on('click', () => { setOnly('country', isoName[isoOf[p]]); update(); }); } }).addTo(LAYERS.data);
  } else {
    const pts = {}; GEO.admin2.forEach(a => { pts[a[3]] = a; });
    const byD = group(rows.filter(r => r.p2), r => r.p2); byD.forEach(o => vals.push(mv(o, m))); b = breaks(vals);
    const max = Math.max(1, ...vals);
    LAYERS.outline = L.geoJSON(GEO.countries, { filter: f => byC.has(f.properties.iso), style: { fillColor: '#A6A6A6', fillOpacity: 1, color: '#FFFFFF', weight: 0.6 }, interactive: false }).addTo(LMAP);
    LAYERS.pts = L.layerGroup().addTo(LMAP);
    const names = {}, isoOf = {}; rows.forEach(r => { if (r.p2) { names[r.p2] = r.a2 + ', ' + r.ctry; isoOf[r.p2] = r.iso; } });
    [...byD.entries()].sort((a, c) => mv(c[1], m) - mv(a[1], m)).forEach(([p, o]) => { const a = pts[p]; if (!a) return; const v = mv(o, m) || 0;
      L.circleMarker([a[4], a[5]], { radius: 3 + 14 * Math.sqrt(v / max), fillColor: colorFor(v, b) || '#BDBDBD', fillOpacity: 0.9, color: '#fff', weight: 0.8 })
        .bindTooltip(tipHtml(isoOf[p], names[p] || a[2], o)).addTo(LAYERS.pts); });
  }
  const lab = SEQ.map((_, i) => i === 0 ? '< ' + kf(b[0]) : '≥ ' + kf(b[i - 1]));
  $('legend').innerHTML = `<b>${esc(ml)}</b>` + SEQ.map((c, i) => `<span class="sw"><i style="background:${c}"></i>${lab[i]}</span>`).join('') +
    (MAPL !== 'country' ? `<span class="sw"><i style="background:#A6A6A6"></i>${esc(t('map_ctry_ffs'))}</span>` : '') +
    (MAPL === 'admin1' ? `<span style="margin-left:6px"><span style="display:inline-block;width:22px;height:10px;border:1px dashed #545454;vertical-align:middle"></span> ${esc(t('map_conly'))}</span>` : '') +
    (MAPL === 'admin2' ? `<span style="margin-left:6px">● ${esc(t('map_circle'))}</span>` : '') +
    `<span style="margin-left:6px"><span style="display:inline-block;width:24px;border-top:2px dotted #545454;vertical-align:middle"></span> ${esc(t('map_disp'))}</span>`;
  try { const fb = (LAYERS.data || LAYERS.outline); if ((F.country.size || F.region.size || F.sub.size) && fb && fb.getBounds && fb.getBounds().isValid()) LMAP.fitBounds(fb.getBounds(), { padding: [20, 20], maxZoom: 6 }); else LMAP.setView([12, 30], 2); } catch (e) {}
  setTimeout(() => LMAP.invalidateSize(), 50);
}
function overview() {
  const rows = filtered();
  kpis(rows); drawMap(rows);
  const sorted = (g, m) => [...g.entries()].map(([k, v]) => [k, mv(v, m)]).filter(x => x[1] > 0).sort((a, b) => b[1] - a[1]);
  const ga = sorted(group(rows, r => r.act), 'trAll'); hbar('cActTr', ga.map(x => tv(x[0])), ga.map(x => x[1]), 'trAll', BAR, i => { setOnly('activity', ga[i][0]); update(); }, { wrap: 46 });
  const gf = sorted(group(rows, r => r.act), 'ffs'); hbar('cActFfs', gf.map(x => tv(x[0])), gf.map(x => x[1]), 'ffs', BAR2, i => { setOnly('activity', gf[i][0]); update(); }, { wrap: 46 });
  const gd = sorted(group(rows, r => r.donor), 'tr'); hbar('cDonor', gd.map(x => tv(x[0])), gd.map(x => x[1]), 'tr', BAR, i => { setOnly('donor', gd[i][0]); update(); });
  const gc = sorted(group(rows, r => r.ctry), 'ffs'); hbar('cCtryFfs', gc.map(x => x[0]), gc.map(x => x[1]), 'ffs', BAR2, i => { setOnly('country', gc[i][0]); update(); });
  const gs = sorted(group(rows, r => r.sec), 'tr'); hbar('cSec', gs.map(x => tv(x[0])), gs.map(x => x[1]), 'tr', BAR, i => { setOnly('sector', gs[i][0]); update(); });
  // gender donut with the total in the middle
  const o = total(rows), sx = o.fem + o.male;
  chart('cGender', { type: 'doughnut', data: { labels: [t('female'), t('male')], datasets: [{ data: [o.fem, o.male], backgroundColor: [FEM, MALE], borderWidth: 2, borderColor: '#fff' }] },
    options: { cutout: '58%', layout: { padding: 10 }, plugins: { dn: { on: true, center: false, fmt: kf }, legend: { position: 'bottom' }, tooltip: { callbacks: { label: c => ' ' + c.label + ': ' + kf(c.raw) + ' (' + pf(sx ? c.raw / sx : 0) + ')' } } } },
    plugins: [{ id: 'mid', afterDraw(ch) { const a = ch.chartArea, x = ch.ctx, cx = (a.left + a.right) / 2, cy = (a.top + a.bottom) / 2; x.save(); x.textAlign = 'center'; x.textBaseline = 'middle';
      x.fillStyle = '#116AAB'; x.font = '700 26px "Segoe UI",Arial'; x.fillText(kf(sx), cx, cy - 6); x.fillStyle = '#545454'; x.font = '12px "Segoe UI",Arial'; x.fillText(t('m_tr'), cx, cy + 16);
x.restore(); } }] });
  // countries table
  const g2 = group(rows, r => r.ctry), reg = {}, iso = {}; rows.forEach(r => { reg[r.ctry] = r.reg; iso[r.ctry] = r.iso; });
  const data = [...g2.entries()].map(([k, v]) => ({ k, iso: iso[k], reg: reg[k], ffs: v.ffs, tr: v.tr, fem: v.fem, male: v.male, proj: v.proj.size, dist: v.dist.size }));
  TABLES.countries = { cols: [['k', t('d_country'), 0, 'flag'], ['reg', t('d_region')], ['ffs', t('m_ffs'), 1, 'bar'], ['tr', t('m_tr'), 1], ['fem', t('m_fem'), 1], ['male', t('m_male'), 1], ['proj', t('m_proj'), 1], ['dist', t('m_dist'), 1]], data, sort: TABLES.countries ? TABLES.countries.sort : ['k', 1], onRow: d => { setOnly('country', d.k); update(); } };
  drawTable('tCountries', 'countries');
}
// sortable tables (exact numbers)
const TABLES = {};
function drawTable(id, name) {
  const T = TABLES[name], [sk, sd] = T.sort;
  const d = T.data.slice().sort((a, b) => { const x = a[sk], y = b[sk]; if (typeof x === 'string' || typeof y === 'string') return sd * String(tv(x)).localeCompare(String(tv(y))); return sd * ((x || 0) - (y || 0)); });
  const max = Math.max(1, ...d.map(r => r.ffs || 0));
  $(id).innerHTML = '<thead><tr>' + T.cols.map(c => `<th class="${c[2] ? 'n' : ''}" data-k="${c[0]}">${esc(c[1])}${sk === c[0] ? (sd > 0 ? ' ▲' : ' ▼') : ''}</th>`).join('') + '</tr></thead><tbody>' +
    d.map((r, i) => `<tr class="${T.onRow ? 'click' : ''}" data-i="${i}">` + T.cols.map(c => {
      const v = r[c[0]];
      if (c[3] === 'bar') return `<td class="n"><div class="bar-cell"><i style="width:${Math.max(2, 90 * (v || 0) / max)}px"></i>${nf(v)}</div></td>`;
      if (c[3] === 'flag') return `<td>${flag(r.iso, 12)} ${esc(tv(v))}</td>`;
      return `<td class="${c[2] ? 'n' : ''}">${c[3] === 'pct' ? pf(v) : c[2] ? nf(v) : esc(tv(v))}</td>`; }).join('') + '</tr>').join('') + '</tbody>';
  $(id).querySelectorAll('th').forEach(th => th.onclick = () => { const k = th.dataset.k; T.sort = [k, T.sort[0] === k ? -T.sort[1] : (typeof d[0]?.[k] === 'string' ? 1 : -1)]; drawTable(id, name); });
  if (T.onRow) $(id).querySelectorAll('tbody tr').forEach(tr => tr.onclick = () => T.onRow(d[+tr.dataset.i]));
  T.sorted = d;
}
function csv(name) {
  const T = TABLES[name]; if (!T) return;
  const lines = [T.cols.map(c => c[1])].concat((T.sorted || T.data).map(r => T.cols.map(c => c[3] === 'pct' ? (r[c[0]] == null ? '' : (r[c[0]] * 100).toFixed(1)) : (typeof r[c[0]] === 'number' ? r[c[0]] : tv(r[c[0]])))));
  download(lines.map(l => l.map(x => { x = String(x == null ? '' : x); return /[",;\n]/.test(x) ? '"' + x.replace(/"/g, '""') + '"' : x; }).join(',')).join('\n'), 'FFS_' + name + '.csv', 'text/csv;charset=utf-8');
}
function download(content, name, type) { const b = content instanceof Blob ? content : new Blob(['﻿' + content], { type }); const a = document.createElement('a'); a.href = URL.createObjectURL(b); a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000); }

// ---------- trends ----------
function trends() {
  const rows = filtered(), m = $('tMeasure').value, split = $('tSplit').value, per = $('tPeriod').value, cum = $('tCum').checked;
  const ys = selYears();
  const periods = per === 'y' ? ys.map(y => [y, String(y)]) : ys.flatMap(y => [1, 2, 3, 4].map(q => [y * 10 + q, y + ' Q' + q]));
  const pk = r => per === 'y' ? r.y : (r.q ? r.y * 10 + r.q : null);
  const series = split === 'none' ? [[null, mlabel(m)]] : [...group(rows, DIMS[split].k).entries()].sort((a, b) => mv(b[1], 'ffs') + mv(b[1], 'tr') / 100 - mv(a[1], 'ffs') - mv(a[1], 'tr') / 100).slice(0, 8).map(([k]) => [k, tv(k)]);
  const ds = series.map(([k, lab], i) => {
    const g = group(rows.filter(r => k == null || DIMS[split].k(r) === k), pk); let run = 0;
    const data = periods.map(([p]) => { const v = g.get(p) ? mv(g.get(p), m) : (MEAS[m].pct ? null : 0); if (cum && !MEAS[m].pct && ['ffs', 'tr', 'trAll', 'tot', 'fem', 'male', 'rec', 'tgt'].includes(m)) { run += v || 0; return run; } return v; });
    return { label: lab, data, borderColor: PAL[i % PAL.length], backgroundColor: split === 'none' ? BAR2 : PAL[i % PAL.length], tension: .25, borderRadius: 3, spanGaps: true };
  });
  const isBar = split === 'none' && !cum;
  chart('cTrend', { type: isBar ? 'bar' : 'line', data: { labels: periods.map(p => p[1]), datasets: ds },
    options: { plugins: { vl: { on: isBar, fmt: v => mfmt(v, m) }, legend: { display: split !== 'none', position: 'bottom' }, tooltip: { callbacks: { label: c => ' ' + c.dataset.label + ': ' + mfmt(c.raw, m) } } },
      scales: { y: { grid, beginAtZero: true, grace: '8%', ticks: { callback: valTick(m) } }, x: { grid: { display: false } } } } });
  $('tSub').textContent = mlabel(m) + (split !== 'none' ? ' · ' + t('split_by') + ': ' + dlabel(split) : '') + (per === 'q' ? ' · ' + t('t_noq') : '');
  const gy = group(rows, r => r.y);
  chart('cWomen', { type: 'bar', data: { labels: ys.map(String), datasets: [
    { label: t('female'), data: ys.map(y => gy.get(y) ? gy.get(y).fem : 0), backgroundColor: FEM, borderRadius: 3 },
    { label: t('male'), data: ys.map(y => gy.get(y) ? gy.get(y).male : 0), backgroundColor: MALE, borderRadius: 3 }] },
    options: { plugins: { vl: { on: true }, legend: { position: 'bottom' }, tooltip: { callbacks: { label: c => ' ' + c.dataset.label + ': ' + kf(c.raw), afterBody: it => { const g = gy.get(ys[it[0].dataIndex]); return g ? t('m_pw') + ': ' + pf(mv(g, 'pw')) : ''; } } } },
      scales: { y: { grid, grace: '10%', ticks: { callback: valTick('tr') } }, x: { grid: { display: false } } } } });
  chart('cAch', { type: 'bar', data: { labels: ys.map(String), datasets: [
    { label: t('target'), data: ys.map(y => gy.get(y) ? gy.get(y).tgt : 0), backgroundColor: '#A9C6E6', borderRadius: 3 },
    { label: t('reported'), data: ys.map(y => gy.get(y) ? gy.get(y).tgtRep : 0), backgroundColor: BAR2, borderRadius: 3 }] },
    options: { plugins: { legend: { position: 'bottom' }, tooltip: { callbacks: { label: c => ' ' + c.dataset.label + ': ' + nf(c.raw), afterBody: it => { const g = gy.get(ys[it[0].dataIndex]); return g && g.tgt ? pf(g.tgtRep / g.tgt) : ''; } } } },
      scales: { y: { grid, ticks: { callback: valTick('ffs') } }, x: { grid: { display: false } } } } });
  let prev = null;
  const data = ys.map(y => { const g = gy.get(y) || blank(); const d = { k: String(y), ffs: g.ffs, chg: prev && prev.ffs ? (g.ffs - prev.ffs) / prev.ffs : null, tr: g.tr, fem: g.fem, male: g.male, tot: g.tot, proj: g.proj.size, ctry: g.ctry.size }; prev = d; return d; });
  TABLES.trend = { cols: [['k', t('year')], ['ffs', t('m_ffs'), 1, 'bar'], ['chg', t('change'), 1, 'pct'], ['tr', t('m_tr'), 1], ['fem', t('m_fem'), 1], ['male', t('m_male'), 1], ['tot', t('m_tot'), 1], ['proj', t('m_proj'), 1], ['ctry', t('m_ctry'), 1]], data, sort: ['k', 1] };
  drawTable('tTrend', 'trend');
}

// ---------- comparison ----------
const CMP = { dim: 'country', items: [] };
const CMP_EXCEPT = { country: 'country', region: 'region', sub: 'sub', activity: 'activity', sector: 'sector', ptype: 'ptype', year: 'year', donor: 'donor' };
function compare() {
  const dim = CMP.dim, rows = filtered(CMP_EXCEPT[dim]), key = DIMS[dim].k, g = group(rows, key);
  const opts = [...g.entries()].sort((a, b) => dim === 'year' ? b[0] - a[0] : b[1].ffs - a[1].ffs || b[1].tr - a[1].tr).map(e => e[0]);
  CMP.items = CMP.items.filter(i => g.has(i));
  if (!CMP.items.length) CMP.items = opts.slice(0, dim === 'year' ? 2 : 3);
  const isoOf = {}; ROWS.forEach(r => { isoOf[r.ctry] = r.iso; });
  const lab = it => (dim === 'country' ? flag(isoOf[it], 12) + ' ' : '') + esc(tv(it));
  $('cmpAdd').innerHTML = `<option value="">${esc(t('choose'))}</option>` + opts.filter(o => !CMP.items.includes(o)).map(o => `<option value="${esc(o)}">${esc(tv(o))}</option>`).join('');
  $('cmpAdd').disabled = CMP.items.length >= 4;
  $('cmpChips').innerHTML = CMP.items.map((it, i) => `<span class="chip" style="background:${PAL[i]}">${lab(it)}<button data-i="${i}" aria-label="${esc(t('remove'))}">×</button></span>`).join('');
  $('cmpChips').querySelectorAll('button').forEach(b => b.onclick = () => { CMP.items.splice(+b.dataset.i, 1); if (!CMP.items.length) CMP.items = ['__none__']; compare(); });
  const items = CMP.items.filter(i => g.has(i));
  $('cmpCards').innerHTML = items.map((it, i) => { const o = g.get(it); return `<div class="cmp-card" style="border-top-color:${PAL[i]}"><h3>${lab(it)}</h3><dl>
    <dt>${t('m_ffs')}</dt><dd>${kf(o.ffs)}</dd><dt>${t('m_tr')}</dt><dd>${kf(o.tr)}</dd><dt>${t('m_fem')}</dt><dd>${kf(o.fem)}</dd><dt>${t('m_male')}</dt><dd>${kf(o.male)}</dd>
    <dt>${t('m_proj')}</dt><dd>${nf(o.proj.size)}</dd><dt>${dim === 'country' ? t('m_dist') : t('m_ctry')}</dt><dd>${nf(dim === 'country' ? o.dist.size : o.ctry.size)}</dd></dl></div>`; }).join('');
  const m = $('cmpMeasure').value || 'ffs';
  chart('cCmpBar', { type: 'bar', data: { labels: items.map(tv), datasets: [{ data: items.map(i => mv(g.get(i), m)), backgroundColor: items.map((_, i) => PAL[i]), borderRadius: 4, maxBarThickness: 70 }] },
    options: { plugins: { vl: { on: true, fmt: v => mfmt(v, m) }, legend: { display: false }, tooltip: { callbacks: { label: c => ' ' + mfmt(c.raw, m) } } }, scales: { y: { grid, beginAtZero: true, grace: '10%', ticks: { callback: valTick(m) } }, x: { grid: { display: false } } } } });
  const ys = selYears();
  chart('cCmpLine', dim === 'year' ? { type: 'bar', data: { labels: [], datasets: [] } } : { type: 'line', data: { labels: ys.map(String), datasets: items.map((it, i) => { const gy = group(rows.filter(r => key(r) === it), r => r.y); return { label: tv(it), data: ys.map(y => gy.get(y) ? mv(gy.get(y), m) : (MEAS[m].pct ? null : 0)), borderColor: PAL[i], backgroundColor: PAL[i], tension: .25 }; }) },
    options: { plugins: { legend: { position: 'bottom' }, tooltip: { callbacks: { label: c => ' ' + c.dataset.label + ': ' + mfmt(c.raw, m) } } }, scales: { y: { grid, beginAtZero: true, ticks: { callback: valTick(m) } }, x: { grid: { display: false } } } } });
  const mixM = MEAS[m].pct || m === 'tr' ? 'trAll' : m, acts = [...group(rows.filter(r => items.includes(key(r))), r => r.act).keys()];
  chart('cCmpMix', { type: 'bar', data: { labels: items.map(tv), datasets: acts.map((a, j) => ({ label: tv(a), data: items.map(it => { const ga = group(rows.filter(r => key(r) === it), r => r.act); const tot = [...ga.values()].reduce((s, o) => s + (mv(o, mixM) || 0), 0); return tot ? (ga.get(a) ? mv(ga.get(a), mixM) : 0) / tot : 0; }), backgroundColor: PAL[j % PAL.length] })) },
    options: { indexAxis: 'y', plugins: { legend: { position: 'bottom' }, tooltip: { callbacks: { label: c => ' ' + c.dataset.label + ': ' + pf(c.raw) } } }, scales: { x: { stacked: true, max: 1, ticks: { callback: v => pf(v) }, grid }, y: { stacked: true, grid: { display: false } } } } });
  $('cCmpMix').closest('.card').querySelector('h2').textContent = t('cmp_mix').replace(/\(.*\)/, '(% · ' + mlabel(mixM) + ')');
}

// ---------- build your own ----------
let MY = [];
try { MY = JSON.parse(localStorage.getItem('ffs_mydash') || '[]'); } catch (e) { MY = []; }
const saveMy = () => { try { localStorage.setItem('ffs_mydash', JSON.stringify(MY)); } catch (e) {} };
function specNow() { return { type: $('bType').value, m: $('bMeasure').value, dim: $('bDim').value, split: $('bSplit').value, top: +$('bTop').value, title: $('bTitle').value.trim() }; }
const lc1 = s => LANG === 'en' || LANG === 'fr' || LANG === 'es' ? s.charAt(0).toLowerCase() + s.slice(1) : s;
// a readable title when the user leaves the title box empty, e.g. "FFS running by country and sector"
function specTitle(s) {
  if (s.title) return s.title;
  if (s.type === 'kpi') return mlabel(s.m) + ' · ' + perLabel();
  if (s.type === 'map') return t('b_auto', { m: mlabel(s.m), d: lc1(F.country.size === 1 ? t('d_admin1') : t('d_country')) }) + ' · ' + perLabel();
  return (s.split !== 'none' && s.type !== 'doughnut'
    ? t('b_auto2', { m: mlabel(s.m), d: lc1(dlabel(s.dim)), s: lc1(dlabel(s.split)) }) : t('b_auto', { m: mlabel(s.m), d: lc1(dlabel(s.dim)) })) + ' · ' + perLabel();
}
function specData(s) {
  const rows = filtered(), key = DIMS[s.dim].k;
  let ent = [...group(rows, key).entries()].map(([k, o]) => [k, mv(o, s.m)]);
  if (s.dim === 'year') ent.sort((a, b) => a[0] - b[0]); else ent.sort((a, b) => (b[1] || 0) - (a[1] || 0));
  let keys = ent.map(e => e[0]); let otherVal = null;
  if (s.top && keys.length > s.top && s.dim !== 'year') { const rest = rows.filter(r => !keys.slice(0, s.top).includes(key(r))); keys = keys.slice(0, s.top); if (!MEAS[s.m].pct && s.split === 'none' && !['proj', 'ctry', 'dist'].includes(s.m)) otherVal = mv(total(rest), s.m); }
  const labels = keys.map(k => String(tv(k)));
  if (s.split === 'none' || s.type === 'doughnut') {
    const vals = keys.map(k => ent.find(e => e[0] === k)[1]);
    if (otherVal) { labels.push(t('other')); vals.push(otherVal); }
    return { labels, sets: [{ label: mlabel(s.m), data: vals }], keys };
  }
  const sk = DIMS[s.split].k, sp = [...group(rows.filter(r => keys.includes(key(r))), sk).entries()].sort((a, b) => b[1].ffs + b[1].tr / 50 - a[1].ffs - a[1].tr / 50).slice(0, 8).map(e => e[0]);
  return { labels, keys, sets: sp.map(v => { const g = group(rows.filter(r => sk(r) === v), key); return { label: String(tv(v)), data: keys.map(k => g.get(k) ? mv(g.get(k), s.m) : null) }; }) };
}
// doughnut: share on each slice and the total in the middle
const donutLabels = { id: 'dn', afterDraw(ch, a, o) { if (!o || !o.on) return; const x = ch.ctx, meta = ch.getDatasetMeta(0), data = ch.data.datasets[0].data, tot = data.reduce((s, v) => s + (v || 0), 0); if (!meta.data.length) return;
  const cx = meta.data[0].x, cy = meta.data[0].y; x.save(); x.textAlign = 'center'; x.textBaseline = 'middle';
  meta.data.forEach((arc, i) => { const v = data[i] || 0; if (!tot || v / tot < 0.04) return; const ang = (arc.startAngle + arc.endAngle) / 2, r = (arc.innerRadius + arc.outerRadius) / 2;
    const bg = String([].concat(ch.data.datasets[0].backgroundColor)[i] || '#000'), lum = /^#[0-9a-f]{6}$/i.test(bg) ? (parseInt(bg.slice(1, 3), 16) * 299 + parseInt(bg.slice(3, 5), 16) * 587 + parseInt(bg.slice(5, 7), 16) * 114) / 1000 : 0;
    x.fillStyle = lum > 160 ? '#262626' : '#fff'; x.font = '700 12px "Segoe UI",Arial'; x.fillText(pf(v / tot), cx + Math.cos(ang) * r, cy + Math.sin(ang) * r - 6); x.font = '11px "Segoe UI",Arial'; x.fillText(o.fmt(v), cx + Math.cos(ang) * r, cy + Math.sin(ang) * r + 8); });
  if (!o.pct && o.center !== false) { x.fillStyle = '#116AAB'; x.font = '700 24px "Segoe UI",Arial'; x.fillText(o.fmt(tot), cx, cy - 6); x.fillStyle = '#545454'; x.font = '12px "Segoe UI",Arial'; x.fillText(t('total'), cx, cy + 15); }
  x.restore(); } };
Chart.register(donutLabels);
// small choropleth map used by "Build your own"
const MINI = {};
function miniMap(el, m) {
  if (MINI[el.id]) { MINI[el.id].remove(); delete MINI[el.id]; }
  const rows = filtered(), one = F.country.size === 1, byK = one ? group(rows.filter(r => r.p1), r => r.p1) : group(rows, r => r.iso);
  const mp = L.map(el, { attributionControl: false, zoomControl: true, minZoom: 1, maxZoom: 9, zoomSnap: 0.25 }).setView([12, 30], 1.5); MINI[el.id] = mp;
  L.geoJSON(GEO.land, { style: { fillColor: '#E1E1E1', fillOpacity: 1, stroke: false }, interactive: false }).addTo(mp);
  L.geoJSON(GEO.countries, { style: { fillColor: '#E1E1E1', fillOpacity: 1, color: '#fff', weight: 0.6 }, interactive: false }).addTo(mp);
  const vals = [...byK.values()].map(o => mv(o, m) || 0), b = breaks(vals);
  const names = {}; rows.forEach(r => { if (one) names[r.p1] = r.a1; else names[r.iso] = r.ctry; });
  const lay = L.geoJSON(one ? GEO.admin1 : GEO.countries, { filter: f => byK.has(one ? f.properties.p : f.properties.iso),
    style: f => ({ fillColor: colorFor(mv(byK.get(one ? f.properties.p : f.properties.iso), m), b) || '#BDBDBD', fillOpacity: 0.95, color: '#fff', weight: 0.6 }),
    onEachFeature: (f, l) => { const k = one ? f.properties.p : f.properties.iso; l.bindTooltip(`${one ? '' : flag(k, 12) + ' '}<b>${esc(names[k] || f.properties.n)}</b><br>${esc(mlabel(m))}: <b>${mfmt(mv(byK.get(k), m), m)}</b>`, { sticky: true }); } }).addTo(mp);
  L.geoJSON(GEO.disputed, { interactive: false, style: { color: '#545454', weight: 1.2, dashArray: '2 3' } }).addTo(mp);
  const lg = L.control({ position: 'bottomleft' }); lg.onAdd = () => { const d = L.DomUtil.create('div', 'mini-legend'); d.innerHTML = SEQ.map((c, i) => `<span><i style="background:${c}"></i>${i ? '≥ ' + kf(b[i - 1]) : '< ' + kf(b[0])}</span>`).join(''); return d; }; lg.addTo(mp);
  try { if ((one || F.region.size || F.sub.size || F.country.size) && lay.getBounds().isValid()) mp.fitBounds(lay.getBounds(), { padding: [10, 10], maxZoom: 7 }); } catch (e) {}
  setTimeout(() => mp.invalidateSize(), 60);
}
function kpiHtml(s) {
  const rows = filtered(), o = total(rows), v = mv(o, s.m);
  let h = `<div class="kcard"><div class="l">${esc(mlabel(s.m))}</div><div class="v" title="${esc(MEAS[s.m].pct ? pf(v, 1) : nf(v))}">${esc(mfmt(v, s.m))}</div><div class="s">${esc(perLabel())}</div></div>`;
  if (s.dim !== 'year') { const top = [...group(rows, DIMS[s.dim].k).entries()].map(([k, g]) => [k, mv(g, s.m)]).filter(e => e[1] != null).sort((a, b) => b[1] - a[1]).slice(0, 3);
    h += top.map(([k, val]) => `<div class="kcard sm"><div class="l">${esc(tv(k))}</div><div class="v">${esc(mfmt(val, s.m))}</div><div class="s">${esc(dlabel(s.dim))}</div></div>`).join(''); }
  return h;
}
function renderSpec(canvasId, tableEl, s, kpiEl, mapEl) {
  if (s.type === 'kpi' || s.type === 'map') {
    if (CH[canvasId]) { CH[canvasId].destroy(); delete CH[canvasId]; }
    if (s.type === 'kpi') kpiEl.innerHTML = kpiHtml(s); else miniMap(mapEl, s.m);
    return null;
  }
  const d = specData(s), m = s.m;
  if (s.type === 'table') {
    if (CH[canvasId]) { CH[canvasId].destroy(); delete CH[canvasId]; }
    tableEl.innerHTML = '<thead><tr><th>' + esc(dlabel(s.dim)) + '</th>' + d.sets.map(x => `<th class="n">${esc(x.label)}</th>`).join('') + '</tr></thead><tbody>' +
      d.labels.map((l, i) => '<tr><td>' + esc(l) + '</td>' + d.sets.map(x => `<td class="n">${MEAS[m].pct ? pf(x.data[i]) : nf(x.data[i])}</td>`).join('') + '</tr>').join('') + '</tbody>';
    return d;
  }
  const many = d.sets.length > 1, type = s.type === 'hbar' || s.type === 'stack' ? 'bar' : s.type;
  const ds = d.sets.map((x, i) => ({ label: x.label, data: x.data, borderRadius: type === 'bar' ? 3 : 0, tension: .25,
    backgroundColor: type === 'doughnut' ? d.labels.map((l, j) => l === t('other') ? '#BDBDBD' : PAL[j % PAL.length]) : (many ? PAL[i % PAL.length] : BAR2), borderColor: type === 'doughnut' ? '#fff' : (many ? PAL[i % PAL.length] : BAR2) }));
  const horiz = s.type === 'hbar', stack = s.type === 'stack';
  chart(canvasId, { type, data: { labels: d.labels, datasets: ds }, options: type === 'doughnut'
    ? { cutout: '55%', plugins: { dn: { on: true, pct: !!MEAS[m].pct, fmt: v => mfmt(v, m) }, legend: { position: 'right' }, tooltip: { callbacks: { label: c => ' ' + c.label + ': ' + mfmt(c.raw, m) } } } }
    : { indexAxis: horiz ? 'y' : 'x', layout: { padding: { right: horiz ? 40 : 0 } }, plugins: { vl: { on: !many && type === 'bar', fmt: v => mfmt(v, m) }, legend: { display: many, position: 'bottom' }, tooltip: { callbacks: { label: c => ' ' + c.dataset.label + ': ' + mfmt(c.raw, m) } } },
      scales: { [horiz ? 'x' : 'y']: { grid, beginAtZero: true, grace: '8%', stacked: stack, ticks: { callback: valTick(m) } }, [horiz ? 'y' : 'x']: { grid: { display: false }, stacked: stack, ticks: { autoSkip: false, maxRotation: 50, callback(v) { const s2 = this.getLabelForValue(v); return s2.length > 26 ? s2.slice(0, 24) + '…' : s2; } } } } } });
  return d;
}
let BUILD_D = null;
function build() {
  const s = specNow(); $('bTitle').placeholder = specTitle(Object.assign({}, s, { title: '' }));
  $('bHead').textContent = specTitle(s);
  const ty = s.type; $('bChartWrap').hidden = ['table', 'kpi', 'map'].includes(ty); $('bTableWrap').hidden = ty !== 'table'; $('bKpi').hidden = ty !== 'kpi'; $('bMap').hidden = ty !== 'map';
  ['bDim', 'bSplit', 'bTop'].forEach(id => $(id).closest('label').style.opacity = ty === 'map' || (ty === 'kpi' && id !== 'bDim') ? 0.4 : 1);
  $('bPng').disabled = ty === 'map' || ty === 'kpi';
  BUILD_D = renderSpec('cBuild', $('tBuild'), s, $('bKpi'), $('bMap'));
}
function myDash() {
  const g = $('myGrid'); Object.keys(CH).filter(k => k.startsWith('my_')).forEach(k => { CH[k].destroy(); delete CH[k]; });
  Object.keys(MINI).filter(k => k.startsWith('mym_')).forEach(k => { MINI[k].remove(); delete MINI[k]; });
  g.innerHTML = MY.map((s, i) => `<div class="tile"><h3>${esc(specTitle(s))}</h3><div class="tbtn">${['map', 'kpi', 'table'].includes(s.type) ? '' : `<button data-png="${i}" title="PNG">⇩</button>`}<button data-rm="${i}">${esc(t('remove'))}</button></div>
    ${s.type === 'table' ? `<div class="tbl-wrap" style="max-height:260px"><table class="tbl" id="myt_${i}"></table></div>` : s.type === 'kpi' ? `<div class="b-kpi" id="myk_${i}"></div>` : s.type === 'map' ? `<div class="b-map" id="mym_${i}"></div>` : `<div class="ch"><canvas id="my_${i}"></canvas></div>`}</div>`).join('');
  $('myEmpty').style.display = MY.length ? 'none' : 'block';
  MY.forEach((s, i) => renderSpec('my_' + i, $('myt_' + i), s, $('myk_' + i), $('mym_' + i)));
  g.querySelectorAll('[data-rm]').forEach(b => b.onclick = () => { MY.splice(+b.dataset.rm, 1); saveMy(); myDash(); });
  g.querySelectorAll('[data-png]').forEach(b => b.onclick = () => { const c = CH['my_' + b.dataset.png]; if (c) pngOf(c, specTitle(MY[+b.dataset.png])); });
}
// PNG with the title written above the chart
function pngOf(c, name) { const pad = 50, cv = document.createElement('canvas'); cv.width = c.canvas.width; cv.height = c.canvas.height + pad * (window.devicePixelRatio || 1); const x = cv.getContext('2d'), k = window.devicePixelRatio || 1;
  x.fillStyle = '#fff'; x.fillRect(0, 0, cv.width, cv.height); x.fillStyle = '#1C4767'; x.font = `700 ${16 * k}px "Segoe UI",Arial`; x.textBaseline = 'middle'; x.fillText(name, 12 * k, pad * k / 2); x.drawImage(c.canvas, 0, pad * k);
  cv.toBlob(b => download(b, name.replace(/[^\w\- ]+/g, '').trim().replace(/\s+/g, '_') + '.png')); }

// ---------- language and layout ----------
function applyLang() {
  document.documentElement.lang = LANG; $('lang').value = LANG;
  document.querySelectorAll('[data-i18n]').forEach(el => { el.textContent = t(el.dataset.i18n); });
  document.querySelectorAll('[data-i18n-ph]').forEach(el => { el.placeholder = t(el.dataset.i18nPh); });
  document.title = t('title');
  const ms = ['ffs', 'tr', 'fem', 'male', 'pw', 'trAll', 'tot', 'proj', 'ctry', 'dist', 'rec'];
  const fillM = (el, list, cur) => { el.innerHTML = list.map(k => `<option value="${k}">${esc(mlabel(k))}</option>`).join(''); if (cur && list.includes(cur)) el.value = cur; };
  fillM($('tMeasure'), ms, $('tMeasure').value || 'ffs'); fillM($('cmpMeasure'), ms, $('cmpMeasure').value || 'ffs'); fillM($('bMeasure'), ms, $('bMeasure').value || 'ffs');
  const dimOpts = (el, list, cur, none) => { el.innerHTML = (none ? `<option value="none">${esc(t('none'))}</option>` : '') + list.map(k => `<option value="${k}">${esc(dlabel(k))}</option>`).join(''); if (cur) el.value = cur; };
  dimOpts($('tSplit'), ['region', 'sub', 'activity', 'sector', 'ptype'], $('tSplit').value || 'none', true);
  dimOpts($('cmpDim'), ['country', 'region', 'sub', 'activity', 'sector', 'ptype', 'year', 'donor'], CMP.dim);
  dimOpts($('bDim'), ['country', 'region', 'sub', 'activity', 'sector', 'ptype', 'year', 'donor', 'admin1', 'project', 'species'], $('bDim').value || 'country');
  dimOpts($('bSplit'), ['region', 'sub', 'activity', 'sector', 'ptype', 'year'], $('bSplit').value || 'none', true);
  if (window.FFS_CHAT) window.FFS_CHAT.lang();
  if (META.modified) { const d = new Date(META.modified); if (!isNaN(d)) $('lastUpd').textContent = t('updated', { d: d.toLocaleDateString(loc(), { day: 'numeric', month: 'long', year: 'numeric' }) }); }
  if (ROWS.length) msBuild();
}
let TAB = 'overview';
function update() {
  msLabels(); if (OPEN_MS) { const k = OPEN_MS.dataset.k; OPEN_MS.querySelectorAll('.ms-list input').forEach(i => i.checked = F[k].has(k === 'year' ? +i.value : i.value)); }
  if (TAB === 'overview') overview(); else if (TAB === 'trends') trends(); else if (TAB === 'compare') compare(); else if (TAB === 'build') { build(); myDash(); }
  else if (TAB === 'reports' && window.FFS_REPORT) window.FFS_REPORT.refresh();
  resizeParent();
}
function resizeParent() { try { if (window.parent !== window) window.parent.postMessage({ type: 'ffs-dashboard-height', height: Math.ceil($('app').getBoundingClientRect().height) }, '*'); } catch (e) {} }
function wire() {
  document.querySelectorAll('.tabs button').forEach(b => b.onclick = () => {
    document.querySelectorAll('.tabs button').forEach(x => x.classList.toggle('on', x === b));
    TAB = b.dataset.tab; document.querySelectorAll('.panel').forEach(p => p.classList.toggle('on', p.id === 'p-' + TAB));
    update(); try { history.replaceState(null, '', '#' + TAB); } catch (e) {}
  });
  $('mapLevel').onclick = e => { const v = e.target.dataset.v; if (!v) return; MAPL = v; $('mapLevel').querySelectorAll('button').forEach(x => x.classList.toggle('on', x.dataset.v === v)); drawMap(filtered()); };
  $('mapMeasure').onclick = e => { const v = e.target.dataset.v; if (!v) return; MAPM = v; $('mapMeasure').querySelectorAll('button').forEach(x => x.classList.toggle('on', x.dataset.v === v)); drawMap(filtered()); };
  ['tMeasure', 'tSplit', 'tPeriod', 'tCum'].forEach(id => $(id).addEventListener('change', trends));
  $('tReset').onclick = () => { $('tMeasure').value = 'ffs'; $('tSplit').value = 'none'; $('tPeriod').value = 'y'; $('tCum').checked = false; trends(); };
  $('cmpDim').onchange = () => { CMP.dim = $('cmpDim').value; CMP.items = []; compare(); };
  $('cmpAdd').onchange = () => { const v = $('cmpAdd').value; if (!v) return; CMP.items = CMP.items.filter(i => i !== '__none__'); const val = CMP.dim === 'year' ? +v : v; if (CMP.items.length < 4) CMP.items.push(val); compare(); };
  $('cmpMeasure').onchange = compare;
  ['bType', 'bMeasure', 'bDim', 'bSplit', 'bTop'].forEach(id => $(id).addEventListener('change', build));
  $('bAdd').onclick = () => { MY.push(specNow()); saveMy(); myDash(); resizeParent(); };
  $('bClear').onclick = () => { MY = []; saveMy(); myDash(); };
  $('bPng').onclick = () => { if (CH.cBuild && $('bType').value !== 'table') pngOf(CH.cBuild, specTitle(specNow())); };
  $('bCsv').onclick = () => { if (!BUILD_D) return; const s = specNow(); TABLES.build = { cols: [['k', dlabel(s.dim)], ...BUILD_D.sets.map((x, i) => ['v' + i, x.label, 1, MEAS[s.m].pct ? 'pct' : ''])], data: BUILD_D.labels.map((l, i) => Object.assign({ k: l }, ...BUILD_D.sets.map((x, j) => ({ ['v' + j]: x.data[i] })))) }; csv('build'); };
  document.querySelectorAll('[data-csv]').forEach(b => b.onclick = () => csv(b.dataset.csv));
  $('lang').onchange = () => { LANG = $('lang').value; try { localStorage.setItem('ffs_lang', LANG); } catch (e) {} applyLang(); if (window.FFS_REPORT) window.FFS_REPORT.lang(); update(); };
  window.addEventListener('resize', resizeParent);
  if ('ResizeObserver' in window) new ResizeObserver(resizeParent).observe($('app'));
}

// shared with report.js
window.FFS = { actKey, TRAINER, filtered, selYears, setOnly, update: () => update(), get GEO() { return GEO; }, breaks, SEQ, kf, flag, get ROWS() { return ROWS; }, get META() { return META; }, F, t, tv, nf, pf, esc, total, group, mv, mfmt, mlabel, uniq, fillSelect, download, PAL, CFG, get LANG() { return LANG; }, I18N };

(async function init() {
  applyLang(); wire();
  try {
    const [rows] = await Promise.all([loadData(), loadGeo()]);
    ROWS = rows; matchAreas();
    META.years = [...new Set(ROWS.map(r => r.y))].sort((a, b) => a - b);
    applyLang();
    const h = (location.hash || '').slice(1); const b = document.querySelector(`.tabs [data-tab="${h}"]`);
    $('loading').hidden = true;
    if (window.FFS_REPORT) window.FFS_REPORT.init();
    if (window.FFS_CHAT) window.FFS_CHAT.init();
    if (b) b.click(); else update();
  } catch (e) {
    console.error(e);
    const L = $('loading'); L.classList.add('err');
    L.innerHTML = `<p><b>${esc(t('load_err'))}</b></p><p>${esc(e.message === 'file' ? '' : e.message === '404' ? CFG.DATA_FILE + ' — 404' : e.message)}</p><p style="font-weight:400;color:#262626;max-width:560px">${esc(t('load_hint', { f: CFG.DATA_FILE }))}</p>`;
  }
})();
})();
