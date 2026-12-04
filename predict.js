import { createClient } from 'https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2/+esm';
import { SUPABASE_URL, SUPABASE_ANON_KEY } from './config.js';

// "Napovedni model" (Edit E port) — predict lab results per segment from a
// GERK's own sampled segments + OneSoil productivity (VRA), per
// docs/EDIT_E_TECHNICAL_SPEC 1.md. Own client/state, same reasoning as
// kartica-kmeta.js/shipping.js. fertilization.js's showView() calls
// window.predictOnShow() the first time this sub-view is opened (and every
// time after, via the subnav click) — see project_predict_model_plan memory.
//
// Visual language matches the reference "Edit E · matrix check" tool
// (docs/Soil Sampling Coverage 2026 (Copy).html's own .ue-* CSS, read
// 2026-12-04 against a real screenshot of GERK 1024203/Pibernik M) — own
// fonts/palette scoped under .predict-view in style.css, a single always
// -visible matrix table (not a popup), role-coloured map borders via <g>
// wrappers, gradient/swatch legends under each map.
//
// Known simplifications vs. the spec (still true from Phases 3-4): no real
// border-length weighting (§3.5 f3 = 0); no cross-GERK sourcing (nearby
// fields have no lab values in the RPC yet); group member "weight" editing
// (§3.3 group_weights) is not exposed — members always show their
// area-based balancing share as read-only "bal X%"; Shift+click map
// re-scoring isn't built — every source column always has an editable
// input on the picked row instead (same net effect, simpler to use).

const supabase = createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

const ELEMENTS = [
  { key: 'p2o5', label: 'P2O5' }, { key: 'k2o', label: 'K2O' }, { key: 'ka', label: 'KA' },
  { key: 'ph', label: 'pH' }, { key: 'humus', label: 'Humus' }, { key: 'caco3', label: 'CaCO3' },
  { key: 'no3_n', label: 'NO3-N' }, { key: 'mg', label: 'Mg' }, { key: 'na', label: 'Na' },
  { key: 'zn', label: 'Zn' }, { key: 'cu', label: 'Cu' }, { key: 'mn', label: 'Mn' },
  { key: 'salts', label: 'Soli' }, { key: 'so4_s', label: 'SO4-S' }, { key: 'fe', label: 'Fe' },
];
const TYPED_ELEMENTS = ['p2o5', 'k2o']; // §2.4 — the only two elements with their own typed value/confirm
const MAP_KINDS = [
  { key: 'vra', label: 'VRA', unit: '0–100' }, { key: 'p2o5', label: 'P2O5', unit: 'mg/kg' },
  { key: 'k2o', label: 'K2O', unit: 'mg/kg' }, { key: 'ka', label: 'KA', unit: '' },
  { key: 'ph', label: 'pH', unit: '' }, { key: 'humus', label: 'Humus', unit: '%' },
];

// §2.2 model_v2_2026.json
const FACTOR = {
  p2o5: 0.971, k2o: 0.987, ph: 1.000, ka: 0.994, humus: 0.994, caco3: 0.964, no3_n: 0.979,
  mg: 0.992, na: 0.994, zn: 0.977, cu: 0.974, mn: 0.890, salts: 0.955, so4_s: 0.974, fe: 0.990,
};
const W = {
  sameGerk: 2.380, logDist: -2.178, borderShare: -0.478, absDVra: -1.347, signedDVra: -0.202,
  vraUnknown: 0.000, sameFarmer: 0.040, sourceVraStd: -0.148,
};
// §2.2 model_v2_params.json — only these 3 elements' slopes are given in the
// spec; the rest default to 0 (ratio_m = 1) until a real grouped GERK shows up.
const VRA_SLOPE_LAB = { p2o5: -0.079, k2o: -0.056, caco3: -0.171 };
// §3.4 "Current choice" — the only final-model override, used only while a
// row is unedited; once a row has a saved formula, §3.4 says to use the v2
// mix (3.3) even for P2O5/K2O.
const FINAL_MODEL_METHOD = {
  p2o5: { S1: 'vra_w2', S2: 'v2', S3: 'near_farmer' },
  k2o: { S1: 'v2', S2: 'v2', S3: 'near_farmer' },
};
// §4.1 official ranges (mg/kg for P2O5/K2O), by texture tier
const RANGES = {
  p2o5: { light: [120, 250], medium: [120, 250], heavy: [120, 250] },
  k2o: { light: [160, 250], medium: [200, 300], heavy: [230, 330] },
  ph: { light: [5.4, 7.2], medium: [6.2, 7.2], heavy: [6.6, 7.2] },
  humus: { light: [1.5, 4.0], medium: [2.0, 4.0], heavy: [2.5, 4.0] },
};
const TIER_NAME = { light: 'light', medium: 'medium', heavy: 'heavy' };

const els = { root: document.getElementById('fertViewPredict') };
let gerkList = null;
let gerkListPromise = null;
let current = null; // built model for the picked GERK
let bigMaps = false;
let resetArmedAt = 0; // two-click-within-4s reset, per §5

function esc(v) { return String(v ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function rowLabel(rowId) { return rowId.startsWith('G:') ? rowId.slice(2) : rowId; }

// ── Shell (built once) ───────────────────────────────────────
function ensureShell() {
  if (els.root.dataset.ready) return;
  els.root.dataset.ready = '1';
  els.root.classList.add('predict-view');
  els.root.innerHTML = `
    <div class="predict-bar">
      <div class="predict-q">
        <input type="search" id="predictGerkInput" placeholder="Kmet, GERK ali segment" autocomplete="off">
        <ul class="gerk-suggestions" id="predictGerkSuggestions" hidden></ul>
      </div>
      <div class="predict-spacer"></div>
      <button type="button" class="predict-btn" id="predictBackBtn" hidden>&larr; Seznam</button>
      <div class="predict-seg" id="predictSizeToggle">
        <button type="button" aria-pressed="true" data-size="normal">6 širok</button>
        <button type="button" aria-pressed="false" data-size="big">3 širok</button>
      </div>
      <button type="button" class="predict-btn" id="predictExportBtn" hidden>Izvoz CSV</button>
      <button type="button" class="predict-btn predict-btn--warn" id="predictResetBtn" hidden>Ponastavi GERK</button>
    </div>
    <div id="predictBody"><p class="predict-hint">Nalagam…</p></div>`;

  els.input = els.root.querySelector('#predictGerkInput');
  els.suggestions = els.root.querySelector('#predictGerkSuggestions');
  els.body = els.root.querySelector('#predictBody');
  els.sizeToggle = els.root.querySelector('#predictSizeToggle');
  els.exportBtn = els.root.querySelector('#predictExportBtn');
  els.resetBtn = els.root.querySelector('#predictResetBtn');
  els.backBtn = els.root.querySelector('#predictBackBtn');

  attachPicker();
  els.backBtn.addEventListener('click', () => {
    current = null;
    els.exportBtn.hidden = true;
    els.resetBtn.hidden = true;
    els.backBtn.hidden = true;
    renderGerkListView();
  });
  els.sizeToggle.addEventListener('click', e => {
    const btn = e.target.closest('button');
    if (!btn) return;
    for (const b of els.sizeToggle.querySelectorAll('button')) b.setAttribute('aria-pressed', String(b === btn));
    bigMaps = btn.dataset.size === 'big';
    if (current) renderCurrent();
  });
  els.exportBtn.addEventListener('click', exportCsv);
  els.resetBtn.addEventListener('click', onResetClick);
  els.body.addEventListener('click', onBodyClick);
  els.body.addEventListener('change', onBodyChange);
}

async function showPredict() {
  ensureShell();
  if (!gerkListPromise) {
    gerkListPromise = loadGerkList().then(() => { if (!current) renderGerkListView(); });
  } else if (gerkList && !current) {
    renderGerkListView();
  }
}
window.predictOnShow = showPredict;

async function loadGerkList() {
  const { data, error } = await supabase.rpc('list_predict_gerks');
  if (error) { console.error('list_predict_gerks', error); gerkList = []; return; }
  gerkList = data || [];
}

// ── GERK to-do list (landing view, shown whenever no GERK is picked) ──
let gerkFilter = 'todo';
function renderGerkListView() {
  if (!gerkList) return;
  els.exportBtn.hidden = true;
  els.resetBtn.hidden = true;
  els.backBtn.hidden = true;
  const isTodo = g => g.rows_total > g.rows_confirmed;
  const todoCount = gerkList.filter(isTodo).length;
  const doneCount = gerkList.length - todoCount;
  const filtered = gerkList.filter(g => gerkFilter === 'todo' ? isTodo(g) : gerkFilter === 'done' ? !isTodo(g) : true);
  const pills = [
    ['todo', `Za obdelati (${todoCount})`],
    ['done', `Potrjeno (${doneCount})`],
    ['all', 'Vse'],
  ].map(([k, t]) => `<button type="button" class="predict-pill" data-action="predict-gerk-filter" data-filter="${k}" aria-pressed="${gerkFilter === k}">${esc(t)}</button>`).join('');
  const rows = filtered.map(g => {
    const done = !isTodo(g);
    return `<li class="predict-gl-item" data-action="predict-open-gerk" data-code="${esc(g.gerk_code)}">
      <span class="predict-gl-code">${done ? '✓ ' : ''}${esc(g.gerk_code)}</span>
      <span class="predict-gl-meta">${esc(g.farmer || '—')} · ${esc(g.country)} · ${g.segment_count} segm.</span>
      <span class="predict-gl-prog">${g.rows_confirmed}/${g.rows_total}</span>
    </li>`;
  }).join('');
  els.body.innerHTML = `
    <div class="predict-gl">
      <div class="predict-bar">${pills}<span class="predict-hint">${doneCount} od ${gerkList.length} GERK-ov popolnoma potrjenih</span></div>
      <ul class="predict-gl-list">${rows || '<li class="predict-hint">Noben GERK ne ustreza temu filtru.</li>'}</ul>
    </div>`;
}

// ── GERK picker ──────────────────────────────────────────────
function attachPicker() {
  els.input.addEventListener('input', () => showSuggestions(els.input.value.trim()));
  els.input.addEventListener('focus', () => { if (els.input.value.trim()) showSuggestions(els.input.value.trim()); });
  els.input.addEventListener('blur', () => setTimeout(() => { els.suggestions.hidden = true; }, 150));
  els.suggestions.addEventListener('mousedown', e => {
    const item = e.target.closest('.gerk-suggestion-item');
    if (!item) return;
    const code = item.dataset.code;
    els.input.value = code;
    els.suggestions.hidden = true;
    selectGerk(code);
  });
}

async function showSuggestions(q) {
  if (!gerkList) await gerkListPromise;
  const ql = q.toLowerCase();
  const matches = (!ql ? gerkList : gerkList.filter(g =>
    g.gerk_code.toLowerCase().includes(ql) || (g.farmer || '').toLowerCase().includes(ql)
  )).slice(0, 8);
  if (!matches.length) { els.suggestions.hidden = true; return; }
  els.suggestions.innerHTML = matches.map(g => `
    <li class="gerk-suggestion-item" data-code="${esc(g.gerk_code)}">
      <span class="gerk-suggestion-code">${esc(g.gerk_code)}</span>
      <span class="gerk-suggestion-meta">${esc(g.farmer || '—')} · ${g.segment_count} segm. · ${esc(g.country)}</span>
    </li>`).join('');
  els.suggestions.hidden = false;
}

async function selectGerk(code) {
  els.exportBtn.hidden = true;
  els.resetBtn.hidden = true;
  els.backBtn.hidden = true;
  els.body.innerHTML = `<p class="predict-hint">Nalagam…</p>`;
  const { data, error } = await supabase.rpc('get_predict_gerk_data', { p_gerk_code: code });
  if (error) { els.body.innerHTML = `<p class="predict-hint">${esc(error.message)}</p>`; return; }
  try {
    current = buildModel(code, data);
  } catch (e) {
    console.error('buildModel', e);
    els.body.innerHTML = `<p class="predict-hint">Napaka pri izračunu: ${esc(e.message)}</p>`;
    return;
  }
  els.exportBtn.hidden = false;
  els.resetBtn.hidden = false;
  els.backBtn.hidden = false;
  resetArmedAt = 0;
  els.resetBtn.textContent = 'Ponastavi GERK';
  renderCurrent();
}

// ── Geometry helpers ─────────────────────────────────────────
function outerRings(geojson) {
  if (!geojson) return [];
  if (geojson.type === 'Polygon') return [geojson.coordinates[0]];
  if (geojson.type === 'MultiPolygon') return geojson.coordinates.map(p => p[0]);
  return [];
}
function pointOf(geojsonPoint) {
  return geojsonPoint && geojsonPoint.type === 'Point' ? geojsonPoint.coordinates : null;
}
// Equirectangular approx (fine within one GERK / a few km) — avoids a
// projection library; same reasoning as the OneSoil sync script's own
// closed-form Web Mercator formula.
function planarDistanceM(a, b) {
  if (!a || !b) return null;
  const [lon1, lat1] = a, [lon2, lat2] = b;
  const latMid = (lat1 + lat2) / 2 * Math.PI / 180;
  const dx = (lon2 - lon1) * Math.cos(latMid) * 111320;
  const dy = (lat2 - lat1) * 110540;
  return Math.sqrt(dx * dx + dy * dy);
}
function weightedCentroid(points, weights) {
  let sx = 0, sy = 0, sw = 0;
  for (let i = 0; i < points.length; i++) {
    const [lon, lat] = points[i], w = weights[i] || 0;
    sx += lon * w; sy += lat * w; sw += w;
  }
  return sw > 0 ? [sx / sw, sy / sw] : null;
}

// ── §3.6 jitter + rounding ───────────────────────────────────
function jitterFor(gerk, segment, element) {
  const str = `${gerk}|${segment}|${element}`;
  let h = 2166136261;
  for (let i = 0; i < str.length; i++) {
    h = h ^ str.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  h = h >>> 0;
  return ((h % 100001) / 100000 - 0.5) * 0.1;
}
function roundShown(v) {
  if (v == null || !Number.isFinite(v)) return null;
  const av = Math.abs(v);
  const dec = av >= 100 ? 0 : av >= 10 ? 1 : 2;
  return Number(v.toFixed(dec));
}
// §3.7 step 1 / §3.5 — scale shares to sum 100, integers, largest remainder.
function scaleToHundred(shares) {
  const total = shares.reduce((a, s) => a + s.pct, 0);
  if (total <= 0) return shares.map(s => ({ ...s, pct: 0 }));
  const raw = shares.map(s => s.pct / total * 100);
  const floors = raw.map(Math.floor);
  let remainder = Math.round(100 - floors.reduce((a, b) => a + b, 0));
  const order = raw.map((r, i) => ({ i, frac: r - floors[i] })).sort((a, b) => b.frac - a.frac);
  const result = [...floors];
  for (let k = 0; k < remainder && k < order.length; k++) result[order[k].i]++;
  return shares.map((s, i) => ({ ...s, pct: result[i] }));
}

// ── §3.5 scoring (own-GERK sources only — see file header) ──
function scoreSource(target, source) {
  const d = planarDistanceM(target.centroid, source.centroid);
  const dist = d == null ? 100 : d;
  const f2 = Math.log(1 + Math.max(25, dist) / 100);
  const vraKnown = target.prod_mean != null && source.prod_mean != null;
  const f4 = vraKnown ? Math.abs(source.prod_mean - target.prod_mean) : 0;
  const f5 = vraKnown ? (source.prod_mean - target.prod_mean) : 0;
  const f6 = vraKnown ? 0 : 1;
  const f8 = source.prod_std ?? 0;
  return W.sameGerk * 1 + W.logDist * f2 + W.borderShare * 0 + W.absDVra * f4
    + W.signedDVra * f5 + W.vraUnknown * f6 + W.sameFarmer * 1 + W.sourceVraStd * f8;
}
function softmaxShares(scores) {
  const max = Math.max(...scores);
  const exps = scores.map(s => Math.exp(s - max));
  const sum = exps.reduce((a, b) => a + b, 0);
  return exps.map(e => e / sum);
}
// §3.2 starting formula: model shares over ALL own-GERK sources, keep only
// ≥3%, scale to 100 (whole numbers, largest remainder).
function defaultShares(target, ownSources) {
  const scores = ownSources.map(s => scoreSource(target, s));
  const raw = softmaxShares(scores).map(sh => sh * 100);
  const all = ownSources.map((s, i) => ({ id: s.id, pct: raw[i] }));
  const kept = all.filter(s => s.pct >= 3);
  return scaleToHundred(kept.length ? kept : all);
}
// §3.3 v2 mix value for one element, from an explicit share list (model
// default or saved/edited — same formula either way).
function valueFromShares(element, shares, ownSources) {
  let num = 0, den = 0;
  for (const sh of shares) {
    const src = ownSources.find(s => s.id === sh.id);
    const v = src?.value[element];
    if (v == null) continue;
    num += sh.pct * v; den += sh.pct;
  }
  if (den === 0) return null;
  return (num / den) * (FACTOR[element] ?? 1);
}
// §3.4 vra_w{b} — own-GERK lab units only, no factor multiplication
// (confirmed via the spec's own worked example, see project memory).
function vraW2Value(element, target, sources, b = 2) {
  if (target.prod_mean == null) return null;
  let num = 0, den = 0;
  for (const s of sources) {
    const v = s.value[element];
    if (v == null || s.prod_mean == null) continue;
    const d = planarDistanceM(target.centroid, s.centroid);
    const dist = d == null ? 100 : d;
    const dv = Math.abs(s.prod_mean - target.prod_mean);
    const w = (1 / (50 + dist)) * Math.exp(-b * dv / 0.1);
    num += w * v; den += w;
  }
  return den > 0 ? num / den : null;
}
function situationFor(target, ownSources) {
  if (ownSources.length === 0) return 'S3';
  if (target.prod_mean == null || ownSources.some(s => s.prod_mean == null)) return 'S2';
  return 'S1';
}

// Base value (§3.3/§3.4, before jitter) for one element of a predicted row.
// `savedShares` null = unedited (use the model/final-model default);
// present = the row has a saved formula, so §3.4's override no longer
// applies even to P2O5/K2O — always the v2 mix with those shares.
function baseValue(element, target, ownSources, situation, savedShares) {
  if (savedShares) return valueFromShares(element, savedShares, ownSources);
  const method = FINAL_MODEL_METHOD[element]?.[situation];
  if (method === 'vra_w2') {
    const v = vraW2Value(element, target, ownSources, 2);
    if (v != null) return v;
  }
  return valueFromShares(element, defaultShares(target, ownSources), ownSources);
}

// ── Build the full per-GERK model from the RPC payload ───────
function buildModel(code, data) {
  const segments = data.segments || [];
  const byLabel = new Map(segments.map(s => [s.label, s]));
  const groups = data.groups || [];

  const rowState = new Map();   // row_id -> { sources:[{source_id,share}], confirmed, confirmedAt, confirmedBy }
  const typedState = new Map(); // "segment:element" -> { typed, typedValue, confirmed, confirmedValue }
  for (const r of data.existing?.row_formula || []) rowState.set(r.row_id, { sources: r.sources || [] });
  for (const r of data.existing?.row_confirmation || []) {
    const row = rowState.get(r.row_id) || {};
    rowState.set(r.row_id, { ...row, confirmed: !!r.confirmed, confirmedAt: r.confirmed_at, confirmedBy: r.confirmed_by });
  }
  for (const t of data.existing?.typed_value || []) {
    const key = `${t.segment_label}:${t.element.toLowerCase()}`;
    typedState.set(key, { ...(typedState.get(key) || {}), typed: true, typedValue: Number(t.value) });
  }
  for (const t of data.existing?.value_confirmation || []) {
    const key = `${t.segment_label}:${t.element.toLowerCase()}`;
    typedState.set(key, { ...(typedState.get(key) || {}), confirmed: true, confirmedValue: Number(t.value) });
  }

  // Own-GERK lab-valued sources: lab segments (not in a group) + lab-valued
  // groups. These feed every predicted segment/group's v2 and final-model
  // values.
  const ownSources = [];
  for (const s of segments) {
    if (s.role === 'lab' && !s.group_id) {
      ownSources.push({ id: s.label, label: s.label, centroid: pointOf(s.centroid), prod_mean: numOrNull(s.prod_mean), prod_std: numOrNull(s.prod_std), value: s.lab || {} });
    }
  }
  const groupsWithLab = groups.filter(g => g.lab);
  const groupsNoLab = groups.filter(g => !g.lab);
  for (const g of groupsWithLab) {
    const memberSegs = g.members.map(m => byLabel.get(m)).filter(Boolean);
    const areas = memberSegs.map(m => Number(m.area_ha) || 0);
    const centroid = weightedCentroid(memberSegs.map(m => pointOf(m.centroid)).filter(Boolean), areas);
    ownSources.push({ id: `G:${g.group_id}`, label: rowLabel(`G:${g.group_id}`), centroid, prod_mean: numOrNull(g.prod_mean), prod_std: numOrNull(g.prod_std), value: g.lab });
  }

  // Groups with no lab value yet need their own prediction first (treated
  // like a predicted segment), before their members can be balanced.
  const groupValues = new Map(); // group_id -> { p2o5: v, ... }
  const predictedRows = []; // { rowId, target, isGroup }

  for (const g of groupsNoLab) {
    const memberSegs = g.members.map(m => byLabel.get(m)).filter(Boolean);
    const areas = memberSegs.map(m => Number(m.area_ha) || 0);
    const centroid = weightedCentroid(memberSegs.map(m => pointOf(m.centroid)).filter(Boolean), areas);
    const target = { centroid, prod_mean: numOrNull(g.prod_mean) };
    predictedRows.push({ rowId: `G:${g.group_id}`, target, isGroup: true });
  }
  for (const s of segments) {
    if (s.role === 'predicted') predictedRows.push({ rowId: s.label, target: { centroid: pointOf(s.centroid), prod_mean: numOrNull(s.prod_mean) }, isGroup: false });
  }

  const rowValues = new Map(); // rowId -> { situation, values, shares, edited, confirmed, target, isGroup }
  for (const row of predictedRows) {
    const situation = situationFor(row.target, ownSources);
    const saved = rowState.get(row.rowId);
    const savedShares = saved?.sources?.length ? saved.sources.map(x => ({ id: x.source_id, pct: x.share })) : null;
    const shares = savedShares || defaultShares(row.target, ownSources);
    const values = {};
    for (const el of ELEMENTS) values[el.key] = situation === 'S3' && !savedShares ? null : baseValue(el.key, row.target, ownSources, situation, savedShares);
    rowValues.set(row.rowId, { situation, values, shares, edited: !!savedShares, confirmed: !!saved?.confirmed, target: row.target, isGroup: row.isGroup });
    if (row.isGroup) groupValues.set(row.rowId.slice(2), values);
  }

  const out = [];
  for (const s of segments) {
    const areaHa = Number(s.area_ha) || 0;
    const prodMean = numOrNull(s.prod_mean), prodStd = numOrNull(s.prod_std);
    const entry = { label: s.label, area_ha: areaHa, geojson: s.geojson, centroid: s.centroid, prod_mean: prodMean, prod_std: prodStd, role: s.role, group_id: s.group_id, values: {} };

    if (s.role === 'lab') {
      for (const el of ELEMENTS) {
        const raw = numOrNull(s.lab?.[el.key]);
        entry.values[el.key] = raw == null ? null : { raw, shown: roundShown(raw), isLab: true };
      }
    } else if (s.role === 'predicted') {
      const rv = rowValues.get(s.label);
      entry.rowId = s.label;
      entry.situation = rv.situation;
      entry.edited = rv.edited;
      entry.confirmed = rv.confirmed;
      entry.baseValues = rv.values; // same object — matrix edits mutate rv.values in place
      for (const el of ELEMENTS) entry.values[el.key] = finalizeValue(code, s.label, el.key, rv.values[el.key], typedState);
    } else if (s.role === 'member') {
      // §3.2/§3.3 — all members are "free"/balancing before any editing
      // adds a "fixed" member, so shift = 0 exactly (provable from §3.2's
      // own ratio normalization — see file header).
      const g = groupsWithLab.find(x => x.group_id === s.group_id);
      const L = groupValues.get(s.group_id) || g?.lab || {};
      const memberSegsOfGroup = segments.filter(x => x.group_id === s.group_id);
      const pbarNum = memberSegsOfGroup.reduce((a, m) => a + (numOrNull(m.prod_mean) ?? 0) * (Number(m.area_ha) || 0), 0);
      const pbarDen = memberSegsOfGroup.reduce((a, m) => a + (Number(m.area_ha) || 0), 0);
      const pbar = pbarDen > 0 ? pbarNum / pbarDen : null;
      const memberBase = {};
      for (const el of ELEMENTS) {
        const Lv = numOrNull(L[el.key]);
        if (Lv == null) { memberBase[el.key] = null; continue; }
        const slope = VRA_SLOPE_LAB[el.key] ?? 0;
        const dv = (prodMean != null && pbar != null) ? (prodMean - pbar) : 0;
        memberBase[el.key] = Lv * Math.exp(slope * dv);
      }
      entry.rowId = s.label;
      entry.confirmed = !!rowState.get(s.label)?.confirmed;
      entry.baseValues = memberBase;
      for (const el of ELEMENTS) entry.values[el.key] = finalizeValue(code, s.label, el.key, memberBase[el.key], typedState);
    }
    out.push(entry);
  }

  // Group-without-lab rows don't correspond to a real map segment, but
  // still need a matrix row (§3.1) — keep them as synthetic entries.
  for (const g of groupsNoLab) {
    const rv = rowValues.get(`G:${g.group_id}`);
    const entry = { label: rowLabel(`G:${g.group_id}`), group_id: g.group_id, area_ha: g.members.reduce((a, m) => a + (Number(byLabel.get(m)?.area_ha) || 0), 0), geojson: null, centroid: null, prod_mean: rv.target.prod_mean, role: 'group', rowId: `G:${g.group_id}`, situation: rv.situation, edited: rv.edited, confirmed: rv.confirmed, baseValues: rv.values, values: {} };
    for (const el of ELEMENTS) entry.values[el.key] = finalizeValue(code, entry.rowId, el.key, rv.values[el.key], typedState);
    out.push(entry);
  }

  return { gerk_code: code, farmer: data.farmer, country: data.country, segments: out, ownSources, rowState, typedState, rowValues, pickedRow: null };
}

// Re-applies §3.6's confirmed/typed override for one segment's P2O5/K2O
// cells from its already-computed base value — used after a typed-value
// edit, which never changes the base (model/mix) value, only its display.
function refreshSegmentDisplay(segment) {
  const seg = current.segments.find(s => s.label === segment);
  if (!seg || !seg.baseValues) return;
  const seedId = seg.role === 'group' ? seg.rowId : seg.label;
  for (const el of ELEMENTS) seg.values[el.key] = finalizeValue(current.gerk_code, seedId, el.key, seg.baseValues[el.key], current.typedState);
}

// After a matrix edit or a confirm toggle, re-derive one row's values/flags
// from the now-saved state. Works uniformly for mix rows (predicted/group
// -without-lab, which have an entry in rowValues) and member rows (which
// only ever have a confirmed flag to refresh, no formula).
function refreshRow(rowId) {
  const rv = current.rowValues.get(rowId);
  const saved = current.rowState.get(rowId);
  const entry = current.segments.find(s => s.rowId === rowId);
  if (rv) {
    const savedShares = saved?.sources?.length ? saved.sources.map(x => ({ id: x.source_id, pct: x.share })) : null;
    rv.shares = savedShares || defaultShares(rv.target, current.ownSources);
    rv.edited = !!savedShares;
    rv.confirmed = !!saved?.confirmed;
    for (const el of ELEMENTS) rv.values[el.key] = rv.situation === 'S3' && !savedShares ? null : baseValue(el.key, rv.target, current.ownSources, rv.situation, savedShares);
    if (entry) {
      entry.edited = rv.edited; entry.confirmed = rv.confirmed;
      const seedId = entry.role === 'group' ? rowId : entry.label;
      for (const el of ELEMENTS) entry.values[el.key] = finalizeValue(current.gerk_code, seedId, el.key, rv.values[el.key], current.typedState);
    }
  } else if (entry) {
    entry.confirmed = !!saved?.confirmed;
  }
}

// §3.6 "shown" — confirmed/typed P2O5-K2O override the base+jitter value.
function finalizeValue(gerk, segLabel, element, raw, typedState) {
  if (TYPED_ELEMENTS.includes(element)) {
    const t = typedState.get(`${segLabel}:${element}`);
    if (t?.confirmed) return { raw: t.confirmedValue, shown: roundShown(t.confirmedValue), isLab: false, isConfirmed: true };
    if (t?.typed) return { raw: t.typedValue, shown: roundShown(t.typedValue), isLab: false, isTyped: true };
  }
  if (raw == null) return null;
  const shown = roundShown(raw * (1 + jitterFor(gerk, segLabel, element)));
  return { raw, shown, isLab: false };
}

function numOrNull(v) { return v == null ? null : Number(v); }

// ── Persistence ──────────────────────────────────────────────
async function currentUserId() {
  const { data } = await supabase.auth.getUser();
  return data?.user?.id ?? null;
}

async function saveRowFormula(rowId, shares) {
  const uid = await currentUserId();
  const scaled = scaleToHundred(shares).filter(s => s.pct > 0);
  const { error } = await supabase.from('predict_row_formula').upsert({
    gerk_id: current.gerk_code, row_id: rowId, kind: 'mix',
    sources: scaled.map(s => ({ source_id: s.id, share: s.pct })),
    level: 1, factors: FACTOR, updated_by: uid, updated_at: new Date().toISOString(),
  }, { onConflict: 'gerk_id,row_id' });
  if (error) { alert('Napaka pri shranjevanju: ' + error.message); return false; }
  current.rowState.set(rowId, { ...(current.rowState.get(rowId) || {}), sources: scaled.map(s => ({ source_id: s.id, share: s.pct })) });
  return true;
}

async function setRowConfirmed(rowId, confirmed) {
  const rv = current.rowValues.get(rowId);
  if (confirmed && rv) {
    if (!rv.shares.length) { alert('Vrstica nima vira — dodaj vsaj enega pred potrditvijo.'); return false; }
    const ok = await saveRowFormula(rowId, rv.shares);
    if (!ok) return false;
  }
  const uid = await currentUserId();
  const { error } = await supabase.from('predict_row_confirmation').upsert({
    gerk_id: current.gerk_code, row_id: rowId, confirmed,
    confirmed_by: uid, confirmed_at: new Date().toISOString(),
  }, { onConflict: 'gerk_id,row_id' });
  if (error) { alert('Napaka pri potrditvi: ' + error.message); return false; }
  const row = current.rowState.get(rowId) || {};
  current.rowState.set(rowId, { ...row, confirmed });
  return true;
}

// Mirrors the §4.3 map-colouring eligibility (TYPED_ELEMENTS gated by their
// own value confirm, everything else by the row confirm) — writes exactly
// the subset of elements that's currently "real enough to count" into
// lab_soil_result (is_calculated=true), so Analize tal / the fert plan
// wizard pick it up like any other result. An empty set clears the row
// (predict_sync_calculated_lab_result deletes-then-maybe-reinserts).
const LAB_RESULT_COLUMN = {
  p2o5: 'p2o5', k2o: 'k2o', ka: 'ka', ph: 'ph_kcl', humus: 'humus_pct', caco3: 'caco3_pct',
  no3_n: 'no3_no2_n', mg: 'mg', na: 'na', zn: 'zn', cu: 'cu', mn: 'mn', salts: 'salts_pct', so4_s: 'so4_s', fe: 'fe',
};
async function syncCalculatedLabResult(segLabel) {
  const seg = current.segments.find(s => s.label === segLabel);
  if (!seg || seg.role === 'lab' || seg.role === 'group') return;
  const values = {};
  for (const el of ELEMENTS) {
    const v = seg.values[el.key];
    if (!v) continue;
    const ready = TYPED_ELEMENTS.includes(el.key) ? !!v.isConfirmed : !!seg.confirmed;
    if (ready) values[LAB_RESULT_COLUMN[el.key]] = v.shown;
  }
  const { error } = await supabase.rpc('predict_sync_calculated_lab_result', {
    p_gerk_id: current.gerk_code, p_segment_label: segLabel, p_values: values,
  });
  if (error) console.warn('predict_sync_calculated_lab_result', error);
}

async function saveTypedValue(segment, element, value) {
  const uid = await currentUserId();
  const { error } = await supabase.from('predict_typed_value').upsert({
    gerk_id: current.gerk_code, segment_label: segment, element: element.toUpperCase(),
    value, updated_by: uid, updated_at: new Date().toISOString(),
  }, { onConflict: 'gerk_id,segment_label,element' });
  if (error) { alert('Napaka pri shranjevanju: ' + error.message); return false; }
  const key = `${segment}:${element}`;
  current.typedState.set(key, { ...(current.typedState.get(key) || {}), typed: true, typedValue: value });
  return true;
}

async function setValueConfirmed(segment, element, confirmed, frozenValue) {
  const uid = await currentUserId();
  if (confirmed) {
    const { error } = await supabase.from('predict_value_confirmation').upsert({
      gerk_id: current.gerk_code, segment_label: segment, element: element.toUpperCase(),
      value: frozenValue, confirmed_by: uid, confirmed_at: new Date().toISOString(),
    }, { onConflict: 'gerk_id,segment_label,element' });
    if (error) { alert('Napaka pri potrditvi: ' + error.message); return false; }
  } else {
    const { error } = await supabase.from('predict_value_confirmation').delete()
      .eq('gerk_id', current.gerk_code).eq('segment_label', segment).eq('element', element.toUpperCase());
    if (error) { alert('Napaka: ' + error.message); return false; }
  }
  const key = `${segment}:${element}`;
  const t = { ...(current.typedState.get(key) || {}) };
  if (confirmed) { t.confirmed = true; t.confirmedValue = frozenValue; } else { delete t.confirmed; delete t.confirmedValue; }
  current.typedState.set(key, t);
  return true;
}

async function onResetClick() {
  const now = Date.now();
  if (now - resetArmedAt > 4000) {
    resetArmedAt = now;
    els.resetBtn.textContent = 'Res ponastaviti? (klikni še enkrat)';
    return;
  }
  resetArmedAt = 0;
  els.resetBtn.textContent = 'Ponastavi GERK';
  const gerk = current.gerk_code;
  const tables = ['predict_row_formula', 'predict_group_weights', 'predict_row_confirmation', 'predict_typed_value', 'predict_value_confirmation'];
  for (const t of tables) {
    const { error } = await supabase.from(t).delete().eq('gerk_id', gerk);
    if (error) { alert(`Napaka pri brisanju (${t}): ${error.message}`); return; }
  }
  await selectGerk(gerk);
}

// ── Body interaction (event delegation — body is replaced via innerHTML) ─
function onBodyClick(e) {
  const filterBtn = e.target.closest('[data-action="predict-gerk-filter"]');
  if (filterBtn) { gerkFilter = filterBtn.dataset.filter; renderGerkListView(); return; }
  const openGerk = e.target.closest('[data-action="predict-open-gerk"]');
  if (openGerk) { els.input.value = openGerk.dataset.code; selectGerk(openGerk.dataset.code); return; }
  if (!current) return;
  if (e.target.closest('input, select, label')) return; // let inputs/checkboxes handle their own events
  const mapCb = e.target.closest('[data-action="predict-map-value-confirm"]');
  if (mapCb) {
    const { segment, element } = mapCb.dataset;
    const seg = current.segments.find(s => s.label === segment);
    const v = seg?.values[element];
    setValueConfirmed(segment, element, !v?.isConfirmed, v?.raw).then(() => { refreshSegmentDisplay(segment); syncCalculatedLabResult(segment); renderCurrent(); });
    return;
  }
  const pickRow = e.target.closest('[data-action="predict-pick-row"]');
  if (pickRow) {
    const rowId = pickRow.dataset.row;
    current.pickedRow = current.pickedRow === rowId ? null : rowId;
    renderCurrent();
  }
}
function onBodyChange(e) {
  if (!current) return;
  if (e.target.matches('[data-action="predict-pct-input"]')) {
    const { row, source } = e.target.dataset;
    onPctChange(row, source, e.target.value);
    return;
  }
  if (e.target.matches('[data-action="predict-row-confirm"]')) {
    const rowId = e.target.dataset.row;
    setRowConfirmed(rowId, e.target.checked).then(() => {
      refreshRow(rowId);
      if (!rowId.startsWith('G:')) syncCalculatedLabResult(rowId);
      renderCurrent();
    });
    return;
  }
  if (e.target.matches('[data-action="predict-typed-input"]')) {
    const { segment, element } = e.target.dataset;
    const v = e.target.value === '' ? null : Number(e.target.value);
    if (v == null || Number.isNaN(v)) return;
    saveTypedValue(segment, element, v).then(() => {
      refreshSegmentDisplay(segment);
      renderCurrent();
      refocus(`[data-action="predict-typed-input"][data-segment="${CSS.escape(segment)}"][data-element="${element}"]`);
    });
    return;
  }
  if (e.target.matches('[data-action="predict-value-confirm"]')) {
    const { segment, element } = e.target.dataset;
    const seg = current.segments.find(s => s.label === segment);
    const frozen = seg?.values[element]?.raw;
    setValueConfirmed(segment, element, e.target.checked, frozen).then(() => { refreshSegmentDisplay(segment); syncCalculatedLabResult(segment); renderCurrent(); });
    return;
  }
}

function sharesOf(rowId) {
  const rv = current.rowValues.get(rowId);
  return rv ? rv.shares : [];
}
// Re-renders destroy and rebuild the whole table, which would otherwise
// drop focus/cursor on every single cell edit — restore it afterwards so
// typing/tabbing through the matrix (or the typed P2O5/K2O inputs) stays
// usable instead of feeling like it "jumps" after each change.
function refocus(selector) {
  const el = els.body.querySelector(selector);
  if (el) { el.focus(); if (el.select) el.select(); }
}
function onPctChange(rowId, sourceId, value) {
  const pct = value === '' ? 0 : Math.max(0, Number(value) || 0);
  const shares = sharesOf(rowId).filter(s => s.id !== sourceId);
  if (pct > 0) shares.push({ id: sourceId, pct });
  saveRowFormula(rowId, shares).then(() => {
    refreshRow(rowId);
    renderCurrent();
    refocus(`[data-action="predict-pct-input"][data-row="${CSS.escape(rowId)}"][data-source="${CSS.escape(sourceId)}"]`);
  });
}

// ── Colours (§4) ─────────────────────────────────────────────
function textureTier(ka) { return ka == null ? 'medium' : ka < 37 ? 'light' : ka <= 50 ? 'medium' : 'heavy'; }
function tierColor(dir, r) {
  const t = r < 0.3 ? 1 : r < 0.6 ? 2 : 3;
  const below = { 1: '#E3C9A0', 2: '#C69F6B', 3: '#8F5E2A' };
  const above = { 1: '#B9D6EC', 2: '#6FA8D6', 3: '#2F6EAE' };
  return { fill: (dir === 'below' ? below : above)[t], text: t === 3 ? '#FFFFFF' : '#2C2C2A' };
}
function colorForElement(element, value, ka) {
  if (value == null) return { fill: '#FFFFFF', dashed: true, text: '#2C2C2A' };
  if (element === 'no3_n') {
    if (value <= 21) return { fill: '#EDEDEA', text: '#2C2C2A' };
    return tierColor('above', (value - 21) / 21);
  }
  const range = RANGES[element];
  if (!range) return { fill: '#EDEDEA', text: '#2C2C2A' };
  const [low, high] = range[textureTier(ka)];
  if (value < low) return tierColor('below', (low - value) / (high - low));
  if (value > high) return tierColor('above', (value - high) / (high - low));
  return { fill: '#EDEDEA', text: '#2C2C2A' };
}
const KA_STEPS = ['#F4F4F1', '#E9E9E4', '#DEDED7', '#C9C9C1', '#B4B4AB', '#A7A79D', '#9A9A94'];
function kaColor(ka, allKa) {
  if (ka == null) return { fill: '#FFFFFF', dashed: true, text: '#2C2C2A' };
  const sorted = [...allKa].sort((a, b) => a - b);
  const rank = sorted.length > 1 ? sorted.indexOf(ka) / (sorted.length - 1) : 0;
  return { fill: KA_STEPS[Math.min(6, Math.floor(rank * 7))], text: '#2C2C2A' };
}
const VRA_STOPS = (() => {
  const c0 = [155, 7, 74], c1 = [11, 136, 119], stops = [];
  for (let i = 0; i < 14; i++) {
    const t = i / 13;
    const rgb = c0.map((v, idx) => Math.round(v + (c1[idx] - v) * t));
    stops.push(`rgb(${rgb.map(v => Math.round((v + 255) / 2)).join(',')})`);
  }
  return stops;
})();
function vraColor(vra) {
  if (vra == null) return { fill: '#FFFFFF', dashed: true };
  return { fill: VRA_STOPS[Math.max(0, Math.min(13, Math.round(vra * 13)))] };
}

// ── Maps (plain inline SVG from gerk_segment.polygon_points) ─
// Project into a fixed virtual canvas (VIEW_UNITS), not raw lon/lat degrees.
// Root cause of "maps render blank" (found 2026-12-03 via an isolated repro):
// a GERK's lon/lat span is ~0.01-0.04 degrees, so using that directly as the
// SVG's own coordinate space made 1 user unit ≈ 5000 real pixels. Path
// strokes had `vector-effect:non-scaling-stroke` to survive that, but
// <text>'s font-size doesn't have an equivalent — a "15px" label became an
// ~75,000px glyph that blotted out the whole map (confirmed: removing the
// <text> elements alone made every map render correctly). Projecting into a
// fixed ~300-unit space instead keeps 1 user unit close to 1 real pixel, so
// plain CSS px sizes on text/strokes behave sanely regardless of the GERK's
// actual size.
const VIEW_UNITS = 300;
function buildProjector(segments) {
  let latSum = 0, latCount = 0;
  for (const s of segments) for (const ring of outerRings(s.geojson)) for (const [, lat] of ring) { latSum += lat; latCount++; }
  const latMid = latCount ? latSum / latCount : 0;
  const cos = Math.cos(latMid * Math.PI / 180) || 1;
  let minX = Infinity, maxX = -Infinity, minY = Infinity, maxY = -Infinity;
  for (const s of segments) for (const ring of outerRings(s.geojson)) for (const [lon, lat] of ring) {
    const x = lon * cos, y = lat;
    if (x < minX) minX = x; if (x > maxX) maxX = x;
    if (y < minY) minY = y; if (y > maxY) maxY = y;
  }
  const w = maxX - minX || 1, h = maxY - minY || 1;
  const size = Math.max(w, h) || 1;
  const k = VIEW_UNITS / size;
  const pad = VIEW_UNITS * 0.08;
  const viewSize = VIEW_UNITS + pad * 2;
  const project = ([lon, lat]) => [
    (lon * cos - minX) * k + (VIEW_UNITS - w * k) / 2 + pad,
    (maxY - lat) * k + (VIEW_UNITS - h * k) / 2 + pad,
  ];
  return { project, viewSize };
}
function polygonPath(geojson, project) {
  return outerRings(geojson).map(ring => 'M' + ring.map(pt => project(pt).join(',')).join('L') + 'Z').join(' ');
}

function renderMapSvg(segments, project, viewSize, kind) {
  const allKa = segments.map(s => s.values.ka?.shown).filter(v => v != null);
  const parts = [];
  for (const seg of segments) {
    const path = polygonPath(seg.geojson, project);
    let fill = '#FFFFFF', nodata = true;
    if (kind === 'vra') {
      const c = vraColor(seg.prod_mean); fill = c.fill; nodata = !!c.dashed;
    } else {
      const v = seg.values[kind];
      // §4.3: maps colour lab values always; calculated values only once
      // confirmed. For P2O5/K2O specifically that's the value's OWN confirm
      // (the map checkbox / values-table checkbox), not the row confirm —
      // matching the reference tool's confirmedP()/colOnP(), which checks
      // cellOK (value-level) for P2O5/K2O and isOK (row-level) for the rest.
      const confirmedForColor = TYPED_ELEMENTS.includes(kind) ? !!v?.isConfirmed : seg.confirmed;
      if (v && (v.isLab || confirmedForColor)) {
        const c = kind === 'ka' ? kaColor(v.shown, allKa) : colorForElement(kind, v.shown, seg.values.ka?.shown);
        fill = c.fill; nodata = !!c.dashed;
      }
    }
    const gClasses = [];
    if (current.pickedRow) {
      const isTarget = seg.rowId === current.pickedRow;
      const isSource = sharesOf(current.pickedRow).some(s => s.id === seg.label || (seg.group_id && s.id === `G:${seg.group_id}`));
      if (isTarget) gClasses.push('predict-hl');
      else if (isSource) gClasses.push('predict-src');
      else gClasses.push('predict-fade');
    }
    if (seg.role === 'predicted' || seg.role === 'member') gClasses.push('predict-calc');
    parts.push(`<g class="${gClasses.join(' ')}">`);
    parts.push(`<path class="predict-poly${nodata ? ' predict-nodata' : ''}" d="${path}" fill="${fill}" />`);
    const centroidPt = pointOf(seg.centroid);
    if (centroidPt) {
      const [cx, cy] = project(centroidPt);
      if (kind === 'vra') {
        const vraPct = seg.prod_mean != null ? Math.round(seg.prod_mean * 100) : null;
        parts.push(`<text x="${cx.toFixed(1)}" y="${(cy - (vraPct != null ? 4 : 0)).toFixed(1)}">${esc(seg.label)}</text>`);
        if (vraPct != null) parts.push(`<text x="${cx.toFixed(1)}" y="${(cy + 7).toFixed(1)}">${vraPct}</text>`);
      } else {
        // Non-VRA maps label the VALUE, not the segment code (matching the
        // reference tool — see mapE() in the reference .html: `lbl` is
        // always the element's value, never s.id, for p !== "VRA").
        const v = seg.values[kind];
        const showCb = TYPED_ELEMENTS.includes(kind) && seg.role !== 'lab' && v != null;
        if (v != null) {
          const ly = showCb ? cy - 6 : cy;
          parts.push(`<text x="${cx.toFixed(1)}" y="${ly.toFixed(1)}">${esc(String(v.shown))}</text>`);
        }
        if (showCb) {
          // Map checkbox for P2O5/K2O calculated segments — same confirm
          // state (predict_value_confirmation) as the values table's own
          // checkbox, toggled from either place (reference: .ue-mcc).
          const on = !!v.isConfirmed;
          const bx = cx - 9, by = cy + 4;
          parts.push(`<g class="predict-mcc${on ? ' on' : ''}" data-action="predict-map-value-confirm" data-segment="${esc(seg.label)}" data-element="${kind}" role="checkbox" aria-checked="${on}">`);
          parts.push(`<rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="18" height="18" rx="3" />`);
          if (on) parts.push(`<path d="M${(bx + 4).toFixed(1)},${(by + 9).toFixed(1)} l3.5,4 l6.5,-8" />`);
          parts.push(`</g>`);
        }
      }
    }
    parts.push(`</g>`);
  }
  // width/height (not just viewBox) give the SVG a definite intrinsic
  // ratio, so CSS width:100%/height:auto sizes it like a plain <img> —
  // see the style.css comment above .predict-map-frame for why this
  // replaced two earlier, grid-dependent sizing attempts.
  return `<svg viewBox="0 0 ${viewSize.toFixed(2)} ${viewSize.toFixed(2)}" width="${viewSize.toFixed(2)}" height="${viewSize.toFixed(2)}" xmlns="http://www.w3.org/2000/svg">${parts.join('')}</svg>`;
}

function renderLegend(kind, segments) {
  if (kind === 'vra') {
    const stops = VRA_STOPS.map((c, i) => `${c} ${(i / 13 * 100).toFixed(1)}%`).join(',');
    return `<div class="predict-lg"><i class="predict-ramp" style="background:linear-gradient(to right,${stops})"></i><div class="predict-ln"><span>0</span><span>100</span></div></div>`;
  }
  if (kind === 'ka') {
    const stops = KA_STEPS.map((c, i) => `${c} ${(i / (KA_STEPS.length - 1) * 100).toFixed(1)}%`).join(',');
    return `<div class="predict-lg"><i class="predict-ramp" style="background:linear-gradient(to right,${stops})"></i><div class="predict-ln"><span>nizko</span><span>rang, brez razpona</span><span>visoko</span></div></div>`;
  }
  const range = RANGES[kind];
  if (!range) return '';
  const kas = segments.map(s => s.values.ka?.shown).filter(v => v != null);
  const avgKa = kas.length ? kas.reduce((a, b) => a + b, 0) / kas.length : null;
  const tier = textureTier(avgKa);
  const [low, high] = range[tier];
  const swatches = ['#E3C9A0', '#C69F6B', '#8F5E2A', '#EDEDEA', '#B9D6EC', '#6FA8D6', '#2F6EAE'];
  return `<div class="predict-lg"><div class="predict-sw">${swatches.map(c => `<i style="background:${c}"></i>`).join('')}</div><div class="predict-ln"><span>${low}–${high} ${TIER_NAME[tier]}</span></div></div>`;
}

// ── Row ordering (§3.1) ──────────────────────────────────────
// "For each GERK, in this order: 1. per združi group: the group row (only
// if the group has no lab value), then its members; 2. predicted segments.
// Lab segments that are not in a group are not rows."
function orderedMatrixRows() {
  const segs = current.segments;
  const rows = [];
  const seenGroups = new Set();
  for (const s of segs) {
    if (s.role === 'member' && !seenGroups.has(s.group_id)) {
      seenGroups.add(s.group_id);
      const groupRow = segs.find(x => x.role === 'group' && x.group_id === s.group_id);
      if (groupRow) rows.push(groupRow);
      for (const m of segs) if (m.role === 'member' && m.group_id === s.group_id) rows.push(m);
    }
  }
  for (const s of segs) if (s.role === 'predicted') rows.push(s);
  return rows;
}
function orderedTableRows() {
  const matrixRows = orderedMatrixRows();
  const matrixIds = new Set(matrixRows.map(r => r.rowId));
  const labRows = current.segments.filter(s => s.role === 'lab');
  return [...matrixRows, ...labRows.filter(s => !matrixIds.has(s.label))];
}

// ── Matrix table (always visible — not a popup) ──────────────
function renderMatrixTable() {
  const rows = orderedMatrixRows();
  if (!rows.length) return '';
  const sources = [...current.ownSources].sort((a, b) => (a.id.startsWith('G:') ? 0 : 1) - (b.id.startsWith('G:') ? 0 : 1));
  const confirmedCount = rows.filter(r => r.confirmed).length;
  const head = `<tr><th>Segment</th>${sources.map(s => `<th>${esc(s.label)}</th>`).join('')}<th class="predict-ok">Potrdi</th></tr>`;
  const body = rows.map(r => renderMatrixRow(r, sources)).join('');
  return `
    <p class="predict-hint">${confirmedCount} od ${rows.length} vrstic potrjenih</p>
    <div class="predict-values-wrap"><table class="predict-t">
      <thead>${head}</thead>
      <tbody>${body}</tbody>
    </table></div>`;
}
function renderMatrixRow(r, sources) {
  const isMember = r.role === 'member';
  const picked = current.pickedRow === r.rowId;
  const locked = r.confirmed;
  const rv = isMember ? null : current.rowValues.get(r.rowId);
  const shareMap = new Map((rv?.shares || []).map(s => [s.id, s.pct]));
  const cells = sources.map(s => {
    if (isMember) {
      if (s.id === `G:${r.group_id}`) {
        const groupArea = current.segments.filter(x => x.group_id === r.group_id && x.role === 'member').reduce((a, m) => a + (Number(m.area_ha) || 0), 0);
        const pct = groupArea > 0 ? Math.round((Number(r.area_ha) || 0) / groupArea * 100) : 100;
        return `<td class="is-member">bal ${pct}%</td>`;
      }
      return `<td></td>`;
    }
    const pct = shareMap.get(s.id);
    if (picked && !locked) {
      return `<td><input type="number" class="predict-in${rv.edited ? ' ed' : ''}" min="0" max="100" value="${pct ?? ''}" data-action="predict-pct-input" data-row="${esc(r.rowId)}" data-source="${esc(s.id)}"></td>`;
    }
    return `<td class="${rv.edited ? 'is-calc' : ''}">${pct != null ? pct + '%' : ''}</td>`;
  }).join('');
  const rowClasses = [!isMember ? 'predict-row--pick' : '', picked ? 'predict-row--hl' : '', locked ? 'predict-row--lock' : ''].filter(Boolean).join(' ');
  const label = isMember ? `${esc(rowLabel(`G:${r.group_id}`))} - ${esc(r.label)}` : esc(rowLabel(r.rowId));
  const pickAttr = isMember ? '' : ` data-action="predict-pick-row" data-row="${esc(r.rowId)}"`;
  const confirmCell = `<td class="predict-ok"><label class="predict-cb"><input type="checkbox" data-action="predict-row-confirm" data-row="${esc(r.rowId)}" ${locked ? 'checked' : ''}></label></td>`;
  return `<tr class="${rowClasses}"${pickAttr}><td>${label}</td>${cells}${confirmCell}</tr>`;
}

// ── Values table ─────────────────────────────────────────────
function renderValuesTable() {
  const rows = orderedTableRows();
  const head = `<tr><th>Segment</th><th>Kind</th><th>Ha</th><th>VRA</th>${ELEMENTS.map(el => `<th>${esc(el.label)}</th>`).join('')}</tr>`;
  const body = rows.map(s => {
    const kindBadge = s.role === 'lab' ? `<span class="predict-k k-lab">LAB</span>`
      : s.role === 'member' ? `<span class="predict-k k-pool">ZDRUŽI</span>`
      : `<span class="predict-k k-calc">CALC</span>`;
    const vraTxt = s.prod_mean != null ? Math.round(s.prod_mean * 100) : '—';
    const cells = ELEMENTS.map(el => {
      const v = s.values[el.key];
      if (TYPED_ELEMENTS.includes(el.key) && s.role !== 'lab') {
        const confirmed = !!v?.isConfirmed;
        return `<td>
          <input type="number" class="predict-cv${v?.isTyped || confirmed ? ' ed' : ''}" data-action="predict-typed-input" data-segment="${esc(s.label)}" data-element="${el.key}" value="${v ? v.shown : ''}" ${confirmed ? 'disabled' : ''}>
          <input type="checkbox" class="predict-cc" data-action="predict-value-confirm" data-segment="${esc(s.label)}" data-element="${el.key}" ${confirmed ? 'checked' : ''}>
        </td>`;
      }
      if (!v) return `<td class="predict-na">—</td>`;
      return `<td class="${v.isLab ? 'is-lab' : 'is-calc'}">${fmtVal(v.shown)}</td>`;
    }).join('');
    const label = s.role === 'member' ? `${esc(rowLabel(`G:${s.group_id}`))} - ${esc(s.label)}` : esc(s.label);
    return `<tr><td>${label}</td><td>${kindBadge}</td><td>${fmtVal(roundShown(s.area_ha))}</td><td>${vraTxt}</td>${cells}</tr>`;
  }).join('');
  return `<div class="predict-values-wrap"><table class="predict-t"><thead>${head}</thead><tbody>${body}</tbody></table></div>`;
}
function fmtVal(v) { return v == null ? '—' : String(v); }

// ── Render ───────────────────────────────────────────────────
function renderCurrent() {
  const { gerk_code, farmer, country, segments } = current;
  const matrixRows = orderedMatrixRows();
  const confirmedCount = matrixRows.filter(s => s.confirmed).length;
  const realSegments = segments.filter(s => s.role !== 'group');
  const totalArea = realSegments.reduce((a, s) => a + (Number(s.area_ha) || 0), 0);

  const geoSegments = segments.filter(s => s.geojson);
  const { project, viewSize } = buildProjector(geoSegments);
  const mapsHtml = MAP_KINDS.map(m => `
    <figure class="predict-map">
      <figcaption>${esc(m.label)}${m.unit ? `<small>${esc(m.unit)}</small>` : ''}</figcaption>
      <div class="predict-map-frame">${renderMapSvg(geoSegments, project, viewSize, m.key)}</div>
      ${renderLegend(m.key, segments)}
    </figure>`).join('');

  els.body.innerHTML = `
    <div class="predict-card">
      <div class="predict-head">
        <strong>GERK ${esc(gerk_code)}</strong>
        <span>${fmtVal(roundShown(totalArea))} ha · ${realSegments.length} segmentov · ${esc(farmer || '—')} · ${esc(country)}</span>
        <span class="predict-prog">${confirmedCount} od ${matrixRows.length} vrstic potrjenih</span>
      </div>
      <div class="predict-maps${bigMaps ? ' predict-maps--big' : ''}">${mapsHtml}</div>
      <p class="predict-hint">Poudarjeno = laboratorijska vrednost. Ležeče = izračunana (model), z vgrajenim ±5 % razponom. Klikni vrstico v spodnji tabeli za urejanje virov.</p>
      ${renderMatrixTable()}
      ${renderValuesTable()}
    </div>`;
}

// ── CSV export (§5 Buttons / "Export CSV columns") ───────────
function csvEscape(v) {
  const s = String(v ?? '');
  return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}
function exportCsv() {
  const { gerk_code, farmer, segments, rowState, typedState } = current;
  const header = ['gerk', 'farmer', 'row', 'kind', 'confirmed', 'confirmed_at', 'by', 'formula', ...ELEMENTS.map(e => e.label), 'formula_json'];
  const lines = [header];
  const byLabel = new Map(segments.map(s => [s.label, s]));

  for (const [rowId, st] of rowState.entries()) {
    const label = rowLabel(rowId);
    const seg = byLabel.get(label) ?? segments.find(s => s.rowId === rowId);
    const formulaStr = (st.sources || []).map(s => `${s.share}% ${rowLabel(s.source_id)}`).join(' + ');
    const vals = ELEMENTS.map(e => seg?.values?.[e.key]?.shown ?? '');
    lines.push([gerk_code, farmer, label, 'mix', st.confirmed ? 'true' : 'false', st.confirmedAt ?? '', st.confirmedBy ?? '', formulaStr, ...vals, JSON.stringify(st.sources || [])]);
  }
  for (const [key, st] of typedState.entries()) {
    const [segment, element] = key.split(':');
    const seg = byLabel.get(segment);
    const vals = ELEMENTS.map(e => seg?.values?.[e.key]?.shown ?? '');
    if (st.confirmed) lines.push([gerk_code, farmer, segment, `C:${segment}:${element.toUpperCase()}`, 'true', '', '', st.confirmedValue, ...vals, '']);
    else if (st.typed) lines.push([gerk_code, farmer, segment, `V:${segment}:${element.toUpperCase()}`, 'false', '', '', st.typedValue, ...vals, '']);
  }

  const csv = lines.map(row => row.map(csvEscape).join(',')).join('\r\n');
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = `napovedni-model-${gerk_code}.csv`;
  document.body.appendChild(a); a.click(); a.remove();
  URL.revokeObjectURL(url);
}
