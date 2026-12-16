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
// Scoring core (2026-12-07): ported from the validated reference in
// scripts/erp_package/erp_package/4_simplified_scoring/soil_scoring.ts +
// SCORING_FORMULAS.md — real border-length weighting and real cross-GERK
// lab-unit sourcing (both previously missing — see
// supabase/schema/migration_predict_borders_and_cross_gerk.sql for the
// RPC's `borders`/`other_segments`), the full final-model method set per
// element×situation (not just vra_w2/v2), and full-precision model
// constants from that package's example/model.json (the real trained 2026
// model, not a placeholder).
//
// Still-known simplifications: group member "weight" editing (§3.3
// group_weights) is not exposed — members always show their area-based
// balancing share as read-only "bal X%"; Shift+click map re-scoring isn't
// built — every source column always has an editable input on the picked
// row instead (same net effect, simpler to use); the editable MATRIX only
// ever lists this GERK's own sources as columns (manual overrides are
// own-GERK-only) — the automatic/default value and % breakdown can include
// cross-GERK sources (shown via a title/tooltip on the row), but picking
// one by hand isn't built.
//
// Farmer-wide screen (2026-12-16, Matej: work through one customer's
// segments "all at once", not one GERK at a time): clicking a farmer-group
// header on the to-do list opens EVERY one of that farmer's GERKs as
// separate `.predict-card`s stacked on one screen, instead of only one GERK
// at a time. The module state below went from a single `current` model to
// a `models` Map (gerk_code -> built model) so that's just "one entry" in
// the single-GERK case — every render/interaction function now takes an
// explicit `model` argument (resolved per-event from the clicked element's
// closest `[data-gerk]` ancestor) rather than closing over a shared mutable
// global, since a stray in-flight async save must keep writing to the GERK
// it started on even if the admin has since clicked into a different card.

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

// Full-precision 2026 model ("2026-11-20"), copied verbatim from
// scripts/erp_package/erp_package/4_simplified_scoring/4_simplified_scoring/
// example/model.json — the real trained model, not a placeholder. Element
// keys lower-cased to match this file's own ELEMENTS keys; nothing else
// changed. vra_slope/vra_slope_region are all 0 in this version (so
// exp(g·ΔVRA) = 1 everywhere right now) — ported anyway, starts working for
// free the moment the model is retrained with non-zero slopes.
const MODEL = {
  v2: {
    w: [2.3804669099908367, -2.1780699973577056, -0.4782354435931672, -1.3468573555701846, -0.20152218173309294, 9.755812616459283e-08, 0.039517213944368315, -0.1484651560217995],
    missing_vra_as_zero: true,
    factor: { ph: 0.999715, ka: 0.994284, caco3: 0.963935, humus: 0.994117, no3_n: 0.979492, p2o5: 0.970774, k2o: 0.986932, mg: 0.992258, na: 0.994441, zn: 0.977033, cu: 0.973831, mn: 0.89014, salts: 0.95467, so4_s: 0.974167, fe: 0.989532 },
    vra_slope: { ph: 0, ka: 0, caco3: 0, humus: 0, no3_n: 0, p2o5: 0, k2o: 0, mg: 0, na: 0, zn: 0, cu: 0, mn: 0, salts: 0, so4_s: 0, fe: 0 },
    regions: ['CENTRAL_SLO', 'EAST_SLO', 'PRIMORSKA_SLO'],
    vra_slope_region: {
      CENTRAL_SLO: { ph: 0, ka: 0, caco3: 0, humus: 0, no3_n: 0, p2o5: 0, k2o: 0, mg: 0, na: 0, zn: 0, cu: 0, mn: 0, salts: 0, so4_s: 0, fe: 0 },
      EAST_SLO: { ph: 0, ka: 0, caco3: 0, humus: 0, no3_n: 0, p2o5: 0, k2o: 0, mg: 0, na: 0, zn: 0, cu: 0, mn: 0, salts: 0, so4_s: 0, fe: 0 },
      PRIMORSKA_SLO: { ph: 0, ka: 0, caco3: 0, humus: 0, no3_n: 0, p2o5: 0, k2o: 0, mg: 0, na: 0, zn: 0, cu: 0, mn: 0, salts: 0, so4_s: 0, fe: 0 },
    },
    kmax: 14, near_n: 6, near_r: 3000,
  },
  final: {
    near_r: 3000,
    choice: {
      ph: { S1: 'v2', S2: 'v2', S3: 'near_farmer' }, ka: { S1: 'distance', S2: 'distance', S3: 'near_farmer' },
      caco3: { S1: 'vra_w4', S2: 'v2', S3: 'near_farmer' }, humus: { S1: 'v2', S2: 'v2', S3: 'near_farmer' },
      no3_n: { S1: 'distance', S2: 'distance', S3: 'near_farmer' }, p2o5: { S1: 'vra_w2', S2: 'v2', S3: 'near_farmer' },
      k2o: { S1: 'v2', S2: 'v2', S3: 'near_farmer' }, mg: { S1: 'distance', S2: 'distance', S3: 'near_farmer' },
      na: { S1: 'distance', S2: 'distance', S3: 'near_farmer' }, zn: { S1: 'distance', S2: 'border', S3: 'near_farmer' },
      cu: { S1: 'distance', S2: 'distance', S3: 'near_farmer' }, mn: { S1: 'distance', S2: 'distance', S3: 'nearest' },
      salts: { S1: 'distance', S2: 'distance', S3: 'near_farmer' }, so4_s: { S1: 'distance', S2: 'distance', S3: 'near_farmer' },
      fe: { S1: 'distance', S2: 'distance', S3: 'near_farmer' },
    },
    order: {
      ph: { S1: ['v2', 'vra_w2', 'vra_w1', 'vra_w4', 'border', 'gerk_mean', 'own_near', 'avg2', 'distance'], S2: ['v2', 'border', 'avg2', 'distance', 'gerk_mean', 'own_near'], S3: ['near_farmer', 'nearest', 'near_any', 'farmer_mean'] },
      ka: { S1: ['own_near', 'distance', 'avg2', 'gerk_mean', 'border', 'vra_w1', 'vra_w4', 'vra_w2'], S2: ['border', 'gerk_mean', 'avg2', 'distance', 'own_near'], S3: ['near_farmer', 'near_any', 'farmer_mean', 'nearest'] },
      caco3: { S1: ['vra_w4', 'vra_w2', 'vra_w1', 'gerk_mean', 'avg2', 'border', 'distance', 'v2', 'own_near'], S2: ['gerk_mean', 'own_near', 'avg2', 'border', 'distance', 'v2'], S3: ['nearest', 'near_any', 'near_farmer', 'farmer_mean'] },
      humus: { S1: ['gerk_mean', 'vra_w4', 'vra_w1', 'vra_w2', 'v2', 'avg2', 'distance', 'border', 'own_near'], S2: ['distance', 'border', 'avg2', 'v2', 'own_near', 'gerk_mean'], S3: ['near_farmer', 'near_any', 'farmer_mean', 'nearest'] },
      no3_n: { S1: ['avg2', 'border', 'gerk_mean', 'distance', 'vra_w1', 'own_near', 'vra_w4', 'vra_w2'], S2: ['distance', 'border', 'avg2', 'gerk_mean', 'own_near'], S3: ['near_farmer', 'farmer_mean', 'near_any', 'nearest'] },
      p2o5: { S1: ['vra_w2', 'vra_w4', 'vra_w1', 'avg2', 'distance', 'gerk_mean', 'v2', 'own_near', 'border'], S2: ['border', 'v2', 'avg2', 'distance', 'gerk_mean', 'own_near'], S3: ['near_farmer', 'farmer_mean', 'near_any', 'nearest'] },
      k2o: { S1: ['v2', 'border', 'vra_w1', 'vra_w2', 'gerk_mean', 'distance', 'avg2', 'vra_w4', 'own_near'], S2: ['own_near', 'v2', 'border', 'avg2', 'distance', 'gerk_mean'], S3: ['near_farmer', 'near_any', 'farmer_mean', 'nearest'] },
      mg: { S1: ['own_near', 'distance', 'avg2', 'gerk_mean', 'vra_w1', 'vra_w4', 'vra_w2', 'border'], S2: ['avg2', 'distance', 'gerk_mean', 'border', 'own_near'], S3: ['near_farmer', 'farmer_mean', 'near_any', 'nearest'] },
      na: { S1: ['distance', 'border', 'avg2', 'vra_w2', 'gerk_mean', 'own_near', 'vra_w1', 'vra_w4'], S2: ['border', 'distance', 'avg2', 'gerk_mean', 'own_near'], S3: ['near_farmer', 'near_any', 'nearest', 'farmer_mean'] },
      zn: { S1: ['vra_w1', 'vra_w2', 'border', 'vra_w4', 'distance', 'gerk_mean', 'own_near', 'avg2'], S2: ['border', 'distance', 'own_near', 'avg2', 'gerk_mean'], S3: ['near_farmer', 'farmer_mean', 'near_any', 'nearest'] },
      cu: { S1: ['vra_w4', 'vra_w1', 'vra_w2', 'gerk_mean', 'avg2', 'distance', 'border', 'own_near'], S2: ['border', 'distance', 'avg2', 'own_near', 'gerk_mean'], S3: ['near_any', 'near_farmer', 'nearest', 'farmer_mean'] },
      mn: { S1: ['vra_w1', 'vra_w4', 'vra_w2', 'avg2', 'border', 'distance', 'gerk_mean', 'own_near'], S2: ['avg2', 'border', 'distance', 'gerk_mean', 'own_near'], S3: ['nearest', 'near_farmer', 'near_any', 'farmer_mean'] },
      salts: { S1: ['vra_w1', 'vra_w4', 'vra_w2', 'border', 'distance', 'avg2', 'gerk_mean', 'own_near'], S2: ['gerk_mean', 'avg2', 'distance', 'border', 'own_near'], S3: ['nearest', 'near_farmer', 'near_any', 'farmer_mean'] },
      so4_s: { S1: ['vra_w1', 'avg2', 'gerk_mean', 'distance', 'vra_w2', 'vra_w4', 'border', 'own_near'], S2: ['gerk_mean', 'distance', 'avg2', 'border', 'own_near'], S3: ['near_farmer', 'farmer_mean', 'near_any', 'nearest'] },
      fe: { S1: ['vra_w4', 'vra_w2', 'vra_w1', 'border', 'distance', 'own_near', 'avg2', 'gerk_mean'], S2: ['distance', 'border', 'own_near', 'avg2', 'gerk_mean'], S3: ['near_any', 'near_farmer', 'nearest', 'farmer_mean'] },
    },
  },
};
const DEFAULT_REGION = 'CENTRAL_SLO'; // no-op while every region's slope is 0 — see MODEL comment
// §2.2 model_v2_params.json — only these 3 elements' slopes are given in the
// spec; the rest default to 0 (ratio_m = 1) until a real grouped GERK shows
// up. Separate from MODEL.v2.vra_slope above (that's the v2 mix's own VRA
// correction; this is the "združi" member-spreading slope, §4) — not part
// of the erp_package port, left untouched.
const VRA_SLOPE_LAB = { p2o5: -0.079, k2o: -0.056, caco3: -0.171 };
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
let models = null; // Map<gerk_code, builtModel> — the GERK(s) currently on screen
let bigMaps = false;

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
    </div>
    <div id="predictBody"><p class="predict-hint">Nalagam…</p></div>`;

  els.input = els.root.querySelector('#predictGerkInput');
  els.suggestions = els.root.querySelector('#predictGerkSuggestions');
  els.body = els.root.querySelector('#predictBody');
  els.sizeToggle = els.root.querySelector('#predictSizeToggle');
  els.exportBtn = els.root.querySelector('#predictExportBtn');
  els.backBtn = els.root.querySelector('#predictBackBtn');

  attachPicker();
  els.backBtn.addEventListener('click', () => {
    models = null;
    els.exportBtn.hidden = true;
    els.backBtn.hidden = true;
    renderGerkListView();
  });
  els.sizeToggle.addEventListener('click', e => {
    const btn = e.target.closest('button');
    if (!btn) return;
    for (const b of els.sizeToggle.querySelectorAll('button')) b.setAttribute('aria-pressed', String(b === btn));
    bigMaps = btn.dataset.size === 'big';
    if (models) renderAll();
  });
  els.exportBtn.addEventListener('click', exportAllCsv);
  els.body.addEventListener('click', onBodyClick);
  els.body.addEventListener('change', onBodyChange);
  els.body.addEventListener('focusin', onBodyFocusIn);
  els.body.addEventListener('focusout', onBodyFocusOut);
}

async function showPredict() {
  ensureShell();
  if (!gerkListPromise) {
    gerkListPromise = loadGerkList().then(() => { if (!models) renderGerkListView(); });
  } else if (gerkList && !models) {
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

  // Grouped by stranka — a flat per-GERK list forced the admin to open
  // every one of a customer's GERKs separately even though they're the
  // same job in practice (Matej, 2026-12-16: "revinšek si 20 segm." should
  // read as one line, not N separate GERK rows). Potrjevanje itself stays
  // per-GERK (unchanged) — this only regroups how the to-do list is shown.
  const groups = new Map();
  for (const g of filtered) {
    const key = `${g.farmer || ''}\u0000${g.country}`;
    if (!groups.has(key)) groups.set(key, { farmer: g.farmer, country: g.country, gerks: [] });
    groups.get(key).gerks.push(g);
  }
  const sortedGroups = [...groups.values()].sort((a, b) => (a.farmer || '').localeCompare(b.farmer || '', 'sl'));

  const rows = sortedGroups.map(group => {
    const segTotal = group.gerks.reduce((s, g) => s + (g.segment_count || 0), 0);
    const confirmedTotal = group.gerks.reduce((s, g) => s + (g.rows_confirmed || 0), 0);
    const rowsTotal = group.gerks.reduce((s, g) => s + (g.rows_total || 0), 0);
    const gerkRows = group.gerks.map(g => {
      const done = !isTodo(g);
      return `<li class="predict-gl-item predict-gl-item--sub" data-action="predict-open-gerk" data-code="${esc(g.gerk_code)}">
        <span class="predict-gl-code">${done ? '✓ ' : ''}${esc(g.gerk_code)}</span>
        <span class="predict-gl-meta">${g.segment_count} segm.</span>
        <span class="predict-gl-prog">${g.rows_confirmed}/${g.rows_total}</span>
      </li>`;
    }).join('');
    return `<li class="predict-gl-group">
      <div class="predict-gl-group-header" data-action="predict-open-farmer" data-farmer="${esc(group.farmer || '')}" data-country="${esc(group.country)}" title="Odpri vse GERK-e te stranke naenkrat">
        <span class="predict-gl-code">${esc(group.farmer || '—')} · ${esc(group.country)} <small>(${group.gerks.length} GERK-ov)</small></span>
        <span class="predict-gl-meta">${segTotal} segm.</span>
        <span class="predict-gl-prog">${confirmedTotal}/${rowsTotal}</span>
      </div>
      <ul class="predict-gl-sublist">${gerkRows}</ul>
    </li>`;
  }).join('');

  els.body.innerHTML = `
    <div class="predict-gl">
      <div class="predict-bar">${pills}<span class="predict-hint">${doneCount} od ${gerkList.length} GERK-ov popolnoma potrjenih</span></div>
      <ul class="predict-gl-list predict-gl-list--grouped">${rows || '<li class="predict-hint">Noben GERK ne ustreza temu filtru.</li>'}</ul>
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

// Loads and builds a model for every given GERK code (in parallel) and
// shows them all together — used both for a single-GERK pick and for
// opening a whole farmer's GERKs at once (see selectFarmer).
async function openGerks(codes) {
  els.exportBtn.hidden = true;
  els.backBtn.hidden = true;
  els.body.innerHTML = `<p class="predict-hint">Nalagam…</p>`;
  const results = await Promise.all(codes.map(async code => {
    const { data, error } = await supabase.rpc('get_predict_gerk_data', { p_gerk_code: code });
    if (error) return { code, error };
    try { return { code, model: buildModel(code, data) }; }
    catch (e) { console.error('buildModel', code, e); return { code, error: e }; }
  }));
  const ok = results.filter(r => r.model);
  const failed = results.filter(r => r.error);
  if (!ok.length) {
    els.body.innerHTML = `<p class="predict-hint">${esc(failed.map(f => `${f.code}: ${f.error.message || f.error}`).join('; '))}</p>`;
    return;
  }
  models = new Map(ok.map(r => [r.code, r.model]));
  if (failed.length) console.warn('openGerks: some GERKs failed to load', failed);
  els.exportBtn.hidden = false;
  els.backBtn.hidden = false;
  renderAll();
}
async function selectGerk(code) { await openGerks([code]); }
async function selectFarmer(farmer, country) {
  if (!gerkList) await gerkListPromise;
  const codes = gerkList.filter(g => (g.farmer || '') === farmer && g.country === country).map(g => g.gerk_code);
  if (!codes.length) return;
  await openGerks(codes);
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

// ── Scoring core, ported from soil_scoring.ts (features/v2Sources/
// softShares/mixValues/finalCandidates/scoreTarget) — see file header.
// Operates on "unit" objects shaped { id, gerk, farmer, sids, centroid,
// area_ha, prod_mean, prod_std, value } — ownSources entries already have
// this shape (extended below), otherUnits (cross-GERK) are built the same
// way from data.other_segments.
function fin(v) { return typeof v === 'number' && Number.isFinite(v); }
function wmean(vals, weights) {
  let s = 0, n = 0;
  vals.forEach((v, i) => { if (fin(v) && weights[i] > 0) { s += weights[i] * v; n += weights[i]; } });
  return n > 0 ? s / n : null;
}
function borderSum(bordersMap, targetLabels, unitSids) {
  let total = 0;
  for (const tl of targetLabels || []) for (const ul of unitSids || []) total += bordersMap.get(tl + '|' + ul) ?? 0;
  return total;
}
// A lab unit without its own VRA counts as prod = 0 here, not "unknown" —
// MODEL.v2.missing_vra_as_zero reproduces a known bug in the live 2026
// model on purpose (see SCORING_FORMULAS.md §1.2); flip only if/when Matej
// says the model's been retrained with the fix.
function unitProdForFeatures(u) { return u.prod_mean != null ? u.prod_mean : (MODEL.v2.missing_vra_as_zero ? 0 : null); }
// The 8 v2 features of one source unit for one target (order = MODEL.v2.w).
function features(target, u, bordersMap) {
  const d = Math.max(planarDistanceM(target.centroid, u.centroid) ?? 100, 25);
  const bb = borderSum(bordersMap, target.borderSegLabels, u.sids);
  const f3 = target.perim && target.perim > 0 ? Math.min(1, bb / target.perim) : 0;
  const up = unitProdForFeatures(u);
  const unk = target.prod_mean == null || up == null;
  const dp = unk ? 0 : up - target.prod_mean;
  return [
    u.gerk === target.gerk ? 1 : 0,
    Math.log1p(d / 100),
    f3,
    Math.abs(dp),
    dp,
    unk ? 1 : 0,
    firstWordLower(u.farmer) === firstWordLower(target.farmer) ? 1 : 0,
    u.prod_std ?? 0,
  ];
}
function firstWordLower(s) { return String(s ?? '').toLowerCase().trim().split(/\s+/)[0]; }
function softShares(target, src, bordersMap) {
  const scores = src.map(u => features(target, u, bordersMap).reduce((a, f, k) => a + f * MODEL.v2.w[k], 0));
  const mx = Math.max(...scores);
  const exps = scores.map(s => Math.exp(s - mx));
  const sum = exps.reduce((a, b) => a + b, 0);
  return exps.map(e => e / sum);
}
// usable for v2: has a position and at least one of pH/CaCO3/humus/P2O5/K2O
function unitUsableV2(u) { return u.centroid && ['ph', 'caco3', 'humus', 'p2o5', 'k2o'].some(p => u.value[p] != null); }
// usable for the final model: has a position and pH or P2O5
function unitUsableFinal(u) { return u.centroid && (u.value.ph != null || u.value.p2o5 != null); }
// own-GERK usable units (sorted by id) + the 6 nearest usable units of
// other GERKs within 3000 m (ties by id) — at most kmax total.
function v2Sources(target, allUnits) {
  const usable = allUnits.filter(unitUsableV2).slice().sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0));
  const same = usable.filter(u => u.gerk === target.gerk);
  const other = usable.filter(u => u.gerk !== target.gerk)
    .map(u => ({ u, d: planarDistanceM(target.centroid, u.centroid) ?? Infinity }))
    .filter(o => o.d <= MODEL.v2.near_r)
    .sort((a, b) => a.d - b.d || (a.u.id < b.u.id ? -1 : 1))
    .slice(0, MODEL.v2.near_n)
    .map(o => o.u);
  return same.concat(other).slice(0, MODEL.v2.kmax);
}
function mixValues(src, a, dv, region) {
  const out = {};
  const ri = region && MODEL.v2.regions.includes(region) ? region : MODEL.v2.regions[0];
  for (const el of ELEMENTS) {
    const p = el.key;
    let num = 0, den = 0;
    src.forEach((u, i) => { const v = u.value[p]; if (v != null) { num += a[i] * v; den += a[i]; } });
    if (den > 0) {
      const base = num / den;
      const g = (MODEL.v2.vra_slope[p] ?? 0) + ((MODEL.v2.vra_slope_region[ri] || {})[p] ?? 0);
      out[p] = base * MODEL.v2.factor[p] * Math.exp(g * dv);
    }
  }
  return out;
}
// §4 "Row value" — the matrix's own %-mix value (manual edits, own-GERK
// sources only — see file header), independent of the final-model choice.
function valueFromShares(element, shares, sources) {
  let num = 0, den = 0;
  for (const sh of shares) {
    const src = sources.find(s => s.id === sh.id);
    const v = src?.value[element];
    if (v == null) continue;
    num += sh.pct * v; den += sh.pct;
  }
  if (den === 0) return null;
  return (num / den) * (MODEL.v2.factor[element] ?? 1);
}
// Final-model candidate values per element, S1/S2 (own = this GERK's units)
// or S3 (no own-GERK unit at all) — ports finalCandidates() verbatim.
function finalCandidates(target, allUnits, bordersMap) {
  const us = allUnits.filter(unitUsableFinal);
  const dist = us.map(u => (!target.pos && u.gerk === target.gerk) ? 100 : (planarDistanceM(target.centroid, u.centroid) ?? Infinity));
  const own = us.map(u => u.gerk === target.gerk);
  const farm = us.map((u, i) => !own[i] && u.farmer === target.farmer);
  const near = us.map((u, i) => !own[i] && dist[i] <= MODEL.final.near_r);
  const oIdx = us.map((_, i) => i).filter(i => own[i]);
  const cand = {};
  if (oIdx.length) {
    const vt = target.prod_mean;
    const s1 = vt != null && oIdx.every(i => us[i].prod_mean != null);
    const situation = s1 ? 'S1' : 'S2';
    const wd = oIdx.map(i => 1 / (50 + dist[i]));
    const nfI = us.map((_, i) => i).filter(i => farm[i] && near[i]);
    const wnRaw = nfI.map(i => 1 / (50 + dist[i]));
    const wnSum = wnRaw.reduce((a, b) => a + b, 0), wdSum = wd.reduce((a, b) => a + b, 0);
    const wn = wnRaw.map(v => 0.3 * v * (wdSum / Math.max(1e-9, wnSum)));
    const bw = oIdx.map(i => borderSum(bordersMap, target.borderSegLabels, us[i].sids));
    const bwSum = bw.reduce((a, b) => a + b, 0);
    for (const el of ELEMENTS) {
      const p = el.key, v = oIdx.map(i => us[i].value[p]), c = {};
      c.gerk_mean = wmean(v, oIdx.map(i => us[i].area_ha || 0));
      c.distance = wmean(v, wd);
      const pair = [c.gerk_mean, c.distance].filter(fin);
      c.avg2 = pair.length ? pair.reduce((a, b) => a + b, 0) / pair.length : null;
      c.border = target.pos && bwSum > 1 ? wmean(v, bw) : c.distance;
      c.own_near = nfI.length ? wmean(v.concat(nfI.map(i => us[i].value[p])), wd.concat(wn)) : c.distance;
      if (s1) for (const b of [1, 2, 4]) c['vra_w' + b] = wmean(v, oIdx.map((i, k) => wd[k] * Math.exp(-b * Math.abs(us[i].prod_mean - vt) / 0.1)));
      cand[p] = c;
    }
    return { situation, cand };
  }
  const order = us.map((_, i) => i).filter(i => fin(dist[i])).sort((a, b) => dist[a] - dist[b] || (us[a].id < us[b].id ? -1 : 1));
  const fa = order.filter(i => farm[i] && dist[i] <= MODEL.final.near_r).slice(0, 3);
  const an = order.filter(i => near[i]).slice(0, 6);
  const fm = us.map((_, i) => i).filter(i => farm[i]);
  for (const el of ELEMENTS) {
    const p = el.key, c = {};
    if (fa.length) c.near_farmer = wmean(fa.map(i => us[i].value[p]), fa.map(i => 1 / (50 + dist[i])));
    if (an.length) { c.near_any = wmean(an.map(i => us[i].value[p]), an.map(i => 1 / (50 + dist[i]) ** 2)); c.nearest = us[an[0]].value[p] ?? null; }
    if (fm.length) c.farmer_mean = wmean(fm.map(i => us[i].value[p]), fm.map(i => us[i].area_ha || 0));
    cand[p] = c;
  }
  return { situation: 'S3', cand };
}
// One target's full score: v2 mix + shares/provenance, situation, and the
// chosen final-model value+method per element (with its fallback order,
// per SCORING_FORMULAS.md §2.4). `allUnits` = ownSources.concat(otherUnits).
function scoreTargetFull(target, allUnits, bordersMap) {
  if (!target.centroid) return { situation: 'S3', value: {}, method: {}, v2: {}, shares: [], provenance: '', dvra: 0 };
  const src = v2Sources(target, allUnits);
  let v2 = {}, shares = [], provenance = '', dv = 0;
  if (src.length) {
    const a = softShares(target, src, bordersMap);
    const prodVals = src.map(u => unitProdForFeatures(u) ?? 0);
    const pbar = src.reduce((s, u, i) => s + a[i] * prodVals[i], 0);
    dv = target.prod_mean != null ? target.prod_mean - pbar : 0;
    v2 = mixValues(src, a, dv, target.region);
    shares = src.map((u, i) => ({ id: u.id, label: u.label, pct: a[i] * 100, own: u.gerk === target.gerk, dist: planarDistanceM(target.centroid, u.centroid) }))
      .sort((x, y) => y.pct - x.pct);
    provenance = shares.filter(s => s.pct >= 3).slice(0, 4)
      .map(s => `${Math.round(s.pct)}% ${s.label}${s.own ? '' : ` (${Math.round(s.dist)} m)`}`).join(' + ');
  }
  const { situation, cand } = finalCandidates(target, allUnits, bordersMap);
  const value = {}, method = {};
  for (const el of ELEMENTS) {
    const p = el.key;
    let m = MODEL.final.choice[p]?.[situation];
    let val = m === 'v2' ? (v2[p] ?? null) : ((cand[p] || {})[m] ?? null);
    if (val == null) {
      for (const m2 of MODEL.final.order[p]?.[situation] || []) {
        if (m2 === 'v2' || m2 === 'vra_ridge') continue;
        const x = (cand[p] || {})[m2];
        if (x != null) { val = x; m = m2; break; }
      }
    }
    if (val == null && v2[p] != null) { val = v2[p]; m = 'v2 (fallback)'; }
    if (val != null) { value[p] = val; method[p] = m; }
  }
  return { situation, value, method, v2, shares, provenance, dvra: dv };
}
// The matrix's own %-breakdown is own-GERK-only (today's UI constraint —
// see file header), re-normalised to 100 from the real v2 shares (which can
// include cross-GERK sources) so the visible columns still sum to 100; the
// full breakdown (incl. any cross-GERK share) is still shown via the row's
// title/tooltip (see renderMatrixRow's provenance text).
function ownOnlyShares(shares) {
  const own = shares.filter(s => s.own).map(s => ({ id: s.id, pct: s.pct }));
  if (!own.length) return [];
  const kept = own.filter(s => s.pct >= 3);
  return scaleToHundred(kept.length ? kept : own);
}
// Builds v2/final-model "units" (plain lab segments + lab-valued groups,
// area-weighted centroid/VRA for groups) from a flat segment list — same
// shape soil_scoring.ts calls a Unit, field-compatible with ownSources
// entries. Used for every candidate "other GERK" (data.other_segments,
// grouped by gerk_code first since group tags like "združi" aren't unique
// across GERKs).
function unitsFromSegments(segs, gerkCode, farmerName) {
  const units = [];
  for (const s of segs) {
    if (s.lab && !s.group_id) {
      units.push({ id: `${gerkCode}:${s.label}`, label: s.label, gerk: gerkCode, farmer: farmerName, sids: [s.label], area_ha: Number(s.area_ha) || 0, centroid: pointOf(s.centroid), prod_mean: numOrNull(s.prod_mean), prod_std: numOrNull(s.prod_std), value: s.lab });
    }
  }
  for (const tag of new Set(segs.filter(s => s.group_id).map(s => s.group_id))) {
    const members = segs.filter(s => s.group_id === tag);
    const labSeg = members.find(m => m.lab);
    if (!labSeg) continue; // group without a lab result yet isn't a usable source
    const areas = members.map(m => Number(m.area_ha) || 0);
    const centroid = weightedCentroid(members.map(m => pointOf(m.centroid)).filter(Boolean), areas);
    const pbarDen = members.reduce((a, m) => a + (numOrNull(m.prod_mean) != null ? (Number(m.area_ha) || 0) : 0), 0);
    const pbarNum = members.reduce((a, m) => a + (numOrNull(m.prod_mean) ?? 0) * (Number(m.area_ha) || 0), 0);
    units.push({
      id: `${gerkCode}:${tag}`, label: members.map(m => m.label).join('+'), gerk: gerkCode, farmer: farmerName,
      sids: members.map(m => m.label), area_ha: areas.reduce((a, b) => a + b, 0), centroid,
      prod_mean: pbarDen > 0 ? pbarNum / pbarDen : null,
      prod_std: members.reduce((a, m) => a + (numOrNull(m.prod_std) ?? 0), 0) / (members.length || 1),
      value: labSeg.lab,
    });
  }
  return units;
}
function buildOtherUnits(otherSegments) {
  const byGerk = new Map();
  for (const s of otherSegments || []) {
    if (!byGerk.has(s.gerk_code)) byGerk.set(s.gerk_code, { farmer: s.farmer, segs: [] });
    byGerk.get(s.gerk_code).segs.push(s);
  }
  const units = [];
  for (const [gerkCode, { farmer, segs }] of byGerk) units.push(...unitsFromSegments(segs, gerkCode, farmer));
  return units;
}
function buildBordersMap(borders) {
  const m = new Map();
  for (const [a, b, len] of borders || []) m.set(a + '|' + b, (m.get(a + '|' + b) ?? 0) + Number(len));
  return m;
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
  // values — extended with gerk/farmer/sids/area_ha so each entry doubles
  // as a v2Sources/finalCandidates "unit" directly (see scoreTargetFull).
  const ownSources = [];
  for (const s of segments) {
    if (s.role === 'lab' && !s.group_id) {
      ownSources.push({ id: s.label, label: s.label, gerk: code, farmer: data.farmer, sids: [s.label], area_ha: Number(s.area_ha) || 0, centroid: pointOf(s.centroid), prod_mean: numOrNull(s.prod_mean), prod_std: numOrNull(s.prod_std), value: s.lab || {} });
    }
  }
  const groupsWithLab = groups.filter(g => g.lab);
  const groupsNoLab = groups.filter(g => !g.lab);
  for (const g of groupsWithLab) {
    const memberSegs = g.members.map(m => byLabel.get(m)).filter(Boolean);
    const areas = memberSegs.map(m => Number(m.area_ha) || 0);
    const centroid = weightedCentroid(memberSegs.map(m => pointOf(m.centroid)).filter(Boolean), areas);
    ownSources.push({ id: `G:${g.group_id}`, label: rowLabel(`G:${g.group_id}`), gerk: code, farmer: data.farmer, sids: memberSegs.map(m => m.label), area_ha: areas.reduce((a, b) => a + b, 0), centroid, prod_mean: numOrNull(g.prod_mean), prod_std: numOrNull(g.prod_std), value: g.lab });
  }

  // Cross-GERK lab units (within 3km or same farmer — see
  // migration_predict_borders_and_cross_gerk.sql) + real segment-to-segment
  // border lengths within this GERK. allUnits feeds v2Sources/
  // finalCandidates; ownSources alone still drives the matrix UI and manual
  // edits (own-GERK-only — see file header).
  const otherUnits = buildOtherUnits(data.other_segments);
  const allUnits = ownSources.concat(otherUnits);
  const bordersMap = buildBordersMap(data.borders);

  // Groups with no lab value yet need their own prediction first (treated
  // like a predicted segment), before their members can be balanced.
  const groupValues = new Map(); // group_id -> { p2o5: v, ... }
  const predictedRows = []; // { rowId, target, isGroup }

  for (const g of groupsNoLab) {
    const memberSegs = g.members.map(m => byLabel.get(m)).filter(Boolean);
    const areas = memberSegs.map(m => Number(m.area_ha) || 0);
    const centroid = weightedCentroid(memberSegs.map(m => pointOf(m.centroid)).filter(Boolean), areas);
    // Pooled target: no single polygon, so no real border weighting for it
    // (borderSegLabels: [] — border-dependent methods fall back to
    // `distance` automatically, see finalCandidates/features) and perimeter
    // is approximated as the sum of member perimeters (rare case, see plan).
    const perim = memberSegs.reduce((a, m) => a + (Number(m.perimeter_m) || 0), 0);
    const target = { label: rowLabel(`G:${g.group_id}`), gerk: code, farmer: data.farmer, centroid, prod_mean: numOrNull(g.prod_mean), perim, pos: true, region: DEFAULT_REGION, borderSegLabels: [] };
    predictedRows.push({ rowId: `G:${g.group_id}`, target, isGroup: true });
  }
  for (const s of segments) {
    if (s.role === 'predicted') {
      const target = { label: s.label, gerk: code, farmer: data.farmer, centroid: pointOf(s.centroid), prod_mean: numOrNull(s.prod_mean), perim: Number(s.perimeter_m) || 0, pos: true, region: DEFAULT_REGION, borderSegLabels: [s.label] };
      predictedRows.push({ rowId: s.label, target, isGroup: false });
    }
  }

  const rowValues = new Map(); // rowId -> { situation, values, shares, edited, confirmed, target, isGroup, provenance, method }
  for (const row of predictedRows) {
    const scored = scoreTargetFull(row.target, allUnits, bordersMap);
    const saved = rowState.get(row.rowId);
    const savedShares = saved?.sources?.length ? saved.sources.map(x => ({ id: x.source_id, pct: x.share })) : null;
    const shares = savedShares || ownOnlyShares(scored.shares);
    const values = {};
    for (const el of ELEMENTS) values[el.key] = savedShares ? valueFromShares(el.key, savedShares, ownSources) : (scored.value[el.key] ?? null);
    rowValues.set(row.rowId, { situation: scored.situation, values, shares, edited: !!savedShares, confirmed: !!saved?.confirmed, target: row.target, isGroup: row.isGroup, provenance: scored.provenance, method: scored.method });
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
      entry.provenance = rv.provenance;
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
    const entry = { label: rowLabel(`G:${g.group_id}`), group_id: g.group_id, area_ha: g.members.reduce((a, m) => a + (Number(byLabel.get(m)?.area_ha) || 0), 0), geojson: null, centroid: null, prod_mean: rv.target.prod_mean, role: 'group', rowId: `G:${g.group_id}`, situation: rv.situation, edited: rv.edited, confirmed: rv.confirmed, baseValues: rv.values, provenance: rv.provenance, values: {} };
    for (const el of ELEMENTS) entry.values[el.key] = finalizeValue(code, entry.rowId, el.key, rv.values[el.key], typedState);
    out.push(entry);
  }

  return { gerk_code: code, farmer: data.farmer, country: data.country, segments: out, ownSources, allUnits, bordersMap, rowState, typedState, rowValues, pickedRow: null, resetArmedAt: 0, activeMapElement: null };
}

// Re-applies §3.6's confirmed/typed override for one segment's P2O5/K2O
// cells from its already-computed base value — used after a typed-value
// edit, which never changes the base (model/mix) value, only its display.
function refreshSegmentDisplay(model, segment) {
  const seg = model.segments.find(s => s.label === segment);
  if (!seg || !seg.baseValues) return;
  const seedId = seg.role === 'group' ? seg.rowId : seg.label;
  for (const el of ELEMENTS) seg.values[el.key] = finalizeValue(model.gerk_code, seedId, el.key, seg.baseValues[el.key], model.typedState);
}

// After a matrix edit or a confirm toggle, re-derive one row's values/flags
// from the now-saved state. Works uniformly for mix rows (predicted/group
// -without-lab, which have an entry in rowValues) and member rows (which
// only ever have a confirmed flag to refresh, no formula).
function refreshRow(model, rowId) {
  const rv = model.rowValues.get(rowId);
  const saved = model.rowState.get(rowId);
  const entry = model.segments.find(s => s.rowId === rowId);
  if (rv) {
    const savedShares = saved?.sources?.length ? saved.sources.map(x => ({ id: x.source_id, pct: x.share })) : null;
    const scored = scoreTargetFull(rv.target, model.allUnits, model.bordersMap);
    rv.shares = savedShares || ownOnlyShares(scored.shares);
    rv.edited = !!savedShares;
    rv.confirmed = !!saved?.confirmed;
    rv.provenance = scored.provenance;
    for (const el of ELEMENTS) rv.values[el.key] = savedShares ? valueFromShares(el.key, savedShares, model.ownSources) : (scored.value[el.key] ?? null);
    if (entry) {
      entry.provenance = rv.provenance;
      entry.edited = rv.edited; entry.confirmed = rv.confirmed;
      const seedId = entry.role === 'group' ? rowId : entry.label;
      for (const el of ELEMENTS) entry.values[el.key] = finalizeValue(model.gerk_code, seedId, el.key, rv.values[el.key], model.typedState);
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

async function saveRowFormula(model, rowId, shares) {
  const uid = await currentUserId();
  const scaled = scaleToHundred(shares).filter(s => s.pct > 0);
  const { error } = await supabase.from('predict_row_formula').upsert({
    gerk_id: model.gerk_code, row_id: rowId, kind: 'mix',
    sources: scaled.map(s => ({ source_id: s.id, share: s.pct })),
    level: 1, factors: MODEL.v2.factor, updated_by: uid, updated_at: new Date().toISOString(),
  }, { onConflict: 'gerk_id,row_id' });
  if (error) { alert('Napaka pri shranjevanju: ' + error.message); return false; }
  model.rowState.set(rowId, { ...(model.rowState.get(rowId) || {}), sources: scaled.map(s => ({ source_id: s.id, share: s.pct })) });
  return true;
}

async function setRowConfirmed(model, rowId, confirmed) {
  const rv = model.rowValues.get(rowId);
  if (confirmed && rv) {
    if (!rv.shares.length) { alert('Vrstica nima vira — dodaj vsaj enega pred potrditvijo.'); return false; }
    const ok = await saveRowFormula(model, rowId, rv.shares);
    if (!ok) return false;
  }
  const uid = await currentUserId();
  const { error } = await supabase.from('predict_row_confirmation').upsert({
    gerk_id: model.gerk_code, row_id: rowId, confirmed,
    confirmed_by: uid, confirmed_at: new Date().toISOString(),
  }, { onConflict: 'gerk_id,row_id' });
  if (error) { alert('Napaka pri potrditvi: ' + error.message); return false; }
  const row = model.rowState.get(rowId) || {};
  model.rowState.set(rowId, { ...row, confirmed });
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
async function syncCalculatedLabResult(model, segLabel) {
  const seg = model.segments.find(s => s.label === segLabel);
  if (!seg || seg.role === 'lab' || seg.role === 'group') return;
  const values = {};
  for (const el of ELEMENTS) {
    const v = seg.values[el.key];
    if (!v) continue;
    const ready = TYPED_ELEMENTS.includes(el.key) ? !!v.isConfirmed : !!seg.confirmed;
    if (ready) values[LAB_RESULT_COLUMN[el.key]] = v.shown;
  }
  const { error } = await supabase.rpc('predict_sync_calculated_lab_result', {
    p_gerk_id: model.gerk_code, p_segment_label: segLabel, p_values: values,
  });
  if (error) console.warn('predict_sync_calculated_lab_result', error);
}

async function saveTypedValue(model, segment, element, value) {
  const uid = await currentUserId();
  const { error } = await supabase.from('predict_typed_value').upsert({
    gerk_id: model.gerk_code, segment_label: segment, element: element.toUpperCase(),
    value, updated_by: uid, updated_at: new Date().toISOString(),
  }, { onConflict: 'gerk_id,segment_label,element' });
  if (error) { alert('Napaka pri shranjevanju: ' + error.message); return false; }
  const key = `${segment}:${element}`;
  model.typedState.set(key, { ...(model.typedState.get(key) || {}), typed: true, typedValue: value });
  return true;
}

async function setValueConfirmed(model, segment, element, confirmed, frozenValue) {
  const uid = await currentUserId();
  if (confirmed) {
    const { error } = await supabase.from('predict_value_confirmation').upsert({
      gerk_id: model.gerk_code, segment_label: segment, element: element.toUpperCase(),
      value: frozenValue, confirmed_by: uid, confirmed_at: new Date().toISOString(),
    }, { onConflict: 'gerk_id,segment_label,element' });
    if (error) { alert('Napaka pri potrditvi: ' + error.message); return false; }
  } else {
    const { error } = await supabase.from('predict_value_confirmation').delete()
      .eq('gerk_id', model.gerk_code).eq('segment_label', segment).eq('element', element.toUpperCase());
    if (error) { alert('Napaka: ' + error.message); return false; }
  }
  const key = `${segment}:${element}`;
  const t = { ...(model.typedState.get(key) || {}) };
  if (confirmed) { t.confirmed = true; t.confirmedValue = frozenValue; } else { delete t.confirmed; delete t.confirmedValue; }
  model.typedState.set(key, t);
  return true;
}

// Two-click-within-4s reset, per §5 — armed state lives on the model itself
// (not a module-level variable) so each card in a multi-GERK screen arms
// independently and survives the renderAll() re-render that happens after
// any OTHER card's edit (see renderGerkCard's resetArmed check).
async function onResetClick(model) {
  const now = Date.now();
  if (now - (model.resetArmedAt || 0) > 4000) {
    model.resetArmedAt = now;
    renderAll();
    return;
  }
  model.resetArmedAt = 0;
  const gerk = model.gerk_code;
  const tables = ['predict_row_formula', 'predict_group_weights', 'predict_row_confirmation', 'predict_typed_value', 'predict_value_confirmation'];
  for (const t of tables) {
    const { error } = await supabase.from(t).delete().eq('gerk_id', gerk);
    if (error) { alert(`Napaka pri brisanju (${t}): ${error.message}`); return; }
  }
  const { data, error } = await supabase.rpc('get_predict_gerk_data', { p_gerk_code: gerk });
  if (error) { alert('Napaka pri ponovnem nalaganju: ' + error.message); return; }
  try {
    models.set(gerk, buildModel(gerk, data));
  } catch (e) {
    console.error('buildModel', e);
    alert('Napaka pri izračunu: ' + e.message);
    return;
  }
  renderAll();
}

// ── Body interaction (event delegation — body is replaced via innerHTML) ─
function onBodyClick(e) {
  const filterBtn = e.target.closest('[data-action="predict-gerk-filter"]');
  if (filterBtn) { gerkFilter = filterBtn.dataset.filter; renderGerkListView(); return; }
  const openGerk = e.target.closest('[data-action="predict-open-gerk"]');
  if (openGerk) { els.input.value = openGerk.dataset.code; selectGerk(openGerk.dataset.code); return; }
  const openFarmer = e.target.closest('[data-action="predict-open-farmer"]');
  if (openFarmer) { els.input.value = ''; selectFarmer(openFarmer.dataset.farmer, openFarmer.dataset.country); return; }
  if (!models) return;
  if (e.target.closest('input, select, label')) return; // let inputs/checkboxes handle their own events
  const gerkEl = e.target.closest('[data-gerk]');
  const model = gerkEl ? models.get(gerkEl.dataset.gerk) : null;
  if (!model) return;
  const resetBtn = e.target.closest('[data-action="predict-reset-gerk"]');
  if (resetBtn) { onResetClick(model); return; }
  const mapCb = e.target.closest('[data-action="predict-map-value-confirm"]');
  if (mapCb) {
    const { segment, element } = mapCb.dataset;
    const seg = model.segments.find(s => s.label === segment);
    const v = seg?.values[element];
    setValueConfirmed(model, segment, element, !v?.isConfirmed, v?.raw).then(() => { refreshSegmentDisplay(model, segment); syncCalculatedLabResult(model, segment); renderAll(); });
    return;
  }
  const pickRow = e.target.closest('[data-action="predict-pick-row"]');
  if (pickRow) {
    const rowId = pickRow.dataset.row;
    model.pickedRow = model.pickedRow === rowId ? null : rowId;
    renderAll();
  }
}
function onBodyChange(e) {
  if (!models) return;
  const gerkEl = e.target.closest('[data-gerk]');
  const model = gerkEl ? models.get(gerkEl.dataset.gerk) : null;
  if (!model) return;

  if (e.target.matches('[data-action="predict-pct-input"]')) {
    const { row, source } = e.target.dataset;
    onPctChange(model, row, source, e.target.value);
    return;
  }
  if (e.target.matches('[data-action="predict-row-confirm"]')) {
    const rowId = e.target.dataset.row;
    setRowConfirmed(model, rowId, e.target.checked).then(() => {
      refreshRow(model, rowId);
      if (!rowId.startsWith('G:')) syncCalculatedLabResult(model, rowId);
      renderAll();
    });
    return;
  }
  if (e.target.matches('[data-action="predict-typed-input"]')) {
    const { segment, element } = e.target.dataset;
    const v = e.target.value === '' ? null : Number(e.target.value);
    if (v == null || Number.isNaN(v)) return;
    saveTypedValue(model, segment, element, v).then(() => {
      refreshSegmentDisplay(model, segment);
      renderAll();
      refocus(`[data-gerk="${CSS.escape(model.gerk_code)}"] [data-action="predict-typed-input"][data-segment="${CSS.escape(segment)}"][data-element="${element}"]`);
    });
    return;
  }
  if (e.target.matches('[data-action="predict-value-confirm"]')) {
    const { segment, element } = e.target.dataset;
    const seg = model.segments.find(s => s.label === segment);
    const frozen = seg?.values[element]?.raw;
    setValueConfirmed(model, segment, element, e.target.checked, frozen).then(() => { refreshSegmentDisplay(model, segment); syncCalculatedLabResult(model, segment); renderAll(); });
    return;
  }
}
// While typing a P2O5/K2O value, enlarge that element's own map (the two
// typed elements are always also map kinds) so the admin can see where the
// segment sits without scrolling up — pure class toggling on the live DOM,
// no re-render, so it never steals focus mid-edit.
function applyActiveMapClass(model) {
  const cardEl = els.body.querySelector(`[data-gerk="${CSS.escape(model.gerk_code)}"]`);
  if (!cardEl) return;
  const mapsEl = cardEl.querySelector('.predict-maps');
  if (!mapsEl) return;
  mapsEl.classList.toggle('predict-maps--focus', !!model.activeMapElement);
  for (const fig of mapsEl.querySelectorAll('.predict-map')) {
    fig.classList.toggle('predict-map--active', fig.dataset.key === model.activeMapElement);
  }
}
function onBodyFocusIn(e) {
  if (!models) return;
  const input = e.target.closest('[data-action="predict-typed-input"]');
  if (!input) return;
  const gerkEl = e.target.closest('[data-gerk]');
  const model = gerkEl ? models.get(gerkEl.dataset.gerk) : null;
  if (!model) return;
  model.activeMapElement = input.dataset.element;
  applyActiveMapClass(model);
}
function onBodyFocusOut(e) {
  if (!models) return;
  const input = e.target.closest('[data-action="predict-typed-input"]');
  if (!input) return;
  const gerkEl = e.target.closest('[data-gerk]');
  const model = gerkEl ? models.get(gerkEl.dataset.gerk) : null;
  if (!model) return;
  model.activeMapElement = null;
  applyActiveMapClass(model);
}

function sharesOf(model, rowId) {
  const rv = model.rowValues.get(rowId);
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
function onPctChange(model, rowId, sourceId, value) {
  const pct = value === '' ? 0 : Math.max(0, Number(value) || 0);
  const shares = sharesOf(model, rowId).filter(s => s.id !== sourceId);
  if (pct > 0) shares.push({ id: sourceId, pct });
  saveRowFormula(model, rowId, shares).then(() => {
    refreshRow(model, rowId);
    renderAll();
    refocus(`[data-gerk="${CSS.escape(model.gerk_code)}"] [data-action="predict-pct-input"][data-row="${CSS.escape(rowId)}"][data-source="${CSS.escape(sourceId)}"]`);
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

function renderMapSvg(model, segments, project, viewSize, kind) {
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
    if (model.pickedRow) {
      const isTarget = seg.rowId === model.pickedRow;
      const isSource = sharesOf(model, model.pickedRow).some(s => s.id === seg.label || (seg.group_id && s.id === `G:${seg.group_id}`));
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
function orderedMatrixRows(model) {
  const segs = model.segments;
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
function orderedTableRows(model) {
  const matrixRows = orderedMatrixRows(model);
  const matrixIds = new Set(matrixRows.map(r => r.rowId));
  const labRows = model.segments.filter(s => s.role === 'lab');
  return [...matrixRows, ...labRows.filter(s => !matrixIds.has(s.label))];
}

// ── Matrix table (always visible — not a popup) ──────────────
function renderMatrixTable(model) {
  const rows = orderedMatrixRows(model);
  if (!rows.length) return '';
  const sources = [...model.ownSources].sort((a, b) => (a.id.startsWith('G:') ? 0 : 1) - (b.id.startsWith('G:') ? 0 : 1));
  const confirmedCount = rows.filter(r => r.confirmed).length;
  const head = `<tr><th>Segment</th>${sources.map(s => `<th>${esc(s.label)}</th>`).join('')}<th class="predict-ok">Potrdi</th></tr>`;
  const body = rows.map(r => renderMatrixRow(model, r, sources)).join('');
  return `
    <p class="predict-hint">${confirmedCount} od ${rows.length} vrstic potrjenih</p>
    <div class="predict-values-wrap"><table class="predict-t">
      <thead>${head}</thead>
      <tbody>${body}</tbody>
    </table></div>`;
}
function renderMatrixRow(model, r, sources) {
  const isMember = r.role === 'member';
  const picked = model.pickedRow === r.rowId;
  const locked = r.confirmed;
  const rv = isMember ? null : model.rowValues.get(r.rowId);
  const shareMap = new Map((rv?.shares || []).map(s => [s.id, s.pct]));
  const cells = sources.map(s => {
    if (isMember) {
      if (s.id === `G:${r.group_id}`) {
        const groupArea = model.segments.filter(x => x.group_id === r.group_id && x.role === 'member').reduce((a, m) => a + (Number(m.area_ha) || 0), 0);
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
  // The matrix only has columns for this GERK's own sources (see file
  // header) — the full mix (which can include cross-GERK sources, e.g.
  // "2% 12588 (311 m)") is still visible on hover so it isn't silently lost.
  const titleAttr = !isMember && rv?.provenance ? ` title="${esc(rv.provenance)}"` : '';
  const confirmCell = `<td class="predict-ok"><label class="predict-cb"><input type="checkbox" data-action="predict-row-confirm" data-row="${esc(r.rowId)}" ${locked ? 'checked' : ''}></label></td>`;
  return `<tr class="${rowClasses}"${pickAttr}><td${titleAttr}>${label}</td>${cells}${confirmCell}</tr>`;
}

// ── Values table ─────────────────────────────────────────────
function renderValuesTable(model) {
  const rows = orderedTableRows(model);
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
// Builds one GERK's full card (head + maps + matrix + values table) as an
// HTML string — `data-gerk` on the root lets event delegation resolve which
// model a click/change belongs to when several cards are on screen at once.
function renderGerkCard(model) {
  const { gerk_code, farmer, country, segments } = model;
  const matrixRows = orderedMatrixRows(model);
  const confirmedCount = matrixRows.filter(s => s.confirmed).length;
  const realSegments = segments.filter(s => s.role !== 'group');
  const totalArea = realSegments.reduce((a, s) => a + (Number(s.area_ha) || 0), 0);

  const geoSegments = segments.filter(s => s.geojson);
  const { project, viewSize } = buildProjector(geoSegments);
  const focusKey = model.activeMapElement;
  const mapsHtml = MAP_KINDS.map(m => `
    <figure class="predict-map${focusKey === m.key ? ' predict-map--active' : ''}" data-key="${esc(m.key)}">
      <figcaption>${esc(m.label)}${m.unit ? `<small>${esc(m.unit)}</small>` : ''}</figcaption>
      <div class="predict-map-frame">${renderMapSvg(model, geoSegments, project, viewSize, m.key)}</div>
      ${renderLegend(m.key, segments)}
    </figure>`).join('');

  const resetArmed = model.resetArmedAt && (Date.now() - model.resetArmedAt <= 4000);

  return `
    <div class="predict-card" id="predict-gerk-${esc(gerk_code)}" data-gerk="${esc(gerk_code)}">
      <div class="predict-head">
        <strong>GERK ${esc(gerk_code)}</strong>
        <span>${fmtVal(roundShown(totalArea))} ha · ${realSegments.length} segmentov · ${esc(farmer || '—')} · ${esc(country)}</span>
        <span class="predict-prog">${confirmedCount} od ${matrixRows.length} vrstic potrjenih</span>
        <button type="button" class="predict-btn predict-btn--warn predict-btn--sm" data-action="predict-reset-gerk">${resetArmed ? 'Res ponastaviti? (klikni še enkrat)' : 'Ponastavi GERK'}</button>
      </div>
      <div class="predict-maps${bigMaps ? ' predict-maps--big' : ''}${focusKey ? ' predict-maps--focus' : ''}">${mapsHtml}</div>
      <p class="predict-hint">Poudarjeno = laboratorijska vrednost. Ležeče = izračunana (model), z vgrajenim ±5 % razponom. Klikni vrstico v spodnji tabeli za urejanje virov.</p>
      ${renderMatrixTable(model)}
      ${renderValuesTable(model)}
    </div>`;
}
// Renders every open GERK's card on one screen — a single-GERK pick is just
// the one-entry case of this. A farmer with several GERKs gets a small jump
// nav so a long stacked screen stays navigable.
function renderAll() {
  if (!models || !models.size) return;
  const list = [...models.values()];
  const jumpNav = list.length > 1
    ? `<nav class="predict-jumpnav">${list.map(m => `<a href="#predict-gerk-${esc(m.gerk_code)}">${esc(m.gerk_code)}</a>`).join('')}</nav>`
    : '';
  els.body.innerHTML = jumpNav + list.map(renderGerkCard).join('');
}

// ── CSV export (§5 Buttons / "Export CSV columns") ───────────
function csvEscape(v) {
  const s = String(v ?? '');
  return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}
function exportAllCsv() {
  if (!models || !models.size) return;
  const header = ['gerk', 'farmer', 'row', 'kind', 'confirmed', 'confirmed_at', 'by', 'formula', ...ELEMENTS.map(e => e.label), 'formula_json'];
  const lines = [header];
  const list = [...models.values()];

  for (const { gerk_code, farmer, segments, rowState, typedState } of list) {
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
  }

  const csv = lines.map(row => row.map(csvEscape).join(',')).join('\r\n');
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const name = list.length === 1 ? list[0].gerk_code : (list[0].farmer ? list[0].farmer.replace(/[^\w-]+/g, '_') : 'vec-gerkov');
  a.href = url; a.download = `napovedni-model-${name}.csv`;
  document.body.appendChild(a); a.click(); a.remove();
  URL.revokeObjectURL(url);
}
