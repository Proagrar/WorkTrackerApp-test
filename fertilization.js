import { createClient } from 'https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2/+esm';
import { SUPABASE_URL, SUPABASE_ANON_KEY } from './config.js';
import { calculateSegment, organicTotals, reportText, roundHalfUp } from './fert-calc.js';

// Gnojilni načrt (admin-only tab). Own client and state, same reasoning as
// planning.js: app.js is already huge and only needs to show/hide
// #panelGnojilni. Sub-views: Načrti (next step), Analize tal (lab results +
// Excel import), Nastavitve (read-only view of the fert_* settings tables).
const supabase = createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

// SheetJS, loaded only when an import actually starts — a CDN hiccup must
// never break the rest of the tab (or the app). cdn.sheetjs.com is the
// official distribution; the npm "xlsx" package stopped at 0.18.5.
const SHEETJS_URL = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs';
let XLSX = null;
async function loadSheetJs() {
  if (!XLSX) XLSX = await import(SHEETJS_URL);
  return XLSX;
}

const els = {
  tab: document.getElementById('tabGnojilni'),
  subnavBtns: [...document.querySelectorAll('.fert-subnav-btn')],
  views: {
    plans: document.getElementById('fertViewPlans'),
    lab: document.getElementById('fertViewLab'),
    import: document.getElementById('fertViewImport'),
    settings: document.getElementById('fertViewSettings'),
    wizard: document.getElementById('fertViewWizard'),
    predict: document.getElementById('fertViewPredict'),
  },
  newPlanBtn: document.getElementById('fertNewPlanBtn'),
  planSearch: document.getElementById('fertPlanSearch'),
  planStatus: document.getElementById('fertPlanStatus'),
  planRows: document.getElementById('fertPlanRows'),
  planSelectionBar: document.getElementById('fertPlanSelectionBar'),
  fieldSelectionBar: document.getElementById('fertFieldSelectionBar'),
  importOpenBtn: document.getElementById('fertImportOpenBtn'),
  importBackBtn: document.getElementById('fertImportBackBtn'),
  importFiles: document.getElementById('fertImportFiles'),
  importFolder: document.getElementById('fertImportFolder'),
  importNameFilter: document.getElementById('fertImportNameFilter'),
  dropzone: document.getElementById('fertDropzone'),
  importPreview: document.getElementById('fertImportPreview'),
  labSearch: document.getElementById('fertLabSearch'),
  labMode: document.getElementById('fertLabMode'),
  labStatusFilterBtn: document.getElementById('fertLabStatusFilterBtn'),
  labStatusFilterMenu: document.getElementById('fertLabStatusFilterMenu'),
  labStatusFilterSearch: document.getElementById('fertLabStatusFilterSearch'),
  labStatusSelectAllCb: document.getElementById('fertLabStatusSelectAllCb'),
  labCustomerFilterBtn: document.getElementById('fertLabCustomerFilterBtn'),
  labCustomerFilterMenu: document.getElementById('fertLabCustomerFilterMenu'),
  labCustomerFilterSearch: document.getElementById('fertLabCustomerFilterSearch'),
  labCustomerSelectAllCb: document.getElementById('fertLabCustomerSelectAllCb'),
  labCustomerFilterList: document.getElementById('fertLabCustomerFilterList'),
  labOrderFilterBtn: document.getElementById('fertLabOrderFilterBtn'),
  labOrderFilterMenu: document.getElementById('fertLabOrderFilterMenu'),
  labOrderFilterSearch: document.getElementById('fertLabOrderFilterSearch'),
  labOrderSelectAllCb: document.getElementById('fertLabOrderSelectAllCb'),
  labOrderFilterList: document.getElementById('fertLabOrderFilterList'),
  labGerkFilterBtn: document.getElementById('fertLabGerkFilterBtn'),
  labGerkFilterMenu: document.getElementById('fertLabGerkFilterMenu'),
  labGerkFilterSearch: document.getElementById('fertLabGerkFilterSearch'),
  labGerkSelectAllCb: document.getElementById('fertLabGerkSelectAllCb'),
  labGerkFilterList: document.getElementById('fertLabGerkFilterList'),
  labNotice: document.getElementById('fertLabNotice'),
  labHead: document.getElementById('fertLabHead'),
  labRows: document.getElementById('fertLabRows'),
  labSelectionBar: document.getElementById('fertLabSelectionBar'),
  labEditModal: document.getElementById('fertLabEditModal'),
  labEditModalClose: document.getElementById('fertLabEditModalClose'),
  labEditSubtitle: document.getElementById('fertLabEditSubtitle'),
  labEditFields: document.getElementById('fertLabEditFields'),
  labEditError: document.getElementById('fertLabEditError'),
  labEditCancelBtn: document.getElementById('fertLabEditCancelBtn'),
  labEditSaveBtn: document.getElementById('fertLabEditSaveBtn'),
  settingsBody: document.getElementById('fertSettingsBody'),
};

// Small local copies — same reasoning as shipping.js's own copies of these
// (modal-close/download icons): not worth importing across modules for a
// couple of inline SVGs.
const SEL_ICON_CLOSE = `<svg width="16" height="16" viewBox="0 0 20 20" fill="none" aria-hidden="true"><line x1="4" y1="4" x2="16" y2="16" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"/><line x1="16" y1="4" x2="4" y2="16" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"/></svg>`;
const SEL_ICON_DOWNLOAD = `<svg width="16" height="16" viewBox="0 0 20 20" fill="none" aria-hidden="true"><path d="M10 3v9m0 0-3.5-3.5M10 12l3.5-3.5M4 14v1.5A1.5 1.5 0 0 0 5.5 17h9a1.5 1.5 0 0 0 1.5-1.5V14" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
const SEL_ICON_VIEW = `<svg width="16" height="16" viewBox="0 0 20 20" fill="none" aria-hidden="true"><path d="M1.5 10S4.5 4 10 4s8.5 6 8.5 6-3 6-8.5 6-8.5-6-8.5-6Z" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/><circle cx="10" cy="10" r="2.3" stroke="currentColor" stroke-width="1.4"/></svg>`;

// Default name filter: the lab's own result files for the current season
// ("Proagrar d.o.o._21.10.2026.xlsx"); the shared LAB RESULTS folder also
// holds other labs' and older years' files.
els.importNameFilter.value = `proagrar ${new Date().getFullYear()}`;

let currentView = 'lab';
let labResults = [];
let labAllRows = []; // "linked" mode's real row set — see loadQualifyingSegments()
let labLoaded = false;
let labMode = 'linked';   // Analize tal: 'linked' (default) | 'unlinked'
let labStatusFilterValues = new Set(); // Analize tal — Status filter, multiselect; empty = vsi (Matej, 2026-12-16: "Vir" -> "Status" + multiselect)
let labCustomerFilterValues = new Set(); // Analize tal — Stranka filter, multiselect; empty = vse
let labOrderFilterValues = new Set();    // Analize tal — Delovni nalog filter, multiselect; empty = vsi
let labGerkFilterValues = new Set();     // Analize tal — GERK filter, multiselect; empty = vsi
let selectedLabIds = new Set(); // Analize tal — rows picked for the Izvoz action (Matej, 2026-12-16)
let labPlans = new Map(); // delovni_nalog_gerk_id → newest live plan; null = failed to load
let settingsLoaded = false;
let pendingImport = null; // { files: [...parsed] } between preview and confirm
let labFlash = '';        // one-shot success message shown above the list after an import
let selectedPlanIds = new Set(); // Načrti — plans picked for the Izvoz action

function esc(value) {
  return String(value ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
const numFmt = new Intl.NumberFormat('sl-SI', { maximumFractionDigits: 3 });
function fmtNum(value) {
  return value == null || value === '' ? '—' : numFmt.format(Number(value));
}
function fmtDate(iso) {
  if (!iso) return '—';
  const d = new Date(iso);
  return `${d.getDate()}. ${d.getMonth() + 1}. ${d.getFullYear()}`;
}
function customerName(c) {
  return c ? (c.naziv || c.company_name || '—') : '—';
}

// Same fade/slide modal open-close as shipping.js's own showModal/hideModal —
// small local copy, same reasoning as that module's own comment (not worth
// importing across modules for four lines).
const MODAL_CLOSE_MS = 300;
function showModal(el) {
  el.hidden = false;
  requestAnimationFrame(() => requestAnimationFrame(() => el.classList.add('modal-backdrop--visible')));
}
function hideModal(el) {
  el.classList.remove('modal-backdrop--visible');
  setTimeout(() => { el.hidden = true; }, MODAL_CLOSE_MS);
}

// PostgREST returns at most 1000 rows per request (Supabase's max-rows), so
// anything that can grow past that (lab results: 3220 after the first import)
// is fetched page by page. `build` must return a fresh, ordered query each call.
async function fetchAll(build) {
  const rows = [];
  for (let from = 0; ; from += 1000) {
    const { data, error } = await build().range(from, from + 999);
    if (error) return { data: null, error };
    rows.push(...(data ?? []));
    if (!data || data.length < 1000) return { data: rows, error: null };
  }
}

// ── Sub-navigation ───────────────────────────────────────────
function showView(view) {
  if (view !== 'lab') labFlash = '';
  currentView = view;
  // Uvoz is a sub-screen of Analize tal, the wizard one of Načrti
  const navView = view === 'import' ? 'lab' : view === 'wizard' ? 'plans' : view;
  for (const btn of els.subnavBtns) {
    const active = btn.dataset.fertView === navView;
    btn.classList.toggle('fert-subnav-btn--active', active);
    btn.setAttribute('aria-selected', String(active));
  }
  for (const [name, el] of Object.entries(els.views)) el.hidden = name !== view;
  els.importOpenBtn.hidden = view !== 'lab';
  els.newPlanBtn.hidden = view !== 'plans';
  if (view !== 'wizard') els.fieldSelectionBar.classList.remove('wlg-selection-bar--visible');
  // Same fix as the wizard field bar above, for the Načrti list's own
  // floating bar — leaving it selected and switching to Analize tal/
  // Nastavitve/Uvoz left it floating over those views too (Matej,
  // 2026-12-01, found while auditing every .wlg-selection-bar in the app).
  if (view !== 'plans') clearPlanSelection();
  if (view === 'lab') {
    if (!labLoaded) loadLabResults();
    else loadLabPlans().then(renderLabResults); // a plan may have been made or confirmed meanwhile
  }
  if (view === 'settings' && !settingsLoaded) loadSettings();
  if (view === 'plans') loadPlans();
  if (view === 'predict') window.predictOnShow?.();
}

// may the current sub-view be left for `target`? asks about unsaved work first
function canLeaveView(target) {
  if (target === currentView) return true;
  if (currentView === 'wizard' && !confirmLeaveWizard()) return false;
  if (currentView === 'settings' && settingsDirty()) {
    if (!confirm('Nastavitve imajo neshranjene spremembe. Jih zavržem?')) return false;
    Object.assign(setState, { draft: jsonClone(setState.orig), editing: false, review: null });
    renderSettings();
  }
  return true;
}

for (const btn of els.subnavBtns) btn.addEventListener('click', () => {
  if (canLeaveView(btn.dataset.fertView)) showView(btn.dataset.fertView);
});
// app.js's switchTab() shows/hides #panelGnojilni itself. The tab button
// always leads back to the module's main screen, Analize tal (Matej,
// 2026-12-04 — was Načrti) — unless the admin chooses to stay with
// unsaved work.
els.tab.addEventListener('click', () => showView(canLeaveView('lab') ? 'lab' : currentView));

// ── Analize tal: list ────────────────────────────────────────
// Read in the order the work flows (Matej, 2026-10-29): work order → GERK
// segment (sample) → lab analysis → gnojilni načrt. By default every segment
// of an order that already has at least one matched lab result is listed —
// not just the segments that already have their own result — so a sibling
// segment still missing its result shows up as a visible gap instead of
// silently not appearing at all (Matej, 2026-11-20). Lab rows that never
// match any order sample at all (pre-app sample numbers, other customers)
// stay reachable under Prikaz: Nepovezani for manual linking.
async function loadLabResults() {
  els.labRows.innerHTML = `<tr><td colspan="${labColumns().length + 1}" class="fert-empty">Nalaganje …</td></tr>`;
  const [{ data, error }] = await Promise.all([
    fetchAll(() => supabase
      .from('lab_soil_result')
      .select('id, sample_no, lab_sample_code, ph_kcl, p2o5, k2o, humus_pct, mg, ka, caco3_pct, no3_no2_n, na, zn, cu, mn, salts_pct, so4_s, fe, '
        + 'raw_values, notes, analysis_date, created_at, vzorec_id, import_file_id, is_calculated, '
        + 'lab_import_file(file_name, imported_at), '
        + 'delovni_nalogi_vzorci(id, sample_no, delovni_nalogi_gerki(id, gerk_code, field_id, fields(name), delovni_nalogi(id, stevilka, customers(id, naziv, company_name))))')
      .order('created_at', { ascending: false })
      .order('id')),
    loadLabPlans(),
  ]);
  if (error) {
    els.labRows.innerHTML = `<tr><td colspan="${labColumns().length + 1}" class="fert-empty fert-error">Napaka pri nalaganju: ${esc(error.message)}</td></tr>`;
    return;
  }
  labResults = data ?? [];
  await loadQualifyingSegments();
  labLoaded = true;
  const stillThere = new Set([...labAllRows, ...labResults].map(r => r.id));
  for (const id of selectedLabIds) if (!stillThere.has(id)) selectedLabIds.delete(id);
  populateLabFilters();
  renderLabResults();
  updateLabSelectionBar();
}

// Builds labAllRows: one row per segment of every order that has at least
// one segment already matched to a lab_soil_result — the real result row
// where one exists, a synthetic "missing" placeholder otherwise. A "ne
// pobereš" segment still gets a row (Matej, 2026-12-16) — labSourceKind()
// recognizes sampling_note and shows it as its own status, not as "Manjka".
async function loadQualifyingSegments() {
  const resultByVzorec = new Map();
  for (const r of labResults) if (r.vzorec_id) resultByVzorec.set(r.vzorec_id, r);
  const orderIds = [...new Set(labResults.map(r => labGerk(r)?.delovni_nalogi?.id).filter(Boolean))];
  if (!orderIds.length) { labAllRows = []; return; }
  const { data, error } = await fetchAll(() => supabase
    .from('delovni_nalogi_gerki')
    .select('id, gerk_code, field_id, fields(name), delovni_nalog_id, delovni_nalogi(id, stevilka, customers(id, naziv, company_name)), delovni_nalogi_vzorci(id, sample_no, sampling_note)')
    .in('delovni_nalog_id', orderIds)
    .order('delovni_nalog_id'));
  if (error) { labAllRows = []; return; }
  const rows = [];
  for (const g of (data ?? [])) {
    for (const s of (g.delovni_nalogi_vzorci ?? [])) {
      const result = resultByVzorec.get(s.id);
      rows.push(result
        ? { ...result, gerk: g, isMissing: false, isManual: !result.import_file_id, sampling_note: s.sampling_note }
        : { id: `missing:${s.id}`, sample_no: s.sample_no, lab_sample_code: null, ph_kcl: null, p2o5: null, k2o: null, humus_pct: null, mg: null,
            raw_values: null, analysis_date: null, lab_import_file: null, import_file_id: null, is_calculated: false, vzorec_id: s.id, gerk: g, isMissing: true, isManual: false, sampling_note: s.sampling_note });
    }
  }
  labAllRows = rows;
}

// Newest live plan per GERK line of a work order (one plan per field, dated —
// copies make several, the list shows the latest). null = plans couldn't load.
async function loadLabPlans() {
  const { data, error } = await supabase
    .from('fert_plan')
    .select('id, status, plan_date, created_at, delovni_nalog_gerk_id')
    .is('deleted_at', null)
    .not('delovni_nalog_gerk_id', 'is', null)
    .order('plan_date', { ascending: false })
    .order('created_at', { ascending: false });
  if (error) { labPlans = null; return; }
  labPlans = new Map();
  for (const p of data ?? []) if (!labPlans.has(p.delovni_nalog_gerk_id)) labPlans.set(p.delovni_nalog_gerk_id, p);
}

// r.gerk is precomputed on every labAllRows display row (both a real matched
// result and a synthetic "missing" placeholder — see loadQualifyingSegments);
// the raw delovni_nalogi_vzorci path is the fallback for a plain
// lab_soil_result row (used while still building labAllRows itself).
const labGerk = r => r.gerk ?? r.delovni_nalogi_vzorci?.delovni_nalogi_gerki;
const labPlan = r => labPlans?.get(labGerk(r)?.id) ?? null;

// raw text wins for display when the lab wrote a qualifier ("<25"), so the
// list shows what the lab reported, not just the number used in calculations
function labValueCell(row, key, header) {
  const raw = row.raw_values?.[header];
  const shown = raw != null && /[<>]/.test(String(raw)) ? String(raw) : fmtNum(row[key]);
  return `<td class="fert-num">${esc(shown)}</td>`;
}
// compound GERK codes (688697+6492082+6492080) may break after each +
const gerkWrap = code => esc(code ?? '—').replace(/\+/g, '+<wbr>');

function labPlanCell(r) {
  if (!labPlans) return '<td class="fert-muted">—</td>';
  const p = labPlan(r);
  if (!p) return `<td><div class="fert-row-actions"><button type="button" class="btn btn-secondary btn-sm" data-lab-plan-new="${esc(r.id)}">+ Ustvari</button></div></td>`;
  // the plan date sits in the tooltip — the column has to stay narrow
  const when = esc(`Načrt z dne ${fmtDate(p.plan_date)}`);
  const badge = p.status === 'potrjeno'
    ? `<span class="fert-badge fert-badge--ok" title="${when}">Potrjeno</span>`
    : `<span class="fert-badge fert-badge--warn" title="${when}">Osnutek</span>`;
  return `<td><div class="fert-row-actions">${badge}
    <button type="button" class="btn btn-secondary btn-sm" data-lab-plan-open="${esc(p.id)}">Odpri</button></div></td>`;
}

// Same priority chain the Vir badge below renders — pulled out so the Vir
// filter (Matej, 2026-12-16: "radi bi filtrirali samo tiste, ki imajo
// 'izračunano'") matches exactly what the column already shows.
function labSourceKind(r) {
  if (r.sampling_note === 'ne pobereš') return 'skipped';
  if (r.isMissing) return 'missing';
  if (r.is_calculated) return 'calculated';
  if (r.lab_import_file) return 'imported';
  if (r.isManual) return 'manual';
  return 'none';
}

// Column order = table order. `value` feeds the sort: numbers sort as
// numbers, text with natural number order ("9087" < "12613"); empty values
// always go last, whichever direction. Same click behavior as the work-order
// list header (first click ▲ ascending, second ▼ descending).
const LAB_VALUE_COLUMNS = [
  { key: 'ph',    label: 'pH (KCl)', value: r => r.ph_kcl,    num: true, render: r => labValueCell(r, 'ph_kcl', 'pH (KCl)') },
  { key: 'p2o5',  label: 'P₂O₅',     value: r => r.p2o5,      num: true, render: r => labValueCell(r, 'p2o5', 'P2O5') },
  { key: 'k2o',   label: 'K₂O',      value: r => r.k2o,       num: true, render: r => labValueCell(r, 'k2o', 'K2O') },
  { key: 'humus', label: 'Humus %',  value: r => r.humus_pct, num: true, render: r => `<td class="fert-num">${esc(fmtNum(r.humus_pct))}</td>` },
  { key: 'mg',    label: 'Mg',       value: r => r.mg,        num: true, render: r => `<td class="fert-num">${esc(fmtNum(r.mg))}</td>` },
  { key: 'date',  label: 'Analiza', value: r => r.analysis_date, render: r => `<td title="Datum analize">${esc(fmtDate(r.analysis_date))}</td>` },
  // Doubles as the "missing"/"manual" flag for the "linked" (= all segments
  // of a qualifying order) list (Matej, 2026-11-20): a segment with no
  // result yet, or one filled in by hand/MCP instead of the Excel import,
  // needs to stand out here just as much as the file name does for a
  // normally-imported one.
  { key: 'file',  label: 'Vir', value: r => r.lab_import_file?.file_name,
    render: r => {
      const kind = labSourceKind(r);
      const badge = kind === 'skipped'
        ? `<span class="fert-badge fert-badge--neutral" title="Segment je namenoma označen, da se ne pobere — ni pravega rezultata pričakovati">Ne pobereš</span>`
        : kind === 'missing'
        ? `<span class="fert-badge fert-badge--danger" title="Nalog ima že vsaj en rezultat, ta segment pa ga še nima">⚠ Manjka</span>`
        : kind === 'calculated'
          ? `<span class="fert-badge fert-badge--warn" title="Ni pravi laboratorijski rezultat — napovedana in potrjena vrednost iz Napovednega modela">⚙ Izračunano</span>`
          : kind === 'imported'
            // long names ("Proagrar d.o.o._21.10.2026.xlsx") cut with … — full name + import date on hover
            ? `<span class="fert-muted fert-ellipsis" title="${esc(`${r.lab_import_file.file_name} · uvoženo ${fmtDate(r.lab_import_file.imported_at)}`)}">${esc(r.lab_import_file.file_name)}</span>`
            : kind === 'manual'
              ? `<span class="fert-badge fert-badge--ok" title="Ni iz uvoza Excel datoteke — vneseno ročno ali prek MCP">✓ Ročno</span>`
              : `<span class="fert-muted">—</span>`;
      // Edit button only for a "linked"-mode row (always carries .gerk) —
      // ročno urejanje dela tako na manjkajočih kot na že uvoženih
      // rezultatih (Matej, 2026-11-20). An "unlinked" raw lab_soil_result
      // row has no vzorec_id to attach values to yet (that's "Poveži"'s job).
      const editBtn = r.gerk ? `<button type="button" class="btn btn-secondary btn-sm" data-lab-edit="${esc(r.id)}">Uredi</button>` : '';
      return `<td><div class="fert-row-actions">${badge}${editBtn}</div></td>`;
    } },
];
const LAB_LINKED_COLUMNS = [
  { key: 'order',    label: 'Nalog',  value: r => labGerk(r)?.delovni_nalogi?.stevilka, render: r => `<td>${esc(labGerk(r)?.delovni_nalogi?.stevilka ?? '—')}</td>` },
  { key: 'customer', label: 'Stranka', value: r => customerName(labGerk(r)?.delovni_nalogi?.customers),
    render: r => `<td class="fert-strong fert-wrap">${esc(customerName(labGerk(r)?.delovni_nalogi?.customers))}</td>` },
  { key: 'gerk',     label: 'GERK',   value: r => labGerk(r)?.gerk_code, render: r => `<td class="fert-wrap">${gerkWrap(labGerk(r)?.gerk_code)}</td>` },
  { key: 'sample',   label: 'Vzorec', value: r => r.sample_no,
    render: r => `<td class="fert-strong" title="${esc(r.lab_sample_code ? 'Lab. koda ' + r.lab_sample_code : '')}">${esc(r.sample_no)}</td>` },
  ...LAB_VALUE_COLUMNS,
  { key: 'plan',     label: 'Izračun gnojila', value: r => labPlan(r) ? `${labPlan(r).status === 'potrjeno' ? 'a' : 'b'}${labPlan(r).plan_date}` : null, render: labPlanCell },
];
const LAB_UNLINKED_COLUMNS = [
  { key: 'sample', label: 'Vzorec', value: r => r.sample_no, render: r => `<td class="fert-strong">${esc(r.sample_no)}</td>` },
  { key: 'code',   label: 'Lab. koda', value: r => r.lab_sample_code, render: r => `<td class="fert-muted">${esc(r.lab_sample_code ?? '—')}</td>` },
  ...LAB_VALUE_COLUMNS,
  { key: 'state',  label: 'Stanje', value: r => labMatchState(r),
    render: r => `<td class="fert-state"><span class="fert-badge fert-badge--warn">${labMatchState(r) === 'multiple' ? 'Več zadetkov' : 'Ni povezan'}</span>
      <button type="button" class="btn btn-secondary btn-sm fert-link-btn" data-link-id="${esc(r.id)}">Poveži</button></td>` },
];
const labColumns = () => labMode === 'unlinked' ? LAB_UNLINKED_COLUMNS : LAB_LINKED_COLUMNS;

let labSortKey = 'order'; // default: Nalog, newest (highest) first (Matej, 2026-11-20)
let labSortDir = 'desc';
const textCollator = new Intl.Collator('sl', { numeric: true, sensitivity: 'base' });

function sortLabRows(rows) {
  const col = labColumns().find(c => c.key === labSortKey);
  if (!col) return rows;
  const dir = labSortDir === 'asc' ? 1 : -1;
  return rows
    .map(r => ({ r, v: col.value(r) }))
    .sort((a, b) => {
      const aEmpty = a.v == null || a.v === '', bEmpty = b.v == null || b.v === '';
      if (aEmpty || bEmpty) return aEmpty === bEmpty ? 0 : aEmpty ? 1 : -1;
      return dir * (col.num ? Number(a.v) - Number(b.v) : textCollator.compare(String(a.v), String(b.v)));
    })
    .map(x => x.r);
}

function renderLabHead() {
  els.labHead.innerHTML = `<th><input type="checkbox" id="fertLabSelectAllCb" aria-label="Izberi vse"></th>`
    + labColumns().map(col => {
      const active = labSortKey === col.key;
      const arrow = active ? (labSortDir === 'asc' ? ' ▲' : ' ▼') : '';
      const ariaSort = active ? (labSortDir === 'asc' ? 'ascending' : 'descending') : 'none';
      return `<th class="${col.num ? 'fert-num' : ''}" aria-sort="${ariaSort}">`
        + `<button type="button" class="fert-sort-btn${active ? ' fert-sort-btn--active' : ''}" data-sort="${col.key}">${col.label}${arrow}</button></th>`;
    }).join('');
}

els.labHead.addEventListener('click', event => {
  const btn = event.target.closest('[data-sort]');
  if (!btn) return;
  const key = btn.dataset.sort;
  labSortDir = (labSortKey === key && labSortDir === 'asc') ? 'desc' : 'asc';
  labSortKey = key;
  renderLabResults();
});
els.labHead.addEventListener('change', event => {
  if (!event.target.closest('#fertLabSelectAllCb')) return;
  const visible = labSelectableIds();
  const anySelected = visible.some(id => selectedLabIds.has(id));
  if (anySelected) visible.forEach(id => selectedLabIds.delete(id));
  else visible.forEach(id => selectedLabIds.add(id));
  renderLabResults();
  updateLabSelectionBar();
});
renderLabHead();

function labMatchState(row) {
  if (row.vzorec_id) return 'linked';
  return (row.notes || '').includes('Več vzorcev') ? 'multiple' : 'unmatched';
}

function renderLabResults() {
  const query = els.labSearch.value.trim().toLowerCase();
  const unlinkedCount = labResults.filter(r => labMatchState(r) !== 'linked').length;
  const missingCount = labAllRows.filter(r => labSourceKind(r) === 'missing').length;
  els.labMode.options[0].textContent = `Vsi segmenti (${labAllRows.length})`;
  els.labMode.options[1].textContent = `Nepovezani (${unlinkedCount})`;
  if (!labColumns().some(c => c.key === labSortKey)) { labSortKey = 'order'; labSortDir = 'desc'; }
  renderLabHead();

  const flash = labFlash ? `<div class="fert-notice fert-notice--ok">${esc(labFlash)}</div>` : '';
  els.labNotice.innerHTML = flash + (labMode === 'unlinked'
    ? `<div class="fert-notice fert-notice--warn"><strong>${unlinkedCount} ${unlinkedCount === 1 ? 'rezultat ni povezan' : 'rezultatov ni povezanih'} z vzorcem.</strong> Številka vzorca iz laboratorija se ne ujema z natanko enim vzorcem v delovnih nalogih — preveri številko ali poveži ročno.</div>`
    : (missingCount ? `<p class="fert-hint">⚠ ${missingCount} ${missingCount === 1 ? 'segment še nima' : 'segmentov še nima'} rezultata (nalog že ima vsaj enega) — dopolni ročno ali prek MCP.</p>` : '')
      + (labPlans ? '' : '<div class="fert-notice fert-notice--warn">Izračunov gnojila ni bilo mogoče naložiti.</div>'));

  const rows = (labMode === 'unlinked' ? labResults.filter(r => labMatchState(r) !== 'linked') : labAllRows).filter(r => {
    if (labStatusFilterValues.size && !labStatusFilterValues.has(labSourceKind(r))) return false;
    const g = labGerk(r);
    if (labCustomerFilterValues.size && !labCustomerFilterValues.has(customerName(g?.delovni_nalogi?.customers))) return false;
    if (labOrderFilterValues.size && !labOrderFilterValues.has(g?.delovni_nalogi?.stevilka)) return false;
    if (labGerkFilterValues.size && !labGerkFilterValues.has(g?.gerk_code)) return false;
    if (!query) return true;
    const hay = [r.sample_no, r.lab_sample_code, g?.gerk_code, customerName(g?.delovni_nalogi?.customers), g?.delovni_nalogi?.stevilka, r.lab_import_file?.file_name].join(' ').toLowerCase();
    return hay.includes(query);
  });

  const anyFilterActive = labStatusFilterValues.size || labCustomerFilterValues.size || labOrderFilterValues.size || labGerkFilterValues.size;
  const cols = labColumns();
  if (!rows.length) {
    const empty = !labResults.length ? 'Še ni uvoženih rezultatov — klikni ⬆ Uvoz Excel.'
      : query || anyFilterActive ? 'Ni zadetkov.'
      : labMode === 'linked' ? 'Noben nalog še nima rezultata, povezanega z vzorcem.' : 'Vsi rezultati so povezani z vzorci.';
    els.labRows.innerHTML = `<tr><td colspan="${cols.length + 1}" class="fert-empty">${empty}</td></tr>`;
    updateLabSelectAllState([]);
    return;
  }
  els.labRows.innerHTML = sortLabRows(rows)
    .map(r => `<tr data-row-id="${esc(r.id)}">`
      + (r.isMissing ? '<td></td>' : `<td><input type="checkbox" class="fert-lab-select-cb" data-id="${esc(r.id)}" aria-label="Izberi rezultat" ${selectedLabIds.has(r.id) ? 'checked' : ''}></td>`)
      + cols.map(c => c.render(r)).join('') + '</tr>')
    .join('');
  updateLabSelectAllState(labSelectableIds());
}

els.labSearch.addEventListener('input', renderLabResults);
els.labMode.addEventListener('change', () => { labMode = els.labMode.value; renderLabResults(); });

// Four multi-select dropdown filters — same woStatusFilterBtn/Menu pattern as
// Delovni nalogi, each with a pinned "Izberi vse" row and a free-text search
// over its own option list (Matej, 2026-12-16: "vsi naj imajo izberi vse,
// multi-select, in iskanje"). Status's options are fixed (5 checkboxes
// already in the HTML); Stranka/Delovni nalog/GERK are rebuilt from whatever
// is actually in the data — see populateLabDynamicFilter() below.
function closeAllLabFilterMenus() {
  els.labStatusFilterMenu.hidden = true;
  els.labCustomerFilterMenu.hidden = true;
  els.labOrderFilterMenu.hidden = true;
  els.labGerkFilterMenu.hidden = true;
}
document.addEventListener('click', closeAllLabFilterMenus);
function wireLabFilterToggle(btn, menu) {
  btn.addEventListener('click', e => {
    e.stopPropagation();
    const wasHidden = menu.hidden;
    closeAllLabFilterMenus();
    menu.hidden = !wasHidden;
  });
  menu.addEventListener('click', e => e.stopPropagation());
}
wireLabFilterToggle(els.labStatusFilterBtn, els.labStatusFilterMenu);
wireLabFilterToggle(els.labCustomerFilterBtn, els.labCustomerFilterMenu);
wireLabFilterToggle(els.labOrderFilterBtn, els.labOrderFilterMenu);
wireLabFilterToggle(els.labGerkFilterBtn, els.labGerkFilterMenu);

// Free-text search inside a dropdown just hides/shows its own checklist rows —
// re-queried live on every keystroke, so it still works after the dynamic
// filters rebuild their checklist's innerHTML on reload.
function wireLabFilterSearch(searchInput, checklistEl) {
  searchInput.addEventListener('input', () => {
    const q = searchInput.value.trim().toLowerCase();
    checklistEl.querySelectorAll(':scope > .wo-gerk-check-item').forEach(item => {
      item.hidden = q !== '' && !item.textContent.toLowerCase().includes(q);
    });
  });
}
function syncLabFilterSelectAllCb(selectAllCb, cbs) {
  const total = cbs.length;
  const selected = cbs.filter(cb => cb.checked).length;
  selectAllCb.checked = total > 0 && selected === total;
  selectAllCb.indeterminate = selected > 0 && selected < total;
}

// Status — fixed options already in the HTML.
const LAB_STATUS_FILTER_LABELS = { missing: '⚠ Manjka', calculated: '⚙ Izračunano', imported: 'Uvoženo', manual: '✓ Ročno', skipped: 'Ne pobereš' };
function updateLabStatusFilterButtonLabel() {
  const n = labStatusFilterValues.size;
  els.labStatusFilterBtn.textContent = n === 0 ? 'Vsi statusi' : n === 1 ? LAB_STATUS_FILTER_LABELS[[...labStatusFilterValues][0]] : `${n} statusi`;
}
const labStatusFilterCbs = () => [...els.labStatusFilterMenu.querySelectorAll('.fert-lab-status-filter-cb')];
wireLabFilterSearch(els.labStatusFilterSearch, els.labStatusFilterMenu.querySelector('.wo-gerk-checklist'));
labStatusFilterCbs().forEach(cb => {
  cb.addEventListener('change', () => {
    if (cb.checked) labStatusFilterValues.add(cb.value);
    else labStatusFilterValues.delete(cb.value);
    syncLabFilterSelectAllCb(els.labStatusSelectAllCb, labStatusFilterCbs());
    updateLabStatusFilterButtonLabel();
    renderLabResults();
  });
});
els.labStatusSelectAllCb.addEventListener('change', () => {
  labStatusFilterCbs().forEach(cb => {
    cb.checked = els.labStatusSelectAllCb.checked;
    if (cb.checked) labStatusFilterValues.add(cb.value);
    else labStatusFilterValues.delete(cb.value);
  });
  els.labStatusSelectAllCb.indeterminate = false;
  updateLabStatusFilterButtonLabel();
  renderLabResults();
});
syncLabFilterSelectAllCb(els.labStatusSelectAllCb, labStatusFilterCbs());
updateLabStatusFilterButtonLabel();

// Stranka/Delovni nalog/GERK — options rebuilt from labAllRows + labResults
// combined every time data (re)loads, same "Izberi vse" wiring as above, but
// the option checkboxes themselves are recreated each call (innerHTML), so
// their change listener is (re)attached here too; the select-all checkbox is
// a static element, wired once outside this function.
function labFilterSourceRows() { return [...labAllRows, ...labResults]; }
function populateLabDynamicFilter({ values, getValue, listEl, selectAllCb, btnEl, cbClass, allLabel, pluralLabel }) {
  const names = new Set();
  for (const r of labFilterSourceRows()) { const v = getValue(r); if (v) names.add(v); }
  const sorted = [...names].sort((a, b) => a.localeCompare(b, 'sl', { numeric: true }));
  [...values].forEach(v => { if (!sorted.includes(v)) values.delete(v); });
  listEl.innerHTML = sorted.map(name => `
    <label class="wo-gerk-check-item">
      <input type="checkbox" class="${cbClass}" value="${esc(name)}" ${values.has(name) ? 'checked' : ''}>
      <span class="wo-gerk-check-code">${esc(name)}</span>
    </label>`).join('');
  const cbs = () => [...listEl.querySelectorAll(`.${cbClass}`)];
  cbs().forEach(cb => {
    cb.addEventListener('change', () => {
      if (cb.checked) values.add(cb.value);
      else values.delete(cb.value);
      syncLabFilterSelectAllCb(selectAllCb, cbs());
      updateLabDynamicFilterButtonLabel(btnEl, values, allLabel, pluralLabel);
      renderLabResults();
    });
  });
  syncLabFilterSelectAllCb(selectAllCb, cbs());
  updateLabDynamicFilterButtonLabel(btnEl, values, allLabel, pluralLabel);
}
function updateLabDynamicFilterButtonLabel(btnEl, values, allLabel, pluralLabel) {
  const n = values.size;
  btnEl.textContent = n === 0 ? allLabel : n === 1 ? [...values][0] : `${n} ${pluralLabel}`;
  btnEl.title = n > 1 ? [...values].join(', ') : '';
}
wireLabFilterSearch(els.labCustomerFilterSearch, els.labCustomerFilterList);
wireLabFilterSearch(els.labOrderFilterSearch, els.labOrderFilterList);
wireLabFilterSearch(els.labGerkFilterSearch, els.labGerkFilterList);
els.labCustomerSelectAllCb.addEventListener('change', () => {
  const cbs = [...els.labCustomerFilterList.querySelectorAll('.fert-lab-customer-filter-cb')];
  cbs.forEach(cb => { cb.checked = els.labCustomerSelectAllCb.checked; if (cb.checked) labCustomerFilterValues.add(cb.value); else labCustomerFilterValues.delete(cb.value); });
  els.labCustomerSelectAllCb.indeterminate = false;
  updateLabDynamicFilterButtonLabel(els.labCustomerFilterBtn, labCustomerFilterValues, 'Vse stranke', 'strank');
  renderLabResults();
});
els.labOrderSelectAllCb.addEventListener('change', () => {
  const cbs = [...els.labOrderFilterList.querySelectorAll('.fert-lab-order-filter-cb')];
  cbs.forEach(cb => { cb.checked = els.labOrderSelectAllCb.checked; if (cb.checked) labOrderFilterValues.add(cb.value); else labOrderFilterValues.delete(cb.value); });
  els.labOrderSelectAllCb.indeterminate = false;
  updateLabDynamicFilterButtonLabel(els.labOrderFilterBtn, labOrderFilterValues, 'Vsi nalogi', 'nalogov');
  renderLabResults();
});
els.labGerkSelectAllCb.addEventListener('change', () => {
  const cbs = [...els.labGerkFilterList.querySelectorAll('.fert-lab-gerk-filter-cb')];
  cbs.forEach(cb => { cb.checked = els.labGerkSelectAllCb.checked; if (cb.checked) labGerkFilterValues.add(cb.value); else labGerkFilterValues.delete(cb.value); });
  els.labGerkSelectAllCb.indeterminate = false;
  updateLabDynamicFilterButtonLabel(els.labGerkFilterBtn, labGerkFilterValues, 'Vsi GERK-i', 'GERK-ov');
  renderLabResults();
});
function populateLabFilters() {
  populateLabDynamicFilter({ values: labCustomerFilterValues, getValue: r => customerName(labGerk(r)?.delovni_nalogi?.customers),
    listEl: els.labCustomerFilterList, selectAllCb: els.labCustomerSelectAllCb, btnEl: els.labCustomerFilterBtn,
    cbClass: 'fert-lab-customer-filter-cb', allLabel: 'Vse stranke', pluralLabel: 'strank' });
  populateLabDynamicFilter({ values: labOrderFilterValues, getValue: r => labGerk(r)?.delovni_nalogi?.stevilka,
    listEl: els.labOrderFilterList, selectAllCb: els.labOrderSelectAllCb, btnEl: els.labOrderFilterBtn,
    cbClass: 'fert-lab-order-filter-cb', allLabel: 'Vsi nalogi', pluralLabel: 'nalogov' });
  populateLabDynamicFilter({ values: labGerkFilterValues, getValue: r => labGerk(r)?.gerk_code,
    listEl: els.labGerkFilterList, selectAllCb: els.labGerkSelectAllCb, btnEl: els.labGerkFilterBtn,
    cbClass: 'fert-lab-gerk-filter-cb', allLabel: 'Vsi GERK-i', pluralLabel: 'GERK-ov' });
}

// Manual link: list every sample carrying this number and let the admin pick.
els.labRows.addEventListener('click', async event => {
  const btn = event.target.closest('[data-link-id]');
  if (btn) return openLinkPicker(btn.dataset.linkId, btn.closest('td'));
  const pick = event.target.closest('[data-pick-vzorec]');
  if (pick) return linkLabResult(pick.dataset.resultId, pick.dataset.pickVzorec);
  const openBtn = event.target.closest('[data-lab-plan-open]');
  if (openBtn) return openPlan(openBtn.dataset.labPlanOpen, { copy: false });
  const newBtn = event.target.closest('[data-lab-plan-new]');
  if (newBtn) {
    // new plan for this row's GERK line — the wizard opens on step 1 with
    // customer and GERK already chosen. labAllRows, not labResults — a
    // "missing" row (no lab_soil_result at all yet) only exists there.
    const g = labGerk(labAllRows.find(r => r.id === newBtn.dataset.labPlanNew) ?? {});
    const c = g?.delovni_nalogi?.customers;
    if (!g || !c) return;
    return startNewPlan({ customer_id: c.id, customer_name: customerName(c), delovni_nalog_gerk_id: g.id,
      gerk_code: g.gerk_code, field_id: g.field_id, field_name: g.fields?.name ?? null });
  }
  const editBtn = event.target.closest('[data-lab-edit]');
  if (editBtn) return openLabEditModal(editBtn.dataset.labEdit);
});
els.labRows.addEventListener('change', event => {
  const cb = event.target.closest('.fert-lab-select-cb');
  if (!cb) return;
  if (cb.checked) selectedLabIds.add(cb.dataset.id);
  else selectedLabIds.delete(cb.dataset.id);
  updateLabSelectionBar();
  updateLabSelectAllState(labSelectableIds());
});

// ── Analize tal — izbira + izvoz (Matej, 2026-12-16): select one or more
// lab_soil_result rows and export them in the lab's own report shape
// (MINTASZAM…), same format as Načrti → Lab results — just sourced
// directly from the already-loaded rows instead of via fert_plan_segment.
function labSelectableIds() {
  return [...els.labRows.querySelectorAll('.fert-lab-select-cb')].map(cb => cb.dataset.id);
}
function updateLabSelectAllState(visibleIds) {
  const cb = document.getElementById('fertLabSelectAllCb');
  if (!cb) return;
  const checkedCount = visibleIds.filter(id => selectedLabIds.has(id)).length;
  cb.checked = visibleIds.length > 0 && checkedCount === visibleIds.length;
  cb.indeterminate = checkedCount > 0 && checkedCount < visibleIds.length;
}
function findLabRow(id) {
  return labAllRows.find(r => r.id === id) ?? labResults.find(r => r.id === id);
}
function buildLabSelectionBar() {
  els.labSelectionBar.setAttribute('role', 'toolbar');
  els.labSelectionBar.setAttribute('aria-label', 'Skupinska dejanja za izbrane rezultate');
  els.labSelectionBar.innerHTML = `
    <span class="wlg-sel-summary"></span>
    <button type="button" class="wlg-sel-close" data-action="fert-lab-sel-close" aria-label="Prekliči izbiro" title="Prekliči izbiro">${SEL_ICON_CLOSE}</button>
    <span class="wlg-sel-sep" aria-hidden="true"></span>
    <div class="wlg-sel-actions">
      <button type="button" class="wlg-sel-action" data-action-id="fert-lab-sel-export" aria-label="Izvozi izbrane rezultate v obliki laboratorijskega poročila" title="Izvozi izbrane rezultate v obliki laboratorijskega poročila">
        ${SEL_ICON_DOWNLOAD}<span class="wlg-sel-action-label">Izvozi</span>
      </button>
    </div>`;
  els.labSelectionBar.querySelector('[data-action="fert-lab-sel-close"]').addEventListener('click', clearLabSelection);
  els.labSelectionBar.querySelector('[data-action-id="fert-lab-sel-export"]').addEventListener('click', exportSelectedLabResults);
}
buildLabSelectionBar();
function updateLabSelectionBar() {
  const n = selectedLabIds.size;
  els.labSelectionBar.classList.toggle('wlg-selection-bar--visible', n > 0);
  if (n === 0) return;
  const summaryEl = els.labSelectionBar.querySelector('.wlg-sel-summary');
  if (summaryEl) summaryEl.textContent = `${n} ${n === 1 ? 'izbran' : 'izbranih'}`;
}
function clearLabSelection() {
  selectedLabIds = new Set();
  els.labRows.querySelectorAll('.fert-lab-select-cb').forEach(cb => { cb.checked = false; });
  updateLabSelectionBar();
  updateLabSelectAllState(labSelectableIds());
}
async function exportSelectedLabResults() {
  if (!selectedLabIds.size) return;
  const exportBtn = els.labSelectionBar.querySelector('[data-action-id="fert-lab-sel-export"]');
  if (exportBtn) exportBtn.disabled = true;
  try {
    const sheet = [LAB_RESULTS_EXPORT_HEADERS];
    for (const id of selectedLabIds) {
      const r = findLabRow(id);
      if (!r) continue;
      sheet.push([
        r.lab_sample_code ?? '', r.sample_no ?? '', r.ph_kcl != null ? Number(r.ph_kcl) : '', '',
        r.ka != null ? Number(r.ka) : '', r.caco3_pct != null ? Number(r.caco3_pct) : '',
        r.humus_pct != null ? Number(r.humus_pct) : '', r.no3_no2_n != null ? Number(r.no3_no2_n) : '',
        r.p2o5 != null ? Number(r.p2o5) : '', r.k2o != null ? Number(r.k2o) : '',
        r.mg != null ? Number(r.mg) : '', r.na != null ? Number(r.na) : '',
        r.zn != null ? Number(r.zn) : '', r.cu != null ? Number(r.cu) : '', r.mn != null ? Number(r.mn) : '',
        r.salts_pct != null ? Number(r.salts_pct) : '', r.so4_s != null ? Number(r.so4_s) : '', r.fe != null ? Number(r.fe) : '',
      ]);
    }
    const XLSX = await loadSheetJs();
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(sheet);
    XLSX.utils.book_append_sheet(wb, ws, 'Lab results');
    XLSX.writeFile(wb, `lab_results_${new Date().toISOString().slice(0, 10)}.xlsx`);
  } catch (err) {
    alert('Napaka pri izvozu: ' + (err.message || err));
  } finally {
    if (exportBtn) exportBtn.disabled = false;
  }
}

// ── Analize tal — ročno urejanje enega rezultata (Matej, 2026-11-20):
// dela tako na manjkajočem segmentu (vstavi nov lab_soil_result) kot na že
// uvoženem (prepiše vrednosti — za razliko od MCP-jevega set_lab_result,
// ki dopolni samo še prazna polja, tu admin vidi trenutne vrednosti in jih
// zavestno spreminja, zato je prepis pravilen). Isti stolpci kot
// LAB_EXPORT_COLS v shipping.js (en sam dogovorjen nabor polj analize).
const LAB_EDIT_FIELDS = [
  ['lab_sample_code', 'Lab. koda', 'text'],
  ['analysis_date', 'Datum analize', 'date'],
  ['ph_kcl', 'pH (KCl)', 'number'],
  ['ka', 'KA', 'number'],
  ['caco3_pct', 'CaCO3 %', 'number'],
  ['humus_pct', 'Humus %', 'number'],
  ['no3_no2_n', 'NO3+NO2-N', 'number'],
  ['p2o5', 'P2O5', 'number'],
  ['k2o', 'K2O', 'number'],
  ['mg', 'Mg', 'number'],
  ['na', 'Na', 'number'],
  ['zn', 'Zn', 'number'],
  ['cu', 'Cu', 'number'],
  ['mn', 'Mn', 'number'],
  ['salts_pct', 'Soli %', 'number'],
  ['so4_s', 'SO4-S', 'number'],
  ['fe', 'Fe', 'number'],
  ['notes', 'Opomba', 'text'],
];

let labEditRow = null; // the labAllRows entry currently open in the modal

function renderLabEditFields(row) {
  els.labEditFields.innerHTML = LAB_EDIT_FIELDS.map(([key, label, type]) => {
    const raw = row[key];
    const value = raw == null ? '' : (type === 'number' ? Number(raw) : raw);
    return `<label class="fert-field">
      <span class="field-label">${esc(label)}</span>
      <input class="field-input" type="${type}" ${type === 'number' ? 'step="any"' : ''} id="fertLabEditField_${key}" value="${esc(value)}">
    </label>`;
  }).join('');
}

function openLabEditModal(rowId) {
  const row = labAllRows.find(r => r.id === rowId);
  if (!row) return;
  labEditRow = row;
  const g = labGerk(row);
  els.labEditSubtitle.textContent = `Nalog ${g?.delovni_nalogi?.stevilka ?? '—'} · ${customerName(g?.delovni_nalogi?.customers)} · GERK ${g?.gerk_code ?? '—'} · Vzorec ${row.sample_no ?? '—'}`;
  els.labEditError.hidden = true;
  renderLabEditFields(row);
  showModal(els.labEditModal);
}
function closeLabEditModal() {
  hideModal(els.labEditModal);
  labEditRow = null;
}
els.labEditModalClose.addEventListener('click', closeLabEditModal);
els.labEditCancelBtn.addEventListener('click', closeLabEditModal);
els.labEditModal.addEventListener('click', e => { if (e.target === els.labEditModal) closeLabEditModal(); });

els.labEditSaveBtn.addEventListener('click', async () => {
  if (!labEditRow) return;
  const values = {};
  for (const [key, label, type] of LAB_EDIT_FIELDS) {
    const input = document.getElementById(`fertLabEditField_${key}`);
    const raw = input.value.trim();
    if (!raw) { values[key] = null; continue; }
    if (type === 'number') {
      const n = Number(raw.replace(',', '.'));
      if (Number.isNaN(n)) { els.labEditError.textContent = `Neveljavna vrednost pri »${label}«.`; els.labEditError.hidden = false; return; }
      values[key] = n;
    } else {
      values[key] = raw;
    }
  }
  els.labEditError.hidden = true;
  els.labEditSaveBtn.disabled = true;
  els.labEditSaveBtn.querySelector('.btn-label').hidden = true;
  els.labEditSaveBtn.querySelector('.btn-spinner').hidden = false;
  try {
    // A manual edit of a previously-calculated (Napovedni model) row always
    // demotes it back to a real result — typing a value by hand means it's
    // no longer "just" the model's output, even if the number happens to
    // match.
    if (labEditRow.is_calculated) values.is_calculated = false;
    const { error } = labEditRow.isMissing
      ? await supabase.from('lab_soil_result').insert({ sample_no: labEditRow.sample_no, vzorec_id: labEditRow.vzorec_id, raw_values: {}, ...values })
      : await supabase.from('lab_soil_result').update(values).eq('id', labEditRow.id);
    if (error) throw error;
    closeLabEditModal();
    await loadLabResults();
  } catch (err) {
    els.labEditError.textContent = 'Napaka pri shranjevanju: ' + (err.message || err);
    els.labEditError.hidden = false;
  } finally {
    els.labEditSaveBtn.disabled = false;
    els.labEditSaveBtn.querySelector('.btn-label').hidden = false;
    els.labEditSaveBtn.querySelector('.btn-spinner').hidden = true;
  }
});

// sl-SI comma-decimal text — matches the template's own mix (half its lab
// columns are numeric cells, half are text with a comma, see the subagent
// analysis this was built from).
function commaText(value) {
  return value == null || value === '' ? '' : String(value).replace('.', ',');
}
function exportDateText(iso) {
  if (!iso) return '';
  const [y, m, d] = iso.split('-');
  return `${parseInt(d, 10)}.${parseInt(m, 10)}.${y}`;
}

const FERT_EXPORT_SHEET1_HEADERS = ['Customer no.', 'Invoice no.', 'VAT ID', 'VAT payer', 'Sales person', 'Sales Person phone', 'Sales Person email',
  'Name', 'Surname', 'Company', 'Farm ID', 'Street', 'Street no.', 'ZIP Code', 'City', 'Country', 'Phone', 'E-mail',
  'General comment for particular invoice number', 'General comment for the field', 'Field ID', 'Field size (ha)', 'Field name',
  'Segment no', 'Next Culture', 'Field designation', 'Analysis date'];
const FERT_EXPORT_SHEET1_WIDTHS = { 0: 12.89, 1: 10.66, 2: 13.89, 3: 18.55, 4: 18.66, 6: 24.55, 9: 14.33, 18: 44.11, 19: 72.33, 20: 16.44, 21: 16.44, 23: 9.11, 26: 9.11 };
const FERT_EXPORT_SHEET2_HEADERS = ['Sample no', 'pH', 'KA', 'Ca', 'CaCO3', 'Org matter', 'NO3-N + NO2-N', 'P2O5', 'K2O', 'Mg', 'Na', 'Zn', 'Cu', 'Mn',
  'Salts', 'SO4-S', 'Fe', 'Recommendation Ca', 'Recommendation P', 'Recommendation K', 'Recommendation organic matter',
  'Recommendation fertilizer 1', 'Recommendation fertilizer 2', 'Recommendation fertilizer 3', 'Recommendation fertilizer 4', 'Recommendation fertilizer 5',
  'Quantity fertilizer 1', 'Quantity fertilizer 2', 'Quantity fertilizer 3', 'Quantity fertilizer 4', 'Quantity fertilizer 5'];
const FERT_EXPORT_SHEET2_WIDTHS = { 0: 15.33, 5: 10.55, 6: 15.0, 7: 8.89, 8: 7.89, 17: 19.55, 18: 18.55, 20: 30.66, 21: 26.89, 23: 26.89, 25: 26.89, 26: 18.55 };

// Sparse array — only columns with a real width get an entry. An empty `{}`
// placeholder for every other column (the original approach) reads to
// Excel as an explicit zero/near-zero width, i.e. a hidden column, instead
// of "use the default width" (Matej, 2026-11-12: "some columns were
// hidden. Do not hide any columns").
function applyColWidths(ws, widths) {
  const cols = [];
  for (const [i, w] of Object.entries(widths)) cols[Number(i)] = { wch: w };
  ws['!cols'] = cols;
}

async function exportSelectedFertPlans() {
  if (!selectedPlanIds.size) return;
  const exportBtn = els.planSelectionBar.querySelector('[data-action-id="fert-plan-sel-export"]');
  if (exportBtn) exportBtn.disabled = true;
  try {
    const { data: plans, error } = await supabase
      .from('fert_plan')
      .select(`id, gerk_code, field_name, crop_name, report_text,
        customers(naziv, company_name, contact_name, vat_number, sales_person, address_street, address_post_code, address_city, country, phone, email),
        p_fertilizer:fert_fertilizer!fert_plan_p_fertilizer_id_fkey(name),
        k_fertilizer:fert_fertilizer!fert_plan_k_fertilizer_id_fkey(name),
        lime_fertilizer:fert_fertilizer!fert_plan_lime_fertilizer_id_fkey(name),
        fert_plan_segment(id, sample_no, area_ha, ph_kcl, p2o5, k2o, need_p2o5_kg_ha, need_k2o_kg_ha, p_fert_real_kg, k_fert_real_kg, lime_real_kg, included,
          lab_soil_result(ka, caco3_pct, humus_pct, no3_no2_n, mg, na, zn, cu, mn, salts_pct, so4_s, fe, analysis_date))`)
      .in('id', [...selectedPlanIds])
      .order('sort_order', { foreignTable: 'fert_plan_segment' });
    if (error) throw error;

    const sheet1 = [FERT_EXPORT_SHEET1_HEADERS];
    const sheet2 = [FERT_EXPORT_SHEET2_HEADERS];
    for (const p of plans ?? []) {
      const customer = p.customers;
      const custName = customerName(customer);
      for (const s of (p.fert_plan_segment ?? []).filter(s => s.included)) {
        sheet1.push([
          '', '', customer?.vat_number ?? '', '', customer?.sales_person ?? '', '', '',
          customer?.contact_name || custName, '', customer?.company_name ?? '', '',
          customer?.address_street ?? '', '', customer?.address_post_code ?? '', customer?.address_city ?? '', customer?.country ?? '',
          customer?.phone ?? '', customer?.email ?? '',
          '', p.report_text ?? '', p.gerk_code ?? '', s.area_ha != null ? Number(s.area_ha) : '', p.field_name ?? '',
          s.sample_no ?? '', p.crop_name ?? '', `${p.gerk_code ?? ''} ${custName}`.trim(), exportDateText(s.lab_soil_result?.analysis_date),
        ]);
        const lab = s.lab_soil_result;
        sheet2.push([
          s.sample_no ?? '', s.ph_kcl != null ? Number(s.ph_kcl) : '', commaText(lab?.ka), '', commaText(lab?.caco3_pct),
          lab?.humus_pct != null ? Number(lab.humus_pct) : '', commaText(lab?.no3_no2_n),
          s.p2o5 != null ? Number(s.p2o5) : '', s.k2o != null ? Number(s.k2o) : '',
          commaText(lab?.mg), commaText(lab?.na), commaText(lab?.zn), commaText(lab?.cu), commaText(lab?.mn), commaText(lab?.salts_pct), commaText(lab?.so4_s), commaText(lab?.fe),
          '', s.need_p2o5_kg_ha != null ? Number(s.need_p2o5_kg_ha) : '', s.need_k2o_kg_ha != null ? Number(s.need_k2o_kg_ha) : '', '',
          p.p_fertilizer?.name ?? '', p.k_fertilizer?.name ?? '', p.lime_fertilizer?.name ?? '', '', '',
          s.p_fert_real_kg != null ? Number(s.p_fert_real_kg) : '', s.k_fert_real_kg != null ? Number(s.k_fert_real_kg) : '', s.lime_real_kg != null ? Number(s.lime_real_kg) : '', '', '',
        ]);
      }
    }

    const XLSX = await loadSheetJs();
    const wb = XLSX.utils.book_new();
    const ws1 = XLSX.utils.aoa_to_sheet(sheet1);
    applyColWidths(ws1, FERT_EXPORT_SHEET1_WIDTHS);
    XLSX.utils.book_append_sheet(wb, ws1, 'Sheet1');
    const ws2 = XLSX.utils.aoa_to_sheet(sheet2);
    applyColWidths(ws2, FERT_EXPORT_SHEET2_WIDTHS);
    XLSX.utils.book_append_sheet(wb, ws2, 'Sheet2');
    XLSX.writeFile(wb, `template_${new Date().toISOString().slice(0, 10)}.xlsx`);
  } catch (err) {
    alert('Napaka pri izvozu: ' + (err.message || err));
  } finally {
    if (exportBtn) exportBtn.disabled = false;
  }
}

// Reproduces the external lab's own report shape (Hungarian headers, the
// format "Proagrar d.o.o._<date>.xlsx" files arrive in) from our own stored
// data, for the selected plans — a separate ask from the NextFarm-shaped
// template export above, for whoever downstream expects the lab's native
// layout instead. Blank 4th column matches the source files exactly (always
// empty there too — never populated, not just unmapped).
const LAB_RESULTS_EXPORT_HEADERS = ['MINTASZAM', 'MINTAAZONO', 'pH (KCl)', '', 'KA', 'CaCO3', 'Humusz', 'NO2+NO3-N',
  'P2O5', 'K2O', 'Mg', 'Na', 'Zn', 'Cu', 'Mn', 'Össz.só', 'SO4-S', 'Fe'];

async function exportSelectedFertPlansLabResults() {
  if (!selectedPlanIds.size) return;
  const exportBtn = els.planSelectionBar.querySelector('[data-action-id="fert-plan-sel-export-lab"]');
  if (exportBtn) exportBtn.disabled = true;
  try {
    const { data: plans, error } = await supabase
      .from('fert_plan')
      .select(`id, fert_plan_segment(id, sample_no, area_ha, ph_kcl, p2o5, k2o, included,
        lab_soil_result(lab_sample_code, ka, caco3_pct, humus_pct, no3_no2_n, mg, na, zn, cu, mn, salts_pct, so4_s, fe))`)
      .in('id', [...selectedPlanIds])
      .order('sort_order', { foreignTable: 'fert_plan_segment' });
    if (error) throw error;

    const sheet = [LAB_RESULTS_EXPORT_HEADERS];
    for (const p of plans ?? []) {
      for (const s of (p.fert_plan_segment ?? []).filter(s => s.included)) {
        const lab = s.lab_soil_result;
        sheet.push([
          lab?.lab_sample_code ?? '', s.sample_no ?? '', s.ph_kcl != null ? Number(s.ph_kcl) : '', '',
          lab?.ka != null ? Number(lab.ka) : '', lab?.caco3_pct != null ? Number(lab.caco3_pct) : '',
          lab?.humus_pct != null ? Number(lab.humus_pct) : '', lab?.no3_no2_n != null ? Number(lab.no3_no2_n) : '',
          s.p2o5 != null ? Number(s.p2o5) : '', s.k2o != null ? Number(s.k2o) : '',
          lab?.mg != null ? Number(lab.mg) : '', lab?.na != null ? Number(lab.na) : '',
          lab?.zn != null ? Number(lab.zn) : '', lab?.cu != null ? Number(lab.cu) : '', lab?.mn != null ? Number(lab.mn) : '',
          lab?.salts_pct != null ? Number(lab.salts_pct) : '', lab?.so4_s != null ? Number(lab.so4_s) : '', lab?.fe != null ? Number(lab.fe) : '',
        ]);
      }
    }

    const XLSX = await loadSheetJs();
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(sheet);
    XLSX.utils.book_append_sheet(wb, ws, 'Lab results');
    XLSX.writeFile(wb, `lab_results_${new Date().toISOString().slice(0, 10)}.xlsx`);
  } catch (err) {
    alert('Napaka pri izvozu: ' + (err.message || err));
  } finally {
    if (exportBtn) exportBtn.disabled = false;
  }
}

async function openLinkPicker(resultId, cellEl) {
  const result = labResults.find(r => r.id === resultId);
  if (!result) return;
  cellEl.innerHTML = '<span class="fert-muted">Iskanje vzorcev …</span>';
  const { data, error } = await supabase
    .from('delovni_nalogi_vzorci')
    .select('id, sample_no, delovni_nalogi_gerki(gerk_code, delovni_nalogi(stevilka, customers(naziv, company_name)))')
    .eq('sample_no', result.sample_no);
  if (error) { cellEl.innerHTML = `<span class="fert-error">${esc(error.message)}</span>`; return; }
  if (!data?.length) {
    cellEl.innerHTML = `<span class="fert-badge fert-badge--warn">Ni vzorca št. ${esc(result.sample_no)}</span>`;
    return;
  }
  cellEl.innerHTML = '<div class="fert-pick-list">' + data.map(v => {
    const g = v.delovni_nalogi_gerki;
    const label = `Nalog ${g?.delovni_nalogi?.stevilka ?? '?'} · ${customerName(g?.delovni_nalogi?.customers)} · GERK ${g?.gerk_code ?? '?'}`;
    return `<button type="button" class="btn btn-secondary btn-sm" data-pick-vzorec="${esc(v.id)}" data-result-id="${esc(resultId)}">${esc(label)}</button>`;
  }).join('') + '</div>';
}

async function linkLabResult(resultId, vzorecId) {
  const { error } = await supabase.from('lab_soil_result').update({ vzorec_id: vzorecId, notes: null }).eq('id', resultId);
  if (error) { alert('Povezava ni uspela: ' + error.message); return; }
  await loadLabResults();
}

// ── Uvoz: parsing ────────────────────────────────────────────
// Lab exports come in two header variants (seen across the 2024–2026 files):
// MINTASZAM/MINTAAZONO (header on row 1) or SamplePartnerCode/ClientSampleCode
// (header on row 2). Headers are matched loosely (case, accents, punctuation
// ignored) so "Össz.só" and "Össz,só" are the same column.
function normHeader(value) {
  return String(value ?? '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]/g, '');
}
const CODE_HEADERS = { mintaszam: 'hu', samplepartnercode: 'en' };
const SAMPLE_HEADERS = { mintaazono: 'hu', clientsamplecode: 'en' };
// Hungarian and English header names both occur (2026 files: "pH (KCl)/KA/
// Humusz/Össz.só" or "pH KCl/Plasticity/Humus/Soluble salts"). Columns not
// listed here (e.g. "B") are still kept in raw_values.
const VALUE_COLUMNS = {
  phkcl: 'ph_kcl', ph: 'ph_kcl',
  ka: 'ka', plasticity: 'ka',
  caco3: 'caco3_pct',
  humusz: 'humus_pct', humus: 'humus_pct', organicmatter: 'humus_pct',
  no2no3n: 'no3_no2_n', no3no2n: 'no3_no2_n',
  p2o5: 'p2o5', k2o: 'k2o', mg: 'mg', na: 'na', zn: 'zn', cu: 'cu', mn: 'mn',
  osszso: 'salts_pct', salts: 'salts_pct', solublesalts: 'salts_pct',
  so4s: 'so4_s', fe: 'fe',
};
// Lab files are named like "Proagrar d.o.o._21.10.2026.xlsx" — the date in
// the name is the analysis date (the sheet itself carries none).
function dateFromFileName(name) {
  const m = /(\d{1,2})\.(\d{1,2})\.(\d{4})/.exec(name);
  if (!m) return null;
  const [, d, mo, y] = m.map(Number);
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
  return `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}
const NO_CODE_NOTE = 'Brez laboratorijske kode (združen ali dopolnjen vzorec)';
// Database column limits (numeric(p, s)) — a value outside them would make
// the whole insert fail, so it's dropped (raw text still kept) instead.
const VALUE_LIMITS = { ph_kcl: 999, ka: 999999, caco3_pct: 99999, humus_pct: 99999, salts_pct: 99999 };

// "<25" → 25 and ">60" → 60 (what the Excel calculation effectively used),
// comma decimals → dot. Anything else non-numeric ("5,3¸1", "#VALUE!", "BB",
// notes) → null; the original text always stays in raw_values.
function parseLabNumber(value) {
  if (value == null || value === '') return null;
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  const s = String(value).trim().replace(/\s+/g, '').replace(',', '.').replace(/^(<=?|>=?|≤|≥)/, '');
  return /^-?\d+(\.\d+)?$/.test(s) ? Number(s) : null;
}

function cellText(cell) {
  if (!cell) return null;
  if (cell.t === 'e') return cell.w || '#ERR';
  if (cell.t === 'z') return null;
  return cell.v;
}

function parseWorkbook(workbook) {
  for (const sheetName of workbook.SheetNames) {
    const ws = workbook.Sheets[sheetName];
    if (!ws['!ref']) continue;
    const range = XLSX.utils.decode_range(ws['!ref']);
    // find the header row within the first 10 rows
    for (let r = range.s.r; r <= Math.min(range.e.r, range.s.r + 9); r++) {
      const headers = [];
      let codeCol = -1, sampleCol = -1, format = null;
      for (let c = range.s.c; c <= range.e.c; c++) {
        const text = cellText(ws[XLSX.utils.encode_cell({ r, c })]);
        const key = normHeader(text);
        headers[c] = text == null ? null : String(text).trim();
        if (key in CODE_HEADERS) { codeCol = c; format = CODE_HEADERS[key]; }
        if (key in SAMPLE_HEADERS) { sampleCol = c; format = format || SAMPLE_HEADERS[key]; }
      }
      if (sampleCol < 0) continue;

      const rows = [];
      const unreadable = [];
      for (let rr = r + 1; rr <= range.e.r; rr++) {
        const sampleRaw = cellText(ws[XLSX.utils.encode_cell({ r: rr, c: sampleCol })]);
        if (sampleRaw == null || String(sampleRaw).trim() === '') continue;
        const row = { sample_no: String(sampleRaw).trim(), lab_sample_code: null, raw_values: {} };
        if (codeCol >= 0) {
          const code = cellText(ws[XLSX.utils.encode_cell({ r: rr, c: codeCol })]);
          row.lab_sample_code = code == null || String(code).trim() === '' ? null : String(code).trim();
        }
        for (let c = range.s.c; c <= range.e.c; c++) {
          const header = headers[c];
          if (!header) continue;
          const raw = cellText(ws[XLSX.utils.encode_cell({ r: rr, c })]);
          if (raw == null || raw === '') continue;
          row.raw_values[header] = String(raw);
          const column = VALUE_COLUMNS[normHeader(header)];
          if (!column) continue;
          let num = parseLabNumber(raw);
          if (num != null && VALUE_LIMITS[column] != null && Math.abs(num) > VALUE_LIMITS[column]) num = null;
          if (num == null) unreadable.push(String(raw));
          row[column] = num;
        }
        rows.push(row);
      }
      return { sheetName, format, rows, unreadable };
    }
  }
  return null;
}

async function sha256Hex(buffer) {
  const hash = await crypto.subtle.digest('SHA-256', buffer);
  return [...new Uint8Array(hash)].map(b => b.toString(16).padStart(2, '0')).join('');
}

function chunk(list, size) {
  const out = [];
  for (let i = 0; i < list.length; i += size) out.push(list.slice(i, i + size));
  return out;
}

// ── Uvoz: preview ────────────────────────────────────────────
// "proagrar 2026" → every word must appear in the file name (any order, any case)
function nameFilterWords() {
  return els.importNameFilter.value.trim().toLowerCase().split(/\s+/).filter(Boolean);
}

async function handleFiles(fileList) {
  const excel = [...fileList].filter(f => /\.xlsx?$/i.test(f.name) && !f.name.startsWith('~$')); // ~$ = Excel lock files in a picked folder
  const words = nameFilterWords();
  const files = excel.filter(f => words.every(w => f.name.toLowerCase().includes(w)));
  const filteredOut = excel.length - files.length;
  if (!files.length) {
    els.importPreview.innerHTML = `<div class="fert-notice fert-notice--warn">${excel.length
      ? `Nobena od ${excel.length} Excel datotek nima v imenu „${esc(words.join(' '))}“ — spremeni filter imena in izberi znova.`
      : 'V izbiri ni Excel datotek (.xlsx).'}</div>`;
    return;
  }
  els.importPreview.innerHTML = `<div class="fert-notice fert-notice--info">Branje ${files.length} ${files.length === 1 ? 'datoteke' : 'datotek'} …</div>`;
  try {
    await loadSheetJs();
  } catch (err) {
    els.importPreview.innerHTML = `<div class="fert-notice fert-notice--warn">Knjižnice za branje Excela ni bilo mogoče naložiti (${esc(err.message)}). Preveri povezavo in poskusi znova.</div>`;
    return;
  }

  const parsed = [];
  for (const file of files) {
    const entry = { name: file.name, status: 'ok', rows: [], unreadable: [], analysisDate: dateFromFileName(file.name) };
    try {
      const buffer = await file.arrayBuffer();
      entry.hash = await sha256Hex(buffer);
      const result = parseWorkbook(XLSX.read(buffer, { type: 'array' }));
      if (!result) entry.status = 'no-header';
      else Object.assign(entry, result);
    } catch (err) {
      entry.status = 'error';
      entry.error = err.message;
    }
    parsed.push(entry);
  }

  // same file picked twice in one go → keep the first
  const seenHashes = new Set();
  for (const entry of parsed) {
    if (!entry.hash) continue;
    if (seenHashes.has(entry.hash)) entry.status = 'dup-in-batch';
    seenHashes.add(entry.hash);
  }

  // already-imported files
  const hashes = parsed.filter(e => e.status === 'ok').map(e => e.hash);
  const importedByHash = new Map();
  for (const part of chunk(hashes, 100)) {
    const { data, error } = await supabase.from('lab_import_file').select('file_hash, imported_at').in('file_hash', part);
    if (error) return showImportError(error);
    for (const row of data ?? []) importedByHash.set(row.file_hash, row.imported_at);
  }
  for (const entry of parsed) {
    if (entry.status === 'ok' && importedByHash.has(entry.hash)) { entry.status = 'already'; entry.importedAt = importedByHash.get(entry.hash); }
  }

  const live = parsed.filter(e => e.status === 'ok');
  const allRows = live.flatMap(e => e.rows);

  // lab codes that already exist (re-sent result in a different file) or
  // repeat within this batch → skipped, the first one wins
  const codes = [...new Set(allRows.map(r => r.lab_sample_code).filter(Boolean))];
  const existingCodes = new Set();
  for (const part of chunk(codes, 150)) {
    const { data, error } = await supabase.from('lab_soil_result').select('lab_sample_code').in('lab_sample_code', part);
    if (error) return showImportError(error);
    for (const row of data ?? []) existingCodes.add(row.lab_sample_code);
  }

  // match sample numbers to samples on work orders — link only when exactly one
  const sampleNos = [...new Set(allRows.map(r => r.sample_no))];
  const vzorciBySample = new Map();
  for (const part of chunk(sampleNos, 150)) {
    const { data, error } = await supabase.from('delovni_nalogi_vzorci').select('id, sample_no').in('sample_no', part);
    if (error) return showImportError(error);
    for (const v of data ?? []) {
      if (!vzorciBySample.has(v.sample_no)) vzorciBySample.set(v.sample_no, []);
      vzorciBySample.get(v.sample_no).push(v.id);
    }
  }

  const batchCodes = new Set();
  for (const entry of live) {
    entry.insertRows = [];
    entry.matched = 0; entry.multiple = 0; entry.unmatched = 0; entry.skippedExisting = 0;
    for (const row of entry.rows) {
      if (row.lab_sample_code && (existingCodes.has(row.lab_sample_code) || batchCodes.has(row.lab_sample_code))) { entry.skippedExisting++; continue; }
      if (row.lab_sample_code) batchCodes.add(row.lab_sample_code);
      const notes = [];
      if (!row.lab_sample_code) { notes.push(NO_CODE_NOTE); entry.noCode = (entry.noCode ?? 0) + 1; }
      const candidates = vzorciBySample.get(row.sample_no) ?? [];
      if (candidates.length === 1) { row.vzorec_id = candidates[0]; entry.matched++; }
      else if (candidates.length > 1) { row.vzorec_id = null; notes.push(`Več vzorcev s to številko (${candidates.length}) — poveži ročno`); entry.multiple++; }
      else { row.vzorec_id = null; entry.unmatched++; }
      row.notes = notes.length ? notes.join('; ') : null;
      row.analysis_date = entry.analysisDate;
      entry.insertRows.push(row);
    }
  }

  pendingImport = { files: parsed, filteredOut, filterWords: words };
  renderImportPreview();
}

function showImportError(error) {
  els.importPreview.innerHTML = `<div class="fert-notice fert-notice--warn">Napaka: ${esc(error.message)}</div>`;
}

function renderImportPreview() {
  const { files, filteredOut, filterWords } = pendingImport;
  const toInsert = files.reduce((sum, f) => sum + (f.insertRows?.length ?? 0), 0);
  const unreadable = files.flatMap(f => (f.status === 'ok' ? f.unreadable : []));
  const examples = [...new Set(unreadable)].slice(0, 4).map(v => `„${esc(v)}“`).join(', ');

  const fileRow = f => {
    const meta = [];
    let icon = '✓', cls = 'ok', detail = '';
    if (f.status === 'ok') {
      meta.push(`Glava: ${f.format === 'en' ? 'SamplePartnerCode / ClientSampleCode' : 'MINTASZAM / MINTAAZONO'} · ${f.rows.length} vrstic`);
      meta.push(f.analysisDate ? `datum analize ${fmtDate(f.analysisDate)}` : 'datuma v imenu ni');
      detail = `<span class="fert-count fert-count--ok">${f.matched} povezanih</span>`
        + (f.unmatched ? `<span class="fert-count fert-count--warn">${f.unmatched} nepovezanih</span>` : '')
        + (f.multiple ? `<span class="fert-count fert-count--warn">${f.multiple} z več zadetki</span>` : '')
        + (f.noCode ? `<span class="fert-count">${f.noCode} brez lab. kode</span>` : '')
        + (f.skippedExisting ? `<span class="fert-count">${f.skippedExisting} že obstaja</span>` : '');
    } else {
      icon = '–'; cls = 'skip';
      meta.push({
        'already': `Že uvoženo ${fmtDate(f.importedAt)} — preskočeno`,
        'dup-in-batch': 'Ista datoteka je izbrana dvakrat — preskočeno',
        'no-header': 'Ni stolpca MINTAAZONO / ClientSampleCode — to ni izvoz laboratorija, preskočeno',
        'error': `Datoteke ni bilo mogoče prebrati (${esc(f.error)})`,
      }[f.status]);
    }
    return `<div class="fert-file fert-file--${cls}">
      <span class="fert-file-icon" aria-hidden="true">${icon}</span>
      <div class="fert-file-main"><span class="fert-strong">${esc(f.name)}</span><span class="fert-hint">${esc(meta.join(' · '))}</span></div>
      <div class="fert-file-counts">${detail}</div>
    </div>`;
  };

  els.importPreview.innerHTML = `
    <section class="fert-card">
      <h3 class="fert-card-title">Predogled · ${files.length} ${files.length === 1 ? 'datoteka' : 'datotek'}</h3>
      ${filteredOut ? `<p class="fert-hint">${filteredOut} drugih Excel datotek preskočenih — ime ne vsebuje „${esc(filterWords.join(' '))}“.</p>` : ''}
      ${files.map(fileRow).join('')}
      ${unreadable.length ? `<div class="fert-notice fert-notice--warn"><strong>${unreadable.length} ${unreadable.length === 1 ? 'vrednosti' : 'vrednosti'} ni bilo mogoče prebrati</strong> (npr. ${examples}) — shranjene bodo kot prazne, originalno besedilo ostane zapisano.</div>` : ''}
      <div class="fert-actions">
        <button type="button" class="btn btn-secondary" id="fertImportCancel">Prekliči</button>
        <button type="button" class="btn btn-primary" id="fertImportConfirm" ${toInsert ? '' : 'disabled'}>Uvozi ${toInsert} ${toInsert === 1 ? 'rezultat' : 'rezultatov'}</button>
      </div>
    </section>`;
  document.getElementById('fertImportCancel').addEventListener('click', resetImport);
  document.getElementById('fertImportConfirm').addEventListener('click', confirmImport);
}

async function confirmImport() {
  const confirmBtn = document.getElementById('fertImportConfirm');
  confirmBtn.disabled = true;
  confirmBtn.textContent = 'Uvažanje …';
  const { data: { user } } = await supabase.auth.getUser();
  let inserted = 0;
  const failures = [];

  for (const f of pendingImport.files) {
    if (f.status !== 'ok' || !f.insertRows.length) continue;
    const { data: fileRow, error: fileError } = await supabase
      .from('lab_import_file')
      .insert({ file_name: f.name, file_hash: f.hash, header_format: f.format, row_count: f.insertRows.length, imported_by: user?.id ?? null })
      .select('id')
      .single();
    if (fileError) { failures.push(`${f.name}: ${fileError.message}`); continue; }
    let fileFailed = false;
    for (const part of chunk(f.insertRows, 500)) {
      const { error } = await supabase.from('lab_soil_result').insert(part.map(row => ({ ...row, import_file_id: fileRow.id })));
      if (error) { failures.push(`${f.name}: ${error.message}`); fileFailed = true; break; }
      inserted += part.length;
    }
    // a half-imported file must not block a retry — the file row's cascade removes its results too
    if (fileFailed) await supabase.from('lab_import_file').delete().eq('id', fileRow.id);
  }

  resetImport();
  labFlash = inserted ? `Uvoženih ${inserted} rezultatov.` : '';
  labLoaded = false;
  showView('lab');
  if (failures.length) alert('Uvoz ni v celoti uspel:\n' + failures.join('\n'));
}

function resetImport() {
  pendingImport = null;
  els.importPreview.innerHTML = '';
  els.importFiles.value = '';
  els.importFolder.value = '';
}

els.importOpenBtn.addEventListener('click', () => { resetImport(); showView('import'); });
els.importBackBtn.addEventListener('click', () => { resetImport(); showView('lab'); });
els.importFiles.addEventListener('change', () => handleFiles(els.importFiles.files));
els.importFolder.addEventListener('change', () => handleFiles(els.importFolder.files));
els.dropzone.addEventListener('dragover', event => { event.preventDefault(); els.dropzone.classList.add('fert-dropzone--over'); });
els.dropzone.addEventListener('dragleave', () => els.dropzone.classList.remove('fert-dropzone--over'));
els.dropzone.addEventListener('drop', event => {
  event.preventDefault();
  els.dropzone.classList.remove('fert-dropzone--over');
  handleFiles(event.dataTransfer.files);
});

// ── Nastavitve: the defaults new plans start from — editable ──
// Matej, 2026-10-30: editable (the whole tab is admin-only, RLS too), and
// nothing is written before the admin has seen the list of changes and
// confirmed it. Saved plans keep their own copies (fert_plan_parameters …),
// so a change here only reaches plans created afterwards.
// The working copy (draft) holds what the inputs show; on "Shrani" it is
// diffed against what was loaded (orig) into a change list + DB operations.
const SET_NUM = 'num', SET_TEXT = 'text', SET_BOOL = 'bool', SET_SELECT = 'select';
const SET_NUTRIENTS = [['P2O5', 'P₂O₅'], ['K2O', 'K₂O'], ['LIME', 'apno']];
const SET_ROW_TABLES = {
  fertilizers: { table: 'fert_fertilizer', section: 'Mineralna gnojila', addLabel: 'gnojilo', newLabel: 'Novo gnojilo', fields: [
    { key: 'name', label: 'Ime', type: SET_TEXT, required: true },
    { key: 'nutrient', label: 'Hranilo', type: SET_SELECT, options: SET_NUTRIENTS },
    { key: 'content', label: 'Vsebnost', type: SET_NUM, required: true },
    { key: 'is_organic_approved', label: 'EKO', type: SET_BOOL },
    { key: 'is_active', label: 'Aktivno', type: SET_BOOL }],
    blank: () => ({ name: '', nutrient: 'P2O5', content: '', is_organic_approved: false, is_active: true }) },
  organics: { table: 'fert_organic_fertilizer', section: 'Organska gnojila', addLabel: 'organsko gnojilo', newLabel: 'Novo organsko gnojilo', fields: [
    { key: 'name', label: 'Ime', type: SET_TEXT, required: true },
    { key: 'unit', label: 'Enota', type: SET_SELECT, options: [['m3/ha', 'm3/ha'], ['t/ha', 't/ha']] },
    { key: 'p2o5_per_unit', label: 'P₂O₅/enoto', type: SET_NUM, required: true },
    { key: 'k2o_per_unit', label: 'K₂O/enoto', type: SET_NUM, required: true },
    { key: 'is_active', label: 'Aktivno', type: SET_BOOL }],
    blank: () => ({ name: '', unit: 'm3/ha', p2o5_per_unit: '', k2o_per_unit: '', is_active: true }) },
  crops: { table: 'fert_crop', section: 'Kulture', addLabel: 'kulturo', newLabel: 'Nova kultura', fields: [
    { key: 'code', label: 'Št.', type: SET_NUM, required: true },
    { key: 'name', label: 'Kultura', type: SET_TEXT, required: true },
    { key: 'p2o5_per_t', label: 'P₂O₅/t', type: SET_NUM },
    { key: 'k2o_per_t', label: 'K₂O/t', type: SET_NUM },
    { key: 'p2o5_per_t_straw_removed', label: 'P₂O₅/t brez slame', type: SET_NUM },
    { key: 'k2o_per_t_straw_removed', label: 'K₂O/t brez slame', type: SET_NUM },
    { key: 'default_yield_t_per_ha', label: 'Pridelek t/ha', type: SET_NUM },
    { key: 'is_active', label: 'Aktivna', type: SET_BOOL }],
    blank: () => ({ code: '', name: '', p2o5_per_t: '', k2o_per_t: '', p2o5_per_t_straw_removed: '', k2o_per_t_straw_removed: '', default_yield_t_per_ha: '', is_active: true }) },
};
const SET_DEFAULT_FERTS = [
  { key: 'default_p_fertilizer_id', label: 'Privzeto fosforno gnojilo', nutrient: 'P2O5' },
  { key: 'default_k_fertilizer_id', label: 'Privzeto kalijevo gnojilo', nutrient: 'K2O' },
  { key: 'default_lime_fertilizer_id', label: 'Privzeto apno', nutrient: 'LIME' },
];
// the scalar settings = the wizard's parameter groups without the per-crop ones
const settingsParamGroups = () => PARAM_GROUPS.filter(g => g.fields.every(f => !f.src));

let setState = null; // { orig, draft, editing, review, notice, cropQuery }
const jsonClone = x => JSON.parse(JSON.stringify(x));

async function loadSettings() {
  els.settingsBody.innerHTML = '<p class="fert-hint">Nalaganje …</p>';
  const [settings, fertilizers, organics, lime, factors, crops] = await Promise.all([
    supabase.from('fert_settings').select('*').eq('is_active', true).maybeSingle(),
    supabase.from('fert_fertilizer').select('*').order('nutrient').order('name'),
    supabase.from('fert_organic_fertilizer').select('*').order('name'),
    supabase.from('fert_lime_ph').select('*').order('ph_from', { nullsFirst: true }),
    supabase.from('fert_map_factor').select('*').order('nutrient', { ascending: false }).order('class_from'),
    supabase.from('fert_crop').select('*').order('code'),
  ]);
  const failed = [settings, fertilizers, organics, lime, factors, crops].find(r => r.error);
  if (failed) { els.settingsBody.innerHTML = `<p class="fert-error">Napaka pri nalaganju: ${esc(failed.error.message)}</p>`; return; }
  if (!settings.data) { els.settingsBody.innerHTML = '<p class="fert-error">Ni aktivnih nastavitev (fert_settings).</p>'; return; }
  const orig = { settings: settings.data, fertilizers: fertilizers.data, organics: organics.data, lime: lime.data, factors: factors.data, crops: crops.data };
  setState = { orig, draft: jsonClone(orig), editing: false, review: null, notice: setState?.notice ?? null, cropQuery: '' };
  settingsLoaded = true;
  renderSettings();
}

// ── comparing / formatting draft values ──
function setSame(type, a, b) {
  if (type === SET_NUM) return sameNum(parseNum(a), parseNum(b));
  if (type === SET_BOOL) return !!a === !!b;
  return String(a ?? '').trim() === String(b ?? '').trim();
}
function setParse(type, v) {
  if (type === SET_NUM) return parseNum(v);
  if (type === SET_BOOL) return !!v;
  const s = String(v ?? '').trim();
  return s === '' ? null : s;
}
function setShow(field, v) {
  if (field.type === SET_BOOL) return v ? 'da' : 'ne';
  if (field.type === SET_SELECT) return field.options?.find(o => o[0] === v)?.[1] ?? (v || '—');
  const s = field.type === SET_NUM ? fmtInput(v) : String(v ?? '').trim();
  return s === '' ? '—' : s;
}
const limeRangeLabel = r => r.ph_from == null ? `≤ ${fmtInput(r.ph_to)}` : r.ph_to == null ? `≥ ${fmtInput(r.ph_from)}` : sameNum(r.ph_from, r.ph_to) ? fmtInput(r.ph_from) : `${fmtInput(r.ph_from)}–${fmtInput(r.ph_to)}`;
const factorRangeLabel = r => r.class_to == null ? `${r.class_from}+` : `${r.class_from}–${r.class_to}`;
const fertNameById = id => setState.draft.fertilizers.find(f => f.id === id)?.name ?? '—';

// every difference between draft and orig: { changes: [{ section, text }], ops: [{ table, id, values, what }] }
function settingsChanges() {
  const { orig, draft } = setState;
  const changes = [], ops = [];
  // scalar settings + default fertilizers → one update
  const patch = {};
  for (const g of settingsParamGroups()) for (const f of g.fields) {
    if (setSame(SET_NUM, draft.settings[f.key], orig.settings[f.key])) continue;
    patch[f.key] = parseNum(draft.settings[f.key]);
    changes.push({ section: 'Osnovni parametri', text: `${g.title} · ${f.label}: ${fmtInput(orig.settings[f.key])} → ${fmtInput(draft.settings[f.key]) || '—'}` });
  }
  for (const d of SET_DEFAULT_FERTS) {
    if ((draft.settings[d.key] ?? null) === (orig.settings[d.key] ?? null)) continue;
    patch[d.key] = draft.settings[d.key] || null;
    changes.push({ section: 'Osnovni parametri', text: `${d.label}: ${fertNameById(orig.settings[d.key])} → ${fertNameById(draft.settings[d.key])}` });
  }
  if (Object.keys(patch).length) ops.push({ table: 'fert_settings', id: orig.settings.id, values: patch, what: 'osnovni parametri' });
  // row tables: edits of existing rows + new rows
  for (const [name, spec] of Object.entries(SET_ROW_TABLES)) {
    for (const row of draft[name]) {
      const title = String(row.name ?? '').trim() || '(brez imena)';
      if (!row.id) {
        const values = Object.fromEntries(spec.fields.map(f => [f.key, setParse(f.type, row[f.key])]));
        ops.push({ table: spec.table, id: null, values, what: `novo: ${title}` });
        const details = spec.fields.filter(f => !['name', 'is_active'].includes(f.key) && values[f.key] != null && values[f.key] !== false)
          .map(f => `${f.label} ${setShow(f, row[f.key])}`).join(', ');
        changes.push({ section: spec.section, text: `${spec.newLabel}: ${title}${details ? ` (${details})` : ''}` });
        continue;
      }
      const before = orig[name].find(r => r.id === row.id);
      const values = {};
      for (const f of spec.fields) {
        if (setSame(f.type, row[f.key], before[f.key])) continue;
        values[f.key] = setParse(f.type, row[f.key]);
        changes.push({ section: spec.section, text: `${before.name}: ${f.label} ${setShow(f, before[f.key])} → ${setShow(f, row[f.key])}` });
      }
      if (Object.keys(values).length) ops.push({ table: spec.table, id: row.id, values, what: before.name });
    }
  }
  // lime table + map factors: values only, the ranges stay
  for (const row of draft.lime) {
    const before = orig.lime.find(r => r.id === row.id);
    if (setSame(SET_NUM, row.kg_per_ha, before.kg_per_ha)) continue;
    ops.push({ table: 'fert_lime_ph', id: row.id, values: { kg_per_ha: parseNum(row.kg_per_ha) }, what: `apnenje pH ${limeRangeLabel(row)}` });
    changes.push({ section: 'Apnenje po pH', text: `pH ${limeRangeLabel(row)}: ${fmtInput(before.kg_per_ha)} → ${fmtInput(row.kg_per_ha) || '—'} kg/ha` });
  }
  for (const row of draft.factors) {
    const before = orig.factors.find(r => r.id === row.id);
    if (setSame(SET_NUM, row.factor, before.factor)) continue;
    const label = `${SET_NUTRIENTS.find(n => n[0] === row.nutrient)?.[1] ?? row.nutrient} razred ${factorRangeLabel(row)}`;
    ops.push({ table: 'fert_map_factor', id: row.id, values: { factor: parseNum(row.factor) }, what: `faktor ${label}` });
    changes.push({ section: 'Faktorji karte', text: `${label}: ${fmtInput(before.factor)} → ${fmtInput(row.factor) || '—'}` });
  }
  return { changes, ops };
}

// what must hold before anything can be saved (the DB checks some of it too)
function settingsProblems() {
  const { draft } = setState;
  const out = [];
  const s = draft.settings;
  for (const g of settingsParamGroups()) for (const f of g.fields) if (parseNum(s[f.key]) == null) out.push(`Osnovni parametri: vpiši ${g.title} · ${f.label}.`);
  const n = k => parseNum(s[k]);
  if (n('p_low_max') != null && n('p_optimal_max') != null && n('p_high_max') != null && !(n('p_low_max') < n('p_optimal_max') && n('p_optimal_max') < n('p_high_max')))
    out.push('Meje P₂O₅ morajo naraščati: nizko < optimalno < visoko.');
  if (n('k_low_max') != null && n('k_optimal_max') != null && n('k_high_max') != null && !(n('k_low_max') < n('k_optimal_max') && n('k_optimal_max') < n('k_high_max')))
    out.push('Meje K₂O morajo naraščati: nizko < optimalno < visoko.');
  if (n('correction_rate') != null && !(n('correction_rate') > 0 && n('correction_rate') <= 1)) out.push('Letna melioracija je delež med 0 in 1 (0,1 = 10 %).');
  for (const k of ['reduced_factor', 'soil_factor', 'target_p2o5', 'target_k2o']) if (n(k) != null && !(n(k) > 0)) out.push('Ciljne vrednosti in faktorji morajo biti večji od 0.');
  for (const d of SET_DEFAULT_FERTS) {
    const f = draft.fertilizers.find(x => x.id === s[d.key]);
    if (f && (!f.is_active || f.nutrient !== d.nutrient)) out.push(`${d.label} (${f.name}) mora biti aktivno in imeti hranilo ${SET_NUTRIENTS.find(x => x[0] === d.nutrient)[1]}.`);
  }
  for (const [name, spec] of Object.entries(SET_ROW_TABLES)) {
    const seen = new Map();
    draft[name].forEach((row, i) => {
      const who = String(row.name ?? '').trim() || `vrstica ${i + 1}`;
      for (const f of spec.fields) {
        if (f.required && setParse(f.type, row[f.key]) == null) out.push(`${spec.section} · ${who}: vpiši ${f.label}.`);
        if (f.type === SET_NUM && String(row[f.key] ?? '').trim() !== '' && parseNum(row[f.key]) == null) out.push(`${spec.section} · ${who}: ${f.label} ni število.`);
        if (f.type === SET_NUM && parseNum(row[f.key]) != null && parseNum(row[f.key]) < 0) out.push(`${spec.section} · ${who}: ${f.label} ne sme biti negativno.`);
      }
      const key = String(row.name ?? '').trim().toLowerCase();
      if (key) { if (seen.has(key)) out.push(`${spec.section}: ime „${row.name}“ je uporabljeno dvakrat.`); seen.set(key, true); }
    });
  }
  for (const f of draft.fertilizers) {
    const c = parseNum(f.content);
    if (c != null && !(c > 0 && c <= 1)) out.push(`Mineralna gnojila · ${f.name || 'novo'}: vsebnost vpiši kot delež med 0 in 1 (0,26 = 26 %).`);
  }
  const codes = new Map();
  for (const c of draft.crops) {
    const code = parseNum(c.code);
    if (code == null) continue;
    if (!Number.isInteger(code)) out.push(`Kulture · ${c.name || 'nova'}: številka mora biti celo število.`);
    if (codes.has(code)) out.push(`Kulture: številka ${code} je uporabljena dvakrat (${codes.get(code)}, ${c.name}).`);
    codes.set(code, c.name);
  }
  for (const r of draft.lime) if (parseNum(r.kg_per_ha) == null || parseNum(r.kg_per_ha) < 0) out.push(`Apnenje pH ${limeRangeLabel(r)}: vpiši količino (0 ali več).`);
  for (const r of draft.factors) if (!(parseNum(r.factor) > 0)) out.push(`Faktor ${r.nutrient} razred ${factorRangeLabel(r)}: vpiši faktor, večji od 0.`);
  return [...new Set(out)];
}

// ── rendering ──
function renderSettings() {
  const st = setState;
  if (!st) return;
  const { orig, draft, editing } = st;
  const cls = changed => changed ? ' fert-set-changed' : '';
  const numIn = (attrs, value, changed, label, extra = '') => `<input type="text" inputmode="decimal" class="field-input fert-input fert-input--num${cls(changed)}${extra}" ${attrs} value="${esc(fmtInput(value))}" aria-label="${esc(label)}">`;
  const count = editing ? settingsChanges().changes.length : 0;

  const bar = editing
    ? `<div class="fert-set-bar fert-set-bar--editing">
        <strong>Urejanje nastavitev</strong>
        <span class="fert-badge ${count ? 'fert-badge--warn' : ''}" data-set-count>${setCountText(count)}</span>
        <span class="fert-spacer"></span>
        <button type="button" class="btn btn-secondary btn-sm" data-set-action="cancel">Prekliči</button>
        <button type="button" class="btn btn-primary btn-sm" data-set-action="review" ${count ? '' : 'disabled'}>Shrani spremembe …</button>
      </div>`
    : `<div class="fert-set-bar">
        <p class="fert-hint">Privzete vrednosti, s katerimi se začne vsak nov izračun gnojila. Shranjeni izračuni obdržijo vrednosti, s katerimi so bili izračunani.</p>
        <span class="fert-spacer"></span>
        <button type="button" class="btn btn-primary btn-sm" data-set-action="edit">Uredi nastavitve</button>
      </div>`;
  const notice = st.notice ? `<div class="fert-notice fert-notice--${st.notice.kind}">${esc(st.notice.text)}</div>` : '';
  const review = st.review ? renderSettingsReview(st.review) : '';

  // osnovni parametri — same groups/labels as the wizard's step 4
  const paramGroups = settingsParamGroups().map(g => `<div class="fert-param-group"><h4 class="fert-group-title">${g.title}</h4><div class="fert-form-grid">
      ${g.fields.map(f => `<label class="fert-field"><span class="field-label" title="${esc(f.label)}">${f.label}</span>
        ${numIn(`data-set="settings" data-key="${f.key}"`, draft.settings[f.key], !setSame(SET_NUM, draft.settings[f.key], orig.settings[f.key]), f.label)}
        ${f.hint ? `<span class="fert-hint">${esc(f.hint)}</span>` : ''}</label>`).join('')}</div></div>`).join('');
  const defaultFerts = `<div class="fert-param-group"><h4 class="fert-group-title">Privzeta gnojila za nov načrt</h4><div class="fert-form-grid">
      ${SET_DEFAULT_FERTS.map(d => `<label class="fert-field"><span class="field-label">${d.label.replace('Privzeto ', '')}</span>
        <select class="field-input fert-input${cls((draft.settings[d.key] ?? null) !== (orig.settings[d.key] ?? null))}" data-set="settings" data-key="${d.key}" data-type="select">
          ${draft.fertilizers.filter(f => f.id && f.nutrient === d.nutrient && (f.is_active || f.id === draft.settings[d.key]))
            .map(f => `<option value="${esc(f.id)}" ${f.id === draft.settings[d.key] ? 'selected' : ''}>${esc(f.name)}</option>`).join('')}
        </select></label>`).join('')}</div></div>`;

  const rowTable = (name, { search = false } = {}) => {
    const spec = SET_ROW_TABLES[name];
    const q = foldText(st.cropQuery ?? '').trim();
    const rows = draft[name].map((row, i) => {
      const before = row.id ? orig[name].find(r => r.id === row.id) : null;
      const hidden = search && q && !foldText(`${row.code ?? ''} ${row.name ?? ''}`).includes(q) && row.id;
      const cells = spec.fields.map(f => {
        const changed = !before || !setSame(f.type, row[f.key], before[f.key]);
        const attrs = `data-set="${name}" data-row="${i}" data-key="${f.key}" data-type="${f.type}"`;
        if (f.type === SET_BOOL) return `<td class="fert-center"><input type="checkbox" ${attrs} ${row[f.key] ? 'checked' : ''} class="${cls(changed && !!before)}" aria-label="${esc(f.label)}"></td>`;
        if (f.type === SET_SELECT) return `<td><select class="field-input fert-input fert-input--sm${cls(changed && !!before)}" ${attrs} aria-label="${esc(f.label)}">
            ${f.options.map(([v, l]) => `<option value="${esc(v)}" ${v === row[f.key] ? 'selected' : ''}>${esc(l)}</option>`).join('')}</select></td>`;
        if (f.type === SET_TEXT) return `<td><input type="text" class="field-input fert-input fert-input--sm fert-input--text${cls(changed && !!before)}" ${attrs} value="${esc(row[f.key] ?? '')}" aria-label="${esc(f.label)}"></td>`;
        return `<td class="fert-num">${numIn(attrs, row[f.key], changed && !!before, f.label, ` fert-input--sm${f.key === 'code' ? ' fert-input--code' : ''}`)}</td>`;
      }).join('');
      const isDefault = name === 'fertilizers' && row.id && SET_DEFAULT_FERTS.some(d => draft.settings[d.key] === row.id);
      const tail = !row.id ? `<button type="button" class="btn btn-secondary btn-sm" data-set-remove="${name}" data-row="${i}" aria-label="Odstrani novo vrstico">✕</button>`
        : isDefault ? '<span class="fert-badge fert-badge--mini">privzeto</span>' : '';
      return `<tr class="${row.id ? '' : 'fert-set-new'}" ${hidden ? 'hidden' : ''}>${cells}<td>${tail}</td></tr>`;
    }).join('');
    const head = spec.fields.map(f => `<th class="${f.type === SET_NUM ? 'fert-num' : f.type === SET_BOOL ? 'fert-center' : ''}">${f.label}</th>`).join('');
    return `<div class="reports-table-wrap"><table class="evidenca-table fert-table fert-set-table"><thead><tr>${head}<th></th></tr></thead><tbody>${rows}</tbody></table></div>
      ${editing ? `<div><button type="button" class="btn btn-secondary btn-sm" data-set-add="${name}">+ Dodaj ${spec.addLabel}</button></div>` : ''}`;
  };

  const limeTiles = draft.lime.map((r, i) => {
    const before = orig.lime.find(x => x.id === r.id);
    return `<label class="fert-tile fert-tile--input"><span class="fert-muted">pH ${esc(limeRangeLabel(r))}</span>
      ${numIn(`data-set="lime" data-row="${i}" data-key="kg_per_ha" data-type="num"`, r.kg_per_ha, !setSame(SET_NUM, r.kg_per_ha, before.kg_per_ha), `kg/ha pri pH ${limeRangeLabel(r)}`)}</label>`;
  }).join('');
  const factorTiles = nutrient => draft.factors.map((r, i) => {
    if (r.nutrient !== nutrient) return '';
    const before = orig.factors.find(x => x.id === r.id);
    return `<label class="fert-tile fert-tile--input"><span class="fert-muted">${esc(factorRangeLabel(r))}</span>
      ${numIn(`data-set="factors" data-row="${i}" data-key="factor" data-type="num"`, r.factor, !setSame(SET_NUM, r.factor, before.factor), `Faktor ${nutrient} razred ${factorRangeLabel(r)}`)}</label>`;
  }).join('');
  const limeName = fertNameById(draft.settings.default_lime_fertilizer_id);

  els.settingsBody.innerHTML = `${bar}${notice}${review}
    <fieldset class="fert-set-body" ${editing && !st.review ? '' : 'disabled'}>
      <section class="fert-card fert-set-wide"><h3 class="fert-card-title">Osnovni parametri · ${esc(orig.settings.name)}</h3><div class="fert-set-groups">${paramGroups}${defaultFerts}</div></section>
      <section class="fert-card"><h3 class="fert-card-title">Mineralna gnojila</h3>${rowTable('fertilizers')}
        <p class="fert-hint">Vsebnost je delež (0,26 = 26 %). Neaktivno gnojilo se ne ponudi v novih načrtih; obstoječi načrti ga obdržijo.</p></section>
      <section class="fert-card"><h3 class="fert-card-title">Organska gnojila (na enoto)</h3>${rowTable('organics')}
        <p class="fert-hint">kg P₂O₅ in K₂O na enoto (m³ ali t), ki se odštejejo od potrebe.</p></section>
      <section class="fert-card"><h3 class="fert-card-title">Apnenje po pH (${esc(limeName)} kg/ha)</h3><div class="fert-tiles fert-tiles--inputs">${limeTiles}</div></section>
      <section class="fert-card"><h3 class="fert-card-title">Faktorji karte (razred = mg/kg ÷ 10)</h3>
        <h4 class="fert-group-title">P₂O₅</h4><div class="fert-tiles fert-tiles--inputs">${factorTiles('P2O5')}</div>
        <h4 class="fert-group-title">K₂O</h4><div class="fert-tiles fert-tiles--inputs">${factorTiles('K2O')}</div></section>
      <section class="fert-card fert-set-wide fert-set-crops"><div class="fert-card-head"><h3 class="fert-card-title">Kulture · ${draft.crops.length}</h3>
          <input type="search" class="field-input fert-input fert-crop-search" data-set-search value="${esc(st.cropQuery ?? '')}" placeholder="Išči kulturo (ime ali številka)" aria-label="Išči kulturo"></div>
        ${rowTable('crops', { search: true })}
        <p class="fert-hint">Odvzem v kg na tono pridelka; „brez slame“ velja, ko se slama odpelje. Prazno = ni podatka (kulture ni mogoče izračunati, dokler se ne vpiše).</p></section>
    </fieldset>`;
}

function setCountText(n) {
  return n ? `${n} ${slPlural(n, 'sprememba', 'spremembi', 'spremembe', 'sprememb')}` : 'brez sprememb';
}

function renderSettingsReview({ changes, problems }) {
  if (problems.length) {
    return `<div class="fert-notice fert-notice--warn"><strong>Shranjevanje ni mogoče — popravi:</strong>
      <ul class="fert-list">${problems.slice(0, 12).map(p => `<li>${esc(p)}</li>`).join('')}${problems.length > 12 ? `<li>… in še ${problems.length - 12}</li>` : ''}</ul>
      <div class="fert-actions"><button type="button" class="btn btn-secondary btn-sm" data-set-action="back">Nazaj na urejanje</button></div></div>`;
  }
  const bySection = new Map();
  for (const c of changes) { if (!bySection.has(c.section)) bySection.set(c.section, []); bySection.get(c.section).push(c.text); }
  return `<div class="fert-card fert-set-review" role="alertdialog" aria-labelledby="fertSetReviewTitle">
    <h3 class="fert-card-title" id="fertSetReviewTitle">Potrdi spremembe nastavitev (${setCountText(changes.length)})</h3>
    ${[...bySection].map(([section, texts]) => `<div><h4 class="fert-group-title">${esc(section)}</h4><ul class="fert-list">${texts.map(t => `<li>${esc(t)}</li>`).join('')}</ul></div>`).join('')}
    <p class="fert-hint">Spremembe veljajo za nove izračune gnojila. Shranjeni izračuni in odprti osnutki obdržijo svoje vrednosti.</p>
    <div class="fert-actions">
      <button type="button" class="btn btn-secondary" data-set-action="back">Nazaj na urejanje</button>
      <span class="fert-spacer"></span>
      <button type="button" class="btn btn-success" data-set-action="save">Potrdi in shrani</button>
    </div></div>`;
}

function settingsDirty() {
  return !!(setState?.editing && settingsChanges().changes.length);
}

// ── events ──
els.settingsBody.addEventListener('click', async event => {
  if (!setState) return;
  const st = setState;
  const t = event.target;
  const action = t.closest('[data-set-action]')?.dataset.setAction;
  if (action === 'edit') { st.editing = true; st.notice = null; return renderSettings(); }
  if (action === 'cancel') {
    if (settingsDirty() && !confirm('Zavržem neshranjene spremembe nastavitev?')) return;
    Object.assign(st, { draft: jsonClone(st.orig), editing: false, review: null });
    return renderSettings();
  }
  if (action === 'review') {
    const problems = settingsProblems();
    const { changes } = settingsChanges();
    st.review = { changes, problems };
    renderSettings();
    els.settingsBody.querySelector('.fert-set-review, .fert-notice--warn')?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    return;
  }
  if (action === 'back') { st.review = null; return renderSettings(); }
  if (action === 'save') {
    // only reachable from the review panel, i.e. after the admin has seen every change
    const { changes, ops } = settingsChanges();
    t.disabled = true;
    try {
      for (const op of ops) {
        const q = op.id ? supabase.from(op.table).update(op.values).eq('id', op.id) : supabase.from(op.table).insert(op.values);
        const { error } = await q;
        if (error) throw new Error(`${op.what}: ${error.message}`);
      }
      st.notice = { kind: 'ok', text: `Nastavitve shranjene (${setCountText(changes.length)}). Veljajo za nove izračune gnojila.` };
    } catch (err) {
      // some operations may have gone through — reload so the page shows what is really stored
      st.notice = { kind: 'warn', text: `Shranjevanje ni v celoti uspelo — ${err.message}. Prikazano je trenutno stanje v bazi.` };
    }
    defaults = null; // new plans start from what was just saved
    loadDefaults().catch(() => {});
    await loadSettings();
    return;
  }
  const add = t.closest('[data-set-add]');
  if (add) {
    const name = add.dataset.setAdd;
    st.draft[name].push(SET_ROW_TABLES[name].blank());
    renderSettings();
    const inputs = els.settingsBody.querySelectorAll(`[data-set="${name}"][data-row="${st.draft[name].length - 1}"]`);
    inputs[0]?.focus();
    return;
  }
  const remove = t.closest('[data-set-remove]');
  if (remove) { st.draft[remove.dataset.setRemove].splice(Number(remove.dataset.row), 1); return renderSettings(); }
});

// typing only updates the draft + markers (keeps focus); the review re-reads everything
function onSettingsEdit(event) {
  const st = setState;
  const t = event.target;
  if (!st) return;
  if (t.matches('[data-set-search]')) {
    st.cropQuery = t.value;
    const q = foldText(t.value).trim();
    els.settingsBody.querySelectorAll('[data-set="crops"][data-key="name"]').forEach(input => {
      const row = st.draft.crops[Number(input.dataset.row)];
      input.closest('tr').hidden = !!(q && row.id && !foldText(`${row.code ?? ''} ${row.name ?? ''}`).includes(q));
    });
    return;
  }
  if (!st.editing || !t.dataset.set) return;
  const name = t.dataset.set, key = t.dataset.key;
  const value = t.type === 'checkbox' ? t.checked : t.value;
  let changed;
  if (name === 'settings') {
    st.draft.settings[key] = value;
    changed = t.dataset.type === 'select' ? (value || null) !== (st.orig.settings[key] ?? null) : !setSame(SET_NUM, value, st.orig.settings[key]);
  } else {
    const row = st.draft[name][Number(t.dataset.row)];
    row[key] = value;
    const before = row.id ? st.orig[name].find(r => r.id === row.id) : null;
    changed = !!before && !setSame(t.dataset.type, value, before[key]);
  }
  t.classList.toggle('fert-set-changed', changed);
  // a nutrient / active change alters which fertilizers the default pickers offer
  if (name === 'fertilizers' && (key === 'nutrient' || key === 'is_active') && event.type === 'change') return renderSettings();
  const n = settingsChanges().changes.length;
  const badge = els.settingsBody.querySelector('[data-set-count]');
  if (badge) { badge.textContent = setCountText(n); badge.classList.toggle('fert-badge--warn', n > 0); }
  const saveBtn = els.settingsBody.querySelector('[data-set-action="review"]');
  if (saveBtn) saveBtn.disabled = !n;
}
els.settingsBody.addEventListener('input', onSettingsEdit);
els.settingsBody.addEventListener('change', onSettingsEdit);

// ══ Načrti: plan list + step-by-step wizard ═════════════════════════════
// One plan = one field (GERK line of a sampling work order) on one date.
// Several fields of one customer can be planned in one run (a group,
// fert_plan.batch_id): they share every input, each still gets its own plan.
// The Nastavitve tables are only DEFAULTS: a new plan copies them into its
// own rows (fert_plan_parameters, fert_plan_lime_ph, fert_plan_map_factor,
// per-unit values in fert_plan_organic) and every change made in the plan
// edits only those copies (Matej, 2026-10-29). overridden_fields /
// is_overridden mark what differs from the default it came from.
// Drafts (osnutek) are editable; a confirmed plan (potrjeno) is read-only —
// "Kopiraj kot nov osnutek" makes an editable copy.

// Steps are dynamic: one "Kultura"/"Parametri" pass per distinct culture
// (wiz.groups), inserted between the shared Polje/Segmenti and the shared
// Rezultat/Zaključek. `local` below keeps the original 0..5 semantics
// (Polje=0, Segmenti=1, Kultura=2, Parametri=3, Rezultat=4, Zaključek=5) so
// the per-step functions (stepProblem, renderStepCrop, renderStepParams)
// don't need to know about the global, group-count-dependent step index.
const BASE_STEPS = ['Polje', 'Segmenti in analize'];
const TAIL_STEPS = ['Rezultat', 'Zaključek'];
const FALLBACK_GROUP_STEPS = ['Kultura in organska gnojila', 'Parametri izračuna'];
function groupStepLabel(g, local) {
  const name = g.crop_name || cropById(g.crop_id)?.name;
  const base = local === 2 ? 'Kultura in organska gnojila' : 'Parametri izračuna';
  return name ? `${base} (${name})` : base;
}
function stepLabels() {
  const groups = wiz?.groups ?? [];
  const mid = groups.length ? groups.flatMap(g => [groupStepLabel(g, 2), groupStepLabel(g, 3)]) : FALLBACK_GROUP_STEPS;
  return [...BASE_STEPS, ...mid, ...TAIL_STEPS];
}
// global step index → { local: original 0..5 step meaning, group: the
// relevant wiz.groups entry, or null for a step shared by the whole wizard }
function stepKindOf(step) {
  const groups = wiz?.groups ?? [];
  if (step === 0) return { local: 0, group: null };
  if (step === 1) return { local: 1, group: null };
  const span = Math.max(groups.length, 1) * 2;
  if (step < 2 + span) {
    const rel = step - 2;
    return { local: rel % 2 === 0 ? 2 : 3, group: groups[Math.floor(rel / 2)] ?? null };
  }
  return { local: step === 2 + span ? 4 : 5, group: null };
}
function groupStepIndex(g, local) { return 2 + (wiz.groups.indexOf(g)) * 2 + (local === 3 ? 1 : 0); }
function currentGroup() { return stepKindOf(wiz.step).group; }
// merged view for functions that read shared fields (is_followup_year,
// plan_date, batch_id, notes) alongside a group's own — safe only for
// read-only use (calculatePlan/saveFieldPlan never mutate their `plan` arg)
function effectivePlan(g) { return { ...wiz.plan, ...g }; }

// Scalar parameters, in display order. `src: 'crop'` = default comes from the crop list.
const PARAM_GROUPS = [
  { title: 'Ciljne vrednosti (mg/kg)', fields: [
    { key: 'target_p2o5', label: 'Ciljna vrednost P₂O₅' }, { key: 'target_k2o', label: 'Ciljna vrednost K₂O' }] },
  { title: 'Meje P₂O₅ (mg/kg)', fields: [
    { key: 'p_low_max', label: 'Nizko do' }, { key: 'p_optimal_max', label: 'Optimalno do' }, { key: 'p_high_max', label: 'Visoko do', hint: 'nad tem 0' }] },
  { title: 'Meje K₂O (mg/kg)', fields: [
    { key: 'k_low_max', label: 'Nizko do' }, { key: 'k_optimal_max', label: 'Optimalno do' }, { key: 'k_high_max', label: 'Visoko do', hint: 'nad tem 0' }] },
  { title: 'Faktorji', fields: [
    { key: 'reduced_factor', label: 'Nad optimalnim', hint: '× odvzem' },
    { key: 'correction_rate', label: 'Letna melioracija', hint: 'delež, 0,1 = 10 %' },
    { key: 'soil_factor', label: 'Faktor tal', hint: 'kg/ha na 1 mg/100 g' }] },
  { title: 'Naslednje leto', fields: [
    { key: 'followup_ph_step', label: 'Dvig pH na leto' }, { key: 'followup_ph_cap', label: 'Dvig pH samo pod' }] },
  { title: 'Odvzem kulture (kg na tono pridelka)', fields: [
    { key: 'crop_p2o5_per_t', label: 'P₂O₅ / t', src: 'crop' }, { key: 'crop_k2o_per_t', label: 'K₂O / t', src: 'crop' }] },
];
const SETTINGS_KEYS = PARAM_GROUPS.flatMap(g => g.fields).filter(f => !f.src).map(f => f.key);
const FERT_SLOTS = [
  { slot: 'p', nutrient: 'P2O5', label: 'Fosforno gnojilo' },
  { slot: 'k', nutrient: 'K2O', label: 'Kalijevo gnojilo' },
  { slot: 'lime', nutrient: 'LIME', label: 'Apnenje' },
];
const DEFAULTED_KEYS = [...SETTINGS_KEYS, 'crop_p2o5_per_t', 'crop_k2o_per_t', ...FERT_SLOTS.map(s => `${s.slot}_fertilizer_content`)];

let defaults = null;      // Nastavitve tables, loaded once per page
let plans = [];
// wiz.plan = what the whole selection shares regardless of culture (date,
// status, batch_id, notes). wiz.fields = one entry per field (GERK line),
// each saved as its own fert_plan row and carrying its own crop_id (picked
// on the Polje step once 2+ fields are selected — Matej, 2026-11-25: "na 2
// dodam kulturo pšenica, na preostale 4 pa ajdo") AND its own organic
// fertilizer list + report_text (Matej, 2026-11-27: organic is what was
// actually spread on THAT GERK, never shared just because fields share a
// crop). wiz.groups = one entry per distinct crop_id among wiz.fields
// (crop, yield, straw, lime, mapFactors, params, fertiliser choice) — same
// culture stays one group/one parameter-entry pass; several fields = a
// batch (batch_id) regardless of how many distinct cultures they end up
// using.
let wiz = null;           // { plan, fields, removedIds, step, maxStep, readOnly, dirty, fieldSources, notice, customerQuery, viewCustomerId }

function todayIso() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}
function parseNum(value) {
  if (value == null) return null;
  const s = String(value).trim().replace(/\s+/g, '').replace(',', '.');
  if (s === '') return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}
function fmtInput(value) {
  const n = parseNum(value);
  return n == null ? (value == null ? '' : String(value)) : String(n).replace('.', ',');
}
const kgFmt = new Intl.NumberFormat('sl-SI', { maximumFractionDigits: 1, minimumFractionDigits: 1 });
const intFmt = new Intl.NumberFormat('sl-SI', { maximumFractionDigits: 0 });
function fmtKg(value) { return value == null ? '—' : kgFmt.format(value); }
function fmtInt(value) { return value == null ? '—' : intFmt.format(value); }
function sameNum(a, b) {
  if (a == null || b == null) return a == null && b == null;
  return Math.abs(Number(a) - Number(b)) < 1e-9;
}
const sampleCollator = new Intl.Collator('sl', { numeric: true });

async function loadDefaults() {
  if (defaults) return defaults;
  const [settings, fertilizers, organics, lime, factors, crops] = await Promise.all([
    supabase.from('fert_settings').select('*').eq('is_active', true).maybeSingle(),
    supabase.from('fert_fertilizer').select('*').eq('is_active', true).order('name'),
    supabase.from('fert_organic_fertilizer').select('*').eq('is_active', true).order('name'),
    supabase.from('fert_lime_ph').select('*').order('ph_from', { nullsFirst: true }),
    supabase.from('fert_map_factor').select('*').order('nutrient', { ascending: false }).order('class_from'),
    supabase.from('fert_crop').select('*').eq('is_active', true).order('name'),
  ]);
  const failed = [settings, fertilizers, organics, lime, factors, crops].find(r => r.error);
  if (failed) throw failed.error;
  if (!settings.data) throw new Error('Ni aktivnih nastavitev (fert_settings).');
  defaults = { settings: settings.data, fertilizers: fertilizers.data, organics: organics.data, lime: lime.data, factors: factors.data, crops: crops.data };
  return defaults;
}

// ── defaults for one plan ────────────────────────────────────
function cropById(id) { return defaults.crops.find(c => c.id === id) ?? null; }
function fertById(id) { return defaults.fertilizers.find(f => f.id === id) ?? null; }
function organicById(id) { return defaults.organics.find(o => o.id === id) ?? null; }

function defaultParam(key, plan) {
  if (SETTINGS_KEYS.includes(key)) return defaults.settings[key];
  const crop = cropById(plan.crop_id);
  if (key === 'crop_p2o5_per_t') return crop ? (plan.straw_stays ? crop.p2o5_per_t : crop.p2o5_per_t_straw_removed) : null;
  if (key === 'crop_k2o_per_t') return crop ? (plan.straw_stays ? crop.k2o_per_t : crop.k2o_per_t_straw_removed) : null;
  const slot = FERT_SLOTS.find(s => key === `${s.slot}_fertilizer_content`);
  if (slot) return fertById(plan[`${slot.slot}_fertilizer_id`])?.content ?? null;
  return null;
}
// Re-derive every parameter the admin hasn't changed (after a crop / straw /
// fertilizer choice changes); changed ones stay as the admin set them.
function refreshDefaultedParams(plan) {
  for (const key of DEFAULTED_KEYS) if (!plan.overridden.has(key)) plan.params[key] = defaultParam(key, plan);
  for (const s of FERT_SLOTS) {
    const f = fertById(plan[`${s.slot}_fertilizer_id`]);
    if (f) plan.params[`${s.slot}_fertilizer_name`] = f.name;
  }
}
function defaultLime() { return defaults.lime.map(r => ({ ph_from: r.ph_from, ph_to: r.ph_to, kg_per_ha: r.kg_per_ha, is_overridden: false })); }
function defaultFactors() { return defaults.factors.map(r => ({ nutrient: r.nutrient, class_from: r.class_from, class_to: r.class_to, factor: r.factor, is_overridden: false })); }
function defaultLimeRow(row) { return defaults.lime.find(d => sameNum(d.ph_from, row.ph_from) && sameNum(d.ph_to, row.ph_to)); }
function defaultFactorRow(row) { return defaults.factors.find(d => d.nutrient === row.nutrient && sameNum(d.class_from, row.class_from) && sameNum(d.class_to, row.class_to)); }

// wiz.plan — shared by the whole batch regardless of how many cultures it ends up using
function blankSharedPlan() {
  return { status: 'osnutek', batch_id: null, plan_date: todayIso(), is_followup_year: false, notes: '', confirmed_at: null };
}

// one wiz.groups entry — everything that's specific to one culture
function blankPlanGroup(cropId) {
  const s = defaults.settings;
  const group = {
    crop_id: cropId ?? null, crop_name: cropId ? (cropById(cropId)?.name ?? null) : null, expected_yield_t_per_ha: null, straw_stays: true,
    p_fertilizer_id: s.default_p_fertilizer_id, k_fertilizer_id: s.default_k_fertilizer_id, lime_fertilizer_id: s.default_lime_fertilizer_id,
    params: { source_settings_id: s.id }, overridden: new Set(),
    lime: defaultLime(), mapFactors: defaultFactors(),
    declarationChecked: false, declarationHint: '', declarationWarning: '',
    fields: [],
  };
  refreshDefaultedParams(group);
  return group;
}

// groups wiz.fields by crop_id, reusing an existing group object (and
// whatever the admin already typed into it) when one already matches —
// only a brand-new crop_id gets a fresh blankPlanGroup()
function syncGroups() {
  const byCrop = new Map((wiz.groups ?? []).map(g => [g.crop_id ?? null, g]));
  const order = [];
  for (const f of wiz.fields) {
    const cid = f.crop_id ?? null;
    if (!order.includes(cid)) order.push(cid);
  }
  wiz.groups = order.map(cid => {
    const g = byCrop.get(cid) ?? blankPlanGroup(cid);
    g.fields = wiz.fields.filter(f => (f.crop_id ?? null) === cid);
    return g;
  });
}

// one selected field (GERK line); `id` = its fert_plan row once saved
function newField(src) {
  return {
    id: null, customer_id: src.customer_id, customer_name: src.customer_name ?? '', gerk_code: src.gerk_code,
    field_id: src.field_id ?? null, field_name: src.field_name ?? null, delovni_nalog_gerk_id: src.delovni_nalog_gerk_id,
    crop_id: src.crop_id ?? null, segments: [], segmentsStale: true,
    // organic fertilizer is a per-GERK fact (what was actually spread on
    // THIS field), never shared with other fields just because they share
    // a crop (Matej, 2026-11-27)
    organic: [], report_text: '', report_edited: false,
  };
}
// Slovenian dual/plural: 1 polje, 2 polji, 3–4 polja, 5+ polj (same for accusative)
const slPlural = (n, one, two, few, many) => { const m = n % 100; return m === 1 ? one : m === 2 ? two : m === 3 || m === 4 ? few : many; };
const nPolj = n => `${n} ${slPlural(n, 'polje', 'polji', 'polja', 'polj')}`;
const fieldTitle = f => `${f.gerk_code ?? '—'}${f.field_name && f.field_name !== f.gerk_code ? ' · ' + f.field_name : ''}`;

// ── plan list ────────────────────────────────────────────────
async function loadPlans() {
  els.planRows.innerHTML = '<tr><td colspan="9" class="fert-empty">Nalaganje …</td></tr>';
  const { data, error } = await supabase
    .from('fert_plan')
    .select('id, plan_date, status, gerk_code, field_name, crop_name, created_at, batch_id, customers(naziv, company_name), fert_plan_segment(area_ha, included)')
    .is('deleted_at', null)
    .order('plan_date', { ascending: false })
    .order('created_at', { ascending: false });
  if (error) {
    els.planRows.innerHTML = `<tr><td colspan="9" class="fert-empty fert-error">Napaka pri nalaganju: ${esc(error.message)}</td></tr>`;
    return;
  }
  for (const id of selectedPlanIds) if (!(data ?? []).some(p => p.id === id)) selectedPlanIds.delete(id);
  plans = data ?? [];
  renderPlans();
}

function renderPlans() {
  const q = els.planSearch.value.trim().toLowerCase();
  const status = els.planStatus.value;
  const rows = plans.filter(p => (!status || p.status === status)
    && (!q || [customerName(p.customers), p.gerk_code, p.field_name, p.crop_name].join(' ').toLowerCase().includes(q)));
  if (!rows.length) {
    els.planRows.innerHTML = `<tr><td colspan="9" class="fert-empty">${plans.length ? 'Ni zadetkov.' : 'Še ni načrtov — klikni + Nov načrt.'}</td></tr>`;
    updatePlanSelectAllState([]);
    return;
  }
  const groupSize = new Map();
  for (const p of plans) if (p.batch_id) groupSize.set(p.batch_id, (groupSize.get(p.batch_id) ?? 0) + 1);
  els.planRows.innerHTML = rows.map(p => {
    const n = p.batch_id ? groupSize.get(p.batch_id) ?? 1 : 1;
    const groupBadge = n > 1 ? ` <span class="fert-badge" title="Narejeno skupaj z drugimi polji — odpre se cela skupina">skupina ${n}</span>` : '';
    const segs = (p.fert_plan_segment ?? []).filter(s => s.included);
    const ha = segs.reduce((sum, s) => sum + (Number(s.area_ha) || 0), 0);
    const badge = p.status === 'potrjeno'
      ? '<span class="fert-badge fert-badge--ok">Potrjeno</span>'
      : '<span class="fert-badge fert-badge--warn">Osnutek</span>';
    return `<tr>
      <td><input type="checkbox" class="fert-plan-select-cb" data-id="${esc(p.id)}" aria-label="Izberi načrt" ${selectedPlanIds.has(p.id) ? 'checked' : ''}></td>
      <td>${esc(fmtDate(p.plan_date))}</td>
      <td class="fert-strong">${esc(customerName(p.customers))}</td>
      <td>${esc(p.gerk_code ?? '—')}${p.field_name && p.field_name !== p.gerk_code ? ` · ${esc(p.field_name)}` : ''}${groupBadge}</td>
      <td>${esc(p.crop_name ?? '—')}</td>
      <td class="fert-num">${ha ? esc(numFmt.format(roundHalfUp(ha, 2))) : '—'}</td>
      <td class="fert-num">${segs.length}</td>
      <td>${badge}</td>
      <td class="fert-row-actions">
        <button type="button" class="btn btn-secondary btn-sm" data-plan-open="${esc(p.id)}">Odpri</button>
        <button type="button" class="btn btn-secondary btn-sm fert-danger-text" data-plan-delete="${esc(p.id)}">Izbriši</button>
      </td>
    </tr>`;
  }).join('');
  updatePlanSelectAllState(rows.map(p => p.id));
}

els.planSearch.addEventListener('input', renderPlans);
els.planStatus.addEventListener('change', renderPlans);
els.planRows.addEventListener('click', async event => {
  if (event.target.closest('.fert-plan-select-cb')) return;
  const open = event.target.closest('[data-plan-open]');
  const del = event.target.closest('[data-plan-delete]');
  if (open) return openPlan(open.dataset.planOpen, { copy: false });
  if (del) {
    const p = plans.find(x => x.id === del.dataset.planDelete);
    if (!p || !confirm(`Izbrišem načrt ${customerName(p.customers)} · ${p.gerk_code} (${fmtDate(p.plan_date)})?`)) return;
    const { error } = await supabase.from('fert_plan').update({ deleted_at: new Date().toISOString() }).eq('id', p.id);
    if (error) alert('Brisanje ni uspelo: ' + error.message);
    loadPlans();
  }
});
els.planRows.addEventListener('change', event => {
  const cb = event.target.closest('.fert-plan-select-cb');
  if (!cb) return;
  if (cb.checked) selectedPlanIds.add(cb.dataset.id);
  else selectedPlanIds.delete(cb.dataset.id);
  updatePlanSelectionBar();
  updatePlanSelectAllState(planSelectableIds());
});

// ── Selection + Excel export (Matej, 2026-11-11: "izvoz se je nanašal na
// narejene načrte, iz teh je treba zgraditi excel") — select one or more
// already-made plans (any status — Osnutek or Potrjeno) and export them as
// an Excel file matching the external "Template Drinovec/Rola" layout
// exactly in structure/labels (Matej explicitly OK'd skipping the red
// cell-highlight styling — the free SheetJS build can't write cell styles —
// and OK'd leaving template columns with no real source blank).
function planSelectableIds() {
  return [...els.planRows.querySelectorAll('.fert-plan-select-cb')].map(cb => cb.dataset.id);
}
function updatePlanSelectAllState(visibleIds) {
  const cb = document.getElementById('fertPlanSelectAllCb');
  if (!cb) return;
  const checkedCount = visibleIds.filter(id => selectedPlanIds.has(id)).length;
  cb.checked = visibleIds.length > 0 && checkedCount === visibleIds.length;
  cb.indeterminate = checkedCount > 0 && checkedCount < visibleIds.length;
}
document.getElementById('fertPlanSelectAllCb')?.addEventListener('change', e => {
  const visible = planSelectableIds();
  const anySelected = visible.some(id => selectedPlanIds.has(id));
  if (anySelected) visible.forEach(id => selectedPlanIds.delete(id));
  else visible.forEach(id => selectedPlanIds.add(id));
  renderPlans();
  updatePlanSelectionBar();
});

function buildPlanSelectionBar() {
  els.planSelectionBar.setAttribute('role', 'toolbar');
  els.planSelectionBar.setAttribute('aria-label', 'Skupinska dejanja za izbrane načrte');
  els.planSelectionBar.innerHTML = `
    <span class="wlg-sel-summary"></span>
    <button type="button" class="wlg-sel-close" data-action="fert-plan-sel-close" aria-label="Prekliči izbiro" title="Prekliči izbiro">${SEL_ICON_CLOSE}</button>
    <span class="wlg-sel-sep" aria-hidden="true"></span>
    <div class="wlg-sel-actions">
      <button type="button" class="wlg-sel-action" data-action-id="fert-plan-sel-view" aria-label="Prikaži izbrane načrte skupaj" title="Prikaži izbrane načrte skupaj (en rezultat, kot Odpri)">
        ${SEL_ICON_VIEW}<span class="wlg-sel-action-label">Prikaži skupaj</span>
      </button>
      <button type="button" class="wlg-sel-action" data-action-id="fert-plan-sel-export" aria-label="Izvozi izbrane načrte v Excel" title="Izvozi izbrane načrte v Excel">
        ${SEL_ICON_DOWNLOAD}<span class="wlg-sel-action-label">Izvozi</span>
      </button>
      <button type="button" class="wlg-sel-action" data-action-id="fert-plan-sel-export-lab" aria-label="Izvozi izbrane načrte v obliki laboratorijskega poročila" title="Izvozi izbrane načrte v obliki laboratorijskega poročila">
        ${SEL_ICON_DOWNLOAD}<span class="wlg-sel-action-label">Lab results</span>
      </button>
    </div>`;
  els.planSelectionBar.querySelector('[data-action="fert-plan-sel-close"]').addEventListener('click', clearPlanSelection);
  els.planSelectionBar.querySelector('[data-action-id="fert-plan-sel-view"]').addEventListener('click', () => openPlansCombined([...selectedPlanIds]));
  els.planSelectionBar.querySelector('[data-action-id="fert-plan-sel-export"]').addEventListener('click', exportSelectedFertPlans);
  els.planSelectionBar.querySelector('[data-action-id="fert-plan-sel-export-lab"]').addEventListener('click', exportSelectedFertPlansLabResults);
}
buildPlanSelectionBar();

function updatePlanSelectionBar() {
  const n = selectedPlanIds.size;
  els.planSelectionBar.classList.toggle('wlg-selection-bar--visible', n > 0);
  if (n === 0) return;
  const summaryEl = els.planSelectionBar.querySelector('.wlg-sel-summary');
  if (summaryEl) summaryEl.textContent = `${n} ${n === 1 ? 'izbran' : 'izbranih'}`;
}
function clearPlanSelection() {
  selectedPlanIds = new Set();
  els.planRows.querySelectorAll('.fert-plan-select-cb').forEach(cb => { cb.checked = false; });
  updatePlanSelectionBar();
  updatePlanSelectAllState(planSelectableIds());
}

// Čarovnik, korak Polje: floating bar for bulk-setting the crop on every
// currently checked GERK at once (Matej, 2026-11-25) — replaces the v4.147
// inline header select. Shown once 2+ GERK-i are checked (with just one,
// the crop is still picked on the next, shared Kultura step as before).
function buildFieldSelectionBar() {
  els.fieldSelectionBar.setAttribute('role', 'toolbar');
  els.fieldSelectionBar.setAttribute('aria-label', 'Skupinska dejanja za izbrane GERK-e');
  els.fieldSelectionBar.innerHTML = `
    <span class="wlg-sel-summary"></span>
    <button type="button" class="wlg-sel-close" data-action="fert-field-sel-close" aria-label="Odznači vse" title="Odznači vse">${SEL_ICON_CLOSE}</button>
    <span class="wlg-sel-sep" aria-hidden="true"></span>
    <div class="wlg-sel-actions">
      <select id="fertFieldBulkCrop" class="field-input sled-bulk-select" aria-label="Nastavi kulturo za izbrane GERK-e">
        <option value="__placeholder__" selected disabled>Nastavi kulturo…</option>
        ${defaults.crops.map(c => `<option value="${esc(c.id)}">${esc(c.name)}</option>`).join('')}
      </select>
    </div>`;
  els.fieldSelectionBar.querySelector('[data-action="fert-field-sel-close"]').addEventListener('click', () => {
    const c = wiz.fieldSources?.customers.find(x => x.id === (wiz.fields[0]?.customer_id ?? wiz.viewCustomerId));
    for (const l of c?.lines ?? []) setLineChosen(c, l, false);
    renderWizard();
  });
  els.fieldSelectionBar.querySelector('#fertFieldBulkCrop').addEventListener('change', e => {
    const v = e.target.value;
    if (v === '__placeholder__') return;
    for (const f of wiz.fields) f.crop_id = v;
    markDirty();
    renderWizard();
  });
}
function updateFieldSelectionBar() {
  const n = wiz.fields.length;
  els.fieldSelectionBar.classList.toggle('wlg-selection-bar--visible', n > 1);
  if (n <= 1) return;
  buildFieldSelectionBar(); // rebuilt each time — crop list may have changed
  const summaryEl = els.fieldSelectionBar.querySelector('.wlg-sel-summary');
  if (summaryEl) summaryEl.textContent = `izbranih: ${nPolj(n)}`;
}

// `preset` = customer + GERK line chosen up front (from Analize tal)
async function startNewPlan(preset) {
  try { await loadDefaults(); } catch (err) { alert('Nastavitev ni bilo mogoče naložiti: ' + err.message); return; }
  wiz = { plan: blankSharedPlan(), fields: preset ? [newField(preset)] : [], groups: [], removedIds: [], step: 0, maxStep: 0, readOnly: false, dirty: !!preset,
    fieldSources: null, notice: null, customerQuery: '', viewCustomerId: preset?.customer_id ?? null };
  showView('wizard');
  renderWizard();
  await prepareStep();
  renderWizard();
}
els.newPlanBtn.addEventListener('click', () => startNewPlan(null));

const FERT_PLAN_GROUP_SELECT = '*, customers(naziv, company_name), fert_plan_parameters(*), fert_plan_lime_ph(*), fert_plan_map_factor(*), fert_plan_organic(*), fert_plan_segment(*)';

async function openPlan(id, { copy }) {
  try { await loadDefaults(); } catch (err) { alert('Nastavitev ni bilo mogoče naložiti: ' + err.message); return; }
  const { data: p, error } = await supabase.from('fert_plan').select(FERT_PLAN_GROUP_SELECT).eq('id', id).single();
  if (error) { alert('Načrta ni bilo mogoče odpreti: ' + error.message); return; }
  // a plan made together with other fields opens (and is copied) as the whole group
  let group = [p];
  if (p.batch_id) {
    const { data: rows, error: gErr } = await supabase.from('fert_plan').select(FERT_PLAN_GROUP_SELECT).eq('batch_id', p.batch_id).is('deleted_at', null);
    if (gErr) { alert('Skupine načrtov ni bilo mogoče odpreti: ' + gErr.message); return; }
    if (rows?.length) group = rows.sort((a, b) => String(a.gerk_code).localeCompare(String(b.gerk_code)));
  }
  openPlanGroup(group, { copy });
}

// Prikaz več ločenih (ne nujno istega batch_id) načrtov v EN skupen
// rezultat — "Prikaži skupaj" na seznamu Načrti (Matej,
// 2026-11-24: "tako kot zdaj naredi gumb odpri", samo za poljubno izbrane
// načrte namesto samo za en batch). Vedno samo za ogled — različni
// izbrani načrti si lahko delijo kulturo/gnojila po naključju, ne po
// načrtu, zato urejanje ne bi imelo smisla.
async function openPlansCombined(ids) {
  try { await loadDefaults(); } catch (err) { alert('Nastavitev ni bilo mogoče naložiti: ' + err.message); return; }
  const { data: rows, error } = await supabase.from('fert_plan').select(FERT_PLAN_GROUP_SELECT).in('id', [...ids]).is('deleted_at', null);
  if (error) { alert('Načrtov ni bilo mogoče odpreti: ' + error.message); return; }
  if (!rows?.length) { alert('Izbranih načrtov ni bilo mogoče najti.'); return; }
  const group = rows.sort((a, b) => String(a.gerk_code).localeCompare(String(b.gerk_code)));
  openPlanGroup(group, { copy: false, forceReadOnly: true });
}

async function openPlanGroup(rows, { copy, forceReadOnly }) {
  const p0 = rows[0];
  const confirmed = rows.some(r => r.status === 'potrjeno');
  const fields = rows.map(g => {
    // organic is this GERK's own fert_plan_organic rows — never the group's
    // first field's rows (that was the pre-2026-11-27 bug: every field in a
    // crop group got an identical copy of whichever field loaded first)
    const organic = (g.fert_plan_organic ?? []).sort((a, b) => a.sort_order - b.sort_order)
      .map(o => ({ organic_fertilizer_id: o.organic_fertilizer_id, name: o.name, unit: o.unit, amount: o.amount, p2o5_per_unit: o.p2o5_per_unit, k2o_per_unit: o.k2o_per_unit, is_overridden: o.is_overridden }));
    return {
      id: copy ? null : g.id, customer_id: g.customer_id, customer_name: customerName(g.customers),
      gerk_code: g.gerk_code, field_id: g.field_id, field_name: g.field_name, delovni_nalog_gerk_id: g.delovni_nalog_gerk_id,
      crop_id: g.crop_id ?? null,
      segments: (g.fert_plan_segment ?? []).sort((a, b) => a.sort_order - b.sort_order).map(s => ({ ...s, lab: null })),
      segmentsStale: false,
      organic, report_text: g.report_text ?? '', report_edited: !!g.report_text && g.report_text !== reportText(organic),
    };
  });

  // one representative row per distinct crop_id → one wiz.groups entry;
  // every already-saved batch used exactly one crop, so this reduces to
  // today's single-group behavior unless a mixed-culture batch was made
  const buildGroup = g => {
    const params = Array.isArray(g.fert_plan_parameters) ? g.fert_plan_parameters[0] : g.fert_plan_parameters;
    const grp = {
      crop_id: g.crop_id ?? null, crop_name: g.crop_name, expected_yield_t_per_ha: g.expected_yield_t_per_ha, straw_stays: g.straw_stays ?? true,
      p_fertilizer_id: g.p_fertilizer_id, k_fertilizer_id: g.k_fertilizer_id, lime_fertilizer_id: g.lime_fertilizer_id,
      params: { ...(params ?? { source_settings_id: defaults.settings.id }) },
      overridden: new Set(params?.overridden_fields ?? []),
      lime: (g.fert_plan_lime_ph ?? []).sort((a, b) => (a.ph_from ?? -1) - (b.ph_from ?? -1))
        .map(r => ({ ph_from: r.ph_from, ph_to: r.ph_to, kg_per_ha: r.kg_per_ha, is_overridden: r.is_overridden })),
      mapFactors: (g.fert_plan_map_factor ?? []).sort((a, b) => b.nutrient.localeCompare(a.nutrient) || a.class_from - b.class_from)
        .map(r => ({ nutrient: r.nutrient, class_from: r.class_from, class_to: r.class_to, factor: r.factor, is_overridden: r.is_overridden })),
      declarationChecked: true, declarationHint: '', declarationWarning: '',
      fields: [],
    };
    if (!params) refreshDefaultedParams(grp);
    if (!grp.lime.length) grp.lime = defaultLime();
    if (!grp.mapFactors.length) grp.mapFactors = defaultFactors();
    return grp;
  };
  const groupsByCrop = new Map();
  const cropOrder = [];
  for (const g of rows) {
    const cid = g.crop_id ?? null;
    if (!groupsByCrop.has(cid)) { groupsByCrop.set(cid, buildGroup(g)); cropOrder.push(cid); }
  }
  for (const f of fields) groupsByCrop.get(f.crop_id ?? null).fields.push(f);
  const groups = cropOrder.map(cid => groupsByCrop.get(cid));

  const plan = {
    status: copy ? 'osnutek' : confirmed ? 'potrjeno' : p0.status, batch_id: copy ? null : p0.batch_id ?? null,
    plan_date: copy ? todayIso() : p0.plan_date, is_followup_year: p0.is_followup_year,
    notes: p0.notes ?? '', confirmed_at: copy ? null : p0.confirmed_at,
  };
  const readOnly = forceReadOnly || plan.status === 'potrjeno';
  const copyText = fields.length > 1
    ? `Kopija skupinskega načrta (${nPolj(fields.length)}) — shrani jo kot nove osnutke (datum načrta je nastavljen na danes).`
    : 'Kopija načrta — shrani jo kot nov osnutek (datum načrta je nastavljen na danes).';
  wiz = { plan, fields, groups, removedIds: [], step: 0, maxStep: 0, readOnly, dirty: copy, fieldSources: null, customerQuery: '',
    viewCustomerId: fields[0]?.customer_id ?? null, notice: copy ? { kind: 'info', text: copyText } : null, noCopy: !!forceReadOnly };
  const lastStep = stepLabels().length - 1;
  wiz.maxStep = lastStep;
  wiz.step = readOnly ? lastStep - 1 : 0; // Rezultat is always second-to-last
  showView('wizard');
  await prepareStep();
  renderWizard();
}

function confirmLeaveWizard() {
  return !wiz || wiz.readOnly || !wiz.dirty || confirm('Načrt ima neshranjene spremembe. Zapustim brez shranjevanja?');
}

// ── step 1 data: customers → GERK lines of sampling work orders ─────
async function loadFieldSources() {
  const [orders, lab] = await Promise.all([
    supabase.from('delovni_nalogi')
      .select('id, stevilka, stranka_id, customers(id, naziv, company_name), delovni_nalogi_gerki(id, gerk_code, field_id, fields(name), delovni_nalogi_vzorci(id, sample_no))')
      .is('deleted_at', null),
    fetchAll(() => supabase.from('lab_soil_result').select('id, vzorec_id, sample_no').order('id')),
  ]);
  if (orders.error) throw orders.error;
  if (lab.error) throw lab.error;
  const linked = new Set(lab.data.filter(r => r.vzorec_id).map(r => r.vzorec_id));
  const unlinkedNos = new Set(lab.data.filter(r => !r.vzorec_id).map(r => r.sample_no));
  const byCustomer = new Map();
  for (const o of orders.data ?? []) {
    if (!o.customers) continue;
    for (const g of o.delovni_nalogi_gerki ?? []) {
      const samples = g.delovni_nalogi_vzorci ?? [];
      if (!samples.length) continue;
      const labCount = samples.filter(v => linked.has(v.id) || unlinkedNos.has(v.sample_no)).length;
      if (!byCustomer.has(o.customers.id)) byCustomer.set(o.customers.id, { id: o.customers.id, name: customerName(o.customers), lines: [] });
      byCustomer.get(o.customers.id).lines.push({
        lineId: g.id, gerk_code: g.gerk_code, field_id: g.field_id, field_name: g.fields?.name ?? null,
        order_no: o.stevilka, sampleCount: samples.length, labCount,
      });
    }
  }
  const customers = [...byCustomer.values()].sort((a, b) => a.name.localeCompare(b.name, 'sl'));
  for (const c of customers) {
    c.lines.sort((a, b) => sampleCollator.compare(String(b.order_no), String(a.order_no)) || String(a.gerk_code).localeCompare(String(b.gerk_code)));
    c.labCount = c.lines.reduce((s, l) => s + l.labCount, 0);
  }
  return { customers };
}

// ── step 2 data: a field's samples + their lab results + areas ─────
async function buildSegments(field) {
  const { data: samples, error } = await supabase.from('delovni_nalogi_vzorci')
    .select('id, sample_no, area_ha').eq('delovni_nalog_gerk_id', field.delovni_nalog_gerk_id);
  if (error) throw error;
  const ids = samples.map(s => s.id);
  const nos = [...new Set(samples.map(s => s.sample_no).filter(Boolean))];
  const labCols = 'id, vzorec_id, sample_no, ph_kcl, p2o5, k2o, humus_pct, analysis_date, lab_sample_code, is_calculated';
  const [linked, byNo, segs] = await Promise.all([
    ids.length ? supabase.from('lab_soil_result').select(labCols).in('vzorec_id', ids) : { data: [] },
    nos.length ? supabase.from('lab_soil_result').select(labCols).in('sample_no', nos).is('vzorec_id', null) : { data: [] },
    // gerk_segment has no SELECT policy — areas come through an admin-only RPC
    // (supabase/schema/migration_fert_segment_areas.sql)
    nos.length ? supabase.rpc('get_fert_segment_areas', { p_labels: nos }) : { data: [] },
  ]);
  for (const r of [linked, byNo]) if (r.error) throw r.error;
  // a missing RPC (migration not run) must not block the plan — areas can be typed in
  if (segs.error) { console.warn('get_fert_segment_areas failed', segs.error); segs.data = []; }
  // compound codes ("688697+6492082+6492080") — the segmentation sits under one of the parts
  const gerkParts = String(field.gerk_code ?? '').split('+').map(s => s.trim());
  const newest = list => [...list].sort((a, b) => String(b.analysis_date ?? '').localeCompare(String(a.analysis_date ?? '')))[0] ?? null;

  return samples
    .sort((a, b) => sampleCollator.compare(String(a.sample_no), String(b.sample_no)))
    .map((s, i) => {
      const own = newest(linked.data.filter(r => r.vzorec_id === s.id));
      const lab = own ?? newest(byNo.data.filter(r => r.sample_no === s.sample_no));
      const segArea = segs.data.find(g => g.label === s.sample_no && gerkParts.includes(String(g.gerk_id)))?.area_ha
        ?? segs.data.find(g => g.label === s.sample_no)?.area_ha ?? null;
      const area = s.area_ha ?? segArea;
      const usable = lab && lab.ph_kcl != null && lab.p2o5 != null && lab.k2o != null && area;
      return {
        sample_no: s.sample_no, vzorec_id: s.id, lab_result_id: lab?.id ?? null,
        area_ha: area == null ? null : roundHalfUp(Number(area), 4),
        area_source: s.area_ha != null ? 'vzorec' : segArea != null ? 'segmentacija' : null,
        included: !!usable, ph_kcl: lab?.ph_kcl ?? null, p2o5: lab?.p2o5 ?? null, k2o: lab?.k2o ?? null,
        lab: lab ? { date: lab.analysis_date, code: lab.lab_sample_code, linked: !!own, calculated: !!lab.is_calculated } : null,
        sort_order: i,
      };
    });
}

// ── step 3: prefill from the customer's crop declaration, once ─────
async function applyDeclaration(plan, fields) {
  plan.declarationChecked = true;
  plan.declarationHint = '';
  plan.declarationWarning = '';
  const ids = [...new Set(fields.map(f => f.field_id).filter(Boolean))];
  if (!ids.length) return;
  const { data } = await supabase.from('field_declarations')
    .select('field_id, year, crop_current, crop_next, straw_stays, expected_yield_t_per_ha, organic_fertilizer_used, organic_fertilizer_type, organic_fertilizer_amount, organic_fertilizer_unit')
    .in('field_id', ids).order('year', { ascending: false });
  const latest = new Map();
  for (const row of data ?? []) if (!latest.has(row.field_id)) latest.set(row.field_id, row);
  const declared = fields.map(f => ({ f, d: latest.get(f.field_id) })).filter(x => x.d);
  if (!declared.length) return;
  // several fields share one crop — if their declarations disagree, say so
  const declaredCrop = d => String(d.crop_next || d.crop_current || '').trim();
  if (new Set(declared.map(x => declaredCrop(x.d).toLowerCase()).filter(Boolean)).size > 1) {
    plan.declarationWarning = `Deklaracije izbranih polj navajajo različne kulture: ${declared.map(x => `${x.f.gerk_code} „${declaredCrop(x.d) || '—'}“`).join(', ')}. `
      + 'Vsa polja v tem načrtu bodo uporabila isto kulturo — za polja z drugo kulturo naredi ločen načrt.';
  }
  const d = declared[0].d;
  // a declaration of year Y names the crop for Y and for Y+1 — fertilizing
  // after sampling is for the coming crop, so crop_next wins
  const cropText = d.crop_next || d.crop_current;
  const crop = cropText && defaults.crops.find(c => c.name.toLowerCase() === String(cropText).trim().toLowerCase());
  if (crop && !plan.crop_id) { plan.crop_id = crop.id; plan.crop_name = crop.name; }
  if (d.expected_yield_t_per_ha != null && plan.expected_yield_t_per_ha == null) plan.expected_yield_t_per_ha = d.expected_yield_t_per_ha;
  if (d.straw_stays != null) plan.straw_stays = d.straw_stays;
  // organic is entered per field (GERK), not shared across the crop group —
  // each field prefills only from its OWN declaration, never field[0]'s
  let anyOrganicHint = false;
  for (const { f, d: fd } of declared) {
    if (fd.organic_fertilizer_used && fd.organic_fertilizer_amount && !f.organic.length) {
      const o = defaults.organics.find(x => x.unit === fd.organic_fertilizer_unit);
      if (o) { f.organic.push({ organic_fertilizer_id: o.id, name: o.name, unit: o.unit, amount: fd.organic_fertilizer_amount, p2o5_per_unit: o.p2o5_per_unit, k2o_per_unit: o.k2o_per_unit, is_overridden: false }); anyOrganicHint = true; }
    }
  }
  plan.declarationHint = `Predizpolnjeno iz deklaracije ${d.year}${fields.length > 1 ? ` (GERK ${declared[0].f.gerk_code})` : ''}: kultura „${cropText ?? '—'}“${crop || !cropText ? '' : ' (ni v seznamu kultur — izberi ročno)'}`
    + (anyOrganicHint ? ', organsko gnojilo predizpolnjeno iz deklaracij (po GERK-u)' : '') + '. Preveri in po potrebi popravi.';
  refreshDefaultedParams(plan);
}

// ── calculation over all included segments ───────────────────
const RESULT_KEYS = ['need_p2o5_kg_ha', 'need_k2o_kg_ha', 'p_fert_kg_ha', 'k_fert_kg_ha', 'lime_kg_ha', 'p_fert_real_kg', 'k_fert_real_kg', 'lime_real_kg',
  'p_map_factor', 'k_map_factor', 'p_fert_map_kg', 'k_fert_map_kg', 'lime_map_kg', 'used_ph_kcl', 'used_p2o5', 'used_k2o', 'warning'];
function calculatePlan(plan, fields) {
  const params = Object.fromEntries(Object.entries(plan.params).map(([k, v]) => [k, typeof v === 'string' ? parseNum(v) ?? v : v]));
  const baseCtx = {
    params, isFollowupYear: plan.is_followup_year, yieldTPerHa: parseNum(plan.expected_yield_t_per_ha),
    lime: plan.lime.map(r => ({ ...r, kg_per_ha: parseNum(r.kg_per_ha) ?? 0 })),
    mapFactors: plan.mapFactors.map(r => ({ ...r, factor: parseNum(r.factor) ?? 1 })),
  };
  // organic is per field (GERK), not shared across the group — each field
  // gets its own ctx built from its own organic fertilizer entries
  for (const f of fields) {
    const ctx = { ...baseCtx, organic: f.organic.map(o => ({ ...o, amount: parseNum(o.amount), p2o5_per_unit: parseNum(o.p2o5_per_unit), k2o_per_unit: parseNum(o.k2o_per_unit) })) };
    for (const s of f.segments) {
      for (const k of RESULT_KEYS) s[k] = null;
      if (s.included) Object.assign(s, calculateSegment({ ...s, area_ha: parseNum(s.area_ha) }, ctx));
    }
  }
}

// ── validation per step ──────────────────────────────────────
function stepProblem(step, plan, fields) {
  if (step === 0) {
    if (!fields.length) return 'Izberi stranko in vsaj eno polje (GERK).';
    if (!plan.plan_date) return 'Vpiši datum načrta.';
  }
  if (step === 1) {
    const empty = fields.filter(f => !f.segments.some(s => s.included));
    if (empty.length) return fields.length === 1 ? 'Vključi vsaj en segment z analizo in površino.'
      : `Vključi vsaj en segment z analizo in površino — manjka pri GERK ${empty.map(f => f.gerk_code).join(', ')} (ali to polje odstrani v koraku 1).`;
  }
  if (step === 2) {
    if (!plan.crop_id) return 'Izberi kulturo.';
    if (!(parseNum(plan.expected_yield_t_per_ha) > 0)) return 'Vpiši pričakovan pridelek (t/ha).';
    if (fields.some(f => f.organic.some(o => parseNum(o.amount) == null))) return 'Vpiši količino za vsako organsko gnojilo (ali ga odstrani).';
  }
  if (step === 3) {
    const missing = PARAM_GROUPS.flatMap(g => g.fields).filter(f => parseNum(plan.params[f.key]) == null).map(f => f.label);
    if (missing.length) return `Manjkajo vrednosti: ${missing.join(', ')}.`;
    if (!(parseNum(plan.params.p_fertilizer_content) > 0) || !(parseNum(plan.params.k_fertilizer_content) > 0)) return 'Vpiši vsebnost hranila za fosforno in kalijevo gnojilo.';
    for (const s of FERT_SLOTS) { const v = parseNum(plan.params[`${s.slot}_fertilizer_content`]); if (v != null && (v <= 0 || v > 1)) return `${s.label}: vsebnost vpiši kot delež med 0 in 1 (npr. 0,26 za 26 %).`; }
  }
  return null;
}

// ── persistence: the whole plan, every save ──────────────────
function overriddenFields(plan) {
  return DEFAULTED_KEYS.filter(k => !sameNum(parseNum(plan.params[k]), parseNum(defaultParam(k, plan))));
}

async function savePlan({ confirmPlan = false } = {}) {
  const { plan, fields, groups } = wiz;
  for (const g of groups) calculatePlan(effectivePlan(g), g.fields);
  for (const f of fields) if (!f.report_edited) f.report_text = reportText(f.organic);
  const { data: { user } } = await supabase.auth.getUser();
  // several fields = one batch; the link stays even if it's later cut back to one
  if (fields.length > 1 && !plan.batch_id) plan.batch_id = crypto.randomUUID();
  const status = confirmPlan ? 'potrjeno' : 'osnutek';
  const confirmedAt = confirmPlan ? new Date().toISOString() : null;
  // fields taken out of the selection after they had been saved
  if (wiz.removedIds.length) {
    const { error } = await supabase.from('fert_plan').update({ deleted_at: new Date().toISOString() }).in('id', wiz.removedIds);
    if (error) throw error;
    wiz.removedIds = [];
  }
  await Promise.all(groups.flatMap(g => g.fields.map(f => saveFieldPlan(effectivePlan(g), f, { user, status, confirmedAt }))));
  plan.status = status;
  plan.confirmed_at = confirmedAt;
  wiz.dirty = false;
}

// one field's fert_plan row + its own copies of everything shared
async function saveFieldPlan(plan, field, { user, status, confirmedAt }) {
  const row = {
    customer_id: field.customer_id, field_id: field.field_id, gerk_code: field.gerk_code, field_name: field.field_name,
    delovni_nalog_gerk_id: field.delovni_nalog_gerk_id, batch_id: plan.batch_id ?? null,
    plan_date: plan.plan_date, is_followup_year: plan.is_followup_year,
    status, confirmed_at: confirmedAt,
    crop_id: plan.crop_id, crop_name: cropById(plan.crop_id)?.name ?? plan.crop_name,
    expected_yield_t_per_ha: parseNum(plan.expected_yield_t_per_ha), straw_stays: plan.straw_stays,
    p_fertilizer_id: plan.p_fertilizer_id, k_fertilizer_id: plan.k_fertilizer_id, lime_fertilizer_id: plan.lime_fertilizer_id,
    settings_id: plan.params.source_settings_id ?? defaults.settings.id, calculated_at: new Date().toISOString(),
    report_text: field.report_text || null, notes: plan.notes || null,
  };
  if (field.id) {
    const { error } = await supabase.from('fert_plan').update(row).eq('id', field.id);
    if (error) throw error;
  } else {
    const { data, error } = await supabase.from('fert_plan').insert({ ...row, created_by: user?.id ?? null }).select('id').single();
    if (error) throw error;
    field.id = data.id;
  }
  const planId = field.id;
  const params = { plan_id: planId, source_settings_id: plan.params.source_settings_id ?? defaults.settings.id };
  for (const g of PARAM_GROUPS) for (const f of g.fields) params[f.key] = parseNum(plan.params[f.key]);
  // the NOT NULL settings columns can't be empty — fall back to the default for an emptied field
  for (const k of SETTINGS_KEYS) if (params[k] == null) params[k] = defaults.settings[k];
  for (const s of FERT_SLOTS) {
    params[`${s.slot}_fertilizer_name`] = plan.params[`${s.slot}_fertilizer_name`] ?? null;
    params[`${s.slot}_fertilizer_content`] = parseNum(plan.params[`${s.slot}_fertilizer_content`]);
  }
  params.overridden_fields = overriddenFields(plan);
  const { error: pErr } = await supabase.from('fert_plan_parameters').upsert(params, { onConflict: 'plan_id' });
  if (pErr) throw pErr;

  // child rows: replace wholesale — a plan has a few dozen of them at most
  const replace = async (table, rows) => {
    const { error: dErr } = await supabase.from(table).delete().eq('plan_id', planId);
    if (dErr) throw dErr;
    if (rows.length) { const { error: iErr } = await supabase.from(table).insert(rows); if (iErr) throw iErr; }
  };
  await replace('fert_plan_lime_ph', plan.lime.map(r => ({ plan_id: planId, ph_from: r.ph_from, ph_to: r.ph_to, kg_per_ha: parseNum(r.kg_per_ha) ?? 0, is_overridden: !!r.is_overridden })));
  await replace('fert_plan_map_factor', plan.mapFactors.map(r => ({ plan_id: planId, nutrient: r.nutrient, class_from: r.class_from, class_to: r.class_to, factor: parseNum(r.factor) ?? 1, is_overridden: !!r.is_overridden })));
  await replace('fert_plan_organic', field.organic.map((o, i) => ({ plan_id: planId, organic_fertilizer_id: o.organic_fertilizer_id, name: o.name, unit: o.unit,
    amount: parseNum(o.amount) ?? 0, p2o5_per_unit: parseNum(o.p2o5_per_unit) ?? 0, k2o_per_unit: parseNum(o.k2o_per_unit) ?? 0, is_overridden: !!o.is_overridden, sort_order: i })));
  // ph_kcl / p2o5 / k2o are stored as measured; in a follow-up-year plan the
  // raised values are recomputed from them (fert-calc.js), never stored raised
  await replace('fert_plan_segment', field.segments.map((s, i) => ({
    plan_id: planId, sample_no: s.sample_no, vzorec_id: s.vzorec_id ?? null, lab_result_id: s.lab_result_id ?? null,
    area_ha: parseNum(s.area_ha), included: !!s.included, ph_kcl: s.ph_kcl, p2o5: s.p2o5, k2o: s.k2o,
    need_p2o5_kg_ha: s.need_p2o5_kg_ha, need_k2o_kg_ha: s.need_k2o_kg_ha, p_fert_kg_ha: s.p_fert_kg_ha, k_fert_kg_ha: s.k_fert_kg_ha, lime_kg_ha: s.lime_kg_ha,
    p_fert_real_kg: s.p_fert_real_kg, k_fert_real_kg: s.k_fert_real_kg, lime_real_kg: s.lime_real_kg,
    p_map_factor: s.p_map_factor, k_map_factor: s.k_map_factor, p_fert_map_kg: s.p_fert_map_kg, k_fert_map_kg: s.k_fert_map_kg, lime_map_kg: s.lime_map_kg,
    warning: s.warning ?? null, sort_order: i,
  })));
}

// segments of newly selected fields (or after "Osveži iz analiz")
async function ensureSegments() {
  await Promise.all(wiz.fields.filter(f => f.segmentsStale).map(async f => {
    f.segments = await buildSegments(f);
    f.segmentsStale = false;
  }));
}

async function saveAndNotify(opts, okText) {
  try {
    await savePlan(opts);
    wiz.notice = { kind: 'ok', text: okText };
    return true;
  } catch (err) {
    wiz.notice = { kind: 'warn', text: 'Shranjevanje ni uspelo: ' + err.message };
    renderWizard();
    return false;
  }
}

// ── wizard navigation ────────────────────────────────────────
async function goToStep(target) {
  const { plan } = wiz;
  wiz.notice = null;
  if (target > wiz.step && !wiz.readOnly) {
    // the segments must exist (and groups reflect the current field/crop
    // picks) before validating/saving steps 2+, which are per-group
    if (wiz.step === 0) {
      try { await ensureSegments(); }
      catch (err) { wiz.notice = { kind: 'warn', text: 'Napaka pri nalaganju segmentov: ' + err.message }; renderWizard(); return; }
      syncGroups();
    }
    for (let s = wiz.step; s < target; s++) {
      const { local, group } = stepKindOf(s);
      const problem = stepProblem(local, group ?? plan, group ? group.fields : wiz.fields);
      if (problem) { wiz.notice = { kind: 'warn', text: problem }; renderWizard(); return; }
    }
    if (!(await saveAndNotify({}, 'Osnutek shranjen.'))) return;
  }
  wiz.step = target;
  wiz.maxStep = Math.max(wiz.maxStep, target);
  await prepareStep();
  renderWizard();
  els.views.wizard.scrollIntoView({ block: 'start', behavior: 'smooth' });
}

// load whatever the step needs before it renders
async function prepareStep() {
  const { local, group } = stepKindOf(wiz.step);
  try {
    if (local === 0 && !wiz.fieldSources && !wiz.readOnly) wiz.fieldSources = await loadFieldSources();
    if (local === 1) await ensureSegments();
    if (local === 2 && group && !group.declarationChecked && !wiz.readOnly) await applyDeclaration(group, group.fields);
    if (local >= 4) for (const g of wiz.groups) calculatePlan(effectivePlan(g), g.fields);
    if (local === 5) for (const f of wiz.fields) if (!f.report_edited) f.report_text = reportText(f.organic);
  } catch (err) {
    wiz.notice = { kind: 'warn', text: 'Napaka pri nalaganju podatkov: ' + err.message };
  }
}

// ── rendering ────────────────────────────────────────────────
function renderWizard() {
  if (!wiz) return;
  const { plan, fields, step, readOnly } = wiz;
  const group = fields.length > 1;
  const title = fields.length === 1 ? `${esc(fields[0].customer_name)} · ${esc(fieldTitle(fields[0]))}`
    : group ? `${esc(fields[0].customer_name)} · ${nPolj(fields.length)}`
    : 'Nov izračun gnojila';
  const saved = fields.some(f => f.id);
  const statusBadge = plan.status === 'potrjeno'
    ? `<span class="fert-badge fert-badge--ok">Potrjeno${plan.confirmed_at ? ' ' + esc(fmtDate(plan.confirmed_at)) : ''}</span>`
    : `<span class="fert-badge fert-badge--warn">${saved ? (group ? 'Osnutki' : 'Osnutek') : 'Nov osnutek'}</span>`;
  // the one thing to keep in mind with several fields (Matej, 2026-10-29;
  // extended 2026-11-25 for the mixed-culture case)
  const groupWarning = !group ? '' : wiz.groups.length > 1
    ? `<div class="fert-notice fert-notice--info"><strong>Skupinski načrt za ${nPolj(fields.length)} (${esc(fields.map(f => f.gerk_code).join(', '))}).</strong>
        Razdeljen je v ${wiz.groups.length} skupine po kulturi: ${esc(wiz.groups.map(g => `${g.crop_name || cropById(g.crop_id)?.name || '—'} (${g.fields.length})`).join(', '))}.
        Parametri izračuna se vnašajo ločeno za vsako kulturo, organska gnojila pa posebej za vsak GERK — izračun je za vsak segment posebej, vsako polje dobi svoj načrt.</div>`
    : `<div class="fert-notice fert-notice--warn"><strong>Skupinski načrt za ${nPolj(fields.length)} (${esc(fields.map(f => f.gerk_code).join(', '))}).</strong>
        Vsa polja uporabijo isto kulturo, pričakovan pridelek in parametre izračuna — organska gnojila vneseš posebej za vsak GERK. Izračun je za vsak segment posebej, vsako polje dobi svoj načrt.
        Če se polja v čem od tega razlikujejo, jim na seznamu polj dodeli različno kulturo.</div>`;
  const labels = stepLabels();
  const stepper = labels.map((label, i) => {
    const state = i === step ? 'current' : i <= wiz.maxStep ? 'done' : 'todo';
    return `<li><button type="button" class="fert-step fert-step--${state}" data-step="${i}" ${i > wiz.maxStep ? 'disabled' : ''} ${i === step ? 'aria-current="step"' : ''}>
      <span class="fert-step-num">${i + 1}</span><span class="fert-step-label">${label}</span></button></li>`;
  }).join('');
  const body = (() => {
    const { local, group: g } = stepKindOf(step);
    if (local !== 0) els.fieldSelectionBar.classList.remove('wlg-selection-bar--visible');
    if (local === 0) return renderStepField();
    if (local === 1) return renderStepSegments();
    if (local === 2) return renderStepCrop(g);
    if (local === 3) return renderStepParams(g);
    if (local === 4) return renderStepResult();
    return renderStepFinish();
  })();
  const notice = wiz.notice ? `<div class="fert-notice fert-notice--${wiz.notice.kind}">${esc(wiz.notice.text)}</div>` : '';
  const last = step === labels.length - 1;

  els.views.wizard.innerHTML = `
    <div class="fert-wiz-head">
      <button type="button" class="btn btn-secondary btn-sm" data-wiz="back-to-list">← Načrti</button>
      <h2 class="section-title fert-title">${title}</h2>
      ${statusBadge}
    </div>
    ${readOnly ? `<div class="fert-notice fert-notice--info">${wiz.noCopy ? 'Skupen ogled izbranih načrtov — samo za branje.' : `${group ? 'Načrti so potrjeni' : 'Načrt je potrjen'} in ${group ? 'jih' : 'ga'} ni več mogoče spreminjati. Za spremembe naredi kopijo (Kopiraj kot nov osnutek).`}</div>` : ''}
    <ol class="fert-stepper">${stepper}</ol>
    ${notice}
    ${groupWarning}
    <fieldset class="fert-wiz-body" ${readOnly ? 'disabled' : ''}>${body}</fieldset>
    <div class="fert-actions fert-wiz-nav">
      ${step > 0 ? '<button type="button" class="btn btn-secondary" data-wiz="prev">← Nazaj</button>' : ''}
      <span class="fert-spacer"></span>
      ${readOnly ? (wiz.noCopy ? '' : '<button type="button" class="btn btn-secondary" data-wiz="copy">Kopiraj kot nov osnutek</button>')
        : '<button type="button" class="btn btn-secondary" data-wiz="save">Shrani osnutek</button>'}
      ${!last ? '<button type="button" class="btn btn-primary" data-wiz="next">Naprej →</button>'
        : readOnly ? '' : `<button type="button" class="btn btn-success" data-wiz="confirm">${group ? `Potrdi ${fields.length} ${slPlural(fields.length, 'načrt', 'načrta', 'načrte', 'načrtov')}` : 'Potrdi načrt'}</button>`}
    </div>`;
}

function changedMark(isChanged, resetAttr) {
  return isChanged ? `<span class="fert-changed">spremenjeno</span><button type="button" class="fert-reset" ${resetAttr} title="Ponastavi na privzeto" aria-label="Ponastavi na privzeto">↺</button>` : '';
}

function renderStepField() {
  const { plan, fields, fieldSources } = wiz;
  if (wiz.readOnly || !fieldSources) {
    return `<div class="fert-card">
      <dl class="fert-dl"><dt>Stranka</dt><dd>${esc(fields[0]?.customer_name || '—')}</dd>
      <dt>${fields.length > 1 ? 'Polja' : 'GERK / polje'}</dt><dd>${fields.length ? fields.map(f => esc(fieldTitle(f))).join('<br>') : '—'}</dd>
      <dt>Datum načrta</dt><dd>${esc(fmtDate(plan.plan_date))}</dd>
      <dt>Izhodišče</dt><dd>${plan.is_followup_year ? 'Naslednje leto' : 'Prvo leto (vrednosti analize)'}</dd></dl>
      ${wiz.readOnly ? '' : '<p class="fert-hint">Nalaganje seznama strank …</p>'}</div>`;
  }
  // several fields in one go, all of one customer (Matej, 2026-10-29)
  const customerId = fields[0]?.customer_id ?? wiz.viewCustomerId;
  const q = (wiz.customerQuery ?? '').trim().toLowerCase();
  const customers = fieldSources.customers.filter(c => !q || c.name.toLowerCase().includes(q) || c.id === customerId);
  const selected = fieldSources.customers.find(c => c.id === customerId);
  const chosen = new Set(fields.map(f => f.delovni_nalog_gerk_id));
  // 2+ fields: each gets its own culture right here (Matej, 2026-11-25) —
  // left blank, a field just joins the "privzeto" group whose culture is
  // picked on the next (shared) Kultura step, exactly like today
  const multi = fields.length > 1;
  const cropOptions = selectedId => `<option value="">— enaka kot ostala —</option>`
    + defaults.crops.map(c => `<option value="${esc(c.id)}" ${c.id === selectedId ? 'selected' : ''}>${esc(c.name)}</option>`).join('');
  const lineRows = selected ? selected.lines.map(l => {
    const f = fields.find(x => x.delovni_nalog_gerk_id === l.lineId);
    return `
      <tr class="${chosen.has(l.lineId) ? 'fert-row--selected' : ''}">
        <td><input type="checkbox" value="${esc(l.lineId)}" data-line="${esc(l.lineId)}" ${chosen.has(l.lineId) ? 'checked' : ''} aria-label="Izberi GERK ${esc(l.gerk_code)}"></td>
        <td class="fert-strong">${esc(l.gerk_code)}</td><td>${esc(l.field_name ?? '—')}</td><td>${esc(l.order_no)}</td>
        <td class="fert-num">${l.sampleCount}</td>
        <td class="fert-num">${l.labCount ? `<span class="fert-badge fert-badge--ok">${l.labCount}</span>` : '<span class="fert-muted">0</span>'}</td>
        ${multi ? `<td>${f ? `<select class="field-input fert-input fert-input--sm" data-field-crop="${esc(l.lineId)}" aria-label="Kultura za GERK ${esc(l.gerk_code)}">${cropOptions(f.crop_id)}</select>` : '<span class="fert-muted">—</span>'}</td>` : ''}
      </tr>`;
  }).join('') : '';
  const allChosen = selected && selected.lines.length > 1 && selected.lines.every(l => chosen.has(l.lineId));
  const cropGroups = new Map();
  if (multi) for (const f of fields) { const cid = f.crop_id ?? null; if (!cropGroups.has(cid)) cropGroups.set(cid, 0); cropGroups.set(cid, cropGroups.get(cid) + 1); }
  const groupPreview = multi && cropGroups.size > 1
    ? `<p class="fert-hint">Skupine glede na kulturo: ${[...cropGroups.entries()].map(([cid, n]) => `${cid ? esc(cropById(cid)?.name ?? '?') : 'privzeto'}: ${nPolj(n)}`).join(' · ')}.</p>`
    : '';
  // bulk crop assignment for the checked GERK-i is the floating action bar
  // (Matej, 2026-11-25), not a header/row control — see updateFieldSelectionBar()
  updateFieldSelectionBar();
  return `
    <div class="fert-card">
      <h3 class="fert-card-title">Stranka</h3>
      <div class="fert-toolbar">
        <label class="fert-field"><span class="field-label">Iskanje stranke</span>
          <input type="search" class="field-input fert-input" data-wiz-input="customer-query" value="${esc(wiz.customerQuery ?? '')}" placeholder="Ime stranke"></label>
        <label class="fert-field fert-field--wide"><span class="field-label">Stranka (${customers.length})</span>
          <select class="field-input fert-input" data-wiz-input="customer">
            <option value="">— izberi —</option>
            ${customers.map(c => `<option value="${esc(c.id)}" ${c.id === customerId ? 'selected' : ''}>${esc(c.name)} · ${c.lines.length} GERK · ${c.labCount} z analizo</option>`).join('')}
          </select></label>
      </div>
      <p class="fert-hint">Prikazane so stranke z vzorčenjem v delovnih nalogih.</p>
    </div>
    ${selected ? `<div class="fert-card">
      <div class="fert-card-head"><h3 class="fert-card-title">Polja (GERK)</h3>
        <span class="fert-badge ${fields.length ? 'fert-badge--ok' : ''}">${fields.length ? `izbrano: ${nPolj(fields.length)}` : 'nič izbranega'}</span>
        ${selected.lines.length > 1 ? `<button type="button" class="btn btn-secondary btn-sm" data-wiz="${allChosen ? 'lines-none' : 'lines-all'}">${allChosen ? 'Odznači vse' : 'Izberi vse'}</button>` : ''}</div>
      <div class="reports-table-wrap"><table class="evidenca-table fert-table">
        <thead><tr><th></th><th>GERK</th><th>Polje</th><th>Nalog</th><th class="fert-num">Segmenti</th><th class="fert-num">Z analizo</th>${multi ? '<th>Kultura</th>' : ''}</tr></thead>
        <tbody>${lineRows}</tbody></table></div>
      <p class="fert-hint">Izbereš lahko več polj naenkrat — vsako polje dobi svoj načrt. Pustiš lahko vsa z isto kulturo, ali nekaterim dodeliš drugo — vsaka kultura dobi svoj korak za parametre; organska gnojila vneseš posebej za vsak GERK znotraj tega koraka.</p>
      ${groupPreview}
    </div>` : ''}
    <div class="fert-card">
      <h3 class="fert-card-title">Načrt</h3>
      <div class="fert-toolbar">
        <label class="fert-field fert-field--narrow"><span class="field-label">Datum načrta</span>
          <input type="date" class="field-input fert-input" data-wiz-input="plan_date" value="${esc(plan.plan_date)}"></label>
        <div class="fert-field"><span class="field-label">Izhodišče</span>
          <div class="fert-seg" role="group" aria-label="Izhodišče">
            <button type="button" class="fert-seg-btn ${!plan.is_followup_year ? 'fert-seg-btn--on' : ''}" data-wiz-toggle="followup" data-value="0" aria-pressed="${!plan.is_followup_year}">Prvo leto</button>
            <button type="button" class="fert-seg-btn ${plan.is_followup_year ? 'fert-seg-btn--on' : ''}" data-wiz-toggle="followup" data-value="1" aria-pressed="${plan.is_followup_year}">Naslednje leto</button>
          </div></div>
      </div>
      <p class="fert-hint">Naslednje leto: vrednosti analize se pred izračunom dvignejo za eno leto melioracije (P/K proti ciljni vrednosti, pH za korak) — kot stolpca „zvišan P / zvišan K“ v Excelu.</p>
    </div>`;
}

function renderStepSegments() {
  const { fields } = wiz;
  const group = fields.length > 1;
  const cards = fields.map((f, fi) => {
    const head = group ? `${esc(fieldTitle(f))}` : 'Segmenti in analize';
    if (!f.segments.length) return `<div class="fert-card"><h3 class="fert-card-title">${head}</h3>
      <div class="fert-notice fert-notice--warn">Ta GERK nima segmentov (vzorcev) v delovnem nalogu.</div></div>`;
    const included = f.segments.filter(s => s.included);
    const ha = included.reduce((sum, s) => sum + (parseNum(s.area_ha) || 0), 0);
    const rows = f.segments.map((s, i) => {
      const hasLab = s.ph_kcl != null || s.p2o5 != null || s.k2o != null;
      const labCell = !hasLab ? '<span class="fert-badge fert-badge--warn">Ni analize</span>'
        : s.lab?.calculated ? `<span class="fert-badge fert-badge--warn" title="Napovedana in potrjena vrednost iz Napovednega modela, ne pravi lab rezultat">⚙ Izračunano</span>`
        : s.lab ? `${esc(fmtDate(s.lab.date))} <span class="fert-muted">${s.lab.linked ? 'povezan' : 'po številki vzorca'}</span>` : '<span class="fert-muted">shranjeno v načrtu</span>';
      const missing = hasLab && (s.ph_kcl == null || s.p2o5 == null || s.k2o == null);
      return `<tr class="${s.included ? '' : 'fert-row--off'}">
        <td><input type="checkbox" data-field="${fi}" data-seg="${i}" data-seg-field="included" ${s.included ? 'checked' : ''} aria-label="Vključi segment ${esc(s.sample_no)}"></td>
        <td class="fert-strong">${esc(s.sample_no)}</td>
        <td><input type="text" inputmode="decimal" class="field-input fert-input fert-input--num" data-field="${fi}" data-seg="${i}" data-seg-field="area_ha" value="${esc(fmtInput(s.area_ha))}" aria-label="Površina segmenta ${esc(s.sample_no)} v ha"></td>
        <td class="fert-muted">${s.area_source === 'vzorec' ? 'vzorec' : s.area_source === 'segmentacija' ? 'segmentacija' : parseNum(s.area_ha) ? '' : '<span class="fert-warn-text">manjka</span>'}</td>
        <td>${labCell}</td>
        <td class="fert-num">${esc(fmtNum(s.ph_kcl))}</td><td class="fert-num">${esc(fmtNum(s.p2o5))}</td><td class="fert-num">${esc(fmtNum(s.k2o))}</td>
        <td>${missing ? '<span class="fert-warn-text">manjka P/K/pH</span>' : ''}</td>
      </tr>`;
    }).join('');
    return `<div class="fert-card">
      <div class="fert-card-head"><h3 class="fert-card-title">${head}</h3>
        <span class="fert-badge ${included.length === f.segments.length ? 'fert-badge--ok' : 'fert-badge--warn'}">${included.length} / ${f.segments.length} vključenih · ${esc(numFmt.format(roundHalfUp(ha, 2)))} ha</span>
        ${wiz.readOnly || fi > 0 ? '' : `<button type="button" class="btn btn-secondary btn-sm" data-wiz="reload-segments">Osveži iz analiz${group ? ' (vsa polja)' : ''}</button>`}</div>
      <div class="reports-table-wrap"><table class="evidenca-table fert-table">
        <thead><tr><th>Vključi</th><th>Segment</th><th>ha</th><th>Vir površine</th><th>Analiza</th><th class="fert-num">pH (KCl)</th><th class="fert-num">P₂O₅ mg/kg</th><th class="fert-num">K₂O mg/kg</th><th></th></tr></thead>
        <tbody>${rows}</tbody></table></div>
    </div>`;
  }).join('');
  return cards + '<p class="fert-hint">Segment brez analize ali površine se ne izračuna. Površino lahko popraviš samo za ta načrt.</p>';
}

// `plan` here is the current culture's wiz.groups entry — one call per group
function renderStepCrop(plan) {
  const crop = cropById(plan.crop_id);
  const yld = parseNum(plan.expected_yield_t_per_ha);
  const removal = crop && yld
    ? `${fmtKg(yld * (parseNum(plan.params.crop_p2o5_per_t) ?? 0))} P₂O₅ · ${fmtKg(yld * (parseNum(plan.params.crop_k2o_per_t) ?? 0))} K₂O kg/ha`
    : '—';
  // organic is entered per GERK, not shared across the group — one
  // sub-block per field, each with its own rows/add/remove (Matej, 2026-11-27)
  const multiField = plan.fields.length > 1;
  const orgBlocks = plan.fields.map(f => {
    const fi = wiz.fields.indexOf(f);
    const orgRows = f.organic.map((o, i) => {
      const amount = parseNum(o.amount) ?? 0;
      return `<div class="fert-org-row ${o.is_overridden ? 'fert-param--changed' : ''}">
        <select class="field-input fert-input" data-field="${fi}" data-org="${i}" data-org-field="organic_fertilizer_id" aria-label="Vrsta organskega gnojila">
          ${defaults.organics.map(d => `<option value="${esc(d.id)}" ${d.id === o.organic_fertilizer_id ? 'selected' : ''}>${esc(d.name)} (${esc(d.unit)})</option>`).join('')}
        </select>
        <label class="fert-inline">Količina <input type="text" inputmode="decimal" class="field-input fert-input fert-input--num" data-field="${fi}" data-org="${i}" data-org-field="amount" value="${esc(fmtInput(o.amount))}"> ${esc(o.unit)}</label>
        <label class="fert-inline">P₂O₅/enoto <input type="text" inputmode="decimal" class="field-input fert-input fert-input--num" data-field="${fi}" data-org="${i}" data-org-field="p2o5_per_unit" value="${esc(fmtInput(o.p2o5_per_unit))}"></label>
        <label class="fert-inline">K₂O/enoto <input type="text" inputmode="decimal" class="field-input fert-input fert-input--num" data-field="${fi}" data-org="${i}" data-org-field="k2o_per_unit" value="${esc(fmtInput(o.k2o_per_unit))}"></label>
        ${changedMark(o.is_overridden, `data-field="${fi}" data-org-reset="${i}"`)}
        <span class="fert-muted fert-org-total">= ${fmtKg(amount * (parseNum(o.p2o5_per_unit) ?? 0))} P₂O₅ · ${fmtKg(amount * (parseNum(o.k2o_per_unit) ?? 0))} K₂O kg/ha</span>
        <button type="button" class="btn btn-secondary btn-sm" data-field="${fi}" data-org-remove="${i}" aria-label="Odstrani organsko gnojilo">✕</button>
      </div>`;
    }).join('');
    const tot = organicTotals(f.organic.map(o => ({ amount: parseNum(o.amount), p2o5_per_unit: parseNum(o.p2o5_per_unit), k2o_per_unit: parseNum(o.k2o_per_unit) })));
    return `<div class="fert-org-field">
      ${multiField ? `<h4 class="fert-group-title">${esc(fieldTitle(f))}</h4>` : ''}
      ${orgRows || '<p class="fert-hint">Brez organskih gnojil.</p>'}
      <div class="fert-actions fert-actions--start">
        <button type="button" class="btn btn-secondary btn-sm" data-field="${fi}" data-org-add>+ Dodaj organsko gnojilo</button>
        ${f.organic.length ? `<span class="fert-muted">Skupaj: ${fmtKg(tot.p2o5)} P₂O₅ · ${fmtKg(tot.k2o)} K₂O kg/ha</span>` : ''}
      </div>
    </div>`;
  }).join('');
  return `
    ${plan.declarationHint ? `<div class="fert-notice fert-notice--info">${esc(plan.declarationHint)}</div>` : ''}
    ${plan.declarationWarning ? `<div class="fert-notice fert-notice--warn">${esc(plan.declarationWarning)}</div>` : ''}
    <div class="fert-card">
      <h3 class="fert-card-title">Kultura</h3>
      <div class="fert-form-grid">
        <div class="fert-field fert-field--wide fert-combo">
          <label class="field-label" for="fertCropInput">Kultura</label>
          <input id="fertCropInput" type="text" class="field-input fert-input" data-crop-combo autocomplete="off" spellcheck="false"
            role="combobox" aria-autocomplete="list" aria-expanded="false" aria-controls="fertCropList"
            placeholder="Začni tipkati ime kulture" value="${esc(crop ? cropLabel(crop) : '')}">
          <ul id="fertCropList" class="fert-combo-list" role="listbox" aria-label="Kulture" hidden></ul>
        </div>
        <label class="fert-field fert-field--narrow"><span class="field-label">Pričakovan pridelek (t/ha)</span>
          <input type="text" inputmode="decimal" class="field-input fert-input" data-wiz-input="expected_yield_t_per_ha" value="${esc(fmtInput(plan.expected_yield_t_per_ha))}"></label>
        <div class="fert-field fert-field--narrow"><span class="field-label">Slama ostane na njivi</span>
          <div class="fert-seg" role="group" aria-label="Slama ostane na njivi">
            <button type="button" class="fert-seg-btn ${plan.straw_stays ? 'fert-seg-btn--on' : ''}" data-wiz-toggle="straw" data-value="1" aria-pressed="${plan.straw_stays}">DA</button>
            <button type="button" class="fert-seg-btn ${!plan.straw_stays ? 'fert-seg-btn--on' : ''}" data-wiz-toggle="straw" data-value="0" aria-pressed="${!plan.straw_stays}">NE</button>
          </div></div>
        <div class="fert-field"><span class="field-label">Odvzem kulture</span><span class="fert-value">${removal}</span></div>
      </div>
      <p class="fert-hint">Odvzem na tono pridelka pride iz seznama kultur (pri „NE“ vrednosti z odvozom slame); v naslednjem koraku ga lahko spremeniš samo za ta načrt.</p>
    </div>
    <div class="fert-card">
      <h3 class="fert-card-title">Organska gnojila${multiField ? ' (posebej za vsak GERK)' : ''}</h3>
      ${orgBlocks}
    </div>`;
}

// `plan` here is the current culture's wiz.groups entry — one call per group
function renderStepParams(plan) {
  const input = f => {
    const changed = plan.overridden.has(f.key);
    const def = defaultParam(f.key, plan);
    return `<label class="fert-field fert-param ${changed ? 'fert-param--changed' : ''}">
      <span class="field-label">${f.label}</span>
      <span class="fert-param-row"><input type="text" inputmode="decimal" class="field-input fert-input fert-input--num" data-param="${f.key}" value="${esc(fmtInput(plan.params[f.key]))}">
      ${changedMark(changed, `data-param-reset="${f.key}"`)}</span>
      <span class="fert-hint">${f.hint ? `${esc(f.hint)} · ` : ''}privzeto: ${def == null ? '—' : esc(fmtInput(def))}</span></label>`;
  };
  const groups = PARAM_GROUPS.map(g => `<div class="fert-param-group"><h4 class="fert-group-title">${g.title}</h4><div class="fert-form-grid">${g.fields.map(input).join('')}</div></div>`).join('');
  const fertBlocks = FERT_SLOTS.map(s => {
    const key = `${s.slot}_fertilizer_content`;
    const changed = plan.overridden.has(key);
    const options = defaults.fertilizers.filter(f => f.nutrient === s.nutrient);
    return `<div class="fert-param-group"><h4 class="fert-group-title">${s.label}</h4><div class="fert-form-grid">
      <label class="fert-field fert-field--wide"><span class="field-label">Gnojilo</span>
        <select class="field-input fert-input" data-fert-slot="${s.slot}">
          ${options.map(f => `<option value="${esc(f.id)}" ${f.id === plan[`${s.slot}_fertilizer_id`] ? 'selected' : ''}>${esc(f.name)}${f.is_organic_approved ? ' (EKO)' : ''}</option>`).join('')}
        </select></label>
      ${s.slot === 'lime' ? '<p class="fert-hint">Količina apna pride iz tabele apnenja po pH (kg izbranega gnojila na ha) — spodaj v Napredno.</p>' : `
      <label class="fert-field fert-param ${changed ? 'fert-param--changed' : ''}"><span class="field-label">Vsebnost hranila</span>
        <span class="fert-param-row"><input type="text" inputmode="decimal" class="field-input fert-input fert-input--num" data-param="${key}" value="${esc(fmtInput(plan.params[key]))}">
        ${changedMark(changed, `data-param-reset="${key}"`)}</span>
        <span class="fert-hint">delež, 0,26 = 26 % · privzeto: ${esc(fmtInput(defaultParam(key, plan)) || '—')}</span></label>`}
    </div></div>`;
  }).join('');
  const rangeLabel = (from, to) => from == null ? `≤ ${fmtInput(to)}` : to == null ? `≥ ${fmtInput(from)}` : sameNum(from, to) ? fmtInput(from) : `${fmtInput(from)}–${fmtInput(to)}`;
  const limeInputs = plan.lime.map((r, i) => `<label class="fert-tile fert-tile--input ${r.is_overridden ? 'fert-param--changed' : ''}">
      <span class="fert-muted">pH ${esc(rangeLabel(r.ph_from, r.ph_to))}</span>
      <input type="text" inputmode="decimal" class="field-input fert-input fert-input--num" data-lime="${i}" value="${esc(fmtInput(r.kg_per_ha))}" aria-label="kg/ha pri pH ${esc(rangeLabel(r.ph_from, r.ph_to))}"></label>`).join('');
  const factorInputs = nutrient => plan.mapFactors.map((r, i) => r.nutrient !== nutrient ? '' : `<label class="fert-tile fert-tile--input ${r.is_overridden ? 'fert-param--changed' : ''}">
      <span class="fert-muted">${r.class_to == null ? `${r.class_from}+` : `${r.class_from}–${r.class_to}`}</span>
      <input type="text" inputmode="decimal" class="field-input fert-input fert-input--num" data-factor="${i}" value="${esc(fmtInput(r.factor))}" aria-label="Faktor ${nutrient} razred ${r.class_from}"></label>`).join('');
  const advancedChanged = plan.lime.some(r => r.is_overridden) || plan.mapFactors.some(r => r.is_overridden);
  const anyChanged = plan.overridden.size || advancedChanged || plan.fields.some(f => f.organic.some(o => o.is_overridden));
  return `
    <div class="fert-notice fert-notice--info">Vrednosti so privzete iz Nastavitev. Spremembe veljajo samo za ta načrt in se shranijo skupaj z njim.
      ${anyChanged && !wiz.readOnly ? ' <button type="button" class="btn btn-secondary btn-sm" data-wiz="reset-all">Ponastavi vse na privzeto</button>' : ''}</div>
    <div class="fert-card">${groups}</div>
    <div class="fert-card">${fertBlocks}</div>
    <details class="fert-card fert-details" ${advancedChanged ? 'open' : ''}>
      <summary class="fert-card-title">Napredno: apnenje po pH in faktorji karte${advancedChanged ? ' <span class="fert-changed">spremenjeno</span>' : ''}</summary>
      <h4 class="fert-group-title">Apnenje po pH (kg/ha)</h4><div class="fert-tiles fert-tiles--inputs">${limeInputs}</div>
      <h4 class="fert-group-title">Faktorji karte P₂O₅ (razred = mg/kg ÷ 10)</h4><div class="fert-tiles fert-tiles--inputs">${factorInputs('P2O5')}</div>
      <h4 class="fert-group-title">Faktorji karte K₂O</h4><div class="fert-tiles fert-tiles--inputs">${factorInputs('K2O')}</div>
    </details>`;
}

function renderStepResult() {
  const { fields, groups } = wiz;
  const multiGroup = groups.length > 1;
  const r2 = (v, d) => v == null ? null : roundHalfUp(v, d);
  const sum = (segs, key) => segs.reduce((t, s) => t + (s[key] ?? 0), 0);
  const totalCells = segs => `<td class="fert-num fert-col-sep">${fmtKg(sum(segs, 'p_fert_real_kg'))}</td><td class="fert-num">${fmtKg(sum(segs, 'k_fert_real_kg'))}</td><td class="fert-num">${fmtKg(sum(segs, 'lime_real_kg'))}</td>
      <td class="fert-num fert-col-sep">${fmtKg(sum(segs, 'p_fert_map_kg'))}</td><td class="fert-num">${fmtKg(sum(segs, 'k_fert_map_kg'))}</td><td class="fert-num">${fmtKg(sum(segs, 'lime_map_kg'))}</td>`;
  const soilNote = wiz.plan.is_followup_year ? ' <span class="fert-muted">(+1 leto)</span>' : '';
  const warnings = fields.flatMap(f => f.segments.filter(s => s.included && s.warning)
    .map(s => `<li>${fields.length > 1 ? `GERK ${esc(f.gerk_code)}, ` : ''}segment ${esc(s.sample_no)}: ${esc(s.warning)}</li>`)).join('');

  // one mini result (same shape as today's single-group table) per culture
  const renderGroup = (g, label) => {
    const perField = g.fields.map(f => ({ f, segs: f.segments.filter(s => s.included) }));
    const allSegs = perField.flatMap(x => x.segs);
    const withinGroup = perField.length > 1;
    const pName = esc(g.params.p_fertilizer_name ?? 'P gnojilo'), kName = esc(g.params.k_fertilizer_name ?? 'K gnojilo'), lName = esc(g.params.lime_fertilizer_name ?? 'Apno');
    const changedCount = g.overridden.size + g.lime.filter(r => r.is_overridden).length + g.mapFactors.filter(r => r.is_overridden).length
      + g.fields.reduce((n, f) => n + f.organic.filter(o => o.is_overridden).length, 0);
    // Easy to skip and it changes everything (Zore: 75 m³ slurry covers the
    // whole K need) — so say it out loud next to the result, naming which
    // GERK(s) in this crop group have none (organic is per-field now).
    const fieldsNoOrganic = g.fields.filter(f => !f.organic.some(o => (parseNum(o.amount) ?? 0) > 0));
    const organicWarning = fieldsNoOrganic.length ? `<div class="fert-notice fert-notice--warn"><strong>Izračun ne vključuje organskih gnojil${label ? ` (${esc(label)})` : ''}${withinGroup ? ` za: ${fieldsNoOrganic.map(f => esc(f.gerk_code)).join(', ')}` : ''}.</strong>
        Če bo stranka gnojila z gnojem ali gnojevko, jih vpiši v koraku Kultura — odštejejo se od potrebe po P₂O₅ in K₂O.
        ${wiz.readOnly ? '' : `<button type="button" class="btn btn-secondary btn-sm" data-step="${groupStepIndex(g, 2)}">Dodaj organska gnojila</button>`}</div>` : '';
    const gerkCell = (f, i) => withinGroup ? `<td class="fert-muted">${i === 0 ? esc(f.gerk_code) : ''}</td>` : '';
    const gerkHead = withinGroup ? '<th>GERK</th>' : '';
    const perHa = perField.map(({ f, segs }) => segs.map((s, i) => `<tr>${gerkCell(f, i)}<td class="fert-strong">${esc(s.sample_no)}</td><td class="fert-num">${esc(numFmt.format(parseNum(s.area_ha) ?? 0))}</td>
        <td class="fert-num">${esc(fmtNum(r2(s.used_ph_kcl, 2)))}</td><td class="fert-num">${esc(fmtNum(r2(s.used_p2o5, 1)))}</td><td class="fert-num">${esc(fmtNum(r2(s.used_k2o, 1)))}</td>
        <td class="fert-num">${fmtKg(s.need_p2o5_kg_ha)}</td><td class="fert-num">${fmtKg(s.need_k2o_kg_ha)}</td>
        <td class="fert-num">${fmtInt(s.p_fert_kg_ha)}</td><td class="fert-num">${fmtInt(s.k_fert_kg_ha)}</td><td class="fert-num">${fmtInt(s.lime_kg_ha)}</td></tr>`).join('')).join('');
    const totals = perField.map(({ f, segs }) => segs.map((s, i) => `<tr>${gerkCell(f, i)}<td class="fert-strong">${esc(s.sample_no)}</td>
        <td class="fert-num fert-col-sep">${fmtKg(s.p_fert_real_kg)}</td><td class="fert-num">${fmtKg(s.k_fert_real_kg)}</td><td class="fert-num">${fmtKg(s.lime_real_kg)}</td>
        <td class="fert-num fert-col-sep">${fmtKg(s.p_fert_map_kg)}</td><td class="fert-num">${fmtKg(s.k_fert_map_kg)}</td><td class="fert-num">${fmtKg(s.lime_map_kg)}</td></tr>`).join('')
      + (withinGroup && !wiz.noCopy ? `<tr class="fert-subtotal-row"><td colspan="2">Skupaj ${esc(f.gerk_code)}</td>${totalCells(segs)}</tr>` : '')).join('');
    return `
      ${organicWarning}
      <p class="fert-hint">${label ? `<strong>${esc(label)}</strong> — ` : ''}${changedCount ? `${changedCount} ${changedCount === 1 ? 'vrednost je spremenjena' : 'vrednosti je spremenjenih'} glede na privzete nastavitve.` : 'Izračun uporablja privzete nastavitve.'}</p>
      <div class="fert-card"><h3 class="fert-card-title">Na hektar (kg/ha)${label ? ` — ${esc(label)}` : ''}</h3>
        <div class="reports-table-wrap"><table class="evidenca-table fert-table">
          <thead><tr>${gerkHead}<th>Segment</th><th class="fert-num">ha</th><th class="fert-num">pH${soilNote}</th><th class="fert-num">P₂O₅${soilNote}</th><th class="fert-num">K₂O${soilNote}</th>
            <th class="fert-num">Potreba P₂O₅</th><th class="fert-num">Potreba K₂O</th><th class="fert-num">${pName}</th><th class="fert-num">${kName}</th><th class="fert-num">${lName}</th></tr></thead>
          <tbody>${perHa}</tbody></table></div></div>
      <div class="fert-card"><h3 class="fert-card-title">Skupaj na segment (kg)${label ? ` — ${esc(label)}` : ''}</h3>
        <div class="reports-table-wrap"><table class="evidenca-table fert-table">
          <thead><tr>${gerkHead}<th></th><th colspan="3" class="fert-col-sep fert-center">Realno</th><th colspan="3" class="fert-col-sep fert-center">Mapa</th></tr>
            <tr>${gerkHead ? '<th></th>' : ''}<th>Segment</th><th class="fert-num fert-col-sep">${pName}</th><th class="fert-num">${kName}</th><th class="fert-num">${lName}</th><th class="fert-num fert-col-sep">${pName}</th><th class="fert-num">${kName}</th><th class="fert-num">${lName}</th></tr></thead>
          <tbody>${totals}</tbody>
          <tfoot><tr class="fert-total-row"><td${withinGroup ? ' colspan="2"' : ''}>${withinGroup ? `Skupaj${label ? ' ' + esc(label) : ''} (${nPolj(perField.length)})` : 'Skupaj'}</td>${totalCells(allSegs)}</tr></tfoot>
        </table></div></div>`;
  };

  const groupBlocks = groups.map(g => renderGroup(g, multiGroup ? (g.crop_name || cropById(g.crop_id)?.name || '—') : '')).join('');
  const grandTotal = multiGroup ? `
    <div class="fert-card"><h3 class="fert-card-title">Skupaj vse kulture</h3>
      <div class="reports-table-wrap"><table class="evidenca-table fert-table">
        <thead><tr><th></th><th colspan="3" class="fert-col-sep fert-center">Realno</th><th colspan="3" class="fert-col-sep fert-center">Mapa</th></tr></thead>
        <tfoot><tr class="fert-total-row"><td>Skupaj vsa polja (${nPolj(fields.length)})</td>${totalCells(fields.flatMap(f => f.segments.filter(s => s.included)))}</tr></tfoot>
      </table></div></div>` : '';

  return `
    ${warnings ? `<div class="fert-notice fert-notice--warn"><strong>Opozorila</strong><ul class="fert-list">${warnings}</ul></div>` : ''}
    ${groupBlocks}
    ${grandTotal}`;
}

function renderStepFinish() {
  const { plan, fields } = wiz;
  // one report block per GERK — organic (what the auto text is derived
  // from) is per field now, so a single shared per-crop text no longer fits
  const multi = fields.length > 1;
  const reportBlocks = fields.map((f, fi) => {
    const label = multi ? fieldTitle(f) : '';
    return `<label class="fert-field fert-field--full"><span class="field-label">Besedilo za poročilo${label ? ` — ${esc(label)}` : ''}${f.report_edited ? '' : ' (samodejno iz organskih gnojil)'}</span>
      <textarea class="field-input fert-textarea" rows="3" data-wiz-input="report_text" data-field="${fi}">${esc(f.report_text)}</textarea></label>
      ${f.report_edited && !wiz.readOnly ? `<div><button type="button" class="btn btn-secondary btn-sm" data-wiz="report-auto" data-field="${fi}">Samodejno besedilo</button></div>` : ''}`;
  }).join('');
  return `<div class="fert-card">
    <h3 class="fert-card-title">Zaključek</h3>
    ${reportBlocks}
    <label class="fert-field fert-field--full"><span class="field-label">Opombe (interno)</span>
      <textarea class="field-input fert-textarea" rows="2" data-wiz-input="notes">${esc(plan.notes)}</textarea></label>
    ${wiz.readOnly ? '' : '<p class="fert-hint">Potrjenega načrta ni več mogoče spreminjati — za spremembe naredi kopijo.</p>'}
  </div>`;
}

// ── wizard events (delegated — the body re-renders) ─────────
function markDirty() { wiz.dirty = true; }

// tick / untick one GERK line of the customer on step 1
function setLineChosen(customer, line, on) {
  const i = wiz.fields.findIndex(f => f.delovni_nalog_gerk_id === line.lineId);
  if (on && i < 0) {
    wiz.fields.push(newField({ customer_id: customer.id, customer_name: customer.name, gerk_code: line.gerk_code,
      field_id: line.field_id, field_name: line.field_name, delovni_nalog_gerk_id: line.lineId }));
  } else if (!on && i >= 0) {
    const [gone] = wiz.fields.splice(i, 1);
    if (gone.id) wiz.removedIds.push(gone.id); // its saved plan is deleted on the next save
  } else return;
  for (const g of wiz.groups ?? []) g.declarationChecked = false; // re-check the declarations of the new set
  wiz.maxStep = 0;                     // the later steps need the new segments first
  markDirty();
}

els.views.wizard.addEventListener('click', async event => {
  if (!wiz) return;
  const { plan } = wiz;
  const group = currentGroup();
  const t = event.target;
  const action = t.closest('[data-wiz]')?.dataset.wiz;
  const stepBtn = t.closest('[data-step]');
  if (action === 'back-to-list') { if (confirmLeaveWizard()) { wiz = null; showView('plans'); } return; }
  if (stepBtn) { if (!stepBtn.disabled) await goToStep(Number(stepBtn.dataset.step)); return; }
  if (action === 'prev') return goToStep(wiz.step - 1);
  if (action === 'next') return goToStep(wiz.step + 1);
  if (action === 'copy') return openPlan(wiz.fields[0]?.id, { copy: true });
  if (wiz.readOnly) return;
  if (action === 'save') {
    const problem = stepProblem(0, plan, wiz.fields);
    if (problem) { wiz.notice = { kind: 'warn', text: problem }; return renderWizard(); }
    {
      try { await ensureSegments(); }
      catch (err) { wiz.notice = { kind: 'warn', text: 'Napaka pri nalaganju segmentov: ' + err.message }; return renderWizard(); }
    }
    if (await saveAndNotify({}, 'Osnutek shranjen.')) renderWizard();
    return;
  }
  if (action === 'confirm') {
    for (let s = 0; s < stepLabels().length - 1; s++) {
      const { local, group: g } = stepKindOf(s);
      const problem = stepProblem(local, g ?? plan, g ? g.fields : wiz.fields);
      if (problem) { wiz.notice = { kind: 'warn', text: `Korak ${s + 1}: ${problem}` }; return renderWizard(); }
    }
    const n = wiz.fields.length;
    const question = n > 1 ? `Potrdim načrte za ${nPolj(n)}? Potrjenih načrtov ni več mogoče spreminjati.` : 'Potrdim načrt? Potrjenega načrta ni več mogoče spreminjati.';
    if (!confirm(question)) return;
    if (await saveAndNotify({ confirmPlan: true }, n > 1 ? 'Načrti potrjeni.' : 'Načrt potrjen.')) { wiz.readOnly = true; renderWizard(); }
    return;
  }
  if (action === 'reload-segments') {
    if (!confirm('Ponovno naložim segmente in analize? Ročno popravljene površine in izbira segmentov se izgubijo.')) return;
    for (const f of wiz.fields) f.segmentsStale = true;
    markDirty(); await prepareStep(); return renderWizard();
  }
  if (action === 'lines-all' || action === 'lines-none') {
    const c = wiz.fieldSources?.customers.find(x => x.id === (wiz.fields[0]?.customer_id ?? wiz.viewCustomerId));
    for (const l of c?.lines ?? []) setLineChosen(c, l, action === 'lines-all');
    return renderWizard();
  }
  if (action === 'reset-all') {
    group.overridden.clear();
    group.lime = defaultLime();
    group.mapFactors = defaultFactors();
    for (const f of group.fields) for (const o of f.organic) { const d = organicById(o.organic_fertilizer_id); if (d) Object.assign(o, { p2o5_per_unit: d.p2o5_per_unit, k2o_per_unit: d.k2o_per_unit, is_overridden: false }); }
    refreshDefaultedParams(group); markDirty(); return renderWizard();
  }
  if (action === 'report-auto') {
    const f = wiz.fields[Number(t.closest('[data-wiz]')?.dataset.field)];
    if (f) { f.report_edited = false; f.report_text = reportText(f.organic); }
    markDirty(); return renderWizard();
  }

  const toggle = t.closest('[data-wiz-toggle]');
  if (toggle) {
    if (toggle.dataset.wizToggle === 'followup') plan.is_followup_year = toggle.dataset.value === '1';
    if (toggle.dataset.wizToggle === 'straw') { group.straw_stays = toggle.dataset.value === '1'; refreshDefaultedParams(group); }
    markDirty(); return renderWizard();
  }
  const paramReset = t.closest('[data-param-reset]');
  if (paramReset) { group.overridden.delete(paramReset.dataset.paramReset); refreshDefaultedParams(group); markDirty(); return renderWizard(); }
  const orgReset = t.closest('[data-org-reset]');
  if (orgReset) {
    const f = wiz.fields[Number(orgReset.dataset.field)];
    const o = f?.organic[Number(orgReset.dataset.orgReset)];
    const d = organicById(o?.organic_fertilizer_id);
    if (d) Object.assign(o, { p2o5_per_unit: d.p2o5_per_unit, k2o_per_unit: d.k2o_per_unit, is_overridden: false });
    markDirty(); return renderWizard();
  }
  const orgAdd = t.closest('[data-org-add]');
  if (orgAdd) {
    const f = wiz.fields[Number(orgAdd.dataset.field)];
    const d = defaults.organics[0];
    if (f && d) f.organic.push({ organic_fertilizer_id: d.id, name: d.name, unit: d.unit, amount: null, p2o5_per_unit: d.p2o5_per_unit, k2o_per_unit: d.k2o_per_unit, is_overridden: false });
    markDirty(); return renderWizard();
  }
  const orgRemove = t.closest('[data-org-remove]');
  if (orgRemove) {
    const f = wiz.fields[Number(orgRemove.dataset.field)];
    if (f) f.organic.splice(Number(orgRemove.dataset.orgRemove), 1);
    markDirty(); return renderWizard();
  }
});

// ── Kultura: type-to-search picker (Matej, 2026-10-29) ───────
// 69 crops is too many to scroll a <select>. Every typed word must appear
// in the name or code, case and accents ignored ("koruza sil" → KORUZA ZA
// SILAŽO, "psen" → PŠENICA). Only the list re-renders while typing, so the
// input keeps focus; picking a crop re-renders the step (removal, defaults).
const cropLabel = c => c.name + (c.p2o5_per_t == null ? ' (brez vrednosti odvzema)' : '');
const foldText = s => String(s ?? '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
let cropComboActive = 0; // highlighted row in the open list
let cropComboItems = [];
let cropComboQuery = ''; // what the open list is filtered by

function cropMatches(query) {
  const words = foldText(query).split(/\s+/).filter(Boolean);
  return defaults.crops.filter(c => {
    const hay = foldText(`${c.code ?? ''} ${c.name}`);
    return words.every(w => hay.includes(w));
  });
}

function openCropList(input, query) {
  const list = input.parentElement.querySelector('.fert-combo-list');
  cropComboQuery = query;
  cropComboItems = cropMatches(query);
  cropComboActive = Math.min(cropComboActive, Math.max(cropComboItems.length - 1, 0));
  list.innerHTML = cropComboItems.length
    ? cropComboItems.map((c, i) => `<li id="fertCropOpt${i}" role="option" aria-selected="${i === cropComboActive}"
        class="fert-combo-opt${i === cropComboActive ? ' fert-combo-opt--active' : ''}${c.id === currentGroup()?.crop_id ? ' fert-combo-opt--current' : ''}"
        data-crop-pick="${esc(c.id)}">${esc(cropLabel(c))}</li>`).join('')
    : '<li class="fert-combo-empty">Ni kulture s tem imenom.</li>';
  list.hidden = false;
  input.setAttribute('aria-expanded', 'true');
  if (cropComboItems.length) {
    input.setAttribute('aria-activedescendant', `fertCropOpt${cropComboActive}`);
    list.querySelector('.fert-combo-opt--active')?.scrollIntoView({ block: 'nearest' });
  } else input.removeAttribute('aria-activedescendant');
}

function closeCropList(input) {
  const list = input.parentElement.querySelector('.fert-combo-list');
  if (list) list.hidden = true;
  input.setAttribute('aria-expanded', 'false');
  input.removeAttribute('aria-activedescendant');
  const crop = cropById(currentGroup()?.crop_id);
  input.value = crop ? cropLabel(crop) : ''; // typed text that wasn't picked doesn't stick
}

function selectCrop(id) {
  const group = currentGroup();
  group.crop_id = id || null;
  group.crop_name = cropById(group.crop_id)?.name ?? null;
  const defYield = cropById(group.crop_id)?.default_yield_t_per_ha;
  if (parseNum(group.expected_yield_t_per_ha) == null && defYield != null) group.expected_yield_t_per_ha = defYield;
  refreshDefaultedParams(group); markDirty(); renderWizard();
}

els.views.wizard.addEventListener('focusin', event => {
  const t = event.target;
  if (!wiz || wiz.readOnly || !t.matches('[data-crop-combo]')) return;
  // whole list on focus, current crop highlighted; text selected so typing replaces it
  cropComboActive = Math.max(0, defaults.crops.findIndex(c => c.id === currentGroup()?.crop_id));
  openCropList(t, '');
  t.select();
});
els.views.wizard.addEventListener('focusout', event => {
  if (event.target.matches('[data-crop-combo]')) closeCropList(event.target);
});
// mousedown, not click: keeps focus in the input, so focusout doesn't close the list first
els.views.wizard.addEventListener('mousedown', event => {
  const opt = event.target.closest('[data-crop-pick]');
  if (!opt || !wiz || wiz.readOnly) return;
  event.preventDefault();
  selectCrop(opt.dataset.cropPick);
});
els.views.wizard.addEventListener('keydown', event => {
  const t = event.target;
  if (!wiz || wiz.readOnly || !t.matches('[data-crop-combo]')) return;
  const list = t.parentElement.querySelector('.fert-combo-list');
  if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
    event.preventDefault();
    if (list.hidden) { openCropList(t, ''); return; }
    const step = event.key === 'ArrowDown' ? 1 : -1;
    cropComboActive = Math.max(0, Math.min(cropComboItems.length - 1, cropComboActive + step));
    openCropList(t, cropComboQuery);
  } else if (event.key === 'Enter') {
    event.preventDefault(); // never submits/advances the wizard from here
    const c = !list.hidden && cropComboItems[cropComboActive];
    if (c) { selectCrop(c.id); els.views.wizard.querySelector('[data-wiz-input="expected_yield_t_per_ha"]')?.focus(); } // next field
  } else if (event.key === 'Escape' && !list.hidden) {
    event.preventDefault();
    closeCropList(t);
  }
});

// text inputs update state without re-rendering (keeps focus); selects,
// checkboxes and finished edits ('change') re-render because other values
// shown on the step depend on them
els.views.wizard.addEventListener('input', event => {
  if (!wiz || wiz.readOnly) return;
  const { plan } = wiz;
  const group = currentGroup();
  const t = event.target;
  if (t.matches('[data-crop-combo]')) { cropComboActive = 0; return openCropList(t, t.value); }
  if (t.dataset.wizInput === 'customer-query') {
    wiz.customerQuery = t.value;
    const pos = t.selectionStart;
    renderWizard();
    const again = els.views.wizard.querySelector('[data-wiz-input="customer-query"]');
    again?.focus();
    again?.setSelectionRange(pos, pos);
    return;
  }
  if (t.dataset.wizInput === 'expected_yield_t_per_ha') { group.expected_yield_t_per_ha = t.value; markDirty(); return; }
  if (t.dataset.wizInput === 'report_text') {
    const f = wiz.fields[Number(t.dataset.field)];
    if (f) { f.report_text = t.value; f.report_edited = true; }
    markDirty(); return;
  }
  if (t.dataset.wizInput === 'notes') { plan.notes = t.value; markDirty(); return; }
  if (t.dataset.param) {
    const key = t.dataset.param;
    group.params[key] = t.value;
    const changed = !sameNum(parseNum(t.value), parseNum(defaultParam(key, group)));
    if (changed) group.overridden.add(key); else group.overridden.delete(key);
    t.closest('.fert-param')?.classList.toggle('fert-param--changed', changed);
    markDirty(); return;
  }
  if (t.dataset.seg != null && t.dataset.segField === 'area_ha') { wiz.fields[Number(t.dataset.field)].segments[Number(t.dataset.seg)].area_ha = t.value; markDirty(); return; }
  if (t.dataset.org != null && t.dataset.orgField !== 'organic_fertilizer_id') {
    const f = wiz.fields[Number(t.dataset.field)];
    const o = f?.organic[Number(t.dataset.org)];
    if (!o) return;
    o[t.dataset.orgField] = t.value;
    const d = organicById(o.organic_fertilizer_id);
    o.is_overridden = !!d && (!sameNum(parseNum(o.p2o5_per_unit), d.p2o5_per_unit) || !sameNum(parseNum(o.k2o_per_unit), d.k2o_per_unit));
    markDirty(); return;
  }
  if (t.dataset.lime != null) {
    const r = group.lime[Number(t.dataset.lime)];
    r.kg_per_ha = t.value;
    r.is_overridden = !sameNum(parseNum(t.value), defaultLimeRow(r)?.kg_per_ha);
    t.closest('.fert-tile')?.classList.toggle('fert-param--changed', r.is_overridden);
    markDirty(); return;
  }
  if (t.dataset.factor != null) {
    const r = group.mapFactors[Number(t.dataset.factor)];
    r.factor = t.value;
    r.is_overridden = !sameNum(parseNum(t.value), defaultFactorRow(r)?.factor);
    t.closest('.fert-tile')?.classList.toggle('fert-param--changed', r.is_overridden);
    markDirty(); return;
  }
});

els.views.wizard.addEventListener('change', event => {
  if (!wiz || wiz.readOnly) return;
  const { plan } = wiz;
  const group = currentGroup();
  const t = event.target;
  if (t.dataset.wizInput === 'customer') {
    // one customer per run — another customer starts the selection over
    if (wiz.fields.length && t.value !== wiz.fields[0].customer_id
      && !confirm(`Zamenjam stranko? Izbira polj (${nPolj(wiz.fields.length)}) se počisti.`)) return renderWizard();
    if (t.value !== wiz.fields[0]?.customer_id) {
      for (const f of wiz.fields) if (f.id) wiz.removedIds.push(f.id);
      wiz.fields = [];
      wiz.groups = [];
      wiz.maxStep = 0;
    }
    wiz.viewCustomerId = t.value || null;
    markDirty(); return renderWizard();
  }
  if (t.dataset.line) {
    const c = wiz.fieldSources.customers.find(x => x.id === (wiz.fields[0]?.customer_id ?? wiz.viewCustomerId));
    const line = c?.lines.find(l => l.lineId === t.dataset.line);
    if (!line) return;
    setLineChosen(c, line, t.checked);
    return renderWizard();
  }
  if (t.dataset.fieldCrop) {
    const f = wiz.fields.find(x => x.delovni_nalog_gerk_id === t.dataset.fieldCrop);
    if (f) { f.crop_id = t.value || null; wiz.maxStep = 0; markDirty(); }
    return renderWizard();
  }
  if (t.dataset.defaultCropApply !== undefined) {
    if (t.value) { for (const f of wiz.fields) if (!f.crop_id) f.crop_id = t.value; wiz.maxStep = 0; markDirty(); }
    return renderWizard();
  }
  if (t.dataset.wizInput === 'plan_date') { plan.plan_date = t.value; markDirty(); return; }
  if (t.dataset.wizInput === 'expected_yield_t_per_ha') return renderWizard(); // refresh "Odvzem kulture"
  if (t.dataset.seg != null) {
    if (t.dataset.segField === 'included') wiz.fields[Number(t.dataset.field)].segments[Number(t.dataset.seg)].included = t.checked;
    markDirty(); return renderWizard();
  }
  if (t.dataset.org != null && t.dataset.orgField === 'organic_fertilizer_id') {
    const f = wiz.fields[Number(t.dataset.field)];
    const o = f?.organic[Number(t.dataset.org)];
    const d = organicById(t.value);
    if (o && d) Object.assign(o, { organic_fertilizer_id: d.id, name: d.name, unit: d.unit, p2o5_per_unit: d.p2o5_per_unit, k2o_per_unit: d.k2o_per_unit, is_overridden: false });
    markDirty(); return renderWizard();
  }
  if (t.dataset.org != null) { markDirty(); return renderWizard(); } // refresh the row's "= … kg/ha" and the marker
  if (t.dataset.fertSlot) {
    const slot = t.dataset.fertSlot;
    group[`${slot}_fertilizer_id`] = t.value;
    group.overridden.delete(`${slot}_fertilizer_content`); // a new fertilizer starts from its own content
    refreshDefaultedParams(group); markDirty(); return renderWizard();
  }
});

// Called from app.js's switchTab() when navigating away from this tab
// entirely. showView() above already hides/clears these two floating bars
// on an in-module view change (plans/wizard/lab/settings/import), but none
// of that runs when a different TOP-LEVEL tab is clicked — so without this,
// a selection left checked here kept its bar floating over whichever tab
// came next (Matej, 2026-12-01, same root cause as the Sledenje fix).
// Only hides the wizard's own field-selection bar, never resets `wiz` — an
// in-progress plan must survive a tab switch.
window.fertClearSelections = () => {
  clearPlanSelection();
  els.fieldSelectionBar.classList.remove('wlg-selection-bar--visible');
};
