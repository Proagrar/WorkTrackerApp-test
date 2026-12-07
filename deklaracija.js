import { createClient } from 'https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2/+esm';
import { SUPABASE_URL, SUPABASE_ANON_KEY } from './config.js';

const supabase = createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

const LOGO_URL = 'https://proagrar.si/assets/img/Proagrar_LOGO2026-14.png';

// Column wording mirrors the real "Tabela kulture" Excel templates in
// LabResults/ verbatim (same 4 variants the admin's own Tabela kulture
// export uses — WO_LAB_TEMPLATE_COLUMNS in app.js) so a customer's
// web-submitted declaration lines up 1:1 with that official document,
// just friendlier to fill in (Da/Ne as a dropdown, not typed text).
const LABELS = {
  sl: {
    title: 'Napoved kultur',
    submit: 'Shrani',
    saving: 'Shranjujem…',
    success: 'Podatki so bili uspešno shranjeni. Hvala!',
    error: 'Prišlo je do napake pri shranjevanju. Poskusite znova.',
    empty: 'Za vas trenutno ni evidentiranih polj.',
    yes: 'Da',
    no: 'Ne',
    dash: '—',
    gerk: 'GERK',
    area: 'Površina (ha)',
    name: 'Ime polja',
    greenCover: 'Ozelenitev',
    strawStays: 'Slama ostane na polju',
    expectedYield: (y) => `Pričakovan pridelek ${y} (t/ha)`,
    organicUsed: 'Organsko gnojilo',
    organicType: 'Tip gnojila',
    organicAmount: 'Količina gnojila',
    organicUnit: 'Enota',
    regenerative: 'Regenerativne prakse v prihodnje',
    cropCurrent: (y) => `Kultura ${y}`,
    cropNext: (y) => `Kultura ${y + 1}`,
    cropPerm: 'Kultura (vinograd, sadovnjak)',
    variety: 'Sorta',
  },
  hr: {
    title: 'Prijava kultura',
    submit: 'Spremi',
    saving: 'Spremam…',
    success: 'Podaci su uspješno spremljeni. Hvala!',
    error: 'Došlo je do pogreške prilikom spremanja. Pokušajte ponovno.',
    empty: 'Za vas trenutno nema evidentiranih polja.',
    yes: 'Da',
    no: 'Ne',
    dash: '—',
    gerk: 'ARKOD',
    area: 'Površina (ha)',
    name: 'Ime arkoda',
    greenCover: 'Zelena gnojidba',
    strawStays: 'Slama sa polja',
    expectedYield: (y) => `Planirani prinos ${y} (t)`,
    organicUsed: 'Organsko gnojivo',
    organicType: 'Tip gnojiva',
    organicAmount: 'Količina gnojiva',
    organicUnit: 'Jedinica',
    regenerative: 'Regenerativne prakse u budućnosti',
    cropCurrent: (y) => `Kultura ${y}`,
    cropNext: (y) => `Kultura ${y + 1}`,
    cropPerm: 'Kultura (voćnjak, vinograd)',
    variety: 'Sorta',
  },
};

const root = document.getElementById('root');
const token = new URLSearchParams(location.search).get('token');

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, (c) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;',
  })[c]);
}

function renderInvalidLink() {
  root.innerHTML = `
    <div class="decl-error-full">
      Neveljavna ali potekla povezava. Prosimo, obrnite se na Proagrar za novo povezavo.<br><br>
      Nevažeća ili istekla poveznica. Molimo obratite se Proagraru za novu poveznicu.
    </div>`;
}

// One column list per field_type ("polje" vs "trajni_nasad" — same split
// as the Tabela kulture export, see customer_links.field_type / the
// Vrsta kulture picker next to "Ustvari povezavo"). The 3 read-only
// columns (our own records) always come first, then the editable ones —
// order matches the real templates exactly.
function getColumns(t, year, fieldType) {
  const readOnly = [
    { key: 'gerk', label: t.gerk },
    { key: 'area', label: t.area },
    { key: 'name', label: t.name },
  ];
  const greenCover = { key: 'green_cover', label: t.greenCover, type: 'bool' };
  const organic = [
    { key: 'organic_fertilizer_used', label: t.organicUsed, type: 'bool' },
    { key: 'organic_fertilizer_type', label: t.organicType, type: 'combo', optionsKey: 'fertilizer_type_options' },
    { key: 'organic_fertilizer_amount', label: t.organicAmount, type: 'number' },
    { key: 'organic_fertilizer_unit', label: t.organicUnit, type: 'unit' },
  ];
  const regenerative = { key: 'regenerative_practices', label: t.regenerative, type: 'bool' };

  if (fieldType === 'trajni_nasad') {
    return [
      ...readOnly,
      greenCover,
      { key: 'crop_current', label: t.cropPerm, type: 'combo', optionsKey: 'crop_options' },
      { key: 'variety', label: t.variety, type: 'combo', optionsKey: 'variety_options' },
      { key: 'expected_yield_t_per_ha', label: t.expectedYield(year + 1), type: 'number' },
      ...organic,
      regenerative,
    ];
  }
  return [
    ...readOnly,
    greenCover,
    { key: 'crop_current', label: t.cropCurrent(year), type: 'combo', optionsKey: 'crop_options' },
    { key: 'crop_next', label: t.cropNext(year), type: 'combo', optionsKey: 'crop_options' },
    { key: 'straw_stays', label: t.strawStays, type: 'bool' },
    { key: 'expected_yield_t_per_ha', label: t.expectedYield(year + 1), type: 'number' },
    ...organic,
    regenerative,
  ];
}

function yesNoSelect(key, value, t) {
  return `
    <select class="field-input field-select" data-key="${key}">
      <option value="">${t.dash}</option>
      <option value="true" ${value === true ? 'selected' : ''}>${t.yes}</option>
      <option value="false" ${value === false ? 'selected' : ''}>${t.no}</option>
    </select>`;
}

function unitSelect(key, value, t) {
  return `
    <select class="field-input field-select" data-key="${key}">
      <option value="">${t.dash}</option>
      <option value="t/ha" ${value === 't/ha' ? 'selected' : ''}>t/ha</option>
      <option value="m3/ha" ${value === 'm3/ha' ? 'selected' : ''}>m3/ha</option>
    </select>`;
}

function readOnlyValue(col, f) {
  if (col.key === 'gerk') return f.cadastre_id;
  if (col.key === 'area') return f.area_ha != null ? `${f.area_ha} ha` : '';
  if (col.key === 'name') return f.name;
  return '';
}

// Type-to-filter suggestions (like the admin's own GERK search), not a
// closed <select> — a crop/variety/fertilizer not yet in the list can
// still be typed freely, it just won't show a suggestion.
function comboInputHtml(col, value) {
  return `
    <span class="decl-combo-wrap">
      <input class="field-input decl-combo-input" data-key="${col.key}" data-options="${col.optionsKey}" type="text" autocomplete="off" value="${escapeHtml(value)}" />
      <ul class="decl-combo-list" hidden></ul>
    </span>`;
}

function cellHtml(col, f, t) {
  if (!col.type) {
    const value = readOnlyValue(col, f);
    return `<td data-label="${escapeHtml(col.label)}" class="decl-readonly">${escapeHtml(value)}</td>`;
  }
  const value = f[col.key];
  let input;
  if (col.type === 'bool') input = yesNoSelect(col.key, value, t);
  else if (col.type === 'unit') input = unitSelect(col.key, value, t);
  else if (col.type === 'combo') input = comboInputHtml(col, value);
  else if (col.type === 'number') input = `<input class="field-input" data-key="${col.key}" type="number" step="0.01" min="0" inputmode="decimal" value="${value ?? ''}" />`;
  else input = `<input class="field-input" data-key="${col.key}" type="text" value="${escapeHtml(value)}" />`;
  return `<td data-label="${escapeHtml(col.label)}">${input}</td>`;
}

// data-label on every <td> drives the mobile stacked layout (see
// deklaracija.css) — table collapses to one block-row per field there,
// each cell showing its own column label via a ::before reading it.
function fieldRowHtml(f, columns, t) {
  const cells = columns.map((col) => cellHtml(col, f, t)).join('');
  return `<tr class="decl-row" data-field-id="${f.field_id}">${cells}</tr>`;
}

function render(data) {
  const t = LABELS[data.lang] || LABELS.sl;
  const fieldType = data.field_type === 'trajni_nasad' ? 'trajni_nasad' : 'polje';
  const columns = getColumns(t, data.year, fieldType);
  document.documentElement.lang = data.lang;
  document.title = `${t.title} — ${data.customer_name}`;

  const body = data.fields.length
    ? `
      <form id="declForm">
        <div class="decl-table-wrap">
          <table class="decl-table">
            <thead>
              <tr>${columns.map((c) => `<th>${escapeHtml(c.label)}</th>`).join('')}</tr>
            </thead>
            <tbody>
              ${data.fields.map((f) => fieldRowHtml(f, columns, t)).join('')}
            </tbody>
          </table>
        </div>
        <div class="decl-submit-bar">
          <button type="submit" class="btn btn-primary btn-block" id="submitBtn">
            <span class="btn-label">${t.submit}</span>
          </button>
        </div>
        <div id="declSuccess" class="alert alert-success" hidden role="status"></div>
        <div id="declError" class="alert alert-error" hidden role="alert"></div>
      </form>`
    : `<div class="decl-empty">${t.empty}</div>`;

  root.innerHTML = `
    <div class="decl-header">
      <img src="${LOGO_URL}" alt="Proagrar" width="160" height="54" />
      <h1 class="decl-title">${t.title}</h1>
      <p class="decl-sub">${escapeHtml(data.customer_name)} · ${data.year}</p>
    </div>
    ${body}`;

  const form = document.getElementById('declForm');
  if (form) {
    form.addEventListener('submit', (e) => onSubmit(e, t));
    form.addEventListener('keydown', onTableKeydown);
  }
  const table = document.querySelector('.decl-table');
  if (table) {
    setupFillHandle(table);
    setupComboInputs(table, data);
  }
}

// ── Excel-style "fill handle": drag the little square at the bottom-right
// corner of the active cell down through rows to copy its value into all
// of them — the one piece of "real spreadsheet" behaviour this table was
// still missing (Matej, 2026-12-04: compared against DataGridXL, which is
// paid). Desktop/mouse only — hidden below the phone breakpoint, where
// the table is a stack of per-field cards instead (see deklaracija.css).
function setupFillHandle(table) {
  let active = null; // the <td> currently focused (has the handle)

  table.addEventListener('focusin', (e) => {
    const cell = e.target.closest('td');
    if (!cell?.querySelector('input, select')) return;
    active?.classList.remove('decl-active');
    active = cell;
    active.classList.add('decl-active');
  });

  table.addEventListener('mousedown', (e) => {
    if (!active || e.target.closest('td') !== active) return;
    const rect = active.getBoundingClientRect();
    const onHandle = e.clientX > rect.right - 10 && e.clientY > rect.bottom - 10;
    if (!onHandle) return;
    e.preventDefault();

    const startRow = active.closest('tr');
    const tbody = table.querySelector('tbody');
    const rows = Array.from(tbody.children);
    const colIndex = Array.from(startRow.children).indexOf(active);
    const startIdx = rows.indexOf(startRow);
    const sourceField = active.querySelector('input, select');
    const value = sourceField.value;

    const rowAt = (clientX, clientY) => {
      const row = document.elementFromPoint(clientX, clientY)?.closest('tr');
      return row && row.parentElement === tbody ? rows.indexOf(row) : null;
    };

    const highlight = (endIdx) => {
      const [lo, hi] = startIdx <= endIdx ? [startIdx, endIdx] : [endIdx, startIdx];
      table.querySelectorAll('.decl-fill-target').forEach((el) => el.classList.remove('decl-fill-target'));
      for (let i = lo; i <= hi; i++) {
        if (i === startIdx) continue;
        rows[i].children[colIndex]?.classList.add('decl-fill-target');
      }
    };

    const onMove = (ev) => {
      const idx = rowAt(ev.clientX, ev.clientY);
      if (idx != null) highlight(idx);
    };
    const onUp = (ev) => {
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
      table.querySelectorAll('.decl-fill-target').forEach((el) => el.classList.remove('decl-fill-target'));
      const endIdx = rowAt(ev.clientX, ev.clientY) ?? startIdx;
      const [lo, hi] = startIdx <= endIdx ? [startIdx, endIdx] : [endIdx, startIdx];
      for (let i = lo; i <= hi; i++) {
        if (i === startIdx) continue;
        const field = rows[i].children[colIndex]?.querySelector('input, select');
        if (field) field.value = value;
      }
    };
    document.addEventListener('mousemove', onMove);
    document.addEventListener('mouseup', onUp);
  });
}

// Spreadsheet-like Enter-to-advance: moves focus to the same column one
// row down (not just "next focusable", so it actually follows the grid
// instead of jumping across a <select> in between). Falls through to the
// browser default (click/submit) on the very last row.
function onTableKeydown(e) {
  if (e.key !== 'Enter' || e.target.tagName === 'SELECT') return;
  const cell = e.target.closest('td');
  const row = e.target.closest('tr');
  if (!cell || !row) return;
  const cellIndex = Array.from(row.children).indexOf(cell);
  const nextRow = row.nextElementSibling;
  if (!nextRow) return;
  e.preventDefault();
  const nextField = nextRow.children[cellIndex]?.querySelector('input, select');
  nextField?.focus();
  if (nextField?.tagName === 'INPUT') nextField.select();
}

// Type-to-filter suggestions for Kultura/Sorta/Tip gnojila — same idea as
// the admin's own GERK search (attachGerkAutocomplete in app.js), reimplemented
// here since this page has no shared code with app.js. Free text is still
// accepted; the list is a shortcut, not a lock (fert_crop/fert_organic_fertilizer
// are the admin's own master lists — see get_field_declaration_form; "Sorta"
// has no master list anywhere, so its options are just what other customers
// have already typed).
function setupComboInputs(table, data) {
  const optionLists = {
    crop_options: Array.isArray(data.crop_options) ? data.crop_options : [],
    fertilizer_type_options: Array.isArray(data.fertilizer_type_options) ? data.fertilizer_type_options : [],
    variety_options: Array.isArray(data.variety_options) ? data.variety_options : [],
  };

  table.querySelectorAll('.decl-combo-input').forEach((input) => {
    const options = optionLists[input.dataset.options] || [];
    const list = input.nextElementSibling;
    if (!options.length || !list) return;

    const showMatches = () => {
      const q = input.value.trim().toLowerCase();
      const matches = (q ? options.filter((o) => o.toLowerCase().includes(q)) : options).slice(0, 30);
      if (!matches.length) { list.hidden = true; return; }
      list.innerHTML = matches.map((v) => `<li class="decl-combo-item">${escapeHtml(v)}</li>`).join('');
      list.hidden = false;
    };

    input.addEventListener('input', showMatches);
    input.addEventListener('focus', showMatches);
    input.addEventListener('blur', () => setTimeout(() => { list.hidden = true; }, 150));
    list.addEventListener('mousedown', (e) => {
      const item = e.target.closest('.decl-combo-item');
      if (!item) return;
      input.value = item.textContent;
      list.hidden = true;
    });
  });
}

async function onSubmit(e, t) {
  e.preventDefault();
  const submitBtn = document.getElementById('submitBtn');
  const successEl = document.getElementById('declSuccess');
  const errorEl = document.getElementById('declError');

  successEl.hidden = true;
  errorEl.hidden = true;
  submitBtn.disabled = true;
  submitBtn.querySelector('.btn-label').textContent = t.saving;

  const toBool = (v) => (v === '' ? null : v === 'true');
  const toNum = (v) => (v === '' ? null : Number(v));

  const declarations = Array.from(document.querySelectorAll('.decl-row')).map((row) => {
    const get = (key) => row.querySelector(`[data-key="${key}"]`)?.value ?? '';
    return {
      field_id: row.dataset.fieldId,
      crop_current: get('crop_current') || null,
      crop_next: get('crop_next') || null,
      variety: get('variety') || null,
      green_cover: toBool(get('green_cover')),
      straw_stays: toBool(get('straw_stays')),
      expected_yield_t_per_ha: toNum(get('expected_yield_t_per_ha')),
      organic_fertilizer_used: toBool(get('organic_fertilizer_used')),
      organic_fertilizer_type: get('organic_fertilizer_type') || null,
      organic_fertilizer_amount: toNum(get('organic_fertilizer_amount')),
      organic_fertilizer_unit: get('organic_fertilizer_unit') || null,
      regenerative_practices: toBool(get('regenerative_practices')),
    };
  });

  const { error } = await supabase.rpc('submit_field_declarations', {
    p_token: token,
    p_declarations: declarations,
  });

  submitBtn.disabled = false;
  submitBtn.querySelector('.btn-label').textContent = t.submit;

  if (error) {
    errorEl.textContent = t.error;
    errorEl.hidden = false;
  } else {
    successEl.textContent = t.success;
    successEl.hidden = false;
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }
}

async function init() {
  if (!token) {
    renderInvalidLink();
    return;
  }

  const { data, error } = await supabase.rpc('get_field_declaration_form', { p_token: token });

  if (error || !data) {
    renderInvalidLink();
    return;
  }

  render(data);
}

init();
