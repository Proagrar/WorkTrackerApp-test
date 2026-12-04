import { createClient } from 'https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2/+esm';
import { SUPABASE_URL, SUPABASE_ANON_KEY } from './config.js';

const supabase = createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

const LOGO_URL = 'https://proagrar.si/assets/img/Proagrar_LOGO2026-14.png';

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
    greenCover: 'Zelena gnojidba',
    strawStays: 'Slama ostane na polju',
    expectedYield: 'Pričakovan pridelek (t/ha)',
    organicFertilizerUsed: 'Organsko gnojilo',
    organicFertilizerType: 'Tip gnojila',
    organicFertilizerAmount: 'Količina',
    organicFertilizerUnit: 'Enota',
    cropCurrent: (y) => `Kultura ${y}`,
    cropNext: (y) => `Kultura ${y + 1}`,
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
    greenCover: 'Zelena gnojidba',
    strawStays: 'Slama ostaje na polju',
    expectedYield: 'Očekivani prinos (t/ha)',
    organicFertilizerUsed: 'Organsko gnojivo',
    organicFertilizerType: 'Tip gnojiva',
    organicFertilizerAmount: 'Količina',
    organicFertilizerUnit: 'Jedinica',
    cropCurrent: (y) => `Kultura ${y}`,
    cropNext: (y) => `Kultura ${y + 1}`,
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

function yesNoSelect(key, value, t) {
  return `
    <select class="field-select" data-key="${key}">
      <option value="">${t.dash}</option>
      <option value="true" ${value === true ? 'selected' : ''}>${t.yes}</option>
      <option value="false" ${value === false ? 'selected' : ''}>${t.no}</option>
    </select>`;
}

// data-label on every <td> drives the mobile stacked layout (see
// deklaracija.css) — table collapses to one block-row per field there,
// each cell showing its own column label via a ::before reading it.
function fieldRowHtml(f, year, t) {
  const meta = [f.cadastre_id, f.area_ha != null ? `${f.area_ha} ha` : null].filter(Boolean).join(' · ');
  return `
    <tr class="decl-row" data-field-id="${f.field_id}">
      <td data-label="GERK" class="decl-gerk-cell">
        <span class="decl-gerk-name">${escapeHtml(f.name)}</span>
        <span class="decl-gerk-meta">${escapeHtml(meta)}</span>
      </td>
      <td data-label="${escapeHtml(t.cropCurrent(year))}">
        <input class="field-input" data-key="crop_current" type="text" value="${escapeHtml(f.crop_current)}" />
      </td>
      <td data-label="${escapeHtml(t.cropNext(year))}">
        <input class="field-input" data-key="crop_next" type="text" value="${escapeHtml(f.crop_next)}" />
      </td>
      <td data-label="${t.greenCover}">${yesNoSelect('green_cover', f.green_cover, t)}</td>
      <td data-label="${t.strawStays}">${yesNoSelect('straw_stays', f.straw_stays, t)}</td>
      <td data-label="${t.expectedYield}">
        <input class="field-input" data-key="expected_yield_t_per_ha" type="number" step="0.01" min="0" inputmode="decimal" value="${f.expected_yield_t_per_ha ?? ''}" />
      </td>
      <td data-label="${t.organicFertilizerUsed}">${yesNoSelect('organic_fertilizer_used', f.organic_fertilizer_used, t)}</td>
      <td data-label="${t.organicFertilizerType}">
        <input class="field-input" data-key="organic_fertilizer_type" type="text" value="${escapeHtml(f.organic_fertilizer_type)}" />
      </td>
      <td data-label="${t.organicFertilizerAmount}">
        <input class="field-input" data-key="organic_fertilizer_amount" type="number" step="0.01" min="0" inputmode="decimal" value="${f.organic_fertilizer_amount ?? ''}" />
      </td>
      <td data-label="${t.organicFertilizerUnit}">
        <select class="field-select" data-key="organic_fertilizer_unit">
          <option value="">${t.dash}</option>
          <option value="t/ha" ${f.organic_fertilizer_unit === 't/ha' ? 'selected' : ''}>t/ha</option>
          <option value="m3/ha" ${f.organic_fertilizer_unit === 'm3/ha' ? 'selected' : ''}>m3/ha</option>
        </select>
      </td>
    </tr>`;
}

function render(data) {
  const t = LABELS[data.lang] || LABELS.sl;
  document.documentElement.lang = data.lang;
  document.title = `${t.title} — ${data.customer_name}`;

  const body = data.fields.length
    ? `
      <form id="declForm">
        <div class="decl-table-wrap">
          <table class="decl-table">
            <thead>
              <tr>
                <th>GERK</th>
                <th>${t.cropCurrent(data.year)}</th>
                <th>${t.cropNext(data.year)}</th>
                <th>${t.greenCover}</th>
                <th>${t.strawStays}</th>
                <th>${t.expectedYield}</th>
                <th>${t.organicFertilizerUsed}</th>
                <th>${t.organicFertilizerType}</th>
                <th>${t.organicFertilizerAmount}</th>
                <th>${t.organicFertilizerUnit}</th>
              </tr>
            </thead>
            <tbody>
              ${data.fields.map((f) => fieldRowHtml(f, data.year, t)).join('')}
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
    const get = (key) => row.querySelector(`[data-key="${key}"]`).value;
    return {
      field_id: row.dataset.fieldId,
      crop_current: get('crop_current') || null,
      crop_next: get('crop_next') || null,
      green_cover: toBool(get('green_cover')),
      straw_stays: toBool(get('straw_stays')),
      expected_yield_t_per_ha: toNum(get('expected_yield_t_per_ha')),
      organic_fertilizer_used: toBool(get('organic_fertilizer_used')),
      organic_fertilizer_type: get('organic_fertilizer_type') || null,
      organic_fertilizer_amount: toNum(get('organic_fertilizer_amount')),
      organic_fertilizer_unit: get('organic_fertilizer_unit') || null,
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
