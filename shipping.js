import { createClient } from 'https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2/+esm';
import { SUPABASE_URL, SUPABASE_ANON_KEY } from './config.js';

// "Sledenje naročilom" (admin-only tab) — track which sample (a GERK's
// segment == one delovni_nalogi_vzorci row) has been packed into which
// physical box, and send a box off to the lab. Own client and state, same
// reasoning as planning.js/fertilization.js: app.js is already huge and
// only needs to show/hide #panelSledenje. Data: sample_boxes +
// delovni_nalogi_vzorci.box_id (supabase/migration_sample_boxes.sql).
const supabase = createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

// SheetJS, loaded only when the Eurofins export actually runs — same lazy
// pattern as fertilization.js's own loadSheetJs (own copy, not worth
// importing across modules for one tiny loader).
const SHEETJS_URL = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs';
let XLSX = null;
async function loadSheetJs() {
  if (!XLSX) XLSX = await import(SHEETJS_URL);
  return XLSX;
}

const els = {
  tab: document.getElementById('tabSledenje'),
  subnavBtns: document.querySelectorAll('[data-sled-view]'),
  viewOrders: document.getElementById('sledViewOrders'),
  viewSegments: document.getElementById('sledViewSegments'),
  toolbarOrders: document.getElementById('sledToolbarOrders'),
  toolbarSegments: document.getElementById('sledToolbarSegments'),
  orderSearch: document.getElementById('sledOrderSearch'),
  orderRows: document.getElementById('sledOrderRows'),
  selectAllCb: document.getElementById('sledSelectAllCb'),
  selectionBar: document.getElementById('sledSelectionBar'),
  statusFilterBtn: document.getElementById('sledStatusFilterBtn'),
  statusFilterMenu: document.getElementById('sledStatusFilterMenu'),
  invoiceStatusFilterBtn: document.getElementById('sledInvoiceStatusFilterBtn'),
  invoiceStatusFilterMenu: document.getElementById('sledInvoiceStatusFilterMenu'),
  invoiceStatusSelectAllCb: document.getElementById('sledInvoiceStatusSelectAllCb'),
  orderModal: document.getElementById('sledOrderModal'),
  orderModalClose: document.getElementById('sledOrderModalClose'),
  orderModalTitle: document.getElementById('sledOrderModalTitle'),
  orderGerks: document.getElementById('sledOrderGerks'),
  orderBoxesWrap: document.getElementById('sledOrderBoxesWrap'),
  orderBoxRows: document.getElementById('sledOrderBoxRows'),
  segSearchSeg: document.getElementById('sledSegSearchSeg'),
  segSearchGerk: document.getElementById('sledSegSearchGerk'),
  segSearchStranka: document.getElementById('sledSegSearchStranka'),
  segHead: document.getElementById('sledSegHead'),
  segRows: document.getElementById('sledSegRows'),
  segStatusFilterBtn: document.getElementById('sledSegStatusFilterBtn'),
  segStatusFilterMenu: document.getElementById('sledSegStatusFilterMenu'),
  segShipDateFrom: document.getElementById('sledSegShipDateFrom'),
  segShipDateTo: document.getElementById('sledSegShipDateTo'),
  segHideBoxedCb: document.getElementById('sledSegHideBoxedCb'),
  segSelectAllCb: document.getElementById('sledSegSelectAllCb'),
  segSelectionBar: document.getElementById('sledSegSelectionBar'),
  viewBoxes: document.getElementById('sledViewBoxes'),
  toolbarBoxes: document.getElementById('sledToolbarBoxes'),
  boxSearch: document.getElementById('sledBoxSearch'),
  boxRows: document.getElementById('sledBoxRows'),
  boxSelectAllCb: document.getElementById('sledBoxSelectAllCb'),
  boxSelectionBar: document.getElementById('sledBoxSelectionBar'),
  boxModal: document.getElementById('sledBoxModal'),
  boxModalClose: document.getElementById('sledBoxModalClose'),
  boxModalTitle: document.getElementById('sledBoxModalTitle'),
  sendDateModal: document.getElementById('sledSendDateModal'),
  sendDateModalClose: document.getElementById('sledSendDateModalClose'),
  sendDateInput: document.getElementById('sledSendDateInput'),
  sendDateCancelBtn: document.getElementById('sledSendDateCancelBtn'),
  sendDateConfirmBtn: document.getElementById('sledSendDateConfirmBtn'),
  boxContentRows: document.getElementById('sledBoxContentRows'),
  viewInvoices: document.getElementById('sledViewInvoices'),
  invoicesBody: document.getElementById('sledInvoicesBody'),
  invoicesSummary: document.getElementById('sledInvoicesSummary'),
  invoicesRefreshBtn: document.getElementById('sledInvoicesRefreshBtn'),
  invoicesDatalist: document.getElementById('sledInvoicesDatalist'),
  viewNarocila: document.getElementById('sledViewNarocila'),
  narRows: document.getElementById('sledNarRows'),
  narSearch: document.getElementById('sledNarSearch'),
  narStatusFilter: document.getElementById('sledNarStatusFilter'),
  narAddBtn: document.getElementById('sledNarAddBtn'),
  narModal: document.getElementById('sledNarocilaModal'),
  narModalClose: document.getElementById('sledNarocilaModalClose'),
  narModalTitle: document.getElementById('sledNarocilaModalTitle'),
  narForm: document.getElementById('sledNarocilaForm'),
  narStrankaInput: document.getElementById('sledNarStrankaInput'),
  narStrankaId: document.getElementById('sledNarStrankaId'),
  narStrankaSuggestions: document.getElementById('sledNarStrankaSuggestions'),
  narTipSel: document.getElementById('sledNarTipSel'),
  narOpisInput: document.getElementById('sledNarOpisInput'),
  narPaketInput: document.getElementById('sledNarPaketInput'),
  narCenaInput: document.getElementById('sledNarCenaInput'),
  narGerksList: document.getElementById('sledNarGerksList'),
  narAddGerkBtn: document.getElementById('sledNarAddGerkBtn'),
  narGerkPasteInput: document.getElementById('sledNarGerkPaste'),
  narGerkPasteBtn: document.getElementById('sledNarGerkPasteBtn'),
  narFormError: document.getElementById('sledNarFormError'),
  narFormSuccess: document.getElementById('sledNarFormSuccess'),
  narCancelBtn: document.getElementById('sledNarCancelBtn'),
  narSaveBtn: document.getElementById('sledNarSaveBtn'),
  narConfirmModal: document.getElementById('sledNarocilaConfirmModal'),
  narConfirmModalClose: document.getElementById('sledNarocilaConfirmModalClose'),
  narConfirmTitle: document.getElementById('sledNarocilaConfirmModalTitle'),
  narConfirmWho: document.getElementById('sledNarocilaConfirmWho'),
  narConfirmText: document.getElementById('sledNarocilaConfirmText'),
  narConfirmSmsBtn: document.getElementById('sledNarocilaConfirmSmsBtn'),
  narConfirmEmailBtn: document.getElementById('sledNarocilaConfirmEmailBtn'),
};

// Same controlled list as app.js's SAMPLE_ACTIONS (sampling_note) — small
// local copy, same reasoning as the modal-animation/icon helpers above
// (not worth importing across modules for one array).
const SAMPLE_ACTIONS = ['ne pobereš', 'Zavržen', 'združi', 'združi_1', 'združi_2', 'združi_3', 'združi_4', 'združi_5', 'združi_6', 'združi_7', 'združi_8', 'združi_9', 'združi_10'];

let orders = [];
let boxes = [];
let narocila = [];
let narCustomers = []; // standalone customers fetch (incl. phone/email/address) for the stranka picker — narocila can exist before any delovni_nalog does
let narEditingId = null; // id of the naročilo being edited, or null while creating a new one
let narConfirmNarociloId = null; // which naročilo #sledNarocilaConfirmModal is currently open for
let mmInvoiceById = {}; // minimax_racun_id -> mm_issued_invoices row (admin-only read) — real Osnutek/Izdan/Plačan status
let currentOrderId = null;
let selectedOrderIds = new Set();
let selectedSegIds = new Set(); // Segmenti view — sample (delovni_nalogi_vzorci) ids
let selectedBoxIds = new Set(); // Škatle view — sample_boxes ids
// Default (Matej, 2026-11-06): Izvedeno + Delno prejeta analiza + Analiza
// prejeta — the ones actually worth watching day to day; everything else
// requires explicitly widening the filter. Seeded from the checkboxes'
// own `checked` attribute in app.html, not hardcoded here, so the two
// stay in sync by construction.
let sledStatusFilterValues = new Set([...document.querySelectorAll('.sled-status-filter-cb:checked')].map(cb => cb.value));
let sledInvoiceStatusFilterValues = new Set([...document.querySelectorAll('.sled-invoice-status-filter-cb:checked')].map(cb => cb.value));
let sledSegStatusFilterValues = new Set([...document.querySelectorAll('.sled-seg-status-filter-cb:checked')].map(cb => cb.value));
let segSortKey = 'nalog';
let segSortDir = 'desc';
const textCollator = new Intl.Collator('sl', { numeric: true, sensitivity: 'base' });

function esc(value) {
  return String(value ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function customerName(c) {
  return c ? (c.naziv || c.company_name || '—') : '—';
}
function fmtDate(iso) {
  if (!iso) return '—';
  const d = new Date(iso);
  return `${d.getDate()}. ${d.getMonth() + 1}. ${d.getFullYear()}`;
}
// d. m. yyyy for a plain DATE column (analysis_date) —
// split the string directly instead of `new Date(iso)`, which parses a
// bare date as UTC midnight and can shift a day under local time.
function fmtPlainDate(isoDate) {
  if (!isoDate) return '—';
  const [y, m, d] = isoDate.split('-');
  return `${parseInt(d, 10)}. ${parseInt(m, 10)}. ${y}`;
}
function earliest(dates) { return dates.length ? dates.slice().sort()[0] : null; }
function latest(dates) { return dates.length ? dates.slice().sort().at(-1) : null; }
// A box marked "Poslano" with today's own date hasn't necessarily left the
// building yet (the courier picks up later in the day) — shown as "Se
// pošlje danes" instead, so office staff don't read it as already gone;
// from tomorrow the same box reads "Poslano" again automatically, no
// write needed (Matej, 2026-12-01). Display text only — box.status/the
// order's own 'Poslani' pipeline label are unchanged, so filtering by
// status still works.
function sentStatusText(sentAt) {
  if (!sentAt) return 'Poslano';
  return new Date(sentAt).toLocaleDateString('en-CA') === new Date().toLocaleDateString('en-CA') ? 'Se pošlje danes' : 'Poslano';
}
// Same swap for an order's own aggregated 'Poslani' status — the order
// becomes fully "Poslani" the moment its LAST segment gets sent, so that
// segment's own sent_at is the relevant date for the whole order.
function orderDisplayLabel(order, label) {
  if (label !== 'Poslani') return label;
  return sentStatusText(latest(allSegments(order).map(s => s.sample_boxes?.sent_at).filter(Boolean)));
}
// Export filenames default to the shipment's own sent_at date, not the
// export's own date (Matej, 2026-11-30) — a box exported days after it was
// actually sent should still be named for when it shipped. Several boxes
// at once use the latest of their sent_at dates; a box not yet sent falls
// back to today.
function shipmentDateForFilename(boxList) {
  const sentDates = boxList.map(b => b.sent_at).filter(Boolean);
  const d = latest(sentDates);
  return (d ? new Date(d) : new Date()).toLocaleDateString('en-CA');
}

// Same fade/slide modal open-close as app.js's showModalAnimated/
// hideModalAnimated — small local copy, not worth importing across modules
// for four lines (same reasoning as planning.js).
const MODAL_CLOSE_MS = 300;
function showModal(el) {
  el.hidden = false;
  requestAnimationFrame(() => requestAnimationFrame(() => el.classList.add('modal-backdrop--visible')));
}
function hideModal(el) {
  el.classList.remove('modal-backdrop--visible');
  setTimeout(() => { el.hidden = true; }, MODAL_CLOSE_MS);
}

// Same two icons as app.js's WLG_SEL_ICON_CLOSE/WLG_SEL_ICON_DOWNLOAD —
// small local copy for the same reason as the modal helpers above.
const SEL_ICON_CLOSE = `<svg width="16" height="16" viewBox="0 0 20 20" fill="none" aria-hidden="true"><line x1="4" y1="4" x2="16" y2="16" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"/><line x1="16" y1="4" x2="4" y2="16" stroke="currentColor" stroke-width="1.75" stroke-linecap="round"/></svg>`;
const SEL_ICON_DOWNLOAD = `<svg width="16" height="16" viewBox="0 0 20 20" fill="none" aria-hidden="true"><path d="M10 3v9m0 0-3.5-3.5M10 12l3.5-3.5M4 14v1.5A1.5 1.5 0 0 0 5.5 17h9a1.5 1.5 0 0 0 1.5-1.5V14" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
const SEL_ICON_PRINT = `<svg width="16" height="16" viewBox="0 0 20 20" fill="none" aria-hidden="true"><path d="M6 7V3.5h8V7M6 14.5H4.5A1.5 1.5 0 0 1 3 13V9a1.5 1.5 0 0 1 1.5-1.5h11A1.5 1.5 0 0 1 17 9v4a1.5 1.5 0 0 1-1.5 1.5H14M6 12h8v4.5H6z" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round"/></svg>`;

function csvField(value) {
  const s = value == null ? '' : String(value);
  return /[;"\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}
function downloadTextFile(filename, content, mimeType) {
  const blob = new Blob([content], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

// ── Data ─────────────────────────────────────────────────────────
const LAB_COLS = 'id, lab_sample_code, analysis_date, ph_kcl, ka, caco3_pct, humus_pct, no3_no2_n, p2o5, k2o, mg, na, zn, cu, mn, salts_pct, so4_s, fe, notes';

async function loadAll() {
  els.orderRows.innerHTML = `<tr><td colspan="12" class="fert-empty">Nalaganje …</td></tr>`;
  const [
    { data: orderData, error: orderError },
    { data: boxData, error: boxError },
    { data: mmInvoiceRows },
    { data: mmInvoiceLineRows },
    { data: mmCustomerRows },
    { data: narData },
    { data: narCustomerRows },
  ] = await Promise.all([
    supabase.from('delovni_nalogi')
      .select(`id, stevilka, status, ustvarjen, deleted_at, datum_vzorcenja,
        zakljucen_brez_racuna_at, opomba_zakljucek, stranka_id, narocilo_id,
        customers(naziv, company_name, contact_name, minimax_customer_id, vat_number), profiles(full_name),
        delovni_nalogi_gerki(id, gerk_code, kolicina_ha, field_id, fields(name),
          delovni_nalogi_vzorci(id, sample_no, box_id, sampling_note, area_ha, sample_boxes(id, label, status, sent_at), lab_soil_result(${LAB_COLS}))),
        delovni_nalogi_racuni(id, stevilka_racuna, rezim, delez_odstotek, opomba, racun_zahtevan_at,
          minimax_racun_id, minimax_racun_stevilka, minimax_racun_status, racun_napaka,
          delovni_nalogi_racuni_gerki(delovni_nalog_gerk_id))`)
      .is('deleted_at', null)
      .order('ustvarjen', { ascending: false }),
    supabase.from('sample_boxes').select('*').order('created_at', { ascending: false }),
    // Admin-only RLS — a non-admin session just gets an empty result. The
    // extra fields beyond the original 4 (document_type/customer_*/dates/
    // invoice_value) feed the "Računi" matching screen below — one fetch
    // serves both instead of querying this table twice.
    supabase.from('mm_issued_invoices')
      .select('minimax_id, document_status, payment_status, year, invoice_number, document_type, customer_id, customer_name, date_issued, date_transaction, invoice_value'),
    // Admin-only RLS (supabase/migration_admin_read_mm_issued_invoice_rows.sql,
    // run by hand — same "grant + policy" pattern as mm_issued_invoices
    // itself) — invoice line items, used to match a row's quantity against
    // a work order's hectares, same signal Link-WorkOrdersToInvoices.js uses.
    supabase.from('mm_issued_invoice_rows').select('issued_invoice_id, quantity, item_name').eq('is_current', true),
    supabase.from('mm_customers').select('minimax_id, name, vat_identification_number, tax_number'),
    supabase.from('narocila')
      .select(`id, stevilka, stranka_id, tip_storitve, opis, paket, cena, status, sent_at, sent_via, confirmed_at, created_at,
        customers(naziv, company_name, contact_name, phone, email, address_street, address_city, address_post_code, country, vat_number),
        narocila_gerki(id, gerk_code, kolicina_ha, lokacija)`)
      .order('created_at', { ascending: false }),
    // Standalone fetch (not joined off delovni_nalogi, unlike the customers
    // above) — a naročilo's stranka picker needs every customer, including
    // ones with no delovni_nalog yet at all.
    supabase.from('customers')
      .select('id, naziv, company_name, contact_name, phone, email, address_street, address_city, address_post_code, country, vat_number')
      .is('deleted_at', null)
      .order('naziv'),
  ]);
  const error = orderError || boxError;
  if (error) {
    els.orderRows.innerHTML = `<tr><td colspan="12" class="fert-empty fert-error">Napaka pri nalaganju: ${esc(error.message)}</td></tr>`;
    return;
  }
  orders = orderData ?? [];
  boxes = boxData ?? [];
  narocila = narData ?? [];
  narCustomers = narCustomerRows ?? [];
  mmInvoiceById = Object.fromEntries((mmInvoiceRows ?? []).map((inv) => [inv.minimax_id, inv]));
  buildInvoiceMatchIndex(mmInvoiceRows ?? [], mmInvoiceLineRows ?? [], mmCustomerRows ?? []);
  for (const id of selectedOrderIds) if (!orders.some(o => o.id === id)) selectedOrderIds.delete(id);
  for (const id of rejectedOrderIds) if (!orders.some(o => o.id === id)) rejectedOrderIds.delete(id);
  const allSegIds = new Set(allSegmentRows().map(r => r.sample.id));
  for (const id of selectedSegIds) if (!allSegIds.has(id)) selectedSegIds.delete(id);
  renderOrders();
  renderSegmentRows();
  renderBoxesList();
  renderInvoiceMatches();
  renderNarocila();
  updateSledSelectionBar();
  updateSledSegSelectionBar();
}

// ── Sample-pipeline status ────────────────────────────────────────
// Statuses deliberately link up with the work order's own status (Matej,
// 2026-11-06): Plan/V delu are shown as-is (nothing to track yet); once
// the order is Izvedeno (or already invoiced), the label switches to this
// packing/shipping/lab pipeline, driven purely by the segments' own
// box_id/box.status/lab_soil_result — nothing stored on the order itself.
function allSegments(order) {
  return (order.delovni_nalogi_gerki || []).flatMap(g =>
    (g.delovni_nalogi_vzorci || []).map(s => ({ ...s, gerk_code: g.gerk_code })));
}
function segmentBoxed(seg) { return !!seg.box_id; }
function segmentSent(seg) { return seg.sample_boxes?.status === 'Poslano'; }
function segmentHasResult(seg) { return !!seg.lab_soil_result?.length; }
function segmentSkipped(seg) { return seg.sampling_note === 'ne pobereš'; }

// "Datum vzorčenja" = when work on this order's first field actually
// began — stored on delovni_nalogi.datum_vzorcenja, kept in sync by a DB
// trigger (see migration_datum_vzorcenja.sql) rather than recomputed here.
function firstFieldStart(order) {
  return order.datum_vzorcenja || null;
}

const PIPELINE_BADGE = {
  'Plan': 'fert-badge--neutral',
  'V delu': 'fert-badge--warn',
  'Izvedeno': 'fert-badge--neutral',
  'Paket v pripravi': 'fert-badge--warn',
  'Poslani': 'fert-badge--sent',
  'Delno prejeta analiza': 'fert-badge--warn',
  'Analiza prejeta': 'fert-badge--ok',
};

// Full start-to-finish ladder, in order — the stepper below always has
// this many segments ("št. stageov prilagodi številu statusov"), filled
// up to and including the current status's position. "Pakiranje vzorcev"
// and "Pripravljeni na pošiljanje" were merged into one "Paket v pripravi"
// (Matej, 2026-11-19) — partially vs. fully boxed wasn't a distinction
// worth a whole extra status.
const STATUS_SEQUENCE = [
  'Plan', 'V delu', 'Izvedeno', 'Paket v pripravi', 'Poslani', 'Delno prejeta analiza', 'Analiza prejeta',
];

function statusStepperSvg(label) {
  const n = STATUS_SEQUENCE.length;
  const idx = STATUS_SEQUENCE.indexOf(label);
  const filled = idx >= 0 ? idx + 1 : 0;
  const w = 10, gap = 2, h = 7;
  const totalW = n * w + (n - 1) * gap + 1;
  const rects = STATUS_SEQUENCE.map((_, i) => {
    const x = (i * (w + gap) + 0.5).toFixed(1);
    return i < filled
      ? `<rect x="${x}" y="0.5" width="${w}" height="${h}" rx="1.5" fill="#378ADD"/>`
      : `<rect x="${x}" y="0.5" width="${w}" height="${h}" rx="1.5" fill="#8C8C8C" fill-opacity="0.3" stroke="#8C8C8C"/>`;
  }).join('');
  return `<svg width="${totalW}" height="8" viewBox="0 0 ${totalW} 8" class="sled-status-stepper" role="img" aria-label="${esc(label)} (${filled}/${n})"><title>${esc(label)} (${filled}/${n})</title>${rects}</svg>`;
}

function orderStatusLabel(order) {
  // Plan: nothing sampling-related to show yet — the order's own status IS
  // the status. Unlike V delu below, a Plan order never has real segments
  // yet (they're only created once the order moves into V delu), so there's
  // nothing to gain from running the pipeline check for it.
  if (order.status === 'Plan') return order.status;
  // A segment marked "ne vzorčimo" never gets a box/result and shouldn't
  // hold the whole order back — it's excluded from the pipeline entirely
  // (Matej, 2026-11-06): "Analiza prejeta" only needs every SAMPLED
  // segment to have a result, not literally every segment on the order.
  const segs = allSegments(order).filter(s => !segmentSkipped(s));
  if (!segs.length) return order.status;
  const n = segs.length;
  const results = segs.filter(segmentHasResult).length;
  if (results === n) return 'Analiza prejeta';
  if (results > 0) return 'Delno prejeta analiza';
  const sent = segs.filter(segmentSent).length;
  if (sent === n) return 'Poslani';
  const boxed = segs.filter(segmentBoxed).length;
  if (boxed > 0) return 'Paket v pripravi';
  // Nothing boxed/sent/resulted yet — the order's own status stands, but a
  // multi-day sampling run often has already-sampled segments on a work
  // order that's still "V delu" overall (remaining GERKs not done yet) —
  // those need to show up here too, not just once the WHOLE order wraps up
  // (Matej, 2026-12-07: had segments ready to box/send that were invisible
  // because their order wasn't "Izvedeno" yet). Izdan Račun reads as
  // Izvedeno (invoicing doesn't gate the sampling pipeline either way).
  return order.status === 'Izdan Račun' ? 'Izvedeno' : order.status;
}

// Invoice/payment status (Matej, 2026-11-09) — a second, independent line
// shown next to the sample-pipeline status above: Račun ni izdan / Osnutek
// računa / Račun izdan / Račun plačan. Izdan/Plačan come from the live
// Minimax mirror (mm_issued_invoices.payment_status), not just whatever
// this app last wrote — a payment made directly in Minimax shows up here
// without any app-side action. The "Pripravi račun" trigger itself lives
// in the main Delovni Nalogi list now, not here — this is read-only status.
// How long to still trust this app's own last-written status after a
// request when the mirror hasn't caught up yet — the miniMax sync runs on
// its own schedule (roughly every 2h, see "Minimax osvezitev"), so a
// request younger than this is just sync lag, not necessarily wrong.
const MINIMAX_MIRROR_GRACE_MS = 6 * 60 * 60 * 1000;

// Multi/partial invoice support (16.11.2026) — an order's old single flat
// minimax_racun_*/racun_* columns are gone; every invoice REQUEST is now
// its own row in delovni_nalogi_racuni (nested in the loadAll() select
// above), locked to one "rezim" per order ('gerki' = covers specific GERK
// lines via its own delovni_nalogi_racuni_gerki junction rows, 'odstotek' =
// covers a percentage of the whole order, no GERK subset at all). An order
// can have several racun rows over time — the status/action cells below
// render one line per row instead of one fixed status for the whole order.
function racuniOf(order) { return order.delovni_nalogi_racuni || []; }
function rezimLocked(order) {
  const r = racuniOf(order);
  return r.length ? r[0].rezim : null;
}
function invoicedGerkIds(order) {
  const ids = new Set();
  for (const r of racuniOf(order)) for (const g of (r.delovni_nalogi_racuni_gerki || [])) ids.add(g.delovni_nalog_gerk_id);
  return ids;
}
function remainingHa(order) {
  const invoiced = invoicedGerkIds(order);
  return (order.delovni_nalogi_gerki || []).reduce((s, g) => invoiced.has(g.id) ? s : s + (Number(g.kolicina_ha) || 0), 0);
}
function remainingPercent(order) {
  const used = racuniOf(order).filter(r => r.rezim === 'odstotek').reduce((s, r) => s + (Number(r.delez_odstotek) || 0), 0);
  return Math.max(0, 100 - used);
}
// Whether "+ nov račun" should still show at all — true for an order with
// no racun rows yet (nothing requested) or one that hasn't covered its
// full ha/100% yet under its locked rezim.
function hasRemainingToInvoice(order) {
  return rezimLocked(order) === 'odstotek' ? remainingPercent(order) > 0.001 : remainingHa(order) > 0.001;
}
// One racun row's status label — same shape invoiceStatusLabel used to
// compute for the whole order, now per-row (a row with no minimax_racun_id
// yet is either pending or errored, handled by invoiceRowActionIcon instead
// of a status label at all, same as before).
function racunStatusLabel(racun) {
  if (racun.minimax_racun_id) {
    const inv = mmInvoiceById[racun.minimax_racun_id];
    if (inv) {
      if (inv.document_status === 'O') return 'Osnutek računa';
      if (inv.payment_status === 'Placan') return 'Račun plačan';
      return 'Račun izdan';
    }
    // Mirror has no row for this id at all. Past the grace window that's
    // not just sync lag — the mirror purges any invoice no longer in
    // Minimax's own full list on every sync (Matej, 2026-11-11), so a
    // missing row this old means the invoice was deleted directly in
    // Minimax and this app's own racun_* fields are now stale (Matej,
    // 2026-11-12: DN 139/Andrej Žura — ERP said "Račun izdan", Minimax had
    // nothing). Trusting minimax_racun_status here would repeat that.
    const requestedAt = racun.racun_zahtevan_at ? new Date(racun.racun_zahtevan_at).getTime() : 0;
    const freshEnough = requestedAt && (Date.now() - requestedAt) < MINIMAX_MIRROR_GRACE_MS;
    if (!freshEnough) return 'Preveri v Minimaxu';
  }
  if (racun.minimax_racun_status === 'izstavljen') return 'Račun izdan';
  if (racun.minimax_racun_status === 'storniran') return 'Račun storniran';
  if (racun.minimax_racun_status === 'osnutek') return 'Osnutek računa';
  return 'Račun ni izdan';
}
// Whole-order status, kept for the invoice-status FILTER dropdown only
// (one value per order there, same UX as before) — the most "active" row
// wins, or the terminal/zero-request labels when there's nothing to pick.
function invoiceStatusLabel(order) {
  if (order.zakljucen_brez_racuna_at) return 'Zaključeno brez računa';
  const rows = racuniOf(order);
  if (!rows.length) return 'Račun ni izdan';
  const PRIORITY = ['Preveri v Minimaxu', 'Osnutek računa', 'Račun izdan', 'Račun plačan', 'Račun storniran'];
  const labels = rows.map(racunStatusLabel);
  for (const p of PRIORITY) if (labels.includes(p)) return p;
  return labels[0];
}
// Which actual Minimax invoice a racun row's draft/invoice became (Matej,
// 2026-11-12: "kateri račun je bil narejen iz naloga") — same "YYYY-NNN"
// label Minimax itself uses (and the same convention the external
// Nalogi_povezovanje reconciliation report already uses). Needs the mirror
// row (mmInvoiceById); a brand-new draft the mirror hasn't synced yet has
// no number to show.
function invoiceNumberLabel(racun) {
  const inv = racun.minimax_racun_id ? mmInvoiceById[racun.minimax_racun_id] : null;
  return (inv?.year && inv?.invoice_number) ? `${inv.year}-${inv.invoice_number}` : null;
}
// Minimax's own invoice-view page — confirmed live 2026-11-12 against two
// real invoices (Matej pasted both URLs): iracid is exactly minimax_id/
// minimax_racun_id, pgat=pgatv is just a fixed view-mode flag. Works off
// minimax_racun_id alone, so the link shows even before the mirror has
// synced the row invoiceNumberLabel needs.
function minimaxInvoiceUrl(racun) {
  return racun.minimax_racun_id
    ? `https://moj.minimax.si/SI/VA/WebUI/IzdanRacun/IzdanRacunView.aspx?iracid=${racun.minimax_racun_id}&pgat=pgatv`
    : null;
}
const INVOICE_BADGE = {
  'Račun ni izdan': 'fert-badge--neutral',
  'Osnutek računa': 'fert-badge--warn',
  'Račun izdan': 'fert-badge--sent',
  'Račun plačan': 'fert-badge--ok',
  'Račun storniran': 'fert-badge--neutral',
  'Zaključeno brez računa': 'fert-badge--neutral',
  'Preveri v Minimaxu': 'fert-badge--danger',
};

// One line per racun row (badge + number/link), used by renderOrders()
// instead of a single status for the whole order.
function invoiceStatusCellHtml(order) {
  if (order.zakljucen_brez_racuna_at) {
    const cls = INVOICE_BADGE['Zaključeno brez računa'];
    const title = order.opomba_zakljucek ? ` title="${esc(order.opomba_zakljucek)}"` : '';
    return `<span class="fert-badge ${cls}"${title}>Zaključeno brez računa</span>`;
  }
  const rows = racuniOf(order);
  if (!rows.length) return `<span class="fert-badge ${INVOICE_BADGE['Račun ni izdan']}">Račun ni izdan</span>`;
  return rows.map(r => {
    const label = racunStatusLabel(r);
    const cls = INVOICE_BADGE[label] ?? 'fert-badge--neutral';
    const num = invoiceNumberLabel(r);
    const url = minimaxInvoiceUrl(r);
    const tag = r.rezim === 'odstotek' ? `${r.delez_odstotek}%` : `#${r.stevilka_racuna}`;
    const numHtml = num
      ? ` <span class="sled-invoice-num">${url ? `<a href="${esc(url)}" target="_blank" rel="noopener" class="sled-invoice-link" title="Odpri račun v Minimaxu">${esc(num)} 🔗</a>` : esc(num)}</span>`
      : '';
    return `<div class="sled-racun-line"><span class="fert-badge ${cls}" title="Račun ${esc(tag)}">${esc(tag)} · ${esc(label)}</span>${numHtml}</div>`;
  }).join('');
}

// Icon-only trigger/retry/cancel (Matej, 2026-11-09: "samo ikono") — this
// tab is already admin-only at the app.js level (the tab button itself is
// hidden otherwise), so no separate admin check here. The actual write
// logic (review modal, retry, cancel) lives in app.js — reached through
// the window.* bridge it sets up — so it stays the single source of truth
// for what "Pripravi račun" actually does, not duplicated here.
// One icon per ACTIONABLE racun row (pending → cancel, errored → retry),
// plus a trailing "+" trigger if there's still something left to invoice —
// an order can show several icons stacked now, not just one.
function invoiceActionCellHtml(order) {
  if (order.zakljucen_brez_racuna_at) {
    const title = order.opomba_zakljucek ? `Zaključeno brez računa: ${order.opomba_zakljucek} — klikni za preklic` : 'Zaključeno brez računa — klikni za preklic';
    return `<button type="button" class="wo-invoice-btn wo-invoice-btn--pending" data-action="sled-invoice-cancel-no-invoice" data-id="${esc(order.id)}" title="${esc(title)}" aria-label="Zaključeno brez računa, prekliči">↺</button>`;
  }
  const icons = [];
  for (const r of racuniOf(order)) {
    if (r.racun_napaka) {
      icons.push(`<button type="button" class="wo-invoice-btn wo-invoice-btn--error" data-action="sled-invoice-retry" data-racun-id="${esc(r.id)}" title="${esc(r.racun_napaka)} — klikni za ponovni poskus" aria-label="Napaka pri računu, ponovno poskusi">⚠</button>`);
    } else if (r.racun_zahtevan_at && !r.minimax_racun_id) {
      icons.push(`<button type="button" class="wo-invoice-btn wo-invoice-btn--pending" data-action="sled-invoice-cancel" data-racun-id="${esc(r.id)}" title="Račun v pripravi — klikni za preklic" aria-label="Račun v pripravi, prekliči">⏳</button>`);
    }
  }
  // 'V delu' included (Matej, 2026-12-01): partial invoicing (by GERK or
  // by percentage) already exists specifically for billing work that
  // isn't fully done yet — gating the button on Izvedeno defeated that,
  // forcing an invoice for a still-in-progress order to be made by hand
  // directly in Minimax instead (nalog 138, Janez Colnar).
  const eligible = (order.status === 'V delu' || order.status === 'Izvedeno' || order.status === 'Izdan Račun') && !order.deleted_at && hasRemainingToInvoice(order);
  if (eligible) {
    icons.push(`<button type="button" class="wo-invoice-btn" data-action="sled-invoice-request" data-id="${esc(order.id)}" title="${racuniOf(order).length ? 'Pripravi nov račun' : 'Pripravi račun'}" aria-label="Pripravi račun">🧾</button>`);
  }
  return icons.map(i => `<div class="sled-racun-line">${i}</div>`).join('');
}

// ── Status filter (multi-select — same button+checklist pattern as the
// Delovni Nalogi list's own woStatusFilterBtn/woStatusFilterMenu) ──────
function updateStatusFilterBtnLabel() {
  const n = sledStatusFilterValues.size;
  els.statusFilterBtn.textContent = n === 0 ? 'Vsi statusi' : n === 1 ? [...sledStatusFilterValues][0] : `${n} statusi`;
}
els.statusFilterBtn.addEventListener('click', e => {
  e.stopPropagation();
  els.statusFilterMenu.hidden = !els.statusFilterMenu.hidden;
});
els.statusFilterMenu.addEventListener('click', e => e.stopPropagation());
document.addEventListener('click', () => { els.statusFilterMenu.hidden = true; });
els.statusFilterMenu.querySelectorAll('.sled-status-filter-cb').forEach(cb => {
  cb.addEventListener('change', () => {
    if (cb.checked) sledStatusFilterValues.add(cb.value);
    else sledStatusFilterValues.delete(cb.value);
    updateStatusFilterBtnLabel();
    renderOrders();
  });
});
updateStatusFilterBtnLabel();

// Invoice-status filter, own instance, with a select-all row (same tri-state
// pattern as reportsCustomerSelectAllCb in app.js) — Matej, 2026-11-13.
function updateInvoiceStatusFilterBtnLabel() {
  const n = sledInvoiceStatusFilterValues.size;
  els.invoiceStatusFilterBtn.textContent = n === 0 ? 'Vsi računi' : n === 1 ? [...sledInvoiceStatusFilterValues][0] : `${n} računi`;
}
function syncInvoiceStatusSelectAllCb() {
  const cbs = [...els.invoiceStatusFilterMenu.querySelectorAll('.sled-invoice-status-filter-cb')];
  const checked = cbs.filter(cb => cb.checked).length;
  els.invoiceStatusSelectAllCb.checked = checked > 0 && checked === cbs.length;
  els.invoiceStatusSelectAllCb.indeterminate = checked > 0 && checked < cbs.length;
}
els.invoiceStatusFilterBtn.addEventListener('click', e => {
  e.stopPropagation();
  els.invoiceStatusFilterMenu.hidden = !els.invoiceStatusFilterMenu.hidden;
});
els.invoiceStatusFilterMenu.addEventListener('click', e => e.stopPropagation());
document.addEventListener('click', () => { els.invoiceStatusFilterMenu.hidden = true; });
els.invoiceStatusFilterMenu.querySelectorAll('.sled-invoice-status-filter-cb').forEach(cb => {
  cb.addEventListener('change', () => {
    if (cb.checked) sledInvoiceStatusFilterValues.add(cb.value);
    else sledInvoiceStatusFilterValues.delete(cb.value);
    syncInvoiceStatusSelectAllCb();
    updateInvoiceStatusFilterBtnLabel();
    renderOrders();
  });
});
els.invoiceStatusSelectAllCb.addEventListener('change', () => {
  const cbs = els.invoiceStatusFilterMenu.querySelectorAll('.sled-invoice-status-filter-cb');
  cbs.forEach(cb => {
    cb.checked = els.invoiceStatusSelectAllCb.checked;
    if (cb.checked) sledInvoiceStatusFilterValues.add(cb.value);
    else sledInvoiceStatusFilterValues.delete(cb.value);
  });
  els.invoiceStatusSelectAllCb.indeterminate = false;
  updateInvoiceStatusFilterBtnLabel();
  renderOrders();
});
updateInvoiceStatusFilterBtnLabel();

// Same pattern, own instance, for the Segmenti view's status filter
// (Matej, 2026-11-12).
function updateSegStatusFilterBtnLabel() {
  const n = sledSegStatusFilterValues.size;
  els.segStatusFilterBtn.textContent = n === 0 ? 'Vsi statusi' : n === 1 ? [...sledSegStatusFilterValues][0] : `${n} statusi`;
}
els.segStatusFilterBtn.addEventListener('click', e => {
  e.stopPropagation();
  els.segStatusFilterMenu.hidden = !els.segStatusFilterMenu.hidden;
});
els.segStatusFilterMenu.addEventListener('click', e => e.stopPropagation());
document.addEventListener('click', () => { els.segStatusFilterMenu.hidden = true; });
els.segStatusFilterMenu.querySelectorAll('.sled-seg-status-filter-cb').forEach(cb => {
  cb.addEventListener('change', () => {
    if (cb.checked) sledSegStatusFilterValues.add(cb.value);
    else sledSegStatusFilterValues.delete(cb.value);
    updateSegStatusFilterBtnLabel();
    renderSegmentRows();
  });
});
updateSegStatusFilterBtnLabel();

// ── Računi: samodejno ujemanje nepovezanih Minimax računov z nalogi ──
// Browser-side port of miniMax/scripts/Link-WorkOrdersToInvoices.js's own
// matching heuristic (customer + hectares + date window, three confidence
// tiers) — lets a human-made-in-Minimax invoice (bypassing "Pripravi
// račun", e.g. DN 146, Matej 2026-12-17) get linked from the ERP itself
// instead of only via that standalone Node script. Always recomputed from
// the current `orders`/mirror data, never auto-applied — every link still
// needs an explicit "Poveži" click.
let mmInvoicesExt = new Map(); // minimax_id -> {id, label, customer_id, customer_name, status, date, gross, rows:[{q,item}]}
let mmCustomersExt = []; // {id, name, words:Set, vat, tax} — mm_customers mirror
// Orders whose suggested match was explicitly rejected (Matej, 2026-12-18:
// "predlogi niso ok ... morajo pasti v brez predloga") — session-only (not
// persisted), so the suggestion stops reappearing and the order falls into
// "Brez predloga" for manual linking instead. Cleared only by a full page
// reload, not by "Osveži predloge"/loadAll().
let rejectedOrderIds = new Set();
const INVOICE_MATCH_STOP = new Set(['nosilec', 'nosilka', 'dopolnilne', 'dejavnosti', 'dejavnost', 'na', 'kmetiji',
  'kmetija', 'd', 'o', 'oo', 'doo', 'dd', 's', 'p', 'sp', 'vl', 'obrt', 'za', 'in', 'ltd']);
function foldText(s) { return String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase(); }
function nameWords(s) { return foldText(s).split(/[^a-z0-9]+/).filter(w => w && !INVOICE_MATCH_STOP.has(w)); }
function vatDigits(s) { return String(s ?? '').replace(/\D/g, ''); }

function buildInvoiceMatchIndex(invoiceRows, lineRows, customerRows) {
  const rowsByInvoice = new Map();
  for (const r of lineRows) {
    if (r.quantity == null) continue;
    const id = Number(r.issued_invoice_id);
    if (!rowsByInvoice.has(id)) rowsByInvoice.set(id, []);
    rowsByInvoice.get(id).push({ q: Number(r.quantity), item: String(r.item_name || '').replace(/^-\t/, '') });
  }
  mmInvoicesExt = new Map();
  for (const inv of invoiceRows) {
    if (inv.document_type !== 'Invoice') continue; // credit notes/proforma never bill a work order
    const id = Number(inv.minimax_id);
    mmInvoicesExt.set(id, {
      id,
      label: `${inv.year}-${inv.invoice_number}`,
      customer_id: inv.customer_id != null ? Number(inv.customer_id) : null,
      customer_name: inv.customer_name,
      status: inv.document_status,
      date: inv.date_transaction || inv.date_issued,
      gross: inv.invoice_value != null ? Number(inv.invoice_value) : 0,
      rows: rowsByInvoice.get(id) || [],
    });
  }
  mmCustomersExt = customerRows.map(c => ({
    id: Number(c.minimax_id), name: c.name, words: new Set(nameWords(c.name)),
    vat: vatDigits(c.vat_identification_number), tax: vatDigits(c.tax_number),
  }));
}

// -> { id, how } or { id: null, how: 'ni najden' | 'več kandidatov' } — same
// precedence as Link-WorkOrdersToInvoices.js's own matchCustomer: the ERP's
// own minimax_customer_id link, then VAT number, then every word of an ERP
// name appearing in the Minimax name (only a single candidate counts).
function matchMinimaxCustomer(order) {
  const c = order.customers;
  if (c?.minimax_customer_id) return { id: Number(c.minimax_customer_id), how: 'povezava v ERP' };
  const vat = vatDigits(c?.vat_number);
  if (vat.length >= 8) {
    const hits = mmCustomersExt.filter(m => m.vat.endsWith(vat) || m.tax === vat);
    if (hits.length === 1) return { id: hits[0].id, how: 'davčna št.' };
  }
  const candidates = new Map();
  for (const name of [c?.company_name, c?.naziv, c?.contact_name]) {
    const w = nameWords(name);
    if (!w.length) continue;
    for (const m of mmCustomersExt) {
      if (w.every(x => m.words.has(x)) && (w.length >= 2 || m.words.size === w.length)) candidates.set(m.id, m);
    }
  }
  if (candidates.size === 1) return { id: [...candidates.keys()][0], how: 'naziv' };
  return { id: null, how: candidates.size ? 'več kandidatov' : 'ni najden' };
}
function orderTotalHa(order) {
  return (order.delovni_nalogi_gerki || []).reduce((s, g) => s + (Number(g.kolicina_ha) || 0), 0);
}

// Same scoring/confidence tiers as the Node script: zanesljivo = customer +
// hectares; verjetno = hectares within 0.02 ha and within 14 days with one
// candidate, or customer within 14 days with one candidate; možno = customer
// only, further apart. One invoice links to at most one order (greedy,
// best score first).
function computeInvoiceMatches() {
  const linkedInvoiceIds = new Set(orders.flatMap(o => racuniOf(o).filter(r => r.minimax_racun_id).map(r => Number(r.minimax_racun_id))));
  // 'odstotek'-locked orders can't be auto-linked this way (no percentage to
  // infer, same limitation the Node script has) — left out instead of
  // shown with a dead-end button.
  const open = orders.filter(o => o.status === 'Izvedeno' && !o.zakljucen_brez_racuna_at && rezimLocked(o) !== 'odstotek' && hasRemainingToInvoice(o));
  const pairs = [];
  for (const o of open) {
    if (rejectedOrderIds.has(o.id)) continue; // user rejected this order's suggestion — straight to "brez predloga"
    const cust = matchMinimaxCustomer(o);
    const workDate = firstFieldStart(o);
    const ha = orderTotalHa(o);
    if (!workDate) continue;
    for (const inv of mmInvoicesExt.values()) {
      if (linkedInvoiceIds.has(inv.id) || inv.gross < 0) continue; // credit notes never bill a work order
      const d = (Date.parse(inv.date) - Date.parse(workDate)) / 864e5;
      if (Number.isNaN(d) || d < -10 || d > 90) continue;
      const sameCustomer = cust.id != null && cust.id === inv.customer_id;
      const diff = ha && inv.rows.length ? Math.min(...inv.rows.map(r => Math.abs(r.q - ha))) : Infinity;
      const haMatch = ha > 0 && Number.isFinite(diff) && diff <= Math.max(0.05, ha * 0.005);
      if (!haMatch && !sameCustomer) continue;
      const row = haMatch ? inv.rows.find(r => Math.abs(r.q - ha) === diff) : null;
      const score = (sameCustomer ? 3 : 0) + (haMatch ? (diff <= 0.02 ? 3 : 2) : 0) + (Math.abs(d) <= 14 ? 1 : 0) - Math.abs(d) / 1000;
      pairs.push({ o, inv, d, diff, haMatch, sameCustomer, row, score });
    }
  }
  pairs.sort((a, b) => b.score - a.score);
  const usedOrders = new Set(), usedInvoices = new Set(), links = [];
  for (const p of pairs) {
    if (usedOrders.has(p.o.id) || usedInvoices.has(p.inv.id)) continue;
    const haRivals = pairs.filter(q => q.o.id === p.o.id && q !== p && q.haMatch && q.diff <= 0.02).length;
    const customerRivals = pairs.filter(q => q.o.id === p.o.id && q !== p && q.sameCustomer && Math.abs(q.d) <= 14).length;
    // A tight ha-only match (no customer corroboration at all, e.g. the
    // ERP customer's registered name simply isn't the same string as its
    // Minimax record — DN 146, Matej 2026-12-17: "Danijel/Daniel Erdelje"
    // vs. Minimax's "ERDELJI poljoprivredni obrt, vl. Dragica Erdelji")
    // still surfaces as "možno" instead of vanishing entirely — the actual
    // invoice customer name is shown in its own column so it's easy to
    // eyeball before clicking "Poveži".
    p.level = p.sameCustomer && p.haMatch ? 'zanesljivo'
      : (p.haMatch && p.diff <= 0.02 && Math.abs(p.d) <= 14 && !haRivals) || (p.sameCustomer && Math.abs(p.d) <= 14 && !customerRivals) ? 'verjetno'
        : p.sameCustomer || p.haMatch ? 'možno' : null;
    if (!p.level) continue;
    usedOrders.add(p.o.id); usedInvoices.add(p.inv.id); links.push(p);
  }
  return {
    zanesljivo: links.filter(l => l.level === 'zanesljivo'),
    verjetno: links.filter(l => l.level === 'verjetno'),
    mozno: links.filter(l => l.level === 'možno'),
    brez: open.filter(o => !usedOrders.has(o.id)),
  };
}

function invoiceMatchRowHtml(p) {
  const ha = orderTotalHa(p.o);
  const rowsTxt = p.inv.rows.map(r => `${r.item} × ${r.q}`).join('; ') || '—';
  const znesek = p.inv.gross.toLocaleString('sl-SI', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  return `<tr>
    <td class="fert-strong">${esc(p.o.stevilka)}</td>
    <td class="sled-customer-cell" title="${esc(customerName(p.o.customers))}">${esc(customerName(p.o.customers))}</td>
    <td class="fert-num">${ha ? ha.toFixed(2) : '—'}</td>
    <td>${p.o.datum_vzorcenja ? esc(fmtDate(p.o.datum_vzorcenja)) : '—'}</td>
    <td>${esc(p.inv.label)}</td>
    <td class="sled-customer-cell" title="${esc(p.inv.customer_name || '—')}">${esc(p.inv.customer_name || '—')}</td>
    <td>${p.inv.date ? esc(fmtPlainDate(p.inv.date)) : '—'}</td>
    <td class="sled-customer-cell" title="${esc(rowsTxt)}">${esc(rowsTxt)}</td>
    <td class="fert-num">${znesek} €</td>
    <td class="sled-invoice-actions">
      <button type="button" class="btn btn-primary btn-sm" data-action="sled-invoice-link" data-order="${esc(p.o.id)}" data-invoice="${esc(p.inv.id)}">Poveži</button>
      <button type="button" class="btn btn-secondary btn-sm" data-action="sled-invoice-reject" data-order="${esc(p.o.id)}" title="Zavrni predlog — nalog pade v 'Brez predloga' za ročno povezavo">Zavrni</button>
    </td>
  </tr>`;
}
function invoiceSectionHtml(title, cls, list) {
  if (!list.length) return '';
  return `<section class="sled-invoices-section">
    <h4 class="sled-invoices-h sled-invoices-h--${cls}">${esc(title)} (${list.length})</h4>
    <div class="reports-table-wrap"><table class="evidenca-table fert-table sled-table">
      <thead><tr><th>DN</th><th>Stranka (ERP)</th><th class="fert-num">Ha</th><th>Vzorčeno</th><th>Račun</th><th>Kupec (Minimax)</th><th>Opravljeno</th><th>Vrstice</th><th class="fert-num">Znesek</th><th></th></tr></thead>
      <tbody>${list.map(invoiceMatchRowHtml).join('')}</tbody>
    </table></div>
  </section>`;
}
// No automatic suggestion (e.g. DN 146, Matej 2026-12-17: the ERP
// customer's own name — "Danijel/Daniel Erdelje" — isn't the string
// registered in Minimax at all, so even an exact ha match found nothing to
// corroborate it against) — still lets Matej type the Minimax invoice
// number by hand instead of needing the standalone Node script.
function invoiceNoneSectionHtml(list) {
  if (!list.length) return '';
  const rows = list.map(o => `<tr>
    <td class="fert-strong">${esc(o.stevilka)}</td>
    <td class="sled-customer-cell" title="${esc(customerName(o.customers))}">${esc(customerName(o.customers))}</td>
    <td class="fert-num">${orderTotalHa(o).toFixed(2)}</td>
    <td>${o.datum_vzorcenja ? esc(fmtDate(o.datum_vzorcenja)) : '—'}</td>
    <td class="sled-invoice-manual">
      <input type="text" list="sledInvoicesDatalist" class="field-input sled-invoice-manual-input" data-order="${esc(o.id)}" placeholder="npr. 2026-382" aria-label="Številka računa (LLLL-ŠT)">
      <button type="button" class="btn btn-secondary btn-sm" data-action="sled-invoice-link-manual" data-order="${esc(o.id)}">Poveži</button>
    </td>
  </tr>`).join('');
  return `<section class="sled-invoices-section">
    <h4 class="sled-invoices-h">Brez predloga (${list.length})</h4>
    <div class="reports-table-wrap"><table class="evidenca-table fert-table sled-table">
      <thead><tr><th>DN</th><th>Stranka (ERP)</th><th class="fert-num">Ha</th><th>Vzorčeno</th><th>Ročna povezava (št. računa)</th></tr></thead>
      <tbody>${rows}</tbody>
    </table></div>
  </section>`;
}
// Datalist for the manual-link inputs above — every not-yet-linked invoice
// in the mirror, regardless of whether the heuristic already suggested it
// elsewhere (no harm in overlap; this is just an autocomplete aid).
function populateInvoicesDatalist() {
  if (!els.invoicesDatalist) return;
  const linkedInvoiceIds = new Set(orders.flatMap(o => racuniOf(o).filter(r => r.minimax_racun_id).map(r => Number(r.minimax_racun_id))));
  const unlinked = [...mmInvoicesExt.values()]
    .filter(inv => !linkedInvoiceIds.has(inv.id) && inv.gross >= 0)
    .sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  els.invoicesDatalist.innerHTML = unlinked
    .map(inv => `<option value="${esc(inv.label)}">${esc(inv.customer_name || '—')} · ${inv.date ? esc(fmtPlainDate(inv.date)) : ''} · ${inv.gross.toFixed(2)} €</option>`)
    .join('');
}
function renderInvoiceMatches() {
  if (!els.invoicesBody) return;
  const m = computeInvoiceMatches();
  const total = m.zanesljivo.length + m.verjetno.length + m.mozno.length;
  els.invoicesSummary.textContent = (total || m.brez.length)
    ? `${total} predlogov (${m.zanesljivo.length} zanesljivih, ${m.verjetno.length} verjetnih, ${m.mozno.length} možnih) · ${m.brez.length} brez predloga`
    : '';
  const html = invoiceSectionHtml('Zanesljivo', 'ok', m.zanesljivo)
    + invoiceSectionHtml('Verjetno', 'warn', m.verjetno)
    + invoiceSectionHtml('Možno', 'neutral', m.mozno)
    + invoiceNoneSectionHtml(m.brez);
  els.invoicesBody.innerHTML = html || `<p class="fert-empty">Ni odprtih nalogov brez računa.</p>`;
  populateInvoicesDatalist();
}
// Shared write for both the suggested-match "Poveži" buttons and the manual
// "vpiši številko računa" fallback below — same insert the Node script's
// own --apply/--link does (rezim 'gerki', no GERK rows yet: Matej adds
// those by hand in the order modal afterwards, same as the script).
async function linkOrderToInvoice(order, inv, btn) {
  const alreadyLinkedTo = orders.find(o => racuniOf(o).some(r => Number(r.minimax_racun_id) === inv.id));
  if (alreadyLinkedTo) { alert(`Račun ${inv.label} je že povezan z nalogom ${alreadyLinkedTo.stevilka}.`); return; }
  if (!confirm(`Poveži nalog ${order.stevilka} (${customerName(order.customers)}) z računom ${inv.label} (${inv.customer_name || '—'})?`)) return;
  if (btn) btn.disabled = true;
  const stevilka = racuniOf(order).reduce((max, r) => Math.max(max, r.stevilka_racuna), 0) + 1;
  const { error } = await supabase.from('delovni_nalogi_racuni').insert({
    delovni_nalog_id: order.id,
    stevilka_racuna: stevilka,
    rezim: 'gerki',
    minimax_racun_id: inv.id,
    minimax_racun_stevilka: inv.status === 'O' ? null : inv.label,
    minimax_racun_status: inv.status === 'O' ? 'osnutek' : 'izstavljen',
  });
  if (error) { alert(error.message || 'Napaka pri povezovanju.'); if (btn) btn.disabled = false; return; }
  await loadAll();
}
els.invoicesRefreshBtn.addEventListener('click', loadAll);
els.invoicesBody.addEventListener('click', e => {
  const btn = e.target.closest('[data-action="sled-invoice-link"]');
  if (btn) {
    const order = orders.find(o => o.id === btn.dataset.order);
    const inv = mmInvoicesExt.get(Number(btn.dataset.invoice));
    if (order && inv) linkOrderToInvoice(order, inv, btn);
    return;
  }
  const manualBtn = e.target.closest('[data-action="sled-invoice-link-manual"]');
  if (manualBtn) {
    const order = orders.find(o => o.id === manualBtn.dataset.order);
    const input = els.invoicesBody.querySelector(`.sled-invoice-manual-input[data-order="${CSS.escape(manualBtn.dataset.order)}"]`);
    const label = input?.value.trim();
    if (!order || !label) return;
    const inv = [...mmInvoicesExt.values()].find(i => i.label === label);
    if (!inv) { alert(`Računa "${label}" ni v Minimax zrcalu (oblika LLLL-ŠT, npr. 2026-382) — preveri, ali je sinhronizacija že pobrala ta račun.`); return; }
    linkOrderToInvoice(order, inv, manualBtn);
    return;
  }
  const rejectBtn = e.target.closest('[data-action="sled-invoice-reject"]');
  if (rejectBtn) {
    rejectedOrderIds.add(rejectBtn.dataset.order);
    renderInvoiceMatches();
  }
});

// ── Naročila (faza pred delovnim nalogom) ──────────────────────────
// Glava posla (stranka, paket, cena, gerki) iz katere se generira SMS/email
// besedilo za potrditev stranke in, po potrditvi, pravi delovni nalog
// (Matej, delavnica 20261218). Lastno stanje/render, ločeno od spodnjega
// "Delovni nalogi" view-a (orders/renderOrders) — edina povezava je
// delovni_nalogi.narocilo_id, prebran v loadAll()'s delovni_nalogi select.
function narTotalHa(n) {
  return (n.narocila_gerki || []).reduce((s, g) => s + (Number(g.kolicina_ha) || 0), 0);
}
function linkedWorkOrdersOf(n) {
  return orders.filter(o => o.narocilo_id === n.id);
}
const NAR_STATUS_BADGE = { 'Osnutek': 'fert-badge--neutral', 'Čaka potrditev': 'fert-badge--warn', 'Potrjeno': 'fert-badge--ok' };

function filteredNarocila() {
  const q = els.narSearch.value.trim().toLowerCase();
  const statusFilter = els.narStatusFilter.value;
  return narocila.filter(n => {
    if (statusFilter && n.status !== statusFilter) return false;
    if (!q) return true;
    return (n.stevilka || '').toLowerCase().includes(q)
      || customerName(n.customers).toLowerCase().includes(q)
      || (n.paket || '').toLowerCase().includes(q);
  });
}

function renderNarocila() {
  const rows = filteredNarocila();
  if (!rows.length) {
    els.narRows.innerHTML = `<tr><td colspan="9" class="fert-empty">${narocila.length ? 'Ni zadetkov.' : 'Ni naročil.'}</td></tr>`;
    return;
  }
  els.narRows.innerHTML = rows.map(n => {
    const ha = narTotalHa(n);
    const gerkCount = (n.narocila_gerki || []).length;
    const linkedDn = linkedWorkOrdersOf(n);
    const cls = NAR_STATUS_BADGE[n.status] ?? 'fert-badge--neutral';
    const canSend = n.status !== 'Potrjeno';
    const canConfirm = !!n.sent_at && n.status !== 'Potrjeno';
    const canCreateDn = n.status === 'Potrjeno';
    const missingMinimax = n.status === 'Potrjeno' ? narMissingMinimaxFields(n) : [];
    return `<tr>
      <td>${esc(n.stevilka)}</td>
      <td class="fert-strong">${esc(customerName(n.customers))}</td>
      <td>${esc(n.paket || n.opis || '—')}</td>
      <td class="fert-num">${ha > 0 ? ha.toFixed(2) : '—'}</td>
      <td class="fert-num">${gerkCount}</td>
      <td class="fert-num">${n.cena != null ? Number(n.cena).toFixed(2) + ' €' : '—'}</td>
      <td><span class="fert-badge ${cls}">${esc(n.status)}</span></td>
      <td>${linkedDn.length ? esc(linkedDn.map(o => o.stevilka).join(', ')) : '—'}</td>
      <td class="sled-invoice-actions">
        <button type="button" class="btn btn-secondary btn-sm" data-action="nar-edit" data-id="${esc(n.id)}">Uredi</button>
        ${canSend ? `<button type="button" class="btn btn-secondary btn-sm" data-action="nar-send" data-id="${esc(n.id)}">Pošlji potrditev</button>` : ''}
        ${canConfirm ? `<button type="button" class="btn btn-secondary btn-sm" data-action="nar-confirm" data-id="${esc(n.id)}">Potrdi</button>` : ''}
        ${missingMinimax.length ? `<button type="button" class="btn btn-secondary btn-sm" data-action="nar-request-data" data-id="${esc(n.id)}" title="Manjka: ${esc(missingMinimax.join(', '))}">Zahtevaj podatke</button>` : ''}
        ${canCreateDn ? `<button type="button" class="btn btn-primary btn-sm" data-action="nar-create-dn" data-id="${esc(n.id)}">Kreiraj delovni nalog</button>` : ''}
        <button type="button" class="btn btn-danger btn-sm" data-action="nar-delete" data-id="${esc(n.id)}">Izbriši</button>
      </td>
    </tr>`;
  }).join('');
}
els.narSearch.addEventListener('input', renderNarocila);
els.narStatusFilter.addEventListener('change', renderNarocila);

// ── Naročila: ustvari/uredi modal ──────────────────────────────
// Ha se samodejno izpolni iz registra (fields.area_ha, isti vir kot GERK
// registrske meje) — isti vzorec kot app.js-ovo "+ Dodaj GERK-e" na
// obstoječem nalogu (app.js:4780-4781), samo tu kot lasten poizvedba, ker
// shipping.js nima dostopa do app.js-ovega stanja. Vedno scopano na
// izbrano stranko (GERK kode se lahko podvajajo med SI/HR strankami —
// glej feedback_gerk_scrape_country_collision), zato brez stranke
// (narStrankaId še prazen) samodejno izpolnjevanje preskoči.
async function narAutofillHa(codeInput, haInput) {
  const code = codeInput.value.trim();
  const strankaId = els.narStrankaId.value;
  if (!code || haInput.value || !strankaId) return;
  const { data } = await supabase.from('fields').select('area_ha')
    .eq('customer_id', strankaId).eq('cadastre_id', code).maybeSingle();
  if (data?.area_ha != null && !haInput.value) haInput.value = data.area_ha;
}
function narAutofillAllHa() {
  els.narGerksList.querySelectorAll('.gerk-row').forEach(row =>
    narAutofillHa(row.querySelector('.gerk-code-input'), row.querySelector('.gerk-ha-input')));
}
function narAddGerkRow(code = '', ha = '', lokacija = '') {
  const row = document.createElement('div');
  row.className = 'gerk-row';
  row.innerHTML = `
    <div class="gerk-row-main">
      <div class="gerk-wrap">
        <input type="text" class="field-input gerk-code-input" placeholder="GERK številka ali ime" autocomplete="off">
      </div>
      <input type="number" class="field-input gerk-ha-input" placeholder="ha (samodejno iz registra)" step="0.0001" min="0" max="9999">
      <button type="button" class="gerk-remove-btn" aria-label="Odstrani">✕</button>
    </div>
    <input type="text" class="field-input gerk-lokacija-input" placeholder="Lokacija (neobvezno)" autocomplete="off">`;
  const codeInput = row.querySelector('.gerk-code-input');
  const haInput = row.querySelector('.gerk-ha-input');
  codeInput.value = code;
  if (ha !== '' && ha != null) haInput.value = ha;
  if (lokacija) row.querySelector('.gerk-lokacija-input').value = lokacija;
  codeInput.addEventListener('blur', () => narAutofillHa(codeInput, haInput));
  row.querySelector('.gerk-remove-btn').addEventListener('click', () => {
    row.remove();
    if (!els.narGerksList.querySelector('.gerk-row')) narAddGerkRow();
  });
  els.narGerksList.appendChild(row);
  if (code) narAutofillHa(codeInput, haInput);
  return row;
}
function narGetFormGerks() {
  return Array.from(els.narGerksList.querySelectorAll('.gerk-row')).map(row => ({
    code: row.querySelector('.gerk-code-input').value.trim(),
    ha: row.querySelector('.gerk-ha-input').value ? parseFloat(row.querySelector('.gerk-ha-input').value) : null,
    lokacija: row.querySelector('.gerk-lokacija-input').value.trim() || null,
  })).filter(g => g.code);
}
function narHideFormFeedback() {
  els.narFormError.hidden = true;
  els.narFormSuccess.hidden = true;
}
function narShowFormError(msg) {
  els.narFormError.textContent = msg;
  els.narFormError.hidden = false;
  els.narFormSuccess.hidden = true;
}
function narSetSaveLoading(on) {
  els.narSaveBtn.disabled = on;
  els.narCancelBtn.disabled = on;
  els.narSaveBtn.querySelector('.btn-label').hidden = on;
  els.narSaveBtn.querySelector('.btn-spinner').hidden = !on;
}
// A real dropdown, not just an autocomplete — an empty query (focus/click
// with nothing typed yet) lists every customer, not none; typing narrows it.
// Single-select: one item picked sets narStrankaId, closing the list.
function narFilterCustomers(query) {
  const q = query.toLowerCase();
  const list = q ? narCustomers.filter(c => customerName(c).toLowerCase().includes(q)) : narCustomers;
  return list.slice(0, 40);
}
function narShowCustomerSuggestions(matches, query) {
  // "+ Dodaj novo stranko" always offered alongside any matches — this
  // whole tab is already admin-only (tabSledenje.hidden = !isAdminView()
  // in app.js), unlike app.js's own showCustomerSuggestions() which also
  // gates this on isAdminView() because ITS callers aren't all admin-only.
  const addNewItem = query
    ? `<li class="gerk-suggestion-item gerk-suggestion-item--add" data-action="add-new"><span class="gerk-suggestion-code">+ Dodaj novo stranko: "${esc(query)}"</span></li>`
    : '';
  if (!matches.length && !addNewItem) { els.narStrankaSuggestions.hidden = true; return; }
  els.narStrankaSuggestions.innerHTML = matches.map(c =>
    `<li class="gerk-suggestion-item" data-id="${esc(c.id)}"><span class="gerk-suggestion-code">${esc(customerName(c))}</span></li>`
  ).join('') + addNewItem;
  els.narStrankaSuggestions.hidden = false;
}
els.narStrankaInput.addEventListener('input', () => {
  els.narStrankaId.value = '';
  const q = els.narStrankaInput.value.trim();
  narShowCustomerSuggestions(narFilterCustomers(q), q);
});
els.narStrankaInput.addEventListener('focus', () => {
  const q = els.narStrankaInput.value.trim();
  narShowCustomerSuggestions(narFilterCustomers(q), q);
});
els.narStrankaInput.addEventListener('blur', () => {
  setTimeout(() => { els.narStrankaSuggestions.hidden = true; }, 150);
});
els.narStrankaSuggestions.addEventListener('mousedown', e => {
  if (e.target.closest('[data-action="add-new"]')) {
    els.narStrankaSuggestions.hidden = true;
    // app.js's modal — exposed as a window bridge (same pattern as
    // window.selectKarticaCustomer); it calls window.sledenjeNarocilaCustomerCreated
    // back once the new customer is actually saved (see bottom of this file).
    window.openAddCustomerModal?.('narocilo', els.narStrankaInput.value.trim());
    return;
  }
  const item = e.target.closest('.gerk-suggestion-item');
  if (!item) return;
  const c = narCustomers.find(c => c.id === item.dataset.id);
  if (c) {
    els.narStrankaInput.value = customerName(c);
    els.narStrankaId.value = c.id;
    narAutofillAllHa();
  }
  els.narStrankaSuggestions.hidden = true;
});

// ── Naročila: GERK-i iz Excel copy/paste (GERK / Ha / Lokacija) ────
// Isti preprost "tab-separated stolpci ali vejice" vzorec kot app.js-ov
// parseGerkPasteText, samo brez segmentov (tisti ne obstajajo na tej
// fazi) in s tretjim neobveznim stolpcem (Lokacija).
function narParsePasteText(text) {
  const rawLines = text.split('\n').filter(l => l.trim() !== '');
  if (!rawLines.length) return [];
  // Odvrzi morebitno glavo ("GERK  Ha  Lokacija") — njena 2. celica ni število.
  let lines = rawLines;
  const firstHa = (lines[0].split('\t')[1] || '').trim();
  if (firstHa && !/^\d+([.,]\d+)?$/.test(firstHa)) lines = lines.slice(1);

  const entries = [];
  for (const rawLine of lines) {
    const line = rawLine.trim();
    if (line.includes('\t')) {
      const [code, ha, lokacija] = line.split('\t').map(s => s.trim());
      if (code) entries.push({ code, ha: ha ? ha.replace(',', '.') : null, lokacija: lokacija || null });
    } else {
      line.split(/[,;]/).map(s => s.trim()).filter(Boolean)
        .forEach(code => entries.push({ code, ha: null, lokacija: null }));
    }
  }
  return entries;
}
function narApplyPastedGerks(entries) {
  if (!entries.length) return;
  const rows = Array.from(els.narGerksList.querySelectorAll('.gerk-row'));
  // En samoten še prazen privzeti vrstica — odstrani jo namesto da ostane
  // kot prazna vrstica ob pravkar prilepljenih.
  if (rows.length === 1 && !rows[0].querySelector('.gerk-code-input').value.trim()) rows[0].remove();
  const existingCodes = new Set(
    Array.from(els.narGerksList.querySelectorAll('.gerk-code-input')).map(i => i.value.trim()).filter(Boolean)
  );
  for (const { code, ha, lokacija } of entries) {
    if (!code || existingCodes.has(code)) continue;
    narAddGerkRow(code, ha, lokacija);
    existingCodes.add(code);
  }
}
els.narGerkPasteBtn.addEventListener('click', () => {
  narApplyPastedGerks(narParsePasteText(els.narGerkPasteInput.value));
  els.narGerkPasteInput.value = '';
});

function openNarocilaModal(n = null) {
  narEditingId = n?.id ?? null;
  els.narModalTitle.textContent = n ? `Uredi naročilo ${n.stevilka}` : 'Novo naročilo';
  narHideFormFeedback();
  els.narStrankaInput.value = n ? customerName(n.customers) : '';
  els.narStrankaId.value = n?.stranka_id ?? '';
  els.narTipSel.value = n?.tip_storitve ?? '';
  els.narOpisInput.value = n?.opis ?? '';
  els.narPaketInput.value = n?.paket ?? '';
  els.narCenaInput.value = n?.cena ?? '';
  els.narGerksList.innerHTML = '';
  const gerki = n?.narocila_gerki ?? [];
  if (gerki.length) gerki.forEach(g => narAddGerkRow(g.gerk_code, g.kolicina_ha, g.lokacija));
  else narAddGerkRow();
  showModal(els.narModal);
}
function closeNarocilaModal() { hideModal(els.narModal); }
els.narAddBtn.addEventListener('click', () => openNarocilaModal());
els.narCancelBtn.addEventListener('click', closeNarocilaModal);
els.narModalClose.addEventListener('click', closeNarocilaModal);
els.narModal.addEventListener('click', e => { if (e.target === els.narModal) closeNarocilaModal(); });
els.narAddGerkBtn.addEventListener('click', () => narAddGerkRow());

els.narForm.addEventListener('submit', async e => {
  e.preventDefault();
  narHideFormFeedback();
  if (!els.narStrankaId.value) return narShowFormError('Izberite stranko iz seznama.');
  if (!els.narCenaInput.value) return narShowFormError('Cena je obvezna.');
  const gerkRows = narGetFormGerks();
  narSetSaveLoading(true);

  const payload = {
    stranka_id: els.narStrankaId.value,
    tip_storitve: els.narTipSel.value || null,
    opis: els.narOpisInput.value.trim() || null,
    paket: els.narPaketInput.value.trim() || null,
    cena: els.narCenaInput.value ? parseFloat(els.narCenaInput.value) : null,
  };

  let narocioId = narEditingId;
  if (narocioId) {
    const { error } = await supabase.from('narocila').update(payload).eq('id', narocioId);
    if (error) { narSetSaveLoading(false); return narShowFormError('Napaka pri shranjevanju: ' + error.message); }
    // Zamenjaj GERK vrstice v celoti — enostavneje in dovolj za ta obseg
    // (naročilo redko nosi več kot nekaj vrstic).
    const { error: delError } = await supabase.from('narocila_gerki').delete().eq('narocilo_id', narocioId);
    if (delError) { narSetSaveLoading(false); return narShowFormError('Napaka pri brisanju starih GERK vrstic: ' + delError.message); }
  } else {
    const { data, error } = await supabase.from('narocila').insert(payload).select('id').single();
    if (error) { narSetSaveLoading(false); return narShowFormError('Napaka pri shranjevanju: ' + error.message); }
    narocioId = data.id;
  }

  if (gerkRows.length) {
    const { error: gerkError } = await supabase.from('narocila_gerki').insert(
      gerkRows.map(g => ({ narocilo_id: narocioId, gerk_code: g.code, kolicina_ha: g.ha, lokacija: g.lokacija }))
    );
    if (gerkError) { narSetSaveLoading(false); return narShowFormError('Naročilo shranjeno, a GERKi niso: ' + gerkError.message); }
  }

  narSetSaveLoading(false);
  closeNarocilaModal();
  await loadAll();
});

// ── Naročila: potrditveno besedilo (SMS/email) ─────────────────
// Kratko, agregirano besedilo, primerno za SMS (Matej, 2026-12-23) — brez
// tipa storitve (ta ostane interni podatek na naročilu/nalogu), samo
// ha/gerki/paket/cena, in osebno naslovljeno na stranko po imenu. Št.
// gerkov, ha in cena so obvezni podatki tega besedila — preverjeno v
// openNarocilaConfirmModal pred odprtjem, zato tu brez pogojnih delov
// predpostavimo, da so na voljo (paket ostaja neobvezen).
function narConfirmMessageFor(n) {
  const ha = narTotalHa(n);
  const count = (n.narocila_gerki || []).length;
  const parts = [`Pozdravljeni, ${customerName(n.customers)}! Hvala za vaše naročilo. Izvedli bomo ${ha.toFixed(2)} ha na ${count} gerkih`];
  if (n.paket) parts.push(`, paket ${n.paket}`);
  parts.push(`, cena s popustom ${Number(n.cena).toFixed(2)} € + DDV. Z OK potrdite pravilnost naročila in strinjanje s splošnimi pogoji objavljenimi na proagrar.si.`);
  return parts.join('');
}

// ── Naročila: zahteva manjkajočih poslovnih podatkov (po OK-ju) ────
// Kaj Minimax nujno rabi za izstavitev računa, ki ga ob "Pošlji potrditev"
// še ne preverjamo: telefon/email + naslov sta takrat že obvezna, zato je
// edino, kar lahko manjka na tej točki, davčna/ID za DDV številka. Nekateri
// stari zapisi imajo namesto prave vrednosti placeholder "NA"/"/" iz
// preteklega uvoza — to šteje kot manjkajoče, ne kot izpolnjeno.
function narMissingMinimaxFields(n) {
  const vat = (n.customers?.vat_number || '').trim();
  const missing = [];
  if (!vat || /^(na|n\/a|\/)$/i.test(vat)) missing.push('davčno/ID za DDV številko');
  return missing;
}
function narDataRequestMessageFor(n, missing) {
  return `Pozdravljeni, ${customerName(n.customers)}! Za izstavitev računa za naročilo ${n.stevilka} še potrebujemo: ${missing.join(', ')}. Prosimo, sporočite nam. Hvala!`;
}

let narConfirmMode = 'potrditev'; // 'potrditev' | 'podatki' — koga/kaj #sledNarocilaConfirmModal trenutno pošilja

// Samo odpre modal in pripravi besedilo — dejansko pošiljanje je ločen
// korak (gumb SMS/Email znotraj modala), ta funkcija sama po sebi nič ne
// pošlje ne zapiše (Matej, 2026-12-22: "naj samo odpre modal in zgenerira
// besedilo").
function openNarocilaConfirmModal(n) {
  const ha = narTotalHa(n);
  const gerkCount = (n.narocila_gerki || []).length;
  const missing = [];
  if (!gerkCount || !(ha > 0)) missing.push('vsaj en GERK s ha (dodaj GERK — ha se izpolni samodejno iz registra)');
  if (!n.tip_storitve) missing.push('tip storitve');
  if (n.cena == null) missing.push('cena');
  if (missing.length) {
    alert(`Pred pošiljanjem potrditve dopolnite (Uredi): ${missing.join(', ')}.`);
    return;
  }
  const phone = n.customers?.phone?.trim();
  const email = n.customers?.email?.trim();
  const hasAddress = !!(n.customers?.address_street?.trim() && n.customers?.address_city?.trim());
  if (!(phone || email) || !hasAddress) {
    alert(`Stranka "${customerName(n.customers)}" nima vpisanega telefona/emaila ali naslova — dopolnite podatke stranke v Strankah, preden pošljete potrditev.`);
    return;
  }
  narConfirmMode = 'potrditev';
  narConfirmNarociloId = n.id;
  els.narConfirmTitle.textContent = 'Pošlji potrditev';
  els.narConfirmWho.textContent = `${customerName(n.customers)} · ${phone || '—'} · ${email || '—'}`;
  els.narConfirmText.value = narConfirmMessageFor(n);
  els.narConfirmSmsBtn.hidden = !phone;
  els.narConfirmEmailBtn.hidden = !email;
  showModal(els.narConfirmModal);
}
// Gumb se v vrstici sploh ne prikaže, če ni kaj zahtevati (glej
// renderNarocila) — ta guard je samo za varnost.
function openNarocilaDataRequestModal(n) {
  const missing = narMissingMinimaxFields(n);
  if (!missing.length) return;
  const phone = n.customers?.phone?.trim();
  const email = n.customers?.email?.trim();
  if (!phone && !email) {
    alert(`Stranka "${customerName(n.customers)}" nima vpisanega telefona ali emaila.`);
    return;
  }
  narConfirmMode = 'podatki';
  narConfirmNarociloId = n.id;
  els.narConfirmTitle.textContent = 'Zahtevaj manjkajoče podatke';
  els.narConfirmWho.textContent = `${customerName(n.customers)} · ${phone || '—'} · ${email || '—'}`;
  els.narConfirmText.value = narDataRequestMessageFor(n, missing);
  els.narConfirmSmsBtn.hidden = !phone;
  els.narConfirmEmailBtn.hidden = !email;
  showModal(els.narConfirmModal);
}
function closeNarocilaConfirmModal() { hideModal(els.narConfirmModal); narConfirmNarociloId = null; }
els.narConfirmModalClose.addEventListener('click', closeNarocilaConfirmModal);
els.narConfirmModal.addEventListener('click', e => { if (e.target === els.narConfirmModal) closeNarocilaConfirmModal(); });

// V 'podatki' načinu ni kaj zapisati v bazo (ni namenskega stolpca za to —
// gre za enkraten opomnik, admin lahko po potrebi pošlje znova), zato samo
// zapre modal; 'potrditev' način kot prej označi sent_at/sent_via/status.
async function markNarocilaSent(via) {
  const n = narocila.find(x => x.id === narConfirmNarociloId);
  if (!n) return;
  if (narConfirmMode === 'podatki') {
    closeNarocilaConfirmModal();
    return;
  }
  const { error } = await supabase.from('narocila').update({
    sent_at: new Date().toISOString(),
    sent_via: via,
    status: n.status === 'Osnutek' ? 'Čaka potrditev' : n.status,
  }).eq('id', n.id);
  if (error) { alert('Napaka pri označevanju kot poslano: ' + error.message); return; }
  closeNarocilaConfirmModal();
  await loadAll();
}
els.narConfirmSmsBtn.addEventListener('click', () => {
  const n = narocila.find(x => x.id === narConfirmNarociloId);
  if (!n?.customers?.phone) return;
  window.location.href = `sms:${n.customers.phone.trim()}?body=${encodeURIComponent(els.narConfirmText.value)}`;
  markNarocilaSent('sms');
});
els.narConfirmEmailBtn.addEventListener('click', () => {
  const n = narocila.find(x => x.id === narConfirmNarociloId);
  if (!n?.customers?.email) return;
  const subject = narConfirmMode === 'podatki' ? `Dopolnitev podatkov — naročilo ${n.stevilka}` : `Potrditev naročila ${n.stevilka}`;
  window.location.href = `mailto:${n.customers.email.trim()}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(els.narConfirmText.value)}`;
  markNarocilaSent('email');
});

// ── Naročila: potrdi / izbriši / kreiraj delovni nalog ─────────
async function confirmNarocilo(n) {
  if (!confirm(`Označim naročilo ${n.stevilka} kot potrjeno s strani stranke?`)) return;
  const { data: { user } } = await supabase.auth.getUser();
  const { error } = await supabase.from('narocila').update({
    status: 'Potrjeno', confirmed_at: new Date().toISOString(), confirmed_by: user?.id ?? null,
  }).eq('id', n.id);
  if (error) { alert('Napaka: ' + error.message); return; }
  await loadAll();
}
async function deleteNarocilo(n) {
  if (!confirm(`Izbrišem naročilo ${n.stevilka}? Tega ni mogoče razveljaviti.`)) return;
  const { error } = await supabase.from('narocila').delete().eq('id', n.id);
  if (error) { alert('Napaka pri brisanju: ' + error.message); return; }
  await loadAll();
}
// Neposreden insert v delovni_nalogi/delovni_nalogi_gerki, isti best-effort
// field_id-backfill vzorec kot app.js-ov "Nov delovni nalog" (znan
// PostgREST schema-cache flake na field_id — glej tam). Brez segmentov: ti
// se, kot pri vsakem ročno ustvarjenem nalogu brez prilepljenih FMS/
// sample-no podatkov, dodajo kasneje na nalogu samem.
async function createWorkOrderFromNarocilo(n) {
  const gerkRows = n.narocila_gerki ?? [];
  if (!gerkRows.length) { alert('Naročilo nima GERKov — dodajte vsaj enega (Uredi), preden ustvarite delovni nalog.'); return; }
  if (!confirm(`Ustvarim delovni nalog iz naročila ${n.stevilka} (${customerName(n.customers)}, ${gerkRows.length} GERKov)?`)) return;

  const { data: insertedOrder, error: orderError } = await supabase.from('delovni_nalogi').insert({
    stranka_id: n.stranka_id,
    tip_storitve: n.tip_storitve,
    podrobnosti: n.opis,
    status: 'Plan',
    narocilo_id: n.id,
  }).select('id, stevilka').single();
  if (orderError) { alert('Napaka pri ustvarjanju delovnega naloga: ' + orderError.message); return; }

  const { data: matchedFields } = await supabase
    .from('fields')
    .select('id, cadastre_id')
    .eq('customer_id', n.stranka_id)
    .in('cadastre_id', gerkRows.map(g => g.gerk_code));
  const fieldIdByCode = Object.fromEntries((matchedFields || []).map(f => [f.cadastre_id, f.id]));

  const { data: insertedGerks, error: gerkError } = await supabase.from('delovni_nalogi_gerki').insert(
    gerkRows.map(g => ({ delovni_nalog_id: insertedOrder.id, gerk_code: g.gerk_code, kolicina_ha: g.kolicina_ha, lokacija: g.lokacija }))
  ).select('id, gerk_code');
  if (gerkError) { alert(`Delovni nalog ${insertedOrder.stevilka} je ustvarjen, a GERKi niso: ${gerkError.message}`); await loadAll(); return; }

  for (const g of insertedGerks || []) {
    const fieldId = fieldIdByCode[g.gerk_code];
    if (!fieldId) continue;
    const { error } = await supabase.from('delovni_nalogi_gerki').update({ field_id: fieldId }).eq('id', g.id);
    if (error) console.warn('field_id backfill failed for', g.gerk_code, error);
  }

  alert(`Delovni nalog ${insertedOrder.stevilka} ustvarjen.`);
  await loadAll();
}

els.narRows.addEventListener('click', e => {
  const btn = e.target.closest('[data-action]');
  if (!btn) return;
  const n = narocila.find(x => x.id === btn.dataset.id);
  if (!n) return;
  switch (btn.dataset.action) {
    case 'nar-edit': openNarocilaModal(n); break;
    case 'nar-send': openNarocilaConfirmModal(n); break;
    case 'nar-confirm': confirmNarocilo(n); break;
    case 'nar-request-data': openNarocilaDataRequestModal(n); break;
    case 'nar-create-dn': createWorkOrderFromNarocilo(n); break;
    case 'nar-delete': deleteNarocilo(n); break;
  }
});

// ── Delovni nalogi view ──────────────────────────────────────────────
function filteredOrders() {
  const q = els.orderSearch.value.trim().toLowerCase();
  return orders.filter(o => {
    if (q) {
      // GERK codes aren't shown as their own column, but still searchable —
      // matches the main Delovni Nalogi list's search, which also looks
      // past what's visibly printed in the row.
      const gerkCodes = (o.delovni_nalogi_gerki || []).map(g => g.gerk_code).join(' ');
      const hay = `${o.stevilka ?? ''} ${customerName(o.customers)} ${gerkCodes}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    if (sledStatusFilterValues.size && !sledStatusFilterValues.has(orderStatusLabel(o))) return false;
    if (sledInvoiceStatusFilterValues.size && !sledInvoiceStatusFilterValues.has(invoiceStatusLabel(o))) return false;
    return true;
  });
}

function renderOrders() {
  const rows = filteredOrders();
  if (!rows.length) {
    els.orderRows.innerHTML = `<tr><td colspan="12" class="fert-empty">${orders.length ? 'Ni zadetkov.' : 'Ni naročil.'}</td></tr>`;
    updateSelectAllState([]);
    return;
  }
  els.orderRows.innerHTML = rows.map(o => {
    const segs = allSegments(o);
    const gerkCount = (o.delovni_nalogi_gerki || []).length;
    const totalHa = (o.delovni_nalogi_gerki || []).reduce((s, g) => s + (Number(g.kolicina_ha) || 0), 0);
    const samplingDate = firstFieldStart(o);
    const sendingDate = latest(segs.map(s => s.sample_boxes?.sent_at).filter(Boolean));
    const receivedDate = earliest(segs.flatMap(s => (s.lab_soil_result || []).map(r => r.analysis_date)).filter(Boolean));
    const label = orderStatusLabel(o);
    const cls = PIPELINE_BADGE[label] ?? 'fert-badge--neutral';
    return `<tr data-open-order="${esc(o.id)}">
      <td><input type="checkbox" class="sled-select-cb" data-id="${esc(o.id)}" aria-label="Izberi nalog" ${selectedOrderIds.has(o.id) ? 'checked' : ''}></td>
      <td>${esc(o.stevilka)}</td>
      <td class="fert-strong sled-customer-cell" title="${esc(customerName(o.customers))}">${esc(customerName(o.customers))}</td>
      <td class="fert-num">${gerkCount}</td>
      <td class="fert-num">${segs.length}</td>
      <td class="fert-num">${totalHa > 0 ? totalHa.toFixed(2) : '—'}</td>
      <td>${samplingDate ? fmtDate(samplingDate) : '—'}</td>
      <td>${sendingDate ? fmtDate(sendingDate) : '—'}</td>
      <td>${fmtPlainDate(receivedDate)}</td>
      <td><div class="sled-status-cell">
        ${statusStepperSvg(label)}<span class="fert-badge ${cls}">${esc(orderDisplayLabel(o, label))}</span>
      </div></td>
      <td>${invoiceStatusCellHtml(o)}</td>
      <td class="sled-invoice-icon-col">${invoiceActionCellHtml(o)}</td>
    </tr>`;
  }).join('');
  updateSelectAllState(rows.map(o => o.id));
}

els.orderSearch.addEventListener('input', renderOrders);
// Row click opens the order (checkbox + invoice-icon clicks are handled
// separately and must not also trigger this).
els.orderRows.addEventListener('click', e => {
  if (e.target.closest('.sled-select-cb, .sled-invoice-link')) return;
  const requestBtn = e.target.closest('[data-action="sled-invoice-request"]');
  if (requestBtn) {
    const o = orders.find(x => x.id === requestBtn.dataset.id);
    if (o) window.openInvoicePreviewModal?.(o);
    return;
  }
  const retryBtn = e.target.closest('[data-action="sled-invoice-retry"]');
  if (retryBtn) {
    window.retryInvoiceRequest?.(retryBtn.dataset.racunId);
    return;
  }
  const cancelBtn = e.target.closest('[data-action="sled-invoice-cancel"]');
  if (cancelBtn) {
    window.cancelInvoiceRequest?.(cancelBtn.dataset.racunId);
    return;
  }
  const cancelNoInvoiceBtn = e.target.closest('[data-action="sled-invoice-cancel-no-invoice"]');
  if (cancelNoInvoiceBtn) {
    const o = orders.find(x => x.id === cancelNoInvoiceBtn.dataset.id);
    if (o) window.cancelCloseWithoutInvoice?.(o);
    return;
  }
  const row = e.target.closest('tr[data-open-order]');
  if (row) openOrderModal(row.dataset.openOrder);
});
els.orderRows.addEventListener('change', e => {
  const cb = e.target.closest('.sled-select-cb');
  if (!cb) return;
  if (cb.checked) selectedOrderIds.add(cb.dataset.id);
  else selectedOrderIds.delete(cb.dataset.id);
  updateSledSelectionBar();
  updateSelectAllState(filteredOrders().map(o => o.id));
});

// ── Naročila / Segmenti preklop ───────────────────────────────
els.subnavBtns.forEach(btn => btn.addEventListener('click', () => {
  els.subnavBtns.forEach(b => {
    b.classList.toggle('fert-subnav-btn--active', b === btn);
    b.setAttribute('aria-selected', b === btn ? 'true' : 'false');
  });
  const view = btn.dataset.sledView;
  els.viewNarocila.hidden = view !== 'narocila';
  els.viewOrders.hidden = view !== 'orders';
  els.viewSegments.hidden = view !== 'segments';
  els.viewBoxes.hidden = view !== 'boxes';
  els.viewInvoices.hidden = view !== 'invoices';
  els.toolbarOrders.hidden = view !== 'orders';
  els.toolbarSegments.hidden = view !== 'segments';
  els.toolbarBoxes.hidden = view !== 'boxes';
  // Each view's own floating selection bar is a fixed-position element, not
  // scoped to its view's hidden container — without this it stays visible
  // (and its selection active) after switching away (Matej, 2026-11-19:
  // the Segmenti bar kept showing on top of Pošiljke).
  if (view !== 'orders') clearSelection();
  if (view !== 'segments') clearSegSelection();
  if (view !== 'boxes') clearBoxSelection();
}));

// ── Segmenti view — obrnjena perspektiva: en delovni_nalogi_vzorci vrstica
// na vrstico namesto enega naloga (Matej, 2026-11-11). Kompakten seznam,
// stolpce bomo še dodajali. ──────────────────────────────────────
function allSegmentRows() {
  const rows = [];
  for (const o of orders) {
    for (const g of (o.delovni_nalogi_gerki || [])) {
      for (const s of (g.delovni_nalogi_vzorci || [])) rows.push({ sample: s, gerk: g, order: o });
    }
  }
  return rows;
}
function filteredSegmentRows() {
  // Separate boxes, not one combined search — a GERK code and a segment
  // number can share the same digits (Matej, 2026-11-19: typing "13881"
  // matched both), so each box only searches its own column.
  const qSeg = els.segSearchSeg.value.trim().toLowerCase();
  const qGerk = els.segSearchGerk.value.trim().toLowerCase();
  const qStranka = els.segSearchStranka.value.trim().toLowerCase();
  return allSegmentRows().filter(({ sample: s, gerk: g, order: o }) => {
    if (sledSegStatusFilterValues.size && !sledSegStatusFilterValues.has(orderStatusLabel(o))) return false;
    if (els.segHideBoxedCb.checked && segmentBoxed(s)) return false;
    if (qSeg && !String(s.sample_no ?? '').toLowerCase().includes(qSeg)) return false;
    if (qGerk && !`${g.gerk_code ?? ''} ${g.fields?.name ?? ''}`.toLowerCase().includes(qGerk)) return false;
    if (qStranka && !customerName(o.customers).toLowerCase().includes(qStranka)) return false;
    // sent_at is a timestamptz — compare only the local calendar-date part,
    // not the full timestamp, or "Do <today>" would exclude a box sent
    // today after midnight local time.
    const shipDate = s.sample_boxes?.sent_at ? new Date(s.sample_boxes.sent_at).toLocaleDateString('en-CA') : null;
    if (els.segShipDateFrom.value && (!shipDate || shipDate < els.segShipDateFrom.value)) return false;
    if (els.segShipDateTo.value && (!shipDate || shipDate > els.segShipDateTo.value)) return false;
    return true;
  });
}

// Sortable header, same fert-sort-btn look/behavior as Analize tal's own
// (Matej, 2026-11-12). `value` feeds the sort; `num` picks numeric vs
// natural-order text compare, same convention as fertilization.js.
const SEG_COLUMNS = [
  { key: 'segment',   label: 'Segment',    value: r => r.sample.sample_no },
  { key: 'nalog',     label: 'Del. nalog', value: r => r.order.stevilka },
  // Ha is the segment's own area_ha — a real zone import sets this per
  // segment; a segment with none genuinely has no known sub-area (don't
  // fall back to the GERK's total, which overstates it — Matej,
  // 2026-11-11, reconfirmed 2026-12-23 after a backfill proved the "blank"
  // cases we'd seen were actually a missed-copy bug, not missing data —
  // see backfill_segment_area_ha_from_gerk_segment.sql in supabase/archive/).
  { key: 'ha',        label: 'Ha',         value: r => r.sample.area_ha, num: true },
  { key: 'gerk',      label: 'GERK',       value: r => r.gerk.gerk_code },
  { key: 'ime',       label: 'Ime gerka',  value: r => r.gerk.fields?.name },
  { key: 'stranka',   label: 'Stranka',    value: r => customerName(r.order.customers) },
  { key: 'vzorceno',  label: 'Vzorčeno',   value: r => firstFieldStart(r.order) },
  { key: 'vzorcenje', label: 'Vzorčenje',  value: r => r.sample.sampling_note },
  { key: 'posiljka',  label: 'Pošiljka',   value: r => r.sample.sample_boxes?.label },
  { key: 'pdatum',    label: 'Datum pošiljke', value: r => r.sample.sample_boxes?.sent_at },
  // This segment's own state (box/sent/result) — deliberately separate
  // from "Status" below, which is the whole order's aggregated status
  // (Matej, 2026-12-01: one segment having a result already pushes the
  // ORDER to "Delno prejeta analiza" even though a sibling segment in the
  // same box is only itself "Poslano" — confusing without seeing both).
  // Same segmentLabel()/segmentBadgeClass() already used in the order
  // modal's own segment rows, reused here instead of a parallel copy.
  { key: 'segstatus', label: 'Stanje vzorca', value: r => segmentLabel(r.sample) },
  { key: 'status',    label: 'Status',     value: r => orderStatusLabel(r.order) },
];
function renderSegHead() {
  els.segHead.innerHTML = `<th><input type="checkbox" id="sledSegSelectAllCb" aria-label="Izberi vse segmente"></th>`
    + SEG_COLUMNS.map(col => {
      const active = segSortKey === col.key;
      const arrow = active ? (segSortDir === 'asc' ? ' ▲' : ' ▼') : '';
      const ariaSort = active ? (segSortDir === 'asc' ? 'ascending' : 'descending') : 'none';
      return `<th class="${col.num ? 'fert-num' : ''}" aria-sort="${ariaSort}">`
        + `<button type="button" class="fert-sort-btn${active ? ' fert-sort-btn--active' : ''}" data-sort="${col.key}">${col.label}${arrow}</button></th>`;
    }).join('');
  els.segSelectAllCb = document.getElementById('sledSegSelectAllCb'); // re-grab — innerHTML replaced the old node
}
els.segHead.addEventListener('click', e => {
  const btn = e.target.closest('[data-sort]');
  if (!btn) return;
  const key = btn.dataset.sort;
  segSortDir = (segSortKey === key && segSortDir === 'asc') ? 'desc' : 'asc';
  segSortKey = key;
  renderSegmentRows();
});
els.segHead.addEventListener('change', e => {
  const cb = e.target.closest('#sledSegSelectAllCb');
  if (!cb) return;
  const visible = filteredSegmentRows().map(r => r.sample.id);
  const anySelected = visible.some(id => selectedSegIds.has(id));
  if (anySelected) visible.forEach(id => selectedSegIds.delete(id));
  else visible.forEach(id => selectedSegIds.add(id));
  renderSegmentRows();
  updateSledSegSelectionBar();
});
function sortSegmentRows(rows) {
  const col = SEG_COLUMNS.find(c => c.key === segSortKey);
  if (!col) return rows;
  const dir = segSortDir === 'asc' ? 1 : -1;
  return rows
    .map(r => ({ r, v: col.value(r) }))
    .sort((a, b) => {
      const aEmpty = a.v == null || a.v === '', bEmpty = b.v == null || b.v === '';
      if (aEmpty || bEmpty) return aEmpty === bEmpty ? 0 : aEmpty ? 1 : -1;
      return dir * (col.num ? Number(a.v) - Number(b.v) : textCollator.compare(String(a.v), String(b.v)));
    })
    .map(x => x.r);
}

function renderSegmentRows() {
  renderSegHead();
  const rows = sortSegmentRows(filteredSegmentRows());
  if (!rows.length) {
    els.segRows.innerHTML = `<tr><td colspan="13" class="fert-empty">${orders.length ? 'Ni zadetkov.' : 'Ni naročil.'}</td></tr>`;
    updateSegSelectAllState([]);
    return;
  }
  els.segRows.innerHTML = rows.map(({ sample: s, gerk: g, order: o }) => {
    // Ha is the segment's own area_ha — deliberately NOT a fallback to the
    // GERK's kolicina_ha (Matej, 2026-11-11): a GERK split into several
    // segments has one ha per segment, not the whole GERK's. Reconfirmed
    // 2026-12-23: the apparently-missing values this ran into (DN 157 etc.)
    // turned out to be a backfill bug, not segments without a real area —
    // see backfill_segment_area_ha_from_gerk_segment.sql in supabase/archive/.
    const ha = s.area_ha != null ? Number(s.area_ha) : null;
    const opts = ['<option value="">—</option>']
      .concat(SAMPLE_ACTIONS.map(a => `<option value="${esc(a)}"${s.sampling_note === a ? ' selected' : ''}>${esc(a)}</option>`))
      .join('');
    // Box assignment frozen once shipped/resulted — same rule as the order
    // modal's own segment rows (renderOrderGerks' `locked`).
    const locked = segmentSent(s) || segmentHasResult(s);
    const samplingDate = firstFieldStart(o);
    const label = orderStatusLabel(o);
    const cls = PIPELINE_BADGE[label] ?? 'fert-badge--neutral';
    return `<tr data-open-order="${esc(o.id)}">
      <td><input type="checkbox" class="sled-seg-select-cb" data-id="${esc(s.id)}" aria-label="Izberi segment" ${selectedSegIds.has(s.id) ? 'checked' : ''}></td>
      <td class="fert-strong">${esc(s.sample_no)}</td>
      <td>${esc(o.stevilka)}</td>
      <td class="fert-num">${ha != null ? ha.toFixed(2) : '—'}</td>
      <td class="sled-seg-gerk-cell" title="${esc(g.gerk_code)}">${esc(g.gerk_code)}</td>
      <td class="sled-customer-cell" title="${esc(g.fields?.name ?? '—')}">${esc(g.fields?.name ?? '—')}</td>
      <td class="sled-customer-cell" title="${esc(customerName(o.customers))}">${esc(customerName(o.customers))}</td>
      <td>${samplingDate ? esc(fmtDate(samplingDate)) : '—'}</td>
      <td><select class="sample-field-input sled-seg-vzorcenje" data-sample-id="${esc(s.id)}">${opts}</select></td>
      <td><select class="sample-field-input sled-seg-box-select" data-box-select="${esc(s.id)}" ${locked ? 'disabled' : ''}>${boxSelectHtml(s)}</select></td>
      <td>${s.sample_boxes?.sent_at ? esc(fmtDate(s.sample_boxes.sent_at)) : '—'}</td>
      <td><span class="fert-badge ${segmentBadgeClass(s)}">${esc(segmentLabel(s))}</span></td>
      <td><div class="sled-status-cell">${statusStepperSvg(label)}<span class="fert-badge ${cls}">${esc(orderDisplayLabel(o, label))}</span></div></td>
    </tr>`;
  }).join('');
  updateSegSelectAllState(rows.map(r => r.sample.id));
}
els.segSearchSeg.addEventListener('input', renderSegmentRows);
els.segSearchGerk.addEventListener('input', renderSegmentRows);
els.segSearchStranka.addEventListener('input', renderSegmentRows);
els.segShipDateFrom.addEventListener('change', renderSegmentRows);
els.segShipDateTo.addEventListener('change', renderSegmentRows);
els.segHideBoxedCb.addEventListener('change', renderSegmentRows);
// Izvoz izbranih segmentov (iz selection/action bara) — isti stolpci in
// isto zaporedje kot na zaslonu, trenutno veljavno razvrščanje (Matej,
// 2026-12-17).
function exportSelectedSegments() {
  const rows = sortSegmentRows(filteredSegmentRows()).filter(r => selectedSegIds.has(r.sample.id));
  if (!rows.length) return;
  const lines = [SEG_COLUMNS.map(c => c.label).map(csvField).join(';')];
  for (const r of rows) {
    const line = SEG_COLUMNS.map(c => {
      const v = c.value(r);
      if (c.key === 'ha') return csvHa(v);
      if (c.key === 'vzorceno' || c.key === 'pdatum') return v ? fmtDate(v) : '';
      return v ?? '';
    });
    lines.push(line.map(csvField).join(';'));
  }
  const csv = '﻿' + lines.join('\r\n');
  downloadTextFile(`sledenje_segmenti_${new Date().toISOString().slice(0, 10)}.csv`, csv, 'text/csv;charset=utf-8');
}
// Row click opens the segment's own order (same modal as the Naročila
// view) — the checkbox and the Vzorčenje/Pošiljka <select>s must not also
// trigger it.
els.segRows.addEventListener('click', e => {
  if (e.target.closest('.sled-seg-select-cb, .sled-seg-vzorcenje, .sled-seg-box-select')) return;
  const row = e.target.closest('tr[data-open-order]');
  if (row) openOrderModal(row.dataset.openOrder);
});
els.segRows.addEventListener('change', async e => {
  const selectCb = e.target.closest('.sled-seg-select-cb');
  if (selectCb) {
    if (selectCb.checked) selectedSegIds.add(selectCb.dataset.id);
    else selectedSegIds.delete(selectCb.dataset.id);
    updateSledSegSelectionBar();
    updateSegSelectAllState(filteredSegmentRows().map(r => r.sample.id));
    return;
  }
  const vzorcenjeSel = e.target.closest('.sled-seg-vzorcenje');
  if (vzorcenjeSel) {
    const sampleId = vzorcenjeSel.dataset.sampleId;
    const value = vzorcenjeSel.value || null;
    const sample = allSegmentRows().find(r => r.sample.id === sampleId)?.sample;
    vzorcenjeSel.disabled = true;
    try {
      const { error } = await supabase.from('delovni_nalogi_vzorci').update({ sampling_note: value }).eq('id', sampleId);
      if (error) throw error;
      if (sample) sample.sampling_note = value;
    } catch (err) {
      alert(err.message || 'Napaka pri shranjevanju.');
      if (sample) vzorcenjeSel.value = sample.sampling_note || '';
    } finally {
      vzorcenjeSel.disabled = false;
    }
    return;
  }
  const boxSel = e.target.closest('[data-box-select]');
  if (!boxSel) return;
  const segId = boxSel.dataset.boxSelect;
  if (boxSel.value === '__new__') {
    const label = prompt('Oznaka nove pošiljke:', suggestBoxLabel());
    if (!label || !label.trim()) { renderSegmentRows(); return; }
    const box = await createBox(label.trim());
    if (box) await assignSegmentToBox(segId, box.id);
    else renderSegmentRows();
    return;
  }
  await assignSegmentToBox(segId, boxSel.value || null);
});

// ── Selection + bulk export (mirrors app.js's work-order selection bar —
// same .wlg-selection-bar/.wlg-sel-* markup/CSS, own instance) ────────
function updateSelectAllState(visibleIds) {
  const checkedCount = visibleIds.filter(id => selectedOrderIds.has(id)).length;
  els.selectAllCb.checked = visibleIds.length > 0 && checkedCount === visibleIds.length;
  els.selectAllCb.indeterminate = checkedCount > 0 && checkedCount < visibleIds.length;
}
els.selectAllCb.addEventListener('click', () => {
  const visible = filteredOrders();
  const anySelected = visible.some(o => selectedOrderIds.has(o.id));
  if (anySelected) visible.forEach(o => selectedOrderIds.delete(o.id));
  else visible.forEach(o => selectedOrderIds.add(o.id));
  renderOrders();
  updateSledSelectionBar();
});

function buildSledSelectionBar() {
  els.selectionBar.setAttribute('role', 'toolbar');
  els.selectionBar.setAttribute('aria-label', 'Skupinska dejanja za izbrana naročila');
  els.selectionBar.innerHTML = `
    <span class="wlg-sel-summary"></span>
    <button type="button" class="wlg-sel-close" data-action="sled-sel-close" aria-label="Prekliči izbiro" title="Prekliči izbiro">${SEL_ICON_CLOSE}</button>
    <span class="wlg-sel-sep" aria-hidden="true"></span>
    <div class="wlg-sel-actions">
      <button type="button" class="wlg-sel-action" data-action-id="sled-sel-export" aria-label="Izvozi izbrana naročila v Excel" title="Izvozi izbrana naročila v Excel">
        ${SEL_ICON_DOWNLOAD}<span class="wlg-sel-action-label">Izvozi</span>
      </button>
      <button type="button" class="wlg-sel-action" data-action-id="sled-sel-print" aria-label="Natisni pošiljke izbranih naročil" title="Natisni pošiljke izbranih naročil (ena pošiljka = ena stran)">
        ${SEL_ICON_PRINT}<span class="wlg-sel-action-label">Natisni</span>
      </button>
    </div>`;
  els.selectionBar.querySelector('[data-action="sled-sel-close"]').addEventListener('click', clearSelection);
  els.selectionBar.querySelector('[data-action-id="sled-sel-export"]').addEventListener('click', exportSelectedOrders);
  els.selectionBar.querySelector('[data-action-id="sled-sel-print"]').addEventListener('click', printSelectedBoxes);
}
buildSledSelectionBar();

function updateSledSelectionBar() {
  const n = selectedOrderIds.size;
  els.selectionBar.classList.toggle('wlg-selection-bar--visible', n > 0);
  if (n === 0) return;
  const summaryEl = els.selectionBar.querySelector('.wlg-sel-summary');
  if (summaryEl) summaryEl.textContent = `${n} ${n === 1 ? 'izbrano' : 'izbranih'}`;
}
function clearSelection() {
  selectedOrderIds = new Set();
  els.orderRows.querySelectorAll('.sled-select-cb').forEach(cb => { cb.checked = false; });
  updateSledSelectionBar();
  updateSelectAllState(filteredOrders().map(o => o.id));
}

// ── Segmenti: selection + bulk Vzorčenje/Pošiljka (Matej, 2026-11-11) ──
function updateSegSelectAllState(visibleIds) {
  const checkedCount = visibleIds.filter(id => selectedSegIds.has(id)).length;
  els.segSelectAllCb.checked = visibleIds.length > 0 && checkedCount === visibleIds.length;
  els.segSelectAllCb.indeterminate = checkedCount > 0 && checkedCount < visibleIds.length;
}
// (select-all click handling lives on els.segHead's delegated 'change'
// listener near renderSegHead() — the checkbox node itself is recreated on
// every render, so a listener bound directly to it wouldn't survive.)

// Placeholder-first <select>s — the bar applies a bulk change on `change`
// and immediately resets to the placeholder, rather than showing a value
// that wouldn't make sense once segments differ from each other.
function bulkVzorcenjeSelectHtml() {
  return ['<option value="__placeholder__" selected disabled>Nastavi vzorčenje…</option>', '<option value="__clear__">—</option>']
    .concat(SAMPLE_ACTIONS.map(a => `<option value="${esc(a)}">${esc(a)}</option>`))
    .join('');
}
function bulkBoxSelectHtml() {
  const openBoxes = boxes.filter(b => b.status === 'Odprta');
  return ['<option value="__placeholder__" selected disabled>Dodeli pošiljko…</option>', '<option value="__clear__">— brez pošiljke —</option>']
    .concat(openBoxes.map(b => `<option value="${esc(b.id)}">${esc(b.label)}</option>`))
    .concat([`<option value="__new__">+ Nova pošiljka…</option>`])
    .join('');
}
async function bulkSetVzorcenje(value) {
  const ids = [...selectedSegIds];
  if (!ids.length) return;
  const { error } = await supabase.from('delovni_nalogi_vzorci').update({ sampling_note: value }).in('id', ids);
  if (error) { alert('Napaka pri shranjevanju: ' + error.message); return; }
  for (const id of ids) {
    const sample = allSegmentRows().find(r => r.sample.id === id)?.sample;
    if (sample) sample.sampling_note = value;
  }
  renderSegmentRows();
  clearSegSelection();
}
async function bulkAssignBox(boxId) {
  // Same lock rule as a single row's own box <select> — already-sent or
  // already-resulted segments are silently left out of the bulk change.
  const all = allSegmentRows();
  const ids = [...selectedSegIds].filter(id => {
    const s = all.find(r => r.sample.id === id)?.sample;
    return s && !(segmentSent(s) || segmentHasResult(s));
  });
  if (!ids.length) { alert('Noben izbran segment ni na voljo za spremembo pošiljke (že poslan ali ima rezultat analize).'); return; }
  const { error } = await supabase.from('delovni_nalogi_vzorci').update({ box_id: boxId }).in('id', ids);
  if (error) { alert('Napaka pri dodeljevanju pošiljke: ' + error.message); return; }
  const boxObj = boxId ? (boxes.find(b => b.id === boxId) ?? null) : null;
  for (const id of ids) {
    const sample = all.find(r => r.sample.id === id)?.sample;
    if (sample) { sample.box_id = boxId; sample.sample_boxes = boxObj; }
  }
  renderSegmentRows();
  renderOrders();
  renderBoxesList();
  if (currentOrderId) renderOrderModal(orders.find(o => o.id === currentOrderId));
  clearSegSelection();
}

function buildSledSegSelectionBar() {
  els.segSelectionBar.setAttribute('role', 'toolbar');
  els.segSelectionBar.setAttribute('aria-label', 'Skupinska dejanja za izbrane segmente');
  els.segSelectionBar.innerHTML = `
    <span class="wlg-sel-summary"></span>
    <button type="button" class="wlg-sel-close" data-action="sled-seg-sel-close" aria-label="Prekliči izbiro" title="Prekliči izbiro">${SEL_ICON_CLOSE}</button>
    <span class="wlg-sel-sep" aria-hidden="true"></span>
    <div class="wlg-sel-actions">
      <select id="segBulkVzorcenje" class="field-input sled-bulk-select" aria-label="Nastavi vzorčenje za izbrane segmente">${bulkVzorcenjeSelectHtml()}</select>
      <select id="segBulkBox" class="field-input sled-bulk-select" aria-label="Dodeli pošiljko izbranim segmentom">${bulkBoxSelectHtml()}</select>
      <button type="button" class="wlg-sel-action" data-action-id="sled-seg-sel-export" aria-label="Izvozi izbrane segmente" title="Izvozi izbrane segmente (CSV, stolpci kot na zaslonu)">
        ${SEL_ICON_DOWNLOAD}<span class="wlg-sel-action-label">Izvozi</span>
      </button>
    </div>`;
  els.segSelectionBar.querySelector('[data-action="sled-seg-sel-close"]').addEventListener('click', clearSegSelection);
  els.segSelectionBar.querySelector('[data-action-id="sled-seg-sel-export"]').addEventListener('click', exportSelectedSegments);
  els.segSelectionBar.querySelector('#segBulkVzorcenje').addEventListener('change', async e => {
    const v = e.target.value;
    if (v === '__placeholder__') return;
    await bulkSetVzorcenje(v === '__clear__' ? null : v);
    e.target.value = '__placeholder__';
  });
  els.segSelectionBar.querySelector('#segBulkBox').addEventListener('change', async e => {
    const v = e.target.value;
    if (v === '__placeholder__') return;
    let boxId = null;
    if (v === '__new__') {
      const label = prompt('Oznaka nove pošiljke:', suggestBoxLabel());
      if (!label || !label.trim()) { e.target.value = '__placeholder__'; return; }
      const box = await createBox(label.trim());
      if (!box) { e.target.value = '__placeholder__'; return; }
      boxId = box.id;
    } else if (v !== '__clear__') {
      boxId = v;
    }
    await bulkAssignBox(boxId);
    e.target.value = '__placeholder__';
  });
}

function updateSledSegSelectionBar() {
  const n = selectedSegIds.size;
  els.segSelectionBar.classList.toggle('wlg-selection-bar--visible', n > 0);
  if (n === 0) return;
  buildSledSegSelectionBar(); // rebuilt each time — box list may have changed
  const summaryEl = els.segSelectionBar.querySelector('.wlg-sel-summary');
  if (summaryEl) summaryEl.textContent = `${n} ${n === 1 ? 'izbran' : 'izbranih'}`;
}
function clearSegSelection() {
  selectedSegIds = new Set();
  els.segRows.querySelectorAll('.sled-seg-select-cb').forEach(cb => { cb.checked = false; });
  updateSledSegSelectionBar();
  updateSegSelectAllState(filteredSegmentRows().map(r => r.sample.id));
}

// Izvoz (CSV, odpre se v Excelu) — en vzorec = ena vrstica, samo za
// trenutno izbrana naročila. Isti stolpci kot Delovni Nalogi izvoz
// (exportSelectedWorkOrdersToExcel v app.js), plus vsi laboratorijski
// stolpci na koncu (Matej, 2026-11-10: "izvoz tam naj bo identičen, le
// da ima dodane vse laboratorijske rezultate").
const LAB_EXPORT_COLS = [
  ['lab_sample_code', 'Lab. koda'], ['analysis_date', 'Datum analize'],
  ['ph_kcl', 'pH (KCl)'], ['ka', 'KA'], ['caco3_pct', 'CaCO3 %'], ['humus_pct', 'Humus %'],
  ['no3_no2_n', 'NO3+NO2-N'], ['p2o5', 'P2O5'], ['k2o', 'K2O'], ['mg', 'Mg'], ['na', 'Na'],
  ['zn', 'Zn'], ['cu', 'Cu'], ['mn', 'Mn'], ['salts_pct', 'Soli %'], ['so4_s', 'SO4-S'], ['fe', 'Fe'], ['notes', 'Opomba'],
];
// Same dot->comma fix as app.js's csvHa — a plain "8.23" opens in Excel
// as a misparsed date without it.
function csvHa(value) {
  return value == null ? '' : Number(value).toFixed(2).replace('.', ',');
}
function exportSelectedOrders() {
  const rows = orders.filter(o => selectedOrderIds.has(o.id));
  if (!rows.length) return;
  const header = ['Št. naloga', 'Datum', 'Status', 'Izvajalec', 'GERK', 'Ha', 'Ime gerka', 'Segment', 'Vzorčenje', 'Stranka', ...LAB_EXPORT_COLS.map(c => c[1])];
  const lines = [header.map(csvField).join(';')];
  for (const o of rows) {
    const datum = o.ustvarjen ? fmtDate(o.ustvarjen) : '';
    const stranka = customerName(o.customers);
    const izvajalec = o.profiles?.full_name || '';
    const base = [o.stevilka || '', datum, o.status || '', izvajalec];
    for (const g of (o.delovni_nalogi_gerki || [])) {
      const segments = [...(g.delovni_nalogi_vzorci || [])].sort((a, b) => (parseInt(a.sample_no, 10) || 0) - (parseInt(b.sample_no, 10) || 0));
      const gHa = g.kolicina_ha != null ? g.kolicina_ha : segments.reduce((sum, s) => sum + (Number(s.area_ha) || 0), 0);
      const imeGerka = g.fields?.name || '';
      const gerkBase = [...base, g.gerk_code || '', csvHa(gHa), imeGerka];
      if (!segments.length) {
        lines.push([...gerkBase, '', '', stranka, ...LAB_EXPORT_COLS.map(() => '')].map(csvField).join(';'));
        continue;
      }
      for (const s of segments) {
        const results = s.lab_soil_result?.length ? s.lab_soil_result : [null];
        for (const r of results) {
          const line = [...gerkBase, s.sample_no || '', s.sampling_note || '', stranka, ...LAB_EXPORT_COLS.map(([key]) => (r ? (r[key] ?? '') : ''))];
          lines.push(line.map(csvField).join(';'));
        }
      }
    }
  }
  const csv = '﻿' + lines.join('\r\n');
  downloadTextFile(`sledenje_narocilom_${new Date().toISOString().slice(0, 10)}.csv`, csv, 'text/csv;charset=utf-8');
}

// ── Nalog — modal: GERK groups, segment rows (št. segmenta, status, ali
// vzorčimo, škatla) + spodaj škatle, ki jih ta nalog uporablja ───────
function boxSelectHtml(seg) {
  const openBoxes = boxes.filter(b => b.status === 'Odprta');
  const options = [`<option value="">— brez pošiljke —</option>`]
    .concat(openBoxes.map(b => `<option value="${esc(b.id)}" ${b.id === seg.box_id ? 'selected' : ''}>${esc(b.label)}</option>`));
  // a segment already in a box that's since been sent isn't in openBoxes —
  // still show it as the selected option so the dropdown isn't blank.
  if (seg.box_id && !openBoxes.some(b => b.id === seg.box_id)) {
    const b = boxes.find(x => x.id === seg.box_id);
    options.push(`<option value="${esc(seg.box_id)}" selected>${esc(b?.label ?? '?')} (${esc(b?.status ?? '')})</option>`);
  }
  options.push(`<option value="__new__">+ Nova pošiljka…</option>`);
  return options.join('');
}

function segmentLabel(seg) {
  if (segmentHasResult(seg)) return 'Analiza prejeta';
  if (segmentSent(seg)) return sentStatusText(seg.sample_boxes?.sent_at);
  if (segmentBoxed(seg)) return 'V pošiljki';
  return 'Ni v pošiljki';
}
function segmentBadgeClass(seg) {
  if (segmentHasResult(seg)) return 'fert-badge--ok';
  if (segmentSent(seg)) return 'fert-badge--sent';
  if (segmentBoxed(seg)) return 'fert-badge--warn';
  return 'fert-badge--neutral';
}

function renderOrderGerks(order) {
  const gerks = order.delovni_nalogi_gerki || [];
  const groups = gerks.map(g => {
    const segs = g.delovni_nalogi_vzorci || [];
    if (!segs.length) return '';
    return `<div class="sled-gerk-group">
      <h4 class="sled-gerk-title">GERK ${esc(g.gerk_code || '—')}</h4>
      ${segs.map(s => {
        const locked = segmentSent(s) || segmentHasResult(s); // box assignment frozen once shipped
        // Red flag: still being sampled, no result yet, and not even sent
        // — once sent there's nothing wrong with still waiting on a result
        // (Matej, 2026-11-06: "poslano ne, ne more biti poslan").
        const flagNoResult = !segmentSkipped(s) && !segmentHasResult(s) && !segmentSent(s);
        return `<div class="sled-seg-row" data-seg-id="${esc(s.id)}">
          <span class="sled-seg-sample">${esc(s.sample_no)}</span>
          <span class="fert-badge ${segmentBadgeClass(s)}">${esc(segmentLabel(s))}</span>
          ${flagNoResult ? '<span class="fert-badge fert-badge--danger">⚠ Ni rezultata analize</span>' : ''}
          <label class="sled-seg-sampling"><input type="checkbox" data-sampling-toggle="${esc(s.id)}" ${segmentSkipped(s) ? '' : 'checked'}> Vzorčimo</label>
          <select class="field-input sled-seg-box-select" data-box-select="${esc(s.id)}" ${locked ? 'disabled' : ''}>${boxSelectHtml(s)}</select>
        </div>`;
      }).join('')}
    </div>`;
  }).join('');
  els.orderGerks.innerHTML = groups || '<p class="fert-hint">Ta nalog nima GERK segmentov (vzorcev).</p>';
}

// Only the boxes actually used by this order's own segments — not a
// global box browser (Matej, 2026-11-06: no separate "Škatle" surface).
function renderOrderBoxes(order) {
  const segs = allSegments(order);
  const boxIds = [...new Set(segs.map(s => s.box_id).filter(Boolean))];
  els.orderBoxesWrap.hidden = boxIds.length === 0;
  if (!boxIds.length) return;
  els.orderBoxRows.innerHTML = boxIds.map(boxId => {
    const box = boxes.find(b => b.id === boxId);
    if (!box) return '';
    const nHere = segs.filter(s => s.box_id === boxId).length;
    const statusBadge = box.status === 'Poslano'
      ? `<span class="fert-badge fert-badge--sent">${sentStatusText(box.sent_at)}</span>`
      : `<span class="fert-badge fert-badge--warn">Odprta</span>`;
    const actions = [`<button type="button" class="btn btn-secondary btn-sm" data-print-box="${esc(box.id)}">Natisni</button>`];
    if (box.status === 'Odprta') actions.push(`<button type="button" class="btn btn-primary btn-sm" data-send-box="${esc(box.id)}">Zaključi in pošlji</button>`);
    actions.push(`<button type="button" class="btn btn-secondary btn-sm" data-dpd-box="${esc(box.id)}">${box.dpd_tracking ? 'DPD ✓' : 'DPD'}</button>`);
    return `<tr>
      <td class="fert-strong">${esc(box.label)}</td>
      <td>${statusBadge}</td>
      <td class="fert-num">${nHere}</td>
      <td>${box.sent_at ? fmtDate(box.sent_at) : '—'}</td>
      <td>${box.dpd_tracking ? esc(box.dpd_tracking) : '—'}</td>
      <td><div class="sled-row-actions">${actions.join('')}</div></td>
    </tr>`;
  }).join('');
}

function renderOrderModal(order) {
  els.orderModalTitle.textContent = `Nalog ${order.stevilka ?? ''} · ${customerName(order.customers)}`;
  renderOrderGerks(order);
  renderOrderBoxes(order);
}

function openOrderModal(orderId) {
  const order = orders.find(o => o.id === orderId);
  if (!order) return;
  currentOrderId = orderId;
  renderOrderModal(order);
  showModal(els.orderModal);
}
function closeOrderModal() {
  hideModal(els.orderModal);
  currentOrderId = null;
}
els.orderModalClose.addEventListener('click', closeOrderModal);
els.orderModal.addEventListener('click', e => { if (e.target === els.orderModal) closeOrderModal(); });

function findSegment(segId) {
  for (const o of orders) for (const g of (o.delovni_nalogi_gerki || [])) {
    const seg = (g.delovni_nalogi_vzorci || []).find(s => s.id === segId);
    if (seg) return seg;
  }
  return null;
}

els.orderGerks.addEventListener('change', async e => {
  const toggle = e.target.closest('[data-sampling-toggle]');
  if (toggle) return setSamplingFlag(toggle.dataset.samplingToggle, toggle.checked);
  const sel = e.target.closest('[data-box-select]');
  if (!sel) return;
  const segId = sel.dataset.boxSelect;
  if (sel.value === '__new__') {
    const label = prompt('Oznaka nove pošiljke:', suggestBoxLabel());
    if (!label || !label.trim()) { renderOrderGerks(orders.find(o => o.id === currentOrderId)); return; }
    const box = await createBox(label.trim());
    if (box) await assignSegmentToBox(segId, box.id);
    else renderOrderGerks(orders.find(o => o.id === currentOrderId));
    return;
  }
  await assignSegmentToBox(segId, sel.value || null);
});

async function setSamplingFlag(segId, isSampling) {
  const value = isSampling ? null : 'ne pobereš';
  const { error } = await supabase.from('delovni_nalogi_vzorci').update({ sampling_note: value }).eq('id', segId);
  if (error) { alert('Napaka: ' + error.message); return; }
  const seg = findSegment(segId);
  if (seg) seg.sampling_note = value;
}

async function assignSegmentToBox(segId, boxId) {
  const { error } = await supabase.from('delovni_nalogi_vzorci').update({ box_id: boxId }).eq('id', segId);
  if (error) { alert('Napaka pri dodeljevanju pošiljke: ' + error.message); return; }
  const seg = findSegment(segId);
  if (seg) { seg.box_id = boxId; seg.sample_boxes = boxId ? (boxes.find(b => b.id === boxId) ?? null) : null; }
  if (currentOrderId) renderOrderModal(orders.find(o => o.id === currentOrderId));
  renderSegmentRows();
  renderBoxesList();
}

// Next free "BoxN_ddmmyyyy" for today — suggested as the prompt's default,
// not forced (Matej, 2026-11-19 still typed it by hand and got two boxes
// both named "BOX1"). Numbering resets daily by construction: it only
// counts existing boxes whose label already carries *today's* date suffix,
// so the first box made on a new day always starts back at 1 (Matej,
// 2026-12-07).
function ddmmyyyy(d) {
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  return `${dd}${mm}${d.getFullYear()}`;
}
function todayDDMMYYYY() {
  return ddmmyyyy(new Date());
}
function suggestBoxLabel() {
  const dateSuffix = todayDDMMYYYY();
  const re = new RegExp(`^Box(\\d+)_${dateSuffix}$`, 'i');
  const max = boxes.reduce((m, b) => {
    const n = re.exec((b.label || '').trim())?.[1];
    return n ? Math.max(m, parseInt(n, 10)) : m;
  }, 0);
  return `Box${max + 1}_${dateSuffix}`;
}

// A box's auto-generated label carries the date it was OPENED, but it
// often actually leaves on a different day (the whole reason
// promptSendDate lets you pick a real date instead of always "today" —
// see its own comment) — "Box1_11122026" shipped two days later than its
// name suggests is exactly the mix-up Matej flagged (2026-12-11). Once a
// box is actually sent, re-stamp its auto-pattern label with the real
// sent date so the name always matches reality. Only touches labels still
// matching the "BoxN_ddmmyyyy" auto-pattern — a box Matej renamed by hand
// is left exactly as he typed it.
function relabelBoxForSendDate(box, sentAtIso) {
  const m = /^(Box\d+)_\d{8}$/i.exec((box.label || '').trim());
  if (!m) return box.label;
  const dateSuffix = ddmmyyyy(new Date(sentAtIso));
  const re = new RegExp(`^Box(\\d+)_${dateSuffix}$`, 'i');
  const max = boxes.reduce((mx, b) => {
    if (b.id === box.id) return mx;
    const n = re.exec((b.label || '').trim())?.[1];
    return n ? Math.max(mx, parseInt(n, 10)) : mx;
  }, 0);
  return `Box${max + 1}_${dateSuffix}`;
}

async function createBox(label) {
  if (boxes.some(b => (b.label || '').trim().toLowerCase() === label.trim().toLowerCase())) {
    alert(`Pošiljka z imenom "${label}" že obstaja — izberi drugo ime.`);
    return null;
  }
  const { data: { user } } = await supabase.auth.getUser();
  const { data, error } = await supabase.from('sample_boxes').insert({ label, created_by: user?.id ?? null }).select('*').single();
  if (error) { alert('Napaka pri ustvarjanju pošiljke: ' + error.message); return null; }
  boxes.unshift(data);
  return data;
}

// ── Škatle v tem nalogu — Natisni / Zaključi in pošlji — deluje na
// globalni škatli (lahko vsebuje vzorce iz drugih naročil), samo odprta
// od tod, znotraj modala enega naloga (Matej, 2026-11-06: ni več ločenega
// zavihka/modala za vse škatle). ───────────────────────────────────
function samplesInBox(boxId) {
  return orders.flatMap(o => allSegments(o)
    .filter(s => s.box_id === boxId)
    .map(s => ({ ...s, stevilka: o.stevilka, stranka: customerName(o.customers), vzorceno: firstFieldStart(o) })));
}

// A box can leave the day before or after it's marked "zaključeno" in the
// app — asking for the actual date (via a real calendar picker, not a text
// prompt — Matej, 2026-11-19) instead of always stamping "now". Resolves
// to an ISO timestamp (local noon, so fmtDate's plain
// new Date(iso).getDate()/... can't shift it a day under any timezone), or
// null if cancelled.
function promptSendDate(defaultIso) {
  return new Promise(resolve => {
    els.sendDateInput.value = defaultIso;
    showModal(els.sendDateModal);
    function finish(result) {
      hideModal(els.sendDateModal);
      els.sendDateConfirmBtn.removeEventListener('click', onConfirm);
      els.sendDateCancelBtn.removeEventListener('click', onCancel);
      els.sendDateModalClose.removeEventListener('click', onCancel);
      els.sendDateModal.removeEventListener('click', onBackdrop);
      resolve(result);
    }
    function onConfirm() {
      const val = els.sendDateInput.value;
      if (!val) { alert('Izberi datum.'); return; }
      const [y, m, d] = val.split('-').map(Number);
      finish(new Date(y, m - 1, d, 12, 0, 0).toISOString());
    }
    function onCancel() { finish(null); }
    function onBackdrop(e) { if (e.target === els.sendDateModal) finish(null); }
    els.sendDateConfirmBtn.addEventListener('click', onConfirm);
    els.sendDateCancelBtn.addEventListener('click', onCancel);
    els.sendDateModalClose.addEventListener('click', onCancel);
    els.sendDateModal.addEventListener('click', onBackdrop);
  });
}

async function setDpdTracking(boxId) {
  const box = boxes.find(b => b.id === boxId);
  if (!box) return;
  const input = prompt('DPD številka za sledenje pošiljke:', box.dpd_tracking || '');
  if (input === null) return;
  const value = input.trim() || null;
  const { error } = await supabase.from('sample_boxes').update({ dpd_tracking: value }).eq('id', boxId);
  if (error) { alert('Napaka: ' + error.message); return; }
  box.dpd_tracking = value;
  renderBoxesList();
  if (currentOrderId) renderOrderModal(orders.find(o => o.id === currentOrderId));
}

// Shared by both box tables — the per-order one inside #sledOrderModal and
// the global "Škatle" subview (Matej, 2026-11-11: "morda rabimo še ločen
// podzavihek — urejanje škatle") — same actions either way, since a box can
// span several orders regardless of which table you clicked it from.
async function handleBoxRowClick(e) {
  const sendBtn = e.target.closest('[data-send-box]');
  if (sendBtn) {
    const box = boxes.find(b => b.id === sendBtn.dataset.sendBox);
    if (!box) return;
    const n = samplesInBox(box.id).length;
    if (!confirm(`Zaključiti in poslati pošiljko "${box.label}" (${n} vzorcev skupaj, lahko iz več naročil) laboratoriju?`)) return;
    const sentAt = await promptSendDate(new Date().toISOString().slice(0, 10));
    if (sentAt == null) return;
    const newLabel = relabelBoxForSendDate(box, sentAt);
    const { data: { user } } = await supabase.auth.getUser();
    const { error } = await supabase.from('sample_boxes').update({ status: 'Poslano', sent_at: sentAt, sent_by: user?.id ?? null, label: newLabel }).eq('id', box.id);
    if (error) { alert('Napaka: ' + error.message); return; }
    box.status = 'Poslano';
    box.sent_at = sentAt;
    box.label = newLabel;
    for (const o of orders) for (const g of (o.delovni_nalogi_gerki || [])) for (const s of (g.delovni_nalogi_vzorci || [])) {
      if (s.box_id === box.id) s.sample_boxes = box;
    }
    renderOrders();
    renderSegmentRows();
    renderBoxesList();
    if (currentOrderId) renderOrderModal(orders.find(o => o.id === currentOrderId));
    return;
  }
  const printBtn = e.target.closest('[data-print-box]');
  if (printBtn) printBox(boxes.find(b => b.id === printBtn.dataset.printBox));
  const dpdBtn = e.target.closest('[data-dpd-box]');
  if (dpdBtn) return setDpdTracking(dpdBtn.dataset.dpdBox);
  const deleteBtn = e.target.closest('[data-delete-box]');
  if (deleteBtn) {
    const box = boxes.find(b => b.id === deleteBtn.dataset.deleteBox);
    if (!box) return;
    const n = samplesInBox(box.id).length;
    if (!confirm(`Izbrisati pošiljko "${box.label}"?${n ? ` ${n} vzorcev v njej bo ostalo brez pošiljke (ne izbrišejo se).` : ''}`)) return;
    const { error } = await supabase.from('sample_boxes').delete().eq('id', box.id);
    if (error) { alert('Napaka pri brisanju: ' + error.message); return; }
    boxes = boxes.filter(b => b.id !== box.id);
    for (const o of orders) for (const g of (o.delovni_nalogi_gerki || [])) for (const s of (g.delovni_nalogi_vzorci || [])) {
      if (s.box_id === box.id) { s.box_id = null; s.sample_boxes = null; }
    }
    renderOrders();
    renderSegmentRows();
    renderBoxesList();
    if (currentOrderId) renderOrderModal(orders.find(o => o.id === currentOrderId));
  }
}
els.orderBoxRows.addEventListener('click', handleBoxRowClick);

// ── Škatle view — every box, any order, not scoped to one nalog (Matej,
// 2026-11-11). Same row shape as renderOrderBoxes' table, just over all of
// `boxes` instead of one order's box_ids. ───────────────────────────────
function filteredBoxesList() {
  const q = els.boxSearch.value.trim().toLowerCase();
  if (!q) return boxes;
  return boxes.filter(b => (b.label || '').toLowerCase().includes(q));
}
function updateBoxSelectAllState(visibleIds) {
  const checkedCount = visibleIds.filter(id => selectedBoxIds.has(id)).length;
  els.boxSelectAllCb.checked = visibleIds.length > 0 && checkedCount === visibleIds.length;
  els.boxSelectAllCb.indeterminate = checkedCount > 0 && checkedCount < visibleIds.length;
}
function renderBoxesList() {
  const rows = filteredBoxesList();
  if (!rows.length) {
    els.boxRows.innerHTML = `<tr><td colspan="7" class="fert-empty">${boxes.length ? 'Ni zadetkov.' : 'Ni škatel.'}</td></tr>`;
    updateBoxSelectAllState([]);
    return;
  }
  els.boxRows.innerHTML = rows.map(box => {
    const n = samplesInBox(box.id).length;
    const statusBadge = box.status === 'Poslano'
      ? `<span class="fert-badge fert-badge--sent">${sentStatusText(box.sent_at)}</span>`
      : `<span class="fert-badge fert-badge--warn">Odprta</span>`;
    const actions = [`<button type="button" class="btn btn-secondary btn-sm" data-print-box="${esc(box.id)}">Natisni</button>`];
    if (box.status === 'Odprta') actions.push(`<button type="button" class="btn btn-primary btn-sm" data-send-box="${esc(box.id)}">Zaključi in pošlji</button>`);
    actions.push(`<button type="button" class="btn btn-secondary btn-sm" data-dpd-box="${esc(box.id)}">${box.dpd_tracking ? 'DPD ✓' : 'DPD'}</button>`);
    actions.push(`<button type="button" class="btn btn-secondary btn-sm fert-danger-text" data-delete-box="${esc(box.id)}">Briši</button>`);
    return `<tr data-open-box="${esc(box.id)}">
      <td><input type="checkbox" class="sled-box-select-cb" data-id="${esc(box.id)}" aria-label="Izberi pošiljko" ${selectedBoxIds.has(box.id) ? 'checked' : ''}></td>
      <td class="fert-strong">${esc(box.label)}</td>
      <td>${statusBadge}</td>
      <td class="fert-num">${n}</td>
      <td>${box.sent_at ? fmtDate(box.sent_at) : '—'}</td>
      <td>${box.dpd_tracking ? esc(box.dpd_tracking) : '—'}</td>
      <td><div class="sled-row-actions">${actions.join('')}</div></td>
    </tr>`;
  }).join('');
  updateBoxSelectAllState(rows.map(b => b.id));
}
els.boxSearch.addEventListener('input', renderBoxesList);
els.boxRows.addEventListener('click', e => {
  if (e.target.closest('.sled-box-select-cb')) return;
  if (e.target.closest('button')) return handleBoxRowClick(e);
  const row = e.target.closest('tr[data-open-box]');
  if (row) openBoxModal(row.dataset.openBox);
});
els.boxRows.addEventListener('change', e => {
  const cb = e.target.closest('.sled-box-select-cb');
  if (!cb) return;
  if (cb.checked) selectedBoxIds.add(cb.dataset.id);
  else selectedBoxIds.delete(cb.dataset.id);
  updateSledBoxSelectionBar();
  updateBoxSelectAllState(filteredBoxesList().map(b => b.id));
});
els.boxSelectAllCb.addEventListener('click', () => {
  const visible = filteredBoxesList();
  const anySelected = visible.some(b => selectedBoxIds.has(b.id));
  if (anySelected) visible.forEach(b => selectedBoxIds.delete(b.id));
  else visible.forEach(b => selectedBoxIds.add(b.id));
  renderBoxesList();
  updateSledBoxSelectionBar();
});

function closeBoxModal() { hideModal(els.boxModal); }
function openBoxModal(boxId) {
  const box = boxes.find(b => b.id === boxId);
  if (!box) return;
  els.boxModalTitle.textContent = `Pošiljka ${box.label ?? ''}`;
  const items = samplesInBox(boxId).sort((a, b) =>
    (a.stevilka || '').localeCompare(b.stevilka || '', 'sl', { numeric: true }) || (a.gerk_code || '').localeCompare(b.gerk_code || '', 'sl'));
  els.boxContentRows.innerHTML = items.length
    ? items.map(it => `<tr>
        <td class="fert-strong">${esc(it.sample_no)}</td>
        <td>${esc(it.stevilka)}</td>
        <td>${esc(it.stranka)}</td>
        <td>${it.vzorceno ? esc(fmtDate(it.vzorceno)) : '—'}</td>
      </tr>`).join('')
    : `<tr><td colspan="4" class="fert-empty">Pošiljka je prazna.</td></tr>`;
  showModal(els.boxModal);
}
els.boxModalClose.addEventListener('click', closeBoxModal);
els.boxModal.addEventListener('click', e => { if (e.target === els.boxModal) closeBoxModal(); });

// One box = printBoxes([box]); bulk print (selection action bar) reuses
// the same page markup, one per box, each on its own printed page — the
// browser's own "Save as PDF" in the print dialog is the "pripravi PDF"
// step (no server-side PDF generation needed for a simple tabular sheet).
function printBox(box) {
  if (box) printBoxes([box]);
}

// English, only Order + Segment (Matej, 2026-11-19) — the sheet that
// physically travels with the box; the full Eurofins manifest (customer,
// GERK, …) is a separate export (exportEurofinsBoxes below).
function boxPageHtml(box, isLast) {
  const items = samplesInBox(box.id).sort((a, b) =>
    (a.stevilka || '').localeCompare(b.stevilka || '', 'sl', { numeric: true }) || (a.gerk_code || '').localeCompare(b.gerk_code || '', 'sl'));
  return `<section class="sled-print-page"${isLast ? '' : ' style="page-break-after: always;"'}>
<h1>Shipment: ${esc(box.label)}</h1>
<p class="meta">${items.length} samples · printed ${new Date().toLocaleString('en-GB')}</p>
<table><thead><tr><th>Order</th><th>Segment</th></tr></thead>
<tbody>${items.map(it => `<tr><td>${esc(it.stevilka)}</td><td>${esc(it.sample_no)}</td></tr>`).join('')}</tbody>
</table>
</section>`;
}

function printBoxes(boxList) {
  if (!boxList.length) return;
  const win = window.open('', '_blank');
  if (!win) { alert('Brskalnik je blokiral novo okno — dovoli pojavna okna za to stran.'); return; }
  const title = boxList.length === 1 ? `Pošiljka ${boxList[0].label}` : `${boxList.length} pošiljk`;
  const pages = boxList.map((box, i) => boxPageHtml(box, i === boxList.length - 1)).join('');
  win.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>${esc(title)}</title>
<style>
  body { font-family: Arial, sans-serif; padding: 24px; color: #111; }
  h1 { font-size: 20px; margin: 0 0 4px; }
  p.meta { color: #555; margin: 0 0 20px; font-size: 13px; }
  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th, td { border: 1px solid #999; padding: 6px 8px; text-align: left; }
  th { background: #eee; }
</style></head><body>
${pages}
<script>window.onload = () => window.print();<\/script>
</body></html>`);
  win.document.close();
}

// "Natisni" on the selection bar — every box used by the SELECTED orders'
// own segments, one page per box, full contents of each (same as opening
// it from inside an order — a box can hold samples from other orders too).
function printSelectedBoxes() {
  const selected = orders.filter(o => selectedOrderIds.has(o.id));
  const boxIds = [...new Set(selected.flatMap(o => allSegments(o).map(s => s.box_id).filter(Boolean)))];
  if (!boxIds.length) { alert('Izbrana naročila nimajo nobenega vzorca v pošiljki.'); return; }
  const boxList = boxIds.map(id => boxes.find(b => b.id === id)).filter(Boolean);
  printBoxes(boxList);
}

// ── Škatle — bulk selection + export (Matej, 2026-11-19): a plain
// Order/Segment CSV (English headers) and the full Eurofins lab
// submission form, both over whichever boxes are checked. ─────────────
function exportSelectedBoxesSimple(boxList) {
  const items = boxList.flatMap(b => samplesInBox(b.id));
  if (!items.length) { alert('Izbrane pošiljke so prazne.'); return; }
  const lines = [['Order', 'Segment'].map(csvField).join(';')];
  for (const it of items) lines.push([it.stevilka ?? '', it.sample_no ?? ''].map(csvField).join(';'));
  const csv = '﻿' + lines.join('\r\n');
  downloadTextFile(`shipment_export_${shipmentDateForFilename(boxList)}.csv`, csv, 'text/csv;charset=utf-8');
}

// xlsx matching Proagrar's existing manual submission form exactly
// (Podatki/Proagrar_Eurofins_sample list_*.xlsx — same fixed labels/merges,
// column B = sample code, E always 1, F always 'Extended', last row the
// total count). Built with the same lazy SheetJS loader fertilization.js
// uses for its own Excel export.
const EUROFINS_TITLE = 'Talajmintavételi összesítő és laborvizsgálati megrendelő / Popis uzoraka tla i naručitelj laboratorijskih ispitivanja';
function eurofinsSampleCode(sampleNo) {
  const s = String(sampleNo ?? '').trim();
  return /^\d+$/.test(s) ? Number(s) : s;
}
async function exportEurofinsBoxes(boxList) {
  const items = boxList.flatMap(b => samplesInBox(b.id));
  if (!items.length) { alert('Izbrane pošiljke so prazne.'); return; }
  const rows = [
    [EUROFINS_TITLE, '', '', '', '', ''],
    ['', '', '', '', '', ''],
    ['', '', '', '', '', ''],
    ['Mintavételt végezte:/ Uzorkovanje je izvršio:', '', '', '', '', ''],
    ['Jármű: / Registarski broj vozila', '', '', '', '', ''],
    ['Dátum: / Datum:', '', '', '', '', ''],
    ['Helye: / Mjesto uzorkovanja', 'SLOVENIA', '', '', '', ''],
    ['Gazdaság: / Naziv tvrtke', 'Proagrar d.o.o.', '', '', '', ''],
    ['Cím (ir, sz,, helység, utca, házszám):/ Adresa tvrtke:', '', '', '', '', ''],
    ['Mintázott tábla / Identifikator područja s uzorkom', '', '', '', 'Minta (db)/\nuzorak (komad)', 'TVG Típusa / vrsta ispitivanja tla*'],
    ['', '', '', '', '', ''],
    ['Blokk azonosítója /\nIdentifikator površine zemljišta', 'Minta kódja / \nidentifikacijski kod uzorka', 'Neve/ Sorszáma \nBroj zemljišne čestice', 'Terület (ha)/ \nVeličina zemljišta (ha)', '', ''],
  ];
  for (const it of items) rows.push(['', eurofinsSampleCode(it.sample_no), '', '', 1, 'Extended']);
  rows.push(['', '', '', '', items.length, '']);

  const XLSX = await loadSheetJs();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!merges'] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 5 } },  // A1:F1
    { s: { r: 9, c: 0 }, e: { r: 10, c: 3 } }, // A10:D11
    { s: { r: 9, c: 4 }, e: { r: 11, c: 4 } }, // E10:E12
    { s: { r: 9, c: 5 }, e: { r: 11, c: 5 } }, // F10:F12
  ];
  ws['!cols'] = [{ wch: 32 }, { wch: 20 }, { wch: 20 }, { wch: 16 }, { wch: 10 }, { wch: 14 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Samples');
  XLSX.writeFile(wb, `Eurofins_sample_list_${shipmentDateForFilename(boxList)}.xlsx`);
}

function buildSledBoxSelectionBar() {
  els.boxSelectionBar.setAttribute('role', 'toolbar');
  els.boxSelectionBar.setAttribute('aria-label', 'Skupinska dejanja za izbrane pošiljke');
  els.boxSelectionBar.innerHTML = `
    <span class="wlg-sel-summary"></span>
    <button type="button" class="wlg-sel-close" data-action="sled-box-sel-close" aria-label="Prekliči izbiro" title="Prekliči izbiro">${SEL_ICON_CLOSE}</button>
    <span class="wlg-sel-sep" aria-hidden="true"></span>
    <div class="wlg-sel-actions">
      <button type="button" class="wlg-sel-action" data-action-id="sled-box-sel-export" aria-label="Izvozi izbrane pošiljke" title="Izvozi izbrane pošiljke (Order, Segment)">
        ${SEL_ICON_DOWNLOAD}<span class="wlg-sel-action-label">Izvozi</span>
      </button>
      <button type="button" class="wlg-sel-action" data-action-id="sled-box-sel-eurofins" aria-label="Eurofins izvoz" title="Eurofins izvoz — prijavni list za laboratorij">
        ${SEL_ICON_DOWNLOAD}<span class="wlg-sel-action-label">Eurofins izvoz</span>
      </button>
    </div>`;
  els.boxSelectionBar.querySelector('[data-action="sled-box-sel-close"]').addEventListener('click', clearBoxSelection);
  els.boxSelectionBar.querySelector('[data-action-id="sled-box-sel-export"]').addEventListener('click', () => {
    exportSelectedBoxesSimple(boxes.filter(b => selectedBoxIds.has(b.id)));
  });
  els.boxSelectionBar.querySelector('[data-action-id="sled-box-sel-eurofins"]').addEventListener('click', () => {
    exportEurofinsBoxes(boxes.filter(b => selectedBoxIds.has(b.id)));
  });
}
buildSledBoxSelectionBar();

function updateSledBoxSelectionBar() {
  const n = selectedBoxIds.size;
  els.boxSelectionBar.classList.toggle('wlg-selection-bar--visible', n > 0);
  if (n === 0) return;
  const summaryEl = els.boxSelectionBar.querySelector('.wlg-sel-summary');
  if (summaryEl) summaryEl.textContent = `${n} ${n === 1 ? 'izbrana' : 'izbranih'}`;
}
function clearBoxSelection() {
  selectedBoxIds = new Set();
  els.boxRows.querySelectorAll('.sled-box-select-cb').forEach(cb => { cb.checked = false; });
  updateSledBoxSelectionBar();
  updateBoxSelectAllState(filteredBoxesList().map(b => b.id));
}

// app.js's switchTab() shows/hides #panelSledenje itself — this just
// (re)loads fresh data every time the tab is opened, same as every other
// admin tab's own click listener on the same button (fertilization.js,
// planning.js).
els.tab.addEventListener('click', loadAll);

// Lets app.js's openInvoicePreviewModal/retryInvoiceRequest/
// cancelInvoiceRequest (the "Pripravi račun" review modal + actions,
// triggered here via the icon in invoiceActionIcon()) refresh this list
// after a successful write, without app.js knowing anything about this
// module — set as soon as this module loads (script order in app.html
// guarantees app.js's own window.* assignments run first).
window.sledenjeRefreshOrders = loadAll;

// Called from app.js's switchTab() when navigating away from this tab
// entirely — the three floating selection bars (clearSelection/
// clearSegSelection/clearBoxSelection) are fixed-position elements outside
// #panelSledenje, so hiding that panel alone doesn't hide them (same root
// cause as the Naročila/Segmenti/Škatle subnav fix above, Matej,
// 2026-11-19); this just reuses the same three clear functions when the
// whole tab, not just its subview, is switched away from (Matej,
// 2026-12-01: bar stayed visible over Delovni nalogi after switching tabs).
window.sledenjeClearSelections = () => {
  clearSelection();
  clearSegSelection();
  clearBoxSelection();
};

// Called from app.js's addCustomerForm submit handler once a new customer
// created via the Naročila modal's "+ Dodaj novo stranko" (context
// 'narocilo') is actually saved — same window-bridge pattern as
// window.selectKarticaCustomer. app.js's own `customers` array doesn't
// overlap with this module's narCustomers, so re-fetch the row here
// rather than trying to pass the whole object across the module boundary.
window.sledenjeNarocilaCustomerCreated = async (id) => {
  const { data } = await supabase.from('customers')
    .select('id, naziv, company_name, contact_name, phone, email, address_street, address_city, address_post_code, country, vat_number')
    .eq('id', id).single();
  if (!data) return;
  narCustomers.push(data);
  narCustomers.sort((a, b) => customerName(a).localeCompare(customerName(b)));
  if (!els.narModal.hidden) {
    els.narStrankaInput.value = customerName(data);
    els.narStrankaId.value = data.id;
    narAutofillAllHa();
  }
};
