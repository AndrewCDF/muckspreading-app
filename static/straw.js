const STORAGE_KEY = 'straw-bale-recorder-v1';
const state = { fields: [], stocktakes: [], loads: [], stockMovements: [], customers: [] };
let map = null;
let markerLayer = null;
let dashMap = null;
let dashMarkerLayer = null;
let mapOpened = false;
let pendingFieldLocation = null;
let serverStateAvailable = false;

const els = {};

window.addEventListener('DOMContentLoaded', async () => {
  collectElements();
  els.seasonYear.textContent = new Date().getFullYear();
  bindEvents();
  await hydrateState();
  render();
  initMap();
});

function collectElements() {
  [
    'seasonYear', 'seasonTotal', 'cropTotals', 'customerTotals', 'dailyFieldsTotal', 'dailyBalesTotal', 'dailyMoistureAverage',
    'recentFields', 'fieldList', 'estimatedStock', 'latestStocktakeTotal', 'removedSinceStocktake', 'mapFallback',
    'boughtInSinceStocktake', 'pendingLoads', 'completedLoads', 'stocktakeHistory', 'stockMovementsList',
    'fieldSearch', 'addFieldButtonFields', 'addStocktakeButton', 'addStockMovementButton', 'fieldDialog',
    'fieldForm', 'fieldDialogTitle', 'closeFieldDialogButton', 'fieldId', 'fieldCustomer', 'fieldFarm',
    'fieldName', 'fieldHectares', 'fieldBales', 'fieldMoisture', 'fieldCrop', 'fieldPhoto', 'photoPreview',
    'deleteFieldButton', 'partCompleteButton', 'completeFieldButton', 'addDeliveryButton', 'recentDeliveries',
    'deliveryDialog', 'deliveryForm', 'deliveryDialogTitle', 'closeDeliveryDialogButton', 'deliveryId',
    'deliveryCustomer', 'deliveryFarm', 'deliveryCrop', 'deliveryRegistration', 'deliveryLoadedBy', 'deliveryWeightToFollow', 'deliveryWeightToFollowRow', 'deleteDeliveryButton', 'deliveryPerBale', 'deliveryPerTon', 'deliveryDateTime', 'deliveryBales', 'deliveryWeight', 'deliveryBaleWeight',
    'loadsList', 'loadsCount', 'loadsBales', 'loadsWeight', 'loadsAverage',
    'deliveryStatus', 'saveDeliveryButton', 'stocktakeDialog', 'stocktakeForm', 'closeStocktakeButton',
    'stocktakeDate', 'stocktakeBales', 'stocktakeNotes', 'stockMovementDialog', 'stockMovementForm',
    'stockMovementDialogTitle', 'closeStockMovementButton', 'stockMovementId', 'stockMovementType',
    'stockMovementDate', 'stockMovementCustomer', 'stockMovementBales', 'stockMovementNotes',
    'deleteStockMovementButton'
  ].forEach((id) => { els[id] = document.getElementById(id); });
  setUpRememberedFields();
}

// Remembered fields: type into the box and the list below filters to match; tap ▾ to see every option.
// Anything new that is typed is saved with the load and appears in the list next time.
// Call refreshCombo(id) after setting the input from code (it only matters while the list is open).
const combos = {};

function uniqueValues(values) {
  const seen = new Set();
  const out = [];
  values.forEach((value) => {
    const text = String(value || '').trim();
    if (text && !seen.has(text.toLowerCase())) { seen.add(text.toLowerCase()); out.push(text); }
  });
  return out;
}

function settingsFarms() {
  try { return JSON.parse(document.getElementById('settingsFarms')?.textContent || '[]'); } catch (error) { return []; }
}

function loadValues(key, customerFirst = false) {
  let loads = [...state.loads];
  if (customerFirst) {
    const customer = els.deliveryCustomer.value.trim().toLowerCase();
    loads = loads.sort((a, b) => Number((b.customer || '').toLowerCase() === customer) - Number((a.customer || '').toLowerCase() === customer));
  }
  return uniqueValues(loads.map((load) => load[key]));
}

const sortedNames = (values) => uniqueValues(values).sort((a, b) => a.localeCompare(b, 'en', { sensitivity: 'base' }));

function cropOptions() {
  try { return JSON.parse(document.getElementById('strawCrops')?.textContent || '[]'); } catch (error) { return []; }
}

const REMEMBERED = {
  deliveryCrop: () => uniqueValues([...cropOptions(), ...state.loads.map((load) => load.crop)]),
  deliveryCustomer: () => sortedNames(state.customers),
  deliveryFarm: () => loadValues('farm', true),
  deliveryRegistration: () => loadValues('registration').filter((reg) => reg !== 'NOT RECORDED'),
  deliveryLoadedBy: () => sortedNames(state.loads.map((load) => load.loaded_by)),
  fieldCustomer: () => sortedNames(state.customers),
  fieldFarm: () => sortedNames([...settingsFarms(), ...state.fields.map((field) => field.farm)]),
  stockMovementCustomer: () => sortedNames(['Ducks at home', ...state.customers])
};

function setUpRememberedFields() {
  Object.entries(REMEMBERED).forEach(([id, values]) => {
    const input = els[id] || document.getElementById(id);
    if (input) combos[id] = makeCombo(input, values);
  });
}

function makeCombo(input, values) {
  const noun = input.dataset.remember || 'one';
  const wrap = document.createElement('div');
  wrap.className = 'combo';
  input.before(wrap);
  input.removeAttribute('list');
  input.setAttribute('autocomplete', 'off');
  input.setAttribute('role', 'combobox');
  input.setAttribute('aria-autocomplete', 'list');
  input.setAttribute('aria-expanded', 'false');
  if (!input.placeholder) input.placeholder = `Type or choose ${noun}`;
  const toggle = document.createElement('button');
  toggle.type = 'button';
  toggle.className = 'combo-toggle';
  toggle.tabIndex = -1;
  toggle.setAttribute('aria-label', `Show every ${noun}`);
  toggle.textContent = '▾';
  const list = document.createElement('ul');
  list.className = 'combo-list';
  list.id = `${input.id}Options`;
  list.setAttribute('role', 'listbox');
  list.hidden = true;
  input.setAttribute('aria-controls', list.id);
  wrap.append(input, toggle, list);

  let active = -1;
  let shown = [];
  const close = () => { list.hidden = true; input.setAttribute('aria-expanded', 'false'); active = -1; };
  const pick = (value) => {
    input.value = value;
    close();
    input.dispatchEvent(new Event('change', { bubbles: true }));
  };
  const open = (showAll = false) => {
    const typed = input.value.trim().toLowerCase();
    const options = values();
    shown = showAll || !typed ? options : options.filter((value) => value.toLowerCase().includes(typed));
    const exact = options.some((value) => value.toLowerCase() === typed);
    const items = shown.map((value, index) => {
      const item = document.createElement('li');
      item.setAttribute('role', 'option');
      item.className = 'combo-option';
      item.dataset.index = index;
      item.textContent = value;
      return item;
    });
    if (typed && !exact) {
      const note = document.createElement('li');
      note.className = 'combo-note';
      note.textContent = `New ${noun}: "${input.value.trim()}" will be remembered when saved`;
      items.push(note);
    } else if (!items.length) {
      const note = document.createElement('li');
      note.className = 'combo-note';
      note.textContent = `Nothing saved yet. Type a ${noun} and it will be remembered.`;
      items.push(note);
    }
    list.replaceChildren(...items);
    active = -1;
    list.hidden = false;
    input.setAttribute('aria-expanded', 'true');
  };
  const highlight = (index) => {
    const options = list.querySelectorAll('.combo-option');
    if (!options.length) return;
    active = (index + options.length) % options.length;
    options.forEach((option, i) => option.classList.toggle('is-active', i === active));
    options[active].scrollIntoView({ block: 'nearest' });
  };

  input.addEventListener('focus', () => open());
  input.addEventListener('input', () => open());
  input.addEventListener('blur', () => setTimeout(close, 150));
  input.addEventListener('keydown', (event) => {
    if (event.key === 'ArrowDown') { event.preventDefault(); if (list.hidden) open(); highlight(active + 1); }
    else if (event.key === 'ArrowUp') { event.preventDefault(); highlight(active - 1); }
    else if (event.key === 'Enter' && !list.hidden && active >= 0) { event.preventDefault(); pick(shown[active]); }
    else if (event.key === 'Escape' && !list.hidden) { event.preventDefault(); event.stopPropagation(); close(); }
  });
  // pointerdown + preventDefault keeps the keyboard and focus in the box while an option is tapped
  list.addEventListener('pointerdown', (event) => {
    event.preventDefault();
    const option = event.target.closest('.combo-option');
    if (option) pick(shown[Number(option.dataset.index)]);
  });
  toggle.addEventListener('pointerdown', (event) => event.preventDefault());
  toggle.addEventListener('click', () => {
    if (!list.hidden) { close(); return; }
    input.focus({ preventScroll: true });
    open(true);
  });
  return { refresh() { if (!list.hidden) open(); }, close };
}

function refreshCombo(id) {
  if (combos[id]) combos[id].refresh();
}

function bindEvents() {
  document.querySelectorAll('[data-nav]').forEach((button) => {
    button.addEventListener('click', () => showView(button.dataset.nav));
  });
  els.addFieldButtonFields.addEventListener('click', () => openFieldDialog());
  els.fieldSearch.addEventListener('input', renderFieldList);
  els.fieldForm.addEventListener('submit', saveFieldFromForm);
  els.closeFieldDialogButton.addEventListener('click', closeFieldDialog);
  els.deleteFieldButton.addEventListener('click', deleteCurrentField);
  els.partCompleteButton.addEventListener('click', () => saveFieldWithStatus('part-complete'));
  els.completeFieldButton.addEventListener('click', () => saveFieldWithStatus('complete'));
  els.fieldPhoto.addEventListener('change', handlePhotoSelection);
  els.fieldDialog.addEventListener('close', () => { pendingFieldLocation = null; });
  els.addDeliveryButton.addEventListener('click', () => openDeliveryDialog());
  els.deliveryForm.addEventListener('submit', saveDeliveryFromForm);
  els.deliveryBales.addEventListener('input', updateDeliveryBaleWeight);
  els.deliveryCustomer.addEventListener('change', () => refreshCombo('deliveryFarm'));
  els.deleteDeliveryButton.addEventListener('click', deleteCurrentDelivery);
  els.deliveryWeight.addEventListener('input', updateWeightToFollow);
  // Per bale / per ton: one or the other (tick again to clear).
  [els.deliveryPerBale, els.deliveryPerTon].forEach((box) => box.addEventListener('change', () => {
    if (box.checked) [els.deliveryPerBale, els.deliveryPerTon].forEach((other) => { if (other !== box) other.checked = false; });
  }));
  document.querySelectorAll('[data-loads-filter]').forEach((button) => {
    button.addEventListener('click', () => { loadsFilter = button.dataset.loadsFilter; renderLoadsPage(); });
  });
  els.deliveryWeight.addEventListener('input', updateDeliveryBaleWeight);
  els.closeDeliveryDialogButton.addEventListener('click', () => els.deliveryDialog.close());
  els.addStocktakeButton.addEventListener('click', openStocktakeDialog);
  els.stocktakeForm.addEventListener('submit', saveStocktake);
  els.closeStocktakeButton.addEventListener('click', () => els.stocktakeDialog.close());
  els.addStockMovementButton.addEventListener('click', () => openStockMovementDialog());
  els.stockMovementForm.addEventListener('submit', saveStockMovement);
  els.closeStockMovementButton.addEventListener('click', () => els.stockMovementDialog.close());
  els.stockMovementType.addEventListener('change', updateStockMovementDefaults);
  els.deleteStockMovementButton.addEventListener('click', deleteCurrentStockMovement);
}

function showView(viewName) {
  document.querySelectorAll('.view').forEach((view) => view.classList.toggle('active', view.id === `${viewName}View`));
  document.querySelectorAll('[data-nav]').forEach((button) => {
    button.classList.toggle('active', button.dataset.nav === viewName);
    if (button.classList.contains('af-menu-item')) {
      if (button.dataset.nav === viewName) button.setAttribute('aria-current', 'page'); else button.removeAttribute('aria-current');
    }
  });
  if (viewName === 'dashboard' && dashMap) {
    setTimeout(() => { dashMap.invalidateSize(); renderMapMarkers(); }, 80);
  }
  if (viewName === 'map' && map) {
    setTimeout(() => {
      map.invalidateSize();
      renderMapMarkers();
      if (!mapOpened) fitMapToFields();
      mapOpened = true;
    }, 80);
  }
}

function loadLocalState() {
  try {
    const saved = JSON.parse(localStorage.getItem(STORAGE_KEY));
    if (saved && typeof saved === 'object') {
      return {
        fields: Array.isArray(saved.fields) ? saved.fields : [],
        stocktakes: Array.isArray(saved.stocktakes) ? saved.stocktakes : [],
        loads: Array.isArray(saved.loads) ? saved.loads : [],
        stockMovements: Array.isArray(saved.stockMovements) ? saved.stockMovements : [],
        customers: Array.isArray(saved.customers) ? saved.customers : []
      };
    }
  } catch (error) {
    console.warn('Unable to load saved straw records', error);
  }
  return { fields: [], stocktakes: [], loads: [], stockMovements: [], customers: [] };
}

function saveState() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  if (serverStateAvailable) saveServerState();
}

async function hydrateState() {
  const localState = loadLocalState();
  Object.assign(state, localState);
  try {
    const response = await fetch('/api/straw/state', { cache: 'no-store' });
    if (!response.ok) throw new Error('Unable to load Straw app records');
    const serverState = await response.json();
    serverStateAvailable = true;
    const serverHasRecords = serverState.fields.length || serverState.stocktakes.length || serverState.stockMovements.length;
    const localHasRecords = state.fields.length || state.stocktakes.length || state.stockMovements.length;
    if (serverHasRecords) {
      state.fields = serverState.fields;
      state.stocktakes = serverState.stocktakes;
      state.stockMovements = serverState.stockMovements;
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } else if (localHasRecords) {
      await saveServerState();
    }
  } catch (error) {
    console.warn('Unable to load central Straw app records', error);
  }
  try {
    const response = await fetch('/api/straw/deliveries', { cache: 'no-store' });
    if (!response.ok) throw new Error('Unable to load deliveries');
    state.loads = (await response.json()).deliveries;
  } catch (error) {
    console.warn('Unable to load delivered loads', error);
    state.loads = Array.isArray(state.loads) ? state.loads : [];
  }
  try {
    const response = await fetch('/api/straw/customers', { cache: 'no-store' });
    if (!response.ok) throw new Error('Unable to load straw customers');
    state.customers = (await response.json()).customers;
  } catch (error) {
    console.warn('Unable to load straw customers', error);
    state.customers = Array.isArray(state.customers) ? state.customers : [];
  }
  for (const field of state.fields) addCustomerLocally(field.customer);
}

async function saveServerState() {
  try {
    const response = await fetch('/api/straw/state', {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ fields: state.fields, stocktakes: state.stocktakes, stockMovements: state.stockMovements })
    });
    serverStateAvailable = response.ok;
  } catch (error) {
    serverStateAvailable = false;
    console.warn('Unable to save central Straw app records', error);
  }
}

function render() {
  renderTotals();
  renderFieldList();
  renderRecentFields();
  renderDeliveries();
  renderStock();
  renderStrawCustomers();
  renderMapMarkers();
}

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>'"]/g, (character) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' }[character]));
}

function formatDeliveryDate(value) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value || '')) return value || 'No date';
  return new Date(`${value}T12:00:00`).toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' });
}

// Weight per bale from the load's total weight (kg) and bale count, e.g. 2940 kg over 12 bales -> 245 kg.
function kgPerBale(weight, bales) {
  const kg = Number(weight);
  const count = Number(bales);
  if (!(kg > 0) || !(count > 0)) return null;
  return kg / count;
}

function formatKg(value) {
  return `${Number(value).toLocaleString('en-GB', { maximumFractionDigits: 1 })} kg`;
}

function deliveryCards(deliveries) {
  return deliveries.map((delivery) => `
    <div class="field-card delivery-card">
      <div><strong>${escapeHtml(delivery.customer)}</strong>${delivery.registration ? `<span class="delivery-reg">${escapeHtml(delivery.registration)}</span>` : ''}</div>
      ${delivery.farm ? `<div class="delivery-farm">${escapeHtml(delivery.farm)}</div>` : ''}
      <div>${escapeHtml(formatDeliveryDate(delivery.delivery_date))} at ${escapeHtml(delivery.delivery_time)}</div>
      ${delivery.loaded_by ? `<div class="delivery-loaded-by">Loaded / delivered by ${escapeHtml(delivery.loaded_by)}</div>` : ''}
      <div>${[
        `${Number(delivery.bale_total || 0)} bales`,
        delivery.crop ? escapeHtml(delivery.crop) : '',
        delivery.weight_total ? `Weight: ${escapeHtml(formatKg(delivery.weight_total))}` : (awaitingWeight(delivery) ? '<strong class="awaiting-weight">Awaiting weight</strong>' : ''),
        { bale: 'Per bale', ton: 'Per ton' }[delivery.charge_basis] || ''
      ].filter(Boolean).join(' · ')}</div>
      ${kgPerBale(delivery.weight_total, delivery.bale_total) ? `<div class="bale-weight">${escapeHtml(formatKg(kgPerBale(delivery.weight_total, delivery.bale_total)))} per bale</div>` : ''}
      <div class="dialog-actions delivery-actions">
        <button class="secondary-action" type="button" data-edit-delivery="${delivery.id}">Edit Load Out</button>
        ${delivery.invoiced_at
          ? `<button class="invoiced-button is-invoiced" type="button" data-invoiced-delivery="${delivery.id}" data-invoiced="true" aria-pressed="true">✓ Invoiced</button>`
          : `<button class="invoiced-button" type="button" data-invoiced-delivery="${delivery.id}" data-invoiced="false" aria-pressed="false">Mark invoiced</button>`}
      </div>
    </div>
  `).join('');
}

// A load waits for a weight only if it has none and was ticked "Weight to follow" (older loads count as ticked).
function awaitingWeight(load) {
  return !load.weight_total && Number(load.weight_to_follow ?? 1) === 1;
}

function bindDeliveryEditButtons(container) {
  container.querySelectorAll('[data-edit-delivery]').forEach((button) => {
    button.addEventListener('click', () => openDeliveryDialog(Number(button.dataset.editDelivery)));
  });
  container.querySelectorAll('[data-invoiced-delivery]').forEach((button) => {
    button.addEventListener('click', () => toggleInvoiced(button));
  });
}

// Invoiced: one tap marks the load invoiced; tapping ✓ Invoiced asks before taking the mark off.
async function toggleInvoiced(button) {
  const id = Number(button.dataset.invoicedDelivery);
  const invoiced = button.dataset.invoiced !== 'true';
  if (!invoiced && !window.confirm('Mark this load out as not invoiced?')) return;
  button.disabled = true;
  try {
    const response = await fetch(`/api/straw/deliveries/${id}/invoiced`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ invoiced })
    });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || 'Unable to update this load out.');
    state.loads = state.loads.map((item) => (Number(item.id) === id ? result.delivery : item));
    saveState();
    render();
  } catch (error) {
    button.disabled = false;
    window.alert(error.message);
  }
}

let loadsFilter = 'all';

function renderDeliveries() {
  const recent = [...state.loads].slice(0, 5);
  els.recentDeliveries.innerHTML = recent.length ? deliveryCards(recent) : '<div class="field-card">No deliveries recorded yet.</div>';
  bindDeliveryEditButtons(els.recentDeliveries);
  renderLoadsPage();
}

// The Loads out page: every load, newest first, with totals and a filter.
function renderLoadsPage() {
  if (!els.loadsList) return;
  const loads = [...state.loads];
  const weighed = loads.filter((load) => Number(load.weight_total) > 0);
  const weighedKg = weighed.reduce((sum, load) => sum + Number(load.weight_total), 0);
  const weighedBales = weighed.reduce((sum, load) => sum + Number(load.bale_total || 0), 0);
  els.loadsCount.textContent = loads.length.toLocaleString('en-GB');
  els.loadsBales.textContent = loads.reduce((sum, load) => sum + Number(load.bale_total || 0), 0).toLocaleString('en-GB');
  // Under the total: hay (crop Hay) and straw (every other crop); loads with no crop chosen are shown on their own.
  const balesOf = (test) => loads.filter(test).reduce((sum, load) => sum + Number(load.bale_total || 0), 0);
  const hayBales = balesOf((load) => String(load.crop || '').trim().toLowerCase() === 'hay');
  const noCropBales = balesOf((load) => !String(load.crop || '').trim());
  const strawBales = balesOf((load) => { const crop = String(load.crop || '').trim().toLowerCase(); return crop && crop !== 'hay'; });
  const split = document.getElementById('loadsBalesSplit');
  if (split) split.textContent = [`Straw ${strawBales.toLocaleString('en-GB')}`, `Hay ${hayBales.toLocaleString('en-GB')}`, noCropBales ? `No crop ${noCropBales.toLocaleString('en-GB')}` : ''].filter(Boolean).join(' · ');
  els.loadsWeight.textContent = formatKg(weighedKg);
  els.loadsAverage.textContent = weighedBales > 0 ? formatKg(weighedKg / weighedBales) : '–';
  const shown = loads.filter((load) => {
    if (loadsFilter === 'all') return true;
    if (loadsFilter === 'uninvoiced') return !load.invoiced_at;
    if (loadsFilter === 'awaiting') return awaitingWeight(load);
    return Number(load.weight_total) > 0;
  });
  const empty = { all: 'No loads out recorded yet. Tap Log load out to add one.', awaiting: 'No loads are waiting for a weight.', weighed: 'No weighed loads yet.', uninvoiced: 'Every load out has been invoiced.' }[loadsFilter];
  els.loadsList.innerHTML = shown.length ? deliveryCards(shown) : `<div class="empty-state">${empty}</div>`;
  bindDeliveryEditButtons(els.loadsList);
  document.querySelectorAll('[data-loads-filter]').forEach((button) => button.setAttribute('aria-pressed', String(button.dataset.loadsFilter === loadsFilter)));
}

function addCustomerLocally(customer) {
  const name = String(customer || '').trim().replace(/\s+/g, ' ');
  if (!name || state.customers.some((value) => value.toLowerCase() === name.toLowerCase())) return;
  state.customers.push(name);
  state.customers.sort((a, b) => a.localeCompare(b, 'en', { sensitivity: 'base' }));
}

function renderStrawCustomers() {
  ['deliveryCustomer', 'fieldCustomer', 'stockMovementCustomer'].forEach((id) => {
    const dialog = els[id] && els[id].closest('dialog');
    if (!dialog || !dialog.open) refreshCombo(id);  // never reset a dropdown while someone is filling it in
  });
}

function rememberStrawCustomer(customer) {
  const name = String(customer || '').trim().replace(/\s+/g, ' ');
  if (!name) return;
  addCustomerLocally(name);
  renderStrawCustomers();
  fetch('/api/straw/customers', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ customer: name })
  }).catch((error) => console.warn('Unable to remember straw customer', error));
}

function renderTotals() {
  const totalBales = state.fields.reduce((sum, field) => sum + Number(field.bales || 0), 0);
  els.seasonTotal.textContent = String(totalBales);
  const cropTotals = {};
  Array.from(els.fieldCrop.options).forEach((option) => { cropTotals[option.value] = 0; });
  state.fields.forEach((field) => {
    cropTotals[field.crop || 'Other'] = (cropTotals[field.crop || 'Other'] || 0) + Number(field.bales || 0);
  });
  const entries = Object.entries(cropTotals);
  els.cropTotals.innerHTML = entries.map(([crop, total]) => `
    <div class="panel crop-total" data-crop="${crop}">
      <span>${crop}</span>
      <strong>${total}</strong>
    </div>
  `).join('') || '<div class="panel">No crop varieties set up yet</div>';
  const customerTotals = {};
  state.fields.forEach((field) => {
    const customer = String(field.customer || '').trim() || 'No customer entered';
    customerTotals[customer] = (customerTotals[customer] || 0) + Number(field.bales || 0);
  });
  const customers = Object.entries(customerTotals).sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
  els.customerTotals.innerHTML = customers.map(([customer, total]) => `
    <div class="customer-total-row"><strong>${escapeHtml(customer)}</strong><span>${total} bales</span></div>
  `).join('') || '<div class="field-card">Customer totals will appear when field records are added.</div>';
  const todays = state.fields.filter((field) => field.status !== 'complete' || true);
  els.dailyFieldsTotal.textContent = String(todays.length);
  els.dailyBalesTotal.textContent = String(totalBales);
  const moistureValues = state.fields.map((field) => Number(field.moisture || 0)).filter((value) => value > 0);
  els.dailyMoistureAverage.textContent = moistureValues.length ? `${(moistureValues.reduce((sum, v) => sum + v, 0) / moistureValues.length).toFixed(1)}%` : '-';
}

function renderRecentFields() {
  const recent = [...state.fields].slice(-4).reverse();
  els.recentFields.innerHTML = recent.map((field) => `
    <div class="field-card">
      <strong>${field.name || 'Unnamed field'}</strong>
      <div>${field.customer || 'Unknown customer'} · ${field.farm || 'Unknown farm'}</div>
      <div>${field.bales || 0} bales</div>
    </div>
  `).join('') || '<div class="field-card">No recent fields yet</div>';
}

function renderFieldList() {
  const q = (els.fieldSearch.value || '').trim().toLowerCase();
  const items = state.fields.filter((field) => {
    const haystack = `${field.customer || ''} ${field.farm || ''} ${field.name || ''} ${field.crop || ''}`.toLowerCase();
    return haystack.includes(q);
  });
  els.fieldList.innerHTML = items.map((field) => `
    <div class="field-card">
      <div><strong>${field.name || 'Unnamed field'}</strong></div>
      <div>${field.customer || 'Unknown customer'} · ${field.farm || 'Unknown farm'}</div>
      <div>${field.bales || 0} bales · ${field.crop || 'Unknown'} · ${field.hectares || 0} ha</div>
      <div class="dialog-actions">
        <button class="secondary-action" type="button" data-edit-field="${field.id}">Edit</button>
      </div>
    </div>
  `).join('') || '<div class="field-card">No fields match this search.</div>';
  els.fieldList.querySelectorAll('[data-edit-field]').forEach((button) => {
    button.addEventListener('click', () => openFieldDialog(button.dataset.editField));
  });
}

function renderStock() {
  const latest = [...state.stocktakes].sort((a, b) => new Date(b.date || 0) - new Date(a.date || 0))[0] || null;
  const afterLatest = (value) => !latest || new Date(value) >= new Date(latest.date);
  const loadsAfterCount = state.loads.filter((load) => afterLatest(`${load.delivery_date}T${load.delivery_time}`));
  const movementsAfterCount = state.stockMovements.filter((movement) => afterLatest(movement.date));
  const removedLoads = loadsAfterCount.reduce((sum, load) => sum + Number(load.bale_total || 0), 0);
  const ducksAllocated = movementsAfterCount.filter((movement) => movement.type === 'ducks').reduce((sum, movement) => sum + Number(movement.bales || 0), 0);
  const boughtIn = movementsAfterCount.filter((movement) => movement.type === 'bought-in').reduce((sum, movement) => sum + Number(movement.bales || 0), 0);
  els.latestStocktakeTotal.textContent = latest ? String(Number(latest.bales || 0)) : 'No count';
  els.removedSinceStocktake.textContent = String(removedLoads + ducksAllocated);
  els.boughtInSinceStocktake.textContent = String(boughtIn);
  els.estimatedStock.textContent = latest ? String(Number(latest.bales || 0) + boughtIn - removedLoads - ducksAllocated) : 'No count';

  const pendingLoads = state.loads.filter(awaitingWeight);
  const completedLoads = state.loads.filter((load) => !awaitingWeight(load));
  els.pendingLoads.innerHTML = pendingLoads.length ? deliveryCards(pendingLoads) : '<div class="empty-state">No pending loads out.</div>';
  els.completedLoads.innerHTML = completedLoads.length ? deliveryCards(completedLoads) : '<div class="empty-state">No completed loads out.</div>';
  bindDeliveryEditButtons(els.pendingLoads);
  bindDeliveryEditButtons(els.completedLoads);

  const stocktakes = [...state.stocktakes].sort((a, b) => new Date(b.date || 0) - new Date(a.date || 0));
  els.stocktakeHistory.innerHTML = stocktakes.length ? stocktakes.map((stocktake) => `
    <div class="stock-card">
      <span><strong>${escapeHtml(formatDateTime(stocktake.date))}</strong><span class="field-meta">${escapeHtml(stocktake.notes || 'Stocktake')}</span></span>
      <span><span class="bale-count">${Number(stocktake.bales || 0)}</span><button class="text-button" type="button" data-delete-stocktake="${escapeHtml(stocktake.id)}">Delete</button></span>
    </div>
  `).join('') : '<div class="empty-state">No stocktakes yet.</div>';
  els.stocktakeHistory.querySelectorAll('[data-delete-stocktake]').forEach((button) => {
    button.addEventListener('click', () => deleteStocktake(button.dataset.deleteStocktake));
  });

  const movements = [...state.stockMovements].sort((a, b) => new Date(b.date || 0) - new Date(a.date || 0));
  els.stockMovementsList.innerHTML = movements.length ? movements.map((movement) => `
    <button class="stock-card" type="button" data-edit-stock-movement="${escapeHtml(movement.id)}">
      <span><strong>${movement.type === 'bought-in' ? 'Bought in' : 'Ducks at home'} · ${escapeHtml(formatDateTime(movement.date))}</strong><span class="field-meta">${escapeHtml([movement.customer, movement.notes].filter(Boolean).join(' · ') || 'Stock movement')}</span></span>
      <span class="bale-count">${movement.type === 'bought-in' ? '+' : '-'}${Number(movement.bales || 0)}</span>
    </button>
  `).join('') : '<div class="empty-state">No bought in or ducks records.</div>';
  els.stockMovementsList.querySelectorAll('[data-edit-stock-movement]').forEach((button) => {
    button.addEventListener('click', () => openStockMovementDialog(state.stockMovements.find((movement) => movement.id === button.dataset.editStockMovement)));
  });
}

function dateTimeInputValue(value = new Date()) {
  const date = value instanceof Date ? value : new Date(value);
  const local = new Date(date.getTime() - date.getTimezoneOffset() * 60000);
  return local.toISOString().slice(0, 16);
}

function formatDateTime(value) {
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? 'No date' : date.toLocaleString('en-GB', { dateStyle: 'medium', timeStyle: 'short' });
}

function makeRecordId() {
  return crypto.randomUUID ? crypto.randomUUID() : `${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

function openStocktakeDialog() {
  els.stocktakeForm.reset();
  els.stocktakeDate.value = dateTimeInputValue();
  els.stocktakeDialog.showModal();
}

function saveStocktake(event) {
  event.preventDefault();
  if (!els.stocktakeForm.reportValidity()) return;
  const now = new Date().toISOString();
  state.stocktakes.push({ id: makeRecordId(), date: new Date(els.stocktakeDate.value).toISOString(), bales: Math.round(Number(els.stocktakeBales.value || 0)), notes: els.stocktakeNotes.value.trim(), createdAt: now, updatedAt: now });
  saveState();
  renderStock();
  els.stocktakeDialog.close();
}

function deleteStocktake(id) {
  if (!window.confirm('Delete this stocktake?')) return;
  state.stocktakes = state.stocktakes.filter((stocktake) => stocktake.id !== id);
  saveState();
  renderStock();
}

function openStockMovementDialog(movement = null) {
  els.stockMovementForm.reset();
  els.stockMovementId.value = movement ? movement.id : '';
  els.stockMovementType.value = movement ? movement.type : 'ducks';
  els.stockMovementDate.value = dateTimeInputValue(movement ? movement.date : new Date());
  els.stockMovementCustomer.value = movement ? movement.customer || '' : '';
  els.stockMovementBales.value = movement ? movement.bales : '';
  els.stockMovementNotes.value = movement ? movement.notes || '' : '';
  els.stockMovementDialogTitle.textContent = movement ? 'Edit Stock Movement' : 'Stock Movement';
  els.deleteStockMovementButton.hidden = !movement;
  updateStockMovementDefaults();
  refreshCombo('stockMovementCustomer');
  els.stockMovementDialog.showModal();
}

function updateStockMovementDefaults() {
  if (els.stockMovementType.value === 'ducks' && !els.stockMovementCustomer.value.trim()) els.stockMovementCustomer.value = 'Ducks at home';
  if (els.stockMovementType.value === 'bought-in' && els.stockMovementCustomer.value.trim() === 'Ducks at home') els.stockMovementCustomer.value = '';
  refreshCombo('stockMovementCustomer');
}

function saveStockMovement(event) {
  event.preventDefault();
  if (!els.stockMovementForm.reportValidity()) return;
  const existing = state.stockMovements.find((movement) => movement.id === els.stockMovementId.value);
  const now = new Date().toISOString();
  const record = {
    id: existing ? existing.id : makeRecordId(), type: els.stockMovementType.value,
    date: new Date(els.stockMovementDate.value).toISOString(),
    customer: els.stockMovementCustomer.value.trim() || (els.stockMovementType.value === 'ducks' ? 'Ducks at home' : ''),
    bales: Math.round(Number(els.stockMovementBales.value || 0)), notes: els.stockMovementNotes.value.trim(),
    createdAt: existing ? existing.createdAt : now, updatedAt: now
  };
  if (existing) Object.assign(existing, record); else state.stockMovements.push(record);
  if (record.type === 'bought-in') rememberStrawCustomer(record.customer);
  saveState();
  renderStock();
  els.stockMovementDialog.close();
}

function deleteCurrentStockMovement() {
  const id = els.stockMovementId.value;
  if (!id || !window.confirm('Delete this stock movement?')) return;
  state.stockMovements = state.stockMovements.filter((movement) => movement.id !== id);
  saveState();
  renderStock();
  els.stockMovementDialog.close();
}

function localDateTimeValue(date = new Date()) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}T${String(date.getHours()).padStart(2, '0')}:${String(date.getMinutes()).padStart(2, '0')}`;
}

function openDeliveryDialog(deliveryId = null) {
  const delivery = deliveryId ? state.loads.find((item) => Number(item.id) === Number(deliveryId)) : null;
  els.deliveryForm.reset();
  els.deliveryId.value = delivery ? delivery.id : '';
  els.deliveryCustomer.value = delivery ? delivery.customer || '' : '';
  els.deliveryFarm.value = delivery ? delivery.farm || '' : '';
  els.deliveryCrop.value = delivery ? delivery.crop || '' : '';
  els.deliveryRegistration.value = delivery ? delivery.registration || '' : '';
  els.deliveryLoadedBy.value = delivery ? delivery.loaded_by || '' : '';
  Object.values(combos).forEach((combo) => combo.close());
  els.deliveryDateTime.value = delivery ? `${delivery.delivery_date || ''}T${delivery.delivery_time || ''}` : localDateTimeValue();
  els.deliveryBales.value = delivery ? delivery.bale_total : '';
  els.deliveryWeight.value = delivery ? delivery.weight_total || '' : '';
  els.deliveryWeightToFollow.checked = delivery ? awaitingWeight(delivery) : false;
  els.deleteDeliveryButton.hidden = !delivery;
  els.deliveryPerBale.checked = Boolean(delivery && delivery.charge_basis === 'bale');
  els.deliveryPerTon.checked = Boolean(delivery && delivery.charge_basis === 'ton');
  els.deliveryDialogTitle.textContent = delivery ? 'Edit Load Out' : 'Log Load Out';
  els.saveDeliveryButton.textContent = delivery ? 'Save Changes' : 'Save Load Out';
  els.deliveryStatus.textContent = '';
  els.deliveryStatus.dataset.error = 'false';
  updateWeightToFollow();
  updateDeliveryBaleWeight();
  els.deliveryDialog.showModal();
}

// The "Weight to follow" tick only matters while the weight is blank.
function updateWeightToFollow() {
  els.deliveryWeightToFollowRow.hidden = els.deliveryWeight.value.trim() !== '';
}

async function deleteCurrentDelivery() {
  const existing = state.loads.find((item) => Number(item.id) === Number(els.deliveryId.value));
  if (!existing) return;
  const label = [existing.customer, `${Number(existing.bale_total || 0)} bales`, formatDeliveryDate(existing.delivery_date)].filter(Boolean).join(', ');
  if (!window.confirm(`Delete this load out (${label})? This cannot be undone.`)) return;
  els.deleteDeliveryButton.disabled = true;
  try {
    const response = await fetch(`/api/straw/deliveries/${existing.id}`, { method: 'DELETE' });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || 'Unable to delete this load out.');
    state.loads = state.loads.filter((item) => Number(item.id) !== Number(existing.id));
    saveState();
    els.deliveryDialog.close();
    render();
  } catch (error) {
    els.deliveryStatus.textContent = error.message;
    els.deliveryStatus.dataset.error = 'true';
  } finally {
    els.deleteDeliveryButton.disabled = false;
  }
}

function updateDeliveryBaleWeight() {
  const perBale = kgPerBale(els.deliveryWeight.value, els.deliveryBales.value);
  if (!els.deliveryBaleWeight) return;  // the per-bale box was taken off the load out screen
  els.deliveryBaleWeight.textContent = perBale ? `${formatKg(perBale)} per bale` : 'Enter the bales and the weight in kg to see the weight per bale.';
  els.deliveryBaleWeight.classList.toggle('has-value', Boolean(perBale));
}

async function saveDeliveryFromForm(event) {
  event.preventDefault();
  if (!els.deliveryForm.reportValidity()) return;
  const existing = state.loads.find((item) => Number(item.id) === Number(els.deliveryId.value));
  const [deliveryDate, deliveryTime] = els.deliveryDateTime.value.split('T');
  const payload = {
    customer: els.deliveryCustomer.value.trim(),
    farm: els.deliveryFarm.value.trim(),
    crop: els.deliveryCrop.value.trim(),
    registration: els.deliveryRegistration.value.trim(),
    loaded_by: els.deliveryLoadedBy.value.trim(),
    weight_to_follow: els.deliveryWeightToFollow.checked,
    charge_basis: els.deliveryPerBale.checked ? 'bale' : (els.deliveryPerTon.checked ? 'ton' : ''),
    delivery_date: deliveryDate || '',
    delivery_time: deliveryTime || '',
    bale_total: els.deliveryBales.value,
    weight_total: els.deliveryWeight.value
  };
  if (existing) payload.version = existing.version;
  els.saveDeliveryButton.disabled = true;
  els.deliveryStatus.textContent = 'Saving…';
  els.deliveryStatus.dataset.error = 'false';
  try {
    const response = await fetch(existing ? `/api/straw/deliveries/${existing.id}` : '/api/straw/deliveries', {
      method: existing ? 'PUT' : 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || 'Unable to save this delivery.');
    state.loads = state.loads.filter((item) => Number(item.id) !== Number(result.delivery.id));
    state.loads.push(result.delivery);
    state.loads.sort((a, b) => b.delivery_date.localeCompare(a.delivery_date) || b.delivery_time.localeCompare(a.delivery_time) || b.id - a.id);
    saveState();
    addCustomerLocally(result.delivery.customer);
    render();
    els.deliveryDialog.close();
  } catch (error) {
    els.deliveryStatus.textContent = error.message;
    els.deliveryStatus.dataset.error = 'true';
  } finally {
    els.saveDeliveryButton.disabled = false;
  }
}

function openFieldDialog(fieldId = null) {
  const field = fieldId ? state.fields.find((item) => item.id === fieldId) : null;
  els.fieldForm.reset();
  els.fieldId.value = field ? field.id : '';
  els.fieldCustomer.value = field ? field.customer || '' : '';
  els.fieldFarm.value = field ? field.farm || '' : '';
  els.fieldName.value = field ? field.name || '' : '';
  els.fieldHectares.value = field ? field.hectares || '' : '';
  els.fieldBales.value = field ? field.bales || '' : '';
  els.fieldMoisture.value = field ? field.moisture || '' : '';
  const crop = field && field.crop ? field.crop : (els.fieldCrop.options[0]?.value || '');
  if (crop && !Array.from(els.fieldCrop.options).some(option => option.value === crop)) els.fieldCrop.add(new Option(crop, crop));
  els.fieldCrop.value = crop;
  els.fieldPhoto.value = '';
  els.photoPreview.style.display = 'none';
  els.photoPreview.src = field && field.photo ? field.photo : '';
  if (field && field.photo) { els.photoPreview.style.display = 'block'; }
  els.fieldDialog.showModal();
}

function closeFieldDialog() {
  pendingFieldLocation = null;
  els.fieldDialog.close();
}

function saveFieldFromForm(event) {
  event.preventDefault();
  const id = els.fieldId.value || crypto.randomUUID();
  const existing = state.fields.find((item) => item.id === id);
  const payload = {
    ...(existing || {}),
    id,
    customer: els.fieldCustomer.value.trim(),
    farm: els.fieldFarm.value.trim(),
    name: els.fieldName.value.trim(),
    hectares: Number(els.fieldHectares.value || 0),
    bales: Number(els.fieldBales.value || 0),
    moisture: Number(els.fieldMoisture.value || 0),
    crop: els.fieldCrop.value,
    photo: els.photoPreview.src || '',
    status: existing ? existing.status || 'active' : 'active',
    lat: existing && existing.lat !== undefined ? existing.lat : pendingFieldLocation?.lat,
    lng: existing && existing.lng !== undefined ? existing.lng : pendingFieldLocation?.lng,
    updatedAt: new Date().toISOString()
  };
  const existingIndex = state.fields.findIndex((item) => item.id === id);
  if (existingIndex >= 0) state.fields[existingIndex] = payload; else state.fields.push(payload);
  rememberStrawCustomer(payload.customer);
  saveState();
  render();
  closeFieldDialog();
}

function saveFieldWithStatus(status) {
  const id = els.fieldId.value || crypto.randomUUID();
  const existing = state.fields.find((item) => item.id === id);
  const payload = {
    ...(existing || {}),
    id,
    customer: els.fieldCustomer.value.trim(),
    farm: els.fieldFarm.value.trim(),
    name: els.fieldName.value.trim(),
    hectares: Number(els.fieldHectares.value || 0),
    bales: Number(els.fieldBales.value || 0),
    moisture: Number(els.fieldMoisture.value || 0),
    crop: els.fieldCrop.value,
    photo: els.photoPreview.src || '',
    status,
    lat: existing && existing.lat !== undefined ? existing.lat : pendingFieldLocation?.lat,
    lng: existing && existing.lng !== undefined ? existing.lng : pendingFieldLocation?.lng,
    updatedAt: new Date().toISOString()
  };
  const existingIndex = state.fields.findIndex((item) => item.id === id);
  if (existingIndex >= 0) state.fields[existingIndex] = payload; else state.fields.push(payload);
  rememberStrawCustomer(payload.customer);
  saveState();
  render();
  closeFieldDialog();
}

function deleteCurrentField() {
  const id = els.fieldId.value;
  if (!id) return;
  state.fields = state.fields.filter((field) => field.id !== id);
  saveState();
  render();
  closeFieldDialog();
}

function handlePhotoSelection(event) {
  const file = event.target.files?.[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    els.photoPreview.src = reader.result;
    els.photoPreview.style.display = 'block';
  };
  reader.readAsDataURL(file);
}

function initMap() {
  if (!window.L) {
    els.mapFallback.classList.add('active');
    document.getElementById('dashboardMapPanel')?.setAttribute('hidden', '');
    return;
  }
  map = L.map('map', { zoomControl: true }).setView([52.569259, 1.406654], 11);
  addMapTiles(map);
  markerLayer = L.layerGroup().addTo(map);
  initDashboardMap();
  map.on('click', (event) => {
    pendingFieldLocation = {
      lat: Math.round(event.latlng.lat * 1000000) / 1000000,
      lng: Math.round(event.latlng.lng * 1000000) / 1000000
    };
    openFieldDialog();
  });
  renderMapMarkers();
}

function addMapTiles(target) {
  L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}', {
    maxZoom: 19,
    attribution: 'Tiles &copy; Esri'
  }).addTo(target);
  L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile/{z}/{y}/{x}', {
    maxZoom: 19,
    attribution: 'Labels &copy; Esri'
  }).addTo(target);
}

// The smaller map on the dashboard: the same pins, but it does not add fields when tapped,
// and on a phone it pans with two fingers so the page still scrolls past it.
function initDashboardMap() {
  const holder = document.getElementById('dashboardMap');
  if (!holder) return;
  dashMap = L.map(holder, { zoomControl: true, scrollWheelZoom: false, dragging: !L.Browser.mobile, tap: false }).setView([52.569259, 1.406654], 11);
  addMapTiles(dashMap);
  dashMarkerLayer = L.layerGroup().addTo(dashMap);
  fitDashboardMap();
}

function fitDashboardMap() {
  if (!dashMap) return;
  const locations = state.fields.filter(fieldHasLocation).map((field) => [Number(field.lat), Number(field.lng)]);
  if (locations.length) {
    dashMap.fitBounds(L.latLngBounds(locations), { padding: [28, 28], maxZoom: 15 });
  } else {
    dashMap.setView([52.569259, 1.406654], 11);
  }
}

function fieldHasLocation(field) {
  return field && Number.isFinite(Number(field.lat)) && Number.isFinite(Number(field.lng));
}

function fieldPinColour(field) {
  if (field.status === 'complete' || field.completed === true) return '#2f8f46';
  if (field.status === 'part-complete' || field.status === 'in-progress') return '#d99a2b';
  return '#c64232';
}

function fieldCropCode(crop) {
  return { Wheat: 'W', Barley: 'B', 'Spring Barley': 'SB', Oats: 'O', Hay: 'H' }[crop] || 'Oth';
}

function makeFieldIcon(field) {
  const bales = Math.round(Number(field.bales || 0));
  const baleLabel = bales >= 10000 ? `${Math.round(bales / 1000)}k` : String(bales);
  return L.divIcon({
    className: 'crop-marker',
    html: `<span style="background:${fieldPinColour(field)}"><b>${escapeHtml(`${baleLabel}-${fieldCropCode(field.crop)}`)}</b></span>`,
    iconSize: [44, 44],
    iconAnchor: [22, 44],
    popupAnchor: [0, -42]
  });
}

function renderMapMarkers() {
  [markerLayer, dashMarkerLayer].filter(Boolean).forEach(addFieldMarkers);
}

function addFieldMarkers(layer) {
  layer.clearLayers();
  state.fields.filter(fieldHasLocation).forEach((field) => {
    const marker = L.marker([Number(field.lat), Number(field.lng)], { icon: makeFieldIcon(field) }).addTo(layer);
    marker.bindPopup(`<strong>${escapeHtml(field.name || 'Unnamed field')}</strong><br>${escapeHtml(field.customer || 'No customer')} · ${escapeHtml(field.farm || 'No farm')}<br>${escapeHtml(field.crop || 'Other')} · ${Number(field.bales || 0)} bales<br><button class="map-edit-field" type="button">Edit field</button>`);
    marker.on('popupopen', () => {
      marker.getPopup().getElement()?.querySelector('.map-edit-field')?.addEventListener('click', () => openFieldDialog(field.id));
    });
  });
}

function fitMapToFields() {
  if (!map) return;
  const locations = state.fields.filter(fieldHasLocation).map((field) => [Number(field.lat), Number(field.lng)]);
  if (locations.length) {
    map.fitBounds(L.latLngBounds(locations), { padding: [36, 36], maxZoom: 15 });
  } else {
    map.setView([52.569259, 1.406654], 11);
  }
}
