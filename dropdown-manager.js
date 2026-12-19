'use strict';
/* Interactive Dropdown Values Manager for Shared SharePoint / Excel Workbooks.
   Reads and writes the "Dropdown Values" worksheet cleanly via TrackerStore.saveDropdowns
   without reloading 1L+ Tracker or 2.5L+ Activity History rows. */
const DropdownManager = (() => {
  const $ = id => document.getElementById(id);
  const text = v => String(v ?? '').trim();
  const norm = v => text(v).toLowerCase();
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  const CATEGORIES = [
    { key: 'Module', title: 'Modules / Work Streams', sub: 'Populates Module pickers in assignments, filters, and reports.', placeholder: 'Add module (e.g. MM, SD, ABAP, UI5)…', splitRe: /[\r\n,;/]+/ },
    { key: 'Assigned To', title: 'Consultants (Assigned To)', sub: 'Team members available for ticket assignment and consultant filters.', placeholder: 'Add consultant name (e.g. Ravi, Anu)…', splitRe: /[\r\n,;/]+/ },
    { key: 'Status', title: 'Standard Status List', sub: 'Workflow statuses. Completed / Closed / Resolved automatically mark tickets Done.', placeholder: 'Add status (e.g. In Progress, UAT, Closed)…', splitRe: /[\r\n,;]+/, kind: 'status' },
    { key: 'Pending With', title: 'Pending With Owners', sub: 'Pending ownership choices (Consultant vs Client ageing classification).', placeholder: 'Add pending owner (e.g. Consultant, Client)…', splitRe: /[\r\n,;]+/, kind: 'pending' },
    { key: 'Project', title: 'Projects / Clients', sub: 'Project or client names available across tickets and reports.', placeholder: 'Add project or client name…', splitRe: /[\r\n,;]+/ },
    { key: 'Requested by', title: 'Requested By (Business Users)', sub: 'Key users and requesters who raise tickets.', placeholder: 'Add requester name…', splitRe: /[\r\n,;]+/ }
  ];

  let api = null, mounted = false, busy = false;
  let baseline = '', draft = {}, filters = {}, lastAdded = { cat: '', val: '' };
  let usageSrc = null, usageMap = null;

  function serialize(obj) {
    const out = {};
    for (const c of CATEGORIES) out[c.key] = (obj[c.key] || []).map(text).filter(Boolean);
    return JSON.stringify(out);
  }

  function dirty() {
    return mounted && !!baseline && serialize(draft) !== baseline;
  }

  function computeUsage(rows) {
    if (usageSrc === rows && usageMap) return usageMap;
    usageSrc = rows;
    const m = {};
    for (const c of CATEGORIES) m[c.key] = new Map();
    const bump = (cat, val) => {
      const k = norm(val);
      if (!k || k === '-') return;
      m[cat].set(k, (m[cat].get(k) || 0) + 1);
    };
    for (const r of rows || []) {
      for (const p of r.assignments || TrackerStore.legacyPairs(r)) {
        if (p.module) bump('Module', p.module);
        if (p.person) bump('Assigned To', p.person);
      }
      if (r.Status) bump('Status', r.Status);
      if (r['Pending With']) bump('Pending With', r['Pending With']);
      if (r.Project) bump('Project', r.Project);
      if (r['Requested by']) bump('Requested by', r['Requested by']);
    }
    usageMap = m;
    return m;
  }

  function loadFromData() {
    const d = api.getData();
    const src = d.dropdownLists || d.options || {};
    draft = {};
    for (const c of CATEGORIES) {
      const seen = new Map();
      for (const v of src[c.key] || []) {
        const t = text(v);
        if (t && !seen.has(norm(t))) seen.set(norm(t), t);
      }
      draft[c.key] = [...seen.values()];
    }
    baseline = serialize(draft);
  }

  function pillBadge(cat, val) {
    if (cat.kind === 'status') {
      const st = TrackerStore.classify(val);
      const cls = st === 'Done' ? 'dm-dot done' : st === 'Open' ? 'dm-dot open' : 'dm-dot unk';
      return `<i class="${cls}" title="${st === 'Done' ? 'Terminal / resolved status' : 'Active open status'}"></i>`;
    }
    if (cat.kind === 'pending') {
      const side = TrackerStore.pending(val, 'Open');
      const cls = side === 'Client' ? 'dm-dot client' : side === 'Consultant' ? 'dm-dot open' : 'dm-dot unk';
      return `<i class="${cls}" title="Classified as: ${esc(side)}"></i>`;
    }
    return '';
  }

  function mount(config) {
    api = config;
    const sec = $('dropdowns');
    if (!sec) return;
    sec.innerHTML = `<style>
      #dropdowns .dm-top{display:flex;align-items:flex-start;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-bottom:14px}
      #dropdowns .dm-actions{display:flex;align-items:center;gap:8px;flex-wrap:wrap}
      #dropdowns .dm-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}
      @media(max-width:860px){#dropdowns .dm-grid{grid-template-columns:1fr}}
      #dropdowns .dm-card{background:#f9fbfe;border:1px solid var(--line);border-radius:12px;padding:14px 15px;display:flex;flex-direction:column;gap:10px;transition:border-color .16s ease,box-shadow .16s ease}
      #dropdowns .dm-card:focus-within{border-color:#9ebcf2;box-shadow:0 4px 14px -8px rgba(36,99,235,.18);background:#fff}
      #dropdowns .dm-card-head{display:flex;align-items:flex-start;justify-content:space-between;gap:8px}
      #dropdowns .dm-card-head h3{font-size:14.5px;margin:0;color:#102a49}
      #dropdowns .dm-card-head p{margin:2px 0 0;font-size:11.8px}
      #dropdowns .dm-count{font-size:11.5px;font-weight:750;padding:2px 9px;border-radius:999px;background:#e8effa;color:#1e4fc2;white-space:nowrap;font-variant-numeric:tabular-nums}
      #dropdowns .dm-search{padding:5px 9px;font-size:12px;border-radius:7px;background:#fff}
      #dropdowns .dm-tags{display:flex;flex-wrap:wrap;gap:6px;padding:10px;min-height:52px;max-height:185px;overflow-y:auto;background:#fff;border:1px solid #dce5f1;border-radius:9px;align-content:flex-start}
      #dropdowns .dm-tag{display:inline-flex;align-items:center;gap:6px;padding:4px 9px 4px 10px;border-radius:999px;background:#fff;border:1px solid #c9d7ea;font-size:12.5px;font-weight:600;color:#17304f;line-height:1.25;transition:border-color .14s ease,background-color .14s ease,transform .16s var(--ease-out)}
      #dropdowns .dm-tag.is-new{background:#ecfdf5;border-color:#6ee7b7;color:#065f46;animation:dmPop .22s var(--ease-out) both}
      @keyframes dmPop{from{opacity:0;transform:translateY(5px) scale(.95)}to{opacity:1;transform:translateY(0) scale(1)}}
      #dropdowns .dm-use{font-size:10.5px;font-weight:700;color:#5a6e87;background:#eff3f9;padding:1px 5px;border-radius:999px;font-variant-numeric:tabular-nums}
      #dropdowns .dm-del{background:transparent!important;color:#64748b!important;border:0!important;padding:0 2px!important;font-size:14px!important;line-height:1;border-radius:4px;min-height:0}
      #dropdowns .dm-del:hover:not(:disabled){color:#dc2626!important;background:#fee2e2!important}
      #dropdowns .dm-add{display:flex;gap:7px;align-items:center}
      #dropdowns .dm-add input{flex:1;padding:7px 10px;font-size:12.8px;background:#fff}
      #dropdowns .dm-add button{padding:7px 13px;font-size:12.5px;white-space:nowrap}
      #dropdowns .dm-dot{width:7px;height:7px;border-radius:50%;display:inline-block;flex-shrink:0}
      #dropdowns .dm-dot.open{background:#2463eb}#dropdowns .dm-dot.done{background:#16a34a}#dropdowns .dm-dot.client{background:#d97706}#dropdowns .dm-dot.unk{background:#94a3b8}
      #dropdowns .dm-foot{margin-top:14px;padding:11px 14px;border-radius:10px;background:#f5f8fc;border:1px solid var(--line-soft);display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;font-size:12px}
      #dropdowns .dm-status{font-size:12.5px;font-weight:600;margin-bottom:10px}
      #dropdowns .dm-status.err{color:#a33b1f}
    </style>
    <div class="panel">
      <div class="dm-top">
        <div>
          <h2>Dropdown Values</h2>
          <p class="muted">Stored directly in your workbook’s <strong>Dropdown Values</strong> sheet. Add or remove dropdown choices here — all team forms, filters, Fast Entry cells, and Reports update immediately without touching existing tickets.</p>
        </div>
        <div class="dm-actions">
          <span class="count" id="dmDirtyBadge"></span>
          <button type="button" class="secondary" id="dmImportBtn" title="Add any values already typed in Tracker rows that are missing from Dropdown Values">+ Sync from Tracker rows</button>
          <button type="button" class="secondary" id="dmDiscardBtn" disabled>Discard edits</button>
          <button type="button" id="dmSaveBtn" disabled>Save Dropdown Values to Excel</button>
        </div>
      </div>
      <div id="dmMissingBanner" class="data-notice hidden">This workbook does not have a <strong>Dropdown Values</strong> worksheet yet. Saving below will create it automatically with your lists.</div>
      <div id="dmReadOnlyBanner" class="data-notice hidden">This workbook is currently read-only. Resolve duplicate ticket numbers or open a V7 workbook to edit dropdown values.</div>
      <div id="dmMsg" class="dm-status" role="status" aria-live="polite"></div>
      <div class="dm-grid" id="dmGrid"></div>
      <div class="dm-foot">
        <div><strong>Core Ticket Types:</strong> <span class="pill">Request</span> <span class="pill">Incident</span> <span class="pill">Change Request</span> <span class="muted" style="margin-left:6px">(Standard ITIL types preserved automatically in Column A)</span></div>
        <span class="muted">Tip: Paste comma-separated values to add several items at once.</span>
      </div>
    </div>`;

    $('dmGrid').innerHTML = CATEGORIES.map((c, idx) => `
      <div class="dm-card" data-dm-cat="${esc(c.key)}">
        <div class="dm-card-head">
          <div><h3>${esc(c.title)}</h3><p class="muted">${esc(c.sub)}</p></div>
          <span class="dm-count" id="dmCount_${idx}">0</span>
        </div>
        <input type="search" class="dm-search hidden" id="dmFilter_${idx}" data-dm-filter="${esc(c.key)}" placeholder="Filter ${esc(c.title.toLowerCase())}…" aria-label="Filter ${esc(c.title)}">
        <div class="dm-tags" id="dmTags_${idx}"></div>
        <div class="dm-add">
          <input type="text" id="dmInput_${idx}" data-dm-input="${esc(c.key)}" placeholder="${esc(c.placeholder)}" aria-label="Add to ${esc(c.title)}">
          <button type="button" class="secondary" data-dm-add="${esc(c.key)}">+ Add</button>
        </div>
      </div>`).join('');

    sec.addEventListener('click', onClick);
    sec.addEventListener('keydown', e => {
      if (e.key === 'Enter' && e.target.dataset?.dmInput) {
        e.preventDefault();
        addItems(e.target.dataset.dmInput, e.target);
      }
    });
    sec.addEventListener('input', e => {
      if (e.target.dataset?.dmFilter) {
        filters[e.target.dataset.dmFilter] = e.target.value;
        renderCategory(e.target.dataset.dmFilter);
      }
    });
    $('dmDiscardBtn').onclick = () => { loadFromData(); setMsg(''); renderAll(); };
    $('dmImportBtn').onclick = importFromTracker;
    $('dmSaveBtn').onclick = save;
    mounted = true;
    loadFromData();
  }

  function setMsg(t, err = false) {
    const el = $('dmMsg');
    if (!el) return;
    el.textContent = t || '';
    el.classList.toggle('err', !!err);
  }

  function renderCategory(catKey) {
    const idx = CATEGORIES.findIndex(c => c.key === catKey);
    if (idx < 0) return;
    const cat = CATEGORIES[idx];
    const items = draft[catKey] || [];
    const q = norm(filters[catKey] || '');
    const shown = q ? items.filter(v => norm(v).includes(q)) : items;
    const usage = computeUsage(api.getData().rows)[catKey];
    const ro = Boolean(api.getData().readOnly) || busy;

    $('dmCount_' + idx).textContent = String(items.length);
    const searchEl = $('dmFilter_' + idx);
    searchEl.classList.toggle('hidden', items.length <= 10 && !q);

    $('dmTags_' + idx).innerHTML = shown.length
      ? shown.map(val => {
          const cnt = usage?.get(norm(val)) || 0;
          const isNew = lastAdded.cat === catKey && norm(lastAdded.val) === norm(val);
          return `<span class="dm-tag${isNew ? ' is-new' : ''}">${pillBadge(cat, val)}<span>${esc(val)}</span>${cnt ? `<span class="dm-use" title="Used on ${cnt} active ticket${cnt === 1 ? '' : 's'}">${cnt}</span>` : ''}<button type="button" class="dm-del" data-dm-del="${esc(catKey)}" data-dm-val="${esc(val)}" aria-label="Remove ${esc(val)}" ${ro ? 'disabled' : ''}>×</button></span>`;
        }).join('')
      : `<span class="muted" style="font-size:12px;padding:4px">${q ? 'No matching items.' : 'No values yet — add one below.'}</span>`;
  }

  function updateHeaderControls() {
    const d = api.getData();
    const isDirty = dirty();
    const ro = Boolean(d.readOnly);
    $('dmMissingBanner').classList.toggle('hidden', !d.dropdownMissing);
    $('dmReadOnlyBanner').classList.toggle('hidden', !ro);
    $('dmDirtyBadge').textContent = isDirty ? 'Unsaved changes' : 'Synced with workbook';
    $('dmDiscardBtn').disabled = !isDirty || busy;
    $('dmSaveBtn').disabled = (!isDirty && !d.dropdownMissing) || ro || busy || !api.isAvailable();
    $('dmImportBtn').disabled = ro || busy;
    for (let i = 0; i < CATEGORIES.length; i++) {
      $('dmInput_' + i).disabled = ro || busy;
    }
    $('dmGrid').querySelectorAll('[data-dm-add]').forEach(b => { b.disabled = ro || busy; });
  }

  function renderAll() {
    if (!mounted) return;
    for (const c of CATEGORIES) renderCategory(c.key);
    updateHeaderControls();
  }

  function addItems(catKey, inputEl) {
    if (busy || api.getData().readOnly) return;
    const cat = CATEGORIES.find(c => c.key === catKey);
    const raw = text(inputEl.value);
    if (!raw) return;
    const parts = raw.split(cat.splitRe).map(text).filter(Boolean);
    if (!parts.length) return;

    const list = draft[catKey] || (draft[catKey] = []);
    const existing = new Set(list.map(norm));
    let added = 0, lastVal = '';
    for (const p of parts) {
      if (p.length > 150) { setMsg(`${cat.title}: values must be 150 characters or fewer.`, true); return; }
      if ((catKey === 'Module' || catKey === 'Assigned To') && /[/,;\r\n]/.test(p)) {
        setMsg(`${cat.title}: cannot contain /, comma, or semicolon.`, true);
        return;
      }
      const k = norm(p);
      if (!existing.has(k)) {
        existing.add(k);
        list.push(p);
        added++;
        lastVal = p;
      }
    }
    inputEl.value = '';
    if (!added) {
      setMsg(`Already in ${cat.title}.`, false);
      return;
    }
    lastAdded = { cat: catKey, val: lastVal };
    setMsg(`Added ${added} ${added === 1 ? 'value' : 'values'} to ${cat.title}. Click “Save Dropdown Values to Excel” to persist.`);
    renderCategory(catKey);
    updateHeaderControls();
    lastAdded = { cat: '', val: '' };
  }

  function removeItem(catKey, val) {
    if (busy || api.getData().readOnly) return;
    const before = draft[catKey] || [];
    draft[catKey] = before.filter(x => norm(x) !== norm(val));
    setMsg(`Removed “${val}” from ${catKey}. Existing tickets keep their saved text.`);
    renderCategory(catKey);
    updateHeaderControls();
  }

  function importFromTracker() {
    if (busy || api.getData().readOnly) return;
    const usage = computeUsage(api.getData().rows);
    const d = api.getData();
    let totalAdded = 0;
    // Discover actual cased strings from rows in a single pass
    const cased = {};
    for (const c of CATEGORIES) cased[c.key] = new Map();
    const keep = (cat, v) => { const t = text(v); if (t && t !== '-' && !cased[cat].has(norm(t))) cased[cat].set(norm(t), t); };
    for (const r of d.rows || []) {
      for (const p of r.assignments || TrackerStore.legacyPairs(r)) { keep('Module', p.module); keep('Assigned To', p.person); }
      keep('Status', r.Status); keep('Pending With', r['Pending With']); keep('Project', r.Project); keep('Requested by', r['Requested by']);
    }
    for (const c of CATEGORIES) {
      const list = draft[c.key] || (draft[c.key] = []);
      const seen = new Set(list.map(norm));
      for (const [k, val] of cased[c.key]) {
        if (!seen.has(k) && (usage[c.key].get(k) || 0) > 0) {
          seen.add(k);
          list.push(val);
          totalAdded++;
        }
      }
    }
    if (!totalAdded) {
      setMsg('All values used in Tracker rows are already present in your lists.');
      return;
    }
    setMsg(`Imported ${totalAdded} active ${totalAdded === 1 ? 'value' : 'values'} from Tracker rows. Review and click Save.`);
    renderAll();
  }

  function onClick(e) {
    const addBtn = e.target.closest('[data-dm-add]');
    if (addBtn) {
      const key = addBtn.dataset.dmAdd;
      const idx = CATEGORIES.findIndex(c => c.key === key);
      if (idx >= 0) addItems(key, $('dmInput_' + idx));
      return;
    }
    const delBtn = e.target.closest('[data-dm-del]');
    if (delBtn) {
      removeItem(delBtn.dataset.dmDel, delBtn.dataset.dmVal);
    }
  }

  async function save() {
    if (busy || api.getData().readOnly) return;
    if (!api.isAvailable()) { setMsg('Wait for the current Excel operation to finish, then retry.', true); return; }
    const actor = text(api.getActor());
    if (!actor) { setMsg('Enter your name in “Your name” at the top before saving Dropdown Values.', true); return; }

    busy = true;
    api.setSaving(true);
    updateHeaderControls();
    setMsg('Saving Dropdown Values to Excel…');
    try {
      const res = await api.getStore().saveDropdowns({
        actor,
        lists: draft,
        revision: api.getData().dropdownRevision || ''
      });
      if (!res?.ok) throw Error('Could not verify Dropdown Values in Excel.');
      api.applyDropdownResult(res);
      loadFromData();
      const total = CATEGORIES.reduce((n, c) => n + (draft[c.key]?.length || 0), 0);
      const msg = `Saved Dropdown Values (${total} items across ${CATEGORIES.length} lists). All forms and filters updated.`;
      setMsg(msg);
      api.message(msg);
    } catch (err) {
      setMsg(err.message || String(err), true);
    } finally {
      busy = false;
      api.setSaving(false);
      renderAll();
    }
  }

  function refresh() {
    if (!mounted) return;
    // Preserve unsaved user edits during background polls; reload from workbook when clean.
    if (!dirty()) loadFromData();
    if (!$('dropdowns').classList.contains('hidden')) renderAll();
  }

  return { mount, refresh, dirty, saving: () => busy };
})();

globalThis.DropdownManager = DropdownManager;
if (typeof module !== 'undefined') module.exports = DropdownManager;
