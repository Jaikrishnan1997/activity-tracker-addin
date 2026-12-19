'use strict';
/* High-performance 60fps Excel-style Column Resizer for data grids & Fast Entry.
   - Drag any column header's right edge to widen or narrow the column smoothly (zero neighbor squish).
   - Double-click a column divider to auto-fit the column to its header & visible cells.
   - Remembers user-chosen widths per table in localStorage across pagination, filters & refreshes. */
const TableResizer = (() => {
  const PREFIX = 'trackerColW:';
  const MIN_W = 68, MAX_W = 920;
  let installed = false, guide = null, rafId = 0;

  function loadWidths(tableKey) {
    try { return JSON.parse(localStorage.getItem(PREFIX + tableKey) || '{}') || {}; }
    catch { return {}; }
  }

  function saveWidths(tableKey, map) {
    try {
      if (!Object.keys(map).length) localStorage.removeItem(PREFIX + tableKey);
      else localStorage.setItem(PREFIX + tableKey, JSON.stringify(map));
    } catch {}
  }

  function hasCustomWidths(tableKey) {
    return Object.keys(loadWidths(tableKey)).length > 0;
  }

  function install() {
    if (installed) return;
    installed = true;
    const css = document.createElement('style');
    css.textContent = `
      table.is-resizable{table-layout:fixed}
      table.is-resizable th,table.is-resizable td{overflow:hidden;text-overflow:ellipsis}
      table.is-resizable th{position:sticky;top:0;user-select:none}
      .col-resizer{position:absolute;top:0;right:0;bottom:0;width:9px;cursor:col-resize;z-index:5;touch-action:none}
      .col-resizer::after{content:"";position:absolute;top:22%;bottom:22%;right:2px;width:2px;border-radius:2px;background:#cbd5e1;opacity:.55;transition:opacity .12s ease,background-color .12s ease,top .12s ease,bottom .12s ease}
      @media(hover:hover) and (pointer:fine){th:hover>.col-resizer::after{opacity:1}
      .col-resizer:hover::after{top:0;bottom:0;width:3px;right:1px;background:#2463eb;opacity:1}}
      .col-resizer.is-dragging::after{top:0;bottom:0;width:3px;right:1px;background:#2463eb;opacity:1}
      .col-resize-guide{position:fixed;top:0;bottom:0;width:2px;background:#2463eb;box-shadow:0 0 0 1px rgba(36,99,235,.18);z-index:9999;pointer-events:none;display:none}
      body.col-resizing,body.col-resizing *{cursor:col-resize!important;user-select:none!important}
    `;
    document.head.append(css);
    guide = document.createElement('div');
    guide.className = 'col-resize-guide';
    document.body.append(guide);
  }

  function colKeyOf(th, idx) {
    return th.dataset.colKey || (th.textContent || '').replace(/[↓↑]/g, '').trim() || ('col_' + idx);
  }

  function syncTableWidth(table, cols) {
    let sum = 0;
    for (const c of cols) sum += parseFloat(c.style.width) || 120;
    table.style.width = Math.round(sum) + 'px';
    table.style.minWidth = '100%';
  }

  function measureAutoFit(table, colIdx, th, minW) {
    const canvas = measureAutoFit._c || (measureAutoFit._c = document.createElement('canvas'));
    const ctx = canvas.getContext('2d');
    ctx.font = '700 12.5px Inter, system-ui, sans-serif';
    const headText = (th.textContent || '').trim();
    let best = ctx.measureText(headText).width + 34;
    ctx.font = '400 12.5px Inter, system-ui, sans-serif';
    const rows = table.tBodies[0]?.rows || [];
    const cap = Math.min(rows.length, 30);
    for (let r = 0; r < cap; r++) {
      const td = rows[r].cells[colIdx];
      if (!td) continue;
      const ctrl = td.querySelector('input,select,textarea');
      const val = ctrl ? (ctrl.tagName === 'SELECT' ? (ctrl.selectedOptions?.[0]?.textContent || ctrl.value) : ctrl.value) : td.textContent;
      const lines = String(val || '').split('\n');
      for (const ln of lines) {
        const w = ctx.measureText(ln.trim().slice(0, 90)).width + (ctrl ? 42 : 28);
        if (w > best) best = w;
      }
    }
    return Math.round(Math.max(minW, Math.min(520, best)));
  }

  function enhance(containerOrTable, tableKey, { defaults = null, onResize = null } = {}) {
    install();
    const el = typeof containerOrTable === 'string' ? document.getElementById(containerOrTable) : containerOrTable;
    if (!el) return;
    const table = el.tagName === 'TABLE' ? el : el.querySelector('table');
    if (!table || !table.tHead?.rows?.[0]) return;

    const ths = [...table.tHead.rows[0].cells];
    if (!ths.length) return;
    const stored = loadWidths(tableKey);

    // Measure current natural widths once before locking table-layout:fixed if no defaults given
    const natural = !defaults ? ths.map(th => Math.max(MIN_W, Math.min(440, Math.round(th.getBoundingClientRect().width || 135)))) : null;

    let colgroup = table.querySelector(':scope > colgroup');
    if (!colgroup) {
      colgroup = document.createElement('colgroup');
      table.insertBefore(colgroup, table.firstChild);
    }
    colgroup.innerHTML = '';
    const rawWidths = ths.map((th, i) => {
      const key = colKeyOf(th, i);
      const defW = Array.isArray(defaults) ? defaults[i] : (defaults?.[key] || natural?.[i] || 140);
      return Math.max(MIN_W, Math.min(MAX_W, Number(stored[key]) || defW || 140));
    });
    // Fit full-browser panels cleanly: if total column width is narrower than the container and user hasn't customized widths, expand proportionally to fill 100%.
    const wrapEl = el.tagName === 'TABLE' ? table.parentElement : el;
    const availW = (wrapEl?.clientWidth || 0) - 2;
    const rawSum = rawWidths.reduce((a, b) => a + b, 0);
    const scale = !Object.keys(stored).length && availW > rawSum + 8 && rawSum > 0 ? availW / rawSum : 1;
    const cols = ths.map((th, i) => {
      const key = colKeyOf(th, i);
      const w = Math.round(Math.min(MAX_W, rawWidths[i] * scale));
      const col = document.createElement('col');
      col.style.width = w + 'px';
      col.dataset.colKey = key;
      colgroup.append(col);
      return col;
    });

    table.classList.add('is-resizable');
    table.dataset.resizeKey = tableKey;
    syncTableWidth(table, cols);

    ths.forEach((th, idx) => {
      if (th.querySelector(':scope > .col-resizer')) return;
      const handle = document.createElement('span');
      handle.className = 'col-resizer';
      handle.title = 'Drag to resize column · Double-click to auto-fit';
      handle.setAttribute('role', 'separator');
      handle.setAttribute('aria-orientation', 'vertical');

      // Block click propagation so sortable headers never sort after resizing
      handle.addEventListener('click', e => { e.preventDefault(); e.stopPropagation(); });

      handle.addEventListener('dblclick', e => {
        e.preventDefault(); e.stopPropagation();
        const key = colKeyOf(th, idx);
        const minCol = idx === 0 ? 90 : MIN_W;
        const fit = measureAutoFit(table, idx, th, minCol);
        cols[idx].style.width = fit + 'px';
        syncTableWidth(table, cols);
        const cur = loadWidths(tableKey);
        cur[key] = fit;
        saveWidths(tableKey, cur);
        onResize?.(cur);
      });

      handle.addEventListener('pointerdown', e => {
        if (e.button !== 0) return;
        e.preventDefault(); e.stopPropagation();
        const startX = e.clientX;
        const startW = parseFloat(cols[idx].style.width) || th.getBoundingClientRect().width || 140;
        const minCol = idx === 0 ? 90 : MIN_W;
        const tableRect = (el.tagName === 'TABLE' ? table.parentElement || table : el).getBoundingClientRect();
        let nextW = startW;

        handle.classList.add('is-dragging');
        document.body.classList.add('col-resizing');
        try { handle.setPointerCapture(e.pointerId); } catch {}

        guide.style.top = Math.max(0, tableRect.top) + 'px';
        guide.style.height = Math.max(60, Math.min(window.innerHeight - tableRect.top, tableRect.height)) + 'px';
        guide.style.left = e.clientX + 'px';
        guide.style.display = 'block';

        const applyFrame = () => {
          rafId = 0;
          cols[idx].style.width = nextW + 'px';
          syncTableWidth(table, cols);
        };

        const onMove = ev => {
          const dx = ev.clientX - startX;
          nextW = Math.round(Math.max(minCol, Math.min(MAX_W, startW + dx)));
          guide.style.left = (th.getBoundingClientRect().left + nextW) + 'px';
          if (!rafId) rafId = requestAnimationFrame(applyFrame);
        };

        const onUp = ev => {
          window.removeEventListener('pointermove', onMove);
          window.removeEventListener('pointerup', onUp);
          window.removeEventListener('pointercancel', onUp);
          try { if (handle.hasPointerCapture?.(ev.pointerId)) handle.releasePointerCapture(ev.pointerId); } catch {}
          if (rafId) { cancelAnimationFrame(rafId); rafId = 0; }
          cols[idx].style.width = nextW + 'px';
          syncTableWidth(table, cols);
          handle.classList.remove('is-dragging');
          document.body.classList.remove('col-resizing');
          guide.style.display = 'none';
          if (Math.abs(nextW - startW) >= 1) {
            const cur = loadWidths(tableKey);
            cur[colKeyOf(th, idx)] = nextW;
            saveWidths(tableKey, cur);
            onResize?.(cur);
          }
        };

        window.addEventListener('pointermove', onMove);
        window.addEventListener('pointerup', onUp);
        window.addEventListener('pointercancel', onUp);
      });

      th.append(handle);
    });
  }

  function reset(tableKey) {
    saveWidths(tableKey, {});
  }

  return { install, enhance, reset, hasCustomWidths, loadWidths };
})();

globalThis.TableResizer = TableResizer;
if (typeof module !== 'undefined') module.exports = TableResizer;
