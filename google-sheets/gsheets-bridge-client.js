'use strict';
/* Client-side Google Sheets Bridge Adapter (V2.0 — Single-Sheet Ticket & Daily Activity Architecture).
   Supports 3 transports transparently under one unified async API:
   1. Direct Google Apps Script HtmlService (`google.script.run.gsheetsApi`)
   2. Bridged GitHub Pages iframe (`window.parent.postMessage` <-> `Bridge.html` inside Google Sheets)
   3. In-memory Mock Backend (`globalThis.__gsheetsMock`) for unit & Chrome E2E tests */
const GSheetsClient = (() => {
  const CHANNEL = 'gsheets-timesheet-v1';
  const pending = new Map();
  let bridgeReady = false, bridgeToken = '', bridgeOrigin = '', seq = 0;

  function initBridge() {
    const hash = String(location.hash || '');
    const m = hash.match(/gsheets-bridge=([a-zA-Z0-9_-]+)/);
    if (m) bridgeToken = m[1];
    window.addEventListener('message', ev => {
      const msg = ev.data;
      if (!msg || msg.channel !== CHANNEL || msg.kind !== 'response') return;
      if (bridgeToken && msg.token && msg.token !== bridgeToken) return;
      if (bridgeOrigin && ev.origin !== bridgeOrigin) return;
      if (!bridgeOrigin && ev.origin && ev.origin !== 'null') bridgeOrigin = ev.origin;
      const p = pending.get(msg.id);
      if (!p) return;
      pending.delete(msg.id);
      clearTimeout(p.timer);
      if (msg.ok) p.resolve(msg.data);
      else p.reject(new Error(msg.error || 'Google Sheets operation failed.'));
    });
    if (window.parent && window.parent !== window) {
      bridgeReady = true;
    }
  }
  if (typeof window !== 'undefined') initBridge();

  function mode() {
    if (globalThis.__gsheetsMock) return 'mock';
    if (typeof google !== 'undefined' && google?.script?.run) return 'gas';
    if (bridgeReady && window.parent && window.parent !== window) return 'bridge';
    return 'standalone';
  }

  function call(op, payload = {}) {
    const m = mode();
    if (m === 'mock') {
      return Promise.resolve().then(() => globalThis.__gsheetsMock(op, payload));
    }
    if (m === 'gas') {
      return new Promise((resolve, reject) => {
        google.script.run
          .withSuccessHandler(res => {
            if (res && res.ok === false) reject(new Error(res.error || 'Operation failed.'));
            else resolve(res?.data !== undefined ? res.data : res);
          })
          .withFailureHandler(err => reject(new Error(err?.message || String(err))))
          .gsheetsApi({ op, payload });
      });
    }
    if (m === 'bridge') {
      const id = `req-${Date.now()}-${++seq}`;
      const timeoutMs = op === 'saveBatch' ? 90000 : 45000;
      return new Promise((resolve, reject) => {
        const timer = setTimeout(() => {
          pending.delete(id);
          reject(new Error('Timed out waiting for Google Sheets. Check that the Google Sheet tab is still open and retry.'));
        }, timeoutMs);
        pending.set(id, { resolve, reject, timer });
        window.parent.postMessage({ channel: CHANNEL, kind: 'request', token: bridgeToken, id, op, payload }, bridgeOrigin || '*');
      });
    }
    return Promise.reject(new Error('Open this tracker from your Google Sheet menu (⏱ Ticket & Activity Tracker → Open Full-Screen Tracker).'));
  }

  function hydrate(raw) {
    if (!raw) return TimesheetCore.parseWorkbook({});
    if (Array.isArray(raw.entries) && Array.isArray(raw.tickets) && Array.isArray(raw.clients)) return raw;
    return TimesheetCore.parseWorkbook({
      dailyDisplay: raw.dailyDisplay || [],
      dailyRaw: raw.dailyRaw || [],
      dropdownDisplay: raw.dropdownDisplay || [],
      userEmail: raw.userEmail || '',
      spreadsheetTitle: raw.spreadsheetTitle || ''
    });
  }

  async function read() {
    const raw = await call('read');
    return hydrate(raw);
  }

  async function saveEntry(entry) {
    const res = await call('saveEntry', entry);
    if (res?.workbook) res.workbook = hydrate(res.workbook);
    return res;
  }

  async function saveBatch(batch) {
    const res = await call('saveBatch', batch);
    if (res?.workbook) res.workbook = hydrate(res.workbook);
    return res;
  }

  async function deleteEntry(target) {
    const res = await call('deleteEntry', target);
    if (res?.workbook) res.workbook = hydrate(res.workbook);
    return res;
  }

  async function saveConfig(configPayload) {
    const res = await call('saveConfig', configPayload);
    if (res?.workbook) res.workbook = hydrate(res.workbook);
    return res;
  }

  function openExpanded() { return call('openExpanded', {}); }

  async function exportFile({ filename, base64 }) {
    try {
      const bin = atob(base64), bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      const url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      const a = document.createElement('a');
      a.href = url; a.download = filename; a.rel = 'noopener';
      document.body.append(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 60000);
      if (mode() === 'bridge') {
        call('downloadNotify', { filename }).catch(() => {});
      }
      return { ok: true };
    } catch (e) {
      if (mode() === 'bridge') return call('exportFile', { filename, base64 });
      throw e;
    }
  }

  return { mode, call, hydrate, read, saveEntry, saveBatch, deleteEntry, saveConfig, openExpanded, exportFile };
})();

globalThis.GSheetsClient = GSheetsClient;
if (typeof module !== 'undefined') module.exports = GSheetsClient;
