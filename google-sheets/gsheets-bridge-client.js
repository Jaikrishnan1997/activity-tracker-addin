'use strict';
/* Client-side Google Sheets Bridge Adapter.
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
    return Promise.reject(new Error('Open this tracker from your Google Sheet menu (⏱ Timesheet Tracker → Open Tracker).'));
  }

  async function read() {
    const raw = await call('read');
    if (raw && Array.isArray(raw.entries) && Array.isArray(raw.tabs)) return raw;
    return TimesheetCore.parseWorkbook(raw.sheets || [], {
      userEmail: raw.userEmail || '',
      spreadsheetTitle: raw.spreadsheetTitle || ''
    });
  }

  function saveEntry(entry) { return call('saveEntry', entry); }
  function saveBatch(batch) { return call('saveBatch', batch); }
  function deleteEntry(target) { return call('deleteEntry', target); }
  function ensureMonthTab(ym) { return call('ensureMonthTab', { month: ym }); }
  function openExpanded() { return call('openExpanded', {}); }

  async function exportFile({ filename, base64 }) {
    // Try normal browser Blob download first; if sandboxed iframe blocks download, delegate to parent bridge.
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

  return { mode, call, read, saveEntry, saveBatch, deleteEntry, ensureMonthTab, openExpanded, exportFile };
})();

globalThis.GSheetsClient = GSheetsClient;
if (typeof module !== 'undefined') module.exports = GSheetsClient;
