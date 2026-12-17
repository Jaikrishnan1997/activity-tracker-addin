'use strict';
/* Minimal in-memory Excel JavaScript API mock for Node tests.
   Queues loads and writes and applies them in order on ctx.sync(), like Office.js.
   Enforces Excel on the web's 5 MB response limit per sync so chunked reads are tested. */
const LIMIT = 5 * 1024 * 1024;

class Sheet {
  constructor(book, name) { this.book = book; this.name = name; this.cells = []; this.formulas = []; this.isNullObject = false; }
  get(r, c) { return this.cells[r]?.[c] ?? ''; }
  set(r, c, v) { (this.cells[r] ||= [])[c] = v; }
  setFormula(r, c, f) { (this.formulas[r] ||= [])[c] = f; this.set(r, c, f); }
  usedRows() { for (let r = this.cells.length - 1; r >= 0; r--) if ((this.cells[r] || []).some(v => v !== '' && v != null)) return r + 1; return 0; }
}

class Range {
  constructor(ctx, sheet, row, col, rows, cols) { Object.assign(this, { ctx, sheet, row, col, rows, cols }); this._values = undefined; this._formulas = undefined; }
  load(props = 'values') {
    const want = String(props).split(',').map(s => s.trim());
    this.ctx.queue.push(() => {
      const grid = f => Array.from({ length: this.rows }, (_, i) => Array.from({ length: this.cols }, (_, j) => f(this.row + i, this.col + j)));
      if (want.includes('values')) { this._values = grid((r, c) => this.sheet.get(r, c)); this.ctx.bytes += JSON.stringify(this._values).length; }
      if (want.includes('formulas')) { this._formulas = grid((r, c) => this.sheet.formulas[r]?.[c] ?? this.sheet.get(r, c)); this.ctx.bytes += JSON.stringify(this._formulas).length; }
    });
    return this;
  }
  get values() { if (this._values === undefined) throw Error('PropertyNotLoaded: values'); return this._values; }
  set values(v) { this.ctx.queue.push(() => v.forEach((row, i) => row.forEach((x, j) => { if (this.sheet.formulas[this.row + i]) delete this.sheet.formulas[this.row + i][this.col + j]; this.sheet.set(this.row + i, this.col + j, x); }))); }
  get formulas() { if (this._formulas === undefined) throw Error('PropertyNotLoaded: formulas'); return this._formulas; }
  set formulas(v) { this.ctx.queue.push(() => v.forEach((row, i) => row.forEach((x, j) => this.sheet.setFormula(this.row + i, this.col + j, x)))); }
  set numberFormat(v) {}
  get format() { return { font: {}, fill: {} }; }
  copyFrom() {}
}

class UsedRange {
  constructor(ctx, sheet) { this.ctx = ctx; this.sheet = sheet; }
  load() { this.ctx.queue.push(() => { const n = this.sheet.usedRows(); this.isNullObject = n === 0; this.rowIndex = 0; this.rowCount = n; }); return this; }
}

function makeBook() {
  const sheets = new Map();
  const book = { sheets, syncs: 0, maxBytes: 0, add(name) { const s = new Sheet(book, name); sheets.set(name, s); return s; } };
  return book;
}

function wrapSheet(ctx, s) {
  return {
    get isNullObject() { return false; }, load() { return this; },
    getRangeByIndexes: (r, c, n, m) => new Range(ctx, s, r, c, n, m),
    getCell: (r, c) => new Range(ctx, s, r, c, 1, 1),
    getUsedRangeOrNullObject: () => new UsedRange(ctx, s),
    _sheet: s
  };
}

function context(book) {
  const ctx = { queue: [], bytes: 0 };
  ctx.sync = async () => {
    book.syncs++; ctx.bytes = 0;
    const q = ctx.queue; ctx.queue = [];
    for (const op of q) op();
    book.maxBytes = Math.max(book.maxBytes, ctx.bytes);
    if (ctx.bytes > LIMIT) { const e = Error('The response payload size has exceeded the limit.'); e.code = 'ResponsePayloadSizeLimitExceeded'; throw e; }
  };
  ctx.workbook = {
    worksheets: {
      getItemOrNullObject(name) {
        const s = book.sheets.get(name);
        if (!s) return { isNullObject: true, load() { return this; } };
        return wrapSheet(ctx, s);
      },
      add(name) { return wrapSheet(ctx, book.add(name)); }
    }
  };
  return ctx;
}

function install(book) {
  global.Excel = { run: fn => fn(context(book)) };
  if (typeof global !== 'undefined' && !global.crypto) global.crypto = require('crypto').webcrypto;
}

module.exports = { makeBook, install, LIMIT, __ctx: context };
