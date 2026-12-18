'use strict';
/* Generates google-sheets/apps-script/App.html by inlining the local JS modules into index.html.
   Allows Apps Script to serve the entire UI immediately (and as an automatic fallback for Bridge.html
   before /google-sheets/ is merged to GitHub Pages main). */
const fs = require('fs');
const path = require('path');

const dir = __dirname;
let html = fs.readFileSync(path.join(dir, 'index.html'), 'utf8');
for (const file of ['timesheet-core.js', 'compact-dropdown.js', 'gsheets-bridge-client.js', 'reports.js']) {
  const src = fs.readFileSync(path.join(dir, file), 'utf8');
  const tagRe = new RegExp(`<script src="${file.replace('.', '\\.')}[^"]*"><\\/script>`);
  html = html.replace(tagRe, () => `<script>\n${src}\n</script>`);
}
const out = path.join(dir, 'apps-script', 'App.html');
fs.writeFileSync(out, html, 'utf8');
console.log('Built', out, Math.round(Buffer.byteLength(html) / 1024), 'KB');
