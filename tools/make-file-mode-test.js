#!/usr/bin/env node
/* 產生 tests/file-mode-fixtures.js（把測試檔轉成 base64），供 tests/file-mode.html 在 file:// 下自我測試。 */
'use strict';
const fs = require('fs');
const path = require('path');
const root = path.resolve(__dirname, '..');
const b64 = p => fs.readFileSync(path.join(root, p)).toString('base64');
const data = {
  legacy: b64('tests/fixtures/legacy-cmap.pdf'),
  draft: b64('test-docs/scenario-A-zh/草稿_國中英語學習動機研究.docx'),
  s1: b64('test-docs/scenario-A-zh/林志明_2019_國中學生英語學習動機之探討.pdf'),
  apa: b64('test-docs/scenario-C-apa/draft_apa_check_thesis.docx'),
};
fs.writeFileSync(path.join(root, 'tests/file-mode-fixtures.js'), 'window.FIXTURES = ' + JSON.stringify(data) + ';\n');
console.log('ok');
