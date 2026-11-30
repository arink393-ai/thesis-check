#!/usr/bin/env node
// 將 node_modules 內的第三方程式庫複製／打包到 vendor/，讓網頁可離線、以 file:// 直接開啟。
// 用法：npm install && npm run vendor
'use strict';
const fs = require('fs');
const path = require('path');
const { execFileSync } = require('child_process');

const root = path.resolve(__dirname, '..');
const nm = path.join(root, 'node_modules');
const out = path.join(root, 'vendor');

function copy(src, dst) {
  fs.mkdirSync(path.dirname(dst), { recursive: true });
  fs.copyFileSync(src, dst);
}

// 1) pdf.js 3.11.174（最後一個提供傳統 <script> 版本的系列，file:// 也能載入）
const pdfjs = path.join(nm, 'pdfjs-dist');
copy(path.join(pdfjs, 'build/pdf.min.js'), path.join(out, 'pdfjs/pdf.min.js'));
copy(path.join(pdfjs, 'build/pdf.worker.min.js'), path.join(out, 'pdfjs/pdf.worker.min.js'));
copy(path.join(pdfjs, 'LICENSE'), path.join(out, 'pdfjs/LICENSE'));

// 2) CJK 字型對照表（bcmap）包成 JS，讓 file:// 也能用 <script> 載入（fetch 在 file:// 會被擋）
const cmapDir = path.join(pdfjs, 'cmaps');
const cmapOut = path.join(out, 'pdfjs/cmaps-js');
fs.rmSync(cmapOut, { recursive: true, force: true });
fs.mkdirSync(cmapOut, { recursive: true });
let n = 0;
for (const f of fs.readdirSync(cmapDir)) {
  if (!f.endsWith('.bcmap')) continue;
  const name = f.slice(0, -6);
  const b64 = fs.readFileSync(path.join(cmapDir, f)).toString('base64');
  fs.writeFileSync(path.join(cmapOut, name + '.js'),
    '(self.TCC_CMAPS=self.TCC_CMAPS||{})[' + JSON.stringify(name) + ']=' + JSON.stringify(b64) + ';\n');
  n++;
}
copy(path.join(cmapDir, 'LICENSE'), path.join(cmapOut, 'LICENSE'));

// 3) Anthropic 官方 TypeScript/JavaScript SDK（僅在使用者自行啟用 AI 改寫建議時才會載入）
const sdkPkg = JSON.parse(fs.readFileSync(path.join(nm, '@anthropic-ai/sdk/package.json'), 'utf8'));
const esbuild = path.join(nm, '.bin/esbuild');
execFileSync(esbuild, [
  path.join(__dirname, 'anthropic-entry.mjs'),
  '--bundle', '--format=iife', '--minify', '--target=es2020', '--platform=browser',
  '--legal-comments=none',
  '--outfile=' + path.join(out, 'anthropic/anthropic-sdk.min.js'),
], { stdio: 'inherit', cwd: root });
copy(path.join(nm, '@anthropic-ai/sdk/LICENSE'), path.join(out, 'anthropic/LICENSE'));
fs.writeFileSync(path.join(out, 'VERSIONS.txt'),
  'pdfjs-dist ' + JSON.parse(fs.readFileSync(path.join(pdfjs, 'package.json'), 'utf8')).version + '\n' +
  '@anthropic-ai/sdk ' + sdkPkg.version + '\n');
console.log('vendor 完成：pdf.js + ' + n + ' 個 cMap、Anthropic SDK ' + sdkPkg.version);
