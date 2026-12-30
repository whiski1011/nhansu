#!/usr/bin/env node
/* Gộp file Google Sheets (.xlsx) vào nhansu-data.json, dùng chính bộ đọc của app trong index.html.
   Dùng: node tools/dong-bo.js <file.xlsx> <nhansu-data.json> [YYYY-MM-DD]
   Mã thoát: 0 = đã ghi, 3 = không có thay đổi, 1 = dừng vì lỗi (dữ liệu cũ giữ nguyên).
   KHÔNG lưu file dữ liệu vào kho công khai này. */
'use strict';
const fs = require('fs'), path = require('path'), { isDeepStrictEqual: same } = require('util');
const stop = m => { console.error('DỪNG: ' + m); process.exit(1); };
const [, , src, dst, day] = process.argv;
if (!src || !dst) stop('thiếu tham số.');
const at = day || new Date(Date.now() + 7 * 36e5).toISOString().slice(0, 10); // ngày Việt Nam
if (!/^\d{4}-\d\d-\d\d$/.test(at)) stop('ngày không hợp lệ.');

const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
const blocks = [...html.matchAll(/<script(?![^>]*text\/plain)[^>]*>([\s\S]*?)<\/script>/g)].map(m => m[1]);
const run = mark => {
  const s = blocks.find(b => mark.every(x => b.includes(x))); if (!s) stop('không tìm thấy bộ đọc trong index.html.');
  const m = { exports: {} }; new Function('module', 'exports', 'require', s)(m, m.exports, require); return m.exports;
};
const XLSX = run(['SheetJS']), Core = run(['parseWorkbook', 'module.exports = api']);

let old; try { old = JSON.parse(fs.readFileSync(dst, 'utf8')); } catch (e) { stop('không đọc được dữ liệu hiện có: ' + e.message); }
if (old.app !== 'nstt' || !old.rosters || !old.perf) stop('dữ liệu hiện có không đúng định dạng.');

let neu;
try {
  const wb = XLSX.read(fs.readFileSync(src), { type: 'buffer', dense: true, cellFormula: false, cellHTML: false });
  neu = Core.parseWorkbook(XLSX, wb, new Date(at + 'T12:00:00'));
} catch (e) { stop('không đọc được file nguồn: ' + e.message); }
// Tên sheet không ghi năm: sheet của năm trước có thể bị hiểu thành năm nay. Nếu trùng từ 80% với cùng tháng năm trước thì bỏ qua.
const canon = x => JSON.stringify(x), alike = (a, b) => {
  const A = new Set((Array.isArray(a) ? a : Object.entries(a || {})).map(canon)), B = (Array.isArray(b) ? b : Object.entries(b || {})).map(canon);
  return B.length > 0 && B.filter(x => A.has(x)).length >= B.length * 0.8;
};
const lastYear = m => (+m.slice(0, 4) - 1) + m.slice(4);
for (const m of Object.keys(neu.rosters)) { const o = old.rosters[lastYear(m)]; if (o && alike(o, neu.rosters[m])) { console.log(`Bỏ qua danh sách ${m}: là sheet của ${lastYear(m)}.`); delete neu.rosters[m]; } }
for (const m of Object.keys(neu.perf)) { const o = old.perf[lastYear(m)]; if (o && alike(o.sr, neu.perf[m].sr)) { console.log(`Bỏ qua số liệu ${m}: là sheet của ${lastYear(m)}.`); delete neu.perf[m]; } }
const rk = Object.keys(neu.rosters).sort(), pk = Object.keys(neu.perf).sort();
if (!rk.length || !pk.length) stop('file nguồn thiếu sheet "tháng …" hoặc "SR-T…".');

// Chặn mất dữ liệu: mỗi tháng phải còn ít nhất 85% số dòng so với bản đang có (tháng mới: so với tháng liền trước).
const chk = (name, m, n, o) => { if (o && n < o * 0.85) stop(`${name} ${m} chỉ có ${n} dòng, trước đó ${o}.`); };
const prev = (o, m) => o[m] || o[Object.keys(o).filter(k => k < m).sort().pop()];
for (const m of rk) { const o = prev(old.rosters, m); chk('Danh sách', m, neu.rosters[m].length, o && o.length); }
const size = x => x ? Object.keys(x).length : 0;
for (const m of pk) for (const lv of ['sr', 'ss', 'asm']) { const o = prev(old.perf, m); chk('Số liệu ' + lv, m, size(neu.perf[m][lv]), o && size(o[lv])); }

const lastOld = Object.keys(old.rosters).sort().pop();
if (lastOld && rk[rk.length - 1] < lastOld) console.log(`Lưu ý: file nguồn mới đến ${rk[rk.length - 1]}, dữ liệu đang có đến ${lastOld}.`);
const md = Core.merge(old, neu), plain = x => JSON.parse(JSON.stringify(x || {}));
const keys = ['rosters', 'perf', 'mcp', 'south', 'hr'];
if (keys.every(k => same(plain(old[k]), plain(md[k])))) { console.log('Không có thay đổi.'); process.exit(3); }
const out = { app: 'nstt', v: 1, at }; for (const k of keys) out[k] = md[k];
fs.writeFileSync(dst + '.tmp', JSON.stringify(out)); fs.renameSync(dst + '.tmp', dst);
const diff = (a, b) => Object.keys(b).filter(k => !same(plain(a[k]), plain(b[k]))).sort().join(', ') || 'không đổi';
console.log(`Đã ghi. Danh sách đổi: ${diff(old.rosters, md.rosters)}. Số liệu đổi: ${diff(old.perf, md.perf)}. ${rk[rk.length - 1]}: ${neu.rosters[rk[rk.length - 1]].length} dòng.`);
