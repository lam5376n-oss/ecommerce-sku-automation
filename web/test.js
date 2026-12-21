const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const SXJ = require('./core.js');

function buf(p) { return fs.readFileSync(p); }

// 注意：以下路径已脱敏为 samples/ 下的相对示例文件（占位）。
// 原始回归用例引用了真实业务文件（含绝对路径），已移除；exp 为历史快照，需配合真实数据更新。
const cases = [
  { name: '样例-母表+当日', day: 'samples/sample_today.xlsx', dabo: 'samples/sample_dabo.xlsx', exp: [397, 621] },
  { name: '样例-锁零', day: 'samples/sample_today.xlsx', exp: [191, 824] },
  { name: '样例-全量', day: 'samples/sample_today.xlsx', exp: [1298, 1248] },
  { name: '样例-子集', day: 'samples/sample_today.xlsx', exp: [141, 221] },
  { name: '样例-结果表', day: 'samples/sample_today.xlsx', res: 'samples/sample_dabo.xlsx', exp: [1298, 1248], pivot: '2' }
];

const master = 'samples/sample_master.xlsx';
const t0 = Date.now();
let allOk = true;
for (const c of cases) {
  const t = Date.now();
  const r = SXJ.processAll(XLSX, {
    masterBuf: buf(master),
    dayBuf: buf(c.day),
    daboBuf: c.dabo ? buf(c.dabo) : null,
    resultBuf: c.res ? buf(c.res) : null
  });
  const okUp = r.stats.up === c.exp[0], okDn = r.stats.dn === c.exp[1];
  let okPivot = true, pv = '';
  if (c.pivot) {
    pv = (r.pivot || []).map(x => x.join('|')).join(' ;; ');
    okPivot = String(r.stats.fail) === '13' && String(r.pivot[r.pivot.length - 1][1]) === c.pivot;
  }
  const ok = okUp && okDn && okPivot;
  allOk = allOk && ok;
  console.log((ok ? 'PASS' : 'FAIL') + '  ' + c.name.padEnd(16) +
    ' 解禁=' + r.stats.up + '(' + c.exp[0] + ') 禁售=' + r.stats.dn + '(' + c.exp[1] + ')' +
    ' 锁零上架=' + r.stats.lockUp + ' 锁零不动=' + r.stats.lockKeep +
    ' 用时=' + ((Date.now() - t) / 1000).toFixed(1) + 's');
  if (c.pivot) console.log('     数透: ' + pv);
  if (!ok) { console.log('     详情:', JSON.stringify(r.stats)); }
}
console.log('\nTOTAL', ((Date.now() - t0) / 1000).toFixed(1) + 's', allOk ? 'ALL PASS' : 'HAS FAILURE');
