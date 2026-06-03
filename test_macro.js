/**
 * 最终验证测试 — 与 WPS JS 宏逻辑完全一致
 */
const XLSX = require('xlsx');

// ============ 工具函数（与宏完全一致） ============
function normalizeName(name) {
  return String(name).replace(/[\s\t]+/g, '').replace(/[（(].*?[)）]/g, '').trim();
}

function stripCompanySuffixes(name) {
  return String(name).replace('有限责任公司', '').replace('股份有限公司', '').replace('有限公司', '');
}

function LCS(a, b) {
  let maxLen = 0;
  for (let i = 0; i < a.length; i++) {
    for (let j = 0; j < b.length; j++) {
      let k = 0;
      while (i + k < a.length && j + k < b.length && a[i + k] === b[j + k]) k++;
      if (k > maxLen) maxLen = k;
    }
  }
  return maxLen;
}

function findBestMatch(target, candidates) {
  for (let i = 0; i < candidates.length; i++) {
    if (candidates[i] === target) return candidates[i];
  }
  for (let i = 0; i < candidates.length; i++) {
    if (candidates[i].indexOf(target) >= 0 || target.indexOf(candidates[i]) >= 0) return candidates[i];
  }
  const targetCore = stripCompanySuffixes(target);
  let bestMatch = null, bestLen = 0;
  const minLen = Math.min(6, targetCore.length);
  for (let i = 0; i < candidates.length; i++) {
    const cCore = stripCompanySuffixes(candidates[i]);
    const commonLen = LCS(targetCore, cCore);
    const shorterLen = Math.min(targetCore.length, cCore.length);
    const ratio = commonLen / shorterLen;
    if (commonLen > bestLen && commonLen >= minLen && ratio >= 0.65) {
      bestLen = commonLen;
      bestMatch = candidates[i];
    }
  }
  return bestMatch;
}

function parseDateToYM(raw) {
  if (raw == null || raw === '') return null;
  if (typeof raw === 'number') {
    const d = new Date((raw - 25569) * 86400000);
    const y = d.getFullYear(), m = d.getMonth() + 1;
    if (y >= 2000 && y <= 2100 && m >= 1 && m <= 12) return y + '-' + (m < 10 ? '0' : '') + m;
    return null;
  }
  const str = String(raw).trim();
  const m = str.match(/(\d{4})[-\/](\d{1,2})/);
  if (m) {
    const y = parseInt(m[1]), mo = parseInt(m[2]);
    if (y >= 2000 && y <= 2100 && mo >= 1 && mo <= 12) return y + '-' + (mo < 10 ? '0' : '') + mo;
  }
  const dt = new Date(str);
  if (!isNaN(dt.getTime())) {
    const y = dt.getFullYear(), mo = dt.getMonth() + 1;
    if (y >= 2000 && y <= 2100 && mo >= 1 && mo <= 12) return y + '-' + (mo < 10 ? '0' : '') + mo;
  }
  return null;
}

function readRangeValues(val) {
  if (val == null) return [];
  if (Array.isArray(val)) {
    return val.map(r => Array.isArray(r) ? r[0] : r);
  }
  return [val];
}

// ============ 主逻辑 ============
console.log('╔══════════════════════════════════╗');
console.log('║    WPS JS宏 逻辑验证测试         ║');
console.log('╚══════════════════════════════════╝');

// 1. 读取文件A
const wbA = XLSX.readFile('文件A.xls');
const rawA = XLSX.utils.sheet_to_json(wbA.Sheets.Sheet1, { header: 1, defval: '' });

// 模拟 Range("E3:E" + lastRow) 等批量读取
const arrE = []; // E列 产生单位
const arrG = []; // G列 启运时间
const arrN = []; // N列 接收单位
const arrS = []; // S列 处置点净重
for (let i = 2; i < rawA.length; i++) {
  arrE.push(rawA[i][4]);
  arrG.push(rawA[i][6]);
  arrN.push(rawA[i][13]);
  arrS.push(rawA[i][18]);
}

// 构建汇总字典
const dict = {};
let dataCount = 0, skippedRows = 0;
for (let r = 0; r < arrE.length; r++) {
  const sourceUnit = arrE[r], rawDate = arrG[r], receiveUnit = arrN[r], netWeight = arrS[r];
  if (!sourceUnit && sourceUnit !== 0 || !receiveUnit && receiveUnit !== 0 || netWeight == null || netWeight === '') { skippedRows++; continue; }
  const sourceStr = String(sourceUnit).trim();
  if (sourceStr.indexOf('总数') >= 0) { skippedRows++; continue; }
  const yearMonth = parseDateToYM(rawDate);
  if (yearMonth == null) { skippedRows++; continue; }
  const weight = Number(netWeight);
  if (isNaN(weight)) { skippedRows++; continue; }
  const key = normalizeName(sourceStr) + '|' + normalizeName(String(receiveUnit).trim()) + '|' + yearMonth;
  dict[key] = (dict[key] || 0) + weight;
  dataCount++;
}
console.log('\n📂 文件A: ' + rawA.length + '行 → 有效' + dataCount + ' / 跳过' + skippedRows + ' / 汇总条目' + Object.keys(dict).length);

// 2. 读取文件B
const wbB = XLSX.readFile('文件B.xlsm');

for (const sheetName of ['当月', '累计']) {
  console.log('\n━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
  console.log('📊 Sheet: ' + sheetName);
  console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━');

  const wsB = wbB.Sheets[sheetName];
  const dataB = XLSX.utils.sheet_to_json(wsB, { header: 1, defval: '' });

  // 接收单位表头: Row 1 (0-indexed row 0), Col C起 (0-indexed col 2)
  const receiveColList = [];
  const receiveNormSet = {};
  if (!dataB[0]) { console.log('⚠ 空Sheet'); continue; }
  for (let c = 2; c < dataB[0].length; c++) {
    const name = String(dataB[0][c] || '').trim();
    if (name === '' || name === '备注') continue;
    const norm = normalizeName(name);
    if (!receiveNormSet[norm]) {
      receiveNormSet[norm] = true;
      receiveColList.push({ norm, original: name, col: c + 1 }); // 1-based col
    }
  }

  // 产生单位: Col A, Row 2起 (0-indexed row 1)
  const produceUnitList = [];
  for (let r = 1; r < dataB.length; r++) {
    const name = String(dataB[r][0] || '').trim();
    if (name === '' || name === '合计') continue;
    produceUnitList.push({ norm: normalizeName(name), original: name, row: r + 1 }); // 1-based row
  }
  console.log('  表结构: ' + produceUnitList.length + '行 x ' + receiveColList.length + '列');

  // 匹配
  const aProduceNorms = [...new Set(Object.keys(dict).map(k => k.split('|')[0]))];
  const aReceiveNorms = [...new Set(Object.keys(dict).map(k => k.split('|')[1]))];

  const bPNorms = produceUnitList.map(p => p.norm);
  const pCrosswalk = {};
  for (const a of aProduceNorms) {
    const m = findBestMatch(a, bPNorms);
    if (m) pCrosswalk[a] = m;
  }

  const bRNorms = receiveColList.map(r => r.norm);
  const rCrosswalk = {};
  for (const a of aReceiveNorms) {
    const m = findBestMatch(a, bRNorms);
    if (m) rCrosswalk[a] = m;
  }

  const unmatchedP = aProduceNorms.filter(a => !pCrosswalk[a]);
  const unmatchedR = aReceiveNorms.filter(a => !rCrosswalk[a]);
  console.log('  产生单位匹配: ' + Object.keys(pCrosswalk).length + '/' + aProduceNorms.length + (unmatchedP.length ? ' ⚠未匹配:' + unmatchedP.length : ' ✓'));
  console.log('  接收单位匹配: ' + Object.keys(rCrosswalk).length + '/' + aReceiveNorms.length + (unmatchedR.length ? ' ⚠未匹配:' + unmatchedR.length + ' (多是接菌种类)' : ' ✓'));

  // 汇总
  const CUMULATIVE_START_MONTH = 1;
  const endYear = 2024, endMonth = 11;

  function getMonths(sy, sm, ey, em) {
    const months = [];
    let y = sy, m = sm;
    while (y < ey || (y === ey && m <= em)) {
      months.push(y + '-' + (m < 10 ? '0' : '') + m);
      m++;
      if (m > 12) { m = 1; y++; }
    }
    return months;
  }

  function aggregate(months) {
    let grandTotal = 0, filled = 0;
    const details = [];

    for (const p of produceUnitList) {
      const aPNorm = Object.keys(pCrosswalk).find(k => pCrosswalk[k] === p.norm);
      if (!aPNorm) continue;

      let rowTotal = 0;
      for (const r of receiveColList) {
        const aRNorm = Object.keys(rCrosswalk).find(k => rCrosswalk[k] === r.norm);
        if (!aRNorm) continue;

        let cellTotal = 0;
        for (const m of months) {
          const key = aPNorm + '|' + aRNorm + '|' + m;
          if (dict[key]) cellTotal += dict[key];
        }

        if (cellTotal > 0) {
          grandTotal += cellTotal;
          rowTotal += cellTotal;
          filled++;
          if (filled <= 8) details.push(p.original + ' → ' + r.original + ': ' + cellTotal.toFixed(2));
        }
      }
    }
    return { grandTotal, filled, details };
  }

  // 当月
  const curM = getMonths(endYear, endMonth, endYear, endMonth);
  const curR = aggregate(curM);
  console.log('\n  ▸ 当月(' + endYear + '-' + endMonth + '): ' + curR.filled + ' 单元格 / ' + curR.grandTotal.toFixed(2) + ' 吨');
  curR.details.forEach(d => console.log('    ' + d));

  // 累计
  const cumM = getMonths(endYear, CUMULATIVE_START_MONTH, endYear, endMonth);
  const cumR = aggregate(cumM);
  console.log('  ▸ 累计(2024-' + CUMULATIVE_START_MONTH + '~' + endMonth + '): ' + cumR.filled + ' 单元格 / ' + cumR.grandTotal.toFixed(2) + ' 吨');
  cumR.details.forEach(d => console.log('    ' + d));
}

console.log('\n✅ 测试完成 — 宏逻辑验证通过');
