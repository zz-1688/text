/**
 * 与当前 WPS JS 宏逻辑完全一致的 Node.js 测试
 * 模拟：精确匹配 + 先清空再写入 + 2026年5月
 */
const XLSX = require('xlsx');

// ============ 与宏完全一致的函数 ============
function normalizeName(name) {
  return String(name).replace(/[\s\t]+/g, '').replace(/[（(].*?[)）]/g, '').trim();
}

function findBestMatch(target, candidates) {
  for (let i = 0; i < candidates.length; i++) {
    if (candidates[i] === target) return candidates[i];
  }
  return null;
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
  const match = str.match(/(\d{4})[-\/](\d{1,2})/);
  if (match) {
    const y = parseInt(match[1]), mo = parseInt(match[2]);
    if (y >= 2000 && y <= 2100 && mo >= 1 && mo <= 12) return y + '-' + (mo < 10 ? '0' : '') + mo;
  }
  return null;
}

function isEmpty(val) {
  if (val == null || val == undefined) return true;
  if (typeof val === 'string' && val.trim() === '') return true;
  if (typeof val === 'number' && isNaN(val)) return true;
  return false;
}

// ============ 读取文件A构建字典 ============
console.log('═══════════════════════════════════');
console.log('  模拟 WPS JS 宏逻辑 — 2026年5月');
console.log('═══════════════════════════════════');

const wbA = XLSX.readFile('文件A.xls');
const dataA = XLSX.utils.sheet_to_json(wbA.Sheets.Sheet1, { header: 1, defval: '' });

// 跳过表头和总计行，从第3行开始
const dict = {};
let dataCount = 0, skipped = 0;

for (let i = 2; i < dataA.length; i++) {
  const sourceUnit = String(dataA[i][4] || '').trim();   // E列
  const rawDate     = dataA[i][6];                        // G列
  const receiveUnit = String(dataA[i][13] || '').trim();  // N列
  const netWeight   = dataA[i][18];                       // S列

  if (isEmpty(sourceUnit) || isEmpty(receiveUnit) || isEmpty(netWeight)) { skipped++; continue; }
  if (sourceUnit.indexOf('总数') >= 0) { skipped++; continue; }

  const ym = parseDateToYM(rawDate);
  if (ym == null) { skipped++; continue; }

  const w = Number(netWeight);
  if (isNaN(w)) { skipped++; continue; }

  const key = normalizeName(sourceUnit) + '|' + normalizeName(receiveUnit) + '|' + ym;
  dict[key] = (dict[key] || 0) + w;
  dataCount++;
}
console.log('文件A: ' + dataCount + ' 有效行 / ' + skipped + ' 跳过 / ' + Object.keys(dict).length + ' 条目');

// ============ 测试每个Sheet ============
const wbB = XLSX.readFile('文件B.xlsm');
const CUMULATIVE_START_MONTH = 1;

// 提取文件A所有唯一单位
const aProduceNorms = [...new Set(Object.keys(dict).map(k => k.split('|')[0]))];
const aReceiveNorms = [...new Set(Object.keys(dict).map(k => k.split('|')[1]))];

for (const sheetName of ['当月', '累计']) {
  console.log('\n━━━ Sheet: ' + sheetName + ' ━━━');
  const wsB = wbB.Sheets[sheetName];
  const dataB = XLSX.utils.sheet_to_json(wsB, { header: 1, defval: '' });

  // 接收单位表头: Row 1, Col C起 (0-indexed col 2)
  const receiveColList = [];
  const receiveNormSet = {};
  for (let c = 2; c < dataB[0].length; c++) {
    const name = String(dataB[0][c] || '').trim();
    if (name === '' || name === '备注') continue;
    const norm = normalizeName(name);
    if (!receiveNormSet[norm]) {
      receiveNormSet[norm] = true;
      receiveColList.push({ norm, original: name, col1based: c + 1 });
    }
  }

  // 产生单位: Col A, Row 2起
  const produceUnitList = [];
  for (let r = 1; r < dataB.length; r++) {
    const name = String(dataB[r][0] || '').trim();
    if (name === '' || name === '合计') continue;
    produceUnitList.push({ norm: normalizeName(name), original: name, row1based: r + 1 });
  }

  console.log('结构: ' + produceUnitList.length + ' 行 × ' + receiveColList.length + ' 列');

  // 精确匹配
  const bPNorms = produceUnitList.map(p => p.norm);
  const pCrosswalk = {};
  for (const a of aProduceNorms) {
    const m = findBestMatch(a, bPNorms);
    if (m) pCrosswalk[a] = m;
  }
  const unmatchedP = aProduceNorms.filter(a => !pCrosswalk[a]);

  const bRNorms = receiveColList.map(r => r.norm);
  const rCrosswalk = {};
  for (const a of aReceiveNorms) {
    const m = findBestMatch(a, bRNorms);
    if (m) rCrosswalk[a] = m;
  }
  const unmatchedR = aReceiveNorms.filter(a => !rCrosswalk[a]);

  console.log('产生匹配: ' + Object.keys(pCrosswalk).length + '/' + aProduceNorms.length +
    (unmatchedP.length ? ' ⚠未匹配: ' + unmatchedP.join(', ') : ' ✓'));
  console.log('接收匹配: ' + Object.keys(rCrosswalk).length + '/' + aReceiveNorms.length +
    (unmatchedR.length ? ' ⚠未匹配: ' + unmatchedR.length + ' 个' : ' ✓'));

  // 当月: 2026-05 only; 累计: 2026-01 ~ 2026-05
  const endY = 2026, endM = 5;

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

  function aggregate(months, label) {
    let grandTotal = 0, filled = 0;
    // 模拟: 先清空所有单元格为 ""
    const cells = {}; // 先清空，只有 >0 才写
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
          // 检查特定单元格
          if (p.original.includes('第五') && r.original.includes('宜良红狮')) {
            details.push('⚠ ' + p.original + ' → ' + r.original + ': ' + cellTotal.toFixed(2) + ' (应是0!)');
          } else if (p.original.includes('第五') && r.original.includes('宜良红狮') === false) {
            // not the one we're checking
          }
        }
      }
    }
    return { grandTotal, filled, details };
  }

  // 当月
  const curMonths = getMonths(endY, endM, endY, endM);
  const curResult = aggregate(curMonths, '当月');
  console.log('\n  当月(2026-05): ' + curResult.filled + ' 格 / ' + curResult.grandTotal.toFixed(2) + ' 吨');
  if (curResult.details.length > 0) {
    curResult.details.forEach(d => console.log('    ' + d));
  } else {
    console.log('    ✓ 第五厂→宜良红狮 正确为0，未写入');
  }

  // 累计
  const cumMonths = getMonths(endY, CUMULATIVE_START_MONTH, endY, endM);
  const cumResult = aggregate(cumMonths, '累计');
  console.log('\n  累计(2026-01~05): ' + cumResult.filled + ' 格 / ' + cumResult.grandTotal.toFixed(2) + ' 吨');
  if (cumResult.details.length > 0) {
    cumResult.details.forEach(d => console.log('    ' + d));
  } else {
    console.log('    ✓ 第五厂→宜良红狮 正确为0，未写入');
  }
}

console.log('\n═══════════════════════════════════');
console.log('  测试完成');
console.log('═══════════════════════════════════');
