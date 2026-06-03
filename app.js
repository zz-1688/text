const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');   // Only for reading .xls source files
const ExcelJS = require('exceljs'); // For reading/writing .xlsx templates with formatting
const path = require('path');
const fs = require('fs');

const app = express();
const PORT = 3456;

app.use(express.json());
app.use(express.static('public'));

// File upload setup
const storage = multer.diskStorage({
  destination: 'uploads/',
  filename: (req, file, cb) => {
    cb(null, Buffer.from(file.originalname, 'latin1').toString('utf8'));
  }
});
const upload = multer({ storage });

if (!fs.existsSync('uploads')) fs.mkdirSync('uploads');

// ============================================================
// API: Upload file A or B
// ============================================================
app.post('/upload', upload.single('file'), (req, res) => {
  const fileType = req.body.type;
  const filePath = req.file.path;
  const originalName = Buffer.from(req.file.originalname, 'latin1').toString('utf8');

  try {
    if (fileType === 'A') {
      // File A might be .xls, use XLSX to read sheet names
      const wb = XLSX.readFile(filePath);
      res.json({ success: true, fileType, path: filePath, name: originalName, sheets: wb.SheetNames });
    } else {
      // File B is .xlsx — exceljs handles it, but for sheet list XLSX is fine too
      const wb = XLSX.readFile(filePath);
      res.json({ success: true, fileType, path: filePath, name: originalName, sheets: wb.SheetNames });
    }
  } catch (e) {
    res.json({ success: false, error: '无法读取文件: ' + e.message });
  }
});

// ============================================================
// API: Get template structure (preview)
// ============================================================
app.post('/template-structure', async (req, res) => {
  const { fileBPath, sheetName } = req.body;
  try {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(fileBPath);
    const ws = wb.getWorksheet(sheetName);
    if (!ws) return res.json({ success: false, error: `找不到Sheet: ${sheetName}` });

    // Extract row headers (产生单位) from col 1, rows 4-17 (exceljs uses 1-based)
    const produceUnits = [];
    for (let r = 4; r <= 17; r++) {
      const row = ws.getRow(r);
      const name = String(row.getCell(1).value || '').trim();
      if (name && name !== '合计') produceUnits.push({ row: r, name });
    }

    // Extract column headers (接收单位) from row 3, col 2+
    const receiveUnits = [];
    const headerRow = ws.getRow(3);
    for (let c = 1; c <= headerRow.cellCount; c++) {
      const name = String(headerRow.getCell(c).value || '').trim();
      if (name && name !== '备注') receiveUnits.push({ col: c, name });
    }

    // Category headers from row 2
    const categories = [];
    const catRow = ws.getRow(2);
    for (let c = 1; c <= catRow.cellCount; c++) {
      const name = String(catRow.getCell(c).value || '').trim();
      if (name) categories.push({ col: c, name });
    }

    res.json({ success: true, produceUnits, receiveUnits, categories });
  } catch (e) {
    res.json({ success: false, error: e.message });
  }
});

// ============================================================
// API: Generate report
// ============================================================
app.post('/generate', async (req, res) => {
  const { fileAPath, fileBPath, templateSheet, reportType, year, month, day } = req.body;

  try {
    // ------------------------------------------------------
    // 1. Read source file A (keep using XLSX for .xls support)
    // ------------------------------------------------------
    const wbA = XLSX.readFile(fileAPath);
    const dataA = XLSX.utils.sheet_to_json(wbA.Sheets[wbA.SheetNames[0]], { header: 1, defval: '' });

    const sourceRows = [];
    for (let i = 4; i < dataA.length; i++) {
      const row = dataA[i];
      if (!row[0] && row[0] !== 0) continue;

      const rawTime = String(row[6] || '').trim();
      const produceUnit = String(row[4] || '').trim();
      const receiveUnit = String(row[13] || '').trim();
      const netWeight = parseFloat(row[18]);

      if (!rawTime || !produceUnit || !receiveUnit || isNaN(netWeight)) continue;

      const dt = parseDateTime(rawTime);
      if (!dt) continue;

      sourceRows.push({ year: dt.year, month: dt.month, day: dt.day, produceUnit, receiveUnit, netWeight });
    }

    console.log(`Parsed ${sourceRows.length} valid rows from file A`);

    // ------------------------------------------------------
    // 2. Filter by time
    // ------------------------------------------------------
    const y = parseInt(year);
    let filteredRows;
    if (reportType === 'year') {
      filteredRows = sourceRows.filter(r => r.year === y);
    } else if (reportType === 'month') {
      const m = parseInt(month);
      filteredRows = sourceRows.filter(r => r.year === y && r.month === m);
    } else {
      const m = parseInt(month);
      const d = parseInt(day);
      filteredRows = sourceRows.filter(r => r.year === y && r.month === m && r.day === d);
    }

    console.log(`Filtered: ${filteredRows.length} rows for ${reportType}: ${year}${month ? '-' + month : ''}${day ? '-' + day : ''}`);

    // ------------------------------------------------------
    // 3. Read template B with ExcelJS (preserves formatting)
    // ------------------------------------------------------
    const wbB = new ExcelJS.Workbook();
    await wbB.xlsx.readFile(fileBPath);
    const ws = wbB.getWorksheet(templateSheet);
    if (!ws) return res.json({ success: false, error: `模板文件B中找不到Sheet: "${templateSheet}"` });

    // Extract produce unit → row mapping (1-based row numbers)
    const produceRowMap = {};
    for (let r = 4; r <= 17; r++) {
      const name = String(ws.getRow(r).getCell(1).value || '').trim();
      if (name && name !== '合计') {
        produceRowMap[normalizeName(name)] = { row: r, original: name };
      }
    }

    // Extract receive unit → column mapping (1-based col numbers)
    // Simple approach: include ALL non-empty columns except "备注"
    // Columns like "合   计" or "产生单位" won't match any file A data anyway
    const receiveColMap = {};
    const receiveColList = [];
    const headerRow = ws.getRow(3);
    for (let c = 1; c <= headerRow.cellCount; c++) {
      const name = String(headerRow.getCell(c).value || '').trim();
      if (name && name !== '备注') {
        const norm = normalizeName(name);
        receiveColMap[norm] = { col: c, original: name };
        receiveColList.push({ col: c, name, norm });
      }
    }

    console.log(`Template: ${Object.keys(produceRowMap).length} produce units, ${Object.keys(receiveColMap).length} receive units`);

    // ------------------------------------------------------
    // 4. Aggregate data
    // ------------------------------------------------------
    const aggregateMap = {};
    const unmatched = { produces: new Set(), receives: new Set() };

    for (const row of filteredRows) {
      const pNorm = normalizeName(row.produceUnit);
      const rNorm = normalizeName(row.receiveUnit);

      const pMatch = findBestMatch(pNorm, Object.keys(produceRowMap));
      const rMatch = findBestMatch(rNorm, Object.keys(receiveColMap));

      if (!pMatch) { unmatched.produces.add(row.produceUnit); }
      if (!rMatch) { unmatched.receives.add(row.receiveUnit); }
      if (!pMatch || !rMatch) continue;

      const key = `${pMatch}|${rMatch}`;
      aggregateMap[key] = (aggregateMap[key] || 0) + row.netWeight;
    }

    // Log unmatched for debugging
    if (unmatched.produces.size > 0) {
      console.log('Unmatched produce units:', [...unmatched.produces]);
    }
    if (unmatched.receives.size > 0) {
      console.log('Unmatched receive units:', [...unmatched.receives]);
    }
    console.log(`Aggregated ${Object.keys(aggregateMap).length} combinations`);

    // ------------------------------------------------------
    // 5. Fill template values (exceljs preserves formatting!)
    // ------------------------------------------------------
    // Write data cells
    for (const [pNorm, pInfo] of Object.entries(produceRowMap)) {
      for (const rInfo of receiveColList) {
        const key = `${pNorm}|${rInfo.norm}`;
        const sum = aggregateMap[key];
        if (sum !== undefined) {
          ws.getRow(pInfo.row).getCell(rInfo.col).value = Math.round(sum * 100) / 100;
        }
      }

      // Row total (col 2 = B = 合计, col 1 = A = 产生单位 name — do NOT overwrite!)
      let rowTotal = 0;
      for (const rInfo of receiveColList) {
        const key = `${pNorm}|${rInfo.norm}`;
        if (aggregateMap[key]) rowTotal += aggregateMap[key];
      }
      if (rowTotal > 0) {
        ws.getRow(pInfo.row).getCell(2).value = Math.round(rowTotal * 100) / 100;
      }
    }

    // Column totals (row 18 = 合计)
    const totalRow = 18;
    for (const rInfo of receiveColList) {
      let colTotal = 0;
      for (const [pNorm] of Object.entries(produceRowMap)) {
        const key = `${pNorm}|${rInfo.norm}`;
        if (aggregateMap[key]) colTotal += aggregateMap[key];
      }
      if (colTotal > 0) {
        ws.getRow(totalRow).getCell(rInfo.col).value = Math.round(colTotal * 100) / 100;
      }
    }

    // Grand total (row 18, col 2 = B = 合计)
    let grandTotal = 0;
    for (const sum of Object.values(aggregateMap)) grandTotal += sum;
    if (grandTotal > 0) {
      ws.getRow(totalRow).getCell(2).value = Math.round(grandTotal * 100) / 100;
    }

    // ------------------------------------------------------
    // 6. Update title
    // ------------------------------------------------------
    let titleText;
    if (reportType === 'year') {
      titleText = `${year}年污水处理厂污泥处理情况`;
    } else if (reportType === 'month') {
      titleText = `${year}年${month}月污水处理厂污泥处理情况`;
    } else {
      titleText = `${year}年${month}月${day}日污水处理厂污泥处理情况`;
    }
    ws.getRow(1).getCell(1).value = titleText;

    // ------------------------------------------------------
    // 7. Save output (formatting preserved!)
    // ------------------------------------------------------
    const outputDir = 'outputs';
    if (!fs.existsSync(outputDir)) fs.mkdirSync(outputDir);

    const reportLabel = reportType === 'year' ? `${year}年`
      : reportType === 'month' ? `${year}年${month}月`
      : `${year}年${month}月${day}日`;

    const outputFileName = `污泥报表_${reportLabel}.xlsx`;
    const outputPath = path.join(outputDir, outputFileName);

    await wbB.xlsx.writeFile(outputPath);

    console.log(`Output: ${outputPath}`);
    console.log(`Grand total: ${Math.round(grandTotal * 100) / 100} 吨`);

    res.json({
      success: true,
      outputFile: outputFileName,
      outputPath,
      stats: {
        totalSourceRows: sourceRows.length,
        filteredRows: filteredRows.length,
        combinationsFound: Object.keys(aggregateMap).length,
        totalNetWeight: Math.round(grandTotal * 100) / 100
      }
    });

  } catch (e) {
    console.error(e);
    res.json({ success: false, error: e.message + '\n' + e.stack });
  }
});

// ============================================================
// API: Download & list outputs
// ============================================================
app.get('/download/:filename', (req, res) => {
  const filePath = path.join('outputs', req.params.filename);
  if (fs.existsSync(filePath)) {
    res.download(filePath);
  } else {
    res.status(404).send('文件不存在');
  }
});

app.get('/outputs', (req, res) => {
  const dir = 'outputs';
  if (!fs.existsSync(dir)) return res.json([]);
  const files = fs.readdirSync(dir).filter(f => f.endsWith('.xlsx')).map(f => ({
    name: f,
    path: path.join(dir, f),
    time: fs.statSync(path.join(dir, f)).mtime
  }));
  res.json(files);
});

// ============================================================
// Helper Functions
// ============================================================

function parseDateTime(raw) {
  if (!raw) return null;
  const match = String(raw).match(/(\d{4})[-/](\d{1,2})[-/](\d{1,2})\s+(\d{1,2}):(\d{2}):(\d{2})/);
  if (match) {
    return {
      year: parseInt(match[1]), month: parseInt(match[2]), day: parseInt(match[3]),
      hour: parseInt(match[4]), minute: parseInt(match[5]), second: parseInt(match[6])
    };
  }
  const dateMatch = String(raw).match(/(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (dateMatch) {
    return { year: parseInt(dateMatch[1]), month: parseInt(dateMatch[2]), day: parseInt(dateMatch[3]),
      hour: 0, minute: 0, second: 0 };
  }
  const num = parseFloat(raw);
  if (!isNaN(num) && num > 30000 && num < 100000) {
    const dt = new Date((num - 25569) * 86400 * 1000);
    return { year: dt.getFullYear(), month: dt.getMonth() + 1, day: dt.getDate(),
      hour: dt.getHours(), minute: dt.getMinutes(), second: dt.getSeconds() };
  }
  return null;
}

function normalizeName(name) {
  return name
    .replace(/[\s\t]+/g, '')
    .replace(/[（(].*?[)）]/g, '')
    .trim();
}

// Strip company suffixes for fuzzy matching comparison
function stripCompanySuffixes(name) {
  return name
    .replace(/有限责任公司$/, '')
    .replace(/股份有限公司$/, '')
    .replace(/有限公司$/, '');
}

function findBestMatch(target, candidates) {
  // 1. Exact match
  if (candidates.includes(target)) return target;

  // 2. Substring match: one fully contains the other
  for (const c of candidates) {
    if (c.includes(target) || target.includes(c)) return c;
  }

  // 3. Fuzzy match: strip company suffixes, then compare
  //    Must have common substring ≥ 6 chars AND ≥ 65% of shorter name
  const targetCore = stripCompanySuffixes(target);
  let bestMatch = null;
  let bestLen = 0;
  const minLen = Math.min(6, targetCore.length);

  for (const c of candidates) {
    const cCore = stripCompanySuffixes(c);
    const commonLen = longestCommonSubstring(targetCore, cCore);
    const shorterLen = Math.min(targetCore.length, cCore.length);
    const ratio = commonLen / shorterLen;

    if (commonLen > bestLen && commonLen >= minLen && ratio >= 0.65) {
      bestLen = commonLen;
      bestMatch = c;
    }
  }

  return bestMatch;
}

function longestCommonSubstring(a, b) {
  const m = a.length, n = b.length;
  let maxLen = 0;
  const dp = Array(m + 1).fill(null).map(() => Array(n + 1).fill(0));
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      if (a[i - 1] === b[j - 1]) {
        dp[i][j] = dp[i - 1][j - 1] + 1;
        maxLen = Math.max(maxLen, dp[i][j]);
      }
    }
  }
  return maxLen;
}

// ============================================================
// Start server
// ============================================================
app.listen(PORT, () => {
  console.log(`污泥报表生成工具已启动: http://localhost:${PORT}`);
  const { exec } = require('child_process');
  exec(`start http://localhost:${PORT}`, (err) => {
    if (err) console.log('请手动打开浏览器访问上述地址');
  });
});
