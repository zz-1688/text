/**
 * ============================================================
 * 通用交叉表汇总宏（参数化版本）
 * ============================================================
 * 使用前提：
 *   1. 本宏写在目标表文件（文件B）中
 *   2. 运行前，数据源文件（文件A）必须已打开
 *   3. 文件A包含配置中指定的 Sheet
 *   4. 文件B包含配置中指定的目标 Sheet
 *
 * * 换场景时只需修改下面 CONFIG 配置区，核心逻辑无需改动 *
 * ============================================================
 */

// ------------------------------------------------------------
// -              配  置  区  （只改这里）                      -
// ------------------------------------------------------------

// ★ 换场景时只需修改此函数返回的对象，核心逻辑无需改动 ★
function GetConfig() {
    return {
        // -- 文件A（数据源）----------------------------
        srcSheetName:     "Sheet1",
        srcDataStartRow:  3,
        srcSkipKeywords:  ["总数"],

        srcColRowKey:     5,    // E列 = 产生单位
        srcColColKey:     14,   // N列 = 接收单位
        srcColDate:       7,    // G列 = 启运时间
        srcColValue:      19,   // S列 = 处置点净重

        // -- 文件B（目标交叉表）-----------------------
        dstSheets:        ["当月", "累计"],
        dstHeaderRow:     1,
        dstLabelCol:      1,
        dstDataStartRow:  2,
        dstDataStartCol:  3,
        dstTotalCol:      2,
        dstTotalKeyword:  "合计",
        dstNoteKeyword:   "备注",

        // -- 匹配规则 --------------------------------
        fuzzyMatch:       false,
        zeroAsBlank:      true,

        // -- 汇总规则 --------------------------------
        cumulativeStartMonth: 1,
        promptTitle:      "数据汇总设置",
        promptDefault:    "2024-11"
    };
}

// ------------------------------------------------------------
// -              主  函  数  （无需改动）                     -
// ------------------------------------------------------------

function AggregateWeights() {
    try {
        Application.ScreenUpdating = false;
        var cfg = GetConfig();  // 获取配置

        // ==================== 1. 获取用户输入 ====================
        var inputEndMonth = InputBox(
            "请输入累计截止月份（格式：YYYY-MM）\n\n" +
            "* 当月Sheet -> 汇总该月份数据\n" +
            "* 累计Sheet -> 汇总当年 " + cfg.cumulativeStartMonth + " 月至该月份数据\n\n" +
            "示例：" + cfg.promptDefault,
            cfg.promptTitle,
            cfg.promptDefault
        );

        if (inputEndMonth == "" || inputEndMonth == null || typeof(inputEndMonth) == "boolean") {
            MsgBox("操作已取消。", 0, "提示");
            return;
        }

        var endYear, endMonthNum;
        try {
            var parts = inputEndMonth.split("-");
            endYear = parseInt(parts[0]);
            endMonthNum = parseInt(parts[1]);
            if (isNaN(endYear) || isNaN(endMonthNum) ||
                endMonthNum < 1 || endMonthNum > 12 ||
                endYear < 2000 || endYear > 2100) {
                throw new Error();
            }
        } catch (ex) {
            MsgBox("日期格式不正确！\n请输入 YYYY-MM 格式（如 2024-11）", 16, "格式错误");
            return;
        }

        var endMonthStr   = _FmtYM(endYear, endMonthNum);
        var startMonthStr = _FmtYM(endYear, cfg.cumulativeStartMonth);

        // ==================== 2. 定位文件A ====================
        var wbA = _FindSourceWorkbook(cfg.srcSheetName);
        var wbB = ThisWorkbook;

        if (wbA == null) {
            MsgBox(
                "未找到数据源文件！\n\n" +
                "请确保：\n" +
                "  1. 包含 [" + cfg.srcSheetName + "] 的数据文件已打开\n" +
                "  2. 该文件不是当前宏所在文件",
                48, "未找到数据源"
            );
            return;
        }

        var confirmMsg =
            "---- 汇总确认 ----\n" +
            "数据源：" + wbA.Name + "\n" +
            "目标表：" + wbB.Name + "\n" +
            "当月月份：" + endMonthStr + "\n" +
            "累计区间：" + startMonthStr + " 至 " + endMonthStr + "\n\n" +
            "确认开始汇总？";

        if (MsgBox(confirmMsg, 1 + 32, "确认") != 1) return;

        // ==================== 3. 读取文件A -> 构建字典 ====================
        var dict = _LoadSourceData(wbA, cfg);

        if (dict == null || Object.keys(dict).length == 0) {
            MsgBox("数据源中未找到有效数据行！", 48, "无数据");
            return;
        }

        var dataCount = dict._count;
        var skippedRows = dict._skipped;
        delete dict._count;
        delete dict._skipped;

        // ==================== 4. 填充各目标Sheet ====================
        var results = {};
        for (var si = 0; si < cfg.dstSheets.length; si++) {
            var sheetName = cfg.dstSheets[si];
            // 判断：如果Sheet名不含"累计"则为单月，否则为区间累计
            var isCumulative = (sheetName.indexOf("累计") >= 0);
            var sYear = endYear, sMonth = isCumulative ? cfg.cumulativeStartMonth : endMonthNum;

            results[sheetName] = _FillSheet(
                wbB.Worksheets(sheetName),
                dict,
                sYear, sMonth, endYear, endMonthNum,
                sheetName,
                cfg
            );
        }

        // ==================== 5. 完成提示 ====================
        var msg = "数据汇总完成！\n\n" +
            "--------------------\n" +
            "  截止月份：" + endMonthStr + "\n" +
            "  累计区间：" + startMonthStr + " 至 " + endMonthStr + "\n" +
            "  有效数据：" + dataCount + " 行\n" +
            "  汇总条目：" + Object.keys(dict).length + "\n" +
            "  跳过异常：" + skippedRows + "\n" +
            "--------------------\n";

        for (var si = 0; si < cfg.dstSheets.length; si++) {
            var sn = cfg.dstSheets[si];
            msg += "  [" + sn + "] 填充 " + results[sn].filled + " 格 / 合计 " + results[sn].total.toFixed(2) + "\n";
        }
        msg += "--------------------";

        MsgBox(msg, 0, "汇总完成");

    } catch (e) {
        MsgBox(
            "宏运行出错！\n\n" +
            "错误信息：" + e.message + "\n\n" +
            "请检查 CONFIG 配置是否与实际文件结构一致。",
            16, "运行错误"
        );
    } finally {
        Application.ScreenUpdating = true;
    }
}

// ------------------------------------------------------------
// -              核  心  函  数  （无需改动）                  -
// ------------------------------------------------------------

/**
 * 自动定位数据源工作簿（排除当前宏文件，查找含指定Sheet的第一个工作簿）
 */
function _FindSourceWorkbook(sheetName) {
    var wbB = ThisWorkbook;
    for (var i = 1; i <= Application.Workbooks.Count; i++) {
        var wb = Application.Workbooks.Item(i);
        if (wb.Name == wbB.Name) continue;
        for (var s = 1; s <= wb.Worksheets.Count; s++) {
            if (wb.Worksheets.Item(s).Name == sheetName) return wb;
        }
    }
    return null;
}

/**
 * 读取文件A，构建汇总字典
 * key = "行键norm|列键norm|YYYY-MM" -> 累计值
 */
function _LoadSourceData(wbA, cfg) {
    var wsA = wbA.Worksheets(cfg.srcSheetName);
    var lastRowA = wsA.Cells(wsA.Rows.Count, cfg.srcColRowKey).End(-4162).Row;

    if (lastRowA < cfg.srcDataStartRow) return null;

    // 批量读取四列
    var colLetter = function(num) {
        return String.fromCharCode(64 + num);  // 1->A, 2->B, ...
    };

    var arrRowKey = _ReadColumn(wsA, cfg.srcColRowKey, cfg.srcDataStartRow, lastRowA);
    var arrDate   = _ReadColumn(wsA, cfg.srcColDate,   cfg.srcDataStartRow, lastRowA);
    var arrColKey = _ReadColumn(wsA, cfg.srcColColKey, cfg.srcDataStartRow, lastRowA);
    var arrValue  = _ReadColumn(wsA, cfg.srcColValue,  cfg.srcDataStartRow, lastRowA);

    var dict = {};
    var dataCount = 0, skippedRows = 0;
    var total = arrRowKey.length;

    for (var r = 0; r < total; r++) {
        try {
            var rowKey = arrRowKey[r];
            var rawDate = arrDate[r];
            var colKey = arrColKey[r];
            var value  = arrValue[r];

            if (_IsEmpty(rowKey) || _IsEmpty(colKey) || _IsEmpty(value)) {
                skippedRows++; continue;
            }

            // 跳过含关键字的汇总行
            var rowStr = String(rowKey).trim();
            var skipIt = false;
            for (var k = 0; k < cfg.srcSkipKeywords.length; k++) {
                if (rowStr.indexOf(cfg.srcSkipKeywords[k]) >= 0) { skipIt = true; break; }
            }
            if (skipIt) { skippedRows++; continue; }

            var ym = _ParseYM(rawDate);
            if (ym == null) { skippedRows++; continue; }

            var v = Number(value);
            if (isNaN(v)) { skippedRows++; continue; }

            var key = _Norm(rowStr) + "|" + _Norm(String(colKey).trim()) + "|" + ym;
            dict[key] = (dict[key] == undefined) ? v : dict[key] + v;
            dataCount++;
        } catch (rowErr) {
            skippedRows++;
        }
    }

    dict._count = dataCount;
    dict._skipped = skippedRows;
    return dict;
}

/**
 * 填充单个目标Sheet
 */
function _FillSheet(ws, dict, startY, startM, endY, endM, label, cfg) {
    try {
        // -- 读取列表头（接收单位）--
        var lastCol = ws.Cells(cfg.dstHeaderRow, ws.Columns.Count).End(-4159).Column;
        if (lastCol < cfg.dstDataStartCol) return { filled: 0, total: 0 };

        var hdrRange = ws.Range(
            ws.Cells(cfg.dstHeaderRow, cfg.dstDataStartCol),
            ws.Cells(cfg.dstHeaderRow, lastCol)
        );
        var rawHeaders = _ReadRangeValues(hdrRange);

        var colKeyList = [];    // [{norm, original, col}]
        var colNormSet = {};
        for (var c = 0; c < rawHeaders.length; c++) {
            var name = String(rawHeaders[c] || "").trim();
            if (name == "" || name == cfg.dstNoteKeyword) continue;
            var norm = _Norm(name);
            if (colNormSet[norm] == undefined) {
                colNormSet[norm] = true;
                colKeyList.push({ norm: norm, original: name, col: c + cfg.dstDataStartCol });
            }
        }
        if (colKeyList.length == 0) return { filled: 0, total: 0 };

        // -- 读取行表头（产生单位）--
        var lastRow = ws.Cells(ws.Rows.Count, cfg.dstLabelCol).End(-4162).Row;
        var unitRange = ws.Range(
            ws.Cells(cfg.dstDataStartRow, cfg.dstLabelCol),
            ws.Cells(lastRow, cfg.dstLabelCol)
        );
        var rawUnits = _ReadRangeValues(unitRange);

        var rowKeyList = [];
        for (var r = 0; r < rawUnits.length; r++) {
            var name = String(rawUnits[r] || "").trim();
            if (name == "" || name == cfg.dstTotalKeyword) continue;
            rowKeyList.push({ norm: _Norm(name), original: name, row: r + cfg.dstDataStartRow });
        }
        if (rowKeyList.length == 0) return { filled: 0, total: 0 };

        // -- 构建匹配映射 --
        var aRowNorms = {}, aColNorms = {};
        var dictKeys = Object.keys(dict);
        for (var ki = 0; ki < dictKeys.length; ki++) {
            var parts = dictKeys[ki].split("|");
            aRowNorms[parts[0]] = true;
            aColNorms[parts[1]] = true;
        }

        var bRowNorms = rowKeyList.map(function(x) { return x.norm; });
        var rwXwalk = _BuildCrosswalk(Object.keys(aRowNorms), bRowNorms, cfg);

        var bColNorms = colKeyList.map(function(x) { return x.norm; });
        var clXwalk = _BuildCrosswalk(Object.keys(aColNorms), bColNorms, cfg);

        // -- 生成月份列表 --
        var months = [];
        var y = startY, m = startM;
        while (y < endY || (y == endY && m <= endM)) {
            months.push(y + "-" + (m < 10 ? "0" : "") + m);
            m++;
            if (m > 12) { m = 1; y++; }
        }

        // -- 清空旧数据 --
        try {
            for (var clr = 0; clr < rowKeyList.length; clr++) {
                var clrRow = rowKeyList[clr].row;
                // 清空合计列
                if (cfg.dstTotalCol > 0) {
                    ws.Cells(clrRow, cfg.dstTotalCol).Value2 = "";
                }
                // 清空数据列
                for (var clc = 0; clc < colKeyList.length; clc++) {
                    ws.Cells(clrRow, colKeyList[clc].col).Value2 = "";
                }
            }
        } catch (clearErr) { /* 清空失败不阻塞 */ }

        // -- 汇总并写入 --
        var grandTotal = 0, filledCount = 0;

        for (var pr = 0; pr < rowKeyList.length; pr++) {
            var pInfo = rowKeyList[pr];
            var aRN = _ReverseLookup(rwXwalk, pInfo.norm);
            if (aRN == null) continue;

            var rowTotal = 0;

            for (var rc = 0; rc < colKeyList.length; rc++) {
                var cInfo = colKeyList[rc];
                var aCN = _ReverseLookup(clXwalk, cInfo.norm);
                if (aCN == null) continue;

                var cellTotal = 0;
                for (var mi = 0; mi < months.length; mi++) {
                    var key = aRN + "|" + aCN + "|" + months[mi];
                    if (dict[key] != undefined) cellTotal += dict[key];
                }

                if (cfg.zeroAsBlank ? cellTotal > 0 : true) {
                    ws.Cells(pInfo.row, cInfo.col).Value2 = cellTotal;
                    rowTotal += cellTotal;
                    filledCount++;
                }
            }

            // 行合计
            if (cfg.dstTotalCol > 0 && rowTotal > 0) {
                ws.Cells(pInfo.row, cfg.dstTotalCol).Value2 = rowTotal;
            }
            grandTotal += rowTotal;
        }

        return { filled: filledCount, total: grandTotal };

    } catch (e) {
        throw new Error("填充[" + label + "]时出错：" + e.message);
    }
}

/**
 * 构建 A->B 匹配映射表
 */
function _BuildCrosswalk(aNorms, bNorms, cfg) {
    var xwalk = {};
    for (var i = 0; i < aNorms.length; i++) {
        var match = cfg.fuzzyMatch ? _FuzzyMatch(aNorms[i], bNorms) : _ExactMatch(aNorms[i], bNorms);
        if (match != null) xwalk[aNorms[i]] = match;
    }
    return xwalk;
}

/**
 * 从映射表中反查：已知B的norm，找对应的A的norm
 */
function _ReverseLookup(xwalk, bNorm) {
    var keys = Object.keys(xwalk);
    for (var i = 0; i < keys.length; i++) {
        if (xwalk[keys[i]] == bNorm) return keys[i];
    }
    return null;
}

// ------------------------------------------------------------
// -              匹  配  函  数  （无需改动）                  -
// ------------------------------------------------------------

function _ExactMatch(target, candidates) {
    for (var i = 0; i < candidates.length; i++) {
        if (candidates[i] == target) return candidates[i];
    }
    return null;
}

function _FuzzyMatch(target, candidates) {
    // 1. 精确匹配
    var m = _ExactMatch(target, candidates);
    if (m != null) return m;

    // 2. 子串包含
    for (var i = 0; i < candidates.length; i++) {
        if (candidates[i].indexOf(target) >= 0 || target.indexOf(candidates[i]) >= 0) {
            return candidates[i];
        }
    }

    // 3. LCS模糊匹配
    var tCore = _StripSuffix(target);
    var best = null, bestLen = 0;
    var minL = Math.min(6, tCore.length);

    for (var i = 0; i < candidates.length; i++) {
        var cCore = _StripSuffix(candidates[i]);
        var cl = _LCS(tCore, cCore);
        var sl = Math.min(tCore.length, cCore.length);
        if (cl > bestLen && cl >= minL && cl / sl >= 0.65) {
            bestLen = cl;
            best = candidates[i];
        }
    }
    return best;
}

function _StripSuffix(name) {
    return String(name).replace("有限责任公司", "").replace("股份有限公司", "").replace("有限公司", "");
}

function _LCS(a, b) {
    var maxL = 0;
    for (var i = 0; i < a.length; i++) {
        for (var j = 0; j < b.length; j++) {
            var k = 0;
            while (i + k < a.length && j + k < b.length && a[i + k] == b[j + k]) k++;
            if (k > maxL) maxL = k;
        }
    }
    return maxL;
}

// ------------------------------------------------------------
// -              工  具  函  数  （无需改动）                  -
// ------------------------------------------------------------

function _Norm(name) {
    return String(name).replace(/[\s\t]+/g, "").replace(/[（(].*?[)）]/g, "").trim();
}

function _ParseYM(raw) {
    try {
        if (raw == null || raw == "") return null;
        if (typeof raw == "number") {
            var d = new Date((raw - 25569) * 86400000);
            var y = d.getFullYear(), m = d.getMonth() + 1;
            if (y >= 2000 && y <= 2100 && m >= 1 && m <= 12)
                return y + "-" + (m < 10 ? "0" : "") + m;
            return null;
        }
        var s = String(raw).trim();
        var mc = s.match(/(\d{4})[-\/](\d{1,2})/);
        if (mc) {
            var y = parseInt(mc[1]), m = parseInt(mc[2]);
            if (y >= 2000 && y <= 2100 && m >= 1 && m <= 12)
                return y + "-" + (m < 10 ? "0" : "") + m;
        }
        var dt = new Date(s);
        if (!isNaN(dt.getTime())) {
            var y = dt.getFullYear(), m = dt.getMonth() + 1;
            if (y >= 2000 && y <= 2100 && m >= 1 && m <= 12)
                return y + "-" + (m < 10 ? "0" : "") + m;
        }
        return null;
    } catch (e) { return null; }
}

function _ReadColumn(ws, colNum, startRow, endRow) {
    if (endRow < startRow) return [];
    var rng = ws.Range(ws.Cells(startRow, colNum), ws.Cells(endRow, colNum));
    return _ReadRangeValues(rng);
}

function _ReadRangeValues(rng) {
    var val = rng.Value2;
    if (val == null || val == undefined) return [];

    if (val instanceof Array) {
        // 水平范围（单行多列）
        if (val.length == 1 && val[0] instanceof Array && val[0].length > 1) {
            return val[0];
        }
        // 垂直范围（多行单列）
        var result = [];
        for (var r = 0; r < val.length; r++) {
            if (val[r] instanceof Array) {
                result.push(val[r][0]);
            } else {
                result.push(val[r]);
            }
        }
        return result;
    }
    return [val];
}

function _IsEmpty(val) {
    if (val == null || val == undefined) return true;
    if (typeof val == "string" && val.trim() == "") return true;
    if (typeof val == "number" && isNaN(val)) return true;
    return false;
}

function _FmtYM(y, m) {
    return y + "-" + (m < 10 ? "0" : "") + m;
}
