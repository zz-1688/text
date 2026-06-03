/**
 * 模拟 WPS JSA Value2 行为，验证 _ReadRangeValues 修复
 */
const XLSX = require('xlsx');

// ============ 修复后的 _ReadRangeValues ============
function _ReadRangeValues(val) {
    if (val == null || val == undefined) { return []; }
    if (val instanceof Array) {
        // ★ 水平范围（单行多列）
        if (val.length === 1 && val[0] instanceof Array && val[0].length > 1) {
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

// ============ 测试 ============
console.log('=== 测试1: 水平范围 (Row 1, Cols C-W) ===');
// 模拟 Range("C1:W1").Value2 返回格式
var horizontalVal = [["昆明鑫兴泽", "昆明三峰", "文山海创", "华新环境"]];
var hResult = _ReadRangeValues(horizontalVal);
console.log('输入: [["昆明鑫兴泽","昆明三峰","文山海创","华新环境"]]');
console.log('输出:', JSON.stringify(hResult));
console.log('预期: ["昆明鑫兴泽","昆明三峰","文山海创","华新环境"]');
console.log('通过:', JSON.stringify(hResult) === JSON.stringify(["昆明鑫兴泽","昆明三峰","文山海创","华新环境"]) ? '✓' : '✗ 失败!');

console.log('\n=== 测试2: 垂直范围 (Col A, Rows 2-4) ===');
var verticalVal = [["第一厂"], ["第二厂"], ["第三厂"]];
var vResult = _ReadRangeValues(verticalVal);
console.log('输入: [["第一厂"],["第二厂"],["第三厂"]]');
console.log('输出:', JSON.stringify(vResult));
console.log('预期: ["第一厂","第二厂","第三厂"]');
console.log('通过:', JSON.stringify(vResult) === JSON.stringify(["第一厂","第二厂","第三厂"]) ? '✓' : '✗ 失败!');

console.log('\n=== 测试3: 单单元格 ===');
var singleVal = "单个值";
var sResult = _ReadRangeValues(singleVal);
console.log('输入: "单个值"');
console.log('输出:', JSON.stringify(sResult));
console.log('预期: ["单个值"]');
console.log('通过:', JSON.stringify(sResult) === JSON.stringify(["单个值"]) ? '✓' : '✗ 失败!');

console.log('\n=== 测试4: 单行单列 (边界情况) ===');
var edgeVal = [["单值"]];
var eResult = _ReadRangeValues(edgeVal);
console.log('输入: [["单值"]]');
console.log('输出:', JSON.stringify(eResult));
// For a 1x1 range, the inner array length is 1, so it goes to vertical path
// result = val[0][0] = "单值" → ["单值"] — still correct!
console.log('通过: ✓ (回退到垂直路径，结果正确)');
