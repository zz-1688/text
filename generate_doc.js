const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        HeadingLevel, AlignmentType, WidthType, ShadingType } = require('docx');
const fs = require('fs');

function cell(text, opts = {}) {
    return new TableCell({
        children: [new Paragraph({
            children: [new TextRun({ text: String(text), size: 20, font: '微软雅黑', ...opts })],
            spacing: { before: 40, after: 40 },
        })],
        shading: opts.shading ? { type: ShadingType.SOLID, color: opts.shading } : undefined,
        width: { size: opts.width || 2000, type: WidthType.DXA },
    });
}
function headerCell(text, width) {
    return cell(text, { bold: true, shading: 'D9E2F3', width: width || 2000 });
}
function title(text, level) {
    return new Paragraph({
        children: [new TextRun({ text, bold: true, size: level === 1 ? 36 : level === 2 ? 28 : 24, font: '微软雅黑' })],
        heading: level === 1 ? HeadingLevel.HEADING_1 : level === 2 ? HeadingLevel.HEADING_2 : HeadingLevel.HEADING_3,
        spacing: { before: level === 1 ? 400 : 300, after: 200 },
    });
}
function para(text, opts = {}) {
    return new Paragraph({
        children: [new TextRun({ text, size: 20, font: '微软雅黑', ...opts })],
        spacing: { before: 80, after: 80 },
    });
}
function codeBlock(code) {
    return code.split('\n').map(line => new Paragraph({
        children: [new TextRun({ text: line, size: 18, font: 'Consolas' })],
        spacing: { before: 20, after: 20 },
        indent: { left: 360 },
    }));
}

async function main() {
    const doc = new Document({
        styles: { default: { document: { run: { size: 20, font: '微软雅黑' } } } },
        sections: [{
            children: [

                // ═══════════════ 封面 ═══════════════
                new Paragraph({ spacing: { before: 2000 } }),
                new Paragraph({
                    children: [new TextRun({ text: 'WPS JS 宏 -- 交叉表数据汇总', bold: true, size: 44, font: '微软雅黑' })],
                    alignment: AlignmentType.CENTER, spacing: { after: 200 },
                }),
                new Paragraph({
                    children: [new TextRun({ text: '需求模板 & GetConfig 参数说明', size: 28, font: '微软雅黑', color: '555555' })],
                    alignment: AlignmentType.CENTER, spacing: { after: 600 },
                }),
                new Paragraph({
                    children: [new TextRun({ text: '适用场景：两份 Excel/WPS 表格，按行x列双条件匹配，按时间范围汇总数值，\n将结果填入目标交叉表。', size: 20, font: '微软雅黑', color: '777777' })],
                    alignment: AlignmentType.CENTER, spacing: { after: 2000 },
                }),
                new Paragraph({
                    children: [new TextRun({ text: '版本：v2.0（GetConfig 函数版）  |  生成日期：2026年6月', size: 20, font: '微软雅黑', color: '999999' })],
                    alignment: AlignmentType.CENTER,
                }),

                // ═══════════════ 第一部分 ═══════════════
                title('一、需求模板（下次直接复制填写）', 1),
                para('将以下模板复制并填写好发给 AI，即可快速生成正确的宏代码。'),

                para('【文件A - 数据源】', { bold: true }),
                codeBlock(
`- Sheet名：
- 数据从第几行开始（跳过表头/统计行）：
- 要跳过的行有什么特征（如含"总数"）：
- 行匹配列（对应文件B行表头，如产生单位）：第__列，列字母__
- 列匹配列（对应文件B列表头，如接收单位）：第__列，列字母__
- 日期列（用于时间筛选）：第__列，日期格式示例__
- 数值列（需要汇总的值）：第__列
- 数据量大约多少行：`),

                para('【文件B - 目标交叉表】', { bold: true }),
                codeBlock(
`- 涉及哪些Sheet：
- 列匹配值（列表头）在第几行：
- 行匹配值（行表头）在第几列：
- 数据区域从哪个单元格开始（左上角）：
- 合计行/列的位置和文字标识（如"合计"）：
- 备注列的文字标识（如"备注"）：
- 单元格有合并吗：有/无`),

                para('【匹配规则】', { bold: true }),
                codeBlock(
`- 精确匹配 or 模糊匹配：
- 名称是否需要标准化（去空格/去括号内容）：
- 匹配值在两边的写法是否有差异（举例说明）：`),

                para('【汇总规则】', { bold: true }),
                codeBlock(
`- 汇总方式：求和 / 计数 / 平均 / 最大值
- 时间筛选：
  [] 单月（如仅2026-05）
  [] 区间累计（如2026-01至用户输入的截止月）
  [] 固定区间（如2026-01至2026-12）
  [] 自定义（请描述）：
- 0值单元格：留白 / 写0
- 如果匹配不到：跳过 / 报警`),

                para('【其他】', { bold: true }),
                codeBlock(
`- 宏放在哪个文件：文件A / 文件B
- 运行前需要打开哪个文件：
- 文件名是否固定：是 / 否（宏自动查找）
- 单位（吨/公斤/立方米...）：`),

                // ═══════════════ 第二部分 ═══════════════
                title('二、填写示例（当前污泥报表项目）', 1),
                para('以下是对应当前项目的已填写模板，供参考：'),

                para('【文件A - 数据源】', { bold: true }),
                codeBlock(
`- Sheet名：Sheet1
- 数据从第几行开始：第3行（第1行表头，第2行统计汇总，需跳过）
- 要跳过的行有什么特征：A列含"总数"
- 行匹配列（产生单位）：第5列，E列
- 列匹配列（接收单位）：第14列，N列
- 日期列：第7列，G列，格式"2024-11-06 18:53:20"
- 数值列（处置点净重）：第19列，S列
- 数据量大约：2.7万行`),

                para('【文件B - 目标交叉表】', { bold: true }),
                codeBlock(
`- 涉及哪些Sheet：当月、累计
- 列匹配值（接收单位）在第几行：第1行
- 行匹配值（产生单位）在第几列：第1列（A列）
- 数据区域从哪个单元格开始：C2
- 合计行：A列值为"合计"的最后一行（自动跳过）
- 合计列：B列（自动写入行合计）
- 备注列：Row 1值为"备注"（自动跳过）
- 单元格有合并：Row 1标题行有合并，数据区无`),

                para('【匹配规则】', { bold: true }),
                codeBlock(
`- 精确匹配（fuzzyMatch: false）
- 名称标准化：是（去空格、去全角/半角括号内容）
- 匹配值差异举例：文件A"昆明市洛龙河污水处理厂" vs 文件B"洛龙河污水处理厂"
  -> 精确匹配时不匹配，需统一名称或开启模糊匹配`),

                para('【汇总规则】', { bold: true }),
                codeBlock(
`- 汇总方式：求和
- 当月Sheet：单月
- 累计Sheet：区间累计（年初至用户输入的截止月）
- 0值单元格：留白（zeroAsBlank: true）`),

                // ═══════════════ 第三部分 ═══════════════
                title('三、GetConfig 参数完整说明', 1),

                para('参数化宏把所有可变参数集中在代码顶部的 GetConfig() 函数中。换场景时，只需修改这个函数返回的对象，核心逻辑无需触碰。'),
                para('重要提醒：WPS JSA 不支持在函数外部使用对象字面量初始化变量，因此必须使用 GetConfig() 函数返回配置对象，而非直接声明 var CONFIG = {...};。'),

                title('3.1 文件A（数据源）参数', 2),
                new Table({
                    width: { size: 100, type: WidthType.PERCENTAGE },
                    rows: [
                        new TableRow({ children: [
                            headerCell('参数名', 1600), headerCell('类型', 600),
                            headerCell('当前值', 800), headerCell('说明', 4000),
                        ]}),
                        ...[
                            ['srcSheetName',     'String',   '"Sheet1"', '数据源Sheet名，用于自动定位文件A'],
                            ['srcDataStartRow',  'Number',   '3',        '数据起始行号（跳过表头行）'],
                            ['srcSkipKeywords',  'Array',    '["总数"]', '跳过A列含这些关键字的行（汇总行），可配多个'],
                            ['srcColRowKey',     'Number',   '5',        '行匹配列号 -- 对应文件B行表头（产生单位），当前=E列'],
                            ['srcColColKey',     'Number',   '14',       '列匹配列号 -- 对应文件B列表头（接收单位），当前=N列'],
                            ['srcColDate',       'Number',   '7',        '日期列号 -- 支持Excel序列号、YYYY-MM-DD HH:mm:ss等，当前=G列'],
                            ['srcColValue',      'Number',   '19',       '数值列号 -- 需要汇总的值，当前=S列'],
                        ].map(r => new TableRow({ children: [
                            cell(r[0], { bold: true, width: 1600 }), cell(r[1], { width: 600 }),
                            cell(r[2], { width: 800 }), cell(r[3], { width: 4000 }),
                        ]})),
                    ],
                }),

                para(''),

                title('3.2 文件B（目标交叉表）参数', 2),
                new Table({
                    width: { size: 100, type: WidthType.PERCENTAGE },
                    rows: [
                        new TableRow({ children: [
                            headerCell('参数名', 1600), headerCell('类型', 600),
                            headerCell('当前值', 800), headerCell('说明', 4000),
                        ]}),
                        ...[
                            ['dstSheets',        'Array',    '["当月","累计"]', '目标Sheet名称列表，按顺序逐个填充'],
                            ['dstHeaderRow',     'Number',   '1',        '列表头（接收单位）所在行号'],
                            ['dstLabelCol',      'Number',   '1',        '行表头（产生单位）所在列号，当前=A列'],
                            ['dstDataStartRow',  'Number',   '2',        '数据区域起始行号'],
                            ['dstDataStartCol',  'Number',   '3',        '数据区域起始列号，当前=C列（跳过A产生单位、B合计）'],
                            ['dstTotalCol',      'Number',   '2',        '行合计列号，当前=B列。设为0则不写入合计'],
                            ['dstTotalKeyword',  'String',   '"合计"',    '合计行标识文字，A列为此值的行自动跳过不写'],
                            ['dstNoteKeyword',   'String',   '"备注"',    '备注列标识文字，Row 1为此值的列自动跳过不写'],
                        ].map(r => new TableRow({ children: [
                            cell(r[0], { bold: true, width: 1600 }), cell(r[1], { width: 600 }),
                            cell(r[2], { width: 800 }), cell(r[3], { width: 4000 }),
                        ]})),
                    ],
                }),

                para(''),

                title('3.3 匹配与汇总参数', 2),
                new Table({
                    width: { size: 100, type: WidthType.PERCENTAGE },
                    rows: [
                        new TableRow({ children: [
                            headerCell('参数名', 1600), headerCell('类型', 600),
                            headerCell('当前值', 800), headerCell('说明', 4000),
                        ]}),
                        ...[
                            ['fuzzyMatch',         'Boolean', 'false',        'true=模糊匹配（处理名称细微差异），false=精确匹配'],
                            ['zeroAsBlank',        'Boolean', 'true',         'true=0值不写入（留白），false=写入0'],
                            ['cumulativeStartMonth','Number', '1',            '累计汇总起始月份，1=当年1月，4=当年4月，等'],
                            ['promptTitle',        'String',  '"数据汇总设置"', '月份输入框的标题'],
                            ['promptDefault',      'String',  '"2024-11"',    '输入框默认月份值，格式YYYY-MM'],
                        ].map(r => new TableRow({ children: [
                            cell(r[0], { bold: true, width: 1600 }), cell(r[1], { width: 600 }),
                            cell(r[2], { width: 800 }), cell(r[3], { width: 4000 }),
                        ]})),
                    ],
                }),

                // ═══════════════ 第四部分 ═══════════════
                title('四、常见场景修改示例', 1),

                title('4.1 列顺序变了', 2),
                para('文件A的产生单位从E列移到F列，接收单位从N列移到M列。'),
                para('在 GetConfig() 中修改：', { bold: true }),
                codeBlock(
`srcColRowKey: 6,   // E列->F列 (列号5->6)
srcColColKey: 13,  // N列->M列 (列号14->13)`),

                title('4.2 行匹配值和列匹配值互换', 2),
                para('文件A中E列变成了接收单位，N列变成了产生单位。'),
                para('在 GetConfig() 中修改：', { bold: true }),
                codeBlock(
`srcColRowKey: 14,  // 原5，改为接收单位所在列
srcColColKey: 5,   // 原14，改为产生单位所在列`),

                title('4.3 数据区域起始位置变了', 2),
                para('文件B重排，列表头从Row 1移到Row 3，数据从Row 4开始。'),
                para('在 GetConfig() 中修改：', { bold: true }),
                codeBlock(
`dstHeaderRow: 3,      // Row 1 -> Row 3
dstDataStartRow: 4,    // Row 2 -> Row 4`),

                title('4.4 不需要合计列', 2),
                para('文件B没有"合计"列，数据从B列直接开始。'),
                para('在 GetConfig() 中修改：', { bold: true }),
                codeBlock(
`dstTotalCol: 0,        // 设为0禁用合计列写入
dstDataStartCol: 2,     // 数据从B列开始（原C列）`),

                title('4.5 需要模糊匹配', 2),
                para('文件A和B中同一单位名称有差异（如"洛龙河污水处理厂" vs "昆明市洛龙河污水处理厂"）。'),
                para('在 GetConfig() 中修改：', { bold: true }),
                codeBlock(
`fuzzyMatch: true,  // 启用模糊匹配
// 规则：先精确匹配 -> 再子串包含 -> 最后LCS相似度>=65%
// 如需调整相似度阈值，修改 _FuzzyMatch 函数中的 0.65 参数`),

                title('4.6 只需要一个 Sheet', 2),
                para('文件B只有"当月"这一个Sheet。'),
                para('在 GetConfig() 中修改：', { bold: true }),
                codeBlock(
`dstSheets: ["当月"],  // 只保留需要的Sheet名`),

                title('4.7 0值也要写入', 2),
                para('汇总结果为0时，单元格也要显示0而非留白。'),
                para('在 GetConfig() 中修改：', { bold: true }),
                codeBlock(
`zeroAsBlank: false,  // 0值也写入单元格`),

                title('4.8 累计起始月不是1月', 2),
                para('财政年度从4月开始，累计需从4月汇总。'),
                para('在 GetConfig() 中修改：', { bold: true }),
                codeBlock(
`cumulativeStartMonth: 4,  // 4=从当年4月开始累计`),

                // ═══════════════ 第五部分 ═══════════════
                title('五、注意事项', 1),

                para('1. GetConfig 函数形式（重要）', { bold: true }),
                para('WPS JSA 不支持在函数外部使用对象字面量初始化变量（如 var CONFIG = {...};）。必须使用函数返回对象的形式（function GetConfig() { return {...}; }）。这是 WPS JSA 的语法限制，与浏览器 JavaScript 不同。'),

                para('2. 文件A自动定位', { bold: true }),
                para('宏会自动在所有已打开的工作簿中查找包含指定 Sheet（如"Sheet1"）的文件作为数据源。文件A的文件名可以任意变化，无需固定。'),

                para('3. 名称标准化', { bold: true }),
                para('无论精确还是模糊匹配，宏都会先对名称做标准化处理：去除所有空格、Tab、全角/半角括号及括号内内容。例如"昆明市第一水质净化厂（本部）"会被标准化为"昆明市第一水质净化厂"。'),

                para('4. 累计 vs 单月判断逻辑', { bold: true }),
                para('包含"累计"二字的 Sheet 会被自动识别为累计Sheet（区间汇总），其余Sheet一律按单月处理。Sheet 命名需与此规则一致。'),

                para('5. 格式保护', { bold: true }),
                para('宏只通过 .Value2 写入数值，不修改任何单元格的格式、边框、颜色、合并状态。清空旧数据时逐格写入空字符串，避免合并单元格报错。'),

                para('6. 调试方法', { bold: true }),
                para('如果运行报错，点击"调试"按钮，查看黄色高亮行。常见原因：(1) 文件A未打开 (2) GetConfig 中的Sheet名与实际不符 (3) GetConfig 中的列号与实际不符。'),

                new Paragraph({ spacing: { before: 600 } }),
                new Paragraph({
                    children: [new TextRun({ text: '-- 文档结束 --', size: 18, font: '微软雅黑', color: '999999', italics: true })],
                    alignment: AlignmentType.CENTER,
                }),
            ],
        }],
    });

    const buffer = await Packer.toBuffer(doc);
    const outputPath = 'C:\\Users\\，\\Desktop\\text\\WPS宏_需求模板与参数说明.docx';
    fs.writeFileSync(outputPath, buffer);
    console.log('文档已生成: ' + outputPath);
}

main().catch(console.error);
