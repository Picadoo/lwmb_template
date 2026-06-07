/* 中国水土保持科学 投稿 Word 模板生成器 (v4)
 * 修订: 脚注入首页页脚(钉底); 上标用真上标格式(避免方框); 去全角空格; 公式量符号斜体(按刊规);
 *       表格三线; 后处理删除 Word 内置多余样式。
 */
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, TabStopType, TabStopPosition, BorderStyle, WidthType, PageNumber,
  Math, MathRun,
} = require("docx");

const SZ = { c2: 44, c3: 32, c4: 28, sc4: 24, c5: 21, sc5: 18, c6: 15 };
const F = { hei: "黑体", song: "宋体", kai: "楷体", fang: "仿宋", tnr: "Times New Roman" };
const cn = (eastAsia) => ({ eastAsia, ascii: F.tnr, hAnsi: F.tnr });
const en = { ascii: F.tnr, hAnsi: F.tnr };
const SINGLE = { line: 240, lineRule: "auto" };
const ENLINE = { line: 300, lineRule: "auto" }; // 英文题录区行距(≈1.25倍≈15pt),匹配原版

// 命名样式（仅高频复用项）
const paragraphStyles = [
  { id: "BodyCN", name: "正文（五号宋体）", basedOn: "Normal", next: "BodyCN", quickFormat: true,
    run: { size: SZ.c5, font: cn(F.song) }, paragraph: { spacing: { after: 0, ...SINGLE }, indent: { firstLine: 420 }, alignment: AlignmentType.JUSTIFIED } },
  { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "BodyCN", quickFormat: true,
    run: { size: SZ.sc4, font: cn(F.hei) }, paragraph: { spacing: { before: 160, after: 80, ...SINGLE }, outlineLevel: 0 } },
  { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "BodyCN", quickFormat: true,
    run: { size: SZ.c5, font: cn(F.hei) }, paragraph: { spacing: { before: 100, after: 40, ...SINGLE }, outlineLevel: 1 } },
  { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "BodyCN", quickFormat: true,
    run: { size: SZ.c5, font: cn(F.fang) }, paragraph: { spacing: { before: 60, after: 20, ...SINGLE }, outlineLevel: 2 } },
  { id: "Caption", name: "图表题（小五宋体居中）", basedOn: "Normal", next: "BodyCN", quickFormat: true,
    run: { size: SZ.sc5, font: cn(F.song) }, paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 40, after: 40, ...SINGLE } } },
  { id: "TableText", name: "表格文字（六号宋体）", basedOn: "Normal", next: "TableText",
    run: { size: SZ.c6, font: cn(F.song) }, paragraph: { alignment: AlignmentType.CENTER, spacing: { after: 0, ...SINGLE } } },
  { id: "RefItem", name: "参考文献条目（小五宋体）", basedOn: "Normal", next: "RefItem", quickFormat: true,
    run: { size: SZ.sc5, font: { ascii: F.tnr, hAnsi: F.tnr, eastAsia: F.song } }, paragraph: { alignment: AlignmentType.JUSTIFIED, spacing: { after: 10, ...SINGLE }, indent: { left: 360, hanging: 360 } } },
];
const characterStyles = [
  { id: "QtySymbol", name: "量符号（斜体）", basedOn: "DefaultParagraphFont", run: { italic: true, font: en } },
  { id: "CaptionLabel", name: "图表序号（小五黑体）", basedOn: "DefaultParagraphFont", run: { font: cn(F.hei) } },
  { id: "Heading3Run", name: "三级标题题文同行（五号仿宋）", basedOn: "DefaultParagraphFont", run: { font: cn(F.fang), size: SZ.c5 } },
];
const styles = { default: { document: { run: { font: cn(F.song), size: SZ.c5 }, paragraph: { spacing: SINGLE } } }, paragraphStyles, characterStyles };

const RP = {
  titleCN: { size: SZ.c2, font: cn(F.hei) }, subCN: { size: SZ.c3, font: cn(F.song) }, authCN: { size: SZ.sc4, font: cn(F.kai) },
  affCN: { size: SZ.sc5, font: cn(F.song) }, absCN: { size: SZ.sc5, font: cn(F.song) },
  titleEN: { size: SZ.c4, bold: true, font: cn(F.hei) }, subEN: { size: SZ.sc4, font: en }, authEN: { size: SZ.c5, font: en },
  affEN: { size: SZ.c6, font: en }, absEN: { size: SZ.c5, font: en }, labEN: { size: SZ.c5, bold: true, font: en },
  note: { size: SZ.sc5, font: cn(F.song) }, noteB: { size: SZ.sc5, font: cn(F.hei) }, ack: { size: SZ.c5, font: cn(F.fang) },
  tnote: { size: SZ.c6, font: cn(F.song) }, ph: { color: "808080" },
};
const T = (text, p = {}) => new TextRun({ text, ...p });
const TS = (text, p = {}) => new TextRun({ text, superScript: true, ...p });
const Rs = (text, style) => new TextRun({ text, style });
const sym = (t) => new TextRun({ text: t, style: "QtySymbol" });
// 把字符串中的 Unicode 上标(⁻²¹³…)转成"真上标"run，避免字体缺字方框
const SUP = { "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4", "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9", "⁻": "-", "⁺": "+" };
function U(s, base = {}) {
  const out = []; let buf = ""; let i = 0;
  while (i < s.length) {
    if (SUP[s[i]] !== undefined) {
      if (buf) { out.push(new TextRun({ text: buf, ...base })); buf = ""; }
      let sup = ""; while (i < s.length && SUP[s[i]] !== undefined) { sup += SUP[s[i]]; i++; }
      out.push(new TextRun({ text: sup, superScript: true, ...base }));
    } else { buf += s[i]; i++; }
  }
  if (buf) out.push(new TextRun({ text: buf, ...base }));
  return out;
}
const DP = (para, def, parts) => new Paragraph({ spacing: SINGLE, ...para, children: (Array.isArray(parts) ? parts : [parts]).map((p) => (typeof p === "string" ? T(p, def) : p)) });
const P = (style, parts, extra = {}) => new Paragraph({ style, ...extra, children: (Array.isArray(parts) ? parts : [parts]).map((p) => (typeof p === "string" ? T(p) : p)) });
const CEN = { alignment: AlignmentType.CENTER };
const phT = (t) => T(t, RP.ph);
function authors(def, pairs, sep) { const ch = []; pairs.forEach((p, i) => { if (i) ch.push(T(sep, def)); ch.push(T(p[0], def)); if (p[1]) ch.push(TS(p[1], def)); }); return ch; }

// 页眉/页脚
const TAB = { tabStops: [{ type: TabStopType.CENTER, position: 4513 }, { type: TabStopType.RIGHT, position: TabStopPosition.MAX }] };
const dblRule = { bottom: { style: BorderStyle.DOUBLE, size: 6, color: "000000", space: 3 } };
const sglRule = { bottom: { style: BorderStyle.SINGLE, size: 6, color: "000000", space: 1 } };
const hp = RP.note;
const pn = () => new TextRun({ children: [PageNumber.CURRENT], size: SZ.sc5, font: en });
function makeHeaders(filled) {
  const vol = filled ? "第 18 卷 第 1 期" : "第   卷 第  期";
  const ym = filled ? "2020 年 2 月" : "      年   月";
  const volEN = filled ? "Vol. 18  No. 1" : "Vol.   No.  ";
  const ymEN = filled ? "Feb. 2020" : "      .   ";
  const jn = (sp) => T("中国水土保持科学", { ...hp, characterSpacing: sp });
  const first = new Header({ children: [
    new Paragraph({ ...TAB, spacing: SINGLE, children: [T(vol, hp), T("\t", hp), jn(100), T("\t", hp), T(volEN, hp)] }),
    new Paragraph({ ...TAB, spacing: SINGLE, border: dblRule, children: [T(ym, hp), T("\t", hp), T("Science of Soil and Water Conservation", hp), T("\t", hp), T(ymEN, hp)] }),
  ] });
  const odd = new Header({ children: [new Paragraph({ ...TAB, spacing: SINGLE, border: sglRule, children: [T(filled ? "第 1 期" : "第  期", hp), T("\t", hp), T(filled ? "夏冰等：地震效应下的土壤侵蚀空间分布特征及分析" : "〔作者〕等：〔文章标题〕", hp), T("\t", hp), pn()] })] });
  const even = new Header({ children: [new Paragraph({ ...TAB, spacing: SINGLE, border: sglRule, children: [pn(), T("\t", hp), jn(0), T("\t", hp), T(filled ? "2020 年" : "    年", hp)] })] });
  return { first, default: odd, even };
}

// 脚注分隔线 + 脚注块（放入首页页脚以钉在底部）
const noteSeparator = () => new Paragraph({ indent: { right: 6300 }, spacing: { before: 0, after: 30, line: 120, lineRule: "auto" }, border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "000000", space: 1 } }, children: [T("", { size: 2 })] });
function footnoteParas(filled) {
  const HANG = { left: 1080, hanging: 1080 };
  if (filled) return [
    new Paragraph({ spacing: { after: 20, ...SINGLE }, children: [T("收稿日期", RP.noteB), T(": 2019-04-11  ", RP.note), T("修回日期", RP.noteB), T(": 2019-11-04", RP.note)] }),
    new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 20, ...SINGLE }, indent: HANG, children: [T("项目名称", RP.noteB), T(": 国家自然科学基金优秀青年基金“西南山区强震诱发滑坡坝堰塞湖形成条件与环境效应研究”(41622206);国家自然科学基金国际(地区)合作与交流项目“汶川地震诱发地质灾害时空演化规律及风险评价研究”(41661134010)", RP.note)] }),
    new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 20, ...SINGLE }, indent: HANG, children: [T("第一作者简介", RP.noteB), T(": 夏冰(1993—),男,硕士研究生。主要研究方向: 3S 技术在土壤侵蚀评价中的应用研究。E-mail: 809131463@qq.com", RP.note)] }),
    new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 20, ...SINGLE }, indent: HANG, children: [T("†通信作者简介", RP.noteB), T(": 范宣梅(1981—),女,博士,研究员。主要研究方向: 遥感和地理信息系统在地质学科中的应用研究,地质灾害风险评价与防治研究。E-mail: 18202308@qq.com", RP.note)] }),
  ];
  return [
    new Paragraph({ spacing: { after: 20, ...SINGLE }, children: [T("收稿日期", RP.noteB), T(": 〔编辑部填写〕  ", RP.note), T("修回日期", RP.noteB), T(": 〔编辑部填写〕", RP.note)] }),
    new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 20, ...SINGLE }, indent: HANG, children: [T("项目名称", RP.noteB), T(": ", RP.note), phT("〔须含 项目来源+项目名称+项目编号 3 项;多个项目分号间隔〕")] }),
    new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 20, ...SINGLE }, indent: HANG, children: [T("第一作者简介", RP.noteB), T(": ", RP.note), phT("〔姓名(出生年—),性别,学历/学位,职称。主要研究方向: …。E-mail: …〕")] }),
    new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 20, ...SINGLE }, indent: HANG, children: [T("†通信作者简介", RP.noteB), T(": ", RP.note), phT("〔同上格式,信息须完整〕")] }),
  ];
}
const footers = (filled) => ({
  first: new Footer({ children: [noteSeparator(), ...footnoteParas(filled), new Paragraph({ ...CEN, spacing: { before: 40, ...SINGLE }, children: [pn()] })] }),
  default: new Footer({ children: [new Paragraph({ spacing: SINGLE, children: [] })] }),
  even: new Footer({ children: [new Paragraph({ spacing: SINGLE, children: [] })] }),
});
const sectionProps = (filled) => ({
  properties: { titlePage: true, page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, right: 1418, bottom: 1440, left: 1418, header: 720, footer: 720 }, pageNumbers: filled ? { start: 79 } : { start: 1 } } },
  headers: makeHeaders(filled), footers: footers(filled),
});

const dash = { style: BorderStyle.DASHED, size: 4, color: "999999" };
const figureBox = (label) => new Paragraph({ ...CEN, spacing: { before: 120, after: 60, ...SINGLE }, border: { top: dash, bottom: dash, left: dash, right: dash }, children: [T(label, { color: "999999" })] });

// 三线表
const tb = (size) => ({ style: BorderStyle.SINGLE, size, color: "000000" });
const noB = { style: BorderStyle.NONE, size: 0, color: "auto" };
const THICK = tb(12), THIN = tb(6);
// 三线直接画在单元格上(避免单元格"无边框"覆盖表格级顶/底线): 表头=上粗+下细; 末行=下粗
const headCellB = { top: THICK, bottom: THIN, left: noB, right: noB };
const dataCellB = (last) => ({ top: noB, bottom: last ? THICK : noB, left: noB, right: noB });
const allNone = { top: noB, bottom: noB, left: noB, right: noB, insideHorizontal: noB, insideVertical: noB };
const cellMargin = { top: 30, bottom: 30, left: 60, right: 60 };
const WID = [1000, 2200, 1400, 1626, 1300, 1500];
function threeLineTable() {
  const head = (a, b, w) => new TableCell({ width: { size: w, type: WidthType.DXA }, borders: headCellB, margins: cellMargin,
    children: [new Paragraph({ style: "TableText", children: U(a) }), new Paragraph({ style: "TableText", children: U(b) })] });
  const header = new TableRow({ tableHeader: true, children: [
    head("坡度/(°)", "Slope/(°)", WID[0]), head("土壤侵蚀模数", "Soil erosion modulus/(t·km⁻²·a⁻¹)", WID[1]),
    head("侵蚀面积", "Erosion area/km²", WID[2]), head("侵蚀量", "Total erosion/(t·a⁻¹)", WID[3]),
    head("面积比率", "Area ratio/%", WID[4]), head("侵蚀量比率", "Erosion ratio/%", WID[5]),
  ] });
  const data = [["0~10","400.56","0.04","16.61","0.53","0.04"],[">10~20","1 600.20","0.10","153.22","1.22","0.36"],[">20~30","2 886.25","0.35","1 017.19","4.50","2.42"],[">30~40","4 331.16","2.06","8 943.74","26.31","21.22"],[">40~50","5 538.09","3.26","18 036.72","41.50","42.78"],[">50~60","6 665.27","1.68","11 214.48","21.44","26.60"],[">60~70","7 721.68","0.34","2 595.26","4.28","6.16"],[">70~80","9 937.08","0.02","177.63","0.23","0.42"]];
  const row = (v, last) => new TableRow({ children: v.map((x, i) => new TableCell({ width: { size: WID[i], type: WidthType.DXA }, borders: dataCellB(last), margins: cellMargin,
    children: [new Paragraph({ style: "TableText", alignment: i === 0 ? AlignmentType.CENTER : AlignmentType.RIGHT, indent: i === 0 ? undefined : { right: 140 }, children: [T(x)] })] })) });
  return new Table({ width: { size: 9026, type: WidthType.DXA }, columnWidths: WID, borders: allNone, rows: [header, ...data.map((v, i) => row(v, i === data.length - 1))] });
}

// 范文版（正文区；脚注已移入页脚）
function filledBody() {
  const c = [];
  c.push(DP({ ...CEN, spacing: { before: 240, after: 60, ...SINGLE } }, RP.titleCN, "地震效应下的土壤侵蚀空间分布特征及分析"));
  c.push(DP({ ...CEN, spacing: { after: 120, ...SINGLE } }, RP.subCN, "——以九寨沟地震为例"));
  c.push(new Paragraph({ ...CEN, spacing: { after: 60, ...SINGLE }, children: authors(RP.authCN, [["夏冰","1"],["范宣梅","1"],["郭晓军","2"],["杨帆","1"],["邹城彬","1"],["熊坤勇","1"]], ", ") }));
  c.push(DP({ ...CEN, spacing: SINGLE }, RP.affCN, "(1. 成都理工大学地质灾害防治与地质环境保护国家重点实验室,610059;"));
  c.push(DP({ ...CEN, spacing: { after: 120, ...SINGLE } }, RP.affCN, "2. 中国科学院水利部成都山地灾害与环境研究所,610041:成都)"));
  c.push(new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 30, ...SINGLE }, children: [T("摘要", RP.noteB), T(": ", RP.absCN), ...U("在空间信息技术(GIS)支持下应用 USLE 模型定量计算出九寨沟地震前后受灾区的土壤侵蚀强度,并对地震前后土壤侵蚀参数做了简要的对比分析,划分出受地震影响较大的区域,探讨该区域土壤侵蚀的空间分布规律与距发震断层距离、坡度、高程和坡向 4 个方面之间的关系,为震后灾区水土保持工作提供科学依据。结果表明: 相比 2015 年该区域的侵蚀参数,地震后侵蚀面积增加 55 km²,侵蚀总量提高 57%,平均侵蚀强度增加 45%;在侵蚀强度类别中轻微度、轻度和中度的面积占比在震后全部下降,强度侵蚀及以上侵蚀的面积占比都有所上升;地震造成土壤侵蚀严重加剧的区域主要集中在距发震断层 2 km 范围内、坡度≥30°~60°、高程≥2 000~4 000 m、坡向为北坡、东北坡和东南坡的地带。", RP.absCN)] }));
  c.push(new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 30, ...SINGLE }, children: [T("关键词", RP.noteB), T(": ", RP.absCN), T("土壤侵蚀;九寨沟地震;地理信息系统(GIS);通用土壤流失方程(USLE)", RP.absCN)] }));
  c.push(new Paragraph({ spacing: { after: 30, ...SINGLE }, children: [T("中图分类号", RP.noteB), T(": S157.1  ", RP.absCN), T("文献标志码", RP.noteB), T(": ", RP.absCN), T("A", RP.noteB), T("  ", RP.absCN), T("文章编号", RP.noteB), T(": 2096-2673(2020)01-0079-11", RP.absCN)] }));
  c.push(new Paragraph({ spacing: { after: 120, ...SINGLE }, children: [T("DOI", { size: SZ.sc5, bold: true, font: en }), T(": 10.16843/j.sswc.2020.01.010", RP.absCN)] }));
  c.push(DP({ ...CEN, spacing: { before: 120, after: 60, ...SINGLE } }, RP.titleEN, "Spatial distribution characteristics and analysis of soil erosion under earthquake effect:"));
  c.push(DP({ ...CEN, spacing: { after: 120, ...SINGLE } }, RP.subEN, "A case study of Jiuzhaigou earthquake"));
  c.push(new Paragraph({ ...CEN, spacing: { after: 30, ...ENLINE }, children: authors(RP.authEN, [["XIA Bing","1"],["FAN Xuanmei","1"],["GUO Xiaojun","2"],["YANG Fan","1"],["ZOU Chengbin","1"],["XIONG Kunyong","1"]], ", ") }));
  c.push(DP({ ...CEN, spacing: ENLINE }, RP.affEN, "(1. State Key Laboratory of Geohazard Prevention and Geoenvironment Protection, Chengdu University of Technology, 610059;"));
  c.push(DP({ ...CEN, spacing: { after: 120, ...ENLINE } }, RP.affEN, "2. Chengdu Institute of Mountain Hazards and Environment, Chinese Academy of Sciences & Ministry of Water Resources, 610041: Chengdu, China)"));
  c.push(new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 30, ...ENLINE }, children: [T("Abstract: ", RP.labEN), T("[Background]", RP.labEN), T("The natural factors affecting soil erosion are soil, rainfall and vegetation. The earthquake in Jiuzhaigou caused the mountain body to be broken, soil loose and vegetation destruction. ", RP.absEN), T("[Methods]", RP.labEN), T("Based on GIS and USLE models, the soil erosion intensity before and after the earthquake was quantitatively calculated and compared. ", RP.absEN), T("[Results]", RP.labEN), T("The erosion area and the erosion intensity both increased after the earthquake. ", RP.absEN), T("[Conclusion]", RP.labEN), T("The spatial distribution of soil erosion is closely related to the distance, elevation, slope and aspect of the fault.", RP.absEN)] }));
  c.push(new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 60, ...ENLINE }, children: [T("Keywords: ", RP.labEN), T("soil erosion; Jiuzhaigou earthquake; geographical information system (GIS); Universal Soil Loss Equation (USLE)", RP.absEN)] }));
  // 正文（第 2 页起；脚注在首页页脚）
  c.push(P("BodyCN", "2017 年 8 月 8 日 21 时 19 分 46 秒在四川省北部阿坝州九寨沟县发生 7.0 级地震,震中位于九寨沟核心景区西部 5 km 附近。强震往往会导致当地的土壤侵蚀量增加,造成水土流失和环境破坏。因此,对土壤侵蚀进行定量评价,划分出受地震影响严重的区域,并分析其空间分布规律,对灾后生态恢复具有现实意义。", { pageBreakBefore: true }));
  c.push(P("BodyCN", "目前土壤侵蚀模型主要分 2 种: 1) 以观测数据建立的经验模型;2) 基于侵蚀机理建立的物理模型。美国于 1985 年提出的通用土壤流失方程(USLE)为土壤侵蚀研究提供了简单实用的工具,在全世界范围内得到广泛应用。"));
  c.push(P("Heading1", "1 研究区概况"));
  c.push(P("BodyCN", [...U("九寨沟县地处四川盆地和青藏高原 2 大地貌单元过渡的深切割高山峡谷地带,海拔 1 844~4 545 m,大部分区域的坡度在 30°以上。多年平均气温为 7 ℃左右,年平均降水量 600 mm。2017 年九寨沟地震造成当地山体破碎、土质疏松、植被破坏,严重加重当地水土保持负担。")]));
  c.push(P("Heading1", "2 材料与方法"));
  c.push(P("Heading2", "2.1 土壤侵蚀量预测模型"));
  c.push(P("BodyCN", "本文的侵蚀模型采用通用土壤侵蚀模型(USLE)来定量计算震前、震后的土壤流失量。USLE 模型方程为"));
  c.push(new Paragraph({ style: "BodyCN", indent: { firstLine: 0 }, tabStops: [{ type: TabStopType.CENTER, position: 4513 }, { type: TabStopType.RIGHT, position: TabStopPosition.MAX }], children: [T("\t"), new Math({ children: [new MathRun("A = RKLSPC")] }), T("。"), T("\t"), T("(1)")] }));
  c.push(new Paragraph({ style: "BodyCN", indent: { firstLine: 0 }, children: [T("式中: "), sym("A"), ...U(" 是土壤流失量,t/(hm²·a);"), sym("R"), ...U(" 是降雨可蚀性因子,MJ·mm/(hm²·h·a);"), sym("K"), ...U(" 是土壤可蚀性因子,t·hm²·h/(MJ·mm·hm²);"), sym("L"), T("、"), sym("S"), T(" 分别为坡长和坡度因子;"), sym("P"), T(" 是水土保持措施因子;"), sym("C"), T(" 是作物和覆盖因子。土壤侵蚀强度预测技术路线如图 2 所示。")] }));
  c.push(figureBox("〔图 2 位置：请插入图片〕"));
  c.push(P("Caption", [Rs("图 2 ", "CaptionLabel"), T("土壤侵蚀强度预测技术路线")]));
  c.push(P("Caption", [Rs("Fig. 2 ", "CaptionLabel"), T("Technical route for predicting soil erosion intensity")], { spacing: { after: 120, ...SINGLE } }));
  c.push(P("Heading2", "2.2 数据源"));
  c.push(P("BodyCN", "基础数据及图件主要包括 2015 年和 2018 年 5 m 分辨率 DEM、四川行政区划矢量图,以及震前、震后的遥感影像等。"));
  c.push(new Paragraph({ style: "BodyCN", children: [Rs("4.2.2 易影响区的空间分布规律与坡度的关系 ", "Heading3Run"), T("坡度作为通用水土保持公式中的因子,在很大程度影响易影响区的空间分布。笔者将每隔 10°生成一个坡度带,最终将坡度划分为 8 个坡度带,对其分布规律进行分析,计算结果如表 7 所示。")] }));
  c.push(P("Caption", [Rs("表 7 ", "CaptionLabel"), T("易影响区不同坡度土壤侵蚀量及侵蚀面积")]));
  c.push(P("Caption", [Rs("Tab. 7 ", "CaptionLabel"), T("Soil erosion and erosion area of different slopes in easily affected areas")]));
  c.push(threeLineTable());
  c.push(DP({ spacing: { before: 20, after: 60, ...SINGLE } }, RP.tnote, "注: 表内数值为震后计算结果。"));
  c.push(P("Heading1", "4 结论"));
  c.push(P("BodyCN", [...U("1) 近 30 年来小流域土壤侵蚀总体呈减弱趋势,年均土壤侵蚀模数从 1990 年的 27.8 t/(hm²·a) 减少至 2017 年的 7.2 t/(hm²·a),减幅 74.1%。")]));
  c.push(P("BodyCN", "2) 微度侵蚀面积不断增加,强烈、极强烈和剧烈侵蚀面积不断减少,2017 年三者面积占比总和低至 2.6%。"));
  c.push(P("BodyCN", "3) 各土地利用类型中,独立工矿用地侵蚀最严重,但随时间推移侵蚀模数逐渐减少;草地和灌木林地侵蚀强度最小。"));
  c.push(DP({ spacing: { before: 120, after: 60, ...SINGLE }, indent: { firstLine: 420 }, alignment: AlignmentType.JUSTIFIED }, RP.ack, "笔者在此诚挚感谢中科院水利部水土保持研究所张晓萍研究员与樊军研究员的指导与帮助。"));
  c.push(P("Heading1", "5 参考文献"));
  ["[1] FU Bojie, WANG Yafeng, LU Yihe, et al. The effects of land-use combinations on soil erosion: A case study in the Loess Plateau of China[J]. Progress in Physical Geography, 2009, 33(6): 793.",
   "[2] 俱战省,文安邦,严冬春,等. 基于 GIS 和 RUSLE 的三峡库区小流域土壤侵蚀量估算研究[J]. 地球与环境,2015,43(3): 331.",
   "    JU Zhansheng, WEN Anbang, YAN Dongchun, et al. Estimation of soil erosion in small watershed of the Three Gorges Reservoir Region based on GIS and RUSLE[J]. Earth and Environment, 2015, 43(3): 331.",
   "[3] LIU Baoyuan, ZHANG Keli, XIE Yun. An empirical soil loss equation[C]//Proceedings 12th international soil conservation organization conference. Vol. III. Beijing: Tsinghua University Press, 2002: 15.",
   "[4] 马瞳宇. 水蚀风蚀交错区典型小流域土壤侵蚀特征时空变化及对景观格局响应[D]. 陕西杨凌: 西北农林科技大学,2012: 21.",
   "    MA Tongyu. Temporal and spatial changes of soil erosion characteristics and its response to landscape pattern in small watershed, China[D]. Yangling, Shaanxi: Northwest A&F University, 2012: 21.",
   "[5] 刘宝元,毕小刚,符素华,等. 北京土壤流失方程[M]. 北京: 科学出版社,2010: 60.",
   "[6] 水利部. 土壤侵蚀分类分级标准: SL190—2007[S]. 2008: 8.",
   "[7] 水利部黄河水利委员会. 黄河泥沙公报[R/OL]. (2018)[2019-03-01]. http://www.yrcc.gov.cn/nishagonggao.",
  ].forEach((r) => c.push(P("RefItem", r)));
  return c;
}

// 空白样式版
function blankBody() {
  const c = [];
  c.push(DP({ ...CEN, spacing: { before: 240, after: 60, ...SINGLE } }, RP.titleCN, [phT("〔中文题名: 二号黑体居中,≤20 字〕")]));
  c.push(DP({ ...CEN, spacing: { after: 120, ...SINGLE } }, RP.subCN, [phT("〔中文副标题: 三号宋体居中,无则删除〕")]));
  c.push(DP({ ...CEN, spacing: { after: 60, ...SINGLE } }, RP.authCN, [phT("〔作者: 小四楷体居中,多作者“,”间隔,单位不同时姓名右上角加 1,2,…〕")]));
  c.push(DP({ ...CEN, spacing: { after: 120, ...SINGLE } }, RP.affCN, [phT("〔单位: 小五宋体居中。(1. 单位全称,邮编;2. 单位全称,邮编:城市),先邮编后城市〕")]));
  c.push(new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 30, ...SINGLE }, children: [T("摘要", RP.noteB), T(": ", RP.absCN), phT("〔小五宋体,顶格不缩进。建议含[研究背景][方法][结果][结论]要素〕")] }));
  c.push(new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 30, ...SINGLE }, children: [T("关键词", RP.noteB), T(": ", RP.absCN), phT("〔小五宋体,“;”间隔,3~8 个,涉及区域的放最后〕")] }));
  c.push(new Paragraph({ spacing: { after: 120, ...SINGLE }, children: [T("中图分类号", RP.noteB), T(": 〔作者自拟〕  ", RP.absCN), T("文献标志码", RP.noteB), T(": ", RP.absCN), T("〔A/B/C〕", RP.noteB), T("  ", RP.absCN), T("文章编号", RP.noteB), T(": 〔编辑部填写〕", RP.absCN)] }));
  c.push(DP({ ...CEN, spacing: { before: 120, after: 60, ...SINGLE } }, RP.titleEN, [phT("〔English title: 四号黑体加粗居中,首字母大写其余小写(专名除外)〕")]));
  c.push(DP({ ...CEN, spacing: { after: 120, ...SINGLE } }, RP.subEN, [phT("〔English subtitle: 小四 Times 居中,无则删除〕")]));
  c.push(DP({ ...CEN, spacing: { after: 30, ...ENLINE } }, RP.authEN, [phT("〔Authors: 五号 Times 居中。姓前名后,姓全大写、名首字母大写,欧美作者名缩写不加缩写点〕")]));
  c.push(DP({ ...CEN, spacing: { after: 120, ...ENLINE } }, RP.affEN, [phT("〔Affiliation: 六号 Times 居中,格式同中文,末尾加国籍 China〕")]));
  c.push(new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 30, ...ENLINE }, children: [T("Abstract: ", RP.labEN), phT("〔五号 Times,结构化要素与中文摘要对应〕")] }));
  c.push(new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 60, ...ENLINE }, children: [T("Keywords: ", RP.labEN), phT("〔五号 Times,分号间隔,全部小写(专名除外)〕")] }));
  c.push(P("BodyCN", [phT("〔引言: 直接撰写,不加“引言/前言”二字;正文五号宋体,首行缩进 2 字。下文各元素请套用对应命名样式。〕")], { pageBreakBefore: true }));
  c.push(P("Heading1", "1 一级标题（小四黑体,顶格,与结论/参考文献连续编号）"));
  c.push(P("BodyCN", [phT("〔正文……〕")]));
  c.push(P("Heading2", "1.1 二级标题（五号黑体）"));
  c.push(P("BodyCN", [phT("〔正文……〕")]));
  c.push(new Paragraph({ style: "BodyCN", children: [Rs("1.1.1 三级标题（五号仿宋,题文同行） ", "Heading3Run"), phT("〔其下若不接更低级标题,空一格直接接正文,与本行同行。〕")] }));
  c.push(new Paragraph({ style: "BodyCN", indent: { firstLine: 0 }, tabStops: [{ type: TabStopType.CENTER, position: 4513 }, { type: TabStopType.RIGHT, position: TabStopPosition.MAX }], children: [T("\t"), new Math({ children: [new MathRun("y = ax + b")] }), T("。"), T("\t"), T("(1)")] }));
  c.push(new Paragraph({ style: "BodyCN", indent: { firstLine: 0 }, children: [T("式中: "), sym("y"), T(" 为〔含义〕,〔单位〕;"), sym("x"), T(" 为〔含义〕,〔单位〕。"), phT("〔量符号单个斜体字母,可加下标;首次出现注明含义与单位,量符号间分号、含义与单位间逗号。〕")] }));
  c.push(figureBox("〔图 X 位置：请插入图片,图名图例置于图正下方〕"));
  c.push(P("Caption", [Rs("图 X ", "CaptionLabel"), phT("〔图题: 小五宋体;图序小五黑体〕")]));
  c.push(P("Caption", [Rs("Fig. X ", "CaptionLabel"), phT("〔English caption,与中文对照〕")], { spacing: { after: 60, ...SINGLE } }));
  c.push(DP({ spacing: { after: 120, ...SINGLE } }, RP.tnote, [phT("注: 〔图注、图内文字六号宋体;坐标名居中、中英文对照,后加“/”接单位〕")]));
  c.push(P("Caption", [Rs("表 X ", "CaptionLabel"), phT("〔表题: 小五宋体;表序小五黑体。表名置于表正上方〕")]));
  c.push(P("Caption", [Rs("Tab. X ", "CaptionLabel"), phT("〔English caption,与中文对照〕")]));
  c.push(threeLineTable());
  c.push(DP({ spacing: { before: 20, after: 120, ...SINGLE } }, RP.tnote, [phT("注: 〔三线表;表内文字/表注六号宋体;文字左对齐、数字小数点对齐〕")]));
  c.push(P("Heading1", "2 结论（一级标题,连续编号）"));
  c.push(P("BodyCN", [phT("〔分条列述主要结论: 1) … 2) … 3) …〕")]));
  c.push(DP({ spacing: { before: 120, after: 60, ...SINGLE }, indent: { firstLine: 420 } }, RP.ack, [phT("〔致谢: 五号仿宋,不写“致谢”二字,直接写内容,无则删除本段。〕")]));
  c.push(P("Heading1", "3 参考文献（一级标题,连续编号）"));
  c.push(P("RefItem", [phT("[1] 〔顺序编码制,小五宋体。中文文献须附英文对照;姓全大写、名首字母大写;3 人以上作者第三人后加“,等”/“, et al.”;只列起始页。〕")]));
  c.push(P("RefItem", [phT("[2] 作者. 题名[J]. 刊名,年,卷(期): 起始页.")]));
  c.push(P("RefItem", [phT("[3] 作者. 书名[M]. 出版地: 出版社,年: 页.")]));
  return c;
}

const buildDoc = (filled) => new Document({
  creator: "Claude Code", title: filled ? "中国水土保持科学 投稿模板（范文示例版）" : "中国水土保持科学 投稿模板（空白样式版）",
  features: { updateFields: true }, evenAndOddHeaderAndFooters: true, styles,
  sections: [{ ...sectionProps(filled), children: filled ? filledBody() : blankBody() }],
});
async function main() {
  const suf = process.argv[2] || "";
  const o1 = "G:/claudespace/lwmb_template/中国水土保持科学_投稿模板_空白样式版" + suf + ".docx";
  const o2 = "G:/claudespace/lwmb_template/中国水土保持科学_投稿模板_范文示例版" + suf + ".docx";
  fs.writeFileSync(o1, await Packer.toBuffer(buildDoc(false)));
  fs.writeFileSync(o2, await Packer.toBuffer(buildDoc(true)));
  console.log("WROTE:\n " + o1 + "\n " + o2);
}
main().catch((e) => { console.error(e); process.exit(1); });
