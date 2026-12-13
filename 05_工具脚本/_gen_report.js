const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, LevelFormat, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign
} = require("docx");

const CJK = { ascii: "Arial", hAnsi: "Arial", eastAsia: "Microsoft YaHei" };
const border = { style: BorderStyle.SINGLE, size: 1, color: "BBBBBB" };
const borders = { top: border, bottom: border, left: border, right: border };
const cellMargins = { top: 80, bottom: 80, left: 120, right: 120 };

function heading1(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] });
}
function heading2(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] });
}
function body(text) {
  return new Paragraph({ children: [new TextRun(text)] });
}
function bullet(text) {
  return new Paragraph({ numbering: { reference: "bullets", level: 0 }, children: [new TextRun(text)] });
}
function numbered(text) {
  return new Paragraph({ numbering: { reference: "numbers", level: 0 }, children: [new TextRun(text)] });
}
function cell(text, width, opts) {
  opts = opts || {};
  return new TableCell({
    borders,
    width: { size: width, type: WidthType.DXA },
    shading: opts.fill ? { fill: opts.fill, type: ShadingType.CLEAR } : undefined,
    margins: cellMargins,
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      alignment: opts.center ? AlignmentType.CENTER : AlignmentType.LEFT,
      children: [new TextRun({ text, bold: !!opts.bold })]
    })]
  });
}

// 表格1：项目目前情况
const statusRows = [
  ["工作项", "状态", "说明"],
  ["需求分析", "已完成", "核验甲方Excel计算公式，明确损耗率=（报废量+结案差）÷理论用量；整理24条物料组→类别映射规则、各类物料目标值表"],
  ["文档产出", "已完成", "开发提示词、系统架构设计（14张表数据字典+接口清单）、需求方案书V1.0（含12项待确认事项）"],
  ["界面原型", "已完成", "深色数据驾驶舱风格，含数据驾驶舱/对比分析/明细分类合计/数据导入4个页面，支持超标标红、KPI滚动、图表展示"],
  ["开发环境", "已完成", "采用芋道 yudao-cloud 微服务框架（v2025.09公开版）；JDK17/Maven3.9.16/MySQL8/Redis5/Nacos2.3.2/Node24/pnpm 全部就绪"],
  ["后端启动", "已完成", "gateway(48080) + system-server(48081) 编译并启动成功，通过网关调用接口返回200"],
  ["前端启动", "已完成", "yudao-ui-admin-vue3 依赖安装完成，dev服务启动，登录页可访问（admin/admin123）"],
  ["业务功能开发", "未开始", "物料映射、损耗率计算、对比查询、超标标红等核心业务尚未开发，待需求确认后启动"]
];

const table1Children = statusRows.map((row, ri) =>
  new TableRow({
    cantSplit: true,
    tableHeader: ri === 0,
    children: row.map((txt, ci) =>
      cell(txt, [1600, 1400, 6026][ci], {
        fill: ri === 0 ? "2F5496" : (ri % 2 === 1 ? "F2F6FC" : undefined),
        bold: ri === 0,
        center: ci <= 1
      })
    )
  })
);

// 表格2：待确认事项
const issueRows = [
  ["序号", "类别", "待确认事项", "不确认的影响"],
  ["1", "必须", "MES/SAP数据接入方式：API接口 / 数据库只读账号 / 每月导Excel？", "决定数据接入层怎么写，无法开工"],
  ["2", "必须", "损耗率按哪个日期归月份：工单关闭日期 / 下达日期？", "归错月份，所有数字全错"],
  ["3", "必须", "未提供目标值的物料类别，目标值如何确定？", "无目标值则无法判超标"],
  ["4", "建议", "系统用户角色有哪几种、各自可看的数据范围？", "有默认方案，不阻塞"],
  ["5", "建议", "库存类报表本期是否纳入？", "有默认方案，不阻塞"],
  ["6", "建议", "超标结果是否推送提醒？什么渠道（邮件/短信/飞书）？", "有默认方案，不阻塞"],
  ["7", "建议", "系统用户规模与月数据量多大？", "决定部署规格"],
  ["8", "建议", "\"AI判断\"本期做到什么程度（规则对比即可 / 需归因分析）？", "有默认方案，不阻塞"],
  ["9", "建议", "历史Excel数据要回导多久的？", "有默认方案，不阻塞"],
  ["10", "建议", "部署环境与是否要求驻厂开发？", "有默认方案，不阻塞"]
];

const table2Children = issueRows.map((row, ri) =>
  new TableRow({
    cantSplit: true,
    tableHeader: ri === 0,
    children: row.map((txt, ci) =>
      cell(txt, [700, 900, 5000, 2426][ci], {
        fill: ri === 0 ? "2F5496" : (ri % 2 === 1 ? "F2F6FC" : undefined),
        bold: ri === 0 || ci === 1,
        center: ci <= 1
      })
    )
  })
);

const doc = new Document({
  styles: {
    default: { document: { run: { font: CJK, size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 30, bold: true, font: CJK, color: "1F3864" },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 0, keepNext: false, keepLines: false } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: CJK, color: "2F5496" },
        paragraph: { spacing: { before: 180, after: 100 }, outlineLevel: 1, keepNext: false, keepLines: false } }
    ]
  },
  numbering: {
    config: [
      { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "numbers", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 120 },
        children: [new TextRun({ text: "M5-BOM损耗AI判断系统", bold: true, size: 40, font: CJK })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [new TextRun({ text: "项目进展与待确认事项", bold: true, size: 32, font: CJK, color: "2F5496" })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 240 },
        children: [new TextRun({ text: "2026年11月24日", size: 20, font: CJK, color: "808080" })]
      }),

      heading1("一、项目概况"),
      body("M5-BOM损耗AI判断系统（RFQ厂商版）旨在将目前依赖人工Excel计算的物料损耗率判定流程，改造为自动化网页系统：从MES/SAP采集数据 → 自动归类物料 → 计算损耗率 → 与目标值对比 → 超标标红 → 网页查询导出。技术方案采用芋道（yudao-cloud）微服务框架。"),

      heading1("二、项目目前情况"),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        columnWidths: [1600, 1400, 6026],
        rows: table1Children
      }),

      heading1("三、项目所遇到的问题（需与需求方确认）"),
      body("以下为RFQ需求中未明确、需与甲方确认的事项。前3项为卡脖子问题，不确认无法推进开发；其余7项已有默认处理方案，不阻塞开发，但建议一次性确认，避免后期返工。"),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        columnWidths: [700, 900, 5000, 2426],
        rows: table2Children
      }),

      new Paragraph({
        spacing: { before: 240 },
        children: [new TextRun({ text: "下一步：将本清单发送甲方并获取书面回复，需求冻结后即可启动核心业务功能开发。", bold: true, font: CJK, color: "C00000" })]
      })
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync(__dirname + "\\..\\99_归档\\项目进展与待确认事项_旧版1124.docx", buffer);
  console.log("DONE");
});
