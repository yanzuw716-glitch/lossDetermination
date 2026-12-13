const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, LevelFormat, HeadingLevel, BorderStyle, WidthType, ShadingType, VerticalAlign
} = require("docx");

const CJK = { ascii: "Arial", hAnsi: "Arial", eastAsia: "Microsoft YaHei" };
const bd = { style: BorderStyle.SINGLE, size: 1, color: "BBBBBB" };
const borders = { top: bd, bottom: bd, left: bd, right: bd };
const cm = { top: 65, bottom: 65, left: 100, right: 100 };

const h1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const h2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const body = (t) => new Paragraph({ children: [new TextRun(t)] });
const bullet = (t) => new Paragraph({ numbering: { reference: "b", level: 0 }, children: [new TextRun(t)] });

function cell(text, w, o) {
  o = o || {};
  return new TableCell({
    borders, width: { size: w, type: WidthType.DXA }, margins: cm,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      alignment: o.center ? AlignmentType.CENTER : AlignmentType.LEFT,
      children: [new TextRun({ text, bold: !!o.bold, size: o.size || 17 })]
    })]
  });
}
function table(widths, rows, opts) {
  opts = opts || {};
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    columnWidths: widths,
    rows: rows.map((r, ri) => new TableRow({
      cantSplit: true, tableHeader: ri === 0,
      children: r.map((t, ci) => cell(String(t), widths[ci], {
        fill: ri === 0 ? "2F5496" : (ri % 2 === 0 ? "F2F6FC" : undefined),
        bold: ri === 0,
        center: ci === 0 || (opts.centerCols || []).indexOf(ci) >= 0
      }))
    }))
  });
}

const services = [
  ["服务", "端口", "作用"],
  ["MySQL", "3306", "数据库（业务独立库 m5_bom；框架库 ruoyi-vue-pro）"],
  ["Redis", "6379", "缓存"],
  ["Nacos", "8848", "服务注册与发现"],
  ["system-server", "48081", "用户、登录、权限（芋道自带）"],
  ["infra-server", "48082", "操作日志、文件、定时任务（芋道自带）"],
  ["m5-server", "48095", "M5-BOM 业务服务（本次开发）"],
  ["gateway", "48080", "统一网关，所有请求入口"],
  ["前端", "80", "管理后台页面"],
];

const menus = [
  ["菜单", "路由", "功能", "数据来源"],
  ["数据驾驶舱", "/m5/dashboard", "整体损耗率、超标项、月度趋势、类别排行", "m5_loss_detail 实时聚合"],
  ["对比分析", "/m5/compare", "类别×尺寸×厂别×机种，超标标红，可导出", "同上 + m5_target"],
  ["明细分类合计", "/m5/detail", "组件级汇总（组件编码+机种）", "m5_loss_detail"],
  ["物料组映射", "/m5/config/matkl", "维护物料组→类别（25 条）", "m5_matkl_category"],
  ["目标值配置", "/m5/config/target", "维护类别目标值（7 条，POL 按尺寸分档）", "m5_target"],
];

const apis1 = [
  ["方法", "路径（前缀 /admin-api）", "说明"],
  ["GET", "/m5/config/matkl/list", "物料组映射列表"],
  ["POST", "/m5/config/matkl/save", "新增/修改映射"],
  ["DELETE", "/m5/config/matkl/delete?id=", "删除映射"],
  ["GET", "/m5/config/target/list", "目标值列表"],
  ["POST", "/m5/config/target/save", "新增/修改目标值"],
  ["DELETE", "/m5/config/target/delete?id=", "删除目标值"],
];
const apis2 = [
  ["方法", "路径（前缀 /admin-api）", "说明"],
  ["GET", "/m5/loss/data-source", "查看当前取数通道（mock / sap）与 SAP 是否已配置"],
  ["POST", "/m5/loss/sync", "按当前通道同步数据（mock 或 SAP ZPP020）"],
  ["POST", "/m5/loss/import-mock", "导入模拟数据（接口未到位前的联调手段）"],
  ["POST", "/m5/loss/import-excel", "导入 Excel 明细（form-data，字段名 file）"],
  ["POST", "/m5/loss/calc", "执行损耗计算：回填类别、尺寸、归属月份"],
  ["GET", "/m5/loss/compare", "对比分析，参数 ym / category / plant"],
  ["GET", "/m5/loss/detail", "明细分类合计，参数 ym / category"],
  ["GET", "/m5/loss/dashboard", "驾驶舱汇总，参数 ym"],
  ["GET", "/m5/loss/export-compare", "导出对比分析 Excel"],
];

const tables = [
  ["所在库", "表名", "用途", "当前数据量"],
  ["m5_bom", "m5_loss_detail", "损耗明细（工单×组件，字段对齐 SAP ZPP020）", "2,766 行"],
  ["m5_bom", "m5_matkl_category", "物料组→类别映射", "25 条"],
  ["m5_bom", "m5_target", "类别目标值", "7 条"],
  ["m5_bom", "m5_import_batch", "导入批次记录", "按导入次数累积"],
  ["ruoyi-vue-pro", "infra_api_access_log", "芋道操作访问日志（留痕）", "按操作累积"],
];

const acceptance = [
  ["RFQ 验收条款", "当前状态", "说明"],
  ["两个系统（MES/SAP）数据可自动获取并整合", "部分满足", "SAP 接口文档已分析，账号与环境未提供；当前用模拟数据 + Excel 导入验证链路"],
  ["中间表按「明细分类合计」维度正确构建", "已满足", "按组件编码 + 机种汇总，损耗率公式与甲方 Excel 原式一致"],
  ["网页端支持物料类别、时间范围筛选", "已满足", "对比分析与明细页均有筛选"],
  ["时间跨度查询，数据按月累加，全年可查", "已满足", "按工单下达日归月，支持跨月查询"],
  ["对比分析结果正确输出，突出关键差异项", "已满足", "超标行标红并显示状态标签"],
  ["面向领导展示，内部细节可自行查询", "已满足", "页面已具备；项目角色 m5_user 只见 M5 菜单，超管可见全部"],
  ["查询、导出操作全程留痕", "已满足", "走芋道访问日志 infra_api_access_log，记录人/时间/IP/URL/参数/耗时/结果"],
  ["按慧睿开发规范开发", "待确认", "需取得规范原文后逐条对照"],
  ["交付文档齐备（需求方案书/设计说明书/接口文档/测试报告/部署文档/运维手册/SOP）", "部分满足", "需求方案书已有，其余待补"],
  ["2026-02-28 前完成验收", "风险提示", "外部接口未提供，可能影响整体排期"],
];

const logs = [
  ["时间", "操作人", "接口", "留痕内容"],
  ["2026-12-12 16:51:15", "admin(1)", "POST /admin-api/m5/loss/import-mock", "导入模拟数据，4036ms，成功"],
  ["2026-12-12 16:51:19", "admin(1)", "POST /admin-api/m5/loss/calc", "执行损耗计算，6382ms，成功"],
  ["2026-12-12 16:52:18", "m5demo(283)", "GET /admin-api/m5/loss/dashboard", "驾驶舱查询，116ms，成功"],
  ["2026-12-12 16:53:09", "m5demo(283)", "GET /admin-api/m5/loss/export-compare?ym=2026-11", "导出对比分析 Excel，1769ms，成功"],
];

const doc = new Document({
  styles: {
    default: { document: { run: { font: CJK, size: 19 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: CJK, color: "1F3864" },
        paragraph: { spacing: { before: 220, after: 110 }, outlineLevel: 0, keepNext: false, keepLines: false } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 22, bold: true, font: CJK, color: "2F5496" },
        paragraph: { spacing: { before: 150, after: 70 }, outlineLevel: 1, keepNext: false, keepLines: false } },
    ]
  },
  numbering: {
    config: [{ reference: "b", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 600, hanging: 300 } } } }] }]
  },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1080, right: 1000, bottom: 1080, left: 1000 } } },
    children: [
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 50 },
        children: [new TextRun({ text: "M5-BOM 损耗AI判断系统", bold: true, size: 30, font: CJK })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 50 },
        children: [new TextRun({ text: "当前实现说明（启动 / 功能 / 接口 / 数据库 / 权限）", bold: true, size: 21, font: CJK, color: "2F5496" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 160 },
        children: [new TextRun({ text: "2026年12月12日", size: 16, font: CJK, color: "808080" })] }),

      h1("一、启动与访问"),
      body("在任意 PowerShell 窗口执行下面一条命令，即可按需启动全部服务（已在运行的服务会自动跳过）："),
      new Paragraph({ spacing: { before: 60, after: 120 },
        children: [new TextRun({ text: "powershell -ExecutionPolicy Bypass -File \"<项目目录>\\start.ps1\"", font: { ascii: "Consolas", hAnsi: "Consolas", eastAsia: "Microsoft YaHei" }, size: 17 })] }),
      table([1500, 1000, 4000], services, { centerCols: [1] }),
      body("访问地址：http://127.0.0.1 。超级管理员 admin / admin123（可见全部菜单，用于调试）；项目角色演示账号 m5demo / admin123（只见 M5 菜单，用于演示与验收）。首次登录后若看不到 M5 菜单，请退出重新登录（菜单有缓存）。"),

      h1("二、系统功能"),
      body("登录后左侧出现「M5-BOM 损耗判断」菜单组，共 5 个页面："),
      table([1400, 1600, 2900, 2200], menus),

      h1("三、接口清单"),
      h2("3.1 配置类"),
      table([800, 3400, 3000], apis1, { centerCols: [0] }),
      h2("3.2 业务类"),
      table([800, 3400, 3000], apis2, { centerCols: [0] }),
      body("说明：全部经网关 48080 访问，需登录（未登录返回 401）。m5-server 自身在 48095，可直连调试。接口已按权限标识做方法级校验：m5:loss:query / calc / import / export、m5:config:query / save，缺权返回 403。"),

      h1("四、数据库"),
      h2("4.1 是否需要数据库"),
      body("需要，且 RFQ 原文已明确要求："),
      bullet("「「明细」源数据落库」——需求原文第一节"),
      bullet("「「明细分类合计」中间表构建」——需求原文第二节"),
      bullet("「结构化存储管理」——关键模块开发·中间表构建模块"),
      bullet("「查询、导出操作全程留痕」——验收要求"),
      bullet("交付物含「数据库脚本」——验收交付清单"),
      h2("4.2 当前实现"),
      body("业务数据使用独立库 m5_bom（与芋道框架库 ruoyi-vue-pro 分离，便于单独备份、迁移和交付）；框架库仅保留用户、权限、日志等基础能力。m5_bom 内共 4 张业务表："),
      table([1700, 2500, 3400, 1200], tables),
      body("建表与初始化脚本位置：yudao-module-m5-server/src/main/resources/sql/m5.sql（建库建表 + 25 条映射 + 7 条目标值）、同目录 m5_menu.sql（菜单 5000-5006）、m5_role.sql（项目角色 m5_user 与演示账号 m5demo）。"),
      body("连接配置在 application-local.yaml 的 spring.datasource 段，master/slave 均指向 jdbc:mysql://127.0.0.1:3306/m5_bom。"),

      h1("五、权限与菜单说明"),
      h2("5.1 已做的隔离"),
      body("M5 的 9 条菜单（5 个页面 + 4 个按钮）已打包成独立角色「M5 项目用户」（m5_user），并建了演示账号 m5demo / admin123。用 m5demo 登录，左侧只出现「M5-BOM 损耗判断」，看不到其余 28 个框架自带模块；用 admin 登录仍是超管视角，便于开发调试。"),
      body("实测结果：m5demo 登录后 get-permission-info 返回的菜单仅「M5-BOM 损耗判断」一项，调用 /admin-api/m5/loss/dashboard 正常返回 code=0。"),
      h2("5.2 接口级权限"),
      body("所有接口均已加方法级权限校验，权限标识与菜单按钮一一对应：查询 m5:loss:query、计算 m5:loss:calc、导入 m5:loss:import、导出 m5:loss:export、配置查询 m5:config:query、配置维护 m5:config:save。无权限时返回 403「没有该操作权限」。"),
      body("注意：yudao.tenant.enable 必须为 true，且只能在一处配置（application-local.yaml）。该开关若被 application.yaml 的 false 覆盖，租户上下文为空，Feign 调 system-server 校验权限时会 500，表现为所有加注解的接口报系统异常。"),
      h2("5.2 其他系统是什么"),
      body("左侧其余 28 个一级菜单（系统管理、基础设施、支付管理、报表管理、工作流、会员中心、商城、EAM、ERP、WMS、MES、OA、HRM、FMS、PMS、AI 大模型、IoT、IM、MP、网站管理、工作台等）均为芋道开源框架自带的模块，不是其他人写的，也不属于本项目范围。交付时对甲方只开通 m5_user 角色即可。"),

      h1("六、操作留痕"),
      body("按 RFQ「查询、导出操作全程留痕」要求，直接复用芋道自带的访问日志（infra-server 写入 ruoyi-vue-pro.infra_api_access_log），每次调用自动记录：操作人 ID、请求方法、URL、查询参数、IP、模块与操作名称、耗时、结果码、起止时间。"),
      table([1800, 1200, 3600, 2200], logs),
      body("查询方式（Navicat 或命令行）：SELECT request_url,user_id,request_params,duration,result_code,begin_time FROM `ruoyi-vue-pro`.infra_api_access_log WHERE request_url LIKE '%/m5/%' ORDER BY id DESC;"),
      body("说明：当前记录查询参数与操作结果，不记录 POST 请求体内容（避免把大批明细写进日志表）；如需记录导入批次号等业务字段，可在接口内部额外落一条业务日志。"),

      h1("七、与 RFQ 验收标准对照"),
      table([3100, 1100, 4000], acceptance, { centerCols: [1] }),

      h1("八、需甲方确认或配合的事项"),
      bullet("SAP ZPP020 接口的调用方式、测试地址、账号（当前最大阻塞）"),
      bullet("MES 数据接口与「上/下偏光片」材料代码规则（第 12 位判定）"),
      bullet("慧睿开发规范原文（用于对照代码、接口、安全、部署要求）"),
      bullet("生产环境部署方式（是否仍为 Nacos + 网关的微服务形态，是否需容器化）"),
      bullet("其余 8 类物料的目标值（当前只有 CELL / PCBA / COF / 上POL / 下POL 五类给了目标值）"),
    ]
  }]
});

Packer.toBuffer(doc).then((b) => {
  fs.writeFileSync(__dirname + "\\..\\02_交付文档\\实现说明.docx", b);
  console.log("DONE");
});
