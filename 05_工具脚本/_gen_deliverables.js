const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, LevelFormat, HeadingLevel, BorderStyle, WidthType, ShadingType, VerticalAlign
} = require("docx");

const OUT = __dirname + "\\..\\02_交付文档\\";
const CJK = { ascii: "Arial", hAnsi: "Arial", eastAsia: "Microsoft YaHei" };
const MONO = { ascii: "Consolas", hAnsi: "Consolas", eastAsia: "Microsoft YaHei" };
const bd = { style: BorderStyle.SINGLE, size: 1, color: "BBBBBB" };
const borders = { top: bd, bottom: bd, left: bd, right: bd };
const cm = { top: 65, bottom: 65, left: 100, right: 100 };

const h1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const h2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const body = (t) => new Paragraph({ children: [new TextRun(t)] });
const bullet = (t) => new Paragraph({ numbering: { reference: "b", level: 0 }, children: [new TextRun(t)] });
const code = (t) => new Paragraph({ spacing: { before: 40, after: 100 }, children: [new TextRun({ text: t, font: MONO, size: 16 })] });

function cell(text, w, o) {
  o = o || {};
  return new TableCell({
    borders, width: { size: w, type: WidthType.DXA }, margins: cm,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      alignment: o.center ? AlignmentType.CENTER : AlignmentType.LEFT,
      children: [new TextRun({ text, bold: !!o.bold, size: o.size || 16 })]
    })]
  });
}
function table(widths, rows) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    columnWidths: widths,
    rows: rows.map((r, ri) => new TableRow({
      cantSplit: true, tableHeader: ri === 0,
      children: r.map((t, ci) => cell(String(t), widths[ci], {
        fill: ri === 0 ? "2F5496" : (ri % 2 === 0 ? "F2F6FC" : undefined),
        bold: ri === 0
      }))
    }))
  });
}

function newDoc(subtitle, children) {
  return new Document({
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
          children: [new TextRun({ text: subtitle, bold: true, size: 22, font: CJK, color: "2F5496" })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 160 },
          children: [new TextRun({ text: "2026年12月12日  V1.0", size: 16, font: CJK, color: "808080" })] }),
      ].concat(children)
    }]
  });
}

// =====================================================================
// 1. 接口文档
// =====================================================================
const apiCommon = [
  ["项目", "说明"],
  ["访问入口", "http://127.0.0.1:48080（网关），所有路径前缀 /admin-api"],
  ["鉴权方式", "Header：Authorization: Bearer {accessToken}；Header：tenant-id: 1"],
  ["响应结构", "{ code: 0, msg: \"\", data: ... }；code=0 表示成功"],
  ["常见错误码", "401 未登录 / 403 没有该操作权限 / 500 系统异常 / 1020xxxxxx 业务异常"],
  ["在线文档", "服务直连 http://127.0.0.1:48095/swagger-ui 或 /v3/api-docs"],
  ["接口留痕", "每次调用自动写入 ruoyi-vue-pro.infra_api_access_log"],
];

const apiConfig = [
  ["方法", "路径（/admin-api 之后）", "权限标识", "说明"],
  ["GET", "/m5/config/matkl/list", "m5:config:query", "物料组→类别映射列表（25 条）"],
  ["POST", "/m5/config/matkl/save", "m5:config:save", "新增/修改映射，请求体 JSON"],
  ["DELETE", "/m5/config/matkl/delete?id=", "m5:config:save", "删除映射"],
  ["GET", "/m5/config/target/list", "m5:config:query", "类别目标值列表（7 条）"],
  ["POST", "/m5/config/target/save", "m5:config:save", "新增/修改目标值，请求体 JSON"],
  ["DELETE", "/m5/config/target/delete?id=", "m5:config:save", "删除目标值"],
];

const apiBiz = [
  ["方法", "路径（/admin-api 之后）", "权限标识", "说明"],
  ["GET", "/m5/loss/data-source", "m5:loss:query", "查看当前取数通道（mock / sap）与 SAP 是否已配置"],
  ["POST", "/m5/loss/sync", "m5:loss:import", "按当前通道同步数据；mock 生成模拟数据，sap 调 ZPP020"],
  ["POST", "/m5/loss/import-mock", "m5:loss:import", "导入模拟数据（联调专用，覆盖原有明细）"],
  ["POST", "/m5/loss/import-excel", "m5:loss:import", "导入 Excel 明细，form-data 字段名 file"],
  ["POST", "/m5/loss/calc", "m5:loss:calc", "执行损耗计算：回填类别、尺寸、归属月份"],
  ["GET", "/m5/loss/compare?ym=&category=&plant=", "m5:loss:query", "对比分析（类别×尺寸×厂别×机种），超标标红"],
  ["GET", "/m5/loss/detail?ym=&category=", "m5:loss:query", "明细分类合计（组件编码+机种）"],
  ["GET", "/m5/loss/dashboard?ym=", "m5:loss:query", "驾驶舱汇总：整体损耗率、超标项、月度趋势"],
  ["GET", "/m5/loss/export-compare?ym=&category=&plant=", "m5:loss:export", "导出对比分析 Excel"],
];

const apiExample = [
  ["场景", "请求示例"],
  ["登录", "POST /admin-api/system/auth/login  Header: tenant-id: 1  Body: {\"username\":\"m5demo\",\"password\":\"admin123\"}"],
  ["查询驾驶舱", "GET /admin-api/m5/loss/dashboard?ym=2026-11  Header: Authorization + tenant-id"],
  ["同步数据", "POST /admin-api/m5/loss/sync  Header: Authorization + tenant-id"],
  ["导出", "GET /admin-api/m5/loss/export-compare?ym=2026-11  Header: Authorization + tenant-id"],
];

const apiDoc = newDoc("接口文档", [
  h1("一、通用说明"),
  table([1500, 8000], apiCommon),
  body("说明：接口统一由网关转发到 m5-server（48095）。租户标识 tenant-id 必须携带，否则权限校验无法完成。"),

  h1("二、配置类接口"),
  table([700, 3100, 1700, 3700], apiConfig),
  body("请求体字段：物料组映射 matkl / matklName / category / sort / remark；目标值 category / sizeMin / sizeMax / targetRate / remark。"),

  h1("三、业务类接口"),
  table([700, 3200, 1500, 3800], apiBiz),
  body("入参说明：ym 为归属月份（yyyy-MM，不传表示全部）；category 为物料类别；plant 为厂别。"),

  h1("四、调用示例"),
  table([1500, 8000], apiExample),
  body("命令行快速验证（PowerShell）："),
  code("$t = (Invoke-RestMethod 'http://127.0.0.1:48080/admin-api/system/auth/login' -Method Post `"),
  code("      -Headers @{'tenant-id'='1';'Content-Type'='application/json'} `"),
  code("      -Body '{\"username\":\"admin\",\"password\":\"admin123\"}').data.accessToken"),
  code("Invoke-RestMethod 'http://127.0.0.1:48080/admin-api/m5/loss/dashboard' `"),
  code("      -Headers @{'Authorization'=\"Bearer $t\";'tenant-id'='1'}"),

  h1("五、数据同步通道说明"),
  bullet("mock：m5.data-source=mock，/sync 生成 2,766 行模拟明细，含零消耗、负数、未结案、未分类等边界场景"),
  bullet("excel：/import-excel 上传甲方「明细」页签格式文件，导入后需再调 /calc"),
  bullet("sap：m5.data-source=sap，/sync 调用 m5.sap.url；地址未填写时返回业务错误 1020004000 并提示配置位置"),
]);

// =====================================================================
// 2. 测试报告
// =====================================================================
const cases = [
  ["编号", "测试项", "操作 / 数据", "预期结果", "实测结果", "结论"],
  ["T01", "项目账号登录", "m5demo / admin123（tenant-id=1）", "登录成功，菜单只显示 M5-BOM 损耗判断", "get-permission-info 仅返回 M5 菜单", "通过"],
  ["T02", "驾驶舱查询", "GET /m5/loss/dashboard", "code=0，返回整体损耗率", "code=0，overallRate=0.00302259", "通过"],
  ["T03", "对比分析", "GET /m5/loss/compare", "code=0，返回类别/尺寸/厂别/机种维度", "code=0，超标行带状态标记", "通过"],
  ["T04", "明细分类合计", "GET /m5/loss/detail", "code=0，按组件编码+机种汇总", "code=0", "通过"],
  ["T05", "配置查询", "GET /m5/config/matkl/list、/m5/config/target/list", "分别返回 25 条、7 条", "code=0，条数一致", "通过"],
  ["T06", "导出 Excel", "GET /m5/loss/export-compare?ym=2026-11", "下载 Excel 文件", "HTTP 200，23,893 字节", "通过"],
  ["T07", "操作留痕", "查询 infra_api_access_log", "查询与导出均留痕", "export-compare 1 条（用户 283）、dashboard 2 条", "通过"],
  ["T08", "越权拦截", "调用无权限标识的接口", "返回 403 没有该操作权限", "code=403", "通过"],
  ["T09", "模拟数据同步", "POST /m5/loss/sync（mock 通道）", "覆盖写入并登记批次", "batchNo=MOCK20261212173622，2,766 行", "通过"],
  ["T10", "SAP 通道未配置", "m5.data-source=sap 后 POST /sync", "给出明确配置提示，不抛 500", "code=1020004000，提示填写 m5.sap.url", "通过"],
  ["T11", "配置维护权限", "DELETE /m5/config/target/delete?id=999999", "权限通过，返回业务错误（目标值不存在）", "code=1020002000", "通过"],
  ["T12", "损耗口径复核", "与甲方 Excel 公式逐项比对", "报废+自动结案差 ÷ 理论消耗", "公式、汇总键、目标值分档均一致", "通过"],
];

const defects = [
  ["编号", "问题", "根因", "处理", "状态"],
  ["D01", "加 @PreAuthorize 后接口必 500", "application.yaml 中 yudao.tenant.enable=false 覆盖了 local 配置，租户上下文为空，Feign 调 system-server 权限接口缺 tenant-id 返回 500", "删除冲突配置，仅在 application-local.yaml 保留 enable=true；接口全部加注解后复测通过", "已关闭"],
  ["D02", "Redisson 报 AUTH 失败", "redis password 配置为空字符串，客户端仍发送 AUTH", "注释 password 行", "已关闭"],
  ["D03", "导入报 udate 超长", "字段长度 varchar(8) 小于实际 10 位", "扩为 varchar(10) 并同步脚本", "已关闭"],
  ["D04", "菜单看不到", "菜单缓存 + 角色未授权", "配置 m5_user 角色后重新登录", "已关闭"],
];

const risks = [
  ["编号", "遗留事项", "影响", "建议"],
  ["R01", "SAP ZPP020 真实接口未提供", "无法验证真实取数", "取得地址/账号后，改 m5.sap 配置与 M5SapClientImpl 协议部分"],
  ["R02", "MES 接口与上下偏光片材料码规则未给", "POL 上下判定当前按描述关键字兜底", "取得规则后替换 resolveCategory 判定逻辑"],
  ["R03", "其余 8 类物料无目标值", "该 8 类只显示实际损耗率，不做超标判断", "由甲方补充目标值后录入目标值配置页"],
  ["R04", "POST 请求体未记入访问日志", "导入内容无法从日志还原", "如需，可在导入接口内追加业务日志表"],
];

const testDoc = newDoc("测试报告", [
  h1("一、测试环境"),
  table([2000, 7500], [
    ["项目", "内容"],
    ["操作系统", "Windows 10 / 11（本地开发环境）"],
    ["运行环境", "JDK 17、MySQL 8.0、Redis、Nacos 2.x、Node + pnpm"],
    ["服务地址", "网关 48080、system 48081、infra 48082、m5 48095、前端 80"],
    ["数据库", "业务库 m5_bom；框架库 ruoyi-vue-pro"],
    ["测试账号", "admin / admin123（超管）、m5demo / admin123（项目角色）"],
  ]),

  h1("二、测试范围"),
  bullet("登录、菜单可见性与接口级权限校验"),
  bullet("数据获取三条通道：模拟数据、Excel 导入、SAP 占位"),
  bullet("损耗计算：清洗、归类、归月、汇总、超标判断"),
  bullet("查询与导出：驾驶舱、对比分析、明细分类合计、Excel 导出"),
  bullet("操作留痕与审计可查"),
  bullet("口径复核：与甲方 Excel 原公式一致"),

  h1("三、用例与结果"),
  table([600, 1500, 2800, 2400, 2400, 600], cases),

  h1("四、缺陷记录"),
  table([600, 1900, 3500, 2900, 700], defects),

  h1("五、遗留问题与风险"),
  table([600, 2600, 3200, 3200], risks),

  h1("六、结论"),
  body("本期功能在本地环境已完整跑通：登录与权限隔离、三通道取数、损耗计算、查询与导出、操作留痕均通过实测。"),
  body("扣除外部依赖项（SAP 真实接口、MES 接口、部分目标值）后，系统具备向甲方演示与阶段验收的条件。"),
]);

// =====================================================================
// 3. 部署文档
// =====================================================================
const envs = [
  ["组件", "版本要求", "端口", "说明"],
  ["JDK", "17", "-", "项目按 JDK 17 编译运行"],
  ["Maven", "3.6+", "-", "后端打包"],
  ["MySQL", "8.0", "3306", "业务库 m5_bom + 框架库 ruoyi-vue-pro"],
  ["Redis", "5.0+", "6379", "缓存与登录态"],
  ["Nacos", "2.x（standalone 可）", "8848", "注册中心与配置中心"],
  ["Node.js / pnpm", "18+ / 8+", "-", "前端构建"],
  ["浏览器", "Chrome / Edge 最新版", "-", "管理后台访问"],
];

const services = [
  ["顺序", "服务", "端口", "启动方式", "作用"],
  ["1", "MySQL", "3306", "系统服务", "数据库"],
  ["2", "Redis", "6379", "redis-server.exe", "缓存"],
  ["3", "Nacos", "8848", "startup.cmd -m standalone", "注册与配置中心"],
  ["4", "system-server", "48081", "java -jar yudao-module-system-server.jar --yudao.captcha.enable=false", "用户、登录、权限"],
  ["5", "infra-server", "48082", "java -jar yudao-module-infra-server.jar", "操作日志、文件、定时任务"],
  ["6", "m5-server", "48095", "java -jar yudao-module-m5-server.jar", "M5 业务服务"],
  ["7", "gateway", "48080", "java -jar yudao-gateway.jar", "统一网关"],
  ["8", "前端", "80", "pnpm dev", "管理后台页面"],
];

const deployDoc = newDoc("部署文档", [
  h1("一、环境要求"),
  table([2000, 2400, 1200, 3600], envs),

  h1("二、数据库初始化"),
  h2("2.1 建库"),
  body("业务数据使用独立库 m5_bom，框架基础数据仍在 ruoyi-vue-pro 库。两个库可部署在同一实例。"),
  code("CREATE DATABASE IF NOT EXISTS `m5_bom` DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_general_ci;"),
  h2("2.2 执行业务脚本"),
  body("脚本位置：yudao-module-m5-server/src/main/resources/sql/"),
  bullet("m5.sql：4 张业务表 + 25 条物料组映射 + 7 条目标值"),
  bullet("m5_menu.sql：菜单 5000-5009（目录、5 个页面、4 个按钮权限）"),
  bullet("m5_role.sql：项目角色 m5_user 与演示账号 m5demo"),
  body("注意：m5_menu.sql 与 m5_role.sql 需在框架库 ruoyi-vue-pro 下执行，m5.sql 在 m5_bom 下执行。"),

  h1("三、关键配置"),
  body("配置文件：yudao-module-m5-server/src/main/resources/application-local.yaml"),
  table([2600, 2800, 3800], [
    ["配置项", "示例值", "说明"],
    ["spring.datasource.master.url", "jdbc:mysql://127.0.0.1:3306/m5_bom?...", "业务库连接"],
    ["spring.redis.host / port", "127.0.0.1 / 6379", "Redis 无密码时 password 行必须注释"],
    ["yudao.tenant.enable", "true", "必须开启，否则接口权限校验会 500"],
    ["yudao.tenant.ignore-tables", "m5_loss_detail 等 4 张", "业务表无 tenant_id，需忽略"],
    ["m5.data-source", "mock / sap", "取数通道"],
    ["m5.sap.url / username / password", "按甲方提供填写", "ZPP020 接口，未填时同步返回明确提示"],
  ]),
  body("另外 application.yaml 中不要再写 yudao.tenant.enable，避免与 local 配置冲突（这是权限 500 的历史原因）。"),

  h1("四、编译打包"),
  code("cd D:\\dev\\yudao-cloud"),
  code("mvn -pl yudao-module-m5/yudao-module-m5-server -am package -DskipTests"),
  body("产物：yudao-module-m5-server/target/yudao-module-m5-server.jar。若打包报 jar 被占用，先停止运行中的 m5-server。"),

  h1("五、启动顺序"),
  table([600, 1600, 900, 4400, 1700], services),
  body("已提供一键脚本（项目目录下 start.ps1），按上表顺序启动并自动跳过已运行的服务："),
  code("powershell -ExecutionPolicy Bypass -File .\\start.ps1"),
  body("提示：脚本需保存为 UTF-8 带 BOM 格式，否则 PowerShell 5 解析中文会报错。"),

  h1("六、网关路由"),
  body("yudao-gateway/src/main/resources/application.yaml 中已新增 M5 路由，路径 /admin-api/m5/** 转发到 m5-server。"),
  code("spring.cloud.gateway.routes: id=m5-admin-api, uri=grayLb://m5-server, Path=/admin-api/m5/**"),

  h1("七、前端部署"),
  bullet("目录：D:\\dev\\yudao-ui-admin-vue3"),
  bullet("安装依赖：pnpm install；开发运行：pnpm dev（默认 80 端口）"),
  bullet("生产构建：pnpm build，产物 dist 交由 Nginx 托管，并将 /admin-api 反向代理到网关 48080"),

  h1("八、部署验证"),
  code("curl http://127.0.0.1:48080/admin-api/m5/loss/dashboard -H \"Authorization: Bearer {token}\" -H \"tenant-id: 1\""),
  bullet("返回值 code=0 且 data 非空，说明网关、鉴权、业务服务、数据库全链路正常"),
  bullet("浏览器访问 http://127.0.0.1 ，用 m5demo / admin123 登录，左侧应只出现 M5-BOM 损耗判断"),
]);

// =====================================================================
// 4. 运维手册
// =====================================================================
const sop = [
  ["步骤", "操作", "入口", "说明"],
  ["1", "确认取数通道", "GET /m5/loss/data-source", "mock 为演示数据，sap 为真实接口"],
  ["2", "同步数据", "POST /m5/loss/sync", "覆盖写入明细并登记批次号"],
  ["3", "执行计算", "POST /m5/loss/calc", "回填类别、尺寸、归属月份"],
  ["4", "查看结果", "数据驾驶舱 / 对比分析 / 明细分类合计", "超标项标红"],
  ["5", "导出留档", "对比分析页导出", "导出行为自动留痕"],
];

const issues = [
  ["现象", "可能原因", "处理办法"],
  ["登录后接口 500，日志提示 CommonResult.checkError", "租户开关被关掉，权限 RPC 缺 tenant-id", "确认 application.yaml 无 yudao.tenant.enable=false，local 中为 true，重启 m5-server"],
  ["Redisson 报 ERR Client sent AUTH", "Redis 无密码但配置了空 password", "注释 application-local.yaml 中 redis password 行"],
  ["接口返回 503 Unable to find instance", "服务未注册或启动未完成", "等 10-30 秒；查 Nacos 服务列表；必要时重启该服务"],
  ["打包报 Unable to rename jar", "jar 被运行中的进程占用", "先停止对应端口进程再打包"],
  ["登录后看不到 M5 菜单", "菜单与权限有缓存", "退出重新登录；或确认角色已勾选 M5 菜单"],
  ["导入报 Data too long", "字段长度小于实际数据", "按脚本将 udate 等字段扩为 varchar(10)"],
  ["导出文件打不开", "下载被中断或权限不足", "确认返回 200 且文件大小>0；403 时检查 m5:loss:export 权限"],
];

const omDoc = newDoc("运维手册与操作 SOP", [
  h1("一、系统概览"),
  table([2000, 3000, 4000], [
    ["项目", "内容", "说明"],
    ["业务服务", "m5-server（48095）", "M5 业务逻辑与接口"],
    ["框架服务", "system 48081 / infra 48082", "用户权限与日志，不可缺"],
    ["网关", "gateway 48080", "统一入口"],
    ["业务库", "m5_bom", "4 张表：明细、映射、目标值、批次"],
    ["框架库", "ruoyi-vue-pro", "用户、角色、菜单、访问日志"],
    ["日志", "%USERPROFILE%\\logs\\m5-server.log", "业务服务运行日志"],
  ]),

  h1("二、日常巡检"),
  bullet("端口存活：3306 / 6379 / 8848 / 48080 / 48081 / 48082 / 48095 / 80"),
  bullet("Nacos 服务列表：system-server、infra-server、m5-server、gateway 均为健康实例，无残留死实例"),
  bullet("接口健康：GET /admin-api/m5/loss/dashboard 返回 code=0"),
  bullet("数据量核对：select count(*) from m5_bom.m5_loss_detail 与最近批次 total_rows 一致"),

  h1("三、启停与重启"),
  body("启动：在项目目录执行 start.ps1，自动按序拉起并跳过已运行服务。"),
  body("单个服务重启（以 m5-server 为例）："),
  code("$p = Get-NetTCPConnection -LocalPort 48095 -State Listen; Stop-Process -Id $p[0].OwningProcess -Force"),
  code("java -jar D:\\dev\\yudao-cloud\\yudao-module-m5\\yudao-module-m5-server\\target\\yudao-module-m5-server.jar"),
  body("注意：不要同时运行两个 m5-server 实例，避免 Nacos 出现重复实例导致 RPC 打到旧节点。"),

  h1("四、月度数据同步 SOP"),
  table([700, 2600, 3000, 2700], sop),
  body("建议每月初执行一次同步与计算，并在对比分析页导出存档；导出记录可在访问日志中追溯。"),

  h1("五、备份与恢复"),
  code("mysqldump -uroot -p --single-transaction m5_bom > m5_bom_20261212.sql"),
  code("mysql -uroot -p m5_bom < m5_bom_20261212.sql"),
  body("建议每周全量备份一次业务库；导入新批次前可先做一次备份，便于回滚。"),

  h1("六、审计与留痕"),
  body("查询与导出操作记录在框架库 infra_api_access_log，可按 URL 或用户筛选："),
  code("SELECT user_id, request_url, request_params, duration, result_code, begin_time"),
  code("FROM `ruoyi-vue-pro`.infra_api_access_log WHERE request_url LIKE '%/m5/%' ORDER BY id DESC;"),
  bullet("记录内容：操作人、IP、请求方法、URL、查询参数、耗时、结果码、起止时间"),
  bullet("不记录 POST 请求体，避免大批明细写入日志表"),

  h1("七、常见问题处理"),
  table([2600, 3000, 3400], issues),

  h1("八、联系人"),
  body("系统开发与运维：项目组；甲方业务口径：待指定（SAP/MES 接口与目标值确认）。"),
]);

// =====================================================================
// 5. 演示与验收走查清单
// =====================================================================
const demoSteps = [
  ["步骤", "操作", "看什么 / 讲什么", "通过标准"],
  ["0", "启动环境：start.ps1", "8 个服务依次拉起，Nacos 无重复实例", "访问 http://127.0.0.1 能打开登录页"],
  ["1", "用 m5demo / admin123 登录", "左侧只有「M5-BOM 损耗判断」，无其他 28 个框架模块", "菜单只有 5 个页面"],
  ["2", "打开数据驾驶舱", "整体损耗率、超标项数量、月度趋势、类别排行", "数字与测试报告一致（0.3023%）"],
  ["3", "进入对比分析", "按类别/尺寸/厂别/机种筛选，超标行标红", "切换筛选条件结果随之变化"],
  ["4", "打开明细分类合计", "组件编码 + 机种维度的汇总", "行数与汇总口径可解释"],
  ["5", "进入物料组映射 / 目标值配置", "25 条映射、7 条目标值（POL 按 320 分档）", "可增删改，保存后生效"],
  ["6", "点导出对比分析", "浏览器下载 Excel", "文件可正常打开，列与页面一致"],
  ["7", "查留痕（数据库）", "infra_api_access_log 中出现本次查询与导出", "能看到用户、时间、URL、参数"],
  ["8", "说明权限粒度", "查询/计算/导入/导出/配置各有独立权限标识", "缺权账号调用返回 403"],
];

const demoCheck = [
  ["检查项", "命令 / 位置", "期望"],
  ["端口存活", "3306 / 6379 / 8848 / 48080 / 48081 / 48082 / 48095 / 80", "全部 LISTEN"],
  ["接口可用", "GET /admin-api/m5/loss/dashboard", "code=0"],
  ["取数通道", "GET /admin-api/m5/loss/data-source", "type=mock（演示）/ sap（真实）"],
  ["数据量", "select count(*) from m5_bom.m5_loss_detail", "与最近批次 total_rows 一致"],
  ["留痕可写", "infra_api_access_log 最近 5 条", "有本次演示记录"],
];

const demoFaq = [
  ["甲方可能问", "建议回答"],
  ["数据是哪来的？", "当前演示用与 ZPP020 同结构的模拟数据（2,766 行，含边界场景）；接口地址与账号到位后切配置即可接真实数据"],
  ["损耗率怎么算的？", "（报废总量 + 自动结案差总量）÷ 组件理论消耗总量，与贵司 Excel 原公式一致；分母为 0 显示短横线"],
  ["没分类/未结案怎么处理？", "未分类单独计数不参与类别对比；未结案单独隔离，不进入损耗率分子"],
  ["能不能按机种、厂别分开看？", "可以，对比分析支持类别×尺寸×厂别×机种组合筛选，也可只导出某一维度"],
  ["操作能追溯吗？", "每次查询与导出都写入访问日志，含操作人、IP、参数、耗时与结果"],
  ["什么时候能接真实接口？", "拿到 ZPP020 的地址/账号/测试环境后，改配置并调整客户端协议，业务代码不动"],
];

const demoDoc = newDoc("演示与验收走查清单", [
  h1("一、演示前检查"),
  table([2400, 4600, 3200], demoCheck),

  h1("二、演示步骤（约 15 分钟）"),
  table([600, 2400, 3800, 3000], demoSteps),
  body("建议顺序：先讲业务痛点（Excel 手工算、口径不统一），再按上表演示，最后回到驾驶舱做总结。"),

  h1("三、验收条款对照"),
  table([3800, 3000, 2600], [
    ["RFQ 验收条款", "演示位置", "当前状态"],
    ["MES/SAP 数据自动获取并整合", "步骤 0-2（通道与数据）", "部分满足，接口待甲方提供"],
    ["中间表按明细分类合计构建", "步骤 4", "已满足"],
    ["网页端按物料类别、时间范围筛选", "步骤 3", "已满足"],
    ["时间跨度查询、按月累加、全年可查", "步骤 2-3", "已满足"],
    ["对比分析结果正确、突出差异", "步骤 3", "已满足"],
    ["面向领导展示、细节可自行查询", "步骤 2 与权限隔离", "已满足"],
    ["查询、导出全程留痕", "步骤 7", "已满足"],
  ]),

  h1("四、演示后收尾"),
  bullet("截图留存：驾驶舱、对比分析（含标红行）、导出文件"),
  bullet("导出本次留痕记录，作为验收证据附件"),
  bullet("记录甲方新增口径问题，回到《数据清洗与口径确认清单》补充确认"),

  h1("五、常见提问应答"),
  table([3000, 6400], demoFaq),
]);

// =====================================================================
const jobs = [
  [apiDoc, OUT + "接口文档.docx"],
  [testDoc, OUT + "测试报告.docx"],
  [deployDoc, OUT + "部署文档.docx"],
  [omDoc, OUT + "运维手册与SOP.docx"],
  [demoDoc, OUT + "演示与验收走查清单.docx"],
];

Promise.all(jobs.map(([doc, path]) => Packer.toBuffer(doc).then((b) => fs.writeFileSync(path, b))))
  .then(() => console.log("DONE"))
  .catch((e) => { console.error(e); process.exit(1); });
