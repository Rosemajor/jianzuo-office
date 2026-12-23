# 简作 Office

无广告、本地优先的桌面办公套件：一份轻量的 Windows 桌面应用，覆盖文字、表格、演示、PDF 与 Markdown，
所有文档都在本机处理，不需要账号、不上传云端、不内置任何广告或遥测。

当前版本：1.0.0（MIT 开源协议）。

## 应用截图

以下截图均使用内置的虚构示例数据，不代表任何真实文档。

| 工作台 | 文字 |
| --- | --- |
| ![工作台](docs/screenshots/01-home.png) | ![文字文档](docs/screenshots/02-writer.png) |
| **表格** | **演示** |
| ![电子表格](docs/screenshots/03-sheet.png) | ![演示文稿](docs/screenshots/04-slides.png) |
| **PDF 阅读** | **Markdown** |
| ![PDF 阅读](docs/screenshots/05-pdf.png) | ![Markdown](docs/screenshots/06-markdown.png) |

## 功能特性

### 文字（Writer）
- 撤销 / 重做、正文 / H1–H3 / 引用段落样式、字体字号、颜色高亮、四种对齐、项目与编号列表
- 插图、表格、分页符、分割线、超链接、日期、查找替换
- 纸张尺寸 A4 / Letter、页面方向、页边距三档、页眉 / 页脚 / 页码
- 缩放、专注模式、字数统计
- 读写 DOCX，导出 MD / HTML / TXT / PDF

### 表格（Sheet）
- 9 个顶部功能分区：开始 / 插入 / 页面 / 公式 / 数据 / 审阅 / 视图 / 工具 / 高级
- 单元格样式、合并、条件格式、数据验证、批注、筛选与多列排序、删除重复项
- 常用函数库与公式审核，函数实时计算（支持错误传播与惰性分支）
- 图表（柱状 / 折线 / 饼图 / 环形图等）、图片、超链接、冻结窗格、打印区域与标题行
- 读写 XLSX，导入与导出 CSV / TSV / HTML / TXT / XML 等格式

### 演示（Slides）
- 标题页 / 内容页 / 章节页版式、主题切换、切换效果、备注、图片、图表
- 放映模式，导出 PPTX / HTML / TXT / PDF

### PDF
- 翻页、缩放、适合宽度、旋转
- 文本层选字复制、全文查找与计数跳转
- 打印、旋转保存、合并、拆分、删除页面

### Markdown
- 源码 / 分栏 / 预览三种模式，格式化工具条，查找替换，大纲跳转
- 读写 Markdown，导出 HTML / TXT，打印

### 应用能力
- 多文档标签页，切换保留草稿
- IndexedDB 本地草稿自动保存与崩溃恢复，打开过的文件自动进入历史记录
- 拖放打开 DOCX / XLSX / PPTX / PDF / MD / TXT / CSV
- 深浅主题、紧凑布局
- 系统托盘后台常驻：关闭窗口后继续运行，左键单击托盘恢复窗口，右键菜单可打开或真正退出；存在未保存文档时退出前提供「全部保存并退出 / 保留草稿并退出 / 取消」
- 本地 MCP 服务（默认 `http://127.0.0.1:8765/mcp`，仅监听回环地址，Bearer 令牌随启动随机生成），供 MCP 客户端自动化创建与编辑文档；配套 Qoder 插件源码位于 `jianzuo-qoder-plugin/`
- AI 文档助手：在「设置 → AI 模型设置」中填写任意 OpenAI 兼容的 API Base URL、模型名称与密钥；密钥通过系统安全存储加密保存在本机；AI 操作当前文档生成变更方案，预览确认后才会应用，并支持撤回

## 技术栈

- Electron + Vite，原生 JavaScript ES Modules（无前端框架）
- 文档能力依赖开源库：`docx`、`exceljs`、`@e965/xlsx`、`pptxgenjs`、`pdf-lib`、`pdfjs-dist`、`mammoth`、`marked`、`turndown`、`jszip`、`dompurify` 等
- 本地 MCP 服务基于 `@modelcontextprotocol/sdk`

## 下载安装

- 编译好的 Windows x64 版本发布在 [Releases](../../releases/latest)：安装包（Setup，NSIS）、便携版（zip）与 Qoder 插件。
- 便携版解压后直接运行 `简作 Office.exe`；安装包未做代码签名，首次运行可能出现 Windows SmartScreen 提示。

## 快速开始

环境要求：Windows 10/11 x64、Node.js 20+、npm。

```bash
npm install        # 安装依赖
npm run dev        # 开发模式（Vite 开发服务器 + Electron）
npm run build      # 仅构建前端 dist/
npm run dist       # 构建并打包 Windows 安装包（electron-builder，NSIS）
npm start          # 直接运行 Electron（需先 npm run build）
```

## 自动化测试

仓库内置 Node 测试脚本，使用 Electron 远程调试（CDP）驱动真实界面，结果输出到 `test-artifacts/`：

```bash
node scripts/test-formula.mjs                    # 公式引擎单元测试
node scripts/run-cdp-regressions.mjs check       # 全量 CDP 回归
node scripts/run-cdp-regressions.mjs check history,pptx,mcp   # 按子集运行
node scripts/verify-tray.mjs tray                # 托盘后台常驻专项
node scripts/run-reliability.mjs                 # 隐藏重启与草稿恢复可靠性
```

可用子集：`electron`、`history`、`formulas`、`pdf-lazy`、`pptx`、`docx`、`security`、`markdown`、`xls`、`filter`、`sheet-features`、`sheet-ribbon`、`v17-features`、`benchmark`、`mcp`。

## 目录结构

```
assets/                  应用图标
electron/                主进程（窗口、文件读写、导出 PDF、AI、MCP 服务、托盘）
  main.cjs               主进程入口与窗口 / 托盘 / IPC 逻辑
  preload.cjs            contextBridge 预加载脚本
  mcp-server.cjs         本地 MCP HTTP 服务（127.0.0.1 + Bearer 令牌）
  ai.cjs                 AI 接口配置与转发（密钥经 safeStorage 加密）
  replace-file.cjs       原子保存辅助
src/                     渲染层（原生 JS）
  main.js                应用外壳、多标签、草稿、历史、退出确认
  views/                 文字 / 表格 / 演示 / PDF / Markdown / 首页 / 设置 / AI 助手
  lib/                   公式引擎、AI 协议、表格格式、jszip 兼容
  store.js / drafts.js   本地存储与草稿
scripts/                 开发、构建、打包与自动化验收脚本
jianzuo-qoder-plugin/    Qoder 插件源码（MCP 技能）
```

## 隐私说明

- 应用本体不包含任何账号体系、统计上报、广告 SDK 或云端服务地址。
- MCP 服务只监听 `127.0.0.1`，每次启动生成随机访问令牌；无令牌、错误令牌与跨域请求都会被拒绝。
- AI 功能只有在用户自行配置 API 地址、模型与密钥后才会发起网络请求；密钥保存在本机并由系统安全存储加密。
- 文档读写、草稿、历史记录、模板均保存在本机用户目录。

## 开源协议

[MIT](./LICENSE)

简作 Office 是独立开源项目，与 Microsoft Office、WPS Office 等商业产品无关；相关商标归各自权利人所有。
