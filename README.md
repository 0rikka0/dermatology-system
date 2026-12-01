<div align="center">

# 🔬 Dermatology Pathology Reporting System
### 皮肤病理报告全流程系统 (v8.1)

*面向皮肤科病理报告辅助生成、多图自适应排版、高并发归档防竞态与严控输出打印、外部 Word 智能双向同步与外改目录定位、质控审核与审后自动归档、独立免疫组化、四维全态查询与单页打印的本地轻量级开源工作站*

<p align="center">
  <img src="https://img.shields.io/badge/Version-v8.1-2563eb.svg" alt="Version v8.1" />
  <img src="https://img.shields.io/badge/Python-3.8%2B-blue.svg?logo=python&logoColor=white" alt="Python Version" />
  <img src="https://img.shields.io/badge/Platform-Windows%207%20%7C%2010%20%7C%2011-0078D6.svg?logo=windows&logoColor=white" alt="Platform" />
  <img src="https://img.shields.io/badge/Architecture-Local%20Native%20WebUI-orange.svg" alt="Architecture" />
  <img src="https://img.shields.io/badge/Runtime-Portable%20%2F%20Zero--Install-success.svg" alt="Zero Install" />
  <img src="https://img.shields.io/badge/License-MIT-yellow.svg" alt="License" />
</p>

<p align="center">
  <a href="#-系统介绍">系统介绍</a> •
  <a href="#-核心特性">核心特性</a> •
  <a href="#-系统架构与技术栈">系统架构</a> •
  <a href="#-快速开始">快速开始</a> •
  <a href="#-仓库目录结构">目录结构</a> •
  <a href="#-系统详细文档">文档中心</a> •
  <a href="https://github.com/0rikka0/dermatology-system/wiki">技术 Wiki</a> •
  <a href="CHANGELOG.md">更新日志</a> •
  <a href="#-数据脱敏合规声明">脱敏声明</a>
</p>

</div>

---

## 📖 系统介绍

**皮肤病理报告系统（v8.1）** 针对皮肤病理从临床取材送检、患者登记与独立流水取号（支持五类标准前缀：无前缀=普通门诊报告、`B`=病房报告、`L`=分院区门诊报告、`H`=会诊报告、`T`=其他特殊报告）、显微镜摄片命名识别、词库描述与多图排版、**低性能高并发场景下的按患者写锁、严格成品归档与报告输出三栏严控打印保护**、疑难/重切病例上级复核与一键自动归档、全量未归档批量入库、独立免疫组化（IHC）五状态筛选与第二份报告出具、外部 Word 协同修改回写与目录黄色高亮定位、紧凑多列四维全态病历综合查询、既往配置记忆与按需调试日志导出，到 Word COM 仅打第 1 页与患者领取签名单生成等全业务链路定制研发。

系统采用前后端解耦的 **本地原生轻量 WebUI 架构（8 大工作区）**，零外部 CDN 与云端依赖，全部业务数据严格保存于本地工作目录，兼顾极致响应速度、排版精度、数据防损与医疗隐私隔离安全。

---

## ✨ 核心特性

- ⚡ **高并发防竞态归档安全、原子覆写与多报告稳定性架构（v8.0 大版本升级）**
  - **按患者可重入写锁 + 打印/归档独立解耦锁**：后端引入 `patient_write_lock(pathology_no)` 串行化同一患者的所有录入/修改/保存/审核/归档/同步/删除写操作（改号双号有序加锁杜绝死锁、并发重复建档返回 `409`），不同患者间完全并行互不阻塞；Word COM 打印由独立进程级 `_PRINT_COM_LOCK` 串行执行，报告落盘即释放患者锁，杜绝慢打印卡死编辑与归档；
  - **全入口严格成品归档守卫与免疫组化统一**：单份归档、状态弹窗及外改同步彻底移除回退复制 `未归档报告/病理报告录入/` 空白初稿的逻辑，免疫组化归档统一强制校验 `ihc_saved == 1`；若输出文件因外部手工重命名丢失，明确返回含指引文案的 `400` 报错（“若曾手工重命名输出文件，请先重新保存或在综合查询中同步”），绝不静默归档空白报告；状态弹窗修改已归档患者标签时完整保留其第三层成品归档；
  - **原子临时文件覆写与瞬时锁退避重试**：Word 报告生成与文件归档复制（`atomic_copy2_with_backup`）均先写入同目录隐藏临时文件，完整落盘后再触发回收站备份并经 `atomic_replace_with_retry`（短退避重试 5 次应对低配环境杀毒软件/资源管理器瞬时占用）原子替换，中途失败自动清理临时文件保全旧档；
  - **多报告目录批量索引提速（$O(N+M)$）**：新增 `build_work_dir_index()` 与 `get_all_ihc_reports_map()` 消除列表扫描重复扫盘与 N+1 组化查询，500 份归档规模毫秒级响应；
  - **前端无感保存衔接队列、未保存强拦截与原生弹窗统一**：制作、审核、免疫组化统一接入按单患者隔离的 `inFlightSaves` 队列（含跨工作区 `source` 隔离与外改导入暂停确认），允许点击【保存】后顺滑点击【归档】/【完成审核】由前端静默衔接；对未保存改动一律以原生 `alert()` 严格拦截；全站所有错误提示与确认统一调用原生 JS 弹窗，并配合异步请求序号（`photoReqSeq`/`listReqSeq`）、保存后非破坏性刷新与防连点锁，保障低性能环境流畅稳定。
- 🔄 **外部 Word 修改检测、三层隔离双向同步与富文本保留（v6.0 新增）**
  - 系统每次生成或复制报告自动计算路径 **SHA-256 指纹** 存入 `doc_sync_meta`（兼容历史空指纹零误报，自动过滤 `~$` 锁文件）；检测到外部 Word 修改后在界面展示 `⚠️ Word已外改` 徽章，并在查看/编辑/保存/覆盖前触发 `HTTP 409` 拦截提示，由医生确认 **正向导入外部修改** 或 **将外部文件移入回收站备份后覆盖**；
  - 支持 `tables[0]` 12 项字段、`tables[1]` 多位点送检部位、多行正文及签名栏全量逆向解析，配合 **就地局部更新引擎** 原地保留用户在 Word 中添加的文字颜色、高亮样式与审阅批注；
  - 严格隔离 **录入层**、**草稿层（输出/待审核/重切/完成审核）**、**成品层（普通/组化已归档）** 三大层级，组化与普通报告支持公共基础信息跨文档双向同步，并以病理号不匹配拦截错份同步。
- 🛡️ **防静默永删、覆写前回收备份、20 份 WAL 快照与主键唯一归档（v6.0 新增）**
  - 内置 `Send2Trash` + 20s 参数化 PowerShell 回收站双通道；当网络共享盘等环境不支持回收站时 **严禁静默永久删除**，改为抛出明确警报确认框等待人工确认；
  - 全部 Word/Excel 生成、签名单导出、普通/免疫组化归档及重命名移动前统一调用 **先回收旧文件再写入**；每日首次启动及删患前执行 SQLite WAL `backup()` 快照并在 `数据库/backups/` 滚动保留最新 **20 份**；
  - 基于主键 `pathology_no` 唯一匹配管理归档报告（无论立即或延迟重归档、改名/改号），确保 `已归档报告/` 永不遗留旧名重复文件且绝对不触碰 `临床照片/`。
- 🔒 **OS 级无感防多开与后台稳定守护**
  - 集成 `app/instance_lock.py`，结合 **独占端口（`allow_reuse_address=False` + `SO_EXCLUSIVEADDRUSE`）**、**Win32 内核命名互斥体（`CreateMutexW`）**、**`.server_runtime.json` 真实端口追踪** 与 **绕过系统代理 `/api/status` 特征探活** 四步组合防线；
  - 无黑框 `pythonw.exe` 后台运行期间关闭浏览器再次启动时，毫秒级识别既有后台、直接唤起浏览器进入页面并静默退出，绝不重复开启后台进程；支持 `python -m app.instance_lock --stop` 安全关停。
- 📐 **1–9 图自适应排版、签名防溢出与“单页打印保护”**
  - 原生支持 **1 至 9 张** 显微病理照片智能阵列排版，图注与送检部位严格下沉对齐；
  - 锁定 15 磅固定行距并动态适配建议行数（单图 15/10、双图 14/10、三图 15/10、4-6 图 10/6、7-9 图 5/3），签名行采用 Word 左/右制表位及字号微缩自适应（`12pt` 至 `9pt`），确保医生姓名较长时仍稳定收尾于第 1 页；
  - 后台调用 Word/WPS COM 强制 **仅打印法定第 1 页**，第 2 页病史仅留存电子档案。
- 🧪 **独立免疫组化（IHC）五状态筛选、双报告与安全删除（v7.1 升级）**
  - 【免疫组化】患者列表新增筛选下拉框，默认选中 **未创建免疫组化报告**，支持切换 **已创建未保存 / 已保存未归档 / 已归档 / 所有免疫组化相关患者**（配合 `ihc_saved` 状态列准确区分刚创建与已保存草稿，支持旧库自动迁移回填）；
  - 仅标注 `需免疫组化` 的患者原初诊报告按常规流程直接制作、批量归档与打印；
  - 在独立的【免疫组化】模块基于已归档原报告创建第二份副本（复制原报告与病理照片至 `特殊患者归档/免疫组化/`，**不复制临床照片**，且新建前禁止静默覆写已有草稿）；创建时记录独立的 **免疫组化报告生成日期（`ihc_created_date`）**，与免疫组化编辑界面的“报告日期”相互分离；
  - 支持完全独立编辑、保存、归档至 `已归档报告/<原文件名>_免疫组化报告.docx`，或通过红色【删除免疫组化报告】将其移入回收站并清空组化标记恢复普通状态（绝不误删原报告）。
- ⚖️ **待审核/重切等价协同、精细筛选与审后自动归档（v7.1 调整默认视图）**
  - 【报告审核】列表提供 6 项状态筛选，默认选中 **待审核与待重切**（报告与送检日期默认全部），支持按待审核、待重切、已审核未归档、已审核已归档及全部切换；
  - 完全统一 `待审核` 与 `重切` 完成审核流转：点击【完成审核】同时清零两项队列标记、记录原始来源 `approved_from_status` 与 **完成审核日期（`review_completed_date`）**，并弹窗询问是否立即自动归档（点“是”即时归档至 `已归档报告/` 并移入 `完成审核/`；点“否”保留“需重新归档”并在制作区支持单条或全量补归档）；
  - 分流时不复制临床照片，审核区【保存修改并同步草稿】自动回同步新增照片并按草稿同级保真分发同步；修改已归档病例自动置 `archived=2`，支持边保存边点击【一键打印第一页】。
- 🖨 **制作双维筛选、全量未归档一键归档与三栏列表打印（v7.0 升级）**
  - 【报告制作】新增一行正交双下拉 **「制作进度 × 状态标记」状态筛选**（未录入 / 已保存未归档 / 需重新归档 / 已归档 / Word已外改 × 普通 / 待审核 / 待重切 / 免疫组化 / 已完成审核），并在【一键归档今日已保存未归档报告】下方新增【一键归档所有未归档的报告】（弹窗确认后跨日期归档全部已保存未归档、已审核未归档与需重归档报告，自动排除未录入与待审/重切病例）；
  - 【报告输出】物理隔离展示 **常规已归档**、**特殊审核完成**（新增 **完成审核日期** 今日/本周/全部筛选）、**免疫组化已归档**（新增 **组化生成日期** 今日/本周/全部筛选）三栏，默认加载 `报告日期 = 今日` 且默认不勾选“显示需重新归档报告”（仅出正式 `archived=1`）；三栏单条与批量打印（v8.1 升级）统一严格以工作区输出草稿为准（常规/审核仅读 `未归档报告/病理报告输出/`，组化仅读 `特殊患者归档/免疫组化/`，彻底移除已归档与空白录入稿 `word_path` 兜底），打印前双端检测外部 Word 修改、网页未保存内容及输出文件缺失，任意一例命中即整批截断并以原生弹窗提示；
  - 【报告领取签名单】同步生成 Excel 与无空行 Word 签名单，自动推算参考手术日期（周一提交自动跨越周末展开覆盖周五至周日）；
- 🔍 **病历综合查询多列四维升级与系统设置运维工具（v7.3 增强）**
  - 【病历综合查询】新增 **【病理诊断】** 独立查询框（`LEFT JOIN ihc_reports` 同步检索主报告与组化诊断），条件面板升级为紧凑三行多列网格显著减少纵向占屏；将状态筛选扩展为 **「主报告进度 × 审核/重切流转 × 免疫组化 × 外部Word状态」四维正交全态矩阵**（默认与重置均展示所有患者，外改筛选绕过 300 条截断全库重扫，结果列精细拆分渲染复合微标）；保留双日期区间、右上【🔄 刷新列表】、【🏷️ 修改状态】与 `Word已外改` 行【📂 目录】按钮高亮及目录黄色定位；
  - 【系统设置】支持通过 `config_old.json` 持久化记忆并在工作目录、报告医生与审核医生输入框下方提供历史下拉速选；集成 `app/app_logger.py` 纯内存日志缓冲（**正常启停零落盘**，仅崩溃中断或点击【📋 打印日志】时写入 `log/`）；底部右侧新增带未保存提醒的红色【🛑 彻底退出程序】按钮。

---

## 🏗 系统架构与技术栈

```text
+--------------------------------------------------------------------------+
|                          本地 WebUI (客户端呈现层)                        |
|   HTML5 / CSS3 (8 模块响应式布局) + 原生 JavaScript (无外部 CDN 依赖)      |
+--------------------------------------------------------------------------+
                                     │ (HTTP REST API / 127.0.0.1:8765~8774)
                                     ▼
+--------------------------------------------------------------------------+
|                 单实例治理与后端服务层 (Python 3.8+)                      |
|   instance_lock.py (Win32 Mutex + 状态追踪 + 绕过代理探活 + --stop 退出)  |
|   ThreadingHTTPServer (SO_EXCLUSIVEADDRUSE + 按患者写锁 + 独立 COM 打印锁) |
+--------------------------------------------------------------------------+
        │                        │                          │
        ▼                        ▼                          ▼
+--------------------+  +------------------------+  +-----------------------+
|   数据持久层       |  |      文档排版引擎       |  |     系统级交互接口     |
| SQLite 3 (WAL)     |  |  python-docx / OpenXML |  | Send2Trash / PS 回收站 |
| 20份备份 + 指纹列  |  |  逆向解析 / 样式保留   |  | COM Word 单页硬件打印 |
| patients + ihc_reports| | 制表位签名防溢出对齐 | |                       |
+--------------------+  +------------------------+  +-----------------------+
```

---

## 📁 仓库目录结构

```plaintext
dermatology-system/
├── app/                         # 后端核心业务逻辑
│   ├── app_logger.py            # 内存环形日志缓冲、崩溃自转储与手动【打印日志】导出（正常启停零落盘）
│   ├── config.py                # 系统配置及 config_old.json 既往输入历史记忆管理
│   ├── database.py              # SQLite 双表模型 (含 doc_sync_meta 指纹、get_all_ihc_reports_map 批量查询) 与 20 份 WAL 快照轮转
│   ├── doc_generator.py         # Word 报告生成、1-9 图补偿、就地保留样式/批注、制表位签名对齐与隐藏临时文件原子落盘
│   ├── doc_preview.py           # A4 高保真预览引擎与全量结构化逆向解析 (extract_docx_details)
│   ├── instance_lock.py         # OS 级命名互斥体、运行时状态追踪、探活与优雅停止
│   ├── path_manager.py          # 原子覆写与重试、多报告目录索引、防静默永删回收、目录级外改映射与主键唯一归档
│   ├── server.py                # 本地 HTTP 服务 (SO_EXCLUSIVEADDRUSE)、按患者写锁与打印解耦锁、严格归档守卫、409 冲突拦截与 REST API
│   ├── signing_sheet_generator.py # 覆写保护版 Excel + 无空行 Word 签领单（跨周末手术日期计算）
│   └── template_manager.py      # 249 篇病理词库解析与诊断自动合成
├── web/                         # 前端原生 Web 资源
│   ├── index.html               # 八模块交互主界面
│   ├── css/style.css            # 医疗质感高对比度三栏输出、紧凑多列查询网、外改徽章与黄标路径样式
│   └── js/app.js                # 全业务模块交互、单患者保存衔接队列、未保存强拦截、原生弹窗统一与四维查询微标
├── 模板/                        # 标准排版骨架 (1图、2图、3-9图模板与 placeholder.jpeg)
├── 文字模板/                    # 专业病理描述词库 (普通模板.docx + 免疫组化模板.docx)
├── 文档/                        # 系统全景架构、逻辑冲突梳理、SOP 图文操作手册 PDF 与脱敏日志
├── 示例文件/                    # 脱敏虚拟患者成品示例报告与签名单示例
├── 工作目录/                    # 标准运行目录占位骨架 (数据库/backups、已归档/未归档/特殊归档等)
├── scripts/                     # 运维辅助与构建脚本
│   ├── build_standalone_package.py # 一键打包绿色免安装发布版（含 Send2Trash、防多开 .vbs）
│   └── generate_manual_pdf.py   # 编译图文标注版 SOP 操作手册 PDF
├── tests/                       # 自动化功能测试套件
├── main.py                      # 系统主程序入口（集成内存日志、互斥体防多开与无感唤醒）
├── 启动系统.bat                 # Windows 一键启动脚本
├── CHANGELOG.md                 # 精简版版本演进与更新日志 (v1.0 ~ v8.1)
├── requirements.txt             # 源码运行所需第三方依赖
├── .gitignore                   # Git 忽略规则
└── LICENSE                      # 开源许可协议 (MIT)
```

---

## 🚀 快速开始

> [!IMPORTANT]
> **列表找不到患者时的首要排查提示**：如果各模块（录入 / 制作 / 审核 / 免疫组化 / 输出等）对应的患者列表中找不到想找的患者，**首先请排查自己的筛选选项是否正确**（例如报告审核默认只看「待审核与待重切」，免疫组化默认只看「未创建免疫组化报告」），**其次请排查报告日期或送检日期的日期选择**（如制作与输出默认只展示当日记录）。

### 方式一：独立便携版（推荐，适合科室直接使用）
1. 克隆或获取源码后可执行 `python scripts/build_standalone_package.py` 构建免安装便携包，或下载对应发布压缩包；
2. 解压至本地磁盘后，可将包内的 `启动系统(无黑框后台版).vbs` 右键**“发送到 -> 桌面快捷方式”**作为日常唯一入口图标（支持防多开：后台运行中再次双击仅自动打开浏览器，不会多开后台进程）；
3. 也可直接双击 `启动系统.bat` 启动并在默认浏览器打开 `http://127.0.0.1:8765`；需要彻底关停服务时运行 `停止系统.bat` 或执行 `python -m app.instance_lock --stop`。

### 方式二：从源码运行（适合开发者与二次定制）

#### 1. 环境准备
- 操作系统：Windows 7 SP1 / Windows 10 / Windows 11 (64位)
- Python 环境：Python 3.8 及以上版本

#### 2. 克隆仓库与安装依赖
```bash
git clone https://github.com/0rikka0/dermatology-system.git
cd dermatology-system
pip install -r requirements.txt
```

#### 3. 启动与安全停止
```bash
python main.py
# 若需在后台模式下安全停止运行中的本地服务：
python -m app.instance_lock --stop
```

---

## 📖 系统详细文档

系统各业务流程的标准操作规程（SOP）、架构全景、冲突消解机制与历史版本记录已载入以下文档：

- **[项目技术 Wiki](https://github.com/0rikka0/dermatology-system/wiki)**：代码架构、双表状态机、REST API 契约、29 大冲突机制（含 v8.0/v8.1 高并发归档防竞态、原子覆写与严控输出打印守卫）与各版本完整技术实现细节。
- **[皮肤病理报告系统_快速入门操作手册.pdf](文档/皮肤病理报告系统_快速入门操作手册.pdf)**：通俗易懂的 **SOP-01 至 SOP-06 标准操作指南**（聚焦“需要做什么 / 怎么做 / 不能做什么”与五类病理号前缀速查、筛选/日期排查、先保存再归档/手工改名提示、打印前外改与未保存拦截、病理诊断与四维全态查询、外改目录定位与日志导出），附全流程示意图与 WebUI 实景按钮标注截图。
- **[皮肤病理报告系统_系统功能与架构全景手册.md](文档/皮肤病理报告系统_系统功能与架构全景手册.md)**：v8.1 全系统技术架构、高并发防竞态与严控输出打印设计、双表数据字典（含 `review_completed_date`、`ihc_created_date`、`ihc_saved`、`doc_sync_meta` 与 20 份快照）、REST API 契约、内存/按需日志、配置记忆与单实例锁权威参考。
- **[系统逻辑设计与冲突梳理说明.md](文档/系统逻辑设计与冲突梳理说明.md)**：三轨生命周期与 29 大核心业务逻辑/高并发防冲突的详细消解设计。
- **[更新日志 (CHANGELOG.md)](CHANGELOG.md)**：自 `v1.0` 至 `v8.1` 的精简版本演进记录。
- **[源码脱敏处理记录与审核日志.md](文档/源码脱敏处理记录与审核日志.md)**：v8.1 开源版本全要素脱敏合规审核记录。

---

## 🛡 数据脱敏合规声明

本项目源码、文档、截图及示例数据在公开发布前，已根据相关医疗信息安全规范执行了严格的**全要素脱敏处理**：
- **医疗机构与分院**：真实医院与特定分院区名称均已替换为泛化代称（“某三甲医院皮肤科”、“分院区 / 分院”）；
- **医护人员**：真实医生姓名均已替换为标准代称（“张医生”、“李主任”、“王医生”）；
- **患者隐私**：所有示例数据及教程截图中的患者姓名、门诊号、病理号及送检部位均为系统合成模拟数据；
- **元数据擦除**：Office 文档的核心元数据（创建者、最后修改者、本地绝对路径）均已彻底清除重写。

---

## ⚠️ 免责声明与风险告知 / Disclaimer and Risk Notice

> **请在使用本软件前仔细阅读本声明。您下载、安装、运行或以任何方式继续使用本软件，即视为您已阅读、理解并完全接受本声明的全部内容。**
> **Please read carefully before using this software. By downloading, installing, running, or continuing to use this software, you acknowledge that you have read, understood, and agreed to this disclaimer in full.**

### 🇨🇳 中文版

**1. 项目性质**
本项目（以下简称"本软件"）是一个完全开源的研究、学习与测试项目，**不是**经药品监督管理部门或其他监管机构注册、备案、认证或批准的医疗器械、诊断工具或医疗信息系统。本软件**未在成熟的真实医疗环境中经过充分测试和临床验证**，可能存在功能缺陷、逻辑错误、安全漏洞、兼容性问题及未知风险。

**2. 禁止用于临床诊疗**
本软件**不得**作为临床诊断、治疗决策、病理判读、报告签发或任何涉及患者生命健康的医疗活动的依据或工具。本软件产生的任何内容（包括但不限于病理报告、数据记录、统计结果和 AI 辅助输出）均**仅供参考**，不能替代执业医师和专业人员的独立判断。任何将本软件用于真实医疗环境的行为，均由使用者自行决定并**自行承担全部风险和责任**。

**3. 按"现状"提供，不作担保**
本软件按"现状"和"可用"状态提供，开发者**不作任何明示或默示的担保**，包括但不限于适销性、特定用途适用性、准确性、完整性、可靠性、持续可用性和不侵权的担保。

**4. 风险与责任免除**
在适用法律允许的最大范围内，对于因使用或无法使用本软件而产生的任何直接、间接、附带、特殊、惩罚性或后果性损失，软件的开发者、贡献者、维护者及其关联方（以下统称"开发者"）**均不承担任何责任**，包括但不限于：

1. 因输入错误、录入错误、字段错位、模板错误或操作不当造成的信息错误；
2. 文件、病历、图像、报告或其他数据的丢失、损坏、被篡改、泄露或无法恢复；
3. 因软件缺陷、算法偏差或系统故障导致的误诊、漏诊、延误诊疗或错误报告；
4. 病理报告、医疗文书或诊疗结果引发的医疗纠纷、投诉、诉讼、索赔、行政处罚或刑事责任；
5. 违反医疗器械监管、病历管理、个人信息与数据安全、网络安全等法律法规所产生的后果；
6. 因第三方组件、模型、服务、网络环境或硬件所造成的任何损失；
7. 因业务中断、利润损失、声誉损害或其他经济损失。

**5. 使用者的责任**
使用者应自行负责：(a) 评估本软件是否适合其使用目的；(b) 遵守所在地适用的法律法规（包括医疗、数据保护和网络安全）；(c) 对数据进行加密、定期备份和脱敏处理；(d) 取得患者知情同意及必要的授权与伦理审批；(e) 对软件输出进行专业复核。**严禁**在未做完整合规评估和验证的情况下处理真实患者数据。

**6. 赔偿**
若因使用者使用或滥用本软件致使开发者遭受第三方索赔、行政调查或损失，使用者同意在法律允许的范围内对开发者进行赔偿并使其免受损害。

**7. 法律适用的限制**
本声明在适用法律允许的最大范围内有效。若本声明的任何条款依法被认定为无效或不可执行，不影响其他条款的效力。法律强制性规定不可排除的责任，不在免除范围内。

**8. 声明的变更与接受**
开发者有权随时更新本声明而无需另行通知。**继续使用本软件即表示您知晓并接受上述全部风险，并同意本声明的约束。** 如您不同意本声明的任何内容，请立即停止使用并删除本软件。

*本软件的使用同时受所附开源许可证约束；如本声明与许可证存在冲突，以对开发者责任限制更广泛者为准（在法律允许范围内）。*

### 🇬🇧 English Version

**1. Nature of the Project.** This is a fully open-source research, educational, and testing project. It is **NOT** a registered, cleared, certified, or approved medical device, diagnostic tool, or clinical information system. It has **NOT been adequately tested or validated in real clinical environments** and may contain defects, logic errors, security vulnerabilities, and unknown risks.

**2. Not for Clinical Use.** This software must **NOT** be used for clinical diagnosis, treatment decisions, pathology interpretation, issuing reports, or any activity affecting patient health or safety. All outputs are **for reference only** and do not replace the independent judgment of licensed professionals. Any use in a real medical setting is at the user's **sole risk and responsibility**.

**3. "AS IS", No Warranty.** The software is provided "AS IS" and "AS AVAILABLE", without warranties of any kind, express or implied, including merchantability, fitness for a particular purpose, accuracy, completeness, reliability, and non-infringement.

**4. Limitation of Liability.** To the maximum extent permitted by law, the developers, contributors, and maintainers shall **not be liable** for any direct, indirect, incidental, special, punitive, or consequential damages arising from the use of or inability to use this software, including without limitation: (a) input or data-entry errors; (b) loss, corruption, tampering, leakage, or unrecoverability of files, records, images, reports, or data; (c) misdiagnosis, missed diagnosis, delayed treatment, or erroneous reports caused by defects or algorithmic errors; (d) disputes, complaints, lawsuits, claims, penalties, or criminal liability arising from pathology reports or medical documents; (e) violations of medical-device, medical-records, privacy, data-security, or cybersecurity laws; (f) failures of third-party components, models, services, networks, or hardware; (g) business interruption or loss of profits or reputation.

**5. User Responsibilities.** Users are solely responsible for assessing suitability, complying with applicable laws (including healthcare, data-protection, and cybersecurity), encrypting, de-identifying, and backing up data, obtaining patient consent and ethical approvals, and professionally reviewing all outputs. Do **not** process real patient data without full compliance assessment and validation.

**6. Indemnification.** To the extent permitted by law, you agree to indemnify and hold harmless the developers from any third-party claims, investigations, or losses arising from your use or misuse of this software.

**7. Severability.** If any provision is held unenforceable, the remainder stays in effect. Liability that cannot be excluded under mandatory law is not excluded.

**8. Changes and Acceptance.** The developers may update this disclaimer at any time. **Continued use of this software constitutes your acknowledgment and acceptance of all the risks described above.** If you do not agree, stop using and delete the software immediately.

---

## 📜 开源协议

本项目采用 [MIT 许可证](LICENSE) 开源。欢迎自由使用、学习交流与二次开发。
