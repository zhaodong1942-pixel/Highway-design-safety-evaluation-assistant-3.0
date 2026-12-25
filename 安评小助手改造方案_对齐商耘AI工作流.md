# 安评小助手改造方案：对齐商耘AI 报告工作流参考结构

> 参考结构：商耘AI 五阶段工作流（2026-11-30 逆向分析 + 编辑页截图）
> 改造对象：`C:\Users\49229\WorkBuddy\安评小助手-v2\报告编制小助手`（原项目 WorkBuddy/桌面副本已退役为只读参考，见 §〇-b）
> 日期：2026-11-30 ｜ 状态：**P0-1/2/3 已实施并验证**（提交 f07ed59 → 75c09dd，见 §七 实施记录；未 push，推送由项目负责人决定）

## 〇、版本基线与独立项目决策（2026-11-30 补）

### 基线
- 本地**非 git 管理**（有 .gitignore/.gitattributes 但无 .git），**无分支/提交号可指**。
- 代码真理源 = `C:\Users\49229\WorkBuddy\Highway-design-safety-evaluation-assistant\报告编制小助手`（main.py / config.py 最后修改 2026-08-25 08:47-08:50）。
- 另有桌面部署副本 `Desktop\公路项目安全性评价报告编制助手\03创建专家\报告编制小助手`，由 `sync_to_8015.py` 推送（Aug 25 v3），两副本 main.py **已有差异**。
- GitHub 远端（zhaodong1942-pixel/…）页面 404，无法对齐远端提交。
- **基线动作**：改造第一步在新项目目录 `git init` + 初始提交，此后所有改动可回溯。

### 独立项目：可以，原项目零影响
应用自包含（本地 FastAPI + 原生前端，无外部服务），整目录复制即可。新位置建议 `C:\Users\49229\WorkBuddy\安评小助手-v2\`。

**必须保持不变：**
1. 目录结构：`backend/`（main.py 依赖 `sys.path=BASE`；skills/ 自包含）、`frontend/`（由后端托管 /static）
2. `config.py` 结构：UPLOAD_SUBDIRS 四分类、冻结态路径重定向逻辑、HOST
3. 依赖：共用托管 venv `%USERPROFILE%\.workbuddy\binaries\python\envs\default`（requirements.txt 锁 7 包版本；**只读复用，不卸装不升级**——venv 是两项目共享的）
4. 冻结打包链：build.spec / ensure_assets.py
5. data/ 会话协议（meta.json 字段、chapters_ready 缓存、upload_version）

**必须迁移/修正（config.py 的 BASE_DIR/../../ 外部路径，复制后即失效）：**
1. `DEFAULT_TEMPLATE` → `../../02通用模板/公路施工图设计安全性评价--通用模版.docx`
2. `GOLDEN_CH1_3` / `GOLDEN_CHAPTERS`（9 个 golden md）→ `../../04报告编制/md文件/`
   ⚠️ 实测发现：这两组资源实际都在桌面副本旁（`Desktop\公路项目安全性评价报告编制助手\02通用模板、04报告编制`），WorkBuddy 开发副本的这两条路径**当前就已失效**（模板回退 from_scratch、MDSS 校验静默跳过）。独立项目应把资源**复制进项目内**（如 `assets/`、`golden/`），顺带修复此隐患。
3. `PORT 8015 → 8016`（原项目随时重启会占 8015，需并行运行）
4. 不迁移：`sync_to_8015.py`（路径硬编码指向原项目的发布同步工具）；`data/` 旧会话按需复制 1 个做回归对比。

## 〇-b、基线修正：改用 AtomGit 远端 main 为基线（2026-11-30 二次核实）

- 实际仓库：`https://atomgit.com/gcw_zj9pbZT0/Highway-design-safety-evaluation-assistant`（GitHub 404 系记忆错误，实际托管在 AtomGit）
- 远端状态：唯一分支 `main`，HEAD `f60fabc`（2026-09-16，第5章口径整改+PWA工具链+调用指南9.0），**无任何 tag/发布版**
- 远端比本地 WorkBuddy 副本（8/25）**新**；已验证本地关键修复均在远端（`skill_failed_msgs`、`template_fill_docx`）；远端还多出 `pwa/`、`tools/`、skills/ref_* 等
- **结论：以远端 main HEAD 为基线可行且推荐**——完整 clone 到独立新项目目录，在 f60fabc 打 tag `baseline-20260916` 后动工
- 仍需迁移的资产（仓库 .gitignore 排除）：02通用模板 docx、04报告编制 golden md、可选 data 回归会话
- 无 LICENSE 文件；仓库为本人的则无约束，建议后续补 LICENSE
- 本地 WorkBuddy 副本与桌面副本就此**退役为只读参考**，避免三处分叉

## 一、现状 vs 目标结构对比

| 参考阶段 | 商耘AI 实现 | 小助手现状 | 差距评估 |
|---|---|---|---|
| ① 数据输入 | 报告类型/阶段选择 + 文档解析 | 4 类文件上传（template/data/spec/skill）+ 10 项表单（含 `eval_stage`/`design_stage`）+ 自动解析摘要 | **已对齐**。表单字段覆盖参考结构的 reportType/reportForm；无需登录/额度（本地单机） |
| ② 大纲整理 | 目录树可视化、可增删拖拽 | 模板章节树仅解析不可见，固定 12 章 | **部分差距**。缺目录树 UI；但安评章节结构由 JTG B05 固定，**不应增删章节**（见三-2） |
| ③ 内容生成 | 单章/整本两种生成 + 300ms 轮询进度 + 失败重试 | 整本同步一次性生成；`GEN_MAP` 每章独立函数；`chapters_ready` 缓存 + `upload_version` 失效机制；技能失败有回退和错误上报，但**无重试入口** | **主要差距**：缺单章重生成、缺真实进度轮询（→ P0-1/P0-2 已补齐，技能单章调用留 P1） |
| ④ 审核修改 | 编辑器内改写 + 自动保存 + 引用/配图 | **完全缺失**：生成后只能下载，无法在线改 | **最大差距**：需补章节预览/编辑/保存（→ P0-3 已补齐；自动保存刻意不做，保留显式保存+未保存保护） |
| ⑤ 输出交付 | Word 导出 | docx + 全文 md + 分章 ZIP，三级模板回退 | **已超出参考结构**，保持不动 |

### 交互流程对比

- 商耘AI：生成任务化（立即返回）→ 前端 300ms 轮询进度 → 完成回填 → 编辑 → 导出
  （小助手实现取 **1s 轮询**，见 P0-1 清单；本地单机无压力，1s 足够且省请求）
- 小助手现状：前端同步阻塞等待 `generate_chapters` 返回（可能数分钟），进度条是**本地模拟**——后端 `meta.progress / progress_ratio` 字段已存在但**无人消费**

### 数据字段对比

| 商耘AI | 小助手对应 | 说明 |
|---|---|---|
| reports/{id} | `meta`（status/project_name/form/output） | 结构等价 |
| reportDirectory/tree | `CHAPTERS`（chapters.py 硬编码 12 章） | 固定结构，等价 |
| reportChapterContent + 状态 | `chapters_ready {no: {ok,title,path,skill,edited}}` + 顶层 `skills_failed_msgs` | 「已编辑」「失败原因」粒度状态已补齐（P0-2/3） |
| progress 轮询 | `meta.progress / progress_ratio`（已有，未消费） | 只差前端轮询 |

## 二、具体修改清单

### P0-1 生成任务化 + 进度轮询（对齐参考结构 ③）

- **backend/main.py**：`generate_chapters` 改为**后台线程执行**，请求立即返回 `{status:"started"}`；`assemble_docx`、`generate` 保持同步（耗时短）。新增 `_GENERATING_PIDS` 内存集合防重复提交（重复提交返回 409 `{"status":"busy"}`）。
- **backend/main.py**（启动恢复）：启动时扫描 `status=="generating"` 的会话标记为 `error`（progress="上次生成中断"），避免强杀后永久卡死（详见 §六-5）。
- **frontend/js/app.js**：点击「分章 Markdown」后 `setInterval` 轮询 `/api/project/{pid}`（每 1s），用 `progress_ratio` 驱动真实进度条，`status=="chapters_ready"` 时停止并刷新章节列表。
- 复用：`storage.set_meta(progress, progress_ratio)`、`_prepare_context`、`chapters.generate_all` 全部不动。
- ⚠️ 顺手修复隐患：`storage._save_meta` 加 `threading.Lock`（后台线程 + 轮询并发写 meta 必须加锁，现状无锁）。

### P0-2 单章重生成（对齐参考结构 ③ 的失败重试）

- **backend/main.py** 新增 `POST /api/generate_chapter`（Form：`pid`、`no`、`form_json`）：
  1. `_prepare_context(pid, form)` 重取上下文（表单优先合并，逻辑与现有完全一致）
  2. 调 `chapters.GEN_MAP[no]` 生成单章 → 写回 `md/` 目录（分支写法同 `generate_all`：4/6/11 章带 `v85_result`，12 章多 `out_md_dir`）
  3. **`set_meta` 单条更新 `chapters_ready[no]`**（保留其他章缓存不动，**不改 `chapters_version`**，不影响 stale 判定），返回 `{status:"ok", no, file}`
  4. 边界：`no` 不在 1~12 或该章未生成分章 → 400
- **backend/engine/chapters.py**：仅导出 `GEN_MAP` 与 `CHAPTERS`（已存在，零改动）；技能脚本单章调用列为 P1 可选（`skills_runner.run_all` 目前只支持整批）。
- **frontend**：目录树每章加「重新生成」按钮（标注内置引擎口径）；失败章（`skills_failed_msgs` 有值）高亮并显示原因（字段已有）。

### P0-3 章节在线编辑（补齐参考结构 ④ 审核修改）

- **backend/main.py** 新增：
  - `GET /api/chapter/{pid}?no=X`：读 `md/第X章_xx.md` 返回 `{no, title, content, edited, skill}`
  - `POST /api/save_chapter`（Form：`pid`、`no`、`content`）：写回 md 文件；`chapters_ready[no].edited=true`；**不改 `upload_version`**（编辑不应触发 stale，资料没变）
- **frontend**：点目录树章节点 → 右侧显示 textarea 预览/编辑 → 「保存」按钮。保存前前端轻校验：章标题行不可删、表格行数变化时提示确认。
  ⚠️ 实测标题行格式不统一：技能章为「## 6 路侧」、内置章为「## 概述」，纯「## 第X章」校验会误拦所有章——需兼容三种 H2 形态（章号开头 / 第N章 / 章标题）。
- 兼容关键：`assemble_docx` 本就直接读 md 文件，**编辑写回后无需任何后端改动即可生效**；若该章曾由技能生成，编辑后 `edited=true` 供前端区分展示。
- ⚠️ 写入必须先归一换行（`\r\n`/`\r` → `\n`）：浏览器 multipart 提交会把 textarea 的 LF 规范化为 CRLF，Windows 文本模式写入会变成 `\r\r\n`，文本模式读回时换行翻倍（2026-11-30 实测踩坑，已修，见 §七）。

### P1-1 目录树面板（对齐参考结构 ②，仅可视化）

- **frontend/index.html + app.js**：左侧新增目录树面板（12 章列表），每章显示状态徽标：`✓技能 / ✓内置 / ✗失败 / ✎已编辑 / …未生成`。点击即 P0-3 的编辑视图。
- 纯前端改动；不引入任何框架，沿用现有原生 JS + style.css。

### 明确不做的（与参考结构的刻意偏离）

1. **大纲增删/拖拽**：安评报告章节结构由 JTG B05-2015 与模板填空法强耦合（技能按章号映射、docx 填空按固定章定位），放开增删会破坏全链路。固定 12 章是正确设计。
2. **登录/额度/多用户**：本地单机工具，无此需求。
3. **AI 图片生成 / RAG 知识库**：小助手的"智能"来自内嵌规范模型（V85/rules/calcs），不是 LLM 调用，无对应物。
4. **Module Federation / 微前端**：单页面应用规模不需要，避免引入无关依赖。

## 三、关键逻辑变更汇总

| # | 变更 | 文件 | 复用的现有逻辑 |
|---|---|---|---|
| 1 | 生成后台化 + 前端轮询 | main.py / app.js | meta.progress 字段、chapters_ready 缓存 |
| 2 | meta 写入加锁 | storage.py（+3 行） | 现有 _save_meta |
| 3 | 单章重生成 API | main.py（+1 endpoint） | _prepare_context、GEN_MAP；**缓存用 set_meta 单条更新，不走 set_chapters_ready（其会全量重建并重置 chapters_version）** |
| 4 | 章节读/编辑/保存 API | main.py（+2 endpoint） | md 文件即真相源（文件写回即可） |
| 5 | 目录树 + 编辑器 UI | index.html / app.js / style.css | 现有 project_status 数据、skills_failed_msgs |

## 四、需保持兼容的功能（回归红线）

1. **两阶段 API 签名不变**：`/api/generate_chapters`、`/api/assemble_docx` 的请求/响应字段（前端旧逻辑、sync_to_8015、调用指南文档都依赖）
2. **缓存失效机制**：`upload_version` / `chapters_version` / `stale` 判定；上传新资料 → 409 提示重生成的行为
3. **三级模板回退**：填空法 → 重建法 → 从零构建，`template_mode` 上报
4. **技能回退与错误上报**：`skills_used / skills_failed / skills_failed_msgs` 字段语义
5. **MDSS 一致性校验**：golden 比对逻辑及其在 ch_results 中的 `consistency` 字段
6. **下载 API**：`kind=docx|full_md|chapter` 三种取法
7. **旧会话数据**：`data/<pid>/meta.json` 无新字段时全部按缺省值处理，不报错
8. **一键生成路径**：`/api/generate`（两阶段合一）保留原同步行为

## 五、验证检查点（改造完成逐项打勾）

1. [ ] 启动 bat → http://127.0.0.1:8016 首页正常，`/api/health` OK
2. [ ] 上传 data 文件 → parse 摘要正常返回（原行为不变）
3. [ ] 「分章 Markdown」点击后**立即返回**，进度条按 `progress_ratio` 真实推进，完成后 12 章列表刷新
4. [ ] 生成期间重复点击生成按钮 → 被拒绝（防重复提交生效）
5. [ ] 章节列表显示每章状态徽标（已编辑/内置；失败章红色高亮+原因）——P0 口径；目录树面板含「技能/未生成」徽标为 P1-1
6. [ ] 对第 6 章单独重生成 → 仅第 6 章文件更新（其余章 mtime 不变），耗时明显小于整本
7. [ ] 编辑第 5 章保存 → `GET /api/chapter` 回读一致 → assemble_docx 生成的 docx 中体现修改（映射通道验证：表格数值编辑进 docx；自由文本段不进 docx 为填空法既有口径）
8. [ ] 编辑后 assemble **不报 409**（upload_version 未变）；上传新资料后 assemble **报 409**（stale 生效）
9. [ ] 保存时删除章标题 → 前端拦截提示；表格行数变化 → 确认弹窗
10. [ ] 旧会话（改造前生成的 data 目录）打开不报错，下载历史 docx 正常
11. [ ] 并发场景：生成进行中另一标签页轮询 project 状态，meta 读写无异常（锁生效）
12. [ ] 回归通过（仓库 `tools/` 无 run_regression.py，暂以 playwright 端到端脚本替代；如需固化再补脚本）

## 六、风险与注意事项

1. **并发写 meta**（中）：后台线程 + 多标签页轮询会并发读写 `meta.json`。必须加锁（P0-1 内含），否则偶发 json 损坏导致会话丢失。
2. **用户编辑破坏 md 结构**（中）：docx 填空法对 md 的章标题/表格格式有假设。轻校验只能挡住明显破坏；极端情况仍走「填空失败→重建→从零」回退链，不会中断，但格式会降级。建议在 UI 提示"修改表格结构前先备份分章 ZIP"。
3. **单章重生成的上下文一致性**（低）：重跑 `_prepare_context` 会重新解析全部资料 + 重算 V85，与整本生成口径完全一致；代价是单章重生成也要几秒解析时间（可接受，不为此新增解析缓存）。
4. **技能单章调用缺失**（低）：P0 版单章重生成走内置生成器（无技能脚本），结果可能比整本生成的技能版略简。前端在按钮上标注「内置引擎重生成」，P1 再补 `skills_runner` 单章入口。
5. **线程化后的状态边界**（低）：进程被强杀时 meta 可能停在 `generating`。启动时扫描：`status=="generating"` 的会话标记为 `error`（progress="上次生成中断"），避免永久卡死。
6. **Windows 路径/编码**（低）：新 API 写文件全部沿用现有 `encoding="utf-8"` + `os.path.join` 惯例，不引入 pathlib 重构。

## 七、实施记录（2026-11-30，P0 全部完成）

| 提交 | 内容 |
|---|---|
| `f07ed59` | P0-1 生成任务化 + storage 读写锁 + 前端 1s 轮询 + 启动恢复 |
| `b4697bc` | P0-2 单章重生成 + 失败章高亮（/api/project 增量返回 skills_failed/skills_failed_msgs） |
| `ce421e6` | P0-3 章节在线编辑（GET /api/chapter、POST /api/save_chapter） |
| `823b320` | 会话续用（?pid= → 最近有成果会话 → 新建；表单回填）+ 轮询连续失败 10 次提示「服务连接中断」+ 健康点 5s 刷新 |
| `75c09dd` | UI 对齐工作流：章节工作台（✎ 编辑入口、已编辑/内置徽标）、结果区状态标题、编辑器未保存保护（脏标记/切换 confirm/beforeunload）、步骤条 4→5 步（补「审核编辑」） |
| `d1b7357` | fix(P0-3)：浏览器保存换行翻倍（multipart CRLF × Windows 文本写入 → `\r\r\n`），save_chapter 写前归一换行 |

均提交在分支 `feature/workflow-alignment`（基线 tag `baseline-20260916`，其上另有独立项目化提交 `3f5490f`：模板/golden 入库、端口 8016），**未 push**。13 项验收全部通过（含浏览器端到端回归，console 零报错）。

### 超出原方案范围、实施中新增

- 会话续用与「新建会话」出口（原方案每次打开页面新建空白会话，历史成果不可见）
- 轮询失败超时提示（原方案失败静默，服务被停会永远停在「生成中」）
- 编辑器未保存保护、状态徽标、结果区状态标题（§三 #5 的「目录树 UI」以工作台形式部分落地）
- 换行规范化修复（§六-2 未预见）

### 遗留 / 待办

- P1-1 目录树面板与技能单章调用（`skills_runner` 单章入口）——动工前需补验收标准（P1-1 现无检查点）
- §六-2 的「修改表格结构前先备份分章 ZIP」UI 提示未做（现有确认弹窗已提示表格联动风险，算部分覆盖）
- 商耘AI 参考结构原始材料（逆向分析、截图）未归档，参考侧无法独立复核；requirements.txt 的 7 包锁定版本未在方案列出，核对「不升级」时需查文件
- `data/` 下 2026-11-30 的测试会话（冒烟/回归产物）待清理
