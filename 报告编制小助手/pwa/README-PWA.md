# 公路项目安全性评价报告编制小助手 · 离线版（Pyodide PWA）

把「FastAPI 后端 + 原生前端」的桌面版改造成**纯前端、浏览器内跑 Python 引擎**的可安装 PWA。
**无服务器、无数据库、不联网**：文件解析（docx/xlsx）、V85 计算、12 章生成、分章技能、Word 合成
全部在浏览器 WASM（Pyodide）内完成，上传文件不出本机。

- 引擎代码：`backend/` **原样复用**（零重写），通过 `py/engine_bridge.py` 适配到浏览器。
- 前端交互：`js/app.js` 与桌面版**逐字节一致**，靠 `js/api-offline.js` 拦截 `/api/*` 转发到 Worker。
- 上游 `backend/` 更新后，一条命令即可同步：`python tools/build_pwa.py`（见 §6）。

---

## 1. 目录结构

```
报告编制小助手/
├── backend/                     # 桌面版引擎（原样，PWA 不改动）
├── frontend/                    # 桌面版前端（app.js 与 PWA 共用）
├── tools/
│   ├── build_pwa.py             # 构建：backend → pwa/py/backend + 重新生成 engine_files.json
│   ├── smoke_pwa.py             # 原生冒烟：不开浏览器验证离线引擎全链路
│   └── security_check.py        # 安全自检：必需资源可达 + 运维文件不可达（双向断言，见 §8.3）
└── pwa/                         # ★ 离线版站点根（整个目录可直接拷贝交付）
    ├── index.html               # 入口页（= 桌面版 UI + PWA 头 + 引擎状态条 + 脚本引入）
    ├── manifest.json            # PWA 清单（可「安装到桌面」）
    ├── sw.js                    # Service Worker（离线缓存 + .wasm MIME 修正）
    ├── icon.svg / icon-192.png / icon-512.png
    ├── css/style.css            # 桌面版样式 + .engine-bar 状态条样式
    ├── js/
    │   ├── app.js               # 桌面版前端逻辑（原样复用，零改动）
    │   ├── api-offline.js       # ★ 离线适配层：拦截 /api/* → Worker RPC；下载链接 → Blob
    │   ├── pyodide_bridge.js    # 主线程 RPC 客户端（Promise 化，字节互通）
    │   └── pyodide_worker.js    # ★ Worker：加载本地 Pyodide + 注入引擎 + 装依赖 + 收 RPC
    ├── py/
    │   ├── engine_bridge.py     # ★ 引擎桥接层：伪 subprocess + 路径重定向 + 中文字体
    │   ├── backend/             # backend/ 原样复制（由 build_pwa.py 生成）
    │   ├── fonts/SimHei.ttf     # 中文字体（第12章运行速度分布图）
    │   └── templates/公路施工图设计安全性评价--通用模版.docx   # 内置通用模板
    ├── pyodide/                 # 本地化 Pyodide 运行时（核心 5 文件 + 14 个 wheel，flat）
    │   └── manifest.json        # 本地化清单（路径 / sha256 / 状态）
    ├── pywheels/                # 纯 Python wheel（本地安装，不连 PyPI）
    │   └── manifest.json        # 安装顺序清单
    ├── engine_files.json        # 引擎源码注入清单（47 个文件，build_pwa.py 生成）
    ├── serve.py / server.js     # 本地静态服务（Python / Node 两种兜底，仅绑 127.0.0.1）
    ├── serve_cloud.py           # 云端/局域网入口（0.0.0.0 + $PORT + keep-alive，见 §8）
    └── 启动离线版.bat            # Windows 一键启动（自动选端口 + 开浏览器）
```

## 2. 运行方式

```bash
cd 报告编制小助手/pwa
python serve.py          # 自动选 8080 起空闲端口并打开浏览器
# 或：任意静态服务器，pwa/ 必须作为站点根
```

Windows 同事最简方式：双击 **`启动离线版.bat`**（无 Python 时自动改用 Node `server.js`）。

- 浏览器要求：**Chrome / Edge / Firefox**。微信内置浏览器不支持 Web Worker + WASM。
- **首开需联网一次**（把 Pyodide 运行时与 wheels 拉进浏览器缓存）；之后刷新、断网均可用。
- 桌面端可用浏览器「安装到桌面 / 添加到主屏幕」，像本地 App 一样启动。

## 3. 离线资源范围与缓存策略

| 资源 | 来源 | 大小 | 缓存策略 |
|------|------|------|----------|
| 应用壳（index/css/js/manifest/图标） | 本地 | < 100 KB | 安装时预缓存（`install` 阶段 `addAll`） |
| `pyodide/` 核心（pyodide.js / .asm.js / .asm.wasm / python_stdlib.zip / lock） | 本地 | ~11 MB | Cache-First |
| `pyodide/` wasm wheel 14 个（lxml、micropip、matplotlib 闭包：numpy/pillow/fonttools…） | 本地 | ~17 MB | Cache-First |
| `pywheels/` 纯 Python wheel 5 个（openpyxl、python-docx、pypdf、et_xmlfile、typing_extensions） | 本地 | ~1 MB | Cache-First |
| `py/` 引擎源码 47 个 + 字体 9.3 MB + 模板 0.9 MB | 本地 | ~11 MB | Cache-First |
| 用户上传文件 / 生成成果 | 浏览器内存（Pyodide MEMFS） | — | 不落盘，刷新即清空 |
| 跨域请求 | — | — | **不缓存**（运行期零第三方 CDN 依赖） |

- SW 策略：**导航 + JS 走 Network-First**（改代码立即生效，离线回退缓存）；**其余静态资源 Cache-First**。
- `sw.js` 会把 `.wasm` 响应头强制改写为 `application/wasm`，兼容把 wasm 返回成 `octet-stream` 的静态托管。
- 整站 38.2 MB，可离线交付；审计脚本结论：无运行期 CDN 引用，14 个 wasm wheel sha256 与 lock 一致。

## 4. 关键配置

| 位置 | 项 | 值 / 说明 |
|------|----|-----------|
| `js/pyodide_worker.js` | `INDEX_URL` | `../pyodide/`（**本地**，非 CDN） |
| `js/pyodide_worker.js` | `CODE_ROOT` | `/pyodide_code`（虚拟 FS 内的引擎根目录） |
| `js/pyodide_worker.js` | `loadPackage([...])` | `micropip`、`lxml`、`matplotlib`（均从本地 `pyodide/` 取） |
| `js/pyodide_worker.js` | 资产注入 | `py/fonts/SimHei.ttf`、`py/templates/*.docx` → 虚拟 FS（模板缺失自动回退从零构建） |
| `pywheels/manifest.json` | 安装顺序 | typing_extensions → et_xmlfile → pypdf → openpyxl → python_docx |
| `py/engine_bridge.py` | 伪 subprocess | 把 `subprocess.run` 替换为进程内「加载脚本 + 注入 argv + 调 main() + 捕获输出」，分章技能因此可用 |
| `py/engine_bridge.py` | 路径重定向 | `DATA_DIR=/pyodide_code/data`；`DEFAULT_TEMPLATE` 指向内置模板；`GOLDEN_*` 置空（无 golden 样例时自动跳过校验） |
| `py/engine_bridge.py` | 中文字体 | 预注册 SimHei 并设置 `plt.rcParams`；`chapters` 内硬编码的 Windows 字体路径查找失败不会覆盖它 |
| `js/api-offline.js` | 端点映射 | health / project / projects / upload / delete_upload / template_preset / project_status / project versions / check / chapter / save_chapter / generate_chapters / generate_chapter / assemble_docx / ai_text / figures / download / version |
| `engine_files.json` | 注入清单 | 47 个引擎文件（`.py` + `docs/*.md`），Worker 按此写入虚拟 FS |

## 5. 与桌面版的功能对照

| 能力 | 桌面版 | 离线版 |
|------|--------|--------|
| 文件解析（docx/xlsx） | ✅ | ✅ python-docx / openpyxl（WASM） |
| V85 运行速度计算 | ✅ | ✅（实测 v85_ok=true） |
| 12 章生成 + 分章技能（5~10、1~3、11） | ✅ | ✅ 进程内调用，实测命中第 1/2/3/5/6/7/8/9/10/11 章 |
| Word 模板基底合成 | ✅ | ✅ 内置通用模板，`template_mode=template` |
| 第12章运行速度分布图 | ✅ matplotlib | ✅ 本地化 matplotlib + SimHei 中文出图（4 张 PNG） |
| 会话持久化 | 服务端 `data/` 目录 | ⚠️ 内存态：**刷新页面需重新上传**（极简基线，刻意不做 IndexedDB 持久化） |
| 第1~3章 golden 一致性自检 | ✅（有 golden 样例时） | ⚠️ 跳过（样例不在仓库内，`consistency=null`） |
| 规范 PDF 解析 | ✅ pdfplumber/pypdf | ⚠️ 仅保留 pypdf（spec 分类可上传，非必需链路） |
| .doc / .xls 老格式 | 不支持 | 不支持（前端已限定 .docx/.xlsx） |

## 6. 上游更新后如何同步

```bash
cd 报告编制小助手
python tools/build_pwa.py                  # 同步 backend/ → pwa/py/backend/ 并重建 engine_files.json
python tools/build_pwa.py --sync-frontend  # 若 frontend/js/app.js 有更新，一并同步
```

- `pwa/index.html`、`pwa/css/style.css` 是 PWA 定制文件（资源路径 / PWA 头 / 引擎状态条），
  脚本会提示差异，上游若改动这两处需人工合并。
- `pwa/py/engine_bridge.py`、`pwa/js/*.js` 为离线适配层，不参与自动同步。
- 同步后自检：`python tools/smoke_pwa.py --data-dir <样本目录>`（原生跑通 12 章 + DOCX 即 OK）。

## 7. 验证记录（2026-09-11）

| 验证项 | 结果 |
|--------|------|
| 原生全链路冒烟（`tools/smoke_pwa.py`，19 个真实脱敏样本） | 12 章生成、`v85_ok=True`、DOCX 1534 KB、技能命中 1/2/3/5/6/7/8/9/10/11，用时 53 s |
| 浏览器端引擎加载（Edge 无头 + CDP） | `PyBridge.isReady()=true`；`ping → {pong:true, chart_font:true}` |
| 浏览器内完整生成（上传 19 文件 → 12 章 → DOCX → 下载） | `status=done`、`template_mode=template`、`skills_failed=[]`、DOCX 1534 KB；分章 19.8 s、合并 4.5 s |
| 离线审计（`pwa_offline_audit.py`） | 通过：无 CDN 引用、14 个 wasm wheel sha256 全部一致、无测试垃圾、38.2 MB |
| 资源加载实测 | 浏览器把 pyodide 核心 / matplotlib 闭包 / 5 个 pywheels / 字体 / 模板全部从本地拉取，零 CDN 请求 |

## 8. 部署与分享

### 8.1 公网链接（静态托管 / CloudStudio）

站点是**纯静态**的：无后端、无构建步骤，把 `pwa/` 整体作为站点根发布即可。仓库内附了云端专用入口 `serve_cloud.py`：

```bash
PORT=3000 python serve_cloud.py    # 监听 0.0.0.0:$PORT；已注册 .wasm/.ttf/.whl 的 MIME
```

与本地版 `serve.py` 的差异，正是托管环境要求的几点：

| 项 | `serve.py`（本地） | `serve_cloud.py`（云端） |
|----|------------------|------------------------|
| 绑定地址 | `127.0.0.1` | `0.0.0.0`（平台硬性要求） |
| 端口 | 自动探测 8080–8099 | 读环境变量 `PORT` |
| 浏览器 | 自动打开 | 不打开 |
| 协议 | HTTP/1.0 | HTTP/1.1 + keep-alive（首屏要连取 wasm、stdlib 与多个 wheel，逐连接开销明显） |
| 缓存头 | 默认 | 静态资源 `max-age=604800`，入口与 `sw.js` 强制 `no-store` |

托管平台侧的三条硬要求：

1. 启动命令指向 `python serve_cloud.py`，进程监听平台注入的 `PORT`。
2. **必须 HTTPS**——Service Worker 与「安装到桌面」在非安全上下文下不可用。
3. `.wasm` 必须返回 `application/wasm`。`serve_cloud.py` 已显式注册；若换 Nginx 需自行补
   `types { application/wasm wasm; }`，否则 Pyodide 会退化为 `WebAssembly.instantiate` 慢路径（能跑，但多告警且更慢）。

> **首开较慢属正常**：约 39 MB 资源要在首次访问时拉进浏览器缓存，视网速约 10–60 s；此后刷新与断网都走 SW 缓存。

### 8.2 其他方式

- **本机自用**：`python serve.py`（或双击 `启动离线版.bat`），只监听 `127.0.0.1`，仅本机可访问。
- **局域网共享**：改用 `PORT=8080 python serve_cloud.py`，同事访问 `http://<你的IP>:8080`。
- **完全无网环境**：把 `pwa/` 整个目录拷进 U 盘/压缩包，对方经本地 http 服务打开（直接双击 `index.html`
  走 `file://` 协议会拿不到 Worker 与 SW 能力）。
- **更新已发布版本**：改 `pwa/` 内文件后重新发布即可；若浏览器仍读旧版，改 `sw.js` 里的 `CACHE` 版本号（当前 `highway-report-offline-v1`）。

### 8.3 安全边界与暴露面收敛（2026-09-12）

**核心结论：用户数据不经过服务器。** 全部解析、计算、成文都在访客浏览器内由 Pyodide/WASM 完成；
`/api/*` 被 `api-offline.js` 全部拦截并转发到本地 Worker，**根本不存在上传通道**。
服务端只分发静态资源，即使被入侵也拿不到业务数据——那里没有业务数据。

`serve_cloud.py` 已做最小暴露面收敛（仅影响云端入口，不影响本地 `serve.py`）：

| 加固项 | 实现 |
|--------|------|
| 禁用目录列表 | 覆写 `list_directory` → 404，杜绝经 `/py/`、`/js/`、`/pyodide/`、`/pywheels/` 枚举文件树 |
| 屏蔽运维文件 | 根目录下 `serve.py`、`serve_cloud.py`、`server.js`、`启动离线版.bat`、`README-PWA.md` 一律 404 |
| 限根目录一级 | 仅拦根目录文件；`py/backend/**` 下的引擎源码是客户端运行必需，必须放行 |
| 归一化后再判定 | 用 `translate_path` 规范化路径，`/./serve_cloud.py`、`//serve_cloud.py` 等绕过形式同样 404 |

验证：26 项断言全部通过（16 项运行必需资源 200 + 10 项暴露面 404）。
回归脚本：`python tools/security_check.py <站点URL>`，改完服务端或重新部署后跑一遍即可。

**仍建议在托管平台/边缘侧补齐**（应用层覆盖不到，实测线上当前未返回以下任何响应头）：

- `Strict-Transport-Security` —— 强制 HTTPS，防降级
- `Content-Security-Policy` —— 建议起点 `default-src 'self'; worker-src 'self'; connect-src 'self'`，
  `script-src` 需含 `'wasm-unsafe-eval'`（Pyodide 要求），是否还需 `'unsafe-eval'` 需实测微调
- `X-Content-Type-Options: nosniff`、`Referrer-Policy: no-referrer`、`X-Frame-Options: DENY`

## 9. 已知限制

- 刷新页面会清空会话（上传件与已生成成果），需重新上传；这是刻意的极简基线设计。
- 首开必须联网一次以填充浏览器缓存；此后断网可用。
- 第1~3章 golden 一致性自检在离线版不可用（golden 样例不在仓库内）。
- 微信内置浏览器不支持 Web Worker/WASM，请勿用微信打开链接。
