# 公路安评报告小助手（HycAgent 面板型插件）

把现有「公路项目安全性评价报告编制小助手」封装为 HycAgent 面板插件：在面板中启动本机报告引擎，直接复用桌面版的上传、固定 12 章生成、章节编辑、项目体检、附图与 Word 汇总能力。

- 插件 ID：`local.highway-report-assistant`
- 入口：`main.js`
- 面板：`renderer/index.html`（`renderer/panel.js`）
- 随包应用资源：`app/backend`、`app/frontend`、`app/golden`、`app/requirements.txt`
- 面板命令：`hyc-plugin-highway-report.open`（「打开公路安评报告小助手」）

## 工作方式

1. `main.js` 在插件私有数据目录创建隔离运行区（`pi.plugin.getDataPath()` 下的 `highway-report/`），项目会话数据写入其中的 `projects/`。
2. 启动时按以下顺序寻找可用的 Python 环境：
   - 插件设置 `pythonPath`（可选）；
   - 插件私有 `venv/`；
   - 环境变量 `HIGHWAY_REPORT_PYTHON` / `PI_RUNTIME_PYTHON`；
   - 本机已有报告依赖的 Python（例如 `%USERPROFILE%\.workbuddy\binaries\python\envs\default`）。
3. 都不可用时才创建独立 `venv/`，并用宿主自带的 `uv` 安装 `app/requirements.txt` 依赖（首次需要联网，若镜像不可用会回退到 PyPI）。
4. 引擎在 `127.0.0.1` 的随机空闲端口启动，面板通过 iframe 加载首页；停止或卸载插件时终止子进程。
5. AI 改写配置在面板「AI 改写配置」中填写，只保存到插件私有数据目录的 `ai.env`，不写入插件包，也不会出现在面板回显中。

## 权限

| 权限 | 用途 |
| --- | --- |
| `ui.panel` | 打开插件面板 |
| `shell.openExternal` | 「浏览器打开」按钮在系统浏览器打开本机面板地址 |

`manifest.net.domains` 仅声明 `127.0.0.1`，用于面板加载本机报告引擎；本插件不声明远程网络权限。`PluginCheck` 对本地回环地址会给出一条 `net.local-domain` 提示，这是面板访问本机服务所必需的。

## 数据与安全边界

- 插件包不包含 `.env`、`data/`、`output/`、上传样例、`__pycache__`、PWA 资源和任何令牌。
- 项目会话、AI 配置、虚拟环境、后端日志全部位于插件私有数据目录，不写入插件安装目录。
- AI 配置中的 API Key 只以 `AI_API_KEY` 写入私有 `ai.env`；`readAiConfig` 仅返回是否已保存密钥，不返回密钥内容。
- 面板与主进程通信只使用 `window.pluginBridge.invoke` 的 `highway.*` 自定义通道，并在主进程中校验参数。

## 开发与验证

```powershell
# 校验（宿主工具）
# PluginCheck / PluginLoadDev / PluginPack 在 HycAgent 中执行

# 仅检查包内不应出现的文件
Get-ChildItem . -Recurse -File -Force |
  Where-Object { $_.FullName -match '__pycache__|\\data\\|\.pyc$|(^|[\\/])\.env($|\.)' }
```

已验证内容：

- `PluginCheck` 通过（63 个文件，1 条 `net.local-domain` 提示）。
- `PluginLoadDev` 加载成功、权限已批准。
- 模拟宿主验证 `main.js`：自动探测已有 Python、启动本机引擎、健康检查、AI 配置保存、日志读取、停止清理。
- 隔离临时数据目录全链路验证通过：上传脱敏资料 → 12 章生成 → V85 计算 → 4 张图 → 项目体检 → AI 未配置提示 → Word 汇总与版本下载。
- 面板脚本模拟验证：自动启动、状态切换、iframe 设置本机地址、AI 配置弹窗保存。

## 已知说明

- 首次在没有现成依赖环境的机器上启动时需要联网安装依赖；离线环境可在插件设置中指定已安装依赖的 Python 路径。
- AI 改写需要用户在面板中配置自己的 OpenAI 兼容接口；未配置时仅提示错误，不影响报告生成与 Word 导出。
- 提交插件市场需通过 HycAgent 插件页或官方插件中心完成账号登录与发布确认，本仓库不保存发布凭据。
