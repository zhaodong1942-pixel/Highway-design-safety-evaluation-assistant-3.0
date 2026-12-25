const fs = require('node:fs/promises');
const path = require('node:path');
const net = require('node:net');
const crypto = require('node:crypto');
const { spawn, execFile } = require('node:child_process');

const COMMAND_ID = 'hyc-plugin-highway-report.open';
const APP_DIR = path.join(__dirname, 'app');
const BACKEND_DIR = path.join(APP_DIR, 'backend');
const REQ_FILE = path.join(APP_DIR, 'requirements.txt');
const ENV_FILE_NAME = 'ai.env';
const REQUIRED_MODULES = ['fastapi', 'uvicorn', 'multipart', 'docx', 'openpyxl', 'pypdf', 'pdfplumber'];
const PROBE_CODE = `import importlib.util,sys; missing=[m for m in ${JSON.stringify(REQUIRED_MODULES)} if importlib.util.find_spec(m) is None]; print('OK' if not missing else ','.join(missing)); sys.exit(0 if not missing else 2)`;
let dataDirPromise;
let state = { status: 'stopped', port: null, error: null, progress: null };
let child = null;
let startingPromise = null;
let stoppingPromise = null;

async function getDataDir() {
  if (!dataDirPromise) {
    dataDirPromise = pi.plugin.getDataPath().then(async (dir) => {
      if (!dir) throw new Error('插件数据目录不可用');
      const root = path.join(dir, 'highway-report');
      await fs.mkdir(root, { recursive: true });
      return root;
    }).catch((error) => {
      dataDirPromise = undefined;
      throw error;
    });
  }
  return dataDirPromise;
}

function runtimeEnv(extra = {}) {
  const env = { ...process.env };
  env.PI_RUNTIME_DIR = env.PI_RUNTIME_DIR || '';
  env.PYTHONIOENCODING = 'utf-8';
  env.PYTHONUTF8 = '1';
  env.PYTHONDONTWRITEBYTECODE = '1';
  env.PIP_REQUIRE_VIRTUALENV = '1';
  delete env.AI_BASE_URL;
  delete env.AI_API_KEY;
  delete env.AI_MODEL;
  return { ...env, ...extra };
}

function run(file, args, options = {}) {
  return new Promise((resolve, reject) => {
    execFile(file, args, {
      cwd: options.cwd || APP_DIR,
      env: options.env || runtimeEnv(),
      windowsHide: true,
      maxBuffer: 8 * 1024 * 1024,
      timeout: options.timeout || 300000,
    }, (error, stdout, stderr) => {
      if (error) {
        error.stdout = stdout;
        error.stderr = stderr;
        reject(error);
        return;
      }
      resolve({ stdout, stderr });
    });
  });
}

async function pathExists(file) {
  try { await fs.access(file); return true; } catch { return false; }
}

function pythonPathFor(venvDir) {
  return process.platform === 'win32'
    ? path.join(venvDir, 'Scripts', 'python.exe')
    : path.join(venvDir, 'bin', 'python');
}

async function canRunBackend(python) {
  if (!(await pathExists(python))) return false;
  try {
    const result = await run(python, ['-c', PROBE_CODE], { timeout: 30000 });
    return String(result.stdout || '').trim() === 'OK';
  } catch {
    return false;
  }
}

async function configuredPython() {
  try {
    const settings = await pi.plugin.getSettings();
    const configured = String(settings?.pythonPath || '').trim();
    return configured || '';
  } catch {
    return '';
  }
}

async function ensureRuntime(progress) {
  const dataDir = await getDataDir();
  const venvDir = path.join(dataDir, 'venv');
  const venvPython = pythonPathFor(venvDir);
  const stamp = path.join(venvDir, '.requirements.sha256');
  const reqHash = crypto.createHash('sha256').update(await fs.readFile(REQ_FILE, 'utf8')).digest('hex');
  const candidates = [];
  const configured = await configuredPython();
  if (configured) candidates.push(configured);
  candidates.push(venvPython);
  if (process.env.HIGHWAY_REPORT_PYTHON) candidates.push(process.env.HIGHWAY_REPORT_PYTHON);
  if (process.env.PI_RUNTIME_PYTHON) candidates.push(process.env.PI_RUNTIME_PYTHON);
  if (process.env.USERPROFILE) {
    candidates.push(path.join(process.env.USERPROFILE, '.workbuddy', 'binaries', 'python', 'envs', 'default', 'Scripts', 'python.exe'));
  }
  if (process.platform === 'win32') {
    candidates.push(path.join(process.env.LOCALAPPDATA || '', 'Programs', 'Python', 'Python312', 'python.exe'));
  }
  for (const candidate of [...new Set(candidates.filter(Boolean))]) {
    progress && progress('正在探测可用 Python 环境…');
    if (await canRunBackend(candidate)) {
      return { python: candidate, venvDir, dataDir };
    }
  }
  if (await pathExists(venvPython)) {
    const oldHash = await fs.readFile(stamp, 'utf8').catch(() => '');
    if (oldHash.trim() === reqHash && await canRunBackend(venvPython)) {
      return { python: venvPython, venvDir, dataDir };
    }
  }
  const uv = process.env.PI_RUNTIME_UV || 'uv';
  const basePython = process.env.PI_RUNTIME_PYTHON || 'python';
  progress && progress('正在准备独立 Python 环境…');
  if (!(await pathExists(venvPython))) {
    await run(uv, ['venv', '--python', basePython, venvDir], { timeout: 300000 });
  }
  progress && progress('正在安装报告引擎依赖（首次需要联网）…');
  try {
    await run(uv, ['pip', 'install', '--python', venvPython, '-r', REQ_FILE], { timeout: 900000 });
  } catch (firstError) {
    const fallbackEnv = runtimeEnv({ UV_DEFAULT_INDEX: 'https://pypi.org/simple/' });
    await run(uv, ['pip', 'install', '--python', venvPython, '-r', REQ_FILE], { timeout: 900000, env: fallbackEnv })
      .catch(() => { throw firstError; });
  }
  if (!(await canRunBackend(venvPython))) {
    throw new Error('依赖安装完成但无法导入；请在插件设置中填写已有报告依赖的 Python 路径。');
  }
  await fs.writeFile(stamp, reqHash, 'utf8');
  return { python: venvPython, venvDir, dataDir };
}

async function freePort() {
  return new Promise((resolve, reject) => {
    const server = net.createServer();
    server.unref();
    server.on('error', reject);
    server.listen(0, '127.0.0.1', () => {
      const port = server.address().port;
      server.close(() => resolve(port));
    });
  });
}

async function probe(port, timeoutMs = 1500) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const r = await fetch(`http://127.0.0.1:${port}/api/health`, { signal: controller.signal });
    if (!r.ok) return false;
    const j = await r.json().catch(() => null);
    return !!(j && j.status === 'ok');
  } catch {
    return false;
  } finally {
    clearTimeout(timer);
  }
}

async function waitForHealth(port, timeoutMs = 30000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    if (state.status === 'error') throw new Error(state.error || '后端启动失败');
    if (await probe(port)) return true;
    await new Promise((resolve) => setTimeout(resolve, 350));
  }
  throw new Error('后端启动超时，请查看错误日志');
}

function stopChild(proc) {
  if (!proc || proc.exitCode !== null) return Promise.resolve();
  return new Promise((resolve) => {
    let settled = false;
    const finish = () => { if (!settled) { settled = true; resolve(); } };
    proc.once('exit', finish);
    try {
      if (process.platform === 'win32') {
        spawn('taskkill', ['/pid', String(proc.pid), '/T', '/F'], { hidden: true, windowsHide: true });
      } else {
        proc.kill('SIGTERM');
        setTimeout(() => { try { proc.kill('SIGKILL'); } catch {} }, 2500).unref();
      }
    } catch {
      finish();
    }
    setTimeout(finish, 4000).unref();
  });
}

function beginStart(options = {}) {
  if (state.status === 'running' && state.port && probe(state.port)) return;
  if (startingPromise) return;
  startingPromise = (async () => {
    state = { status: 'starting', port: null, error: null, progress: '正在准备运行环境…' };
    try {
      const runtime = await ensureRuntime((message) => { state.progress = message; });
      const port = options.port || await freePort();
      const dataDir = await getDataDir();
      const projectsDir = path.join(dataDir, 'projects');
      await fs.mkdir(projectsDir, { recursive: true });
      const envFile = path.join(dataDir, ENV_FILE_NAME);
      const env = runtimeEnv({
        HIGHWAY_REPORT_DATA_DIR: projectsDir,
        HIGHWAY_REPORT_PORT: String(port),
        HIGHWAY_REPORT_AI_ENV: envFile,
      });
      const script = path.join(BACKEND_DIR, 'plugin_main.py');
      state.progress = '正在启动报告引擎…';
      const proc = spawn(runtime.python, ['-E', '-X', 'utf8', '-B', script], {
        cwd: BACKEND_DIR,
        env,
        windowsHide: true,
        stdio: ['ignore', 'pipe', 'pipe'],
      });
      child = proc;
      const logFile = path.join(dataDir, 'backend.log');
      await fs.writeFile(logFile, '', 'utf8');
      const appendLog = (chunk) => { fs.appendFile(logFile, chunk).catch(() => {}); };
      proc.stdout.on('data', appendLog);
      proc.stderr.on('data', appendLog);
      proc.on('exit', (code, signal) => {
        if (child === proc) child = null;
        if (state.status === 'running' || state.status === 'starting') {
          state = { status: 'error', port: null, error: `报告引擎已退出（${code ?? signal}）`, progress: null };
        }
      });
      await waitForHealth(port, 45000);
      state = { status: 'running', port, error: null, progress: null };
    } catch (error) {
      state = { status: 'error', port: null, error: errorMessage(error), progress: null };
    } finally {
      startingPromise = null;
    }
  })();
  return snapshot();
}

async function startBackend(options = {}) {
  if (state.status === 'running' && state.port && await probe(state.port)) return snapshot();
  await beginStart(options);
  return snapshot();
}

async function stopBackend() {
  if (stoppingPromise) return stoppingPromise;
  stoppingPromise = (async () => {
    const proc = child;
    child = null;
    await stopChild(proc);
    state = { status: 'stopped', port: null, error: null, progress: null };
    return snapshot();
  })().finally(() => { stoppingPromise = null; });
  return stoppingPromise;
}

async function restartBackend() {
  await stopBackend();
  return startBackend();
}

function errorMessage(error) {
  if (!error) return '未知错误';
  if (typeof error === 'string') return error;
  const pieces = [error.message || String(error)];
  if (error.stderr) pieces.push(String(error.stderr).trim().slice(-1200));
  return pieces.filter(Boolean).join('\n');
}

function snapshot() {
  return {
    status: state.status,
    port: state.port,
    url: state.port ? `http://127.0.0.1:${state.port}/` : null,
    error: state.error,
    progress: state.progress,
    appDir: APP_DIR,
    dataDirReady: !!dataDirPromise,
    platform: process.platform,
  };
}

async function openPanel() {
  await pi.ui.openPanel({ title: '公路安评报告小助手' });
}

async function readAiConfig() {
  const dataDir = await getDataDir();
  const envFile = path.join(dataDir, ENV_FILE_NAME);
  const result = { ai_base_url: '', ai_model: '', has_key: false };
  try {
    const text = await fs.readFile(envFile, 'utf8');
    for (const line of text.split(/\r?\n/)) {
      const trimmed = line.trim();
      if (!trimmed || trimmed.startsWith('#') || !trimmed.includes('=')) continue;
      const index = trimmed.indexOf('=');
      const key = trimmed.slice(0, index).trim();
      const value = trimmed.slice(index + 1).trim().replace(/^['"]|['"]$/g, '');
      if (key === 'AI_BASE_URL') result.ai_base_url = value;
      if (key === 'AI_MODEL') result.ai_model = value;
      if (key === 'AI_API_KEY' && value) result.has_key = true;
    }
  } catch {}
  return result;
}

async function saveAiConfig(payload) {
  const baseUrl = String(payload?.ai_base_url || '').trim();
  const model = String(payload?.ai_model || '').trim();
  const apiKey = String(payload?.ai_api_key || '').trim();
  if (baseUrl && !/^https?:\/\//i.test(baseUrl)) throw new Error('AI_BASE_URL 必须以 http:// 或 https:// 开头');
  const dataDir = await getDataDir();
  const envFile = path.join(dataDir, ENV_FILE_NAME);
  let existingKey = '';
  try {
    const text = await fs.readFile(envFile, 'utf8');
    for (const line of text.split(/\r?\n/)) {
      const trimmed = line.trim();
      if (!trimmed || trimmed.startsWith('#') || !trimmed.includes('=')) continue;
      const index = trimmed.indexOf('=');
      if (trimmed.slice(0, index).trim() === 'AI_API_KEY') {
        existingKey = trimmed.slice(index + 1).trim().replace(/^['"]|['"]$/g, '');
      }
    }
  } catch {}
  const key = apiKey || existingKey;
  const lines = [
    '# 公路安评报告小助手 · 插件 AI 配置（保存在插件私有数据目录）',
    `AI_BASE_URL=${baseUrl}`,
    `AI_API_KEY=${key}`,
    `AI_MODEL=${model}`,
    '',
  ];
  await fs.writeFile(envFile, lines.join('\n'), 'utf8');
  try { await fs.chmod(envFile, 0o600); } catch {}
  return readAiConfig();
}

async function onLoad() {
  await pi.commands.register({
    id: COMMAND_ID,
    title: '打开公路安评报告小助手',
    keywords: ['公路', '安评', '安全性评价', '报告编制', '小助手', 'highway'],
    run: openPanel,
  });
}

async function onUnload() {
  await pi.commands.unregister(COMMAND_ID);
  await stopChild(child).catch(() => {});
  child = null;
  state = { status: 'stopped', port: null, error: null, progress: null };
}

async function onPanelInvoke(channel, payload) {
  if (channel === 'highway.status') return snapshot();
  if (channel === 'highway.start') return startBackend(payload || {});
  if (channel === 'highway.stop') return stopBackend();
  if (channel === 'highway.restart') return restartBackend();
  if (channel === 'highway.log') {
    const dataDir = await getDataDir();
    const log = await fs.readFile(path.join(dataDir, 'backend.log'), 'utf8').catch(() => '');
    return { log: log.slice(-6000) };
  }
  if (channel === 'highway.ai.get') return readAiConfig();
  if (channel === 'highway.ai.save') return saveAiConfig(payload || {});
  if (channel === 'highway.openExternal') {
    const url = String(payload?.url || '');
    if (!/^https?:\/\//i.test(url)) throw new Error('只能打开 http/https 链接');
    await pi.shell.openExternal(url);
    return { ok: true };
  }
  if (channel === 'highway.dataDir') {
    return { dataDir: await getDataDir() };
  }
  throw new Error(`Unknown channel: ${channel}`);
}

module.exports = { onLoad, onUnload, onPanelInvoke };
