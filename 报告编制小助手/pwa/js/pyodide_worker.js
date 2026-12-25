/* pyodide_worker.js — Dedicated Web Worker
 *
 * 职责：
 *   1. 加载本地化 Pyodide（pwa/pyodide/，首开即离线，无 CDN 依赖）
 *   2. 把 pwa/py/ 下的引擎源码 + 字体 + 通用模板写入虚拟 FS
 *   3. 安装本地 wheel（openpyxl / python-docx / pypdf 等纯 Python 包）
 *   4. import engine_bridge，与主线程做 RPC
 *
 * 通信协议：
 *   main -> worker:  {type:'init', id}
 *                    {type:'call', id, name, args}
 *   worker -> main:  {type:'status', msg, ratio}
 *                    {type:'result', id, value}
 *                    {type:'error',  id, message}
 *
 * 字节互通：Uint8Array 包装为 {__bytes__:true, data, byteOffset, byteLength}
 */
const INDEX_URL = new URL("../pyodide/", self.location.href).href;
const BASE = new URL("..", self.location.href).href;
const CODE_ROOT = "/pyodide_code";
const FONT_REL = "py/fonts/SimHei.ttf";
const TEMPLATE_REL = "py/templates/公路施工图设计安全性评价--通用模版.docx";

// 静态托管（CloudStudio 等）可能把 .wasm 返回成 application/octet-stream，
// 导致 WebAssembly.instantiateStreaming 因 MIME 严格校验直接失败。
// 必须在 importScripts("pyodide.js") 之前打补丁，否则 pyodide.js 会闭包保存原函数。
if (typeof WebAssembly !== "undefined" && WebAssembly.instantiateStreaming) {
  const _origStreaming = WebAssembly.instantiateStreaming;
  WebAssembly.instantiateStreaming = async (resp, imports) => {
    let response = resp;
    if (response && typeof response.then === "function") response = await response;
    if (!response || typeof response.arrayBuffer !== "function") {
      return _origStreaming(resp, imports);
    }
    try {
      const ct = response.headers && response.headers.get
        ? response.headers.get("content-type") : "";
      if (!ct || ct.indexOf("application/wasm") === -1) {
        const buf = await response.arrayBuffer();
        return WebAssembly.instantiate(buf, imports);
      }
      return await _origStreaming(resp, imports);
    } catch (e) {
      const buf = await response.arrayBuffer();
      return WebAssembly.instantiate(buf, imports);
    }
  };
}

let pyodide = null;
let bridge = null;

self.importScripts(INDEX_URL + "pyodide.js");

function sendStatus(msg, ratio) {
  self.postMessage({ type: "status", msg, ratio });
}

/** 按 engine_files.json 把引擎源码写入虚拟 FS */
async function injectEngine() {
  sendStatus("注入引擎代码…", 0.35);
  const manifest = await fetch(BASE + "engine_files.json").then((r) => r.json());
  const fs = pyodide.FS;
  let n = 0;
  for (const rel of manifest) {
    const target = CODE_ROOT + "/" + rel.replace(/^py\//, "");
    fs.mkdirTree(target.slice(0, target.lastIndexOf("/")));
    const buf = new Uint8Array(await fetch(BASE + rel).then((r) => r.arrayBuffer()));
    fs.writeFile(target, buf);
    n++;
  }
  fs.mkdirTree(CODE_ROOT + "/data");
  return n;
}

/** 安装依赖：wasm 包走本地 Pyodide 发行源，纯 Python 包走本地 wheel */
async function installPackages() {
  sendStatus("安装计算依赖（lxml / 绘图库，首次约 1 分钟）…", 0.55);
  await pyodide.loadPackage(["micropip", "lxml", "matplotlib"]);
  sendStatus("安装 Python 包（openpyxl / python-docx / pypdf）…", 0.7);
  const wheels = await fetch(BASE + "pywheels/manifest.json").then((r) => r.json());
  const urls = wheels.map((f) => BASE + "pywheels/" + f);
  pyodide.globals.set("_wheel_urls", urls);
  await pyodide.runPythonAsync(`
import micropip
await micropip.install(list(_wheel_urls))
`);
}

/** 字体与通用模板写入虚拟 FS（模板可选：缺失时自动回退从零构建） */
async function injectAssets() {
  sendStatus("写入字体与模板…", 0.8);
  const fs = pyodide.FS;
  const assets = [[FONT_REL, CODE_ROOT + "/fonts/SimHei.ttf"],
                  [TEMPLATE_REL, CODE_ROOT + "/templates/" + TEMPLATE_REL.split("/").pop()]];
  for (const [rel, target] of assets) {
    try {
      const resp = await fetch(BASE + rel);
      if (!resp.ok) continue;
      const buf = new Uint8Array(await resp.arrayBuffer());
      fs.mkdirTree(target.slice(0, target.lastIndexOf("/")));
      fs.writeFile(target, buf);
    } catch (e) {
      /* 资产可选，失败不阻断引擎启动 */
    }
  }
}

async function importBridge() {
  sendStatus("启动引擎…", 0.9);
  pyodide.runPython(`
import sys, os
sys.path.insert(0, "${CODE_ROOT}")
os.chdir("${CODE_ROOT}")
import engine_bridge
`);
  bridge = pyodide.globals.get("engine_bridge");
}

async function initEngine() {
  sendStatus("加载 Python 运行时（WASM）…", 0.1);
  pyodide = await self.loadPyodide({ indexURL: INDEX_URL });
  await injectEngine();
  await installPackages();
  await injectAssets();
  await importBridge();
  sendStatus("离线引擎已就绪 · 全部计算在本地完成", 1);
}

/** Python 返回值 → 可 structured clone 的 JS 值（递归处理字节） */
function jsify(val) {
  if (val && typeof val.toJs === "function") {
    val = val.toJs({ dict_converter: Object.fromEntries });
  }
  return deepWrap(val, 0);
}

function deepWrap(v, depth) {
  if (depth > 8 || v == null) return v;
  if (v instanceof Uint8Array || v instanceof ArrayBuffer) {
    const u8 = v instanceof Uint8Array ? v : new Uint8Array(v);
    return { __bytes__: true, data: u8.buffer, byteOffset: u8.byteOffset, byteLength: u8.byteLength };
  }
  if (Array.isArray(v)) return v.map((x) => deepWrap(x, depth + 1));
  if (typeof v === "object" && (v.constructor === Object || Object.getPrototypeOf(v) === null)) {
    const out = {};
    for (const [k, x] of Object.entries(v)) out[k] = deepWrap(x, depth + 1);
    return out;
  }
  return v;
}

/** 主线程传入的 {__bytes__} → Uint8Array */
function unbytes(arg) {
  if (arg && typeof arg === "object" && arg.__bytes__) {
    return new Uint8Array(arg.data, arg.byteOffset || 0, arg.byteLength || arg.data.byteLength);
  }
  return arg;
}

function makeProgressCb(id) {
  return (msg, ratio) => self.postMessage({ type: "status", msg, ratio, _id: id });
}

async function handleCall(id, name, args) {
  if (!bridge) throw new Error("引擎未就绪，请先初始化");
  const fn = bridge[name];
  if (!fn) throw new Error("engine_bridge 无此函数: " + name);

  const callArgs = (args || []).map((a) => {
    if (a && typeof a === "object" && a.__progress_cb__) return makeProgressCb(id);
    return unbytes(a);
  });

  let ret = fn(...callArgs);
  if (ret && typeof ret.then === "function") ret = await ret;

  const val = jsify(ret);
  if (val && typeof val === "object" && !Array.isArray(val) && "error" in val && val.error) {
    throw new Error(val.error);
  }
  self.postMessage({ type: "result", id, value: val });
}

self.onmessage = async (e) => {
  const data = e.data;
  const id = data.id;
  try {
    if (data.type === "init") {
      if (!bridge) await initEngine();
      self.postMessage({ type: "result", id, value: { ready: true } });
    } else if (data.type === "call") {
      await handleCall(id, data.name, data.args || []);
    } else {
      throw new Error("未知消息类型: " + data.type);
    }
  } catch (err) {
    self.postMessage({ type: "error", id, message: err.message || String(err) });
  }
};
