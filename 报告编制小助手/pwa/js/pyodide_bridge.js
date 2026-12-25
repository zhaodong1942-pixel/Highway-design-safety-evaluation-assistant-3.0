/* pyodide_bridge.js — 主线程 → Web Worker 代理
 *
 * 主线程不直接加载 Pyodide：docx 合并等 CPU 密集操作在 Worker 线程执行，不阻塞 UI。
 *
 * 对外 API：
 *   PyBridge.load(onStatus)       初始化 Worker，onStatus(msg, ratio) 接收进度
 *   PyBridge.call(name, ...args)  调用 engine_bridge 顶层函数（函数参数 = 进度回调）
 *   PyBridge.isReady()            引擎是否就绪
 */
const PyBridge = (() => {
  const WORKER_URL = "./js/pyodide_worker.js?v=2";

  let worker = null;
  let ready = false;
  let loading = null;
  let statusCb = null;
  const pending = new Map();
  let msgId = 0;

  function ensureWorker() {
    if (worker) return;
    worker = new Worker(WORKER_URL);
    worker.onmessage = (e) => {
      const d = e.data;
      if (d.type === "status") {
        if (statusCb) statusCb(d.msg, d.ratio);
        return;
      }
      const p = pending.get(d.id);
      if (!p) return;
      pending.delete(d.id);
      if (d.type === "error") {
        p.reject(new Error(d.message || "Worker 未知错误"));
      } else {
        p.resolve(deepUnwrap(d.value, 0));
      }
    };
    worker.onerror = (err) => {
      console.error("Pyodide Worker 错误:", err);
      worker = null;
      ready = false;
      loading = null;
      const all = Array.from(pending.values());
      pending.clear();
      all.forEach((p) => p.reject(new Error("Worker 加载失败，请刷新页面重试")));
    };
  }

  function deepUnwrap(v, depth) {
    if (depth > 8 || v == null) return v;
    if (v && typeof v === "object" && v.__bytes__) {
      return new Uint8Array(v.data, v.byteOffset || 0, v.byteLength || v.data.byteLength);
    }
    if (Array.isArray(v)) return v.map((x) => deepUnwrap(x, depth + 1));
    if (typeof v === "object" && v.constructor === Object) {
      const out = {};
      for (const [k, x] of Object.entries(v)) out[k] = deepUnwrap(x, depth + 1);
      return out;
    }
    return v;
  }

  function wrapArg(arg) {
    if (arg instanceof Uint8Array) {
      return { __bytes__: true, data: arg.buffer, byteOffset: arg.byteOffset, byteLength: arg.byteLength };
    }
    if (arg instanceof ArrayBuffer) {
      return { __bytes__: true, data: arg, byteOffset: 0, byteLength: arg.byteLength };
    }
    return arg;
  }

  return {
    /** 初始化 Worker 并加载引擎（并发调用共用同一次加载） */
    load(onStatus) {
      if (onStatus) statusCb = onStatus;
      if (ready) return Promise.resolve({ ready: true });
      if (loading) return loading;
      ensureWorker();
      loading = new Promise((resolve, reject) => {
        const id = ++msgId;
        pending.set(id, {
          resolve: (v) => { ready = true; loading = null; resolve(v); },
          reject: (e) => { loading = null; reject(e); },
        });
        worker.postMessage({ type: "init", id });
      });
      return loading;
    },

    /** 调用 engine_bridge 顶层函数；函数型参数会被识别为进度回调 */
    call(name, ...args) {
      ensureWorker();
      return new Promise((resolve, reject) => {
        const id = ++msgId;
        const callArgs = args.map((a) => {
          if (typeof a === "function") return { __progress_cb__: true };
          return wrapArg(a);
        });
        pending.set(id, { resolve, reject });
        worker.postMessage({ type: "call", id, name, args: callArgs });
      });
    },

    isReady() { return ready; },
  };
})();
