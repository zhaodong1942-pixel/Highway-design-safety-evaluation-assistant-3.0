(() => {
  'use strict';

  const bridge = window.pluginBridge;
  const $ = (id) => document.getElementById(id);
  const els = {
    status: $('status'),
    statusText: $('statusText'),
    start: $('btnStart'),
    restart: $('btnRestart'),
    stop: $('btnStop'),
    ai: $('btnAi'),
    log: $('btnLog'),
    browser: $('btnBrowser'),
    overlay: $('overlay'),
    overlayTitle: $('overlayTitle'),
    overlayText: $('overlayText'),
    overlaySteps: $('overlaySteps'),
    errorBox: $('errorBox'),
    frame: $('appFrame'),
    backdrop: $('modalBackdrop'),
    modalTitle: $('modalTitle'),
    modalHint: $('modalHint'),
    aiForm: $('aiForm'),
    logPanel: $('logPanel'),
    logBox: $('logBox'),
    modalCancel: $('btnModalCancel'),
    modalSave: $('btnModalSave'),
    aiBaseUrl: $('aiBaseUrl'),
    aiModel: $('aiModel'),
    aiKey: $('aiKey'),
    aiKeyState: $('aiKeyState'),
    toast: $('toast'),
    devNote: $('devNote'),
    embedNote: $('embedNote'),
    embedOpen: $('btnEmbedOpen'),
  };

  let current = { status: 'stopped', url: null, port: null, error: null, progress: null };
  let modalMode = 'ai';
  let pollTimer = null;
  let toastTimer = null;

  const statusLabels = {
    stopped: '未启动',
    starting: '正在启动…',
    running: '运行中',
    error: '启动失败',
  };

  function applyAppearance(appearance) {
    const base = appearance?.base;
    document.documentElement.dataset.base = base === 'light' || base === 'dark'
      ? base
      : (window.matchMedia('(prefers-color-scheme: light)').matches ? 'light' : 'dark');
    if (typeof appearance?.locale === 'string' && appearance.locale) {
      document.documentElement.lang = appearance.locale;
    }
  }
  bridge?.on('appearance:changed', applyAppearance);
  bridge?.invoke('app.getAppearance').then(applyAppearance).catch(() => applyAppearance(null));

  function toast(message) {
    if (!message) return;
    els.toast.textContent = message;
    els.toast.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { els.toast.hidden = true; }, 3600);
  }

  async function call(channel, payload) {
    if (!bridge?.invoke) throw new Error('pluginBridge 不可用');
    return bridge.invoke(channel, payload);
  }

  function setButtons(state) {
    const running = state === 'running';
    const starting = state === 'starting';
    els.start.disabled = running || starting;
    els.start.textContent = running ? '已启动' : (starting ? '启动中…' : '启动');
    els.restart.disabled = starting;
    els.stop.disabled = !running && !starting;
    els.browser.disabled = !running;
  }

  function showError(message) {
    els.errorBox.textContent = message || '';
    els.errorBox.hidden = !message;
  }

  let embedProbeSeq = 0;

  function setEmbedNote(visible, url) {
    if (!els.embedNote) return;
    els.embedNote.classList.toggle('show', !!visible);
    if (url && els.embedOpen) els.embedOpen.dataset.url = url;
  }

  async function probeEmbed(url) {
    const seq = ++embedProbeSeq;
    setEmbedNote(false, url);
    try {
      await fetch(`${url}api/health`, { mode: 'no-cors', cache: 'no-store' });
      if (seq !== embedProbeSeq) return;
      setEmbedNote(false, url);
    } catch {
      if (seq === embedProbeSeq) setEmbedNote(true, url);
    }
  }

  function renderState(next) {
    if (!next) return;
    current = { ...current, ...next };
    const status = current.status || 'stopped';
    els.status.dataset.status = status;
    els.statusText.textContent = statusLabels[status] || status;
    setButtons(status);
    if (status === 'running' && current.url) {
      els.overlay.hidden = true;
      els.frame.hidden = false;
      if (els.frame.dataset.url !== current.url) {
        els.frame.dataset.url = current.url;
        els.frame.src = current.url;
        probeEmbed(current.url);
      }
      showError('');
      stopPolling();
      return;
    }
    els.frame.hidden = true;
    els.overlay.hidden = false;
    showError(current.error || '');
    if (status === 'error') {
      els.overlayTitle.textContent = '报告引擎启动失败';
      els.overlayText.textContent = '请查看下方错误信息或日志；修复后点击「启动」重试。';
    } else if (status === 'starting') {
      els.overlayTitle.textContent = '正在准备报告引擎';
      els.overlayText.textContent = current.progress || '正在创建环境和启动本机服务，请稍候。';
    } else {
      els.overlayTitle.textContent = '报告引擎尚未启动';
      els.overlayText.textContent = '点击上方「启动」按钮，在插件私有目录准备环境并打开报告工作台。';
    }
  }

  function stopPolling() {
    if (pollTimer) { clearInterval(pollTimer); pollTimer = null; }
  }

  function startPolling() {
    stopPolling();
    pollTimer = setInterval(async () => {
      try {
        const next = await call('highway.status');
        renderState(next);
        if (next.status !== 'starting') stopPolling();
      } catch {
        stopPolling();
      }
    }, 800);
  }

  async function refreshStatus() {
    try {
      const next = await call('highway.status');
      renderState(next);
      if (next.status === 'starting') startPolling();
      return next;
    } catch (error) {
      renderState({ status: 'error', error: error.message || String(error) });
      return null;
    }
  }

  async function start() {
    renderState({ status: 'starting', error: null, progress: '正在启动…' });
    startPolling();
    try {
      const next = await call('highway.start');
      renderState(next);
      toast('报告引擎已启动');
    } catch (error) {
      stopPolling();
      renderState({ status: 'error', error: error.message || String(error) });
    }
  }

  async function restart() {
    renderState({ status: 'starting', error: null, progress: '正在重启…' });
    startPolling();
    try {
      const next = await call('highway.restart');
      renderState(next);
      toast('报告引擎已重启');
    } catch (error) {
      stopPolling();
      renderState({ status: 'error', error: error.message || String(error) });
    }
  }

  async function stop() {
    try {
      const next = await call('highway.stop');
      renderState(next);
      toast('报告引擎已停止');
    } catch (error) {
      toast(error.message || String(error));
    }
  }

  function openModal(mode) {
    modalMode = mode;
    els.backdrop.hidden = false;
    const isAi = mode === 'ai';
    els.modalTitle.textContent = isAi ? 'AI 改写配置' : '报告引擎日志';
    els.modalHint.hidden = !isAi;
    els.aiForm.hidden = !isAi;
    els.logPanel.hidden = isAi;
    els.modalSave.hidden = !isAi;
    els.modalCancel.textContent = isAi ? '关闭' : '关闭';
    if (isAi) {
      loadAiConfig();
    } else {
      loadLog();
    }
  }

  function closeModal() {
    els.backdrop.hidden = true;
  }

  async function loadAiConfig() {
    try {
      const cfg = await call('highway.ai.get');
      els.aiBaseUrl.value = cfg.ai_base_url || '';
      els.aiModel.value = cfg.ai_model || '';
      els.aiKey.value = '';
      els.aiKeyState.textContent = cfg.has_key ? '已保存 API Key；留空将保持不变。' : '尚未保存 API Key。';
    } catch (error) {
      els.aiKeyState.textContent = error.message || String(error);
    }
  }

  async function saveAiConfig() {
    try {
      await call('highway.ai.save', {
        ai_base_url: els.aiBaseUrl.value,
        ai_model: els.aiModel.value,
        ai_api_key: els.aiKey.value,
      });
      toast('AI 配置已保存，下一次 AI 改写请求生效');
      closeModal();
    } catch (error) {
      els.aiKeyState.textContent = error.message || String(error);
    }
  }

  async function loadLog() {
    els.logBox.value = '读取日志…';
    try {
      const result = await call('highway.log');
      els.logBox.value = result.log || '（暂无日志）';
    } catch (error) {
      els.logBox.value = error.message || String(error);
    }
  }

  async function openInBrowser() {
    if (!current.url || current.status !== 'running') return;
    try {
      await call('highway.openExternal', { url: current.url });
    } catch (error) {
      try {
        await bridge.invoke('shell.openExternal', { url: current.url });
      } catch {
        toast(error.message || String(error));
      }
    }
  }

  els.start.addEventListener('click', start);
  els.restart.addEventListener('click', restart);
  els.stop.addEventListener('click', stop);
  els.ai.addEventListener('click', () => openModal('ai'));
  els.log.addEventListener('click', () => openModal('log'));
  els.browser.addEventListener('click', openInBrowser);
  els.embedOpen?.addEventListener('click', () => {
    const url = els.embedOpen.dataset.url || current.url;
    if (!url) return;
    call('highway.openExternal', { url }).catch((error) => toast(error.message || String(error)));
  });
  els.modalCancel.addEventListener('click', closeModal);
  els.modalSave.addEventListener('click', saveAiConfig);
  els.backdrop.addEventListener('click', (event) => {
    if (event.target === els.backdrop) closeModal();
  });
  document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape' && !els.backdrop.hidden) closeModal();
  });

  if (new URLSearchParams(location.search).get('development') === '1') {
    els.devNote.classList.add('show');
  }
  if (window.pluginBridge?.on) {
    bridge.on('appearance:changed', applyAppearance);
  }

  setButtons('stopped');
  refreshStatus().then((state) => {
    if (state && state.status === 'stopped') {
      start();
    }
  }).catch(() => {});
})();
