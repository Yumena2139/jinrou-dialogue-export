// ==UserScript==
// @name         月下人狼 对话导出
// @namespace    https://www.jinrou.icu/
// @version      0.3.3
// @description  一键把当前房间页面里看得到的对话导出成彩色 Excel(.xls)：时间戳/频道/人名/引用号/对话文本 5 列，每行底色按原页面频道色。别人打开 GitHub raw 链接即可一键安装并自动更新（也可用 Greasy Fork 托管）。
// @match        https://www.jinrou.icu/room/*
// @grant        GM_download
// @run-at       document-idle
// @homepage     https://www.jinrou.icu/
// @downloadURL  https://raw.githubusercontent.com/Yumena2139/jinrou-dialogue-export/main/extract_dialogue.user.js
// @updateURL    https://raw.githubusercontent.com/Yumena2139/jinrou-dialogue-export/main/extract_dialogue.user.js
// ==/UserScript==

(function () {
  'use strict';

  const CHANNEL_TAG_MAP = {
    day: '白天',
    night: '夜晚',
    prepare: '准备',
    heaven: '灵界',
    werewolf: '人狼',
    couple: '共有',
    will: '遗言',
    fox: '妖狐',
    demon: '恶魔',
    mason: '共有',
    vampire: '吸血鬼',
    audience: '观众',
    gm: 'GM',
    gmaudience: 'GM观',
    gmreply: 'GM回',
    gmheaven: 'GM灵',
    monologue: '独白',
    system: '系统',
    hidden: '隐藏',
  };

  const TIME_RE = /(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})/;

  // 引用 b 形如 <b data-tooltip-trigger="true" title="单击查看引用…">>>NNN:Name</b>
  // 其他 b[title] 是鼠标悬浮脚注，原 .py 与旧版脚本会把它们一起干掉
  function extractText(el) {
    const c = el.cloneNode(true);
    c.querySelectorAll('b[title]').forEach((b) => {
      const txt = (b.textContent || '').trim();
      const isQuoteRef =
        (b.dataset && b.dataset.tooltipTrigger === 'true') ||
        /^>>\d+:/.test(txt);
      if (!isQuoteRef) b.remove();
    });
    return (c.textContent || '').replace(/[ \t]+\n/g, '\n').trim();
  }

  function getRowColor(modeDiv) {
    try {
      const bg = window.getComputedStyle(modeDiv).backgroundColor;
      if (!bg) return '';
      // 跳过完全透明
      if (bg === 'transparent' || /^rgba?\([^)]*,\s*0\s*\)$/.test(bg)) return '';
      return bg;
    } catch (_) {
      return '';
    }
  }

  function collectRows() {
    const rows = [];
    const seenWrappers = new Set();

    // 以 [mode] 为入口，每行（.sc-gxMtzJ 包裹）通常仅含一个 [mode]
    for (const modeDiv of document.querySelectorAll('div[mode]')) {
      const wrapper = modeDiv.parentElement;
      if (!wrapper || seenWrappers.has(wrapper)) continue;
      seenWrappers.add(wrapper);

      const mode = modeDiv.getAttribute('mode') || '';
      const channel = CHANNEL_TAG_MAP[mode] != null ? CHANNEL_TAG_MAP[mode] : mode;
      const bgColor = getRowColor(modeDiv);

      // 该行自己的 shortid（即别人 >>NNN: 引用它的号码）
      const sidEl = wrapper.querySelector('[data-shortid]');
      const shortid = sidEl ? (sidEl.getAttribute('data-shortid') || '') : '';

      // 名字（系统/死因等行 nameSpan 为空）
      let name = '';
      if (sidEl) {
        const nameSpan = sidEl.querySelector('span');
        if (nameSpan) {
          name = nameSpan.textContent.replace(/:\s*$/, '').trim();
        }
      }

      // 时间戳
      let time = '';
      const timeEl = wrapper.querySelector('time');
      if (timeEl) {
        const m = timeEl.textContent.match(TIME_RE);
        if (m) time = m[1];
      }

      let text = '';
      try {
        text = extractText(modeDiv);
      } catch (_) {
        text = '';
      }

      // 解析不出来：把整段 wrapper 文本丢到对话文本列，A–D 留空
      if (!time && !text && !channel) {
        const fallback = (wrapper.textContent || '').trim();
        if (!fallback) continue;
        rows.push({ time: '', channel: '', name: '', shortid: '', text: fallback, bgColor });
        continue;
      }

      // 文本为空但有 channel/time，仍当作一行（极少见，留空文本即可）
      rows.push({ time, channel, name, shortid, text, bgColor });
    }

    // DOM 是新→旧，输出按时间正序
    rows.reverse();
    return rows;
  }

  function escapeHtml(s) {
    return String(s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function escapeCell(s) {
    return escapeHtml(s).replace(/\r?\n/g, '<br/>');
  }

  // 深色底要给白字，否则 Excel 默认黑字在夜晚/灵界/独白等行上看不见
  function pickTextColor(bg) {
    if (!bg) return '';
    const m = bg.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/);
    if (!m) return '';
    const r = +m[1], g = +m[2], b = +m[3];
    const L = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    return L < 0.5 ? '#fff' : '';
  }

  function buildExcel(rows) {
    const headers = ['时间戳', '频道', '人名', '引用号', '对话文本'];
    const head = '<tr>' + headers.map((h) => `<th>${escapeHtml(h)}</th>`).join('') + '</tr>';
    const body = rows.map((r) => {
      const textColor = r.bgColor ? pickTextColor(r.bgColor) : '';
      const styleParts = [];
      if (r.bgColor) styleParts.push(`background-color:${r.bgColor}`);
      if (textColor) styleParts.push(`color:${textColor}`);
      const style = styleParts.length ? ` style="${styleParts.join(';')}"` : '';
      const cells = [r.time, r.channel, r.name, r.shortid, r.text]
        .map((v) => `<td>${escapeCell(v == null ? '' : String(v))}</td>`)
        .join('');
      return `<tr${style}>${cells}</tr>`;
    }).join('');

    // BOM + UTF-8 meta，让 Excel/WPS 用 .xls 打开时正确识别编码并保留底色
    return (
      '\uFEFF<html xmlns:o="urn:schemas-microsoft-com:office:office"' +
      ' xmlns:x="urn:schemas-microsoft-com:office:excel"' +
      ' xmlns="http://www.w3.org/TR/REC-html40">' +
      '<head><meta charset="utf-8">' +
      '<style>td,th{vertical-align:top;mso-number-format:"\\@";white-space:normal;}</style>' +
      '</head><body>' +
      `<table border="1" cellspacing="0" cellpadding="4">${head}${body}</table>` +
      '</body></html>'
    );
  }

  function pad2(n) { return n < 10 ? '0' + n : '' + n; }

  function fileStamp(d) {
    return (
      d.getFullYear() +
      pad2(d.getMonth() + 1) +
      pad2(d.getDate()) + '_' +
      pad2(d.getHours()) +
      pad2(d.getMinutes()) +
      pad2(d.getSeconds())
    );
  }

  function getRoomId() {
    const m = location.pathname.match(/\/room\/(\d+)/);
    return m ? m[1] : 'unknown';
  }

  function isNumericRoomPage() {
    return /^\/room\/\d+\/?$/.test(location.pathname);
  }

  function isCompletedRoomPage() {
    if (!isNumericRoomPage()) return false;
    const root =
      document.querySelector('#content .game') ||
      document.querySelector('#game-app') ||
      document.body;
    const text = root ? root.textContent || '' : '';
    return /(?:已完成|已结束|已经结束|游戏结束|遊戲結束|胜利|勝利|終了|終了しました|終わりました|決着)/.test(text);
  }

  /** 与 collectRows 同源：页面内 div[mode] 数量，用于判断懒加载是否还在插入 */
  function countModeDivs() {
    return document.querySelectorAll('div[mode]').length;
  }

  function isVerticallyScrollable(el) {
    if (!el || el === document.body || el === document.documentElement) return false;
    try {
      const cs = getComputedStyle(el);
      const oy = cs.overflowY;
      if (oy !== 'auto' && oy !== 'scroll' && oy !== 'overlay') return false;
      return el.scrollHeight > el.clientHeight + 1;
    } catch (_) {
      return false;
    }
  }

  /**
   * 从首条消息向上找最近的纵向可滚祖先（聊天列表常见结构）。
   * 未找到时再试 #content / #top-app / main。
   */
  function findChatScrollRoot() {
    const seed = document.querySelector('div[mode]');
    if (seed) {
      for (let el = seed.parentElement; el && el !== document.body; el = el.parentElement) {
        if (isVerticallyScrollable(el)) return el;
      }
    }
    const fallbacks = [
      document.querySelector('#content'),
      document.querySelector('#top-app'),
      document.querySelector('main'),
    ];
    for (let i = 0; i < fallbacks.length; i++) {
      const el = fallbacks[i];
      if (el && isVerticallyScrollable(el)) return el;
    }
    return null;
  }

  /** 先滚到顶再滚到底，触发「向上加载历史」与「向下补全」两类懒加载 */
  function nudgeScrollRoot(scrollRoot) {
    if (!scrollRoot) return;
    scrollRoot.scrollTop = 0;
    void scrollRoot.offsetHeight;
    scrollRoot.scrollTop = Math.max(0, scrollRoot.scrollHeight - scrollRoot.clientHeight);
  }

  /**
   * 导出前尽量把消息滚进 DOM：定时轻推滚动条 + MutationObserver，
   * 在 div[mode] 数量连续 STABLE_MS 不变时结束，最长 MAX_MS。
   * @returns {Promise<{ hitMaxWait: boolean }>}
   */
  function prepareDomForExport() {
    const STABLE_MS = 650;
    const MAX_MS = 22000;
    const NUDGE_MS = 380;

    const scrollRoot = findChatScrollRoot();
    const observeRoot = scrollRoot || document.documentElement;

    return new Promise((resolve) => {
      const t0 = Date.now();
      let done = false;
      let settledTimer = null;
      let maxTimer = null;
      let nudgeIv = null;
      let mo = null;

      function cleanup() {
        clearTimeout(settledTimer);
        clearTimeout(maxTimer);
        if (nudgeIv != null) {
          clearInterval(nudgeIv);
          nudgeIv = null;
        }
        if (mo) {
          mo.disconnect();
          mo = null;
        }
      }

      function finish(hitMaxWait) {
        if (done) return;
        done = true;
        cleanup();
        resolve({ hitMaxWait: !!hitMaxWait });
      }

      function armSettled() {
        clearTimeout(settledTimer);
        const snapshot = countModeDivs();
        settledTimer = setTimeout(() => {
          requestAnimationFrame(() => {
            if (done) return;
            if (countModeDivs() === snapshot) finish(false);
            else armSettled();
          });
        }, STABLE_MS);
      }

      mo = new MutationObserver(() => {
        armSettled();
      });
      mo.observe(observeRoot, { childList: true, subtree: true });

      nudgeScrollRoot(scrollRoot);
      requestAnimationFrame(() => {
        nudgeScrollRoot(scrollRoot);
        armSettled();
      });

      nudgeIv = setInterval(() => {
        if (done) return;
        if (Date.now() - t0 >= MAX_MS) {
          finish(true);
          return;
        }
        nudgeScrollRoot(scrollRoot);
      }, NUDGE_MS);

      maxTimer = setTimeout(() => finish(true), MAX_MS);
    });
  }

  function downloadFile(filename, content, mime, onDone) {
    const blob = new Blob([content], { type: mime });
    const url = URL.createObjectURL(blob);
    const cleanup = () => setTimeout(() => URL.revokeObjectURL(url), 1000);

    if (typeof GM_download === 'function') {
      try {
        GM_download({
          url,
          name: filename,
          saveAs: false,
          onload: () => { cleanup(); onDone && onDone(null); },
          onerror: (err) => {
            console.error('[对话导出] GM_download 失败，回退到 <a download>：', err);
            cleanup();
            fallbackAnchorDownload(filename, content, mime, onDone);
          },
          ontimeout: () => {
            console.error('[对话导出] GM_download 超时，回退到 <a download>');
            cleanup();
            fallbackAnchorDownload(filename, content, mime, onDone);
          },
        });
        return;
      } catch (err) {
        console.error('[对话导出] GM_download 调用抛错，回退到 <a download>：', err);
        cleanup();
      }
    }

    fallbackAnchorDownload(filename, content, mime, onDone);
  }

  // 兜底：游离 <a download> + stopPropagation，绕开 SPA 路由全局 click
  function fallbackAnchorDownload(filename, content, mime, onDone) {
    const blob = new Blob([content], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.rel = 'noopener';
    a.addEventListener('click', (e) => e.stopPropagation(), { capture: true });
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    onDone && onDone(null);
  }

  function flashToast(btn, msg) {
    let toast = btn._toast;
    if (!toast) {
      toast = document.createElement('span');
      toast.style.cssText = [
        'position:absolute',
        'right:0',
        'bottom:48px',
        'padding:6px 10px',
        'background:rgba(0,0,0,0.78)',
        'color:#fff',
        'border-radius:4px',
        'font-size:12px',
        'white-space:normal',
        'max-width:min(92vw,420px)',
        'text-align:left',
        'pointer-events:none',
        'opacity:0',
        'transition:opacity 0.15s ease',
      ].join(';');
      btn.appendChild(toast);
      btn._toast = toast;
    }
    toast.textContent = msg;
    requestAnimationFrame(() => {
      toast.style.opacity = '1';
    });
    clearTimeout(btn._toastTimer);
    btn._toastTimer = setTimeout(() => {
      toast.style.opacity = '0';
    }, 2000);
  }

  async function onExportClick(btn) {
    if (btn._exportBusy) return;
    btn._exportBusy = true;
    const prevText = btn.textContent;
    btn.disabled = true;
    btn.textContent = '正在加载消息…';
    btn.style.cursor = 'wait';

    try {
      const { hitMaxWait } = await prepareDomForExport();
      const rows = collectRows();
      if (rows.length === 0) {
        flashToast(
          btn,
          hitMaxWait
            ? '没找到任何消息（已达等待上限，请确认在房间内并滚动加载后再试）'
            : '没找到任何消息'
        );
        return;
      }
      const filename = `room_${getRoomId()}_dialogue_${fileStamp(new Date())}.xls`;
      downloadFile(
        filename,
        buildExcel(rows),
        'application/vnd.ms-excel;charset=utf-8'
      );
      let msg = `已导出 ${rows.length} 行`;
      if (hitMaxWait) {
        msg += '（已达自动加载上限；若不全请手动滚一遍聊天后再导出）';
      }
      flashToast(btn, msg);
    } catch (err) {
      console.error('[对话导出] 失败:', err);
      flashToast(btn, '导出失败，详见控制台');
    } finally {
      btn._exportBusy = false;
      btn.disabled = false;
      btn.textContent = prevText;
      btn.style.cursor = 'pointer';
    }
  }

  function isMeaningfulBackground(bg) {
    if (!bg || bg === 'transparent') return false;
    const m = bg.match(/^rgba\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*,\s*([\d.]+)\s*\)$/i);
    if (m && parseFloat(m[4]) < 0.08) return false;
    return true;
  }

  function isVisibleEl(el) {
    const cs = getComputedStyle(el);
    if (cs.visibility === 'hidden' || cs.display === 'none') return false;
    const r = el.getBoundingClientRect();
    return r.width >= 4 && r.height >= 4;
  }

  function findTopNavBarSample() {
    const roots = [
      document.querySelector('#top-app'),
      document.querySelector('body > header'),
      document.querySelector('#content > header'),
      document.querySelector('#content > nav'),
      document.querySelector('body > nav'),
    ].filter(Boolean);
    for (let i = 0; i < roots.length; i++) {
      if (isVisibleEl(roots[i])) return roots[i];
    }
    return null;
  }

  /** 顶栏背景可能是 linear-gradient，优先读完整 background，而不是只读 backgroundColor */
  function pickTopBarBackground(cs) {
    const bg = cs.background;
    if (bg && bg !== 'none' && !/rgba?\(\s*0\s*,\s*0\s*,\s*0\s*,\s*0\s*\)/.test(bg)) {
      return bg;
    }
    if (isMeaningfulBackground(cs.backgroundColor)) return cs.backgroundColor;
    return '';
  }

  function findTopNavControlTextSample(root) {
    if (!root) return null;
    const selector =
      'button:not([disabled]):not(#jinrou-dialogue-export-btn),' +
      'a[href]:not(#jinrou-dialogue-export-btn),' +
      '[role="button"]:not(#jinrou-dialogue-export-btn)';
    const list = root.querySelectorAll(selector);
    for (let i = 0; i < list.length; i++) {
      if (isVisibleEl(list[i])) return list[i];
    }
    return null;
  }

  function borderFromControlComputed(cs) {
    const w = parseFloat(cs.borderTopWidth) || 0;
    if (w > 0 && cs.borderTopStyle && cs.borderTopStyle !== 'none') {
      const same =
        cs.borderTopWidth === cs.borderRightWidth &&
        cs.borderRightWidth === cs.borderBottomWidth &&
        cs.borderBottomWidth === cs.borderLeftWidth;
      if (same) {
        return `${cs.borderTopWidth} ${cs.borderTopStyle} ${cs.borderTopColor}`;
      }
    }
    return '';
  }

  function getExportButtonAppearanceFromTopNav() {
    const fallback = {
      background: 'linear-gradient(#4b4b4b,#1f1f1f)',
      color: '#f3f3f3',
      border: '1px solid #121212',
      borderRadius: '0',
      boxShadow: '0 1px 2px rgba(0,0,0,0.35)',
      padding: '6px 12px',
      fontSize: '14px',
      fontWeight: '',
    };

    const navBarEl = findTopNavBarSample();
    if (!navBarEl) return fallback;
    const navBarCs = getComputedStyle(navBarEl);
    let background = pickTopBarBackground(navBarCs);
    if (!background) {
      const firstChild = navBarEl.firstElementChild;
      if (firstChild) {
        background = pickTopBarBackground(getComputedStyle(firstChild));
      }
    }
    if (!background) background = fallback.background;

    const textSampleEl = findTopNavControlTextSample(navBarEl);
    const textCs = textSampleEl ? getComputedStyle(textSampleEl) : navBarCs;

    let border = borderFromControlComputed(navBarCs);
    if (!border) border = fallback.border;

    let boxShadow = navBarCs.boxShadow && navBarCs.boxShadow !== 'none'
      ? navBarCs.boxShadow
      : fallback.boxShadow;

    const fw = textCs.fontWeight;
    return {
      background,
      color: textCs.color || fallback.color,
      border,
      borderRadius: navBarCs.borderRadius || fallback.borderRadius,
      boxShadow,
      padding: fallback.padding,
      fontSize: textCs.fontSize || fallback.fontSize,
      fontWeight: fw && fw !== 'normal' && String(fw) !== '400' ? fw : '',
    };
  }

  function applyExportButtonNavStyles(btn) {
    const a = getExportButtonAppearanceFromTopNav();
    const fwLine =
      a.fontWeight && a.fontWeight !== 'normal' && String(a.fontWeight) !== '400'
        ? `font-weight:${a.fontWeight}`
        : '';
    btn.style.cssText = [
      'position:fixed',
      'right:16px',
      'bottom:16px',
      'z-index:2147483647',
      `padding:${a.padding}`,
      `background:${a.background}`,
      `color:${a.color}`,
      `border:${a.border}`,
      `border-radius:${a.borderRadius}`,
      `box-shadow:${a.boxShadow}`,
      'cursor:pointer',
      `font-size:${a.fontSize}`,
      'font-family:inherit',
      'line-height:1.4',
      fwLine,
    ]
      .filter(Boolean)
      .join(';');
  }

  function scheduleExportButtonStyleRetries(btn) {
    const delays = [0, 80, 300, 800];
    delays.forEach((ms) => {
      setTimeout(() => {
        if (!document.body.contains(btn)) return;
        applyExportButtonNavStyles(btn);
      }, ms);
    });
  }

  function ensureExportButtonHoverStyle() {
    if (document.getElementById('jinrou-dialogue-export-btn-hover-style')) return;
    const style = document.createElement('style');
    style.id = 'jinrou-dialogue-export-btn-hover-style';
    style.textContent =
      '#jinrou-dialogue-export-btn:hover:not(:disabled){filter:brightness(0.94)}' +
      '#jinrou-dialogue-export-btn:active:not(:disabled){filter:brightness(0.88)}' +
      '#jinrou-dialogue-export-btn:disabled{opacity:0.72;cursor:wait!important}';
    document.head.appendChild(style);
  }

  function injectButton() {
    if (document.getElementById('jinrou-dialogue-export-btn')) return;
    ensureExportButtonHoverStyle();
    const btn = document.createElement('button');
    btn.id = 'jinrou-dialogue-export-btn';
    btn.type = 'button';
    btn.textContent = '导出对话(Excel)';
    applyExportButtonNavStyles(btn);
    scheduleExportButtonStyleRetries(btn);
    btn.addEventListener('click', () => {
      void onExportClick(btn);
    });
    document.body.appendChild(btn);
  }

  let routeWatchInstalled = false;
  let routeRecheckScheduled = false;
  let routeRecheckForce = false;
  let lastEvaluatedPathname = null;
  let pendingInjectObserver = null;
  let pathnamePollTimer = null;

  function disconnectPendingInjectObserver() {
    if (!pendingInjectObserver) return;
    pendingInjectObserver.disconnect();
    pendingInjectObserver = null;
  }

  function removeButtonIfExists() {
    const btn = document.getElementById('jinrou-dialogue-export-btn');
    if (!btn) return;
    if (btn._toastTimer) {
      clearTimeout(btn._toastTimer);
      btn._toastTimer = null;
    }
    if (btn._toast && btn._toast.parentNode === btn) {
      btn._toast.remove();
    }
    btn._toast = null;
    btn.remove();
  }

  function startInjectObserverForRoom() {
    if (!isNumericRoomPage()) return;
    if (document.querySelector('div[mode]') && isCompletedRoomPage()) {
      injectButton();
      return;
    }

    const root = document.documentElement || document.body;
    if (!root) return;

    disconnectPendingInjectObserver();
    pendingInjectObserver = new MutationObserver(() => {
      if (!isNumericRoomPage()) return;
      if (!document.querySelector('div[mode]') || !isCompletedRoomPage()) return;
      disconnectPendingInjectObserver();
      injectButton();
    });
    pendingInjectObserver.observe(root, { childList: true, subtree: true });
  }

  function reevaluateButtonForCurrentRoute(force) {
    const pathname = location.pathname;
    if (!force && pathname === lastEvaluatedPathname) return;
    lastEvaluatedPathname = pathname;

    disconnectPendingInjectObserver();
    if (!isNumericRoomPage()) {
      removeButtonIfExists();
      return;
    }

    // 每次切换到 room 页面都从零开始验证，避免沿用旧页面状态。
    removeButtonIfExists();
    startInjectObserverForRoom();
  }

  function scheduleRouteRecheck(force) {
    routeRecheckForce = routeRecheckForce || !!force;
    if (routeRecheckScheduled) return;
    routeRecheckScheduled = true;
    setTimeout(() => {
      routeRecheckScheduled = false;
      const forceNow = routeRecheckForce;
      routeRecheckForce = false;
      reevaluateButtonForCurrentRoute(forceNow);
    }, 0);
  }

  function installRouteWatchers() {
    if (routeWatchInstalled) return;
    routeWatchInstalled = true;

    const rawPushState = history.pushState;
    const rawReplaceState = history.replaceState;

    history.pushState = function pushStateWrapped() {
      const ret = rawPushState.apply(this, arguments);
      scheduleRouteRecheck(true);
      return ret;
    };

    history.replaceState = function replaceStateWrapped() {
      const ret = rawReplaceState.apply(this, arguments);
      scheduleRouteRecheck(true);
      return ret;
    };

    window.addEventListener('popstate', () => {
      scheduleRouteRecheck(true);
    });
    window.addEventListener('hashchange', () => {
      scheduleRouteRecheck(false);
    });

    // 某些站点在隔离上下文下不会命中 pushState 包装，这里用轻量轮询兜底。
    pathnamePollTimer = setInterval(() => {
      if (location.pathname !== lastEvaluatedPathname) {
        scheduleRouteRecheck(true);
      }
    }, 300);
  }

  function bootstrapRouteAwareInjection() {
    installRouteWatchers();
    scheduleRouteRecheck(true);
  }

  if (document.body) {
    bootstrapRouteAwareInjection();
  } else {
    window.addEventListener('DOMContentLoaded', bootstrapRouteAwareInjection, { once: true });
  }
})();
