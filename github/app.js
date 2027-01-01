(function () {
  'use strict';

  var TOKEN_KEY = 'vbi_rwb_token';
  var THEME_KEY = 'vbi_rwb_theme';
  var SEEN_VERSION_KEY = 'vbi_rwb_seen_version';
  var RELOADED_BUILD_KEY = 'vbi_rwb_reloaded_build';
  var UPDATE_CHECK_INTERVAL_MS = 10 * 60 * 1000;
  var SAFE_QUERY_PARAMS = {
    tab: 1,
    view: 1,
    mode: 1,
    date: 1,
    day: 1,
    theme: 1,
    contract: 1,
    embed: 1,
    v: 1,
    lang: 1
  };

  var GAS_ORIGIN = 'https://script.google.com';
  // Должно совпадать с секретом GAS_DEPLOYMENT_ID в GitHub Actions.
  // Можно переопределить без правки JS через <meta name="gas-deploy-id" content="..."> в index.html.
  var metaDeploy = document.querySelector('meta[name="gas-deploy-id"]');
  var metaDeployId = metaDeploy ? String(metaDeploy.getAttribute('content') || '').trim() : '';
  var DEFAULT_DEPLOY_ID = 'AKfycbzuWvTLe0cAf16jE4HpZEQvrrdfUas28u7dmw41wZUHw2KaHCC1tBvATiSKrAGTIzJRWg';
  var DEPLOY_ID = /^[A-Za-z0-9_-]{20,}$/.test(metaDeployId) ? metaDeployId : DEFAULT_DEPLOY_ID;
  var GAS_URL = GAS_ORIGIN + '/macros/s/' + DEPLOY_ID + '/exec';
  var GAS_URL_RE = /^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]{20,}\/exec$/;
  var TRUSTED_ORIGIN_RE = /^https:\/\/([a-z0-9-]+\.)?(script\.google\.com|googleusercontent\.com)$/i;
  var SVG_NS = 'http://www.w3.org/2000/svg';
  var RWB_PATH =
    'M23.514 27.096h-5.318l-3.34-5.88H0v-4.222h16.722c1.925 0 3.485-1.545 3.485-3.451s-1.56-3.452-3.485-3.452H0V5.88h17.36c4.276 0 7.743 3.433 7.743 7.668 0 3.339-2.159 6.171-5.167 7.224zm23.306-5.88h-2.707l-4.227-7.47-4.23 7.47H32.95L24.266 5.88h5.314l4.723 8.335 4.722-8.335h1.72l4.722 8.334 4.722-8.334h5.314zm27.478 0h-17.36v-4.222H73.66c1.925 0 3.486-1.545 3.486-3.451s-1.56-3.451-3.486-3.451H56.938V0h5.183v5.88h12.177c4.276 0 7.743 3.433 7.743 7.668s-3.467 7.668-7.743 7.668';

  var stage = document.getElementById('stage');
  var splash = document.getElementById('splash');
  var splashTxt = document.getElementById('splashTxt');
  var splashSub = document.getElementById('splashSub');
  var splashLoader = document.getElementById('splashLoader');
  var splashActs = document.getElementById('splashActs');
  var offlineBar = document.getElementById('offlineBar');
  var fabWrap = document.getElementById('fabWrap');
  var fabMenu = document.getElementById('fabMenu');
  var fabToggle = document.getElementById('fabToggle');
  var fabRoleTxt = document.getElementById('fabRoleTxt');
  var fabSubTxt = document.getElementById('fabSubTxt');
  var fabBadge = document.getElementById('fabBadge');
  var fabDot = document.getElementById('fabDot');
  var actWhatsNew = document.getElementById('actWhatsNew');
  var actCheckUpd = document.getElementById('actCheckUpd');
  var actPrint = document.getElementById('actPrint');
  var actShare = document.getElementById('actShare');
  var actFull = document.getElementById('actFull');
  var actTheme = document.getElementById('actTheme');
  var actInstall = document.getElementById('actInstall');
  var wrapToast = document.getElementById('wrapToast');
  var themeMeta = document.getElementById('themeMeta');
  var iosInstallModal = document.getElementById('iosInstallModal');
  var iosInstallClose = document.getElementById('iosInstallClose');
  var iosInstallDone = document.getElementById('iosInstallDone');
  var whatsNewModal = document.getElementById('whatsNewModal');
  var whatsNewVer = document.getElementById('whatsNewVer');
  var whatsNewDate = document.getElementById('whatsNewDate');
  var whatsNewTitle = document.getElementById('whatsNewTitle');
  var whatsNewSummary = document.getElementById('whatsNewSummary');
  var whatsNewBody = document.getElementById('whatsNewBody');
  var whatsNewClose = document.getElementById('whatsNewClose');
  var whatsNewDone = document.getElementById('whatsNewDone');

  var memoryToken = '';
  var currentToken = '';
  var currentFrame = null;
  var lastFrameSource = null;
  var lastFrameOrigin = '';
  var pendingCmds = [];
  var sessionChannel = '';
  var loadTimer = null;
  var lastStateTs = 0;
  var deferredInstallPrompt = null;
  var loginInstallBtn = null;
  var swRegistration = null;
  var initialBuildId = '';
  var latestRelease = null;
  var pendingReload = false;
  var updateCheckBusy = false;
  var toastTimer = null;
  var verWarn = document.getElementById('verWarn');
  var verWarnSub = document.getElementById('verWarnSub');
  var verWarnRecheck = document.getElementById('verWarnRecheck');
  var verWarnClose = document.getElementById('verWarnClose');
  var lastGasState = null;
  var dismissedMismatchKey = '';

  function syncVersionMismatchBanner() {
    if (!verWarn || !verWarnSub) return;
    if (!lastGasState || lastGasState.role !== 'DEV_ROOT' || !latestRelease || !latestRelease.version) {
      verWarn.hidden = true;
      return;
    }
    var shellVer = String(latestRelease.version || '').trim();
    var shellBuild = String(latestRelease.build || '').trim();
    var gasVer = String(lastGasState.releaseVersion || '').trim();
    var gasBuild = String(lastGasState.buildSha || '').trim();

    var mismatch = false;
    var reason = '';
    if (!gasVer) {
      mismatch = true;
      reason = 'Оболочка: v' + shellVer + (shellBuild && shellBuild !== 'dev' ? '@' + shellBuild : '') + ' · GAS: устаревшая сборка без метки версии · ID: ' + DEPLOY_ID;
    } else if (gasVer !== shellVer) {
      mismatch = true;
      reason = 'Оболочка: v' + shellVer + ' · GAS: v' + gasVer + ' · ID: ' + DEPLOY_ID;
    } else if (shellBuild && shellBuild !== 'dev' && gasBuild && gasBuild !== 'dev' && shellBuild !== gasBuild) {
      mismatch = true;
      reason = 'Оболочка: v' + shellVer + '@' + shellBuild + ' · GAS: v' + gasVer + '@' + gasBuild + ' · ID: ' + DEPLOY_ID;
    }

    var key = shellVer + '@' + shellBuild + '|' + gasVer + '@' + gasBuild;
    if (!mismatch || dismissedMismatchKey === key) {
      verWarn.hidden = true;
      return;
    }
    verWarnSub.textContent = reason + '. Проверьте GAS_DEPLOYMENT_ID и GAS_SCRIPT_ID в GitHub Actions.';
    verWarn.hidden = false;
  }

  function showToast(text) {
    if (!wrapToast || !text) return;
    wrapToast.textContent = String(text);
    wrapToast.hidden = false;
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(function () {
      wrapToast.hidden = true;
    }, 2400);
  }

  function shareCleanUrl() {
    var cleanUrl = window.location.origin + window.location.pathname;
    if (navigator.share) {
      navigator.share({
        title: 'ВБИ — RWB',
        text: 'Портал контроля выполнения работ, ВОР и КС-2',
        url: cleanUrl
      }).catch(function () {});
      return;
    }
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(cleanUrl).then(function () {
        showToast('Чистая ссылка скопирована (без токена)');
      }).catch(function () {
        showToast('Скопируйте адрес сайта из строки браузера');
      });
      return;
    }
    showToast('Скопируйте адрес сайта из строки браузера');
  }

  // На iOS без Fullscreen API кнопка переключает компактный полноэкранный режим портала.

  function storageGet(area, k) {
    try { return area.getItem(k); } catch (e) { return null; }
  }
  function storageSet(area, k, v) {
    try { area.setItem(k, v); return true; } catch (e) { return false; }
  }
  function storageDel(area, k) {
    try { area.removeItem(k); } catch (e) {}
  }

  function lsGet(k) { return storageGet(window.localStorage, k); }
  function lsSet(k, v) { return storageSet(window.localStorage, k, v); }
  function lsDel(k) { storageDel(window.localStorage, k); }
  function ssGet(k) { return storageGet(window.sessionStorage, k); }
  function ssSet(k, v) { return storageSet(window.sessionStorage, k, v); }
  function ssDel(k) { storageDel(window.sessionStorage, k); }

  function isStandalone() {
    if (window.matchMedia && window.matchMedia('(display-mode: standalone)').matches) return true;
    if (window.navigator && window.navigator.standalone === true) return true;
    return false;
  }

  function isIosSafari() {
    var ua = String(window.navigator.userAgent || '');
    var isIos = /iPad|iPhone|iPod/i.test(ua) || (window.navigator.platform === 'MacIntel' && window.navigator.maxTouchPoints > 1);
    var isOtherBrowser = /CriOS|FxiOS|EdgiOS|OPiOS|YaBrowser/i.test(ua);
    return isIos && !isOtherBrowser;
  }

  function canOfferInstall() {
    if (isStandalone()) return false;
    return !!deferredInstallPrompt || isIosSafari();
  }

  function syncInstallUi() {
    var show = canOfferInstall();
    if (actInstall) actInstall.hidden = !show;
    if (loginInstallBtn) loginInstallBtn.hidden = !show;
  }

  function openIosInstallModal() {
    if (!iosInstallModal) return;
    iosInstallModal.hidden = false;
    if (iosInstallDone) {
      try { iosInstallDone.focus(); } catch (e) {}
    }
  }

  function closeIosInstallModal() {
    if (!iosInstallModal) return;
    iosInstallModal.hidden = true;
  }

  function clearNode(node) {
    while (node && node.firstChild) node.removeChild(node.firstChild);
  }

  function renderReleaseSection(title, items, isFix) {
    if (!Array.isArray(items) || !items.length) return null;
    var sec = document.createElement('div');
    var heading = document.createElement('div');
    heading.className = 'rel-section-title';
    heading.textContent = title;
    var list = document.createElement('ul');
    list.className = 'rel-list';
    for (var i = 0; i < items.length; i++) {
      var text = String(items[i] || '').trim();
      if (!text) continue;
      var li = document.createElement('li');
      var dot = document.createElement('span');
      dot.className = isFix ? 'rel-bullet fix' : 'rel-bullet';
      dot.setAttribute('aria-hidden', 'true');
      var span = document.createElement('span');
      span.textContent = text;
      li.appendChild(dot);
      li.appendChild(span);
      list.appendChild(li);
    }
    if (!list.childNodes.length) return null;
    sec.appendChild(heading);
    sec.appendChild(list);
    return sec;
  }

  function openWhatsNewModal(release) {
    var data = release || latestRelease;
    if (!whatsNewModal || !data) return;

    var verStr = data.version ? 'v' + String(data.version).slice(0, 20) : 'Обновление';
    whatsNewVer.textContent = verStr;
    whatsNewDate.textContent = data.date ? String(data.date).slice(0, 24) : '';
    whatsNewTitle.textContent = data.title ? String(data.title).slice(0, 80) : 'Обновление ВБИ — RWB';
    whatsNewSummary.textContent = data.summary ? String(data.summary).slice(0, 240) : '';
    whatsNewSummary.hidden = !whatsNewSummary.textContent;

    clearNode(whatsNewBody);
    var updatedSec = renderReleaseSection('Обновлено', Array.isArray(data.updated) ? data.updated.slice(0, 16) : [], false);
    if (updatedSec) whatsNewBody.appendChild(updatedSec);
    var fixedSec = renderReleaseSection('Исправлено', Array.isArray(data.fixed) ? data.fixed.slice(0, 16) : [], true);
    if (fixedSec) whatsNewBody.appendChild(fixedSec);

    whatsNewModal.hidden = false;
    if (whatsNewDone) {
      try { whatsNewDone.focus(); } catch (e) {}
    }
  }

  function closeWhatsNewModal() {
    if (!whatsNewModal) return;
    whatsNewModal.hidden = true;
    if (latestRelease && latestRelease.version) {
      lsSet(SEEN_VERSION_KEY, String(latestRelease.version));
    }
  }

  function triggerReloadForBuild(buildKey) {
    if (pendingReload) return;
    if (buildKey && ssGet(RELOADED_BUILD_KEY) === buildKey) return;
    pendingReload = true;
    if (buildKey) ssSet(RELOADED_BUILD_KEY, buildKey);
    if (swRegistration && swRegistration.waiting) {
      try { swRegistration.waiting.postMessage({ type: 'SKIP_WAITING' }); } catch (e) {}
    }
    setTimeout(function () {
      window.location.reload();
    }, 180);
  }

  function checkForUpdates(manual) {
    if (updateCheckBusy || navigator.onLine === false) {
      if (manual && actCheckUpd) actCheckUpd.textContent = 'Нет сети';
      return;
    }
    updateCheckBusy = true;
    if (manual && actCheckUpd) actCheckUpd.textContent = 'Проверка…';

    if (swRegistration && typeof swRegistration.update === 'function') {
      try { swRegistration.update().catch(function () {}); } catch (e) {}
    }

    fetch('./version.json?t=' + Date.now(), { cache: 'no-store' })
      .then(function (res) {
        if (!res || !res.ok) return null;
        return res.json();
      })
      .then(function (data) {
        if (!data || typeof data !== 'object') return;
        latestRelease = data;
        var ver = String(data.version || '').trim();
        var build = String(data.build || ver).trim();
        var buildKey = ver + '@' + build;

        if (actWhatsNew && ver) {
          actWhatsNew.textContent = 'Что нового (v' + ver + ')';
        }
        syncVersionMismatchBanner();

        if (!initialBuildId) {
          initialBuildId = buildKey;
          ssSet(RELOADED_BUILD_KEY, buildKey);
          var seen = String(lsGet(SEEN_VERSION_KEY) || '').trim();
          if (ver && seen !== ver && (!iosInstallModal || iosInstallModal.hidden)) {
            openWhatsNewModal(data);
          }
          if (manual) {
            showToast('Установлена последняя версия' + (ver ? ' (v' + ver + ')' : ''));
            if (actCheckUpd) actCheckUpd.textContent = 'Проверить обновления';
          }
          return;
        }

        if (buildKey && buildKey !== initialBuildId) {
          if (manual) showToast('Загрузка обновления…');
          triggerReloadForBuild(buildKey);
          return;
        }

        if (manual) {
          showToast('Установлена последняя версия' + (ver ? ' (v' + ver + ')' : ''));
          if (actCheckUpd) actCheckUpd.textContent = 'Проверить обновления';
        }
      })
      .catch(function () {
        if (manual && actCheckUpd) {
          actCheckUpd.textContent = 'Проверить обновления';
        }
      })
      .then(function () {
        updateCheckBusy = false;
      });
  }

  function triggerInstall() {
    setFabOpen(false);
    if (deferredInstallPrompt) {
      var promptEvent = deferredInstallPrompt;
      deferredInstallPrompt = null;
      try {
        promptEvent.prompt();
        if (promptEvent.userChoice && typeof promptEvent.userChoice.then === 'function') {
          promptEvent.userChoice.then(function () {
            syncInstallUi();
          }).catch(function () {
            syncInstallUi();
          });
        }
      } catch (e) {}
      syncInstallUi();
      return;
    }
    if (isIosSafari() && !isStandalone()) {
      openIosInstallModal();
    }
  }

  function genChannel() {
    var arr = new Uint8Array(16);
    if (window.crypto && window.crypto.getRandomValues) {
      window.crypto.getRandomValues(arr);
    } else {
      for (var i = 0; i < arr.length; i++) arr[i] = Math.floor(Math.random() * 256);
    }
    var out = '';
    for (var j = 0; j < arr.length; j++) {
      out += ('0' + arr[j].toString(16)).slice(-2);
    }
    return out;
  }

  function getTheme() {
    var q = new URLSearchParams(window.location.search).get('theme');
    if (q === 'light' || q === 'dark') return q;
    var saved = lsGet(THEME_KEY);
    if (saved === 'light' || saved === 'dark') return saved;
    if (window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches) {
      return 'dark';
    }
    return 'light';
  }

  function applyTheme(theme, notifyFrame) {
    var t = theme === 'dark' ? 'dark' : 'light';
    document.documentElement.setAttribute('data-theme', t);
    themeMeta.setAttribute('content', t === 'dark' ? '#140A18' : '#FBFBFA');
    actTheme.textContent = t === 'light' ? 'Тёмная тема' : 'Светлая тема';
    lsSet(THEME_KEY, t);
    if (notifyFrame) sendCmd('theme', t);
  }

  function createLogoSvg(width, height) {
    var svg = document.createElementNS(SVG_NS, 'svg');
    svg.setAttribute('width', String(width));
    svg.setAttribute('height', String(height));
    svg.setAttribute('fill', 'none');
    svg.setAttribute('viewBox', '0 0 83 28');
    svg.setAttribute('aria-hidden', 'true');
    var path = document.createElementNS(SVG_NS, 'path');
    path.setAttribute('fill', '#fff');
    path.setAttribute('d', RWB_PATH);
    svg.appendChild(path);
    return svg;
  }

  function createEyeSvg(off) {
    var svg = document.createElementNS(SVG_NS, 'svg');
    svg.setAttribute('width', '18');
    svg.setAttribute('height', '18');
    svg.setAttribute('viewBox', '0 0 24 24');
    svg.setAttribute('fill', 'none');
    svg.setAttribute('stroke', 'currentColor');
    svg.setAttribute('stroke-width', '2');
    svg.setAttribute('stroke-linecap', 'round');
    svg.setAttribute('stroke-linejoin', 'round');
    svg.setAttribute('aria-hidden', 'true');

    var p1 = document.createElementNS(SVG_NS, 'path');
    if (off) {
      p1.setAttribute('d', 'M10.7 5.1A10.9 10.9 0 0 1 12 5c6.5 0 10 7 10 7a17.6 17.6 0 0 1-2.2 3.2');
      var p2 = document.createElementNS(SVG_NS, 'path');
      p2.setAttribute('d', 'M6.6 6.6A17.8 17.8 0 0 0 2 12s3.5 7 10 7a10.7 10.7 0 0 0 5.4-1.6');
      var ln = document.createElementNS(SVG_NS, 'line');
      ln.setAttribute('x1', '2');
      ln.setAttribute('y1', '2');
      ln.setAttribute('x2', '22');
      ln.setAttribute('y2', '22');
      svg.appendChild(p1);
      svg.appendChild(p2);
      svg.appendChild(ln);
    } else {
      p1.setAttribute('d', 'M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7-10-7-10-7Z');
      var c = document.createElementNS(SVG_NS, 'circle');
      c.setAttribute('cx', '12');
      c.setAttribute('cy', '12');
      c.setAttribute('r', '3');
      svg.appendChild(p1);
      svg.appendChild(c);
    }
    return svg;
  }

  function sanitizeTokenInput(raw) {
    var s = String(raw || '').replace(/[\u200B-\u200D\uFEFF]/g, '').trim();
    if (!s) return '';
    if (/^https?:\/\//i.test(s) || s.indexOf('token=') >= 0) {
      try {
        var parsed = /^https?:\/\//i.test(s) ? new URL(s) : new URL(s, 'https://example.invalid/');
        var qTok = parsed.searchParams.get('token');
        if (qTok) return qTok.replace(/[\u200B-\u200D\uFEFF]/g, '').trim();
        var hash = String(parsed.hash || '').replace(/^#/, '');
        if (hash) {
          var hp = new URLSearchParams(hash);
          var hTok = hp.get('token');
          if (hTok) return hTok.replace(/[\u200B-\u200D\uFEFF]/g, '').trim();
        }
      } catch (e) {}
    }
    return s;
  }

  function isReasonableToken(tok) {
    return tok.length >= 6 && tok.length <= 256 && !/[\s<>"'`]/.test(tok);
  }

  function guessRoleLabel(token) {
    var t = String(token || '').trim().toLowerCase();
    if (!t) return 'Гость';
    if (t.indexOf('dev_') === 0) return 'Разработчик';
    if (t.indexOf('boss_') === 0 || t.indexOf('dir_') === 0) return 'Руководитель';
    if (t.indexOf('ctr_') === 0) return 'Подрядчик';
    if (/^obs\d?_/.test(t)) return 'Наблюдатель';
    if (t.indexOf('rwb_') === 0) return 'Защищённый вход';
    return 'Портал';
  }

  function setRoleTitle(roleLabel, tabTitle, pending) {
    var parts = [];
    if (tabTitle) parts.push(tabTitle);
    if (roleLabel) parts.push(roleLabel);
    var prefix = pending > 0 ? '(' + pending + ') ' : '';
    document.title = prefix + 'ВБИ — RWB' + (parts.length ? ' · ' + parts.join(' — ') : '');
  }

  function setFabOpen(open) {
    fabMenu.classList.toggle('open', open);
    fabWrap.classList.toggle('open', open);
    fabToggle.setAttribute('aria-expanded', open ? 'true' : 'false');
  }

  function updateOnlineState() {
    var online = navigator.onLine !== false;
    offlineBar.classList.toggle('on', !online);
    fabDot.classList.toggle('warn', !online);
  }

  function clearLoadTimer() {
    if (loadTimer) {
      clearTimeout(loadTimer);
      loadTimer = null;
    }
  }

  function showSplash(title, sub, timedOut) {
    splash.classList.remove('hide');
    splashTxt.textContent = title || 'Загрузка ВБИ — RWB…';
    splashSub.textContent = sub || 'Подключение к защищённому серверу Google Apps Script';
    splashLoader.hidden = !!timedOut;
    splashActs.classList.toggle('on', !!timedOut);
  }

  function hideSplash() {
    clearLoadTimer();
    splash.classList.add('hide');
  }

  function readSafeInsets() {
    if (!document.body || !window.getComputedStyle) return '0,0,0,0';
    var probe = document.createElement('div');
    probe.className = 'safe-probe';
    probe.setAttribute('aria-hidden', 'true');
    document.body.appendChild(probe);
    var cs = window.getComputedStyle(probe);
    var vals = [cs.paddingTop, cs.paddingRight, cs.paddingBottom, cs.paddingLeft].map(function (v) {
      var n = Math.round(parseFloat(v) || 0);
      return n > 0 && n <= 200 ? n : 0;
    });
    document.body.removeChild(probe);
    return vals.join(',');
  }

  function isFrameDescendant(src, rootWin) {
    if (!src || !rootWin) return false;
    if (src === rootWin) return true;
    try {
      if (src.parent === rootWin || (src.parent && src.parent.parent === rootWin)) return true;
    } catch (e) {}
    try {
      if (rootWin.frames) {
        for (var i = 0; i < rootWin.frames.length; i++) {
          var ch = rootWin.frames[i];
          if (ch === src) return true;
          try {
            if (ch.frames) {
              for (var j = 0; j < ch.frames.length; j++) {
                if (ch.frames[j] === src) return true;
              }
            }
          } catch (e2) {}
        }
      }
    } catch (e3) {}
    try {
      return src.top === window;
    } catch (e4) {
      return false;
    }
  }

  function unmountFrame() {
    clearLoadTimer();
    if (currentFrame) {
      try { currentFrame.src = 'about:blank'; } catch (e) {}
      currentFrame.onload = null;
      currentFrame.onerror = null;
      if (currentFrame.parentNode) currentFrame.parentNode.removeChild(currentFrame);
      currentFrame = null;
    }
    lastFrameSource = null;
    lastFrameOrigin = '';
    pendingCmds = [];
    sessionChannel = '';
    stage.classList.remove('has-frame');
    clearNode(stage);
  }

  function postMsgToPortal(msg) {
    var delivered = false;
    if (lastFrameSource && lastFrameOrigin && TRUSTED_ORIGIN_RE.test(lastFrameOrigin)) {
      try {
        lastFrameSource.postMessage(msg, lastFrameOrigin);
        delivered = true;
      } catch (e) {}
    }
    if (!delivered && currentFrame && currentFrame.contentWindow) {
      try {
        currentFrame.contentWindow.postMessage(msg, GAS_ORIGIN);
      } catch (e2) {}
    }
    return delivered;
  }

  function flushPendingCmds() {
    if (!pendingCmds.length || !lastFrameSource) return;
    var list = pendingCmds.slice();
    pendingCmds = [];
    for (var i = 0; i < list.length; i++) {
      postMsgToPortal(list[i]);
    }
  }

  function sendCmd(action, value) {
    if (!currentFrame || !sessionChannel) return;
    var act = String(action || '');
    var msg = {
      type: 'RWB_CMD',
      action: act,
      channel: sessionChannel
    };
    if (typeof value !== 'undefined') msg.value = value;
    var sent = postMsgToPortal(msg);
    if (!sent) {
      for (var i = pendingCmds.length - 1; i >= 0; i--) {
        if (pendingCmds[i].action === act) pendingCmds.splice(i, 1);
      }
      pendingCmds.push(msg);
      if (pendingCmds.length > 20) pendingCmds.shift();
    }
  }

  function resolveAndHideToken() {
    var q = new URLSearchParams(window.location.search);
    var urlToken = sanitizeTokenInput(q.get('token'));
    var changed = false;

    if (urlToken) {
      q.delete('token');
      changed = true;
    }

    var rawHash = String(window.location.hash || '').replace(/^#/, '');
    var hashToken = '';
    var newHash = window.location.hash;
    if (rawHash && rawHash.indexOf('token=') >= 0) {
      var hp = new URLSearchParams(rawHash);
      hashToken = sanitizeTokenInput(hp.get('token'));
      if (hashToken) {
        hp.delete('token');
        var hs = hp.toString();
        newHash = hs ? '#' + hs : '';
        changed = true;
      }
    }

    var found = urlToken || hashToken;
    if (changed) {
      var qs = q.toString();
      try {
        window.history.replaceState({}, document.title, window.location.pathname + (qs ? '?' + qs : '') + newHash);
      } catch (e) {}
    }

    // Токен из URL держим в sessionStorage (живёт только до закрытия вкладки),
    // а в localStorage сохраняем лишь при явном согласии пользователя «Запомнить».
    if (found && isReasonableToken(found)) {
      ssSet(TOKEN_KEY, found);
      memoryToken = found;
      return found;
    }
    var sessionSaved = sanitizeTokenInput(ssGet(TOKEN_KEY));
    if (sessionSaved && isReasonableToken(sessionSaved)) {
      memoryToken = sessionSaved;
      return sessionSaved;
    }
    var saved = sanitizeTokenInput(lsGet(TOKEN_KEY));
    if (saved && isReasonableToken(saved)) {
      memoryToken = saved;
      return saved;
    }
    return memoryToken || '';
  }

  function buildTargetUrl(token, ch) {
    if (!GAS_URL_RE.test(GAS_URL)) {
      throw new Error('Некорректный адрес развёртывания Google Apps Script.');
    }
    var u = new URL(GAS_URL);
    var p = new URLSearchParams(window.location.search);
    var count = 0;
    p.forEach(function (v, k) {
      if (count >= 12) return;
      if (Object.prototype.hasOwnProperty.call(SAFE_QUERY_PARAMS, k)) {
        var val = String(v || '').slice(0, 64);
        if (val) {
          u.searchParams.set(k, val);
          count++;
        }
      }
    });
    if (!u.searchParams.has('theme')) {
      u.searchParams.set('theme', document.documentElement.getAttribute('data-theme') || 'light');
    }
    var orig = String(window.location.origin || '');
    if (/^(https:\/\/[a-z0-9-]+\.github\.io|http:\/\/localhost(?::\d+)?|http:\/\/127\.0\.0\.1(?::\d+)?)$/i.test(orig)) {
      u.searchParams.set('host', orig);
    }
    u.searchParams.set('safe', readSafeInsets());
    u.searchParams.set('ch', ch);
    u.searchParams.set('token', token);
    return u.toString();
  }

  function mount(token) {
    var clean = sanitizeTokenInput(token);
    if (!isReasonableToken(clean)) {
      showLogin('Некорректный формат токена. Проверьте, что ссылка скопирована полностью.');
      return;
    }

    loginInstallBtn = null;
    currentToken = clean;
    memoryToken = clean;
    ssSet(TOKEN_KEY, clean);
    lastStateTs = 0;

    var initialRole = guessRoleLabel(clean);
    setRoleTitle(initialRole, '', 0);
    fabRoleTxt.textContent = initialRole;
    fabSubTxt.textContent = 'ВБИ — RWB Enterprise';
    fabBadge.hidden = true;
    setFabOpen(false);
    syncInstallUi();

    if (navigator.onLine === false) {
      unmountFrame();
      fabWrap.classList.add('on');
      showSplash(
        'Нет подключения к сети',
        'Проверьте интернет-соединение и нажмите «Повторить».',
        true
      );
      return;
    }

    unmountFrame();
    var ch = genChannel();
    var targetUrl;
    try {
      targetUrl = buildTargetUrl(clean, ch);
    } catch (err) {
      showLogin(err.message);
      return;
    }

    showSplash(
      'Загрузка: ВБИ — RWB',
      initialRole === 'Защищённый вход'
        ? 'Проверка токена и открытие портала…'
        : 'Роль: ' + initialRole + ' · подключение к серверу…',
      false
    );

    var f = document.createElement('iframe');
    f.setAttribute('title', 'ВБИ — RWB Enterprise');
    f.setAttribute('allow', 'camera *; microphone *; clipboard-write *; fullscreen *');
    f.setAttribute('referrerpolicy', 'no-referrer');
    f.setAttribute(
      'sandbox',
      'allow-scripts allow-same-origin allow-forms allow-popups allow-popups-to-escape-sandbox allow-downloads allow-modals allow-top-navigation-by-user-activation'
    );

    f.onload = function () {
      hideSplash();
      setTimeout(function () {
        sendCmd('ping');
        sendCmd('safearea', readSafeInsets());
        sendCmd('theme', document.documentElement.getAttribute('data-theme') || 'light');
      }, 450);
    };
    f.onerror = function () {
      showSplash(
        'Не удалось загрузить портал',
        'Сервер Google Apps Script не ответил. Попробуйте повторить или проверить токен.',
        true
      );
    };

    clearLoadTimer();
    loadTimer = setTimeout(function () {
      if (!lastStateTs) {
        showSplash(
          'Загрузка занимает больше обычного',
          'Проверьте интернет или блокировщики рекламы, либо перезагрузите окно.',
          true
        );
      }
    }, 15000);

    sessionChannel = ch;
    currentFrame = f;
    stage.classList.add('has-frame');
    f.src = targetUrl;
    stage.appendChild(f);
    fabWrap.classList.add('on');
  }

  function showLogin(msg) {
    hideSplash();
    unmountFrame();
    setFabOpen(false);
    fabWrap.classList.remove('on');
    setRoleTitle('', '', 0);
    clearNode(stage);

    var wrap = document.createElement('div');
    wrap.className = 'gate-wrap';

    var card = document.createElement('div');
    card.className = 'gate';

    var head = document.createElement('div');
    head.className = 'gate-head';
    var brand = document.createElement('div');
    brand.className = 'gate-brand';
    var logo = document.createElement('div');
    logo.className = 'gate-logo';
    logo.appendChild(createLogoSvg(30, 11));
    var titleWrap = document.createElement('div');
    titleWrap.className = 'gate-title-wrap';
    var h1 = document.createElement('h1');
    h1.textContent = 'ВБИ — RWB';
    var kicker = document.createElement('div');
    kicker.className = 'gate-kicker';
    kicker.textContent = 'Контроль работ, ВОР и КС-2';
    titleWrap.appendChild(h1);
    titleWrap.appendChild(kicker);
    brand.appendChild(logo);
    brand.appendChild(titleWrap);

    var themeBtn = document.createElement('button');
    themeBtn.type = 'button';
    themeBtn.className = 'theme-btn';
    function syncThemeBtn() {
      themeBtn.textContent = document.documentElement.getAttribute('data-theme') === 'light' ? 'Тёмная' : 'Светлая';
    }
    syncThemeBtn();
    themeBtn.addEventListener('click', function () {
      var next = document.documentElement.getAttribute('data-theme') === 'light' ? 'dark' : 'light';
      applyTheme(next, false);
      syncThemeBtn();
    });

    head.appendChild(brand);
    head.appendChild(themeBtn);

    var lead = document.createElement('p');
    lead.className = 'lead';
    lead.textContent = 'Введите персональный токен доступа или вставьте полную ссылку входа. Токен сразу скроется из адресной строки.';

    var fld = document.createElement('div');
    fld.className = 'fld';
    var lbl = document.createElement('label');
    lbl.setAttribute('for', 'tokInp');
    lbl.textContent = 'Персональный токен доступа';

    var inpBox = document.createElement('div');
    inpBox.className = 'inp-box';
    var inp = document.createElement('input');
    inp.id = 'tokInp';
    inp.type = 'password';
    inp.placeholder = 'Вставьте токен или ссылку…';
    inp.autocomplete = 'off';
    inp.autocapitalize = 'none';
    inp.spellcheck = false;

    var eyeBtn = document.createElement('button');
    eyeBtn.type = 'button';
    eyeBtn.className = 'eye-btn';
    eyeBtn.setAttribute('aria-label', 'Показать или скрыть токен');
    eyeBtn.appendChild(createEyeSvg(false));

    inpBox.appendChild(inp);
    inpBox.appendChild(eyeBtn);
    fld.appendChild(lbl);
    fld.appendChild(inpBox);

    var chkLbl = document.createElement('label');
    chkLbl.className = 'chk';
    var rememberChk = document.createElement('input');
    rememberChk.type = 'checkbox';
    rememberChk.id = 'rememberChk';
    // По умолчанию ВЫКЛЮЧЕНО для безопасности на общих и рабочих устройствах
    rememberChk.checked = false;
    var chkText = document.createElement('span');
    chkText.textContent = 'Запомнить на этом устройстве';
    chkLbl.appendChild(rememberChk);
    chkLbl.appendChild(chkText);

    var loginBtn = document.createElement('button');
    loginBtn.type = 'button';
    loginBtn.className = 'btn pri';
    loginBtn.textContent = 'Войти в портал';

    loginInstallBtn = document.createElement('button');
    loginInstallBtn.type = 'button';
    loginInstallBtn.className = 'btn install-ghost';
    loginInstallBtn.textContent = 'Установить как приложение на экран «Домой»';
    loginInstallBtn.hidden = !canOfferInstall();
    loginInstallBtn.addEventListener('click', triggerInstall);

    var errBox = document.createElement('div');
    errBox.className = 'err';
    errBox.setAttribute('role', 'alert');
    if (msg) errBox.textContent = msg;

    var hint = document.createElement('div');
    hint.className = 'hint';
    hint.textContent = 'Без галочки «Запомнить» токен удаляется автоматически при закрытии вкладки браузера.';

    card.appendChild(head);
    card.appendChild(lead);
    card.appendChild(fld);
    card.appendChild(chkLbl);
    card.appendChild(loginBtn);
    card.appendChild(loginInstallBtn);
    card.appendChild(errBox);
    card.appendChild(hint);
    wrap.appendChild(card);
    stage.appendChild(wrap);

    eyeBtn.addEventListener('click', function () {
      var show = inp.type === 'password';
      inp.type = show ? 'text' : 'password';
      clearNode(eyeBtn);
      eyeBtn.appendChild(createEyeSvg(show));
      inp.focus();
    });

    function submit() {
      var tok = sanitizeTokenInput(inp.value);
      if (!tok) {
        errBox.textContent = 'Введите токен доступа или вставьте ссылку.';
        inp.focus();
        return;
      }
      if (!isReasonableToken(tok)) {
        errBox.textContent = 'Некорректный формат токена (проверьте отсутствие пробелов и лишних символов).';
        inp.focus();
        return;
      }
      if (rememberChk.checked) {
        lsSet(TOKEN_KEY, tok);
      } else {
        lsDel(TOKEN_KEY);
      }
      ssSet(TOKEN_KEY, tok);
      memoryToken = tok;
      mount(tok);
    }

    loginBtn.addEventListener('click', submit);
    inp.addEventListener('keydown', function (e) {
      if (e.key === 'Enter') {
        e.preventDefault();
        submit();
      }
    });
    inp.addEventListener('input', function () {
      if (errBox.textContent) errBox.textContent = '';
    });
    if (!isIosSafari()) {
      setTimeout(function () { try { inp.focus(); } catch (e) {} }, 50);
    }
  }

  function logout(message) {
    lsDel(TOKEN_KEY);
    ssDel(TOKEN_KEY);
    memoryToken = '';
    currentToken = '';
    showLogin(message || 'Токен удалён из памяти этого браузера.');
  }

  window.addEventListener('message', function (e) {
    if (!e || !e.origin || !TRUSTED_ORIGIN_RE.test(e.origin)) return;
    if (!currentFrame || !isFrameDescendant(e.source, currentFrame.contentWindow)) return;
    var d = e.data;
    if (!d || typeof d !== 'object') return;
    if (!sessionChannel || d.channel !== sessionChannel) return;

    if (d.type === 'RWB_OPEN_URL') {
      var target = typeof d.url === 'string' ? d.url.trim() : '';
      if (!/^https:\/\/([a-z0-9-]+\.)?(google\.com|googleusercontent\.com)\//i.test(target)) return;
      var opened = null;
      try {
        opened = window.open(target, '_blank', 'noopener,noreferrer');
      } catch (errOpen) {}
      if (!opened) {
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(target).then(function () {
            showToast('Браузер заблокировал вкладку — ссылка скопирована');
          }).catch(function () {
            showToast('Разрешите всплывающие окна в настройках браузера');
          });
        } else {
          showToast('Разрешите всплывающие окна в настройках браузера');
        }
      }
      return;
    }

    if (d.type !== 'RWB_STATE') return;

    var firstLink = !lastFrameSource;
    lastFrameSource = e.source;
    lastFrameOrigin = e.origin;
    if (firstLink) {
      sendCmd('safearea', readSafeInsets());
    }
    flushPendingCmds();

    lastStateTs = Date.now();
    hideSplash();

    var roleLabel = typeof d.roleLabel === 'string' ? d.roleLabel.slice(0, 48) : '';
    var userLabel = typeof d.label === 'string' ? d.label.slice(0, 64) : '';
    var scope = typeof d.scope === 'string' ? d.scope.slice(0, 64) : '';
    var tabTitle = typeof d.tabTitle === 'string' ? d.tabTitle.slice(0, 40) : '';
    var pending = typeof d.pending === 'number' && isFinite(d.pending) && d.pending > 0 ? Math.floor(d.pending) : 0;

    setRoleTitle(roleLabel || userLabel || guessRoleLabel(currentToken), tabTitle, pending);
    fabRoleTxt.textContent = roleLabel || 'Портал';
    fabSubTxt.textContent = [userLabel, scope].filter(Boolean).join(' · ') || 'ВБИ — RWB Enterprise';

    if (pending > 0) {
      fabBadge.textContent = String(pending > 99 ? '99+' : pending);
      fabBadge.hidden = false;
    } else {
      fabBadge.hidden = true;
    }

    if (d.theme === 'light' || d.theme === 'dark') {
      applyTheme(d.theme, false);
    }

    var hideFab = !!(d.overlayOpen || d.kbdOpen);
    fabWrap.classList.toggle('hide-for-overlay', hideFab);
    if (verWarn) verWarn.classList.toggle('hide-for-overlay', hideFab);
    if (hideFab && fabMenu.classList.contains('open')) {
      setFabOpen(false);
    }

    lastGasState = {
      role: typeof d.role === 'string' ? d.role.slice(0, 32) : '',
      releaseVersion: typeof d.releaseVersion === 'string' ? d.releaseVersion.slice(0, 24) : '',
      buildSha: typeof d.buildSha === 'string' ? d.buildSha.slice(0, 16) : ''
    };
    syncVersionMismatchBanner();
  });

  if (verWarnClose) {
    verWarnClose.addEventListener('click', function () {
      if (latestRelease && lastGasState) {
        dismissedMismatchKey =
          String(latestRelease.version || '').trim() + '@' + String(latestRelease.build || '').trim() + '|' +
          String(lastGasState.releaseVersion || '').trim() + '@' + String(lastGasState.buildSha || '').trim();
      }
      if (verWarn) verWarn.hidden = true;
    });
  }
  if (verWarnRecheck) {
    verWarnRecheck.addEventListener('click', function () {
      dismissedMismatchKey = '';
      checkForUpdates(true);
      syncVersionMismatchBanner();
    });
  }

  fabToggle.addEventListener('click', function (e) {
    e.stopPropagation();
    setFabOpen(!fabMenu.classList.contains('open'));
  });
  document.addEventListener('click', function (e) {
    if (fabMenu.classList.contains('open') && !fabWrap.contains(e.target)) {
      setFabOpen(false);
    }
  });
  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape') {
      if (whatsNewModal && !whatsNewModal.hidden) closeWhatsNewModal();
      else if (iosInstallModal && !iosInstallModal.hidden) closeIosInstallModal();
      else if (fabMenu.classList.contains('open')) setFabOpen(false);
    }
  });

  if (whatsNewModal) {
    whatsNewModal.addEventListener('click', function (e) {
      if (e.target === whatsNewModal) closeWhatsNewModal();
    });
  }
  if (whatsNewClose) whatsNewClose.addEventListener('click', closeWhatsNewModal);
  if (whatsNewDone) whatsNewDone.addEventListener('click', closeWhatsNewModal);

  if (iosInstallModal) {
    iosInstallModal.addEventListener('click', function (e) {
      if (e.target === iosInstallModal) closeIosInstallModal();
    });
  }
  if (iosInstallClose) iosInstallClose.addEventListener('click', closeIosInstallModal);
  if (iosInstallDone) iosInstallDone.addEventListener('click', closeIosInstallModal);

  if (actWhatsNew) {
    actWhatsNew.addEventListener('click', function () {
      setFabOpen(false);
      if (latestRelease) openWhatsNewModal(latestRelease);
      else checkForUpdates(true);
    });
  }
  if (actCheckUpd) {
    actCheckUpd.addEventListener('click', function () {
      setFabOpen(false);
      checkForUpdates(true);
    });
  }
  if (actPrint) {
    actPrint.addEventListener('click', function () {
      setFabOpen(false);
      if (currentFrame) sendCmd('print');
      else { try { window.print(); } catch (e) {} }
    });
  }
  if (actShare) {
    actShare.addEventListener('click', function () {
      setFabOpen(false);
      shareCleanUrl();
    });
  }
  document.addEventListener('keydown', function (e) {
    if ((e.ctrlKey || e.metaKey) && String(e.key || '').toLowerCase() === 'p' && currentFrame) {
      e.preventDefault();
      sendCmd('print');
    }
  });
  document.getElementById('actRefresh').addEventListener('click', function () {
    setFabOpen(false);
    showToast('Обновление данных…');
    sendCmd('refresh');
  });
  document.getElementById('actReload').addEventListener('click', function () {
    setFabOpen(false);
    if (currentToken) mount(currentToken);
  });
  actTheme.addEventListener('click', function () {
    var next = document.documentElement.getAttribute('data-theme') === 'light' ? 'dark' : 'light';
    applyTheme(next, true);
    setFabOpen(false);
  });
  actFull.addEventListener('click', function () {
    setFabOpen(false);
    var doc = document;
    var el = doc.documentElement;
    if (doc.fullscreenEnabled || doc.webkitFullscreenEnabled) {
      try {
        if (!doc.fullscreenElement && !doc.webkitFullscreenElement) {
          if (el.requestFullscreen) el.requestFullscreen();
          else if (el.webkitRequestFullscreen) el.webkitRequestFullscreen();
        } else {
          if (doc.exitFullscreen) doc.exitFullscreen();
          else if (doc.webkitExitFullscreen) doc.webkitExitFullscreen();
        }
      } catch (e) {}
      return;
    }
    if (currentFrame) {
      sendCmd('togglefull');
      showToast(isStandalone() ? 'Режим полного экрана переключён' : 'Компактный режим. Для экрана без панели Safari добавьте на экран «Домой»');
    } else if (isIosSafari() && !isStandalone()) {
      openIosInstallModal();
    }
  });
  if (actInstall) {
    actInstall.addEventListener('click', triggerInstall);
  }
  document.getElementById('logoutBtn').addEventListener('click', function () {
    logout('Токен удалён из памяти этого браузера.');
  });
  document.getElementById('retryBtn').addEventListener('click', function () {
    if (currentToken) mount(currentToken);
    else showLogin('');
  });
  document.getElementById('switchTokBtn').addEventListener('click', function () {
    logout('Введите новый токен доступа.');
  });

  window.addEventListener('beforeinstallprompt', function (e) {
    e.preventDefault();
    deferredInstallPrompt = e;
    syncInstallUi();
  });
  window.addEventListener('appinstalled', function () {
    deferredInstallPrompt = null;
    closeIosInstallModal();
    syncInstallUi();
  });

  window.addEventListener('online', function () {
    updateOnlineState();
    checkForUpdates(false);
    if (currentToken && !currentFrame) mount(currentToken);
  });
  window.addEventListener('offline', updateOnlineState);

  document.addEventListener('visibilitychange', function () {
    if (document.visibilityState === 'visible') {
      checkForUpdates(false);
      if (currentFrame && sessionChannel) sendCmd('safearea', readSafeInsets());
    }
  });

  function syncSafeAreaToFrame() {
    if (currentFrame && sessionChannel) {
      sendCmd('safearea', readSafeInsets());
    }
  }
  window.addEventListener('resize', syncSafeAreaToFrame);
  window.addEventListener('orientationchange', function () {
    setTimeout(syncSafeAreaToFrame, 180);
  });

  if ('serviceWorker' in navigator && (window.location.protocol === 'https:' || window.location.hostname === 'localhost')) {
    var hadController = !!navigator.serviceWorker.controller;
    navigator.serviceWorker.addEventListener('controllerchange', function () {
      if (!hadController) {
        hadController = true;
        return;
      }
      if (!pendingReload && initialBuildId) {
        checkForUpdates(false);
      }
    });

    window.addEventListener('load', function () {
      navigator.serviceWorker.register('./sw.js', { scope: './', updateViaCache: 'none' })
        .then(function (reg) {
          swRegistration = reg;
          if (reg && typeof reg.update === 'function') {
            reg.update().catch(function () {});
          }
        })
        .catch(function () {});
    });
  }

  applyTheme(getTheme(), false);
  updateOnlineState();
  syncInstallUi();
  var activeToken = resolveAndHideToken();
  if (activeToken) mount(activeToken);
  else showLogin('');
  checkForUpdates(false);
  setInterval(function () {
    if (document.visibilityState === 'visible') checkForUpdates(false);
  }, UPDATE_CHECK_INTERVAL_MS);
})();
