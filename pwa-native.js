/* CV Builder v4.3 — Native-Grade PWA + Universal Confirmation & Direct Device Installer
   - Always asks for clean user confirmation when pressing Install
   - Chrome / Edge / Android Chrome: triggers OS native beforeinstallprompt upon confirmation
   - Firefox Desktop (Windows/macOS/Linux): saves clickable Desktop/OS launcher (.url / .desktop),
     locks persistent storage, and launches a clean standalone app window immediately
   - Firefox Android & iOS Safari: tailored step-by-step confirmation + native menu trigger
   - Single-File Offline App (.html) generator for 100% portable offline execution (incl. Word .docx)
   - OS File Handling API (.cvjson/.json), App Icon Shortcuts, Web Share Target & SW Updater */
(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const toast = (m, ms) => { if (typeof showToast === 'function') showToast(m, ms); };

  const isStandalone = () =>
    (window.matchMedia && (
      matchMedia('(display-mode: standalone)').matches ||
      matchMedia('(display-mode: window-controls-overlay)').matches
    )) || window.navigator.standalone === true || window.name === 'CVBuilderStandalone';

  const ua = navigator.userAgent || '';
  const isFirefox = /Firefox|FxiOS/i.test(ua);
  const isAndroid = /Android/i.test(ua);
  const isIOS = /iPhone|iPad|iPod/i.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  const isSafari = /Safari/i.test(ua) && !/Chrome|CriOS|Edg|FxiOS|OPR/i.test(ua);
  const isWindows = /Windows/i.test(ua);
  const isMac = /Macintosh|Mac OS X/i.test(ua) && !isIOS;
  const isLinux = /Linux/i.test(ua) && !isAndroid;

  function detectEnvLabel() {
    const b = isFirefox ? 'Firefox' : (/Edg/i.test(ua) ? 'Edge' : (/Chrome|CriOS/i.test(ua) ? 'Chrome' : (isSafari ? 'Safari' : 'Browser')));
    const os = isWindows ? 'Windows' : (isAndroid ? 'Android' : (isIOS ? 'iPhone / iPad' : (isMac ? 'macOS' : (isLinux ? 'Linux' : 'Device'))));
    return `${b} · ${os}`;
  }

  /* --- 1. Universal Install Confirmation Flow --- */
  const installBtn = $('installBtn');
  const installDlg = $('installDialog');
  const confirmBtn = $('installConfirmBtn');
  let nativePrompt = null;

  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    nativePrompt = e;
    if (installBtn && !isStandalone()) {
      installBtn.hidden = false;
      installBtn.textContent = 'Install app';
    }
  });

  window.addEventListener('appinstalled', () => {
    nativePrompt = null;
    if (installBtn) installBtn.hidden = true;
    if (installDlg && installDlg.open) installDlg.close();
    requestPersistentStorage();
    toast('CV Builder installed — launch it from your desktop or home screen anytime!', 4200);
  });

  if (installBtn && !isStandalone()) {
    installBtn.hidden = false;
    try {
      if (localStorage.getItem('cvbuilder_installed_device') === '1') {
        installBtn.textContent = 'App installed ✓';
        installBtn.title = 'Installed on this device — click to open app window or re-download shortcut';
      }
    } catch (_) {}

    installBtn.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopImmediatePropagation();
      openInstallConfirmation();
    }, true);
  }

  function openInstallConfirmation() {
    if (!installDlg) return;
    const envPill = $('installEnvPill');
    const hint = $('installPlatformHint');
    const list = $('installChecklist');
    const note = $('installBrowserNote');

    if (envPill) envPill.textContent = detectEnvLabel();

    if (nativePrompt) {
      if (hint) hint.textContent = 'Ready for native 1-click OS installation on your device.';
      if (confirmBtn) confirmBtn.textContent = '✓ Confirm & Install';
      if (list) {
        list.innerHTML =
          '<li><strong>Native OS Integration:</strong> Adds CV Builder to your Start Menu, Applications, or Home Screen.</li>' +
          '<li><strong>Direct File Opening:</strong> Double-click exported <code>.json</code> CV backups to open directly.</li>' +
          '<li><strong>100% Offline Ready:</strong> Word (.docx) and PDF export work with zero internet.</li>';
      }
      if (note) note.innerHTML = 'Clicking <strong>Confirm &amp; Install</strong> opens your browser’s native install prompt.';
    } else if (isFirefox && isAndroid) {
      if (hint) hint.textContent = 'Firefox on Android supports native home-screen installation.';
      if (confirmBtn) confirmBtn.textContent = '✓ Confirm & Show Steps';
      if (list) {
        list.innerHTML =
          '<li><strong>Step 1:</strong> Tap Firefox’s <strong>⋮</strong> menu button (top-right or bottom-right).</li>' +
          '<li><strong>Step 2:</strong> Tap <strong>Install</strong> (or <strong>Add to Home screen</strong>).</li>' +
          '<li><strong>Step 3:</strong> Confirm <strong>Add</strong> to launch CV Builder full-screen offline.</li>';
      }
      if (note) note.innerHTML = 'Offline storage will also be locked so your saved CVs persist safely.';
    } else if (isIOS) {
      if (hint) hint.textContent = isSafari
        ? 'Confirm to lock offline storage and add CV Builder to your iPhone / iPad Home Screen.'
        : 'Open this link in Safari on iPhone / iPad to install full-screen to your Home Screen.';
      if (confirmBtn) confirmBtn.textContent = '✓ Confirm & Lock Offline Storage';
      if (list) {
        list.innerHTML =
          '<li><strong>Step 1:</strong> Tap Safari’s <strong>Share</strong> icon (square with up-arrow).</li>' +
          '<li><strong>Step 2:</strong> Scroll down and tap <strong>Add to Home Screen</strong>.</li>' +
          '<li><strong>Step 3:</strong> Tap <strong>Add</strong> in the top-right corner.</li>';
      }
      if (note) note.innerHTML = 'Once added, CV Builder opens full-screen without Safari bars and works offline.';
    } else if (isFirefox) {
      /* Firefox Desktop (Windows / macOS / Linux) */
      const shortcutFile = isLinux ? 'CV_Builder.desktop' : 'CV_Builder.url';
      if (hint) hint.textContent = 'Confirm to save a clickable device launcher and open CV Builder in a standalone app window.';
      if (confirmBtn) confirmBtn.textContent = '✓ Confirm & Install to Device';
      if (list) {
        list.innerHTML =
          `<li><strong>Device Launcher (${shortcutFile}):</strong> Downloads a clickable shortcut you can place on your Desktop or Start Menu.</li>` +
          '<li><strong>Standalone App Window:</strong> Immediately opens CV Builder in a clean, tab-free app window.</li>' +
          '<li><strong>Persistent Offline Storage:</strong> Locks browser storage so your saved CVs &amp; backups never auto-clear.</li>';
      }
      if (note) {
        note.innerHTML = isWindows
          ? 'Tip: Firefox desktop does not include a built-in PWA installer, so we save a Windows shortcut &amp; open an app window. Want native Windows Taskbar pinning inside Firefox? Install <a href="https://addons.mozilla.org/firefox/addon/pwas-for-firefox/" target="_blank" rel="noopener noreferrer">PWAsForFirefox</a> (or open this URL in Edge/Chrome).'
          : 'Tip: You can also save the single-file offline HTML app below to run from any folder or USB drive.';
      }
    } else {
      /* Generic desktop/mobile fallback when prompt was already dismissed or file:// used */
      if (hint) hint.textContent = 'Confirm to save a device launcher, lock offline storage, and open in an app window.';
      if (confirmBtn) confirmBtn.textContent = '✓ Confirm & Install';
      if (list) {
        list.innerHTML =
          '<li><strong>Standalone App Window:</strong> Opens CV Builder in a clean app window right away.</li>' +
          '<li><strong>Device Shortcut:</strong> Downloads a clickable shortcut file to your device.</li>' +
          '<li><strong>Browser Menu Option:</strong> You can also click the <strong>⊕</strong> icon in the address bar (over HTTPS).</li>';
      }
      if (note) note.innerHTML = window.location.protocol === 'file:'
        ? 'Note: You are viewing a local <code>file://</code> copy. Host over HTTPS (GitHub/Cloudflare Pages) for native browser install.'
        : 'Already installed? Check <code>chrome://apps</code> or <code>edge://apps</code> in your address bar.';
    }

    installDlg.showModal();
    confirmBtn?.focus();
  }

  $('installClose')?.addEventListener('click', () => installDlg?.close());
  $('installCancelBtn')?.addEventListener('click', () => installDlg?.close());
  installDlg?.addEventListener('click', (e) => { if (e.target === installDlg) installDlg.close(); });

  function downloadDeviceShortcut() {
    const appUrl = window.location.href.split('#')[0];
    let content, filename, mime;
    if (isLinux) {
      filename = 'CV_Builder.desktop';
      mime = 'application/x-desktop;charset=utf-8';
      content = `[Desktop Entry]\nVersion=1.0\nType=Application\nName=CV Builder\nComment=Offline Resume & Cover Letter Studio\nExec=firefox --new-window "${appUrl}"\nTerminal=false\nCategories=Office;Utility;\n`;
    } else {
      filename = 'CV_Builder.url';
      mime = 'application/internet-shortcut;charset=utf-8';
      content = `[InternetShortcut]\r\nURL=${appUrl}\r\nIconIndex=0\r\n`;
    }
    const blob = new Blob([content], { type: mime });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    return filename;
  }

  function launchStandalonePopup() {
    const appUrl = window.location.href.split('#')[0];
    const w = Math.min(1320, Math.max(960, window.screen.availWidth - 80));
    const h = Math.min(900, Math.max(680, window.screen.availHeight - 80));
    const left = Math.max(20, Math.round((window.screen.availWidth - w) / 2));
    const top = Math.max(20, Math.round((window.screen.availHeight - h) / 2));
    return window.open(
      appUrl,
      'CVBuilderStandalone',
      `popup=yes,width=${w},height=${h},left=${left},top=${top},menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=yes`
    );
  }

  confirmBtn?.addEventListener('click', async () => {
    requestPersistentStorage();

    /* 1. Native Chrome / Edge / Android prompt */
    if (nativePrompt) {
      try {
        installDlg?.close();
        nativePrompt.prompt();
        const { outcome } = await nativePrompt.userChoice;
        nativePrompt = null;
        if (outcome === 'accepted') {
          if (installBtn) installBtn.hidden = true;
          toast('Installing CV Builder to your device…');
        }
        return;
      } catch (_) {
        nativePrompt = null;
      }
    }

    /* 2. Mobile Firefox / iOS Safari */
    if ((isFirefox && isAndroid) || isIOS) {
      try { localStorage.setItem('cvbuilder_installed_device', '1'); } catch (_) {}
      installDlg?.close();
      toast(isIOS
        ? 'Offline storage locked — now tap Share → Add to Home Screen in Safari.'
        : 'Offline storage locked — now tap Firefox ⋮ menu → Install.', 4800);
      return;
    }

    /* 3. Firefox Desktop (and other desktop browsers): download shortcut + open standalone app window */
    const shortcutName = downloadDeviceShortcut();
    const pop = launchStandalonePopup();
    try { localStorage.setItem('cvbuilder_installed_device', '1'); } catch (_) {}
    if (installBtn) {
      installBtn.textContent = 'App installed ✓';
    }
    installDlg?.close();
    toast(
      pop
        ? `Saved ${shortcutName} & opened standalone app window! Move ${shortcutName} to your Desktop.`
        : `Saved ${shortcutName} to Downloads! Double-click it anytime to launch CV Builder.`,
      5200
    );
  });

  /* --- 2. Single-File Portable Offline App Bundle (.html) --- */
  $('installOfflineBundleBtn')?.addEventListener('click', async () => {
    const btn = $('installOfflineBundleBtn');
    const origLabel = btn ? btn.textContent : '';
    if (btn) { btn.disabled = true; btn.textContent = 'Building offline app…'; }
    try {
      const [htmlRaw, cssRaw, appRaw, enhRaw, v3Raw, docxRaw] = await Promise.all([
        fetch('./index.html').then((r) => r.text()),
        fetch('./styles.css?v=43').then((r) => r.text()),
        fetch('./app.js?v=43').then((r) => r.text()),
        fetch('./enhance.js?v=43').then((r) => r.text()),
        fetch('./v3-tools.js?v=43').then((r) => r.text()),
        fetch('./lib/docx.umd.js').then((r) => r.text()),
      ]);

      const safeScript = (code) => '<script>\n' + code.replace(/<\/script>/gi, '<\\/script>') + '\n</script>';
      let bundled = htmlRaw
        .replace(/<link rel="manifest"[^>]*>/i, '')
        .replace(/<link rel="stylesheet" href="styles\.css\?v=43">/i, '<style>\n' + cssRaw.replace(/<\/style>/gi, '<\\/style>') + '\n</style>')
        .replace(/<script src="app\.js\?v=43"><\/script>/i, safeScript(docxRaw) + '\n' + safeScript(appRaw))
        .replace(/<script src="enhance\.js\?v=43"><\/script>/i, safeScript(enhRaw))
        .replace(/<script src="v3-tools\.js\?v=43"><\/script>/i, safeScript(v3Raw))
        .replace(/<script src="pwa-native\.js\?v=43" defer><\/script>/i, '')
        .replace(/<script src="shield\.js\?v=43" defer><\/script>/i, '');

      const blob = new Blob([bundled], { type: 'text/html;charset=utf-8' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'CV_Builder_Offline_App.html';
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 5000);
      installDlg?.close();
      toast('Saved CV_Builder_Offline_App.html — works 100% offline from any folder or USB!', 4800);
    } catch (err) {
      console.error(err);
      toast('Could not bundle offline HTML — open over HTTP/HTTPS first so files are cached.');
    } finally {
      if (btn) { btn.disabled = false; btn.textContent = origLabel; }
    }
  });

  /* --- 3. OS File Handling API (Open .cvjson / .json directly into CV Builder) --- */
  if ('launchQueue' in window && typeof window.launchQueue.setConsumer === 'function') {
    window.launchQueue.setConsumer(async (launchParams) => {
      if (!launchParams || !launchParams.files || !launchParams.files.length) return;
      try {
        const handle = launchParams.files[0];
        const file = await handle.getFile();
        const text = await file.text();
        const data = JSON.parse(text);
        if (typeof applyData === 'function') {
          applyData(data);
          if (typeof saveDraft === 'function') saveDraft();
          toast('Opened CV file: ' + file.name, 3600);
        }
      } catch (err) {
        console.error(err);
        toast('Could not open that CV file — check that it is a valid CV Builder JSON.');
      }
    });
  }

  /* --- 4. App Icon Shortcuts & Web Share Target Router --- */
  function handleLaunchParams() {
    const params = new URLSearchParams(window.location.search);
    const tool = (params.get('tool') || '').toLowerCase();
    const sharedText = [params.get('shared_title'), params.get('shared_text'), params.get('shared_url')]
      .filter(Boolean).join('\n').trim();

    if (sharedText) {
      setTimeout(() => {
        const jmBtn = $('jobMatchBtn');
        const jmInp = $('jmInput');
        if (jmBtn && jmInp) {
          jmBtn.click();
          jmInp.value = sharedText;
          $('jmAnalyzeBtn')?.click();
          toast('Shared job description loaded into ATS Matcher!');
        }
      }, 220);
    } else if (tool) {
      const map = {
        jobmatch: 'jobMatchBtn',
        coverletter: 'coverLetterBtn',
        profiles: 'profilesBtn',
        import: 'importTextBtn'
      };
      const targetId = map[tool];
      if (targetId) {
        setTimeout(() => $(targetId)?.click(), 220);
      }
    }

    if (tool || sharedText || params.has('source')) {
      try {
        const cleanUrl = window.location.pathname + window.location.hash;
        window.history.replaceState(null, '', cleanUrl);
      } catch (_) {}
    }
  }
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', handleLaunchParams, { once: true });
  } else {
    handleLaunchParams();
  }

  /* --- 5. Persistent Local Storage (keeps My CVs & drafts safe on device) --- */
  function requestPersistentStorage() {
    if (navigator.storage && typeof navigator.storage.persist === 'function') {
      navigator.storage.persisted().then((already) => {
        if (!already) navigator.storage.persist().catch(() => {});
      }).catch(() => {});
    }
  }
  if (isStandalone()) requestPersistentStorage();
  $('profileSave')?.addEventListener('click', requestPersistentStorage);

  /* --- 6. Live Offline Status Pill --- */
  const netBadge = $('offlineBadge');
  function syncNetworkBadge() {
    if (!netBadge) return;
    netBadge.hidden = navigator.onLine !== false;
  }
  window.addEventListener('online', () => { syncNetworkBadge(); toast('Back online'); });
  window.addEventListener('offline', () => { syncNetworkBadge(); });
  syncNetworkBadge();

  /* --- 7. One-Click Service Worker Update Banner --- */
  let swReloading = false;
  function showUpdatePill(worker) {
    let pill = $('swUpdateBar');
    if (!pill) {
      pill = document.createElement('div');
      pill.id = 'swUpdateBar';
      pill.className = 'sw-update-bar';
      pill.setAttribute('role', 'status');
      pill.innerHTML = '<span>New version ready</span><button type="button" id="swUpdateNow">Update now</button>';
      document.body.appendChild(pill);
    }
    pill.hidden = false;
    $('swUpdateNow')?.addEventListener('click', () => {
      worker.postMessage({ type: 'SKIP_WAITING' });
    }, { once: true });
  }

  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.addEventListener('controllerchange', () => {
      if (swReloading) return;
      swReloading = true;
      window.location.reload();
    });
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('./sw.js').then((reg) => {
        if (reg.waiting && navigator.serviceWorker.controller) {
          showUpdatePill(reg.waiting);
        }
        reg.addEventListener('updatefound', () => {
          const nw = reg.installing;
          if (!nw) return;
          nw.addEventListener('statechange', () => {
            if (nw.state === 'installed' && navigator.serviceWorker.controller) {
              showUpdatePill(nw);
            }
          });
        });
      }).catch(() => {});
    });
  }
})();
