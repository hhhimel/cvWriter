/* CV Builder v4.2 — Native-Grade PWA Capabilities
   - OS File Handling API (open .cvjson / .json directly from Windows/macOS/ChromeOS Explorer)
   - App Icon Shortcuts (?tool=jobmatch | coverletter | profiles | import)
   - Android Web Share Target (Share any Job Description directly into ATS Job Matcher!)
   - Smart Cross-Platform Install Sheet (1-click Chrome/Edge/Android + visual iOS Safari guide)
   - Persistent Storage request (protects saved CVs & backups from eviction)
   - Live Offline/Online status badge + One-click App Update Reload pill */
(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const toast = (m, ms) => { if (typeof showToast === 'function') showToast(m, ms); };

  const isStandalone = () =>
    (window.matchMedia && (
      matchMedia('(display-mode: standalone)').matches ||
      matchMedia('(display-mode: window-controls-overlay)').matches
    )) || window.navigator.standalone === true;

  const ua = navigator.userAgent || '';
  const isIOS = /iPhone|iPad|iPod/i.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  const isSafari = /Safari/i.test(ua) && !/Chrome|CriOS|Edg|FxiOS|OPR/i.test(ua);

  /* --- 1. Smart Cross-Platform Install Button & Guide Dialog --- */
  const installBtn = $('installBtn');
  const installDlg = $('installDialog');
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
    toast('CV Builder installed — launch it from your home screen or desktop anytime!', 4000);
  });

  // Always show "Install app" on non-standalone browsers (especially iOS Safari & desktop browsers)
  if (installBtn && !isStandalone()) {
    installBtn.hidden = false;
    installBtn.addEventListener('click', async (e) => {
      e.preventDefault();
      e.stopImmediatePropagation();
      if (nativePrompt) {
        try {
          nativePrompt.prompt();
          const { outcome } = await nativePrompt.userChoice;
          nativePrompt = null;
          if (outcome === 'accepted') {
            installBtn.hidden = true;
            toast('Installing CV Builder…');
          }
          return;
        } catch (_) {
          nativePrompt = null;
        }
      }
      openInstallGuide();
    }, true);
  }

  function openInstallGuide() {
    if (!installDlg) {
      toast('Use your browser menu → Install app / Add to Home Screen.');
      return;
    }
    const hint = $('installPlatformHint');
    if (hint) {
      if (isIOS && isSafari) {
        hint.textContent = 'Detected iPhone / iPad Safari — follow the 3 quick taps below:';
      } else if (isIOS) {
        hint.textContent = 'On iPhone / iPad, open this link in Safari, then tap Share → Add to Home Screen.';
      } else {
        hint.textContent = 'Install CV Builder as a standalone offline app — ~1 MB, instant startup, no store required:';
      }
    }
    const iosStep = $('installStepIOS');
    const deskStep = $('installStepDesktop');
    if (iosStep && deskStep) {
      iosStep.classList.toggle('is-highlighted', isIOS);
      deskStep.classList.toggle('is-highlighted', !isIOS);
    }
    installDlg.showModal();
  }
  $('installClose')?.addEventListener('click', () => installDlg?.close());
  installDlg?.addEventListener('click', (e) => { if (e.target === installDlg) installDlg.close(); });

  /* --- 2. OS File Handling API (Open .cvjson / .json directly into CV Builder) --- */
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

  /* --- 3. App Icon Shortcuts & Web Share Target Router --- */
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

  /* --- 4. Persistent Local Storage (keeps My CVs & drafts safe on device) --- */
  function requestPersistentStorage() {
    if (navigator.storage && typeof navigator.storage.persist === 'function') {
      navigator.storage.persisted().then((already) => {
        if (!already) navigator.storage.persist().catch(() => {});
      }).catch(() => {});
    }
  }
  if (isStandalone()) requestPersistentStorage();
  $('profileSave')?.addEventListener('click', requestPersistentStorage);

  /* --- 5. Live Offline Status Pill --- */
  const netBadge = $('offlineBadge');
  function syncNetworkBadge() {
    if (!netBadge) return;
    netBadge.hidden = navigator.onLine !== false;
  }
  window.addEventListener('online', () => { syncNetworkBadge(); toast('Back online'); });
  window.addEventListener('offline', () => { syncNetworkBadge(); });
  syncNetworkBadge();

  /* --- 6. One-Click Service Worker Update Banner --- */
  let swReg = null, swReloading = false;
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
        swReg = reg;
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
