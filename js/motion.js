/*
 * Architectural dark-canvas motion & UI-state controller.
 * Zero business logic changes; keeps all existing app.js IDs intact.
 * Includes: mouse-tracking radial spotlight, drifting node network canvas (auto-paused while busy),
 * spring drawer toggle, accessible preview modal with focus trap & background inert lock,
 * prerequisite feedback hints, staggered queue entrance, metric search empty state,
 * auto-dismissing confirmation toasts, magnetic buttons, counter bumps,
 * and Redrawn Arrow replay (Effect Atlas License 1.0).
 */
(function () {
  'use strict';

  const reducedMotionQuery = window.matchMedia('(prefers-reduced-motion: reduce)');
  const isReduced = () => reducedMotionQuery.matches;
  const mobileQuery = window.matchMedia('(max-width: 768px)');
  const isMobile = () => mobileQuery.matches;

  let setDrawerOpenRef = null;
  let resumeAmbientRef = null;
  let openPreviewModalRef = null;

  function initMouseSpotlight() {
    const spot = document.getElementById('mouseSpotlight');
    if (!spot) return;

    let targetX = 50;
    let targetY = 50;
    let currentX = 50;
    let currentY = 50;
    let raf = 0;

    function tick() {
      raf = 0;
      if (isReduced() || document.body.dataset.busy === 'true') return;
      currentX += (targetX - currentX) * 0.1;
      currentY += (targetY - currentY) * 0.1;
      spot.style.setProperty('--mx', `${currentX.toFixed(2)}%`);
      spot.style.setProperty('--my', `${currentY.toFixed(2)}%`);
      if (Math.abs(targetX - currentX) > 0.08 || Math.abs(targetY - currentY) > 0.08) {
        raf = requestAnimationFrame(tick);
      }
    }

    window.addEventListener(
      'pointermove',
      (e) => {
        if (e.pointerType === 'touch' || isReduced() || document.body.dataset.busy === 'true') {
          return;
        }
        targetX = (e.clientX / Math.max(1, window.innerWidth)) * 100;
        targetY = (e.clientY / Math.max(1, window.innerHeight)) * 100;
        if (!raf) raf = requestAnimationFrame(tick);
      },
      { passive: true }
    );
  }

  // Restrained low-opacity floating data nodes drifting slowly across the canvas.
  function initAmbientCanvas() {
    const canvas = document.getElementById('ambientCanvas');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;

    let width = 0;
    let height = 0;
    let dpr = 1;
    let nodes = [];
    let raf = 0;

    function seed() {
      const count = width < 700 ? 18 : 34;
      nodes = Array.from({ length: count }, (_, i) => ({
        x: Math.random() * width,
        y: Math.random() * height,
        vx: (Math.random() - 0.5) * 0.22,
        vy: (Math.random() - 0.5) * 0.22,
        r: 1.2 + Math.random() * 1.4,
        tint: i % 3 === 0 ? '94,234,212' : '148,163,184',
        alpha: 0.16 + Math.random() * 0.24
      }));
    }

    function resize() {
      dpr = Math.min(window.devicePixelRatio || 1, 2);
      width = window.innerWidth;
      height = window.innerHeight;
      canvas.width = Math.round(width * dpr);
      canvas.height = Math.round(height * dpr);
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      seed();
    }

    function stopLoop(clearSurface) {
      if (raf) {
        cancelAnimationFrame(raf);
        raf = 0;
      }
      if (clearSurface) {
        ctx.clearRect(0, 0, width, height);
      }
    }

    function draw() {
      raf = 0;
      if (isReduced() || document.hidden || document.body.dataset.busy === 'true') {
        return;
      }
      ctx.clearRect(0, 0, width, height);

      for (let i = 0; i < nodes.length; i++) {
        const a = nodes[i];
        a.x += a.vx;
        a.y += a.vy;
        if (a.x < -10) a.x = width + 10;
        if (a.x > width + 10) a.x = -10;
        if (a.y < -10) a.y = height + 10;
        if (a.y > height + 10) a.y = -10;

        for (let j = i + 1; j < nodes.length; j++) {
          const b = nodes[j];
          const dx = a.x - b.x;
          const dy = a.y - b.y;
          const dist = Math.hypot(dx, dy);
          if (dist < 145) {
            const lineAlpha = (1 - dist / 145) * 0.08;
            ctx.strokeStyle = `rgba(148,163,184,${lineAlpha.toFixed(3)})`;
            ctx.lineWidth = 0.7;
            ctx.beginPath();
            ctx.moveTo(a.x, a.y);
            ctx.lineTo(b.x, b.y);
            ctx.stroke();
          }
        }

        ctx.fillStyle = `rgba(${a.tint},${a.alpha})`;
        ctx.beginPath();
        ctx.arc(a.x, a.y, a.r, 0, Math.PI * 2);
        ctx.fill();
      }

      raf = requestAnimationFrame(draw);
    }

    function resumeIfAllowed() {
      if (!isReduced() && !document.hidden && document.body.dataset.busy !== 'true' && !raf) {
        raf = requestAnimationFrame(draw);
      }
    }

    resumeAmbientRef = resumeIfAllowed;

    resize();
    resumeIfAllowed();

    window.addEventListener('resize', resize, { passive: true });
    document.addEventListener('visibilitychange', () => {
      if (document.hidden) stopLoop(false);
      else resumeIfAllowed();
    });

    if (typeof reducedMotionQuery.addEventListener === 'function') {
      reducedMotionQuery.addEventListener('change', (e) => {
        if (e.matches) stopLoop(true);
        else resumeIfAllowed();
      });
    }
  }

  function initDrawer() {
    const shell = document.getElementById('extractionForm');
    const cluster = document.getElementById('drawerCluster');
    const handle = document.getElementById('metricsHandle');
    const drawer = document.getElementById('metricsSection');
    if (!shell || !cluster || !handle || !drawer) return;

    let mobileSlideTimer = 0;

    function clearMobileSlideInline() {
      if (mobileSlideTimer) {
        window.clearTimeout(mobileSlideTimer);
        mobileSlideTimer = 0;
      }
      delete shell.dataset.drawerClosing;
      cluster.style.removeProperty('transition');
      cluster.style.removeProperty('transform');
    }

    function setOpen(open, focusSearch) {
      if (!isMobile()) {
        clearMobileSlideInline();
        shell.dataset.drawerOpen = String(open);
        handle.setAttribute('aria-expanded', String(open));
        drawer.setAttribute('aria-hidden', String(!open));
        drawer.inert = !open;
        if (open && focusSearch) {
          const search = document.getElementById('metricSearch');
          if (search) {
            window.setTimeout(
              () => search.focus({ preventScroll: true }),
              isReduced() ? 0 : 180
            );
          }
        }
        return;
      }

      // Mobile (<= 768px): unified vertical pull-out card sliding downward beneath Berkas Laporan.
      clearMobileSlideInline();

      if (open) {
        shell.dataset.drawerOpen = 'true';
        handle.setAttribute('aria-expanded', 'true');
        drawer.setAttribute('aria-hidden', 'false');
        drawer.inert = false;

        if (!isReduced()) {
          const h = drawer.offsetHeight;
          if (h > 0) {
            cluster.style.transition = 'none';
            cluster.style.transform = `translate3d(0, ${-h}px, 0)`;
            void cluster.offsetHeight;
            cluster.style.transition = 'transform 460ms var(--ease-spring)';
            cluster.style.transform = 'translate3d(0, 0, 0)';
            mobileSlideTimer = window.setTimeout(clearMobileSlideInline, 480);
          }
        }
        return;
      }

      if (isReduced() || shell.dataset.drawerOpen !== 'true') {
        shell.dataset.drawerOpen = 'false';
        handle.setAttribute('aria-expanded', 'false');
        drawer.setAttribute('aria-hidden', 'true');
        drawer.inert = true;
        return;
      }

      const h = drawer.offsetHeight;
      if (h <= 0) {
        shell.dataset.drawerOpen = 'false';
        handle.setAttribute('aria-expanded', 'false');
        drawer.setAttribute('aria-hidden', 'true');
        drawer.inert = true;
        return;
      }

      shell.dataset.drawerClosing = 'true';
      handle.setAttribute('aria-expanded', 'false');
      drawer.inert = true;
      cluster.style.transition = 'transform 320ms var(--ease-expo)';
      cluster.style.transform = `translate3d(0, ${-h}px, 0)`;

      mobileSlideTimer = window.setTimeout(() => {
        clearMobileSlideInline();
        shell.dataset.drawerOpen = 'false';
        drawer.setAttribute('aria-hidden', 'true');
      }, 330);
    }

    setDrawerOpenRef = setOpen;

    handle.addEventListener('click', () => {
      const isCurrentlyOpen =
        shell.dataset.drawerOpen === 'true' && shell.dataset.drawerClosing !== 'true';
      const next = !isCurrentlyOpen;
      setOpen(next, next && !isMobile());
    });

    document.addEventListener('pointerdown', (e) => {
      if (isMobile()) return;
      if (shell.dataset.drawerOpen !== 'true') return;
      const modal = document.getElementById('previewModal');
      if (modal && modal.dataset.open === 'true') return;
      if (cluster && cluster.contains(e.target)) return;
      if (e.target.closest && e.target.closest('.toast-stack')) return;
      if (e.target.closest && e.target.closest('#submitBtn, #exportQuickBtn')) return;
      setOpen(false, false);
    });

    if (typeof mobileQuery.addEventListener === 'function') {
      mobileQuery.addEventListener('change', clearMobileSlideInline);
    }

    document.addEventListener('keydown', (e) => {
      const modal = document.getElementById('previewModal');
      if (e.key === 'Escape' && (!modal || modal.dataset.open !== 'true')) {
        if (shell.dataset.drawerOpen === 'true') {
          setOpen(false, false);
          handle.focus({ preventScroll: true });
        }
      }
    });
  }

  function initMetricSearchEnhancements() {
    const searchInput = document.getElementById('metricSearch');
    const accordion = document.getElementById('metricsAccordionContainer');
    const emptyBox = document.getElementById('metricSearchEmpty');
    const resetBtn = document.getElementById('resetMetricSearchBtn');
    const clearBtn = document.getElementById('clearSearchBtn');
    if (!searchInput || !accordion || !emptyBox) return;

    let savedOpenStates = null;

    function snapshotOpenStates() {
      const map = new Map();
      accordion.querySelectorAll('.accordion-group').forEach((group) => {
        map.set(group.dataset.catCode, group.dataset.open === 'true');
      });
      return map;
    }

    function restoreOpenStates() {
      if (!savedOpenStates) return;
      accordion.querySelectorAll('.accordion-group').forEach((group) => {
        const code = group.dataset.catCode;
        if (!savedOpenStates.has(code)) return;
        const shouldOpen = savedOpenStates.get(code);
        group.dataset.open = String(shouldOpen);
        const trigger = group.querySelector('.accordion-trigger');
        const panel = group.querySelector('.accordion-panel');
        if (trigger) trigger.setAttribute('aria-expanded', String(shouldOpen));
        if (panel) panel.hidden = !shouldOpen;
      });
      savedOpenStates = null;
    }

    searchInput.addEventListener(
      'keydown',
      () => {
        if (!savedOpenStates && searchInput.value.trim() === '') {
          savedOpenStates = snapshotOpenStates();
        }
      },
      true
    );

    function syncEmptyAndAccordionState() {
      const query = searchInput.value.trim();
      const groups = Array.from(accordion.querySelectorAll('.accordion-group'));
      const anyVisible = groups.some((g) => g.style.display !== 'none');
      emptyBox.hidden = query.length === 0 || anyVisible;

      if (query.length === 0 && savedOpenStates) {
        restoreOpenStates();
      }
    }

    searchInput.addEventListener('input', () => {
      if (!savedOpenStates && searchInput.value.trim().length > 0) {
        // Fallback if input arrived via paste rather than keydown.
        savedOpenStates = new Map([['A', true], ['B', false], ['C', false]]);
      }
      syncEmptyAndAccordionState();
    });

    if (clearBtn) {
      clearBtn.addEventListener('click', syncEmptyAndAccordionState);
    }

    if (resetBtn) {
      resetBtn.addEventListener('click', () => {
        searchInput.value = '';
        searchInput.dispatchEvent(new Event('input', { bubbles: true }));
        searchInput.focus({ preventScroll: true });
      });
    }
  }

  function initPreviewModal() {
    const modal = document.getElementById('previewModal');
    const dialog = document.getElementById('resultsSection');
    const openBtn = document.getElementById('previewBtn');
    const closeBtn = document.getElementById('closePreviewBtn');
    const mainStage = document.getElementById('mainContent');
    const bugBtn = document.querySelector('.report-bug-btn');
    const resultsPanel = document.getElementById('tabPanelResults');
    if (!modal || !dialog || !openBtn || !closeBtn) return;

    let lastFocused = null;

    function setBackgroundInert(locked) {
      if (mainStage) mainStage.inert = locked;
      if (bugBtn) bugBtn.inert = locked;
      document.body.dataset.modalOpen = String(locked);
    }

    function openModal() {
      if (modal.dataset.open === 'true') return;
      lastFocused = document.activeElement;
      modal.dataset.open = 'true';
      modal.setAttribute('aria-hidden', 'false');
      modal.inert = false;
      setBackgroundInert(true);

      requestAnimationFrame(() => {
        window.dispatchEvent(new Event('resize'));
        closeBtn.focus({ preventScroll: true });
      });
      // Re-measure tab indicator after the modal spring scale-in settles.
      window.setTimeout(() => {
        if (modal.dataset.open === 'true') window.dispatchEvent(new Event('resize'));
      }, 390);
    }

    function closeModal() {
      if (modal.dataset.open !== 'true') return;
      modal.dataset.open = 'false';
      modal.setAttribute('aria-hidden', 'true');
      modal.inert = true;
      setBackgroundInert(false);

      if (lastFocused && typeof lastFocused.focus === 'function' && document.contains(lastFocused)) {
        lastFocused.focus({ preventScroll: true });
      } else {
        openBtn.focus({ preventScroll: true });
      }
    }

    function trapTabKey(e) {
      if (e.key !== 'Tab' || modal.dataset.open !== 'true') return;
      const focusables = Array.from(
        dialog.querySelectorAll(
          'button:not([disabled]):not([hidden]), [href], input:not([disabled]), [tabindex]:not([tabindex="-1"])'
        )
      ).filter((el) => el.offsetParent !== null && !el.closest('[hidden]'));

      if (focusables.length === 0) return;
      const first = focusables[0];
      const last = focusables[focusables.length - 1];

      if (e.shiftKey && document.activeElement === first) {
        e.preventDefault();
        last.focus({ preventScroll: true });
      } else if (!e.shiftKey && document.activeElement === last) {
        e.preventDefault();
        first.focus({ preventScroll: true });
      }
    }

    openBtn.addEventListener('click', openModal);
    closeBtn.addEventListener('click', closeModal);
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closeModal();
    });
    document.addEventListener('keydown', (e) => {
      if (modal.dataset.open !== 'true') return;
      if (e.key === 'Escape') {
        e.preventDefault();
        closeModal();
      } else if (e.key === 'Tab') {
        trapTabKey(e);
      }
    });

    openPreviewModalRef = openModal;

    // On mobile, smoothly keep the active tab pill centered inside the horizontal .tabs-bar scroller.
    const tabsBar = dialog.querySelector('.tabs-bar');
    if (tabsBar) {
      tabsBar.querySelectorAll('.tab-btn').forEach((btn) => {
        btn.addEventListener('click', () => {
          if (!isMobile()) return;
          const targetLeft =
            btn.offsetLeft - Math.max(0, (tabsBar.clientWidth - btn.offsetWidth) / 2);
          tabsBar.scrollTo({
            left: Math.max(0, targetLeft),
            behavior: isReduced() ? 'auto' : 'smooth'
          });
        });
      });
    }

    // Add full-name tooltips on truncated company cells whenever results table renders.
    if (resultsPanel) {
      const decorateCompanyTooltips = () => {
        resultsPanel.querySelectorAll('tbody td.col-company').forEach((td) => {
          const txt = (td.textContent || '').trim();
          if (txt && !td.title) td.title = txt;
        });
      };
      const tableObs = new MutationObserver(decorateCompanyTooltips);
      tableObs.observe(resultsPanel, { childList: true });
      decorateCompanyTooltips();
    }
  }

  const nudgeState = new WeakMap();

  function replayNudge(el, cls, fallbackMs) {
    if (!el) return;
    const prev = nudgeState.get(el);
    if (prev) {
      window.clearTimeout(prev.timer);
      el.removeEventListener('animationend', prev.onEnd);
      el.classList.remove(prev.cls);
    }

    void el.offsetWidth;
    el.classList.add(cls);

    const clear = () => {
      const cur = nudgeState.get(el);
      if (!cur || cur.onEnd !== onEnd) return;
      window.clearTimeout(cur.timer);
      el.removeEventListener('animationend', cur.onEnd);
      el.classList.remove(cur.cls);
      nudgeState.delete(el);
    };

    const onEnd = (e) => {
      if (e.target !== el) return;
      clear();
    };

    el.addEventListener('animationend', onEnd);
    const timer = window.setTimeout(clear, fallbackMs || 760);
    nudgeState.set(el, { timer, onEnd, cls });
  }

  function getPrerequisiteState() {
    const fileList = document.getElementById('fileList');
    const fileCountEl = document.getElementById('fileCount');
    const selectedEl = document.getElementById('selectedCount');
    const realDownloadBtn = document.getElementById('downloadBtn');
    const spinner = document.getElementById('btnSpinner');

    const fileCountFromList = fileList ? fileList.children.length : 0;
    const fileCountFromText = fileCountEl ? parseInt(fileCountEl.textContent || '0', 10) : 0;
    const filesCount = Math.max(
      fileCountFromList,
      Number.isFinite(fileCountFromText) ? fileCountFromText : 0
    );

    const parsedMetrics = selectedEl ? parseInt(selectedEl.textContent || '0', 10) : 0;
    const metricsCount = Number.isFinite(parsedMetrics) ? parsedMetrics : 0;

    const busy = Boolean(spinner && !spinner.hidden);
    const exportReady = Boolean(realDownloadBtn && !realDownloadBtn.disabled && metricsCount > 0);

    return { filesCount, metricsCount, busy, exportReady };
  }

  function showPrerequisiteHint(message) {
    const statusArea = document.getElementById('statusArea');
    if (!statusArea) return;

    statusArea.querySelectorAll('[data-prereq-hint="true"]').forEach((node) => node.remove());

    const div = document.createElement('div');
    div.className = 'banner banner-warn';
    div.dataset.prereqHint = 'true';

    const label = document.createElement('span');
    label.className = 'banner-label';
    label.textContent = 'Langkah';

    const text = document.createElement('span');
    text.textContent = message;

    div.append(label, text);
    statusArea.append(div);
  }

  function triggerDropzoneNudge() {
    const dz = document.getElementById('dropzone');
    replayNudge(dz, 'is-nudge-shake');
  }

  function triggerMetricsPeekNudge() {
    const shell = document.getElementById('extractionForm');
    const cluster = document.getElementById('drawerCluster');
    const handle = document.getElementById('metricsHandle');
    if (!cluster) return;
    const isOpen =
      shell &&
      shell.dataset.drawerOpen === 'true' &&
      shell.dataset.drawerClosing !== 'true';
    const closedNudgeClass = isMobile() ? 'is-nudge-peek-y' : 'is-nudge-peek';
    replayNudge(cluster, isOpen ? 'is-nudge-open' : closedNudgeClass);
    if (handle) replayNudge(handle, 'is-nudge-handle');
  }

  function triggerExtractCtaNudge() {
    const submitBtn = document.getElementById('submitBtn');
    replayNudge(submitBtn, 'is-nudge-cta');
  }

  function resetMagneticAndHoverState(btn) {
    if (!btn) return;
    btn.style.removeProperty('--mag-x');
    btn.style.removeProperty('--mag-y');
    if (btn.dataset.eaActive === 'true') {
      btn.dataset.eaActive = 'false';
    }
  }

  function initQuickExportBridge() {
    const form = document.getElementById('extractionForm');
    const submitBtn = document.getElementById('submitBtn');
    const quickBtn = document.getElementById('exportQuickBtn');
    const realBtn = document.getElementById('downloadBtn');
    const quickLabel = document.getElementById('exportQuickLabel');
    const realLabel = document.getElementById('downloadBtnLabel');
    const fileList = document.getElementById('fileList');
    const fileCountEl = document.getElementById('fileCount');
    const selectedEl = document.getElementById('selectedCount');
    const spinner = document.getElementById('btnSpinner');

    if (!submitBtn || !quickBtn || !realBtn) return;

    let isSyncing = false;
    let lastZeroMetricNudgeTs = 0;
    let lastExportClickTs = 0;
    let confirmTimer = 0;

    function setDisabledAttr(el, disabled) {
      if (disabled) {
        if (!el.hasAttribute('disabled')) el.setAttribute('disabled', '');
      } else if (el.hasAttribute('disabled')) {
        el.removeAttribute('disabled');
      }
    }

    function setAriaDisabled(el, disabled) {
      const next = String(Boolean(disabled));
      if (el.getAttribute('aria-disabled') !== next) {
        el.setAttribute('aria-disabled', next);
      }
    }

    function syncButtons() {
      if (isSyncing) return;
      isSyncing = true;
      try {
        const { filesCount, metricsCount, busy, exportReady } = getPrerequisiteState();
        const canExtract = filesCount > 0 && metricsCount > 0 && !busy;
        const canExport = exportReady && !busy;

        const prevBusy = document.body.dataset.busy === 'true';
        document.body.dataset.busy = String(busy);
        if (prevBusy && !busy) {
          if (typeof resumeAmbientRef === 'function') {
            resumeAmbientRef();
          }
          requestAnimationFrame(() => {
            const meta = document.getElementById('resultsMeta');
            if (
              meta &&
              (meta.textContent || '').includes('emiten diproses') &&
              typeof openPreviewModalRef === 'function'
            ) {
              openPreviewModalRef();
            }
          });
        }

        // Keep both buttons clickable (cursor: pointer) when not actively processing
        // so prerequisite click-nudges and step guidance always fire reliably.
        if (busy) {
          setDisabledAttr(submitBtn, true);
          setAriaDisabled(submitBtn, true);
          submitBtn.classList.remove('is-gated');
          resetMagneticAndHoverState(submitBtn);

          setDisabledAttr(quickBtn, true);
          setAriaDisabled(quickBtn, true);
          quickBtn.classList.remove('is-gated');
          resetMagneticAndHoverState(quickBtn);
        } else {
          setDisabledAttr(submitBtn, false);
          setAriaDisabled(submitBtn, !canExtract);
          submitBtn.classList.toggle('is-gated', !canExtract);
          if (!canExtract) resetMagneticAndHoverState(submitBtn);

          setDisabledAttr(quickBtn, false);
          setAriaDisabled(quickBtn, !canExport);
          quickBtn.classList.toggle('is-gated', !canExport);
          if (!canExport) resetMagneticAndHoverState(quickBtn);
        }

        if (realBtn.disabled) {
          resetMagneticAndHoverState(realBtn);
        }

        // Discard mutation records generated by syncButtons itself to prevent microtask loops.
        attrObs.takeRecords();
      } finally {
        isSyncing = false;
      }
    }

    function enforcePrerequisiteOrder(targetAction, event) {
      const { filesCount, metricsCount, busy, exportReady } = getPrerequisiteState();
      if (busy) {
        event.preventDefault();
        event.stopImmediatePropagation();
        return false;
      }

      if (filesCount === 0) {
        event.preventDefault();
        event.stopImmediatePropagation();
        triggerDropzoneNudge();
        showPrerequisiteHint('Tambahkan minimal satu berkas Excel (.xlsx / .xls) terlebih dahulu.');
        return false;
      }

      if (metricsCount === 0) {
        event.preventDefault();
        event.stopImmediatePropagation();
        const now = Date.now();
        const shell = document.getElementById('extractionForm');
        const isDrawerClosed = !shell || shell.dataset.drawerOpen !== 'true';
        if (
          isDrawerClosed &&
          now - lastZeroMetricNudgeTs < 3600 &&
          typeof setDrawerOpenRef === 'function'
        ) {
          setDrawerOpenRef(true, false);
        } else {
          triggerMetricsPeekNudge();
        }
        lastZeroMetricNudgeTs = now;
        showPrerequisiteHint('Pilih minimal satu metrik pada panel Pilihan Metrik di sisi kiri.');
        return false;
      }

      if (targetAction === 'export' && !exportReady) {
        event.preventDefault();
        event.stopImmediatePropagation();
        triggerExtractCtaNudge();
        showPrerequisiteHint('Klik Ekstrak Laporan terlebih dahulu untuk memproses antrean berkas.');
        return false;
      }

      return true;
    }

    function playExportConfirmedState() {
      window.clearTimeout(confirmTimer);
      quickBtn.classList.add('is-export-confirmed');
      realBtn.classList.add('is-export-confirmed');
      if (quickLabel) quickLabel.textContent = 'Tersimpan';
      if (realLabel) realLabel.textContent = 'Berhasil Diunduh';

      confirmTimer = window.setTimeout(() => {
        quickBtn.classList.remove('is-export-confirmed');
        realBtn.classList.remove('is-export-confirmed');
        if (quickLabel) quickLabel.textContent = 'Ekspor';
        if (realLabel) realLabel.textContent = 'Unduh Excel (.xlsx)';
      }, 1600);
    }

    submitBtn.addEventListener(
      'click',
      (e) => {
        enforcePrerequisiteOrder('extract', e);
      },
      true
    );

    if (form) {
      form.addEventListener(
        'submit',
        (e) => {
          enforcePrerequisiteOrder('extract', e);
        },
        true
      );
    }

    realBtn.addEventListener(
      'click',
      (e) => {
        const now = Date.now();
        if (now - lastExportClickTs < 600) {
          e.preventDefault();
          e.stopImmediatePropagation();
          return;
        }
        if (!enforcePrerequisiteOrder('export', e)) return;
        lastExportClickTs = now;
      },
      true
    );

    realBtn.addEventListener('click', () => {
      const statusArea = document.getElementById('statusArea');
      const text = statusArea ? statusArea.textContent || '' : '';
      if (text.includes('diunduh')) {
        playExportConfirmedState();
      }
    });

    quickBtn.addEventListener('click', (e) => {
      if (!enforcePrerequisiteOrder('export', e)) return;
      realBtn.click();
    });

    const attrObs = new MutationObserver(syncButtons);
    attrObs.observe(realBtn, { attributes: true, attributeFilter: ['disabled'] });
    attrObs.observe(submitBtn, { attributes: true, attributeFilter: ['disabled'] });
    if (spinner) attrObs.observe(spinner, { attributes: true, attributeFilter: ['hidden'] });
    if (fileList) attrObs.observe(fileList, { childList: true });
    if (fileCountEl) attrObs.observe(fileCountEl, { childList: true, characterData: true, subtree: true });
    if (selectedEl) attrObs.observe(selectedEl, { childList: true, characterData: true, subtree: true });

    syncButtons();
  }

  function bindMagneticButtons() {
    document.querySelectorAll('.magnetic-btn').forEach((btn) => {
      btn.addEventListener('pointermove', (e) => {
        if (
          e.pointerType === 'touch' ||
          btn.disabled ||
          btn.classList.contains('is-gated') ||
          isReduced()
        ) {
          return;
        }
        const rect = btn.getBoundingClientRect();
        const x = (e.clientX - (rect.left + rect.width / 2)) * 0.1;
        const y = (e.clientY - (rect.top + rect.height / 2)) * 0.14;
        btn.style.setProperty('--mag-x', `${x.toFixed(1)}px`);
        btn.style.setProperty('--mag-y', `${y.toFixed(1)}px`);
      });
      btn.addEventListener('pointerleave', () => {
        btn.style.removeProperty('--mag-x');
        btn.style.removeProperty('--mag-y');
      });
    });
  }

  function bindCounterBumps() {
    const pairs = [
      ['fileCount', 'heroFileStat'],
      ['selectedCount', 'heroMetricStat'],
      ['naTabCount', null]
    ];
    pairs.forEach(([sourceId, mirrorId]) => {
      const el = document.getElementById(sourceId);
      const mirror = mirrorId ? document.getElementById(mirrorId) : null;
      if (!el) return;
      let prev = el.textContent;
      if (mirror) mirror.textContent = prev;

      function bump(node) {
        if (!node || isReduced()) return;
        node.classList.remove('is-bumped');
        void node.offsetWidth;
        node.classList.add('is-bumped');
        window.setTimeout(() => node.classList.remove('is-bumped'), 260);
      }

      const observer = new MutationObserver(() => {
        if (el.textContent === prev) return;
        prev = el.textContent;
        bump(el);
        if (mirror) {
          mirror.textContent = prev;
          bump(mirror);
        }
      });
      observer.observe(el, { childList: true, characterData: true, subtree: true });
    });
  }

  function bindDropzoneArrow() {
    const dz = document.getElementById('dropzone');
    if (!dz) return;
    const on = () => dz.classList.add('is-on');
    const off = () => dz.classList.remove('is-on');
    dz.addEventListener('pointerenter', on);
    dz.addEventListener('pointerleave', off);
    dz.addEventListener('focus', on);
    dz.addEventListener('blur', off);
  }

  function dismissToastSmoothly(banner) {
    if (!banner || !banner.parentNode) return;
    if (banner.id === 'cdnWarningBanner') {
      banner.hidden = true;
      return;
    }
    if (isReduced()) {
      banner.remove();
      return;
    }
    banner.classList.add('is-leaving');
    window.setTimeout(() => {
      if (banner.parentNode) banner.remove();
    }, 200);
  }

  function createToastCloseButton(banner) {
    if (!banner || banner.querySelector('.toast-close')) return;
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'toast-close';
    btn.setAttribute('aria-label', 'Tutup notifikasi');
    btn.innerHTML =
      '<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M4 4l8 8M12 4L4 12"></path></svg>';
    btn.addEventListener('click', () => {
      dismissToastSmoothly(banner);
    });
    banner.appendChild(btn);
  }

  function scheduleAutoDismiss(banner, toastStack) {
    if (!banner || banner.dataset.autoDismissBound === 'true') return;
    const isOk = banner.classList.contains('banner-ok');
    const isHint = banner.dataset.prereqHint === 'true';
    if (!isOk && !isHint) return;

    banner.dataset.autoDismissBound = 'true';
    const delayMs = isHint ? 3600 : 4200;
    let timer = 0;

    const start = () => {
      window.clearTimeout(timer);
      timer = window.setTimeout(() => {
        if (toastStack && (toastStack.matches(':hover') || toastStack.contains(document.activeElement))) {
          start();
          return;
        }
        dismissToastSmoothly(banner);
      }, delayMs);
    };

    start();
  }

  function initToastDismiss() {
    const toastStack = document.querySelector('.toast-stack');
    const cdnBanner = document.getElementById('cdnWarningBanner');
    if (cdnBanner) {
      const btn = cdnBanner.querySelector('[data-dismiss-toast]');
      if (btn) {
        btn.addEventListener('click', () => {
          cdnBanner.hidden = true;
        });
      }
    }

    const statusArea = document.getElementById('statusArea');
    if (!statusArea) return;
    const obs = new MutationObserver(() => {
      statusArea.querySelectorAll('.banner').forEach((banner) => {
        if (!banner.querySelector('.toast-content')) {
          const content = document.createElement('div');
          content.className = 'toast-content';
          while (banner.firstChild) content.appendChild(banner.firstChild);
          banner.appendChild(content);
        }
        createToastCloseButton(banner);
        scheduleAutoDismiss(banner, toastStack);
      });
    });
    obs.observe(statusArea, { childList: true });
  }

  function initQueueStateToggle() {
    const uploadCard = document.getElementById('uploadSection');
    const fileList = document.getElementById('fileList');
    const fileCount = document.getElementById('fileCount');
    if (!uploadCard || !fileList) return;

    let seenKeys = new Set();

    function sync() {
      const items = Array.from(fileList.children);
      const countFromList = items.length;
      const countFromText = fileCount ? parseInt(fileCount.textContent || '0', 10) : 0;
      const hasFiles = countFromList > 0 || (Number.isFinite(countFromText) && countFromText > 0);
      uploadCard.dataset.hasFiles = String(hasFiles);

      const nextKeys = new Set();
      let newIndex = 0;

      items.forEach((li) => {
        const nameEl = li.querySelector('.file-item-name');
        const sizeEl = li.querySelector('.file-item-size');
        const key = `${nameEl ? nameEl.textContent : ''}|${sizeEl ? sizeEl.textContent : ''}`;
        nextKeys.add(key);

        if (!seenKeys.has(key) && !isReduced()) {
          const staggerIdx = Math.min(newIndex++, 5);
          li.style.setProperty('--stagger-i', String(staggerIdx));
          li.classList.add('is-entering');
          const clean = () => {
            li.classList.remove('is-entering');
            li.style.removeProperty('--stagger-i');
          };
          li.addEventListener('animationend', clean, { once: true });
          window.setTimeout(clean, 560);
        }
      });

      seenKeys = nextKeys;
    }

    const obs = new MutationObserver(sync);
    obs.observe(fileList, { childList: true });
    if (fileCount) obs.observe(fileCount, { childList: true, characterData: true, subtree: true });
    sync();
  }

  function init() {
    initMouseSpotlight();
    initAmbientCanvas();
    initDrawer();
    initMetricSearchEnhancements();
    initPreviewModal();
    initQuickExportBridge();
    initToastDismiss();
    initQueueStateToggle();
    bindMagneticButtons();
    bindCounterBumps();
    bindDropzoneArrow();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
