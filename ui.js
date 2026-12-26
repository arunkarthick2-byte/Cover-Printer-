// =========================================================
// ui.js — SOLLO ERP Flagship Motion, Tactile UX & Live Preview (v10)
// =========================================================

// ---------- View Transitions Safety Wrapper (700ms Watchdog) ----------
(function patchSolloVT() {
    if (typeof document === 'undefined' || !document.startViewTransition || document._solloVTPatched) return;
    document._solloVTPatched = true;
    const origVT = document.startViewTransition.bind(document);
    let activeVT = null;
    window._solloSkipActiveVT = function () {
        if (activeVT && typeof activeVT.skipTransition === 'function') {
            try { activeVT.skipTransition(); } catch (e) {}
        }
        activeVT = null;
    };
    document.startViewTransition = function (cb) {
        window._solloSkipActiveVT();
        try {
            const vt = origVT(cb);
            activeVT = vt;
            const timer = setTimeout(() => {
                if (activeVT === vt) window._solloSkipActiveVT();
            }, 700);
            vt.finished.finally(() => {
                clearTimeout(timer);
                if (activeVT === vt) activeVT = null;
            });
            return vt;
        } catch (e) {
            if (typeof cb === 'function') cb();
            return { finished: Promise.resolve(), ready: Promise.resolve(), skipTransition: function () {} };
        }
    };
})();

// ---------- SOLLO FX: Web Audio Sounds, Haptics, Global Tap Origin & Ripple ----------
const SolloFX = (function () {
    let audioCtx = null;
    let lastHapticAt = 0;
    let lastOriginEl = null;
    let lastOriginRect = null;
    let lastTapX = window.innerWidth / 2;
    let lastTapY = window.innerHeight / 2;
    let lastTappedAt = 0;

    function isSoundOn() {
        return localStorage.getItem('courier_sounds') !== 'off';
    }
    function isHapticOn() {
        return localStorage.getItem('courier_haptics') !== 'off';
    }
    function getCtx() {
        if (!audioCtx) {
            const AC = window.AudioContext || window.webkitAudioContext;
            if (AC) audioCtx = new AC();
        }
        if (audioCtx && audioCtx.state === 'suspended') {
            try { audioCtx.resume(); } catch (e) {}
        }
        return audioCtx;
    }

    function playTone(freqStart, freqEnd, durSec, vol, delaySec) {
        try {
            const ctx = getCtx();
            if (!ctx) return;
            const now = ctx.currentTime + (delaySec || 0);
            const osc = ctx.createOscillator();
            const gain = ctx.createGain();
            osc.type = 'sine';
            osc.frequency.setValueAtTime(freqStart, now);
            if (freqEnd && freqEnd !== freqStart) {
                osc.frequency.exponentialRampToValueAtTime(freqEnd, now + durSec);
            }
            gain.gain.setValueAtTime(0.0001, now);
            gain.gain.linearRampToValueAtTime(vol || 0.04, now + 0.005);
            gain.gain.exponentialRampToValueAtTime(0.0001, now + durSec);
            osc.connect(gain);
            gain.connect(ctx.destination);
            osc.start(now);
            osc.stop(now + durSec + 0.01);
        } catch (e) {}
    }

    function sound(type) {
        if (!isSoundOn()) return;
        if (type === 'tick') {
            playTone(1100, 580, 0.018, 0.032, 0);
        } else if (type === 'pop') {
            playTone(480, 760, 0.032, 0.036, 0);
        } else if (type === 'success') {
            playTone(1046, 1046, 0.07, 0.036, 0);
            playTone(1318, 1318, 0.07, 0.036, 0.06);
            playTone(1568, 1568, 0.11, 0.04, 0.12);
        } else if (type === 'delete') {
            playTone(520, 260, 0.08, 0.04, 0);
        } else if (type === 'error') {
            playTone(260, 210, 0.06, 0.045, 0);
            playTone(220, 180, 0.08, 0.045, 0.075);
        }
    }

    function haptic(style) {
        if (!isHapticOn() || !navigator.vibrate) return;
        const now = Date.now();
        if (now - lastHapticAt < 35) return;
        lastHapticAt = now;
        try {
            if (typeof style === 'number') { navigator.vibrate(style); return; }
            const map = {
                light: 8,
                medium: 14,
                success: [12, 42, 18],
                delete: [20, 38, 20],
                error: [18, 32, 18, 32, 16]
            };
            navigator.vibrate(map[style] || 8);
        } catch (e) {}
    }

    function spawnRipple(target, clientX, clientY) {
        if (!target || !target.getBoundingClientRect) return;
        const rect = target.getBoundingClientRect();
        if (!rect.width || !rect.height) return;
        const size = Math.max(rect.width, rect.height);
        const ripple = document.createElement('span');
        ripple.className = 'sollo-ripple';
        ripple.style.width = size + 'px';
        ripple.style.height = size + 'px';
        ripple.style.left = (clientX - rect.left - size / 2) + 'px';
        ripple.style.top = (clientY - rect.top - size / 2) + 'px';
        target.appendChild(ripple);
        setTimeout(() => ripple.remove(), 520);
    }

    // Capture-phase global tap origin tracker + ripple
    document.addEventListener('pointerdown', (e) => {
        const interactive = e.target.closest(
            'button, .row-icon-btn, .icon-btn, .doc-action-icon, .entity-row, .party-picker-row, .pref-row, .quick-party-chip, .size-card, .choice-chip, .seg-btn, .nav-item, .mini-seg-btn'
        );
        lastTapX = e.clientX;
        lastTapY = e.clientY;
        lastTappedAt = Date.now();
        if (interactive) {
            lastOriginEl = interactive;
            try { lastOriginRect = interactive.getBoundingClientRect(); } catch (err) { lastOriginRect = null; }
            if (interactive.matches('.row-icon-btn, .icon-btn, .btn-primary, .nav-item, .size-card, .choice-chip, .quick-party-chip, .seg-btn, .mini-seg-btn, .doc-action-icon')) {
                sound('tick');
                haptic('light');
            }
            spawnRipple(interactive, e.clientX, e.clientY);
        }
    }, true);

    function getRecentOrigin(explicitEl) {
        if (explicitEl && document.body.contains(explicitEl)) return explicitEl;
        if (lastOriginEl && (Date.now() - lastTappedAt) < 2500 && document.body.contains(lastOriginEl)) {
            return lastOriginEl;
        }
        return null;
    }

    function getRecentRect(explicitEl) {
        const el = getRecentOrigin(explicitEl);
        if (el) {
            try {
                const r = el.getBoundingClientRect();
                if (r.width > 0 || r.height > 0) return r;
            } catch (e) {}
        }
        if (lastOriginRect && (Date.now() - lastTappedAt) < 2500) return lastOriginRect;
        return null;
    }

    function getLastTapPoint() {
        return { x: lastTapX, y: lastTapY };
    }

    return { sound, haptic, getRecentOrigin, getRecentRect, getLastTapPoint, isSoundOn, isHapticOn };
})();

// ---------- Typo-Tolerant Fuzzy Search (SOLLO Parity) ----------
function fuzzyMatch(query, text) {
    if (!query) return true;
    const q = String(query).toLowerCase().trim();
    const t = String(text || '').toLowerCase();
    if (!q) return true;
    if (t.includes(q)) return true;
    const tokens = q.split(/\s+/).filter(Boolean);
    return tokens.every(tok => {
        if (t.includes(tok)) return true;
        let qi = 0;
        for (let ti = 0; ti < t.length && qi < tok.length; ti++) {
            if (t[ti] === tok[qi]) qi++;
        }
        return qi === tok.length;
    });
}

// ---------- Apple / SOLLO Origin-Anchored FLIP Zoom Engine ----------
function solloFlipOpen(panelEl, originEl, opts) {
    if (!panelEl) return;
    const options = opts || {};
    if (panelEl._solloAnim) { try { panelEl._solloAnim.cancel(); } catch (e) {} panelEl._solloAnim = null; }
    if (panelEl._solloOpAnim) { try { panelEl._solloOpAnim.cancel(); } catch (e) {} panelEl._solloOpAnim = null; }
    if (panelEl._solloOpenTimer) { clearTimeout(panelEl._solloOpenTimer); panelEl._solloOpenTimer = null; }
    if (panelEl._solloCloseTimer) { clearTimeout(panelEl._solloCloseTimer); panelEl._solloCloseTimer = null; }
    panelEl._solloClosing = false;
    panelEl.style.removeProperty('transition');
    panelEl.style.removeProperty('transform');
    panelEl.style.removeProperty('opacity');
    panelEl.style.removeProperty('pointer-events');
    panelEl.style.removeProperty('backface-visibility');
    const rect = SolloFX.getRecentRect(originEl);
    const panelRect = panelEl.getBoundingClientRect();
    let ox = Math.round((panelRect.width || window.innerWidth) / 2);
    let oy = Math.round((panelRect.height || window.innerHeight) / 2);
    if (rect && panelRect.width > 0 && panelRect.height > 0) {
        ox = Math.round((rect.left + rect.width / 2) - panelRect.left);
        oy = Math.round((rect.top + rect.height / 2) - panelRect.top);
    }
    const startScale = options.startScale || 0.18;
    panelEl.dataset.flipOx = String(ox);
    panelEl.dataset.flipOy = String(oy);
    panelEl.style.setProperty('transform-origin', ox + 'px ' + oy + 'px', 'important');
    SolloFX.sound('pop');
    SolloFX.haptic('light');
    if (typeof panelEl.animate === 'function') {
        panelEl._solloAnim = panelEl.animate(
            [{ transform: 'translate3d(0, 0, 0) scale(' + startScale + ')' }, { transform: 'translate3d(0, 0, 0) scale(1)' }],
            { duration: 380, easing: 'cubic-bezier(0.32, 0.72, 0, 1)', fill: 'none' }
        );
        panelEl._solloOpAnim = panelEl.animate(
            [{ opacity: 0 }, { opacity: 1 }],
            { duration: 220, easing: 'ease-out', fill: 'none' }
        );
    }
}

function solloFlipClose(panelEl, originEl, onDone, opts) {
    if (!panelEl) { if (onDone) onDone(); return; }
    const options = opts || {};
    if (panelEl._solloAnim) { try { panelEl._solloAnim.cancel(); } catch (e) {} panelEl._solloAnim = null; }
    if (panelEl._solloOpAnim) { try { panelEl._solloOpAnim.cancel(); } catch (e) {} panelEl._solloOpAnim = null; }
    if (panelEl._solloOpenTimer) { clearTimeout(panelEl._solloOpenTimer); panelEl._solloOpenTimer = null; }
    if (panelEl._solloCloseTimer) { clearTimeout(panelEl._solloCloseTimer); panelEl._solloCloseTimer = null; }
    panelEl._solloClosing = true;
    const panelRect = panelEl.getBoundingClientRect();
    let ox = parseFloat(panelEl.dataset.flipOx);
    let oy = parseFloat(panelEl.dataset.flipOy);
    if (originEl && originEl.isConnected && originEl.offsetParent !== null && panelRect.width > 0) {
        const r = originEl.getBoundingClientRect();
        if (r.width > 0 || r.height > 0) {
            ox = Math.round((r.left + r.width / 2) - panelRect.left);
            oy = Math.round((r.top + r.height / 2) - panelRect.top);
        }
    }
    if (isNaN(ox)) ox = Math.round((panelRect.width || window.innerWidth) / 2);
    if (isNaN(oy)) oy = Math.round((panelRect.height || window.innerHeight) / 2);
    const endScale = options.endScale || 0.16;
    panelEl.style.setProperty('transform-origin', ox + 'px ' + oy + 'px', 'important');
    panelEl.style.setProperty('pointer-events', 'none', 'important');
    SolloFX.haptic('light');
    let finished = false;
    const finishClose = () => {
        if (finished) return;
        finished = true;
        if (panelEl._solloCloseTimer) { clearTimeout(panelEl._solloCloseTimer); panelEl._solloCloseTimer = null; }
        panelEl._solloClosing = false;
        if (onDone) onDone();
        if (panelEl._solloAnim) { try { panelEl._solloAnim.cancel(); } catch (e) {} panelEl._solloAnim = null; }
        if (panelEl._solloOpAnim) { try { panelEl._solloOpAnim.cancel(); } catch (e) {} panelEl._solloOpAnim = null; }
        panelEl.style.removeProperty('transform-origin');
        panelEl.style.removeProperty('pointer-events');
    };
    if (typeof panelEl.animate === 'function') {
        const anim = panelEl.animate(
            [{ transform: 'translate3d(0, 0, 0) scale(1)' }, { transform: 'translate3d(0, 0, 0) scale(' + endScale + ')' }],
            { duration: 340, easing: 'cubic-bezier(0.32, 0.72, 0, 1)', fill: 'forwards' }
        );
        const opAnim = panelEl.animate(
            [{ opacity: 1 }, { opacity: 0 }],
            { delay: 110, duration: 230, easing: 'ease-in', fill: 'forwards' }
        );
        panelEl._solloAnim = anim;
        panelEl._solloOpAnim = opAnim;
        anim.onfinish = finishClose;
        panelEl._solloCloseTimer = setTimeout(finishClose, 420);
    } else {
        finishClose();
    }
}

// ---------- SOLLO Pill Toast ----------
function showToast(message, type) {
    const container = document.getElementById('toast-container');
    if (!container) return;
    let variant = type || 'info';
    if (!type) {
        const low = String(message || '').toLowerCase();
        if (low.includes('delete') || low.includes('clear') || low.includes('error') || low.includes('invalid') || low.includes('enter ') || low.includes('select ')) {
            variant = (low.includes('selected:')) ? 'success' : 'danger';
        } else if (low.includes('saved') || low.includes('updated') || low.includes('exported') || low.includes('downloaded') || low.includes('shared') || low.includes('restored') || low.includes('applied') || low.includes('switched') || low.includes('active firm')) {
            variant = 'success';
        }
    }
    const iconName = variant === 'success' ? 'check_circle' : (variant === 'danger' ? 'error' : 'info');
    // Keep max 2 toasts stacked cleanly
    while (container.children.length >= 2) container.firstChild.remove();
    const toast = document.createElement('div');
    toast.className = 'toast sollo-toast toast-' + variant;
    toast.innerHTML = '<span class="material-symbols-rounded sollo-toast-ico">' + iconName + '</span><span>' + escapeHtml(String(message || '')) + '</span>';
    container.appendChild(toast);
    requestAnimationFrame(() => toast.classList.add('show'));
    setTimeout(() => {
        toast.classList.remove('show');
        setTimeout(() => toast.remove(), 260);
    }, 2400);
}

// ---------- Google Pay-Style Confirmation Overlays ----------
function showSuccessOverlay(label) {
    const ov = document.getElementById('sollo-status-overlay');
    const ring = document.getElementById('sollo-status-ring');
    const svg = document.getElementById('sollo-status-svg-check');
    const trash = document.getElementById('sollo-status-trash');
    const txt = document.getElementById('sollo-status-label');
    if (!ov || !ring) return;
    ring.classList.remove('danger');
    if (svg) {
        svg.classList.remove('hidden');
        const clone = svg.cloneNode(true);
        svg.parentNode.replaceChild(clone, svg);
    }
    if (trash) trash.classList.add('hidden');
    if (txt) txt.textContent = label || 'Saved';
    ov.classList.remove('hidden');
    void ov.offsetWidth;
    ov.classList.add('show');
    SolloFX.sound('success');
    SolloFX.haptic('success');
    setTimeout(() => {
        ov.classList.remove('show');
        setTimeout(() => ov.classList.add('hidden'), 220);
    }, 840);
}

function showDeletedOverlay(label) {
    const ov = document.getElementById('sollo-status-overlay');
    const ring = document.getElementById('sollo-status-ring');
    const svg = document.getElementById('sollo-status-svg-check');
    const trash = document.getElementById('sollo-status-trash');
    const txt = document.getElementById('sollo-status-label');
    if (!ov || !ring) return;
    ring.classList.add('danger');
    if (svg) svg.classList.add('hidden');
    if (trash) trash.classList.remove('hidden');
    if (txt) txt.textContent = label || 'Deleted';
    ov.classList.remove('hidden');
    void ov.offsetWidth;
    ov.classList.add('show');
    SolloFX.sound('delete');
    SolloFX.haptic('delete');
    setTimeout(() => {
        ov.classList.remove('show');
        setTimeout(() => ov.classList.add('hidden'), 220);
    }, 840);
}

function solloShake(el) {
    if (!el) return;
    el.classList.remove('sollo-shake');
    void el.offsetWidth;
    el.classList.add('sollo-shake');
    SolloFX.sound('error');
    SolloFX.haptic('error');
    setTimeout(() => el.classList.remove('sollo-shake'), 400);
}

// ---------- SOLLO Origin-Anchored Confirm Dialog ----------
function solloConfirm(opts) {
    return new Promise((resolve) => {
        const backdrop = document.getElementById('sollo-confirm-backdrop');
        const card = document.getElementById('sollo-confirm-modal');
        const titleEl = document.getElementById('sollo-confirm-title');
        const msgEl = document.getElementById('sollo-confirm-msg');
        const okBtn = document.getElementById('sollo-confirm-ok');
        const cancelBtn = document.getElementById('sollo-confirm-cancel');
        const iconWrap = document.getElementById('sollo-confirm-icon-wrap');
        const iconEl = document.getElementById('sollo-confirm-icon');
        const swipeWrap = document.getElementById('sollo-swipe-wrap');
        const swipeTrack = document.getElementById('sollo-swipe-track');
        const swipeFill = document.getElementById('sollo-swipe-fill');
        const swipeThumb = document.getElementById('sollo-swipe-thumb');
        const swipeLabel = document.getElementById('sollo-swipe-label');
        if (!backdrop || !card) {
            resolve(window.confirm((opts && opts.message) || 'Are you sure?'));
            return;
        }
        const cfg = opts || {};
        const useSwipe = !!cfg.swipe && !!swipeWrap && !!swipeThumb && !!swipeTrack;
        const originEl = SolloFX.getRecentOrigin(cfg.originEl || null);
        titleEl.textContent = cfg.title || 'Confirm';
        msgEl.textContent = cfg.message || 'Are you sure you want to continue?';
        okBtn.textContent = cfg.confirmText || 'Delete';
        const isDanger = cfg.danger !== false;
        okBtn.className = 'sollo-confirm-btn ' + (isDanger ? 'danger' : 'primary');
        okBtn.style.display = useSwipe ? 'none' : '';
        if (cancelBtn) cancelBtn.style.gridColumn = useSwipe ? '1 / -1' : '';
        if (swipeWrap) swipeWrap.classList.toggle('hidden', !useSwipe);
        if (swipeLabel) swipeLabel.textContent = cfg.swipeLabel || 'Slide to confirm';
        if (swipeThumb) { swipeThumb.style.transition = ''; swipeThumb.style.transform = 'translateX(0px)'; }
        if (swipeFill) { swipeFill.style.transition = ''; swipeFill.style.width = '0px'; }
        if (iconWrap) iconWrap.className = 'sollo-confirm-icon-wrap' + (isDanger ? '' : ' primary');
        if (iconEl) iconEl.textContent = cfg.icon || (isDanger ? 'delete' : 'help');
        backdrop.classList.remove('hidden');
        backdrop.setAttribute('aria-hidden', 'false');
        void backdrop.offsetWidth;
        backdrop.classList.add('show');
        solloFlipOpen(card, originEl, { startScale: 0.25, duration: 300 });
        let settled = false;
        let dragging = false;
        let startX = 0;
        let maxX = 1;
        function onSwipeStart(ev) {
            if (!useSwipe) return;
            dragging = true;
            startX = ev.touches ? ev.touches[0].clientX : ev.clientX;
            maxX = Math.max(1, swipeTrack.clientWidth - swipeThumb.offsetWidth - 8);
            swipeThumb.style.transition = 'none';
            swipeFill.style.transition = 'none';
        }
        function onSwipeMove(ev) {
            if (!dragging) return;
            const cx = ev.touches ? ev.touches[0].clientX : ev.clientX;
            const dx = Math.max(0, Math.min(maxX, cx - startX));
            swipeThumb.style.transform = 'translateX(' + dx + 'px)';
            swipeFill.style.width = (dx + 24) + 'px';
            if (dx >= maxX * 0.85) {
                dragging = false;
                SolloFX.haptic('delete');
                finish(true);
            }
        }
        function onSwipeEnd() {
            if (!dragging) return;
            dragging = false;
            swipeThumb.style.transition = 'transform 0.24s cubic-bezier(0.32, 0.72, 0, 1)';
            swipeFill.style.transition = 'width 0.24s cubic-bezier(0.32, 0.72, 0, 1)';
            swipeThumb.style.transform = 'translateX(0px)';
            swipeFill.style.width = '0px';
        }
        if (useSwipe) {
            swipeThumb.addEventListener('touchstart', onSwipeStart, { passive: true });
            swipeThumb.addEventListener('mousedown', onSwipeStart);
            window.addEventListener('touchmove', onSwipeMove, { passive: true });
            window.addEventListener('mousemove', onSwipeMove);
            window.addEventListener('touchend', onSwipeEnd);
            window.addEventListener('mouseup', onSwipeEnd);
        }
        function finish(result) {
            if (settled) return;
            settled = true;
            okBtn.removeEventListener('click', onOk);
            cancelBtn.removeEventListener('click', onCancel);
            backdrop.removeEventListener('click', onBackdrop);
            if (useSwipe) {
                swipeThumb.removeEventListener('touchstart', onSwipeStart);
                swipeThumb.removeEventListener('mousedown', onSwipeStart);
                window.removeEventListener('touchmove', onSwipeMove);
                window.removeEventListener('mousemove', onSwipeMove);
                window.removeEventListener('touchend', onSwipeEnd);
                window.removeEventListener('mouseup', onSwipeEnd);
            }
            backdrop.classList.remove('show');
            solloFlipClose(card, originEl, () => {
                backdrop.classList.add('hidden');
                backdrop.setAttribute('aria-hidden', 'true');
                resolve(result);
            }, { endScale: 0.16, duration: 280 });
        }
        function onOk() { finish(true); }
        function onCancel() { finish(false); }
        function onBackdrop(e) { if (e.target === backdrop) finish(false); }

        okBtn.addEventListener('click', onOk);
        cancelBtn.addEventListener('click', onCancel);
        backdrop.addEventListener('click', onBackdrop);
    });
}

// ---------- Bottom Sheet Controller + Physics Drag-to-Dismiss ----------
function hapticTap(ms) {
    SolloFX.haptic(ms || 'light');
}

let activeMorphOrigin = null;
let overlayHistoryPushed = false;
let currentTabId = 'tab-print';
let selectedClientId = null;

function pushOverlayHistory() {
    if (!overlayHistoryPushed) {
        try { history.pushState({ coverOverlay: true }, ''); overlayHistoryPushed = true; } catch (e) {}
    }
}

function clearOverlayHistoryIfNone() {
    const hasSheet = !!document.querySelector('.bottom-sheet:not(.hidden)');
    const docModal = document.getElementById('doc-preview-modal');
    const hasModal = docModal && !docModal.classList.contains('hidden');
    if (!hasSheet && !hasModal && overlayHistoryPushed) {
        overlayHistoryPushed = false;
        try { if (history.state && history.state.coverOverlay) history.back(); } catch (e) {}
    }
}

function runMorph(fn) {
    SolloFX.haptic('light');
    if (document.startViewTransition) {
        try { return document.startViewTransition(fn); } catch (e) {}
    }
    fn();
    return null;
}

function morphBetween(fromEl, toEl, fn) {
    SolloFX.haptic('light');
    fn();
    return null;
}

function openSheet(sheetId, originEl) {
    const sheet = document.getElementById(sheetId);
    const backdrop = document.getElementById('sheet-backdrop');
    if (!sheet || !backdrop) return;
    const resolvedOrigin = SolloFX.getRecentOrigin(originEl || null);
    activeMorphOrigin = resolvedOrigin;
    pushOverlayHistory();
    document.querySelectorAll('.bottom-sheet').forEach(s => {
        if (s !== sheet) {
            if (s._solloAnim) { try { s._solloAnim.cancel(); } catch (e) {} s._solloAnim = null; }
            if (s._solloOpAnim) { try { s._solloOpAnim.cancel(); } catch (e) {} s._solloOpAnim = null; }
            s.classList.add('hidden');
        }
    });
    if (backdrop._solloAnim) { try { backdrop._solloAnim.cancel(); } catch (e) {} backdrop._solloAnim = null; }
    backdrop.style.removeProperty('transition');
    backdrop.style.removeProperty('opacity');
    backdrop.style.setProperty('pointer-events', 'auto', 'important');
    backdrop.classList.remove('hidden', 'sollo-fade-out');
    if (typeof backdrop.animate === 'function') {
        backdrop._solloAnim = backdrop.animate([{ opacity: 0 }, { opacity: 1 }], { duration: 240, easing: 'ease-out', fill: 'none' });
    }
    sheet.classList.remove('hidden');
    solloFlipOpen(sheet, resolvedOrigin, { startScale: 0.24, duration: 380 });
}

function closeAllSheets(fromPopState) {
    const isPop = fromPopState === true;
    const openSheetEl = document.querySelector('.bottom-sheet:not(.hidden)');
    const backdrop = document.getElementById('sheet-backdrop');
    if (!openSheetEl) {
        if (backdrop) backdrop.classList.add('hidden');
        if (!isPop) clearOverlayHistoryIfNone();
        return;
    }
    if (openSheetEl._solloClosing) return;
    const originEl = activeMorphOrigin;
    activeMorphOrigin = null;
    if (backdrop) {
        if (backdrop._solloAnim) { try { backdrop._solloAnim.cancel(); } catch (e) {} backdrop._solloAnim = null; }
        backdrop.style.setProperty('pointer-events', 'none', 'important');
        if (typeof backdrop.animate === 'function') {
            backdrop._solloAnim = backdrop.animate([{ opacity: 1 }, { opacity: 0 }], { duration: 320, easing: 'ease-out', fill: 'forwards' });
        }
    }
    solloFlipClose(openSheetEl, originEl, () => {
        openSheetEl.classList.add('hidden');
        if (backdrop) {
            backdrop.classList.add('hidden');
            if (backdrop._solloAnim) { try { backdrop._solloAnim.cancel(); } catch (e) {} backdrop._solloAnim = null; }
            backdrop.style.removeProperty('pointer-events');
        }
        if (!isPop) clearOverlayHistoryIfNone();
    }, { endScale: 0.14, duration: 340 });
}

// Physics drag-to-dismiss for all bottom sheets
(function initSheetDragToDismiss() {
    let draggingSheet = null;
    let startY = 0;
    let startTime = 0;
    let lastDy = 0;
    document.addEventListener('touchstart', (e) => {
        const handle = e.target.closest('.sheet-handle, .sheet-header');
        if (!handle) return;
        const sheet = handle.closest('.bottom-sheet');
        if (!sheet || sheet.classList.contains('hidden')) return;
        draggingSheet = sheet;
        startY = e.touches[0].clientY;
        startTime = Date.now();
        lastDy = 0;
        sheet.classList.add('sollo-dragging');
    }, { passive: true });
    document.addEventListener('touchmove', (e) => {
        if (!draggingSheet) return;
        const dy = e.touches[0].clientY - startY;
        if (dy > 0) {
            lastDy = dy;
            draggingSheet.style.transform = 'translateY(' + dy + 'px)';
        }
    }, { passive: true });
    document.addEventListener('touchend', () => {
        if (!draggingSheet) return;
        const sheet = draggingSheet;
        draggingSheet = null;
        sheet.classList.remove('sollo-dragging');
        const velocity = lastDy / Math.max(1, Date.now() - startTime);
        if (lastDy > 110 || velocity > 0.55) {
            const backdrop = document.getElementById('sheet-backdrop');
            const startDy = lastDy;
            sheet.style.transform = '';
            sheet._solloClosing = true;
            activeMorphOrigin = null;
            if (backdrop) {
                if (backdrop._solloAnim) { try { backdrop._solloAnim.cancel(); } catch (e) {} backdrop._solloAnim = null; }
                backdrop.style.setProperty('pointer-events', 'none', 'important');
                if (typeof backdrop.animate === 'function') {
                    backdrop._solloAnim = backdrop.animate([{ opacity: 1 }, { opacity: 0 }], { duration: 220, easing: 'ease-out', fill: 'forwards' });
                }
            }
            const finishDragClose = () => {
                sheet._solloClosing = false;
                sheet.classList.add('hidden');
                if (sheet._solloAnim) { try { sheet._solloAnim.cancel(); } catch (e) {} sheet._solloAnim = null; }
                if (backdrop) {
                    backdrop.classList.add('hidden');
                    if (backdrop._solloAnim) { try { backdrop._solloAnim.cancel(); } catch (e) {} backdrop._solloAnim = null; }
                    backdrop.style.removeProperty('pointer-events');
                }
                clearOverlayHistoryIfNone();
            };
            if (typeof sheet.animate === 'function') {
                sheet._solloAnim = sheet.animate(
                    [{ transform: 'translate3d(0, ' + startDy + 'px, 0)', opacity: 1 }, { transform: 'translate3d(0, 100%, 0)', opacity: 0.4 }],
                    { duration: 220, easing: 'cubic-bezier(0.32, 0.72, 0, 1)', fill: 'forwards' }
                );
                sheet._solloAnim.onfinish = finishDragClose;
            } else {
                finishDragClose();
            }
        } else {
            sheet.style.transition = 'transform 0.26s cubic-bezier(0.32, 0.72, 0, 1)';
            sheet.style.transform = 'translateY(0)';
            setTimeout(() => { sheet.style.transition = ''; sheet.style.transform = ''; }, 280);
        }
    }, { passive: true });
})();

// ---------- Theme Management + Circular AMOLED Dark Mode Ripple ----------
function applyTheme(mode) {
    const isDark = mode === 'dark';
    document.documentElement.setAttribute('data-theme', isDark ? 'dark' : 'light');
    document.documentElement.style.colorScheme = isDark ? 'dark' : 'light';
    localStorage.setItem('courier_theme', isDark ? 'dark' : 'light');

    const icon = document.getElementById('theme-toggle-icon');
    const label = document.getElementById('theme-status-label');
    const metaTheme = document.getElementById('meta-theme-color');
    const metaScheme = document.getElementById('meta-color-scheme');

    if (icon) icon.textContent = isDark ? 'light_mode' : 'dark_mode';
    if (label) label.textContent = isDark ? 'AMOLED Dark mode' : 'Normal (Light) mode';
    if (metaTheme) metaTheme.setAttribute('content', isDark ? '#000000' : '#FFFFFF');
    if (metaScheme) metaScheme.setAttribute('content', isDark ? 'dark' : 'light');

    document.querySelectorAll('[data-theme-choice]').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.themeChoice === (isDark ? 'dark' : 'light'));
    });
}

function toggleThemeWithRipple(targetMode, evtOrEl) {
    const current = document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light';
    const nextMode = targetMode || (current === 'dark' ? 'light' : 'dark');
    if (nextMode === current) return;
    SolloFX.sound('pop');
    SolloFX.haptic('medium');
    if (!document.startViewTransition) {
        applyTheme(nextMode);
        return;
    }
    let x = window.innerWidth - 32;
    let y = 32;
    if (evtOrEl && typeof evtOrEl.clientX === 'number') {
        x = evtOrEl.clientX;
        y = evtOrEl.clientY;
    } else if (evtOrEl && evtOrEl.getBoundingClientRect) {
        const r = evtOrEl.getBoundingClientRect();
        x = r.left + r.width / 2;
        y = r.top + r.height / 2;
    } else {
        const pt = SolloFX.getLastTapPoint();
        x = pt.x; y = pt.y;
    }
    const maxR = Math.hypot(Math.max(x, window.innerWidth - x), Math.max(y, window.innerHeight - y));
    document.documentElement.classList.add('sollo-theme-ripple');
    const vt = document.startViewTransition(() => applyTheme(nextMode));
    vt.ready.then(() => {
        try {
            document.documentElement.animate(
                { clipPath: ['circle(0px at ' + x + 'px ' + y + 'px)', 'circle(' + maxR + 'px at ' + x + 'px ' + y + 'px)'] },
                { duration: 480, easing: 'cubic-bezier(0.22, 1, 0.36, 1)', pseudoElement: '::view-transition-new(root)' }
            );
        } catch (e) {}
    }).catch(() => {});
    vt.finished.finally(() => {
        document.documentElement.classList.remove('sollo-theme-ripple');
    });
}

// ---------- 3-Tab Navigation with Directional Slide ----------
const TAB_ORDER = ['tab-print', 'tab-parties', 'tab-ledger', 'tab-settings'];

function switchTab(tabId) {
    if (tabId === currentTabId) return;
    const oldIdx = TAB_ORDER.indexOf(currentTabId);
    const newIdx = TAB_ORDER.indexOf(tabId);
    const dirClass = (newIdx > oldIdx) ? 'sollo-slide-left' : 'sollo-slide-right';
    currentTabId = tabId;

    const run = () => {
        const openSheetEl = document.querySelector('.bottom-sheet:not(.hidden)');
        if (openSheetEl) {
            openSheetEl.classList.add('hidden');
            const bd = document.getElementById('sheet-backdrop');
            if (bd) bd.classList.add('hidden');
        }
        const headerTitle = document.getElementById('header-screen-title');
        const historyBtn = document.getElementById('open-history-btn');
        let matchedNav = false;
        document.querySelectorAll('.nav-item').forEach(btn => {
            const match = btn.dataset.tab === tabId;
            btn.classList.toggle('active', match);
            if (match) {
                matchedNav = true;
                if (headerTitle) headerTitle.textContent = btn.dataset.title || 'Cover Studio';
            }
        });
        if (!matchedNav && tabId === 'tab-ledger' && headerTitle) {
            headerTitle.textContent = 'Dispatch History';
        }
        if (historyBtn) historyBtn.classList.toggle('active', tabId === 'tab-ledger');

        document.querySelectorAll('.tab-panel').forEach(panel => {
            panel.classList.toggle('active', panel.id === tabId);
        });
        window.scrollTo({ top: 0, behavior: 'instant' });

        if (tabId === 'tab-print') updatePreview();
        if (tabId === 'tab-parties') renderClientList();
        if (tabId === 'tab-ledger') renderLedger();
        if (tabId === 'tab-settings') syncSettingsSummaries();
    };

    if (document.startViewTransition) {
        document.documentElement.classList.add(dirClass);
        const vt = document.startViewTransition(run);
        vt.finished.finally(() => document.documentElement.classList.remove(dirClass));
    } else {
        run();
    }
}

function syncStudioSegPill() {
    const pill = document.getElementById('studio-seg-pill');
    const activeBtn = document.querySelector('.segmented-bar .seg-btn.active');
    if (!pill || !activeBtn) return;
    pill.style.width = activeBtn.offsetWidth + 'px';
    pill.style.transform = 'translateX(' + activeBtn.offsetLeft + 'px)';
}
function switchStudioSegment(segId) {
    document.querySelectorAll('.seg-btn').forEach(b => b.classList.toggle('active', b.dataset.seg === segId));
    document.querySelectorAll('.seg-panel').forEach(p => p.classList.toggle('active', p.id === segId));
    syncStudioSegPill();
    SolloFX.sound('tick');
    SolloFX.haptic('light');
}
function setButtonMorphState(btn, state) {
    if (!btn) return;
    if (!btn.dataset.origHtml) btn.dataset.origHtml = btn.innerHTML;
    if (btn._morphTimer) { clearTimeout(btn._morphTimer); btn._morphTimer = null; }
    if (state === 'loading') {
        btn.classList.remove('btn-success-morph');
        btn.classList.add('btn-loading');
        btn.innerHTML = '<span class="sollo-btn-spin"></span>';
        btn._morphTimer = setTimeout(() => setButtonMorphState(btn, 'idle'), 10000);
    } else if (state === 'success') {
        btn.classList.remove('btn-loading');
        btn.classList.add('btn-success-morph');
        btn.innerHTML = '<span class="material-symbols-rounded" style="font-size:19px;">check</span>';
        SolloFX.sound('success');
        SolloFX.haptic('success');
        btn._morphTimer = setTimeout(() => setButtonMorphState(btn, 'idle'), 1100);
    } else {
        btn.classList.remove('btn-loading', 'btn-success-morph');
        btn.innerHTML = btn.dataset.origHtml;
    }
}

// ---------- Header Firm & Settings Summaries ----------
function syncHeaderFirm() {
    const active = getActiveFirm();
    const title = getFirmTitle(active);
    const sub = document.getElementById('active-firm-subtitle');
    const ini = document.getElementById('header-firm-initial');
    const logoImg = document.getElementById('preview-logo');
    const logoBox = document.getElementById('preview-logo-box');

    if (sub) sub.textContent = title;
    if (ini) ini.textContent = getInitials(title);
    if (logoImg && logoBox) {
        if (active && active.logo) {
            logoImg.src = active.logo;
            logoBox.style.display = 'flex';
        } else {
            logoImg.src = '';
            logoBox.style.display = 'none';
        }
    }
    syncSettingsSummaries();
}

function syncSettingsSummaries() {
    const firmSum = document.getElementById('settings-firm-summary');
    const presetSum = document.getElementById('settings-preset-summary');
    const calSum = document.getElementById('settings-cal-summary');
    if (firmSum) firmSum.textContent = `${firms.length} firm${firms.length === 1 ? '' : 's'} • ${getFirmTitle(getActiveFirm())}`;
    if (presetSum) presetSum.textContent = `${presets.length} preset${presets.length === 1 ? '' : 's'} saved`;
    if (calSum) {
        const cal = getPrintCalibration();
        calSum.textContent = `Offset X: ${cal.x > 0 ? '+' : ''}${cal.x} mm • Y: ${cal.y > 0 ? '+' : ''}${cal.y} mm`;
    }
    updateDriveStatusLabel();
}

// ---------- Quick-Pick Frequent Parties Bar ----------
function renderQuickParties() {
    const wrap = document.getElementById('quick-parties-wrap');
    const strip = document.getElementById('quick-parties-strip');
    if (!wrap || !strip) return;
    if (clients.length === 0) {
        wrap.classList.add('hidden');
        return;
    }
    wrap.classList.remove('hidden');
    strip.innerHTML = '';

    // Rank by frequency in ledger, fallback to saved order
    const freq = {};
    ledger.forEach(e => {
        const key = (e.name || '').trim().toLowerCase();
        if (key) freq[key] = (freq[key] || 0) + 1;
    });
    const ranked = [...clients].sort((a, b) => (freq[b.name.toLowerCase()] || 0) - (freq[a.name.toLowerCase()] || 0));

    ranked.slice(0, 10).forEach(client => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'quick-party-chip' + (String(selectedClientId) === String(client.id) ? ' is-selected' : '');
        btn.innerHTML = `<span class="quick-party-dot">${escapeHtml(getInitials(client.name))}</span><span>${escapeHtml(client.name)}</span>`;
        btn.addEventListener('click', () => {
            loadClientIntoStudio(client);
            closeAllSheets(false);
        });
        strip.appendChild(btn);
    });
}

// ---------- Firm Lists & Editor ----------
function openFirmEditor(firm, originEl = null) {
    document.getElementById('edit-firm-id').value = firm ? firm.id : '';
    document.getElementById('firm-sheet-title').textContent = firm ? 'Edit Sender Firm' : 'New Sender Firm';
    document.getElementById('return-address').value = firm ? firm.text : '';
    pendingFirmLogo = firm ? (firm.logo || '') : '';
    document.getElementById('logo-status-text').textContent = pendingFirmLogo ? 'Logo attached (tap to replace)' : 'Tap to upload company logo';
    document.getElementById('remove-logo-btn').classList.toggle('hidden', !pendingFirmLogo);
    document.getElementById('delete-firm-btn').classList.toggle('hidden', !firm || firms.length <= 1);
    openSheet('sheet-firm', originEl);
}

function renderFirmList() {
    const container = document.getElementById('firm-list-container');
    if (!container) return;
    container.innerHTML = '';

    const group = document.createElement('div');
    group.className = 'pref-group';

    firms.forEach(firm => {
        const isActive = firm.id === activeFirmId;
        const title = getFirmTitle(firm);
        const sub = (firm.text || '').split('\n').slice(1).join(', ');
        const row = document.createElement('div');
        row.className = 'entity-row';
        row.innerHTML = `
            <div class="avatar-circle">${firm.logo ? `<img src="${firm.logo}" alt="Logo">` : escapeHtml(getInitials(title))}</div>
            <div class="row-main">
                <div class="row-title">${escapeHtml(title)} ${isActive ? '<span class="badge badge-success">ACTIVE</span>' : ''}</div>
                <div class="row-sub">${escapeHtml(sub || 'Tap to activate')}</div>
            </div>
            <div class="row-icon-actions">
                <button class="row-icon-btn primary" type="button" data-edit-firm aria-label="Edit firm">
                    <span class="material-symbols-rounded">edit</span>
                </button>
            </div>
        `;
        row.querySelector('.row-main').addEventListener('click', () => {
            activeFirmId = firm.id;
            persistFirms();
            syncHeaderFirm();
            renderFirmList();
            updatePreview();
            showToast('Active firm: ' + title);
        });
        row.querySelector('[data-edit-firm]').addEventListener('click', (e) => openFirmEditor(firm, e.currentTarget));
        group.appendChild(row);
    });

    container.appendChild(group);
    syncSettingsSummaries();
}

function renderFirmPicker() {
    const list = document.getElementById('firm-picker-list');
    if (!list) return;
    list.innerHTML = '';

    const group = document.createElement('div');
    group.className = 'pref-group';

    firms.forEach(firm => {
        const isActive = firm.id === activeFirmId;
        const title = getFirmTitle(firm);
        const row = document.createElement('div');
        row.className = 'entity-row';
        row.innerHTML = `
            <div class="avatar-circle">${firm.logo ? `<img src="${firm.logo}" alt="Logo">` : escapeHtml(getInitials(title))}</div>
            <div class="row-main">
                <div class="row-title">${escapeHtml(title)}</div>
                <div class="row-sub">${escapeHtml((firm.text || '').split('\n').slice(1).join(', '))}</div>
            </div>
            ${isActive ? '<span class="material-symbols-rounded primary-text">check_circle</span>' : ''}
        `;
        row.addEventListener('click', () => {
            activeFirmId = firm.id;
            persistFirms();
            syncHeaderFirm();
            updatePreview();
            closeAllSheets();
            showToast('Switched to ' + title);
        });
        group.appendChild(row);
    });

    list.appendChild(group);
}

// ---------- Presets List ----------
function renderPresets() {
    const container = document.getElementById('sheet-preset-list');
    if (!container) return;
    container.innerHTML = '';

    if (presets.length === 0) {
        container.innerHTML = '<div class="empty-state">No layout presets saved yet.<br>Configure your cover in Design tab and tap <strong>Save Preset</strong>.</div>';
        syncSettingsSummaries();
        return;
    }

    const group = document.createElement('div');
    group.className = 'pref-group';

    presets.forEach(p => {
        const row = document.createElement('div');
        row.className = 'entity-row';
        row.innerHTML = `
            <div class="avatar-circle"><span class="material-symbols-rounded" style="font-size:18px;">bookmarks</span></div>
            <div class="row-main">
                <div class="row-title">${escapeHtml(p.name)}</div>
                <div class="row-sub">${escapeHtml((p.size || 'dl').toUpperCase())} • ${escapeHtml((p.design || 'classic').toUpperCase())} • X:${p.posX} Y:${p.posY}</div>
            </div>
            <div class="row-icon-actions">
                <button class="row-icon-btn danger" type="button" data-del-preset aria-label="Delete preset">
                    <span class="material-symbols-rounded">delete</span>
                </button>
            </div>
        `;
        row.querySelector('.row-main').addEventListener('click', () => applyPreset(p));
        row.querySelector('[data-del-preset]').addEventListener('click', () => {
            presets = presets.filter(item => item.id !== p.id);
            persistPresets();
            renderPresets();
            showToast('Preset deleted');
        });
        group.appendChild(row);
    });

    container.appendChild(group);
    syncSettingsSummaries();
}

// ---------- Parties Directory (A–Z Grouped) ----------
function openClientSheet(client, originEl) {
    document.getElementById('edit-client-id').value = client ? client.id : '';
    document.getElementById('new-client-name').value = client ? client.name : '';
    document.getElementById('new-client-phone').value = client ? (client.phone || '') : '';
    document.getElementById('new-client-address').value = client ? client.address : '';
    document.getElementById('client-form-heading').textContent = client ? 'Edit Party' : 'Add Party';
    document.getElementById('save-client-btn').textContent = client ? 'Update Party' : 'Save Party';
    openSheet('sheet-client', originEl || null);
}

function renderClientList() {
    const searchEl = document.getElementById('manage-client-search');
    const q = (searchEl ? searchEl.value : '').trim().toLowerCase();
    const listDiv = document.getElementById('client-list');
    const countEl = document.getElementById('batch-selected-count');
    if (!listDiv) return;

    const filtered = [...clients]
        .filter(c => fuzzyMatch(q, (c.name || '') + ' ' + (c.phone || '') + ' ' + (c.address || '')))
        .sort((a, b) => a.name.localeCompare(b.name));

    if (countEl) countEl.textContent = `${selectedBatchIds.size} selected`;
    listDiv.innerHTML = '';

    if (filtered.length === 0) {
        listDiv.innerHTML = '<div class="panel-card"><div class="empty-state">No parties found.<br>Tap <strong>+</strong> to add a party or use <strong>Import Sheet</strong>.</div></div>';
        return;
    }

    let lastLetter = '';
    let currentGroup = null;

    filtered.forEach(client => {
        const firstChar = (client.name.trim()[0] || '#').toUpperCase();
        const letter = /[A-Z]/.test(firstChar) ? firstChar : '#';
        if (letter !== lastLetter) {
            lastLetter = letter;
            const hdr = document.createElement('div');
            hdr.className = 'alpha-header';
            hdr.textContent = letter;
            listDiv.appendChild(hdr);

            currentGroup = document.createElement('div');
            currentGroup.className = 'directory-group';
            listDiv.appendChild(currentGroup);
        }

        const row = document.createElement('div');
        const isSelected = String(selectedClientId) === String(client.id);
        const isBatchSel = batchMode && selectedBatchIds.has(String(client.id));
        row.className = 'entity-row' + (isSelected && !batchMode ? ' is-selected' : '') + (isBatchSel ? ' is-batch-selected' : '');

        if (batchMode) {
            const cb = document.createElement('input');
            cb.type = 'checkbox';
            cb.checked = selectedBatchIds.has(String(client.id));
            cb.style.width = '18px';
            cb.style.height = '18px';
            cb.style.accentColor = 'var(--primary)';
            cb.addEventListener('change', () => {
                if (cb.checked) selectedBatchIds.add(String(client.id));
                else selectedBatchIds.delete(String(client.id));
                row.classList.toggle('is-batch-selected', cb.checked);
                SolloFX.sound('tick');
                SolloFX.haptic('light');
                if (countEl) countEl.textContent = `${selectedBatchIds.size} selected`;
            });
            row.appendChild(cb);
        }

        const addrPreview = (client.address || '').split('\n').slice(1, 3).join(', ');
        const avatar = document.createElement('div');
        avatar.className = 'avatar-circle';
        avatar.textContent = getInitials(client.name);
        row.appendChild(avatar);

        const main = document.createElement('div');
        main.className = 'row-main';
        main.innerHTML = `
            <div class="row-title">${escapeHtml(client.name)}${isSelected && !batchMode ? '<span class="sollo-selected-badge">Selected</span>' : ''}</div>
            <div class="row-sub">${client.phone ? escapeHtml(client.phone) + (addrPreview ? ' • ' : '') : ''}${escapeHtml(addrPreview)}</div>
        `;
        main.addEventListener('click', () => {
            if (batchMode) {
                if (selectedBatchIds.has(String(client.id))) selectedBatchIds.delete(String(client.id));
                else selectedBatchIds.add(String(client.id));
                renderClientList();
            } else {
                loadClientIntoStudio(client);
            }
        });
        row.appendChild(main);

        const actions = document.createElement('div');
        actions.className = 'row-icon-actions';
        actions.innerHTML = `
            <button class="row-icon-btn primary" type="button" data-edit aria-label="Edit party"><span class="material-symbols-rounded">edit</span></button>
            <button class="row-icon-btn danger" type="button" data-del aria-label="Delete party"><span class="material-symbols-rounded">delete</span></button>
        `;
        actions.querySelector('[data-edit]').addEventListener('click', (e) => openClientSheet(client, e.currentTarget));
        actions.querySelector('[data-del]').addEventListener('click', async (e) => {
            const ok = await solloConfirm({
                title: 'Delete Party?',
                message: 'Remove "' + client.name + '" from your saved address book?',
                confirmText: 'Delete',
                danger: true,
                icon: 'delete',
                originEl: e.currentTarget
            });
            if (!ok) return;
            row.style.maxHeight = row.offsetHeight + 'px';
            void row.offsetHeight;
            row.classList.add('sollo-row-removing');
            setTimeout(() => {
                clients = clients.filter(c => String(c.id) !== String(client.id));
                selectedBatchIds.delete(String(client.id));
                if (String(selectedClientId) === String(client.id)) selectedClientId = null;
                persistClients();
                renderClientList();
                renderQuickParties();
                showDeletedOverlay('Party Deleted');
            }, 250);
        });
        row.appendChild(actions);

        currentGroup.appendChild(row);
    });
}

// ---------- History (Dispatch Ledger) ----------
function getFilteredLedger() {
    const q = (document.getElementById('ledger-search-input').value || '').trim().toLowerCase();
    const from = document.getElementById('ledger-from-date').value;
    const to = document.getElementById('ledger-to-date').value;
    return ledger.filter(e => {
        const iso = e.isoDate || '';
        if (from && iso && iso < from) return false;
        if (to && iso && iso > to) return false;
        if (q && !`${e.name || ''} ${e.ref || ''} ${e.courier || ''} ${e.awb || ''} ${e.date || ''}`.toLowerCase().includes(q)) return false;
        return true;
    });
}

function buildLedgerRowElement(entry) {
    const row = document.createElement('div');
    row.className = 'entity-row';
    const dateShort = (entry.date || '').split(',')[0];
    row.innerHTML = `
        <div class="avatar-circle">${escapeHtml(getInitials(entry.name))}</div>
        <div class="row-main">
            <div class="row-title">${escapeHtml(entry.name)}</div>
            <div class="row-sub">
                <span>${escapeHtml(dateShort)}</span>
                ${entry.ref && entry.ref !== 'None' ? `<span class="badge">${escapeHtml(entry.ref)}</span>` : ''}
                ${entry.courier ? `<span class="badge badge-neutral">${escapeHtml(entry.courier)}</span>` : ''}
                ${entry.awb ? `<span class="badge badge-neutral">${escapeHtml(entry.awb)}</span>` : ''}
            </div>
        </div>
        <div class="row-icon-actions">
            <button class="row-icon-btn primary" type="button" data-reuse title="Reprint"><span class="material-symbols-rounded">refresh</span></button>
            <button class="row-icon-btn whatsapp" type="button" data-wa title="WhatsApp Alert"><span class="material-symbols-rounded">chat</span></button>
        </div>
    `;
    row.querySelector('[data-reuse]').addEventListener('click', () => {
        if (!entry.address) { showToast('Old entry cannot be reused'); return; }
        recipientInput.value = entry.address;
        recipientPhoneInput.value = entry.phone || '';
        docRefInput.value = entry.ref && entry.ref !== 'None' ? entry.ref : '';
        selectedCourier = entry.courier || '';
        awbInput.value = entry.awb || '';
        if (entry.stamp !== undefined) {
            const std = ['TAX INVOICE', 'DELIVERY CHALLAN', 'PURCHASE RETURN', 'SALES RETURN', 'CONFIDENTIAL', 'URGENT', 'SAMPLE', ''];
            if (std.includes(entry.stamp)) selectedStamp = entry.stamp;
            else { selectedStamp = 'CUSTOM'; customStampInput.value = entry.stamp; }
        }
        syncVisualChoiceControls();
        switchTab('tab-print');
        switchStudioSegment('seg-recipient');
        updatePreview();
        showToast('Loaded for reprint');
    });
    row.querySelector('[data-wa]').addEventListener('click', () => {
        openWhatsAppDispatch(entry.phone, entry.name, entry.ref, entry.courier, entry.awb);
    });
    let sx = 0, sy = 0, dx = 0, swiping = false;
    row.addEventListener('touchstart', (e) => {
        if (e.target.closest('button')) return;
        sx = e.touches[0].clientX; sy = e.touches[0].clientY; dx = 0; swiping = false;
        row.style.transition = 'none';
    }, { passive: true });
    row.addEventListener('touchmove', (e) => {
        const mx = e.touches[0].clientX - sx;
        const my = e.touches[0].clientY - sy;
        if (!swiping && Math.abs(mx) > 14 && Math.abs(mx) > Math.abs(my) * 1.4) swiping = true;
        if (!swiping) return;
        dx = Math.max(-105, Math.min(105, mx));
        row.style.transform = 'translateX(' + dx + 'px)';
        row.classList.toggle('ledger-swipe-right', dx > 52);
        row.classList.toggle('ledger-swipe-left', dx < -52);
    }, { passive: true });
    row.addEventListener('touchend', () => {
        row.style.transition = 'transform 0.24s cubic-bezier(0.32, 0.72, 0, 1)';
        row.style.transform = '';
        row.classList.remove('ledger-swipe-right', 'ledger-swipe-left');
        if (!swiping) return;
        if (dx > 62) {
            SolloFX.haptic('medium');
            row.querySelector('[data-reuse]').click();
        } else if (dx < -62) {
            SolloFX.haptic('delete');
            row.style.maxHeight = row.offsetHeight + 'px';
            void row.offsetHeight;
            row.classList.add('sollo-row-removing');
            setTimeout(() => {
                ledger = ledger.filter(item => item !== entry);
                persistLedger();
                renderLedger();
                showToast('Entry removed', 'danger');
            }, 240);
        }
    }, { passive: true });
    return row;
}

function renderLedger() {
    const todayIso = getTodayIso();
    const filtered = getFilteredLedger();
    animateKpiCount(document.getElementById('kpi-total'), ledger.length);
    animateKpiCount(document.getElementById('kpi-today'), ledger.filter(e => e.isoDate === todayIso).length);
    animateKpiCount(document.getElementById('kpi-showing'), filtered.length);

    const listDiv = document.getElementById('ledger-list');
    listDiv.innerHTML = '';
    if (filtered.length === 0) {
        listDiv.innerHTML = '<div class="empty-state">No dispatch records yet.<br>Printed covers are logged here automatically.</div>';
        return;
    }
    let idx = 0;
    const CHUNK = 30;
    const renderToken = Date.now();
    listDiv.dataset.renderToken = String(renderToken);
    function pump() {
        if (listDiv.dataset.renderToken !== String(renderToken)) return;
        const frag = document.createDocumentFragment();
        const end = Math.min(idx + CHUNK, filtered.length);
        for (; idx < end; idx++) frag.appendChild(buildLedgerRowElement(filtered[idx]));
        listDiv.appendChild(frag);
        if (idx < filtered.length) requestAnimationFrame(pump);
    }
    pump();
}

// ---------- Visual Controls Sync ----------
function syncVisualChoiceControls() {
    document.querySelectorAll('#stamp-chip-group .choice-chip').forEach(b => b.classList.toggle('active', b.dataset.stamp === selectedStamp));
    document.querySelectorAll('#courier-chip-group .choice-chip').forEach(b => b.classList.toggle('active', b.dataset.courier === selectedCourier));
    document.querySelectorAll('#size-card-group .size-card').forEach(b => b.classList.toggle('active', b.dataset.size === selectedSizeKey));
    document.querySelectorAll('#font-seg-group .mini-seg-btn').forEach(b => b.classList.toggle('active', b.dataset.font === selectedFontKey));
    document.querySelectorAll('#design-seg-group .mini-seg-btn').forEach(b => b.classList.toggle('active', b.dataset.design === selectedDesign));
    document.querySelectorAll('#font-family-seg-group .mini-seg-btn').forEach(b => b.classList.toggle('active', b.dataset.family === selectedFontFamily));
    document.querySelectorAll('#copies-seg-group .mini-seg-btn').forEach(b => b.classList.toggle('active', Number(b.dataset.copies) === selectedCopies));
    const printLabel = document.getElementById('print-btn-label');
    if (printLabel) printLabel.textContent = selectedCopies > 1 ? `Share ${selectedCopies} Covers PDF` : 'Share Cover PDF';
    customStampWrap.classList.toggle('hidden', selectedStamp !== 'CUSTOM');
    customSizeInputs.classList.toggle('hidden', selectedSizeKey !== 'custom');
    const detDot = document.getElementById('seg-details-dot');
    if (detDot) detDot.classList.toggle('hidden', !(selectedStamp || selectedCourier || Number(selectedCopies) > 1));
    const desBadge = document.getElementById('seg-design-badge');
    if (desBadge) {
        const lblMap = { dl: 'DL', n9x4: '9×4', c6: 'C6', c5: 'C5', c4: 'C4', custom: 'MM' };
        desBadge.textContent = lblMap[selectedSizeKey] || 'DL';
    }
    if (typeof syncStudioSegPill === 'function') requestAnimationFrame(syncStudioSegPill);
}

// ---------- Live Envelope Preview ----------
function updatePreview() {
    previewBox.classList.remove('design-classic', 'design-minimal', 'design-box', 'font-sans', 'font-serif');
    previewBox.classList.add('design-' + selectedDesign, 'font-' + selectedFontFamily);

    const rawAddr = recipientInput.value.trim();
    const attnEl = document.getElementById('kind-attn-input');
    const printPhoneEl = document.getElementById('enable-print-phone');
    const winGuideEl = document.getElementById('preview-window-guide');
    const winToggleEl = document.getElementById('enable-window-guide');
    if (winGuideEl && winToggleEl) winGuideEl.classList.toggle('hidden', !winToggleEl.checked);
    const fullCoverAddr = formatCoverAddress(rawAddr, printPhoneEl && printPhoneEl.checked ? recipientPhoneInput.value.trim() : '', attnEl ? attnEl.value.trim() : '');
    if (fullCoverAddr !== '') {
        previewToBody.textContent = fullCoverAddr.toUpperCase();
        previewRecipient.style.display = 'block';
    } else {
        previewToBody.textContent = '';
        previewRecipient.style.display = 'none';
    }

    const activeFirm = getActiveFirm();
    const footer = parseFirmFooter(activeFirm.text);
    if (footer.name) {
        let html = `<div class="preview-firm-name">${escapeHtml(footer.name.toUpperCase())}</div>`;
        if (footer.addressLine) html += `<div class="preview-firm-addr">${escapeHtml(footer.addressLine)}</div>`;
        if (footer.contactLine) html += `<div class="preview-firm-contact">${escapeHtml(footer.contactLine)}</div>`;
        previewReturn.innerHTML = html;
    } else {
        previewReturn.innerHTML = '';
    }

    const selectedSize = getCurrentSize();
    previewBox.style.aspectRatio = `${selectedSize.width} / ${selectedSize.height}`;
    stageSizeBadge.textContent = `${selectedSizeKey.toUpperCase()} • ${selectedSize.width} × ${selectedSize.height} mm`;
    stagePosBadge.textContent = `X:${currentPosX} Y:${currentPosY} • Drag to move`;

    const currentWidth = previewBox.clientWidth || previewBox.getBoundingClientRect().width || 300;
    const fsMap = { S: 0.02, M: 0.026, L: 0.034 };
    previewBox.style.fontSize = `${currentWidth * fsMap[selectedFontKey]}px`;

    previewRecipient.style.left = `${currentPosX}%`;
    previewRecipient.style.top = `${currentPosY}%`;
    previewToBody.style.fontSize = '1em';
    previewToBody.style.lineHeight = '1.35';
    nudgeDisplay.innerHTML = `X:${currentPosX}<br>Y:${currentPosY}`;

    const footerEl = previewBox.querySelector('.preview-footer');
    if (footerEl && previewRecipient.style.display !== 'none') {
        const boxRect = previewBox.getBoundingClientRect();
        const footerTop = footerEl.getBoundingClientRect().top - 6;
        if (previewRecipient.getBoundingClientRect().bottom > footerTop && boxRect.height > 0) {
            const overflowPx = previewRecipient.getBoundingClientRect().bottom - footerTop;
            const adjustedTop = Math.max(17, currentPosY - (overflowPx / boxRect.height) * 100);
            previewRecipient.style.top = `${adjustedTop.toFixed(1)}%`;
        }
        let scale = 1;
        while (previewRecipient.getBoundingClientRect().bottom > footerTop && scale > 0.72) {
            scale = Number((scale - 0.05).toFixed(2));
            previewToBody.style.fontSize = `${scale}em`;
        }
    }
    const countPill = document.getElementById('party-picker-count-pill');
    if (countPill) countPill.textContent = String(clients.length);

    safeMarginBox.style.display = enableSafeMargin.checked ? 'block' : 'none';
    previewReturnCb.style.display = enableReturnCb.checked ? 'block' : 'none';
    previewGrid.style.display = enableGrid.checked ? 'block' : 'none';

    const refParts = [];
    if (docRefInput.value.trim()) refParts.push('REF: ' + docRefInput.value.trim().toUpperCase());
    if (selectedCourier) refParts.push(selectedCourier.toUpperCase());
    if (awbInput.value.trim()) refParts.push('AWB: ' + awbInput.value.trim().toUpperCase());
    if (refParts.length > 0) {
        previewDocRef.textContent = refParts.join('  •  ');
        previewDocRef.style.display = 'block';
    } else {
        previewDocRef.style.display = 'none';
    }

    const stampText = getActiveStampText();
    if (stampText) {
        previewDocStamp.textContent = stampText;
        previewDocStamp.style.display = 'block';
    } else {
        previewDocStamp.style.display = 'none';
    }

    const qrPayload = awbInput.value.trim() || docRefInput.value.trim();
    if (enableQr.checked && qrPayload) {
        const url = buildQrDataUrl(qrPayload);
        if (url) {
            previewQr.src = url;
            previewQrCap.textContent = awbInput.value.trim() ? 'TRACK AWB' : 'SCAN REF';
            previewQrWrap.style.display = 'flex';
        } else {
            previewQrWrap.style.display = 'none';
        }
    } else {
        previewQrWrap.style.display = 'none';
    }
}

function refreshAllViews() {
    syncHeaderFirm();
    syncVisualChoiceControls();
    renderFirmList();
    renderPresets();
    renderClientList();
    renderQuickParties();
    renderLedger();
    updatePreview();
}
function animateKpiCount(el, target) {
    if (!el) return;
    const end = Number(target) || 0;
    const start = parseInt(el.textContent, 10) || 0;
    if (start === end) { el.textContent = String(end); return; }
    const dur = 360;
    const t0 = performance.now();
    function step(now) {
        const p = Math.min(1, (now - t0) / dur);
        const eased = 1 - Math.pow(1 - p, 3);
        el.textContent = String(Math.round(start + (end - start) * eased));
        if (p < 1) requestAnimationFrame(step);
    }
    requestAnimationFrame(step);
}
function syncBackupFreshnessPill() {
    const pill = document.getElementById('backup-freshness-pill');
    if (!pill) return;
    const ts = parseInt(localStorage.getItem('courier_last_backup_ts') || '0', 10);
    if (!ts) {
        pill.textContent = 'Not backed up';
        pill.classList.add('warn');
        return;
    }
    const days = Math.floor((Date.now() - ts) / 86400000);
    if (days <= 0) {
        pill.textContent = 'Today';
        pill.classList.remove('warn');
    } else if (days === 1) {
        pill.textContent = '1 day ago';
        pill.classList.remove('warn');
    } else {
        pill.textContent = days + ' days ago';
        pill.classList.toggle('warn', days >= 7);
    }
}
function formatCoverAddress(rawAddr, phoneText, attnText) {
    const base = String(rawAddr || '').trim();
    if (!base) return '';
    const nl = String.fromCharCode(10);
    const parts = [];
    if (attnText) parts.push('KIND ATTN: ' + attnText.trim());
    parts.push(base);
    const cleanPh = String(phoneText || '').trim();
    if (cleanPh && !base.replace(/\D/g, '').includes(cleanPh.replace(/\D/g, '').slice(-10))) {
        parts.push('PH: ' + cleanPh);
    }
    return parts.join(nl);
}
