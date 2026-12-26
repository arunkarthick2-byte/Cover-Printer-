// =========================================================
// script.js — Core App State, Event Wiring & PDF Engine
// Cover Printer Pro v6
// =========================================================

if ('serviceWorker' in navigator) {
    window.addEventListener('load', () => {
        navigator.serviceWorker.register('./sw.js').catch(err => console.error(err));
    });
}

// ---------- Load Persisted State ----------
loadAllState();

// ---------- Studio State ----------
let selectedStamp = '';
let selectedCourier = '';
let selectedSizeKey = 'dl';
let selectedFontKey = 'M';
let selectedDesign = localStorage.getItem('courier_print_design') || 'classic';
let selectedFontFamily = localStorage.getItem('courier_print_font_family') || 'sans';
let selectedCopies = 1;
let currentPosX = Number(localStorage.getItem('courier_pos_x')) || 55;
let currentPosY = Number(localStorage.getItem('courier_pos_y')) || 23;
function persistPosition() {
    localStorage.setItem('courier_pos_x', String(currentPosX));
    localStorage.setItem('courier_pos_y', String(currentPosY));
}

let pendingFirmLogo = '';
let batchMode = false;
let selectedBatchIds = new Set();

const sizes = {
    dl: { w: 220, h: 110 },
    n9x4: { w: 229, h: 102 },
    c6: { w: 162, h: 114 },
    c5: { w: 229, h: 162 },
    c4: { w: 324, h: 229 }
};

// ---------- Shared DOM References ----------
const stageSizeBadge = document.getElementById('stage-size-badge');
const stagePosBadge = document.getElementById('stage-pos-badge');
const customStampWrap = document.getElementById('custom-stamp-wrap');
const customStampInput = document.getElementById('custom-stamp-input');
const docRefInput = document.getElementById('doc-ref-input');
const awbInput = document.getElementById('awb-input');

const openPartyPickerBtn = document.getElementById('open-party-picker-btn');
const partyPickerCountPill = document.getElementById('party-picker-count-pill');
const partyPickerSearch = document.getElementById('party-picker-search');
const partyPickerClearBtn = document.getElementById('party-picker-clear-btn');
const partyPickerList = document.getElementById('party-picker-list');
const recipientInput = document.getElementById('recipient-address');
const recipientPhoneInput = document.getElementById('recipient-phone');
const inlineAutocomplete = document.getElementById('inline-autocomplete');
const smartClearCb = document.getElementById('smart-clear-cb');

const customSizeInputs = document.getElementById('custom-size-inputs');
const customWidth = document.getElementById('custom-width');
const customHeight = document.getElementById('custom-height');
const enableSafeMargin = document.getElementById('enable-safe-margin');
const enableQr = document.getElementById('enable-qr');
const enableReturnCb = document.getElementById('enable-return-cb');
const enableGrid = document.getElementById('enable-grid');

const previewBox = document.getElementById('preview-box');
const previewRecipient = document.getElementById('preview-recipient');
const previewToBody = document.getElementById('preview-to-body');
const previewReturn = document.getElementById('preview-return');
const previewLogo = document.getElementById('preview-logo');
const previewDocRef = document.getElementById('preview-doc-ref');
const previewReturnCb = document.getElementById('preview-return-cb');
const previewGrid = document.getElementById('preview-grid');
const previewDocStamp = document.getElementById('preview-doc-stamp');
const previewQrWrap = document.getElementById('preview-qr-wrap');
const previewQr = document.getElementById('preview-qr');
const previewQrCap = document.getElementById('preview-qr-cap');
const safeMarginBox = document.getElementById('preview-safe-margin');
const nudgeDisplay = document.getElementById('nudge-display');

// ---------- Studio Helpers ----------
function getCurrentSize() {
    if (selectedSizeKey === 'custom') {
        const w = parseFloat(customWidth.value);
        const h = parseFloat(customHeight.value);
        return { width: isNaN(w) || w <= 0 ? 250 : w, height: isNaN(h) || h <= 0 ? 150 : h };
    }
    return { width: sizes[selectedSizeKey].w, height: sizes[selectedSizeKey].h };
}

function getActiveStampText() {
    if (selectedStamp === 'CUSTOM') return customStampInput.value.trim().toUpperCase();
    return selectedStamp;
}

function buildQrDataUrl(text) {
    if (!text || typeof qrcode === 'undefined') return '';
    try {
        const qr = qrcode(0, 'M');
        qr.addData(text);
        qr.make();
        return qr.createDataURL(4, 2);
    } catch (e) { return ''; }
}

function openWhatsAppDispatch(phone, name, ref, courier, awb) {
    const cleanPhone = normalizeIndianPhone(phone);
    const firmName = getFirmTitle(getActiveFirm());
    const parts = [`Hello ${name || ''},`.trim(), `Your parcel from ${firmName} has been dispatched.`];
    if (ref && ref !== 'None') parts.push(`Ref/Invoice: ${ref}`);
    if (courier) parts.push(`Courier: ${courier}`);
    if (awb) parts.push(`Tracking/AWB: ${awb}`);
    const text = encodeURIComponent(parts.join('\n'));
    window.open(cleanPhone ? `https://wa.me/${cleanPhone}?text=${text}` : `https://wa.me/?text=${text}`, '_blank');
}

let activeSelectedClientId = null;

function recordRecentPartyId(clientId) {
    if (!clientId) return;
    let recents = [];
    try { recents = JSON.parse(localStorage.getItem('courier_recent_party_ids') || '[]'); } catch (e) {}
    const sid = String(clientId);
    recents = [sid, ...recents.filter(x => x !== sid)].slice(0, 5);
    localStorage.setItem('courier_recent_party_ids', JSON.stringify(recents));
}

function syncSelectedPartyUi(client) {
    activeSelectedClientId = client ? client.id : null;
    const triggerLabel = document.getElementById('party-picker-trigger-label');
    const editBtn = document.getElementById('quick-edit-party-btn');
    if (triggerLabel) {
        triggerLabel.textContent = client ? client.name : 'Search saved party...';
        triggerLabel.style.color = client ? 'var(--md-on-surface, #0F172A)' : '';
        triggerLabel.style.fontWeight = client ? '600' : '';
    }
    if (editBtn) editBtn.classList.toggle('hidden', !client);
}

function loadClientIntoStudio(client) {
    selectedClientId = client ? client.id : null;
    recipientInput.value = client.address || '';
    recipientPhoneInput.value = client.phone || '';
    recordRecentPartyId(client.id);
    syncSelectedPartyUi(client);
    switchTab('tab-print');
    switchStudioSegment('seg-recipient');
    updatePreview();
    showToast('Selected: ' + client.name);
}

function applyPreset(p) {
    selectedSizeKey = p.size || 'dl';
    customWidth.value = p.customW || 250;
    customHeight.value = p.customH || 150;
    currentPosX = typeof p.posX === 'number' ? p.posX : 40;
    currentPosY = typeof p.posY === 'number' ? p.posY : 35;
    selectedFontKey = p.fontSize || 'M';
    if (p.design) {
        selectedDesign = p.design;
        localStorage.setItem('courier_print_design', selectedDesign);
    }
    if (p.fontFamily) {
        selectedFontFamily = p.fontFamily;
        localStorage.setItem('courier_print_font_family', selectedFontFamily);
    }
    selectedStamp = p.stamp !== undefined ? p.stamp : '';
    customStampInput.value = p.customStamp || '';
    enableQr.checked = !!p.enableQr;
    enableReturnCb.checked = !!p.enableReturnCb;
    syncVisualChoiceControls();
    updatePreview();
    closeAllSheets();
    showToast('Applied: ' + p.name);
}

// ---------- Sheet & Navigation Events ----------
document.getElementById('sheet-backdrop').addEventListener('click', closeAllSheets);
document.querySelectorAll('[data-close-sheet]').forEach(btn => btn.addEventListener('click', closeAllSheets));

document.getElementById('theme-toggle-btn').addEventListener('click', (e) => {
    const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
    toggleThemeWithRipple(isDark ? 'light' : 'dark', e.currentTarget);
});
document.querySelectorAll('[data-theme-choice]').forEach(btn => {
    btn.addEventListener('click', (e) => toggleThemeWithRipple(btn.dataset.themeChoice, e.currentTarget));
});

document.querySelectorAll('.nav-item').forEach(btn => {
    btn.addEventListener('click', () => switchTab(btn.dataset.tab));
});
document.querySelectorAll('.seg-btn').forEach(btn => {
    btn.addEventListener('click', () => switchStudioSegment(btn.dataset.seg));
});

document.getElementById('firm-switcher-pill').addEventListener('click', (e) => {
    renderFirmPicker();
    openSheet('sheet-firm-picker', e.currentTarget);
});
document.getElementById('open-history-btn').addEventListener('click', () => {
    const isHistoryOpen = document.getElementById('tab-ledger').classList.contains('active');
    switchTab(isHistoryOpen ? 'tab-print' : 'tab-ledger');
});
document.getElementById('open-firms-sheet-btn').addEventListener('click', (e) => {
    renderFirmList();
    openSheet('sheet-firms-manage', e.currentTarget);
});
document.getElementById('open-presets-sheet-btn').addEventListener('click', (e) => {
    renderPresets();
    openSheet('sheet-presets', e.currentTarget);
});
document.getElementById('open-drive-sheet-btn').addEventListener('click', (e) => {
    updateDriveStatusLabel();
    openSheet('sheet-drive-sync', e.currentTarget);
});
document.getElementById('open-calibration-sheet-btn').addEventListener('click', (e) => {
    const cal = getPrintCalibration();
    document.getElementById('cal-offset-x').value = cal.x;
    document.getElementById('cal-offset-y').value = cal.y;
    openSheet('sheet-calibration', e.currentTarget);
});
document.getElementById('save-cal-btn').addEventListener('click', () => {
    const x = document.getElementById('cal-offset-x').value;
    const y = document.getElementById('cal-offset-y').value;
    savePrintCalibration(x, y);
    syncSettingsSummaries();
    closeAllSheets();
    showToast('Printer calibration saved');
});
document.getElementById('reset-cal-btn').addEventListener('click', () => {
    savePrintCalibration(0, 0);
    document.getElementById('cal-offset-x').value = 0;
    document.getElementById('cal-offset-y').value = 0;
    syncSettingsSummaries();
    showToast('Calibration reset to 0, 0');
});

// ---------- Studio Choice Controls (Full Morph Transitions) ----------
document.querySelectorAll('#stamp-chip-group .choice-chip').forEach(btn => {
    btn.addEventListener('click', () => runMorph(() => { selectedStamp = btn.dataset.stamp; syncVisualChoiceControls(); updatePreview(); }));
});
document.querySelectorAll('#courier-chip-group .choice-chip').forEach(btn => {
    btn.addEventListener('click', () => runMorph(() => { selectedCourier = btn.dataset.courier; syncVisualChoiceControls(); updatePreview(); }));
});
document.querySelectorAll('#size-card-group .size-card').forEach(btn => {
    btn.addEventListener('click', () => runMorph(() => { selectedSizeKey = btn.dataset.size; syncVisualChoiceControls(); updatePreview(); }));
});
document.querySelectorAll('#font-seg-group .mini-seg-btn').forEach(btn => {
    btn.addEventListener('click', () => runMorph(() => { selectedFontKey = btn.dataset.font; syncVisualChoiceControls(); updatePreview(); }));
});
document.querySelectorAll('#design-seg-group .mini-seg-btn').forEach(btn => {
    btn.addEventListener('click', () => runMorph(() => {
        selectedDesign = btn.dataset.design;
        localStorage.setItem('courier_print_design', selectedDesign);
        syncVisualChoiceControls();
        updatePreview();
    }));
});
document.querySelectorAll('#font-family-seg-group .mini-seg-btn').forEach(btn => {
    btn.addEventListener('click', () => runMorph(() => {
        selectedFontFamily = btn.dataset.family;
        localStorage.setItem('courier_print_font_family', selectedFontFamily);
        syncVisualChoiceControls();
        updatePreview();
    }));
});
document.querySelectorAll('#copies-seg-group .mini-seg-btn').forEach(btn => {
    btn.addEventListener('click', () => runMorph(() => {
        selectedCopies = Math.max(1, Number(btn.dataset.copies) || 1);
        syncVisualChoiceControls();
    }));
});

// ---------- Drag-to-Position & D-Pad ----------
let isDragging = false, dragOffX = 0, dragOffY = 0;
previewRecipient.addEventListener('pointerdown', (e) => {
    if (!recipientInput.value.trim()) return;
    isDragging = true;
    previewRecipient.classList.add('dragging');
    previewRecipient.setPointerCapture(e.pointerId);
    const rect = previewRecipient.getBoundingClientRect();
    dragOffX = e.clientX - rect.left;
    dragOffY = e.clientY - rect.top;
    e.preventDefault();
});
previewRecipient.addEventListener('pointermove', (e) => {
    if (!isDragging) return;
    const box = previewBox.getBoundingClientRect();
    currentPosX = Math.max(2, Math.min(88, Math.round(((e.clientX - dragOffX - box.left) / box.width) * 100)));
    currentPosY = Math.max(5, Math.min(82, Math.round(((e.clientY - dragOffY - box.top) / box.height) * 100)));
    updatePreview();
});
const endDrag = () => { isDragging = false; previewRecipient.classList.remove('dragging'); persistPosition(); };
previewRecipient.addEventListener('pointerup', endDrag);
previewRecipient.addEventListener('pointercancel', endDrag);

document.getElementById('nudge-left').addEventListener('click', () => { currentPosX = Math.max(2, currentPosX - 1); persistPosition(); updatePreview(); });
document.getElementById('nudge-right').addEventListener('click', () => { currentPosX = Math.min(88, currentPosX + 1); persistPosition(); updatePreview(); });
document.getElementById('nudge-up').addEventListener('click', () => { currentPosY = Math.max(5, currentPosY - 1); persistPosition(); updatePreview(); });
document.getElementById('nudge-down').addEventListener('click', () => { currentPosY = Math.min(82, currentPosY + 1); persistPosition(); updatePreview(); });
document.getElementById('nudge-reset').addEventListener('click', () => {
    currentPosX = 55; currentPosY = 23; persistPosition(); updatePreview(); showToast('Position reset (55, 23)');
});

[docRefInput, customStampInput, awbInput, customWidth, customHeight].forEach(el => el.addEventListener('input', updatePreview));
[enableSafeMargin, enableQr, enableReturnCb, enableGrid].forEach(el => el.addEventListener('change', updatePreview));
window.addEventListener('resize', updatePreview);

// ---------- Clear & Quick Save Party ----------
document.getElementById('clear-btn').addEventListener('click', () => runMorph(() => {
    recipientInput.value = '';
    recipientPhoneInput.value = '';
    const attnEl = document.getElementById('kind-attn-input');
    if (attnEl) attnEl.value = '';
    syncSelectedPartyUi(null);
    docRefInput.value = '';
    awbInput.value = '';
    if (!smartClearCb.checked) {
        currentPosX = 55; currentPosY = 23; selectedSizeKey = 'dl';
        selectedStamp = ''; customStampInput.value = '';
        selectedCourier = ''; selectedFontKey = 'M';
        selectedDesign = 'classic';
        localStorage.setItem('courier_print_design', 'classic');
        syncVisualChoiceControls();
    }
    updatePreview();
}));

document.getElementById('quick-save-client-btn').addEventListener('click', async (e) => {
    const raw = recipientInput.value.trim();
    if (!raw) { showToast('Enter an address first'); return; }
    const defaultName = raw.split('\n').map(l => l.trim()).filter(Boolean)[0].replace(/,$/, '');
    const name = (typeof solloPrompt === 'function') ? await solloPrompt({ title: 'Save Party', message: 'Enter a name to save this recipient:', placeholder: 'Party name', defaultValue: defaultName, confirmText: 'Save', originEl: e.currentTarget }) : prompt('Save party as:', defaultName);
    if (!name || !name.trim()) return;
    const cleanName = name.trim();
    const existing = clients.find(c => c.name.toLowerCase() === cleanName.toLowerCase());
    if (existing) {
        existing.address = raw;
        if (recipientPhoneInput.value.trim()) existing.phone = recipientPhoneInput.value.trim();
        showToast('Party updated');
    } else {
        clients.push({ id: Date.now(), name: cleanName, phone: recipientPhoneInput.value.trim(), address: raw });
        showToast('Saved to Parties');
    }
    persistClients();
    renderClientList();
    renderQuickParties();
});

// ---------- SOLLO ERP Floating Party Search Picker ----------
function renderPartyPickerList(query = '') {
    if (partyPickerCountPill) partyPickerCountPill.textContent = String(clients.length);
    if (!partyPickerList) return;
    const q = String(query || '').trim().toLowerCase();
    if (partyPickerClearBtn) partyPickerClearBtn.classList.toggle('hidden', !q);

    const filtered = clients.filter(c =>
        (c.name || '').toLowerCase().includes(q) ||
        (c.address || '').toLowerCase().includes(q) ||
        (c.phone || '').includes(q)
    );
    partyPickerList.innerHTML = '';

    if (filtered.length === 0) {
        partyPickerList.innerHTML = '<div style="padding:32px 16px;text-align:center;color:var(--muted);font-size:13px;">No matching parties found.</div>';
        return;
    }

    const NL = String.fromCharCode(10);
    const makeRow = (client) => {
        const fallbackSub = (client.address || '').split(NL).slice(1).join(', ').trim() || '';
        const subText = client.phone ? client.phone : fallbackSub;
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'party-pick-row';
        btn.innerHTML = `<span class="party-pick-avatar"><span class="material-symbols-rounded">person</span></span><span class="party-pick-meta"><div class="party-pick-name">${escapeHtml(client.name)}</div>${subText ? `<div class="party-pick-sub">${escapeHtml(subText)}</div>` : ''}</span>`;
        btn.addEventListener('click', () => {
            hapticTap(10);
            recipientInput.value = client.address || '';
            recipientPhoneInput.value = client.phone || '';
            recordRecentPartyId(client.id);
            syncSelectedPartyUi(client);
            closeAllSheets();
            updatePreview();
            showToast('Selected: ' + client.name);
        });
        return btn;
    };

    const sortedAlpha = [...filtered].sort((a, b) => (a.name || '').localeCompare(b.name || '', undefined, { sensitivity: 'base' }));

    if (!q) {
        let recentIds = [];
        try { recentIds = JSON.parse(localStorage.getItem('courier_recent_party_ids') || '[]'); } catch (e) {}
        const recentClients = recentIds.map(id => clients.find(c => String(c.id) === String(id))).filter(Boolean);
        if (recentClients.length > 0) {
            const secR = document.createElement('div');
            secR.className = 'party-pick-section';
            secR.textContent = 'RECENT';
            partyPickerList.appendChild(secR);
            recentClients.forEach(c => partyPickerList.appendChild(makeRow(c)));
        }
        const secA = document.createElement('div');
        secA.className = 'party-pick-section';
        secA.textContent = `ALL PARTIES A–Z (${sortedAlpha.length})`;
        partyPickerList.appendChild(secA);
    }

    sortedAlpha.forEach(c => partyPickerList.appendChild(makeRow(c)));
}

if (openPartyPickerBtn) {
    openPartyPickerBtn.addEventListener('click', (e) => {
        if (partyPickerSearch) partyPickerSearch.value = '';
        renderPartyPickerList('');
        openSheet('sheet-party-picker', e.currentTarget);
    });
}
if (partyPickerSearch) {
    partyPickerSearch.addEventListener('input', (e) => renderPartyPickerList(e.target.value));
}
if (partyPickerClearBtn) {
    partyPickerClearBtn.addEventListener('click', () => {
        hapticTap(6);
        partyPickerSearch.value = '';
        renderPartyPickerList('');
        partyPickerSearch.focus();
    });
}
const partySheetAddBtn = document.getElementById('party-sheet-add-btn');
if (partySheetAddBtn) {
    partySheetAddBtn.addEventListener('click', (e) => {
        openClientSheet(null, e.currentTarget);
    });
}
const quickEditPartyBtn = document.getElementById('quick-edit-party-btn');
if (quickEditPartyBtn) {
    quickEditPartyBtn.addEventListener('click', (e) => {
        const client = clients.find(c => String(c.id) === String(activeSelectedClientId));
        if (!client) return;
        openClientSheet(client, e.currentTarget);
    });
}

recipientInput.addEventListener('input', (e) => {
    const val = e.target.value.trim();
    if (val.length < 2 || val.includes(String.fromCharCode(10))) {
        inlineAutocomplete.classList.add('hidden');
        updatePreview();
        return;
    }
    const filtered = clients.filter(c => c.name.toLowerCase().includes(val.toLowerCase()));
    if (filtered.length > 0) {
        inlineAutocomplete.innerHTML = '';
        filtered.slice(0, 8).forEach(client => {
            const div = document.createElement('div');
            div.className = 'autocomplete-item';
            div.textContent = client.name;
            div.addEventListener('click', () => {
                recipientInput.value = client.address;
                recipientPhoneInput.value = client.phone || '';
                inlineAutocomplete.classList.add('hidden');
                updatePreview();
            });
            inlineAutocomplete.appendChild(div);
        });
        inlineAutocomplete.classList.remove('hidden');
    } else {
        inlineAutocomplete.classList.add('hidden');
    }
    updatePreview();
});

document.addEventListener('click', (e) => {
    if (!e.target.closest('#recipient-address') && !e.target.closest('#inline-autocomplete')) inlineAutocomplete.classList.add('hidden');
});

// ---------- Presets ----------
function solloPrompt(opts) {
    return new Promise((resolve) => {
        const cfg = opts || {};
        const backdrop = document.getElementById('sollo-confirm-backdrop');
        const modal = document.getElementById('sollo-confirm-modal');
        const iconWrap = document.getElementById('sollo-confirm-icon-wrap');
        const iconEl = document.getElementById('sollo-confirm-icon');
        const titleEl = document.getElementById('sollo-confirm-title');
        const msgEl = document.getElementById('sollo-confirm-msg');
        const cancelBtn = document.getElementById('sollo-confirm-cancel');
        const okBtn = document.getElementById('sollo-confirm-ok');
        const swipeWrap = document.getElementById('sollo-swipe-wrap');
        const actionsEl = document.getElementById('sollo-confirm-actions');
        if (!backdrop || !modal || !okBtn || !cancelBtn) {
            resolve(window.prompt(cfg.title || 'Enter value:', cfg.defaultValue || ''));
            return;
        }
        let inputEl = document.getElementById('sollo-prompt-input');
        if (!inputEl) {
            inputEl = document.createElement('input');
            inputEl.id = 'sollo-prompt-input';
            inputEl.type = 'text';
            inputEl.className = 'field-input';
            inputEl.style.marginBottom = '16px';
            msgEl.insertAdjacentElement('afterend', inputEl);
        }
        inputEl.style.display = 'block';
        inputEl.value = cfg.defaultValue || '';
        inputEl.placeholder = cfg.placeholder || '';
        if (iconWrap) iconWrap.className = 'sollo-confirm-icon-wrap primary';
        if (iconEl) iconEl.textContent = cfg.icon || 'bookmark_add';
        if (titleEl) titleEl.textContent = cfg.title || 'Save Preset';
        if (msgEl) msgEl.textContent = cfg.message || '';
        if (swipeWrap) swipeWrap.classList.add('hidden');
        if (actionsEl) actionsEl.classList.remove('hidden');
        okBtn.textContent = cfg.confirmText || 'Save';
        okBtn.className = 'sollo-confirm-btn primary';
        const originEl = SolloFX.getRecentOrigin(cfg.originEl || null);
        backdrop.classList.remove('hidden');
        backdrop.setAttribute('aria-hidden', 'false');
        solloFlipOpen(modal, originEl, { startScale: 0.45, duration: 280 });
        const finish = (val) => {
            okBtn.removeEventListener('click', onOk);
            cancelBtn.removeEventListener('click', onCancel);
            backdrop.removeEventListener('click', onBackdrop);
            inputEl.removeEventListener('keydown', onKey);
            inputEl.blur();
            solloFlipClose(modal, originEl, () => {
                inputEl.style.display = 'none';
                backdrop.classList.add('hidden');
                backdrop.setAttribute('aria-hidden', 'true');
                resolve(val);
            }, { endScale: 0.45, duration: 200 });
        };
        const onOk = () => {
            const v = inputEl.value.trim();
            if (!v) { solloShake(modal); return; }
            finish(v);
        };
        const onCancel = () => finish(null);
        const onBackdrop = (e) => { if (e.target === backdrop) finish(null); };
        const onKey = (e) => { if (e.key === 'Enter') { e.preventDefault(); onOk(); } };
        okBtn.addEventListener('click', onOk);
        cancelBtn.addEventListener('click', onCancel);
        backdrop.addEventListener('click', onBackdrop);
        inputEl.addEventListener('keydown', onKey);
    });
}
document.getElementById('save-preset-btn').addEventListener('click', async (e) => {
    const name = await solloPrompt({
        title: 'Save Layout Preset',
        message: 'Name this envelope size, position & stamp setup:',
        placeholder: 'e.g. DL Invoice, A5 Challan',
        confirmText: 'Save Preset',
        icon: 'bookmark_add',
        originEl: e.currentTarget
    });
    if (!name || !name.trim()) return;
    presets.push({
        id: 'preset_' + Date.now(),
        name: name.trim(),
        size: selectedSizeKey,
        customW: customWidth.value,
        customH: customHeight.value,
        posX: currentPosX,
        posY: currentPosY,
        fontSize: selectedFontKey,
        design: selectedDesign,
        fontFamily: selectedFontFamily,
        stamp: selectedStamp,
        customStamp: customStampInput.value,
        enableQr: enableQr.checked,
        enableReturnCb: enableReturnCb.checked
    });
    persistPresets();
    renderPresets();
    showSuccessOverlay('Preset Saved');
});
document.getElementById('open-presets-btn').addEventListener('click', () => {
    renderPresets();
    openSheet('sheet-presets');
});

// ---------- Sender Firms ----------
document.getElementById('add-firm-btn').addEventListener('click', () => openFirmEditor(null));
document.getElementById('logo-upload').addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
        pendingFirmLogo = ev.target.result;
        document.getElementById('logo-status-text').textContent = 'Logo ready (save firm to apply)';
        document.getElementById('remove-logo-btn').classList.remove('hidden');
    };
    reader.readAsDataURL(file);
    e.target.value = '';
});
document.getElementById('remove-logo-btn').addEventListener('click', () => {
    pendingFirmLogo = '';
    document.getElementById('logo-status-text').textContent = 'Tap to upload company logo';
    document.getElementById('remove-logo-btn').classList.add('hidden');
});
document.getElementById('save-sender-btn').addEventListener('click', () => {
    const text = document.getElementById('return-address').value.trim();
    if (!text) { showToast('Enter company address'); return; }
    const id = document.getElementById('edit-firm-id').value;
    if (id) {
        const target = firms.find(f => f.id === id);
        if (target) { target.text = text; target.logo = pendingFirmLogo; }
    } else {
        const created = { id: 'firm_' + Date.now(), text, logo: pendingFirmLogo };
        firms.push(created);
        activeFirmId = created.id;
    }
    persistFirms();
    syncHeaderFirm();
    renderFirmList();
    updatePreview();
    closeAllSheets();
    showSuccessOverlay('Firm Saved');
});
document.getElementById('delete-firm-btn').addEventListener('click', async (e) => {
    const id = document.getElementById('edit-firm-id').value;
    if (firms.length <= 1) return;
    const ok = await solloConfirm({
        title: 'Delete Sender Firm?',
        message: 'This firm profile and its saved logo will be removed.',
        confirmText: 'Delete',
        danger: true,
        icon: 'delete',
        originEl: e.currentTarget
    });
    if (!ok) return;
    firms = firms.filter(f => f.id !== id);
    if (activeFirmId === id) activeFirmId = firms[0].id;
    persistFirms();
    syncHeaderFirm();
    renderFirmList();
    updatePreview();
    closeAllSheets();
    showDeletedOverlay('Firm Deleted');
});

// ---------- Parties CRUD, Batch & Excel ----------
document.getElementById('open-add-client-fab').addEventListener('click', (e) => openClientSheet(null, e.currentTarget));
document.getElementById('save-client-btn').addEventListener('click', async (e) => {
    const name = document.getElementById('new-client-name').value.trim();
    const phone = document.getElementById('new-client-phone').value.trim();
    const address = document.getElementById('new-client-address').value.trim();
    if (!name || !address) { solloShake(document.getElementById('sheet-client')); showToast('Enter Name and Address', 'danger'); return; }
    const id = document.getElementById('edit-client-id').value;
    if (id) {
        const idx = clients.findIndex(c => String(c.id) === String(id));
        if (idx > -1) { clients[idx].name = name; clients[idx].phone = phone; clients[idx].address = address; }
        showSuccessOverlay('Party Updated');
    } else {
        const normPhone = phone.replace(/\D/g, '').slice(-10);
        const dup = clients.find(c => c.name.trim().toLowerCase() === name.toLowerCase() || (normPhone.length === 10 && String(c.phone || '').replace(/\D/g, '').slice(-10) === normPhone));
        if (dup) {
            const updateExisting = await solloConfirm({
                title: 'Duplicate Party Found',
                message: '"' + dup.name + '" already exists. Update the existing party instead of creating a duplicate?',
                confirmText: 'Update Existing',
                danger: false,
                icon: 'person_check',
                originEl: e.currentTarget
            });
            if (updateExisting) {
                dup.name = name; dup.phone = phone; dup.address = address;
                showSuccessOverlay('Party Updated');
            } else {
                clients.push({ id: Date.now(), name, phone, address });
                showSuccessOverlay('Party Saved');
            }
        } else {
            clients.push({ id: Date.now(), name, phone, address });
            showSuccessOverlay('Party Saved');
        }
    }
    persistClients();
    renderClientList();
    renderQuickParties();
    if (activeSelectedClientId && String(id) === String(activeSelectedClientId)) {
        const updated = clients.find(c => String(c.id) === String(id));
        if (updated) {
            recipientInput.value = updated.address || '';
            recipientPhoneInput.value = updated.phone || '';
            syncSelectedPartyUi(updated);
            updatePreview();
        }
    }
    closeAllSheets();
});

document.getElementById('manage-client-search').addEventListener('input', renderClientList);

document.getElementById('toggle-batch-mode-btn').addEventListener('click', (e) => {
    const btn = e.currentTarget;
    runMorph(() => {
        batchMode = !batchMode;
        btn.classList.toggle('active-pill', batchMode);
        if (!batchMode) selectedBatchIds.clear();
        document.getElementById('batch-bar').classList.toggle('hidden', !batchMode);
        renderClientList();
    });
});

document.getElementById('batch-select-all-btn').addEventListener('click', () => runMorph(() => {
    if (selectedBatchIds.size === clients.length) selectedBatchIds.clear();
    else clients.forEach(c => selectedBatchIds.add(String(c.id)));
    renderClientList();
}));

async function unzipEntriesNative(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const view = new DataView(arrayBuffer);
    let eocd = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
        if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) return [];
    const total = view.getUint16(eocd + 10, true);
    let offset = view.getUint32(eocd + 16, true);
    const decoder = new TextDecoder('utf-8');
    const entries = [];
    for (let i = 0; i < total; i++) {
        if (view.getUint32(offset, true) !== 0x02014b50) break;
        const method = view.getUint16(offset + 10, true);
        const compSize = view.getUint32(offset + 20, true);
        const nameLen = view.getUint16(offset + 28, true);
        const extraLen = view.getUint16(offset + 30, true);
        const commentLen = view.getUint16(offset + 32, true);
        const localOff = view.getUint32(offset + 42, true);
        const name = decoder.decode(bytes.subarray(offset + 46, offset + 46 + nameLen));
        offset += 46 + nameLen + extraLen + commentLen;
        if (name.endsWith('/')) continue;
        entries.push({
            name,
            async getBuffer() {
                const lName = view.getUint16(localOff + 26, true);
                const lExtra = view.getUint16(localOff + 28, true);
                const start = localOff + 30 + lName + lExtra;
                const comp = bytes.subarray(start, start + compSize);
                if (method === 0) return comp.slice().buffer;
                if (method === 8 && typeof DecompressionStream !== 'undefined') {
                    const ds = new DecompressionStream('deflate-raw');
                    return await new Response(new Blob([comp]).stream().pipeThrough(ds)).arrayBuffer();
                }
                throw new Error('Unsupported ZIP compression');
            }
        });
    }
    return entries;
}

function xmlToDocxText(xml) {
    const NL = String.fromCharCode(10);
    return xml
        .replace(/<w:br[^>]*\/?>/gi, NL)
        .replace(/<\/w:p>/gi, NL)
        .replace(/<[^>]+>/g, '')
        .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
        .trim();
}

async function importSingleBuffer(filename, getArrayBuffer, getText, stats) {
    const clean = String(filename || '').replace(/\\/g, '/');
    const base = clean.split('/').pop() || '';
    if (!base || clean.includes('__MACOSX/') || base.startsWith('~$') || base.startsWith('.')) return;

    const lower = base.toLowerCase();
    if (lower.endsWith('.xlsx') || lower.endsWith('.xls') || lower.endsWith('.csv')) {
        if (typeof XLSX === 'undefined') { stats.skipped++; return; }
        const wb = XLSX.read(await getArrayBuffer(), { type: 'array' });
        stats.added += processSpreadsheetRows(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' }));
        return;
    }
    if (lower.endsWith('.docx')) {
        const buf = await getArrayBuffer();
        let text = '';
        if (typeof mammoth !== 'undefined') {
            try {
                const res = await mammoth.extractRawText({ arrayBuffer: buf });
                text = (res && res.value) ? res.value.trim() : '';
            } catch (e) {}
        }
        if (!text && typeof JSZip !== 'undefined') {
            try {
                const docZip = await JSZip.loadAsync(buf);
                const xmlFile = docZip.file('word/document.xml');
                if (xmlFile) text = xmlToDocxText(await xmlFile.async('string'));
            } catch (e) {}
        }
        if (!text) {
            try {
                const inner = await unzipEntriesNative(buf);
                const xmlEntry = inner.find(e => e.name === 'word/document.xml');
                if (xmlEntry) text = xmlToDocxText(new TextDecoder('utf-8').decode(await xmlEntry.getBuffer()));
            } catch (e) {}
        }
        const status = processExtractedText(text, base);
        if (status === 'added') stats.added++;
        else if (status === 'duplicate') stats.duplicates++;
        else stats.skipped++;
        return;
    }
    if (lower.endsWith('.txt')) {
        const status = processExtractedText(await getText(), base);
        if (status === 'added') stats.added++;
        else if (status === 'duplicate') stats.duplicates++;
        else stats.skipped++;
        return;
    }
    if (lower.endsWith('.doc')) stats.oldDoc++;
    else stats.skipped++;
}

async function handleBulkImportFiles(fileList) {
    const files = Array.from(fileList || []);
    if (files.length === 0) return;
    const stats = { added: 0, duplicates: 0, skipped: 0, oldDoc: 0 };
    showToast(`Scanning ${files.length} item(s)…`);

    for (let i = 0; i < files.length; i++) {
        const file = files[i];
        const lower = file.name.toLowerCase();
        try {
            if (lower.endsWith('.zip')) {
                const buf = await file.arrayBuffer();
                if (typeof JSZip !== 'undefined') {
                    const zip = await JSZip.loadAsync(buf);
                    const entries = Object.values(zip.files).filter(f => !f.dir);
                    for (let j = 0; j < entries.length; j++) {
                        await importSingleBuffer(entries[j].name, () => entries[j].async('arraybuffer'), () => entries[j].async('string'), stats);
                    }
                } else {
                    const entries = await unzipEntriesNative(buf);
                    for (let j = 0; j < entries.length; j++) {
                        await importSingleBuffer(
                            entries[j].name,
                            () => entries[j].getBuffer(),
                            async () => new TextDecoder('utf-8').decode(await entries[j].getBuffer()),
                            stats
                        );
                    }
                }
            } else {
                await importSingleBuffer(file.webkitRelativePath || file.name, () => file.arrayBuffer(), () => file.text(), stats);
            }
        } catch (err) {
            console.error(err);
            stats.skipped++;
        }
    }

    persistClients();
    renderClientList();
    renderQuickParties();
    if (partyPickerCountPill) partyPickerCountPill.textContent = String(clients.length);

    const parts = [`Imported ${stats.added}`];
    if (stats.duplicates) parts.push(`${stats.duplicates} duplicate(s)`);
    if (stats.oldDoc) parts.push(`${stats.oldDoc} old .doc (save as .docx)`);
    if (stats.skipped) parts.push(`${stats.skipped} skipped`);
    showToast(parts.join(' • '));
}

document.getElementById('bulk-doc-upload').addEventListener('change', async (e) => {
    await handleBulkImportFiles(e.target.files);
    e.target.value = '';
});
document.getElementById('bulk-folder-upload').addEventListener('change', async (e) => {
    await handleBulkImportFiles(e.target.files);
    e.target.value = '';
});

document.getElementById('export-clients-xlsx-btn').addEventListener('click', () => {
    if (clients.length === 0) { showToast('No parties to export'); return; }
    if (typeof XLSX === 'undefined') { showToast('Excel library unavailable offline'); return; }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(clients.map(c => ({ Name: c.name, Phone: c.phone || '', Address: c.address }))), 'Parties');
    XLSX.writeFile(wb, `CoverPrinter_Parties_${getTodayIso()}.xlsx`);
    showToast('Exported Parties Excel');
});

document.getElementById('download-sample-xlsx-btn').addEventListener('click', () => {
    if (typeof XLSX === 'undefined') { showToast('Excel library unavailable offline'); return; }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet([
        { Name: 'ASHOK TEXTILES', Phone: '9876543210', Address: '45 Bazaar Street, Erode, TN 638001' },
        { Name: 'SRI MURUGAN TRADERS', Phone: '9842211223', Address: '12 Main Road, Salem, TN 636001' }
    ]), 'Template');
    XLSX.writeFile(wb, 'CoverPrinter_Import_Template.xlsx');
    showToast('Template downloaded');
});

// ---------- History (Ledger) Filters & Export ----------
document.querySelectorAll('[data-date-preset]').forEach(btn => {
    btn.addEventListener('click', () => {
        document.querySelectorAll('[data-date-preset]').forEach(b => b.classList.remove('active-pill'));
        btn.classList.add('active-pill');
        const mode = btn.dataset.datePreset;
        const fromEl = document.getElementById('ledger-from-date');
        const toEl = document.getElementById('ledger-to-date');
        if (mode === 'all') { fromEl.value = ''; toEl.value = ''; }
        else if (mode === 'today') { fromEl.value = getTodayIso(); toEl.value = getTodayIso(); }
        else if (mode === 'week') { fromEl.value = getDaysAgoIso(7); toEl.value = getTodayIso(); }
        else if (mode === 'month') { fromEl.value = getDaysAgoIso(30); toEl.value = getTodayIso(); }
        renderLedger();
    });
});
document.getElementById('toggle-custom-date-btn').addEventListener('click', () => {
    document.getElementById('custom-date-row').classList.toggle('hidden');
});
['ledger-search-input', 'ledger-from-date', 'ledger-to-date'].forEach(id => {
    document.getElementById(id).addEventListener('input', renderLedger);
});
document.getElementById('clear-ledger-btn').addEventListener('click', async (e) => {
    const ok = await solloConfirm({
        title: 'Clear Dispatch History?',
        message: 'All recorded envelope dispatch logs will be permanently cleared.',
        confirmText: 'Clear All',
        danger: true,
        icon: 'delete_sweep',
        swipe: true,
        swipeLabel: 'Slide to clear all history',
        originEl: e.currentTarget
    });
    if (!ok) return;
    ledger = [];
    persistLedger();
    renderLedger();
    showDeletedOverlay('History Cleared');
});
document.getElementById('export-ledger-xlsx-btn').addEventListener('click', () => {
    const rows = getFilteredLedger();
    if (rows.length === 0) { showToast('Nothing to export'); return; }
    if (typeof XLSX === 'undefined') { showToast('Excel library unavailable offline'); return; }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows.map(e => ({
        Date: e.date, Recipient: e.name, Reference: e.ref, Courier: e.courier || '', AWB: e.awb || '', Stamp: e.stamp || '', Phone: e.phone || ''
    }))), 'Dispatch_History');
    XLSX.writeFile(wb, `Dispatch_History_${getTodayIso()}.xlsx`);
    showToast('Exported History Excel');
});
document.getElementById('export-ledger-btn').addEventListener('click', () => {
    const rows = getFilteredLedger();
    if (rows.length === 0) { showToast('Nothing to export'); return; }
    let csv = 'Date,Recipient,Reference,Courier,AWB\n';
    rows.forEach(e => {
        const esc = v => '"' + String(v || '').replace(/"/g, '""') + '"';
        csv += [esc(e.date), esc(e.name), esc(e.ref), esc(e.courier), esc(e.awb)].join(',') + '\n';
    });
    forceDownload(new Blob([csv], { type: 'text/csv;charset=utf-8;' }), `dispatch_history_${getTodayIso()}.csv`);
});

// ---------- Backup & Cloud Events ----------
document.getElementById('export-backup-btn').addEventListener('click', () => {
    forceDownload(new Blob([JSON.stringify(buildFullBackupPayload())], { type: 'application/json' }), 'cover_printer_backup_' + getTodayIso() + '.json');
    localStorage.setItem('courier_last_backup_ts', String(Date.now()));
    if (typeof syncBackupFreshnessPill === 'function') syncBackupFreshnessPill();
    showToast('Local JSON backup saved', 'success');
});
document.getElementById('import-backup-file').addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
        try {
            applyBackupPayload(JSON.parse(ev.target.result));
            showToast('Backup restored');
            closeAllSheets();
        } catch (err) {
            showToast('Invalid backup file');
            console.error(err);
        }
        e.target.value = '';
    };
    reader.readAsText(file);
});

const gdriveInput = document.getElementById('gdrive-client-id');
gdriveInput.value = localStorage.getItem('courier_gdrive_client_id') || '';
gdriveInput.addEventListener('input', () => localStorage.setItem('courier_gdrive_client_id', gdriveInput.value.trim()));
document.getElementById('gdrive-backup-btn').addEventListener('click', backupToGoogleDrive);
document.getElementById('gdrive-restore-btn').addEventListener('click', restoreFromGoogleDrive);

// ---------- PDF ENGINE (3 Templates + 1:1 Preview Parity) ----------
function drawEnvelopeLayout(doc, selectedSize, toAddressText, docRef, docStampVal, courierVal, awbVal) {
    const W = selectedSize.width;
    const H = selectedSize.height;
    const design = selectedDesign || 'classic';
    const fontName = selectedFontFamily === 'serif' ? 'times' : 'helvetica';
    const cal = getPrintCalibration();
    const ox = cal.x;
    const oy = cal.y;
    const marginX = Math.max(9, Math.round(W * 0.045));

    // Optional 1 cm Calibration Grid
    if (enableGrid.checked) {
        doc.setDrawColor(215, 220, 228); doc.setLineWidth(0.1);
        for (let i = 0; i <= W; i += 10) doc.line(i, 0, i, H);
        for (let i = 0; i <= H; i += 10) doc.line(0, i, W, i);
    }

    // 1. Structural Frame / Top Accent Bar
    if (design === 'classic') {
        doc.setFillColor(15, 23, 42);
        doc.rect(ox, oy, W, 3.2, 'F');
    } else if (design === 'box') {
        doc.setDrawColor(15, 23, 42);
        doc.setLineWidth(0.45);
        doc.roundedRect(5 + ox, 4.5 + oy, W - 10, H - 9, 2, 2, 'S');
    }

    // 2. Document Stamp Badge (Top Center)
    if (docStampVal) {
        doc.setFont(fontName, 'bold'); doc.setFontSize(9.5);
        const badgeW = doc.getTextWidth(docStampVal) + 9;
        const badgeH = 6.2;
        const badgeX = (W - badgeW) / 2 + ox;
        const badgeY = (design === 'classic' ? 7.5 : 8) + oy;
        doc.setFillColor(255, 255, 255);
        if (design === 'minimal') {
            doc.setDrawColor(100, 116, 139); doc.setTextColor(51, 65, 85);
        } else {
            doc.setDrawColor(15, 23, 42); doc.setTextColor(15, 23, 42);
        }
        doc.setLineWidth(0.35);
        doc.roundedRect(badgeX, badgeY, badgeW, badgeH, 1, 1, 'FD');
        doc.text(docStampVal, W / 2 + ox, badgeY + 4.3, { align: 'center' });
    }

    // 3. Optional QR Code Frame (Top Right)
    const qrPayload = awbVal || docRef;
    let qrReservedW = 0;
    if (enableQr.checked && qrPayload) {
        const qrUrl = buildQrDataUrl(qrPayload);
        if (qrUrl) {
            const qrSize = Math.min(20, H * 0.19);
            const qx = W - marginX - qrSize - 1.5 + ox;
            const qy = (design === 'classic' ? 7.5 : 8.5) + oy;
            qrReservedW = qrSize + 5;
            doc.setDrawColor(203, 213, 225); doc.setLineWidth(0.25); doc.setFillColor(255, 255, 255);
            doc.roundedRect(qx - 1.5, qy - 1.5, qrSize + 3, qrSize + 6, 1, 1, 'FD');
            doc.addImage(qrUrl, 'GIF', qx, qy, qrSize, qrSize);
            doc.setFont(fontName, 'bold'); doc.setFontSize(5.5); doc.setTextColor(71, 85, 105);
            doc.text(awbVal ? 'TRACK AWB' : 'SCAN REF', qx + qrSize / 2, qy + qrSize + 3.2, { align: 'center' });
        }
    }

    // 4. Structured Recipient TO Block (exact 1:1 parity + shift-up-first auto-fit)
    const footerLineY = H - (design === 'box' ? 23 : 21.5) + oy;
    const pdfFsMap = { S: 10.5, M: 13.5, L: 16.5 };
    const startX = Math.max(marginX, (W * currentPosX) / 100) + ox;
    let startY = Math.max(18, (H * currentPosY) / 100) + oy;
    const maxAddrW = Math.max(40, W - (startX - ox) - marginX - qrReservedW);

    if (toAddressText && toAddressText.trim() !== '') {
        const upperAddr = toAddressText.trim().toUpperCase();
        const maxBottomY = footerLineY - 4;
        let addrFs = pdfFsMap[selectedFontKey];
        doc.setFont(fontName, 'bold');
        doc.setFontSize(addrFs);
        let wrappedLines = doc.splitTextToSize(upperAddr, maxAddrW);
        let blockH = wrappedLines.length * (addrFs * 0.3528 * 1.35);

        // Shift up first into open space below stamp
        if (startY + 6.5 + blockH > maxBottomY) {
            startY = Math.max(17 + oy, maxBottomY - 6.5 - blockH);
        }
        // Only shrink font gently if still overflowing
        while (startY + 6.5 + blockH > maxBottomY && addrFs > 8.5) {
            addrFs -= 0.8;
            doc.setFontSize(addrFs);
            wrappedLines = doc.splitTextToSize(upperAddr, maxAddrW);
            blockH = wrappedLines.length * (addrFs * 0.3528 * 1.35);
        }

        doc.setFont(fontName, 'bold'); doc.setFontSize(7.5);
        doc.setTextColor(design === 'minimal' ? 71 : 15, design === 'minimal' ? 85 : 23, design === 'minimal' ? 105 : 42);
        doc.text('TO', startX, startY);
        doc.setDrawColor(design === 'minimal' ? 148 : 11, design === 'minimal' ? 163 : 87, design === 'minimal' ? 184 : 208);
        doc.setLineWidth(0.5); doc.line(startX, startY + 1.2, startX + 10, startY + 1.2);
        doc.setFont(fontName, 'bold'); doc.setFontSize(addrFs); doc.setTextColor(0, 0, 0);
        doc.text(wrappedLines, startX, startY + 6.5, { lineHeightFactor: 1.35 });
    }

    // 5. Spacious Corporate Letterhead Footer Band

    // 5a. Return Reason Checkboxes (Above Footer Line, Left)
    if (enableReturnCb.checked) {
        const cbY = footerLineY - 4.8;
        doc.setFont(fontName, 'normal'); doc.setFontSize(6.5);
        doc.setTextColor(71, 85, 105); doc.setDrawColor(100, 116, 139); doc.setLineWidth(0.2);
        let cx = marginX + ox;
        doc.text('If undelivered:', cx, cbY + 2.3);
        cx += 16.5;
        ['Shifted', 'Locked', 'Wrong Addr', 'Refused'].forEach(reason => {
            doc.rect(cx, cbY, 2.6, 2.6);
            doc.text(reason, cx + 3.4, cbY + 2.2);
            cx += doc.getTextWidth(reason) + 6.8;
        });
    }

    // 5b. Ref / Courier / AWB Pill (Above Footer Line, Right)
    const refParts = [];
    if (docRef) refParts.push('REF: ' + docRef.toUpperCase());
    if (courierVal) refParts.push(courierVal.toUpperCase());
    if (awbVal) refParts.push('AWB: ' + awbVal.toUpperCase());
    if (refParts.length > 0) {
        const refLine = refParts.join('  •  ');
        doc.setFont(fontName, 'bold'); doc.setFontSize(7.5);
        const rw = doc.getTextWidth(refLine) + 5;
        const rx = W - marginX - rw + ox;
        const ry = footerLineY - 6.8;
        doc.setFillColor(241, 245, 249); doc.setDrawColor(203, 213, 225); doc.setLineWidth(0.2);
        doc.roundedRect(rx, ry, rw, 5.2, 0.8, 0.8, 'FD');
        doc.setTextColor(15, 23, 42);
        doc.text(refLine, W - marginX - 2.5 + ox, ry + 3.6, { align: 'right' });
    }

    // 5c. Footer Divider Rule
    doc.setDrawColor(design === 'box' ? 148 : 203, design === 'box' ? 163 : 213, design === 'box' ? 184 : 225);
    doc.setLineWidth(0.28);
    doc.line(marginX + ox, footerLineY, W - marginX + ox, footerLineY);

    // 5d. Sender Logo + Vertical Hairline Divider + 3-Tier Corporate Address
    const activeFirm = getActiveFirm();
    let textStartX = marginX + ox;
    if (activeFirm.logo) {
        const fmt = activeFirm.logo.startsWith('data:image/png') ? 'PNG' : 'JPEG';
        const imgW = previewLogo.naturalWidth || 10, imgH = previewLogo.naturalHeight || 10;
        const ratio = imgW / imgH;
        const maxH = 11.5, maxW = 26;
        let targetH = maxH, targetW = targetH * ratio;
        if (targetW > maxW) { targetW = maxW; targetH = targetW / ratio; }
        const logoY = footerLineY + 2.8 + (maxH - targetH) / 2;
        doc.addImage(activeFirm.logo, fmt, marginX + ox, logoY, targetW, targetH);

        // Clean vertical divider separating logo from letterhead text
        const divX = marginX + ox + targetW + 3.2;
        doc.setDrawColor(203, 213, 225);
        doc.setLineWidth(0.25);
        doc.line(divX, footerLineY + 3.2, divX, footerLineY + 14.2);
        textStartX = divX + 3.2;
    }

    const footer = parseFirmFooter(activeFirm.text);
    const maxFooterW = Math.max(40, W - (textStartX - ox) - marginX);
    if (footer.name) {
        let curY = footerLineY + 5.6;
        doc.setFont(fontName, 'bold');
        doc.setFontSize(9.5);
        doc.setTextColor(15, 23, 42);
        doc.text(footer.name.toUpperCase(), textStartX, curY);
        curY += 3.6;

        if (footer.addressLine) {
            doc.setFont(fontName, 'normal');
            doc.setFontSize(6.9);
            doc.setTextColor(71, 85, 105);
            const wrapped = doc.splitTextToSize(footer.addressLine, maxFooterW).slice(0, 2);
            doc.text(wrapped, textStartX, curY, { lineHeightFactor: 1.32 });
            curY += wrapped.length * 3.1 + 0.6;
        }

        if (footer.contactLine) {
            doc.setFont(fontName, 'bold');
            doc.setFontSize(6.8);
            doc.setTextColor(30, 41, 59);
            doc.text(footer.contactLine, textStartX, curY, { maxWidth: maxFooterW });
        }
    }
}

function shareOrDownloadPdf(doc, filename) {
    const pdfBlob = doc.output('blob');
    const file = new File([pdfBlob], filename, { type: 'application/pdf' });
    if (navigator.share) {
        navigator.share({ files: [file], title: 'Share Cover', text: 'Courier Cover PDF' })
            .then(() => showToast('Share menu opened'))
            .catch(() => { forceDownload(pdfBlob, filename); showToast('Saved to Downloads'); });
    } else {
        forceDownload(pdfBlob, filename);
        showToast('Saved to Downloads');
    }
}

function isLbp2900A4Mode(sz) {
    const el = document.getElementById('enable-lbp2900-mode');
    if (!el || !el.checked) return false;
    return (sz.height <= 210 && sz.width <= 297) || (sz.width <= 210 && sz.height <= 297);
}
function drawCoverOnPdfPage(doc, selectedSize, toAddressText, docRef, docStampVal, courierVal, awbVal) {
    if (!isLbp2900A4Mode(selectedSize)) {
        drawEnvelopeLayout(doc, selectedSize, toAddressText, docRef, docStampVal, courierVal, awbVal);
        return;
    }
    const k = doc.internal.scaleFactor;
    const W = selectedSize.width;
    const H = selectedSize.height;
    doc.internal.write('q');
    if (W > H && H <= 210 && W <= 297) {
        const e = (((210 + H) / 2) - 297) * k;
        const f = 297 * k;
        doc.internal.write('0 -1 1 0 ' + e.toFixed(4) + ' ' + f.toFixed(4) + ' cm');
    } else {
        const e = ((210 - W) / 2) * k;
        doc.internal.write('1 0 0 1 ' + e.toFixed(4) + ' 0 cm');
    }
    drawEnvelopeLayout(doc, selectedSize, toAddressText, docRef, docStampVal, courierVal, awbVal);
    doc.internal.write('Q');
}
function buildSingleCoverPdf() {
    const { jsPDF } = window.jspdf;
    const selectedSize = getCurrentSize();
    const useA4 = isLbp2900A4Mode(selectedSize);
    const pageFormat = useA4 ? [210, 297] : [selectedSize.width, selectedSize.height];
    const orientation = useA4 ? 'p' : (selectedSize.width >= selectedSize.height ? 'l' : 'p');
    const doc = new jsPDF({ orientation, unit: 'mm', format: pageFormat });
    const refText = docRefInput.value.trim();
    const stampVal = getActiveStampText();
    const awbVal = awbInput.value.trim();
    const copies = Math.max(1, selectedCopies || 1);
    const attnEl = document.getElementById('kind-attn-input');
    const printPhoneEl = document.getElementById('enable-print-phone');
    const finalPdfAddr = formatCoverAddress(recipientInput.value, printPhoneEl && printPhoneEl.checked ? recipientPhoneInput.value.trim() : '', attnEl ? attnEl.value.trim() : '');
    for (let c = 0; c < copies; c++) {
        if (c > 0) doc.addPage(pageFormat, orientation);
        drawCoverOnPdfPage(doc, selectedSize, finalPdfAddr, refText, stampVal, selectedCourier, awbVal);
    }
    if (recipientInput.value.trim()) {
        saveToLedger(recipientInput.value, refText, stampVal, selectedCourier, awbVal, recipientPhoneInput.value.trim());
    }
    return doc;
}

function buildCoverFilename() {
    const selectedSize = getCurrentSize();
    const firstLine = (recipientInput.value.trim().split(String.fromCharCode(10))[0] || 'Cover')
        .replace(/^m\/?s\.?\s+/i, '')
        .replace(/[^a-zA-Z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '')
        .slice(0, 28) || 'Cover';
    const suffix = isLbp2900A4Mode(selectedSize) ? '_LBP2900_A4' : '';
    return `${firstLine}_${selectedSizeKey.toUpperCase()}_${selectedSize.width}x${selectedSize.height}mm${suffix}.pdf`;
}

// ---------- SOLLO ERP Full-Screen Document Preview Modal ----------
let docPreviewZoom = 100;
const docPreviewModal = document.getElementById('doc-preview-modal');
const docPreviewPaper = document.getElementById('doc-preview-paper');
const docPreviewZoomStage = document.getElementById('doc-preview-zoom-stage');
const docPreviewDimBadge = document.getElementById('doc-preview-dim-badge');
const docPreviewSizeSelect = document.getElementById('doc-preview-size-select');
const docZoomResetBtn = document.getElementById('doc-zoom-reset-btn');

function applyDocPreviewZoom() {
    if (docPreviewZoomStage) docPreviewZoomStage.style.transform = `scale(${docPreviewZoom / 100})`;
    if (docZoomResetBtn) docZoomResetBtn.textContent = `${docPreviewZoom}%`;
}

function renderDocPreviewPaper() {
    if (!docPreviewPaper) return;
    updatePreview();
    const sz = getCurrentSize();
    const copies = Math.max(1, selectedCopies || 1);
    if (docPreviewSizeSelect) docPreviewSizeSelect.value = selectedSizeKey;
    if (docPreviewDimBadge) {
        docPreviewDimBadge.textContent = `${selectedSizeKey.toUpperCase()} • ${sz.width} × ${sz.height} mm • ${copies}× ${copies > 1 ? 'Copies' : 'Copy'}`;
    }
    const clone = previewBox.cloneNode(true);
    clone.removeAttribute('id');
    clone.querySelectorAll('[id]').forEach(el => el.removeAttribute('id'));
    clone.style.aspectRatio = `${sz.width} / ${sz.height}`;
    docPreviewPaper.innerHTML = '';
    docPreviewPaper.appendChild(clone);
    requestAnimationFrame(() => {
        const w = clone.clientWidth || 320;
        const fsMap = { S: 0.02, M: 0.026, L: 0.034 };
        clone.style.fontSize = `${w * fsMap[selectedFontKey]}px`;
    });
}

let docPreviewOriginEl = null;

function openDocPreview(originEl = null) {
    if (!recipientInput.value.trim() && !enableGrid.checked) {
        showToast('Select a party first', 'danger');
        if (openPartyPickerBtn) openPartyPickerBtn.click();
        return;
    }
    docPreviewZoom = 100;
    docPreviewOriginEl = SolloFX.getRecentOrigin(originEl || previewBox);
    pushOverlayHistory();
    docPreviewModal.classList.remove('hidden');
    docPreviewModal.setAttribute('aria-hidden', 'false');
    renderDocPreviewPaper();
    applyDocPreviewZoom();
    solloFlipOpen(docPreviewModal, docPreviewOriginEl, { startScale: 0.20, duration: 360 });
}

function closeDocPreview(fromPopState = false) {
    if (docPreviewModal.classList.contains('hidden') || docPreviewModal._solloClosing) return;
    const targetEl = (docPreviewOriginEl && document.body.contains(docPreviewOriginEl)) ? docPreviewOriginEl : previewBox;
    solloFlipClose(docPreviewModal, targetEl, () => {
        docPreviewModal.classList.add('hidden');
        docPreviewModal.setAttribute('aria-hidden', 'true');
        if (!fromPopState) clearOverlayHistoryIfNone();
    }, { endScale: 0.18, duration: 250 });
}

let lastPaperTap = 0;
let pinchStartDist = 0;
let pinchStartZoom = 100;
if (docPreviewPaper) {
    docPreviewPaper.addEventListener('click', () => {
        const now = Date.now();
        if (now - lastPaperTap < 300) {
            hapticTap(8);
            docPreviewZoom = docPreviewZoom === 100 ? 150 : 100;
            applyDocPreviewZoom();
            lastPaperTap = 0;
        } else {
            lastPaperTap = now;
        }
    });
    docPreviewPaper.addEventListener('touchstart', (e) => {
        if (e.touches.length === 2) {
            pinchStartDist = Math.hypot(
                e.touches[0].clientX - e.touches[1].clientX,
                e.touches[0].clientY - e.touches[1].clientY
            );
            pinchStartZoom = docPreviewZoom;
        }
    }, { passive: true });
    docPreviewPaper.addEventListener('touchmove', (e) => {
        if (e.touches.length === 2 && pinchStartDist > 0) {
            const dist = Math.hypot(
                e.touches[0].clientX - e.touches[1].clientX,
                e.touches[0].clientY - e.touches[1].clientY
            );
            docPreviewZoom = Math.max(60, Math.min(220, Math.round(pinchStartZoom * (dist / pinchStartDist))));
            applyDocPreviewZoom();
        }
    }, { passive: true });
    docPreviewPaper.addEventListener('touchend', () => { pinchStartDist = 0; }, { passive: true });
}

try {
    if (!history.state || (!history.state.coverGuard && !history.state.coverOverlay)) {
        history.replaceState({ coverRoot: true }, '');
        history.pushState({ coverGuard: true }, '');
    }
} catch (e) {}
let lastExitBackTs = 0;
window.addEventListener('popstate', (e) => {
    overlayHistoryPushed = false;
    if (docPreviewModal && !docPreviewModal.classList.contains('hidden')) {
        closeDocPreview(true);
        return;
    }
    if (document.querySelector('.bottom-sheet:not(.hidden)')) {
        closeAllSheets(true);
        return;
    }
    if (e.state && e.state.coverGuard) return;
    const printTab = document.getElementById('tab-print');
    if (printTab && !printTab.classList.contains('active')) {
        switchTab('tab-print');
        try { history.pushState({ coverGuard: true }, ''); } catch (err) {}
        return;
    }
    const now = Date.now();
    if (now - lastExitBackTs < 2000) {
        try { history.back(); } catch (err) {}
    } else {
        lastExitBackTs = now;
        showToast('Press back again to exit', 'info');
        try { history.pushState({ coverGuard: true }, ''); } catch (err) {}
    }
});

function printExactPhysicalSize() {
    const sz = getCurrentSize();
    const copies = Math.max(1, selectedCopies || 1);
    const mount = document.getElementById('exact-print-mount');
    if (!mount) return;

    let styleEl = document.getElementById('dynamic-page-size-style');
    if (!styleEl) {
        styleEl = document.createElement('style');
        styleEl.id = 'dynamic-page-size-style';
        document.head.appendChild(styleEl);
    }
    const useA4 = isLbp2900A4Mode(sz);
    styleEl.textContent = useA4
        ? '@media print { @page { size: 210mm 297mm; margin: 0; } }'
        : `@media print { @page { size: ${sz.width}mm ${sz.height}mm; margin: 0; } }`;

    mount.innerHTML = '';
    const fsMap = { S: 0.02, M: 0.026, L: 0.034 };
    for (let c = 0; c < copies; c++) {
        const page = document.createElement('div');
        page.className = 'exact-print-page';
        page.style.width = useA4 ? '210mm' : `${sz.width}mm`;
        page.style.height = useA4 ? '297mm' : `${sz.height}mm`;
        if (useA4) { page.style.position = 'relative'; page.style.overflow = 'hidden'; }
        const clone = previewBox.cloneNode(true);
        clone.removeAttribute('id');
        clone.querySelectorAll('[id]').forEach(el => el.removeAttribute('id'));
        clone.style.fontSize = `${(sz.width * fsMap[selectedFontKey]).toFixed(2)}mm`;
        if (useA4) {
            clone.style.width = `${sz.width}mm`;
            clone.style.height = `${sz.height}mm`;
            clone.style.position = 'absolute';
            clone.style.top = '0mm';
            if (sz.width > sz.height && sz.height <= 210 && sz.width <= 297) {
                clone.style.left = `${(210 + sz.height) / 2}mm`;
                clone.style.transformOrigin = 'top left';
                clone.style.transform = 'rotate(90deg)';
            } else {
                clone.style.left = `${(210 - sz.width) / 2}mm`;
            }
        }
        page.appendChild(clone);
        mount.appendChild(page);
    }

    if (recipientInput.value.trim()) {
        saveToLedger(recipientInput.value, docRefInput.value.trim(), getActiveStampText(), selectedCourier, awbInput.value.trim(), recipientPhoneInput.value.trim());
    }
    setTimeout(() => window.print(), 80);
}

document.getElementById('print-btn').addEventListener('click', (e) => openDocPreview(e.currentTarget));


if (docPreviewSizeSelect) {
    docPreviewSizeSelect.addEventListener('change', (e) => {
        const nextSize = e.target.value;
        runMorph(() => {
            selectedSizeKey = nextSize;
            syncVisualChoiceControls();
            renderDocPreviewPaper();
        });
    });
}
async function nativeSharePdf(doc, filename) {
    const pdfBlob = doc.output('blob');
    const file = new File([pdfBlob], filename, { type: 'application/pdf' });
    if (navigator.share) {
        try {
            if (!navigator.canShare || navigator.canShare({ files: [file] })) {
                await navigator.share({
                    files: [file],
                    title: filename.replace(/\.pdf$/i, ''),
                    text: 'Courier Cover PDF'
                });
                showToast('Shared via native share');
                return;
            }
        } catch (err) {
            if (err && err.name === 'AbortError') return;
        }
    }
    // Fallback if WebView blocks file sharing
    doc.save(filename);
    showToast('PDF saved to Downloads (open in Chrome for direct Share)');
}

function downloadPdfToLocal(doc, filename) {
    try {
        doc.save(filename);
        showToast('Downloaded: ' + filename);
    } catch (e) {
        forceDownload(doc.output('blob'), filename);
        showToast('Downloaded: ' + filename);
    }
}

document.getElementById('doc-preview-close-btn').addEventListener('click', () => closeDocPreview(false));
document.getElementById('doc-preview-print-btn').addEventListener('click', () => {
    printExactPhysicalSize();
});
document.getElementById('doc-preview-download-btn').addEventListener('click', (e) => {
    const btn = e.currentTarget;
    setButtonMorphState(btn, 'loading');
    setTimeout(() => {
        try {
            downloadPdfToLocal(buildSingleCoverPdf(), buildCoverFilename());
            setButtonMorphState(btn, 'success');
        } catch (err) { setButtonMorphState(btn, 'idle'); showToast('Error downloading PDF', 'danger'); console.error(err); }
    }, 60);
});
document.getElementById('doc-preview-share-btn').addEventListener('click', async (e) => {
    const btn = e.currentTarget;
    setButtonMorphState(btn, 'loading');
    try {
        await nativeSharePdf(buildSingleCoverPdf(), buildCoverFilename());
        setButtonMorphState(btn, 'success');
    } catch (err) { setButtonMorphState(btn, 'idle'); showToast('Error sharing PDF', 'danger'); console.error(err); }
});
document.getElementById('doc-zoom-out-btn').addEventListener('click', () => {
    hapticTap(6); docPreviewZoom = Math.max(60, docPreviewZoom - 15);
    applyDocPreviewZoom();
});
document.getElementById('doc-zoom-in-btn').addEventListener('click', () => {
    hapticTap(6); docPreviewZoom = Math.min(220, docPreviewZoom + 15);
    applyDocPreviewZoom();
});
docZoomResetBtn.addEventListener('click', () => {
    hapticTap(6); docPreviewZoom = 100;
    applyDocPreviewZoom();
});

document.getElementById('whatsapp-notify-btn').addEventListener('click', () => {
    const name = (recipientInput.value.trim().split(String.fromCharCode(10))[0] || '').trim();
    openWhatsAppDispatch(recipientPhoneInput.value.trim(), name, docRefInput.value.trim(), selectedCourier, awbInput.value.trim());
});

document.getElementById('batch-print-pdf-btn').addEventListener('click', (e) => {
    if (selectedBatchIds.size === 0) { showToast('Select at least one party', 'danger'); return; }
    const btn = e.currentTarget;
    const chosen = clients.filter(c => selectedBatchIds.has(String(c.id)));
    setButtonMorphState(btn, 'loading');
    showToast('Building ' + chosen.length + '-page Batch PDF…', 'info');
    setTimeout(() => {
        try {
            const { jsPDF } = window.jspdf;
            const selectedSize = getCurrentSize();
            const useA4 = isLbp2900A4Mode(selectedSize);
            const pageFormat = useA4 ? [210, 297] : [selectedSize.width, selectedSize.height];
            const orientation = useA4 ? 'p' : (selectedSize.width >= selectedSize.height ? 'l' : 'p');
            const doc = new jsPDF({ orientation, unit: 'mm', format: pageFormat });
            const stampVal = getActiveStampText();
            const attnEl = document.getElementById('kind-attn-input');
            const printPhoneEl = document.getElementById('enable-print-phone');
            const batchAttn = attnEl ? attnEl.value.trim() : '';
            chosen.forEach((client, idx) => {
                if (idx > 0) doc.addPage(pageFormat, orientation);
                const batchAddr = formatCoverAddress(client.address, printPhoneEl && printPhoneEl.checked ? (client.phone || '').trim() : '', batchAttn);
                drawCoverOnPdfPage(doc, selectedSize, batchAddr, '', stampVal, selectedCourier, '');
                saveToLedger(client.address, 'Batch', stampVal, selectedCourier, '', client.phone || '');
            });
            shareOrDownloadPdf(doc, 'Batch_Covers_' + chosen.length + '_' + getTodayIso() + '.pdf');
            setButtonMorphState(btn, 'success');
        } catch (err) { setButtonMorphState(btn, 'idle'); showToast('Batch PDF error', 'danger'); console.error(err); }
    }, 80);
});

// ---------- Bootstrap ----------
applyTheme(localStorage.getItem('courier_theme') || 'light');
refreshAllViews();


// ---------- SOLLO UI Sounds & Haptics Settings Toggles ----------
(function initSolloFeedbackToggles() {
    const soundEl = document.getElementById('toggle-ui-sounds');
    const hapticEl = document.getElementById('toggle-ui-haptics');
    if (soundEl) {
        soundEl.checked = localStorage.getItem('courier_sounds') !== 'off';
        soundEl.addEventListener('change', () => {
            localStorage.setItem('courier_sounds', soundEl.checked ? 'on' : 'off');
            if (soundEl.checked) SolloFX.sound('pop');
            showToast(soundEl.checked ? 'Touch sounds enabled' : 'Touch sounds muted', 'info');
        });
    }
    if (hapticEl) {
        hapticEl.checked = localStorage.getItem('courier_haptics') !== 'off';
        hapticEl.addEventListener('change', () => {
            localStorage.setItem('courier_haptics', hapticEl.checked ? 'on' : 'off');
            if (hapticEl.checked) SolloFX.haptic('medium');
            showToast(hapticEl.checked ? 'Haptics enabled' : 'Haptics off', 'info');
        });
    }
})();
(function initPincodeAndSegPill() {
    window.addEventListener('resize', () => { if (typeof syncStudioSegPill === 'function') syncStudioSegPill(); });
    requestAnimationFrame(() => { if (typeof syncStudioSegPill === 'function') syncStudioSegPill(); });
    const pinEl = document.getElementById('new-client-pincode');
    const stEl = document.getElementById('pincode-status');
    const addrEl = document.getElementById('new-client-address');
    if (!pinEl || !stEl || !addrEl) return;
    let lastPin = '';
    pinEl.addEventListener('input', async () => {
        const pin = pinEl.value.replace(/\D/g, '').slice(0, 6);
        pinEl.value = pin;
        if (pin.length < 6) { stEl.textContent = ''; lastPin = ''; return; }
        if (pin === lastPin) return;
        lastPin = pin;
        if (!navigator.onLine) { stEl.textContent = 'Offline'; return; }
        stEl.textContent = 'Looking up…';
        try {
            const res = await fetch('https://api.postalpincode.in/pincode/' + pin);
            const data = await res.json();
            const po = data && data[0] && data[0].Status === 'Success' && data[0].PostOffice && data[0].PostOffice[0];
            if (!po) { stEl.textContent = 'Not found'; return; }
            const line = po.District + ', ' + po.State + ' - ' + pin;
            stEl.textContent = po.District;
            const nl = String.fromCharCode(10);
            const cur = addrEl.value.trim();
            if (!cur.includes(pin)) {
                addrEl.value = cur ? (cur + nl + line) : line;
            }
            SolloFX.sound('pop');
            SolloFX.haptic('light');
        } catch (err) { stEl.textContent = 'Offline'; }
    });
})();
(function initContactsAndBackupPill() {
    if (typeof syncBackupFreshnessPill === 'function') syncBackupFreshnessPill();
    const pickBtn = document.getElementById('pick-phone-contact-btn');
    if (!pickBtn) return;
    pickBtn.addEventListener('click', async () => {
        if (!('contacts' in navigator) || !navigator.contacts || typeof navigator.contacts.select !== 'function') {
            showToast('Contact Picker works in Android Chrome', 'info');
            return;
        }
        try {
            const picked = await navigator.contacts.select(['name', 'tel'], { multiple: false });
            if (!picked || !picked.length) return;
            const c = picked[0];
            const nameEl = document.getElementById('new-client-name');
            const phoneEl = document.getElementById('new-client-phone');
            if (c.name && c.name[0] && nameEl && !nameEl.value.trim()) nameEl.value = c.name[0];
            if (c.tel && c.tel[0] && phoneEl) phoneEl.value = String(c.tel[0]).replace(/[^\d+]/g, '');
            SolloFX.sound('pop');
            SolloFX.haptic('success');
            showToast('Contact filled', 'success');
        } catch (err) {}
    });
})();
(function initPartyToolsSheet() {
    const tuneBtn = document.getElementById('open-party-tools-btn');
    if (tuneBtn) {
        tuneBtn.addEventListener('click', (e) => openSheet('sheet-party-tools', e.currentTarget));
    }
    ['export-clients-xlsx-btn', 'download-sample-xlsx-btn', 'toggle-batch-mode-btn'].forEach((id) => {
        const el = document.getElementById(id);
        if (el) {
            el.addEventListener('click', () => {
                closeAllSheets(false);
                if (id === 'toggle-batch-mode-btn' && tuneBtn) {
                    setTimeout(() => tuneBtn.classList.toggle('is-active', !!batchMode), 30);
                }
            });
        }
    });
    ['bulk-doc-upload', 'bulk-folder-upload'].forEach((id) => {
        const el = document.getElementById(id);
        if (el) el.addEventListener('change', () => closeAllSheets(false));
    });
})();
(function initPrintToolsSheet() {
    const tuneBtn = document.getElementById('open-print-tools-btn');
    const addBtn = document.getElementById('print-quick-add-party-btn');
    if (tuneBtn) {
        tuneBtn.addEventListener('click', (e) => openSheet('sheet-print-tools', e.currentTarget));
    }
    if (addBtn) {
        addBtn.addEventListener('click', (e) => openClientSheet(null, e.currentTarget));
    }
    const pPresets = document.getElementById('ptool-presets-btn');
    const pCal = document.getElementById('ptool-calibration-btn');
    const pFirm = document.getElementById('ptool-firm-btn');
    const pReset = document.getElementById('ptool-reset-pos-btn');
    const pClear = document.getElementById('ptool-clear-cover-btn');
    if (pPresets) pPresets.addEventListener('click', (e) => { renderPresets(); openSheet('sheet-presets', e.currentTarget); });
    if (pCal) pCal.addEventListener('click', (e) => {
        const cal = getPrintCalibration();
        document.getElementById('cal-offset-x').value = cal.x;
        document.getElementById('cal-offset-y').value = cal.y;
        openSheet('sheet-calibration', e.currentTarget);
    });
    if (pFirm) pFirm.addEventListener('click', (e) => { renderFirmPicker(); openSheet('sheet-firm-picker', e.currentTarget); });
    if (pReset) pReset.addEventListener('click', () => {
        closeAllSheets(false);
        const btn = document.getElementById('nudge-reset');
        if (btn) btn.click();
    });
    if (pClear) pClear.addEventListener('click', () => {
        closeAllSheets(false);
        const btn = document.getElementById('clear-btn');
        if (btn) btn.click();
    });
})();
(function initDpadFeedback() {
    ['nudge-up', 'nudge-down', 'nudge-left', 'nudge-right', 'nudge-reset'].forEach((id) => {
        const el = document.getElementById(id);
        if (!el) return;
        el.addEventListener('click', () => {
            SolloFX.sound(id === 'nudge-reset' ? 'pop' : 'tick');
            SolloFX.haptic(id === 'nudge-reset' ? 'medium' : 'light');
        });
    });
})();
(function initCoverExtrasListeners() {
    ['kind-attn-input', 'recipient-phone'].forEach((id) => {
        const el = document.getElementById(id);
        if (el) el.addEventListener('input', updatePreview);
    });
    ['enable-print-phone', 'enable-window-guide'].forEach((id) => {
        const el = document.getElementById(id);
        if (el) el.addEventListener('change', () => { SolloFX.sound('tick'); SolloFX.haptic('light'); updatePreview(); });
    });
    const lbpEl = document.getElementById('enable-lbp2900-mode');
    if (lbpEl) {
        lbpEl.checked = localStorage.getItem('courier_lbp2900_a4_mode') === '1';
        lbpEl.addEventListener('change', () => {
            localStorage.setItem('courier_lbp2900_a4_mode', lbpEl.checked ? '1' : '0');
            SolloFX.sound('tick');
            SolloFX.haptic('light');
            showToast(lbpEl.checked ? 'Canon LBP2900 A4-Tray Mode ON' : 'Standard Envelope Size Mode', 'info');
        });
    }
})();
(function initSolloPwaPolish() {
    const offlineBanner = document.getElementById('offline-banner');
    function syncOfflineBanner() {
        if (!offlineBanner) return;
        offlineBanner.classList.toggle('visible', !navigator.onLine);
    }
    window.addEventListener('online', () => {
        syncOfflineBanner();
        if (typeof showToast === 'function') showToast('Back online', 'success');
    });
    window.addEventListener('offline', syncOfflineBanner);
    syncOfflineBanner();
    const bttBtn = document.getElementById('sollo-back-to-top');
    if (bttBtn) {
        let scrollTicking = false;
        window.addEventListener('scroll', () => {
            if (scrollTicking) return;
            scrollTicking = true;
            requestAnimationFrame(() => {
                const y = window.scrollY || document.documentElement.scrollTop || 0;
                bttBtn.classList.toggle('visible', y > 280);
                scrollTicking = false;
            });
        }, { passive: true });
        bttBtn.addEventListener('click', () => {
            if (window.SolloFX) { SolloFX.sound('tick'); SolloFX.haptic('light'); }
            window.scrollTo({ top: 0, behavior: 'smooth' });
        });
    }
    try {
        const startTab = new URLSearchParams(window.location.search).get('tab');
        if (startTab && ['tab-print', 'tab-parties', 'tab-ledger', 'tab-settings'].includes(startTab)) {
            window.addEventListener('load', () => {
                setTimeout(() => { if (typeof switchTab === 'function') switchTab(startTab); }, 120);
            });
        }
    } catch (e) {}
})();
(function initSolloSmartKeyboardAndDraft() {
    const NON_KB = ['checkbox', 'radio', 'file', 'hidden', 'button', 'submit', 'range', 'color'];
    const isKbField = (el) => {
        if (!el) return false;
        if (el.tagName === 'TEXTAREA') return true;
        return el.tagName === 'INPUT' && !NON_KB.includes((el.type || 'text').toLowerCase());
    };
    const hideKeypad = () => {
        const a = document.activeElement;
        if (isKbField(a)) a.blur();
        document.body.classList.remove('sollo-keypad-open');
    };
    document.addEventListener('focusin', (e) => {
        const el = e.target;
        if (!isKbField(el)) return;
        document.body.classList.add('sollo-keypad-open');
        if (el.id === 'cal-offset-x' || el.id === 'cal-offset-y') {
            const v = String(el.value || '').trim();
            if (v === '0' || v === '0.0') {
                el.dataset.zeroRestore = '0';
                el.value = '';
            }
        }
        if (el.id !== 'manage-client-search' && el.id !== 'party-picker-search') {
            setTimeout(() => {
                if (document.activeElement === el) {
                    try { el.scrollIntoView({ behavior: 'smooth', block: 'center' }); } catch (err) {}
                }
            }, 220);
        }
    });
    document.addEventListener('focusout', (e) => {
        const el = e.target;
        if (el && el.dataset && el.dataset.zeroRestore && String(el.value || '').trim() === '') {
            el.value = el.dataset.zeroRestore;
            delete el.dataset.zeroRestore;
        }
        setTimeout(() => {
            if (!isKbField(document.activeElement)) document.body.classList.remove('sollo-keypad-open');
        }, 80);
    });
    document.addEventListener('pointerdown', (e) => {
        const active = document.activeElement;
        if (!isKbField(active)) return;
        const target = e.target;
        if (!target || target === active) return;
        if (target.closest('input, textarea, select, label')) return;
        if (target.closest('button, a, .nav-item, .seg-btn, .choice-chip, .size-card, .mini-seg-btn')) {
            setTimeout(() => { if (document.activeElement === active) active.blur(); }, 90);
        } else {
            active.blur();
        }
    }, true);
    let touchStartY = 0;
    document.addEventListener('touchstart', (e) => {
        if (e.touches && e.touches.length === 1) touchStartY = e.touches[0].clientY;
    }, { passive: true });
    document.addEventListener('touchmove', (e) => {
        const active = document.activeElement;
        if (!active || active.tagName !== 'INPUT' || !isKbField(active)) return;
        if (e.touches && e.touches.length === 1 && Math.abs(e.touches[0].clientY - touchStartY) > 18) {
            active.blur();
        }
    }, { passive: true });
    if (window.visualViewport) {
        let prevH = window.visualViewport.height;
        window.visualViewport.addEventListener('resize', () => {
            const curH = window.visualViewport.height;
            if (curH - prevH > 120 && isKbField(document.activeElement)) hideKeypad();
            prevH = curH;
        });
    }
    document.addEventListener('keydown', (e) => {
        if (e.key !== 'Enter' || !e.target || e.target.tagName !== 'INPUT') return;
        const el = e.target;
        if ((el.id || '').toLowerCase().includes('search')) {
            e.preventDefault();
            el.blur();
            return;
        }
        const scope = el.closest('.bottom-sheet:not(.hidden)') || el.closest('.seg-panel.active') || el.closest('.tab-panel.active') || document;
        const fields = Array.from(scope.querySelectorAll('input:not([type="hidden"]):not([type="checkbox"]):not([type="file"]):not([disabled]):not([readonly]), textarea:not([disabled]):not([readonly])')).filter((f) => f.offsetParent !== null);
        const idx = fields.indexOf(el);
        e.preventDefault();
        if (idx > -1 && idx + 1 < fields.length) fields[idx + 1].focus();
        else el.blur();
    });
    const DRAFT_KEY = 'courier_studio_draft_v1';
    let draftTimer = null;
    function saveStudioDraft() {
        clearTimeout(draftTimer);
        draftTimer = setTimeout(() => {
            try {
                const attnEl = document.getElementById('kind-attn-input');
                const data = {
                    address: recipientInput ? recipientInput.value : '',
                    phone: recipientPhoneInput ? recipientPhoneInput.value : '',
                    ref: docRefInput ? docRefInput.value : '',
                    attn: attnEl ? attnEl.value : '',
                    stamp: selectedStamp || '',
                    customStamp: customStampInput ? customStampInput.value : '',
                    courier: selectedCourier || '',
                    awb: awbInput ? awbInput.value : '',
                    size: selectedSizeKey || 'dl',
                    copies: selectedCopies || 1,
                    clientId: activeSelectedClientId || null
                };
                if (!data.address.trim() && !data.ref.trim() && !data.attn.trim() && !data.awb.trim()) {
                    localStorage.removeItem(DRAFT_KEY);
                } else {
                    localStorage.setItem(DRAFT_KEY, JSON.stringify(data));
                }
            } catch (err) {}
        }, 250);
    }
    function restoreStudioDraft() {
        try {
            const raw = localStorage.getItem(DRAFT_KEY);
            if (!raw) return;
            const d = JSON.parse(raw);
            if (!d || (!d.address && !d.ref && !d.attn && !d.awb)) return;
            if (recipientInput && d.address) recipientInput.value = d.address;
            if (recipientPhoneInput && d.phone) recipientPhoneInput.value = d.phone;
            if (docRefInput && d.ref) docRefInput.value = d.ref;
            const attnEl = document.getElementById('kind-attn-input');
            if (attnEl && d.attn) attnEl.value = d.attn;
            if (d.stamp !== undefined) selectedStamp = d.stamp;
            if (customStampInput && d.customStamp) customStampInput.value = d.customStamp;
            if (d.courier !== undefined) selectedCourier = d.courier;
            if (awbInput && d.awb) awbInput.value = d.awb;
            if (d.size) selectedSizeKey = d.size;
            if (d.copies) selectedCopies = Math.max(1, Number(d.copies) || 1);
            if (d.clientId && Array.isArray(clients)) {
                const match = clients.find((c) => String(c.id) === String(d.clientId));
                if (match) syncSelectedPartyUi(match);
            }
            syncVisualChoiceControls();
            updatePreview();
        } catch (err) {}
    }
    ['doc-ref-input', 'recipient-phone', 'kind-attn-input', 'custom-stamp-input', 'awb-input', 'recipient-address'].forEach((id) => {
        const el = document.getElementById(id);
        if (el) el.addEventListener('input', saveStudioDraft);
    });
    document.addEventListener('click', (e) => {
        if (e.target && e.target.closest('#stamp-chip-group, #courier-chip-group, #size-card-group, #copies-seg-group, #party-picker-list, .quick-party-chip')) {
            setTimeout(saveStudioDraft, 60);
        }
    });
    const clearBtnEl = document.getElementById('clear-btn');
    if (clearBtnEl) clearBtnEl.addEventListener('click', () => localStorage.removeItem(DRAFT_KEY));
    restoreStudioDraft();
})();
(function initCoverDailyPolish() {
    function wireClearBtn(inputId, btnId, onClear) {
        const inp = document.getElementById(inputId);
        const btn = document.getElementById(btnId);
        if (!inp || !btn) return;
        const sync = () => btn.classList.toggle('hidden', !inp.value);
        inp.addEventListener('input', sync);
        btn.addEventListener('click', () => {
            if (window.SolloFX) { SolloFX.sound('tick'); SolloFX.haptic('light'); }
            inp.value = '';
            sync();
            if (typeof onClear === 'function') onClear();
            inp.focus();
        });
        sync();
    }
    wireClearBtn('manage-client-search', 'manage-client-clear-btn', () => { if (typeof renderClientList === 'function') renderClientList(); });
    wireClearBtn('ledger-search-input', 'ledger-search-clear-btn', () => { if (typeof renderLedger === 'function') renderLedger(); });
    function copyValue(text) {
        if (navigator.clipboard && navigator.clipboard.writeText) {
            navigator.clipboard.writeText(text).then(() => {
                if (window.SolloFX) { SolloFX.sound('pop'); SolloFX.haptic('light'); }
                showToast('Copied: ' + text, 'success');
            }).catch(() => fallbackCopy(text));
        } else {
            fallbackCopy(text);
        }
    }
    function fallbackCopy(text) {
        const ta = document.createElement('textarea');
        ta.value = text;
        ta.style.position = 'fixed';
        ta.style.opacity = '0';
        document.body.appendChild(ta);
        ta.select();
        try { document.execCommand('copy'); } catch (e) {}
        document.body.removeChild(ta);
        if (window.SolloFX) { SolloFX.sound('pop'); SolloFX.haptic('light'); }
        showToast('Copied: ' + text, 'success');
    }
    const ledgerListEl = document.getElementById('ledger-list');
    if (ledgerListEl) {
        ledgerListEl.addEventListener('click', (e) => {
            const badge = e.target && e.target.closest('.badge');
            if (!badge) return;
            const val = String(badge.textContent || '').trim();
            if (!val) return;
            e.stopPropagation();
            copyValue(val);
        });
    }
    const cleanBtn = document.getElementById('clean-address-btn');
    if (cleanBtn) {
        cleanBtn.addEventListener('click', () => {
            const addrEl = document.getElementById('new-client-address');
            if (!addrEl || !addrEl.value.trim()) { showToast('Enter an address first', 'info'); return; }
            const NL = String.fromCharCode(10);
            const cleaned = addrEl.value
                .replace(/\r/g, '')
                .split(NL)
                .map((line) => line.replace(/\s+/g, ' ').replace(/\s*,\s*/g, ', ').replace(/,{2,}/g, ',').replace(/^,+\s*|\s*,+$/g, '').trim())
                .filter(Boolean)
                .map((line) => line.split(' ').map((w) => {
                    if (/^[A-Z0-9\-\/\.]{2,}$/.test(w)) return w;
                    return w.charAt(0).toUpperCase() + w.slice(1).toLowerCase();
                }).join(' '))
                .join(NL);
            addrEl.value = cleaned;
            if (window.SolloFX) { SolloFX.sound('pop'); SolloFX.haptic('light'); }
            showToast('Address formatted', 'success');
        });
    }
    const nextPartyBtn = document.getElementById('doc-preview-next-party-btn');
    if (nextPartyBtn) {
        nextPartyBtn.addEventListener('click', () => {
            if (window.SolloFX) { SolloFX.sound('tick'); SolloFX.haptic('light'); }
            closeDocPreview(false);
            setTimeout(() => {
                if (openPartyPickerBtn) openPartyPickerBtn.click();
            }, 280);
        });
    }
    let lastMiniTap = 0;
    if (previewBox) {
        previewBox.addEventListener('click', (e) => {
            if (e.target && e.target.closest('#preview-recipient')) return;
            const now = Date.now();
            if (now - lastMiniTap < 320) {
                lastMiniTap = 0;
                if (window.SolloFX) { SolloFX.sound('pop'); SolloFX.haptic('light'); }
                openDocPreview(previewBox);
            } else {
                lastMiniTap = now;
            }
        });
    }
})();
