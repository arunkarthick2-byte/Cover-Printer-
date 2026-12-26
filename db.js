// =========================================================
// db.js — Offline Data Layer, Helpers & Import/Export (v8)
// Preserves 100% of v1–v7 localStorage keys
// =========================================================

let clients = [];
let ledger = [];
let firms = [];
let activeFirmId = null;
let presets = [];

// ---------- General Helpers ----------
function escapeHtml(str) {
    return String(str || '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function getInitials(name) {
    const parts = String(name || 'C').trim().split(/\s+/).filter(Boolean);
    if (parts.length >= 2) return (parts[0][0] + parts[1][0]).toUpperCase();
    return (parts[0] || 'C').substring(0, 2).toUpperCase();
}

function normalizeIndianPhone(phone) {
    const digits = String(phone || '').replace(/\D/g, '');
    if (digits.length === 10) return '91' + digits;
    return digits;
}

function getTodayIso() {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function getDaysAgoIso(days) {
    const d = new Date();
    d.setDate(d.getDate() - days);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function forceDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(url), 1500);
}

// ---------- Smart 3-Tier Corporate Footer Parser ----------
// Splits firm address into: { name, addressLine, contactLine }
function parseFirmFooter(rawText) {
    const lines = String(rawText || '')
        .split('\n')
        .map(l => l.trim())
        .filter(Boolean);

    if (lines.length === 0) return { name: '', addressLine: '', contactLine: '' };

    const name = lines[0];
    const addrParts = [];
    const contactParts = [];
    const contactRegex = /\b(ph|phone|mob|mobile|tel|cell|email|e-mail|mail|gst|gstin|web|www)\b|@|\+91/i;

    lines.slice(1).forEach(line => {
        if (contactRegex.test(line)) {
            contactParts.push(line.replace(/\s*\|\s*/g, '  •  '));
        } else {
            addrParts.push(line.replace(/,\s*$/, ''));
        }
    });

    return {
        name,
        addressLine: addrParts.join(', '),
        contactLine: contactParts.join('  •  ')
    };
}

// ---------- State Persistence ----------
function loadAllState() {
    try { clients = JSON.parse(localStorage.getItem('courier_clients')) || []; } catch (e) { clients = []; }
    try { ledger = JSON.parse(localStorage.getItem('courier_ledger')) || []; } catch (e) { ledger = []; }
    try { firms = JSON.parse(localStorage.getItem('courier_firms')) || []; } catch (e) { firms = []; }
    try { presets = JSON.parse(localStorage.getItem('courier_presets')) || []; } catch (e) { presets = []; }

    if (firms.length === 0) {
        const legacyText = localStorage.getItem('courier_sender_text') || 'YOUR COMPANY NAME\n123 Business Park Road\nErode, TN 638001';
        const legacyLogo = localStorage.getItem('courier_sender_logo') || '';
        firms.push({ id: 'firm_default', text: legacyText, logo: legacyLogo });
        localStorage.setItem('courier_firms', JSON.stringify(firms));
    }

    activeFirmId = localStorage.getItem('courier_active_firm') || firms[0].id;
    if (!firms.some(f => f.id === activeFirmId)) activeFirmId = firms[0].id;
}

function getActiveFirm() {
    return firms.find(f => f.id === activeFirmId) || firms[0];
}

function getFirmTitle(firm) {
    return (firm && firm.text || '').split('\n').map(l => l.trim()).find(Boolean) || 'Unnamed Firm';
}

function persistFirms() {
    localStorage.setItem('courier_firms', JSON.stringify(firms));
    localStorage.setItem('courier_active_firm', activeFirmId);
    const active = getActiveFirm();
    if (active) {
        localStorage.setItem('courier_sender_text', active.text || '');
        if (active.logo) localStorage.setItem('courier_sender_logo', active.logo);
        else localStorage.removeItem('courier_sender_logo');
    }
}

function persistClients() { localStorage.setItem('courier_clients', JSON.stringify(clients)); }
function persistLedger() { localStorage.setItem('courier_ledger', JSON.stringify(ledger)); }
function persistPresets() { localStorage.setItem('courier_presets', JSON.stringify(presets)); }

// ---------- Printer Calibration Offset (±mm) ----------
function getPrintCalibration(sizeKey) {
    const k = sizeKey || (typeof selectedSizeKey !== 'undefined' ? selectedSizeKey : 'dl');
    const rawX = localStorage.getItem('courier_cal_x_' + k);
    const rawY = localStorage.getItem('courier_cal_y_' + k);
    const x = parseFloat(rawX !== null ? rawX : localStorage.getItem('courier_cal_x'));
    const y = parseFloat(rawY !== null ? rawY : localStorage.getItem('courier_cal_y'));
    return {
        x: isNaN(x) ? 0 : Math.max(-15, Math.min(15, x)),
        y: isNaN(y) ? 0 : Math.max(-15, Math.min(15, y))
    };
}

function savePrintCalibration(x, y, sizeKey) {
    const k = sizeKey || (typeof selectedSizeKey !== 'undefined' ? selectedSizeKey : 'dl');
    const cx = isNaN(parseFloat(x)) ? 0 : Math.max(-15, Math.min(15, parseFloat(x)));
    const cy = isNaN(parseFloat(y)) ? 0 : Math.max(-15, Math.min(15, parseFloat(y)));
    localStorage.setItem('courier_cal_x_' + k, String(cx));
    localStorage.setItem('courier_cal_y_' + k, String(cy));
    localStorage.setItem('courier_cal_x', String(cx));
    localStorage.setItem('courier_cal_y', String(cy));
    return { x: cx, y: cy };
}

// ---------- Ledger Recording ----------
function saveToLedger(rawAddress, reference, stampVal, courierVal, awbVal, phoneVal) {
    ledger.unshift({
        id: Date.now() + Math.floor(Math.random() * 1000),
        isoDate: getTodayIso(),
        date: new Date().toLocaleString(),
        name: (rawAddress || 'Manual Entry').split('\n')[0].substring(0, 48).toUpperCase(),
        address: rawAddress || '',
        ref: reference || 'None',
        stamp: stampVal || '',
        courier: courierVal || '',
        awb: awbVal || '',
        phone: phoneVal || ''
    });
    persistLedger();
}

// ---------- Backup Payload Build & Restore ----------
function buildFullBackupPayload() {
    const active = getActiveFirm();
    const cal = getPrintCalibration();
    return {
        version: 8,
        exportedAt: new Date().toISOString(),
        clients,
        ledger,
        firms,
        activeFirmId,
        presets,
        theme: localStorage.getItem('courier_theme') || 'light',
        design: localStorage.getItem('courier_print_design') || 'classic',
        fontFamily: localStorage.getItem('courier_print_font_family') || 'sans',
        calX: cal.x,
        calY: cal.y,
        senderText: active ? active.text : '',
        senderLogo: active ? active.logo : ''
    };
}

function applyBackupPayload(data) {
    if (!data || typeof data !== 'object') throw new Error('Invalid backup file');
    if (Array.isArray(data.clients)) { clients = data.clients; persistClients(); }
    if (Array.isArray(data.ledger)) { ledger = data.ledger; persistLedger(); }
    if (Array.isArray(data.firms) && data.firms.length > 0) {
        firms = data.firms;
        activeFirmId = data.activeFirmId || firms[0].id;
        persistFirms();
    } else if (data.senderText !== undefined) {
        firms = [{ id: 'firm_default', text: data.senderText, logo: data.senderLogo || '' }];
        activeFirmId = 'firm_default';
        persistFirms();
    }
    if (Array.isArray(data.presets)) { presets = data.presets; persistPresets(); }
    if (data.design) {
        selectedDesign = data.design;
        localStorage.setItem('courier_print_design', selectedDesign);
    }
    if (data.fontFamily) {
        selectedFontFamily = data.fontFamily;
        localStorage.setItem('courier_print_font_family', selectedFontFamily);
    }
    if (data.calX !== undefined || data.calY !== undefined) {
        savePrintCalibration(data.calX || 0, data.calY || 0);
    }
    if (data.theme && typeof applyTheme === 'function') applyTheme(data.theme);
    if (typeof refreshAllViews === 'function') refreshAllViews();
}

// ---------- Party Bulk Import Helpers ----------
function addClientIfNew(name, phone, address) {
    const cleanName = String(name || '').trim().replace(/,$/, '');
    const cleanAddr = String(address || '').trim();
    if (!cleanName || !cleanAddr) return false;
    if (clients.some(c => c.name.toLowerCase() === cleanName.toLowerCase())) return false;
    clients.push({
        id: Date.now() + Math.floor(Math.random() * 10000),
        name: cleanName,
        phone: String(phone || '').trim(),
        address: cleanAddr
    });
    return true;
}

function processExtractedText(rawText, fallbackName = '') {
    const NL = String.fromCharCode(10);
    let lines = String(rawText || '')
        .replace(/\r/g, '')
        .split(NL)
        .map(l => l.replace(/\u00a0/g, ' ').trim())
        .filter(Boolean);

    if (lines.length === 0) return 'empty';

    const toIdx = lines.findIndex((l, i) => i < 6 && /^to[\s,.:;-]*$/i.test(l));
    if (toIdx > -1) {
        lines = lines.slice(toIdx + 1);
    } else if (/^to[\s,.:;-]+/i.test(lines[0])) {
        lines[0] = lines[0].replace(/^to[\s,.:;-]+/i, '').trim();
        if (!lines[0]) lines.shift();
    }

    const firmName = (typeof getActiveFirm === 'function' && getActiveFirm()?.name) ? getActiveFirm().name.trim().toLowerCase() : '';
    const cutIdx = lines.findIndex((l, i) => i > 0 && (/^from[\s,.:;-]*$/i.test(l) || (firmName && l.toLowerCase() === firmName)));
    if (cutIdx > -1) lines = lines.slice(0, cutIdx);

    if (lines.length > 1 && /^m\/?s\.?$/i.test(lines[0])) lines.shift();
    if (lines.length === 0) return 'empty';

    const cleanName = (lines[0].replace(/^m\/?s\.?\s+/i, '').replace(/,$/, '').trim())
        || String(fallbackName || '').replace(/\.[^.]+$/, '').trim();
    if (!cleanName) return 'empty';

    if (clients.some(c => c.name.toLowerCase() === cleanName.toLowerCase())) return 'duplicate';

    const phoneMatch = lines.join(' ').match(/(?:\+?91[\s-]?)?([6-9]\d{9})\b/);
    const phone = phoneMatch ? phoneMatch[1] : '';

    return addClientIfNew(cleanName, phone, lines.join(NL)) ? 'added' : 'empty';
}

function processSpreadsheetRows(rows) {
    let added = 0;
    rows.forEach(row => {
        const norm = {};
        Object.keys(row).forEach(k => { norm[k.trim().toLowerCase()] = row[k]; });
        const name = norm.name || norm.company || norm['company name'] || norm.party || norm['party name'] || norm.client || '';
        const phone = norm.phone || norm.mobile || norm.whatsapp || norm.contact || '';
        let address = norm.address || norm['full address'] || '';
        const tail = [norm.city || norm.town || '', norm.state || '', norm.pincode || norm.pin || norm.zip || ''].filter(Boolean).join(' ');
        if (address && tail && !String(address).toLowerCase().includes(String(norm.pincode || norm.city || '').toLowerCase())) {
            address = String(address).trim() + '\n' + tail;
        }
        if (name && address) {
            const fullBlock = String(address).toLowerCase().startsWith(String(name).trim().toLowerCase())
                ? String(address).trim()
                : String(name).trim() + '\n' + String(address).trim();
            if (addClientIfNew(name, phone, fullBlock)) added++;
        }
    });
    return added;
}
