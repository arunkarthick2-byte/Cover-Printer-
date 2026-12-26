// =========================================================
// cloud.js — Google Drive Cloud Backup & Restore (drive.file)
// =========================================================

const GDRIVE_BACKUP_FILENAME = 'courier_cover_printer_backup.json';
let gdriveAccessToken = null;

function getDriveClientId() {
    const input = document.getElementById('gdrive-client-id');
    return (input ? input.value.trim() : '') || localStorage.getItem('courier_gdrive_client_id') || '';
}

function updateDriveStatusLabel() {
    const last = localStorage.getItem('courier_gdrive_last_sync');
    const text = last ? 'Synced ' + last : 'Not synced yet';
    const summaryEl = document.getElementById('drive-status-text');
    const detailEl = document.getElementById('drive-status-detail');
    if (summaryEl) summaryEl.textContent = text;
    if (detailEl) detailEl.textContent = last ? 'Last synced: ' + last : 'Not synced yet';
}

function requestDriveToken() {
    return new Promise((resolve, reject) => {
        const clientId = getDriveClientId();
        if (!clientId) { reject(new Error('Enter Google OAuth Client ID first')); return; }
        if (typeof google === 'undefined' || !google.accounts || !google.accounts.oauth2) {
            reject(new Error('Google Sign-In unavailable offline'));
            return;
        }
        if (gdriveAccessToken) { resolve(gdriveAccessToken); return; }

        const tokenClient = google.accounts.oauth2.initTokenClient({
            client_id: clientId,
            scope: 'https://www.googleapis.com/auth/drive.file',
            callback: (resp) => {
                if (resp.error) reject(new Error(resp.error));
                else { gdriveAccessToken = resp.access_token; resolve(gdriveAccessToken); }
            }
        });
        tokenClient.requestAccessToken({ prompt: '' });
    });
}

async function findDriveBackupFile(token) {
    const q = encodeURIComponent(`name='${GDRIVE_BACKUP_FILENAME}' and trashed=false`);
    const res = await fetch(`https://www.googleapis.com/drive/v3/files?q=${q}&fields=files(id,name,modifiedTime)`, {
        headers: { Authorization: 'Bearer ' + token }
    });
    if (!res.ok) throw new Error('Drive search failed');
    const json = await res.json();
    return json.files && json.files.length > 0 ? json.files[0] : null;
}

async function backupToGoogleDrive() {
    try {
        showToast('Backing up to Google Drive…');
        const token = await requestDriveToken();
        const existing = await findDriveBackupFile(token);
        const metadata = { name: GDRIVE_BACKUP_FILENAME, mimeType: 'application/json' };
        const boundary = '-------314159265358979323846';
        const body =
            `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(metadata)}\r\n` +
            `--${boundary}\r\nContent-Type: application/json\r\n\r\n${JSON.stringify(buildFullBackupPayload())}\r\n--${boundary}--`;
        const url = existing
            ? `https://www.googleapis.com/upload/drive/v3/files/${existing.id}?uploadType=multipart`
            : 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart';
        const res = await fetch(url, {
            method: existing ? 'PATCH' : 'POST',
            headers: {
                Authorization: 'Bearer ' + token,
                'Content-Type': `multipart/related; boundary="${boundary}"`
            },
            body
        });
        if (!res.ok) throw new Error('Drive upload failed');
        localStorage.setItem('courier_gdrive_last_sync', new Date().toLocaleString());
        updateDriveStatusLabel();
        showToast('Backed up to Google Drive');
    } catch (err) {
        gdriveAccessToken = null;
        showToast(err.message || 'Drive backup failed');
        console.error(err);
    }
}

async function restoreFromGoogleDrive() {
    try {
        showToast('Restoring from Google Drive…');
        const token = await requestDriveToken();
        const existing = await findDriveBackupFile(token);
        if (!existing) { showToast('No backup found on Drive'); return; }
        const res = await fetch(`https://www.googleapis.com/drive/v3/files/${existing.id}?alt=media`, {
            headers: { Authorization: 'Bearer ' + token }
        });
        if (!res.ok) throw new Error('Drive download failed');
        applyBackupPayload(await res.json());
        showToast('Restored from Google Drive');
    } catch (err) {
        gdriveAccessToken = null;
        showToast(err.message || 'Drive restore failed');
        console.error(err);
    }
}
