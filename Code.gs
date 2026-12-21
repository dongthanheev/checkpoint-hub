// Google Apps Script backend for Checkpoint Hub (v5: Auto-Sync + Conflict Guard)
// IMPORTANT: Keep your existing SECRET_TOKEN value here before deploying!
const SECRET_TOKEN = 'THAY_BANG_SECRET_TOKEN_CUA_BAN';
const FOLDER_NAME = 'Task_Checkpoint_Hub';
const FILE_NAME = 'checkpoint_hub_db.json';

function getOrCreateFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

function getDbFile_(folder) {
  const it = folder.getFilesByName(FILE_NAME);
  return it.hasNext() ? it.next() : null;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function readDb_(file) {
  if (!file) return null;
  try {
    const raw = file.getBlob().getDataAsString('utf-8');
    return raw ? JSON.parse(raw) : null;
  } catch (err) {
    return null;
  }
}

function getUpdatedAt_(data, file) {
  if (data && data.updatedAt) return String(data.updatedAt);
  if (file) return file.getLastUpdated().toISOString();
  return null;
}

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  if (params.token !== SECRET_TOKEN) {
    return jsonOut_({ ok: false, error: 'Invalid authentication token' });
  }

  const folder = getOrCreateFolder_();
  const file = getDbFile_(folder);
  const data = readDb_(file);
  const updatedAt = getUpdatedAt_(data, file);

  // Lightweight metadata-only check for Auto-Sync (saves bandwidth & parsing)
  if (params.meta === '1') {
    return jsonOut_({ ok: true, updatedAt: updatedAt, hasData: !!data });
  }

  return jsonOut_({ ok: true, updatedAt: updatedAt, data: data });
}

function doPost(e) {
  let body;
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    body = JSON.parse(raw);
  } catch (err) {
    return jsonOut_({ ok: false, error: 'Invalid JSON payload' });
  }

  if (body.token !== SECRET_TOKEN) {
    return jsonOut_({ ok: false, error: 'Invalid authentication token' });
  }
  if (!body.data || typeof body.data !== 'object') {
    return jsonOut_({ ok: false, error: 'Missing data field' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const folder = getOrCreateFolder_();
    const file = getDbFile_(folder);
    const existing = readDb_(file);
    const serverUpdatedAt = getUpdatedAt_(existing, file);

    // Cross-device optimistic concurrency conflict guard
    if (!body.force && body.baseUpdatedAt && serverUpdatedAt) {
      const serverMs = Date.parse(serverUpdatedAt);
      const baseMs = Date.parse(body.baseUpdatedAt);
      if (isFinite(serverMs) && isFinite(baseMs) && serverMs > baseMs) {
        return jsonOut_({
          ok: false,
          conflict: true,
          serverUpdatedAt: serverUpdatedAt,
          error: 'Data conflict: a newer version exists on Drive.'
        });
      }
    }

    const nowIso = body.data.updatedAt || new Date().toISOString();
    body.data.updatedAt = nowIso;
    const jsonStr = JSON.stringify(body.data, null, 2);

    if (file) {
      file.setContent(jsonStr);
    } else {
      folder.createFile(FILE_NAME, jsonStr, MimeType.PLAIN_TEXT);
    }

    return jsonOut_({ ok: true, updatedAt: nowIso });
  } finally {
    lock.releaseLock();
  }
}
