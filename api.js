(function (global) {
  'use strict';

  const C = global.TTI_CONFIG;
  const DB_NAME = 'tti_app_local_db';
  const DB_VERSION = 1;
  const STORE_NAME = 'state';

  function isConfiguredUrl(raw) {
    const clean = String(raw || '').trim();
    return Boolean(
      clean &&
        clean.indexOf('...') === -1 &&
        clean.indexOf('PASTE_') === -1 &&
        /^https?:\/\//i.test(clean)
    );
  }

  function getAppsScriptUrl() {
    if (isConfiguredUrl(global.TTI_APPS_SCRIPT_URL)) {
      return String(global.TTI_APPS_SCRIPT_URL).trim();
    }
    const stored = localStorage.getItem(C.STORAGE_KEYS.APPS_SCRIPT_URL);
    if (isConfiguredUrl(stored)) {
      return String(stored).trim();
    }
    if (isConfiguredUrl(C.DEFAULT_APPS_SCRIPT_URL)) {
      return String(C.DEFAULT_APPS_SCRIPT_URL).trim();
    }
    return '';
  }

  function setAppsScriptUrl(url) {
    const clean = String(url || '').trim();
    if (clean) {
      localStorage.setItem(C.STORAGE_KEYS.APPS_SCRIPT_URL, clean);
    } else {
      localStorage.removeItem(C.STORAGE_KEYS.APPS_SCRIPT_URL);
    }
  }

  function getBackendMode() {
    if (global.google && global.google.script && global.google.script.run) {
      return 'appscript-html';
    }
    if (getAppsScriptUrl()) {
      return 'appscript-web';
    }
    return 'preview';
  }

  // =========================================================================
  // GOOGLE APPS SCRIPT TRANSPORT
  // =========================================================================

  function callAppsScriptHtml(action, payload) {
    return new Promise(function (resolve, reject) {
      global.google.script.run
        .withSuccessHandler(function (res) {
          if (!res || res.ok === false) {
            reject(new Error((res && res.error) || 'Apps Script request failed.'));
          } else {
            resolve(res);
          }
        })
        .withFailureHandler(function (err) {
          reject(new Error(err && err.message ? err.message : String(err)));
        })
        .runApi(action, payload || {});
    });
  }

  async function callAppsScriptWeb(action, payload) {
    const url = getAppsScriptUrl();
    if (!url) {
      throw new Error('Apps Script Web App URL is not configured.');
    }
    const body = JSON.stringify(Object.assign({ action: action }, payload || {}));
    // Send text/plain to avoid CORS preflight (OPTIONS) which Apps Script Web Apps reject
    const resp = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: body,
      redirect: 'follow'
    });
    if (!resp.ok) {
      throw new Error('Apps Script HTTP error ' + resp.status);
    }
    const text = await resp.text();
    let json;
    try {
      json = JSON.parse(text);
    } catch (e) {
      throw new Error(
        'Unexpected non-JSON response from Apps Script. Check deployment access ("Anyone").'
      );
    }
    if (!json || json.ok === false) {
      throw new Error((json && json.error) || 'Apps Script returned an error.');
    }
    return json;
  }

  // =========================================================================
  // LOCAL INDEXEDDB PREVIEW BACKEND (FOR LOCAL TESTING BEFORE DEPLOYING GAS)
  // =========================================================================

  function openLocalDb() {
    return new Promise(function (resolve, reject) {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = function (evt) {
        const db = evt.target.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME, { keyPath: 'key' });
        }
      };
      req.onsuccess = function () {
        resolve(req.result);
      };
      req.onerror = function () {
        reject(req.error);
      };
    });
  }

  async function dbGet(key, fallbackValue) {
    const db = await openLocalDb();
    return new Promise(function (resolve, reject) {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.get(key);
      req.onsuccess = function () {
        resolve(req.result ? req.result.value : fallbackValue);
      };
      req.onerror = function () {
        reject(req.error);
      };
    });
  }

  async function dbSet(key, value) {
    const db = await openLocalDb();
    return new Promise(function (resolve, reject) {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.put({ key: key, value: value });
      req.onsuccess = function () {
        resolve();
      };
      req.onerror = function () {
        reject(req.error);
      };
    });
  }

  async function ensurePreviewSeed() {
    let config = await dbGet('config', null);
    if (!config) {
      config = {
        users: [
          { userName: 'admin', password: 'admin123', mailId: 'admin@ttiapp.local' },
          { userName: 'accountant1', password: 'user123', mailId: 'accountant1@ttiapp.local' }
        ],
        oneDriveLinks: [C.DEFAULT_ONEDRIVE_LINK],
        adminEmail: 'admin@ttiapp.local'
      };
      await dbSet('config', config);
    }
    const records = await dbGet('records', null);
    if (!records) {
      await dbSet('records', []);
    }
    const logs = await dbGet('logs', null);
    if (!logs) {
      await dbSet('logs', []);
    }
    return config;
  }

  async function appendPreviewLogs(entries) {
    const logs = await dbGet('logs', []);
    const ts = C.getTodaySgtTimestamp();
    const dateSgt = C.getTodaySgtIso();
    entries.forEach(function (e) {
      logs.push({
        timestamp: ts,
        dateSgt: dateSgt,
        userName: e.userName || '',
        action: e.action || '',
        dNo: e.dNo || '',
        invNoCount: Number(e.invNoCount || 0),
        invDateCount: Number(e.invDateCount || 0),
        remarksCount: Number(e.remarksCount || 0),
        details: e.details || ''
      });
    });
    await dbSet('logs', logs);
  }

  async function callPreviewBackend(action, payload) {
    const cfg = await ensurePreviewSeed();

    switch (action) {
      case 'login': {
        const uid = String(payload.userId || '').trim().toLowerCase();
        const pw = String(payload.password || '');
        const match = cfg.users.find(function (u) {
          return (
            (u.userName.toLowerCase() === uid || u.mailId.toLowerCase() === uid) &&
            u.password === pw
          );
        });
        if (!match) {
          throw new Error('Invalid User ID / Mail ID or Password.');
        }
        await appendPreviewLogs([
          {
            userName: match.userName,
            action: 'LOGIN',
            dNo: '',
            invNoCount: 0,
            invDateCount: 0,
            remarksCount: 0,
            details: 'Local Preview Login'
          }
        ]);
        return {
          ok: true,
          user: { userName: match.userName, mailId: match.mailId },
          meta: {
            adminEmailConfigured: Boolean(cfg.adminEmail),
            oneDriveLinksCount: cfg.oneDriveLinks.length
          }
        };
      }

      case 'changePassword': {
        const uid = String(payload.userId || '').trim().toLowerCase();
        const oldPw = String(payload.oldPassword || '');
        const newPw = String(payload.newPassword || '');
        const idx = cfg.users.findIndex(function (u) {
          return u.userName.toLowerCase() === uid || u.mailId.toLowerCase() === uid;
        });
        if (idx === -1) {
          throw new Error('User Name or Mail ID not found.');
        }
        if (cfg.users[idx].password !== oldPw) {
          throw new Error('Old password is incorrect.');
        }
        if (!newPw || newPw === oldPw) {
          throw new Error('Please enter a new password different from your old password.');
        }
        cfg.users[idx].password = newPw;
        await dbSet('config', cfg);
        return {
          ok: true,
          message: 'Password updated successfully for ' + cfg.users[idx].userName + ' (Preview).'
        };
      }

      case 'forgotPassword': {
        const uid = String(payload.userId || '').trim().toLowerCase();
        const match = cfg.users.find(function (u) {
          return u.userName.toLowerCase() === uid || u.mailId.toLowerCase() === uid;
        });
        if (!match) {
          throw new Error('User Name or Mail ID not found.');
        }
        throw new Error(
          'Email recovery uses Google Apps Script MailApp. In deployed mode, password is emailed to ' +
            match.mailId +
            '.'
        );
      }

      case 'getAppData': {
        const records = await dbGet('records', []);
        return {
          ok: true,
          records: records,
          meta: {
            oneDriveLinks: cfg.oneDriveLinks,
            adminEmail: cfg.adminEmail
          }
        };
      }

      case 'updateRow':
      case 'bulkUpdateRows': {
        const records = await dbGet('records', []);
        const updates = Array.isArray(payload.updates) ? payload.updates : [];
        const userName = String(payload.userName || 'admin').trim();
        const byDNo = new Map();
        records.forEach(function (rec, idx) {
          byDNo.set(String(rec.dNo).trim().toLowerCase(), idx);
        });

        const updatedRecords = [];
        const logs = [];

        updates.forEach(function (item) {
          const key = String(item.dNo || '').trim().toLowerCase();
          if (!byDNo.has(key)) return;
          const idx = byDNo.get(key);
          const rec = Object.assign({}, records[idx]);

          const oldInvNo = C.cleanBillingText(rec.invoiceNo);
          const oldInvDate = C.isoToDmy(rec.invDate);
          const oldRemarks = String(rec.remarks || '').trim();
          const oldStatus = String(rec.status || '').trim();

          const hasInvNo = Object.prototype.hasOwnProperty.call(item, 'invoiceNo');
          const hasInvDate = Object.prototype.hasOwnProperty.call(item, 'invDate');
          const hasRemarks = Object.prototype.hasOwnProperty.call(item, 'remarks');

          const newInvNo = hasInvNo ? C.cleanBillingText(item.invoiceNo) : oldInvNo;
          const newInvDate = hasInvDate ? C.isoToDmy(item.invDate) : oldInvDate;
          const newRemarks = hasRemarks ? String(item.remarks || '').trim() : oldRemarks;
          const newStatus = C.computeStatus(newInvNo, newInvDate);

          const modified =
            (hasInvNo && newInvNo !== oldInvNo) ||
            (hasInvDate && newInvDate !== oldInvDate) ||
            (hasRemarks && newRemarks !== oldRemarks) ||
            oldStatus !== newStatus;
          if (!modified) return;

          const hasAnyEntry = newInvNo !== '' || newInvDate !== '' || newRemarks !== '';
          const nextUpdatedBy = hasAnyEntry ? userName : '';
          const nextUpdatedDate = hasAnyEntry ? C.getTodaySgtIso() : '';

          rec.invoiceNo = newInvNo;
          rec.invDate = newInvDate;
          rec.status = newStatus;
          rec.remarks = newRemarks;
          rec.updatedBy = nextUpdatedBy;
          rec.updatedDate = nextUpdatedDate;
          records[idx] = rec;
          updatedRecords.push(rec);

          logs.push({
            userName: userName,
            action: action === 'bulkUpdateRows' ? 'BULK_PROCEED' : 'INLINE_EDIT',
            dNo: rec.dNo,
            invNoCount: hasInvNo && newInvNo !== oldInvNo && newInvNo !== '' ? 1 : 0,
            invDateCount: hasInvDate && newInvDate !== oldInvDate && newInvDate !== '' ? 1 : 0,
            remarksCount: hasRemarks && newRemarks !== oldRemarks && newRemarks !== '' ? 1 : 0,
            details: 'Updated locally'
          });
        });

        if (updatedRecords.length > 0) {
          await dbSet('records', records);
          await appendPreviewLogs(logs);
        }
        return { ok: true, updatedCount: updatedRecords.length, updatedRecords: updatedRecords };
      }

      case 'importExcelRows': {
        const records = await dbGet('records', []);
        const incoming = Array.isArray(payload.rows) ? payload.rows : [];
        const userName = String(payload.userName || 'admin').trim();
        const byDNo = new Map();
        records.forEach(function (rec, idx) {
          byDNo.set(String(rec.dNo).trim().toLowerCase(), idx);
        });

        let added = 0;
        let updated = 0;
        let unchanged = 0;
        const todaySgt = C.getTodaySgtIso();
        const seen = new Set();

        incoming.forEach(function (item) {
          const isArr = Array.isArray(item);
          const dNo = String(isArr ? item[1] : item.dNo || '').trim();
          if (!dNo) return;
          const key = dNo.toLowerCase();
          if (seen.has(key)) return;
          seen.add(key);

          const dept = String(isArr ? item[0] : item.dept || '')
            .trim()
            .toUpperCase() || dNo.substring(0, 2).toUpperCase();
          const tsNo = String(isArr ? item[2] : item.tsNo || '').trim();
          const dateStr = C.isoToDmy(isArr ? item[3] : item.date) || C.cleanBillingText(isArr ? item[3] : item.date);
          const client = String(isArr ? item[4] : item.client || '').trim();
          const testMethod = String(isArr ? item[5] : item.testMethod || '').trim();

          const hasBillingPayload = isArr
            ? item.length >= 10
            : Object.prototype.hasOwnProperty.call(item, 'invoiceNo') ||
              Object.prototype.hasOwnProperty.call(item, 'invDate') ||
              Object.prototype.hasOwnProperty.call(item, 'remarks');
          const inInvNo = hasBillingPayload ? C.cleanBillingText(isArr ? item[6] : item.invoiceNo) : '';
          const inInvDate = hasBillingPayload ? C.isoToDmy(isArr ? item[7] : item.invDate) : '';
          const inRemarks = hasBillingPayload ? String(isArr ? item[9] : item.remarks || '').trim() : '';
          const inUpdatedBy = hasBillingPayload ? String(isArr ? item[10] : item.updatedBy || '').trim() : '';

          if (byDNo.has(key)) {
            const idx = byDNo.get(key);
            const cur = records[idx];
            const gotTsToday = !String(cur.tsNo || '').trim() && tsNo !== '';
            const curInvNo = C.cleanBillingText(cur.invoiceNo);
            const curInvDate = C.isoToDmy(cur.invDate);
            const nextInvNo = hasBillingPayload ? (inInvNo || curInvNo) : curInvNo;
            const nextInvDate = hasBillingPayload ? (inInvDate || curInvDate) : curInvDate;
            const nextRemarks = hasBillingPayload ? (inRemarks || cur.remarks || '') : (cur.remarks || '');
            const nextStatus = C.computeStatus(nextInvNo, nextInvDate);
            const hasAny = nextInvNo !== '' || nextInvDate !== '' || nextRemarks !== '';
            const nextUpdatedBy = hasBillingPayload && hasAny
              ? (inUpdatedBy || cur.updatedBy || userName)
              : (cur.updatedBy || '');
            const baseChanged =
              cur.dept !== dept ||
              cur.dNo !== dNo ||
              cur.tsNo !== tsNo ||
              cur.date !== dateStr ||
              cur.client !== client ||
              cur.testMethod !== testMethod;
            const billingChanged =
              hasBillingPayload &&
              (nextInvNo !== curInvNo ||
                nextInvDate !== curInvDate ||
                nextRemarks !== (cur.remarks || '') ||
                nextStatus !== cur.status);

            if (baseChanged || billingChanged) {
              records[idx] = Object.assign({}, cur, {
                dept: dept,
                dNo: dNo,
                tsNo: tsNo,
                date: dateStr,
                client: client,
                testMethod: testMethod,
                invoiceNo: nextInvNo,
                invDate: nextInvDate,
                status: nextStatus,
                remarks: nextRemarks,
                updatedBy: nextUpdatedBy,
                updatedDate: billingChanged ? todaySgt : cur.updatedDate || '',
                importedDate: gotTsToday ? todaySgt : cur.importedDate || ''
              });
              updated++;
            } else {
              unchanged++;
            }
          } else {
            const hasAnyNew = inInvNo !== '' || inInvDate !== '' || inRemarks !== '';
            records.push({
              rowNumber: records.length + 2,
              dept: dept,
              dNo: dNo,
              tsNo: tsNo,
              date: dateStr,
              client: client,
              testMethod: testMethod,
              invoiceNo: inInvNo,
              invDate: inInvDate,
              status: C.computeStatus(inInvNo, inInvDate),
              remarks: inRemarks,
              updatedBy: hasAnyNew ? (inUpdatedBy || userName) : '',
              updatedDate: hasAnyNew ? todaySgt : '',
              importedDate: todaySgt
            });
            added++;
          }
        });

        await dbSet('records', records);
        await appendPreviewLogs([
          {
            userName: userName,
            action: 'EXCEL_UPLOAD',
            dNo: '',
            invNoCount: 0,
            invDateCount: 0,
            remarksCount: 0,
            details:
              (payload.fileName || 'Excel') +
              ' | Added: ' +
              added +
              ', Updated: ' +
              updated +
              ', Unchanged: ' +
              unchanged
          }
        ]);

        return {
          ok: true,
          added: added,
          updated: updated,
          unchanged: unchanged,
          totalRows: records.length,
          records: records
        };
      }

      case 'syncFromOneDrive':
        throw new Error(
          'OneDrive sync runs via Google Apps Script (due to browser CORS rules). Paste your deployed Apps Script URL in Settings, or use "Upload Excel Sheet" to test locally.'
        );

      case 'getDashboardData': {
        const records = await dbGet('records', []);
        const logs = await dbGet('logs', []);
        return {
          ok: true,
          records: records,
          logs: logs,
          users: cfg.users.map(function (u) {
            return { userName: u.userName, mailId: u.mailId };
          }),
          adminEmail: cfg.adminEmail
        };
      }

      case 'getConfig':
        return {
          ok: true,
          oneDriveLinks: cfg.oneDriveLinks,
          adminEmail: cfg.adminEmail
        };

      case 'saveConfig': {
        const links = Array.isArray(payload.oneDriveLinks)
          ? payload.oneDriveLinks.map(function (s) { return String(s || '').trim(); }).filter(Boolean)
          : [];
        cfg.oneDriveLinks = links;
        cfg.adminEmail = String(payload.adminEmail || '').trim();
        await dbSet('config', cfg);
        return { ok: true, oneDriveLinks: cfg.oneDriveLinks, adminEmail: cfg.adminEmail };
      }

      case 'sendDailySummaryNow':
        throw new Error(
          'Email sending uses Google Apps Script MailApp. Connect your Apps Script Web App URL in Settings to send the 5:50 PM SGT admin email.'
        );

      default:
        throw new Error('Unknown action: ' + action);
    }
  }

  async function callApi(action, payload) {
    const mode = getBackendMode();
    if (mode === 'appscript-html') {
      return callAppsScriptHtml(action, payload);
    }
    if (mode === 'appscript-web') {
      return callAppsScriptWeb(action, payload);
    }
    return callPreviewBackend(action, payload);
  }

  async function testAppsScriptConnection(url) {
    const clean = String(url || '').trim();
    if (!clean) {
      throw new Error('Please enter a Google Apps Script Web App URL.');
    }
    const resp = await fetch(clean, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action: 'ping' }),
      redirect: 'follow'
    });
    if (!resp.ok) {
      throw new Error('HTTP ' + resp.status + ' from Apps Script URL.');
    }
    const json = await resp.json();
    if (!json || json.ok === false) {
      throw new Error((json && json.error) || 'Failed to initialize TTI APP.');
    }
    return json;
  }

  global.TTI_API = {
    getAppsScriptUrl: getAppsScriptUrl,
    setAppsScriptUrl: setAppsScriptUrl,
    getBackendMode: getBackendMode,
    callApi: callApi,
    testAppsScriptConnection: testAppsScriptConnection
  };
})(window);
