(function (global) {
  'use strict';

  const DEFAULT_ONEDRIVE_LINK =
    'https://onedrive.live.com/:x:/g/personal/5b443e67ca885b1b/IQCpCdVZBi-_SIzM8oBj4JyqAVkRsK6Lq5Q1wF-G1qnVVbY?rtime=w3QrVFNR30g&redeem=aHR0cHM6Ly8xZHJ2Lm1zL3gvYy81YjQ0M2U2N2NhODg1YjFiL0lRQ3BDZFZaQmktX1NJek04b0JqNEp5cUFWa1JzSzZMcTVRMXdGLUcxcW5WVmJZ';

  const STORAGE_KEYS = {
    APPS_SCRIPT_URL: 'tti_app_script_url',
    SESSION_USER: 'tti_app_session_user'
  };

  const EMPTY_PLACEHOLDER_RE = /^(?:[-–—]+|n\/?a|nil|none|null|dd[-/.]mm[-/.]yyyy)$/i;

  const MONTH_INDEX = {
    jan: 1,
    feb: 2,
    mar: 3,
    apr: 4,
    may: 5,
    jun: 6,
    jul: 7,
    aug: 8,
    sep: 9,
    oct: 10,
    nov: 11,
    dec: 12
  };

  function pad2(n) {
    const s = String(n);
    return s.length < 2 ? '0' + s : s;
  }

  /**
   * Trims billing text and treats empty placeholder markers ("-", "N/A", "NIL") as blank.
   */
  function cleanBillingText(val) {
    const s = String(val === undefined || val === null ? '' : val).trim();
    if (!s || EMPTY_PLACEHOLDER_RE.test(s)) return '';
    return s;
  }

  function buildIsoDate(yearVal, monthVal, dayVal) {
    const y = Number(yearVal);
    const m = Number(monthVal);
    const d = Number(dayVal);
    if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d)) return '';
    if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return '';
    const dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() + 1 !== m || dt.getUTCDate() !== d) {
      return '';
    }
    return String(y) + '-' + pad2(m) + '-' + pad2(d);
  }

  /**
   * Converts supported date formats (DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY, DD-Mon-YY/YYYY,
   * YYYY-MM-DD, Date objects, Excel serial numbers) -> canonical YYYY-MM-DD, or '' if empty/invalid.
   */
  function dmyToIso(dmy) {
    if (dmy === undefined || dmy === null || dmy === '') return '';
    if (Object.prototype.toString.call(dmy) === '[object Date]' && !isNaN(dmy.getTime())) {
      return buildIsoDate(dmy.getFullYear(), dmy.getMonth() + 1, dmy.getDate());
    }
    if (typeof dmy === 'number' && isFinite(dmy) && dmy > 20000 && dmy < 90000) {
      const utcDays = Math.floor(dmy) - 25569;
      const dt = new Date(utcDays * 86400 * 1000);
      return buildIsoDate(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
    }

    const s = cleanBillingText(dmy);
    if (!s) return '';

    if (/^\d{5}(?:\.\d+)?$/.test(s)) {
      const num = Number(s);
      if (num > 20000 && num < 90000) {
        const utcDays = Math.floor(num) - 25569;
        const dt = new Date(utcDays * 86400 * 1000);
        return buildIsoDate(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
      }
    }

    const iso = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})(?:[T\s].*)?$/);
    if (iso) {
      return buildIsoDate(iso[1], iso[2], iso[3]);
    }

    const dmyFull = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})(?:\s.*)?$/);
    if (dmyFull) {
      return buildIsoDate(dmyFull[3], dmyFull[2], dmyFull[1]);
    }

    const dmyShort = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2})$/);
    if (dmyShort) {
      return buildIsoDate('20' + dmyShort[3], dmyShort[2], dmyShort[1]);
    }

    const dMonY = s.match(/^(\d{1,2})[-\s]([A-Za-z]{3})[-\s](\d{2,4})$/);
    if (dMonY) {
      const mon = MONTH_INDEX[dMonY[2].toLowerCase()];
      if (mon) {
        const yr = dMonY[3].length === 2 ? '20' + dMonY[3] : dMonY[3];
        return buildIsoDate(yr, mon, dMonY[1]);
      }
    }

    return '';
  }

  /**
   * Converts supported date formats -> canonical DD/MM/YYYY, or '' if empty/invalid.
   */
  function isoToDmy(iso) {
    const canonicalIso = dmyToIso(iso);
    if (!canonicalIso) return '';
    const parts = canonicalIso.split('-');
    return parts[2] + '/' + parts[1] + '/' + parts[0];
  }

  /**
   * Normalizes DD/MM/YYYY or YYYY-MM-DD to YYYYMMDD integer for fast date range checks.
   */
  function dateToComparableInt(dateStr) {
    const iso = dmyToIso(dateStr);
    if (!iso) return null;
    return Number(iso.replace(/-/g, ''));
  }

  const SUPPORTED_TIMEZONES = {
    'Asia/Singapore': 'Singapore (SGT)',
    'Asia/Kolkata': 'India (IST)',
    'Asia/Muscat': 'Oman (GST)'
  };

  function getDefaultTimezone() {
    try {
      const tz = Intl.DateTimeFormat().resolvedOptions().timeZone || '';
      if (tz === 'Asia/Kolkata' || tz === 'Asia/Calcutta') return 'Asia/Kolkata';
      if (tz === 'Asia/Muscat' || tz === 'Asia/Dubai') return 'Asia/Muscat';
    } catch (e) {
      // Fallback to Singapore
    }
    return 'Asia/Singapore';
  }

  function formatDateIsoInTz(dateObj, timeZone) {
    const tz = SUPPORTED_TIMEZONES[timeZone] ? timeZone : 'Asia/Singapore';
    const parts = new Intl.DateTimeFormat('en-CA', {
      timeZone: tz,
      year: 'numeric',
      month: '2-digit',
      day: '2-digit'
    }).formatToParts(dateObj);
    const map = {};
    parts.forEach(function (p) {
      map[p.type] = p.value;
    });
    return map.year + '-' + map.month + '-' + map.day;
  }

  /**
   * Returns current YYYY-MM-DD in Asia/Singapore (SGT) or requested supported timezone.
   */
  function getTodayIsoInTz(timeZone) {
    return formatDateIsoInTz(new Date(), timeZone || 'Asia/Singapore');
  }

  function getTodaySgtIso() {
    return getTodayIsoInTz('Asia/Singapore');
  }

  /**
   * Converts an SGT timestamp string ('dd/MM/yyyy HH:mm:ss') into 'yyyy-MM-dd'
   * in the target timezone (Asia/Singapore, Asia/Kolkata, or Asia/Muscat).
   */
  function sgtTimestampToIsoInTz(tsSgt, targetTz, fallbackDateSgt) {
    const s = String(tsSgt || '').trim();
    const m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})\s+(\d{2}):(\d{2}):(\d{2})$/);
    if (m) {
      const utcMs =
        Date.UTC(
          Number(m[3]),
          Number(m[2]) - 1,
          Number(m[1]),
          Number(m[4]),
          Number(m[5]),
          Number(m[6])
        ) -
        8 * 3600 * 1000;
      return formatDateIsoInTz(new Date(utcMs), targetTz);
    }
    return String(fallbackDateSgt || '').trim();
  }

  function getTodaySgtTimestamp() {
    return new Intl.DateTimeFormat('en-GB', {
      timeZone: 'Asia/Singapore',
      day: '2-digit',
      month: '2-digit',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hour12: false
    })
      .format(new Date())
      .replace(',', '');
  }

  function computeStatus(invoiceNo, invDate) {
    const hasInvoiceNo = cleanBillingText(invoiceNo) !== '';
    const hasInvDate = dmyToIso(invDate) !== '';
    return hasInvoiceNo || hasInvDate ? 'Invoiced' : 'Not Invoiced';
  }

  function escapeHtml(str) {
    return String(str === undefined || str === null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  global.TTI_CONFIG = {
    // Optionally hardcode your deployed Apps Script /exec URL here for all users:
    DEFAULT_APPS_SCRIPT_URL: '',
    DEFAULT_ONEDRIVE_LINK: DEFAULT_ONEDRIVE_LINK,
    STORAGE_KEYS: STORAGE_KEYS,
    pad2: pad2,
    cleanBillingText: cleanBillingText,
    dmyToIso: dmyToIso,
    isoToDmy: isoToDmy,
    dateToComparableInt: dateToComparableInt,
    SUPPORTED_TIMEZONES: SUPPORTED_TIMEZONES,
    getDefaultTimezone: getDefaultTimezone,
    getTodayIsoInTz: getTodayIsoInTz,
    sgtTimestampToIsoInTz: sgtTimestampToIsoInTz,
    getTodaySgtIso: getTodaySgtIso,
    getTodaySgtTimestamp: getTodaySgtTimestamp,
    computeStatus: computeStatus,
    escapeHtml: escapeHtml
  };
})(window);
