(function (global) {
  'use strict';

  const DEFAULT_ONEDRIVE_LINK =
    'https://onedrive.live.com/:x:/g/personal/5b443e67ca885b1b/IQCpCdVZBi-_SIzM8oBj4JyqAVkRsK6Lq5Q1wF-G1qnVVbY?rtime=w3QrVFNR30g&redeem=aHR0cHM6Ly8xZHJ2Lm1zL3gvYy81YjQ0M2U2N2NhODg1YjFiL0lRQ3BDZFZaQmktX1NJek04b0JqNEp5cUFWa1JzSzZMcTVRMXdGLUcxcW5WVmJZ';

  const STORAGE_KEYS = {
    APPS_SCRIPT_URL: 'tti_app_script_url',
    SESSION_USER: 'tti_app_session_user'
  };

  function pad2(n) {
    const s = String(n);
    return s.length < 2 ? '0' + s : s;
  }

  /**
   * Converts DD/MM/YYYY -> YYYY-MM-DD (for <input type="date">).
   */
  function dmyToIso(dmy) {
    const s = String(dmy || '').trim();
    if (!s) return '';
    const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) {
      return m[3] + '-' + pad2(m[2]) + '-' + pad2(m[1]);
    }
    const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (iso) {
      return iso[1] + '-' + pad2(iso[2]) + '-' + pad2(iso[3]);
    }
    return '';
  }

  /**
   * Converts YYYY-MM-DD -> DD/MM/YYYY (canonical DPRS display format).
   */
  function isoToDmy(iso) {
    const s = String(iso || '').trim();
    if (!s) return '';
    const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (m) {
      return pad2(m[3]) + '/' + pad2(m[2]) + '/' + m[1];
    }
    if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) return s;
    return s;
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
    return String(invoiceNo || '').trim() !== '' || String(invDate || '').trim() !== ''
      ? 'Invoiced'
      : 'Not Invoiced';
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
