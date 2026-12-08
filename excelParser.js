(function (global) {
  'use strict';

  const MONTHS = {
    jan: '01',
    feb: '02',
    mar: '03',
    apr: '04',
    may: '05',
    jun: '06',
    jul: '07',
    aug: '08',
    sep: '09',
    oct: '10',
    nov: '11',
    dec: '12'
  };

  function pad2(n) {
    const s = String(n);
    return s.length < 2 ? '0' + s : s;
  }

  function formatExcelDate(val) {
    if (val === undefined || val === null || val === '') return '';

    if (typeof val === 'number' && isFinite(val) && val > 20000 && val < 90000) {
      if (global.XLSX && global.XLSX.SSF && global.XLSX.SSF.parse_date_code) {
        const parsed = global.XLSX.SSF.parse_date_code(val);
        if (parsed && parsed.y && parsed.m && parsed.d) {
          return pad2(parsed.d) + '/' + pad2(parsed.m) + '/' + parsed.y;
        }
      }
      const utcDays = Math.floor(val) - 25569;
      const d = new Date(utcDays * 86400 * 1000);
      return pad2(d.getUTCDate()) + '/' + pad2(d.getUTCMonth() + 1) + '/' + d.getUTCFullYear();
    }

    const s = String(val).trim();
    if (!s) return '';

    if (/^\d{2}\/\d{2}\/\d{4}$/.test(s)) return s;

    const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (iso) {
      return pad2(iso[3]) + '/' + pad2(iso[2]) + '/' + iso[1];
    }

    const dmyDash = s.match(/^(\d{1,2})-(\d{1,2})-(\d{4})$/);
    if (dmyDash) {
      return pad2(dmyDash[1]) + '/' + pad2(dmyDash[2]) + '/' + dmyDash[3];
    }

    const dmySlash = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (dmySlash) {
      return pad2(dmySlash[1]) + '/' + pad2(dmySlash[2]) + '/' + dmySlash[3];
    }

    const dMonY = s.match(/^(\d{1,2})[-\s]([A-Za-z]{3})[-\s](\d{2,4})$/);
    if (dMonY) {
      const mon = MONTHS[dMonY[2].toLowerCase()];
      if (mon) {
        const yr = dMonY[3].length === 2 ? '20' + dMonY[3] : dMonY[3];
        return pad2(dMonY[1]) + '/' + mon + '/' + yr;
      }
    }

    return s;
  }

  function detectColumns(headerRow) {
    const map = { dNo: -1, tsNo: -1, date: -1, client: -1, testMethod: -1 };
    if (!Array.isArray(headerRow)) return map;

    for (let c = 0; c < headerRow.length; c++) {
      const raw = headerRow[c];
      if (raw === undefined || raw === null) continue;
      const norm = String(raw).replace(/\s+/g, ' ').trim().toUpperCase();
      const compact = norm.replace(/[\s.]+/g, '');
      if (!norm) continue;

      if (
        map.dNo === -1 &&
        (norm === 'D NO' ||
          norm === 'D NO.' ||
          norm === 'TIMESHEET D NUMBER' ||
          norm === 'TIMESHEET D NO' ||
          norm === 'TIMESHEET D NO.' ||
          compact === 'DNO' ||
          compact === 'TIMESHEETDNUMBER' ||
          compact === 'TIMESHEETDNO')
      ) {
        map.dNo = c;
        continue;
      }

      if (
        map.tsNo === -1 &&
        (norm === 'TIME SHEET NUMBER' ||
          norm === 'TIME SHEET NO' ||
          norm === 'TIME SHEET NO.' ||
          norm === 'TIMESHEET NUMBER' ||
          norm === 'TIMESHEET NO' ||
          norm === 'TS NO' ||
          norm === 'TS NO.' ||
          compact === 'TIMESHEETNUMBER' ||
          compact === 'TIMESHEETNO' ||
          compact === 'TSNO')
      ) {
        map.tsNo = c;
        continue;
      }

      if (map.date === -1 && norm === 'DATE') {
        map.date = c;
        continue;
      }

      if (map.client === -1 && (norm === 'CLIENT' || norm === 'CLIENT NAME')) {
        map.client = c;
        continue;
      }

      if (map.testMethod === -1 && (norm === 'TEST METHOD' || compact === 'TESTMETHOD')) {
        map.testMethod = c;
        continue;
      }
    }

    return map;
  }

  function parseGrid(grid, sheetName) {
    if (!Array.isArray(grid) || grid.length < 2) {
      return { matched: false, sheetName: sheetName, rows: [] };
    }

    let headerIdx = -1;
    let colMap = null;
    const scanLimit = Math.min(5, grid.length - 1);
    for (let r = 0; r < scanLimit; r++) {
      const candidate = detectColumns(grid[r]);
      if (
        candidate.dNo !== -1 &&
        (candidate.tsNo !== -1 || candidate.date !== -1 || candidate.client !== -1)
      ) {
        headerIdx = r;
        colMap = candidate;
        break;
      }
    }

    if (headerIdx === -1 || !colMap) {
      return { matched: false, sheetName: sheetName, rows: [] };
    }

    const extracted = [];
    for (let r = headerIdx + 1; r < grid.length; r++) {
      const row = grid[r];
      if (!row) continue;
      const dNo = String(
        row[colMap.dNo] !== undefined && row[colMap.dNo] !== null ? row[colMap.dNo] : ''
      ).trim();
      if (!dNo) continue;

      const dept = dNo.substring(0, 2).toUpperCase();
      const tsNo =
        colMap.tsNo !== -1 && row[colMap.tsNo] !== undefined && row[colMap.tsNo] !== null
          ? String(row[colMap.tsNo]).trim()
          : '';
      const dateStr = colMap.date !== -1 ? formatExcelDate(row[colMap.date]) : '';
      const client =
        colMap.client !== -1 && row[colMap.client] !== undefined && row[colMap.client] !== null
          ? String(row[colMap.client]).trim()
          : '';
      const testMethod =
        colMap.testMethod !== -1 &&
        row[colMap.testMethod] !== undefined &&
        row[colMap.testMethod] !== null
          ? String(row[colMap.testMethod]).trim()
          : '';

      extracted.push([dept, dNo, tsNo, dateStr, client, testMethod]);
    }

    return { matched: true, sheetName: sheetName, rows: extracted };
  }

  async function parseExcelFile(file) {
    if (!global.XLSX) {
      throw new Error(
        'SheetJS library failed to load. Please check internet connection or reload the page.'
      );
    }

    const buffer = await file.arrayBuffer();
    const workbook = global.XLSX.read(buffer, {
      type: 'array',
      cellDates: false,
      raw: true
    });

    const allRows = [];
    const breakdown = [];
    for (let i = 0; i < workbook.SheetNames.length; i++) {
      const name = workbook.SheetNames[i];
      const sheet = workbook.Sheets[name];
      const grid = global.XLSX.utils.sheet_to_json(sheet, {
        header: 1,
        raw: true,
        defval: ''
      });
      const res = parseGrid(grid, name);
      if (res.matched && res.rows.length > 0) {
        for (let r = 0; r < res.rows.length; r++) {
          allRows.push(res.rows[r]);
        }
        breakdown.push({ sheet: name, rows: res.rows.length });
      }
    }

    if (allRows.length === 0) {
      throw new Error(
        'No sheets matched expected headings (D No / TIMESHEET D NUMBER, TIME SHEET NO, DATE, CLIENT, TEST METHOD).'
      );
    }

    return {
      rows: allRows,
      breakdown: breakdown,
      totalParsed: allRows.length
    };
  }

  function computeColWidths(aoa, minWidth, maxWidth) {
    const widths = [];
    const minW = minWidth || 10;
    const maxW = maxWidth || 44;
    aoa.forEach(function (row) {
      row.forEach(function (cell, idx) {
        const len = String(cell == null ? '' : cell).length + 3;
        if (!widths[idx] || len > widths[idx]) {
          widths[idx] = len;
        }
      });
    });
    return widths.map(function (w) {
      return { wch: Math.max(minW, Math.min(maxW, w || minW)) };
    });
  }

  function exportRecordsToExcel(records, opts) {
    if (!global.XLSX) {
      throw new Error('Excel library (SheetJS) failed to load.');
    }
    const list = Array.isArray(records) ? records : [];
    const options = opts || {};
    const headers = [
      'Dept',
      'D No',
      'TS No',
      'Date',
      'Client',
      'Test Method',
      'Invoice No',
      'Inv. Date',
      'Status',
      'Accountant Remarks',
      'Updated By'
    ];
    const rows = list.map(function (r) {
      return [
        String(r.dept || ''),
        String(r.dNo || ''),
        String(r.tsNo || ''),
        String(r.date || ''),
        String(r.client || ''),
        String(r.testMethod || ''),
        String(r.invoiceNo || ''),
        String(r.invDate || ''),
        String(r.status || 'Not Invoiced'),
        String(r.remarks || ''),
        String(r.updatedBy || '')
      ];
    });

    const aoa = [headers].concat(rows);
    const ws = global.XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = computeColWidths(aoa, 10, 44);

    const wb = global.XLSX.utils.book_new();
    const sheetName = String(options.sheetName || 'DPRS Data').slice(0, 31);
    global.XLSX.utils.book_append_sheet(wb, ws, sheetName);

    if (Array.isArray(options.summaryRows) && options.summaryRows.length > 0) {
      const sumHeaders = [
        'User Name',
        'Updated Rows',
        'Invoiced',
        'Not Invoiced',
        'Invoice No Entries',
        'Inv. Date Entries',
        'Remarks Entries'
      ];
      const sumAoa = [sumHeaders].concat(
        options.summaryRows.map(function (u) {
          return [
            String(u.userName || ''),
            Number(u.rows || 0),
            Number(u.invoiced || 0),
            Number(u.notInvoiced || 0),
            Number(u.invNoCount || 0),
            Number(u.invDateCount || 0),
            Number(u.remarksCount || 0)
          ];
        })
      );
      const sumWs = global.XLSX.utils.aoa_to_sheet(sumAoa);
      sumWs['!cols'] = computeColWidths(sumAoa, 12, 30);
      global.XLSX.utils.book_append_sheet(wb, sumWs, 'Updated By Summary');
    }

    const today = new Date().toISOString().slice(0, 10);
    const prefix = String(options.filePrefix || 'TTI_DPRS_Data').replace(/[^A-Za-z0-9_-]+/g, '_');
    const fileName = options.fileName || prefix + '_' + today + '.xlsx';
    global.XLSX.writeFile(wb, fileName);

    return {
      fileName: fileName,
      rowCount: rows.length
    };
  }

  global.TTI_EXCEL = {
    parseExcelFile: parseExcelFile,
    parseGrid: parseGrid,
    detectColumns: detectColumns,
    formatExcelDate: formatExcelDate,
    exportRecordsToExcel: exportRecordsToExcel
  };
})(window);
