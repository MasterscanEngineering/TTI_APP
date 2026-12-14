(function (global) {
  'use strict';

  const C = global.TTI_CONFIG;
  const API = global.TTI_API;
  const EXCEL = global.TTI_EXCEL;

  const state = {
    user: null,
    activeTab: 'application',
    records: [],
    logs: [],
    meta: {
      oneDriveLinks: [C.DEFAULT_ONEDRIVE_LINK],
      adminEmail: '',
      folderUrl: '',
      configSheetUrl: '',
      dprsSheetUrl: ''
    },
    selectedDNos: new Set(),
    pendingInlineEdits: new Map(),
    isSavingInline: false,
    page: 1,
    pageSize: 100,
    appFilters: {
      fromDate: '',
      toDate: '',
      dept: '',
      status: '',
      tsNo: '',
      invoiceNo: '',
      search: ''
    },
    dashFilters: {
      fromDate: '',
      toDate: '',
      dept: '',
      updatedBy: '',
      tsFilter: '',
      dailyTz: C.getDefaultTimezone(),
      dailyDate: C.getTodayIsoInTz(C.getDefaultTimezone())
    }
  };

  const userColorMap = new Map();
  const USER_COLOR_COUNT = 10;

  function rebuildUserColorMap() {
    const names = new Set();
    if (state.user && state.user.userName) {
      names.add(String(state.user.userName).trim());
    }
    state.records.forEach(function (r) {
      if (r.updatedBy) names.add(r.updatedBy);
    });
    state.logs.forEach(function (l) {
      if (l.userName && l.userName !== 'SYSTEM') names.add(l.userName);
    });
    const sorted = Array.from(names).sort(function (a, b) {
      return a.toLowerCase().localeCompare(b.toLowerCase());
    });
    userColorMap.clear();
    sorted.forEach(function (name, idx) {
      userColorMap.set(name.toLowerCase(), idx % USER_COLOR_COUNT);
    });
  }

  function getUserColorIndex(userName) {
    const key = String(userName || '').trim().toLowerCase();
    if (!key) return 0;
    if (!userColorMap.has(key)) {
      userColorMap.set(key, userColorMap.size % USER_COLOR_COUNT);
    }
    return userColorMap.get(key);
  }

  function renderUserPill(userName) {
    const clean = String(userName || '').trim();
    if (!clean) return '<span class="muted-text">&mdash;</span>';
    const colorIdx = getUserColorIndex(clean);
    return (
      '<span class="updated-by-pill updated-by-pill--' +
      colorIdx +
      '">' +
      C.escapeHtml(clean) +
      '</span>'
    );
  }

  // =========================================================================
  // DOM REFERENCES
  // =========================================================================

  const els = {};

  function cacheElements() {
    const ids = [
      'toastContainer',
      'loginView',
      'loginForm',
      'loginUserId',
      'loginPassword',
      'togglePasswordBtn',
      'loginError',
      'loginSubmitBtn',
      'openChangePwBtn',
      'openForgotPwBtn',
      'changePwModal',
      'closeChangePwBtn',
      'cancelChangePwBtn',
      'changePwForm',
      'cpUserId',
      'cpOldPassword',
      'cpNewPassword',
      'cpConfirmPassword',
      'cpError',
      'submitChangePwBtn',
      'forgotPwModal',
      'closeForgotPwBtn',
      'cancelForgotPwBtn',
      'forgotPwForm',
      'fpUserId',
      'fpError',
      'fpSuccess',
      'submitForgotPwBtn',
      'previewCredentialsHint',
      'appShell',
      'appTopbar',
      'navDashboardBtn',
      'navApplicationBtn',
      'connectionBadge',
      'connectionBadgeText',
      'userAvatar',
      'currentUserName',
      'currentUserEmail',
      'logoutBtn',
      'applicationView',
      'refreshOneDriveBtn',
      'excelUploadInput',
      'downloadExcelBtn',
      'oneDriveLinksCount',
      'saveStateBadge',
      'syncSummaryText',
      'appFromDate',
      'appToDate',
      'appDeptFilter',
      'appStatusFilter',
      'appTsNoFilter',
      'appInvoiceNoFilter',
      'appSearchFilter',
      'appClearFiltersBtn',
      'bulkActionCard',
      'selectedCountBadge',
      'unsavedCountBadge',
      'selectAllFilteredBtn',
      'clearSelectionBtn',
      'bulkInvoiceNo',
      'bulkInvDate',
      'bulkRemarks',
      'bulkProceedBtn',
      'saveChangesBtn',
      'selectPageCheckbox',
      'dprsTableBody',
      'paginationBar',
      'paginationInfo',
      'pageSizeSelect',
      'prevPageBtn',
      'pageIndicator',
      'nextPageBtn',
      'dashboardView',
      'dashRefreshBtn',
      'sendSummaryNowBtn',
      'dashFromDate',
      'dashToDate',
      'dashDeptFilter',
      'dashUpdatedByFilter',
      'dashTsStatusFilter',
      'dashResetFiltersBtn',
      'kpiTotal',
      'kpiDeptSub',
      'kpiInvoiced',
      'kpiInvoicedBar',
      'kpiInvoicedPct',
      'kpiNotInvoiced',
      'kpiNotInvoicedBar',
      'kpiNotInvoicedPct',
      'kpiRemarks',
      'kpiUpdatedRowsSub',
      'kpiCollectedTodayCard',
      'kpiCollectedToday',
      'kpiCollectedTodaySub',
      'kpiUncollectedCard',
      'kpiUncollected',
      'kpiUncollectedSub',
      'deptBreakdownBody',
      'updatedBySummaryBody',
      'dailyTimezoneSelect',
      'dailyFilterDate',
      'dailyTodayBtn',
      'dailyClearDateBtn',
      'dailyDateHeader',
      'dailyActivityBody',
      'individualTableTitle',
      'individualTableSub',
      'dashDownloadExcelBtn',
      'openFilteredInAppBtn',
      'dashIndividualBody'
    ];
    ids.forEach(function (id) {
      els[id] = document.getElementById(id);
    });
  }

  // =========================================================================
  // TOASTS & STATUS INDICATORS
  // =========================================================================

  function showToast(message, type) {
    const toast = document.createElement('div');
    toast.className = 'toast' + (type ? ' toast--' + type : '');
    toast.textContent = message;
    els.toastContainer.appendChild(toast);
    setTimeout(function () {
      if (toast.parentNode) toast.parentNode.removeChild(toast);
    }, 4500);
  }

  function setSaveBadge(mode, text) {
    els.saveStateBadge.className = 'save-badge save-badge--' + mode;
    els.saveStateBadge.textContent = text;
  }

  function refreshConnectionIndicators() {
    const mode = API.getBackendMode();
    if (mode === 'preview') {
      els.previewCredentialsHint.classList.remove('hidden');
      els.connectionBadge.className = 'connection-pill connection-pill--preview';
      els.connectionBadgeText.textContent = 'Local Preview';
    } else {
      els.previewCredentialsHint.classList.add('hidden');
      els.connectionBadge.className = 'connection-pill connection-pill--connected';
      els.connectionBadgeText.textContent = 'Google Drive Connected';
    }
  }

  // =========================================================================
  // AUTHENTICATION & NAVIGATION
  // =========================================================================

  async function handleLoginSubmit(evt) {
    evt.preventDefault();
    const userId = els.loginUserId.value.trim();
    const password = els.loginPassword.value;
    els.loginError.classList.add('hidden');
    els.loginSubmitBtn.disabled = true;
    els.loginSubmitBtn.textContent = 'Signing in...';

    try {
      const res = await API.callApi('login', { userId: userId, password: password });
      state.user = res.user;
      sessionStorage.setItem(C.STORAGE_KEYS.SESSION_USER, JSON.stringify(res.user));
      await enterAppShell();
      showToast('Welcome, ' + state.user.userName + '!', 'success');
    } catch (err) {
      els.loginError.textContent = err.message || 'Sign in failed.';
      els.loginError.classList.remove('hidden');
    } finally {
      els.loginSubmitBtn.disabled = false;
      els.loginSubmitBtn.textContent = 'Sign In to TTI APP';
    }
  }

  async function confirmAndSaveIfDirty(actionLabel) {
    if (state.pendingInlineEdits.size === 0) return true;
    const count = state.pendingInlineEdits.size;
    const saveFirst = global.confirm(
      'You have ' +
        count +
        ' unsaved row change(s). Save them before ' +
        actionLabel +
        '?\n\nOK = Save changes first\nCancel = Stay here'
    );
    if (!saveFirst) return false;
    await handleSaveChanges();
    return state.pendingInlineEdits.size === 0;
  }

  async function handleLogout() {
    if (!(await confirmAndSaveIfDirty('logging out'))) return;
    sessionStorage.removeItem(C.STORAGE_KEYS.SESSION_USER);
    state.user = null;
    state.records = [];
    state.logs = [];
    state.selectedDNos.clear();
    state.pendingInlineEdits.clear();
    updateUnsavedUi();
    els.appShell.classList.add('hidden');
    els.loginView.classList.remove('hidden');
    els.loginPassword.value = '';
    showToast('Logged out successfully.');
  }

  async function enterAppShell() {
    els.loginView.classList.add('hidden');
    els.appShell.classList.remove('hidden');
    els.currentUserName.textContent = state.user.userName;
    els.currentUserEmail.textContent = state.user.mailId || '';
    els.userAvatar.textContent = (state.user.userName || 'U').charAt(0).toUpperCase();
    refreshConnectionIndicators();
    switchTab('application');
    syncStickyHeights();
    await loadAppData();
    syncStickyHeights();
  }

  function syncStickyHeights() {
    const rootStyle = document.documentElement.style;
    if (els.appTopbar && els.appTopbar.offsetHeight > 0) {
      rootStyle.setProperty('--topbar-h', els.appTopbar.offsetHeight + 'px');
    }
    if (els.bulkActionCard && els.bulkActionCard.offsetHeight > 0) {
      rootStyle.setProperty('--bulk-h', els.bulkActionCard.offsetHeight + 'px');
    }
    if (els.paginationBar && els.paginationBar.offsetHeight > 0) {
      rootStyle.setProperty('--pagination-h', els.paginationBar.offsetHeight + 'px');
    }
  }

  function switchTab(tabName) {
    state.activeTab = tabName;
    if (tabName === 'dashboard') {
      els.navDashboardBtn.classList.add('active');
      els.navApplicationBtn.classList.remove('active');
      els.applicationView.classList.add('hidden');
      els.dashboardView.classList.remove('hidden');
      loadDashboardData();
    } else {
      els.navApplicationBtn.classList.add('active');
      els.navDashboardBtn.classList.remove('active');
      els.dashboardView.classList.add('hidden');
      els.applicationView.classList.remove('hidden');
      renderApplicationTable();
      syncStickyHeights();
    }
  }

  // =========================================================================
  // DATA LOADING & NORMALIZATION
  // =========================================================================

  async function loadAppData() {
    setSaveBadge('saving', 'Loading DPRS data...');
    try {
      const res = await API.callApi('getAppData', { userName: state.user.userName });
      applyRecordsAndMeta(res.records || [], res.meta || {});
      setSaveBadge('idle', 'Ready');
    } catch (err) {
      setSaveBadge('error', 'Load failed');
      showToast(err.message || 'Failed to load data.', 'error');
    }
  }

  function applyRecordsAndMeta(records, meta) {
    state.records = records.map(normalizeRecord);
    if (meta) {
      state.meta = Object.assign({}, state.meta, meta);
    }
    const linkCount = Array.isArray(state.meta.oneDriveLinks)
      ? state.meta.oneDriveLinks.length
      : 0;
    els.oneDriveLinksCount.textContent = String(linkCount);
    rebuildUserColorMap();
    populateDeptDropdowns();
    renderApplicationTable();
    updateUnsavedUi();
  }

  function normalizeRecord(r) {
    const dNo = String(r.dNo || '').trim();
    const dept = String(r.dept || '').trim().toUpperCase() || dNo.substring(0, 2).toUpperCase();
    const invoiceNo = C.cleanBillingText(r.invoiceNo);
    const invDate = C.isoToDmy(r.invDate);
    return {
      rowNumber: r.rowNumber || 0,
      dept: dept,
      dNo: dNo,
      tsNo: String(r.tsNo || '').trim(),
      date: C.isoToDmy(r.date) || C.cleanBillingText(r.date),
      client: String(r.client || '').trim(),
      testMethod: String(r.testMethod || '').trim(),
      invoiceNo: invoiceNo,
      invDate: invDate,
      status: C.computeStatus(invoiceNo, invDate),
      remarks: String(r.remarks || '').trim(),
      updatedBy: String(r.updatedBy || '').trim(),
      updatedDate: String(r.updatedDate || '').trim(),
      importedDate: C.dmyToIso(String(r.importedDate || '').trim()) || String(r.importedDate || '').trim()
    };
  }

  function populateDeptDropdowns() {
    const depts = Array.from(
      new Set(
        state.records
          .map(function (r) {
            return r.dept;
          })
          .filter(Boolean)
      )
    ).sort();

    [els.appDeptFilter, els.dashDeptFilter].forEach(function (selectEl) {
      const prev = selectEl.value;
      selectEl.innerHTML = '<option value="">All Depts</option>';
      depts.forEach(function (d) {
        const opt = document.createElement('option');
        opt.value = d;
        opt.textContent = d;
        selectEl.appendChild(opt);
      });
      if (depts.indexOf(prev) !== -1) {
        selectEl.value = prev;
      }
    });
  }

  // =========================================================================
  // APPLICATION FILTERING, RENDERING & PAGINATION
  // =========================================================================

  function filterRecords(records, filters) {
    const fromInt = C.dateToComparableInt(filters.fromDate);
    const toInt = C.dateToComparableInt(filters.toDate);
    const dept = (filters.dept || '').trim().toUpperCase();
    const status = (filters.status || '').trim();
    const tsNoNeedle = (filters.tsNo || '').trim().toLowerCase();
    const invNoNeedle = (filters.invoiceNo || '').trim().toLowerCase();
    const searchNeedle = (filters.search || '').trim().toLowerCase();
    const updatedByNeedle = (filters.updatedBy || '').trim().toLowerCase();

    return records.filter(function (rec) {
      if (fromInt !== null || toInt !== null) {
        const recInt = C.dateToComparableInt(rec.date);
        if (recInt === null) return false;
        if (fromInt !== null && recInt < fromInt) return false;
        if (toInt !== null && recInt > toInt) return false;
      }
      if (dept && rec.dept.toUpperCase() !== dept) return false;
      if (status && rec.status !== status) return false;
      if (tsNoNeedle && rec.tsNo.toLowerCase().indexOf(tsNoNeedle) === -1) return false;
      if (invNoNeedle && rec.invoiceNo.toLowerCase().indexOf(invNoNeedle) === -1) return false;
      if (updatedByNeedle && rec.updatedBy.toLowerCase() !== updatedByNeedle) return false;
      if (searchNeedle) {
        const haystack = (
          rec.dNo +
          ' ' +
          rec.tsNo +
          ' ' +
          rec.client +
          ' ' +
          rec.testMethod +
          ' ' +
          rec.invoiceNo +
          ' ' +
          rec.remarks +
          ' ' +
          rec.updatedBy
        ).toLowerCase();
        if (haystack.indexOf(searchNeedle) === -1) return false;
      }
      return true;
    });
  }

  function getFilteredAppRecords() {
    return filterRecords(state.records, state.appFilters);
  }

  function updateSelectionBadge() {
    const count = state.selectedDNos.size;
    els.selectedCountBadge.textContent = count + (count === 1 ? ' row selected' : ' rows selected');
  }

  function renderApplicationTable() {
    const filtered = getFilteredAppRecords();
    const totalFiltered = filtered.length;
    const totalAll = state.records.length;
    const totalPages = Math.max(1, Math.ceil(totalFiltered / state.pageSize));
    if (state.page > totalPages) state.page = totalPages;
    if (state.page < 1) state.page = 1;

    const startIdx = (state.page - 1) * state.pageSize;
    const pageRows = filtered.slice(startIdx, startIdx + state.pageSize);

    if (pageRows.length === 0) {
      els.dprsTableBody.innerHTML =
        '<tr><td colspan="12" class="empty-cell">' +
        (totalAll === 0
          ? 'No data loaded yet. Click <strong>Refresh OneDrive Data</strong> or <strong>Upload Excel Sheet</strong>.'
          : 'No rows match the active filters.') +
        '</td></tr>';
      els.selectPageCheckbox.checked = false;
      els.selectPageCheckbox.indeterminate = false;
    } else {
      const frag = document.createDocumentFragment();
      let selectedOnPage = 0;

      pageRows.forEach(function (rec) {
        const isChecked = state.selectedDNos.has(rec.dNo);
        if (isChecked) selectedOnPage++;

        const pending = state.pendingInlineEdits.get(rec.dNo.toLowerCase());
        const displayInvNo = pending ? pending.invoiceNo : rec.invoiceNo;
        const displayInvDate = pending ? pending.invDate : rec.invDate;
        const displayRemarks = pending ? pending.remarks : rec.remarks;
        const displayStatus = C.computeStatus(displayInvNo, displayInvDate);
        const hasAnyPending = displayInvNo !== '' || displayInvDate !== '' || displayRemarks !== '';
        const displayUpdatedBy = pending
          ? hasAnyPending
            ? state.user.userName
            : ''
          : rec.updatedBy;

        const tr = document.createElement('tr');
        tr.dataset.dno = rec.dNo;
        if (isChecked) tr.classList.add('row-selected');
        if (pending) tr.classList.add('row--dirty');

        const statusClass =
          displayStatus === 'Invoiced' ? 'status-pill--invoiced' : 'status-pill--pending';
        const statusIcon = displayStatus === 'Invoiced' ? '&#10003;' : '&#9888;';
        const invDateIso = C.dmyToIso(displayInvDate);

        tr.innerHTML =
          '<td class="col-check">' +
          '<input type="checkbox" class="row-checkbox" ' +
          (isChecked ? 'checked' : '') +
          ' aria-label="Select ' +
          C.escapeHtml(rec.dNo) +
          '" />' +
          '</td>' +
          '<td><span class="dept-badge">' +
          C.escapeHtml(rec.dept) +
          '</span></td>' +
          '<td class="mono-cell">' +
          C.escapeHtml(rec.dNo) +
          '</td>' +
          '<td class="mono-cell">' +
          C.escapeHtml(rec.tsNo) +
          '</td>' +
          '<td class="mono-cell">' +
          C.escapeHtml(rec.date) +
          '</td>' +
          '<td>' +
          C.escapeHtml(rec.client) +
          '</td>' +
          '<td>' +
          C.escapeHtml(rec.testMethod) +
          '</td>' +
          '<td>' +
          '<input type="text" class="cell-input" data-field="invoiceNo" value="' +
          C.escapeHtml(displayInvNo) +
          '" placeholder="Invoice No..." />' +
          '</td>' +
          '<td>' +
          '<input type="date" class="cell-input cell-input--date" data-field="invDate" value="' +
          C.escapeHtml(invDateIso) +
          '" />' +
          '</td>' +
          '<td class="status-cell">' +
          '<span class="status-pill ' +
          statusClass +
          '">' +
          statusIcon +
          ' ' +
          C.escapeHtml(displayStatus) +
          '</span>' +
          '</td>' +
          '<td>' +
          '<input type="text" class="cell-input cell-input--remarks" data-field="remarks" value="' +
          C.escapeHtml(displayRemarks) +
          '" placeholder="e.g. PO delay, awaiting client sign-off" />' +
          '</td>' +
          '<td class="updated-by-cell">' +
          renderUserPill(displayUpdatedBy) +
          '</td>';

        frag.appendChild(tr);
      });

      els.dprsTableBody.innerHTML = '';
      els.dprsTableBody.appendChild(frag);

      els.selectPageCheckbox.checked = selectedOnPage === pageRows.length;
      els.selectPageCheckbox.indeterminate =
        selectedOnPage > 0 && selectedOnPage < pageRows.length;
    }

    const fromNum = totalFiltered === 0 ? 0 : startIdx + 1;
    const toNum = Math.min(startIdx + pageRows.length, totalFiltered);
    els.paginationInfo.textContent =
      'Showing ' + fromNum + '–' + toNum + ' of ' + totalFiltered + ' filtered (Total: ' + totalAll + ')';
    els.pageIndicator.textContent = 'Page ' + state.page + ' of ' + totalPages;
    els.prevPageBtn.disabled = state.page <= 1;
    els.nextPageBtn.disabled = state.page >= totalPages;
    updateSelectionBadge();
  }

  // =========================================================================
  // CHECKBOXES, BULK PROCEED & INLINE AUTO-SAVE
  // =========================================================================

  function handleTableCheckboxChange(evt) {
    const target = evt.target;
    if (!target.classList.contains('row-checkbox')) return;
    const tr = target.closest('tr');
    if (!tr) return;
    const dNo = tr.dataset.dno;
    if (target.checked) {
      state.selectedDNos.add(dNo);
      tr.classList.add('row-selected');
    } else {
      state.selectedDNos.delete(dNo);
      tr.classList.remove('row-selected');
    }

    const pageCheckboxes = els.dprsTableBody.querySelectorAll('.row-checkbox');
    const checkedCount = els.dprsTableBody.querySelectorAll('.row-checkbox:checked').length;
    els.selectPageCheckbox.checked =
      pageCheckboxes.length > 0 && checkedCount === pageCheckboxes.length;
    els.selectPageCheckbox.indeterminate =
      checkedCount > 0 && checkedCount < pageCheckboxes.length;
    updateSelectionBadge();
  }

  function handleSelectPageToggle() {
    const checked = els.selectPageCheckbox.checked;
    const rows = els.dprsTableBody.querySelectorAll('tr[data-dno]');
    rows.forEach(function (tr) {
      const dNo = tr.dataset.dno;
      const cb = tr.querySelector('.row-checkbox');
      if (checked) {
        state.selectedDNos.add(dNo);
        tr.classList.add('row-selected');
        if (cb) cb.checked = true;
      } else {
        state.selectedDNos.delete(dNo);
        tr.classList.remove('row-selected');
        if (cb) cb.checked = false;
      }
    });
    updateSelectionBadge();
  }

  function handleSelectAllFiltered() {
    const filtered = getFilteredAppRecords();
    filtered.forEach(function (r) {
      state.selectedDNos.add(r.dNo);
    });
    renderApplicationTable();
    showToast('Selected all ' + filtered.length + ' filtered rows.');
  }

  function handleClearSelection() {
    state.selectedDNos.clear();
    renderApplicationTable();
  }

  async function handleBulkProceed() {
    if (state.selectedDNos.size === 0) {
      showToast('Please select at least one row checkbox first.', 'warning');
      return;
    }

    const invoiceNoVal = C.cleanBillingText(els.bulkInvoiceNo.value);
    const invDateIso = C.dmyToIso(els.bulkInvDate.value);
    const invDateVal = invDateIso ? C.isoToDmy(invDateIso) : '';
    const remarksVal = els.bulkRemarks.value.trim();

    if (!invoiceNoVal && !invDateVal && !remarksVal) {
      showToast(
        'Enter at least one value (Invoice No, Inv. Date, or Accountant Remarks) before clicking Proceed.',
        'warning'
      );
      return;
    }

    const updates = [];
    state.selectedDNos.forEach(function (dNo) {
      const payload = { dNo: dNo };
      if (invoiceNoVal) payload.invoiceNo = invoiceNoVal;
      if (invDateVal) payload.invDate = invDateVal;
      if (remarksVal) payload.remarks = remarksVal;
      updates.push(payload);
    });

    els.bulkProceedBtn.disabled = true;
    els.bulkProceedBtn.textContent = 'Saving...';
    setSaveBadge('saving', 'Saving ' + updates.length + ' rows...');

    try {
      const res = await API.callApi('bulkUpdateRows', {
        userName: state.user.userName,
        updates: updates
      });
      if (Array.isArray(res.updatedRecords)) {
        res.updatedRecords.forEach(function (u) {
          state.pendingInlineEdits.delete(String(u.dNo || '').trim().toLowerCase());
        });
      }
      mergeUpdatedRecords(res.updatedRecords || []);
      updateUnsavedUi();

      // Reset checkboxes and bulk entry boxes so user can select & fill remaining rows
      state.selectedDNos.clear();
      els.bulkInvoiceNo.value = '';
      els.bulkInvDate.value = '';
      els.bulkRemarks.value = '';

      renderApplicationTable();
      setSaveBadge('saved', 'Saved ' + (res.updatedCount || updates.length) + ' rows');
      showToast(
        'Updated ' +
          (res.updatedCount || updates.length) +
          ' rows. Checkboxes reset for next batch.',
        'success'
      );
    } catch (err) {
      setSaveBadge('error', 'Save failed');
      showToast(err.message || 'Bulk update failed.', 'error');
    } finally {
      els.bulkProceedBtn.disabled = false;
      els.bulkProceedBtn.textContent = 'Proceed';
    }
  }

  function readRowInputs(tr) {
    const invNoEl = tr.querySelector('input[data-field="invoiceNo"]');
    const invDateEl = tr.querySelector('input[data-field="invDate"]');
    const remarksEl = tr.querySelector('input[data-field="remarks"]');
    return {
      invoiceNo: invNoEl ? C.cleanBillingText(invNoEl.value) : '',
      invDate: invDateEl ? C.isoToDmy(invDateEl.value) : '',
      remarks: remarksEl ? remarksEl.value.trim() : ''
    };
  }

  function syncRowDerivedCells(tr, status, updatedBy) {
    const statusCell = tr.querySelector('.status-cell');
    if (statusCell) {
      const cls = status === 'Invoiced' ? 'status-pill--invoiced' : 'status-pill--pending';
      const icon = status === 'Invoiced' ? '&#10003;' : '&#9888;';
      statusCell.innerHTML =
        '<span class="status-pill ' + cls + '">' + icon + ' ' + C.escapeHtml(status) + '</span>';
    }
    const updCell = tr.querySelector('.updated-by-cell');
    if (updCell) {
      updCell.innerHTML = updatedBy
        ? renderUserPill(updatedBy)
        : '<span class="muted-text">&mdash;</span>';
    }
  }

  function updateUnsavedUi() {
    const count = state.pendingInlineEdits.size;
    if (els.unsavedCountBadge) {
      els.unsavedCountBadge.textContent = count + ' unsaved';
      els.unsavedCountBadge.classList.toggle('hidden', count === 0);
    }
    if (els.saveChangesBtn) {
      els.saveChangesBtn.disabled = count === 0 || state.isSavingInline;
      els.saveChangesBtn.classList.toggle('btn-save--dirty', count > 0);
      els.saveChangesBtn.textContent =
        count > 0 ? 'Save (' + count + ')' : 'Save';
    }
    if (!state.isSavingInline && count > 0) {
      setSaveBadge(
        'saving',
        count + (count === 1 ? ' unsaved change' : ' unsaved changes') + ' — Click Save'
      );
    }
  }

  function handleInlineInput(evt) {
    const input = evt.target;
    if (!input.classList.contains('cell-input')) return;
    const tr = input.closest('tr');
    if (!tr) return;
    const dNo = tr.dataset.dno;
    if (!dNo) return;

    const rec = findRecordByDNo(dNo);
    if (!rec) return;

    const live = readRowInputs(tr);
    const dNoKey = rec.dNo.toLowerCase();
    const expectedStatus = C.computeStatus(live.invoiceNo, live.invDate);
    const isDirty =
      live.invoiceNo !== rec.invoiceNo ||
      live.invDate !== rec.invDate ||
      live.remarks !== rec.remarks ||
      rec.status !== expectedStatus;

    if (isDirty) {
      state.pendingInlineEdits.set(dNoKey, {
        dNo: rec.dNo,
        invoiceNo: live.invoiceNo,
        invDate: live.invDate,
        remarks: live.remarks
      });
      tr.classList.add('row--dirty');
      const hasAnyEntry = live.invoiceNo !== '' || live.invDate !== '' || live.remarks !== '';
      syncRowDerivedCells(tr, expectedStatus, hasAnyPendingOrUser(hasAnyEntry));
    } else {
      state.pendingInlineEdits.delete(dNoKey);
      tr.classList.remove('row--dirty');
      syncRowDerivedCells(tr, rec.status, rec.updatedBy);
      if (state.pendingInlineEdits.size === 0) {
        setSaveBadge('idle', 'Ready');
      }
    }

    updateUnsavedUi();
  }

  function hasAnyPendingOrUser(hasAnyEntry) {
    return hasAnyEntry ? (state.user ? state.user.userName : '') : '';
  }

  async function handleSaveChanges() {
    if (state.pendingInlineEdits.size === 0 || state.isSavingInline) {
      return;
    }

    const entries = Array.from(state.pendingInlineEdits.entries());
    const updates = entries.map(function (pair) {
      return pair[1];
    });

    state.isSavingInline = true;
    if (els.saveChangesBtn) {
      els.saveChangesBtn.disabled = true;
      els.saveChangesBtn.textContent = 'Saving...';
    }
    setSaveBadge('saving', 'Saving ' + updates.length + ' row(s)...');

    try {
      const res = await API.callApi('updateRow', {
        userName: state.user.userName,
        updates: updates
      });

      const serverList = Array.isArray(res.updatedRecords) ? res.updatedRecords : [];
      const serverKeys = new Set(
        serverList.map(function (u) {
          return String(u.dNo || '').trim().toLowerCase();
        })
      );

      // Clear only rows whose pending snapshot wasn't modified further while request was in flight
      entries.forEach(function (pair) {
        const k = pair[0];
        const sentObj = pair[1];
        if (state.pendingInlineEdits.get(k) === sentObj) {
          state.pendingInlineEdits.delete(k);
          if (!serverKeys.has(k)) {
            const localRec = findRecordByDNo(sentObj.dNo);
            if (localRec) {
              const hasAny = sentObj.invoiceNo !== '' || sentObj.invDate !== '' || sentObj.remarks !== '';
              serverList.push(
                Object.assign({}, localRec, {
                  invoiceNo: sentObj.invoiceNo,
                  invDate: sentObj.invDate,
                  remarks: sentObj.remarks,
                  status: C.computeStatus(sentObj.invoiceNo, sentObj.invDate),
                  updatedBy: hasAny ? state.user.userName : '',
                  updatedDate: hasAny ? C.getTodaySgtIso() : ''
                })
              );
            }
          }
        }
      });

      mergeUpdatedRecords(serverList);
      renderApplicationTable();

      const savedCount = res.updatedCount !== undefined ? res.updatedCount : serverList.length;
      if (state.pendingInlineEdits.size === 0) {
        setSaveBadge('saved', 'Saved ' + savedCount + ' row(s) ✓');
      }
      showToast('Saved ' + savedCount + ' row(s) to DPRS SHEET.', 'success');
    } catch (err) {
      setSaveBadge('error', 'Save failed');
      showToast('Save failed: ' + (err.message || 'Unknown error'), 'error');
    } finally {
      state.isSavingInline = false;
      updateUnsavedUi();
    }
  }

  function findRecordByDNo(dNo) {
    const needle = String(dNo || '').trim().toLowerCase();
    for (let i = 0; i < state.records.length; i++) {
      if (state.records[i].dNo.toLowerCase() === needle) {
        return state.records[i];
      }
    }
    return null;
  }

  function mergeUpdatedRecords(updatedList) {
    if (!Array.isArray(updatedList) || updatedList.length === 0) return;
    const map = new Map();
    state.records.forEach(function (r, idx) {
      map.set(r.dNo.toLowerCase(), idx);
    });
    const rowByDNo = new Map();
    if (els.dprsTableBody) {
      const rows = els.dprsTableBody.querySelectorAll('tr[data-dno]');
      for (let i = 0; i < rows.length; i++) {
        rowByDNo.set(String(rows[i].dataset.dno || '').trim().toLowerCase(), rows[i]);
      }
    }
    updatedList.forEach(function (u) {
      const norm = normalizeRecord(u);
      const key = norm.dNo.toLowerCase();
      if (map.has(key)) {
        state.records[map.get(key)] = norm;
      }
      const tr = rowByDNo.get(key);
      if (tr && !state.pendingInlineEdits.has(key)) {
        tr.classList.remove('row--dirty');
        const invNoEl = tr.querySelector('input[data-field="invoiceNo"]');
        const invDateEl = tr.querySelector('input[data-field="invDate"]');
        const remarksEl = tr.querySelector('input[data-field="remarks"]');
        if (invNoEl && document.activeElement !== invNoEl) {
          invNoEl.value = norm.invoiceNo;
        }
        if (invDateEl && document.activeElement !== invDateEl) {
          invDateEl.value = C.dmyToIso(norm.invDate);
        }
        if (remarksEl && document.activeElement !== remarksEl) {
          remarksEl.value = norm.remarks;
        }
        syncRowDerivedCells(tr, norm.status, norm.updatedBy);
      }
    });
  }

  // =========================================================================
  // EXCEL UPLOAD & ONEDRIVE SYNC
  // =========================================================================

  async function handleExcelFileUpload(evt) {
    const file = evt.target.files && evt.target.files[0];
    evt.target.value = '';
    if (!file) return;

    setSaveBadge('saving', 'Analyzing Excel sheets...');
    els.syncSummaryText.textContent = 'Parsing ' + file.name + '...';

    try {
      const parsed = await EXCEL.parseExcelFile(file);
      const breakdownStr = parsed.breakdown
        .map(function (b) {
          return b.sheet + ': ' + b.rows;
        })
        .join(', ');

      setSaveBadge('saving', 'Saving ' + parsed.totalParsed + ' rows to DPRS SHEET...');

      // Chunk very large uploads (> 3500 rows) to stay snappy over Apps Script POST
      const chunkSize = 3500;
      let latestRes = null;
      let totalAdded = 0;
      let totalUpdated = 0;
      let totalUnchanged = 0;

      for (let i = 0; i < parsed.rows.length; i += chunkSize) {
        const chunk = parsed.rows.slice(i, i + chunkSize);
        latestRes = await API.callApi('importExcelRows', {
          userName: state.user.userName,
          fileName: file.name,
          rows: chunk
        });
        totalAdded += latestRes.added || 0;
        totalUpdated += latestRes.updated || 0;
        totalUnchanged += latestRes.unchanged || 0;
      }

      if (latestRes && latestRes.records) {
        applyRecordsAndMeta(latestRes.records, null);
      } else {
        await loadAppData();
      }

      const msg =
        'Excel matched (' +
        breakdownStr +
        ') — Added: ' +
        totalAdded +
        ', Updated: ' +
        totalUpdated +
        ', Unchanged: ' +
        totalUnchanged;
      els.syncSummaryText.textContent = msg;
      setSaveBadge('saved', 'Excel imported ✓');
      showToast(msg, 'success');
    } catch (err) {
      setSaveBadge('error', 'Import failed');
      els.syncSummaryText.textContent = '';
      showToast(err.message || 'Excel upload failed.', 'error');
    }
  }

  async function handleOneDriveRefresh() {
    if (!(await confirmAndSaveIfDirty('refreshing OneDrive'))) return;
    els.refreshOneDriveBtn.disabled = true;
    els.refreshOneDriveBtn.textContent = 'Syncing OneDrive...';
    setSaveBadge('saving', 'Fetching OneDrive workbooks...');

    try {
      const res = await API.callApi('syncFromOneDrive', { userName: state.user.userName });
      if (res.records) {
        applyRecordsAndMeta(res.records, null);
      } else {
        await loadAppData();
      }
      const msg =
        'OneDrive synced — Added: ' +
        (res.added || 0) +
        ', Updated: ' +
        (res.updated || 0) +
        ', Unchanged: ' +
        (res.unchanged || 0);
      els.syncSummaryText.textContent = msg;
      setSaveBadge('saved', 'OneDrive synced ✓');
      showToast(msg, 'success');
      if (Array.isArray(res.warnings) && res.warnings.length > 0) {
        showToast('Some links reported warnings: ' + res.warnings.join('; '), 'warning');
      }
    } catch (err) {
      setSaveBadge('error', 'Sync failed');
      showToast(err.message || 'OneDrive refresh failed.', 'error');
    } finally {
      els.refreshOneDriveBtn.disabled = false;
      els.refreshOneDriveBtn.innerHTML = '&#8635; Refresh OneDrive Data';
    }
  }

  function handleAppDownloadExcel() {
    const hasSelection = state.selectedDNos.size > 0;
    const rows = hasSelection
      ? state.records.filter(function (r) {
          return state.selectedDNos.has(r.dNo);
        })
      : getFilteredAppRecords();

    if (rows.length === 0) {
      showToast('No records available to download.', 'warning');
      return;
    }

    try {
      const prefix = hasSelection
        ? 'TTI_DPRS_Selected'
        : state.appFilters.dept
          ? 'TTI_DPRS_' + state.appFilters.dept
          : 'TTI_DPRS_Filtered';
      const result = EXCEL.exportRecordsToExcel(rows, {
        filePrefix: prefix,
        sheetName: 'DPRS Data'
      });
      showToast(
        'Downloaded Excel with ' +
          result.rowCount.toLocaleString() +
          (hasSelection ? ' selected' : '') +
          ' rows (' +
          result.fileName +
          ').',
        'success'
      );
    } catch (err) {
      showToast(err.message || 'Could not generate Excel file.', 'error');
    }
  }

  // =========================================================================
  // DASHBOARD VIEW
  // =========================================================================

  async function loadDashboardData(manualRefresh) {
    if (els.dashRefreshBtn) {
      els.dashRefreshBtn.disabled = true;
      els.dashRefreshBtn.textContent = 'Refreshing...';
    }
    try {
      const res = await API.callApi('getDashboardData', { userName: state.user.userName });
      state.records = (res.records || []).map(normalizeRecord);
      state.logs = res.logs || [];
      if (res.adminEmail !== undefined) {
        state.meta.adminEmail = res.adminEmail;
      }
      rebuildUserColorMap();
      populateDeptDropdowns();
      populateDashUpdatedByDropdown();
      renderDashboard();
      if (manualRefresh) {
        showToast(
          'Dashboard refreshed (' + state.records.length.toLocaleString() + ' records).',
          'success'
        );
      }
    } catch (err) {
      showToast(err.message || 'Failed to load dashboard data.', 'error');
    } finally {
      if (els.dashRefreshBtn) {
        els.dashRefreshBtn.disabled = false;
        els.dashRefreshBtn.innerHTML = '&#8635; Refresh';
      }
    }
  }

  function populateDashUpdatedByDropdown() {
    const users = Array.from(
      new Set(
        state.records
          .map(function (r) {
            return r.updatedBy;
          })
          .concat(
            state.logs
              .map(function (l) {
                return l.userName;
              })
              .filter(function (n) {
                return n && n !== 'SYSTEM';
              })
          )
          .filter(Boolean)
      )
    ).sort();

    const prev = els.dashUpdatedByFilter.value;
    els.dashUpdatedByFilter.innerHTML = '<option value="">All Users</option>';
    users.forEach(function (u) {
      const opt = document.createElement('option');
      opt.value = u;
      opt.textContent = u;
      els.dashUpdatedByFilter.appendChild(opt);
    });
    if (users.indexOf(prev) !== -1) {
      els.dashUpdatedByFilter.value = prev;
    }
  }

  const MONTH_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

  function matchesTsFilter(r, tsFilter, todaySgtIso) {
    const hasTs = Boolean(String(r.tsNo || '').trim());
    if (tsFilter === 'collected_today') {
      return r.importedDate === todaySgtIso;
    }
    if (tsFilter === 'uncollected') {
      return !hasTs;
    }
    if (tsFilter === 'collected') {
      return hasTs;
    }
    return true;
  }

  function getDashFilteredState() {
    const todaySgtIso = C.getTodaySgtIso();
    // Base records filtered by From Date, To Date, Dept (without Updated By so user summary shows all users in range)
    const baseRecords = filterRecords(state.records, {
      fromDate: state.dashFilters.fromDate,
      toDate: state.dashFilters.toDate,
      dept: state.dashFilters.dept
    });

    // User-filtered subset prior to Timesheet Option so top summary cards stay visible and clickable
    const userBaseRecords = state.dashFilters.updatedBy
      ? baseRecords.filter(function (r) {
          return r.updatedBy.toLowerCase() === state.dashFilters.updatedBy.toLowerCase();
        })
      : baseRecords;

    const tsFilter = state.dashFilters.tsFilter || '';
    const kpiRecords = tsFilter
      ? userBaseRecords.filter(function (r) {
          return matchesTsFilter(r, tsFilter, todaySgtIso);
        })
      : userBaseRecords;

    const updatedRows =
      tsFilter || state.dashFilters.updatedBy
        ? kpiRecords
        : kpiRecords.filter(function (r) {
            return Boolean(r.updatedBy);
          });

    return {
      todaySgtIso: todaySgtIso,
      tsFilter: tsFilter,
      baseRecords: baseRecords,
      userBaseRecords: userBaseRecords,
      kpiRecords: kpiRecords,
      updatedRows: updatedRows
    };
  }

  function renderDashboard() {
    const dashData = getDashFilteredState();
    const baseRecords = dashData.baseRecords;
    const userBaseRecords = dashData.userBaseRecords;
    const kpiRecords = dashData.kpiRecords;

    const total = kpiRecords.length;
    let invoiced = 0;
    let notInvoiced = 0;
    let remarksCount = 0;
    let updatedRowsCount = 0;

    kpiRecords.forEach(function (r) {
      if (r.status === 'Invoiced') invoiced++;
      else notInvoiced++;
      if (r.remarks) remarksCount++;
      if (r.updatedBy) updatedRowsCount++;
    });

    let collectedTodayCount = 0;
    let collectedTodayWithTs = 0;
    let uncollectedCount = 0;
    userBaseRecords.forEach(function (r) {
      const hasTs = Boolean(String(r.tsNo || '').trim());
      if (!hasTs) {
        uncollectedCount++;
      }
      if (r.importedDate === dashData.todaySgtIso) {
        collectedTodayCount++;
        if (hasTs) collectedTodayWithTs++;
      }
    });

    const invPct = total > 0 ? Math.round((invoiced / total) * 100) : 0;
    const pendPct = total > 0 ? 100 - invPct : 0;

    const tsModeLabel =
      dashData.tsFilter === 'collected_today'
        ? ' • Collected Today'
        : dashData.tsFilter === 'uncollected'
          ? ' • Uncollected TS'
          : dashData.tsFilter === 'collected'
            ? ' • Collected TS'
            : '';

    els.kpiTotal.textContent = total.toLocaleString();
    els.kpiDeptSub.textContent =
      (state.dashFilters.dept || 'All departments') +
      (state.dashFilters.updatedBy ? ' • User: ' + state.dashFilters.updatedBy : '') +
      tsModeLabel;
    els.kpiInvoiced.textContent = invoiced.toLocaleString();
    els.kpiInvoicedBar.style.width = invPct + '%';
    els.kpiInvoicedPct.textContent = invPct + '% completed';
    els.kpiNotInvoiced.textContent = notInvoiced.toLocaleString();
    els.kpiNotInvoicedBar.style.width = pendPct + '%';
    els.kpiNotInvoicedPct.textContent = pendPct + '% pending';
    els.kpiRemarks.textContent = remarksCount.toLocaleString();
    els.kpiUpdatedRowsSub.textContent = updatedRowsCount.toLocaleString() + ' rows updated by users';

    const todayDmy = C.isoToDmy(dashData.todaySgtIso);
    els.kpiCollectedToday.textContent = collectedTodayCount.toLocaleString();
    els.kpiCollectedTodaySub.textContent =
      collectedTodayCount > 0
        ? todayDmy + ' (' + collectedTodayWithTs.toLocaleString() + ' w/ TS No) • Click to view'
        : 'No new Excel / OneDrive upload today (' + todayDmy + ')';

    els.kpiUncollected.textContent = uncollectedCount.toLocaleString();
    els.kpiUncollectedSub.textContent =
      uncollectedCount > 0
        ? 'Empty TS No rows • Click to view'
        : 'All rows have TS No';

    els.kpiCollectedTodayCard.classList.toggle(
      'kpi-card--active',
      dashData.tsFilter === 'collected_today'
    );
    els.kpiUncollectedCard.classList.toggle(
      'kpi-card--active',
      dashData.tsFilter === 'uncollected'
    );

    renderDeptBreakdown(kpiRecords);
    renderUpdatedBySummary(baseRecords);
    renderDailyActivitySummary();
    renderDashIndividualRows(dashData);
  }

  function renderDeptBreakdown(records) {
    const map = new Map();
    records.forEach(function (r) {
      const dept = r.dept || 'Other';
      if (!map.has(dept)) {
        map.set(dept, {
          dept: dept,
          total: 0,
          invoiced: 0,
          notInvoiced: 0,
          uncollected: 0,
          pendingMonths: new Map()
        });
      }
      const item = map.get(dept);
      item.total++;
      const isUncollected = !String(r.tsNo || '').trim();
      if (isUncollected) {
        item.uncollected++;
      }
      if (r.status === 'Invoiced') {
        item.invoiced++;
      } else {
        item.notInvoiced++;
      }

      if (isUncollected) {
        const iso = C.dmyToIso(r.date);
        if (iso && /^\d{4}-\d{2}-\d{2}$/.test(iso)) {
          const ym = iso.slice(0, 7);
          const monthIdx = Number(iso.slice(5, 7)) - 1;
          const label = (MONTH_SHORT[monthIdx] || iso.slice(5, 7)) + ' ' + iso.slice(0, 4);
          if (!item.pendingMonths.has(ym)) {
            item.pendingMonths.set(ym, { key: ym, label: label, count: 0 });
          }
          item.pendingMonths.get(ym).count++;
        }
      }
    });

    const rows = Array.from(map.values()).sort(function (a, b) {
      return a.dept.localeCompare(b.dept);
    });

    if (rows.length === 0) {
      els.deptBreakdownBody.innerHTML =
        '<tr><td colspan="5" class="empty-cell">No records in selected filter range.</td></tr>';
      return;
    }

    els.deptBreakdownBody.innerHTML = rows
      .map(function (d) {
        const pct = d.total > 0 ? Math.round((d.invoiced / d.total) * 100) : 0;
        const months = Array.from(d.pendingMonths.values()).sort(function (a, b) {
          return a.key.localeCompare(b.key);
        });
        const monthsHtml =
          months.length > 0
            ? '<div class="pending-months-wrap">' +
              months
                .map(function (m) {
                  return (
                    '<span class="pending-month-pill" title="' +
                    C.escapeHtml(m.count + ' uncollected in ' + m.label) +
                    '">' +
                    C.escapeHtml(m.label) +
                    ' (' +
                    m.count +
                    ')</span>'
                  );
                })
                .join('') +
              '</div>'
            : '<span class="muted-text">&mdash;</span>';

        return (
          '<tr>' +
          '<td><span class="dept-badge">' + C.escapeHtml(d.dept) + '</span></td>' +
          '<td class="num">' + d.total.toLocaleString() + '</td>' +
          '<td class="num" style="' +
          (d.uncollected > 0 ? 'color:#b45309;font-weight:700' : 'color:var(--text-muted)') +
          '">' +
          d.uncollected.toLocaleString() +
          '</td>' +
          '<td>' + monthsHtml + '</td>' +
          '<td>' +
          '<div class="mini-bar-wrap">' +
          '<div class="mini-bar-track"><div class="mini-bar-fill" style="width:' + pct + '%"></div></div>' +
          '<span>' + pct + '%</span>' +
          '</div>' +
          '</td>' +
          '</tr>'
        );
      })
      .join('');
  }

  function computeUpdatedBySummary(baseRecords) {
    const map = new Map();
    baseRecords.forEach(function (r) {
      if (!r.updatedBy) return;
      const key = r.updatedBy;
      if (!map.has(key)) {
        map.set(key, {
          userName: key,
          rows: 0,
          uniqueDNos: new Set(),
          uniqueInvoices: new Set(),
          invNoCount: 0,
          invDateCount: 0,
          remarksCount: 0
        });
      }
      const item = map.get(key);
      item.rows++;
      const dKey = String(r.dNo || '').trim().toLowerCase();
      if (dKey) {
        item.uniqueDNos.add(dKey);
      }
      const invKey = String(r.invoiceNo || '').trim().toLowerCase();
      if (invKey) {
        item.uniqueInvoices.add(invKey);
      }
      if (r.invoiceNo) item.invNoCount++;
      if (r.invDate) item.invDateCount++;
      if (r.remarks) item.remarksCount++;
    });

    return Array.from(map.values())
      .map(function (item) {
        return {
          userName: item.userName,
          rows: item.rows,
          timesheets: item.uniqueDNos.size,
          invoices: item.uniqueInvoices.size,
          invNoCount: item.invNoCount,
          invDateCount: item.invDateCount,
          remarksCount: item.remarksCount
        };
      })
      .sort(function (a, b) {
        if (b.timesheets !== a.timesheets) return b.timesheets - a.timesheets;
        return b.rows - a.rows;
      });
  }

  function renderUpdatedBySummary(baseRecords) {
    const list = computeUpdatedBySummary(baseRecords);

    if (list.length === 0) {
      els.updatedBySummaryBody.innerHTML =
        '<tr><td colspan="6" class="empty-cell">No user edits recorded in this date range yet.</td></tr>';
      return;
    }

    els.updatedBySummaryBody.innerHTML = list
      .map(function (u) {
        const isActive =
          state.dashFilters.updatedBy &&
          state.dashFilters.updatedBy.toLowerCase() === u.userName.toLowerCase();
        return (
          '<tr class="clickable-row' +
          (isActive ? ' active-user-row' : '') +
          '" data-user="' +
          C.escapeHtml(u.userName) +
          '">' +
          '<td>' + renderUserPill(u.userName) + '</td>' +
          '<td class="num" style="color:var(--primary);font-weight:700">' + u.timesheets.toLocaleString() + '</td>' +
          '<td class="num" style="color:var(--green-text);font-weight:700">' + u.invoices.toLocaleString() + '</td>' +
          '<td class="num">' + u.invNoCount.toLocaleString() + '</td>' +
          '<td class="num">' + u.invDateCount.toLocaleString() + '</td>' +
          '<td class="num">' + u.remarksCount.toLocaleString() + '</td>' +
          '</tr>'
        );
      })
      .join('');
  }

  function getTzShortCode(tz) {
    if (tz === 'Asia/Kolkata') return 'IST';
    if (tz === 'Asia/Muscat') return 'GST';
    return 'SGT';
  }

  function getUserInitials(name) {
    const clean = String(name || '').trim();
    if (!clean) return 'U';
    const words = clean.split(/\s+/).filter(Boolean);
    if (words.length >= 2) {
      return (words[0].charAt(0) + words[1].charAt(0)).toUpperCase();
    }
    return clean.slice(0, 2).toUpperCase();
  }

  function renderDailyActivitySummary() {
    const activeTz = state.dashFilters.dailyTz || 'Asia/Singapore';
    const tzShort = getTzShortCode(activeTz);
    const specificDate = (state.dashFilters.dailyDate || '').trim();
    const fromIso = state.dashFilters.fromDate;
    const toIso = state.dashFilters.toDate;
    const selectedDept = (state.dashFilters.dept || '').trim().toUpperCase();
    const selectedUser = (state.dashFilters.updatedBy || '').trim().toLowerCase();

    const dateLabel = specificDate
      ? C.isoToDmy(specificDate) + ' (' + tzShort + ')'
      : 'All Dates (' + tzShort + ')';

    const editDateByDNoAndUser = {};
    const editDateByDNo = {};
    const userGroups = new Map();

    function dateMatchesFilter(dateKey) {
      if (!dateKey) return false;
      if (specificDate) return dateKey === specificDate;
      if (fromIso && dateKey < fromIso) return false;
      if (toIso && dateKey > toIso) return false;
      return true;
    }

    // 1. Gather edit dates per D No converted into active timezone (India/Singapore/Oman)
    state.logs.forEach(function (log) {
      if (!log.dateSgt || log.userName === 'SYSTEM') return;
      if (log.action !== 'LOGIN' && log.dNo) {
        const logDateInTz = C.sgtTimestampToIsoInTz(log.timestamp, activeTz, log.dateSgt);
        const dKey = String(log.dNo).trim().toLowerCase();
        editDateByDNo[dKey] = logDateInTz;
        editDateByDNoAndUser[dKey + '::' + log.userName.toLowerCase()] = logDateInTz;
      }
    });

    // 2. Count Timesheets Covered (unique D No values) and Invoices Generated (unique Invoice No)
    const todayIso = C.getTodayIsoInTz(activeTz);
    state.records.forEach(function (rec) {
      if (!rec.updatedBy) return;
      if (selectedDept && rec.dept.toUpperCase() !== selectedDept) return;
      if (selectedUser && rec.updatedBy.toLowerCase() !== selectedUser) return;

      const dKey = String(rec.dNo || '').trim().toLowerCase();
      if (!dKey) return;

      const uKey = rec.updatedBy.toLowerCase();
      const recDate =
        editDateByDNoAndUser[dKey + '::' + uKey] ||
        editDateByDNo[dKey] ||
        rec.updatedDate ||
        todayIso;

      if (!dateMatchesFilter(recDate)) return;

      if (!userGroups.has(uKey)) {
        userGroups.set(uKey, {
          userName: rec.updatedBy,
          uniqueDNos: new Set(),
          uniqueInvoices: new Set()
        });
      }
      const g = userGroups.get(uKey);
      g.uniqueDNos.add(dKey);

      const invKey = String(rec.invoiceNo || '').trim().toLowerCase();
      if (invKey) {
        g.uniqueInvoices.add(invKey);
      }
    });

    const list = Array.from(userGroups.values())
      .map(function (g) {
        return {
          userName: g.userName,
          timesheetsCovered: g.uniqueDNos.size,
          uniqueInvoices: g.uniqueInvoices
        };
      })
      .sort(function (a, b) {
        if (b.timesheetsCovered !== a.timesheetsCovered) {
          return b.timesheetsCovered - a.timesheetsCovered;
        }
        const invDiff = b.uniqueInvoices.size - a.uniqueInvoices.size;
        if (invDiff !== 0) return invDiff;
        return a.userName.localeCompare(b.userName);
      });

    if (list.length === 0) {
      els.dailyDateHeader.textContent = dateLabel;
      els.dailyActivityBody.innerHTML =
        '<div class="daily-cards-empty">' +
        (specificDate
          ? 'No timesheet entries recorded on ' + C.escapeHtml(C.isoToDmy(specificDate)) + ' (' + C.escapeHtml(tzShort) + ').'
          : 'No timesheet entries found for the selected filter.') +
        '</div>';
      return;
    }

    let totalCovered = 0;
    let totalGenerated = 0;

    els.dailyActivityBody.innerHTML = list
      .map(function (g) {
        const invCount = g.uniqueInvoices.size;
        totalCovered += g.timesheetsCovered;
        totalGenerated += invCount;
        const idx = getUserColorIndex(g.userName);
        const initials = getUserInitials(g.userName);
        const isActive =
          state.dashFilters.updatedBy &&
          state.dashFilters.updatedBy.toLowerCase() === g.userName.toLowerCase();
        const roleLine =
          'Accounts Executive' + (specificDate ? ' • ' + C.isoToDmy(specificDate) : '');

        return (
          '<div class="daily-user-card' +
          (isActive ? ' daily-user-card--active' : '') +
          '" data-user="' +
          C.escapeHtml(g.userName) +
          '" role="button" tabindex="0" title="Click to inspect rows by ' +
          C.escapeHtml(g.userName) +
          '">' +
          '<div class="daily-user-head">' +
          '<span class="daily-avatar daily-avatar--' + idx + '">' + C.escapeHtml(initials) + '</span>' +
          '<div class="daily-user-meta">' +
          '<span class="daily-user-name">' + C.escapeHtml(g.userName) + '</span>' +
          '<span class="daily-user-role">' + C.escapeHtml(roleLine) + '</span>' +
          '</div>' +
          '</div>' +
          '<div class="daily-metrics-grid">' +
          '<div class="daily-metric-box">' +
          '<span class="daily-metric-label">Timesheets</span>' +
          '<span class="daily-metric-value">' + g.timesheetsCovered.toLocaleString() + '</span>' +
          '<span class="daily-metric-sub daily-metric-sub--covered">Covered</span>' +
          '</div>' +
          '<div class="daily-metric-box">' +
          '<span class="daily-metric-label">Invoices</span>' +
          '<span class="daily-metric-value daily-metric-value--invoices">' + invCount.toLocaleString() + '</span>' +
          '<span class="daily-metric-sub daily-metric-sub--generated">Generated</span>' +
          '</div>' +
          '</div>' +
          '</div>'
        );
      })
      .join('');

    els.dailyDateHeader.textContent =
      dateLabel +
      ' — Total: ' +
      totalCovered.toLocaleString() +
      ' Timesheets Covered, ' +
      totalGenerated.toLocaleString() +
      ' Invoices Generated';
  }

  function renderDashIndividualRows(dashData) {
    const updatedRows = dashData.updatedRows;
    const tsFilter = dashData.tsFilter;

    if (tsFilter === 'collected_today') {
      els.individualTableTitle.textContent =
        'New Timesheet Collected Today (' + C.isoToDmy(dashData.todaySgtIso) + ')';
      els.individualTableSub.textContent =
        'Showing ' +
        Math.min(updatedRows.length, 250) +
        ' of ' +
        updatedRows.length +
        ' rows uploaded or timesheet-collected today via Excel / OneDrive.';
    } else if (tsFilter === 'uncollected') {
      els.individualTableTitle.textContent = 'Uncollected Timesheets (Empty TS No)';
      els.individualTableSub.textContent =
        'Showing ' +
        Math.min(updatedRows.length, 250) +
        ' of ' +
        updatedRows.length +
        ' uncollected records with empty TS No.';
    } else if (tsFilter === 'collected') {
      els.individualTableTitle.textContent = 'Collected Timesheets (Has TS No)';
      els.individualTableSub.textContent =
        'Showing ' +
        Math.min(updatedRows.length, 250) +
        ' of ' +
        updatedRows.length +
        ' records with TS No present.';
    } else {
      els.individualTableTitle.textContent = state.dashFilters.updatedBy
        ? 'Individual Data — ' + state.dashFilters.updatedBy
        : 'Individual Updated Data (All Users)';
      els.individualTableSub.textContent =
        'Showing ' +
        Math.min(updatedRows.length, 250) +
        ' of ' +
        updatedRows.length +
        ' updated records matching the active Dashboard filters.';
    }

    if (updatedRows.length === 0) {
      els.dashIndividualBody.innerHTML =
        '<tr><td colspan="11" class="empty-cell">No records match this filter.</td></tr>';
      return;
    }

    const slice = updatedRows.slice(0, 250);
    els.dashIndividualBody.innerHTML = slice
      .map(function (r) {
        const cls = r.status === 'Invoiced' ? 'status-pill--invoiced' : 'status-pill--pending';
        return (
          '<tr>' +
          '<td><span class="dept-badge">' + C.escapeHtml(r.dept) + '</span></td>' +
          '<td class="mono-cell">' + C.escapeHtml(r.dNo) + '</td>' +
          '<td class="mono-cell">' + C.escapeHtml(r.tsNo) + '</td>' +
          '<td class="mono-cell">' + C.escapeHtml(r.date) + '</td>' +
          '<td>' + C.escapeHtml(r.client) + '</td>' +
          '<td>' + C.escapeHtml(r.testMethod) + '</td>' +
          '<td class="mono-cell">' + C.escapeHtml(r.invoiceNo) + '</td>' +
          '<td class="mono-cell">' + C.escapeHtml(r.invDate) + '</td>' +
          '<td><span class="status-pill ' + cls + '">' + C.escapeHtml(r.status) + '</span></td>' +
          '<td>' + C.escapeHtml(r.remarks) + '</td>' +
          '<td>' + renderUserPill(r.updatedBy) + '</td>' +
          '</tr>'
        );
      })
      .join('');
  }

  function handleDashDownloadExcel() {
    const dashData = getDashFilteredState();
    const updatedRows = dashData.updatedRows;
    if (updatedRows.length === 0) {
      showToast('No records match the active Dashboard filters.', 'warning');
      return;
    }

    try {
      const summaryRows = computeUpdatedBySummary(dashData.baseRecords).filter(function (u) {
        return (
          !state.dashFilters.updatedBy ||
          u.userName.toLowerCase() === state.dashFilters.updatedBy.toLowerCase()
        );
      });
      const prefix =
        dashData.tsFilter === 'collected_today'
          ? 'TTI_Collected_Today'
          : dashData.tsFilter === 'uncollected'
            ? 'TTI_Uncollected_Timesheets'
            : dashData.tsFilter === 'collected'
              ? 'TTI_Collected_Timesheets'
              : state.dashFilters.updatedBy
                ? 'TTI_Updated_' + state.dashFilters.updatedBy
                : state.dashFilters.dept
                  ? 'TTI_Dashboard_' + state.dashFilters.dept
                  : 'TTI_Dashboard_Updated';
      const result = EXCEL.exportRecordsToExcel(updatedRows, {
        filePrefix: prefix,
        sheetName:
          dashData.tsFilter === 'collected_today'
            ? 'Collected Today'
            : dashData.tsFilter === 'uncollected'
              ? 'Uncollected TS'
              : 'Updated Data',
        summaryRows: dashData.tsFilter ? [] : summaryRows
      });
      showToast(
        'Downloaded Excel with ' +
          result.rowCount.toLocaleString() +
          ' rows (' +
          result.fileName +
          ').',
        'success'
      );
    } catch (err) {
      showToast(err.message || 'Could not generate Excel file.', 'error');
    }
  }

  async function handleSendSummaryNow() {
    els.sendSummaryNowBtn.disabled = true;
    els.sendSummaryNowBtn.textContent = 'Sending...';
    try {
      const activeTz = state.dashFilters.dailyTz || 'Asia/Singapore';
      const targetDate = (state.dashFilters.dailyDate || '').trim() || C.getTodayIsoInTz(activeTz);
      const res = await API.callApi('sendDailySummaryNow', {
        userName: state.user.userName,
        targetDateSgt: targetDate,
        timeZone: activeTz,
        summaryOnly: true
      });
      const dateLabel = res.displayDate || res.dateSgt;
      showToast(
        'Daily User Entry Summary sent to ' + res.sentTo + ' for ' + dateLabel + '.',
        'success'
      );
    } catch (err) {
      showToast(err.message || 'Could not send daily email.', 'error');
    } finally {
      els.sendSummaryNowBtn.disabled = false;
      els.sendSummaryNowBtn.innerHTML = '&#9993; Send Daily Summary Email Now';
    }
  }

  // =========================================================================
  // CHANGE PASSWORD & FORGOT PASSWORD MODALS
  // =========================================================================

  function openChangePasswordModal() {
    els.cpError.classList.add('hidden');
    els.cpUserId.value = els.loginUserId.value.trim();
    els.cpOldPassword.value = '';
    els.cpNewPassword.value = '';
    els.cpConfirmPassword.value = '';
    resetPasswordFieldTypes(els.changePwModal);
    els.changePwModal.classList.remove('hidden');
    if (els.cpUserId.value) {
      els.cpOldPassword.focus();
    } else {
      els.cpUserId.focus();
    }
  }

  function closeChangePasswordModal() {
    els.changePwModal.classList.add('hidden');
  }

  function openForgotPasswordModal() {
    els.fpError.classList.add('hidden');
    els.fpSuccess.classList.add('hidden');
    els.fpUserId.value = els.loginUserId.value.trim();
    els.forgotPwModal.classList.remove('hidden');
    els.fpUserId.focus();
  }

  function closeForgotPasswordModal() {
    els.forgotPwModal.classList.add('hidden');
  }

  function resetPasswordFieldTypes(containerEl) {
    containerEl.querySelectorAll('.pw-eye-btn').forEach(function (btn) {
      const targetId = btn.dataset.togglePw;
      const input = document.getElementById(targetId);
      if (input) input.type = 'password';
      btn.classList.remove('is-visible');
    });
  }

  async function handleChangePasswordSubmit(evt) {
    evt.preventDefault();
    const userId = els.cpUserId.value.trim();
    const oldPassword = els.cpOldPassword.value;
    const newPassword = els.cpNewPassword.value;
    const confirmPassword = els.cpConfirmPassword.value;

    els.cpError.classList.add('hidden');

    if (!userId || !oldPassword || !newPassword || !confirmPassword) {
      els.cpError.textContent = 'Please fill in all fields.';
      els.cpError.classList.remove('hidden');
      return;
    }
    if (newPassword !== confirmPassword) {
      els.cpError.textContent = 'New password and Confirm password do not match.';
      els.cpError.classList.remove('hidden');
      return;
    }
    if (newPassword === oldPassword) {
      els.cpError.textContent = 'New password must be different from old password.';
      els.cpError.classList.remove('hidden');
      return;
    }

    els.submitChangePwBtn.disabled = true;
    els.submitChangePwBtn.textContent = 'Updating...';
    try {
      const res = await API.callApi('changePassword', {
        userId: userId,
        oldPassword: oldPassword,
        newPassword: newPassword
      });
      closeChangePasswordModal();
      els.loginUserId.value = userId;
      els.loginPassword.value = '';
      showToast(res.message || 'Password updated in TTI APP SHEET.', 'success');
    } catch (err) {
      els.cpError.textContent = err.message || 'Failed to update password.';
      els.cpError.classList.remove('hidden');
    } finally {
      els.submitChangePwBtn.disabled = false;
      els.submitChangePwBtn.textContent = 'Update';
    }
  }

  async function handleForgotPasswordSubmit(evt) {
    evt.preventDefault();
    const userId = els.fpUserId.value.trim();
    els.fpError.classList.add('hidden');
    els.fpSuccess.classList.add('hidden');

    if (!userId) {
      els.fpError.textContent = 'Please enter your User Name or Mail ID.';
      els.fpError.classList.remove('hidden');
      return;
    }

    els.submitForgotPwBtn.disabled = true;
    els.submitForgotPwBtn.textContent = 'Sending...';
    try {
      const res = await API.callApi('forgotPassword', { userId: userId });
      els.fpSuccess.textContent = res.message || 'Password sent to your registered Mail ID.';
      els.fpSuccess.classList.remove('hidden');
      showToast(res.message || 'Password email sent.', 'success');
    } catch (err) {
      els.fpError.textContent = err.message || 'Could not send password email.';
      els.fpError.classList.remove('hidden');
    } finally {
      els.submitForgotPwBtn.disabled = false;
      els.submitForgotPwBtn.textContent = 'Send Password';
    }
  }

  // =========================================================================
  // EVENT BINDINGS & INIT
  // =========================================================================

  function bindEvents() {
    els.loginForm.addEventListener('submit', handleLoginSubmit);
    els.togglePasswordBtn.addEventListener('click', function () {
      const isPw = els.loginPassword.type === 'password';
      els.loginPassword.type = isPw ? 'text' : 'password';
      els.togglePasswordBtn.textContent = isPw ? 'Hide' : 'Show';
    });

    els.openChangePwBtn.addEventListener('click', openChangePasswordModal);
    els.closeChangePwBtn.addEventListener('click', closeChangePasswordModal);
    els.cancelChangePwBtn.addEventListener('click', closeChangePasswordModal);
    els.changePwForm.addEventListener('submit', handleChangePasswordSubmit);

    els.openForgotPwBtn.addEventListener('click', openForgotPasswordModal);
    els.closeForgotPwBtn.addEventListener('click', closeForgotPasswordModal);
    els.cancelForgotPwBtn.addEventListener('click', closeForgotPasswordModal);
    els.forgotPwForm.addEventListener('submit', handleForgotPasswordSubmit);

    document.querySelectorAll('.pw-eye-btn').forEach(function (btn) {
      btn.addEventListener('click', function () {
        const input = document.getElementById(btn.dataset.togglePw);
        if (!input) return;
        const show = input.type === 'password';
        input.type = show ? 'text' : 'password';
        btn.classList.toggle('is-visible', show);
      });
    });

    [els.changePwModal, els.forgotPwModal].forEach(function (modalEl) {
      modalEl.addEventListener('click', function (evt) {
        if (evt.target === modalEl) {
          modalEl.classList.add('hidden');
        }
      });
    });

    els.navDashboardBtn.addEventListener('click', function () {
      switchTab('dashboard');
    });
    els.navApplicationBtn.addEventListener('click', function () {
      switchTab('application');
    });
    els.logoutBtn.addEventListener('click', handleLogout);

    els.refreshOneDriveBtn.addEventListener('click', handleOneDriveRefresh);
    els.excelUploadInput.addEventListener('change', handleExcelFileUpload);
    els.downloadExcelBtn.addEventListener('click', handleAppDownloadExcel);

    // Application Filters
    [
      [els.appFromDate, 'fromDate'],
      [els.appToDate, 'toDate'],
      [els.appDeptFilter, 'dept'],
      [els.appStatusFilter, 'status'],
      [els.appTsNoFilter, 'tsNo'],
      [els.appInvoiceNoFilter, 'invoiceNo'],
      [els.appSearchFilter, 'search']
    ].forEach(function (pair) {
      const inputEl = pair[0];
      const key = pair[1];
      const evtName = inputEl.tagName === 'SELECT' || inputEl.type === 'date' ? 'change' : 'input';
      inputEl.addEventListener(evtName, function () {
        state.appFilters[key] = inputEl.value;
        state.page = 1;
        renderApplicationTable();
      });
    });

    els.appClearFiltersBtn.addEventListener('click', function () {
      state.appFilters = {
        fromDate: '',
        toDate: '',
        dept: '',
        status: '',
        tsNo: '',
        invoiceNo: '',
        search: ''
      };
      els.appFromDate.value = '';
      els.appToDate.value = '';
      els.appDeptFilter.value = '';
      els.appStatusFilter.value = '';
      els.appTsNoFilter.value = '';
      els.appInvoiceNoFilter.value = '';
      els.appSearchFilter.value = '';
      state.page = 1;
      renderApplicationTable();
    });

    // Bulk Selection & Table
    els.selectPageCheckbox.addEventListener('change', handleSelectPageToggle);
    els.selectAllFilteredBtn.addEventListener('click', handleSelectAllFiltered);
    els.clearSelectionBtn.addEventListener('click', handleClearSelection);
    els.bulkProceedBtn.addEventListener('click', handleBulkProceed);
    els.saveChangesBtn.addEventListener('click', handleSaveChanges);

    els.dprsTableBody.addEventListener('change', handleTableCheckboxChange);
    els.dprsTableBody.addEventListener('input', handleInlineInput);
    els.dprsTableBody.addEventListener('change', handleInlineInput);

    global.addEventListener('beforeunload', function (evt) {
      if (state.pendingInlineEdits.size > 0) {
        evt.preventDefault();
        evt.returnValue = '';
      }
    });

    global.addEventListener('keydown', function (evt) {
      if ((evt.ctrlKey || evt.metaKey) && String(evt.key || '').toLowerCase() === 's') {
        if (state.user && state.activeTab === 'application') {
          evt.preventDefault();
          handleSaveChanges();
        }
      }
    });

    // Pagination
    els.pageSizeSelect.addEventListener('change', function () {
      state.pageSize = Number(els.pageSizeSelect.value) || 100;
      state.page = 1;
      renderApplicationTable();
    });
    els.prevPageBtn.addEventListener('click', function () {
      if (state.page > 1) {
        state.page--;
        renderApplicationTable();
      }
    });
    els.nextPageBtn.addEventListener('click', function () {
      state.page++;
      renderApplicationTable();
    });

    // Dashboard Filters & Drilldown
    [
      [els.dashFromDate, 'fromDate'],
      [els.dashToDate, 'toDate'],
      [els.dashDeptFilter, 'dept'],
      [els.dashUpdatedByFilter, 'updatedBy'],
      [els.dashTsStatusFilter, 'tsFilter']
    ].forEach(function (pair) {
      pair[0].addEventListener('change', function () {
        state.dashFilters[pair[1]] = pair[0].value;
        renderDashboard();
      });
    });

    function toggleDashTsMode(mode) {
      state.dashFilters.tsFilter = state.dashFilters.tsFilter === mode ? '' : mode;
      els.dashTsStatusFilter.value = state.dashFilters.tsFilter;
      renderDashboard();
    }

    [
      [els.kpiCollectedTodayCard, 'collected_today'],
      [els.kpiUncollectedCard, 'uncollected']
    ].forEach(function (pair) {
      pair[0].addEventListener('click', function () {
        toggleDashTsMode(pair[1]);
      });
      pair[0].addEventListener('keydown', function (evt) {
        if (evt.key === 'Enter' || evt.key === ' ') {
          evt.preventDefault();
          toggleDashTsMode(pair[1]);
        }
      });
    });

    els.dashResetFiltersBtn.addEventListener('click', function () {
      const tz = state.dashFilters.dailyTz || C.getDefaultTimezone();
      const todayIso = C.getTodayIsoInTz(tz);
      state.dashFilters = {
        fromDate: '',
        toDate: '',
        dept: '',
        updatedBy: '',
        tsFilter: '',
        dailyTz: tz,
        dailyDate: todayIso
      };
      els.dashFromDate.value = '';
      els.dashToDate.value = '';
      els.dashDeptFilter.value = '';
      els.dashUpdatedByFilter.value = '';
      els.dashTsStatusFilter.value = '';
      els.dailyFilterDate.value = todayIso;
      renderDashboard();
    });

    els.dailyTimezoneSelect.addEventListener('change', function () {
      const prevTz = state.dashFilters.dailyTz || 'Asia/Singapore';
      const prevTodayIso = C.getTodayIsoInTz(prevTz);
      const nextTz = els.dailyTimezoneSelect.value || 'Asia/Singapore';
      state.dashFilters.dailyTz = nextTz;
      if (state.dashFilters.dailyDate === prevTodayIso) {
        const nextTodayIso = C.getTodayIsoInTz(nextTz);
        state.dashFilters.dailyDate = nextTodayIso;
        els.dailyFilterDate.value = nextTodayIso;
      }
      renderDailyActivitySummary();
    });

    els.dailyFilterDate.addEventListener('change', function () {
      state.dashFilters.dailyDate = els.dailyFilterDate.value;
      renderDailyActivitySummary();
    });

    els.dailyTodayBtn.addEventListener('click', function () {
      const todayIso = C.getTodayIsoInTz(state.dashFilters.dailyTz);
      els.dailyFilterDate.value = todayIso;
      state.dashFilters.dailyDate = todayIso;
      renderDailyActivitySummary();
    });

    els.dailyClearDateBtn.addEventListener('click', function () {
      els.dailyFilterDate.value = '';
      state.dashFilters.dailyDate = '';
      renderDailyActivitySummary();
    });

    els.updatedBySummaryBody.addEventListener('click', function (evt) {
      const tr = evt.target.closest('tr[data-user]');
      if (!tr) return;
      const clickedUser = tr.dataset.user;
      if (state.dashFilters.updatedBy === clickedUser) {
        state.dashFilters.updatedBy = '';
      } else {
        state.dashFilters.updatedBy = clickedUser;
      }
      els.dashUpdatedByFilter.value = state.dashFilters.updatedBy;
      renderDashboard();
    });

    els.dailyActivityBody.addEventListener('click', function (evt) {
      const card = evt.target.closest('.daily-user-card[data-user]');
      if (!card) return;
      const clickedUser = card.dataset.user;
      state.dashFilters.updatedBy =
        state.dashFilters.updatedBy === clickedUser ? '' : clickedUser;
      els.dashUpdatedByFilter.value = state.dashFilters.updatedBy;
      renderDashboard();
    });
    els.dailyActivityBody.addEventListener('keydown', function (evt) {
      if (evt.key !== 'Enter' && evt.key !== ' ') return;
      const card = evt.target.closest('.daily-user-card[data-user]');
      if (!card) return;
      evt.preventDefault();
      const clickedUser = card.dataset.user;
      state.dashFilters.updatedBy =
        state.dashFilters.updatedBy === clickedUser ? '' : clickedUser;
      els.dashUpdatedByFilter.value = state.dashFilters.updatedBy;
      renderDashboard();
    });

    els.dashDownloadExcelBtn.addEventListener('click', handleDashDownloadExcel);
    els.openFilteredInAppBtn.addEventListener('click', function () {
      state.appFilters.fromDate = state.dashFilters.fromDate;
      state.appFilters.toDate = state.dashFilters.toDate;
      state.appFilters.dept = state.dashFilters.dept;
      state.appFilters.search = state.dashFilters.updatedBy;
      els.appFromDate.value = state.appFilters.fromDate;
      els.appToDate.value = state.appFilters.toDate;
      els.appDeptFilter.value = state.appFilters.dept;
      els.appSearchFilter.value = state.appFilters.search;
      state.page = 1;
      switchTab('application');
    });

    els.dashRefreshBtn.addEventListener('click', function () {
      loadDashboardData(true);
    });
    els.sendSummaryNowBtn.addEventListener('click', handleSendSummaryNow);
    window.addEventListener('resize', syncStickyHeights);
  }

  async function init() {
    cacheElements();
    els.dailyTimezoneSelect.value = state.dashFilters.dailyTz;
    els.dailyFilterDate.value = state.dashFilters.dailyDate;
    bindEvents();
    refreshConnectionIndicators();

    const savedUserRaw = sessionStorage.getItem(C.STORAGE_KEYS.SESSION_USER);
    if (savedUserRaw) {
      try {
        const parsed = JSON.parse(savedUserRaw);
        if (parsed && parsed.userName) {
          state.user = parsed;
          await enterAppShell();
          return;
        }
      } catch (e) {
        sessionStorage.removeItem(C.STORAGE_KEYS.SESSION_USER);
      }
    }
  }

  document.addEventListener('DOMContentLoaded', init);
})(window);
