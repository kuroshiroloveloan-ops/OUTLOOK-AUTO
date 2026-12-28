(() => {
  'use strict';

  const state = {
    view: 'received',
    customerId: null,
    customerName: '',
    searchQuery: '',
    searchScope: 'all',
    filterSender: '',
    filterRecipient: '',
    filterDirection: '',
    filterAttachment: '',
    advFiltersOpen: false,
    custActionsMenuOpen: false,
    dateFrom: '',
    dateTo: '',
    emails: [],
    selectedEmailId: null,
    currentEmail: null,
    currentThreadEmails: [],
    groupThreads: true,
    threadOrderAsc: true,
    detailTab: 'mail',
    taskStatusFilter: 'open',
    currentDetailAttachments: [],
    checkedEmailIds: new Set(),
    checkedGalleryAttIds: new Set(),
    checkedDetailAttIds: new Set(),
    customers: [],
    templates: [],
    tasks: [],
    attachmentsGallery: [],
    onboardingConnector: 'classic_com',
    discoveredFolders: [],
    graphTokenBundle: '',
    graphPollTimer: null,
    downloadContext: { mode: 'attachments', attachmentIds: [], emailIds: [] },
    lastSavedFolder: '',
    environment: {},
    settings: {},
    dismissedOomBanner: false,
    entityTypeFilter: 'all',
    departmentFilter: '',
    contacts: [],
    contactGroups: [],
    quickSteps: [],
    composeAttachments: [],
    composeReplyEmailId: null,
    composeGroupId: null,
    cqsActiveTab: 'groups',
    didAutoSyncOutlookGroups: false,
    selectedCustDetail: null,
    ruleSuggestAllScope: false,
    assignTargetEmailIds: [],
    starredGroupBy: 'customer',
    starredSubjectFilter: '',
    previewAttId: null,
    previewPayload: null,
    previewPdfShowText: false,
    selectReqSeq: 0,
    selectAbortCtrl: null,
    emailDetailCache: new Map(),
    threadCardsDirty: false,
    attGridDirty: false,
    detailMoreOpen: false,
    threadStepPopoverOpen: false,
    aiSummaryOpen: false,
    readerFocusMode: false,
    appVersion: '1.1.0',
    latestReleaseInfo: null,
    updatePollTimer: null,
    importPollTimer: null,
    listReqSeq: 0,
    listAbortCtrl: null,
    isSearching: false,
  };

  // Modern Web Guidance: Coordinate-based light-dismiss fallback when closedby="any" is unsupported
  if (!('closedBy' in HTMLDialogElement.prototype)) {
    const isOutside = (e, dlg) => {
      const r = dlg.getBoundingClientRect();
      return e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
    };
    for (const dlg of document.querySelectorAll('dialog[closedby="any"]')) {
      let pressedOutside = false;
      dlg.addEventListener('pointerdown', (e) => { pressedOutside = isOutside(e, dlg); });
      dlg.addEventListener('pointerup', (e) => {
        if (pressedOutside && isOutside(e, dlg)) dlg.close();
      });
    }
  }

  for (const btn of document.querySelectorAll('[data-close-dialog]')) {
    btn.addEventListener('click', () => {
      const dlg = document.getElementById(btn.dataset.closeDialog);
      if (dlg && dlg.open) dlg.close();
    });
  }

  function showToast(msg) {
    const box = document.getElementById('toastContainer');
    const el = document.createElement('div');
    el.className = 'toast';
    el.textContent = msg;
    box.appendChild(el);
    setTimeout(() => el.remove(), 4200);
  }

  async function api(url, opts = {}) {
    const init = { ...opts };
    if (init.json !== undefined) {
      init.headers = { 'Content-Type': 'application/json', ...(init.headers || {}) };
      init.body = JSON.stringify(init.json);
      delete init.json;
    }
    const resp = await fetch(url, init);
    const data = await resp.json().catch(() => ({ ok: false, error: `HTTP ${resp.status}` }));
    if (!resp.ok) {
      throw new Error(data.detail || data.error || `HTTP ${resp.status}`);
    }
    return data;
  }

  function fmtDate(iso) {
    if (!iso) return '';
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return String(iso).slice(0, 16).replace('T', ' ');
    const pad = (n) => String(n).padStart(2, '0');
    const now = new Date();
    const isToday = d.getFullYear() === now.getFullYear() &&
      d.getMonth() === now.getMonth() &&
      d.getDate() === now.getDate();
    if (isToday) return `${pad(d.getHours())}:${pad(d.getMinutes())}`;
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  }

  function isPastDue(iso) {
    if (!iso) return false;
    const t = new Date(iso).getTime();
    return !Number.isNaN(t) && t < Date.now();
  }

  function fmtBytes(bytes) {
    const n = Number(bytes || 0);
    if (n < 1024) return `${n} B`;
    if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
    return `${(n / (1024 * 1024)).toFixed(1)} MB`;
  }

  function mkEl(tag, cls = '', text = '') {
    const e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text) e.textContent = text;
    return e;
  }

  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme === 'dark' ? 'dark' : 'light');
  }

  function entityTypeLabel(etype) {
    if (etype === 'supplier') return 'Nhà cung cấp';
    if (etype === 'internal') return 'Nội bộ công ty';
    return 'Khách hàng';
  }

  function formatEntityBadgeText(name, etype) {
    if (!name) return '';
    if (etype === 'supplier') return `NCC: ${name}`;
    if (etype === 'internal') return `Nội bộ: ${name}`;
    return name;
  }

  function formatEntityBadgeClass(etype) {
    if (etype === 'supplier') return 'chip chip-warn';
    if (etype === 'internal') return 'chip';
    return 'chip chip-teal';
  }

  function parseEmailTokens(rawStr) {
    return String(rawStr || '')
      .split(/[;,]+/)
      .map((s) => s.trim())
      .filter(Boolean);
  }

  function appendUniqueRecipients(existingRaw, additions) {
    const cur = parseEmailTokens(existingRaw);
    const seen = new Set(cur.map((x) => x.toLowerCase()));
    for (const item of additions || []) {
      const clean = String(item || '').trim();
      if (!clean) continue;
      const key = clean.toLowerCase();
      if (!seen.has(key)) {
        seen.add(key);
        cur.push(clean);
      }
    }
    return cur.join('; ');
  }

  const DOC_EXTS = new Set([
    '.pdf', '.xlsx', '.xls', '.xlsm', '.csv', '.docx', '.doc',
    '.pptx', '.ppt', '.zip', '.rar', '.7z', '.txt', '.xml', '.eml', '.msg',
  ]);
  const IMG_EXTS = new Set(['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp', '.tif', '.tiff']);

  function isDocAttachment(att) {
    const ext = String(att.ext || '').toLowerCase();
    if (DOC_EXTS.has(ext)) return true;
    if (!ext && /\.(pdf|xlsx?|xlsm|csv|docx?|pptx?|zip|rar|7z|txt|eml|msg)$/i.test(att.filename || '')) return true;
    return !IMG_EXTS.has(ext) && !/\.(png|jpe?g|gif|bmp|webp)$/i.test(att.filename || '');
  }

  function isInlineEmbeddedImage(att) {
    if (!att) return false;
    if (att.is_inline_noise) return true;
    if (isDocAttachment(att)) return false;
    if (String(att.content_id || '').trim()) return true;
    return /^image\d{2,4}\.(png|jpe?g|gif|bmp|webp)$/i.test(String(att.filename || '').trim());
  }

  function getExtBadgeLabel(att) {
    const rawExt = String(att.ext || '').replace(/^\./, '').toUpperCase();
    if (rawExt) return rawExt.slice(0, 4);
    const m = String(att.filename || '').match(/\.([a-z0-9]{2,5})$/i);
    return m ? m[1].toUpperCase().slice(0, 4) : 'FILE';
  }

  function clearEmailDetailCache(emailId = null) {
    if (emailId !== null && emailId !== undefined) {
      state.emailDetailCache.delete(Number(emailId));
    } else {
      state.emailDetailCache.clear();
    }
  }

  function updateSelectedEmailRowHighlight(emailId) {
    const box = document.getElementById('centerListContainer');
    if (!box) return;
    const targetStr = String(emailId);
    for (const prev of box.querySelectorAll('.mail-row.selected')) {
      if (prev.dataset.emailId !== targetStr) {
        prev.classList.remove('selected');
      }
    }
    for (const next of box.querySelectorAll(`.mail-row[data-email-id="${targetStr}"]`)) {
      next.classList.add('selected');
    }
  }

  function buildEmailBodyHtmlUrl(emailId, cacheBust = '') {
    const params = new URLSearchParams();
    if (state.searchQuery) params.set('q', state.searchQuery);
    if (cacheBust) params.set('v', cacheBust);
    const qs = params.toString();
    return `/api/emails/${emailId}/body-html${qs ? '?' + qs : ''}`;
  }

  function ensureLazyDetailTabsRendered() {
    if (state.detailTab === 'thread' && state.threadCardsDirty && state.currentEmail) {
      renderThreadCardsListDom(state.currentEmail);
      state.threadCardsDirty = false;
    } else if (state.detailTab === 'files' && state.attGridDirty) {
      renderDetailAttachmentGridDom();
      state.attGridDirty = false;
    }
  }

  function setDetailTab(tabName) {
    state.detailTab = tabName;
    for (const btn of document.querySelectorAll('#detailTabsBar [data-detail-tab]')) {
      const active = btn.dataset.detailTab === tabName;
      btn.classList.toggle('active', active);
      btn.setAttribute('aria-selected', active ? 'true' : 'false');
    }
    for (const panel of document.querySelectorAll('[data-tab-panel]')) {
      panel.classList.toggle('hidden', panel.dataset.tabPanel !== tabName);
    }
    ensureLazyDetailTabsRendered();
  }

  // ---------------- Counts & Sidebar ----------------
  function setBadgeCount(id, val) {
    const el = document.getElementById(id);
    if (!el) return;
    const n = Number(val ?? 0);
    el.textContent = String(n);
    el.classList.toggle('badge-zero', n === 0);
  }

  function updateCounts(counts) {
    if (!counts) return;
    setBadgeCount('cntReceived', counts.received_emails);
    setBadgeCount('cntSent', counts.sent_emails);
    setBadgeCount('cntStarred', counts.starred);
    setBadgeCount('cntTasks', counts.open_tasks);
    setBadgeCount('cntUnreplied', counts.unreplied);
    setBadgeCount('cntWaiting', counts.waiting_reply);
    setBadgeCount('cntAppointments', counts.appointments);
    setBadgeCount('cntAttachments', counts.attachments);
    document.getElementById('cntCustomers').textContent = counts.customers ?? 0;
  }

  function createStarIconSvg() {
    const ns = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(ns, 'svg');
    svg.setAttribute('viewBox', '0 0 24 24');
    svg.setAttribute('aria-hidden', 'true');
    const poly = document.createElementNS(ns, 'polygon');
    poly.setAttribute('points', '12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2');
    svg.appendChild(poly);
    return svg;
  }

  function cleanSubjectBaseText(subj) {
    return String(subj || '')
      .replace(/^(?:\s*(?:re|fw|fwd|tr|tl|aw|sv|vs|回复|答复|转发|轉發|回覆)\s*(?:\[\d+\])?\s*[:：]\s*)+/i, '')
      .trim();
  }

  async function toggleEmailStar(emailId, explicitStarred = null, applyToThread = false) {
    const payload = { apply_to_thread: Boolean(applyToThread) };
    if (explicitStarred !== null) payload.starred = Boolean(explicitStarred);
    const res = await api(`/api/emails/${emailId}/star`, {
      method: 'POST',
      json: payload,
    });
    clearEmailDetailCache();
    updateCounts(res.counts);
    await loadCustomers();
    populateStarredCustomerDropdown();
    if (state.view === 'starred') {
      await loadAndRenderEmails();
    } else {
      for (const m of state.emails) {
        if (m.id === emailId) m.is_starred = res.is_starred ? 1 : 0;
      }
      if (applyToThread) await loadAndRenderEmails();
      else renderEmailList();
    }
    if (state.selectedEmailId === emailId || (applyToThread && state.selectedEmailId)) {
      await selectEmail(state.selectedEmailId, state.detailTab, true);
    }
    if (res.is_starred) {
      showToast(
        applyToThread && res.updated_count > 1
          ? `Đã gắn sao quan trọng cho toàn bộ ${res.updated_count} email trong luồng!`
          : 'Đã gắn sao lưu vào mục Mail Quan Trọng!'
      );
    } else {
      showToast('Đã bỏ gắn sao.');
    }
  }

  function populateStarredCustomerDropdown() {
    const sel = document.getElementById('starredCustomerSelect');
    if (!sel) return;
    const prevVal = state.customerId ? String(state.customerId) : '';
    const defOpt = mkEl('option', '', 'Tất cả Khách / Đơn vị');
    defOpt.value = '';
    sel.replaceChildren(defOpt);
    const sorted = [...state.customers].sort(
      (a, b) => Number(b.starred_count || 0) - Number(a.starred_count || 0)
    );
    for (const c of sorted) {
      const sc = Number(c.starred_count || 0);
      if (sc === 0 && state.customerId !== c.id) continue;
      const opt = mkEl('option', '', `${c.display_name} (${sc} sao)`);
      opt.value = String(c.id);
      sel.appendChild(opt);
    }
    sel.value = prevVal;
  }

  async function loadCustomers() {
    const data = await api('/api/customers');
    state.customers = data.customers || [];
    renderCustomerSidebar();
    renderCustomerContextBar();
    populateStarredCustomerDropdown();
  }

  function renderCustomerSidebar() {
    const q = document.getElementById('customerFilterInput').value.trim().toLowerCase();
    const wrap = document.getElementById('customerList');
    wrap.replaceChildren();

    let visibleTotal = 0;
    for (const c of state.customers) {
      const cType = c.entity_type || 'customer';
      if (state.entityTypeFilter !== 'all' && cType !== state.entityTypeFilter) {
        continue;
      }
      visibleTotal += 1;
      const depts = c.departments || [];
      if (
        q &&
        !c.display_name.toLowerCase().includes(q) &&
        !(c.primary_domain || '').toLowerCase().includes(q) &&
        !(c.default_department || '').toLowerCase().includes(q) &&
        !depts.some((d) => String(d.name || '').toLowerCase().includes(q))
      ) {
        continue;
      }
      const btn = mkEl('button', 'nav-item customer-item' + (state.customerId === c.id ? ' active' : ''));
      btn.type = 'button';
      const domHint = c.primary_domain ? ` (@${c.primary_domain})` : '';
      const deptHint = depts.length ? ` • BP: ${depts.map((d) => d.name).join(', ')}` : '';
      btn.title = `[${entityTypeLabel(cType)}] ${c.display_name}${domHint} — ${c.email_count || 0} mail` +
        (c.unreplied_count > 0 ? `, ${c.unreplied_count} chưa trả lời` : '') +
        deptHint +
        (c.ignore_sla ? ' [Đã tắt nhắc SLA]' : '');

      const left = mkEl('span', 'nav-item-left');
      let dotCls = 'customer-dot';
      if (c.is_vip) dotCls += ' vip';
      else if (c.ignore_sla) dotCls += ' muted-sla';
      const dot = mkEl('span', dotCls);
      left.appendChild(dot);

      if (cType === 'supplier') {
        left.appendChild(mkEl('span', 'entity-mini-tag supplier', 'NCC'));
      } else if (cType === 'internal') {
        left.appendChild(mkEl('span', 'entity-mini-tag internal', 'NB'));
      }
      const nameSpan = mkEl('span', '', (c.is_vip ? '★ ' : '') + c.display_name);
      left.appendChild(nameSpan);

      const countsWrap = mkEl('span', 'customer-counts');
      if (c.unreplied_count > 0 && !c.ignore_sla && cType !== 'internal') {
        const unrep = mkEl('span', 'cust-unreplied-pill', String(c.unreplied_count));
        unrep.title = `${c.unreplied_count} mail chưa trả lời`;
        countsWrap.appendChild(unrep);
      }
      countsWrap.appendChild(mkEl('span', 'cust-total-count', String(c.email_count || 0)));

      btn.append(left, countsWrap);
      btn.addEventListener('click', () => {
        state.customerId = c.id;
        state.customerName = c.display_name;
        state.departmentFilter = '';
        if (state.view === 'internal' && cType !== 'internal') state.view = 'received';
        refreshNavigationHighlight();
        refreshCenterPane();
      });
      wrap.appendChild(btn);
    }

    document.getElementById('cntCustomers').textContent = String(
      state.entityTypeFilter === 'all' ? state.customers.length : visibleTotal
    );

    if (!wrap.childElementCount) {
      let hint = 'Không có đơn vị khớp bộ lọc.';
      if (state.entityTypeFilter === 'supplier' && !q) {
        hint = 'Chưa gắn đơn vị nào là NCC. Bấm "+ Quy tắc / BP" hoặc chọn 1 đơn vị để đổi sang Nhà cung cấp.';
      } else if (state.entityTypeFilter === 'internal' && !q) {
        hint = 'Đang lọc mail Nội bộ ở cột giữa. Bấm "+ Quy tắc / BP" nếu muốn tạo các Bộ phận nội bộ riêng.';
      }
      const note = mkEl('div', 'helper-text', hint);
      note.style.padding = '8px 6px';
      wrap.appendChild(note);
    }
  }

  function setCustActionsMenuOpen(nextOpen) {
    state.custActionsMenuOpen = Boolean(nextOpen);
    const pop = document.getElementById('custActionsPopover');
    const btn = document.getElementById('btnToggleCustActionsMenu');
    if (pop) pop.classList.toggle('hidden', !state.custActionsMenuOpen);
    if (btn) {
      btn.textContent = state.custActionsMenuOpen ? 'Tùy chỉnh ▴' : 'Tùy chỉnh ▾';
      btn.classList.toggle('is-active', state.custActionsMenuOpen);
      btn.setAttribute('aria-expanded', state.custActionsMenuOpen ? 'true' : 'false');
    }
  }

  function setAdvFiltersOpen(nextOpen) {
    state.advFiltersOpen = Boolean(nextOpen);
    const pop = document.getElementById('advEmailFiltersPanel');
    if (pop) pop.classList.toggle('hidden', !state.advFiltersOpen);
    updateAdvFilterIndicator();
  }

  function setDetailMoreActionsOpen(nextOpen) {
    state.detailMoreOpen = Boolean(nextOpen);
    const pop = document.getElementById('detailMoreActionsPopover');
    const btn = document.getElementById('btnToggleDetailMoreActions');
    if (pop) pop.classList.toggle('hidden', !state.detailMoreOpen);
    if (btn) {
      btn.textContent = state.detailMoreOpen ? 'Thao tác ▴' : 'Thao tác ▾';
      btn.classList.toggle('is-active', state.detailMoreOpen);
      btn.setAttribute('aria-expanded', state.detailMoreOpen ? 'true' : 'false');
    }
  }

  function setThreadStepPopoverOpen(nextOpen) {
    state.threadStepPopoverOpen = Boolean(nextOpen);
    const pop = document.getElementById('threadStepPopover');
    const btn = document.getElementById('threadPositionLabel');
    if (pop) pop.classList.toggle('hidden', !state.threadStepPopoverOpen);
    if (btn) {
      btn.setAttribute('aria-expanded', state.threadStepPopoverOpen ? 'true' : 'false');
    }
  }

  function setAiSummaryOpen(nextOpen) {
    state.aiSummaryOpen = Boolean(nextOpen);
    const box = document.getElementById('detailAiBox');
    const btn = document.getElementById('btnToggleAiSummary');
    if (box) box.classList.toggle('hidden', !state.aiSummaryOpen);
    if (btn) {
      const refCnt = ((state.currentEmail && state.currentEmail.extracted_refs) || []).length;
      const suffix = refCnt > 0 ? ` (${refCnt})` : '';
      btn.textContent = `Tóm tắt${suffix} ${state.aiSummaryOpen ? '▴' : '▾'}`;
      btn.classList.toggle('is-active', state.aiSummaryOpen);
      btn.setAttribute('aria-expanded', state.aiSummaryOpen ? 'true' : 'false');
    }
  }

  function setReaderFocusMode(nextActive) {
    state.readerFocusMode = Boolean(nextActive);
    const wrap = document.getElementById('detailContentWrap');
    const btn = document.getElementById('btnToggleCompactReader');
    if (wrap) wrap.classList.toggle('reader-focus-mode', state.readerFocusMode);
    if (btn) {
      btn.textContent = state.readerFocusMode ? 'Thu nhỏ ▾' : '⤢ Đọc rộng';
      btn.classList.toggle('is-active', state.readerFocusMode);
      btn.setAttribute('aria-pressed', state.readerFocusMode ? 'true' : 'false');
    }
  }

  function renderCustomerContextBar() {
    const bar = document.getElementById('customerContextBar');
    if (!bar) return;
    if (state.customerId === null) {
      setCustActionsMenuOpen(false);
      bar.classList.add('hidden');
      return;
    }
    const cust = state.customers.find((x) => x.id === state.customerId);
    if (!cust) {
      setCustActionsMenuOpen(false);
      bar.classList.add('hidden');
      return;
    }
    bar.classList.remove('hidden');
    const cType = cust.entity_type || 'customer';
    const typeSel = document.getElementById('ctxEntityTypeSelect');
    if (typeSel) typeSel.value = cType;

    const meta = document.getElementById('customerContextMeta');
    meta.replaceChildren();
    const domText = cust.primary_domain ? `@${cust.primary_domain}` : entityTypeLabel(cType);
    const vipTag = cust.is_vip ? '★ VIP • ' : '';
    const statText = `• ${vipTag}${cust.email_count || 0} mail` +
      (cust.unreplied_count > 0 && !cust.ignore_sla && cType !== 'internal' ? ` (${cust.unreplied_count} chưa rep)` : '');
    meta.append(mkEl('strong', '', domText), mkEl('span', '', statText));
    meta.title = `${domText} ${statText}`;

    const btnVip = document.getElementById('btnToggleCustVip');
    btnVip.textContent = cust.is_vip ? '★ VIP' : 'Đặt VIP';
    btnVip.classList.toggle('is-active', Boolean(cust.is_vip));

    const btnRep = document.getElementById('btnMarkCustReplied');
    const unrepCnt = Number(cust.unreplied_count || 0);
    btnRep.textContent = unrepCnt > 0 ? `Xóa báo Chưa rep (${unrepCnt})` : 'Đã phản hồi hết';
    btnRep.disabled = unrepCnt === 0;

    const btnMute = document.getElementById('btnToggleCustMuteSla');
    btnMute.textContent = cust.ignore_sla ? 'Đang tắt nhắc SLA' : 'Tắt nhắc SLA';
    btnMute.classList.toggle('is-active', Boolean(cust.ignore_sla));

    // Render Single-Line Horizontal Scrollable Department Pills (active & non-zero first, never wraps onto 3-5 rows)
    const deptRow = document.getElementById('ctxDepartmentPills');
    if (deptRow) {
      deptRow.replaceChildren();
      const rawDepts = cust.departments || [];
      const visibleDepts = rawDepts.filter((d) => Number(d.count || 0) > 0 || state.departmentFilter === d.name);
      const deptsToShow = visibleDepts.length > 0 ? visibleDepts : rawDepts;
      if (deptsToShow.length > 0 || state.departmentFilter) {
        deptRow.classList.remove('hidden');
        const allPill = mkEl('button', 'seg-pill' + (!state.departmentFilter ? ' active' : ''), 'Tất cả BP');
        allPill.type = 'button';
        allPill.addEventListener('click', () => {
          state.departmentFilter = '';
          refreshCenterPane();
        });
        deptRow.appendChild(allPill);

        for (const d of deptsToShow) {
          const isAct = state.departmentFilter === d.name;
          const p = mkEl('button', 'seg-pill' + (isAct ? ' active' : ''), `${d.name} (${d.count})`);
          p.type = 'button';
          p.title = `${d.name}: ${d.count} mail (cuộn chuột để xem thêm bộ phận)`;
          p.addEventListener('click', () => {
            state.departmentFilter = isAct ? '' : d.name;
            refreshCenterPane();
          });
          deptRow.appendChild(p);
        }
      } else {
        deptRow.classList.add('hidden');
      }
    }
  }

  function refreshNavigationHighlight() {
    for (const item of document.querySelectorAll('#smartNavList .nav-item')) {
      const isMatch = state.customerId === null && item.dataset.view === state.view;
      item.classList.toggle('active', isMatch);
    }
    for (const tab of document.querySelectorAll('#directoryTypeTabs [data-dir-type]')) {
      tab.classList.toggle('active', tab.dataset.dirType === state.entityTypeFilter);
    }
    renderCustomerSidebar();
  }

  // ---------------- Center List Modes ----------------
  async function refreshCenterPane(preserveSelection = false) {
    if (!preserveSelection) {
      state.checkedEmailIds.clear();
      state.checkedGalleryAttIds.clear();
      document.getElementById('chkSelectAll').checked = false;
    }
    updateBatchBar();

    const isAttGallery = state.view === 'attachments_gallery';
    const isTaskBoard = state.view === 'tasks_board' || state.view === 'appointments';
    const isStarredView = state.view === 'starred';
    const isReplyQueueView = state.view === 'unreplied' || state.view === 'waiting_reply';
    document.getElementById('selectAllWrap').classList.toggle('hidden', isTaskBoard);
    document.getElementById('unrepliedQuickActionBar').classList.toggle('hidden', !isReplyQueueView);
    document.getElementById('starredFilterBar').classList.toggle('hidden', !isStarredView);
    document.getElementById('emailFilterBar').classList.toggle('hidden', isAttGallery || isTaskBoard);
    document.getElementById('taskFilterBar').classList.toggle('hidden', !isTaskBoard);
    document.getElementById('attachmentFilterBar').classList.toggle('hidden', !isAttGallery);
    populateStarredCustomerDropdown();
    renderCustomerContextBar();
    updateUnrepliedQuickBarLabels();

    const titles = {
      received: 'Mail Nhận (Hộp Thư Đến)',
      sent: 'Mail Đã Gửi',
      starred: 'Mail Quan Trọng (Đã Gắn Sao)',
      tasks_board: 'Bảng Việc & Nhắc Hẹn',
      unreplied: 'Khách Gửi Chưa Trả Lời',
      waiting_reply: 'Chờ Khách Phản Hồi',
      appointments: 'Lịch Hẹn & Cuộc Họp',
      attachments_gallery: 'Kho File Đính Kèm',
      internal: 'Email Nội Bộ Công Ty',
    };
    const baseTitle = titles[state.view] || 'Danh sách Email';
    let fullTitle = baseTitle;
    if (state.customerId) {
      const deptPart = state.departmentFilter ? ` (${state.departmentFilter})` : '';
      fullTitle = `${state.customerName}${deptPart} — ${baseTitle}`;
    } else if (state.entityTypeFilter !== 'all') {
      fullTitle = `[${entityTypeLabel(state.entityTypeFilter)}] ${baseTitle}`;
    }
    document.getElementById('centerPaneTitle').textContent = fullTitle;

    if (isAttGallery) {
      await loadAndRenderAttachmentsGallery();
    } else if (isTaskBoard) {
      setSearchUiStatus({ loading: false, query: '' });
      await loadAndRenderTasksBoard();
    } else {
      await loadAndRenderEmails();
    }
  }

  function syncSearchClearBtnUi() {
    const inp = document.getElementById('globalSearchInput');
    const clr = document.getElementById('btnClearSearchInput');
    if (!inp || !clr) return;
    const hasText = Boolean(inp.value.trim() || state.searchQuery);
    clr.classList.toggle('hidden', !hasText);
  }

  function setSearchUiStatus({ loading = false, query = '', count = null, unit = 'mail' } = {}) {
    state.isSearching = Boolean(loading);
    const box = document.getElementById('globalSearchBox');
    const icon = document.getElementById('searchBtnIcon');
    const spin = document.getElementById('searchBtnSpinner');
    const lbl = document.getElementById('searchBtnLabel');
    const badge = document.getElementById('searchStatusBadge');
    const listBox = document.getElementById('centerListContainer');

    const showBusyOnBar = Boolean(loading && query);
    if (box) box.classList.toggle('is-searching', showBusyOnBar);
    if (icon) icon.classList.toggle('hidden', showBusyOnBar);
    if (spin) spin.classList.toggle('hidden', !showBusyOnBar);
    if (lbl) lbl.textContent = showBusyOnBar ? 'Đang tìm...' : 'Tìm';
    if (listBox) listBox.classList.toggle('is-searching-list', showBusyOnBar);

    if (!badge) return;
    if (showBusyOnBar) {
      badge.textContent = 'Đang tìm...';
      badge.className = 'search-status-pill is-loading';
    } else if (query && count !== null && count !== undefined) {
      badge.textContent = count > 0 ? `${count} ${unit}` : '0 kết quả';
      badge.className = 'search-status-pill' + (count === 0 ? ' is-empty' : '');
    } else {
      badge.textContent = '';
      badge.className = 'search-status-pill hidden';
    }
  }

  async function loadAndRenderEmails() {
    const useGroupedThreads = state.view === 'starred'
      ? (state.starredGroupBy === 'thread' && state.groupThreads)
      : state.groupThreads;
    const params = new URLSearchParams({
      view: state.view,
      group_threads: useGroupedThreads ? 'true' : 'false',
    });
    if (state.view === 'starred') {
      params.set('limit', '300');
    }
    if (state.customerId) params.set('customer_id', String(state.customerId));
    else if (state.entityTypeFilter && state.entityTypeFilter !== 'all') {
      params.set('entity_type', state.entityTypeFilter);
    }
    if (state.departmentFilter) params.set('department', state.departmentFilter);
    if (state.searchQuery) params.set('q', state.searchQuery);
    if (state.searchScope && state.searchScope !== 'all') params.set('search_scope', state.searchScope);
    if (state.filterSender) params.set('sender', state.filterSender);
    if (state.filterRecipient) params.set('recipient', state.filterRecipient);
    if (state.filterDirection) params.set('direction_filter', state.filterDirection);
    if (state.filterAttachment) params.set('attachment_filter', state.filterAttachment);
    if (state.dateFrom) params.set('date_from', state.dateFrom);
    if (state.dateTo) params.set('date_to', state.dateTo + 'T23:59:59');
    updateAdvFilterIndicator();

    if (state.listAbortCtrl) {
      state.listAbortCtrl.abort();
    }
    const ctrl = new AbortController();
    state.listAbortCtrl = ctrl;
    const reqSeq = ++state.listReqSeq;
    const activeQ = state.searchQuery;
    setSearchUiStatus({ loading: Boolean(activeQ), query: activeQ });

    let data;
    try {
      data = await api(`/api/emails?${params.toString()}`, { signal: ctrl.signal });
    } catch (err) {
      if (err && err.name === 'AbortError') return;
      if (reqSeq === state.listReqSeq) {
        setSearchUiStatus({ loading: false, query: activeQ, count: 0 });
      }
      throw err;
    }
    if (reqSeq !== state.listReqSeq) return;

    state.emails = data.emails || [];
    updateCounts(data.counts);
    renderEmailList();
    updateUnrepliedQuickBarLabels();
    setSearchUiStatus({
      loading: false,
      query: activeQ,
      count: activeQ ? state.emails.length : null,
      unit: useGroupedThreads ? 'kết quả' : 'mail',
    });
  }

  function formatSentRowRecipientLabel(em) {
    const activeSet = new Set(
      [...(state.settings.active_user_emails || []), ...(state.settings.my_emails || [])]
        .map((x) => String(x || '').trim().toLowerCase())
        .filter(Boolean)
    );
    const rec = em.recipients || {};
    const allRecips = [...(rec.to || []), ...(rec.cc || [])];
    const nonSelf = allRecips.filter((r) => {
      const addr = String((r && r.email) || '').trim().toLowerCase();
      return !addr || !activeSet.has(addr);
    });
    const first = nonSelf[0] || allRecips[0] || null;
    const firstLabel = first ? (String(first.name || '').trim() || String(first.email || '').trim()) : '';
    const extraCnt = Math.max(0, (nonSelf.length || allRecips.length) - 1);
    const extraSuffix = extraCnt > 0 ? ` (+${extraCnt})` : '';

    if (em.customer_name && em.customer_entity_type !== 'internal') {
      if (firstLabel && !firstLabel.toLowerCase().includes(String(em.customer_name).toLowerCase())) {
        return `Đến: ${em.customer_name} • ${firstLabel}${extraSuffix}`;
      }
      return `Đến: ${em.customer_name}${extraSuffix}`;
    }
    if (firstLabel) {
      return `Đến: ${firstLabel}${extraSuffix}`;
    }
    return `Đến: ${em.customer_name || 'Người nhận'}`;
  }

  function buildEmailRowElement(em) {
    const isSentMail = Boolean(em.is_user_sent || em.direction === 'outbound' || em.folder_id === 'local_sent');
    const row = mkEl('div', 'mail-row' + (state.selectedEmailId === em.id ? ' selected' : ''));
    row.dataset.emailId = String(em.id);

    const leftControls = mkEl('div', 'mail-row-left-controls');
    const chk = document.createElement('input');
    chk.type = 'checkbox';
    chk.checked = state.checkedEmailIds.has(em.id);
    chk.setAttribute('aria-label', `Chọn email ${em.subject}`);
    chk.addEventListener('click', (ev) => ev.stopPropagation());
    chk.addEventListener('change', () => {
      if (chk.checked) state.checkedEmailIds.add(em.id);
      else state.checkedEmailIds.delete(em.id);
      updateBatchBar();
    });

    const isStarred = Boolean(em.is_starred || em.thread_has_starred);
    const starBtn = mkEl('button', 'star-toggle-btn' + (isStarred ? ' is-starred' : ''));
    starBtn.type = 'button';
    starBtn.title = isStarred ? 'Bỏ gắn sao quan trọng' : 'Gắn sao lưu vào Mail Quan Trọng';
    starBtn.setAttribute('aria-label', starBtn.title);
    starBtn.appendChild(createStarIconSvg());
    starBtn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      toggleEmailStar(em.id, !Boolean(em.is_starred), false);
    });
    leftControls.append(chk, starBtn);

    const body = mkEl('div', 'mail-row-body');
    const top = mkEl('div', 'mail-row-top');
    const senderLabel = isSentMail
      ? formatSentRowRecipientLabel(em)
      : (em.sender_name || em.sender_email || 'Không rõ người gửi');
    top.append(
      mkEl('div', 'mail-sender' + (isSentMail ? ' is-sent-sender' : ''), senderLabel),
      mkEl('div', 'mail-time', fmtDate(em.received_at))
    );

    const subj = mkEl('div', 'mail-subject');
    appendHighlightedText(subj, em.subject || '(Không tiêu đề)', state.searchQuery);
    const sum = mkEl('div', 'mail-summary');
    appendHighlightedText(sum, em.search_snippet || em.ai_summary || em.preview_text || '', state.searchQuery);

    const chips = mkEl('div', 'chip-row');
    if (isSentMail && state.view !== 'sent') {
      chips.appendChild(mkEl('span', 'chip chip-sent', 'Đã gửi'));
    }
    if ((em.thread_count || 1) > 1) {
      chips.appendChild(mkEl('span', 'chip chip-teal', `${em.thread_count} mail trong luồng`));
    }
    if (em.customer_name) {
      chips.appendChild(
        mkEl(
          'span',
          formatEntityBadgeClass(em.customer_entity_type),
          formatEntityBadgeText(em.customer_name, em.customer_entity_type)
        )
      );
    } else if (em.direction === 'internal') {
      chips.appendChild(mkEl('span', 'chip', 'Nội bộ'));
    }
    if (em.department) {
      chips.appendChild(mkEl('span', 'chip chip-dept', em.department));
    }
    if (em.reply_state === 'unreplied') {
      chips.appendChild(mkEl('span', 'chip chip-urgent', 'Chưa trả lời'));
      if (state.view === 'unreplied') {
        const quickDoneBtn = mkEl('button', 'chip chip-action-done', '✓ Đã trả lời');
        quickDoneBtn.type = 'button';
        quickDoneBtn.title = 'Đánh dấu mail / luồng mail này đã trả lời xong';
        quickDoneBtn.addEventListener('click', (ev) => {
          ev.stopPropagation();
          markEmailsRepliedBatch([em.id]);
        });
        chips.appendChild(quickDoneBtn);
      }
    } else if (em.reply_state === 'waiting_reply') {
      chips.appendChild(mkEl('span', 'chip chip-warn', 'Chờ khách rep'));
      if (state.view === 'waiting_reply') {
        const quickDoneBtn = mkEl('button', 'chip chip-action-done', '✓ Đã xong');
        quickDoneBtn.type = 'button';
        quickDoneBtn.title = 'Đánh dấu luồng chờ phản hồi này đã hoàn tất';
        quickDoneBtn.addEventListener('click', (ev) => {
          ev.stopPropagation();
          markEmailsRepliedBatch([em.id]);
        });
        chips.appendChild(quickDoneBtn);
      }
    } else if (em.user_handled || em.reply_state === 'replied') chips.appendChild(mkEl('span', 'chip chip-ok', 'Đã xử lý'));
    else if (em.reply_state === 'teammate_replied') chips.appendChild(mkEl('span', 'chip chip-ok', 'Đồng nghiệp đã rep'));

    if (em.ai_priority === 'urgent') chips.appendChild(mkEl('span', 'chip chip-urgent', 'Khẩn'));
    if (em.real_attachment_count > 0 || em.has_attachments) {
      const attLbl = em.real_attachment_count > 0 ? `${em.real_attachment_count} file` : 'Đính kèm';
      chips.appendChild(mkEl('span', 'chip', attLbl));
    }

    body.append(top, subj, sum, chips);
    row.append(leftControls, body);
    row.addEventListener('click', () => selectEmail(em.id));
    return row;
  }

  function renderEmailList() {
    const box = document.getElementById('centerListContainer');
    box.replaceChildren();

    let visibleEmails = state.emails;
    if (state.view === 'starred' && state.starredSubjectFilter) {
      const sq = state.starredSubjectFilter.toLowerCase();
      visibleEmails = visibleEmails.filter(
        (m) =>
          String(m.subject || '').toLowerCase().includes(sq) ||
          String(m.customer_name || '').toLowerCase().includes(sq) ||
          String(m.sender_email || '').toLowerCase().includes(sq) ||
          String(m.sender_name || '').toLowerCase().includes(sq)
      );
    }

    if (!visibleEmails.length) {
      const hasExtraFilter = Boolean(
        state.searchQuery ||
        state.filterSender ||
        state.filterRecipient ||
        state.filterDirection ||
        state.filterAttachment ||
        state.dateFrom ||
        state.dateTo
      );
      const emptyTxt = state.view === 'starred' && !hasExtraFilter
        ? 'Chưa có email quan trọng nào khớp bộ lọc. Hãy bấm biểu tượng ngôi sao trên bất kỳ email hoặc luồng mail nào để lưu vào đây.'
        : 'Không có email nào khớp từ khóa / bộ lọc hiện tại. Bấm "Xóa lọc" để đặt lại.';
      box.appendChild(mkEl('div', 'empty-state', emptyTxt));
      return;
    }

    if (state.view === 'starred' && state.starredGroupBy !== 'none') {
      const groups = new Map();
      const mode = state.starredGroupBy;

      const sortedInput = [...visibleEmails];
      if (mode === 'subject') {
        sortedInput.sort((a, b) =>
          cleanSubjectBaseText(a.subject).localeCompare(cleanSubjectBaseText(b.subject), 'vi')
        );
      }

      for (const em of sortedInput) {
        let gKey = '';
        let gLabel = '';
        if (mode === 'customer') {
          gLabel = em.customer_name
            ? `${formatEntityBadgeText(em.customer_name, em.customer_entity_type)}`
            : (em.direction === 'internal' ? 'Nội bộ công ty' : 'Chưa gắn đơn vị');
          gKey = gLabel.toLowerCase();
        } else if (mode === 'thread') {
          const base = cleanSubjectBaseText(em.subject) || '(Không tiêu đề)';
          gKey = base.toLowerCase();
          gLabel = `Luồng: ${base}`;
        } else if (mode === 'subject') {
          const base = cleanSubjectBaseText(em.subject) || '(Không tiêu đề)';
          gKey = base.toLowerCase();
          gLabel = `Tiêu đề: ${base}`;
        } else if (mode === 'date') {
          const d = em.received_at ? new Date(em.received_at) : null;
          if (d && !Number.isNaN(d.getTime())) {
            const pad = (n) => String(n).padStart(2, '0');
            const ym = `${pad(d.getMonth() + 1)}/${d.getFullYear()}`;
            const dmy = `${pad(d.getDate())}/${pad(d.getMonth() + 1)}/${d.getFullYear()}`;
            gKey = `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
            gLabel = `Ngày ${dmy} (Tháng ${ym})`;
          } else {
            gKey = 'unknown-date';
            gLabel = 'Không rõ ngày';
          }
        }
        if (!groups.has(gKey)) groups.set(gKey, { label: gLabel, items: [] });
        groups.get(gKey).items.push(em);
      }

      for (const grp of groups.values()) {
        const hdr = mkEl('div', 'starred-group-header');
        const titleSpan = mkEl('span', 'starred-group-title', grp.label);
        titleSpan.title = grp.label;
        hdr.append(titleSpan, mkEl('span', 'badge badge-star', `${grp.items.length} mail`));
        box.appendChild(hdr);
        for (const em of grp.items) {
          box.appendChild(buildEmailRowElement(em));
        }
      }
      return;
    }

    for (const em of visibleEmails) {
      box.appendChild(buildEmailRowElement(em));
    }
  }

  async function loadAndRenderTasksBoard() {
    const params = new URLSearchParams({ status: state.taskStatusFilter || 'open' });
    if (state.customerId) params.set('customer_id', String(state.customerId));
    if (state.view === 'appointments') params.set('task_type', 'appointment');

    const data = await api(`/api/tasks?${params.toString()}`);
    state.tasks = data.tasks || [];
    const box = document.getElementById('centerListContainer');
    box.replaceChildren();

    if (!state.tasks.length) {
      const emptyMsg = state.taskStatusFilter === 'completed'
        ? 'Chưa có công việc nào đã hoàn thành trong danh mục này.'
        : (state.taskStatusFilter === 'overdue'
            ? 'Tuyệt vời! Không có công việc nào bị quá hạn.'
            : 'Chưa có công việc hay nhắc hẹn nào đang mở.');
      box.appendChild(mkEl('div', 'empty-state', emptyMsg));
      return;
    }

    for (const t of state.tasks) {
      const isDone = t.status === 'completed';
      const isOverdue = !isDone && isPastDue(t.due_at);
      const isSelected = Boolean(t.email_id && state.selectedEmailId === t.email_id);
      const card = mkEl('div', 'mail-row' + (isSelected ? ' selected' : ''));
      const inner = mkEl('div', 'mail-row-body');

      const top = mkEl('div', 'mail-row-top');
      const timeParts = [];
      if (t.email_received_at) timeParts.push(`Nhận: ${fmtDate(t.email_received_at)}`);
      if (t.due_at) timeParts.push(`Hạn: ${fmtDate(t.due_at)}`);
      top.append(
        mkEl('div', 'mail-sender', t.customer_name || 'Công việc chung'),
        mkEl('div', 'mail-time', timeParts.join(' • '))
      );

      const title = mkEl('div', 'mail-subject', t.title);
      title.title = t.title;

      // Avoid printing duplicate subject directly below title
      const rawSub = (t.description || '').trim();
      const emailSubj = (t.email_subject || '').trim();
      const normTitle = (t.title || '').toLowerCase();
      let subLine = '';
      if (rawSub && !normTitle.includes(rawSub.toLowerCase().slice(0, 32))) {
        subLine = rawSub;
      } else if (emailSubj && !normTitle.includes(emailSubj.replace(/^(?:re|fw|fwd|tr|tl|回复|答复|转发)[:：]\s*/gi, '').toLowerCase().slice(0, 28))) {
        subLine = emailSubj;
      }
      if (subLine) {
        inner.append(top, title, mkEl('div', 'mail-summary', subLine));
      } else {
        inner.append(top, title);
      }

      const actBar = mkEl('div', 'task-card-actions');
      const statusGroup = mkEl('div', 'chip-row');
      if (isDone) statusGroup.appendChild(mkEl('span', 'chip chip-ok', 'Đã xong'));
      else if (isOverdue) statusGroup.appendChild(mkEl('span', 'chip chip-urgent', 'Quá hạn'));
      if (!isDone && t.priority === 'urgent') statusGroup.appendChild(mkEl('span', 'chip chip-urgent', 'Khẩn'));

      const btnGroup = mkEl('div', 'task-btn-group');
      if (!isDone) {
        const btnDone = mkEl('button', 'btn btn-xs btn-primary', '✓ Xong');
        btnDone.type = 'button';
        btnDone.addEventListener('click', async (ev) => {
          ev.stopPropagation();
          const res = await api(`/api/tasks/${t.id}/complete`, { method: 'POST' });
          updateCounts(res.counts);
          showToast('Đã hoàn thành! Công việc này sẽ không hiện nhắc lại nữa.');
          await loadCustomers();
          await refreshCenterPane();
          if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab);
        });

        const btnSnooze = mkEl('button', 'btn btn-xs', 'Hoãn 30p');
        btnSnooze.type = 'button';
        btnSnooze.addEventListener('click', async (ev) => {
          ev.stopPropagation();
          await api(`/api/tasks/${t.id}/snooze`, { method: 'POST', json: { preset: '30m' } });
          showToast('Đã hoãn nhắc việc thêm 30 phút.');
          refreshCenterPane();
        });
        btnGroup.append(btnDone, btnSnooze);
      }

      const btnCal = mkEl('button', 'btn btn-xs', 'Lịch Outlook');
      btnCal.type = 'button';
      btnCal.title = 'Đồng bộ sang Lịch / Task trên Outlook';
      btnCal.addEventListener('click', async (ev) => {
        ev.stopPropagation();
        await api(`/api/tasks/${t.id}/push-outlook`, { method: 'POST' });
        showToast('Đã đồng bộ nhắc hẹn sang Lịch / Task Outlook.');
      });
      btnGroup.appendChild(btnCal);

      actBar.append(statusGroup, btnGroup);
      inner.appendChild(actBar);
      card.appendChild(inner);
      if (t.email_id) {
        card.dataset.emailId = String(t.email_id);
        card.addEventListener('click', () => selectEmail(t.email_id));
      }
      box.appendChild(card);
    }
  }

  async function loadAndRenderAttachmentsGallery() {
    const params = new URLSearchParams({
      ext_filter: document.getElementById('attTypeSelect').value,
      hide_noise: document.getElementById('chkHideNoise').checked ? 'true' : 'false',
      q: state.searchQuery,
    });
    if (state.customerId) params.set('customer_id', String(state.customerId));

    if (state.listAbortCtrl) {
      state.listAbortCtrl.abort();
    }
    const ctrl = new AbortController();
    state.listAbortCtrl = ctrl;
    const reqSeq = ++state.listReqSeq;
    const activeQ = state.searchQuery;
    setSearchUiStatus({ loading: Boolean(activeQ), query: activeQ });

    let data;
    try {
      data = await api(`/api/attachments?${params.toString()}`, { signal: ctrl.signal });
    } catch (err) {
      if (err && err.name === 'AbortError') return;
      if (reqSeq === state.listReqSeq) {
        setSearchUiStatus({ loading: false, query: activeQ, count: 0, unit: 'tệp' });
      }
      throw err;
    }
    if (reqSeq !== state.listReqSeq) return;

    state.attachmentsGallery = data.attachments || [];
    setSearchUiStatus({
      loading: false,
      query: activeQ,
      count: activeQ ? state.attachmentsGallery.length : null,
      unit: 'tệp',
    });
    const box = document.getElementById('centerListContainer');
    box.replaceChildren();

    if (!state.attachmentsGallery.length) {
      box.appendChild(mkEl('div', 'empty-state', 'Không có file đính kèm nào trong bộ lọc này.'));
      return;
    }

    for (const a of state.attachmentsGallery) {
      const row = mkEl('div', 'mail-row');
      const chk = document.createElement('input');
      chk.type = 'checkbox';
      chk.checked = state.checkedGalleryAttIds.has(a.id);
      chk.addEventListener('click', (ev) => ev.stopPropagation());
      chk.addEventListener('change', () => {
        if (chk.checked) state.checkedGalleryAttIds.add(a.id);
        else state.checkedGalleryAttIds.delete(a.id);
      });

      const body = mkEl('div', 'mail-row-body');
      const top = mkEl('div', 'mail-row-top');
      const rightMeta = mkEl('div', 'chip-row');
      const btnQuickPrev = mkEl('button', 'btn btn-xs', 'Xem nhanh');
      btnQuickPrev.type = 'button';
      btnQuickPrev.title = `Xem nhanh nội dung tệp ${a.filename} ngay trên App`;
      btnQuickPrev.addEventListener('click', (ev) => {
        ev.stopPropagation();
        openAttachmentPreview(a.id, a.filename);
      });
      rightMeta.append(btnQuickPrev, mkEl('span', 'mail-time', fmtBytes(a.size_bytes)));
      top.append(mkEl('div', 'mail-sender', a.customer_name), rightMeta);
      const fname = mkEl('div', 'mail-subject');
      appendHighlightedText(fname, a.filename, state.searchQuery);
      const subj = mkEl('div', 'mail-summary', `${fmtDate(a.email_received_at)} • ${a.email_subject || ''}`);
      body.append(top, fname, subj);
      row.append(chk, body);
      row.addEventListener('click', () => selectEmail(a.email_id));
      box.appendChild(row);
    }
  }

  function updateUnrepliedQuickBarLabels() {
    const bar = document.getElementById('unrepliedQuickActionBar');
    if (!bar || bar.classList.contains('hidden')) return;
    const selCnt = state.checkedEmailIds.size;
    const visCnt = state.emails.length;
    const isWaiting = state.view === 'waiting_reply';
    const verb = isWaiting ? 'Đã xử lý xong' : 'Đã trả lời xong';

    const btnSel = document.getElementById('btnMarkSelectedUnrepliedDone');
    if (btnSel) {
      btnSel.textContent = selCnt > 0
        ? `✓ ${verb} (${selCnt} mục đã chọn)`
        : `✓ ${verb} các mail đã chọn`;
    }
    const btnAll = document.getElementById('btnMarkAllVisibleUnrepliedDone');
    if (btnAll) {
      btnAll.textContent = visCnt > 0
        ? `✓ ${verb} tất cả (${visCnt})`
        : `✓ ${verb} tất cả`;
      btnAll.disabled = visCnt === 0;
    }
  }

  function updateBatchBar() {
    const bar = document.getElementById('batchActionBar');
    const n = state.checkedEmailIds.size;
    bar.classList.toggle('hidden', n === 0);
    document.getElementById('batchCountLabel').textContent = `Đã chọn ${n} mail`;
    const btnBatchRep = document.getElementById('btnBatchMarkReplied');
    if (btnBatchRep) {
      btnBatchRep.textContent = state.view === 'waiting_reply'
        ? `✓ Đã xử lý xong (${n})`
        : `✓ Đã trả lời xong (${n})`;
    }
    updateUnrepliedQuickBarLabels();
  }

  async function markEmailsRepliedBatch(emailIds) {
    const cleanIds = (emailIds || []).map((x) => Number(x)).filter(Boolean);
    if (!cleanIds.length) {
      showToast('Hãy tích chọn các mail cần đánh dấu (hoặc tích "Chọn hết") rồi bấm nút này.');
      return;
    }
    const res = await api('/api/emails/batch-mark-handled', {
      method: 'POST',
      json: {
        email_ids: cleanIds,
        include_thread: Boolean(state.groupThreads),
      },
    });
    for (const cid of cleanIds) {
      state.checkedEmailIds.delete(cid);
    }
    document.getElementById('chkSelectAll').checked = false;
    clearEmailDetailCache();
    updateBatchBar();
    updateCounts(res.counts);
    await loadCustomers();
    await refreshCenterPane(true);
    if (state.selectedEmailId) {
      await selectEmail(state.selectedEmailId, state.detailTab, true);
    }
    showToast(`Đã đánh dấu trả lời & xử lý xong ${res.updated_emails || cleanIds.length} email!`);
  }

  // ---------------- Right Detail Inspector ----------------
  function syncDetailAttachmentCheckboxes(filterFn) {
    state.checkedDetailAttIds.clear();
    for (const chk of document.querySelectorAll('#detailAttList input[type="checkbox"]')) {
      const attId = Number(chk.dataset.attId);
      const isDoc = chk.dataset.isDoc === '1';
      const nextChecked = filterFn(attId, isDoc);
      chk.checked = nextChecked;
      if (nextChecked) state.checkedDetailAttIds.add(attId);
    }
  }

  function renderThreadTimelineAndTab(em) {
    const threadList = em.thread_emails && em.thread_emails.length ? em.thread_emails : [em];
    state.currentThreadEmails = threadList;
    document.getElementById('detailThreadCount').textContent = String(threadList.length);

    const bar = document.getElementById('threadTimelineBar');
    bar.classList.toggle('hidden', threadList.length <= 1);
    if (threadList.length <= 1 && state.threadStepPopoverOpen) {
      setThreadStepPopoverOpen(false);
    }

    const curIdx = Math.max(0, threadList.findIndex((m) => m.id === em.id));
    if (threadList.length > 1) {
      document.getElementById('threadPositionLabel').textContent = `Luồng ${curIdx + 1}/${threadList.length} ▾`;
      document.getElementById('btnPrevThreadMail').disabled = curIdx <= 0;
      document.getElementById('btnNextThreadMail').disabled = curIdx >= threadList.length - 1;

      const pillsWrap = document.getElementById('threadStepPills');
      pillsWrap.replaceChildren();
      threadList.forEach((m, idx) => {
        const who = m.direction === 'outbound'
          ? 'Bạn'
          : (m.sender_name || (m.sender_email || '').split('@')[0] || 'Mail');
        const shortWho = who.length > 22 ? who.slice(0, 21) + '…' : who;
        const pill = mkEl(
          'button',
          'thread-step-pill' + (m.id === em.id ? ' active' : ''),
          `#${idx + 1} • ${shortWho} (${fmtDate(m.received_at)})`
        );
        pill.type = 'button';
        pill.title = `${m.sender_name || m.sender_email} • ${fmtDate(m.received_at)}\n${m.subject || ''}`;
        pill.addEventListener('click', () => {
          setThreadStepPopoverOpen(false);
          selectEmail(m.id, 'mail');
        });
        pillsWrap.appendChild(pill);
      });
    }

    if (state.detailTab === 'thread') {
      renderThreadCardsListDom(em);
      state.threadCardsDirty = false;
    } else {
      state.threadCardsDirty = true;
    }
  }

  function renderThreadCardsListDom(em) {
    const threadList = state.currentThreadEmails && state.currentThreadEmails.length ? state.currentThreadEmails : [em];
    const cardsBox = document.getElementById('detailThreadList');
    cardsBox.replaceChildren();
    document.getElementById('btnReverseThreadOrder').textContent = state.threadOrderAsc
      ? 'Thứ tự: Cũ → Mới'
      : 'Thứ tự: Mới → Cũ';

    const ordered = state.threadOrderAsc ? [...threadList] : [...threadList].reverse();
    for (const m of ordered) {
      const origIdx = threadList.findIndex((x) => x.id === m.id) + 1;
      const isCurrent = m.id === em.id;
      const card = mkEl('div', 'thread-msg-card' + (isCurrent ? ' is-current' : ''));

      const hdr = mkEl('div', 'thread-msg-header');
      const left = mkEl('div', 'chip-row');
      left.appendChild(mkEl('span', 'chip' + (isCurrent ? ' chip-teal' : ''), `#${origIdx}`));
      const dirLabel = m.direction === 'outbound'
        ? 'Bạn gửi đi'
        : (m.direction === 'internal' ? 'Nội bộ' : 'Khách gửi');
      left.appendChild(mkEl('span', 'chip', dirLabel));
      const senderTxt = m.sender_name && m.sender_email && m.sender_name !== m.sender_email
        ? `${m.sender_name} <${m.sender_email}>`
        : (m.sender_email || m.sender_name || '');
      left.appendChild(mkEl('strong', '', senderTxt));
      if (isCurrent) left.appendChild(mkEl('span', 'chip chip-ok', 'Đang mở'));

      const right = mkEl('div', 'chip-row');
      const mStarBtn = mkEl('button', 'star-toggle-btn' + (m.is_starred ? ' is-starred' : ''));
      mStarBtn.type = 'button';
      mStarBtn.title = m.is_starred ? 'Bỏ gắn sao email này' : 'Gắn sao quan trọng email này';
      mStarBtn.appendChild(createStarIconSvg());
      mStarBtn.addEventListener('click', () => toggleEmailStar(m.id, !Boolean(m.is_starred), false));
      right.appendChild(mStarBtn);
      right.appendChild(mkEl('span', 'mail-time', fmtDate(m.received_at)));
      if (!isCurrent) {
        const btnOpenMsg = mkEl('button', 'btn btn-xs btn-primary', 'Xem chi tiết & Ảnh / File');
        btnOpenMsg.type = 'button';
        btnOpenMsg.addEventListener('click', () => selectEmail(m.id, 'mail'));
        right.appendChild(btnOpenMsg);
      } else {
        const btnSwitchRead = mkEl('button', 'btn btn-xs', 'Đọc khung lớn');
        btnSwitchRead.type = 'button';
        btnSwitchRead.addEventListener('click', () => setDetailTab('mail'));
        right.appendChild(btnSwitchRead);
      }
      hdr.append(left, right);

      const bodyPreview = (m.body_text || m.ai_summary || m.preview_text || '(Bấm "Xem chi tiết & Ảnh / File" để nạp toàn bộ nội dung email cũ này)').trim();
      const bodyBox = mkEl('div', 'thread-msg-body');
      appendHighlightedText(bodyBox, bodyPreview, state.searchQuery);
      card.append(hdr, bodyBox);
      cardsBox.appendChild(card);
    }
  }

  function renderDetailAttachmentGridDom() {
    const sortedAtts = state.currentDetailAttachments || [];
    const docAtts = sortedAtts.filter(isDocAttachment);
    const imgAtts = sortedAtts.filter((a) => !isDocAttachment(a));
    const attList = document.getElementById('detailAttList');
    attList.replaceChildren();
    const subtitleEl = document.getElementById('detailAttSubtitle');
    if (sortedAtts.length === 0) {
      subtitleEl.textContent = 'Email này không có file đính kèm.';
      attList.appendChild(mkEl('div', 'helper-text', 'Không có file đính kèm nào để tải.'));
      return;
    }
    subtitleEl.textContent = docAtts.length && imgAtts.length
      ? `Gồm ${docAtts.length} tài liệu chính và ${imgAtts.length} hình ảnh trong mail. Mặc định đã tích sẵn tài liệu chính.`
      : `Gồm ${sortedAtts.length} file đính kèm. Tích chọn các file muốn tải về thư mục máy tính.`;

    for (const a of sortedAtts) {
      const isDoc = isDocAttachment(a);
      const isChecked = state.checkedDetailAttIds.has(a.id);
      const item = mkEl('div', 'att-item' + (isDoc ? ' is-doc' : ''));
      const lbl = mkEl('label', 'clickable');
      lbl.style.cssText = 'display:flex;align-items:center;gap:7px;flex:1;min-width:0;';
      const chk = document.createElement('input');
      chk.type = 'checkbox';
      chk.checked = isChecked;
      chk.dataset.attId = String(a.id);
      chk.dataset.isDoc = isDoc ? '1' : '0';
      chk.addEventListener('change', () => {
        if (chk.checked) state.checkedDetailAttIds.add(a.id);
        else state.checkedDetailAttIds.delete(a.id);
      });
      const extBadge = mkEl('span', 'att-ext-tag' + (isDoc ? '' : ' is-img'), getExtBadgeLabel(a));
      const nameEl = mkEl('span', '', a.filename);
      nameEl.title = a.filename;
      nameEl.style.cssText = 'font-weight:600;font-size:12px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;';
      lbl.append(chk, extBadge, nameEl);

      const rightActions = mkEl('div', 'chip-row');
      rightActions.style.flexShrink = '0';
      const btnPrev = mkEl('button', 'btn btn-xs', 'Xem');
      btnPrev.type = 'button';
      btnPrev.title = `Xem nhanh ${a.filename} ngay trên App không cần tải về`;
      btnPrev.addEventListener('click', (ev) => {
        ev.stopPropagation();
        openAttachmentPreview(a.id, a.filename);
      });
      rightActions.append(mkEl('span', 'helper-text', fmtBytes(a.size_bytes)), btnPrev);
      item.append(lbl, rightActions);
      attList.appendChild(item);
    }
  }

  function paintEmailHeaderAndMetaDom(em) {
    const subjEl = document.getElementById('detailSubject');
    subjEl.classList.remove('is-expanded');
    subjEl.replaceChildren();
    appendHighlightedText(subjEl, em.subject || '(Không tiêu đề)', state.searchQuery);
    subjEl.title = `${em.subject || ''}\n(Bấm vào tiêu đề để mở rộng / thu gọn)`;

    const isEmStarred = Boolean(em.is_starred);
    const btnStarSingle = document.getElementById('btnToggleStarSingle');
    btnStarSingle.classList.toggle('is-starred-btn', isEmStarred);
    document.getElementById('btnToggleStarSingleText').textContent = isEmStarred ? 'Đã sao' : 'Sao';

    const badges = document.getElementById('detailBadges');
    badges.replaceChildren();
    if (isEmStarred) badges.appendChild(mkEl('span', 'chip badge-star', '★ Quan trọng'));
    if (em.customer_name) {
      badges.appendChild(
        mkEl(
          'span',
          formatEntityBadgeClass(em.customer_entity_type),
          formatEntityBadgeText(em.customer_name, em.customer_entity_type)
        )
      );
    } else if (em.direction === 'internal') {
      badges.appendChild(mkEl('span', 'chip', 'Nội bộ công ty'));
    }
    if (em.department) badges.appendChild(mkEl('span', 'chip chip-dept', em.department));
    if (em.reply_state === 'unreplied') badges.appendChild(mkEl('span', 'chip chip-urgent', 'Chưa trả lời'));
    if (em.reply_state === 'waiting_reply') badges.appendChild(mkEl('span', 'chip chip-warn', 'Chờ phản hồi'));
    if (em.reply_state === 'replied') badges.appendChild(mkEl('span', 'chip chip-ok', 'Đã phản hồi'));
    if (em.ai_priority === 'urgent') badges.appendChild(mkEl('span', 'chip chip-urgent', 'Khẩn'));

    const meta = document.getElementById('detailMetaGrid');
    meta.replaceChildren();

    const singleRow = mkEl('div', 'meta-single-row');
    const peopleInline = mkEl('div', 'meta-people-inline');
    const senderDisplay = em.sender_name && em.sender_email && em.sender_name !== em.sender_email
      ? `${em.sender_name} <${em.sender_email}>`
      : (em.sender_email || em.sender_name || 'Không rõ');
    const fromSeg = mkEl('span', 'meta-from-seg');
    fromSeg.title = `Từ: ${senderDisplay}`;
    fromSeg.append(mkEl('strong', '', 'Từ: '), document.createTextNode(senderDisplay));
    peopleInline.appendChild(fromSeg);

    const toList = ((em.recipients || {}).to || []).map((r) => r.email || r.name).filter(Boolean);
    const ccList = ((em.recipients || {}).cc || []).map((r) => r.email || r.name).filter(Boolean);
    const allRecips = [...toList, ...ccList];
    let fullBox = null;
    if (allRecips.length > 0) {
      peopleInline.appendChild(mkEl('span', 'meta-arrow-sep', '→'));
      const toSeg = mkEl('span', 'meta-to-seg');
      toSeg.title = `Đến: ${allRecips.join(', ')}`;
      toSeg.append(mkEl('strong', '', 'Đến: '), document.createTextNode(allRecips[0]));
      peopleInline.appendChild(toSeg);

      if (allRecips.length > 1 || ccList.length > 0) {
        const extraCount = Math.max(0, allRecips.length - 1);
        const btnLabel = extraCount > 0
          ? `+${extraCount}${ccList.length ? ' / CC' : ''} ▾`
          : `CC (${ccList.length}) ▾`;
        const expandBtn = mkEl('button', 'meta-expand-btn', btnLabel);
        expandBtn.type = 'button';
        fullBox = mkEl('div', 'meta-full-recips hidden');
        if (toList.length) {
          const toRow = mkEl('div');
          toRow.append(mkEl('strong', '', 'Người nhận: '), document.createTextNode(toList.join(', ')));
          fullBox.appendChild(toRow);
        }
        if (ccList.length) {
          const ccRow = mkEl('div');
          ccRow.append(mkEl('strong', '', 'CC: '), document.createTextNode(ccList.join(', ')));
          fullBox.appendChild(ccRow);
        }
        expandBtn.addEventListener('click', (ev) => {
          ev.stopPropagation();
          const isHidden = fullBox.classList.toggle('hidden');
          expandBtn.textContent = isHidden ? btnLabel : 'Thu gọn ▴';
        });
        peopleInline.appendChild(expandBtn);
      }
    }

    singleRow.append(peopleInline, mkEl('span', 'mail-time', fmtDate(em.received_at)));
    meta.appendChild(singleRow);
    if (fullBox) meta.appendChild(fullBox);

    document.getElementById('detailAiSummary').textContent =
      em.ai_summary || em.preview_text || 'Bấm "Thao tác ▾ → Phân tích lại AI" để trích xuất tóm tắt & đầu việc cho email này.';
  }

  function applyFullEmailDetailToInspector(em, forceReloadBody = false) {
    state.currentEmail = em;
    state.checkedDetailAttIds.clear();

    paintEmailHeaderAndMetaDom(em);

    const threadArr = em.thread_emails || [];
    const allThreadStarred = threadArr.length > 0 && threadArr.every((m) => Boolean(m.is_starred));
    const btnStarThread = document.getElementById('btnStarEntireThread');
    btnStarThread.classList.toggle('hidden', threadArr.length <= 1);
    btnStarThread.classList.toggle('is-starred-btn', allThreadStarred);
    btnStarThread.textContent = allThreadStarred
      ? `★ Đã sao luồng (${threadArr.length})`
      : `★ Sao cả luồng (${threadArr.length})`;

    const refsRow = document.getElementById('detailRefsRow');
    refsRow.replaceChildren();
    for (const refCode of em.extracted_refs || []) {
      const chip = mkEl('button', 'chip chip-teal', refCode);
      chip.type = 'button';
      chip.title = `Tìm mọi email liên quan mã ${refCode}`;
      chip.addEventListener('click', () => {
        document.getElementById('globalSearchInput').value = refCode;
        state.searchQuery = refCode;
        syncSearchClearBtnUi();
        state.customerId = null;
        state.customerName = '';
        if (!['received', 'sent'].includes(state.view)) state.view = 'received';
        refreshNavigationHighlight();
        refreshCenterPane();
      });
      refsRow.appendChild(chip);
    }

    const nonNoiseAtts = (em.attachments || []).filter((a) => !a.is_inline_noise);
    const baseAtts = nonNoiseAtts.length ? nonNoiseAtts : (em.attachments || []);
    const sortedAtts = [...baseAtts].sort((a, b) => Number(isDocAttachment(b)) - Number(isDocAttachment(a)));
    state.currentDetailAttachments = sortedAtts;

    const docAtts = sortedAtts.filter(isDocAttachment);
    const imgAtts = sortedAtts.filter((a) => !isDocAttachment(a));
    const quickVisibleAtts = nonNoiseAtts
      .filter((a) => !isInlineEmbeddedImage(a))
      .sort((a, b) => Number(isDocAttachment(b)) - Number(isDocAttachment(a)));
    document.getElementById('detailAttCount').textContent = String(sortedAtts.length);

    const defaultOnlyDocs = docAtts.length > 0 && imgAtts.length > 0;
    const defaultQuickOnly = quickVisibleAtts.length > 0 && quickVisibleAtts.length < sortedAtts.length;
    const quickIdSet = new Set(quickVisibleAtts.map((x) => x.id));
    for (const a of sortedAtts) {
      const shouldCheck = defaultQuickOnly
        ? quickIdSet.has(a.id)
        : (defaultOnlyDocs ? isDocAttachment(a) : true);
      if (shouldCheck) {
        state.checkedDetailAttIds.add(a.id);
      }
    }

    // Only show #quickAttStrip in reading tab when real attached documents/files exist (never for image001.gif inline images!)
    const quickStrip = document.getElementById('quickAttStrip');
    quickStrip.classList.toggle('hidden', quickVisibleAtts.length === 0);
    if (quickVisibleAtts.length > 0) {
      const qDocs = quickVisibleAtts.filter(isDocAttachment);
      const qImgs = quickVisibleAtts.filter((a) => !isDocAttachment(a));
      const parts = [];
      if (qDocs.length) parts.push(`${qDocs.length} tài liệu`);
      if (qImgs.length) parts.push(`${qImgs.length} ảnh`);
      document.getElementById('quickAttText').textContent = `${quickVisibleAtts.length} tệp (${parts.join(' • ')})`;
      const pillsBox = document.getElementById('quickAttPills');
      pillsBox.replaceChildren();
      for (const previewAtt of quickVisibleAtts.slice(0, 3)) {
        const p = mkEl('button', 'quick-att-pill clickable', `👁 ${previewAtt.filename}`);
        p.type = 'button';
        p.title = `Bấm để xem nhanh ${previewAtt.filename} (${fmtBytes(previewAtt.size_bytes)}) ngay trên App`;
        p.addEventListener('click', () => openAttachmentPreview(previewAtt.id, previewAtt.filename));
        pillsBox.appendChild(p);
      }
      if (quickVisibleAtts.length > 3) {
        pillsBox.appendChild(mkEl('span', 'helper-text', `+${quickVisibleAtts.length - 3}`));
      }
    }

    setAiSummaryOpen(state.aiSummaryOpen);

    if (state.detailTab === 'files') {
      renderDetailAttachmentGridDom();
      state.attGridDirty = false;
    } else {
      state.attGridDirty = true;
    }

    const mailTasks = em.tasks || [];
    const openTaskCnt = mailTasks.filter((t) => t.status !== 'completed').length;
    document.getElementById('detailTaskCount').textContent = String(openTaskCnt);
    renderDetailTasks(mailTasks, Boolean(em.user_handled));
    renderThreadTimelineAndTab(em);

    const btnHandled = document.getElementById('btnMarkEmailHandled');
    const isFullyDone = Boolean(em.user_handled) && openTaskCnt === 0 && em.reply_state !== 'unreplied';
    btnHandled.textContent = isFullyDone ? '✓ Đã xong' : '✓ Xong';
    btnHandled.classList.toggle('is-active', isFullyDone);
    document.getElementById('replyDraftInput').value = em.suggested_reply || '';

    const iframe = document.getElementById('emailBodyFrame');
    const targetUrl = buildEmailBodyHtmlUrl(em.id, forceReloadBody ? String(Date.now()) : '');
    if (iframe.hasAttribute('srcdoc')) {
      iframe.removeAttribute('srcdoc');
    }
    if (forceReloadBody || iframe.dataset.loadedUrl !== targetUrl) {
      iframe.dataset.loadedUrl = targetUrl;
      iframe.src = targetUrl;
    }
  }

  async function selectEmail(emailId, preferredTab = null, forceFresh = false) {
    const numId = Number(emailId);
    const isSameEmail = state.selectedEmailId === numId;
    state.selectedEmailId = numId;

    // 1. O(1) row selection highlight — ZERO list DOM rebuild, ZERO scroll stutter!
    updateSelectedEmailRowHighlight(numId);
    if (state.detailMoreOpen) setDetailMoreActionsOpen(false);
    if (state.threadStepPopoverOpen) setThreadStepPopoverOpen(false);

    if (state.selectAbortCtrl) {
      state.selectAbortCtrl.abort();
      state.selectAbortCtrl = null;
    }
    const reqSeq = ++state.selectReqSeq;

    document.getElementById('detailEmptyState').classList.add('hidden');
    document.getElementById('detailContentWrap').classList.remove('hidden');
    const nextTab = preferredTab || (isSameEmail ? state.detailTab : 'mail');
    state.detailTab = nextTab;
    for (const btn of document.querySelectorAll('#detailTabsBar [data-detail-tab]')) {
      const active = btn.dataset.detailTab === nextTab;
      btn.classList.toggle('active', active);
      btn.setAttribute('aria-selected', active ? 'true' : 'false');
    }
    for (const panel of document.querySelectorAll('[data-tab-panel]')) {
      panel.classList.toggle('hidden', panel.dataset.tabPanel !== nextTab);
    }

    // 2. Instant 0ms hit from in-memory LRU detail cache when revisiting an email
    if (!forceFresh && state.emailDetailCache.has(numId)) {
      applyFullEmailDetailToInspector(state.emailDetailCache.get(numId), false);
      return;
    }

    // 3. Instant 0ms optimistic header & parallel iframe body stream from in-memory list item!
    const listPreview = state.emails.find((m) => m.id === numId);
    const iframe = document.getElementById('emailBodyFrame');
    let startedParallelBodyStream = false;
    if (listPreview) {
      paintEmailHeaderAndMetaDom(listPreview);
      if (listPreview.body_status === 'hydrated' && !forceFresh) {
        const earlyUrl = buildEmailBodyHtmlUrl(numId);
        if (iframe.hasAttribute('srcdoc')) iframe.removeAttribute('srcdoc');
        if (iframe.dataset.loadedUrl !== earlyUrl) {
          iframe.dataset.loadedUrl = earlyUrl;
          iframe.src = earlyUrl;
        }
        startedParallelBodyStream = true;
      } else if (listPreview.body_status !== 'hydrated') {
        const previewEsc = String(listPreview.preview_text || 'Đang tải đầy đủ nội dung thư...')
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;');
        iframe.dataset.loadedUrl = '';
        iframe.srcdoc = `<!doctype html><html><head><meta charset="utf-8"><style>body{font-family:'Segoe UI',system-ui,sans-serif;font-size:13.5px;line-height:1.58;color:#0f172a;margin:16px 18px;white-space:pre-wrap;}</style></head><body>${previewEsc}</body></html>`;
      }
    }

    // 4. Fetch lightweight (~5KB) JSON metadata without multi-MB body_html
    const ctrl = new AbortController();
    state.selectAbortCtrl = ctrl;
    try {
      const data = await api(`/api/emails/${numId}?hydrate=true&include_html=false`, {
        signal: ctrl.signal,
      });
      if (reqSeq !== state.selectReqSeq) return;
      const em = data.email;
      if (state.emailDetailCache.size >= 60) {
        const oldestKey = state.emailDetailCache.keys().next().value;
        state.emailDetailCache.delete(oldestKey);
      }
      state.emailDetailCache.set(numId, em);
      applyFullEmailDetailToInspector(em, Boolean(em.did_hydrate_or_heal) || !startedParallelBodyStream && forceFresh);
    } catch (err) {
      if (err && err.name === 'AbortError') return;
      throw err;
    }
  }

  function renderDetailTasks(tasks, isEmailHandled = false) {
    const box = document.getElementById('detailTasksList');
    box.replaceChildren();
    const openTasks = (tasks || []).filter((t) => t.status !== 'completed');
    const doneCount = (tasks || []).length - openTasks.length;

    if (!openTasks.length) {
      const msg = (doneCount > 0 || isEmailHandled)
        ? '✓ Đã xử lý xong công việc của email này (sẽ không hiện nhắc lại nữa).'
        : 'Chưa có nhắc hẹn nào đang mở. Bạn có thể bấm "+ Nhắc sau 30p" hoặc "+ Đặt lịch hẹn".';
      box.appendChild(mkEl('div', 'helper-text', msg));
      return;
    }
    for (const t of openTasks) {
      const isOverdue = isPastDue(t.due_at);
      const row = mkEl('div', 'task-item-card' + (isOverdue ? ' overdue' : ''));
      const left = mkEl('div');
      const title = mkEl('div', '', t.title);
      title.style.fontWeight = '700';
      const sub = mkEl('div', 'helper-text', t.due_at ? `Hạn / Nhắc: ${fmtDate(t.due_at)}` : 'Không đặt hạn giờ');
      left.append(title, sub);

      const right = mkEl('div');
      right.style.cssText = 'display:flex;gap:5px;flex-wrap:wrap;';
      const bDone = mkEl('button', 'btn btn-sm btn-primary', '✓ Đã xong');
      bDone.type = 'button';
      bDone.addEventListener('click', async () => {
        const res = await api(`/api/tasks/${t.id}/complete`, { method: 'POST' });
        updateCounts(res.counts);
        showToast('Đã hoàn thành! Công việc này sẽ không hiện nhắc lại nữa.');
        await loadCustomers();
        await selectEmail(state.selectedEmailId, 'work');
        if (['tasks_board', 'appointments'].includes(state.view)) await loadAndRenderTasksBoard();
        else await refreshCenterPane(true);
      });
      const bPush = mkEl('button', 'btn btn-sm', 'Lịch Outlook');
      bPush.type = 'button';
      bPush.addEventListener('click', async () => {
        await api(`/api/tasks/${t.id}/push-outlook`, { method: 'POST' });
        showToast('Đã đẩy nhắc hẹn sang Outlook Calendar / Task.');
      });
      right.append(bDone, bPush);
      row.append(left, right);
      box.appendChild(row);
    }
  }

  // ---------------- Manual Download & Export Dialog ----------------
  function openDownloadModal({ mode, attachmentIds = [], emailIds = [] }) {
    state.downloadContext = { mode, attachmentIds, emailIds };
    document.getElementById('downloadResultBox').classList.add('hidden');
    document.getElementById('btnOpenSavedFolder').classList.add('hidden');

    const isExportMail = mode === 'export_mails';
    document.getElementById('exportFormatField').classList.toggle('hidden', !isExportMail);
    document.getElementById('lblSkipNoiseDownload').classList.toggle('hidden', isExportMail);

    // Disable .msg option if Outlook Classic isn't installed on this machine
    const msgOpt = document.querySelector('#exportFormatSelect option[value="msg"]');
    if (msgOpt && state.environment && state.environment.classic_outlook_installed === false) {
      msgOpt.disabled = true;
      msgOpt.textContent = 'Chuẩn .MSG (Chỉ khả dụng trên máy cài Outlook Classic — hãy chọn .EML)';
    }

    const summary = isExportMail
      ? `Chuẩn bị xuất lưu ${emailIds.length} email đã chọn.`
      : (attachmentIds.length
          ? `Chuẩn bị tải ${attachmentIds.length} file đính kèm đã tích chọn.`
          : `Chuẩn bị tải toàn bộ file đính kèm từ ${emailIds.length} email đã chọn.`);
    document.getElementById('downloadSummaryText').textContent = summary;

    if (!document.getElementById('downloadTargetDir').value && state.settings.last_download_dir) {
      document.getElementById('downloadTargetDir').value = state.settings.last_download_dir;
    }
    document.getElementById('downloadDialog').showModal();
  }

  document.getElementById('btnBrowseDownloadFolder').addEventListener('click', async () => {
    const res = await api('/api/desktop/pick-folder', { method: 'POST' });
    if (res.ok && res.folder) {
      document.getElementById('downloadTargetDir').value = res.folder;
    }
  });

  document.getElementById('btnConfirmDownload').addEventListener('click', async () => {
    const targetDir = document.getElementById('downloadTargetDir').value.trim();
    const organize = document.getElementById('chkOrganizeByCustomer').checked;
    const ctx = state.downloadContext;
    const resBox = document.getElementById('downloadResultBox');
    resBox.classList.remove('hidden');
    resBox.textContent = 'Đang xử lý tải và lưu file...';

    try {
      let report;
      if (ctx.mode === 'export_mails') {
        const fmt = document.getElementById('exportFormatSelect').value;
        report = await api('/api/emails/export', {
          method: 'POST',
          json: { email_ids: ctx.emailIds, format: fmt, target_dir: targetDir, organize_by_customer: organize },
        });
      } else {
        const hideNoise = document.getElementById('chkSkipNoiseDownload').checked;
        report = await api('/api/attachments/download', {
          method: 'POST',
          json: {
            attachment_ids: ctx.attachmentIds,
            email_ids: ctx.emailIds,
            target_dir: targetDir,
            organize_by_customer: organize,
            hide_noise: hideNoise,
          },
        });
      }

      const savedCnt = (report.saved_files || []).length;
      const errCnt = (report.errors || []).length;
      state.lastSavedFolder = report.target_dir || targetDir;
      document.getElementById('downloadTargetDir').value = state.lastSavedFolder;
      resBox.textContent = `Hoàn tất: Đã lưu ${savedCnt} file vào "${state.lastSavedFolder}"` +
        (errCnt ? ` (${errCnt} lỗi: ${report.errors[0]})` : '');
      if (savedCnt > 0) {
        document.getElementById('btnOpenSavedFolder').classList.remove('hidden');
      }
    } catch (err) {
      resBox.textContent = `Lỗi khi tải: ${err.message}`;
    }
  });

  document.getElementById('btnOpenSavedFolder').addEventListener('click', async () => {
    if (state.lastSavedFolder) {
      await api('/api/desktop/open-folder', { method: 'POST', json: { path: state.lastSavedFolder } });
    }
  });

  // ---------------- Onboarding Wizard ----------------
  async function autoFillOnboardingImapIfEmpty() {
    try {
      const disc = await api('/api/connectors/discover-imap', {
        method: 'POST',
        json: { email_address: document.getElementById('onbImapEmail').value.trim() },
      });
      if (disc.email_address && !document.getElementById('onbImapEmail').value.trim()) {
        document.getElementById('onbImapEmail').value = disc.email_address;
      }
      if (disc.host && !document.getElementById('onbImapHost').value.trim()) {
        document.getElementById('onbImapHost').value = disc.host;
        document.getElementById('onbImapPort').value = String(disc.port || 993);
      }
    } catch (_e) {
      // Best-effort autofill
    }
  }

  function setOnboardingConnector(ctype) {
    state.onboardingConnector = ctype;
    for (const card of document.querySelectorAll('#connectorTypeCards .connector-option')) {
      card.classList.toggle('active', card.dataset.ctype === ctype);
    }
    document.getElementById('imapConfigFields').classList.toggle('hidden', ctype !== 'imap_direct');
    document.getElementById('graphConfigFields').classList.toggle('hidden', ctype !== 'graph_oauth');
    if (ctype === 'imap_direct') {
      autoFillOnboardingImapIfEmpty();
    }
  }

  for (const card of document.querySelectorAll('#connectorTypeCards .connector-option')) {
    card.addEventListener('click', () => setOnboardingConnector(card.dataset.ctype));
  }

  document.getElementById('onbImapPreset').addEventListener('change', (e) => {
    const map = {
      gmail: ['imap.gmail.com', 993],
      zoho: ['imap.zoho.com', 993],
      yahoo: ['imap.mail.yahoo.com', 993],
    };
    if (map[e.target.value]) {
      document.getElementById('onbImapHost').value = map[e.target.value][0];
      document.getElementById('onbImapPort').value = map[e.target.value][1];
    }
  });

  document.getElementById('onbAiProvider').addEventListener('change', (e) => {
    const p = e.target.value;
    document.getElementById('onbAiKeyWrap').classList.toggle('hidden', p === 'offline');
    document.getElementById('onbOpenAiCompatRow').classList.toggle('hidden', p !== 'openai_compat');
  });

  function stopGraphPollTimer() {
    if (state.graphPollTimer) {
      clearInterval(state.graphPollTimer);
      state.graphPollTimer = null;
    }
  }

  document.getElementById('onboardingDialog').addEventListener('close', stopGraphPollTimer);

  document.getElementById('btnStartGraphDeviceCode').addEventListener('click', async () => {
    stopGraphPollTimer();
    const cid = document.getElementById('onbGraphClientId').value.trim();
    const tenant = document.getElementById('onbGraphTenant').value.trim() || 'common';
    const st = document.getElementById('graphDeviceCodeStatus');
    try {
      const dc = await api('/api/connectors/graph/device-code', {
        method: 'POST',
        json: { client_id: cid, tenant },
      });
      st.textContent = dc.message || `Mở ${dc.verification_uri} và nhập mã: ${dc.user_code}`;
      state.graphPollTimer = setInterval(async () => {
        try {
          const poll = await api('/api/connectors/graph/poll-token', {
            method: 'POST',
            json: { client_id: cid, device_code: dc.device_code, tenant },
          });
          if (poll.access_token) {
            stopGraphPollTimer();
            state.graphTokenBundle = JSON.stringify(poll);
            st.textContent = 'Đăng nhập Microsoft 365 thành công! Hãy bấm Bước 2 bên dưới.';
          } else if (['expired_token', 'authorization_declined', 'bad_verification_code'].includes(poll.error)) {
            stopGraphPollTimer();
            st.textContent = `Phiên đăng nhập kết thúc: ${poll.error}`;
          }
        } catch (pollErr) {
          stopGraphPollTimer();
          st.textContent = `Lỗi kiểm tra OAuth: ${pollErr.message}`;
        }
      }, 4500);
    } catch (err) {
      st.textContent = `Lỗi OAuth: ${err.message}`;
    }
  });

  function collectOnboardingPayload() {
    return {
      connector_type: state.onboardingConnector,
      host: document.getElementById('onbImapHost').value.trim(),
      port: Number(document.getElementById('onbImapPort').value || 993),
      email_address: document.getElementById('onbImapEmail').value.trim(),
      password: document.getElementById('onbImapPass').value,
      client_id: document.getElementById('onbGraphClientId').value.trim(),
      tenant: document.getElementById('onbGraphTenant').value.trim() || 'common',
      token_bundle: state.graphTokenBundle,
    };
  }

  document.getElementById('btnProbeAndLoadFolders').addEventListener('click', async () => {
    const msgEl = document.getElementById('probeStatusMsg');
    msgEl.textContent = 'Đang kiểm tra kết nối...';
    try {
      const payload = collectOnboardingPayload();
      const status = await api('/api/connectors/test', { method: 'POST', json: payload });
      msgEl.textContent = status.message;
      if (!status.ok) return;

      if ((status.detected_emails || []).length && !document.getElementById('onbMyEmails').value.trim()) {
        document.getElementById('onbMyEmails').value = status.detected_emails.join(', ');
      }
      if ((status.detected_domains || []).length && !document.getElementById('onbInternalDomains').value.trim()) {
        document.getElementById('onbInternalDomains').value = status.detected_domains.join(', ');
      }

      const fRes = await api('/api/connectors/folders', { method: 'POST', json: payload });
      state.discoveredFolders = fRes.folders || [];
      const fBox = document.getElementById('onbFolderChecklist');
      fBox.replaceChildren();

      for (const f of state.discoveredFolders) {
        const defaultCheck = f.folder_role === 'inbox' || f.folder_role === 'sent';
        const lbl = mkEl('label', 'clickable');
        lbl.style.cssText = 'display:flex;align-items:center;justify-content:space-between;padding:4px 6px;border-radius:4px;';
        const left = mkEl('span');
        left.style.cssText = 'display:flex;align-items:center;gap:8px;';
        const chk = document.createElement('input');
        chk.type = 'checkbox';
        chk.checked = defaultCheck;
        chk.dataset.folderJson = JSON.stringify(f);
        left.append(chk, mkEl('span', '', f.folder_path));
        lbl.append(left, mkEl('span', 'badge', `${f.item_count} mail • ${f.folder_role}`));
        fBox.appendChild(lbl);
      }
      document.getElementById('foldersStepWrap').classList.remove('hidden');
    } catch (err) {
      msgEl.textContent = `Lỗi: ${err.message}`;
    }
  });

  document.getElementById('btnFinishOnboarding').addEventListener('click', async () => {
    const base = collectOnboardingPayload();
    const selectedFolders = [];
    for (const chk of document.querySelectorAll('#onbFolderChecklist input[type="checkbox"]:checked')) {
      selectedFolders.push(JSON.parse(chk.dataset.folderJson));
    }
    const myEmails = document.getElementById('onbMyEmails').value.split(',').map((s) => s.trim()).filter(Boolean);
    const internalDoms = document.getElementById('onbInternalDomains').value.split(',').map((s) => s.trim()).filter(Boolean);

    await api('/api/onboarding/complete', {
      method: 'POST',
      json: {
        ...base,
        selected_folders: selectedFolders,
        my_emails: myEmails,
        internal_domains: internalDoms,
        ai_provider: document.getElementById('onbAiProvider').value,
        ai_api_key: document.getElementById('onbAiKey').value.trim(),
        ai_base_url: document.getElementById('onbAiBaseUrl').value.trim(),
        ai_model: document.getElementById('onbAiModel').value.trim(),
        run_initial_sync: true,
      },
    });
    document.getElementById('onboardingDialog').close();
    showToast('Đã lưu thiết lập! Đang đồng bộ và phân tích hộp thư...');
    await refreshAll();
  });

  // ---------------- Event Wiring ----------------
  for (const item of document.querySelectorAll('#smartNavList .nav-item')) {
    item.addEventListener('click', () => {
      state.view = item.dataset.view;
      state.customerId = null;
      state.customerName = '';
      state.departmentFilter = '';
      if (['received', 'sent'].includes(state.view) && ['user_received', 'user_sent'].includes(state.filterDirection)) {
        state.filterDirection = '';
        const dirSel = document.getElementById('filterDirectionSelect');
        if (dirSel) dirSel.value = '';
      }
      if (state.view === 'internal') {
        state.entityTypeFilter = 'all';
      }
      refreshNavigationHighlight();
      refreshCenterPane();
    });
  }

  for (const tab of document.querySelectorAll('#directoryTypeTabs [data-dir-type]')) {
    tab.addEventListener('click', () => {
      state.entityTypeFilter = tab.dataset.dirType || 'all';
      state.customerId = null;
      state.customerName = '';
      state.departmentFilter = '';
      if (['tasks_board', 'appointments', 'attachments_gallery', 'internal'].includes(state.view)) {
        state.view = 'received';
      }
      refreshNavigationHighlight();
      refreshCenterPane();
    });
  }

  document.getElementById('customerFilterInput').addEventListener('input', renderCustomerSidebar);

  // ---------------- Word-by-Word Search Highlighting & Advanced Filters ----------------
  function foldViTextJs(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'd')
      .toLowerCase();
  }

  function hasViDiacriticsJs(tok) {
    const lower = String(tok || '').toLowerCase();
    return foldViTextJs(lower) !== lower;
  }

  function parseSearchHighlightTokens(rawQuery) {
    const q = String(rawQuery || '').trim();
    if (!q) return [];
    const tokens = [];
    const quoteRe = /"([^"]+)"/g;
    let m;
    while ((m = quoteRe.exec(q)) !== null) {
      const phrase = m[1].trim();
      if (phrase) tokens.push(phrase);
    }
    const rest = q.replace(quoteRe, ' ');
    for (const part of rest.split(/\s+/)) {
      const cleaned = part.replace(/^[,;:|()[\]{}<>'`]+|[,;:|()[\]{}<>'`]+$/g, '');
      if (cleaned.length >= 2 || /\d/.test(cleaned)) {
        tokens.push(cleaned);
      }
    }
    return Array.from(new Set(tokens));
  }

  function findHighlightRangesInText(text, tokens) {
    if (!text || !tokens.length) return [];
    const lowerOrig = text.toLowerCase();
    let foldedStr = '';
    const origStarts = [];
    const origEnds = [];
    for (let i = 0; i < text.length; ) {
      const cp = text.codePointAt(i);
      const chLen = cp > 0xffff ? 2 : 1;
      const ch = text.slice(i, i + chLen);
      const fCh = foldViTextJs(ch);
      for (let k = 0; k < fCh.length; k += 1) {
        foldedStr += fCh[k];
        origStarts.push(i);
        origEnds.push(i + chLen);
      }
      i += chLen;
    }

    const rawRanges = [];
    for (const tok of tokens) {
      if (!tok) continue;
      if (hasViDiacriticsJs(tok)) {
        const needle = tok.toLowerCase();
        let pos = 0;
        while (pos < lowerOrig.length) {
          const idx = lowerOrig.indexOf(needle, pos);
          if (idx === -1) break;
          rawRanges.push([idx, idx + needle.length]);
          pos = idx + Math.max(1, needle.length);
        }
      } else {
        const fNeedle = foldViTextJs(tok);
        if (!fNeedle) continue;
        let pos = 0;
        while (pos < foldedStr.length) {
          const idx = foldedStr.indexOf(fNeedle, pos);
          if (idx === -1) break;
          const oStart = origStarts[idx];
          const oEnd = origEnds[idx + fNeedle.length - 1];
          if (oStart !== undefined && oEnd !== undefined && oEnd > oStart) {
            rawRanges.push([oStart, oEnd]);
          }
          pos = idx + Math.max(1, fNeedle.length);
        }
      }
    }
    if (!rawRanges.length) return [];
    rawRanges.sort((a, b) => (a[0] - b[0]) || (b[1] - a[1]));
    const merged = [rawRanges[0]];
    for (let i = 1; i < rawRanges.length; i += 1) {
      const prev = merged[merged.length - 1];
      const cur = rawRanges[i];
      if (cur[0] <= prev[1]) {
        prev[1] = Math.max(prev[1], cur[1]);
      } else {
        merged.push(cur);
      }
    }
    return merged.slice(0, 120);
  }

  function appendHighlightedText(container, text, rawQuery) {
    const str = String(text || '');
    const tokens = parseSearchHighlightTokens(rawQuery);
    const ranges = findHighlightRangesInText(str, tokens);
    if (!ranges.length) {
      container.textContent = str;
      return;
    }
    let cursor = 0;
    for (const [start, end] of ranges) {
      if (start > cursor) {
        container.appendChild(document.createTextNode(str.slice(cursor, start)));
      }
      container.appendChild(mkEl('mark', 'owa-hl', str.slice(start, end)));
      cursor = end;
    }
    if (cursor < str.length) {
      container.appendChild(document.createTextNode(str.slice(cursor)));
    }
  }

  function highlightHtmlWithQuery(rawHtml, rawQuery) {
    const tokens = parseSearchHighlightTokens(rawQuery);
    if (!tokens.length || !rawHtml) return rawHtml;
    try {
      const parser = new DOMParser();
      const doc = parser.parseFromString(`<!doctype html><html><body>${rawHtml}</body></html>`, 'text/html');
      const skipTags = new Set(['SCRIPT', 'STYLE', 'NOSCRIPT', 'TEXTAREA', 'TITLE']);
      const walker = doc.createTreeWalker(doc.body, NodeFilter.SHOW_TEXT);
      const textNodes = [];
      let curNode;
      while ((curNode = walker.nextNode())) {
        const parentTag = curNode.parentElement ? curNode.parentElement.tagName : '';
        if (!skipTags.has(parentTag) && curNode.nodeValue && curNode.nodeValue.trim()) {
          textNodes.push(curNode);
        }
      }
      for (const tNode of textNodes) {
        const val = tNode.nodeValue;
        const ranges = findHighlightRangesInText(val, tokens);
        if (!ranges.length) continue;
        const frag = doc.createDocumentFragment();
        let cursor = 0;
        for (const [start, end] of ranges) {
          if (start > cursor) {
            frag.appendChild(doc.createTextNode(val.slice(cursor, start)));
          }
          const mark = doc.createElement('mark');
          mark.className = 'owa-hl';
          mark.textContent = val.slice(start, end);
          frag.appendChild(mark);
          cursor = end;
        }
        if (cursor < val.length) {
          frag.appendChild(doc.createTextNode(val.slice(cursor)));
        }
        tNode.parentNode.replaceChild(frag, tNode);
      }
      return doc.body.innerHTML;
    } catch (_err) {
      return rawHtml;
    }
  }

  function updateAdvFilterIndicator() {
    const activeItems = [];
    if (state.filterSender) activeItems.push({ label: `Từ: ${state.filterSender}`, clear: () => { state.filterSender = ''; document.getElementById('filterSenderInput').value = ''; } });
    if (state.filterRecipient) activeItems.push({ label: `Đến: ${state.filterRecipient}`, clear: () => { state.filterRecipient = ''; document.getElementById('filterRecipientInput').value = ''; } });
    if (state.filterDirection) {
      const sel = document.getElementById('filterDirectionSelect');
      const txt = sel && sel.selectedOptions[0] ? sel.selectedOptions[0].textContent.replace(/^Chiều mail:\s*/i, '') : state.filterDirection;
      activeItems.push({ label: txt, clear: () => { state.filterDirection = ''; document.getElementById('filterDirectionSelect').value = ''; } });
    }
    if (state.filterAttachment) {
      const sel = document.getElementById('filterAttachmentSelect');
      const txt = sel && sel.selectedOptions[0] ? sel.selectedOptions[0].textContent.replace(/^Đính kèm:\s*/i, '') : state.filterAttachment;
      activeItems.push({ label: txt, clear: () => { state.filterAttachment = ''; document.getElementById('filterAttachmentSelect').value = ''; } });
    }
    if (state.dateFrom || state.dateTo) {
      activeItems.push({
        label: `${state.dateFrom || '…'}→${state.dateTo || '…'}`,
        clear: () => {
          state.dateFrom = '';
          state.dateTo = '';
          document.getElementById('filterDateFrom').value = '';
          document.getElementById('filterDateTo').value = '';
        },
      });
    }

    const panelCnt = activeItems.length;
    const anyCnt = panelCnt + (state.searchQuery ? 1 : 0) + (state.searchScope !== 'all' ? 1 : 0);

    const btnAdv = document.getElementById('btnToggleAdvFilters');
    if (btnAdv) {
      const arrow = state.advFiltersOpen ? '▴' : '▾';
      btnAdv.textContent = panelCnt > 0 ? `Bộ lọc (${panelCnt}) ${arrow}` : `Bộ lọc ${arrow}`;
      btnAdv.classList.toggle('is-active', state.advFiltersOpen || panelCnt > 0);
      btnAdv.setAttribute('aria-expanded', state.advFiltersOpen ? 'true' : 'false');
    }

    const badgesBox = document.getElementById('activeFilterBadgesRow');
    if (badgesBox) {
      badgesBox.replaceChildren();
      for (const it of activeItems.slice(0, 2)) {
        const b = mkEl('button', 'active-filter-mini-pill clickable', `${it.label} ×`);
        b.type = 'button';
        b.title = `Bấm để bỏ lọc: ${it.label}`;
        b.addEventListener('click', () => {
          it.clear();
          updateAdvFilterIndicator();
          refreshCenterPane();
        });
        badgesBox.appendChild(b);
      }
    }

    const btnClear = document.getElementById('btnClearDates');
    if (btnClear) {
      btnClear.classList.toggle('is-active', anyCnt > 0);
      btnClear.textContent = anyCnt > 0 ? `Xóa lọc (${anyCnt})` : 'Xóa lọc';
    }
  }

  function collectKnownFilterContacts() {
    const byEmail = new Map();
    const pushEmail = (rawEmail, name = '', meta = '') => {
      const clean = String(rawEmail || '').trim().toLowerCase();
      if (!clean || !clean.includes('@')) return;
      if (!byEmail.has(clean)) {
        byEmail.set(clean, { email: clean, name: String(name || ''), meta: String(meta || '') });
      }
    };

    // Prioritize email addresses from the currently displayed email list first
    for (const em of state.emails || []) {
      pushEmail(em.sender_email, em.sender_name, em.customer_name);
      const rec = em.recipients || {};
      for (const r of [...(rec.to || []), ...(rec.cc || [])]) {
        if (r && r.email) pushEmail(r.email, r.name, em.customer_name);
      }
    }
    for (const myEm of state.settings.my_emails || []) {
      pushEmail(myEm, 'Hộp thư của tôi', '');
    }
    for (const c of state.contacts || []) {
      pushEmail(c.email, c.name, [c.company_name, c.department].filter(Boolean).join(' '));
    }
    return Array.from(byEmail.values());
  }

  function wireFilterContactAutocomplete(inputId, dropdownId, onValueChanged) {
    const inputEl = document.getElementById(inputId);
    const dropEl = document.getElementById(dropdownId);
    if (!inputEl || !dropEl) return;

    const closeSuggest = () => dropEl.classList.add('hidden');

    const renderSuggestions = () => {
      const raw = inputEl.value;
      const parts = raw.split(/[;,]/);
      const lastTok = foldViTextJs((parts[parts.length - 1] || '').trim());
      const pool = collectKnownFilterContacts();
      const matches = [];
      for (const c of pool) {
        if (
          !lastTok ||
          foldViTextJs(c.email).includes(lastTok) ||
          foldViTextJs(c.name).includes(lastTok)
        ) {
          matches.push(c);
        }
        if (matches.length >= 40) break;
      }
      if (!matches.length) {
        closeSuggest();
        return;
      }
      dropEl.replaceChildren();
      for (const c of matches) {
        const btn = mkEl('button', 'contact-suggest-item filter-mail-only-item');
        btn.type = 'button';
        btn.title = c.name && c.name.toLowerCase() !== c.email ? `${c.email} (${c.name})` : c.email;
        btn.appendChild(mkEl('span', 'filter-mail-only-text', c.email));
        btn.addEventListener('mousedown', (ev) => {
          ev.preventDefault();
          const prefix = parts.slice(0, -1).map((s) => s.trim()).filter(Boolean);
          const nextVal = appendUniqueRecipients(prefix.join('; '), [c.email]);
          inputEl.value = nextVal;
          closeSuggest();
          onValueChanged(nextVal);
        });
        dropEl.appendChild(btn);
      }
      dropEl.classList.remove('hidden');
    };

    let debounceTimer = null;
    inputEl.addEventListener('focus', renderSuggestions);
    inputEl.addEventListener('input', () => {
      renderSuggestions();
      clearTimeout(debounceTimer);
      debounceTimer = setTimeout(() => {
        onValueChanged(inputEl.value.trim());
      }, 240);
    });
    inputEl.addEventListener('keydown', (ev) => {
      if (ev.key === 'Escape') closeSuggest();
      else if (ev.key === 'Enter') {
        closeSuggest();
        clearTimeout(debounceTimer);
        onValueChanged(inputEl.value.trim());
      }
    });
    inputEl.addEventListener('blur', () => {
      setTimeout(closeSuggest, 140);
    });
  }

  let searchTimer = null;

  async function runGlobalSearchNow({ explicitSubmit = false } = {}) {
    clearTimeout(searchTimer);
    searchTimer = null;
    const inp = document.getElementById('globalSearchInput');
    const nextQ = (inp ? inp.value : '').trim();
    const changed = nextQ !== state.searchQuery;
    state.searchQuery = nextQ;
    syncSearchClearBtnUi();
    updateAdvFilterIndicator();

    if (explicitSubmit && nextQ && (state.view === 'tasks_board' || state.view === 'appointments')) {
      state.view = 'received';
      refreshNavigationHighlight();
    }

    if (!changed && !explicitSubmit) return;

    await refreshCenterPane();
    if (state.selectedEmailId && state.currentEmail) {
      paintEmailHeaderAndMetaDom(state.currentEmail);
      const frame = document.getElementById('emailBodyFrame');
      if (frame) {
        frame.src = buildEmailBodyHtmlUrl(state.selectedEmailId);
      }
    }
  }

  document.getElementById('globalSearchInput').addEventListener('input', () => {
    syncSearchClearBtnUi();
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      runGlobalSearchNow({ explicitSubmit: false });
    }, 180);
  });

  document.getElementById('globalSearchInput').addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      runGlobalSearchNow({ explicitSubmit: true });
    } else if (e.key === 'Escape') {
      const inp = e.currentTarget;
      if (inp.value || state.searchQuery) {
        e.preventDefault();
        e.stopPropagation();
        inp.value = '';
        runGlobalSearchNow({ explicitSubmit: true });
      }
    }
  });

  document.getElementById('btnRunSearch').addEventListener('click', () => {
    const inp = document.getElementById('globalSearchInput');
    if (inp && !inp.value.trim() && !state.searchQuery) {
      inp.focus();
      return;
    }
    runGlobalSearchNow({ explicitSubmit: true });
  });

  document.getElementById('btnClearSearchInput').addEventListener('click', () => {
    const inp = document.getElementById('globalSearchInput');
    if (inp) inp.value = '';
    runGlobalSearchNow({ explicitSubmit: true });
    if (inp) inp.focus();
  });

  document.getElementById('filterSearchScopeSelect').addEventListener('change', (e) => {
    state.searchScope = e.target.value || 'all';
    updateAdvFilterIndicator();
    if (state.searchQuery || document.getElementById('globalSearchInput').value.trim()) {
      runGlobalSearchNow({ explicitSubmit: true });
    }
  });

  document.getElementById('btnToggleAdvFilters').addEventListener('click', () => {
    setCustActionsMenuOpen(false);
    setAdvFiltersOpen(!state.advFiltersOpen);
  });

  document.getElementById('btnCloseAdvFilters').addEventListener('click', () => {
    setAdvFiltersOpen(false);
  });

  document.getElementById('btnToggleCustActionsMenu').addEventListener('click', () => {
    setAdvFiltersOpen(false);
    setCustActionsMenuOpen(!state.custActionsMenuOpen);
  });

  const deptPillsStrip = document.getElementById('ctxDepartmentPills');
  if (deptPillsStrip) {
    deptPillsStrip.addEventListener('wheel', (ev) => {
      if (Math.abs(ev.deltaY) > Math.abs(ev.deltaX)) {
        ev.preventDefault();
        deptPillsStrip.scrollLeft += ev.deltaY;
      }
    }, { passive: false });
  }

  document.addEventListener('mousedown', (ev) => {
    if (state.advFiltersOpen) {
      const filterBar = document.getElementById('emailFilterBar');
      if (filterBar && !filterBar.contains(ev.target)) {
        setAdvFiltersOpen(false);
      }
    }
    if (state.custActionsMenuOpen) {
      const custBar = document.getElementById('customerContextBar');
      if (custBar && !custBar.contains(ev.target)) {
        setCustActionsMenuOpen(false);
      }
    }
    if (state.detailMoreOpen) {
      const moreWrap = document.getElementById('detailMoreMenuWrap');
      if (moreWrap && !moreWrap.contains(ev.target)) {
        setDetailMoreActionsOpen(false);
      }
    }
    if (state.threadStepPopoverOpen) {
      const threadBar = document.getElementById('threadTimelineBar');
      if (threadBar && !threadBar.contains(ev.target)) {
        setThreadStepPopoverOpen(false);
      }
    }
    const openFullRecips = document.querySelector('#detailMetaGrid .meta-full-recips:not(.hidden)');
    if (openFullRecips) {
      const metaGrid = document.getElementById('detailMetaGrid');
      if (metaGrid && !metaGrid.contains(ev.target)) {
        openFullRecips.classList.add('hidden');
      }
    }
  });

  document.addEventListener('keydown', (ev) => {
    if (ev.key === 'Escape') {
      if (state.advFiltersOpen) setAdvFiltersOpen(false);
      if (state.custActionsMenuOpen) setCustActionsMenuOpen(false);
      if (state.detailMoreOpen) setDetailMoreActionsOpen(false);
      if (state.threadStepPopoverOpen) setThreadStepPopoverOpen(false);
      const openFullRecips = document.querySelector('#detailMetaGrid .meta-full-recips:not(.hidden)');
      if (openFullRecips) openFullRecips.classList.add('hidden');
    }
  });

  wireFilterContactAutocomplete('filterSenderInput', 'filterSenderSuggest', (val) => {
    state.filterSender = val;
    updateAdvFilterIndicator();
    refreshCenterPane();
  });

  wireFilterContactAutocomplete('filterRecipientInput', 'filterRecipientSuggest', (val) => {
    state.filterRecipient = val;
    updateAdvFilterIndicator();
    refreshCenterPane();
  });

  document.getElementById('filterDirectionSelect').addEventListener('change', (e) => {
    state.filterDirection = e.target.value || '';
    updateAdvFilterIndicator();
    refreshCenterPane();
  });

  document.getElementById('filterAttachmentSelect').addEventListener('change', (e) => {
    state.filterAttachment = e.target.value || '';
    updateAdvFilterIndicator();
    refreshCenterPane();
  });

  // ---------------- In-App Attachment Quick Preview & Pro Keyboard Shortcuts ----------------
  function renderSpreadsheetPreviewTable(sheet) {
    const wrap = mkEl('div', 'preview-sheet-wrap');
    const tbl = mkEl('table', 'preview-sheet-table');
    const rows = (sheet && sheet.rows) || [];
    if (!rows.length) {
      wrap.appendChild(mkEl('div', 'empty-state', 'Sheet này không có dữ liệu.'));
      return wrap;
    }
    const maxCols = rows.reduce((acc, r) => Math.max(acc, r.length), 1);
    const thead = document.createElement('thead');
    const headTr = document.createElement('tr');
    headTr.appendChild(mkEl('th', 'row-num-cell', '#'));
    const firstRow = rows[0] || [];
    for (let c = 0; c < maxCols; c += 1) {
      const th = document.createElement('th');
      appendHighlightedText(th, firstRow[c] || `Cột ${c + 1}`, state.searchQuery);
      headTr.appendChild(th);
    }
    thead.appendChild(headTr);
    tbl.appendChild(thead);

    const tbody = document.createElement('tbody');
    for (let rIdx = 1; rIdx < rows.length; rIdx += 1) {
      const tr = document.createElement('tr');
      tr.appendChild(mkEl('td', 'row-num-cell', String(rIdx)));
      const rVals = rows[rIdx] || [];
      for (let c = 0; c < maxCols; c += 1) {
        const td = document.createElement('td');
        appendHighlightedText(td, rVals[c] || '', state.searchQuery);
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    tbl.appendChild(tbody);
    wrap.appendChild(tbl);
    return wrap;
  }

  function renderCurrentAttachmentPreviewBody() {
    const data = state.previewPayload;
    const body = document.getElementById('attPreviewBody');
    const tabsBar = document.getElementById('attPreviewSheetTabs');
    const btnPdfMode = document.getElementById('btnTogglePdfTextMode');
    body.replaceChildren();
    tabsBar.replaceChildren();
    tabsBar.classList.add('hidden');
    btnPdfMode.classList.add('hidden');
    if (!data) return;

    const kind = data.preview_kind;
    if (kind === 'spreadsheet') {
      const sheets = data.sheets || [];
      let activeIdx = 0;
      const drawSheet = (idx) => {
        activeIdx = idx;
        for (const [i, b] of Array.from(tabsBar.children).entries()) {
          b.classList.toggle('active', i === activeIdx);
        }
        body.replaceChildren(renderSpreadsheetPreviewTable(sheets[activeIdx]));
      };
      if (sheets.length > 1) {
        tabsBar.classList.remove('hidden');
        sheets.forEach((sh, i) => {
          const tab = mkEl('button', 'seg-pill' + (i === 0 ? ' active' : ''), `${sh.name} (${(sh.rows || []).length} dòng)`);
          tab.type = 'button';
          tab.addEventListener('click', () => drawSheet(i));
          tabsBar.appendChild(tab);
        });
      }
      drawSheet(0);
      return;
    }

    if (kind === 'pdf') {
      if (data.text) {
        btnPdfMode.classList.remove('hidden');
        btnPdfMode.textContent = state.previewPdfShowText ? 'Xem bản PDF gốc' : 'Xem Chữ trích xuất';
      }
      if (state.previewPdfShowText && data.text) {
        const pre = mkEl('pre', 'preview-text-box');
        appendHighlightedText(pre, data.text, state.searchQuery);
        body.appendChild(pre);
      } else {
        const frame = mkEl('iframe', 'preview-pdf-frame');
        frame.src = data.raw_url;
        frame.title = data.filename || 'PDF Preview';
        body.appendChild(frame);
      }
      return;
    }

    if (kind === 'image') {
      const wrap = mkEl('div', 'preview-img-wrap');
      const img = document.createElement('img');
      img.src = data.raw_url;
      img.alt = data.filename || '';
      wrap.appendChild(img);
      body.appendChild(wrap);
      return;
    }

    if (kind === 'text' && data.text) {
      const pre = mkEl('pre', 'preview-text-box');
      appendHighlightedText(pre, data.text, state.searchQuery);
      body.appendChild(pre);
      return;
    }

    body.appendChild(
      mkEl(
        'div',
        'empty-state',
        'Định dạng tệp này không hỗ trợ xem trực tiếp trong khung đọc. Bấm "Tải file về máy" ở góc trên để lưu và mở bằng phần mềm chuyên dụng.'
      )
    );
  }

  async function openAttachmentPreview(attachmentId, filenameHint = '') {
    state.previewAttId = Number(attachmentId);
    state.previewPayload = null;
    state.previewPdfShowText = false;

    const dlg = document.getElementById('attachmentPreviewDialog');
    document.getElementById('attPreviewDialogTitle').textContent = filenameHint || 'Đang tải bản xem nhanh...';
    document.getElementById('attPreviewSubtitle').textContent = 'Đang trích xuất nội dung tệp đính kèm...';
    document.getElementById('attPreviewSheetTabs').classList.add('hidden');
    document.getElementById('btnTogglePdfTextMode').classList.add('hidden');
    document.getElementById('attPreviewBody').replaceChildren(
      mkEl('div', 'empty-state', 'Đang nạp nội dung xem nhanh...')
    );
    if (!dlg.open) dlg.showModal();

    try {
      const res = await api(`/api/attachments/${attachmentId}/preview`);
      state.previewPayload = res;
      document.getElementById('attPreviewDialogTitle').textContent = res.filename || filenameHint || 'Xem tệp đính kèm';
      const subParts = [];
      if (res.size_bytes) subParts.push(fmtBytes(res.size_bytes));
      if (res.customer_name) subParts.push(res.customer_name);
      if (res.email_subject) subParts.push(res.email_subject);
      document.getElementById('attPreviewSubtitle').textContent = subParts.join(' • ');
      renderCurrentAttachmentPreviewBody();
    } catch (err) {
      document.getElementById('attPreviewBody').replaceChildren(
        mkEl('div', 'empty-state', `Không thể xem nhanh tệp này: ${err.message}`)
      );
    }
  }

  document.getElementById('btnTogglePdfTextMode').addEventListener('click', () => {
    state.previewPdfShowText = !state.previewPdfShowText;
    renderCurrentAttachmentPreviewBody();
  });

  document.getElementById('btnDownloadFromPreview').addEventListener('click', () => {
    if (!state.previewAttId) return;
    document.getElementById('attachmentPreviewDialog').close();
    openDownloadModal({ mode: 'attachments', attachmentIds: [state.previewAttId] });
  });

  window.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
      e.preventDefault();
      document.getElementById('globalSearchInput').focus();
      return;
    }
    if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === 'n' || (e.shiftKey && e.key.toLowerCase() === 'm'))) {
      e.preventDefault();
      openComposeModal({ mode: 'new' });
      return;
    }
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    if (document.querySelector('dialog[open]')) return;
    const tag = (document.activeElement && document.activeElement.tagName) || '';
    if (['INPUT', 'TEXTAREA', 'SELECT'].includes(tag) || (document.activeElement && document.activeElement.isContentEditable)) {
      return;
    }
    const key = e.key;
    if (key === '/') {
      e.preventDefault();
      document.getElementById('globalSearchInput').focus();
    } else if ((key === 'ArrowDown' || key.toLowerCase() === 'j') && state.emails.length && !['tasks_board', 'appointments', 'attachments_gallery'].includes(state.view)) {
      e.preventDefault();
      const idx = state.emails.findIndex((m) => m.id === state.selectedEmailId);
      const nextIdx = idx < 0 ? 0 : Math.min(state.emails.length - 1, idx + 1);
      selectEmail(state.emails[nextIdx].id, state.detailTab);
    } else if ((key === 'ArrowUp' || key.toLowerCase() === 'k') && state.emails.length && !['tasks_board', 'appointments', 'attachments_gallery'].includes(state.view)) {
      e.preventDefault();
      const idx = state.emails.findIndex((m) => m.id === state.selectedEmailId);
      const prevIdx = idx <= 0 ? 0 : idx - 1;
      selectEmail(state.emails[prevIdx].id, state.detailTab);
    } else if (key.toLowerCase() === 's' && state.currentEmail) {
      e.preventDefault();
      toggleEmailStar(state.currentEmail.id, !Boolean(state.currentEmail.is_starred), false);
    } else if (key.toLowerCase() === 'e' && state.selectedEmailId) {
      e.preventDefault();
      document.getElementById('btnMarkEmailHandled').click();
    } else if (key.toLowerCase() === 'r' && state.currentEmail) {
      e.preventDefault();
      document.getElementById('btnComposeReply').click();
    }
  });

  document.getElementById('filterDateFrom').addEventListener('change', (e) => {
    state.dateFrom = e.target.value;
    updateAdvFilterIndicator();
    refreshCenterPane();
  });
  document.getElementById('filterDateTo').addEventListener('change', (e) => {
    state.dateTo = e.target.value;
    updateAdvFilterIndicator();
    refreshCenterPane();
  });
  document.getElementById('btnClearDates').addEventListener('click', async () => {
    const hadSearch = Boolean(state.searchQuery);
    state.dateFrom = '';
    state.dateTo = '';
    state.filterSender = '';
    state.filterRecipient = '';
    state.filterDirection = '';
    state.filterAttachment = '';
    state.searchQuery = '';
    state.searchScope = 'all';
    state.starredSubjectFilter = '';
    document.getElementById('filterDateFrom').value = '';
    document.getElementById('filterDateTo').value = '';
    document.getElementById('filterSenderInput').value = '';
    document.getElementById('filterRecipientInput').value = '';
    document.getElementById('filterDirectionSelect').value = '';
    document.getElementById('filterAttachmentSelect').value = '';
    document.getElementById('globalSearchInput').value = '';
    document.getElementById('filterSearchScopeSelect').value = 'all';
    syncSearchClearBtnUi();
    const subjInp = document.getElementById('starredSubjectFilterInput');
    if (subjInp) subjInp.value = '';
    updateAdvFilterIndicator();
    await refreshCenterPane();
    if (hadSearch && state.selectedEmailId && state.currentEmail) {
      selectEmail(state.selectedEmailId, state.detailTab);
    }
  });

  document.getElementById('starredGroupBySelect').addEventListener('change', (e) => {
    state.starredGroupBy = e.target.value || 'customer';
    loadAndRenderEmails();
  });

  document.getElementById('starredCustomerSelect').addEventListener('change', (e) => {
    const val = e.target.value;
    if (!val) {
      state.customerId = null;
      state.customerName = '';
      state.departmentFilter = '';
    } else {
      const cust = state.customers.find((c) => c.id === Number(val));
      state.customerId = Number(val);
      state.customerName = cust ? cust.display_name : '';
      state.departmentFilter = '';
    }
    refreshNavigationHighlight();
    refreshCenterPane();
  });

  document.getElementById('starredSubjectFilterInput').addEventListener('input', (e) => {
    state.starredSubjectFilter = e.target.value.trim();
    renderEmailList();
  });

  document.getElementById('btnToggleStarSingle').addEventListener('click', () => {
    if (!state.currentEmail) return;
    toggleEmailStar(state.currentEmail.id, !Boolean(state.currentEmail.is_starred), false);
  });

  document.getElementById('btnStarEntireThread').addEventListener('click', () => {
    if (!state.currentEmail) return;
    const threadArr = state.currentEmail.thread_emails || [];
    const allStarred = threadArr.length > 0 && threadArr.every((m) => Boolean(m.is_starred));
    toggleEmailStar(state.currentEmail.id, !allStarred, true);
  });

  async function runBatchStar(starred) {
    const ids = Array.from(state.checkedEmailIds);
    if (!ids.length) return;
    const res = await api('/api/emails/batch-star', {
      method: 'POST',
      json: { email_ids: ids, starred, apply_to_thread: false },
    });
    updateCounts(res.counts);
    await loadCustomers();
    await refreshCenterPane(true);
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab);
    showToast(
      starred
        ? `Đã gắn sao lưu ${res.updated_count} email vào mục Mail Quan Trọng!`
        : `Đã bỏ gắn sao ${res.updated_count} email.`
    );
  }

  document.getElementById('btnBatchMarkReplied').addEventListener('click', () => {
    markEmailsRepliedBatch(Array.from(state.checkedEmailIds));
  });

  document.getElementById('btnBatchClearSelection').addEventListener('click', () => {
    state.checkedEmailIds.clear();
    document.getElementById('chkSelectAll').checked = false;
    renderEmailList();
    updateBatchBar();
  });

  document.getElementById('btnMarkSelectedUnrepliedDone').addEventListener('click', () => {
    markEmailsRepliedBatch(Array.from(state.checkedEmailIds));
  });

  document.getElementById('btnMarkAllVisibleUnrepliedDone').addEventListener('click', () => {
    const allIds = state.emails.map((m) => m.id).filter(Boolean);
    if (!allIds.length) return;
    if (allIds.length > 1 && !confirm(`Đánh dấu toàn bộ ${allIds.length} mục đang hiển thị là Đã trả lời / Xử lý xong?`)) {
      return;
    }
    markEmailsRepliedBatch(allIds);
  });

  document.getElementById('btnBatchStarMails').addEventListener('click', () => runBatchStar(true));
  document.getElementById('btnBatchUnstarMails').addEventListener('click', () => runBatchStar(false));

  document.getElementById('attTypeSelect').addEventListener('change', loadAndRenderAttachmentsGallery);
  document.getElementById('chkHideNoise').addEventListener('change', loadAndRenderAttachmentsGallery);

  document.getElementById('chkSelectAll').addEventListener('change', (e) => {
    const checked = e.target.checked;
    if (state.view === 'attachments_gallery') {
      state.checkedGalleryAttIds.clear();
      if (checked) state.attachmentsGallery.forEach((a) => state.checkedGalleryAttIds.add(a.id));
      loadAndRenderAttachmentsGallery();
    } else {
      state.checkedEmailIds.clear();
      if (checked) state.emails.forEach((m) => state.checkedEmailIds.add(m.id));
      renderEmailList();
      updateBatchBar();
    }
  });

  // Manual Download / Export / Assign Organization Triggers
  function openAssignEmailsModal(emailIds) {
    const cleanIds = (emailIds || []).filter(Boolean);
    if (!cleanIds.length) {
      showToast('Vui lòng tích chọn ít nhất 1 email hoặc mở 1 email để gán Đơn vị.');
      return;
    }
    state.assignTargetEmailIds = cleanIds;
    const sel = document.getElementById('assignTargetCustSelect');
    sel.replaceChildren();
    for (const c of state.customers) {
      const opt = document.createElement('option');
      opt.value = String(c.id);
      const tag = c.entity_type === 'supplier' ? '[NCC] ' : (c.entity_type === 'internal' ? '[Nội bộ] ' : '[Khách] ');
      const rawName = String(c.display_name || '');
      const shortName = rawName.length > 40 ? rawName.slice(0, 39) + '…' : rawName;
      opt.textContent = `${tag}${shortName} (${c.email_count || 0} mail)`;
      sel.appendChild(opt);
    }
    if (state.customerId && state.customers.some((c) => c.id === state.customerId)) {
      sel.value = String(state.customerId);
    } else if (cleanIds.length === 1 && state.currentEmail && state.currentEmail.id === cleanIds[0] && state.currentEmail.customer_id) {
      sel.value = String(state.currentEmail.customer_id);
    }
    document.getElementById('assignNewCustNameInput').value = '';
    document.getElementById('assignDeptInput').value =
      (cleanIds.length === 1 && state.currentEmail && state.currentEmail.id === cleanIds[0])
        ? (state.currentEmail.department || '')
        : '';
    document.getElementById('assignScopeSelect').value = 'thread';

    const sampleMail = state.emails.find((m) => m.id === cleanIds[0]) || state.currentEmail;
    const sampleSubj = sampleMail ? ` — "${(sampleMail.subject || '').slice(0, 75)}"` : '';
    document.getElementById('assignEmailsSummaryBox').textContent =
      `Đang chọn ${cleanIds.length} mail / luồng mail${sampleSubj}`;
    document.getElementById('assignEmailsDialog').showModal();
  }

  document.getElementById('btnBatchAssignCustomer').addEventListener('click', () => {
    openAssignEmailsModal(Array.from(state.checkedEmailIds));
  });

  document.getElementById('btnAssignSingleThread').addEventListener('click', () => {
    if (state.currentEmail) openAssignEmailsModal([state.currentEmail.id]);
  });

  for (const chip of document.querySelectorAll('#assignDeptPresetChips [data-assign-dept]')) {
    chip.addEventListener('click', () => {
      document.getElementById('assignDeptInput').value = chip.dataset.assignDept || '';
    });
  }

  document.getElementById('btnConfirmAssignEmails').addEventListener('click', async () => {
    const newName = document.getElementById('assignNewCustNameInput').value.trim();
    const newType = document.getElementById('assignNewCustTypeSelect').value;
    const cid = Number(document.getElementById('assignTargetCustSelect').value || 0);
    const dept = document.getElementById('assignDeptInput').value.trim();
    const scope = document.getElementById('assignScopeSelect').value;
    if (!newName && !cid) {
      showToast('Vui lòng chọn một Đơn vị hoặc nhập tên Đơn vị mới.');
      return;
    }
    const res = await api('/api/emails/assign-customer', {
      method: 'POST',
      json: {
        email_ids: state.assignTargetEmailIds,
        customer_id: cid || null,
        new_customer_name: newName,
        new_customer_type: newType,
        department: dept,
        scope,
      },
    });
    document.getElementById('assignEmailsDialog').close();
    state.checkedEmailIds.clear();
    document.getElementById('chkSelectAll').checked = false;
    updateBatchBar();
    clearEmailDetailCache();
    updateCounts(res.counts);
    await loadCustomers();
    await loadContactsGroupsAndQuickSteps();
    await refreshCenterPane(true);
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab, true);
    showToast(`Đã gán thành công ${res.updated_emails || 1} email vào Đơn vị${dept ? ' (' + dept + ')' : ''}!`);
  });

  document.getElementById('btnRenameCustQuick').addEventListener('click', async () => {
    if (!state.customerId) return;
    await populateCustomerDialog(state.customerId);
    document.getElementById('customerDialog').showModal();
    const inp = document.getElementById('editSelectedCustNameInput');
    inp.focus();
    inp.select();
  });

  document.getElementById('btnBatchDownloadFiles').addEventListener('click', () => {
    openDownloadModal({ mode: 'attachments', emailIds: Array.from(state.checkedEmailIds) });
  });
  document.getElementById('btnBatchExportMails').addEventListener('click', () => {
    openDownloadModal({ mode: 'export_mails', emailIds: Array.from(state.checkedEmailIds) });
  });
  document.getElementById('btnBatchAnalyzeAi').addEventListener('click', async () => {
    const ids = Array.from(state.checkedEmailIds);
    if (!ids.length) return;
    showToast(`Đang phân tích sâu cho ${ids.length} email đã chọn...`);
    const res = await api('/api/emails/analyze', { method: 'POST', json: { email_ids: ids } });
    showToast(`Đã phân tích xong ${res.analyzed_count} email.`);
    await refreshAll();
  });

  document.getElementById('btnDownloadSelectedGalleryAtts').addEventListener('click', () => {
    const ids = Array.from(state.checkedGalleryAttIds);
    if (!ids.length) {
      showToast('Vui lòng tích chọn ít nhất 1 file đính kèm cần tải.');
      return;
    }
    openDownloadModal({ mode: 'attachments', attachmentIds: ids });
  });

  // Detail Pane Tabs & Quick Customer Context Actions
  for (const tabBtn of document.querySelectorAll('#detailTabsBar [data-detail-tab]')) {
    tabBtn.addEventListener('click', () => setDetailTab(tabBtn.dataset.detailTab));
  }

  document.getElementById('btnToggleGroupThreads').addEventListener('click', () => {
    state.groupThreads = !state.groupThreads;
    document.getElementById('btnToggleGroupThreads').classList.toggle('active', state.groupThreads);
    refreshCenterPane();
  });

  document.getElementById('btnMarkEmailHandled').addEventListener('click', async () => {
    if (!state.selectedEmailId) return;
    const res = await api(`/api/emails/${state.selectedEmailId}/mark-handled`, { method: 'POST' });
    clearEmailDetailCache();
    updateCounts(res.counts);
    showToast('Đã đánh dấu xử lý xong! Email và nhắc việc này sẽ không hiện nhắc lại nữa.');
    await loadCustomers();
    await refreshCenterPane(true);
    await selectEmail(state.selectedEmailId, state.detailTab, true);
  });

  document.getElementById('btnOpenThreadTab').addEventListener('click', () => {
    setThreadStepPopoverOpen(false);
    setDetailTab('thread');
  });

  document.getElementById('threadPositionLabel').addEventListener('click', () => {
    setDetailMoreActionsOpen(false);
    setThreadStepPopoverOpen(!state.threadStepPopoverOpen);
  });

  document.getElementById('btnToggleDetailMoreActions').addEventListener('click', () => {
    setThreadStepPopoverOpen(false);
    setDetailMoreActionsOpen(!state.detailMoreOpen);
  });

  document.getElementById('detailMoreActionsPopover').addEventListener('click', (ev) => {
    if (ev.target.closest('button')) {
      setDetailMoreActionsOpen(false);
    }
  });

  document.getElementById('btnToggleAiSummary').addEventListener('click', () => {
    setAiSummaryOpen(!state.aiSummaryOpen);
  });

  document.getElementById('btnToggleCompactReader').addEventListener('click', () => {
    setReaderFocusMode(!state.readerFocusMode);
  });

  document.getElementById('detailSubject').addEventListener('click', () => {
    document.getElementById('detailSubject').classList.toggle('is-expanded');
  });

  document.getElementById('btnPrevThreadMail').addEventListener('click', () => {
    const list = state.currentThreadEmails || [];
    const idx = list.findIndex((m) => m.id === state.selectedEmailId);
    if (idx > 0) selectEmail(list[idx - 1].id, 'mail');
  });

  document.getElementById('btnNextThreadMail').addEventListener('click', () => {
    const list = state.currentThreadEmails || [];
    const idx = list.findIndex((m) => m.id === state.selectedEmailId);
    if (idx >= 0 && idx < list.length - 1) selectEmail(list[idx + 1].id, 'mail');
  });

  document.getElementById('btnReverseThreadOrder').addEventListener('click', () => {
    state.threadOrderAsc = !state.threadOrderAsc;
    if (state.currentEmail) renderThreadTimelineAndTab(state.currentEmail);
  });

  document.getElementById('btnJumpToWorkTab').addEventListener('click', () => {
    setDetailTab('work');
    document.getElementById('replyDraftInput').focus();
  });

  document.getElementById('btnQuickViewFiles').addEventListener('click', () => setDetailTab('files'));

  document.getElementById('btnQuickDownloadDocs').addEventListener('click', () => {
    const ids = Array.from(state.checkedDetailAttIds);
    if (ids.length) {
      openDownloadModal({ mode: 'attachments', attachmentIds: ids });
    } else if (state.currentDetailAttachments.length) {
      openDownloadModal({ mode: 'attachments', attachmentIds: state.currentDetailAttachments.map((a) => a.id) });
    }
  });

  for (const pill of document.querySelectorAll('#taskFilterBar [data-task-status]')) {
    pill.addEventListener('click', () => {
      state.taskStatusFilter = pill.dataset.taskStatus;
      for (const p of document.querySelectorAll('#taskFilterBar [data-task-status]')) {
        p.classList.toggle('active', p === pill);
      }
      loadAndRenderTasksBoard();
    });
  }

  document.getElementById('ctxEntityTypeSelect').addEventListener('change', async (e) => {
    if (!state.customerId) return;
    const cust = state.customers.find((x) => x.id === state.customerId);
    if (!cust) return;
    const nextType = e.target.value;
    const res = await api(`/api/customers/${state.customerId}`, {
      method: 'PUT',
      json: { entity_type: nextType, reapply: true },
    });
    clearEmailDetailCache();
    updateCounts(res.counts);
    await loadCustomers();
    await refreshCenterPane(true);
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab, true);
    showToast(`Đã đổi phân loại "${cust.display_name}" sang ${entityTypeLabel(nextType)}.`);
  });

  document.getElementById('btnOpenDeptRuleForCust').addEventListener('click', async () => {
    await populateCustomerDialog(state.customerId);
    document.getElementById('customerDialog').showModal();
    document.getElementById('ruleDeptInput').focus();
  });

  document.getElementById('btnToggleCustVip').addEventListener('click', async () => {
    if (!state.customerId) return;
    const cust = state.customers.find((x) => x.id === state.customerId);
    if (!cust) return;
    const res = await api(`/api/customers/${state.customerId}`, {
      method: 'PUT',
      json: { is_vip: !cust.is_vip },
    });
    updateCounts(res.counts);
    await loadCustomers();
    showToast(!cust.is_vip ? `Đã gắn VIP cho ${cust.display_name}.` : `Đã bỏ gắn VIP cho ${cust.display_name}.`);
  });

  document.getElementById('btnMarkCustReplied').addEventListener('click', async () => {
    if (!state.customerId) return;
    const res = await api(`/api/customers/${state.customerId}/mark-all-replied`, { method: 'POST' });
    clearEmailDetailCache();
    updateCounts(res.counts);
    await loadCustomers();
    await refreshCenterPane();
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab, true);
    showToast(`Đã xóa cảnh báo Chưa trả lời cho ${res.updated_count} email.`);
  });

  document.getElementById('btnToggleCustMuteSla').addEventListener('click', async () => {
    if (!state.customerId) return;
    const cust = state.customers.find((x) => x.id === state.customerId);
    if (!cust) return;
    const nextIgnore = !cust.ignore_sla;
    const res = await api(`/api/customers/${state.customerId}`, {
      method: 'PUT',
      json: { ignore_sla: nextIgnore },
    });
    clearEmailDetailCache();
    updateCounts(res.counts);
    await loadCustomers();
    await refreshCenterPane();
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab, true);
    showToast(nextIgnore
      ? `Đã tắt nhắc Chưa trả lời tự động cho ${cust.display_name}.`
      : `Đã bật lại theo dõi hạn trả lời cho ${cust.display_name}.`);
  });

  document.getElementById('btnMoveCustInternal').addEventListener('click', async () => {
    if (!state.customerId) return;
    const cust = state.customers.find((x) => x.id === state.customerId);
    if (!cust) return;
    const domLabel = cust.primary_domain ? ` (@${cust.primary_domain})` : '';
    if (!confirm(`Chuyển "${cust.display_name}${domLabel}" vào danh sách Nội bộ công ty?\nCác mail thuộc tên miền này sẽ không còn tính là khách ngoài chưa trả lời.`)) {
      return;
    }
    const res = await api(`/api/customers/${state.customerId}/move-to-internal`, { method: 'POST' });
    state.customerId = null;
    state.customerName = '';
    state.view = 'internal';
    updateCounts(res.counts);
    refreshNavigationHighlight();
    await refreshAll();
    showToast(`Đã chuyển vào Nội bộ công ty${(res.added_domains || []).length ? ' (' + res.added_domains.join(', ') + ')' : ''}.`);
  });

  document.getElementById('btnSelectDocsOnlyAtts').addEventListener('click', () => {
    const hasDocs = state.currentDetailAttachments.some(isDocAttachment);
    if (!hasDocs) {
      showToast('Email này chỉ có hình ảnh, không có file tài liệu văn phòng.');
      return;
    }
    syncDetailAttachmentCheckboxes((_id, isDoc) => isDoc);
  });

  document.getElementById('btnSelectAllDetailAtts').addEventListener('click', () => {
    syncDetailAttachmentCheckboxes(() => true);
  });

  document.getElementById('btnClearDetailAtts').addEventListener('click', () => {
    syncDetailAttachmentCheckboxes(() => false);
  });

  document.getElementById('btnDownloadDetailAtts').addEventListener('click', () => {
    const ids = Array.from(state.checkedDetailAttIds);
    if (!ids.length) {
      showToast('Vui lòng tích chọn file cần tải.');
      return;
    }
    openDownloadModal({ mode: 'attachments', attachmentIds: ids });
  });

  document.getElementById('btnExportSingleMail').addEventListener('click', () => {
    if (state.selectedEmailId) {
      openDownloadModal({ mode: 'export_mails', emailIds: [state.selectedEmailId] });
    }
  });

  document.getElementById('btnReanalyzeSingle').addEventListener('click', async () => {
    if (!state.selectedEmailId) return;
    showToast('Đang phân tích lại email & file đính kèm...');
    await api('/api/emails/analyze', { method: 'POST', json: { email_ids: [state.selectedEmailId] } });
    clearEmailDetailCache(state.selectedEmailId);
    await selectEmail(state.selectedEmailId, state.detailTab, true);
    await loadCustomers();
    showToast('Đã cập nhật phân tích công việc.');
  });

  document.getElementById('btnComposeReply').addEventListener('click', () => {
    if (!state.currentEmail) return;
    openComposeModal({
      mode: 'reply',
      email: state.currentEmail,
      initialDraft: document.getElementById('replyDraftInput').value.trim(),
    });
  });

  document.getElementById('btnComposeReplyAll').addEventListener('click', () => {
    if (!state.currentEmail) return;
    openComposeModal({
      mode: 'reply_all',
      email: state.currentEmail,
      initialDraft: document.getElementById('replyDraftInput').value.trim(),
    });
  });

  document.getElementById('btnComposeForward').addEventListener('click', () => {
    if (!state.currentEmail) return;
    openComposeModal({
      mode: 'forward',
      email: state.currentEmail,
    });
  });

  document.getElementById('btnQuickClassifySender').addEventListener('click', async () => {
    const em = state.currentEmail;
    await populateCustomerDialog(em ? em.customer_id : state.customerId);
    if (em) {
      const senderEm = String(em.sender_email || '').trim().toLowerCase();
      document.getElementById('ruleTypeSelect').value = 'email';
      document.getElementById('ruleValueInput').value = senderEm;
      document.getElementById('ruleDeptInput').value = em.department || '';
      if (!em.customer_id && senderEm.includes('@')) {
        const dom = senderEm.split('@')[1] || '';
        const mineDoms = new Set((state.settings.internal_domains || []).map((d) => String(d).trim().toLowerCase().replace(/^@/, '')));
        if (mineDoms.has(dom)) {
          document.getElementById('newCustTypeSelect').value = 'internal';
          document.getElementById('newCustNameInput').value = dom.split('.')[0].toUpperCase();
        } else {
          document.getElementById('newCustTypeSelect').value = 'customer';
          document.getElementById('newCustNameInput').value = dom.split('.')[0].toUpperCase();
          document.getElementById('newCustDomainInput').value = dom;
        }
      }
    }
    document.getElementById('customerDialog').showModal();
    document.getElementById('ruleDeptInput').focus();
  });

  document.getElementById('btnOpenFullComposeWithDraft').addEventListener('click', () => {
    if (!state.currentEmail) return;
    openComposeModal({
      mode: 'reply_all',
      email: state.currentEmail,
      initialDraft: document.getElementById('replyDraftInput').value,
    });
  });

  document.getElementById('btnSendInlineReplyNow').addEventListener('click', async () => {
    if (!state.currentEmail) return;
    const draft = document.getElementById('replyDraftInput').value.trim();
    if (!draft) {
      showToast('Vui lòng nhập hoặc chọn mẫu nội dung trả lời trước khi gửi.');
      document.getElementById('replyDraftInput').focus();
      return;
    }
    const { toList, ccList, subject } = buildReplyTargets(state.currentEmail, 'reply_all');
    if (!toList.length) {
      openComposeModal({ mode: 'reply_all', email: state.currentEmail, initialDraft: draft });
      return;
    }
    const btn = document.getElementById('btnSendInlineReplyNow');
    btn.disabled = true;
    const oldText = btn.textContent;
    btn.textContent = 'Đang gửi...';
    try {
      const res = await api('/api/mail/send', {
        method: 'POST',
        json: {
          to: toList.join('; '),
          cc: ccList.join('; '),
          subject,
          body_text: draft,
          reply_to_email_id: state.currentEmail.id,
        },
      });
      updateCounts(res.counts);
      showToast(`Đã gửi phản hồi thành công tới ${(res.to || toList).length} người nhận!`);
      await loadCustomers();
      await refreshCenterPane(true);
      await selectEmail(state.currentEmail.id, state.detailTab);
    } catch (err) {
      showToast(`Lỗi gửi mail: ${err.message}`);
    } finally {
      btn.disabled = false;
      btn.textContent = oldText;
    }
  });

  document.getElementById('btnOpenOriginalOutlook').addEventListener('click', async () => {
    if (!state.selectedEmailId) return;
    try {
      await api(`/api/emails/${state.selectedEmailId}/open-outlook`, { method: 'POST', json: { action: 'view' } });
    } catch (err) {
      showToast(err.message);
    }
  });

  document.getElementById('btnOpenReplyOutlook').addEventListener('click', async () => {
    if (!state.selectedEmailId) return;
    const draft = document.getElementById('replyDraftInput').value;
    try {
      await api(`/api/emails/${state.selectedEmailId}/open-outlook`, {
        method: 'POST',
        json: { action: 'reply', draft_body: draft },
      });
      showToast('Đã mở cửa sổ Reply trên Outlook kèm nội dung nháp.');
    } catch (err) {
      showToast(err.message);
    }
  });

  document.getElementById('btnOpenReplyAllOutlook').addEventListener('click', async () => {
    if (!state.selectedEmailId) return;
    const draft = document.getElementById('replyDraftInput').value;
    try {
      await api(`/api/emails/${state.selectedEmailId}/open-outlook`, {
        method: 'POST',
        json: { action: 'reply_all', draft_body: draft },
      });
      showToast('Đã mở cửa sổ Reply All trên Outlook.');
    } catch (err) {
      showToast(err.message);
    }
  });

  document.getElementById('btnCopyDraft').addEventListener('click', async () => {
    const draft = document.getElementById('replyDraftInput').value;
    await navigator.clipboard.writeText(draft);
    showToast('Đã sao chép bản nháp vào Clipboard.');
  });

  document.getElementById('templateSelect').addEventListener('change', (e) => {
    const tpl = state.templates.find((t) => String(t.id) === e.target.value);
    if (tpl) {
      document.getElementById('replyDraftInput').value = tpl.body_template;
      e.target.value = '';
    }
  });

  // Quick reminders on current email
  for (const btn of document.querySelectorAll('[data-quick-remind]')) {
    btn.addEventListener('click', async () => {
      if (!state.currentEmail) return;
      const mins = Number(btn.dataset.quickRemind);
      const due = new Date(Date.now() + mins * 60000).toISOString();
      await api('/api/tasks', {
        method: 'POST',
        json: {
          title: `Xử lý mail: ${state.currentEmail.subject || ''}`.slice(0, 140),
          task_type: 'todo',
          priority: 'high',
          due_at: due,
          remind_at: due,
          email_id: state.currentEmail.id,
          customer_id: state.currentEmail.customer_id,
        },
      });
      showToast(`Đã đặt chuông nhắc hẹn sau ${mins} phút.`);
      selectEmail(state.currentEmail.id, 'work');
      if (['tasks_board', 'appointments'].includes(state.view)) loadAndRenderTasksBoard();
    });
  }

  function openNewTaskModal(linkedEmail = null) {
    const defDt = new Date(Date.now() + 60 * 60000);
    const localStr = new Date(defDt.getTime() - defDt.getTimezoneOffset() * 60000).toISOString().slice(0, 16);
    document.getElementById('taskTitleInput').value = linkedEmail ? `Xử lý: ${linkedEmail.subject || ''}` : '';
    document.getElementById('taskDueInput').value = localStr;
    document.getElementById('taskRemindInput').value = localStr;
    document.getElementById('taskDescInput').value = linkedEmail ? `Khách hàng: ${linkedEmail.customer_name || ''}` : '';
    document.getElementById('taskDialog').dataset.emailId = linkedEmail ? String(linkedEmail.id) : '';
    document.getElementById('taskDialog').dataset.customerId = linkedEmail && linkedEmail.customer_id ? String(linkedEmail.customer_id) : '';
    document.getElementById('taskDialog').showModal();
  }

  document.getElementById('btnNewTask').addEventListener('click', () => openNewTaskModal(null));
  document.getElementById('btnAddCustomEmailTask').addEventListener('click', () => openNewTaskModal(state.currentEmail));

  document.getElementById('btnSaveTask').addEventListener('click', async () => {
    const dlg = document.getElementById('taskDialog');
    const title = document.getElementById('taskTitleInput').value.trim();
    if (!title) {
      showToast('Vui lòng nhập nội dung công việc.');
      return;
    }
    const dueVal = document.getElementById('taskDueInput').value;
    const remVal = document.getElementById('taskRemindInput').value;
    await api('/api/tasks', {
      method: 'POST',
      json: {
        title,
        task_type: document.getElementById('taskTypeSelect').value,
        priority: document.getElementById('taskPrioritySelect').value,
        due_at: dueVal ? new Date(dueVal).toISOString() : '',
        remind_at: remVal ? new Date(remVal).toISOString() : '',
        description: document.getElementById('taskDescInput').value.trim(),
        email_id: dlg.dataset.emailId ? Number(dlg.dataset.emailId) : null,
        customer_id: dlg.dataset.customerId ? Number(dlg.dataset.customerId) : state.customerId,
      },
    });
    dlg.close();
    showToast('Đã tạo nhắc hẹn mới.');
    if (state.selectedEmailId) selectEmail(state.selectedEmailId, state.detailTab);
    refreshCenterPane();
  });

  // Topbar Sync & Import
  document.getElementById('btnSyncNow').addEventListener('click', async () => {
    document.getElementById('connectionStatusText').textContent = 'Đang quét mail...';
    await api('/api/sync/run', { method: 'POST', json: { async_run: true } });
    showToast('Đang đồng bộ hộp thư và kiểm tra việc cần nhắc...');
  });

  function stopLocalImportPolling() {
    if (state.importPollTimer) {
      clearInterval(state.importPollTimer);
      state.importPollTimer = null;
    }
  }

  function applyLocalImportProgressToUi(st) {
    if (!st) return;
    const wrap = document.getElementById('localFolderProgressWrap');
    const lbl = document.getElementById('localFolderSyncProgressLabel');
    const pctEl = document.getElementById('localFolderSyncProgressPct');
    const bar = document.getElementById('localFolderSyncProgress');
    const outEl = document.getElementById('localFolderSyncResult');
    const btnSync = document.getElementById('btnSyncLocalArchiveFolder');

    const isRunning = Boolean(st.is_importing);
    if (btnSync) btnSync.disabled = isRunning;

    if (st.phase === 'idle' && !isRunning) {
      if (wrap) wrap.classList.add('hidden');
      return;
    }
    if (wrap) wrap.classList.toggle('hidden', !isRunning && st.phase !== 'done');
    const pct = Math.max(0, Math.min(100, Number(st.progress_pct || 0)));
    if (bar) bar.value = pct;
    if (pctEl) pctEl.textContent = `${pct}%`;
    if (lbl) {
      lbl.textContent = isRunning
        ? `Đang quét & nạp ${st.scanned_files || 0} / ${st.total_files || 0} file (.MSG / .EML)...`
        : 'Đã đồng bộ xong 100%';
    }
    if (outEl && st.message) {
      outEl.textContent = st.message;
    }
  }

  document.getElementById('btnLocalArchive').addEventListener('click', async () => {
    document.getElementById('localFolderSyncResult').textContent = '';
    document.getElementById('pstAttachResult').textContent = '';
    document.getElementById('localFolderProgressWrap').classList.add('hidden');
    document.getElementById('localArchiveDialog').showModal();

    try {
      const info = await api('/api/import/status');
      const suggested = info.suggested_backup_dirs || [];
      const watched = new Set((info.watched_backup_dirs || []).map((x) => String(x).toLowerCase()));
      const row = document.getElementById('localSuggestedDirsRow');
      const inp = document.getElementById('localArchiveFolderInput');
      if (suggested.length && !inp.value.trim()) {
        inp.value = suggested[0];
      }
      if (row) {
        row.replaceChildren();
        if (suggested.length) {
          row.classList.remove('hidden');
          row.appendChild(mkEl('span', 'helper-text', 'Kho mail phát hiện trên máy:'));
          for (const dirPath of suggested) {
            const isWatched = watched.has(String(dirPath).toLowerCase());
            const chip = mkEl(
              'button',
              'chip chip-teal clickable',
              isWatched ? `✓ ${dirPath} (Đang tự đồng bộ)` : dirPath
            );
            chip.type = 'button';
            chip.title = 'Bấm để chọn thư mục này';
            chip.addEventListener('click', () => {
              inp.value = dirPath;
            });
            row.appendChild(chip);
          }
        } else {
          row.classList.add('hidden');
        }
      }
      if (info.status && info.status.is_importing) {
        applyLocalImportProgressToUi(info.status);
      }
    } catch (_err) {
      // Ignore optional status prefill errors
    }
  });

  document.getElementById('btnPickIndividualMailFiles').addEventListener('click', () => {
    document.getElementById('fileImportInput').click();
  });

  document.getElementById('btnBrowseLocalArchiveFolder').addEventListener('click', async () => {
    const res = await api('/api/desktop/pick-folder', { method: 'POST' });
    if (res.ok && res.folder) {
      document.getElementById('localArchiveFolderInput').value = res.folder;
    }
  });

  document.getElementById('btnSyncLocalArchiveFolder').addEventListener('click', async () => {
    const folder = document.getElementById('localArchiveFolderInput').value.trim();
    const outEl = document.getElementById('localFolderSyncResult');
    if (!folder) {
      outEl.textContent = 'Vui lòng chọn hoặc dán đường dẫn thư mục chứa mail cũ (.MSG / .EML).';
      return;
    }
    const btnSync = document.getElementById('btnSyncLocalArchiveFolder');
    btnSync.disabled = true;
    document.getElementById('localFolderProgressWrap').classList.remove('hidden');
    document.getElementById('localFolderSyncProgress').value = 2;
    document.getElementById('localFolderSyncProgressPct').textContent = '2%';
    document.getElementById('localFolderSyncProgressLabel').textContent = 'Đang quét cây thư mục...';
    outEl.textContent = 'Đang khởi động đồng bộ đa luồng toàn bộ thư mục và các thư mục con...';

    try {
      await api('/api/import/local-folder', {
        method: 'POST',
        json: { folder_path: folder, async_run: true },
      });
      stopLocalImportPolling();
      state.importPollTimer = setInterval(async () => {
        try {
          const stRes = await api('/api/import/status');
          const st = stRes.status || {};
          applyLocalImportProgressToUi(st);
          if (!st.is_importing && (st.phase === 'done' || st.phase === 'error')) {
            stopLocalImportPolling();
            btnSync.disabled = false;
            if (st.phase === 'done') {
              await refreshAll();
              showToast(st.message || 'Đã đồng bộ xong thư mục mail!');
            }
          }
        } catch (_e) {
          stopLocalImportPolling();
          btnSync.disabled = false;
        }
      }, 450);
    } catch (err) {
      stopLocalImportPolling();
      btnSync.disabled = false;
      outEl.textContent = `Lỗi: ${err.message}`;
    }
  });

  document.getElementById('btnBrowsePstFile').addEventListener('click', async () => {
    const res = await api('/api/desktop/pick-pst', { method: 'POST' });
    if (res.ok && res.pst_path) {
      document.getElementById('localPstPathInput').value = res.pst_path;
    }
  });

  document.getElementById('btnAttachAndOpenPst').addEventListener('click', async () => {
    const pstPath = document.getElementById('localPstPathInput').value.trim();
    const outEl = document.getElementById('pstAttachResult');
    if (!pstPath) {
      document.getElementById('localArchiveDialog').close();
      setOnboardingConnector('classic_com');
      document.getElementById('onboardingDialog').showModal();
      document.getElementById('btnProbeAndLoadFolders').click();
      return;
    }
    outEl.textContent = 'Đang gắn kho .PST vào Outlook và tải danh sách thư mục...';
    try {
      await api('/api/connectors/attach-pst', { method: 'POST', json: { pst_path: pstPath } });
      document.getElementById('localArchiveDialog').close();
      setOnboardingConnector('classic_com');
      document.getElementById('onboardingDialog').showModal();
      document.getElementById('btnProbeAndLoadFolders').click();
      showToast('Đã gắn file .PST thành công! Hãy tích chọn kho vừa gắn để đồng bộ.');
    } catch (err) {
      outEl.textContent = `Lỗi gắn .PST: ${err.message}`;
    }
  });

  document.getElementById('btnCreateDesktopShortcut').addEventListener('click', async () => {
    try {
      const res = await api('/api/desktop/create-shortcut', { method: 'POST' });
      showToast(`Đã tạo biểu tượng ngoài màn hình Desktop: ${res.shortcut_path}`);
    } catch (err) {
      showToast(`Lỗi tạo shortcut: ${err.message}`);
    }
  });

  document.getElementById('fileImportInput').addEventListener('change', async (e) => {
    const files = e.target.files;
    if (!files || !files.length) return;
    const fd = new FormData();
    for (const f of files) fd.append('files', f);
    showToast(`Đang nhập và phân tích ${files.length} file mail...`);
    const res = await api('/api/import/files', { method: 'POST', body: fd });
    e.target.value = '';
    showToast(`Đã nhập thành công ${res.imported_count} email.`);
    await refreshAll();
  });

  // Organization (Customer / Supplier / Internal) & Department Rules Dialog
  async function populateCustomerDialog(preferredCustomerId = null) {
    await loadCustomers();
    const selects = ['custTargetSelect', 'mergeSourceSelect', 'mergeTargetSelect'];
    for (const sid of selects) {
      const sel = document.getElementById(sid);
      sel.replaceChildren();
      for (const c of state.customers) {
        const opt = document.createElement('option');
        opt.value = String(c.id);
        const tag = c.entity_type === 'supplier' ? '[NCC] ' : (c.entity_type === 'internal' ? '[Nội bộ] ' : '[Khách] ');
        const rawName = String(c.display_name || '');
        const shortName = rawName.length > 42 ? rawName.slice(0, 41) + '…' : rawName;
        opt.textContent = `${tag}${shortName} (${c.email_count || 0} mail)`;
        opt.title = `${tag}${rawName} (${c.email_count || 0} mail)`;
        sel.appendChild(opt);
      }
    }
    const targetId = preferredCustomerId || state.customerId;
    if (targetId && state.customers.some((c) => c.id === Number(targetId))) {
      document.getElementById('custTargetSelect').value = String(targetId);
    }
    if (state.customers.length) {
      await loadSelectedCustomerRules();
    } else {
      document.getElementById('custRulesList').replaceChildren(
        mkEl('span', 'helper-text', 'Chưa có đơn vị nào. Hãy tạo đơn vị đầu tiên ở ô bên phải.')
      );
    }
  }

  async function loadSelectedCustomerRules() {
    const cid = document.getElementById('custTargetSelect').value;
    const box = document.getElementById('custRulesList');
    box.replaceChildren();
    if (!cid) return;
    const data = await api(`/api/customers/${cid}`);
    const cust = data.customer || {};
    state.selectedCustDetail = cust;
    document.getElementById('editSelectedCustType').value = cust.entity_type || 'customer';
    document.getElementById('editSelectedCustNameInput').value = cust.display_name || '';
    renderRuleCandidatePills();

    const rules = cust.rules || [];
    if (!rules.length) {
      box.appendChild(
        mkEl('span', 'helper-text', 'Chưa gắn quy tắc email / tên miền / bộ phận riêng cho đơn vị này.')
      );
      return;
    }

    for (const r of rules) {
      const chip = mkEl('span', r.department ? 'chip chip-dept clickable' : 'chip clickable');
      const deptPart = r.department ? ` → [${r.department}]` : '';
      chip.textContent = `${r.match_type}: ${r.match_value}${deptPart} ×`;
      chip.title = 'Bấm để xóa quy tắc này';
      chip.addEventListener('click', async () => {
        await api(`/api/customer-rules/${r.id}`, { method: 'DELETE' });
        await loadCustomers();
        await loadSelectedCustomerRules();
        await refreshCenterPane(true);
        if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab);
        showToast('Đã xóa quy tắc và cập nhật phân loại.');
      });
      box.appendChild(chip);
    }
  }

  function getPickedRuleTokensSet() {
    return new Set(parseEmailTokens(document.getElementById('ruleValueInput').value).map((x) => x.toLowerCase()));
  }

  function toggleRuleValueToken(token) {
    const clean = String(token || '').trim().toLowerCase();
    if (!clean) return;
    const mtype = document.getElementById('ruleTypeSelect').value;
    if (mtype === 'subject_keyword') {
      document.getElementById('ruleValueInput').value = clean;
      return;
    }
    const cur = parseEmailTokens(document.getElementById('ruleValueInput').value);
    const idx = cur.findIndex((x) => x.toLowerCase() === clean);
    if (idx >= 0) cur.splice(idx, 1);
    else cur.push(clean);
    document.getElementById('ruleValueInput').value = cur.join('; ');
    renderRuleCandidatePills();
  }

  function getAllCandidateEmailsForRulePicker() {
    const cust = state.selectedCustDetail || {};
    const orgCands = cust.candidate_emails || [];
    const excludedSet = new Set(((cust.excluded_candidates || {}).email || []).map((x) => String(x).toLowerCase()));
    if (!state.ruleSuggestAllScope) {
      return orgCands.filter((x) => !excludedSet.has(String(x.email || '').toLowerCase()));
    }

    const merged = orgCands.filter((x) => !excludedSet.has(String(x.email || '').toLowerCase()));
    const seen = new Set(merged.map((x) => x.email.toLowerCase()));
    for (const ct of state.contacts) {
      const em = String(ct.email || '').toLowerCase();
      if (em && !seen.has(em) && !excludedSet.has(em)) {
        seen.add(em);
        merged.push({
          email: em,
          name: ct.name || '',
          domain: em.split('@')[1] || '',
          count: ct.interaction_count || 1,
          department: ct.department || '',
          matches_domain: true,
        });
      }
    }
    return merged;
  }

  async function excludeCandidatesFromCurrentOrg(itemType, values) {
    const cid = Number(document.getElementById('custTargetSelect').value || 0);
    const cleanVals = (values || []).map((v) => String(v || '').trim()).filter(Boolean);
    if (!cid || !cleanVals.length) {
      showToast('Hãy tích chọn ít nhất 1 email / mục cần gỡ khỏi đơn vị này (hoặc bấm nút × trên thẻ mail đó).');
      return;
    }
    const custName = (state.selectedCustDetail && state.selectedCustDetail.display_name) || 'đơn vị này';
    const res = await api(`/api/customers/${cid}/exclude-candidates`, {
      method: 'POST',
      json: { item_type: itemType, values: cleanVals },
    });

    // Also remove those tokens from #ruleValueInput if they were currently picked
    const dropSet = new Set(cleanVals.map((v) => v.toLowerCase().replace(/^@/, '')));
    const remainingTokens = parseEmailTokens(document.getElementById('ruleValueInput').value).filter(
      (tok) => !dropSet.has(tok.toLowerCase().replace(/^@/, ''))
    );
    document.getElementById('ruleValueInput').value = remainingTokens.join('; ');

    updateCounts(res.counts);
    await loadCustomers();
    await loadContactsGroupsAndQuickSteps();
    await loadSelectedCustomerRules();
    await refreshCenterPane(true);
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab);
    showToast(
      cleanVals.length === 1
        ? `Đã gỡ "${cleanVals[0]}" khỏi ${custName} và cập nhật lại luồng mail!`
        : `Đã gỡ ${cleanVals.length} mục không thuộc ${custName}!`
    );
  }

  function buildRemovableSuggestChip({
    label,
    title,
    extraClass = '',
    isPicked = false,
    onSelect,
    onRemove,
    removeTitle = 'Xóa / Gỡ mục này khỏi đơn vị đang chọn',
  }) {
    const wrap = mkEl('span', `suggest-chip-wrap${extraClass ? ' ' + extraClass : ''}${isPicked ? ' is-picked' : ''}`);
    const mainBtn = mkEl('button', 'suggest-chip-main', label);
    mainBtn.type = 'button';
    mainBtn.title = title || label;
    mainBtn.addEventListener('click', onSelect);

    const delBtn = mkEl('button', 'suggest-chip-del', '×');
    delBtn.type = 'button';
    delBtn.title = removeTitle;
    delBtn.setAttribute('aria-label', removeTitle);
    delBtn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      onRemove();
    });

    wrap.append(mainBtn, delBtn);
    return wrap;
  }

  function getAllCandidateDomainsForRulePicker() {
    const cust = state.selectedCustDetail || {};
    const orgDoms = cust.candidate_domains || [];
    const seen = new Set(orgDoms.map((d) => d.domain));
    const out = [...orgDoms];
    const counts = {};
    for (const ct of state.contacts) {
      const em = String(ct.email || '').toLowerCase();
      if (em.includes('@')) {
        const d = em.split('@')[1];
        counts[d] = (counts[d] || 0) + 1;
      }
    }
    for (const [d, cnt] of Object.entries(counts).sort((a, b) => b[1] - a[1])) {
      if (!seen.has(d)) {
        seen.add(d);
        out.push({ domain: d, count: cnt, is_org_domain: false });
      }
    }
    return out;
  }

  function renderRuleCandidatePills() {
    const wrap = document.getElementById('custSuggestedEmailsWrap');
    const listBox = document.getElementById('custSuggestedEmailsList');
    const titleEl = document.getElementById('custSuggestedEmailsTitle');
    const btnScope = document.getElementById('btnToggleSuggestScope');
    const btnUnassigned = document.getElementById('btnSelectUnassignedOrgEmails');
    const btnClearPicked = document.getElementById('btnClearPickedRuleValues');
    const btnRemovePicked = document.getElementById('btnRemovePickedFromOrg');
    const btnRemoveOutsiders = document.getElementById('btnRemoveOutsiderDomainEmails');
    if (!wrap || !listBox) return;

    const mtype = document.getElementById('ruleTypeSelect').value;
    wrap.classList.remove('hidden');
    listBox.replaceChildren();
    const picked = getPickedRuleTokensSet();
    if (btnClearPicked) {
      btnClearPicked.disabled = picked.size === 0;
      btnClearPicked.textContent = picked.size > 0 ? `Bỏ chọn hết (${picked.size})` : 'Bỏ chọn hết';
    }
    if (btnRemovePicked) {
      btnRemovePicked.disabled = picked.size === 0;
      btnRemovePicked.textContent = picked.size > 0 ? `Xóa khỏi đơn vị (${picked.size})` : 'Xóa khỏi đơn vị';
    }
    if (btnRemoveOutsiders) {
      btnRemoveOutsiders.classList.add('hidden');
    }

    const custName = (state.selectedCustDetail && state.selectedCustDetail.display_name) || 'đơn vị này';
    const excludedSubjSet = new Set(
      ((((state.selectedCustDetail || {}).excluded_candidates || {}).subject_keyword) || []).map((x) => String(x).toLowerCase())
    );
    const excludedDomSet = new Set(
      ((((state.selectedCustDetail || {}).excluded_candidates || {}).domain) || []).map((x) => String(x).toLowerCase())
    );

    if (mtype === 'subject_keyword') {
      titleEl.textContent = 'Đề xuất Luồng mail gần đây (bấm chọn để gom về Đơn vị này, hoặc bấm × để ẩn/gỡ luồng không thuộc đơn vị):';
      btnScope.classList.add('hidden');
      btnUnassigned.classList.add('hidden');
      const seenSubj = new Set();
      const threadSuggestions = [];
      for (const em of state.emails || []) {
        const cleanSubj = String(em.subject || '')
          .replace(/^(?:\s*(?:re|fw|fwd|tr|tl|aw|sv|vs|回复|答复|转发|轉發|回覆)\s*(?:\[\d+\])?\s*[:：]\s*)+/i, '')
          .trim();
        if (!cleanSubj || cleanSubj.length < 5) continue;
        const key = cleanSubj.toLowerCase();
        if (!seenSubj.has(key) && !excludedSubjSet.has(key)) {
          seenSubj.add(key);
          threadSuggestions.push({ text: cleanSubj, count: em.thread_count || 1 });
        }
        if (threadSuggestions.length >= 25) break;
      }
      if (!threadSuggestions.length) {
        listBox.appendChild(mkEl('span', 'helper-text', 'Gõ mã PO, mã dự án hoặc tiêu đề luồng mail vào ô Giá trị khớp ở trên.'));
        return;
      }
      const curVal = document.getElementById('ruleValueInput').value.trim().toLowerCase();
      for (const th of threadSuggestions) {
        const isPicked = curVal === th.text.toLowerCase();
        const shortLbl = th.text.length > 52 ? th.text.slice(0, 51) + '…' : th.text;
        listBox.appendChild(
          buildRemovableSuggestChip({
            label: `${isPicked ? '✓ ' : ''}${shortLbl}${th.count > 1 ? ' (' + th.count + ' mail)' : ''}`,
            title: th.text,
            isPicked,
            removeTitle: `Gỡ luồng "${shortLbl}" khỏi ${custName}`,
            onSelect: () => {
              document.getElementById('ruleValueInput').value = isPicked ? '' : th.text;
              renderRuleCandidatePills();
            },
            onRemove: () => excludeCandidatesFromCurrentOrg('subject_keyword', [th.text]),
          })
        );
      }
      return;
    }

    if (mtype === 'domain') {
      titleEl.textContent = 'Đề xuất Tên miền @ (bấm chọn để gán vào Đơn vị này, hoặc bấm × để xóa đuôi mail không thuộc đơn vị):';
      btnScope.classList.add('hidden');
      btnUnassigned.classList.add('hidden');
      const doms = getAllCandidateDomainsForRulePicker()
        .filter((d) => !excludedDomSet.has(d.domain.toLowerCase()))
        .slice(0, 40);
      if (!doms.length) {
        listBox.appendChild(mkEl('span', 'helper-text', 'Chưa có tên miền nào trong danh sách mail.'));
        return;
      }
      for (const d of doms) {
        const isPicked = picked.has(d.domain.toLowerCase());
        listBox.appendChild(
          buildRemovableSuggestChip({
            label: `${isPicked ? '✓ ' : '@'}${d.domain} (${d.count})`,
            title: `@${d.domain}`,
            extraClass: d.is_org_domain ? 'chip-dept' : '',
            isPicked,
            removeTitle: `Gỡ đuôi @${d.domain} khỏi ${custName}`,
            onSelect: () => toggleRuleValueToken(d.domain),
            onRemove: () => excludeCandidatesFromCurrentOrg('domain', [d.domain]),
          })
        );
      }
      return;
    }

    // mtype === 'email'
    btnScope.classList.remove('hidden');
    btnUnassigned.classList.remove('hidden');
    btnScope.textContent = state.ruleSuggestAllScope ? 'Chỉ hiện mail đơn vị này' : 'Xem mọi mail hộp thư';
    titleEl.textContent = state.ruleSuggestAllScope
      ? 'Tất cả địa chỉ Email trong hộp thư (bấm chọn để gán BP, hoặc bấm × để gỡ khỏi đơn vị đang chọn):'
      : `Đề xuất nhanh các Email thuộc ${custName} (bấm tích chọn để chia BP, hoặc bấm × để xóa mail bị lọt nhầm):`;

    const items = getAllCandidateEmailsForRulePicker();
    const hasOrgDomains = Boolean(
      (state.selectedCustDetail && state.selectedCustDetail.primary_domain) ||
      items.some((x) => x.matches_domain)
    );
    const outsiderEmails = (!state.ruleSuggestAllScope && hasOrgDomains)
      ? items.filter((x) => !x.matches_domain && !x.department).map((x) => x.email)
      : [];
    if (btnRemoveOutsiders && outsiderEmails.length > 0) {
      btnRemoveOutsiders.classList.remove('hidden');
      btnRemoveOutsiders.textContent = `Lọc bỏ mail khác đuôi @ (${outsiderEmails.length})`;
      btnRemoveOutsiders.onclick = () => excludeCandidatesFromCurrentOrg('email', outsiderEmails);
    }

    if (!items.length) {
      listBox.appendChild(
        mkEl('span', 'helper-text', 'Chưa có mail gợi ý riêng cho đơn vị này — hãy bấm "Xem mọi mail hộp thư" ở góc phải.')
      );
      return;
    }

    for (const it of items.slice(0, 80)) {
      const addr = it.email.toLowerCase();
      const isPicked = picked.has(addr);
      const isOutsider = !state.ruleSuggestAllScope && hasOrgDomains && !it.matches_domain && !it.department;
      const deptSuffix = it.department ? ` • ${it.department}` : '';
      const label = `${isPicked ? '✓ ' : ''}${addr}${deptSuffix}`;
      let extraCls = '';
      if (it.department) extraCls = 'chip-dept';
      else if (isOutsider) extraCls = 'is-outsider';

      const tooltip = `${it.name ? it.name + ' <' + addr + '>' : addr} (${it.count || 1} lần xuất hiện)` +
        (it.department
          ? ` — Đang ở: ${it.department}`
          : (isOutsider ? ` — Khác đuôi @ của ${custName} (bấm × để xóa bỏ khỏi đơn vị này)` : ' — Chưa gắn bộ phận'));

      listBox.appendChild(
        buildRemovableSuggestChip({
          label,
          title: tooltip,
          extraClass: extraCls,
          isPicked,
          removeTitle: `Xóa "${addr}" khỏi ${custName} (chuyển trả mail về đúng khách hàng)`,
          onSelect: () => toggleRuleValueToken(addr),
          onRemove: () => excludeCandidatesFromCurrentOrg('email', [addr]),
        })
      );
    }
  }

  document.getElementById('btnToggleSuggestScope').addEventListener('click', () => {
    state.ruleSuggestAllScope = !state.ruleSuggestAllScope;
    renderRuleCandidatePills();
  });

  document.getElementById('btnSelectUnassignedOrgEmails').addEventListener('click', () => {
    const orgCands = ((state.selectedCustDetail || {}).candidate_emails || []).filter((x) => !x.department);
    if (!orgCands.length) {
      showToast('Tất cả email của đơn vị này đều đã được gắn Bộ phận.');
      return;
    }
    document.getElementById('ruleTypeSelect').value = 'email';
    document.getElementById('ruleValueInput').value = appendUniqueRecipients(
      document.getElementById('ruleValueInput').value,
      orgCands.map((x) => x.email)
    );
    renderRuleCandidatePills();
    document.getElementById('ruleDeptInput').focus();
  });

  document.getElementById('btnClearPickedRuleValues').addEventListener('click', () => {
    document.getElementById('ruleValueInput').value = '';
    renderRuleCandidatePills();
  });

  document.getElementById('btnRemovePickedFromOrg').addEventListener('click', () => {
    const mtype = document.getElementById('ruleTypeSelect').value;
    const rawVal = document.getElementById('ruleValueInput').value.trim();
    const vals = mtype === 'subject_keyword' ? (rawVal ? [rawVal] : []) : parseEmailTokens(rawVal);
    excludeCandidatesFromCurrentOrg(mtype, vals);
  });

  document.getElementById('ruleTypeSelect').addEventListener('change', () => {
    document.getElementById('ruleValueInput').value = '';
    const mtype = document.getElementById('ruleTypeSelect').value;
    const inp = document.getElementById('ruleValueInput');
    if (mtype === 'email') inp.placeholder = 'Bấm chọn 1 hoặc nhiều email bên dưới (hoặc gõ để lọc)...';
    else if (mtype === 'domain') inp.placeholder = 'Bấm chọn tên miền @ bên dưới (VD: dhslogistics.vn)...';
    else inp.placeholder = 'Nhập từ khóa trên tiêu đề (VD: TPV-VM, HARMAN)...';
    renderRuleCandidatePills();
  });

  function wireRuleValueAutocomplete() {
    const inp = document.getElementById('ruleValueInput');
    const drop = document.getElementById('ruleValueSuggest');
    if (!inp || !drop) return;

    const closeDrop = () => drop.classList.add('hidden');

    const renderDrop = () => {
      const mtype = document.getElementById('ruleTypeSelect').value;
      if (mtype === 'subject_keyword') {
        closeDrop();
        return;
      }
      const parts = inp.value.split(/[;,]/);
      const lastTok = (parts[parts.length - 1] || '').trim().toLowerCase();
      const picked = getPickedRuleTokensSet();

      drop.replaceChildren();
      if (mtype === 'domain') {
        const doms = getAllCandidateDomainsForRulePicker()
          .filter((d) => !lastTok || d.domain.toLowerCase().includes(lastTok))
          .slice(0, 20);
        if (!doms.length) {
          closeDrop();
          return;
        }
        for (const d of doms) {
          const btn = mkEl('button', 'contact-suggest-item');
          btn.type = 'button';
          const isPicked = picked.has(d.domain.toLowerCase());
          btn.append(
            mkEl('strong', '', `${isPicked ? '✓ ' : '@'}${d.domain}`),
            mkEl('span', 'helper-text', `${d.count} mail${d.is_org_domain ? ' • Đơn vị này' : ''}`)
          );
          btn.addEventListener('mousedown', (ev) => {
            ev.preventDefault();
            const prefix = parts.slice(0, -1).map((s) => s.trim()).filter(Boolean);
            inp.value = appendUniqueRecipients(prefix.join('; '), [d.domain]) + '; ';
            renderRuleCandidatePills();
            closeDrop();
          });
          drop.appendChild(btn);
        }
        drop.classList.remove('hidden');
        return;
      }

      // mtype === 'email': combine selected org candidates + all mailbox contacts
      const orgList = (state.selectedCustDetail || {}).candidate_emails || [];
      const seen = new Set();
      const combined = [];
      for (const x of orgList) {
        seen.add(x.email.toLowerCase());
        combined.push({ ...x, isOrg: true });
      }
      for (const ct of state.contacts) {
        const em = String(ct.email || '').toLowerCase();
        if (em && !seen.has(em)) {
          seen.add(em);
          combined.push({
            email: em,
            name: ct.name || '',
            count: ct.interaction_count || 1,
            department: ct.department || '',
            company_name: ct.company_name || '',
            isOrg: false,
          });
        }
      }

      const matches = combined
        .filter(
          (c) =>
            !lastTok ||
            c.email.includes(lastTok) ||
            String(c.name || '').toLowerCase().includes(lastTok) ||
            String(c.department || '').toLowerCase().includes(lastTok) ||
            String(c.company_name || '').toLowerCase().includes(lastTok)
        )
        .slice(0, 25);

      if (!matches.length) {
        closeDrop();
        return;
      }

      for (const c of matches) {
        const btn = mkEl('button', 'contact-suggest-item');
        btn.type = 'button';
        const isPicked = picked.has(c.email);
        const disp = c.name && c.name.toLowerCase() !== c.email ? `${c.name} <${c.email}>` : c.email;
        const rightMeta = [
          c.isOrg ? 'Đơn vị này' : c.company_name,
          c.department || '',
        ].filter(Boolean).join(' • ');
        btn.append(
          mkEl('span', '', `${isPicked ? '✓ ' : ''}${disp}`),
          mkEl('span', c.department ? 'chip chip-dept' : 'helper-text', rightMeta || `${c.count || 1} mail`)
        );
        btn.addEventListener('mousedown', (ev) => {
          ev.preventDefault();
          const prefix = parts.slice(0, -1).map((s) => s.trim()).filter(Boolean);
          inp.value = appendUniqueRecipients(prefix.join('; '), [c.email]) + '; ';
          renderRuleCandidatePills();
          renderDrop();
        });
        drop.appendChild(btn);
      }
      drop.classList.remove('hidden');
    };

    inp.addEventListener('focus', renderDrop);
    inp.addEventListener('click', renderDrop);
    inp.addEventListener('input', () => {
      renderRuleCandidatePills();
      renderDrop();
    });
    inp.addEventListener('keydown', (ev) => {
      if (ev.key === 'Escape') closeDrop();
    });
    inp.addEventListener('blur', () => setTimeout(closeDrop, 160));
  }

  function wireNewCustDomainAutocomplete() {
    const inp = document.getElementById('newCustDomainInput');
    const drop = document.getElementById('newCustDomainSuggest');
    if (!inp || !drop) return;
    const closeDrop = () => drop.classList.add('hidden');
    const renderDrop = () => {
      const q = inp.value.trim().toLowerCase().replace(/^@/, '');
      const doms = getAllCandidateDomainsForRulePicker()
        .filter((d) => !q || d.domain.toLowerCase().includes(q))
        .slice(0, 15);
      if (!doms.length) {
        closeDrop();
        return;
      }
      drop.replaceChildren();
      for (const d of doms) {
        const btn = mkEl('button', 'contact-suggest-item');
        btn.type = 'button';
        btn.append(mkEl('strong', '', `@${d.domain}`), mkEl('span', 'helper-text', `${d.count} mail`));
        btn.addEventListener('mousedown', (ev) => {
          ev.preventDefault();
          inp.value = d.domain;
          if (!document.getElementById('newCustNameInput').value.trim()) {
            document.getElementById('newCustNameInput').value = d.domain.split('.')[0].toUpperCase();
          }
          closeDrop();
        });
        drop.appendChild(btn);
      }
      drop.classList.remove('hidden');
    };
    inp.addEventListener('focus', renderDrop);
    inp.addEventListener('input', renderDrop);
    inp.addEventListener('keydown', (ev) => {
      if (ev.key === 'Escape') closeDrop();
    });
    inp.addEventListener('blur', () => setTimeout(closeDrop, 160));
  }

  wireRuleValueAutocomplete();
  wireNewCustDomainAutocomplete();

  document.getElementById('custTargetSelect').addEventListener('change', () => {
    document.getElementById('ruleValueInput').value = '';
    loadSelectedCustomerRules();
  });

  document.getElementById('btnSaveCustRename').addEventListener('click', async () => {
    const cid = Number(document.getElementById('custTargetSelect').value);
    const nextName = document.getElementById('editSelectedCustNameInput').value.trim();
    if (!cid || !nextName) {
      showToast('Vui lòng nhập tên mới cho Đơn vị.');
      return;
    }
    const res = await api(`/api/customers/${cid}`, {
      method: 'PUT',
      json: { display_name: nextName },
    });
    const finalId = res.merged_into_id || cid;
    if (state.customerId === cid) {
      state.customerId = finalId;
      state.customerName = (res.customer || {}).display_name || nextName;
    }
    updateCounts(res.counts);
    await populateCustomerDialog(finalId);
    await loadContactsGroupsAndQuickSteps();
    await refreshCenterPane(true);
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab);
    showToast(
      res.merged_into_id
        ? `Tên "${nextName}" đã tồn tại — đã tự động gộp gọn 2 hồ sơ về "${nextName}"!`
        : `Đã đổi tên đơn vị thành "${nextName}".`
    );
  });

  document.getElementById('btnDeleteSelectedCust').addEventListener('click', async () => {
    const cid = Number(document.getElementById('custTargetSelect').value);
    if (!cid) return;
    const curName = (state.selectedCustDetail || {}).display_name || 'đơn vị này';
    if (!confirm(`Xóa hồ sơ đơn vị "${curName}" khỏi danh sách?\n(Toàn bộ email gốc vẫn được giữ nguyên 100%, không bị mất email nào)`)) {
      return;
    }
    const res = await api(`/api/customers/${cid}`, { method: 'DELETE' });
    if (state.customerId === cid) {
      state.customerId = null;
      state.customerName = '';
      state.departmentFilter = '';
    }
    updateCounts(res.counts);
    await populateCustomerDialog();
    await refreshCenterPane();
    showToast(`Đã xóa hồ sơ đơn vị "${curName}".`);
  });

  document.getElementById('editSelectedCustType').addEventListener('change', async (e) => {
    const cid = Number(document.getElementById('custTargetSelect').value);
    if (!cid) return;
    const nextType = e.target.value;
    const res = await api(`/api/customers/${cid}`, {
      method: 'PUT',
      json: { entity_type: nextType, reapply: true },
    });
    updateCounts(res.counts);
    await populateCustomerDialog(cid);
    await refreshCenterPane(true);
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab);
    showToast(`Đã cập nhật loại đơn vị sang ${entityTypeLabel(nextType)}.`);
  });

  document.getElementById('btnManageCustomer').addEventListener('click', async () => {
    await populateCustomerDialog(state.customerId);
    document.getElementById('customerDialog').showModal();
  });

  for (const presetBtn of document.querySelectorAll('#deptPresetChips [data-dept-preset]')) {
    presetBtn.addEventListener('click', () => {
      document.getElementById('ruleDeptInput').value = presetBtn.dataset.deptPreset || '';
      if (!document.getElementById('ruleValueInput').value.trim()) {
        document.getElementById('ruleValueInput').focus();
      }
    });
  }

  document.getElementById('btnCreateCustomer').addEventListener('click', async () => {
    const name = document.getElementById('newCustNameInput').value.trim();
    const dom = document.getElementById('newCustDomainInput').value.trim().toLowerCase().replace(/^@/, '');
    const etype = document.getElementById('newCustTypeSelect').value;
    if (!name) {
      showToast('Vui lòng nhập tên Đơn vị (Khách hàng / Nhà cung cấp / Nội bộ).');
      return;
    }
    const res = await api('/api/customers', {
      method: 'POST',
      json: { display_name: name, primary_domain: dom, entity_type: etype, reapply: true },
    });
    document.getElementById('newCustNameInput').value = '';
    document.getElementById('newCustDomainInput').value = '';
    await populateCustomerDialog(res.customer_id);
    await refreshCenterPane(true);
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab);
    showToast(`Đã tạo đơn vị [${entityTypeLabel(etype)}] ${name}.`);
  });

  document.getElementById('btnAddCustRule').addEventListener('click', async () => {
    const cid = document.getElementById('custTargetSelect').value;
    const mtype = document.getElementById('ruleTypeSelect').value;
    const mval = document.getElementById('ruleValueInput').value.trim();
    const dept = document.getElementById('ruleDeptInput').value.trim();
    if (!cid || !mval) {
      showToast('Vui lòng chọn Đơn vị và bấm chọn (hoặc nhập) ít nhất 1 Email / Tên miền / Từ khóa.');
      return;
    }
    const res = await api(`/api/customers/${cid}/rules`, {
      method: 'POST',
      json: { match_type: mtype, match_value: mval, department: dept, reapply: true },
    });
    document.getElementById('ruleValueInput').value = '';
    await populateCustomerDialog(Number(cid));
    await refreshCenterPane(true);
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab);
    await loadContactsGroupsAndQuickSteps();
    const cnt = res.added_count || 1;
    showToast(
      dept
        ? `Đã lưu ${cnt} quy tắc & gắn vào "${dept}"!`
        : `Đã lưu ${cnt} quy tắc phân loại & cập nhật hộp thư!`
    );
  });

  document.getElementById('btnExecuteMerge').addEventListener('click', async () => {
    const src = Number(document.getElementById('mergeSourceSelect').value);
    const tgt = Number(document.getElementById('mergeTargetSelect').value);
    if (!src || !tgt || src === tgt) {
      showToast('Vui lòng chọn 2 hồ sơ đơn vị khác nhau để gộp.');
      return;
    }
    await api('/api/customers/merge', { method: 'POST', json: { source_customer_id: src, target_customer_id: tgt } });
    showToast('Đã gộp hồ sơ đơn vị thành công.');
    await populateCustomerDialog(tgt);
    await refreshCenterPane();
  });

  // ---------------- In-App Mail Composer, Contact Groups & Quick Steps ----------------
  function getMyEmailsSet() {
    return new Set(
      (state.settings.my_emails || [])
        .map((x) => String(x || '').trim().toLowerCase())
        .filter(Boolean)
    );
  }

  function buildReplyTargets(em, mode = 'reply_all') {
    const mine = getMyEmailsSet();
    const sender = String(em.sender_email || '').trim().toLowerCase();
    const recTo = ((em.recipients || {}).to || []).map((r) => String(r.email || '').trim().toLowerCase()).filter(Boolean);
    const recCc = ((em.recipients || {}).cc || []).map((r) => String(r.email || '').trim().toLowerCase()).filter(Boolean);

    const toSet = new Set();
    const ccSet = new Set();

    if (em.direction === 'outbound') {
      for (const addr of recTo) {
        if (!mine.has(addr)) toSet.add(addr);
      }
      if (!toSet.size && recTo.length) toSet.add(recTo[0]);
    } else {
      if (sender && !mine.has(sender)) toSet.add(sender);
      if (mode === 'reply_all') {
        for (const addr of recTo) {
          if (!mine.has(addr)) toSet.add(addr);
        }
      }
      if (!toSet.size && sender) toSet.add(sender);
    }

    if (mode === 'reply_all') {
      for (const addr of recCc) {
        if (!mine.has(addr) && !toSet.has(addr)) ccSet.add(addr);
      }
    }

    const rawSubj = String(em.subject || '').trim();
    let subject = rawSubj;
    if (mode === 'forward') {
      if (!/^(?:fw|fwd|转发)[:：]/i.test(rawSubj)) subject = `FW: ${rawSubj}`;
    } else if (!/^(?:re|tr|tl|回复|答复)[:：]/i.test(rawSubj)) {
      subject = `RE: ${rawSubj}`;
    }

    return {
      toList: Array.from(toSet),
      ccList: Array.from(ccSet),
      subject,
    };
  }

  function populateComposePickers() {
    const grpSelects = ['composeGroupSelect', 'qsGroupSelect'];
    for (const sid of grpSelects) {
      const sel = document.getElementById(sid);
      if (!sel) continue;
      const firstText = sid === 'composeGroupSelect'
        ? '-- Chọn Nhóm người nhận (Group Contact) --'
        : '-- Không chọn nhóm --';
      const defOpt = mkEl('option', '', firstText);
      defOpt.value = '';
      sel.replaceChildren(defOpt);
      for (const g of state.contactGroups) {
        const cnt = (g.members || []).length;
        const suffix = cnt > 0 ? ` (${cnt} email)` : ' (Chưa nạp thành viên)';
        const rawGName = String(g.group_name || '');
        const shortGName = rawGName.length > 42 ? rawGName.slice(0, 41) + '…' : rawGName;
        const opt = mkEl('option', '', `${shortGName}${suffix}`);
        opt.title = `${rawGName}${suffix}`;
        opt.value = String(g.id);
        sel.appendChild(opt);
      }
    }

    const qsSel = document.getElementById('composeQuickStepSelect');
    if (qsSel) {
      const defOpt = mkEl('option', '', '-- Chọn Quick Step / Mẫu thao tác nhanh --');
      defOpt.value = '';
      qsSel.replaceChildren(defOpt);
      for (const qs of state.quickSteps) {
        const opt = mkEl('option', '', qs.title);
        opt.value = String(qs.id);
        qsSel.appendChild(opt);
      }
    }

    document.getElementById('cntCqsGroups').textContent = String(state.contactGroups.length);
    document.getElementById('cntCqsQuickSteps').textContent = String(state.quickSteps.length);
    document.getElementById('cntCqsContacts').textContent = String(state.contacts.length);
  }

  async function loadContactsGroupsAndQuickSteps() {
    const [grpRes, qsRes, ctRes] = await Promise.all([
      api('/api/contact-groups'),
      api('/api/quick-steps'),
      api('/api/contacts?limit=400'),
    ]);
    state.contactGroups = grpRes.contact_groups || [];
    state.quickSteps = qsRes.quick_steps || [];
    state.contacts = ctRes.contacts || [];
    populateComposePickers();

    // Auto-import Outlook Contact Groups & Quick Steps silently once on launch (unguarded GetTable = 0 popups)
    if (!state.didAutoSyncOutlookGroups && state.contactGroups.length === 0 && state.environment.classic_outlook_installed) {
      state.didAutoSyncOutlookGroups = true;
      api('/api/outlook/sync-contacts-quicksteps', {
        method: 'POST',
        json: { read_outlook_members: false },
      }).then((syncRes) => {
        if (syncRes.contact_groups) state.contactGroups = syncRes.contact_groups;
        if (syncRes.quick_steps) state.quickSteps = syncRes.quick_steps;
        populateComposePickers();
      }).catch(() => {});
    }
  }

  function renderComposeAttachments() {
    const box = document.getElementById('composeFilesList');
    box.replaceChildren();
    state.composeAttachments.forEach((file, idx) => {
      const chip = mkEl('span', 'chip chip-teal clickable', `${file.name} (${fmtBytes(file.size)}) ×`);
      chip.title = 'Bấm để gỡ tệp đính kèm này';
      chip.addEventListener('click', () => {
        state.composeAttachments.splice(idx, 1);
        renderComposeAttachments();
      });
      box.appendChild(chip);
    });
  }

  function applyContactGroupToCompose(group) {
    if (!group) return;
    state.composeGroupId = group.id;
    const members = group.members || [];
    if (!members.length) {
      document.getElementById('composeToInput').value = appendUniqueRecipients(
        document.getElementById('composeToInput').value,
        [group.group_name]
      );
      document.getElementById('composeStatusMsg').textContent =
        `Nhóm "${group.group_name}" chưa nạp danh sách email thành viên chi tiết. Hãy mở "Nhóm & Quick Step → Nạp chi tiết Thành viên Nhóm từ Outlook" (1 lần) hoặc thêm email cho nhóm.`;
      return;
    }
    const toEmails = members.filter((m) => (m.role || 'to') !== 'cc').map((m) => m.email);
    const ccEmails = members.filter((m) => m.role === 'cc').map((m) => m.email);
    if (toEmails.length) {
      document.getElementById('composeToInput').value = appendUniqueRecipients(
        document.getElementById('composeToInput').value,
        toEmails
      );
    }
    if (ccEmails.length) {
      document.getElementById('composeCcInput').value = appendUniqueRecipients(
        document.getElementById('composeCcInput').value,
        ccEmails
      );
    }
    document.getElementById('composeStatusMsg').textContent =
      `Đã điền Nhóm "${group.group_name}" (${toEmails.length} To${ccEmails.length ? ', ' + ccEmails.length + ' CC' : ''}).`;
  }

  function applyQuickStepToCompose(qs) {
    if (!qs) return;
    if (qs.contact_group_id) {
      const grp = state.contactGroups.find((g) => g.id === Number(qs.contact_group_id));
      if (grp) {
        document.getElementById('composeGroupSelect').value = String(grp.id);
        applyContactGroupToCompose(grp);
      }
    }
    if ((qs.to_emails || []).length) {
      document.getElementById('composeToInput').value = appendUniqueRecipients(
        document.getElementById('composeToInput').value,
        qs.to_emails
      );
    }
    if ((qs.cc_emails || []).length) {
      document.getElementById('composeCcInput').value = appendUniqueRecipients(
        document.getElementById('composeCcInput').value,
        qs.cc_emails
      );
    }
    if (qs.subject_template) {
      const curSubj = document.getElementById('composeSubjectInput').value.trim();
      const baseSubj = state.currentEmail ? (state.currentEmail.subject || '') : curSubj;
      if (!curSubj || qs.action_type === 'compose') {
        document.getElementById('composeSubjectInput').value = qs.subject_template.replace(/\{subject\}/gi, baseSubj);
      }
    }
    if (qs.body_template) {
      const curBody = document.getElementById('composeBodyInput').value;
      if (!curBody.includes(qs.body_template.trim())) {
        document.getElementById('composeBodyInput').value = curBody.trim()
          ? `${qs.body_template.trim()}\n\n${curBody}`
          : qs.body_template;
      }
    }
  }

  function openComposeModal({
    mode = 'new',
    email = null,
    quickStep = null,
    contactGroup = null,
    initialDraft = '',
  } = {}) {
    populateComposePickers();
    state.composeAttachments = [];
    state.composeReplyEmailId = null;
    state.composeGroupId = null;
    document.getElementById('composeFilesInput').value = '';
    renderComposeAttachments();
    document.getElementById('composeStatusMsg').textContent = '';
    document.getElementById('composeGroupSelect').value = '';
    document.getElementById('composeQuickStepSelect').value = '';
    document.getElementById('composeToInput').value = '';
    document.getElementById('composeCcInput').value = '';
    document.getElementById('composeBccInput').value = '';
    document.getElementById('composeSubjectInput').value = '';
    document.getElementById('composeBodyInput').value = initialDraft || '';

    const titleMap = {
      new: 'Soạn & Gửi Email Trực Tiếp Trên App',
      reply: 'Trả lời Email (Reply) ngay trên App',
      reply_all: 'Trả lời Tất cả (Reply All) ngay trên App',
      forward: 'Chuyển tiếp Email (Forward) ngay trên App',
    };
    document.getElementById('composeDialogTitle').textContent = titleMap[mode] || titleMap.new;

    if (email && ['reply', 'reply_all', 'forward'].includes(mode)) {
      const { toList, ccList, subject } = buildReplyTargets(email, mode);
      document.getElementById('composeSubjectInput').value = subject;
      if (mode !== 'forward') {
        state.composeReplyEmailId = email.id;
        document.getElementById('composeToInput').value = toList.join('; ');
        document.getElementById('composeCcInput').value = ccList.join('; ');
        const quoteHeader = `\n\n--- Thư gốc từ ${email.sender_name || email.sender_email || ''} (${fmtDate(email.received_at)}) ---\n`;
        const origTxt = String(email.body_text || email.preview_text || '').trim().slice(0, 3500);
        document.getElementById('composeBodyInput').value = (initialDraft ? initialDraft.trim() : '') + quoteHeader + origTxt;
      } else {
        const fwdHeader = [
          initialDraft ? initialDraft.trim() + '\n' : '',
          '--- Chuyển tiếp thư (Forwarded message) ---',
          `Từ: ${email.sender_name || ''} <${email.sender_email || ''}>`,
          `Thời gian: ${fmtDate(email.received_at)}`,
          `Tiêu đề: ${email.subject || ''}`,
          '',
          String(email.body_text || email.preview_text || '').trim(),
        ].join('\n');
        document.getElementById('composeBodyInput').value = fwdHeader;
      }
    }

    if (contactGroup) {
      document.getElementById('composeGroupSelect').value = String(contactGroup.id);
      applyContactGroupToCompose(contactGroup);
    }
    if (quickStep) {
      document.getElementById('composeQuickStepSelect').value = String(quickStep.id);
      applyQuickStepToCompose(quickStep);
    }

    document.getElementById('composeDialog').showModal();
    if (!document.getElementById('composeToInput').value.trim()) {
      document.getElementById('composeToInput').focus();
    } else if (!document.getElementById('composeSubjectInput').value.trim()) {
      document.getElementById('composeSubjectInput').focus();
    } else {
      document.getElementById('composeBodyInput').focus();
    }
  }

  document.getElementById('btnComposeNewMail').addEventListener('click', () => {
    openComposeModal({ mode: 'new' });
  });

  document.getElementById('composeGroupSelect').addEventListener('change', (e) => {
    const gid = Number(e.target.value);
    if (!gid) return;
    const grp = state.contactGroups.find((g) => g.id === gid);
    if (grp) applyContactGroupToCompose(grp);
  });

  document.getElementById('composeQuickStepSelect').addEventListener('change', (e) => {
    const qid = Number(e.target.value);
    if (!qid) return;
    const qs = state.quickSteps.find((q) => q.id === qid);
    if (qs) applyQuickStepToCompose(qs);
  });

  document.getElementById('btnPickComposeFiles').addEventListener('click', () => {
    document.getElementById('composeFilesInput').click();
  });

  document.getElementById('composeFilesInput').addEventListener('change', (e) => {
    const files = Array.from(e.target.files || []);
    for (const f of files) {
      state.composeAttachments.push(f);
    }
    e.target.value = '';
    renderComposeAttachments();
  });

  function wireRecipientAutocomplete(inputId, dropdownId) {
    const inputEl = document.getElementById(inputId);
    const dropEl = document.getElementById(dropdownId);
    if (!inputEl || !dropEl) return;

    const closeSuggest = () => dropEl.classList.add('hidden');

    inputEl.addEventListener('input', () => {
      const raw = inputEl.value;
      const parts = raw.split(/[;,]/);
      const lastTok = (parts[parts.length - 1] || '').trim().toLowerCase();
      if (!lastTok) {
        closeSuggest();
        return;
      }

      const matches = [];
      for (const g of state.contactGroups) {
        if (
          g.group_name.toLowerCase().includes(lastTok) ||
          String(g.department || '').toLowerCase().includes(lastTok)
        ) {
          matches.push({ kind: 'group', item: g });
        }
        if (matches.length >= 4) break;
      }
      for (const c of state.contacts) {
        if (
          c.email.toLowerCase().includes(lastTok) ||
          String(c.name || '').toLowerCase().includes(lastTok) ||
          String(c.company_name || '').toLowerCase().includes(lastTok) ||
          String(c.department || '').toLowerCase().includes(lastTok)
        ) {
          matches.push({ kind: 'contact', item: c });
        }
        if (matches.length >= 10) break;
      }

      if (!matches.length) {
        closeSuggest();
        return;
      }

      dropEl.replaceChildren();
      for (const m of matches) {
        const btn = mkEl('button', 'contact-suggest-item');
        btn.type = 'button';
        if (m.kind === 'group') {
          const cnt = (m.item.members || []).length;
          const left = mkEl('span', '', `[Nhóm] ${m.item.group_name}`);
          left.style.fontWeight = '700';
          const right = mkEl('span', 'chip chip-teal', `${cnt} thành viên`);
          btn.append(left, right);
          btn.addEventListener('mousedown', (ev) => {
            ev.preventDefault();
            const prefix = parts.slice(0, -1).map((s) => s.trim()).filter(Boolean).join('; ');
            inputEl.value = prefix;
            applyContactGroupToCompose(m.item);
            closeSuggest();
          });
        } else {
          const c = m.item;
          const disp = c.name && c.name !== c.email ? `${c.name} <${c.email}>` : c.email;
          const metaParts = [c.company_name, c.department].filter(Boolean).join(' • ');
          btn.append(
            mkEl('span', '', disp),
            mkEl('span', 'helper-text', metaParts || entityTypeLabel(c.entity_type))
          );
          btn.addEventListener('mousedown', (ev) => {
            ev.preventDefault();
            const prefix = parts.slice(0, -1).map((s) => s.trim()).filter(Boolean);
            inputEl.value = appendUniqueRecipients(prefix.join('; '), [c.email]) + '; ';
            closeSuggest();
          });
        }
        dropEl.appendChild(btn);
      }
      dropEl.classList.remove('hidden');
    });

    inputEl.addEventListener('keydown', (ev) => {
      if (ev.key === 'Escape') closeSuggest();
    });
    inputEl.addEventListener('blur', () => setTimeout(closeSuggest, 160));
  }

  wireRecipientAutocomplete('composeToInput', 'composeToSuggest');
  wireRecipientAutocomplete('composeCcInput', 'composeCcSuggest');

  document.getElementById('btnSendComposeMail').addEventListener('click', async () => {
    const toVal = document.getElementById('composeToInput').value.trim();
    const ccVal = document.getElementById('composeCcInput').value.trim();
    const bccVal = document.getElementById('composeBccInput').value.trim();
    const subjVal = document.getElementById('composeSubjectInput').value.trim();
    const bodyVal = document.getElementById('composeBodyInput').value;
    const statusEl = document.getElementById('composeStatusMsg');

    if (!toVal && !state.composeGroupId) {
      statusEl.textContent = 'Vui lòng nhập ít nhất 1 địa chỉ Email người nhận (To) hoặc chọn Nhóm Contact.';
      document.getElementById('composeToInput').focus();
      return;
    }

    const fd = new FormData();
    fd.append('to', toVal);
    fd.append('cc', ccVal);
    fd.append('bcc', bccVal);
    fd.append('subject', subjVal);
    fd.append('body_text', bodyVal);
    if (state.composeReplyEmailId) fd.append('reply_to_email_id', String(state.composeReplyEmailId));
    if (state.composeGroupId) fd.append('contact_group_id', String(state.composeGroupId));
    for (const f of state.composeAttachments) {
      fd.append('attachments', f);
    }

    const btn = document.getElementById('btnSendComposeMail');
    btn.disabled = true;
    statusEl.textContent = 'Đang kết nối máy chủ gửi Email...';
    try {
      const res = await api('/api/mail/send', { method: 'POST', body: fd });
      const repliedId = state.composeReplyEmailId;
      document.getElementById('composeDialog').close();
      updateCounts(res.counts);
      showToast(`Đã gửi email thành công tới ${(res.to || []).length} người nhận (${res.transport})!`);
      await loadCustomers();
      await loadContactsGroupsAndQuickSteps();
      await refreshCenterPane(true);
      if (repliedId && state.selectedEmailId === repliedId) {
        await selectEmail(repliedId, state.detailTab);
      } else if (res.saved_email_id) {
        await selectEmail(res.saved_email_id, 'mail');
      }
    } catch (err) {
      statusEl.textContent = `Không gửi được: ${err.message}`;
    } finally {
      btn.disabled = false;
    }
  });

  // ---------------- Contacts, Contact Groups & Quick Steps Hub Dialog ----------------
  function setCqsTab(tabName) {
    state.cqsActiveTab = tabName;
    for (const b of document.querySelectorAll('#cqsTabsBar [data-cqs-tab]')) {
      b.classList.toggle('active', b.dataset.cqsTab === tabName);
    }
    for (const p of document.querySelectorAll('[data-cqs-panel]')) {
      p.classList.toggle('hidden', p.dataset.cqsPanel !== tabName);
    }
  }

  for (const b of document.querySelectorAll('#cqsTabsBar [data-cqs-tab]')) {
    b.addEventListener('click', () => setCqsTab(b.dataset.cqsTab));
  }

  function renderCqsGroupsList() {
    const box = document.getElementById('cqsGroupsList');
    box.replaceChildren();
    if (!state.contactGroups.length) {
      box.appendChild(
        mkEl('div', 'helper-text', 'Chưa có Nhóm Contact nào. Bấm "Đồng bộ Nhanh" ở góc trên để nạp toàn bộ Contact Group từ Outlook hoặc tự tạo nhóm mới.')
      );
      return;
    }

    for (const g of state.contactGroups) {
      const members = g.members || [];
      const toList = members.filter((m) => (m.role || 'to') !== 'cc').map((m) => m.email);
      const ccList = members.filter((m) => m.role === 'cc').map((m) => m.email);

      const card = mkEl('div', 'thread-msg-card');
      const hdr = mkEl('div', 'thread-msg-header');
      const left = mkEl('div', 'chip-row');
      left.appendChild(mkEl('strong', '', g.group_name));
      if (g.department) left.appendChild(mkEl('span', 'chip chip-dept', g.department));
      if (members.length > 0) {
        left.appendChild(
          mkEl('span', 'chip chip-teal', `${toList.length} To${ccList.length ? ' • ' + ccList.length + ' CC' : ''}`)
        );
      } else {
        left.appendChild(mkEl('span', 'chip chip-warn', 'Chưa nạp chi tiết thành viên'));
      }

      const right = mkEl('div', 'chip-row');
      const btnSendGrp = mkEl('button', 'btn btn-xs btn-primary', 'Soạn Mail cho Nhóm');
      btnSendGrp.type = 'button';
      btnSendGrp.addEventListener('click', () => {
        document.getElementById('contactsQuickStepsDialog').close();
        openComposeModal({ mode: 'new', contactGroup: g });
      });

      const btnEditGrp = mkEl('button', 'btn btn-xs', 'Sửa / Điền Email');
      btnEditGrp.type = 'button';
      btnEditGrp.addEventListener('click', () => {
        document.getElementById('grpEditId').value = String(g.id);
        document.getElementById('grpNameInput').value = g.group_name;
        document.getElementById('grpDeptInput').value = g.department || '';
        document.getElementById('grpToEmailsInput').value = toList.join('; ');
        document.getElementById('grpCcEmailsInput').value = ccList.join('; ');
        document.getElementById('grpToEmailsInput').focus();
      });

      const btnDelGrp = mkEl('button', 'btn btn-xs', 'Xóa');
      btnDelGrp.type = 'button';
      btnDelGrp.addEventListener('click', async () => {
        await api(`/api/contact-groups/${g.id}`, { method: 'DELETE' });
        await loadContactsGroupsAndQuickSteps();
        renderCqsGroupsList();
        showToast(`Đã xóa nhóm "${g.group_name}".`);
      });

      right.append(btnSendGrp, btnEditGrp, btnDelGrp);
      hdr.append(left, right);
      card.appendChild(hdr);

      if (members.length > 0) {
        const lines = [];
        if (toList.length) lines.push(`To: ${toList.join('; ')}`);
        if (ccList.length) lines.push(`CC: ${ccList.join('; ')}`);
        card.appendChild(mkEl('div', 'helper-text', lines.join('\n')));
      } else if (g.notes) {
        card.appendChild(mkEl('div', 'helper-text', g.notes));
      }
      box.appendChild(card);
    }
  }

  function runQuickStepAction(qs) {
    const act = qs.action_type || 'compose';
    if (['reply', 'reply_all', 'forward'].includes(act)) {
      if (!state.currentEmail) {
        showToast('Hãy chọn 1 email ở danh sách trước khi chạy Quick Step Trả lời / Chuyển tiếp.');
        return;
      }
      openComposeModal({ mode: act, email: state.currentEmail, quickStep: qs });
    } else {
      openComposeModal({ mode: 'new', quickStep: qs });
    }
  }

  function renderCqsQuickStepsList() {
    const box = document.getElementById('cqsQuickStepsList');
    box.replaceChildren();
    if (!state.quickSteps.length) {
      box.appendChild(mkEl('div', 'helper-text', 'Chưa có Quick Step nào.'));
      return;
    }

    const actionLabels = {
      compose: 'Soạn Mail Mới',
      reply_all: 'Reply All',
      reply: 'Reply',
      forward: 'Chuyển tiếp (Forward)',
    };

    for (const qs of state.quickSteps) {
      const card = mkEl('div', 'thread-msg-card');
      const hdr = mkEl('div', 'thread-msg-header');
      const left = mkEl('div', 'chip-row');
      left.appendChild(mkEl('strong', '', qs.title));
      left.appendChild(mkEl('span', 'chip chip-teal', actionLabels[qs.action_type] || qs.action_type));
      if (qs.contact_group_name) {
        left.appendChild(mkEl('span', 'chip chip-dept', `Nhóm: ${qs.contact_group_name}`));
      }

      const right = mkEl('div', 'chip-row');
      const btnRun = mkEl('button', 'btn btn-xs btn-primary', 'Bấm chạy ngay');
      btnRun.type = 'button';
      btnRun.addEventListener('click', () => {
        document.getElementById('contactsQuickStepsDialog').close();
        runQuickStepAction(qs);
      });

      const btnDel = mkEl('button', 'btn btn-xs', 'Xóa');
      btnDel.type = 'button';
      btnDel.addEventListener('click', async () => {
        await api(`/api/quick-steps/${qs.id}`, { method: 'DELETE' });
        await loadContactsGroupsAndQuickSteps();
        renderCqsQuickStepsList();
        showToast(`Đã xóa Quick Step "${qs.title}".`);
      });

      right.append(btnRun, btnDel);
      hdr.append(left, right);
      card.appendChild(hdr);

      const previewParts = [];
      if ((qs.to_emails || []).length) previewParts.push(`Đến: ${qs.to_emails.join('; ')}`);
      if (qs.subject_template) previewParts.push(`Tiêu đề: ${qs.subject_template}`);
      if (qs.body_template) previewParts.push(`Mẫu: ${qs.body_template.slice(0, 140)}`);
      if (previewParts.length) {
        card.appendChild(mkEl('div', 'helper-text', previewParts.join(' • ')));
      }
      box.appendChild(card);
    }
  }

  function renderCqsContactsList() {
    const q = document.getElementById('cqsContactSearchInput').value.trim().toLowerCase();
    const etype = document.getElementById('cqsContactTypeFilter').value;
    const box = document.getElementById('cqsContactsList');
    box.replaceChildren();

    const filtered = state.contacts.filter((c) => {
      if (etype && (c.entity_type || 'customer') !== etype) return false;
      if (!q) return true;
      return (
        c.email.toLowerCase().includes(q) ||
        String(c.name || '').toLowerCase().includes(q) ||
        String(c.company_name || '').toLowerCase().includes(q) ||
        String(c.department || '').toLowerCase().includes(q)
      );
    });

    if (!filtered.length) {
      box.appendChild(mkEl('div', 'helper-text', 'Không tìm thấy liên hệ khớp bộ lọc.'));
      return;
    }

    for (const c of filtered.slice(0, 150)) {
      const card = mkEl('div', 'thread-msg-card');
      const hdr = mkEl('div', 'thread-msg-header');
      const left = mkEl('div', 'chip-row');
      const label = c.name && c.name !== c.email ? `${c.name} <${c.email}>` : c.email;
      left.appendChild(mkEl('strong', '', label));
      left.appendChild(
        mkEl(
          'span',
          formatEntityBadgeClass(c.entity_type),
          c.company_name
            ? formatEntityBadgeText(c.company_name, c.entity_type)
            : entityTypeLabel(c.entity_type)
        )
      );
      if (c.department) left.appendChild(mkEl('span', 'chip chip-dept', c.department));

      const right = mkEl('div', 'chip-row');
      const btnMail = mkEl('button', 'btn btn-xs btn-primary', 'Gửi Mail');
      btnMail.type = 'button';
      btnMail.addEventListener('click', () => {
        document.getElementById('contactsQuickStepsDialog').close();
        openComposeModal({ mode: 'new' });
        document.getElementById('composeToInput').value = c.email;
        document.getElementById('composeSubjectInput').focus();
      });

      const btnRule = mkEl('button', 'btn btn-xs', 'Chia Bộ phận');
      btnRule.type = 'button';
      btnRule.addEventListener('click', async () => {
        document.getElementById('contactsQuickStepsDialog').close();
        await populateCustomerDialog(c.customer_id || state.customerId);
        document.getElementById('ruleTypeSelect').value = 'email';
        document.getElementById('ruleValueInput').value = c.email;
        document.getElementById('ruleDeptInput').value = c.department || '';
        document.getElementById('customerDialog').showModal();
        document.getElementById('ruleDeptInput').focus();
      });

      right.append(btnMail, btnRule);
      hdr.append(left, right);
      card.appendChild(hdr);
      box.appendChild(card);
    }
  }

  function renderAllCqsPanels() {
    renderCqsGroupsList();
    renderCqsQuickStepsList();
    renderCqsContactsList();
  }

  document.getElementById('btnOpenContactsQuickSteps').addEventListener('click', async () => {
    await loadContactsGroupsAndQuickSteps();
    renderAllCqsPanels();
    document.getElementById('contactsQuickStepsDialog').showModal();
  });

  document.getElementById('cqsContactSearchInput').addEventListener('input', renderCqsContactsList);
  document.getElementById('cqsContactTypeFilter').addEventListener('change', renderCqsContactsList);

  document.getElementById('btnSyncOutlookFast').addEventListener('click', async () => {
    const btn = document.getElementById('btnSyncOutlookFast');
    btn.disabled = true;
    try {
      const res = await api('/api/outlook/sync-contacts-quicksteps', {
        method: 'POST',
        json: { read_outlook_members: false },
      });
      await loadContactsGroupsAndQuickSteps();
      renderAllCqsPanels();
      showToast(
        `Đã đồng bộ nhanh ${res.outlook_groups_found || 0} Nhóm Contact, ${res.outlook_quick_steps_found || 0} Quick Step & ${res.contacts_count || 0} liên hệ!`
      );
    } catch (err) {
      showToast(`Lỗi đồng bộ: ${err.message}`);
    } finally {
      btn.disabled = false;
    }
  });

  document.getElementById('btnSyncOutlookDeepMembers').addEventListener('click', async () => {
    const btn = document.getElementById('btnSyncOutlookDeepMembers');
    btn.disabled = true;
    showToast('Đang nạp thành viên các Contact Group từ Outlook (Nếu Outlook hỏi, hãy chọn Allow access for 1 minute)...');
    try {
      const res = await api('/api/outlook/sync-contacts-quicksteps', {
        method: 'POST',
        json: { read_outlook_members: true },
      });
      await loadContactsGroupsAndQuickSteps();
      renderAllCqsPanels();
      showToast(
        `Đã nạp chi tiết thành viên cho ${res.outlook_groups_with_members || 0}/${res.outlook_groups_found || 0} Nhóm Contact từ Outlook!`
      );
    } catch (err) {
      showToast(`Lỗi đọc thành viên từ Outlook: ${err.message}`);
    } finally {
      btn.disabled = false;
    }
  });

  document.getElementById('btnSaveContactGroup').addEventListener('click', async () => {
    const gname = document.getElementById('grpNameInput').value.trim();
    const dept = document.getElementById('grpDeptInput').value.trim();
    const toList = parseEmailTokens(document.getElementById('grpToEmailsInput').value);
    const ccList = parseEmailTokens(document.getElementById('grpCcEmailsInput').value);
    const editId = document.getElementById('grpEditId').value.trim();
    if (!gname) {
      showToast('Vui lòng nhập Tên Nhóm Contact.');
      return;
    }
    const members = [
      ...toList.map((e) => ({ email: e, role: 'to' })),
      ...ccList.map((e) => ({ email: e, role: 'cc' })),
    ];
    await api('/api/contact-groups', {
      method: 'POST',
      json: {
        id: editId ? Number(editId) : null,
        group_name: gname,
        department: dept,
        members,
      },
    });
    document.getElementById('grpEditId').value = '';
    document.getElementById('grpNameInput').value = '';
    document.getElementById('grpDeptInput').value = '';
    document.getElementById('grpToEmailsInput').value = '';
    document.getElementById('grpCcEmailsInput').value = '';
    await loadContactsGroupsAndQuickSteps();
    renderCqsGroupsList();
    showToast(`Đã lưu Nhóm Contact "${gname}" (${members.length} thành viên).`);
  });

  document.getElementById('btnSaveQuickStep').addEventListener('click', async () => {
    const title = document.getElementById('qsTitleInput').value.trim();
    if (!title) {
      showToast('Vui lòng nhập Tên Quick Step.');
      return;
    }
    const actType = document.getElementById('qsActionTypeSelect').value;
    const grpVal = document.getElementById('qsGroupSelect').value;
    const toExtra = parseEmailTokens(document.getElementById('qsToInput').value);
    const subj = document.getElementById('qsSubjectInput').value.trim();
    const body = document.getElementById('qsBodyInput').value;

    await api('/api/quick-steps', {
      method: 'POST',
      json: {
        title,
        action_type: actType,
        contact_group_id: grpVal ? Number(grpVal) : null,
        to_emails: toExtra,
        subject_template: subj,
        body_template: body,
      },
    });
    document.getElementById('qsTitleInput').value = '';
    document.getElementById('qsToInput').value = '';
    document.getElementById('qsSubjectInput').value = '';
    document.getElementById('qsBodyInput').value = '';
    await loadContactsGroupsAndQuickSteps();
    renderCqsQuickStepsList();
    showToast(`Đã lưu Quick Step "${title}".`);
  });

  // Daily Briefing
  document.getElementById('btnDailyBriefing').addEventListener('click', async () => {
    const data = await api('/api/briefing');
    const body = document.getElementById('briefingDialogBody');
    body.replaceChildren();

    const c = data.counts || {};
    const stats = mkEl('div', 'connector-cards');
    const addStat = (label, val, cls = '') => {
      const card = mkEl('div', 'card');
      const num = mkEl('div', cls, String(val));
      num.style.cssText = 'font-size:22px;font-weight:800;';
      card.append(num, mkEl('div', 'helper-text', label));
      stats.appendChild(card);
    };
    addStat('Tổng Email đang quản lý', c.total_emails || 0);
    addStat('Khách gửi chưa trả lời', c.unreplied || 0);
    addStat('Việc đang mở / Quá hạn', `${c.open_tasks || 0} (${c.overdue_tasks || 0} quá hạn)`);
    addStat('Chờ khách phản hồi (Follow-up)', c.waiting_reply || 0);
    body.appendChild(stats);

    const hOver = mkEl('h3', 'card-title', `Việc quá hạn & sắp đến hạn (${(data.overdue_tasks || []).length + (data.upcoming_tasks || []).length})`);
    hOver.style.margin = '16px 0 8px';
    body.appendChild(hOver);
    for (const t of [...(data.overdue_tasks || []), ...(data.upcoming_tasks || [])].slice(0, 10)) {
      const row = mkEl('div', 'task-item-card');
      row.append(
        mkEl('strong', '', `${t.customer_name ? '[' + t.customer_name + '] ' : ''}${t.title}`),
        mkEl('span', 'helper-text', fmtDate(t.due_at))
      );
      body.appendChild(row);
    }

    document.getElementById('briefingDialog').showModal();
  });

  document.getElementById('btnTestPopupFromBriefing').addEventListener('click', async () => {
    await api('/api/reminders/test-popup', { method: 'POST' });
    showToast('Đã kích hoạt thử cửa sổ Nhắc hẹn nổi!');
  });

  // Settings & Model Auto-Detection
  document.getElementById('btnThemeToggle').addEventListener('click', async () => {
    const next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
    applyTheme(next);
    await api('/api/settings', { method: 'PUT', json: { theme: next } });
  });

  document.getElementById('btnOpenSettings').addEventListener('click', async () => {
    const res = await api('/api/settings');
    const s = res.settings;
    state.settings = s;
    document.getElementById('setAiProvider').value = s.ai_provider || 'gemini';
    document.getElementById('setAiModel').value = s.ai_model || 'gemini-helium';
    document.getElementById('setMaskedKey').textContent = s.masked_api_key || 'chưa đặt';
    document.getElementById('setAiApiKey').value = '';
    document.getElementById('setAiBaseUrl').value = s.ai_base_url || 'http://localhost:3001/v1';
    document.getElementById('setMyEmails').value = (s.my_emails || []).join(', ');
    document.getElementById('setInternalDomains').value = (s.internal_domains || []).join(', ');
    document.getElementById('setSlaHours').value = s.default_sla_reply_hours ?? 4;
    document.getElementById('setFollowupHours').value = s.default_followup_hours ?? 24;
    document.getElementById('setWorkStart').value = s.work_start_time || '08:00';
    document.getElementById('setWorkEnd').value = s.work_end_time || '17:30';
    document.getElementById('setHydrationDays').value = s.detail_hydration_days ?? 90;
    document.getElementById('setAiScanDays').value = s.ai_scan_days ?? 7;
    document.getElementById('setUseBusinessHours').checked = Boolean(s.use_business_hours);
    document.getElementById('setAlertOnCc').checked = Boolean(s.alert_on_cc);
    document.getElementById('setReminderSound').checked = Boolean(s.reminder_sound_enabled);
    document.getElementById('setMinimizeToTray').checked = Boolean(s.minimize_to_tray_on_close);
    document.getElementById('setClassicNoPopupMode').checked = Boolean(s.classic_com_no_popup_mode);
    document.getElementById('settingsDialog').showModal();
  });

  document.getElementById('btnReopenOnboarding').addEventListener('click', () => {
    document.getElementById('settingsDialog').close();
    document.getElementById('onboardingDialog').showModal();
  });

  document.getElementById('btnAutoDetectModel').addEventListener('click', async () => {
    const logEl = document.getElementById('modelDetectLog');
    logEl.textContent = 'Đang kiểm tra danh sách model và hạn mức thực tế...';
    const res = await api('/api/ai/detect-best-model', {
      method: 'POST',
      json: {
        ai_provider: document.getElementById('setAiProvider').value,
        ai_api_key: document.getElementById('setAiApiKey').value.trim(),
        ai_base_url: document.getElementById('setAiBaseUrl').value.trim(),
      },
    });
    if (res.ok && res.selected_model) {
      document.getElementById('setAiModel').value = res.selected_model;
      logEl.textContent = `Đã chọn model mạnh nhất hoạt động tốt: ${res.selected_model}`;
    } else {
      logEl.textContent = `Không dò được tự động: ${res.error || 'Vui lòng kiểm tra API Key'}`;
    }
  });

  document.getElementById('btnSaveSettings').addEventListener('click', async () => {
    await api('/api/settings', {
      method: 'PUT',
      json: {
        ai_provider: document.getElementById('setAiProvider').value,
        ai_model: document.getElementById('setAiModel').value.trim(),
        ai_api_key: document.getElementById('setAiApiKey').value.trim(),
        ai_base_url: document.getElementById('setAiBaseUrl').value.trim(),
        my_emails: document.getElementById('setMyEmails').value.split(',').map((s) => s.trim()).filter(Boolean),
        internal_domains: document.getElementById('setInternalDomains').value.split(',').map((s) => s.trim()).filter(Boolean),
        default_sla_reply_hours: Number(document.getElementById('setSlaHours').value || 4),
        default_followup_hours: Number(document.getElementById('setFollowupHours').value || 24),
        work_start_time: document.getElementById('setWorkStart').value.trim() || '08:00',
        work_end_time: document.getElementById('setWorkEnd').value.trim() || '17:30',
        detail_hydration_days: Number(document.getElementById('setHydrationDays').value || 90),
        ai_scan_days: Number(document.getElementById('setAiScanDays').value || 7),
        use_business_hours: document.getElementById('setUseBusinessHours').checked,
        alert_on_cc: document.getElementById('setAlertOnCc').checked,
        reminder_sound_enabled: document.getElementById('setReminderSound').checked,
        minimize_to_tray_on_close: document.getElementById('setMinimizeToTray').checked,
        classic_com_no_popup_mode: document.getElementById('setClassicNoPopupMode').checked,
      },
    });
    document.getElementById('settingsDialog').close();
    showToast('Đã lưu cài đặt hệ thống.');
    await refreshAll();
  });

  document.getElementById('btnTestReminderPopup').addEventListener('click', async () => {
    await api('/api/reminders/test-popup', { method: 'POST' });
    showToast('Đã gửi tín hiệu bật cửa sổ Nhắc hẹn nổi.');
  });

  document.getElementById('btnResetProfile').addEventListener('click', async () => {
    if (!confirm('Xóa toàn bộ dữ liệu chỉ mục cục bộ trên máy này để thiết lập người dùng mới? (Hộp thư Outlook gốc không bị ảnh hưởng)')) {
      return;
    }
    await api('/api/profile/reset', { method: 'POST' });
    location.reload();
  });

  async function openQuickImapModal() {
    const settingsDlg = document.getElementById('settingsDialog');
    if (settingsDlg && settingsDlg.open) settingsDlg.close();

    document.getElementById('qImapStatusMsg').textContent = 'Đang tự động nhận diện máy chủ mail từ cấu hình máy...';
    document.getElementById('qImapPassword').value = '';
    document.getElementById('quickImapDialog').showModal();

    try {
      const disc = await api('/api/connectors/discover-imap', { method: 'POST', json: {} });
      if (disc.email_address) document.getElementById('qImapEmail').value = disc.email_address;
      else if ((state.settings.my_emails || []).length) document.getElementById('qImapEmail').value = state.settings.my_emails[0];
      if (disc.host) {
        document.getElementById('qImapHost').value = disc.host;
        document.getElementById('qImapPort').value = String(disc.port || 993);
        document.getElementById('qImapStatusMsg').textContent =
          `Đã tìm thấy máy chủ: ${disc.host}:${disc.port || 993} (SSL). Bạn chỉ cần nhập mật khẩu bên trên.`;
      } else {
        document.getElementById('qImapStatusMsg').textContent = 'Vui lòng kiểm tra địa chỉ máy chủ IMAP và nhập mật khẩu.';
      }
      document.getElementById('qImapPassword').focus();
    } catch (err) {
      document.getElementById('qImapStatusMsg').textContent = '';
    }
  }

  let qImapLookupTimer = null;
  document.getElementById('qImapEmail').addEventListener('input', (e) => {
    clearTimeout(qImapLookupTimer);
    const val = e.target.value.trim();
    if (!val.includes('@')) return;
    qImapLookupTimer = setTimeout(async () => {
      try {
        const disc = await api('/api/connectors/discover-imap', { method: 'POST', json: { email_address: val } });
        if (disc.host) {
          document.getElementById('qImapHost').value = disc.host;
          document.getElementById('qImapPort').value = String(disc.port || 993);
        }
      } catch (_e) {
        // Ignore
      }
    }, 350);
  });

  document.getElementById('btnQuickSwitchImap').addEventListener('click', openQuickImapModal);
  document.getElementById('btnOpenQuickImapFromSettings').addEventListener('click', openQuickImapModal);

  document.getElementById('btnKeepSilentClassicMode').addEventListener('click', async () => {
    await api('/api/connectors/enable-no-popup-mode', { method: 'POST' });
    state.dismissedOomBanner = true;
    document.getElementById('oomGuardBanner').classList.add('hidden');
    document.getElementById('quickImapDialog').close();
    showToast('Đã khóa Chế độ Êm — App sẽ không gọi vùng gây bật bảng xác nhận Outlook.');
  });

  document.getElementById('btnConfirmQuickImap').addEventListener('click', async () => {
    const emailAddr = document.getElementById('qImapEmail').value.trim();
    const host = document.getElementById('qImapHost').value.trim();
    const port = Number(document.getElementById('qImapPort').value || 993);
    const password = document.getElementById('qImapPassword').value;
    const msgEl = document.getElementById('qImapStatusMsg');

    if (!emailAddr || !host || !password) {
      msgEl.textContent = 'Vui lòng nhập đầy đủ Email, Máy chủ IMAP và Mật khẩu.';
      return;
    }

    const btn = document.getElementById('btnConfirmQuickImap');
    btn.disabled = true;
    msgEl.textContent = `Đang kiểm tra đăng nhập SSL tới ${host}:${port}...`;
    try {
      const testRes = await api('/api/connectors/test', {
        method: 'POST',
        json: {
          connector_type: 'imap_direct',
          host,
          port,
          use_ssl: port === 993,
          email_address: emailAddr,
          password,
        },
      });
      if (!testRes.ok) {
        msgEl.textContent = testRes.message || 'Đăng nhập thất bại. Vui lòng kiểm tra lại mật khẩu.';
        return;
      }

      msgEl.textContent = 'Đăng nhập thành công! Đang chuyển sang đồng bộ trực tiếp không qua COM...';
      const curEmails = Array.from(new Set([...(state.settings.my_emails || []), emailAddr.toLowerCase()]));
      const curDoms = Array.from(new Set([...(state.settings.internal_domains || []), ...(testRes.detected_domains || [])]));

      await api('/api/onboarding/complete', {
        method: 'POST',
        json: {
          connector_type: 'imap_direct',
          account_name: `IMAP Trực tiếp (${emailAddr})`,
          host,
          port,
          use_ssl: port === 993,
          email_address: emailAddr,
          password,
          selected_folders: [],
          my_emails: curEmails,
          internal_domains: curDoms,
          run_initial_sync: true,
        },
      });

      document.getElementById('oomGuardBanner').classList.add('hidden');
      document.getElementById('quickImapDialog').close();
      showToast('Đã chuyển sang Kết nối Trực tiếp IMAP! Từ nay đồng bộ 100% không còn bảng xác nhận Outlook.');
      await refreshAll();
    } catch (err) {
      msgEl.textContent = `Lỗi kết nối: ${err.message}`;
    } finally {
      btn.disabled = false;
    }
  });

  document.getElementById('btnDismissOomBanner').addEventListener('click', async () => {
    state.dismissedOomBanner = true;
    await api('/api/connectors/enable-no-popup-mode', { method: 'POST' });
    document.getElementById('oomGuardBanner').classList.add('hidden');
  });

  // ---------------- Bootstrap & SSE Live Stream ----------------
  async function refreshAll(preserveSelection = false) {
    clearEmailDetailCache();
    const [envRes, setRes, tplRes, healthRes] = await Promise.all([
      api('/api/environment'),
      api('/api/settings'),
      api('/api/templates'),
      api('/api/health'),
    ]);

    state.environment = envRes.environment || {};
    state.settings = setRes.settings || {};
    state.templates = tplRes.templates || [];
    applyTheme(state.settings.theme || 'light');

    const tplSel = document.getElementById('templateSelect');
    tplSel.replaceChildren(mkEl('option', '', '-- Chèn mẫu câu nhanh --'));
    tplSel.firstChild.value = '';
    for (const t of state.templates) {
      const o = mkEl('option', '', t.title);
      o.value = String(t.id);
      tplSel.appendChild(o);
    }

    const allAccs = envRes.accounts || [];
    const enabledAccs = allAccs.filter((a) => a.enabled);
    const displayAccs = enabledAccs.length ? enabledAccs : allAccs;
    if (displayAccs.length) {
      const label = displayAccs.map((a) => a.account_name).join(' + ');
      const syncTime = healthRes.last_sync_at ? ` • ${fmtDate(healthRes.last_sync_at)}` : '';
      document.getElementById('connectionStatusText').textContent = `${label}${syncTime}`;
    } else {
      document.getElementById('connectionStatusText').textContent = 'Chưa thiết lập hộp thư';
    }

    if (healthRes.app_version) {
      state.appVersion = String(healthRes.app_version);
      const verBadge = document.getElementById('appVersionBadge');
      if (verBadge) verBadge.textContent = `v${state.appVersion}`;
    }

    if (healthRes.oom_guarded && !state.dismissedOomBanner) {
      document.getElementById('oomGuardBanner').classList.remove('hidden');
    } else if (!healthRes.oom_guarded) {
      document.getElementById('oomGuardBanner').classList.add('hidden');
    }

    updateCounts(healthRes.counts);
    await loadCustomers();
    await loadContactsGroupsAndQuickSteps();
    await refreshCenterPane(preserveSelection);

    if (!envRes.onboarding_completed) {
      document.getElementById('envDetectSummary').textContent = state.environment.summary || '';
      const rec = state.environment.recommended_connector || 'classic_com';
      setOnboardingConnector(rec);
      document.getElementById('onboardingDialog').showModal();
      if (rec === 'classic_com') {
        setTimeout(() => document.getElementById('btnProbeAndLoadFolders').click(), 250);
      }
    }
  }

  function connectSse() {
    const es = new EventSource('/api/events');
    es.addEventListener('sync_started', () => {
      document.getElementById('connectionStatusText').textContent = 'Đang đồng bộ & phân tích mail...';
    });
    es.addEventListener('sync_completed', async (e) => {
      const d = JSON.parse(e.data || '{}');
      if (d.oom_guarded && !state.dismissedOomBanner) document.getElementById('oomGuardBanner').classList.remove('hidden');
      const changed = (d.headers_synced || 0) > 0 || (d.details_hydrated || 0) > 0 || (d.analyzed_count || 0) > 0;
      if (state.isSearching || searchTimer !== null) {
        if (d.synced_at) {
          const curTxt = document.getElementById('connectionStatusText').textContent || '';
          const baseName = curTxt.includes('•') ? curTxt.split('•')[0].trim() : 'Đã đồng bộ';
          document.getElementById('connectionStatusText').textContent = `${baseName} • ${fmtDate(d.synced_at)}`;
        }
        return;
      }
      if (!changed) {
        try {
          const h = await api('/api/health');
          updateCounts(h.counts);
          if (h.last_sync_at) {
            const curTxt = document.getElementById('connectionStatusText').textContent || '';
            if (curTxt.startsWith('Đang đồng bộ')) {
              await refreshAll(true);
            }
          }
        } catch (_err) {}
        return;
      }
      const hasChecked = state.checkedEmailIds.size > 0 || state.checkedGalleryAttIds.size > 0;
      await refreshAll(hasChecked);
    });
    es.addEventListener('counts_updated', (e) => {
      updateCounts(JSON.parse(e.data || '{}'));
      loadCustomers();
    });
    es.addEventListener('focus_email', (e) => {
      const d = JSON.parse(e.data || '{}');
      if (d.email_id) selectEmail(Number(d.email_id));
    });
    es.addEventListener('reminder_due', (e) => {
      const d = JSON.parse(e.data || '{}');
      const cnt = (d.items || []).length;
      if (cnt > 0) showToast(`⏰ Có ${cnt} nhắc hẹn / công việc đã tới giờ!`);
    });
    es.addEventListener('update_progress', (e) => {
      const st = JSON.parse(e.data || '{}');
      applyUpdateProgressToUi(st);
    });
    es.addEventListener('import_progress', (e) => {
      const st = JSON.parse(e.data || '{}');
      applyLocalImportProgressToUi(st);
    });
  }

  // ---------------- Minimal Direct 1-Click Self-Updater (GitHub Releases) ----------------
  function applyReleaseCheckToUi(info, announceToast = false) {
    state.latestReleaseInfo = info;
    const banner = document.getElementById('updStatusBanner');
    const btnStart = document.getElementById('btnStartSelfUpdate');
    const topBtn = document.getElementById('btnCheckAppUpdate');
    const topTxt = document.getElementById('btnCheckAppUpdateText');
    const topDot = document.getElementById('updateAvailableDot');

    const hasNew = Boolean(info && info.update_available);
    const curVer = (info && info.current_version) || state.appVersion;
    const latVer = (info && info.latest_version) || curVer;

    if (topBtn) {
      topBtn.classList.toggle('has-update', hasNew);
      topBtn.title = hasNew
        ? `Đã có phiên bản mới v${latVer} — Bấm để cập nhật trực tiếp!`
        : `Đang dùng bản mới nhất (v${curVer}) — Bấm để kiểm tra cập nhật`;
    }
    if (topDot) topDot.classList.toggle('hidden', !hasNew);
    if (topTxt) topTxt.textContent = 'Cập nhật';

    if (banner) {
      banner.classList.toggle('has-new', hasNew);
      banner.classList.toggle('is-uptodate', !hasNew);
      banner.textContent = hasNew
        ? `Đã có phiên bản mới v${latVer} (đang dùng v${curVer}).`
        : `Bạn đang dùng phiên bản mới nhất (v${curVer}).`;
    }

    if (btnStart) {
      btnStart.classList.toggle('hidden', !hasNew);
      btnStart.disabled = !hasNew;
      btnStart.textContent = `Cập nhật ngay lên v${latVer}`;
    }

    if (announceToast && hasNew) {
      showToast(`Đã có phiên bản mới v${latVer} — bấm nút "Cập nhật" trên thanh công cụ để nâng cấp ngay.`);
    }
  }

  function applyUpdateProgressToUi(st) {
    if (!st || !st.phase) return;
    const progWrap = document.getElementById('updProgressWrap');
    const progText = document.getElementById('updProgressText');
    const progPct = document.getElementById('updProgressPct');
    const progFill = document.getElementById('updProgressFill');
    const btnStart = document.getElementById('btnStartSelfUpdate');
    const banner = document.getElementById('updStatusBanner');

    const activePhases = ['checking', 'downloading', 'verifying', 'launching_installer', 'done'];
    const isBusy = activePhases.includes(st.phase);
    if (progWrap) progWrap.classList.toggle('hidden', st.phase === 'idle');
    if (progText) progText.textContent = st.message || 'Đang cập nhật...';
    const pct = Math.max(0, Math.min(100, Number(st.progress_pct || 0)));
    if (progPct) progPct.textContent = `${pct}%`;
    if (progFill) {
      if ('value' in progFill) progFill.value = pct;
      else progFill.style.width = `${pct}%`;
    }

    if (btnStart) btnStart.disabled = isBusy;

    if (st.phase === 'error') {
      if (banner) {
        banner.classList.remove('has-new', 'is-uptodate');
        banner.textContent = st.message || `Lỗi cập nhật: ${st.error || 'Không xác định'}`;
      }
      if (btnStart) {
        btnStart.classList.remove('hidden');
        btnStart.disabled = false;
        btnStart.textContent = 'Thử lại cập nhật';
      }
      stopUpdatePolling();
    } else if (st.phase === 'launching_installer' || st.phase === 'done') {
      if (banner) {
        banner.classList.remove('has-new');
        banner.classList.add('is-uptodate');
        banner.textContent = st.message || 'Đã tải xong! Ứng dụng đang tự nâng cấp và khởi động lại...';
      }
      if (btnStart) btnStart.classList.add('hidden');
      stopUpdatePolling();
    }
  }

  function stopUpdatePolling() {
    if (state.updatePollTimer) {
      clearInterval(state.updatePollTimer);
      state.updatePollTimer = null;
    }
  }

  async function startDirectSelfUpdate(info = null) {
    const dlg = document.getElementById('updateDialog');
    const settingsDlg = document.getElementById('settingsDialog');
    if (settingsDlg && settingsDlg.open) settingsDlg.close();

    const targetVer = (info && info.latest_version) || (state.latestReleaseInfo && state.latestReleaseInfo.latest_version) || '';
    const banner = document.getElementById('updStatusBanner');
    if (banner) {
      banner.classList.add('has-new');
      banner.classList.remove('is-uptodate');
      banner.textContent = targetVer
        ? `Đang cập nhật trực tiếp lên phiên bản mới v${targetVer}...`
        : 'Đang tải và cài đặt phiên bản mới...';
    }
    const btnStart = document.getElementById('btnStartSelfUpdate');
    if (btnStart) btnStart.classList.add('hidden');
    document.getElementById('updProgressWrap').classList.remove('hidden');
    if (dlg && !dlg.open) dlg.showModal();

    try {
      const st = await api('/api/update/install', {
        method: 'POST',
        json: { force: false },
      });
      applyUpdateProgressToUi(st);
      stopUpdatePolling();
      state.updatePollTimer = setInterval(async () => {
        try {
          const cur = await api('/api/update/status');
          applyUpdateProgressToUi(cur);
        } catch {
          stopUpdatePolling();
        }
      }, 350);
    } catch (err) {
      if (btnStart) {
        btnStart.classList.remove('hidden');
        btnStart.disabled = false;
      }
      if (banner) banner.textContent = `Không thể cập nhật: ${err.message}`;
    }
  }

  async function checkLatestUpdateInteractive(triggerAction = true) {
    const settingsDlg = document.getElementById('settingsDialog');
    if (triggerAction && settingsDlg && settingsDlg.open) {
      settingsDlg.close();
    }
    if (triggerAction && state.latestReleaseInfo && state.latestReleaseInfo.update_available) {
      await startDirectSelfUpdate(state.latestReleaseInfo);
      return;
    }
    try {
      if (triggerAction) showToast('Đang kiểm tra phiên bản mới...');
      const info = await api('/api/update/check');
      applyReleaseCheckToUi(info, !triggerAction);
      if (!triggerAction) return;
      if (info.update_available) {
        await startDirectSelfUpdate(info);
      } else {
        showToast(`Bạn đang sử dụng phiên bản mới nhất (v${info.current_version || state.appVersion}).`);
      }
    } catch (err) {
      if (triggerAction) {
        showToast(`Không thể kiểm tra bản mới: ${err.message}`);
      }
    }
  }

  document.getElementById('btnCheckAppUpdate').addEventListener('click', () => {
    checkLatestUpdateInteractive(true);
  });

  document.getElementById('btnOpenUpdateFromSettings').addEventListener('click', () => {
    checkLatestUpdateInteractive(true);
  });

  document.getElementById('btnStartSelfUpdate').addEventListener('click', () => {
    startDirectSelfUpdate(state.latestReleaseInfo);
  });

  refreshAll()
    .then(() => {
      connectSse();
      setTimeout(() => {
        checkLatestUpdateInteractive(false).catch(() => {});
      }, 3500);
    })
    .catch((err) => {
      console.error(err);
      showToast(`Lỗi khởi tạo giao diện: ${err.message}`);
    });
})();
