(() => {
  'use strict';

  const state = {
    view: 'all',
    customerId: null,
    customerName: '',
    searchQuery: '',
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

  function getExtBadgeLabel(att) {
    const rawExt = String(att.ext || '').replace(/^\./, '').toUpperCase();
    if (rawExt) return rawExt.slice(0, 4);
    const m = String(att.filename || '').match(/\.([a-z0-9]{2,5})$/i);
    return m ? m[1].toUpperCase().slice(0, 4) : 'FILE';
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
    setBadgeCount('cntAll', counts.total_emails);
    setBadgeCount('cntTasks', counts.open_tasks);
    setBadgeCount('cntUnreplied', counts.unreplied);
    setBadgeCount('cntWaiting', counts.waiting_reply);
    setBadgeCount('cntAppointments', counts.appointments);
    setBadgeCount('cntAttachments', counts.attachments);
    document.getElementById('cntCustomers').textContent = counts.customers ?? 0;
  }

  async function loadCustomers() {
    const data = await api('/api/customers');
    state.customers = data.customers || [];
    renderCustomerSidebar();
    renderCustomerContextBar();
  }

  function renderCustomerSidebar() {
    const q = document.getElementById('customerFilterInput').value.trim().toLowerCase();
    const wrap = document.getElementById('customerList');
    wrap.replaceChildren();

    for (const c of state.customers) {
      if (q && !c.display_name.toLowerCase().includes(q) && !(c.primary_domain || '').toLowerCase().includes(q)) {
        continue;
      }
      const btn = mkEl('button', 'nav-item customer-item' + (state.customerId === c.id ? ' active' : ''));
      btn.type = 'button';
      const domHint = c.primary_domain ? ` (@${c.primary_domain})` : '';
      btn.title = `${c.display_name}${domHint} — ${c.email_count || 0} mail` +
        (c.unreplied_count > 0 ? `, ${c.unreplied_count} chưa trả lời` : '') +
        (c.ignore_sla ? ' [Đã tắt nhắc SLA]' : '');

      const left = mkEl('span', 'nav-item-left');
      let dotCls = 'customer-dot';
      if (c.is_vip) dotCls += ' vip';
      else if (c.ignore_sla) dotCls += ' muted-sla';
      const dot = mkEl('span', dotCls);
      const nameSpan = mkEl('span', '', (c.is_vip ? '★ ' : '') + c.display_name);
      left.append(dot, nameSpan);

      const countsWrap = mkEl('span', 'customer-counts');
      if (c.unreplied_count > 0 && !c.ignore_sla) {
        const unrep = mkEl('span', 'cust-unreplied-pill', String(c.unreplied_count));
        unrep.title = `${c.unreplied_count} mail chưa trả lời`;
        countsWrap.appendChild(unrep);
      }
      countsWrap.appendChild(mkEl('span', 'cust-total-count', String(c.email_count || 0)));

      btn.append(left, countsWrap);
      btn.addEventListener('click', () => {
        state.customerId = c.id;
        state.customerName = c.display_name;
        if (state.view === 'internal') state.view = 'all';
        refreshNavigationHighlight();
        refreshCenterPane();
      });
      wrap.appendChild(btn);
    }
  }

  function renderCustomerContextBar() {
    const bar = document.getElementById('customerContextBar');
    if (!bar) return;
    if (state.customerId === null) {
      bar.classList.add('hidden');
      return;
    }
    const cust = state.customers.find((x) => x.id === state.customerId);
    if (!cust) {
      bar.classList.add('hidden');
      return;
    }
    bar.classList.remove('hidden');
    const meta = document.getElementById('customerContextMeta');
    meta.replaceChildren();
    const domText = cust.primary_domain ? `@${cust.primary_domain}` : 'Khách hàng';
    const statText = `${cust.email_count || 0} mail` +
      (cust.ignore_sla ? ' • Đã tắt báo Chưa trả lời' : (cust.unreplied_count > 0 ? ` • ${cust.unreplied_count} chưa rep` : ''));
    meta.append(mkEl('strong', '', domText), mkEl('span', '', statText));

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
  }

  function refreshNavigationHighlight() {
    for (const item of document.querySelectorAll('#smartNavList .nav-item')) {
      const isMatch = state.customerId === null && item.dataset.view === state.view;
      item.classList.toggle('active', isMatch);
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
    document.getElementById('selectAllWrap').classList.toggle('hidden', isTaskBoard);
    document.getElementById('emailFilterBar').classList.toggle('hidden', isAttGallery || isTaskBoard);
    document.getElementById('taskFilterBar').classList.toggle('hidden', !isTaskBoard);
    document.getElementById('attachmentFilterBar').classList.toggle('hidden', !isAttGallery);
    renderCustomerContextBar();

    const titles = {
      all: 'Tất cả Email',
      tasks_board: 'Bảng Việc & Nhắc Hẹn',
      unreplied: 'Khách Gửi Chưa Trả Lời',
      waiting_reply: 'Chờ Khách Phản Hồi',
      appointments: 'Lịch Hẹn & Cuộc Họp',
      attachments_gallery: 'Kho File Đính Kèm',
      internal: 'Email Nội Bộ Công Ty',
    };
    const baseTitle = titles[state.view] || 'Danh sách Email';
    document.getElementById('centerPaneTitle').textContent = state.customerId
      ? `${state.customerName} — ${baseTitle}`
      : baseTitle;

    if (isAttGallery) {
      await loadAndRenderAttachmentsGallery();
    } else if (isTaskBoard) {
      await loadAndRenderTasksBoard();
    } else {
      await loadAndRenderEmails();
    }
  }

  async function loadAndRenderEmails() {
    const params = new URLSearchParams({
      view: state.view,
      group_threads: state.groupThreads ? 'true' : 'false',
    });
    if (state.customerId) params.set('customer_id', String(state.customerId));
    if (state.searchQuery) params.set('q', state.searchQuery);
    if (state.dateFrom) params.set('date_from', state.dateFrom);
    if (state.dateTo) params.set('date_to', state.dateTo + 'T23:59:59');

    const data = await api(`/api/emails?${params.toString()}`);
    state.emails = data.emails || [];
    updateCounts(data.counts);
    renderEmailList();
  }

  function renderEmailList() {
    const box = document.getElementById('centerListContainer');
    box.replaceChildren();

    if (!state.emails.length) {
      const emp = mkEl('div', 'empty-state', 'Không có email nào khớp bộ lọc hiện tại.');
      box.appendChild(emp);
      return;
    }

    for (const em of state.emails) {
      const row = mkEl('div', 'mail-row' + (state.selectedEmailId === em.id ? ' selected' : ''));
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

      const body = mkEl('div', 'mail-row-body');
      const top = mkEl('div', 'mail-row-top');
      const senderLabel = em.direction === 'outbound'
        ? `Bạn → ${em.customer_name || 'Khách hàng'}`
        : (em.sender_name || em.sender_email || 'Không rõ người gửi');
      top.append(mkEl('div', 'mail-sender', senderLabel), mkEl('div', 'mail-time', fmtDate(em.received_at)));

      const subj = mkEl('div', 'mail-subject', em.subject || '(Không tiêu đề)');
      const sum = mkEl('div', 'mail-summary', em.ai_summary || em.preview_text || '');

      const chips = mkEl('div', 'chip-row');
      if ((em.thread_count || 1) > 1) {
        chips.appendChild(mkEl('span', 'chip chip-teal', `${em.thread_count} mail trong luồng`));
      }
      if (em.customer_name) chips.appendChild(mkEl('span', 'chip chip-teal', em.customer_name));
      if (em.reply_state === 'unreplied') chips.appendChild(mkEl('span', 'chip chip-urgent', 'Chưa trả lời'));
      else if (em.reply_state === 'waiting_reply') chips.appendChild(mkEl('span', 'chip chip-warn', 'Chờ khách rep'));
      else if (em.user_handled || em.reply_state === 'replied') chips.appendChild(mkEl('span', 'chip chip-ok', 'Đã xử lý'));
      else if (em.reply_state === 'teammate_replied') chips.appendChild(mkEl('span', 'chip chip-ok', 'Đồng nghiệp đã rep'));

      if (em.ai_priority === 'urgent') chips.appendChild(mkEl('span', 'chip chip-urgent', 'Khẩn'));
      if (em.real_attachment_count > 0 || em.has_attachments) {
        const attLbl = em.real_attachment_count > 0 ? `${em.real_attachment_count} file` : 'Đính kèm';
        chips.appendChild(mkEl('span', 'chip', attLbl));
      }

      body.append(top, subj, sum, chips);
      row.append(chk, body);
      row.addEventListener('click', () => selectEmail(em.id));
      box.appendChild(row);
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
      top.append(
        mkEl('div', 'mail-sender', t.customer_name || 'Công việc chung'),
        mkEl('div', 'mail-time', t.due_at ? `Hạn: ${fmtDate(t.due_at)}` : '')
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

    const data = await api(`/api/attachments?${params.toString()}`);
    state.attachmentsGallery = data.attachments || [];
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
      top.append(mkEl('div', 'mail-sender', a.customer_name), mkEl('div', 'mail-time', fmtBytes(a.size_bytes)));
      const fname = mkEl('div', 'mail-subject', a.filename);
      const subj = mkEl('div', 'mail-summary', `${fmtDate(a.email_received_at)} • ${a.email_subject || ''}`);
      body.append(top, fname, subj);
      row.append(chk, body);
      row.addEventListener('click', () => selectEmail(a.email_id));
      box.appendChild(row);
    }
  }

  function updateBatchBar() {
    const bar = document.getElementById('batchActionBar');
    const n = state.checkedEmailIds.size;
    bar.classList.toggle('hidden', n === 0);
    document.getElementById('batchCountLabel').textContent = `Đã chọn ${n} mail`;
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

    const curIdx = Math.max(0, threadList.findIndex((m) => m.id === em.id));
    if (threadList.length > 1) {
      document.getElementById('threadPositionLabel').textContent = `Luồng ${curIdx + 1}/${threadList.length}`;
      document.getElementById('btnPrevThreadMail').disabled = curIdx <= 0;
      document.getElementById('btnNextThreadMail').disabled = curIdx >= threadList.length - 1;

      const pillsWrap = document.getElementById('threadStepPills');
      pillsWrap.replaceChildren();
      threadList.forEach((m, idx) => {
        const who = m.direction === 'outbound'
          ? 'Bạn'
          : (m.sender_name || (m.sender_email || '').split('@')[0] || 'Mail');
        const shortWho = who.length > 14 ? who.slice(0, 13) + '…' : who;
        const pill = mkEl(
          'button',
          'thread-step-pill' + (m.id === em.id ? ' active' : ''),
          `#${idx + 1} ${shortWho} (${fmtDate(m.received_at).slice(-5)})`
        );
        pill.type = 'button';
        pill.title = `${m.sender_name || m.sender_email} • ${fmtDate(m.received_at)}\n${m.subject || ''}`;
        pill.addEventListener('click', () => selectEmail(m.id, 'mail'));
        pillsWrap.appendChild(pill);
      });
    }

    // Render full thread cards list in "Luồng mail" tab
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
      const bodyBox = mkEl('div', 'thread-msg-body', bodyPreview);
      card.append(hdr, bodyBox);
      cardsBox.appendChild(card);
    }
  }

  async function selectEmail(emailId, preferredTab = null) {
    const isSameEmail = state.selectedEmailId === emailId;
    state.selectedEmailId = emailId;
    if (['tasks_board', 'appointments'].includes(state.view)) {
      loadAndRenderTasksBoard();
    } else if (state.view !== 'attachments_gallery') {
      renderEmailList();
    }

    const data = await api(`/api/emails/${emailId}?hydrate=true`);
    const em = data.email;
    state.currentEmail = em;
    state.checkedDetailAttIds.clear();

    document.getElementById('detailEmptyState').classList.add('hidden');
    document.getElementById('detailContentWrap').classList.remove('hidden');
    setDetailTab(preferredTab || (isSameEmail ? state.detailTab : 'mail'));

    const subjEl = document.getElementById('detailSubject');
    subjEl.textContent = em.subject || '(Không tiêu đề)';
    subjEl.title = em.subject || '';

    // Badges
    const badges = document.getElementById('detailBadges');
    badges.replaceChildren();
    if (em.customer_name) badges.appendChild(mkEl('span', 'chip chip-teal', em.customer_name));
    else if (em.direction === 'internal') badges.appendChild(mkEl('span', 'chip', 'Nội bộ công ty'));
    if (em.reply_state === 'unreplied') badges.appendChild(mkEl('span', 'chip chip-urgent', 'Chưa trả lời khách'));
    if (em.reply_state === 'waiting_reply') badges.appendChild(mkEl('span', 'chip chip-warn', 'Chờ khách phản hồi'));
    if (em.reply_state === 'replied') badges.appendChild(mkEl('span', 'chip chip-ok', 'Đã phản hồi'));
    if (em.ai_priority === 'urgent') badges.appendChild(mkEl('span', 'chip chip-urgent', 'Khẩn cấp'));

    // Compact Meta + Collapsible Recipients
    const meta = document.getElementById('detailMetaGrid');
    meta.replaceChildren();

    const line1 = mkEl('div', 'meta-line');
    const senderWrap = mkEl('span');
    const senderDisplay = em.sender_name && em.sender_email && em.sender_name !== em.sender_email
      ? `${em.sender_name} <${em.sender_email}>`
      : (em.sender_email || em.sender_name || 'Không rõ');
    senderWrap.append(mkEl('strong', '', 'Từ: '), document.createTextNode(senderDisplay));
    line1.append(senderWrap, mkEl('span', 'mail-time', fmtDate(em.received_at)));
    meta.appendChild(line1);

    const toList = ((em.recipients || {}).to || []).map((r) => r.email || r.name).filter(Boolean);
    const ccList = ((em.recipients || {}).cc || []).map((r) => r.email || r.name).filter(Boolean);
    const allRecips = [...toList, ...ccList];
    if (allRecips.length > 0) {
      const recLine = mkEl('div', 'meta-recips-line');
      const shortPreview = allRecips.slice(0, 2).join(', ');
      recLine.append(mkEl('strong', '', 'Đến: '), mkEl('span', '', shortPreview));

      if (allRecips.length > 2 || ccList.length > 0) {
        const extraCount = Math.max(0, allRecips.length - 2);
        const btnLabel = extraCount > 0
          ? `+${extraCount} người nhận${ccList.length ? ' / CC' : ''} ▾`
          : `Xem CC (${ccList.length}) ▾`;
        const expandBtn = mkEl('button', 'meta-expand-btn', btnLabel);
        expandBtn.type = 'button';
        const fullBox = mkEl('div', 'meta-full-recips hidden');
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
        expandBtn.addEventListener('click', () => {
          const isHidden = fullBox.classList.toggle('hidden');
          expandBtn.textContent = isHidden ? btnLabel : 'Thu gọn ▴';
        });
        recLine.appendChild(expandBtn);
        meta.append(recLine, fullBox);
      } else {
        meta.appendChild(recLine);
      }
    }

    // AI Summary & Clickable Reference Chips
    document.getElementById('detailAiSummary').textContent =
      em.ai_summary || em.preview_text || 'Bấm "Phân tích lại" để trích xuất tóm tắt & đầu việc cho email này.';
    const refsRow = document.getElementById('detailRefsRow');
    refsRow.replaceChildren();
    for (const refCode of em.extracted_refs || []) {
      const chip = mkEl('button', 'chip chip-teal', refCode);
      chip.type = 'button';
      chip.title = `Tìm mọi email liên quan mã ${refCode}`;
      chip.addEventListener('click', () => {
        document.getElementById('globalSearchInput').value = refCode;
        state.searchQuery = refCode;
        state.customerId = null;
        state.customerName = '';
        state.view = 'all';
        refreshNavigationHighlight();
        refreshCenterPane();
      });
      refsRow.appendChild(chip);
    }

    // Attachments (Sorted: Documents first, then Images; 2-Column Grid in Files tab + 36px Strip in Mail tab)
    const nonNoiseAtts = (em.attachments || []).filter((a) => !a.is_inline_noise);
    const baseAtts = nonNoiseAtts.length ? nonNoiseAtts : (em.attachments || []);
    const sortedAtts = [...baseAtts].sort((a, b) => Number(isDocAttachment(b)) - Number(isDocAttachment(a)));
    state.currentDetailAttachments = sortedAtts;

    const docAtts = sortedAtts.filter(isDocAttachment);
    const imgAtts = sortedAtts.filter((a) => !isDocAttachment(a));
    document.getElementById('detailAttCount').textContent = String(sortedAtts.length);

    // Quick Attachment Strip inside Tab 1 (Mail)
    const quickStrip = document.getElementById('quickAttStrip');
    quickStrip.classList.toggle('hidden', sortedAtts.length === 0);
    if (sortedAtts.length > 0) {
      const parts = [];
      if (docAtts.length) parts.push(`${docAtts.length} tài liệu`);
      if (imgAtts.length) parts.push(`${imgAtts.length} hình ảnh`);
      document.getElementById('quickAttText').textContent = `${sortedAtts.length} đính kèm (${parts.join(' • ')})`;
      const pillsBox = document.getElementById('quickAttPills');
      pillsBox.replaceChildren();
      for (const previewAtt of sortedAtts.slice(0, 3)) {
        const p = mkEl('span', 'quick-att-pill', previewAtt.filename);
        p.title = `${previewAtt.filename} (${fmtBytes(previewAtt.size_bytes)})`;
        pillsBox.appendChild(p);
      }
      if (sortedAtts.length > 3) {
        pillsBox.appendChild(mkEl('span', 'helper-text', `+${sortedAtts.length - 3}`));
      }
    }

    // Tab 2: 2-Column Attachment Selector
    const attList = document.getElementById('detailAttList');
    attList.replaceChildren();
    const subtitleEl = document.getElementById('detailAttSubtitle');
    if (sortedAtts.length === 0) {
      subtitleEl.textContent = 'Email này không có file đính kèm.';
      attList.appendChild(mkEl('div', 'helper-text', 'Không có file đính kèm nào để tải.'));
    } else {
      subtitleEl.textContent = docAtts.length && imgAtts.length
        ? `Gồm ${docAtts.length} tài liệu chính và ${imgAtts.length} hình ảnh trong mail. Mặc định đã tích sẵn tài liệu chính.`
        : `Gồm ${sortedAtts.length} file đính kèm. Tích chọn các file muốn tải về thư mục máy tính.`;

      const defaultOnlyDocs = docAtts.length > 0 && imgAtts.length > 0;
      for (const a of sortedAtts) {
        const isDoc = isDocAttachment(a);
        const defaultChecked = defaultOnlyDocs ? isDoc : true;
        if (defaultChecked) state.checkedDetailAttIds.add(a.id);

        const item = mkEl('div', 'att-item' + (isDoc ? ' is-doc' : ''));
        const lbl = mkEl('label', 'clickable');
        lbl.style.cssText = 'display:flex;align-items:center;gap:7px;flex:1;min-width:0;';
        const chk = document.createElement('input');
        chk.type = 'checkbox';
        chk.checked = defaultChecked;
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
        item.append(lbl, mkEl('span', 'helper-text', fmtBytes(a.size_bytes)));
        attList.appendChild(item);
      }
    }

    // Tab 3: Tasks & Smart Reply Draft
    const mailTasks = em.tasks || [];
    const openTaskCnt = mailTasks.filter((t) => t.status !== 'completed').length;
    document.getElementById('detailTaskCount').textContent = String(openTaskCnt);
    renderDetailTasks(mailTasks, Boolean(em.user_handled));
    renderThreadTimelineAndTab(em);

    const btnHandled = document.getElementById('btnMarkEmailHandled');
    const isFullyDone = Boolean(em.user_handled) && openTaskCnt === 0 && em.reply_state !== 'unreplied';
    btnHandled.textContent = isFullyDone ? '✓ Đã hoàn tất' : '✓ Đã xử lý xong';
    btnHandled.classList.toggle('is-active', isFullyDone);
    document.getElementById('replyDraftInput').value = em.suggested_reply || '';

    // Tab 1: Full-Height Sandboxed Email Body Viewer
    const iframe = document.getElementById('emailBodyFrame');
    if (em.body_html && em.body_html.trim()) {
      iframe.srcdoc = `<!doctype html><html><head><meta charset="utf-8"><style>body{font-family:'Segoe UI',system-ui,Arial,sans-serif;font-size:13.5px;line-height:1.58;color:#0f172a;margin:16px 18px;word-break:break-word;}img{max-width:100%;height:auto;}table{border-collapse:collapse;max-width:100%;}td,th{padding:4px 8px;}blockquote{margin:8px 0;padding-left:12px;border-left:3px solid #cbd5e1;color:#475569;}</style></head><body>${em.body_html}</body></html>`;
    } else {
      const isSilentPreview = (em.body_status === 'oom_guarded' || (em.body_status === 'preview_only' && state.settings.classic_com_no_popup_mode));
      const rawBody = em.body_text || em.preview_text || '(Chưa tải chi tiết thân mail để tránh bật bảng xác nhận Outlook — bấm "Mở Outlook" ở góc trên hoặc bấm "Kết nối Trực tiếp" để tự động tải full nội dung)';
      const escaped = rawBody
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');
      const noteBanner = isSilentPreview
        ? `<div style="margin-bottom:12px;padding:8px 11px;border-radius:6px;background:#f0fdfa;border:1px solid #99f6e4;color:#0f766e;font-size:12px;"><strong>Chế độ Êm đang bật:</strong> Đang hiển thị bản xem trước không chạm vùng bảo mật Outlook (không bật bảng xác nhận). Bấm <b>Mở Outlook</b> để xem cửa sổ gốc, hoặc bấm <b>Kết nối Trực tiếp</b> trên thanh thông báo để tải 100% nội dung HTML &amp; đính kèm tự động.</div>`
        : '';
      iframe.srcdoc = `<!doctype html><html><head><meta charset="utf-8"><style>body{font-family:'Segoe UI',system-ui,Arial,sans-serif;font-size:13.5px;line-height:1.58;color:#0f172a;margin:16px 18px;word-break:break-word;}.txt{white-space:pre-wrap;}</style></head><body>${noteBanner}<div class="txt">${escaped}</div></body></html>`;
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
      refreshNavigationHighlight();
      refreshCenterPane();
    });
  }

  document.getElementById('customerFilterInput').addEventListener('input', renderCustomerSidebar);

  let searchTimer = null;
  document.getElementById('globalSearchInput').addEventListener('input', (e) => {
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      state.searchQuery = e.target.value.trim();
      refreshCenterPane();
    }, 240);
  });

  window.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
      e.preventDefault();
      document.getElementById('globalSearchInput').focus();
    }
  });

  document.getElementById('filterDateFrom').addEventListener('change', (e) => {
    state.dateFrom = e.target.value;
    refreshCenterPane();
  });
  document.getElementById('filterDateTo').addEventListener('change', (e) => {
    state.dateTo = e.target.value;
    refreshCenterPane();
  });
  document.getElementById('btnClearDates').addEventListener('click', () => {
    state.dateFrom = '';
    state.dateTo = '';
    document.getElementById('filterDateFrom').value = '';
    document.getElementById('filterDateTo').value = '';
    refreshCenterPane();
  });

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

  // Manual Download / Export Triggers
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
    updateCounts(res.counts);
    showToast('Đã đánh dấu xử lý xong! Email và nhắc việc này sẽ không hiện nhắc lại nữa.');
    await loadCustomers();
    await refreshCenterPane(true);
    await selectEmail(state.selectedEmailId, state.detailTab);
  });

  document.getElementById('btnOpenThreadTab').addEventListener('click', () => setDetailTab('thread'));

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
    updateCounts(res.counts);
    await loadCustomers();
    await refreshCenterPane();
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab);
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
    updateCounts(res.counts);
    await loadCustomers();
    await refreshCenterPane();
    if (state.selectedEmailId) await selectEmail(state.selectedEmailId, state.detailTab);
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
    await selectEmail(state.selectedEmailId, state.detailTab);
    await loadCustomers();
    showToast('Đã cập nhật phân tích công việc.');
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

  document.getElementById('btnLocalArchive').addEventListener('click', () => {
    document.getElementById('localFolderSyncResult').textContent = '';
    document.getElementById('pstAttachResult').textContent = '';
    document.getElementById('localArchiveDialog').showModal();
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
    outEl.textContent = 'Đang quét toàn bộ thư mục và các thư mục con...';
    try {
      const res = await api('/api/import/local-folder', { method: 'POST', json: { folder_path: folder } });
      outEl.textContent = `Hoàn tất! Đã quét ${res.scanned_files} file → đồng bộ mới ${res.imported_count} mail (${res.skipped_existing} mail đã có sẵn).`;
      await refreshAll();
    } catch (err) {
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

  // Customer Management Dialog
  async function populateCustomerDialog() {
    await loadCustomers();
    const selects = ['custTargetSelect', 'mergeSourceSelect', 'mergeTargetSelect'];
    for (const sid of selects) {
      const sel = document.getElementById(sid);
      sel.replaceChildren();
      for (const c of state.customers) {
        const opt = document.createElement('option');
        opt.value = String(c.id);
        opt.textContent = `${c.display_name} (${c.email_count} mail)`;
        sel.appendChild(opt);
      }
    }
    if (state.customers.length) {
      await loadSelectedCustomerRules();
    }
  }

  async function loadSelectedCustomerRules() {
    const cid = document.getElementById('custTargetSelect').value;
    const box = document.getElementById('custRulesList');
    box.replaceChildren();
    if (!cid) return;
    const data = await api(`/api/customers/${cid}`);
    for (const r of (data.customer.rules || [])) {
      const chip = mkEl('span', 'chip');
      chip.style.marginRight = '6px';
      chip.textContent = `${r.match_type}: ${r.match_value} ×`;
      chip.style.cursor = 'pointer';
      chip.addEventListener('click', async () => {
        await api(`/api/customer-rules/${r.id}`, { method: 'DELETE' });
        loadSelectedCustomerRules();
      });
      box.appendChild(chip);
    }
  }

  document.getElementById('custTargetSelect').addEventListener('change', loadSelectedCustomerRules);
  document.getElementById('btnManageCustomer').addEventListener('click', async () => {
    await populateCustomerDialog();
    document.getElementById('customerDialog').showModal();
  });

  document.getElementById('btnCreateCustomer').addEventListener('click', async () => {
    const name = document.getElementById('newCustNameInput').value.trim();
    if (!name) return;
    await api('/api/customers', { method: 'POST', json: { display_name: name } });
    document.getElementById('newCustNameInput').value = '';
    await populateCustomerDialog();
    showToast(`Đã tạo hồ sơ khách hàng ${name}.`);
  });

  document.getElementById('btnAddCustRule').addEventListener('click', async () => {
    const cid = document.getElementById('custTargetSelect').value;
    const mtype = document.getElementById('ruleTypeSelect').value;
    const mval = document.getElementById('ruleValueInput').value.trim();
    if (!cid || !mval) return;
    await api(`/api/customers/${cid}/rules`, { method: 'POST', json: { match_type: mtype, match_value: mval } });
    document.getElementById('ruleValueInput').value = '';
    await loadSelectedCustomerRules();
    showToast('Đã lưu quy tắc phân nhóm khách hàng.');
  });

  document.getElementById('btnExecuteMerge').addEventListener('click', async () => {
    const src = Number(document.getElementById('mergeSourceSelect').value);
    const tgt = Number(document.getElementById('mergeTargetSelect').value);
    if (!src || !tgt || src === tgt) {
      showToast('Vui lòng chọn 2 hồ sơ khách hàng khác nhau để gộp.');
      return;
    }
    await api('/api/customers/merge', { method: 'POST', json: { source_customer_id: src, target_customer_id: tgt } });
    showToast('Đã gộp hồ sơ khách hàng thành công.');
    await populateCustomerDialog();
    await refreshCenterPane();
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

    if (healthRes.oom_guarded && !state.dismissedOomBanner) {
      document.getElementById('oomGuardBanner').classList.remove('hidden');
    } else if (!healthRes.oom_guarded) {
      document.getElementById('oomGuardBanner').classList.add('hidden');
    }

    updateCounts(healthRes.counts);
    await loadCustomers();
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
  }

  refreshAll().then(connectSse).catch((err) => {
    console.error(err);
    showToast(`Lỗi khởi tạo giao diện: ${err.message}`);
  });
})();
