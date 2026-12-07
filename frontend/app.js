'use strict';

const state = {
  token: sessionStorage.getItem('hostel_token') || '',
  user: null,
  loginMode: 'student-login',
  demoAccounts: null,
  dashboard: null,
  studentPortal: null,
  excelPreview: null,
  activeTab: 'rooms',
  activeSheet: 'Paid_Records',
};

const $ = (sel) => document.querySelector(sel);
const $$ = (sel) => Array.from(document.querySelectorAll(sel));

function escapeHtml(val) {
  return String(val ?? '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#39;');
}

function applyTheme(mode) {
  const valid = ['system', 'light', 'dark'].includes(mode) ? mode : 'system';
  localStorage.setItem('hostel_theme', valid);
  if (valid === 'system') {
    document.documentElement.removeAttribute('data-theme');
  } else {
    document.documentElement.setAttribute('data-theme', valid);
  }
  $$('[data-theme-choice]').forEach((btn) => {
    const active = btn.dataset.themeChoice === valid;
    btn.classList.toggle('is-active', active);
    btn.setAttribute('aria-pressed', active ? 'true' : 'false');
  });
}

function initTheme() {
  applyTheme(localStorage.getItem('hostel_theme') || 'system');
}

function setToken(token) {
  state.token = token || '';
  if (state.token) sessionStorage.setItem('hostel_token', state.token);
  else sessionStorage.removeItem('hostel_token');
}

function authHeaders(extra = {}) {
  const h = { 'Content-Type': 'application/json', ...extra };
  if (state.token) h['X-Auth-Token'] = state.token;
  return h;
}

let toastTimer;
function showToast(message, variant = 'success') {
  const banner = $('#toastBanner');
  banner.textContent = message;
  banner.className = `toast is-${variant}`;
  banner.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => {
    banner.hidden = true;
  }, 4200);
}

async function apiFetch(url, options = {}) {
  const res = await fetch(url, {
    ...options,
    headers: authHeaders(options.headers || {}),
  });
  const data = await res.json().catch(() => ({}));
  if (res.status === 401) {
    setToken('');
    state.user = null;
    await showLoginScreen();
    throw new Error(data.error || 'Please sign in.');
  }
  if (!res.ok) {
    throw new Error(data.error || `Request failed (${res.status})`);
  }
  return data;
}

/* ==================== AUTH & ROUTING ==================== */

async function bootstrap() {
  const me = await fetch('/api/auth/me', { headers: authHeaders() }).then((r) => r.json());
  if (!me.authenticated) {
    setToken('');
    await showLoginScreen();
    return;
  }
  state.user = me.user;
  await loadAuthorizedView();
}

async function showLoginScreen() {
  $('#loginView').hidden = false;
  $('#ownerView').hidden = true;
  $('#studentView').hidden = true;
  $('#adminView').hidden = true;
  $('#loginStatusBanner').hidden = true;
  try {
    state.demoAccounts = await fetch('/api/auth/demo-accounts').then((r) => r.json());
    $('#loginHostelName').textContent = state.demoAccounts.hostel_name || 'hostel defalut name';
    renderLoginFormForMode();
  } catch (err) {
    console.error(err);
  }
}

function renderLoginFormForMode() {
  const isOwnerLogin = state.loginMode === 'owner-login';
  const isOwnerSignup = state.loginMode === 'owner-signup';
  const isAdminLogin = state.loginMode === 'admin-login';
  const isStudentSignup = state.loginMode === 'student-signup';

  $$('.role-tab').forEach((btn) => {
    const active = btn.dataset.loginMode === state.loginMode;
    btn.classList.toggle('is-active', active);
    btn.setAttribute('aria-selected', active ? 'true' : 'false');
  });

  $('#loginStatusBanner').hidden = true;
  $('#loginHostelCodeWrap').hidden = isOwnerLogin || isOwnerSignup || isAdminLogin;
  $('#loginHostelCode').required = !(isOwnerLogin || isOwnerSignup || isAdminLogin);
  $('#signupNameWrap').hidden = !(isStudentSignup || isOwnerSignup);
  $('#signupCourseWrap').hidden = !isStudentSignup;
  $('#ownerSignupFields').hidden = !isOwnerSignup;
  $('#loginStudentName').required = isStudentSignup || isOwnerSignup;
  $('#loginIdentifier').closest('.field').hidden = isOwnerSignup;
  $('#loginIdentifier').required = !isOwnerSignup;
  $('#ownerSignupHostel').required = isOwnerSignup;
  $('#ownerSignupPhone').required = isOwnerSignup;
  $('#ownerSignupUsername').required = isOwnerSignup;

  if (isAdminLogin) {
    $('#loginIdentifierLabel').textContent = 'Admin Username';
    $('#loginIdentifierHint').textContent = 'Demo admin login: admin';
    $('#loginPasswordHint').innerHTML = 'Demo admin password: <code>admin123</code>';
    $('#loginSubmitBtn').textContent = 'Sign In as Application Admin';
  } else if (isOwnerLogin) {
    $('#loginIdentifierLabel').textContent = 'Owner Username, Email, or Mobile';
    $('#loginIdentifierHint').textContent = 'Demo owner login: owner (or +91-9876543210)';
    $('#loginPasswordHint').innerHTML = 'Demo owner password: <code>owner123</code>';
    $('#loginSubmitBtn').textContent = 'Sign In as Hostel Owner';
  } else if (isOwnerSignup) {
    $('#signupNameWrap').querySelector('label').textContent = 'Owner Full Name';
    $('#loginPasswordHint').innerHTML = 'Choose an owner password';
    $('#loginSubmitBtn').textContent = 'Create Owner Account & Enter Dashboard';
  } else if (isStudentSignup) {
    $('#signupNameWrap').querySelector('label').textContent = 'Student Full Name';
    $('#loginIdentifierLabel').textContent = 'Your Mobile Number';
    $('#loginIdentifierHint').textContent = 'Enter your 10-digit mobile number; Owner will accept and assign your room';
    $('#loginPasswordHint').innerHTML = 'Choose a password (default demo: <code>student123</code>)';
    $('#loginSubmitBtn').textContent = 'Sign Up & Request Owner Acceptance';
  } else {
    $('#loginIdentifierLabel').textContent = 'Student Mobile Number';
    $('#loginIdentifierHint').textContent = 'Log in with your mobile number (must be accepted by Owner)';
    $('#loginPasswordHint').innerHTML = 'Demo student password: <code>student123</code>';
    $('#loginSubmitBtn').textContent = 'Log In with Mobile Number';
  }

  renderDemoAccountChips();
}

function renderDemoAccountChips() {
  const container = $('#demoAccountPills');
  if (!state.demoAccounts) return;

  if (state.loginMode === 'admin-login') {
    const a = state.demoAccounts.admin || { username: 'admin', name: 'Application Admin' };
    container.innerHTML = `
      <button type="button" class="demo-chip" data-fill-login="${escapeHtml(a.username)}" data-fill-pass="admin123">
        Admin: <strong>${escapeHtml(a.name)}</strong> (${escapeHtml(a.username)})
      </button>
    `;
    return;
  }

  if (state.loginMode === 'owner-login') {
    const o = state.demoAccounts.owner;
    container.innerHTML = `
      <button type="button" class="demo-chip" data-fill-login="${escapeHtml(o.username)}" data-fill-pass="owner123">
        Owner: <strong>${escapeHtml(o.name)}</strong> (${escapeHtml(o.username)})
      </button>
    `;
    return;
  }

  if (state.loginMode === 'student-signup') {
    container.innerHTML = `
      <button type="button" class="demo-chip" data-fill-login="+91-9988776655" data-fill-pass="student123" data-fill-name="Priya Sharma" data-fill-course="B.Tech CSE">
        Sample New Student: <strong>Priya Sharma</strong> (+91-9988776655)
      </button>
    `;
    return;
  }

  container.innerHTML = state.demoAccounts.students
    .map((s) => {
      const badge = s.login_approved
        ? '<span style="color:#15803d;font-weight:700">Accepted</span>'
        : '<span style="color:#b45309;font-weight:700">Pending Owner</span>';
      return `
        <button type="button" class="demo-chip" data-fill-login="${escapeHtml(s.phone)}" data-fill-pass="student123" data-fill-name="${escapeHtml(s.full_name)}">
          ${escapeHtml(s.full_name)} (${escapeHtml(s.phone)}) &bull; ${badge}
        </button>
      `;
    })
    .join('');
}

async function loadAuthorizedView() {
  const data = await apiFetch('/api/dashboard');
  if (state.user.role === 'admin' || data.role === 'admin') {
    $('#loginView').hidden = true;
    $('#ownerView').hidden = true;
    $('#studentView').hidden = true;
    $('#adminView').hidden = false;
    applyAdminDashboard(data);
  } else if (state.user.role === 'owner' || data.role === 'owner') {
    $('#loginView').hidden = true;
    $('#studentView').hidden = true;
    $('#adminView').hidden = true;
    $('#ownerView').hidden = false;
    $('#ownerHeaderUser').textContent = `${state.user.display_name} (Owner)`;
    const dlUrl = state.token ? `/api/excel/download?token=${encodeURIComponent(state.token)}` : '/api/excel/download';
    $('#downloadExcelLink').href = dlUrl;
    $('#excelTabDownloadLink').href = dlUrl;
    const tplUrl = state.token ? `/api/students/import/template?token=${encodeURIComponent(state.token)}` : '/api/students/import/template';
    if ($('#downloadImportTemplateLink')) $('#downloadImportTemplateLink').href = tplUrl;
    applyOwnerDashboard(data);
  } else {
    $('#loginView').hidden = true;
    $('#ownerView').hidden = true;
    $('#adminView').hidden = true;
    $('#studentView').hidden = false;
    applyStudentPortal(data);
  }
}

function applyAdminDashboard(data) {
  const { summary, hostels, activity_logs } = data;
  $('#admTotalHostels').textContent = summary.total_hostels;
  $('#admJoinedToday').textContent = summary.joined_today_count;
  $('#admExistingHostels').textContent = summary.existing_hostels_count;
  $('#admStudents').textContent = summary.total_students;
  $('#admRoomsBeds').textContent = `${summary.total_rooms} rooms / ${summary.total_beds} beds`;
  $('#admOps').textContent = summary.total_operations;
  $('#admTx').textContent = `${summary.total_transactions} transactions`;

  $('#adminHostelsTableBody').innerHTML = (hostels || []).length
    ? hostels
        .map(
          (h) => `
        <tr>
          <td>
            <strong>${escapeHtml(h.hostel_name)}</strong>
            ${h.joined_today ? '<span class="pill pill-in" style="margin-left:0.35rem">JOINED TODAY</span>' : '<span class="pill pill-out" style="margin-left:0.35rem">EXISTING</span>'}
          </td>
          <td><code>${escapeHtml(h.hostel_code)}</code></td>
          <td>
            <div><strong>${escapeHtml(h.owner_name)}</strong> (${escapeHtml(h.owner_username)})</div>
            <div class="student-sub">${escapeHtml(h.owner_phone)} &bull; ${escapeHtml(h.owner_email)}</div>
          </td>
          <td>${escapeHtml(h.created_at)}</td>
          <td><span class="pill ${h.is_active ? 'pill-paid' : 'pill-pending'}">${h.is_active ? 'ACTIVE' : 'SUSPENDED'}</span></td>
          <td>
            <div class="row-actions">
              <button type="button" class="btn btn-secondary btn-sm" data-admin-toggle-hostel="${h.id}" data-next-active="${!h.is_active}">
                ${h.is_active ? 'Suspend' : 'Activate'}
              </button>
              <button type="button" class="btn btn-danger-outline btn-sm" data-admin-del-hostel="${h.id}">Remove</button>
            </div>
          </td>
        </tr>
      `
        )
        .join('')
    : '<tr><td colspan="6" class="muted">No hostels registered yet.</td></tr>';

  $('#adminOpsTableBody').innerHTML = (activity_logs || []).length
    ? activity_logs
        .map(
          (op) => `
        <tr>
          <td>${escapeHtml(op.created_at)}</td>
          <td>${escapeHtml(op.actor_name)} (${escapeHtml(op.actor_role)})</td>
          <td>${escapeHtml(op.student_name || '-')}</td>
          <td><strong>${escapeHtml(op.action)}</strong></td>
          <td>${escapeHtml(op.details)}</td>
        </tr>
      `
        )
        .join('')
    : '<tr><td colspan="5" class="muted">No operations recorded yet.</td></tr>';
}

async function handleLogout() {
  await fetch('/api/auth/logout', { method: 'POST', headers: authHeaders() }).catch(() => {});
  setToken('');
  state.user = null;
  state.dashboard = null;
  state.studentPortal = null;
  await showLoginScreen();
  showToast('Signed out.');
}

/* ==================== OWNER DASHBOARD ==================== */

function applyOwnerDashboard(data) {
  state.dashboard = data;
  renderHeaderAndKpis();
  renderAdminHostels();
  renderRooms();
  renderStudents();
  renderOwnerTransactions();
  renderOwnerMails();
  renderLoginApprovals();
  renderActivityMonitor();
  renderReminders();
  populateSettingsForm();
  if (state.activeTab === 'excel') {
    loadExcelPreview().catch(console.error);
  }
}

async function loadExcelPreview() {
  const preview = await apiFetch('/api/excel/preview');
  state.excelPreview = preview;
  renderExcelPreview();
}

function renderHeaderAndKpis() {
  const { summary, owner_settings, activity_logs } = state.dashboard;
  $('#hostelTitle').textContent = owner_settings.hostel_name;
  $('#ownerHeaderCode').textContent = owner_settings.hostel_code || 'HOSTEL01';
  $('#excelSyncedAt').textContent = summary.excel_last_synced || 'Not synced';
  $('#excelFilePath').textContent = summary.excel_path;

  $('#kpiRooms').textContent = summary.total_rooms;
  $('#kpiRoomsSub').textContent = `${summary.total_rooms} configured rooms`;

  $('#kpiTotalBeds').textContent = summary.total_beds;
  $('#kpiAvailableBeds').textContent = `${summary.available_beds} beds available`;

  $('#kpiOccupiedBeds').textContent = `${summary.occupied_beds} / ${summary.total_beds}`;
  $('#occupancyBar').style.width = `${summary.occupancy_rate}%`;
  $('#kpiOccupancyRate').textContent = `${summary.occupancy_rate}% occupancy`;

  $('#kpiStudents').textContent = summary.total_students;
  $('#kpiInHostel').textContent = `${summary.in_hostel_count} In Hostel`;
  $('#kpiNotInHostel').textContent = `${summary.not_in_hostel_count} Not in Hostel`;

  $('#kpiPaidCount').textContent = `${summary.paid_count} Paid`;
  $('#kpiPaidAmount').textContent = `INR ${summary.paid_amount.toLocaleString('en-IN')}`;
  $('#kpiPendingCount').textContent = `${summary.pending_count} Pending`;

  $('#remindersBadge').textContent = summary.reminders_sent_count;
  $('#approvalsBadge').textContent = summary.pending_login_count || 0;
  $('#txBadge').textContent = summary.pending_tx_count || 0;
  $('#activityBadge').textContent = (activity_logs || []).length;
}

function renderAdminHostels() {
  const container = $('#adminHostelsContainer');
  if (!container || !state.dashboard) return;
  const { summary, owner_settings, activity_logs, transactions } = state.dashboard;
  const recentOps = (activity_logs || []).slice(0, 8);

  container.innerHTML = `
    <div class="kpi-grid">
      <article class="kpi-card">
        <span class="kpi-label">Total Hostels</span>
        <strong class="kpi-value">1</strong>
        <span class="kpi-sub">Active Hostel</span>
      </article>
      <article class="kpi-card">
        <span class="kpi-label">Rooms &amp; Beds</span>
        <strong class="kpi-value">${summary.total_rooms} Rooms</strong>
        <span class="kpi-sub">${summary.occupied_beds} / ${summary.total_beds} beds occupied</span>
      </article>
      <article class="kpi-card">
        <span class="kpi-label">Students</span>
        <strong class="kpi-value">${summary.total_students}</strong>
        <span class="kpi-sub">${summary.in_hostel_count} In Hostel &bull; ${summary.not_in_hostel_count} Out</span>
      </article>
      <article class="kpi-card">
        <span class="kpi-label">Transactions &amp; Ops</span>
        <strong class="kpi-value">${(transactions || []).length} Tx</strong>
        <span class="kpi-sub">${(activity_logs || []).length} total operations logged</span>
      </article>
    </div>

    <article class="card-panel">
      <div class="panel-header-compact">
        <div>
          <h2>${escapeHtml(owner_settings.hostel_name)}</h2>
          <p class="muted">Unique Hostel Code: <code>${escapeHtml(owner_settings.hostel_code)}</code> &bull; Owner: <strong>${escapeHtml(owner_settings.owner_name)}</strong> (${escapeHtml(owner_settings.owner_phone)} | ${escapeHtml(owner_settings.owner_email)})</p>
        </div>
        <span class="pill pill-paid">ACTIVE</span>
      </div>
      <div class="split-pills" style="margin-bottom:0.85rem">
        <span class="pill pill-in">UPI: ${escapeHtml(owner_settings.upi_id)}</span>
        <span class="pill pill-in">Bank: ${escapeHtml(owner_settings.bank_name)} (${escapeHtml(owner_settings.bank_account_number)})</span>
        <span class="pill pill-paid">Paid: INR ${Number(summary.paid_amount).toLocaleString('en-IN')}</span>
        <span class="pill pill-pending">Pending: INR ${Number(summary.pending_amount).toLocaleString('en-IN')}</span>
      </div>
      <h3 style="margin:0.5rem 0">Recent Operations in This Hostel</h3>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr><th>Time</th><th>Actor</th><th>Student</th><th>Operation</th><th>Details</th></tr>
          </thead>
          <tbody>
            ${
              recentOps.length
                ? recentOps
                    .map(
                      (op) => `
                  <tr>
                    <td>${escapeHtml(op.created_at)}</td>
                    <td>${escapeHtml(op.actor_name)} (${escapeHtml(op.actor_role)})</td>
                    <td>${escapeHtml(op.student_name || '-')}</td>
                    <td><strong>${escapeHtml(op.action)}</strong></td>
                    <td>${escapeHtml(op.details)}</td>
                  </tr>
                `
                    )
                    .join('')
                : '<tr><td colspan="5" class="muted">No operations yet.</td></tr>'
            }
          </tbody>
        </table>
      </div>
    </article>
  `;
}

function renderRooms() {
  const grid = $('#roomsGrid');
  const { rooms } = state.dashboard;
  if (!rooms.length) {
    grid.innerHTML = '<p class="muted">No rooms yet. Click "+ Add Room (6 Beds)" to get started.</p>';
    return;
  }

  grid.innerHTML = rooms
    .map((room) => {
      const bedsHtml = room.beds
        .map((slot) => {
          if (!slot.occupied) {
            return `
              <div class="bed-slot is-empty">
                <div class="bed-info">
                  <span class="bed-label">${escapeHtml(slot.bed_label)}</span>
                  <span class="muted">Vacant Bed</span>
                </div>
                <button type="button" class="btn btn-secondary btn-sm"
                  data-assign-room="${room.id}" data-assign-bed="${escapeHtml(slot.bed_label)}">
                  + Assign Student
                </button>
              </div>
            `;
          }
          const st = slot.student;
          const presenceBadge = st.in_hostel
            ? '<span class="pill pill-in">In Hostel</span>'
            : '<span class="pill pill-out">Not in Hostel</span>';
          const payBadge = st.payment_done
            ? '<span class="pill pill-paid">Paid</span>'
            : '<span class="pill pill-pending">Pending</span>';
          return `
            <div class="bed-slot">
              <div class="bed-info">
                <span class="bed-label">${escapeHtml(slot.bed_label)} &bull; ${escapeHtml(st.phone)}</span>
                <span class="bed-student">${escapeHtml(st.full_name)}</span>
              </div>
              <div class="bed-badges">
                ${presenceBadge}
                ${payBadge}
                <button type="button" class="btn btn-secondary btn-sm" data-edit-student="${st.id}">Edit</button>
                <button type="button" class="btn btn-danger-outline btn-sm" data-delete-student="${st.id}">Remove</button>
              </div>
            </div>
          `;
        })
        .join('');

      const delBtn =
        room.occupied_beds === 0
          ? `<button type="button" class="btn btn-danger-outline btn-sm" data-delete-room="${room.id}">Delete</button>`
          : '';

      return `
        <article class="room-card">
          <div class="room-thumb">
            <img src="/assets/dorm-room.svg" alt="Room ${escapeHtml(room.room_number)} illustration">
            <span class="room-thumb-badge">Room ${escapeHtml(room.room_number)} &bull; ${room.total_beds} Beds</span>
          </div>
          <div class="room-body">
            <div class="room-head">
              <div>
                <h3 class="room-title">Room ${escapeHtml(room.room_number)}</h3>
                <div class="room-meta">${escapeHtml(room.floor)} &bull; ${escapeHtml(room.room_type)} &bull; INR ${Number(room.monthly_rent).toLocaleString('en-IN')}/bed</div>
              </div>
              <div class="room-head-actions">
                <span class="pill pill-in">${room.occupied_beds}/${room.total_beds} Beds Occupied</span>
                <div class="row-actions">
                  <button type="button" class="btn btn-secondary btn-sm" data-edit-room="${room.id}">Edit Room / Beds</button>
                  ${delBtn}
                </div>
              </div>
            </div>
            <div class="bed-list">${bedsHtml}</div>
          </div>
        </article>
      `;
    })
    .join('');
}

function renderStudents() {
  const tbody = $('#studentsTableBody');
  const query = ($('#studentSearch').value || '').trim().toLowerCase();
  const presenceFilter = $('#presenceFilter').value;
  const paymentFilter = $('#paymentFilter').value;

  const filtered = state.dashboard.students.filter((st) => {
    if (query) {
      const hay = `${st.full_name} ${st.room_number} ${st.phone} ${st.course_or_work}`.toLowerCase();
      if (!hay.includes(query)) return false;
    }
    if (presenceFilter === 'in' && !st.in_hostel) return false;
    if (presenceFilter === 'out' && st.in_hostel) return false;
    if (paymentFilter === 'paid' && !st.payment_done) return false;
    if (paymentFilter === 'pending' && st.payment_done) return false;
    return true;
  });

  if (!filtered.length) {
    tbody.innerHTML = '<tr><td colspan="6" class="muted">No students match the selected filters.</td></tr>';
    return;
  }

  tbody.innerHTML = filtered
    .map((st) => {
      const presencePill = st.in_hostel
        ? `<button type="button" class="pill pill-in" style="border:0;cursor:pointer" data-toggle-presence="${st.id}" title="Click to toggle">In Hostel</button>`
        : `<button type="button" class="pill pill-out" style="border:0;cursor:pointer" data-toggle-presence="${st.id}" title="Click to toggle">Not in Hostel</button>`;

      const loginPill = st.login_approved
        ? `<button type="button" class="pill pill-paid" style="border:0;cursor:pointer" data-toggle-login-approval="${st.id}" data-next-approved="false" title="Click to revoke login">Accepted</button>`
        : `<button type="button" class="pill pill-out" style="border:0;cursor:pointer" data-toggle-login-approval="${st.id}" data-next-approved="true" title="Click to accept login">Needs Owner Accept</button>`;

      const paymentStatus = st.payment_done
        ? `<span class="pill pill-paid">Done (${escapeHtml(st.payment_method || 'Paid')})</span>
           <div class="student-sub">Excel: ${escapeHtml(st.payment_date || '-')}</div>`
        : `<span class="pill pill-pending">Pending</span>`;

      const payAction = st.payment_done
        ? `<button type="button" class="btn btn-secondary btn-sm" data-mark-pending="${st.id}">Set Pending</button>`
        : `<button type="button" class="btn btn-success btn-sm" data-open-pay="${st.id}">Mark Paid &rarr; Excel</button>
           <button type="button" class="btn btn-warning btn-sm" data-remind-owner="${st.id}">Remind</button>`;

      return `
        <tr>
          <td>
            <div class="student-name">${escapeHtml(st.full_name)}</div>
            <div class="student-sub">Mobile: <strong>${escapeHtml(st.phone || '-')}</strong> &bull; ${escapeHtml(st.course_or_work || 'Resident')}</div>
          </td>
          <td>
            <strong>Room ${escapeHtml(st.room_number)}</strong>
            <div class="student-sub">${escapeHtml(st.bed_label || '-')} (${escapeHtml(st.floor)})</div>
          </td>
          <td>
            ${presencePill}
            <div class="student-sub">${escapeHtml(st.hostel_status_note)}</div>
          </td>
          <td>${loginPill}</td>
          <td>
            <strong>INR ${Number(st.fee_amount).toLocaleString('en-IN')}</strong>
            <div class="student-sub">Due: ${escapeHtml(st.due_date || '-')}</div>
            ${paymentStatus}
          </td>
          <td>
            <div class="row-actions">
              <button type="button" class="btn btn-secondary btn-sm" data-edit-student="${st.id}">Edit</button>
              ${payAction}
              <button type="button" class="btn btn-danger-outline btn-sm" data-delete-student="${st.id}">Remove</button>
            </div>
          </td>
        </tr>
      `;
    })
    .join('');
}

function renderOwnerTransactions() {
  const container = $('#ownerTxList');
  const txs = state.dashboard.transactions || [];
  if (!txs.length) {
    container.innerHTML = '<p class="muted">No student payment transactions submitted yet.</p>';
    return;
  }

  container.innerHTML = txs
    .map((tx) => {
      const cls =
        tx.status === 'awaiting_confirmation'
          ? 'reminder-item is-request'
          : tx.status === 'confirmed'
          ? 'reminder-item is-approved'
          : 'reminder-item';
      const badgeCls =
        tx.status === 'confirmed' ? 'pill-paid' : tx.status === 'awaiting_confirmation' ? 'pill-out' : 'pill-pending';
      const actions =
        tx.status === 'awaiting_confirmation'
          ? `<div class="row-actions">
               <button type="button" class="btn btn-success btn-sm" data-confirm-tx="${tx.id}">Confirm Money Received &amp; Accept</button>
               <button type="button" class="btn btn-danger-outline btn-sm" data-reject-tx="${tx.id}">Reject</button>
             </div>`
          : `<span>${tx.confirmed_at ? `Confirmed: ${escapeHtml(tx.confirmed_at)}` : escapeHtml(tx.notes)}</span>`;

      return `
        <article class="${cls}">
          <div class="reminder-top">
            <strong>${escapeHtml(tx.student_name)} &mdash; Room ${escapeHtml(tx.room_number)} (${escapeHtml(tx.bed_label)})</strong>
            <span class="pill ${badgeCls}">INR ${Number(tx.amount).toLocaleString('en-IN')} &bull; ${escapeHtml(tx.status.replaceAll('_', ' ').toUpperCase())}</span>
          </div>
          <p class="reminder-msg">Method: <strong>${escapeHtml(tx.payment_method)}</strong> &bull; Ref: <code>${escapeHtml(tx.reference_id)}</code> &bull; 24h Deadline: ${escapeHtml(tx.expires_at)}</p>
          <div class="reminder-foot">
            <span>Submitted: ${escapeHtml(tx.submitted_at)}</span>
            ${actions}
          </div>
        </article>
      `;
    })
    .join('');
}

function renderOwnerMails() {
  const container = $('#ownerMailList');
  const mails = state.dashboard.mail_outbox || [];
  if (!mails.length) {
    container.innerHTML = '<p class="muted">No confirmation emails sent yet.</p>';
    return;
  }

  container.innerHTML = mails
    .map(
      (m) => `
      <article class="reminder-item is-approved">
        <div class="reminder-top">
          <strong>To ${escapeHtml(m.recipient_role.toUpperCase())}: ${escapeHtml(m.recipient_name)} (${escapeHtml(m.recipient_email)})</strong>
          <span class="pill pill-paid">${escapeHtml(m.delivery_status)}</span>
        </div>
        <div style="font-weight:700;font-size:0.86rem">${escapeHtml(m.subject)}</div>
        <pre class="reminder-msg" style="white-space:pre-wrap;font-family:inherit">${escapeHtml(m.body)}</pre>
        <div class="reminder-foot"><span>Sent: ${escapeHtml(m.sent_at)}</span></div>
      </article>
    `
    )
    .join('');
}

function renderLoginApprovals() {
  const container = $('#loginRequestsList');
  const reqs = state.dashboard.login_requests || [];
  if (!reqs.length) {
    container.innerHTML = '<p class="muted">No student mobile login or sign-up requests yet.</p>';
    return;
  }

  container.innerHTML = reqs
    .map((req) => {
      const cls =
        req.status === 'pending'
          ? 'reminder-item is-request'
          : req.status === 'approved'
          ? 'reminder-item is-approved'
          : 'reminder-item';
      const badgeCls = req.status === 'approved' ? 'pill-paid' : req.status === 'pending' ? 'pill-out' : 'pill-pending';
      const actions =
        req.status === 'pending'
          ? `<div class="row-actions">
               <button type="button" class="btn btn-success btn-sm" data-approve-req="${req.id}">Accept Login</button>
               <button type="button" class="btn btn-danger-outline btn-sm" data-reject-req="${req.id}">Reject</button>
             </div>`
          : `<span>Decided: ${escapeHtml(req.decided_at || '-')}</span>`;

      const roomInfo = req.room_number ? `Room ${escapeHtml(req.room_number)} (${escapeHtml(req.bed_label)})` : 'New mobile user (needs room)';

      return `
        <article class="${cls}">
          <div class="reminder-top">
            <strong>${escapeHtml(req.student_name)} &mdash; Mobile: ${escapeHtml(req.phone)}</strong>
            <span class="pill ${badgeCls}">${escapeHtml(req.status.toUpperCase())}</span>
          </div>
          <p class="reminder-msg">${escapeHtml(req.note)} &bull; ${roomInfo}</p>
          <div class="reminder-foot">
            <span>Requested: ${escapeHtml(req.requested_at)}</span>
            ${actions}
          </div>
        </article>
      `;
    })
    .join('');
}

function renderActivityMonitor() {
  const tbody = $('#activityTableBody');
  const logs = state.dashboard.activity_logs || [];
  const query = ($('#activitySearch')?.value || '').trim().toLowerCase();

  const filtered = logs.filter((item) => {
    if (!query) return true;
    const hay = `${item.actor_name} ${item.student_name} ${item.action} ${item.details}`.toLowerCase();
    return hay.includes(query);
  });

  if (!filtered.length) {
    tbody.innerHTML = '<tr><td colspan="5" class="muted">No activity recorded yet.</td></tr>';
    return;
  }

  tbody.innerHTML = filtered
    .map(
      (item) => `
      <tr>
        <td><span class="student-sub">${escapeHtml(item.created_at)}</span></td>
        <td><span class="activity-badge is-${escapeHtml(item.actor_role)}">${escapeHtml(item.actor_role.toUpperCase())}</span> ${escapeHtml(item.actor_name)}</td>
        <td><strong>${escapeHtml(item.student_name || '-')}</strong></td>
        <td><strong>${escapeHtml(item.action)}</strong></td>
        <td>${escapeHtml(item.details)}</td>
      </tr>
    `
    )
    .join('');
}

function renderExcelPreview() {
  if (!state.excelPreview) return;
  const sheets = state.excelPreview.sheets;
  const sheetNames = Object.keys(sheets);
  if (!sheetNames.includes(state.activeSheet)) {
    state.activeSheet = sheetNames[0] || '';
  }

  $('#excelSheetTabs').innerHTML = sheetNames
    .map(
      (name) => `
      <button type="button" class="sheet-btn ${name === state.activeSheet ? 'is-active' : ''}" data-sheet="${escapeHtml(name)}">
        ${escapeHtml(name)}
      </button>
    `
    )
    .join('');

  const rows = sheets[state.activeSheet] || [];
  const table = $('#excelPreviewTable');
  if (!rows.length) {
    table.innerHTML = '<tbody><tr><td class="muted">Sheet is empty.</td></tr></tbody>';
    return;
  }

  const [header, ...body] = rows;
  const headHtml = `<thead><tr>${header.map((c) => `<th>${escapeHtml(c)}</th>`).join('')}</tr></thead>`;
  const bodyHtml = body
    .map((r) => `<tr>${r.map((c) => `<td>${escapeHtml(c)}</td>`).join('')}</tr>`)
    .join('');
  table.innerHTML = `${headHtml}<tbody>${bodyHtml}</tbody>`;
}

function renderReminders() {
  const list = $('#reminderList');
  const { reminders, owner_settings } = state.dashboard;
  if (!reminders.length) {
    list.innerHTML = '<p class="muted">No pending payment reminders sent yet.</p>';
    return;
  }

  list.innerHTML = reminders
    .map((rem) => {
      const mailtoHref = `mailto:${encodeURIComponent(owner_settings.owner_email)}?subject=${encodeURIComponent(
        `Payment Reminder: ${rem.student_name} (Room ${rem.room_number})`
      )}&body=${encodeURIComponent(rem.message)}`;
      return `
        <article class="reminder-item">
          <div class="reminder-top">
            <strong>${escapeHtml(rem.student_name)} &mdash; Room ${escapeHtml(rem.room_number)} (${escapeHtml(rem.bed_label)})</strong>
            <span class="pill pill-pending">Due: INR ${Number(rem.amount_due).toLocaleString('en-IN')}</span>
          </div>
          <p class="reminder-msg">${escapeHtml(rem.message)}</p>
          <div class="reminder-foot">
            <span>${escapeHtml(rem.created_at)} &bull; ${escapeHtml(rem.delivery_status)}</span>
            <div class="row-actions">
              <button type="button" class="btn btn-secondary btn-sm" data-copy-msg="${escapeHtml(rem.message)}">Copy Alert</button>
              <a class="btn btn-secondary btn-sm" href="${mailtoHref}">Email Draft</a>
            </div>
          </div>
        </article>
      `;
    })
    .join('');
}

function populateSettingsForm() {
  const s = state.dashboard.owner_settings;
  $('#setHostelName').value = s.hostel_name || '';
  $('#setHostelCode').value = s.hostel_code || 'HOSTEL01';
  $('#setOwnerName').value = s.owner_name || '';
  $('#setOwnerEmail').value = s.owner_email || '';
  $('#setOwnerPhone').value = s.owner_phone || '';
  $('#setOwnerUsername').value = s.owner_username || 'owner';
  $('#setUpiId').value = s.upi_id || '';
  $('#setUpiPayeeName').value = s.upi_payee_name || '';
  $('#setBankName').value = s.bank_name || '';
  $('#setBankBranch').value = s.bank_branch || '';
  $('#setBankAccountName').value = s.bank_account_name || '';
  $('#setBankAccountNumber').value = s.bank_account_number || '';
  $('#setBankIfsc').value = s.bank_ifsc || '';
  $('#setSmtpHost').value = s.smtp_host || '';
  $('#setSmtpPort').value = s.smtp_port || 587;
  $('#setSmtpUser').value = s.smtp_user || '';
}

/* ==================== STUDENT PORTAL (SCOPED) ==================== */

function applyStudentPortal(data) {
  state.studentPortal = data;
  const { me, owner_contact, pending_confirmation_tx, my_transactions, my_mails } = data;
  $('#spHostelName').textContent = owner_contact.hostel_name;
  $('#spStudentName').textContent = me.full_name;
  $('#spStudentPhone').textContent = me.phone;

  $('#spRoomNumber').textContent = `Room ${me.room_number}`;
  $('#spRoomSub').textContent = `${me.bed_label} (${me.floor})`;

  $('#spPresenceBadgeWrap').innerHTML = me.in_hostel
    ? '<span class="pill pill-in" style="font-size:0.95rem;padding:0.35rem 0.85rem">Yes — In Hostel</span>'
    : '<span class="pill pill-out" style="font-size:0.95rem;padding:0.35rem 0.85rem">No — Not in Hostel</span>';
  $('#spPresenceNoteText').textContent = me.hostel_status_note || '';

  $('#spNextDueDate').textContent = me.next_due_date || '-';
  $('#spDueStatusSub').textContent = me.payment_done
    ? 'Current cycle paid'
    : `Due amount: INR ${Number(me.fee_amount).toLocaleString('en-IN')}`;

  $('#spPaidAmount').textContent = `INR ${Number(me.paid_amount).toLocaleString('en-IN')}`;
  $('#spPaymentSub').textContent = me.payment_done
    ? `Paid via ${me.payment_method || 'UPI'} on ${me.payment_date || '-'} (Updated in Excel)`
    : `Fee due: INR ${Number(me.fee_amount).toLocaleString('en-IN')}`;

  if (pending_confirmation_tx) {
    $('#spPayActions').innerHTML = `<span class="pill pill-out">Awaiting Owner Confirmation (by ${escapeHtml(pending_confirmation_tx.expires_at)})</span>`;
  } else {
    $('#spPayActions').innerHTML = `<button type="button" class="btn btn-success btn-sm" id="spPayNowBtn">Pay Fee (UPI QR / Bank)</button>`;
  }

  const txList = $('#spTxList');
  txList.innerHTML = (my_transactions || []).length
    ? my_transactions
        .map((tx) => {
          const badgeCls =
            tx.status === 'confirmed' ? 'pill-paid' : tx.status === 'awaiting_confirmation' ? 'pill-out' : 'pill-pending';
          return `
            <article class="reminder-item ${tx.status === 'confirmed' ? 'is-approved' : tx.status === 'awaiting_confirmation' ? 'is-request' : ''}">
              <div class="reminder-top">
                <strong>INR ${Number(tx.amount).toLocaleString('en-IN')} (${escapeHtml(tx.payment_method)})</strong>
                <span class="pill ${badgeCls}">${escapeHtml(tx.status.replaceAll('_', ' ').toUpperCase())}</span>
              </div>
              <p class="reminder-msg">Ref: <code>${escapeHtml(tx.reference_id)}</code> &bull; Submitted: ${escapeHtml(tx.submitted_at)}</p>
              <div class="reminder-foot">
                <span>${tx.confirmed_at ? `Confirmed: ${escapeHtml(tx.confirmed_at)} | Next Due: ${escapeHtml(tx.next_due_date)}` : `24h Deadline: ${escapeHtml(tx.expires_at)}`}</span>
              </div>
            </article>
          `;
        })
        .join('')
    : '<p class="muted">No transactions recorded yet.</p>';

  const mailList = $('#spMailList');
  mailList.innerHTML = (my_mails || []).length
    ? my_mails
        .map(
          (m) => `
          <article class="reminder-item is-approved">
            <div class="reminder-top">
              <strong>${escapeHtml(m.subject)}</strong>
              <span class="pill pill-paid">${escapeHtml(m.delivery_status)}</span>
            </div>
            <pre class="reminder-msg" style="white-space:pre-wrap;font-family:inherit">${escapeHtml(m.body)}</pre>
            <div class="reminder-foot"><span>Sent: ${escapeHtml(m.sent_at)}</span></div>
          </article>
        `
        )
        .join('')
    : '<p class="muted">Confirmation mails will appear here once Owner confirms your payment.</p>';
}

/* ==================== ROOM & STUDENT MODALS ==================== */

function openRoomModal(room = null) {
  $('#roomForm').reset();
  if (room) {
    $('#editRoomId').value = String(room.id);
    $('#roomDialogTitle').textContent = `Edit Room ${room.room_number}`;
    $('#roomSubmitBtn').textContent = 'Save Room Changes';
    $('#roomNumber').value = room.room_number;
    $('#roomFloor').value = room.floor;
    $('#roomType').value = room.room_type;
    $('#roomBeds').value = room.total_beds;
    $('#roomRent').value = room.monthly_rent;
  } else {
    $('#editRoomId').value = '';
    $('#roomDialogTitle').textContent = 'Add New Hostel Room';
    $('#roomSubmitBtn').textContent = 'Create Room';
    $('#roomFloor').value = 'Floor 1';
    $('#roomType').value = '6-Bed Dorm';
    $('#roomBeds').value = '6';
    $('#roomRent').value = '5000';
  }
  $('#roomDialog').showModal();
}

function populateStudentRoomAndBedSelects(roomSelectSel, bedSelectSel, feeInputSel, options = {}) {
  const { preselectRoomId = null, preselectBed = null, editingStudentId = null, keepExistingFee = false } = options;
  const roomSelect = $(roomSelectSel);
  const eligibleRooms = state.dashboard.rooms.filter(
    (r) => r.available_beds > 0 || (preselectRoomId && String(r.id) === String(preselectRoomId))
  );

  if (!eligibleRooms.length) {
    roomSelect.innerHTML = '<option value="">No rooms with free beds — add a room or increase beds</option>';
    $(bedSelectSel).innerHTML = '<option value="">No beds available</option>';
    return;
  }

  roomSelect.innerHTML = eligibleRooms
    .map(
      (r) =>
        `<option value="${r.id}">Room ${escapeHtml(r.room_number)} (${r.available_beds} of ${r.total_beds} beds free &bull; INR ${r.monthly_rent})</option>`
    )
    .join('');

  if (preselectRoomId && eligibleRooms.some((r) => String(r.id) === String(preselectRoomId))) {
    roomSelect.value = String(preselectRoomId);
  }
  updateBedsForRoomSelect(roomSelectSel, bedSelectSel, feeInputSel, preselectBed, editingStudentId, keepExistingFee);
}

function updateBedsForRoomSelect(roomSelectSel, bedSelectSel, feeInputSel, preselectBed = null, editingStudentId = null, keepExistingFee = false) {
  const roomId = Number($(roomSelectSel).value);
  const room = state.dashboard.rooms.find((r) => r.id === roomId);
  const bedSelect = $(bedSelectSel);
  if (!room) {
    bedSelect.innerHTML = '<option value="">Select a room</option>';
    return;
  }
  const availableBeds = room.beds.filter(
    (b) => !b.occupied || (editingStudentId && b.student && b.student.id === editingStudentId)
  );
  bedSelect.innerHTML = availableBeds
    .map((b) => `<option value="${escapeHtml(b.bed_label)}">${escapeHtml(b.bed_label)}</option>`)
    .join('');
  if (preselectBed && availableBeds.some((b) => b.bed_label === preselectBed)) {
    bedSelect.value = preselectBed;
  }
  if (!keepExistingFee && feeInputSel) {
    $(feeInputSel).value = room.monthly_rent;
  }
}

function openStudentModal(student = null, preselectRoomId = null, preselectBed = null) {
  $('#studentForm').reset();
  if (student) {
    $('#editStudentId').value = String(student.id);
    $('#studentDialogTitle').textContent = `Edit Student: ${student.full_name}`;
    $('#studentSubmitBtn').textContent = 'Save Student Changes';
    $('#studentName').value = student.full_name || '';
    $('#studentPhone').value = student.phone || '';
    $('#studentCourse').value = student.course_or_work || '';
    $('#studentDueDate').value = student.due_date || new Date().toISOString().slice(0, 10);
    $('#studentInHostel').value = student.in_hostel ? 'true' : 'false';
    $('#studentStatusNote').value = student.hostel_status_note || '';
    $('#studentFee').value = student.fee_amount;
    $('#studentLoginApproved').value = student.login_approved ? 'true' : 'false';
    $('#studentPaymentDone').value = student.payment_done ? 'true' : 'false';
    $('#studentPaymentMethod').value = student.payment_method || 'UPI';
    populateStudentRoomAndBedSelects('#studentRoom', '#studentBed', '#studentFee', {
      preselectRoomId: student.room_id,
      preselectBed: student.bed_label,
      editingStudentId: student.id,
      keepExistingFee: true,
    });
  } else {
    $('#editStudentId').value = '';
    $('#studentDialogTitle').textContent = 'Add Student & Assign Bed';
    $('#studentSubmitBtn').textContent = 'Save Student';
    $('#studentDueDate').value = new Date().toISOString().slice(0, 10);
    $('#studentInHostel').value = 'true';
    $('#studentLoginApproved').value = 'true';
    $('#studentPaymentDone').value = 'false';
    populateStudentRoomAndBedSelects('#studentRoom', '#studentBed', '#studentFee', {
      preselectRoomId,
      preselectBed,
    });
  }
  $('#paymentMethodWrap').hidden = $('#studentPaymentDone').value !== 'true';
  $('#studentDialog').showModal();
}

function setupDialogLightDismissFallback() {
  if ('closedBy' in HTMLDialogElement.prototype) return;
  for (const dialog of $$('dialog[closedby="any"]')) {
    dialog.addEventListener('click', (event) => {
      if (event.target !== dialog) return;
      const rect = dialog.getBoundingClientRect();
      const inside =
        rect.top <= event.clientY &&
        event.clientY <= rect.top + rect.height &&
        rect.left <= event.clientX &&
        event.clientX <= rect.left + rect.width;
      if (!inside) dialog.close();
    });
  }
}

function setupValidationAndAria() {
  const linkError = (el, shown) => {
    const errorId = el.dataset.error;
    if (!errorId) return;
    const ids = (el.getAttribute('aria-describedby') || '')
      .split(/\s+/)
      .filter((id) => id && id !== errorId);
    if (shown) ids.push(errorId);
    if (ids.length) el.setAttribute('aria-describedby', ids.join(' '));
    else el.removeAttribute('aria-describedby');
  };

  const supportsUserInvalid = CSS.supports('selector(:user-invalid)');
  const dirtyState = new WeakMap();

  const syncEl = (el, invalid) => {
    if (!el.matches?.('input, select, textarea')) return;
    if (!supportsUserInvalid) {
      el.classList.toggle('user-invalid-fallback', invalid);
    }
    el.setAttribute('aria-invalid', invalid ? 'true' : 'false');
    linkError(el, invalid);
  };

  $$('input, select, textarea').forEach((el) => el.setAttribute('aria-invalid', 'false'));

  document.addEventListener(
    'blur',
    (e) => {
      const el = e.target;
      if (!el.matches?.('input, select, textarea')) return;
      if (supportsUserInvalid) syncEl(el, el.matches(':user-invalid'));
      else {
        const st = dirtyState.get(el) || { interacted: false, blurred: false };
        st.blurred = true;
        dirtyState.set(el, st);
        if (st.interacted) syncEl(el, !el.validity.valid);
      }
    },
    true
  );

  document.addEventListener('input', (e) => {
    const el = e.target;
    if (!el.matches?.('input, select, textarea')) return;
    if (supportsUserInvalid) {
      if (el.hasAttribute('aria-invalid')) syncEl(el, el.matches(':user-invalid'));
    } else {
      const st = dirtyState.get(el) || { interacted: false, blurred: false };
      st.interacted = true;
      dirtyState.set(el, st);
      if (st.blurred) syncEl(el, !el.validity.valid);
    }
  });
}

function setupEventListeners() {
  // Mode switcher on Login / Sign Up view
  $$('.role-tab').forEach((btn) => {
    btn.addEventListener('click', () => {
      state.loginMode = btn.dataset.loginMode;
      $('#loginForm').reset();
      renderLoginFormForMode();
    });
  });

  // Login or Sign Up submit
  $('#loginForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!e.target.reportValidity()) return;
    const banner = $('#loginStatusBanner');
    banner.hidden = true;

    const isStudentSignup = state.loginMode === 'student-signup';
    const isOwnerSignup = state.loginMode === 'owner-signup';
    const role =
      state.loginMode === 'admin-login'
        ? 'admin'
        : state.loginMode === 'owner-login'
        ? 'owner'
        : 'student';
    const endpoint = isOwnerSignup
      ? '/api/auth/register-owner'
      : isStudentSignup
      ? '/api/auth/register'
      : '/api/auth/login';
    const payload = isOwnerSignup
      ? {
          hostel_name: $('#ownerSignupHostel').value,
          hostel_code: $('#ownerSignupCode').value,
          owner_name: $('#loginStudentName').value,
          owner_phone: $('#ownerSignupPhone').value,
          owner_email: $('#ownerSignupEmail').value,
          owner_username: $('#ownerSignupUsername').value,
          password: $('#loginPassword').value,
        }
      : isStudentSignup
      ? {
          full_name: $('#loginStudentName').value,
          phone: $('#loginIdentifier').value,
          hostel_code: $('#loginHostelCode').value,
          course_or_work: $('#loginStudentCourse').value,
          password: $('#loginPassword').value,
        }
      : {
          role,
          identifier: $('#loginIdentifier').value,
          hostel_code: $('#loginHostelCode').value,
          password: $('#loginPassword').value,
          full_name: $('#loginStudentName').value,
        };

    try {
      const res = await fetch(endpoint, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) {
        banner.className = 'status-banner is-error';
        banner.textContent = data.error || 'Authentication failed.';
        banner.hidden = false;
        return;
      }
      if (data.status === 'pending_approval') {
        banner.className = 'status-banner is-pending';
        banner.textContent = data.message;
        banner.hidden = false;
        return;
      }
      setToken(data.token);
      state.user = data;
      await loadAuthorizedView();
      showToast(`Signed in as ${data.display_name}.`);
    } catch (err) {
      banner.className = 'status-banner is-error';
      banner.textContent = err.message;
      banner.hidden = false;
    }
  });

  const makeCode = () => `HST${Math.floor(1000 + Math.random() * 9000)}`;
  $('#genSignupCodeBtn')?.addEventListener('click', () => {
    $('#ownerSignupCode').value = makeCode();
  });
  $('#genSettingsCodeBtn')?.addEventListener('click', () => {
    $('#setHostelCode').value = makeCode();
  });

  $('#ownerLogoutBtn').addEventListener('click', handleLogout);
  $('#studentLogoutBtn').addEventListener('click', handleLogout);
  $('#adminLogoutBtn').addEventListener('click', handleLogout);

  // Dashboard tabs
  $$('.tab-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      const tab = btn.dataset.tab;
      state.activeTab = tab;
      $$('.tab-btn').forEach((b) => b.classList.toggle('is-active', b === btn));
      $$('.tab-panel').forEach((panel) => {
        const active = panel.id === `panel-${tab}`;
        panel.hidden = !active;
        panel.classList.toggle('is-active', active);
      });
      if (tab === 'excel') {
        loadExcelPreview().catch((err) => showToast(err.message, 'error'));
      }
    });
  });

  // Dialog close controls
  $$('[data-close-dialog]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const dialog = document.getElementById(btn.dataset.closeDialog);
      if (dialog) dialog.close('cancel');
    });
  });

  $$('dialog').forEach((dlg) => {
    dlg.addEventListener('close', () => {
      dlg.returnValue = '';
    });
  });

  $('#openAddRoomBtn').addEventListener('click', () => openRoomModal());
  $('#openAddStudentBtn').addEventListener('click', () => openStudentModal());
  $('#openBulkImportBtn')?.addEventListener('click', () => {
    $('#bulkImportFile').value = '';
    $('#bulkPreviewSummary').hidden = true;
    $('#bulkPreviewWrap').hidden = true;
    $('#confirmBulkImportBtn').hidden = true;
    $('#downloadImportErrorsBtn').hidden = true;
    state.bulkPreview = null;
    $('#bulkImportDialog').showModal();
  });

  $('#bulkImportFile')?.addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const buf = await file.arrayBuffer();
    const bytes = new Uint8Array(buf);
    let bin = '';
    for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
    const content_b64 = btoa(bin);
    try {
      const prev = await apiFetch('/api/students/import/preview', {
        method: 'POST',
        body: JSON.stringify({ file_name: file.name, content_b64 }),
      });
      state.bulkPreview = prev;
      $('#bulkPreviewSummary').hidden = false;
      $('#bulkPreviewSummary').innerHTML = `
        <span class="pill pill-in">Total: ${prev.total_rows}</span>
        <span class="pill pill-paid">Valid: ${prev.valid_rows.length}</span>
        <span class="pill pill-out">Duplicates: ${prev.duplicate_rows.length}</span>
        <span class="pill pill-pending">Errors: ${prev.error_rows.length}</span>
      `;
      const allPreview = [
        ...prev.valid_rows.map((r) => ({ ...r, _status: 'VALID', _reason: `${r.room_number} ${r.bed_label}` })),
        ...prev.duplicate_rows.map((r) => ({ ...r, _status: 'DUPLICATE', _reason: r.reason })),
        ...prev.error_rows.map((r) => ({ ...r, _status: 'ERROR', _reason: r.reason })),
      ];
      $('#bulkPreviewTable').innerHTML = `
        <thead><tr><th>Row</th><th>Name</th><th>Phone</th><th>Status</th><th>Details</th></tr></thead>
        <tbody>${allPreview
          .slice(0, 50)
          .map(
            (r) => `<tr><td>${r.row_number}</td><td>${escapeHtml(r.full_name)}</td><td>${escapeHtml(r.phone)}</td><td><strong>${r._status}</strong></td><td>${escapeHtml(r._reason)}</td></tr>`
          )
          .join('')}</tbody>
      `;
      $('#bulkPreviewWrap').hidden = false;
      $('#confirmBulkImportBtn').hidden = prev.valid_rows.length === 0;
      $('#downloadImportErrorsBtn').hidden = prev.error_rows.length + prev.duplicate_rows.length === 0;
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  $('#confirmBulkImportBtn')?.addEventListener('click', async () => {
    if (!state.bulkPreview?.valid_rows?.length) return;
    try {
      const data = await apiFetch('/api/students/import/confirm', {
        method: 'POST',
        body: JSON.stringify({
          file_name: state.bulkPreview.file_name,
          valid_rows: state.bulkPreview.valid_rows,
        }),
      });
      $('#bulkImportDialog').close('imported');
      applyOwnerDashboard(data);
      showToast(data.action_message);
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  $('#downloadImportErrorsBtn')?.addEventListener('click', async () => {
    if (!state.bulkPreview) return;
    const allErrs = [...state.bulkPreview.error_rows, ...state.bulkPreview.duplicate_rows];
    const res = await fetch('/api/students/import/error-report', {
      method: 'POST',
      headers: authHeaders(),
      body: JSON.stringify({ error_rows: allErrs }),
    });
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'import_error_report.csv';
    a.click();
    URL.revokeObjectURL(url);
  });

  $('#studentRoom').addEventListener('change', () => {
    const editingId = $('#editStudentId').value ? Number($('#editStudentId').value) : null;
    updateBedsForRoomSelect('#studentRoom', '#studentBed', '#studentFee', null, editingId, Boolean(editingId));
  });
  $('#approveReqRoom').addEventListener('change', () => {
    updateBedsForRoomSelect('#approveReqRoom', '#approveReqBed', '#approveReqFee');
  });

  $('#studentPaymentDone').addEventListener('change', () => {
    $('#paymentMethodWrap').hidden = $('#studentPaymentDone').value !== 'true';
  });

  // Add / Edit Room submit
  $('#roomForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!e.target.reportValidity()) return;
    const roomId = $('#editRoomId').value;
    const payload = {
      room_number: $('#roomNumber').value,
      floor: $('#roomFloor').value,
      room_type: $('#roomType').value,
      total_beds: Number($('#roomBeds').value),
      monthly_rent: Number($('#roomRent').value),
    };
    try {
      const data = await apiFetch(roomId ? `/api/rooms/${roomId}` : '/api/rooms', {
        method: roomId ? 'PUT' : 'POST',
        body: JSON.stringify(payload),
      });
      $('#roomDialog').close('saved');
      applyOwnerDashboard(data);
      showToast(data.action_message || 'Room saved.');
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  // Add / Edit Student submit
  $('#studentForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!e.target.reportValidity()) return;
    const sid = $('#editStudentId').value;
    const payDone = $('#studentPaymentDone').value === 'true';
    const payload = {
      full_name: $('#studentName').value,
      phone: $('#studentPhone').value,
      course_or_work: $('#studentCourse').value,
      room_id: $('#studentRoom').value,
      bed_label: $('#studentBed').value,
      in_hostel: $('#studentInHostel').value === 'true',
      hostel_status_note: $('#studentStatusNote').value,
      fee_amount: Number($('#studentFee').value),
      due_date: $('#studentDueDate').value,
      login_approved: $('#studentLoginApproved').value === 'true',
      payment_done: payDone,
      payment_method: payDone ? $('#studentPaymentMethod').value : '',
      password: $('#studentPassword').value,
    };
    try {
      const data = await apiFetch(sid ? `/api/students/${sid}` : '/api/students', {
        method: sid ? 'PUT' : 'POST',
        body: JSON.stringify(payload),
      });
      $('#studentDialog').close('saved');
      applyOwnerDashboard(data);
      showToast(data.action_message || 'Student saved.');
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  // Record Payment submit
  $('#recordPaymentForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const sid = Number($('#payStudentId').value);
    const method = $('#confirmPayMethod').value;
    try {
      const data = await apiFetch(`/api/students/${sid}/payment`, {
        method: 'POST',
        body: JSON.stringify({ payment_done: true, payment_method: method }),
      });
      $('#recordPaymentDialog').close('paid');
      if (state.user.role === 'owner') applyOwnerDashboard(data);
      else applyStudentPortal(data);
      showToast(data.action_message);
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  // Approve new mobile login request modal submit
  $('#approveNewLoginForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const rid = Number($('#approveReqId').value);
    try {
      const data = await apiFetch(`/api/login-requests/${rid}/approve`, {
        method: 'POST',
        body: JSON.stringify({
          room_id: $('#approveReqRoom').value,
          bed_label: $('#approveReqBed').value,
          fee_amount: Number($('#approveReqFee').value),
        }),
      });
      $('#approveNewLoginDialog').close('approved');
      applyOwnerDashboard(data);
      showToast(data.action_message);
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  // Owner Settings submit
  $('#ownerSettingsForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!e.target.reportValidity()) return;
    try {
      const data = await apiFetch('/api/settings', {
        method: 'POST',
        body: JSON.stringify({
          hostel_name: $('#setHostelName').value,
          hostel_code: $('#setHostelCode').value,
          owner_name: $('#setOwnerName').value,
          owner_email: $('#setOwnerEmail').value,
          owner_phone: $('#setOwnerPhone').value,
          owner_username: $('#setOwnerUsername').value,
          owner_password: $('#setOwnerPassword').value,
          upi_id: $('#setUpiId').value,
          upi_payee_name: $('#setUpiPayeeName').value,
          bank_name: $('#setBankName').value,
          bank_branch: $('#setBankBranch').value,
          bank_account_name: $('#setBankAccountName').value,
          bank_account_number: $('#setBankAccountNumber').value,
          bank_ifsc: $('#setBankIfsc').value,
          smtp_host: $('#setSmtpHost').value,
          smtp_port: Number($('#setSmtpPort').value || 587),
          smtp_user: $('#setSmtpUser').value,
          smtp_password: $('#setSmtpPass').value,
        }),
      });
      $('#setSmtpPass').value = '';
      $('#setOwnerPassword').value = '';
      applyOwnerDashboard(data);
      showToast(data.action_message);
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  // Student UPI QR / Bank Payment submit
  $('#studentPayForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    try {
      const data = await apiFetch('/api/payments/submit', {
        method: 'POST',
        body: JSON.stringify({
          payment_method: $('#spPayMethod').value,
          reference_id: $('#spPayRef').value,
        }),
      });
      $('#studentPayDialog').close('submitted');
      applyStudentPortal(data);
      showToast(data.action_message || 'Payment submitted for 24h Owner verification.');
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  // Batch reminders & Force Excel sync
  const runBatchReminders = async () => {
    try {
      const data = await apiFetch('/api/reminders/process-all', { method: 'POST', body: '{}' });
      applyOwnerDashboard(data);
      showToast(data.action_message);
    } catch (err) {
      showToast(err.message, 'error');
    }
  };
  $('#processAllBtn').addEventListener('click', runBatchReminders);
  $('#panelProcessAllBtn').addEventListener('click', runBatchReminders);

  $('#syncExcelBtn').addEventListener('click', async () => {
    try {
      const data = await apiFetch('/api/excel/sync', { method: 'POST', body: '{}' });
      applyOwnerDashboard(data);
      await loadExcelPreview();
      showToast(data.action_message);
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  // Student Portal presence buttons
  $('#spMarkInBtn').addEventListener('click', async () => {
    try {
      const me = state.studentPortal.me;
      const data = await apiFetch(`/api/students/${me.id}/presence`, {
        method: 'POST',
        body: JSON.stringify({ in_hostel: true, note: 'Present in Hostel' }),
      });
      applyStudentPortal(data);
      showToast(data.action_message);
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  $('#spMarkOutBtn').addEventListener('click', async () => {
    try {
      const me = state.studentPortal.me;
      const data = await apiFetch(`/api/students/${me.id}/presence`, {
        method: 'POST',
        body: JSON.stringify({ in_hostel: false, note: 'Not in Hostel' }),
      });
      applyStudentPortal(data);
      showToast(data.action_message);
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  // Filters
  $('#studentSearch').addEventListener('input', renderStudents);
  $('#presenceFilter').addEventListener('change', renderStudents);
  $('#paymentFilter').addEventListener('change', renderStudents);
  $('#activitySearch').addEventListener('input', renderActivityMonitor);

  // Delegated click handlers
  document.addEventListener('click', async (e) => {
    const themeBtn = e.target.closest('[data-theme-choice]');
    if (themeBtn) {
      applyTheme(themeBtn.dataset.themeChoice);
      return;
    }

    const admToggleBtn = e.target.closest('[data-admin-toggle-hostel]');
    if (admToggleBtn) {
      const hid = Number(admToggleBtn.dataset.adminToggleHostel);
      const isActive = admToggleBtn.dataset.nextActive === 'true';
      try {
        const data = await apiFetch(`/api/admin/hostels/${hid}/toggle`, {
          method: 'POST',
          body: JSON.stringify({ is_active: isActive }),
        });
        applyAdminDashboard(data);
        showToast(data.action_message);
      } catch (err) {
        showToast(err.message, 'error');
      }
      return;
    }

    const admDelBtn = e.target.closest('[data-admin-del-hostel]');
    if (admDelBtn) {
      const hid = Number(admDelBtn.dataset.adminDelHostel);
      try {
        const data = await apiFetch(`/api/admin/hostels/${hid}`, { method: 'DELETE' });
        applyAdminDashboard(data);
        showToast(data.action_message);
      } catch (err) {
        showToast(err.message, 'error');
      }
      return;
    }

    const fillChip = e.target.closest('[data-fill-login]');
    if (fillChip) {
      $('#loginIdentifier').value = fillChip.dataset.fillLogin;
      $('#loginPassword').value = fillChip.dataset.fillPass || '';
      if (state.demoAccounts?.hostel_code && $('#loginHostelCode')) {
        $('#loginHostelCode').value = state.demoAccounts.hostel_code;
      }
      if (fillChip.dataset.fillName) $('#loginStudentName').value = fillChip.dataset.fillName;
      if (fillChip.dataset.fillCourse) $('#loginStudentCourse').value = fillChip.dataset.fillCourse;
      return;
    }

    if (e.target.id === 'spPayNowBtn') {
      const { owner_payment_details } = state.studentPortal;
      $('#spQrImage').src = `/api/qr?data=${encodeURIComponent(owner_payment_details.upi_uri)}`;
      $('#spUpiIdText').textContent = owner_payment_details.upi_id;
      $('#spBankDetails').innerHTML = `
        <div><strong>Bank:</strong> ${escapeHtml(owner_payment_details.bank_name)} (${escapeHtml(owner_payment_details.bank_branch)})</div>
        <div><strong>Account Name:</strong> ${escapeHtml(owner_payment_details.bank_account_name)}</div>
        <div><strong>Account No:</strong> <code>${escapeHtml(owner_payment_details.bank_account_number)}</code></div>
        <div><strong>IFSC:</strong> <code>${escapeHtml(owner_payment_details.bank_ifsc)}</code></div>
      `;
      $('#spPayRef').value = '';
      $('#studentPayDialog').showModal();
      return;
    }

    const confirmTxBtn = e.target.closest('[data-confirm-tx]');
    if (confirmTxBtn) {
      const txId = Number(confirmTxBtn.dataset.confirmTx);
      try {
        const data = await apiFetch(`/api/transactions/${txId}/confirm`, { method: 'POST', body: '{}' });
        applyOwnerDashboard(data);
        showToast(data.action_message);
      } catch (err) {
        showToast(err.message, 'error');
      }
      return;
    }

    const rejectTxBtn = e.target.closest('[data-reject-tx]');
    if (rejectTxBtn) {
      const txId = Number(rejectTxBtn.dataset.rejectTx);
      try {
        const data = await apiFetch(`/api/transactions/${txId}/reject`, { method: 'POST', body: '{}' });
        applyOwnerDashboard(data);
        showToast(data.action_message);
      } catch (err) {
        showToast(err.message, 'error');
      }
      return;
    }

    const editRoomBtn = e.target.closest('[data-edit-room]');
    if (editRoomBtn) {
      const rid = Number(editRoomBtn.dataset.editRoom);
      const room = state.dashboard.rooms.find((r) => r.id === rid);
      if (room) openRoomModal(room);
      return;
    }

    const delRoomBtn = e.target.closest('[data-delete-room]');
    if (delRoomBtn) {
      const rid = Number(delRoomBtn.dataset.deleteRoom);
      try {
        const data = await apiFetch(`/api/rooms/${rid}`, { method: 'DELETE' });
        applyOwnerDashboard(data);
        showToast(data.action_message);
      } catch (err) {
        showToast(err.message, 'error');
      }
      return;
    }

    const assignBtn = e.target.closest('[data-assign-room]');
    if (assignBtn) {
      openStudentModal(null, assignBtn.dataset.assignRoom, assignBtn.dataset.assignBed);
      return;
    }

    const editStBtn = e.target.closest('[data-edit-student]');
    if (editStBtn) {
      const sid = Number(editStBtn.dataset.editStudent);
      const st = state.dashboard.students.find((s) => s.id === sid);
      if (st) openStudentModal(st);
      return;
    }

    const presenceBtn = e.target.closest('[data-toggle-presence]');
    if (presenceBtn) {
      const sid = Number(presenceBtn.dataset.togglePresence);
      try {
        const data = await apiFetch(`/api/students/${sid}/presence`, { method: 'POST', body: '{}' });
        applyOwnerDashboard(data);
        showToast(data.action_message);
      } catch (err) {
        showToast(err.message, 'error');
      }
      return;
    }

    const loginAppBtn = e.target.closest('[data-toggle-login-approval]');
    if (loginAppBtn) {
      const sid = Number(loginAppBtn.dataset.toggleLoginApproval);
      const approved = loginAppBtn.dataset.nextApproved === 'true';
      try {
        const data = await apiFetch(`/api/students/${sid}/login-approval`, {
          method: 'POST',
          body: JSON.stringify({ approved }),
        });
        applyOwnerDashboard(data);
        showToast(data.action_message);
      } catch (err) {
        showToast(err.message, 'error');
      }
      return;
    }

    const approveReqBtn = e.target.closest('[data-approve-req]');
    if (approveReqBtn) {
      const rid = Number(approveReqBtn.dataset.approveReq);
      const req = state.dashboard.login_requests.find((r) => r.id === rid);
      if (!req) return;
      if (req.student_id) {
        try {
          const data = await apiFetch(`/api/login-requests/${rid}/approve`, { method: 'POST', body: '{}' });
          applyOwnerDashboard(data);
          showToast(data.action_message);
        } catch (err) {
          showToast(err.message, 'error');
        }
      } else {
        $('#approveReqId').value = String(rid);
        $('#approveNewLoginSummary').textContent = `Accept new student ${req.student_name} (${req.phone}) and assign a room and bed:`;
        populateStudentRoomAndBedSelects('#approveReqRoom', '#approveReqBed', '#approveReqFee');
        $('#approveNewLoginDialog').showModal();
      }
      return;
    }

    const rejectReqBtn = e.target.closest('[data-reject-req]');
    if (rejectReqBtn) {
      const rid = Number(rejectReqBtn.dataset.rejectReq);
      try {
        const data = await apiFetch(`/api/login-requests/${rid}/reject`, { method: 'POST', body: '{}' });
        applyOwnerDashboard(data);
        showToast(data.action_message);
      } catch (err) {
        showToast(err.message, 'error');
      }
      return;
    }

    const payBtn = e.target.closest('[data-open-pay]');
    if (payBtn) {
      const sid = Number(payBtn.dataset.openPay);
      const st = state.dashboard.students.find((s) => s.id === sid);
      if (!st) return;
      $('#payStudentId').value = String(sid);
      $('#recordPaymentSummary').textContent = `Confirm payment of INR ${Number(st.fee_amount).toLocaleString('en-IN')} for ${st.full_name} (Room ${st.room_number}, ${st.bed_label}). This will immediately update hostel_payments.xlsx.`;
      $('#recordPaymentDialog').showModal();
      return;
    }

    const pendingBtn = e.target.closest('[data-mark-pending]');
    if (pendingBtn) {
      const sid = Number(pendingBtn.dataset.markPending);
      try {
        const data = await apiFetch(`/api/students/${sid}/payment`, {
          method: 'POST',
          body: JSON.stringify({ payment_done: false, send_reminder_if_pending: true }),
        });
        applyOwnerDashboard(data);
        showToast(data.action_message);
      } catch (err) {
        showToast(err.message, 'error');
      }
      return;
    }

    const remindBtn = e.target.closest('[data-remind-owner]');
    if (remindBtn) {
      const sid = Number(remindBtn.dataset.remindOwner);
      try {
        const data = await apiFetch(`/api/students/${sid}/remind`, { method: 'POST', body: '{}' });
        applyOwnerDashboard(data);
        showToast(data.action_message);
      } catch (err) {
        showToast(err.message, 'error');
      }
      return;
    }

    const delBtn = e.target.closest('[data-delete-student]');
    if (delBtn) {
      const sid = Number(delBtn.dataset.deleteStudent);
      try {
        const data = await apiFetch(`/api/students/${sid}`, { method: 'DELETE' });
        applyOwnerDashboard(data);
        showToast(data.action_message);
      } catch (err) {
        showToast(err.message, 'error');
      }
      return;
    }

    const sheetBtn = e.target.closest('[data-sheet]');
    if (sheetBtn) {
      state.activeSheet = sheetBtn.dataset.sheet;
      renderExcelPreview();
      return;
    }

    const copyBtn = e.target.closest('[data-copy-msg]');
    if (copyBtn) {
      navigator.clipboard?.writeText(copyBtn.dataset.copyMsg).then(
        () => showToast('Reminder message copied to clipboard.'),
        () => showToast('Could not copy message.', 'error')
      );
    }
  });
}

initTheme();
setupDialogLightDismissFallback();
setupValidationAndAria();
setupEventListeners();
bootstrap().catch((err) => showToast(err.message, 'error'));
