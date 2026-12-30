/* ============================================================================
   BSL BOKARO — FIRE EXTINGUISHER SUITE v2.0 (v14.0 + Date-Wise Entry Delete)
- User ID + 4-Digit PIN (No Password)
- Photo Upload + Compressed Thumbnail + Auto Today Checking Date
- Auto Next Due Date (+1 Year from Checking Date)
- Auto-Fetch Previous Data on Number/Photo + Manual Edit
- Complete Date-Wise Check History + Check Count + Last Photo + Per-Date Delete
- Pure Summary, Daily Summary, Areawise Summary
- Full Excel (.xls) Export + CSV + CISF/SAIL Print Header
- Offline OCR (filename/pattern + Browser TextDetector API)
- Real-Time PC <-> Mobile Sync (Firebase RTDB)
   ============================================================================ */

const DEFAULT_EMAIL = 'firewingbsl@gmail.com';
const DEFAULT_PIN = '2026';
const STORAGE_DB_KEY = 'bsl_ext_db_v2';
const STORAGE_LOGS_KEY = 'bsl_ext_logs_v2';
const STORAGE_AUTH_KEY = 'bsl_ext_auth_v2';
const PAGE_SIZE = 100;

let EXT_DB = [];      // [id, number, cap, dept, loc, chk1, chk2, chk3, chk4, action, remarks, dueDate]
let CHECK_LOGS = {};  // { "11001": [ { date: "10.12.2026", due: "10.12.2027", dept, loc, action, remarks, photo: "data:image/jpeg;base64,..." } ] }
let AUTH = null;
let pinBuffer = '';
let activeView = 'home';
let activeSheet = 'MASTER';
let currentPage = 1;
let currentScanPhoto = ''; // compressed base64 data URL

// ---------------- DATE HELPERS ----------------
function todayISO() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
}
function isoToDDMMYYYY(iso) {
  if (!iso || !iso.includes('-')) return '';
  const [y, m, d] = iso.split('-');
  return `${d}.${m}.${y}`;
}
function ddmmyyyyToISO(s) {
  const m = String(s || '').trim().match(/^(\d{1,2})[.\/\-](\d{1,2})[.\/\-](\d{4})$/);
  if (!m) return '';
  return `${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`;
}
function addOneYearDDMMYYYY(ddmmyyyy) {
  const m = String(ddmmyyyy || '').trim().match(/^(\d{1,2})[.\/\-](\d{1,2})[.\/\-](\d{4})$/);
  if (!m) return '';
  const d = m[1].padStart(2,'0'), mo = m[2].padStart(2,'0'), y = parseInt(m[3], 10) + 1;
  return `${d}.${mo}.${y}`;
}

// ---------------- TYPE / STATUS HELPERS ----------------
function getExtType(num) {
  const s = String(num || '').trim();
  if (s.startsWith('1')) return 'WATER';
  if (s.startsWith('2')) return 'FOAM';
  if (s.startsWith('3')) return 'CO2';
  if (s.startsWith('4')) return 'DCP';
  return 'OTHER';
}
function getExtStatus(rem) {
  const u = String(rem || '').trim().toUpperCase();
  if (u === 'OK' || u === 'SERVICEABLE') return 'OK';
  if (u.includes('MISPLAC') || u.includes('MISSING') || u.includes('ROBBERY')) return 'MISSING';
  if (u.includes('WITHDRAW') || u.includes('CONDEMN')) return 'WITHDRAW';
  if (u.includes('EMPTY')) return 'EMPTY';
  return 'OTHER';
}
function esc(s) {
  return String(s || '').replace(/[&<>"']/g, m => ({ '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;' }[m]));
}
function toast(msg) {
  const t = document.getElementById('toast');
  if (!t) return;
  t.textContent = msg; t.style.display = 'block';
  clearTimeout(window._tt);
  window._tt = setTimeout(() => t.style.display = 'none', 2800);
}
function printWithHeader() {
  const sub = document.getElementById('printSubTitle');
  if (sub) sub.textContent = `${activeView.toUpperCase()} (${activeSheet}) — PRINTED ON ${isoToDDMMYYYY(todayISO())}`;
  window.print();
}

// ---------------- AUTH (USER ID + 4-DIGIT PIN ONLY, NO PASSWORD) ----------------
function loadAuth() {
  try { AUTH = JSON.parse(localStorage.getItem(STORAGE_AUTH_KEY) || 'null'); } catch { AUTH = null; }
  if (!AUTH) AUTH = { loggedIn: false, email: DEFAULT_EMAIL, pin: DEFAULT_PIN, cloudUrl: '' };
}
function saveAuth() { try { localStorage.setItem(STORAGE_AUTH_KEY, JSON.stringify(AUTH)); } catch (e) {} }

async function handleLogin() {
  const rawEmailOrId = (document.getElementById('loginEmail')?.value || '').trim();
  const rawUid = (
    document.getElementById('loginUserId')?.value ||
    document.getElementById('loginUniqueId')?.value ||
    ''
  ).trim();
  const cu = (document.getElementById('loginCloudUrl')?.value || '').trim();
  const err = document.getElementById('loginErr');

  let em = rawEmailOrId.toLowerCase();
  let uid = rawUid;

  // Agar user ne email box me digits (User ID) daal diya aur userId box khaali hai
  if (!uid && /^\d+$/.test(rawEmailOrId)) {
    uid = rawEmailOrId;
    em = String(DEFAULT_EMAIL || 'firewingbsl@gmail.com').toLowerCase();
  }

  if (!uid && !em) {
    if (err) err.textContent = 'User ID enter karein!';
    return;
  }

  if (cu) AUTH.cloudUrl = cu;

  const rawUsers = await fetchUsersFromCloud();
  const users = Array.isArray(rawUsers)
    ? rawUsers
    : Array.isArray(rawUsers?.users)
      ? rawUsers.users
      : rawUsers && typeof rawUsers === 'object'
        ? Object.values(rawUsers)
        : [];

  const matchedUser = users.find(u => {
    if (!u || typeof u !== 'object') return false;
    const uEmail = String(u.email || '').trim().toLowerCase();
    const uId = String(u.id ?? u.userId ?? u.uniqueId ?? '').trim();
    if (uid) return uId === uid;
    return Boolean(uEmail && em && uEmail === em);
  });

  const isAdminShared =
    uid === '120500578' ||
    (!uid && em === 'firewingbsl@gmail.com');

  if (!matchedUser && !isAdminShared) {
    if (err) err.textContent = `User not found (loaded: ${users.length})`;
    return;
  }

  if (err) err.textContent = '';

  const resolvedId = String(matchedUser?.id ?? matchedUser?.userId ?? uid ?? '120500578').trim();
  const resolvedName =
    matchedUser?.name ||
    matchedUser?.fullName ||
    (resolvedId === '120500578' ? 'HC/FIRE RAHUL KUMAR' : resolvedId);
  const resolvedRole = String(
    matchedUser?.role || (resolvedId === '120500578' ? 'ADMIN' : 'USER')
  ).toUpperCase();

  AUTH.loggedIn = true;
  AUTH.email = em || String(DEFAULT_EMAIL || 'firewingbsl@gmail.com').toLowerCase();
  AUTH.userId = resolvedId;
  AUTH.userName = resolvedName;
  AUTH.name = resolvedName;
  AUTH.role = resolvedRole;
  AUTH.currentUser = {
    ...(matchedUser && typeof matchedUser === 'object' ? matchedUser : {}),
    id: resolvedId,
    userId: resolvedId,
    email: AUTH.email,
    name: resolvedName,
    role: resolvedRole
  };

  saveAuth();
  if (typeof applyRoleUI === 'function') applyRoleUI(resolvedRole);
  if (typeof applyLoggedInUserToCheckBy === 'function') applyLoggedInUserToCheckBy();

  document.getElementById('loginScreen')?.classList.add('hidden');
  if (typeof openPinScreen === 'function') openPinScreen();
}
function openPinScreen() {
  pinBuffer = ''; updatePinDots();
  const err = document.getElementById('pinErr'); if (err) err.textContent = '';
  const sub = document.getElementById('pinSub'); if (sub) sub.textContent = `User: ${AUTH.email} • Default PIN: 2026`;
  document.getElementById('pinScreen')?.classList.remove('hidden');
}
function pinPress(d) {
  if (pinBuffer.length >= 4) return;
  pinBuffer += d; updatePinDots();
  if (pinBuffer.length === 4) {
    setTimeout(() => {
      if (pinBuffer === (AUTH.pin || DEFAULT_PIN)) {
        document.getElementById('pinScreen')?.classList.add('hidden');
        renderAll();
        toast('Welcome to BSL Fire Extinguisher App!');
        if (AUTH.cloudUrl) fetchFromCloud(false);
      } else {
        const err = document.getElementById('pinErr');
        if (err) err.textContent = 'Galat PIN! (Default: 2026)';
        pinBuffer = '';
        updatePinDots();
      }
    }, 90);
  }
} 
function pinBack() { pinBuffer = pinBuffer.slice(0, -1); updatePinDots(); }
function pinClear() { pinBuffer = ''; updatePinDots(); }
function updatePinDots() {
  for (let i = 0; i < 4; i++) {
    const el = document.getElementById('dot' + i);
    if (el) el.classList.toggle('filled', i < pinBuffer.length);
  }
}
function lockApp() { openPinScreen(); }
function switchAccount() {
  AUTH.loggedIn = false; saveAuth();
  document.getElementById('pinScreen')?.classList.add('hidden');
  document.getElementById('loginScreen')?.classList.remove('hidden');
}
function changePinPrompt() {
  const n = prompt('Naya 4-digit PIN dalein:', AUTH.pin || DEFAULT_PIN);
  if (!n) return;
  if (!/^\d{4}$/.test(n.trim())) { toast('PIN 4 digits ka number hona chahiye!'); return; }
  AUTH.pin = n.trim(); saveAuth(); toast('4-Digit PIN updated!');
}

// ---------------- STORAGE ----------------
function loadDB() {
  try {
    const raw = localStorage.getItem('bsl_ext_db_v2') || localStorage.getItem(STORAGE_DB_KEY);
    if (raw) {
      const p = JSON.parse(raw);
      if (Array.isArray(p) && p.length) {
        EXT_DB = p;
        window.EXT_DB = EXT_DB;
      }
    }
  } catch (e) {
    console.warn('loadDB parse error:', e);
  }
  if (!EXT_DB.length && Array.isArray(window.INITIAL_EXT_DATA)) {
    EXT_DB = window.INITIAL_EXT_DATA.map(r => r.slice());
    window.EXT_DB = EXT_DB;
  }
  try {
    const lg = localStorage.getItem(STORAGE_LOGS_KEY);
    if (lg) CHECK_LOGS = JSON.parse(lg) || {};
  } catch { CHECK_LOGS = {}; }
}
  function saveDB(triggerCloud = true) {
  try {
    localStorage.setItem(STORAGE_DB_KEY, JSON.stringify(EXT_DB));
    localStorage.setItem(STORAGE_LOGS_KEY, JSON.stringify(CHECK_LOGS));
    const pill = document.getElementById('syncStatusPill');
    if (pill) pill.textContent = '💾 Local';
  } catch (e) {
    toast('Storage full — Backup JSON download karein.');
  }
  if (triggerCloud && AUTH && AUTH.cloudUrl) syncToCloud(false);
}
function resetToExcelData() {
  if (!confirm('Original Excel records wapas load karein? (Local checks clear honge)')) return;
  localStorage.removeItem(STORAGE_DB_KEY);
  localStorage.removeItem(STORAGE_LOGS_KEY);
  EXT_DB = []; CHECK_LOGS = {};
  loadDB(); renderAll(); toast('Reset complete!');
}

// ---------------- CLOUD SYNC (PC <-> MOBILE REAL-TIME) ----------------
function getFirebaseBaseUrl() {
  const raw = (AUTH.cloudUrl || 'https://bsl-agnishamak-default-rtdb.firebaseio.com/extinguisher.json').trim();
  return raw.replace(/\/extinguisher\.json.*$/i, '').replace(/\/+$/, '');
}

function getLocalUsersRegistry() {
  const keys = ['bsl_users_v1', 'bsl_ext_users_v1', 'BSL_USERS', 'users'];
  for (const k of keys) {
    try {
      const raw = localStorage.getItem(k);
      if (!raw) continue;
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length) return parsed;
      if (parsed && Array.isArray(parsed.users) && parsed.users.length) return parsed.users;
    } catch {}
  }
  return [];
}

function saveLocalUsersRegistry(usersList) {
  if (!Array.isArray(usersList)) return;
  try {
    localStorage.setItem('bsl_users_v1', JSON.stringify(usersList));
  } catch {}
}

async function syncUsersToCloud(usersList) {
  const base = getFirebaseBaseUrl();
  if (!base) return;
  const list = Array.isArray(usersList) && usersList.length ? usersList : getLocalUsersRegistry();
  saveLocalUsersRegistry(list);
  try {
    await fetch(`${base}/users.json`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ updatedAt: new Date().toISOString(), users: list })
    });
  } catch (e) {
    console.warn('Users cloud sync failed:', e);
  }
}

async function fetchUsersFromCloud() {
  const base = getFirebaseBaseUrl();
  const localUsers = getLocalUsersRegistry();
  if (!base) return localUsers;
  try {
    const res = await fetch(`${base}/users.json?_t=` + Date.now());
    if (!res.ok) return localUsers;
    const data = await res.json();
    const cloudUsers = Array.isArray(data?.users) ? data.users : [];
    if (!cloudUsers.length) return localUsers;

    const mergedMap = new Map();
    [...localUsers, ...cloudUsers].forEach(u => {
      if (!u) return;
      const key = String(u.userId || u.uniqueId || u.id || u.email || '').trim().toLowerCase();
      if (key) mergedMap.set(key, { ...(mergedMap.get(key) || {}), ...u });
    });
    const merged = Array.from(mergedMap.values());
    saveLocalUsersRegistry(merged);
    if (Array.isArray(AUTH.users)) AUTH.users = merged;
    return merged;
  } catch {
    return localUsers;
  }
}

function applyLoggedInUserToCheckBy() {
  const activeName = (
    AUTH?.currentUser?.name ||
    AUTH?.userName ||
    AUTH?.name ||
    localStorage.getItem('bsl_active_user_name') ||
    ''
  ).trim();
  if (!activeName) return;
  try { localStorage.setItem('bsl_active_user_name', activeName); } catch {}

  const cb = document.getElementById('sCheckedBy') || document.getElementById('checkBy');
  if (cb) {
    cb.value = activeName;
    cb.readOnly = true;
  }
}

async function syncToCloud(showMsg) {
  const url = (AUTH.cloudUrl || '').trim();
  if (!url) { if (showMsg) toast('Pehle Settings me Firebase URL save karein!'); return; }
  try {
    const pill = document.getElementById('syncStatusPill'); if (pill) pill.textContent = '⏳ Sync';
    const res = await fetch(url, {
      method: 'PUT',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ updatedAt: new Date().toISOString(), count: EXT_DB.length, data: EXT_DB, logs: CHECK_LOGS })
    });
    if (res.ok) {
      await syncUsersToCloud(AUTH.users || getLocalUsersRegistry());
      if (pill) pill.textContent = '☁️ Synced';
      const box = document.getElementById('syncStatusBox');
      if (box) box.textContent = `Synced ${EXT_DB.length} extinguishers & logs (${new Date().toLocaleTimeString('en-IN')}).`;
      if (showMsg) toast('PC & Mobile Cloud Sync complete!');
    } else throw new Error('HTTP ' + res.status);
  } catch (err) {
    const pill = document.getElementById('syncStatusPill'); if (pill) pill.textContent = '⚠️ Offline';
    if (showMsg) toast('Sync failed: ' + err.message);
  }
}

async function fetchFromCloud(showMsg) {
  const url = (AUTH.cloudUrl || '').trim();
  if (!url) { if (showMsg) toast('Pehle Firebase URL save karein!'); return; }
  try {
    await fetchUsersFromCloud();
    const res = await fetch(url + (url.includes('?') ? '&' : '?') + '_t=' + Date.now());
    const json = await res.json();
    if (json && Array.isArray(json.data) && json.data.length) {
      EXT_DB = json.data;
      if (json.logs && typeof json.logs === 'object') CHECK_LOGS = json.logs;
      saveDB(false); renderAll(); applyLoggedInUserToCheckBy();
      const pill = document.getElementById('syncStatusPill'); if (pill) pill.textContent = '☁️ Synced';
      if (showMsg) toast(`Cloud se ${EXT_DB.length} records fetch ho gaye!`);
    } else if (showMsg) toast('Cloud par koi data nahi mila.');
  } catch (err) { if (showMsg) toast('Fetch failed: ' + err.message); }
}

function saveCloudUrlAndSync() {
  AUTH.cloudUrl = (document.getElementById('settingsCloudUrl')?.value || '').trim();
  saveAuth(); syncToCloud(true);
}
// ---------------- NAVIGATION ----------------
function showView(v) {
  activeView = v;
  document.querySelectorAll('.view').forEach(el => el.classList.remove('active'));
  const t = document.getElementById('view-' + v) || document.getElementById('view-home');
  if (t) t.classList.add('active');
  document.querySelectorAll('.nav-item').forEach(b => b.classList.toggle('active', b.dataset.view === v));
  if (v === 'home') renderHome();
  else if (v === 'scan') {
    const cd = document.getElementById('sCheckDate');
    if (cd && !cd.value) { cd.value = todayISO(); updateNextDueFromCheck(); }
  } else if (v === 'daily') {
    const dp = document.getElementById('dailyDatePicker');
    if (dp && !dp.value) dp.value = todayISO();
    renderDailySummary();
  } else if (v === 'list') renderList();
  else if (v === 'areawise') renderAreawise();
  else if (v === 'settings') {
    const cu = document.getElementById('settingsCloudUrl');
    if (cu) cu.value = AUTH.cloudUrl || '';
  }
}
function openListView(sheet) {
  activeSheet = sheet; currentPage = 1;
  const tabs = document.getElementById('extTypeTabs');
  if (tabs) tabs.value = sheet;
  showView('list');
}
function onFilterChange() { currentPage = 1; renderList(); }
function renderAll() {
  populateDeptDropdown();
  if (activeView === 'home') renderHome();
  else if (activeView === 'daily') renderDailySummary();
  else if (activeView === 'list') renderList();
  else if (activeView === 'areawise') renderAreawise();
}
function populateDeptDropdown() {
  const sel = document.getElementById('extDeptFilter');
  if (!sel) return;
  const prev = sel.value;
  const depts = Array.from(new Set(EXT_DB.map(r => r[3]).filter(Boolean))).sort();
  sel.innerHTML = `<option value="">All Departments (${depts.length})</option>` +
    depts.map(d => `<option value="${esc(d)}" ${d === prev ? 'selected' : ''}>${esc(d)}</option>`).join('');
}

// ---------------- HERO SEARCH -> FULL DETAIL + LAST PHOTO ----------------
function searchHeroExt() {
  const q = (document.getElementById('heroSearchInput')?.value || '').trim();
  if (!q) { toast('Extinguisher number dalein!'); return; }
  const hit = EXT_DB.find(r => String(r[1]).toLowerCase() === q.toLowerCase());
  if (hit) {
    openDetailModal(hit[0]);
  } else {
    const es = document.getElementById('extSearch');
    if (es) es.value = q;
    openListView('MASTER');
    toast(`Exact match nahi mila — search filter apply kar diya (${q})`);
  }
}

function getAllCheckDatesForRec(r) {
  const num = String(r[1]);
  const logs = Array.isArray(CHECK_LOGS[num]) ? CHECK_LOGS[num] : [];
  const logDates = logs.map((l, logIdx) => ({
    date: l.date,
    action: l.action,
    remarks: l.remarks,
    loc: l.loc,
    due: l.due,
    photo: l.photo || '',
    source: 'log',
    logIdx
  }));
  const seen = new Set(logDates.map(x => x.date));
  [5, 6, 7, 8].forEach(colIdx => {
    const d = r[colIdx];
    if (d && !seen.has(d)) {
      logDates.push({
        date: d,
        action: r[10] || 'OK',
        remarks: r[10] || 'OK',
        loc: r[4],
        due: r[11],
        photo: '',
        source: 'master',
        colIdx
      });
      seen.add(d);
    }
  });
  return logDates;
}

function getLastPhotoForNum(num) {
  const logs = CHECK_LOGS[String(num)] || [];
  for (let i = logs.length - 1; i >= 0; i--) {
    if (logs[i].photo) return logs[i].photo;
  }
  return '';
}

function deleteCheckDateEntry(num, recId, idx) {
  const key = String(num || '').trim();
  const r = EXT_DB.find(x => x[0] === recId);
  if (!r) return;

  const hist = getAllCheckDatesForRec(r);
  const target = hist[idx];
  if (!target) return;

  if (!confirm(`Extinguisher #${key} ki check entry (${target.date}) delete karein?`)) return;

  // 1) Remove from CHECK_LOGS if present
  if (Array.isArray(CHECK_LOGS[key])) {
    if (target.source === 'log' && typeof target.logIdx === 'number' && CHECK_LOGS[key][target.logIdx]) {
      CHECK_LOGS[key].splice(target.logIdx, 1);
    } else {
      const iLog = CHECK_LOGS[key].findIndex(
        l => l && l.date === target.date && (l.action || '') === (target.action || '') && (l.loc || '') === (target.loc || '')
      );
      if (iLog >= 0) CHECK_LOGS[key].splice(iLog, 1);
      else {
        const iDate = CHECK_LOGS[key].findIndex(l => l && l.date === target.date);
        if (iDate >= 0) CHECK_LOGS[key].splice(iDate, 1);
      }
    }
    if (CHECK_LOGS[key].length === 0) delete CHECK_LOGS[key];
  }

  // 2) Remove from EXT_DB check date slots r[5]..r[8] and compact left
  const remaining = [r[5], r[6], r[7], r[8]].filter(d => d && d !== target.date);
  if (Array.isArray(CHECK_LOGS[key])) {
    CHECK_LOGS[key].forEach(l => {
      if (l && l.date && !remaining.includes(l.date)) remaining.unshift(l.date);
    });
  }
  const uniqueDates = Array.from(new Set(remaining)).slice(0, 4);
  r[5] = uniqueDates[0] || '';
  r[6] = uniqueDates[1] || '';
  r[7] = uniqueDates[2] || '';
  r[8] = uniqueDates[3] || '';

 // 3) Persist, sync, refresh views & modal
  const extRowIdx = Array.isArray(window.EXT_DB)
    ? window.EXT_DB.findIndex(row => Array.isArray(row) && String(row[1] || '').trim() === String(key).trim())
    : -1;

  try {
    localStorage.setItem('bsl_ext_logs_v2', JSON.stringify(CHECK_LOGS || {}));
  } catch (e) {}

  if (typeof saveDB === 'function') saveDB(false);
  if (typeof renderAll === 'function') renderAll();
  openDetailModal(recId);

  if (typeof window.syncDeletedExtinguisherState === 'function') {
    window.syncDeletedExtinguisherState(String(key), extRowIdx);
  }
  if (typeof window.syncToCloud === 'function' && navigator.onLine) window.syncToCloud(false);
  toast(`${target.date} entry deleted for #${key}`);
}
window.deleteCheckDateEntry = deleteCheckDateEntry;
function openDetailModal(id) {
  const r = EXT_DB.find(x => x[0] === id);
  if (!r) return;
  const num = String(r[1]);
  const t = getExtType(num);
  const hist = getAllCheckDatesForRec(r);
  const lastPhoto = getLastPhotoForNum(num);

  const titleEl = document.getElementById('detailTitle');
  if (titleEl) titleEl.textContent = `🧯 Extinguisher #${num} (${t})`;

  let html = `
    <div style="background:#F8FAFC;border:1px solid #CBD5E1;border-radius:12px;padding:10px;font-size:12.5px;line-height:1.6;">
      <b>Department:</b> ${esc(r[3])} &nbsp;|&nbsp; <b>Capacity:</b> ${esc(r[2])}<br>
      <b>Location:</b> ${esc(r[4])}<br>
      <b>Remarks / Status:</b> <span class="badge ${getExtStatus(r[10])==='OK'?'b-ok':getExtStatus(r[10])==='MISSING'?'b-miss':'b-wd'}">${esc(r[10]||'OK')}</span><br>
      <b>Action Taken:</b> ${esc(r[9]||'—')}<br>
      <b>Next Due Date:</b> <b style="color:#312E81;">${esc(r[11]||'—')}</b> &nbsp;|&nbsp; <b>Total Checks:</b> <b>${hist.length}</b>
    </div>
  `;
  if (lastPhoto) {
    html += `<div style="text-align:center;margin-top:10px;">
      <div style="font-size:11.5px;font-weight:800;color:#059669;margin-bottom:4px;">📷 Last Uploaded Check Photo</div>
      <img src="${lastPhoto}" class="photo-preview" style="max-height:200px;">
    </div>`;
  }
  html += `<div style="font-size:12px;font-weight:800;margin:10px 0 4px;">📅 Date-Wise Checking Record (${hist.length} बार चेक)</div>`;
  html += `<div class="table-wrap"><table><thead><tr><th>Date</th><th>Location</th><th>Action / Remarks</th><th>Due Date</th><th>Photo</th><th>Del</th></tr></thead><tbody>`;
  hist.forEach((h, i) => {
    html += `<tr>
      <td style="white-space:nowrap;"><b>${esc(h.date)}</b></td>
      <td class="left">${esc(h.loc)}</td>
      <td class="left">${esc(h.action)} (${esc(h.remarks)})</td>
      <td style="white-space:nowrap;">${esc(h.due||'')}</td>
      <td>${h.photo ? `<img src="${h.photo}" class="thumb-img">` : '—'}</td>
      <td><button type="button" class="btn btn-danger btn-sm" onclick="deleteCheckDateEntry('${esc(num)}', ${id}, ${i})">🗑️</button></td>
    </tr>`;
  });
  html += '</tbody></table></div>';

  const bodyEl = document.getElementById('detailBody');
  if (bodyEl) bodyEl.innerHTML = html;

  const editBtn = document.getElementById('detailEditBtn');
  if (editBtn) {
    editBtn.onclick = () => {
      document.getElementById('detailModal')?.classList.add('hidden');
      showView('scan');
      const sn = document.getElementById('sNum');
      if (sn) { sn.value = num; autoFetchByNumber(num); }
    };
  }
  const modal = document.getElementById('detailModal');
  if (modal) { modal.classList.remove('hidden'); modal.style.display = 'flex'; }
}

// ---------------- PHOTO UPLOAD, COMPRESSION & OFFLINE OCR ----------------
function handleScanPhoto(ev) {
  const file = ev.target.files && ev.target.files[0];
  if (!file) return;
  const cd = document.getElementById('sCheckDate');
  if (cd) { cd.value = todayISO(); updateNextDueFromCheck(); }

  const reader = new FileReader();
  reader.onload = () => {
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      const maxW = 480;
      const scale = Math.min(1, maxW / img.width);
      canvas.width = Math.round(img.width * scale);
      canvas.height = Math.round(img.height * scale);
      const ctx = canvas.getContext('2d');
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      currentScanPhoto = canvas.toDataURL('image/jpeg', 0.68);
      const prev = document.getElementById('scanPhotoPreview');
      if (prev) { prev.src = currentScanPhoto; prev.classList.remove('hidden'); }
      const st = document.getElementById('ocrStatus');
      if (st) st.textContent = `Photo ready (${isoToDDMMYYYY(todayISO())}) — Checking Date auto-set!`;

      const fnMatch = (file.name || '').match(/\b([1-4]\d{4})\b/);
      if (fnMatch) {
        const sn = document.getElementById('sNum');
        if (sn) { sn.value = fnMatch[1]; autoFetchByNumber(fnMatch[1]); }
        if (st) st.textContent = `Filename se Number auto-read hua: ${fnMatch[1]}`;
      } else {
        runOfflineOCR(true);
      }
    };
    img.src = reader.result;
  };
  reader.readAsDataURL(file);
}

function preprocessImageForDigits(imgEl) {
  const canvas = document.createElement('canvas');
  const targetW = Math.min(900, Math.max(400, imgEl.naturalWidth || imgEl.width || 480));
  const scale = targetW / (imgEl.naturalWidth || imgEl.width || 480);
  canvas.width = targetW;
  canvas.height = Math.round((imgEl.naturalHeight || imgEl.height || 300) * scale);
  const ctx = canvas.getContext('2d');
  ctx.drawImage(imgEl, 0, 0, canvas.width, canvas.height);
  const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
  const d = imgData.data;
  for (let i = 0; i < d.length; i += 4) {
    const gray = 0.299 * d[i] + 0.587 * d[i+1] + 0.114 * d[i+2];
    const bw = gray > 140 ? 255 : 0;
    d[i] = d[i+1] = d[i+2] = bw;
  }
  ctx.putImageData(imgData, 0, 0);
  return canvas;
}

function extractExtNumberFromText(raw) {
  if (!raw) return '';
  const cleaned = String(raw)
    .toUpperCase()
    .replace(/[OQ]/g, '0')
    .replace(/[IL|]/g, '1')
    .replace(/Z/g, '2')
    .replace(/S/g, '5')
    .replace(/B/g, '8')
    .replace(/\s+/g, ' ');
  const m1 = cleaned.match(/\b([1-4]\d{4})\b/);
  if (m1) return m1[1];
  const m2 = cleaned.replace(/[^0-9]/g, '').match(/([1-4]\d{4})/);
  return m2 ? m2[1] : '';
}

async function runOfflineOCR(silent) {
  const st = document.getElementById('ocrStatus');
  if (!currentScanPhoto) {
    if (!silent) toast('Pehle extinguisher ki photo upload karein!');
    return;
  }
  const img = document.getElementById('scanPhotoPreview');
  if (st) st.textContent = 'Photo se extinguisher number detect ho raha hai...';

  if ('TextDetector' in window) {
    try {
      const detector = new TextDetector();
      const blocks = await detector.detect(img);
      const fullTxt = blocks.map(b => b.rawValue).join(' ');
      const num = extractExtNumberFromText(fullTxt);
      if (num) {
        const sn = document.getElementById('sNum');
        if (sn) { sn.value = num; autoFetchByNumber(num); }
        if (st) st.textContent = `Auto-Detected Number: ${num}`;
        toast(`Number detected: ${num}`);
        return;
      }
    } catch {}
  }

  if (window.Tesseract && typeof window.Tesseract.recognize === 'function') {
    try {
      if (st) st.textContent = 'High-accuracy OCR digits scan kar raha hai...';
      const prepCanvas = preprocessImageForDigits(img);
      const { data } = await window.Tesseract.recognize(prepCanvas, 'eng', {
        tessedit_char_whitelist: '0123456789'
      });
      const num = extractExtNumberFromText(data && data.text ? data.text : '');
      if (num) {
        const sn = document.getElementById('sNum');
        if (sn) { sn.value = num; autoFetchByNumber(num); }
        if (st) st.textContent = `OCR Auto-Detected Number: ${num}`;
        toast(`Number detected: ${num}`);
        return;
      }
    } catch {}
  }

  if (!silent) {
    if (st) st.textContent = 'Photo se number clear detect nahi ho paya — Number manually type karein.';
    toast('Number type karein, baaki sab auto-fetch hoga!');
  }
}

function updateNextDueFromCheck() {
  const iso = document.getElementById('sCheckDate')?.value || todayISO();
  const chkStr = isoToDDMMYYYY(iso);
  const dueEl = document.getElementById('sDueDate');
  if (dueEl) dueEl.value = addOneYearDDMMYYYY(chkStr);
}

function autoFetchByNumber(val) {
  const num = String(val || '').trim();
  const badge = document.getElementById('scanFetchBadge');
  const histCard = document.getElementById('scanHistoryCard');
  if (!num) { if (badge) badge.textContent = ''; histCard?.classList.add('hidden'); return; }
  const t = getExtType(num);
  const existing = EXT_DB.find(r => String(r[1]) === num);
  if (existing) {
    document.getElementById('sCap').value = existing[2] || '';
    document.getElementById('sDept').value = existing[3] || '';
    document.getElementById('sLoc').value = existing[4] || '';
    document.getElementById('sAct').value = existing[9] || '';
    document.getElementById('sRem').value = existing[10] || 'OK';
    if (badge) badge.innerHTML = `<span class="badge b-ok">Found in ${t} Sheet</span> — Previous data auto-fetched!`;

    const hist = getAllCheckDatesForRec(existing);
    histCard?.classList.remove('hidden');
    let hh = `<div class="table-wrap"><table><thead><tr><th>Check Date</th><th>Location</th><th>Remarks</th><th>Due Date</th><th>Del</th></tr></thead><tbody>`;
    hist.forEach((h, i) => {
      hh += `<tr><td><b>${esc(h.date)}</b></td><td class="left">${esc(h.loc)}</td><td>${esc(h.remarks)}</td><td>${esc(h.due||'')}</td><td><button type="button" class="btn btn-danger btn-sm" onclick="deleteCheckDateEntry('${esc(num)}', ${existing[0]}, ${i})">🗑️</button></td></tr>`;
    });
    hh += '</tbody></table></div>';
    const hw = document.getElementById('scanHistoryWrap');
    if (hw) hw.innerHTML = hh;
  } else {
    if (badge) badge.innerHTML = `<span class="badge b-miss">New Entry</span> — Save karne par auto <b>${t}</b> &amp; MASTER sheet me add hoga!`;
    histCard?.classList.add('hidden');
  }
}

function clearScanForm() {
  currentScanPhoto = '';
  const ids = ['sNum','sCap','sDept','sLoc','sAct'];
  ids.forEach(id => { const el = document.getElementById(id); if (el) el.value = ''; });
  const rem = document.getElementById('sRem'); if (rem) rem.value = 'OK';
  const cd = document.getElementById('sCheckDate'); if (cd) { cd.value = todayISO(); updateNextDueFromCheck(); }
  document.getElementById('scanPhotoPreview')?.classList.add('hidden');
  const st = document.getElementById('ocrStatus'); if (st) st.textContent = '';
  const bd = document.getElementById('scanFetchBadge'); if (bd) bd.textContent = '';
  document.getElementById('scanHistoryCard')?.classList.add('hidden');
}

function saveScanEntry() {
  const num = (document.getElementById('sNum')?.value || '').trim();
  const dept = (document.getElementById('sDept')?.value || '').trim().toUpperCase();
  const loc = (document.getElementById('sLoc')?.value || '').trim();
  if (!num || !dept || !loc) { toast('Number, Department aur Location required hai!'); return; }

  const chkDate = isoToDDMMYYYY(document.getElementById('sCheckDate')?.value || todayISO());
  const dueDate = addOneYearDDMMYYYY(chkDate);
  const cap = (document.getElementById('sCap')?.value || '').trim() || '09LTR';
  const act = (document.getElementById('sAct')?.value || '').trim() || 'Checked';
  const rem = (document.getElementById('sRem')?.value || 'OK');

  if (!CHECK_LOGS[num]) CHECK_LOGS[num] = [];
  CHECK_LOGS[num].push({
    date: chkDate, due: dueDate, dept, loc, action: act, remarks: rem, photo: currentScanPhoto || ''
  });

  const existing = EXT_DB.find(r => String(r[1]) === num);
  if (existing) {
    existing[2] = cap; existing[3] = dept; existing[4] = loc;
    if (existing[5] !== chkDate) {
      existing[8] = existing[7]; existing[7] = existing[6]; existing[6] = existing[5]; existing[5] = chkDate;
    }
    existing[9] = act; existing[10] = rem; existing[11] = dueDate;
    toast(`Updated #${num} (${getExtType(num)}) — Next Due: ${dueDate}`);
  } else {
    const newId = EXT_DB.reduce((m, x) => Math.max(m, x[0]), 0) + 1;
    EXT_DB.unshift([newId, num, cap, dept, loc, chkDate, '', '', '', act, rem, dueDate]);
    toast(`Added NEW #${num} to ${getExtType(num)} & MASTER!`);
  }

  savedDB(true);
  renderAll();
  clearScanForm();
  if (typeof window.patchExtinguisherRecord === 'function' && typeof num !== 'undefined') {
    window.patchExtinguisherRecord(String(num));
  }
}
// ---------------- HOME / SUMMARY ----------------
function renderHome() {
  const total = EXT_DB.length;
  let ok = 0, miss = 0, wd = 0, emp = 0;
  const types = {
    WATER: { tot: 0, ok: 0, miss: 0, wd: 0, emp: 0 },
    FOAM:  { tot: 0, ok: 0, miss: 0, wd: 0, emp: 0 },
    CO2:   { tot: 0, ok: 0, miss: 0, wd: 0, emp: 0 },
    DCP:   { tot: 0, ok: 0, miss: 0, wd: 0, emp: 0 },
    OTHER: { tot: 0, ok: 0, miss: 0, wd: 0, emp: 0 }
  };
  for (const r of EXT_DB) {
    const t = getExtType(r[1]);
    const st = getExtStatus(r[10]);
    types[t].tot++;
    if (st === 'OK') { ok++; types[t].ok++; }
    else if (st === 'MISSING') { miss++; types[t].miss++; }
    else if (st === 'WITHDRAW') { wd++; types[t].wd++; }
    else if (st === 'EMPTY') { emp++; types[t].emp++; }
  }
  const pct = total ? ((ok / total) * 100).toFixed(1) : '0.0';
  const kpi = document.getElementById('homeKpis');
  if (kpi) {
    kpi.innerHTML = `
      <div class="kpi-box"><div class="kpi-label">Total Master</div><div class="kpi-val">${total.toLocaleString('en-IN')}</div><div class="kpi-sub">All 4 Types Synced</div></div>
      <div class="kpi-box green"><div class="kpi-label">OK / Ready</div><div class="kpi-val">${ok.toLocaleString('en-IN')}</div><div class="kpi-sub">${pct}% Serviceable</div></div>
      <div class="kpi-box amber"><div class="kpi-label">Missing</div><div class="kpi-val">${miss.toLocaleString('en-IN')}</div><div class="kpi-sub">Misplaced</div></div>
      <div class="kpi-box red"><div class="kpi-label">Withdrawn</div><div class="kpi-val">${wd.toLocaleString('en-IN')}</div><div class="kpi-sub">Condemned</div></div>
      <div class="kpi-box purple"><div class="kpi-label">Empty</div><div class="kpi-val">${emp}</div><div class="kpi-sub">Pending Refill</div></div>
    `;
  }

  let tHtml = '<table><thead><tr><th>Type</th><th>Total</th><th>OK</th><th>Missing</th><th>WD</th><th>Empty</th></tr></thead><tbody>';
  ['WATER', 'FOAM', 'CO2', 'DCP', 'OTHER'].forEach(k => {
    const o = types[k];
    if (k === 'OTHER' && !o.tot) return;
    tHtml += `<tr style="cursor:pointer;" onclick="openListView('${k==='OTHER'?'MASTER':k}')">
      <td class="left"><b>${k}</b></td><td><b>${o.tot}</b></td><td>${o.ok}</td><td>${o.miss}</td><td>${o.wd}</td><td>${o.emp}</td>
    </tr>`;
  });
  tHtml += `<tr class="sub-banner"><td class="left">TOTAL</td><td>${total}</td><td>${ok}</td><td>${miss}</td><td>${wd}</td><td>${emp}</td></tr></tbody></table>`;
  const tw = document.getElementById('homeTypeWrap'); if (tw) tw.innerHTML = tHtml;

  const tDate = isoToDDMMYYYY(todayISO());
  const todayLogs = getLogsForDate(tDate);
  const dw = document.getElementById('homeDailyWrap');
  if (dw) {
    dw.innerHTML = `
      <div style="font-size:13px;font-weight:700;color:#1E293B;margin-bottom:8px;">
        Date: <b>${tDate}</b> — Aaj <b>${todayLogs.length}</b> extinguisher check hue hain.
      </div>
      <button class="btn btn-primary btn-sm" onclick="showView('daily')">Open Full Daily Summary</button>
      <button class="btn btn-success btn-sm" onclick="showView('scan')">Check Another</button>
    `;
  }
}

// ---------------- DAILY SUMMARY ----------------
function getLogsForDate(dateStr) {
  const out = [];
  Object.entries(CHECK_LOGS).forEach(([num, arr]) => {
    arr.forEach(entry => {
      if (entry.date === dateStr) out.push(Object.assign({ num }, entry));
    });
  });
  if (!out.length) {
    EXT_DB.forEach(r => {
      if (r[5] === dateStr) {
        out.push({ num: r[1], date: r[5], due: r[11], dept: r[3], loc: r[4], action: r[9], remarks: r[10], photo: '' });
      }
    });
  }
  return out;
}

function renderDailySummary() {
  const iso = document.getElementById('dailyDatePicker')?.value || todayISO();
  const dStr = isoToDDMMYYYY(iso);
  const rows = getLogsForDate(dStr);
  const byType = { WATER:0, FOAM:0, CO2:0, DCP:0 };
  rows.forEach(r => { const t = getExtType(r.num); if (byType[t] !== undefined) byType[t]++; });

  const dk = document.getElementById('dailySummaryKpis');
  if (dk) {
    dk.innerHTML = `
      <div class="kpi-box"><div class="kpi-label">Checked on ${dStr}</div><div class="kpi-val">${rows.length}</div></div>
      <div class="kpi-box"><div class="kpi-label">Water</div><div class="kpi-val">${byType.WATER}</div></div>
      <div class="kpi-box green"><div class="kpi-label">Foam</div><div class="kpi-val">${byType.FOAM}</div></div>
      <div class="kpi-box"><div class="kpi-label">CO2</div><div class="kpi-val">${byType.CO2}</div></div>
      <div class="kpi-box amber"><div class="kpi-label">DCP</div><div class="kpi-val">${byType.DCP}</div></div>
    `;
  }

  let h = '<table><thead><tr><th>S.No</th><th>Number</th><th>Type</th><th>Dept</th><th>Location</th><th>Action</th><th>Remarks</th><th>Next Due</th><th>Photo</th></tr></thead><tbody>';
  rows.forEach((r, i) => {
    h += `<tr><td>${i+1}</td><td><b>${esc(r.num)}</b></td><td>${getExtType(r.num)}</td><td class="left">${esc(r.dept)}</td><td class="left">${esc(r.loc)}</td><td class="left">${esc(r.action)}</td><td>${esc(r.remarks)}</td><td>${esc(r.due)}</td><td>${r.photo ? `<img src="${r.photo}" class="thumb-img">` : '—'}</td></tr>`;
  });
  if (!rows.length) h += `<tr><td colspan="9" style="padding:18px;color:#64748B;">${dStr} ko koi check record nahi mila.</td></tr>`;
  h += '</tbody></table>';
  const dt = document.getElementById('dailySummaryTable'); if (dt) dt.innerHTML = h;
}

// ---------------- REGISTER LIST ----------------
function getFilteredRecords() {
  const q = (document.getElementById('extSearch')?.value || '').trim().toLowerCase();
  const deptF = document.getElementById('extDeptFilter')?.value || '';
  const stF = document.getElementById('extStatusFilter')?.value || '';
  return EXT_DB.filter(r => {
    const t = getExtType(r[1]), st = getExtStatus(r[10]);
    if (activeSheet === 'WATER' && t !== 'WATER') return false;
    if (activeSheet === 'FOAM' && t !== 'FOAM') return false;
    if (activeSheet === 'CO2' && t !== 'CO2') return false;
    if (activeSheet === 'DCP' && t !== 'DCP') return false;
    if (activeSheet === 'EMPTY' && st !== 'EMPTY') return false;
    if (activeSheet === 'MISSING' && st !== 'MISSING') return false;
    if (activeSheet === 'WITHDRAWN' && st !== 'WITHDRAW') return false;
    if (deptF && r[3] !== deptF) return false;
    if (stF && st !== stF) return false;
    if (q) {
      const hay = (r[1]+' '+r[2]+' '+r[3]+' '+r[4]+' '+r[9]+' '+r[10]).toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

function renderList() {
  const list = getFilteredRecords();
  const totalPages = Math.max(1, Math.ceil(list.length / PAGE_SIZE));
  if (currentPage > totalPages) currentPage = totalPages;
  const start = (currentPage - 1) * PAGE_SIZE;
  const pageRows = list.slice(start, start + PAGE_SIZE);
  const lt = document.getElementById('listViewTitle');
  if (lt) lt.textContent = `${activeSheet} (${list.length.toLocaleString('en-IN')})`;

  let html = `<table><thead><tr>
    <th>S.No</th><th>Number</th><th>Type</th><th>Cap</th><th>Dept</th><th>Location</th>
    <th>Latest Check</th><th>Due Date (+1Y)</th><th>Checks</th><th>Remarks</th><th>Photo</th>
  </tr></thead><tbody>`;
  pageRows.forEach((r, idx) => {
    const t = getExtType(r[1]), st = getExtStatus(r[10]);
    const tCls = t==='WATER'?'b-water':t==='FOAM'?'b-foam':t==='CO2'?'b-co2':'b-dcp';
    const sCls = st==='OK'?'b-ok':st==='MISSING'?'b-miss':st==='WITHDRAW'?'b-wd':'b-emp';
    const latest = r[5] || r[6] || r[7] || r[8] || '';
    const photo = getLastPhotoForNum(r[1]);
    const cnt = getAllCheckDatesForRec(r).length;
    html += `<tr style="cursor:pointer;" onclick="openDetailModal(${r[0]})">
      <td>${start+idx+1}</td>
      <td><b>${esc(r[1])}</b></td>
      <td><span class="badge ${tCls}">${t}</span></td>
      <td>${esc(r[2])}</td>
      <td class="left">${esc(r[3])}</td>
      <td class="left">${esc(r[4])}</td>
      <td style="white-space:nowrap;">${esc(latest)}</td>
      <td style="white-space:nowrap;font-weight:700;color:#312E81;">${esc(r[11])}</td>
      <td><b>${cnt}</b></td>
      <td><span class="badge ${sCls}">${esc(r[10]||'—')}</span></td>
      <td>${photo ? `<img src="${photo}" class="thumb-img">` : '—'}</td>
    </tr>`;
  });
  html += '</tbody></table>';
  const tw = document.getElementById('extTableWrap'); if (tw) tw.innerHTML = html;
  const pg = document.getElementById('extPager');
  if (pg) {
    pg.innerHTML = `
      <span>Showing ${list.length ? start+1 : 0}–${Math.min(start+PAGE_SIZE, list.length)} of ${list.length.toLocaleString('en-IN')}</span>
      <div class="pager-btns">
        <button class="btn btn-outline btn-sm" ${currentPage<=1?'disabled':''} onclick="currentPage--;renderList()">◀ Prev</button>
        <span>Page ${currentPage}/${totalPages}</span>
        <button class="btn btn-outline btn-sm" ${currentPage>=totalPages?'disabled':''} onclick="currentPage++;renderList()">Next ▶</button>
      </div>`;
  }
}

// ---------------- AREAWISE ----------------
function buildAreawiseRows() {
  const map = {};
  for (const r of EXT_DB) {
    const d = r[3] || 'UNASSIGNED';
    if (!map[d]) map[d] = { dept: d, water:0, foam:0, co2:0, dcp:0, tot:0, ok:0, miss:0, wd:0, emp:0 };
    const t = getExtType(r[1]), st = getExtStatus(r[10]);
    if (t==='WATER') map[d].water++; else if (t==='FOAM') map[d].foam++; else if (t==='CO2') map[d].co2++; else if (t==='DCP') map[d].dcp++;
    map[d].tot++;
    if (st==='OK') map[d].ok++; else if (st==='MISSING') map[d].miss++; else if (st==='WITHDRAW') map[d].wd++; else if (st==='EMPTY') map[d].emp++;
  }
  return Object.values(map).sort((a,b) => a.dept.localeCompare(b.dept));
}
function renderAreawise() {
  const q = (document.getElementById('areaSearch')?.value || '').trim().toLowerCase();
  const rows = buildAreawiseRows().filter(x => !q || x.dept.toLowerCase().includes(q));
  const sum = { water:0, foam:0, co2:0, dcp:0, tot:0, ok:0, miss:0, wd:0, emp:0 };
  let h = '<table><thead><tr><th>SL</th><th>Area / Dept</th><th>WATER</th><th>FOAM</th><th>CO2</th><th>DCP</th><th>TOTAL</th><th>OK</th><th>MISSING</th><th>WD</th><th>EMPTY</th></tr></thead><tbody>';
  rows.forEach((x,i) => {
    Object.keys(sum).forEach(k => sum[k] += x[k]);
    h += `<tr style="cursor:pointer;" onclick="document.getElementById('extDeptFilter').value='${esc(x.dept)}';openListView('MASTER')">
      <td>${i+1}</td><td class="left"><b>${esc(x.dept)}</b></td><td>${x.water}</td><td>${x.foam}</td><td>${x.co2}</td><td>${x.dcp}</td>
      <td><b>${x.tot}</b></td><td>${x.ok}</td><td>${x.miss}</td><td>${x.wd}</td><td>${x.emp}</td></tr>`;
  });
  h += `<tr class="sub-banner"><td colspan="2">TOTAL (${rows.length})</td><td>${sum.water}</td><td>${sum.foam}</td><td>${sum.co2}</td><td>${sum.dcp}</td><td>${sum.tot}</td><td>${sum.ok}</td><td>${sum.miss}</td><td>${sum.wd}</td><td>${sum.emp}</td></tr></tbody></table>`;
  const aw = document.getElementById('areawiseWrap'); if (aw) aw.innerHTML = h;
}

// ---------------- EXPORTS (FULL EXCEL .XLS + CSV + JSON) ----------------
function downloadFile(name, content, mime) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([content], { type: mime }));
  a.download = name; a.click();
}
function exportActiveCSV() {
  const list = getFilteredRecords();
  const rows = ['S.No,Number,Type,Capacity,Department,Location,Check 1,Check 2,Check 3,Check 4,Action Taken,Remarks,Due Date'];
  list.forEach((r,i) => rows.push([i+1,r[1],getExtType(r[1]),r[2],r[3],r[4],r[5],r[6],r[7],r[8],r[9],r[10],r[11]].map(v=>`"${String(v||'').replace(/"/g,'""')}"`).join(',')));
  downloadFile(`BSL_Ext_${activeSheet}.csv`, rows.join('\n'), 'text/csv');
}
function exportAreawiseCSV() {
  const rows = buildAreawiseRows();
  const csv = ['SL,Department,WATER,FOAM,CO2,DCP,TOTAL,OK,MISSING,WITHDRAWN,EMPTY']
    .concat(rows.map((x,i)=>`${i+1},"${x.dept}",${x.water},${x.foam},${x.co2},${x.dcp},${x.tot},${x.ok},${x.miss},${x.wd},${x.emp}`));
  downloadFile('BSL_Ext_AREAWISE.csv', csv.join('\n'), 'text/csv');
}
function exportFullExcel() {
  let h = `<html><head><meta charset="utf-8"></head><body>
    <h2>CISF FIRE WING, BSL BOKARO — FIRE EXTINGUISHER MASTER REGISTER</h2>
    <table border="1"><tr><th>S.No</th><th>Number</th><th>Type</th><th>Capacity</th><th>Department</th><th>Location</th><th>Check 1</th><th>Check 2</th><th>Check 3</th><th>Check 4</th><th>Action</th><th>Remarks</th><th>Due Date (+1Y)</th></tr>`;
  EXT_DB.forEach((r,i) => {
    h += `<tr><td>${i+1}</td><td>${esc(r[1])}</td><td>${getExtType(r[1])}</td><td>${esc(r[2])}</td><td>${esc(r[3])}</td><td>${esc(r[4])}</td><td>${esc(r[5])}</td><td>${esc(r[6])}</td><td>${esc(r[7])}</td><td>${esc(r[8])}</td><td>${esc(r[9])}</td><td>${esc(r[10])}</td><td>${esc(r[11])}</td></tr>`;
  });
  h += `</table></body></html>`;
  downloadFile(`BSL_Fire_Extinguisher_Full_${isoToDDMMYYYY(todayISO())}.xls`, '\uFEFF' + h, 'application/vnd.ms-excel;charset=utf-8');
  toast(`Full Excel exported (${EXT_DB.length} rows)!`);
}
function exportBackupJSON() {
  downloadFile('BSL_Extinguisher_v2_Backup.json', JSON.stringify({ data: EXT_DB, logs: CHECK_LOGS }), 'application/json');
}
function importBackupJSON(ev) {
  const f = ev.target.files && ev.target.files[0]; if (!f) return;
  const rd = new FileReader();
  rd.onload = () => {
    try {
      const p = JSON.parse(rd.result);
      if (Array.isArray(p)) EXT_DB = p;
      else if (p && Array.isArray(p.data)) { EXT_DB = p.data; CHECK_LOGS = p.logs || {}; }
      saveDB(true); renderAll(); toast('Backup restored!');
    } catch { toast('Invalid JSON file!'); }
  };
  rd.readAsText(f);
}

// ---------------- BOOTSTRAP ----------------
window.addEventListener('DOMContentLoaded', () => {
  loadAuth();
  loadDB();
  if (typeof renderAll === 'function') renderAll();
  const le = document.getElementById('loginEmail'); if (le) le.value = AUTH.email || DEFAULT_EMAIL;
  const lc = document.getElementById('loginCloudUrl'); if (lc && AUTH.cloudUrl) lc.value = AUTH.cloudUrl;
  const cd = document.getElementById('sCheckDate'); if (cd) { cd.value = todayISO(); updateNextDueFromCheck(); }
  if (AUTH.loggedIn) {
    document.getElementById('loginScreen')?.classList.add('hidden');
    openPinScreen();
  }
});
  window.addEventListener('keydown', e => {
    const ps = document.getElementById('pinScreen');
    if (!ps || ps.classList.contains('hidden')) return;
    if (e.key >= '0' && e.key <= '9') pinPress(e.key);
    else if (e.key === 'Backspace') pinBack();
    else if (e.key === 'Escape') pinClear();
  });

// === v13.0 ADMIN-ONLY CLOUD URL + STRICT RBAC + OFFLINE OUTBOX + 1-MIN AUTO SYNC ===
(function() {
  var USERS_KEY = 'bsl_ext_users_v82';
  var SESSION_KEY = 'bsl_ext_session_v82';
  var DEV_KEY = 'bsl_ext_device_v6';
  var CLOUD_LOCK_KEY = 'bsl_ext_cloud_lock_v73';
  var DEFAULT_SHARED_CLOUD_URL = 'https://bsl-agnishamak-default-rtdb.firebaseio.com/extinguisher.json';
  var BIO_KEY = 'bsl_ext_bio_cred_v8';
  var PASS_KEY = 'bsl_ext_pass_v8';
  var HPT_KEY = 'bsl_ext_hpt_v5';
  var OUTBOX_KEY = 'bsl_ext_outbox_v11';
  var REQ_EMAIL = 'firewingbsl@gmail.com';
  var REQ_PASS = 'bokaro@2025';
  var ADMIN_IDS = ['120500578'];
  var syncInFlight = false;
  var bioAttemptedThisOpen = false;
  var v13Pin = '';
  var HPT_DB = {};

  function safeParse(raw, fallback) {
    try { var v = JSON.parse(raw); return (v !== null && v !== undefined) ? v : fallback; } catch (e) { return fallback; }
  }
  function safeSet(key, val) {
    try { localStorage.setItem(key, val); return true; } catch (e) { return false; }
  }
  function isAdminId(id) {
    var uid = String(id || '').trim().toUpperCase();
    return ADMIN_IDS.indexOf(uid) >= 0;
  }
  function normalizeUser(u) {
    if (!u || typeof u !== 'object') return null;
    var id = String(u.id || '').trim().toUpperCase();
    if (!id) return null;
    var role = (isAdminId(id) || String(u.role || '').trim().toUpperCase() === 'ADMIN') ? 'ADMIN' : 'USER';
    var pin = String(u.pin || '2026').replace(/\D/g, '').slice(0, 4).padStart(4, '0');
    var name = String(u.name || id).trim();
    var pass = String(u.pass || (role === 'ADMIN' ? (localStorage.getItem(PASS_KEY) || REQ_PASS) : '')).trim();
    return { id: id, name: name, pin: pin, pass: pass, role: role };
  }
  function getStoredPassword() {
    var p = localStorage.getItem(PASS_KEY);
    return (p && p.length) ? p : REQ_PASS;
  }
  function setStoredPassword(pw) { safeSet(PASS_KEY, String(pw)); }
  function loadUsers() {
    var raw = safeParse(localStorage.getItem(USERS_KEY), []);
    var map = {};
    if (Array.isArray(raw)) {
      raw.forEach(function(u) {
        var nu = normalizeUser(u);
        if (nu) map[nu.id] = nu;
      });
    }
    var adminPass = getStoredPassword();
    if (!map['120500578']) {
      map['120500578'] = { id: '120500578', name: 'HC/FIRE RAHUL KUMAR', pin: '2026', pass: adminPass, role: 'ADMIN' };
    } else {
      map['120500578'].role = 'ADMIN';
      if (!map['120500578'].pass) map['120500578'].pass = adminPass;
    }
    var list = Object.keys(map).map(function(k){ return map[k]; });
    saveUsers(list);
    return list;
  }
  function saveUsers(list) {
    var norm = (Array.isArray(list) ? list : []).map(normalizeUser).filter(Boolean);
    safeSet(USERS_KEY, JSON.stringify(norm));
  }
  function getSession() {
    var s = safeParse(localStorage.getItem(SESSION_KEY), null);
    var users = loadUsers();
    if (s && s.id) {
      var uid = String(s.id).trim().toUpperCase();
      var found = users.find(function(u){ return u.id === uid; });
      if (found) {
        if (isAdminId(uid)) found.role = 'ADMIN';
        return found;
      }
    }
    return users[0] || null;
  }
  function getCloudUrl() {
    var cl = safeParse(localStorage.getItem(CLOUD_LOCK_KEY), null);
    if (cl && cl.url && String(cl.url).trim()) return String(cl.url).trim();
    if (AUTH && AUTH.cloudUrl && String(AUTH.cloudUrl).trim()) return String(AUTH.cloudUrl).trim();
    return DEFAULT_SHARED_CLOUD_URL;
  }
  function ensureStateGuards() {
    if (!Array.isArray(window.EXT_DB)) EXT_DB = [];
    if (!window.CHECK_LOGS || typeof window.CHECK_LOGS !== 'object' || Array.isArray(window.CHECK_LOGS)) CHECK_LOGS = {};
    Object.keys(CHECK_LOGS).forEach(function(k) {
      if (Array.isArray(CHECK_LOGS[k])) {
        CHECK_LOGS[k].forEach(function(entry) {
          if (entry) {
            entry.photo = '';
            if (!entry.action || entry.action === 'Excel History') entry.action = entry.remarks || 'OK';
          }
        });
      }
    });
  }
  function loadHPT() { HPT_DB = safeParse(localStorage.getItem(HPT_KEY), {}) || {}; }
  function saveHPT() { safeSet(HPT_KEY, JSON.stringify(HPT_DB)); }
  function getHptYearsByType(num) { return (getExtType(num) === 'WATER' || getExtType(num) === 'FOAM') ? 3 : 5; }
  function addYearsDDMMYYYY(ddmmyyyy, yrs) {
    var m = String(ddmmyyyy || '').trim().match(/^(\d{1,2})[.\/\-](\d{1,2})[.\/\-](\d{4})$/);
    if (!m) return '';
    return m[1].padStart(2,'0') + '.' + m[2].padStart(2,'0') + '.' + (parseInt(m[3],10) + (parseInt(yrs,10) || 5));
  }
  function getHptInfo(num) {
    var key = String(num || '').trim();
    var yrs = getHptYearsByType(key);
    var rec = HPT_DB[key] || {};
    var hDate = rec.hptDate || '';
    var hDue = hDate ? addYearsDDMMYYYY(hDate, yrs) : (rec.hptDue || '');
    return { years: yrs, hptDate: hDate, hptDue: hDue, status: hDue ? 'VALID' : 'PENDING' };
  }
  window.loadHPT = loadHPT; window.saveHPT = saveHPT; window.getHptYearsByType = getHptYearsByType; window.getHptInfo = getHptInfo;
  window.updateHptDueFromForm = function() {
    var num = (document.getElementById('sNum')?.value || '').trim();
    var iso = document.getElementById('sHptDate')?.value || '';
    var yrs = getHptYearsByType(num || '4');
    var hDate = iso ? isoToDDMMYYYY(iso) : '';
    var hDue = hDate ? addYearsDDMMYYYY(hDate, yrs) : '';
    var dueEl = document.getElementById('sHptDue');
    var badge = document.getElementById('hptRuleBadge');
    if (dueEl) dueEl.value = hDue;
    if (badge) badge.textContent = getExtType(num || '4') + ' • ' + yrs + 'Y';
  };
  function queueOutbox(item) {
    var q = safeParse(localStorage.getItem(OUTBOX_KEY), []);
    if (!Array.isArray(q)) q = [];
    q.push(Object.assign({ ts: Date.now() }, item));
    safeSet(OUTBOX_KEY, JSON.stringify(q));
  }
  async function fetchWithTimeout(url, opts, ms) {
    var ctrl = typeof AbortController !== 'undefined' ? new AbortController() : null;
    var timer = ctrl ? setTimeout(function(){ ctrl.abort(); }, ms || 8000) : null;
    try { return await fetch(url, Object.assign({}, opts || {}, ctrl ? { signal: ctrl.signal } : {})); }
    finally { if (timer) clearTimeout(timer); }
  }
  function applyIdentityUI(user) {
    var rawUser = user || (typeof getSession === 'function' ? getSession() : null) || {};
var normalized = typeof normalizeUser === 'function' ? normalizeUser(rawUser) : rawUser;
user = (normalized && typeof normalized === 'object') ? normalized : rawUser;
user = {
  id: user.id || '',
  name: user.name || 'User',
  role: user.role || 'USER',
  pin: user.pin || ''
};
    var isAdmin = (user.role === 'ADMIN');

    safeSet(SESSION_KEY, JSON.stringify({ id: user.id, name: user.name, role: user.role }));
    safeSet(DEV_KEY, JSON.stringify({ enrolled: true, email: REQ_EMAIL, pin: user.pin, userId: user.id }));
    if (!window.AUTH || typeof window.AUTH !== 'object') window.AUTH = {};
var AUTH = window.AUTH;
AUTH.loggedIn = true;
    if (typeof saveAuth === 'function') saveAuth();

    var cb = document.getElementById('sCheckedBy'); if (cb) cb.value = user.name;
    var wb = document.getElementById('homeWelcomeBanner'); if (wb) wb.textContent = 'Welcome, ' + user.name;
    var badge = document.getElementById('currentUserRoleBadge');
    if (badge) { badge.textContent = user.role + ' • ' + user.name; badge.className = 'badge ' + (isAdmin ? 'b-ok' : 'b-miss'); }

    var ctrl = document.getElementById('adminControlsWrap'); if (ctrl) ctrl.style.display = isAdmin ? 'block' : 'none';
    var adminCard = document.getElementById('adminUsersCard'); if (adminCard) adminCard.style.display = isAdmin ? 'block' : 'none';
    var cloudCard = document.getElementById('adminCloudCard'); if (cloudCard) cloudCard.style.display = isAdmin ? 'block' : 'none';

    var urlInput = document.getElementById('settingsCloudUrl');
    if (urlInput) { urlInput.value = getCloudUrl(); urlInput.readOnly = !isAdmin; }
    var lockBadge = document.getElementById('cloudLockBadge');
    var cl = safeParse(localStorage.getItem(CLOUD_LOCK_KEY), null);
    if (lockBadge) { lockBadge.textContent = (cl && cl.locked) ? 'Locked' : 'Shared Default'; lockBadge.className = 'badge ' + ((cl && cl.locked) ? 'b-ok' : 'b-water'); }
  }
  function renderUsersTable() {
    var wrap = document.getElementById('usersListTableWrap');
    if (!wrap) return;
    var users = loadUsers();
    var h = '<table><thead><tr><th>ID</th><th>Name</th><th>Role</th><th>Action</th></tr></thead><tbody>';
    users.forEach(function(u) {
      h += '<tr><td><b>' + esc(u.id) + '</b></td><td class="left">' + esc(u.name) + '</td>' +
        '<td><span class="badge ' + (u.role === 'ADMIN' ? 'b-ok' : 'b-water') + '">' + esc(u.role) + '</span></td>' +
        '<td>' + (u.role === 'ADMIN' ? '—' : '<button type="button" class="btn btn-danger btn-sm" data-rm-user="' + esc(u.id) + '">Remove</button>') + '</td></tr>';
    });
    h += '</tbody></table>';
    wrap.innerHTML = h;
  }
  window.renderUsersTable = renderUsersTable;

  window.downloadFile = function(name, content, mime) {
    var blob = new Blob([content], { type: mime });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(function(){ URL.revokeObjectURL(url); }, 1000);
  };
  window.getLastPhotoForNum = function() { return ''; };
  window.closeDetailModal = function() {
    var dm = document.getElementById('detailModal');
    if (dm) { dm.classList.add('hidden'); dm.style.display = 'none'; }
  };

  window.changePinPrompt = function() {
    var sess = getSession();
    var n = prompt('4-digit PIN:', sess.pin || '2026');
    if (!n || !/^\d{4}$/.test(n.trim())) { toast('4 digits required.'); return; }
    var list = loadUsers();
    list.forEach(function(u){ if (u.id === sess.id) u.pin = n.trim(); });
    saveUsers(list);
    applyIdentityUI(getSession());
    window.syncToCloud(true);
    toast('PIN updated.');
  };
  window.changePasswordPrompt = function() {
    if (getSession().role !== 'ADMIN') { toast('Admin only.'); return; }
    var cur = getStoredPassword();
    var oldP = prompt('Current Password:');
    if (oldP === null || oldP.trim() !== cur) { toast('Incorrect password.'); return; }
    var nextP = prompt('New Password:');
    if (!nextP || nextP.trim().length < 6) { toast('Min 6 chars.'); return; }
    setStoredPassword(nextP.trim());
    var list = loadUsers();
    list.forEach(function(u){ if (u.role === 'ADMIN') u.pass = nextP.trim(); });
    saveUsers(list);
    window.syncToCloud(true);
    toast('Password updated.');
  };
  window.enrollFingerprint = async function() {
    if (!window.PublicKeyCredential || !navigator.credentials) { toast('Unavailable.'); return; }
    try {
      var challenge = new Uint8Array(32); crypto.getRandomValues(challenge);
      var userId = new Uint8Array(16); crypto.getRandomValues(userId);
      var cred = await navigator.credentials.create({
        publicKey: {
          challenge: challenge,
          rp: { name: 'BSL Fire Extinguisher App' },
          user: { id: userId, name: REQ_EMAIL, displayName: getSession().name },
          pubKeyCredParams: [{ alg: -7, type: 'public-key' }, { alg: -257, type: 'public-key' }],
          authenticatorSelection: { authenticatorAttachment: 'platform', userVerification: 'required' },
          timeout: 60000
        }
      });
      if (cred && cred.rawId) {
        safeSet(BIO_KEY, btoa(String.fromCharCode.apply(null, new Uint8Array(cred.rawId))));
        toast('Fingerprint enrolled.');
      }
    } catch (e) { toast('Cancelled.'); }
  };
  window.unlockWithFingerprint = async function(silent) {
    var saved = localStorage.getItem(BIO_KEY);
    if (!saved || !window.PublicKeyCredential || !navigator.credentials) {
      if (!silent) toast('PIN required.');
      return false;
    }
    try {
      var raw = atob(saved);
      var idBytes = new Uint8Array(raw.length);
      for (var i = 0; i < raw.length; i++) idBytes[i] = raw.charCodeAt(i);
      var challenge = new Uint8Array(32); crypto.getRandomValues(challenge);
      var assertion = await navigator.credentials.get({
        publicKey: { challenge: challenge, allowCredentials: [{ id: idBytes, type: 'public-key' }], userVerification: 'required', timeout: 60000 }
      });
      if (assertion) {
        var sess = getSession();
        applyIdentityUI(sess);
        ensureStateGuards(); renderAll(); renderUsersTable();
        var scr = document.getElementById('authScreen');
        if (scr) { scr.classList.add('hidden'); scr.style.display = 'none'; }
        if (navigator.onLine && getCloudUrl()) window.fetchFromCloud(false);
        return true;
      }
    } catch (e) {}
    return false;
  };
  window.exportFullWord = function() {
    loadHPT();
    var h = '<html><head><meta charset="utf-8"></head><body><h2>CISF FIRE WING, BSL BOKARO</h2><table border="1"><tr><th>#</th><th>No.</th><th>Type</th><th>Dept</th><th>Location</th><th>Remarks</th><th>Due</th><th>HPT Due</th></tr>';
    EXT_DB.forEach(function(r, i){
      var hpt = getHptInfo(r[1]);
      h += '<tr><td>'+(i+1)+'</td><td>'+esc(r[1])+'</td><td>'+getExtType(r[1])+'</td><td>'+esc(r[3])+'</td><td>'+esc(r[4])+'</td><td>'+esc(r[10]||'OK')+'</td><td>'+esc(r[11]||'')+'</td><td>'+esc(hpt.hptDue||'')+'</td></tr>';
    });
    h += '</table></body></html>';
    downloadFile('BSL_Fire_Extinguisher_' + isoToDDMMYYYY(todayISO()) + '.doc', '\uFEFF' + h, 'application/msword;charset=utf-8');
  };

  window.saveScanEntry = function() {
    ensureStateGuards();
    var sess = getSession();
    var num = (document.getElementById('sNum')?.value || '').trim();
    var dept = (document.getElementById('sDept')?.value || '').trim().toUpperCase();
    var loc = (document.getElementById('sLoc')?.value || '').trim();
    if (!num || !dept || !loc) { toast('Required fields missing.'); return; }
    var chkDate = isoToDDMMYYYY(document.getElementById('sCheckDate')?.value || todayISO());
    var dueDate = addOneYearDDMMYYYY(chkDate);
    var cap = (document.getElementById('sCap')?.value || '').trim() || '09LTR';
    var actRaw = (document.getElementById('sAct')?.value || '').trim() || (document.getElementById('sRem')?.value || 'OK');
    var act = actRaw.replace(/\s*\[By:[^\]]*\]/g, '') + ' [By: ' + sess.name + ']';
    var rem = (document.getElementById('sRem')?.value || 'OK');

    if (!Array.isArray(CHECK_LOGS[num])) CHECK_LOGS[num] = [];
    CHECK_LOGS[num].push({ date: chkDate, due: dueDate, dept: dept, loc: loc, action: act, remarks: rem, photo: '' });

    var existing = EXT_DB.find(function(r){ return String(r[1]) === num; });
    if (existing) {
      existing[2] = cap; existing[3] = dept; existing[4] = loc;
      if (existing[5] !== chkDate) { existing[8] = existing[7]; existing[7] = existing[6]; existing[6] = existing[5]; existing[5] = chkDate; }
      existing[9] = act; existing[10] = rem; existing[11] = dueDate;
    } else {
      var newId = EXT_DB.reduce(function(m, x){ return Math.max(m, x[0] || 0); }, 0) + 1;
      EXT_DB.unshift([newId, num, cap, dept, loc, chkDate, '', '', '', act, rem, dueDate]);
    }
    var hptIso = document.getElementById('sHptDate')?.value || '';
    if (hptIso) {
      var hDate = isoToDDMMYYYY(hptIso);
      var yrs = getHptYearsByType(num);
      HPT_DB[num] = { hptDate: hDate, hptDue: addYearsDDMMYYYY(hDate, yrs), years: yrs };
      saveHPT();
    }
    currentScanPhoto = '';
    queueOutbox({ type: 'scan', num: num, chkDate: chkDate });
    saveDB(false);
  renderAll();
  if (typeof clearScanForm === 'function') clearScanForm();
  applyIdentityUI(sess);
  if (typeof window.patchExtinguisherRecord === 'function' && typeof num !== 'undefined') {
    window.patchExtinguisherRecord(String(num));
  }
  if (navigator.onLine && getCloudUrl()) window.syncToCloud(false);
  };

  window.syncToCloud = async function(showMsg) {
    if (syncInFlight) return;
    var url = getCloudUrl();
    if (!url) { if (showMsg) toast('URL not set.'); return; }
    if (!navigator.onLine) {
      var pillOff = document.getElementById('syncStatusPill');
      if (pillOff) pillOff.textContent = '💾 Offline';
      return;
    }
    syncInFlight = true;
    ensureStateGuards();
    var hg = document.getElementById('hourglassAnim');
    if (hg) hg.classList.add('spinning');
    try {
      var curRes = await fetchWithTimeout(url + (url.indexOf('?') >= 0 ? '&' : '?') + '_t=' + Date.now(), {}, 8000);
      var curJson = await curRes.json().catch(function(){ return {}; });
      var payload = Object.assign({}, (curJson && typeof curJson === 'object') ? curJson : {}, {
        updatedAt: new Date().toISOString(),
        count: EXT_DB.length,
        data: EXT_DB,
        logs: CHECK_LOGS,
        users: loadUsers()
      });
      var res = await fetchWithTimeout(url, {
        method: 'PUT',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(payload)
      }, 10000);
      if (!res.ok) throw new Error('HTTP ' + res.status);
      safeSet(OUTBOX_KEY, '[]');
      var pill = document.getElementById('syncStatusPill');
      if (pill) pill.textContent = '☁️ Synced';
      var box = document.getElementById('syncStatusBox');
      if (box) box.textContent = 'Synced ' + new Date().toLocaleTimeString('en-IN');
      if (showMsg) toast('Synced.');
    } catch (e) {
      var pill2 = document.getElementById('syncStatusPill');
      if (pill2) pill2.textContent = '⚠️ Offline';
      if (showMsg) toast('Sync failed.');
    } finally {
      syncInFlight = false;
      if (hg) hg.classList.remove('spinning');
    }
  };

  window.fetchFromCloud = async function(showMsg) {
    var url = getCloudUrl();
    if (!url || !navigator.onLine) { if (showMsg) toast('Offline.'); return; }
    var hg = document.getElementById('hourglassAnim');
    if (hg) hg.classList.add('spinning');
    try {
      var res = await fetchWithTimeout(url + (url.indexOf('?') >= 0 ? '&' : '?') + '_t=' + Date.now(), {}, 8000);
      var json = await res.json();
      var q = safeParse(localStorage.getItem(OUTBOX_KEY), []);
      var hasPending = Array.isArray(q) && q.length > 0;
      if (!hasPending && json && Array.isArray(json.data) && json.data.length) {
        EXT_DB = json.data;
        if (json.logs && typeof json.logs === 'object') CHECK_LOGS = json.logs;
        saveDB(false);
      }
      if (json && Array.isArray(json.users) && json.users.length) {
        var map = {};
        loadUsers().forEach(function(u){ map[u.id] = u; });
        json.users.forEach(function(u){ var nu = normalizeUser(u); if (nu) map[nu.id] = nu; });
        saveUsers(Object.keys(map).map(function(k){ return map[k]; }));
        renderUsersTable();
      }
      renderAll();
      applyIdentityUI(getSession());
      if (hasPending) await window.syncToCloud(false);
      var pill = document.getElementById('syncStatusPill');
      if (pill) pill.textContent = '☁️ Synced';
      if (showMsg) toast('Fetched & synced.');
    } catch (e) {
      if (showMsg) toast('Fetch failed.');
    } finally {
      if (hg) hg.classList.remove('spinning');
    }
  };

  function showAuth(mode, tryBio) {
    var scr = document.getElementById('authScreen');
    var lb = document.getElementById('firstTimeLoginBox');
    var pb = document.getElementById('pinBoxSection');
    var sub = document.getElementById('authSub');
    var err = document.getElementById('pinErr');
    var box = document.getElementById('pinInputBox');
    v13Pin = '';
    if (err) err.textContent = '';
    if (box) box.value = '';
    for (var i = 0; i < 4; i++) { var d = document.getElementById('dot' + i); if (d) d.classList.remove('filled'); }
    if (scr) { scr.classList.remove('hidden'); scr.style.display = 'flex'; }
    if (mode === 'login') {
      if (lb) { lb.classList.remove('hidden'); lb.style.display = 'block'; }
      if (pb) { pb.classList.add('hidden'); pb.style.display = 'none'; }
      if (sub) sub.textContent = 'Login';
    } else {
      var sess = getSession();
      if (lb) { lb.classList.add('hidden'); lb.style.display = 'none'; }
      if (pb) { pb.classList.remove('hidden'); pb.style.display = 'block'; }
      var badge = document.getElementById('savedUserBadge');
      if (badge) badge.textContent = sess.name + ' (' + sess.id + ')';
      if (sub) sub.textContent = 'PIN';
      setTimeout(function(){ if (box) try { box.focus(); } catch (e) {} }, 50);
      if (tryBio && !bioAttemptedThisOpen && localStorage.getItem(BIO_KEY)) {
        bioAttemptedThisOpen = true;
        window.unlockWithFingerprint(true);
      }
    }
  }
  window.lockApp = function() { bioAttemptedThisOpen = false; showAuth('pin', true); };
  window.switchAccount = function() {
    bioAttemptedThisOpen = false;
    localStorage.removeItem(SESSION_KEY);
    var dev = safeParse(localStorage.getItem(DEV_KEY), {});
    dev.enrolled = false;
    safeSet(DEV_KEY, JSON.stringify(dev));
    showAuth('login', false);
  };

  function paintDots() {
    for (var i = 0; i < 4; i++) { var d = document.getElementById('dot' + i); if (d) d.classList.toggle('filled', i < v13Pin.length); }
    var box = document.getElementById('pinInputBox');
    if (box && box.value !== v13Pin) box.value = v13Pin;
  }
  function checkPin() {
    var box = document.getElementById('pinInputBox');
    var code = (box && box.value ? box.value : v13Pin).replace(/\D/g, '').slice(0, 4);
    if (code.length < 4) return;
    var sess = getSession();
    if (code === sess.pin) {
      applyIdentityUI(sess);
      ensureStateGuards(); renderAll(); renderUsersTable();
      var scr = document.getElementById('authScreen');
      if (scr) { scr.classList.add('hidden'); scr.style.display = 'none'; }
      if (navigator.onLine && getCloudUrl()) window.fetchFromCloud(false);
      toast('Welcome, ' + sess.name);
    } else {
      var err = document.getElementById('pinErr');
      if (err) err.textContent = 'Invalid PIN';
      v13Pin = ''; paintDots();
    }
  }

  document.addEventListener('click', async function(ev) {
    var btn = ev.target && ev.target.closest ? ev.target.closest(
      '#firstLoginBtn, #resetDeviceLoginBtn, #pinKeypad button, #topbarLockBtn, #settingsLockBtn, #settingsLogoutBtn, ' +
      '#addUserBtn, #transferAdminBtn, #lockCloudUrlBtn, #unlockCloudUrlBtn, #syncCloudNowBtn, #fetchCloudNowBtn, [data-rm-user]'
    ) : null;
    if (!btn) return;
    ev.preventDefault();
    if (btn.id === 'topbarLockBtn' || btn.id === 'settingsLockBtn') { window.lockApp(); return; }
    if (btn.id === 'settingsLogoutBtn' || btn.id === 'resetDeviceLoginBtn') { window.switchAccount(); return; }

    if (btn.id === 'firstLoginBtn') {
      var em = (document.getElementById('loginEmail')?.value || '').trim().toLowerCase();
      var uid = (document.getElementById('loginUniqueId')?.value || '').trim().toUpperCase();
      var pw = (document.getElementById('loginPassword')?.value || '').trim();
      var err = document.getElementById('pinErr');
      if (em !== REQ_EMAIL) { if (err) err.textContent = 'Invalid ID'; return; }
      var rtdbBase = (
      (typeof window !== 'undefined' && window.RTDB_BASE_URL) ||
      'https://bsl-agnishamak-default-rtdb.firebaseio.com'
    ).replace(/\/+$/, '');

    try {
      var resPair = await Promise.all([
        fetch(rtdbBase + '/users.json?t=' + Date.now(), { cache: 'no-store' }).then(function(r) { return r.ok ? r.json() : null; }).catch(function() { return null; }),
        fetch(rtdbBase + '/extinguisher.json?t=' + Date.now(), { cache: 'no-store' }).then(function(r) { return r.ok ? r.json() : null; }).catch(function() { return null; })
      ]);
      var uRes = resPair[0], eRes = resPair[1];
      var cloudUsers = Array.isArray(uRes && uRes.users) ? uRes.users
        : Array.isArray(uRes) ? uRes
        : Array.isArray(eRes && eRes.users) ? eRes.users : [];

      if (cloudUsers.length) {
        var uKey = 'bsl_ext_users_v82';
        var localUsers = JSON.parse(localStorage.getItem(uKey) || '[]');
        var merged = new Map();
        (Array.isArray(localUsers) ? localUsers : []).concat(cloudUsers).forEach(function(u) {
          if (!u || !u.id) return;
          var id = String(u.id).trim().toUpperCase();
          merged.set(id, Object.assign({}, u, { id: id, role: id === '120500578' ? 'ADMIN' : (u.role || 'USER') }));
        });
        localStorage.setItem(uKey, JSON.stringify(Array.from(merged.values())));
      }
    } catch (e) {}
       var normUid = String(uid || '').trim().toUpperCase();
    var allUsers = (typeof loadUsers === 'function' ? loadUsers() : []);
    var user = allUsers.find(function(u) {
      return u && String(u.id || '').trim().toUpperCase() === normUid;
    });
    if (!user) {
      if (typeof isAdminId === 'function' && isAdminId(normUid) && normUid === '120500578') {
        user = normalizeUser({ id: '120500578', name: 'HC/FIRE RAHUL KUMAR', pin: '2026', pass: getStoredPassword(), role: 'ADMIN' });
      } else {
        if (err) err.textContent = 'User not found';
        return;
      }
    }
    if (normUid !== '120500578') {
      user.role = 'USER';
    }
    if (user.role === 'ADMIN' && pw !== (user.pass || getStoredPassword())) {
      if (err) err.textContent = 'Invalid password';
      return;
    }
    try {
      localStorage.setItem('bsl_ext_session_v82', JSON.stringify({
        id: normUid,
        name: user.name || '',
        role: user.role || 'USER'
      }));
    } catch (e) {}
    applyIdentityUI(user);
    showAuth('pin', false);
    return;
    }

    if (btn.closest('#pinKeypad')) {
      var d = btn.getAttribute('data-pin');
      var a = btn.getAttribute('data-action');
      if (d !== null) { if (v13Pin.length >= 4) v13Pin = ''; v13Pin += d; paintDots(); if (v13Pin.length === 4) setTimeout(checkPin, 60); }
      else if (a === 'clear') { v13Pin = ''; paintDots(); }
      else if (a === 'back') { v13Pin = v13Pin.slice(0, -1); paintDots(); }
      return;
    }

    var sess = getSession();
    var isAdmin = (sess.role === 'ADMIN');

    if (btn.id === 'addUserBtn') {
      if (!isAdmin) { toast('Admin only.'); return; }
      var id = (document.getElementById('newUserId')?.value || '').trim().toUpperCase();
      var name = (document.getElementById('newUserName')?.value || '').trim();
      var pin = (document.getElementById('newUserPin')?.value || '').trim();
      var pass = (document.getElementById('newUserPass')?.value || '').trim();
      if (!id || !name || !/^\d{4}$/.test(pin) || !pass) { toast('All fields required.'); return; }
      var list = loadUsers();
      var idx = list.findIndex(function(u){ return u.id === id; });
      var entry = normalizeUser({ id: id, name: name, pin: pin, pass: pass, role: isAdminId(id) ? 'ADMIN' : 'USER' });
      if (idx >= 0) list[idx] = entry; else list.push(entry);
      saveUsers(list); renderUsersTable();
      if (navigator.onLine) window.syncToCloud(true);
      return;
    }
    if (btn.id === 'transferAdminBtn') {
      if (!isAdmin) { toast('Admin only.'); return; }
      var tid = (prompt('Target ID:') || '').trim().toUpperCase();
      if (!tid) return;
      var list2 = loadUsers();
      var target = list2.find(function(u){ return u.id === tid; });
      if (!target) { toast('Not found.'); return; }
      ADMIN_IDS = [tid];
      list2.forEach(function(u){ u.role = (u.id === tid) ? 'ADMIN' : 'USER'; });
      saveUsers(list2); applyIdentityUI(target); renderUsersTable();
      if (navigator.onLine) window.syncToCloud(true);
      return;
    }
    if (btn.hasAttribute('data-rm-user')) {
      if (!isAdmin) { toast('Admin only.'); return; }
      var rmId = btn.getAttribute('data-rm-user');
      if (isAdminId(rmId)) { toast('Cannot remove admin.'); return; }
      saveUsers(loadUsers().filter(function(u){ return u.id !== rmId; }));
      renderUsersTable();
      if (navigator.onLine) window.syncToCloud(true);
      return;
    }
    if (btn.id === 'lockCloudUrlBtn') {
      if (!isAdmin) { toast('Admin only.'); return; }
      var u = (document.getElementById('settingsCloudUrl')?.value || '').trim();
      if (!u) { toast('URL required.'); return; }
      safeSet(CLOUD_LOCK_KEY, JSON.stringify({ url: u, locked: true }));
      applyIdentityUI(sess);
      if (navigator.onLine) window.syncToCloud(true);
    } else if (btn.id === 'unlockCloudUrlBtn') {
      if (!isAdmin) { toast('Admin only.'); return; }
      var cur = safeParse(localStorage.getItem(CLOUD_LOCK_KEY), { url: getCloudUrl() });
      safeSet(CLOUD_LOCK_KEY, JSON.stringify({ url: cur.url || '', locked: false }));
      applyIdentityUI(sess);
    } else if (btn.id === 'syncCloudNowBtn') {
      window.syncToCloud(true);
    } else if (btn.id === 'fetchCloudNowBtn') {
      window.fetchFromCloud(true);
    }
  }, true);

  window.addEventListener('keydown', function(e) {
    if (e.key === 'Escape') {
      window.closeDetailModal();
      var bm = document.getElementById('bulkConfirmModal');
      if (bm) bm.classList.add('hidden');
      var dm = document.getElementById('deleteVerifyModal');
      if (dm) { dm.classList.add('hidden'); dm.style.display = 'none'; }
    }
  });

  window.addEventListener('online', function() {
    if (getCloudUrl()) {
      window.fetchFromCloud(false).then(function(){ window.syncToCloud(false); });
    }
  });
  setInterval(function() {
    if (navigator.onLine && getCloudUrl()) window.syncToCloud(false);
  }, 60000);

  document.addEventListener('DOMContentLoaded', function() {
    ensureStateGuards();
    loadHPT();
    loadUsers();
    applyIdentityUI(getSession());
    renderUsersTable();
    var box = document.getElementById('pinInputBox');
    if (box) {
      box.addEventListener('input', function() {
        v13Pin = this.value.replace(/\D/g, '').slice(0, 4);
        paintDots();
        if (v13Pin.length === 4) setTimeout(checkPin, 60);
      });
    }
    var dev = safeParse(localStorage.getItem(DEV_KEY), null);
    if (dev && dev.enrolled) showAuth('pin', true);
    else showAuth('login', false);
  });
})();

// --- v14.8 SW SYNC & PERIODIC SYNC HOOK ---
(function() {
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.addEventListener('message', function(ev) {
      if (ev.data && ev.data.type === 'TRIGGER_CLOUD_SYNC' && typeof window.syncToCloud === 'function') {
        window.syncToCloud(false);
      }
    });
    navigator.serviceWorker.ready.then(function(reg) {
      try {
        if (reg.sync && reg.sync.register) {
          reg.sync.register('bsl-agnishamak-sync').catch(function() {});
        }
      } catch (e) {}
      try {
        if (reg.periodicSync && reg.periodicSync.register) {
          reg.periodicSync.register('bsl-agnishamak-periodic', { minInterval: 60000 }).catch(function() {});
        }
      } catch (e) {}
    }).catch(function() {});
  }
})();
async function syncDeletedExtinguisherState(extNo, rowIndex) {
  const rtdbBase = (
    (typeof window !== 'undefined' && window.RTDB_BASE_URL) ||
    'https://bsl-agnishamak-default-rtdb.firebaseio.com'
  ).replace(/\/+$/, '');

  const logsStore = JSON.parse(localStorage.getItem('bsl_ext_logs_v2') || '{}');
  const activeLogs = (typeof CHECK_LOGS !== 'undefined' && CHECK_LOGS) ? CHECK_LOGS : logsStore;
  const patch = { updatedAt: new Date().toISOString() };

  const idx = (typeof rowIndex === 'number' && rowIndex >= 0)
    ? rowIndex
    : (Array.isArray(window.EXT_DB)
        ? window.EXT_DB.findIndex(r => Array.isArray(r) && String(r[1] || '').trim() === String(extNo).trim())
        : -1);

  if (Array.isArray(window.EXT_DB) && idx >= 0 && window.EXT_DB[idx]) {
    patch[`data/${idx}`] = window.EXT_DB[idx];
  }
  patch[`logs/${String(extNo)}`] = activeLogs[String(extNo)] || [];

  await fetch(`${rtdbBase}/extinguisher.json`, {
    method: 'PATCH',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(patch)
  }).catch(() => {});
}
window.syncDeletedExtinguisherState = syncDeletedExtinguisherState;
(function() {
  const RTDB_BASE = (
    (typeof window !== 'undefined' && window.RTDB_BASE_URL) ||
    'https://bsl-agnishamak-default-rtdb.firebaseio.com'
  ).replace(/\/+$/, '');

  function getRowIdx(extNo) {
    const target = String(extNo || '').trim();
    if (!target || !Array.isArray(window.EXT_DB)) return -1;
    return window.EXT_DB.findIndex(r => Array.isArray(r) && String(r[1] || '').trim() === target);
  }

  window.patchExtinguisherRecord = async function(extNo, rowIndex) {
    const key = String(extNo || '').trim();
    if (!key) return;
    const idx = (typeof rowIndex === 'number' && rowIndex >= 0) ? rowIndex : getRowIdx(key);
    const logsObj = (typeof CHECK_LOGS !== 'undefined' && CHECK_LOGS)
      ? CHECK_LOGS
      : JSON.parse(localStorage.getItem('bsl_ext_logs_v2') || '{}');

    const nowIso = new Date().toISOString();
    const patch = { updatedAt: nowIso };
    if (idx >= 0 && Array.isArray(window.EXT_DB) && window.EXT_DB[idx]) {
      patch[`data/${idx}`] = window.EXT_DB[idx];
    }
    patch[`logs/${key}`] = Array.isArray(logsObj[key]) ? logsObj[key] : [];

    try {
      localStorage.setItem('bsl_ext_logs_v2', JSON.stringify(logsObj));
      localStorage.setItem('bsl_ext_cloud_updated_at', nowIso);
      await fetch(`${RTDB_BASE}/extinguisher.json`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(patch)
      });
    } catch (e) {}
  };

  let pullInFlight = false;
  window.pullLiveCloudUpdates = async function(forceRender = true) {
    if (pullInFlight || !navigator.onLine) return;
    pullInFlight = true;
    try {
      const res = await fetch(`${RTDB_BASE}/extinguisher.json?t=${Date.now()}`, { cache: 'no-store' });
      if (!res.ok) return;
      const cloud = await res.json();
      if (!cloud || typeof cloud !== 'object') return;

      const localStamp = localStorage.getItem('bsl_ext_cloud_updated_at') || '';
      const cloudStamp = String(cloud.updatedAt || '');
      const localMs = Date.parse(localStamp) || 0;
      const cloudMs = Date.parse(cloudStamp) || 0;
      if (cloudMs && localMs && cloudMs <= localMs) return;

      let changed = false;
      if (Array.isArray(cloud.data) && Array.isArray(window.EXT_DB) && cloud.data.length === window.EXT_DB.length) {
        window.EXT_DB = cloud.data;
        if (typeof saveDB === 'function') saveDB(false);
        changed = true;
      }

      if (cloud.logs && typeof cloud.logs === 'object') {
        const nextLogs = Object.assign({}, cloud.logs);
        if (typeof CHECK_LOGS !== 'undefined' && CHECK_LOGS) {
          Object.keys(CHECK_LOGS).forEach(k => { delete CHECK_LOGS[k]; });
          Object.assign(CHECK_LOGS, nextLogs);
        }
        localStorage.setItem('bsl_ext_logs_v2', JSON.stringify(nextLogs));
        changed = true;
      }

      if (cloudStamp) localStorage.setItem('bsl_ext_cloud_updated_at', cloudStamp);
      if (changed && forceRender && typeof renderAll === 'function') renderAll();
    } catch (e) {}
    finally { pullInFlight = false; }
  };
}
  (function() {
    const RTDB_BASE = (
      (typeof window !== 'undefined' && window.RTDB_BASE_URL) ||
      'https://bsl-agnishamak-default-rtdb.firebaseio.com'
    ).replace(/\/+$/, '');

    function findRowIndex(extNo) {
      const target = String(extNo || '').trim();
      const db = Array.isArray(window.EXT_DB) ? window.EXT_DB : (typeof EXT_DB !== 'undefined' ? EXT_DB : null);
      if (!target || !Array.isArray(db)) return -1;
      return db.findIndex(r => Array.isArray(r) && String(r[1] || '').trim() === target);
    }

    function getLogsRef() {
      if (typeof window.CHECK_LOGS !== 'undefined' && window.CHECK_LOGS && typeof window.CHECK_LOGS === 'object') {
        return window.CHECK_LOGS;
      }
      if (typeof CHECK_LOGS !== 'undefined' && CHECK_LOGS && typeof CHECK_LOGS === 'object') {
        return CHECK_LOGS;
      }
      return null;
    }

    window.patchExtinguisherRecord = async function(extNo, rowIndex) {
      const key = String(extNo || '').trim();
      if (!key) return;
      const db = Array.isArray(window.EXT_DB) ? window.EXT_DB : (typeof EXT_DB !== 'undefined' ? EXT_DB : null);
      const idx = (typeof rowIndex === 'number' && rowIndex >= 0) ? rowIndex : findRowIndex(key);
      const nowIso = new Date().toISOString();
      const patch = { updatedAt: nowIso };

      if (idx >= 0 && Array.isArray(db) && db[idx]) {
        patch[`data/${idx}`] = db[idx];
      }

      const logsRef = getLogsRef();
      if (logsRef && Array.isArray(logsRef[key]) && logsRef[key].length > 0) {
        patch[`logs/${key}`] = logsRef[key];
      }

      try {
        localStorage.setItem('bsl_ext_cloud_updated_at', nowIso);
        await fetch(`${RTDB_BASE}/extinguisher.json`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(patch)
        });
      } catch (e) {}
    };

    let pullBusy = false;
    window.pullLiveCloudUpdates = async function(forceRender = true) {
      if (pullBusy || !navigator.onLine) return;
      pullBusy = true;
      try {
        const res = await fetch(`${RTDB_BASE}/extinguisher.json?t=${Date.now()}`, { cache: 'no-store' });
        if (!res.ok) return;
        const cloud = await res.json();
        if (!cloud || typeof cloud !== 'object') return;

        const localMs = Date.parse(localStorage.getItem('bsl_ext_cloud_updated_at') || '') || 0;
        const cloudMs = Date.parse(String(cloud.updatedAt || '')) || 0;
        if (cloudMs && localMs && cloudMs <= localMs) return;

        let changed = false;
        if (Array.isArray(cloud.data) && cloud.data.length > 0) {
          window.EXT_DB = cloud.data;
          if (typeof EXT_DB !== 'undefined') {
            try { EXT_DB.length = 0; EXT_DB.push(...cloud.data); } catch (_) {}
          }
          if (typeof saveDB === 'function') saveDB(false);
          changed = true;
        }

        const logsRef = getLogsRef();
        if (cloud.logs && typeof cloud.logs === 'object') {
          const nextLogs = logsRef ? Object.assign({}, logsRef) : {};
          Object.keys(cloud.logs).forEach(k => {
            if (Array.isArray(cloud.logs[k]) && cloud.logs[k].length > 0) {
              nextLogs[k] = cloud.logs[k];
              if (logsRef) logsRef[k] = cloud.logs[k];
              changed = true;
            }
          });
          localStorage.setItem('bsl_ext_logs_v2', JSON.stringify(nextLogs));
        }

        if (cloud.updatedAt) localStorage.setItem('bsl_ext_cloud_updated_at', String(cloud.updatedAt));
        if (changed && forceRender && typeof renderAll === 'function') renderAll();
      } catch (e) {}
      finally { pullBusy = false; }
    };

    if (!window.__bslLiveSyncTimer) {
      window.__bslLiveSyncTimer = setInterval(() => {
        if (document.visibilityState === 'visible') window.pullLiveCloudUpdates(true);
      }, 15000);

      document.addEventListener('visibilitychange', () => {
        if (document.visibilityState === 'visible') window.pullLiveCloudUpdates(true);
      });
    }
  })();
