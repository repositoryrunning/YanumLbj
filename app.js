// ==========================================================
// 1. GLOBAL STATE & SESSION MANAGEMENT
// ==========================================================
var currentToken = null;
var currentUser = null;

// State Hak Akses Edit Data Operator
var operatorEditPerms = {
  ktp: false,
  kematian: false,
  kk: false,
  pindah: false
};

function canUserEdit(serviceKey) {
  if (!currentUser) return false;
  var role = (currentUser.role || '').toString().toUpperCase().trim();
  if (role === 'ADMINISTRATOR') return true;
  if (role === 'OPERATOR') return operatorEditPerms[serviceKey] === true;
  return false;
}

// State Pengajuan KTP
var allDataList = [];
var filteredDataList = [];
var currentPage = 1;
var pageSize = 10;
var currentSortCol = null;
var currentSortDir = 'asc';

// State Pengajuan KK
var allKKList = [];
var filteredKKList = [];
var currentKKPage = 1;
var kkPageSize = 10;

// State Akte Kematian
var allKematianList = [];
var filteredKematianList = [];
var currentKmPage = 1;
var kmPageSize = 10;

// State Surat Pindah
var allPindahList = [];
var filteredPindahList = [];
var currentPindahPage = 1;
var pindahPageSize = 10;

// State Polling & Live Chat
var notifPollingInterval = null;
var wargaRoomId = null;
var wargaPollingTimer = null;
var operatorPollingTimer = null;
var activeOperatorRoomId = null;


// ==========================================================
// 2. HELPER UTILITY (FORMAT TANGGAL, MODAL & SANITASI)
// ==========================================================
function safeToggleDisplay(elementId, show) {
  var el = document.getElementById(elementId);
  if (!el) return;
  if (show) {
    el.classList.remove('d-none');
    el.style.display = '';
  } else {
    el.classList.add('d-none');
    el.style.display = 'none';
  }
}

function safeHideModal(modalId) {
  var m = document.getElementById(modalId);
  if (!m) return;
  var inst = bootstrap.Modal.getInstance(m);
  if (inst) inst.hide();
}

function getTodayWIBString() {
  try {
    return new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Jakarta' }).format(new Date());
  } catch (e) {
    var wib = new Date(Date.now() + 7 * 60 * 60 * 1000);
    return wib.toISOString().split('T')[0];
  }
}

function escapeHtml(text) {
  if (text === null || text === undefined) return '';
  return text.toString()
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

function encodeJsParam(val) {
  return encodeURIComponent((val === null || val === undefined) ? '' : val.toString())
    .replace(/'/g, '%27')
    .replace(/"/g, '%22');
}

function cleanSheetStr_(val) {
  if (val === null || val === undefined) return '';
  return String(val).replace(/'/g, '').trim();
}

function normalizeStatusKey_(val) {
  var st = (val === null || val === undefined) ? '' : String(val).toUpperCase().replace(/\s+/g, ' ').trim();
  if (st === 'SUDAH DI AMBIL') return 'SUDAH DIAMBIL';
  if (st === 'DI TOLAK') return 'DITOLAK';
  return st;
}

function showLoadingSwal_(title, text) {
  if (typeof Swal === 'undefined') return;
  var opts = {
    title: title || 'Memproses...',
    allowOutsideClick: false,
    allowEscapeKey: false,
    didOpen: function() { Swal.showLoading(); }
  };
  if (text) opts.text = text;
  Swal.fire(opts);
}

function hideAllOpenModals_() {
  if (typeof bootstrap === 'undefined') return;
  document.querySelectorAll('.modal.show').forEach(function(m) {
    try {
      var inst = bootstrap.Modal.getInstance(m);
      if (inst) inst.hide();
    } catch (e) {}
  });
}

function generateSecureRoomId() {
  if (window.crypto && typeof window.crypto.randomUUID === 'function') {
    return 'ROOM-' + window.crypto.randomUUID();
  }
  if (window.crypto && window.crypto.getRandomValues) {
    var arr = new Uint8Array(12);
    window.crypto.getRandomValues(arr);
    var hex = Array.from(arr, function(b) { return ('0' + b.toString(16)).slice(-2); }).join('');
    return 'ROOM-' + hex;
  }
  return 'ROOM-' + Date.now() + '-' + Math.random().toString(36).substring(2, 12);
}

function downloadBase64Excel(base64, mimeType, fileName) {
  var byteChars = atob(base64);
  var byteNumbers = new Array(byteChars.length);
  for (var i = 0; i < byteChars.length; i++) {
    byteNumbers[i] = byteChars.charCodeAt(i);
  }
  var blob = new Blob([new Uint8Array(byteNumbers)], {
    type: mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
  var blobUrl = URL.createObjectURL(blob);
  var link = document.createElement('a');
  link.href = blobUrl;
  link.download = fileName || 'Export_Data.xlsx';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(function() { URL.revokeObjectURL(blobUrl); }, 5000);
}

function parseDateStrToTime(str) {
  if (!str || str === '-' || str === 'null' || str === 'undefined') return 0;
  try {
    str = str.toString().trim();
    var spaceParts = str.split('T');
    if (spaceParts.length === 1) spaceParts = str.split(' ');
    var dateOnly = spaceParts[0];
    var timePart = (spaceParts.length > 1 && spaceParts[1].indexOf(':') > -1)
      ? spaceParts[1].split('.')[0].replace('Z', '')
      : '00:00:00';
    var tParts = timePart.split(':');
    var hh = parseInt(tParts[0], 10) || 0;
    var mm = parseInt(tParts[1], 10) || 0;
    var ss = parseInt(tParts[2], 10) || 0;

    if (dateOnly.indexOf('-') > -1) {
      var p = dateOnly.split('-');
      if (p.length === 3) {
        if (p[0].length === 4) {
          return new Date(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10), hh, mm, ss).getTime();
        }
        if (p[2].length === 4) {
          return new Date(parseInt(p[2], 10), parseInt(p[1], 10) - 1, parseInt(p[0], 10), hh, mm, ss).getTime();
        }
      }
    }
    var d = new Date(str);
    return isNaN(d.getTime()) ? 0 : d.getTime();
  } catch (e) {
    return 0;
  }
}

function formatDisplayDate(val) {
  if (!val || val === '-' || val === 'null' || val === 'undefined') return '-';
  val = val.toString().trim();
  var dateOnly = val.split('T')[0].split(' ')[0];
  if (dateOnly.indexOf('-') > -1) {
    var p = dateOnly.split('-');
    if (p.length === 3 && p[0].length === 4) {
      return p[2] + '-' + p[1] + '-' + p[0];
    }
    if (p.length === 3 && p[0].length === 2 && p[2].length === 4) {
      return dateOnly;
    }
  }
  return val;
}

function formatToInputDate(val) {
  if (!val || val === '-' || val === 'null' || val === 'undefined') return '';
  val = val.toString().trim();
  var dateOnly = val.split('T')[0].split(' ')[0];
  if (dateOnly.indexOf('-') > -1) {
    var p = dateOnly.split('-');
    if (p.length === 3) {
      if (p[0].length === 2 && p[2].length === 4) return p[2] + '-' + p[1] + '-' + p[0];
      if (p[0].length === 4) return p[0] + '-' + p[1] + '-' + p[2];
    }
  }
  return '';
}

function renderBadgeStatus(status) {
  var st = (status || '').toUpperCase().trim();
  if (st === 'MENUNGGU') return '<span class="badge bg-warning text-dark"><i class="bi bi-clock me-1"></i>MENUNGGU</span>';
  if (st === 'PROSES') return '<span class="badge bg-primary"><i class="bi bi-gear-wide-connected me-1"></i>PROSES</span>';
  if (st === 'DITOLAK') return '<span class="badge bg-danger"><i class="bi bi-x-circle me-1"></i>DITOLAK</span>';
  if (st === 'SELESAI') return '<span class="badge bg-success"><i class="bi bi-check-circle me-1"></i>SELESAI</span>';
  if (st === 'SUDAH DI AMBIL' || st === 'SUDAH DIAMBIL') return '<span class="badge bg-secondary"><i class="bi bi-hand-thumbs-up me-1"></i>SUDAH DIAMBIL</span>';
  return `<span class="badge bg-secondary">${escapeHtml(status)}</span>`;
}

function togglePasswordVisibility(inputId, btn) {
  var input = document.getElementById(inputId);
  if (!input) return;
  var icon = btn ? btn.querySelector('i') : null;
  if (input.type === 'password') {
    input.type = 'text';
    if (icon) icon.className = 'bi bi-eye-slash';
  } else {
    input.type = 'password';
    if (icon) icon.className = 'bi bi-eye';
  }
}


// ==========================================================
// 3. NAVIGASI TAMPILAN & SIDEBAR MENU
// ==========================================================
function showAdminView() {
  safeToggleDisplay('viewPublic', false);
  safeToggleDisplay('viewLogin', false);
  safeToggleDisplay('viewAdmin', true);
  safeToggleDisplay('liveChatWidget', false);

  buildSidebarMenu();

  var toggleWrap = document.getElementById('adminLiveChatToggleWrapper');
  if (toggleWrap) {
    var isAdmin = currentUser && (currentUser.role || '').toUpperCase().trim() === 'ADMINISTRATOR';
    toggleWrap.classList.toggle('d-none', !isAdmin);
    toggleWrap.classList.toggle('d-flex', isAdmin);
  }

  if (typeof updateChatSoundButtonUI === 'function') updateChatSoundButtonUI();
  startAdminIdleMonitor();

  navigateAdminSection('dashboard');
  startNotifPolling(true);
}

function showLoginView() {
  if (typeof stopAdminIdleMonitor === 'function') stopAdminIdleMonitor();
  if (notifPollingInterval) {
    clearInterval(notifPollingInterval);
    notifPollingInterval = null;
  }
  if (typeof closeOperatorChatModal === 'function') closeOperatorChatModal();
  if (typeof cancelSetup2FA === 'function') cancelSetup2FA();
  if (typeof hideAllOpenModals_ === 'function') hideAllOpenModals_();

  safeToggleDisplay('viewPublic', false);
  safeToggleDisplay('viewAdmin', false);
  safeToggleDisplay('viewLogin', true);
  safeToggleDisplay('liveChatWidget', false);
}

function showPublicView() {
  if (typeof stopAdminIdleMonitor === 'function') stopAdminIdleMonitor();
  safeToggleDisplay('viewAdmin', false);
  safeToggleDisplay('viewLogin', false);
  safeToggleDisplay('viewPublic', true);

  var toggleWrap = document.getElementById('adminLiveChatToggleWrapper');
  if (toggleWrap) {
    toggleWrap.classList.add('d-none');
    toggleWrap.classList.remove('d-flex');
  }

  if (notifPollingInterval) {
    clearInterval(notifPollingInterval);
    notifPollingInterval = null;
  }
  closeOperatorChatModal();
  if (typeof cancelSetup2FA === 'function') cancelSetup2FA();
  if (typeof hideAllOpenModals_ === 'function') hideAllOpenModals_();

  if (typeof loadPublicAnnouncement === 'function') {
    loadPublicAnnouncement();
  }

  if (typeof initPublicLandingAnimations_ === 'function') {
    initPublicLandingAnimations_();
  }

  if (typeof loadPublicLaporanSebaran === 'function') {
    loadPublicLaporanSebaran(false);
  }

  if (typeof syncPublicLiveChatVisibility === 'function') {
    syncPublicLiveChatVisibility();
  } else {
    safeToggleDisplay('liveChatWidget', true);
  }
}

function toggleSidebar() {
  var sidebar = document.getElementById('sidebar');
  if (!sidebar) return;
  if (window.innerWidth <= 768) sidebar.classList.toggle('show-mobile');
  else sidebar.classList.toggle('collapsed');
}

function buildSidebarMenu() {
  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  var isSuper = (role === 'ADMINISTRATOR');
  var menuContainer = document.getElementById('adminSidebarMenu');
  if (!menuContainer) return;

  var menu = `
    <li class="nav-item">
      <a href="javascript:void(0)" class="nav-link active" onclick="navigateAdminSection('dashboard', this)">
        <i class="bi bi-speedometer2"></i><span class="sidebar-text">Dashboard</span>
      </a>
    </li>
    <li class="nav-item">
      <a href="javascript:void(0)" class="nav-link" onclick="navigateAdminSection('dataPengajuan', this)">
        <i class="bi bi-card-heading"></i><span class="sidebar-text">Pengajuan KTP</span>
      </a>
    </li>
    <li class="nav-item">
      <a href="javascript:void(0)" class="nav-link" onclick="navigateAdminSection('pengajuanKematian', this)">
        <i class="bi bi-file-earmark-medical"></i><span class="sidebar-text">Akte Kematian</span>
      </a>
    </li>
    <li class="nav-item">
      <a href="javascript:void(0)" class="nav-link" onclick="navigateAdminSection('pengajuanKK', this)">
        <i class="bi bi-people"></i><span class="sidebar-text">Pengajuan KK</span>
      </a>
    </li>
    <li class="nav-item">
      <a href="javascript:void(0)" class="nav-link" onclick="navigateAdminSection('pengajuanPindah', this)">
        <i class="bi bi-box-arrow-right"></i><span class="sidebar-text">Surat Pindah</span>
      </a>
    </li>
  `;

  if (isSuper) {
    menu += `
      <li class="nav-item">
        <a href="javascript:void(0)" class="nav-link" onclick="navigateAdminSection('userManagement', this)">
          <i class="bi bi-person-gear"></i><span class="sidebar-text">Kelola User</span>
        </a>
      </li>
      <li class="nav-item">
        <a href="javascript:void(0)" class="nav-link" onclick="navigateAdminSection('hakAksesEdit', this)">
          <i class="bi bi-sliders2-vertical"></i><span class="sidebar-text">Hak Akses Edit</span>
        </a>
      </li>
      <li class="nav-item">
        <a href="javascript:void(0)" class="nav-link" onclick="navigateAdminSection('backupCleanup', this)">
          <i class="bi bi-database-gear"></i><span class="sidebar-text">Backup &amp; Hapus</span>
        </a>
      </li>
      <li class="nav-item">
        <a href="javascript:void(0)" class="nav-link" onclick="navigateAdminSection('activityLog', this)">
          <i class="bi bi-journal-text"></i><span class="sidebar-text">Log Aktivitas</span>
        </a>
      </li>
    `;
  }

  menu += `
    <li class="nav-item">
      <a href="javascript:void(0)" id="navGantiPassword" class="nav-link" onclick="navigateAdminSection('gantiPassword', this)">
        <i class="bi bi-shield-lock"></i><span class="sidebar-text">Ganti Password</span>
      </a>
    </li>
    <li class="nav-item mt-3">
      <a href="javascript:void(0)" class="nav-link text-danger" onclick="handleLogout()">
        <i class="bi bi-box-arrow-left"></i><span class="sidebar-text">Logout</span>
      </a>
    </li>
  `;
  menuContainer.innerHTML = menu;
}

function navigateAdminSection(sectionName, element) {
  if (element) {
    document.querySelectorAll('#adminSidebarMenu .nav-link').forEach(function(el) {
      el.classList.remove('active');
    });
    element.classList.add('active');
  }

  if (window.innerWidth <= 768) {
    var sb = document.getElementById('sidebar');
    if (sb) sb.classList.remove('show-mobile');
  }

  safeToggleDisplay('adminSectionDashboard', false);
  safeToggleDisplay('adminSectionDataPengajuan', false);
  safeToggleDisplay('adminSectionPengajuanKK', false);
  safeToggleDisplay('adminSectionAkteKematian', false);
  safeToggleDisplay('adminSectionPengajuanPindah', false);
  safeToggleDisplay('adminSectionUserManagement', false);
  safeToggleDisplay('adminSectionActivityLog', false);
  safeToggleDisplay('adminSectionBackupCleanup', false);
  safeToggleDisplay('secHakAksesEdit', false);
  safeToggleDisplay('adminSectionGantiPassword', false);

  if (sectionName !== 'gantiPassword' && typeof cancelSetup2FA === 'function') {
    cancelSetup2FA();
  }

  if (sectionName === 'dashboard') {
    safeToggleDisplay('adminSectionDashboard', true);
    loadDashboardBundle();
  } else if (sectionName === 'dataPengajuan') {
    safeToggleDisplay('adminSectionDataPengajuan', true);
    var tglEl = document.getElementById('pTglPengajuan');
    if (tglEl && !tglEl.value) tglEl.value = getTodayWIBString();
    loadAllPengajuanData();
  } else if (sectionName === 'pengajuanKK') {
    safeToggleDisplay('adminSectionPengajuanKK', true);
    var tglKK = document.getElementById('kkTglPengajuan');
    if (tglKK && !tglKK.value) tglKK.value = getTodayWIBString();
    loadDataPengajuanKK();
  } else if (sectionName === 'pengajuanKematian') {
    safeToggleDisplay('adminSectionAkteKematian', true);
    var tglKm = document.getElementById('kmTglPengajuan');
    if (tglKm && !tglKm.value) tglKm.value = getTodayWIBString();
    loadDataKematian();
  } else if (sectionName === 'pengajuanPindah') {
    safeToggleDisplay('adminSectionPengajuanPindah', true);
    var tglPnd = document.getElementById('pndTglPengajuan');
    if (tglPnd && !tglPnd.value) tglPnd.value = getTodayWIBString();
    loadDataPengajuanPindah();
  } else if (sectionName === 'userManagement') {
    safeToggleDisplay('adminSectionUserManagement', true);
    loadUserList();
  } else if (sectionName === 'hakAksesEdit') {
    var rolePermCheck = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
    if (rolePermCheck !== 'ADMINISTRATOR') {
      Swal.fire('Akses Ditolak', 'Halaman ini hanya dapat diakses oleh Administrator.', 'error');
      navigateAdminSection('dashboard');
      return;
    }
    safeToggleDisplay('secHakAksesEdit', true);
    if (typeof loadOperatorEditPermissionsUI === 'function') loadOperatorEditPermissionsUI();
  } else if (sectionName === 'backupCleanup') {
    var roleCheck = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
    if (roleCheck !== 'ADMINISTRATOR') {
      Swal.fire('Akses Ditolak', 'Halaman ini hanya dapat diakses oleh Administrator.', 'error');
      navigateAdminSection('dashboard');
      return;
    }
    safeToggleDisplay('adminSectionBackupCleanup', true);
    resetBackupPreviewState();
  } else if (sectionName === 'activityLog') {
    safeToggleDisplay('adminSectionActivityLog', true);
    loadActivityLogs();
  } else if (sectionName === 'gantiPassword') {
    safeToggleDisplay('adminSectionGantiPassword', true);
    var navName = document.getElementById('adminNavName');
    var navRole = document.getElementById('adminRoleBadge');
    var gpName = document.getElementById('gpAccountName');
    var gpRole = document.getElementById('gpAccountRole');
    if (gpName && navName) gpName.innerText = navName.innerText || '-';
    if (gpRole && navRole) gpRole.innerText = navRole.innerText || 'USER';
    if (typeof resetFormGantiPassword === 'function') resetFormGantiPassword();
    if (typeof load2FAStatusUI === 'function') load2FAStatusUI();
  }
}


// ==========================================================
// 4. AUTENTIKASI (LOGIN & LOGOUT)
// ==========================================================
function completeAdminLogin_(res) {
  currentToken = res.token;
  currentUser = res.user;

  sessionStorage.setItem('ktp_token', currentToken);
  sessionStorage.setItem('ktp_user', JSON.stringify(currentUser));

  var pEl = document.getElementById('loginPassword');
  if (pEl) pEl.value = '';

  var nameEl = document.getElementById('adminNavName');
  var roleEl = document.getElementById('adminRoleBadge');
  if (nameEl) nameEl.innerText = currentUser.nama;
  if (roleEl) roleEl.innerText = currentUser.role;

  showAdminView();
}

function handleLogin(e) {
  if (e) {
    e.preventDefault();
    e.stopPropagation();
  }

  var uEl = document.getElementById('loginUsername');
  var pEl = document.getElementById('loginPassword');
  if (!uEl || !pEl) return false;

  var u = uEl.value.trim();
  var p = pEl.value;

  if (!u || !p) {
    Swal.fire('Peringatan', 'Silakan isi username dan password.', 'warning');
    return false;
  }

  Swal.fire({
    title: 'Memeriksa Kredensial...',
    allowOutsideClick: false,
    didOpen: function() { Swal.showLoading(); }
  });

  google.script.run
    .withSuccessHandler(function(res) {
      Swal.close();
      if (res && res.success) {
        if (res.require2FA && res.tempToken) {
          promptVerify2FA(res.tempToken);
          return;
        }
        completeAdminLogin_(res);
      } else {
        Swal.fire('Login Gagal', (res && res.message) || 'Username atau password salah', 'error');
      }
    })
    .withFailureHandler(function(err) {
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .loginAdmin(u, p);

  return false;
}

function promptVerify2FA(tempToken) {
  Swal.fire({
    title: 'Verifikasi 2 Langkah',
    html: '<div class="small text-muted mb-2">Masukkan 6 digit kode dari aplikasi <strong>Google Authenticator</strong> di HP Anda:</div>',
    input: 'text',
    inputPlaceholder: '000000',
    inputAttributes: {
      maxlength: 6,
      inputmode: 'numeric',
      autocomplete: 'one-time-code',
      style: 'text-align:center; letter-spacing:8px; font-size:1.5rem; font-weight:700;'
    },
    showCancelButton: true,
    confirmButtonText: '<i class="bi bi-shield-check me-1"></i> Verifikasi &amp; Masuk',
    cancelButtonText: 'Batal',
    confirmButtonColor: '#0d6efd',
    allowOutsideClick: false,
    didOpen: function() {
      var inp = Swal.getInput();
      if (inp) {
        inp.addEventListener('input', function() {
          this.value = this.value.replace(/[^0-9]/g, '').slice(0, 6);
        });
      }
    },
    preConfirm: function(code) {
      var clean = String(code || '').replace(/\D/g, '');
      if (clean.length !== 6) {
        Swal.showValidationMessage('Kode Authenticator harus tepat 6 digit angka.');
        return false;
      }
      return clean;
    }
  }).then(function(result) {
    if (!result.isConfirmed || !result.value) return;

    Swal.fire({
      title: 'Memverifikasi Kode 2FA...',
      allowOutsideClick: false,
      didOpen: function() { Swal.showLoading(); }
    });

    google.script.run
      .withSuccessHandler(function(res) {
        Swal.close();
        if (res && res.success && res.token && res.user) {
          completeAdminLogin_(res);
        } else {
          var errMsg = (res && res.message) || 'Kode Google Authenticator tidak valid.';
          var canRetry = errMsg.toLowerCase().indexOf('sisa percobaan') > -1 ||
                         errMsg.toLowerCase().indexOf('baru saja digunakan') > -1;

          Swal.fire({
            icon: 'error',
            title: 'Verifikasi Gagal',
            text: errMsg,
            confirmButtonText: canRetry ? 'Coba Lagi' : 'Login Ulang'
          }).then(function() {
            if (canRetry) {
              promptVerify2FA(tempToken);
            }
          });
        }
      })
      .withFailureHandler(function(err) {
        Swal.close();
        Swal.fire('Error Server', err.toString(), 'error');
      })
      .verifyLogin2FA(tempToken, result.value);
  });
}

// ==========================================================
// 4B. AUTO-LOGOUT OTOMATIS SAAT IDLE 20 MENIT (ADMIN/OPERATOR)
// ==========================================================
var ADMIN_IDLE_LIMIT_MS = 20 * 60 * 1000;
var ADMIN_WARN_SECONDS = 30;
var lastAdminActivityAt = Date.now();
var adminIdleCheckTimer = null;
var adminWarnCountdownTimer = null;
var isIdleWarningOpen = false;
var idleListenersAttached = false;

function recordAdminActivity() {
  if (!currentToken || isIdleWarningOpen) return;
  lastAdminActivityAt = Date.now();
}

function startAdminIdleMonitor() {
  if (!currentToken) return;
  lastAdminActivityAt = Date.now();
  isIdleWarningOpen = false;

  if (!idleListenersAttached) {
    ['mousemove', 'mousedown', 'keydown', 'scroll', 'touchstart', 'click'].forEach(function(evt) {
      document.addEventListener(evt, recordAdminActivity, { passive: true });
    });
    idleListenersAttached = true;
  }

  if (adminIdleCheckTimer) clearInterval(adminIdleCheckTimer);
  adminIdleCheckTimer = setInterval(checkAdminIdleStatus, 5000);
}

function stopAdminIdleMonitor() {
  if (adminIdleCheckTimer) {
    clearInterval(adminIdleCheckTimer);
    adminIdleCheckTimer = null;
  }
  if (adminWarnCountdownTimer) {
    clearInterval(adminWarnCountdownTimer);
    adminWarnCountdownTimer = null;
  }
  isIdleWarningOpen = false;
}

function checkAdminIdleStatus() {
  if (!currentToken || isIdleWarningOpen) return;

  var idleDuration = Date.now() - lastAdminActivityAt;
  if (idleDuration >= ADMIN_IDLE_LIMIT_MS) {
    showIdleLogoutWarning();
  }
}

function showIdleLogoutWarning() {
  if (!currentToken || isIdleWarningOpen) return;
  isIdleWarningOpen = true;

  var sisaDetik = ADMIN_WARN_SECONDS;

  Swal.fire({
    icon: 'warning',
    title: 'Peringatan Sesi Tidak Aktif',
    html:
      '<div class="small">' +
      'Tidak ada aktivitas terdeteksi selama <strong>20 menit</strong>.<br>' +
      'Demi keamanan data, Anda akan logout otomatis dalam ' +
      '<strong id="idleCountdownText" class="text-danger fs-5">' + sisaDetik + '</strong> detik.' +
      '</div>',
    showCancelButton: true,
    confirmButtonText: '<i class="bi bi-arrow-clockwise me-1"></i> Tetap Login',
    cancelButtonText: 'Logout Sekarang',
    confirmButtonColor: '#0d6efd',
    cancelButtonColor: '#dc3545',
    allowOutsideClick: false,
    allowEscapeKey: false,
    didOpen: function() {
      var countEl = document.getElementById('idleCountdownText');
      if (adminWarnCountdownTimer) clearInterval(adminWarnCountdownTimer);

      adminWarnCountdownTimer = setInterval(function() {
        sisaDetik--;
        if (countEl) countEl.innerText = Math.max(0, sisaDetik);

        if (sisaDetik <= 0) {
          clearInterval(adminWarnCountdownTimer);
          adminWarnCountdownTimer = null;
          Swal.close();
          executeAutoLogout();
        }
      }, 1000);
    },
    willClose: function() {
      if (adminWarnCountdownTimer) {
        clearInterval(adminWarnCountdownTimer);
        adminWarnCountdownTimer = null;
      }
      isIdleWarningOpen = false;
    }
  }).then(function(result) {
    isIdleWarningOpen = false;
    if (result.isConfirmed) {
      lastAdminActivityAt = Date.now();
    } else if (result.dismiss === Swal.DismissReason.cancel) {
      executeAutoLogout();
    }
  });
}

function cleanupAdminSessionState_() {
  if (typeof stopAdminIdleMonitor === 'function') stopAdminIdleMonitor();
  if (typeof cancelSetup2FA === 'function') cancelSetup2FA();
  if (typeof hideAllOpenModals_ === 'function') hideAllOpenModals_();

  currentToken = null;
  currentUser = null;
  isDashboardBundleLoading = false;
  operatorEditPerms = { ktp: false, kematian: false, kk: false, pindah: false };
  if (typeof lastUnreadChatTotal !== 'undefined') lastUnreadChatTotal = null;
  if (typeof lastConvMsgCountMap !== 'undefined') lastConvMsgCountMap = {};
  if (typeof activeOperatorRoomId !== 'undefined') activeOperatorRoomId = null;

  sessionStorage.removeItem('ktp_token');
  sessionStorage.removeItem('ktp_user');
}

function executeAutoLogout() {
  var oldToken = currentToken;
  if (oldToken) {
    try {
      google.script.run.logoutAdmin(oldToken);
    } catch (e) {}
  }

  cleanupAdminSessionState_();

  var urlMode = '';
  try {
    urlMode = (new URLSearchParams(window.location.search).get('mode') || '').toLowerCase().trim();
  } catch (e) {}

  if (urlMode === 'operator' || (typeof APP_MODE !== 'undefined' && APP_MODE === 'operator')) {
    showLoginView();
  } else {
    showPublicView();
  }

  Swal.fire({
    icon: 'info',
    title: 'Sesi Berakhir Otomatis',
    text: 'Anda telah logout secara otomatis karena tidak ada aktivitas selama 20 menit.',
    confirmButtonText: 'Mengerti'
  });
}

function handleLogout() {
  Swal.fire({
    title: 'Konfirmasi Logout',
    text: 'Apakah Anda yakin ingin keluar dari Admin Panel?',
    icon: 'question',
    showCancelButton: true,
    confirmButtonText: 'Ya, Keluar'
  }).then(function(result) {
    if (result.isConfirmed) {
      var oldToken = currentToken;
      if (oldToken) {
        try { google.script.run.logoutAdmin(oldToken); } catch (e) {}
      }
      cleanupAdminSessionState_();

      var urlMode = '';
      try {
        urlMode = (new URLSearchParams(window.location.search).get('mode') || '').toLowerCase().trim();
      } catch (e) {}

      if (urlMode === 'operator' || (typeof APP_MODE !== 'undefined' && APP_MODE === 'operator')) {
        showLoginView();
      } else {
        showPublicView();
      }
    }
  });
}


var isAuthRedirecting = false;

function handleAuthFailureIfExpired_(res, reqToken) {
  if (!res || res.success !== false) return false;
  if (reqToken !== undefined && reqToken !== currentToken) return true;
  if (!currentToken) return true;

  var msg = (res.message || '').toString().toLowerCase();
  var isExpired = (
    res.authExpired === true ||
    msg.indexOf('sesi login') > -1 ||
    msg.indexOf('sesi anda') > -1 ||
    msg.indexOf('sesi berakhir') > -1 ||
    msg.indexOf('sesi tidak valid') > -1 ||
    msg.indexOf('sesi habis') > -1 ||
    msg.indexOf('token tidak valid') > -1 ||
    msg.indexOf('token tidak ditemukan') > -1 ||
    msg.indexOf('token kadaluarsa') > -1 ||
    msg.indexOf('token kedaluwarsa') > -1 ||
    msg.indexOf('token expired') > -1 ||
    msg.indexOf('unauthorized') > -1 ||
    msg.indexOf('login ulang') > -1 ||
    msg.indexOf('login kembali') > -1 ||
    msg.indexOf('kadaluarsa') > -1 ||
    msg.indexOf('kedaluwarsa') > -1
  );
  if (!isExpired) return false;

  if (isAuthRedirecting) return true;
  isAuthRedirecting = true;

  cleanupAdminSessionState_();
  showLoginView();

  Swal.fire({
    icon: 'warning',
    title: 'Sesi Berakhir',
    text: res.message || 'Sesi login Anda telah berakhir. Silakan login kembali.',
    confirmButtonText: 'Login Ulang'
  }).then(function() {
    isAuthRedirecting = false;
  });

  return true;
}


// ==========================================================
// 5. PENCARIAN PUBLIK (KTP & AKTE KEMATIAN)
// ==========================================================
var activePublicTab = 'KTP';
var publicMainSearchSeq = 0;

function getActivePublicServiceType_() {
  var sel = document.getElementById('publicServiceSelect');
  if (sel && sel.value) {
    return sel.value.toString().toUpperCase().trim() === 'KEMATIAN' ? 'KEMATIAN' : 'KTP';
  }
  return activePublicTab === 'KEMATIAN' ? 'KEMATIAN' : 'KTP';
}

function selectPublicService(tabName) {
  var normalized = (String(tabName || '').toUpperCase().trim() === 'KEMATIAN') ? 'KEMATIAN' : 'KTP';
  var sel = document.getElementById('publicServiceSelect');
  if (sel) sel.value = normalized;
  switchPublicTab(normalized);
}

function switchPublicTab(tabName) {
  publicMainSearchSeq++;
  safeToggleDisplay('publicSearchLoading', false);

  var normalized = (String(tabName || '').toUpperCase().trim() === 'KEMATIAN') ? 'KEMATIAN' : 'KTP';
  activePublicTab = normalized;
  activePublicSearchType = (normalized === 'KEMATIAN') ? 'kematian' : 'ktp';

  var chipKtp = document.getElementById('chipServiceKTP');
  var chipKm = document.getElementById('chipServiceKematian');
  if (chipKtp) chipKtp.classList.toggle('active', normalized === 'KTP');
  if (chipKm) chipKm.classList.toggle('active', normalized === 'KEMATIAN');

  var unifiedInp = document.getElementById('publicSearchInputUnified');
  if (unifiedInp) {
    unifiedInp.placeholder = (normalized === 'KEMATIAN')
      ? 'Masukkan NIK Meninggal (16 digit) atau Nama Almarhum...'
      : 'Masukkan NIK (16 digit) atau Nama Pemohon...';
  }

  safeToggleDisplay('publicResultContainerWrap', false);
  safeToggleDisplay('publicResultContainer', false);
  hidePublicUpdateHint_();
}

function handlePublicSearch(type) {
  var searchType = type
    ? (String(type).toUpperCase().trim() === 'KEMATIAN' ? 'KEMATIAN' : 'KTP')
    : getActivePublicServiceType_();

  activePublicTab = searchType;
  activePublicSearchType = (searchType === 'KEMATIAN') ? 'kematian' : 'ktp';

  var unifiedInp = document.getElementById('publicSearchInputUnified');
  var legacyInputId = (searchType === 'KTP') ? 'publicSearchInputKTP' : 'publicSearchInputKematian';
  var kwEl = unifiedInp || document.getElementById(legacyInputId);
  var kw = kwEl ? kwEl.value.trim() : '';

  if (kw.length < 4) {
    Swal.fire('Perhatian', 'Masukkan minimal 4 karakter (Nama atau NIK) untuk mencari data.', 'warning');
    return;
  }

  var mySeq = ++publicMainSearchSeq;
  safeToggleDisplay('publicSearchLoading', true);
  safeToggleDisplay('publicResultContainerWrap', false);
  safeToggleDisplay('publicResultContainer', false);

  if (typeof triggerPublicUpdateLookupUnified_ === 'function') {
    triggerPublicUpdateLookupUnified_(activePublicSearchType, kw);
  }

  if (searchType === 'KTP') {
    google.script.run
      .withSuccessHandler(function(res) {
        if (mySeq !== publicMainSearchSeq) return;
        safeToggleDisplay('publicSearchLoading', false);
        if (res && !res.success && res.message) {
          Swal.fire('Info', res.message, 'warning');
          return;
        }
        renderPublicKTPResult(res, kw);
      })
      .withFailureHandler(function(err) {
        if (mySeq !== publicMainSearchSeq) return;
        safeToggleDisplay('publicSearchLoading', false);
        Swal.fire('Error', err.toString(), 'error');
      })
      .searchPublicData(kw);
  } else {
    google.script.run
      .withSuccessHandler(function(res) {
        if (mySeq !== publicMainSearchSeq) return;
        safeToggleDisplay('publicSearchLoading', false);
        if (res && !res.success && res.message) {
          Swal.fire('Info', res.message, 'warning');
          return;
        }
        renderPublicKematianResult(res, kw);
      })
      .withFailureHandler(function(err) {
        if (mySeq !== publicMainSearchSeq) return;
        safeToggleDisplay('publicSearchLoading', false);
        Swal.fire('Error', err.toString(), 'error');
      })
      .searchPublicDataKematian(kw);
  }
}

function buildPublicTrackingCardsHtml(dataList, serviceType) {
  var isKematian = (serviceType === 'kematian');

  if (!dataList || dataList.length === 0) {
    var jenisTeks = isKematian ? 'Akte Kematian' : 'KTP-el';
    return (
      '<div class="yl-res-empty">' +
        '<button type="button" class="yl-res-close yl-res-empty-close" onclick="resetPublicSearch()" aria-label="Tutup hasil" title="Tutup">' +
          '<i class="bi bi-x-lg"></i>' +
        '</button>' +
        '<div class="yl-res-empty-icon"><i class="bi bi-search"></i></div>' +
        '<div class="fw-bold text-navy mb-1" style="font-size: 0.96rem;">Data pengajuan ' + jenisTeks + ' tidak ditemukan</div>' +
        '<div class="small text-muted">Pastikan Nama atau 16 digit NIK sudah sesuai, atau berkas sudah berstatus diambil.</div>' +
      '</div>'
    );
  }

  var serviceTitle = isKematian ? 'Pengajuan Akte Kematian' : 'Pengajuan KTP-el';
  var serviceIcon  = isKematian ? 'bi-file-earmark-medical' : 'bi-person-vcard';
  var iconClass    = isKematian ? ' is-kematian' : '';
  var nameLabel    = isKematian ? 'NAMA ALMARHUM' : 'NAMA PEMOHON';
  var nikLabel     = isKematian ? 'NIK MENINGGAL' : 'NIK';
  var isSingle     = (dataList.length === 1);

  var html = '';
  if (!isSingle) {
    html +=
      '<div class="yl-result-multi-bar">' +
        '<span>Ditemukan ' + dataList.length + ' berkas</span>' +
        '<button type="button" class="yl-res-close" onclick="resetPublicSearch()" aria-label="Tutup hasil" title="Tutup">' +
          '<i class="bi bi-x-lg"></i>' +
        '</button>' +
      '</div>' +
      '<div class="yl-result-scroll">';
  }

  dataList.forEach(function(item) {
    var rawStatus = (item.status || 'MENUNGGU').toString().toUpperCase().replace(/\s+/g, ' ').trim();
    if (rawStatus === 'DI TOLAK') rawStatus = 'DITOLAK';

    var statusKey = 'menunggu';
    var statusLabel = 'MENUNGGU';
    if (rawStatus === 'PROSES') {
      statusKey = 'proses';
      statusLabel = 'PROSES';
    } else if (rawStatus === 'SELESAI') {
      statusKey = 'selesai';
      statusLabel = 'SELESAI';
    } else if (rawStatus === 'DITOLAK') {
      statusKey = 'ditolak';
      statusLabel = 'DITOLAK';
    }

    var namaVal = escapeHtml(isKematian ? (item.namaMeninggal || item.nama || '-') : (item.nama || '-'));
    var nikVal  = escapeHtml(isKematian ? (item.nikMeninggal || item.nik || '-') : (item.nik || '-'));
    var tglVal  = escapeHtml(formatDisplayDate(item.tglPengajuan));

    var progressHtml = '';
    if (statusKey === 'ditolak') {
      progressHtml =
        '<div class="yl-res-note is-danger">' +
          '<i class="bi bi-x-circle-fill mt-1"></i>' +
          '<span>Pengajuan belum dapat diproses (<strong>Ditolak</strong>). Silakan konfirmasi kelengkapan berkas melalui loket pelayanan atau Live Chat.</span>' +
        '</div>';
    } else {
      var s1Cls = 'is-active-amber', l1Cls = 'is-half-amber', s2Cls = '', l2Cls = '', s3Cls = '';
      var i1 = '', i2 = '', i3 = '';
      var readyNote = '';

      if (statusKey === 'proses') {
        s1Cls = 'is-done-blue';
        l1Cls = 'is-done-blue';
        s2Cls = 'is-active-blue';
        l2Cls = 'is-half-blue';
        i1 = '<i class="bi bi-check-lg"></i>';
      } else if (statusKey === 'selesai') {
        s1Cls = 'is-done-green';
        l1Cls = 'is-done-green';
        s2Cls = 'is-done-green';
        l2Cls = 'is-done-green';
        s3Cls = 'is-active-green';
        i1 = '<i class="bi bi-check-lg"></i>';
        i2 = '<i class="bi bi-check-lg"></i>';
        i3 = '<i class="bi bi-check-lg"></i>';
        readyNote =
          '<div class="yl-res-note is-success">' +
            '<i class="bi bi-check-circle-fill mt-1"></i>' +
            '<span>Berkas telah selesai dan siap diambil di loket pelayanan Kecamatan Lubuk Baja pada jam kerja.</span>' +
          '</div>';
      }

      progressHtml =
        '<div class="yl-res-timeline">' +
          '<div class="yl-tl-step ' + s1Cls + '">' +
            '<div class="yl-tl-node">' + i1 + '</div>' +
            '<div class="yl-tl-label">Menunggu</div>' +
          '</div>' +
          '<div class="yl-tl-line ' + l1Cls + '"></div>' +
          '<div class="yl-tl-step ' + s2Cls + '">' +
            '<div class="yl-tl-node">' + i2 + '</div>' +
            '<div class="yl-tl-label">Proses</div>' +
          '</div>' +
          '<div class="yl-tl-line ' + l2Cls + '"></div>' +
          '<div class="yl-tl-step ' + s3Cls + '">' +
            '<div class="yl-tl-node">' + i3 + '</div>' +
            '<div class="yl-tl-label">Selesai</div>' +
          '</div>' +
        '</div>' +
        readyNote;
    }

    var closeBtnHtml = isSingle
      ? '<button type="button" class="yl-res-close" onclick="resetPublicSearch()" aria-label="Tutup hasil" title="Tutup"><i class="bi bi-x-lg"></i></button>'
      : '';

    html +=
      '<div class="yl-res-item">' +
        '<div class="yl-res-header">' +
          '<div class="yl-res-service">' +
            '<span class="yl-res-icon' + iconClass + '"><i class="bi ' + serviceIcon + '"></i></span>' +
            '<span class="yl-res-title">' + serviceTitle + '</span>' +
          '</div>' +
          '<div class="yl-res-actions">' +
            '<span class="yl-res-badge is-' + statusKey + '">' +
              '<span class="yl-res-badge-dot" aria-hidden="true"></span>' +
              statusLabel +
            '</span>' +
            closeBtnHtml +
          '</div>' +
        '</div>' +
        '<div class="yl-res-info">' +
          '<div class="yl-res-label">' + nameLabel + '</div>' +
          '<div class="yl-res-name">' + namaVal + '</div>' +
          '<div class="yl-res-grid">' +
            '<div>' +
              '<div class="yl-res-label">' + nikLabel + '</div>' +
              '<div class="yl-res-val mono">' + nikVal + '</div>' +
            '</div>' +
            '<div>' +
              '<div class="yl-res-label">TGL PENGAJUAN</div>' +
              '<div class="yl-res-val mono">' + tglVal + '</div>' +
            '</div>' +
          '</div>' +
        '</div>' +
        progressHtml +
      '</div>';
  });

  if (!isSingle) {
    html += '</div>';
  }
  return html;
}

function animatePublicResultCard_() {
  var wrap = document.getElementById('publicResultContainerWrap');
  var container = document.getElementById('publicResultContainer');
  if (!wrap || !container) return;

  var reduced = (typeof prefersReducedMotion_ === 'function') && prefersReducedMotion_();

  if (!reduced) {
    wrap.style.animation = 'none';
    void wrap.offsetWidth;
    wrap.style.animation = '';
  }

  var timelines = container.querySelectorAll('.yl-res-timeline');
  if (!timelines.length) return;

  if (reduced) {
    timelines.forEach(function(tl) { tl.classList.add('yl-timeline-ready'); });
    return;
  }

  requestAnimationFrame(function() {
    requestAnimationFrame(function() {
      timelines.forEach(function(tl) { tl.classList.add('yl-timeline-ready'); });
    });
  });
}

function renderPublicKTPResult(res, kw) {
  var container = document.getElementById('publicResultContainer');
  if (!container) return;

  var list = (res && res.success && Array.isArray(res.data)) ? res.data : [];
  if (list.length === 0) hidePublicUpdateHint_();
  container.innerHTML = buildPublicTrackingCardsHtml(list, 'ktp');
  safeToggleDisplay('publicResultContainerWrap', true);
  safeToggleDisplay('publicResultContainer', true);
  animatePublicResultCard_();
}

function renderPublicKematianResult(res, kw) {
  var container = document.getElementById('publicResultContainer');
  if (!container) return;

  var list = (res && res.success && Array.isArray(res.data)) ? res.data : [];
  if (list.length === 0) hidePublicUpdateHint_();
  container.innerHTML = buildPublicTrackingCardsHtml(list, 'kematian');
  safeToggleDisplay('publicResultContainerWrap', true);
  safeToggleDisplay('publicResultContainer', true);
  animatePublicResultCard_();
}

function resetPublicSearch(type) {
  publicMainSearchSeq++;
  safeToggleDisplay('publicSearchLoading', false);

  var unifiedInp = document.getElementById('publicSearchInputUnified');
  if (unifiedInp) {
    unifiedInp.value = '';
    unifiedInp.focus();
  }
  var clearBtn = document.getElementById('btnClearPublicSearch');
  if (clearBtn) clearBtn.classList.add('d-none');

  if (!type || type === 'KTP') {
    var el = document.getElementById('publicSearchInputKTP');
    if (el) el.value = '';
  }
  if (!type || type === 'KEMATIAN') {
    var el2 = document.getElementById('publicSearchInputKematian');
    if (el2) el2.value = '';
  }

  safeToggleDisplay('publicResultContainerWrap', false);
  safeToggleDisplay('publicResultContainer', false);
  hidePublicUpdateHint_();
}


// ==========================================================
// 6. DASHBOARD & STATISTIK REALTIME
// ==========================================================
var isDashboardBundleLoading = false;

function loadDashboardStats() {
  loadDashboardBundle();
}

function loadDashboardBundle() {
  if (!currentToken || isDashboardBundleLoading) return;
  isDashboardBundleLoading = true;
  var reqToken = currentToken;

  if (typeof initLaporanBulananFilters === 'function') initLaporanBulananFilters();
  if (typeof toggleAdminAnnouncementCard === 'function') toggleAdminAnnouncementCard(true);

  var bulan = (document.getElementById('lapFilterBulan') || {}).value || 'ALL';
  var tahun = (document.getElementById('lapFilterTahun') || {}).value || new Date().getFullYear().toString();

  var lastUpEl = document.getElementById('dashLastUpdated');
  var loadingLap = document.getElementById('lapBulananLoading');
  var btnCetak = document.getElementById('btnCetakLaporanBulanan');

  if (lastUpEl) lastUpEl.innerText = 'Memuat data...';
  if (loadingLap) loadingLap.classList.remove('d-none');
  if (btnCetak) btnCetak.disabled = true;

  google.script.run
    .withSuccessHandler(function(bundle) {
      if (reqToken !== currentToken) {
        isDashboardBundleLoading = false;
        return;
      }
      isDashboardBundleLoading = false;
      if (loadingLap) loadingLap.classList.add('d-none');

      if (!bundle || !bundle.success) {
        if (btnCetak) btnCetak.disabled = !lastLaporanBulananData;
        if (handleAuthFailureIfExpired_(bundle, reqToken)) return;
        if (lastUpEl) lastUpEl.innerText = 'Gagal memuat';
        return;
      }

      if (bundle.stats) {
        var resp = bundle.stats;
        var tglEl = document.getElementById('dashTodayDate');
        if (tglEl) tglEl.innerText = resp.todayDate || 'Hari ini';
        if (lastUpEl) lastUpEl.innerText = resp.lastUpdated || '-';

        var h = resp.harian || { totalHarian: 0, ktp: 0, cetakKtp: 0, cetakBlangko: 0, kk: 0, kematian: 0, pindah: 0 };

        var elTotal = document.getElementById('statTodayTotal');
        var elKTP = document.getElementById('statTodayKTP');
        var elCetakKTP = document.getElementById('statTodayCetakKTP');
        var elCetakBlangko = document.getElementById('statTodayCetakBlangko');
        var elKK = document.getElementById('statTodayKK');
        var elKem = document.getElementById('statTodayKematian');
        var elPnd = document.getElementById('statTodayPindah');

        if (elTotal) elTotal.innerText = h.totalHarian || 0;
        if (elKTP) elKTP.innerText = h.ktp || 0;
        if (elCetakKTP) elCetakKTP.innerText = h.cetakKtp || 0;
        if (elCetakBlangko) elCetakBlangko.innerText = h.cetakBlangko || 0;
        if (elKK) elKK.innerText = h.kk || 0;
        if (elKem) elKem.innerText = h.kematian || 0;
        if (elPnd) elPnd.innerText = h.pindah || 0;
      }

      if (bundle.laporan && bundle.laporan.period) {
        lastLaporanBulananData = bundle.laporan;
        if (typeof syncLaporanYearOptions === 'function') {
          syncLaporanYearOptions(bundle.laporan.availableYears || [], bundle.laporan.period.year || tahun);
        }
        if (typeof renderLaporanBulananUI === 'function') {
          renderLaporanBulananUI(bundle.laporan);
        }
        if (btnCetak) btnCetak.disabled = false;
      } else if (btnCetak) {
        btnCetak.disabled = !lastLaporanBulananData;
      }

      if (bundle.stokBlangko && typeof renderStokBlangkoUI === 'function') {
        renderStokBlangkoUI(bundle.stokBlangko);
      }

      if (bundle.announcement) {
        if (typeof renderPublicBanner === 'function') renderPublicBanner(bundle.announcement);
        if (typeof populateAnnouncementForm === 'function') populateAnnouncementForm(bundle.announcement);
      }

      if (typeof bundle.liveChatEnabled === 'boolean' && typeof updateLiveChatToggleUI === 'function') {
        updateLiveChatToggleUI(bundle.liveChatEnabled);
      }

      if (bundle.editPermissions) {
        operatorEditPerms = {
          ktp: bundle.editPermissions.ktp === true,
          kematian: bundle.editPermissions.kematian === true,
          kk: bundle.editPermissions.kk === true,
          pindah: bundle.editPermissions.pindah === true
        };
      }

      if (bundle.chatRooms && typeof applyOperatorRoomsResponse === 'function') {
        applyOperatorRoomsResponse(bundle.chatRooms);
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) {
        isDashboardBundleLoading = false;
        return;
      }
      isDashboardBundleLoading = false;
      if (loadingLap) loadingLap.classList.add('d-none');
      if (btnCetak) btnCetak.disabled = !lastLaporanBulananData;
      if (lastUpEl) lastUpEl.innerText = 'Error: ' + err.toString();
    })
    .getDashboardBundle(reqToken, bulan, tahun);
}


// ==========================================================
// 7. MODUL PENGAJUAN KTP
// ==========================================================
function cekNikAktifDiFrontend_(nikInput) {
  var nikBersih = String(nikInput || '').replace(/\D/g, '').trim();
  if (!nikBersih || !Array.isArray(allDataList)) return null;

  var statusTerblokir = ['MENUNGGU', 'DITOLAK', 'PROSES', 'SELESAI'];
  for (var i = 0; i < allDataList.length; i++) {
    var item = allDataList[i];
    if (!item) continue;
    var nikRow = String(item.nik || '').replace(/\D/g, '').trim();
    if (nikRow !== nikBersih) continue;

    var statusAsli = String(item.status || 'MENUNGGU').toUpperCase().trim();
    var statusNorm = statusAsli.replace(/\s+/g, '');
    if (statusTerblokir.indexOf(statusNorm) !== -1) {
      return {
        idData: item.idData || '-',
        nama: item.nama || '-',
        status: statusAsli,
        tglPengajuan: item.tglPengajuan || '-'
      };
    }
  }
  return null;
}

function resetFormKTP() {
  var f = document.getElementById('formPengajuanBaru');
  if (f) f.reset();
  var tgl = document.getElementById('pTglPengajuan');
  if (tgl) tgl.value = getTodayWIBString();
}

function handleSimpanPengajuan(e) {
  if (e) e.preventDefault();
  var form = {
    nama: ((document.getElementById('pNama') || {}).value || '').trim(),
    noKk: ((document.getElementById('pNoKk') || {}).value || '').trim(),
    nik: ((document.getElementById('pNik') || {}).value || '').trim(),
    kelurahan: (document.getElementById('pKelurahan') || {}).value || '',
    alamat: ((document.getElementById('pAlamat') || {}).value || '').trim(),
    rt: ((document.getElementById('pRt') || {}).value || '').trim(),
    rw: ((document.getElementById('pRw') || {}).value || '').trim(),
    noHp: ((document.getElementById('pNoHp') || {}).value || '').trim(),
    email: ((document.getElementById('pEmail') || {}).value || '').trim(),
    jnsPengajuan: (document.getElementById('pJnsPengajuan') || {}).value || '',
    status: (document.getElementById('pStatus') || {}).value || '',
    tglPengajuan: (document.getElementById('pTglPengajuan') || {}).value || ''
  };

  if (!/^\d{16}$/.test(form.nik)) {
    Swal.fire('Validasi Gagal', 'NIK harus terdiri dari 16 digit angka.', 'warning');
    return;
  }

  if (!/^\d{16}$/.test(form.noKk)) {
    Swal.fire('Validasi Gagal', 'Nomor Kartu Keluarga (KK) harus terdiri dari 16 digit angka.', 'warning');
    return;
  }

  var nikAktif = cekNikAktifDiFrontend_(form.nik);
  if (nikAktif) {
    Swal.fire({
      icon: 'error',
      title: 'Pengajuan Ditolak!',
      html: `
        <div class="text-start small">
          <p class="mb-2">NIK <strong class="font-monospace">${escapeHtml(form.nik)}</strong> tidak dapat diajukan karena masih memiliki berkas aktif:</p>
          <div class="p-2 bg-light border rounded mb-2">
            <div><strong>ID Data:</strong> <span class="font-monospace">${escapeHtml(nikAktif.idData)}</span></div>
            <div><strong>Nama:</strong> ${escapeHtml(nikAktif.nama)}</div>
            <div><strong>Tgl Pengajuan:</strong> ${escapeHtml(nikAktif.tglPengajuan)}</div>
            <div class="mt-1"><strong>Status:</strong> ${renderBadgeStatus(nikAktif.status)}</div>
          </div>
          <p class="mb-0 text-muted">Pengajuan baru hanya dapat dilakukan jika status sebelumnya sudah <strong>SUDAH DIAMBIL</strong>.</p>
        </div>
      `
    });
    return;
  }

  kirimSimpanPengajuanKTP(form, false);
}

function kirimSimpanPengajuanKTP(form, forceSave) {
  Swal.fire({
    title: forceSave ? 'Menyimpan Pengajuan Baru...' : 'Memeriksa & Menyimpan Data...',
    allowOutsideClick: false,
    didOpen: function() { Swal.showLoading(); }
  });

  google.script.run
    .withSuccessHandler(function(res) {
      Swal.close();
      if (res && res.success) {
        var idMatch = (res.message || '').match(/KTP-\d{8}-\d{4}/);
        var savedId = idMatch ? idMatch[0] : '';
        var savedItem = {
          idData: savedId || '-',
          nama: (form.nama || '').toUpperCase(),
          noKk: form.noKk || '',
          nik: form.nik || '',
          noHp: form.noHp || '',
          jnsPengajuan: form.jnsPengajuan || '',
          tglPengajuan: formatDisplayDate(form.tglPengajuan || getTodayWIBString()),
          ket: '',
          createdBy: (currentUser && currentUser.nama) ? currentUser.nama : '-'
        };

        var f = document.getElementById('formPengajuanBaru');
        if (f) f.reset();
        var tgl = document.getElementById('pTglPengajuan');
        if (tgl) tgl.value = getTodayWIBString();
        loadAllPengajuanData();

        Swal.fire({
          icon: 'success',
          title: 'Berhasil Disimpan',
          text: res.message,
          showCancelButton: true,
          confirmButtonText: '<i class="bi bi-printer me-1"></i> Cetak Resi',
          cancelButtonText: 'Tutup',
          confirmButtonColor: '#0d6efd'
        }).then(function(act) {
          if (act.isConfirmed) {
            printResiKTP(savedId, savedItem);
          }
        });
      } else if (res && res.isBlocked) {
        Swal.fire('Pengajuan Ditolak', res.message || 'NIK masih memiliki pengajuan aktif.', 'error');
      } else if (res && res.isDuplicate && res.duplicateInfo) {
        var info = res.duplicateInfo;
        Swal.fire({
          icon: 'warning',
          title: 'NIK Sudah Pernah Mengajukan!',
          html: `
            <div class="text-start small">
              <p class="mb-2">NIK <strong class="font-monospace">${escapeHtml(form.nik)}</strong> tercatat sudah pernah melakukan pengajuan KTP sebelumnya (<strong>${info.total} kali</strong>):</p>
              <div class="p-2 bg-light border rounded mb-2">
                <div><strong>ID Terakhir:</strong> <span class="font-monospace">${escapeHtml(info.idData)}</span></div>
                <div><strong>Nama:</strong> ${escapeHtml(info.nama)}</div>
                <div><strong>Tgl Pengajuan:</strong> ${escapeHtml(info.tglPengajuan)}</div>
                <div><strong>Jenis:</strong> ${escapeHtml(info.jnsPengajuan)}</div>
                <div class="mt-1"><strong>Status:</strong> ${renderBadgeStatus(info.status)}</div>
              </div>
              <p class="mb-0 text-muted">Apakah Anda tetap ingin menyimpan pengajuan baru untuk NIK ini?</p>
            </div>
          `,
          showCancelButton: true,
          confirmButtonText: 'Ya, Tetap Simpan',
          cancelButtonText: 'Batal',
          confirmButtonColor: '#0d6efd',
          cancelButtonColor: '#6c757d'
        }).then(function(confirmRes) {
          if (confirmRes.isConfirmed) {
            kirimSimpanPengajuanKTP(form, true);
          }
        });
      } else {
        if (handleAuthFailureIfExpired_(res)) return;
        Swal.fire('Gagal', (res && res.message) || 'Gagal menyimpan', 'error');
      }
    })
    .withFailureHandler(function(err) {
      Swal.close();
      Swal.fire('Error', err.toString(), 'error');
    })
    .simpanPengajuan(currentToken, form, !!forceSave);
}

function loadAllPengajuanData() {
  var infoEl = document.getElementById('paginationInfo');
  if (infoEl) infoEl.innerText = 'Memuat data...';

  if (typeof fetchOperatorEditPermissions === 'function') {
    fetchOperatorEditPermissions(function() {
      if (allDataList.length > 0) renderAdminTable();
    });
  }

  var reqToken = currentToken;
  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      if (!res || !res.success) {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        if (infoEl) infoEl.innerText = 'Gagal memuat: ' + ((res && res.message) || 'Error');
        return;
      }

      allDataList = res.data || [];
      allDataList.sort(function(a, b) {
        var timeA = parseDateStrToTime(a.createdAt) || parseDateStrToTime(a.tglPengajuan);
        var timeB = parseDateStrToTime(b.createdAt) || parseDateStrToTime(b.tglPengajuan);
        if (timeB !== timeA) return timeB - timeA;
        return (b.idData || '').toString().localeCompare((a.idData || '').toString());
      });

      syncFilterJenisKtpOptions();
      filteredDataList = allDataList.slice();
      currentPage = 1;
      applyFilters();
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      if (infoEl) infoEl.innerText = 'Error: ' + err.toString();
    })
    .getAllPengajuanData(reqToken);
}

function syncFilterJenisKtpOptions() {
  var sel = document.getElementById('filterJenisPengajuan');
  if (!sel) return;

  var currentVal = sel.value;
  var jenisList = [];
  var addUnique = function(val) {
    var v = (val || '').toString().trim();
    if (!v || v.toUpperCase() === 'KTP BARU') return;
    var exists = jenisList.some(function(x) { return x.toUpperCase() === v.toUpperCase(); });
    if (!exists) jenisList.push(v);
  };

  var srcSelect = document.getElementById('pJnsPengajuan');
  if (srcSelect && srcSelect.options) {
    for (var i = 0; i < srcSelect.options.length; i++) {
      addUnique(srcSelect.options[i].value);
    }
  }

  sel.innerHTML = '<option value="">Semua Jenis</option>' +
    jenisList.map(function(v) {
      return '<option value="' + escapeHtml(v) + '">' + escapeHtml(v) + '</option>';
    }).join('');

  if (currentVal && currentVal.toUpperCase() !== 'KTP BARU') {
    sel.value = currentVal;
  }
}

function applyActiveKtpSort_() {
  if (!currentSortCol) return;
  var colKey = currentSortCol;
  filteredDataList.sort(function(a, b) {
    var valA = (a && a[colKey] !== undefined && a[colKey] !== null) ? a[colKey] : '';
    var valB = (b && b[colKey] !== undefined && b[colKey] !== null) ? b[colKey] : '';

    if (colKey === 'tglPengajuan' || colKey === 'tglPengambilan') {
      var timeA = parseDateStrToTime(valA);
      var timeB = parseDateStrToTime(valB);
      return currentSortDir === 'asc' ? timeA - timeB : timeB - timeA;
    }

    if (colKey === 'jumlahBlangko') {
      var numA = parseInt(valA, 10) || 0;
      var numB = parseInt(valB, 10) || 0;
      return currentSortDir === 'asc' ? numA - numB : numB - numA;
    }

    return currentSortDir === 'asc'
      ? valA.toString().localeCompare(valB.toString(), undefined, { numeric: true })
      : valB.toString().localeCompare(valA.toString(), undefined, { numeric: true });
  });
}

function applyFilters() {
  var kw = ((document.getElementById('searchInput') || {}).value || '').toLowerCase().trim();
  var st = normalizeStatusKey_((document.getElementById('filterStatus') || {}).value);
  var kel = ((document.getElementById('filterKelurahan') || {}).value || '').trim();
  var jns = ((document.getElementById('filterJenisPengajuan') || {}).value || '').trim();
  var sDate = ((document.getElementById('filterStartDate') || {}).value || '').trim();
  var eDate = ((document.getElementById('filterEndDate') || {}).value || '').trim();

  if (sDate && eDate && sDate > eDate) {
    Swal.fire('Validasi', 'Tanggal awal tidak boleh lebih besar dari tanggal akhir.', 'warning');
    return;
  }

  filteredDataList = (allDataList || []).filter(function(r) {
    if (!r) return false;
    var nikStr = (r.nik || '').toString().toLowerCase();
    var namaStr = (r.nama || '').toString().toLowerCase();
    var noKkStr = (r.noKk || '').toString().toLowerCase();

    if (kw && nikStr.indexOf(kw) === -1 && namaStr.indexOf(kw) === -1 && noKkStr.indexOf(kw) === -1) {
      return false;
    }
    if (st && normalizeStatusKey_(r.status) !== st) return false;
    if (kel && (r.kelurahan || '').toString().toUpperCase().trim() !== kel.toUpperCase()) return false;
    if (jns && (r.jnsPengajuan || '').toString().toUpperCase().trim() !== jns.toUpperCase()) return false;

    if (sDate || eDate) {
      var rowTime = parseDateStrToTime(r.tglPengajuan) || parseDateStrToTime(r.createdAt);
      if (!rowTime) return false;
      if (sDate) {
        var sp = sDate.split('-');
        var startTime = new Date(parseInt(sp[0], 10), parseInt(sp[1], 10) - 1, parseInt(sp[2], 10), 0, 0, 0).getTime();
        if (rowTime < startTime) return false;
      }
      if (eDate) {
        var ep = eDate.split('-');
        var endTime = new Date(parseInt(ep[0], 10), parseInt(ep[1], 10) - 1, parseInt(ep[2], 10), 23, 59, 59).getTime();
        if (rowTime > endTime) return false;
      }
    }
    return true;
  });

  applyActiveKtpSort_();
  currentPage = 1;
  renderAdminTable();
}

function resetFilters() {
  if (document.getElementById('searchInput')) document.getElementById('searchInput').value = '';
  if (document.getElementById('filterStatus')) document.getElementById('filterStatus').value = '';
  if (document.getElementById('filterKelurahan')) document.getElementById('filterKelurahan').value = '';
  if (document.getElementById('filterJenisPengajuan')) document.getElementById('filterJenisPengajuan').value = '';
  if (document.getElementById('filterStartDate')) document.getElementById('filterStartDate').value = '';
  if (document.getElementById('filterEndDate')) document.getElementById('filterEndDate').value = '';

  currentSortCol = null;
  currentSortDir = 'asc';
  ['idData', 'nama', 'nik', 'noKk', 'kelurahan', 'jnsPengajuan', 'status', 'tglPengajuan', 'tglPengambilan', 'jumlahBlangko'].forEach(function(col) {
    var icon = document.getElementById('sortIcon_' + col);
    if (icon) icon.className = 'bi bi-arrow-down-up small text-muted';
  });

  filteredDataList = (allDataList || []).slice();
  currentPage = 1;
  renderAdminTable();
}

function sortData(colKey) {
  if (currentSortCol === colKey) {
    currentSortDir = (currentSortDir === 'asc' ? 'desc' : 'asc');
  } else {
    currentSortCol = colKey;
    currentSortDir = 'asc';
  }

  ['idData', 'nama', 'nik', 'noKk', 'kelurahan', 'jnsPengajuan', 'status', 'tglPengajuan', 'tglPengambilan', 'jumlahBlangko'].forEach(function(col) {
    var icon = document.getElementById('sortIcon_' + col);
    if (icon) icon.className = 'bi bi-arrow-down-up small text-muted';
  });

  var activeIcon = document.getElementById('sortIcon_' + colKey);
  if (activeIcon) {
    activeIcon.className = (currentSortDir === 'asc' ? 'bi bi-sort-down small text-primary fw-bold' : 'bi bi-sort-up small text-primary fw-bold');
  }

  applyActiveKtpSort_();
  currentPage = 1;
  renderAdminTable();
}

function renderAdminTable() {
  var tbody = document.getElementById('tablePengajuanBody') ||
              document.getElementById('adminTableBody') ||
              document.getElementById('pengajuanTableBody') ||
              document.querySelector('#adminSectionDataPengajuan tbody');
  var infoEl = document.getElementById('paginationInfo');

  if (!tbody) return;
  tbody.innerHTML = '';

  var total = filteredDataList.length;
  if (total === 0) {
    tbody.innerHTML = '<tr><td colspan="10" class="text-center text-muted py-4">Tidak ada data ditemukan.</td></tr>';
    if (infoEl) infoEl.innerText = 'Menampilkan 0 data';
    renderKtpPaginationNav(0);
    return;
  }

  var start = (currentPage - 1) * pageSize;
  var end = Math.min(start + pageSize, total);
  var pageItems = filteredDataList.slice(start, end);

  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  var isSuper = (role === 'ADMINISTRATOR');

  tbody.innerHTML = pageItems.map(function(item) {
    var st = normalizeStatusKey_(item.status);
    var isSudahDiambil = (st === 'SUDAH DIAMBIL');
    var lockEdit1 = !isSuper && (st === 'SELESAI' || isSudahDiambil);
    var lockEdit2 = !isSuper && (st !== 'SELESAI');
    var canEditKtp = isSuper || (canUserEdit('ktp') && !isSudahDiambil);
    var titleEdit2 = !isSuper
      ? (isSudahDiambil ? 'Terkunci: Berkas sudah DIAMBIL' : (st !== 'SELESAI' ? 'Terkunci: Status harus SELESAI terlebih dahulu' : 'Update Pengambilan'))
      : 'Update Pengambilan';

    var rawJmlCetak =
      (item.jumlahBlangko !== undefined && item.jumlahBlangko !== null && item.jumlahBlangko !== '') ? item.jumlahBlangko :
      (item.jmlBlangko !== undefined && item.jmlBlangko !== null && item.jmlBlangko !== '') ? item.jmlBlangko :
      (item.jumlahCetak !== undefined && item.jumlahCetak !== null && item.jumlahCetak !== '') ? item.jumlahCetak :
      (item.JUMLAH_BLANGKO !== undefined && item.JUMLAH_BLANGKO !== null && item.JUMLAH_BLANGKO !== '') ? item.JUMLAH_BLANGKO :
      0;

    var safeId = encodeJsParam(item.idData);
    var safeSt = encodeJsParam(item.status);

    return `
      <tr>
        <td class="font-monospace fw-bold">${escapeHtml(item.idData)}</td>
        <td class="fw-bold">${escapeHtml(item.nama)}</td>
        <td class="font-monospace">${escapeHtml(item.nik)}</td>
        <td>${escapeHtml(item.kelurahan)}</td>
        <td><span class="badge bg-info text-dark">${escapeHtml(item.jnsPengajuan)}</span></td>
        <td>${renderBadgeStatus(item.status)}</td>
        <td>${escapeHtml(item.tglPengajuan || '-')}</td>
        <td class="text-center fw-semibold">${escapeHtml(String(rawJmlCetak))}</td>
        <td class="text-nowrap">
          <span class="badge bg-light text-navy border" title="Dibuat: ${escapeHtml(item.createdBy || '-')} | Diubah: ${escapeHtml(item.updatedBy || '-')}">
            <i class="bi bi-person me-1 text-primary"></i>${escapeHtml(item.createdBy || '-')}
          </span>
        </td>
        <td class="text-center">
          <div class="btn-group btn-group-sm" role="group">
            <button class="btn btn-outline-info" title="Lihat Detail" onclick="openDetailKTPModal(decodeURIComponent('${safeId}'))">
              <i class="bi bi-eye"></i>
            </button>
            <button class="btn btn-outline-warning" title="${lockEdit1 ? 'Terkunci: Status sudah SELESAI/DIAMBIL' : 'Edit Status Awal'}"
              onclick="openEdit1Modal(decodeURIComponent('${safeId}'), decodeURIComponent('${safeSt}'))" ${lockEdit1 ? 'disabled style="opacity: 0.45; cursor: not-allowed;"' : ''}>
              <i class="bi bi-pencil-square"></i>
            </button>
            <button class="btn btn-outline-success" title="${titleEdit2}"
              onclick="openEdit2Modal(decodeURIComponent('${safeId}'))" ${lockEdit2 ? 'disabled style="opacity: 0.45; cursor: not-allowed;"' : ''}>
              <i class="bi bi-check2-circle"></i>
            </button>
            ${canPrintResiItem_(item)
              ? `<button class="btn btn-outline-secondary" title="Cetak Resi KTP" onclick="printResiKTP(decodeURIComponent('${safeId}'))"><i class="bi bi-printer"></i></button>`
              : `<button class="btn btn-outline-secondary" disabled title="Operator hanya bisa cetak status Menunggu / Proses" style="opacity:0.4; cursor:not-allowed;"><i class="bi bi-printer"></i></button>`
            }
            ${canEditKtp ? `
            <button class="btn btn-outline-primary" title="${isSuper ? 'Koreksi Admin' : 'Edit Data KTP'}" onclick="openEditAllKTPModal(decodeURIComponent('${safeId}'))">
              <i class="bi bi-gear"></i>
            </button>
            ` : ''}
            ${isSuper ? `
            <button class="btn btn-outline-danger" title="Hapus Data" onclick="confirmDeleteData(decodeURIComponent('${safeId}'))">
              <i class="bi bi-trash"></i>
            </button>
            ` : ''}
          </div>
        </td>
      </tr>
    `;
  }).join('');

  if (infoEl) {
    infoEl.innerText = `Menampilkan ${start + 1} - ${end} dari ${total} data`;
  }

  renderKtpPaginationNav(Math.ceil(total / pageSize));
}

function renderKtpPaginationNav(totalPages) {
  var nav = document.getElementById('ktpPaginationNav') || document.getElementById('paginationNav');
  if (!nav) return;
  if (totalPages === 0) totalPages = 1;

  var prevDisabled = (currentPage <= 1) ? 'disabled' : '';
  var nextDisabled = (currentPage >= totalPages) ? 'disabled' : '';

  nav.innerHTML = `
    <button type="button" class="btn btn-outline-secondary btn-sm" ${prevDisabled} onclick="changeKtpPage(${currentPage - 1})">
      Sebelumnya
    </button>
    <button type="button" class="btn btn-outline-secondary btn-sm" ${nextDisabled} onclick="changeKtpPage(${currentPage + 1})">
      Berikutnya
    </button>
  `;
}

function changeKtpPage(p) {
  var totalPages = Math.ceil((filteredDataList || []).length / pageSize) || 1;
  if (p < 1 || p > totalPages) return;
  currentPage = p;
  renderAdminTable();
}
function changePageSize(size) { pageSize = parseInt(size, 10) || 10; currentPage = 1; renderAdminTable(); }
function changeKtpPageSize(size) { changePageSize(size); }

function toggleEdit1BlangkoFields() {
  var st = ((document.getElementById('edit1Status') || {}).value || '').toUpperCase().trim();
  var wrap = document.getElementById('edit1BlangkoWrapper');
  var jmlEl = document.getElementById('edit1JumlahBlangko');
  var catWrap = document.getElementById('edit1CatatanWrapper');
  var catEl = document.getElementById('edit1Catatan');

  if (!wrap) return;

  if (st === 'SELESAI') {
    wrap.classList.remove('d-none');
    if (jmlEl && (!jmlEl.value || parseInt(jmlEl.value, 10) < 1)) {
      jmlEl.value = '1';
    }
    toggleEdit1CatatanField();
  } else {
    wrap.classList.add('d-none');
    if (catWrap) catWrap.classList.add('d-none');
    if (catEl) catEl.value = '';
  }
}

function toggleEdit1CatatanField() {
  var jmlEl = document.getElementById('edit1JumlahBlangko');
  var catWrap = document.getElementById('edit1CatatanWrapper');
  var catEl = document.getElementById('edit1Catatan');
  if (!catWrap) return;

  var jml = parseInt((jmlEl || {}).value, 10) || 0;
  if (jml > 1) {
    catWrap.classList.remove('d-none');
  } else {
    catWrap.classList.add('d-none');
    if (catEl) catEl.value = '';
  }
}

function openEdit1Modal(idData, status) {
  var item = (allDataList || []).find(function(x) { return x.idData === idData; });
  var idEl = document.getElementById('edit1IdData');
  var stEl = document.getElementById('edit1Status');
  var jmlEl = document.getElementById('edit1JumlahBlangko');
  var catEl = document.getElementById('edit1Catatan');

  var normSt = normalizeStatusKey_(status || (item && item.status));
  var validEdit1 = (normSt === 'PROSES' || normSt === 'DITOLAK' || normSt === 'SELESAI');
  var initialSt = validEdit1 ? normSt : (normSt === 'SUDAH DIAMBIL' ? 'SELESAI' : 'PROSES');

  if (idEl) idEl.value = idData;
  if (stEl) stEl.value = initialSt;
  if (jmlEl) jmlEl.value = (item && item.jumlahBlangko) ? item.jumlahBlangko : '1';
  if (catEl) catEl.value = (item && item.catatan) ? item.catatan : '';

  toggleEdit1BlangkoFields();

  var m = document.getElementById('modalEdit1');
  if (m) bootstrap.Modal.getOrCreateInstance(m).show();
}

function submitEdit1() {
  var idData = (document.getElementById('edit1IdData') || {}).value;
  var status = normalizeStatusKey_((document.getElementById('edit1Status') || {}).value);
  var jumlahBlangko = '';
  var catatan = '';

  if (!status || (status !== 'PROSES' && status !== 'DITOLAK' && status !== 'SELESAI')) {
    Swal.fire('Validasi Gagal', 'Silakan pilih status baru terlebih dahulu.', 'warning');
    return;
  }

  if (status === 'SELESAI') {
    var jmlVal = parseInt((document.getElementById('edit1JumlahBlangko') || {}).value, 10);
    if (isNaN(jmlVal) || jmlVal < 1) {
      Swal.fire('Validasi Gagal', 'Jumlah blangko wajib diisi minimal 1.', 'warning');
      return;
    }
    jumlahBlangko = jmlVal;

    if (jmlVal > 1) {
      catatan = ((document.getElementById('edit1Catatan') || {}).value || '').trim().toUpperCase();
      if (!catatan) {
        Swal.fire('Catatan Wajib Diisi', 'Karena jumlah blangko lebih dari 1, silakan isi catatan alasannya terlebih dahulu.', 'warning');
        var catInput = document.getElementById('edit1Catatan');
        if (catInput) catInput.focus();
        return;
      }
    }
  }

  var confirmText = 'Simpan perubahan status menjadi ' + status +
    (status === 'SELESAI' ? ' (Jumlah Blangko: ' + jumlahBlangko + ')?' : '?');

  Swal.fire({
    title: 'Konfirmasi',
    text: confirmText,
    icon: 'question',
    showCancelButton: true,
    confirmButtonText: 'Ya, Simpan'
  }).then(function(res) {
    if (res.isConfirmed) {
      var reqToken = currentToken;
      showLoadingSwal_('Menyimpan Status...');
      google.script.run
        .withSuccessHandler(function(response) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (response && response.success) {
            safeHideModal('modalEdit1');
            Swal.fire('Berhasil', response.message, 'success');
            loadAllPengajuanData();
          } else {
            if (handleAuthFailureIfExpired_(response, reqToken)) return;
            Swal.fire('Gagal', (response && response.message) || 'Gagal update status', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .updateStatusAwal(reqToken, idData, status, jumlahBlangko, catatan);
    }
  });
}

function openEdit2Modal(idData) {
  var item = allDataList.find(function(x) { return x.idData === idData; });
  if (!item) {
    Swal.fire('Error', 'Data tidak ditemukan.', 'error');
    return;
  }

  var defDate = formatToInputDate(item.tglPengambilan);
  var st = (item.status || 'MENUNGGU').toUpperCase().trim();
  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  var isSuper = (role === 'ADMINISTRATOR');

  var statusOptionsHtml = isSuper
    ? `
        <option value="MENUNGGU" ${st === 'MENUNGGU' ? 'selected' : ''}>MENUNGGU</option>
        <option value="PROSES" ${st === 'PROSES' ? 'selected' : ''}>PROSES</option>
        <option value="DITOLAK" ${st === 'DITOLAK' ? 'selected' : ''}>DITOLAK</option>
        <option value="SELESAI" ${st === 'SELESAI' ? 'selected' : ''}>SELESAI</option>
        <option value="SUDAH DIAMBIL" ${(st === 'SUDAH DIAMBIL' || st === 'SUDAH DI AMBIL') ? 'selected' : ''}>SUDAH DIAMBIL</option>
      `
    : `
        <option value="SUDAH DIAMBIL" ${(st === 'SUDAH DIAMBIL' || st === 'SUDAH DI AMBIL') ? 'selected' : ''}>SUDAH DIAMBIL</option>
      `;

  Swal.fire({
    title: 'Update Pengambilan (Edit 2)',
    html: `
      <div class="text-start small">
        <div class="mb-2"><strong>ID:</strong> ${escapeHtml(item.idData)} - ${escapeHtml(item.nama)}</div>
        <div class="mb-3">
          <label class="fw-bold mb-1">Status Pengajuan</label>
          <select id="swalEdit2Status" class="form-select">
            ${statusOptionsHtml}
          </select>
        </div>
        <div class="mb-3">
          <label class="fw-bold mb-1">Tanggal Pengambilan</label>
          <input type="date" id="swalEdit2Tgl" class="form-control" value="${defDate}">
        </div>
        <div class="mb-2">
          <label class="fw-bold mb-1">Keterangan / Catatan</label>
          <textarea id="swalEdit2Ket" class="form-control" rows="2">${escapeHtml(item.ket || '')}</textarea>
        </div>
      </div>
    `,
    showCancelButton: true,
    confirmButtonText: 'Simpan Perubahan',
    cancelButtonText: 'Batal',
    focusConfirm: false,
    preConfirm: function() {
      var newStatus = document.getElementById('swalEdit2Status').value;
      var newTgl = document.getElementById('swalEdit2Tgl').value;
      var newKet = document.getElementById('swalEdit2Ket').value.trim();

      if ((newStatus === 'SUDAH DIAMBIL' || newStatus === 'SUDAH DI AMBIL') && !newTgl) {
        Swal.showValidationMessage('Tanggal pengambilan wajib diisi jika status "SUDAH DIAMBIL"!');
        return false;
      }
      return { status: newStatus, tglAmbil: newTgl, ket: newKet };
    }
  }).then(function(result) {
    if (result.isConfirmed && result.value) {
      var reqToken = currentToken;
      showLoadingSwal_('Menyimpan Pengambilan...');
      google.script.run
        .withSuccessHandler(function(res) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (res && res.success) {
            Swal.fire('Berhasil', res.message, 'success');
            loadAllPengajuanData();
          } else {
            if (handleAuthFailureIfExpired_(res, reqToken)) return;
            Swal.fire('Gagal', (res && res.message) || 'Gagal menyimpan.', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error', err.toString(), 'error');
        })
        .updatePengajuan2(reqToken, idData, result.value.status, result.value.tglAmbil, result.value.ket);
    }
  });
}

function toggleEditAllKtpBlangkoFields() {
  var st = normalizeStatusKey_((document.getElementById('editAllKtpStatus') || {}).value);
  var wrap = document.getElementById('editAllKtpBlangkoWrapper');
  var jmlEl = document.getElementById('editAllKtpJumlahBlangko');
  var catWrap = document.getElementById('editAllKtpCatatanWrapper');
  var catEl = document.getElementById('editAllKtpCatatan');

  if (!wrap) return;

  if (st === 'SELESAI' || st === 'SUDAH DIAMBIL') {
    wrap.classList.remove('d-none');
    if (jmlEl && (!jmlEl.value || parseInt(jmlEl.value, 10) < 1)) {
      jmlEl.value = '1';
    }
    toggleEditAllKtpCatatanField();
  } else {
    wrap.classList.add('d-none');
    if (catWrap) catWrap.classList.add('d-none');
    if (catEl) catEl.value = '';
  }
}

function toggleEditAllKtpCatatanField() {
  var jmlEl = document.getElementById('editAllKtpJumlahBlangko');
  var catWrap = document.getElementById('editAllKtpCatatanWrapper');
  var catEl = document.getElementById('editAllKtpCatatan');
  if (!catWrap) return;

  var jml = parseInt((jmlEl || {}).value, 10) || 0;
  if (jml > 1) {
    catWrap.classList.remove('d-none');
  } else {
    catWrap.classList.add('d-none');
    if (catEl) catEl.value = '';
  }
}

function openEditAllKTPModal(idData) {
  if (!canUserEdit('ktp')) {
    Swal.fire('Akses Ditolak', 'Akses edit data KTP sedang dinonaktifkan oleh Administrator.', 'error');
    return;
  }

  var item = (allDataList || []).find(function(x) { return x.idData === idData; });
  if (!item) {
    Swal.fire('Error', 'Data pengajuan KTP tidak ditemukan.', 'error');
    return;
  }

  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  var isSuper = (role === 'ADMINISTRATOR');
  var st = normalizeStatusKey_(item.status) || 'MENUNGGU';
  if (!isSuper && st === 'SUDAH DIAMBIL') {
    Swal.fire('Terkunci', 'Data KTP berstatus SUDAH DIAMBIL terkunci untuk Operator.', 'warning');
    return;
  }

  document.getElementById('editAllKtpIdData').value = item.idData || '';
  document.getElementById('editAllKtpTglPengajuan').value = formatToInputDate(item.tglPengajuan) || formatToInputDate(item.createdAt);
  document.getElementById('editAllKtpNik').value = cleanSheetStr_(item.nik);
  document.getElementById('editAllKtpNama').value = item.nama || '';
  document.getElementById('editAllKtpNoKk').value = cleanSheetStr_(item.noKk);
  document.getElementById('editAllKtpNoHp').value = cleanSheetStr_(item.noHp || item.noWhatsapp);
  document.getElementById('editAllKtpEmail').value = item.email || '';
  document.getElementById('editAllKtpKelurahan').value = item.kelurahan || 'BALOI INDAH';
  document.getElementById('editAllKtpRt').value = cleanSheetStr_(item.rt);
  document.getElementById('editAllKtpRw').value = cleanSheetStr_(item.rw);
  document.getElementById('editAllKtpJnsPengajuan').value = item.jnsPengajuan || 'KTP PEMULA/SPTJM';
  document.getElementById('editAllKtpAlamat').value = item.alamat || '';

  var stEl = document.getElementById('editAllKtpStatus');
  var tglAmbilEl = document.getElementById('editAllKtpTglAmbil');
  if (stEl) {
    stEl.value = st;
    if (!stEl.value) stEl.value = 'MENUNGGU';
    stEl.disabled = !isSuper;
  }
  if (tglAmbilEl) {
    tglAmbilEl.value = formatToInputDate(item.tglPengambilan);
    tglAmbilEl.disabled = !isSuper;
  }
  document.getElementById('editAllKtpKet').value = item.ket || '';

  var jmlEl = document.getElementById('editAllKtpJumlahBlangko');
  var catEl = document.getElementById('editAllKtpCatatan');
  if (jmlEl) {
    jmlEl.value = item.jumlahBlangko || '1';
    jmlEl.disabled = !isSuper;
  }
  if (catEl) {
    catEl.value = item.catatan || '';
    catEl.disabled = !isSuper;
  }
  toggleEditAllKtpBlangkoFields();

  var m = document.getElementById('modalEditAllKTP');
  if (m) bootstrap.Modal.getOrCreateInstance(m).show();
}

function submitEditAllKTP() {
  if (!canUserEdit('ktp')) {
    Swal.fire('Akses Ditolak', 'Akses edit data KTP sedang dinonaktifkan oleh Administrator.', 'error');
    return;
  }

  var idData = document.getElementById('editAllKtpIdData').value;
  var nik = (document.getElementById('editAllKtpNik').value || '').trim();
  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  var isSuper = (role === 'ADMINISTRATOR');
  var existingItem = (allDataList || []).find(function(x) { return x.idData === idData; });
  var statusVal = isSuper
    ? normalizeStatusKey_((document.getElementById('editAllKtpStatus') || {}).value)
    : (normalizeStatusKey_(existingItem && existingItem.status) || normalizeStatusKey_((document.getElementById('editAllKtpStatus') || {}).value));

  if (!isSuper && statusVal === 'SUDAH DIAMBIL') {
    Swal.fire('Terkunci', 'Data KTP berstatus SUDAH DIAMBIL terkunci untuk Operator.', 'warning');
    return;
  }

  if (!/^\d{16}$/.test(nik)) {
    Swal.fire('Validasi', 'NIK harus terdiri dari 16 digit angka.', 'warning');
    return;
  }

  var noKkEdit = ((document.getElementById('editAllKtpNoKk') || {}).value || '').trim();
  if (!/^\d{16}$/.test(noKkEdit)) {
    Swal.fire('Validasi', 'Nomor Kartu Keluarga (KK) harus terdiri dari 16 digit angka.', 'warning');
    return;
  }

  var tglAmbilVal = isSuper
    ? (document.getElementById('editAllKtpTglAmbil').value || '')
    : formatToInputDate(existingItem && existingItem.tglPengambilan);

  if (isSuper && statusVal === 'SUDAH DIAMBIL' && !tglAmbilVal) {
    Swal.fire('Validasi', 'Tanggal pengambilan wajib diisi jika status SUDAH DIAMBIL.', 'warning');
    return;
  }

  var jmlBlangko = '';
  var catatanBlangko = '';

  if (statusVal === 'SELESAI' || statusVal === 'SUDAH DIAMBIL') {
    var rawJml = isSuper
      ? (document.getElementById('editAllKtpJumlahBlangko') || {}).value
      : (existingItem && existingItem.jumlahBlangko ? existingItem.jumlahBlangko : (document.getElementById('editAllKtpJumlahBlangko') || {}).value);
    var parsedJml = parseInt(rawJml, 10);
    if (isNaN(parsedJml) || parsedJml < 1) {
      Swal.fire('Validasi', 'Jumlah blangko wajib diisi minimal 1 jika status SELESAI atau SUDAH DIAMBIL.', 'warning');
      return;
    }
    jmlBlangko = parsedJml;
    if (parsedJml > 1) {
      catatanBlangko = (isSuper
        ? ((document.getElementById('editAllKtpCatatan') || {}).value || '')
        : ((existingItem && existingItem.catatan) || '')
      ).toString().trim().toUpperCase();
      if (isSuper && !catatanBlangko) {
        Swal.fire('Validasi', 'Catatan wajib diisi jika jumlah blangko lebih dari 1.', 'warning');
        return;
      }
    }
  }

  var payload = {
    tglPengajuan: document.getElementById('editAllKtpTglPengajuan').value,
    nik: nik,
    nama: document.getElementById('editAllKtpNama').value.trim().toUpperCase(),
    noKk: noKkEdit,
    noHp: document.getElementById('editAllKtpNoHp').value.trim(),
    email: (document.getElementById('editAllKtpEmail').value || '').trim(),
    kelurahan: document.getElementById('editAllKtpKelurahan').value,
    rt: document.getElementById('editAllKtpRt').value.trim(),
    rw: document.getElementById('editAllKtpRw').value.trim(),
    jnsPengajuan: document.getElementById('editAllKtpJnsPengajuan').value,
    alamat: document.getElementById('editAllKtpAlamat').value.trim().toUpperCase(),
    status: statusVal,
    tglAmbil: tglAmbilVal,
    jumlahBlangko: jmlBlangko,
    catatan: catatanBlangko,
    ket: (document.getElementById('editAllKtpKet').value || '').trim().toUpperCase()
  };

  var reqToken = currentToken;
  showLoadingSwal_('Menyimpan Koreksi...');

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      Swal.close();
      if (res && res.success) {
        safeHideModal('modalEditAllKTP');
        Swal.fire('Berhasil', res.message, 'success');
        loadAllPengajuanData();
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Gagal', (res && res.message) || 'Gagal menyimpan perubahan.', 'error');
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .updateKoreksiAdminKTP(reqToken, idData, payload);
}

function openDetailKTPModal(idData) {
  var item = allDataList.find(function(x) { return x.idData === idData; });
  if (!item) {
    Swal.fire('Error', 'Data pengajuan KTP tidak ditemukan.', 'error');
    return;
  }

  var modalBody = document.getElementById('detailKTPContent');
  if (!modalBody) return;

  var waktuModified = (item.updatedAt && item.updatedAt !== '-' && item.updatedAt !== 'null')
    ? item.updatedAt
    : ((item.createdAt && item.createdAt !== '-') ? item.createdAt : (item.tglPengajuan || '-'));

  modalBody.innerHTML = `
    <div class="row g-3">
      <div class="col-md-6 border-end">
        <table class="table table-sm table-borderless mb-0">
          <tr><td class="text-muted fw-bold" style="width: 40%;">ID Pengajuan</td><td>: <span class="badge bg-primary font-monospace">${escapeHtml(item.idData)}</span></td></tr>
          <tr><td class="text-muted fw-bold">NIK</td><td>: <span class="font-monospace fw-bold">${escapeHtml(item.nik)}</span></td></tr>
          <tr><td class="text-muted fw-bold">Nama Lengkap</td><td>: <strong>${escapeHtml(item.nama)}</strong></td></tr>
          <tr><td class="text-muted fw-bold">Nomor KK</td><td>: <span class="font-monospace">${escapeHtml(item.noKk)}</span></td></tr>
          <tr><td class="text-muted fw-bold">No. HP / WA</td><td>: <span>${escapeHtml(item.noHp || '-')}</span></td></tr>
          <tr><td class="text-muted fw-bold">Email</td><td>: <span>${escapeHtml(item.email || '-')}</span></td></tr>
        </table>
      </div>
      <div class="col-md-6">
        <table class="table table-sm table-borderless mb-0">
          <tr><td class="text-muted fw-bold" style="width: 45%;">Jenis Pengajuan</td><td>: <span class="badge bg-info text-dark">${escapeHtml(item.jnsPengajuan)}</span></td></tr>
          <tr><td class="text-muted fw-bold">Status Berkas</td><td>: ${renderBadgeStatus(item.status)}</td></tr>
          <tr><td class="text-muted fw-bold">Tanggal Pengajuan</td><td>: ${escapeHtml(item.tglPengajuan || '-')}</td></tr>
          <tr><td class="text-muted fw-bold">Tanggal Pengambilan</td><td>: ${escapeHtml(item.tglPengambilan || '-')}</td></tr>
          <tr><td class="text-muted fw-bold">Tanggal Cetak</td><td>: ${escapeHtml(item.tglCetak || '-')}</td></tr>
          <tr>
            <td class="text-muted fw-bold">Jumlah Blangko</td>
            <td>: ${item.jumlahBlangko
              ? `<span class="badge ${parseInt(item.jumlahBlangko, 10) > 1 ? 'bg-danger' : 'bg-success'}">${escapeHtml(item.jumlahBlangko)} Blangko</span>`
              : '-'}
            </td>
          </tr>
          ${item.catatan ? `
          <tr>
            <td class="text-muted fw-bold align-top">Catatan Blangko</td>
            <td class="align-top">: <span class="text-danger fw-semibold">${escapeHtml(item.catatan)}</span></td>
          </tr>` : ''}
          <tr>
            <td class="text-muted fw-bold align-top">Dibuat Oleh</td>
            <td class="align-top">:
              <span class="badge bg-light text-secondary border">
                <i class="bi bi-person-plus me-1 text-primary"></i>${escapeHtml(item.createdBy || '-')}
              </span>
              <span class="text-muted font-monospace small ms-1" style="font-size: 0.75rem;">
                (${escapeHtml(item.createdAt || item.tglPengajuan || '-')})
              </span>
            </td>
          </tr>
          <tr>
            <td class="text-muted fw-bold align-top">Modified</td>
            <td class="align-top">:
              <span class="badge bg-light text-navy border">
                <i class="bi bi-person-check-fill text-success me-1"></i>${escapeHtml(item.updatedBy || item.createdBy || '-')}
              </span>
              <div class="text-muted font-monospace mt-1" style="font-size: 0.75rem; padding-left: 8px;">
                <i class="bi bi-clock-history me-1 text-primary"></i>${escapeHtml(waktuModified)}
              </div>
            </td>
          </tr>
        </table>
      </div>
      <div class="col-12 mt-3 pt-3 border-top">
        <h6 class="fw-bold text-navy mb-2"><i class="bi bi-geo-alt-fill me-1"></i>Informasi Domisili</h6>
        <div class="p-2 bg-light rounded small border">
          <div><strong>Kelurahan:</strong> ${escapeHtml(item.kelurahan)} | <strong>RT/RW:</strong> ${escapeHtml(item.rt)}/${escapeHtml(item.rw)}</div>
          <div class="mt-1"><strong>Alamat Lengkap:</strong> ${escapeHtml(item.alamat)}</div>
        </div>
      </div>
      ${item.ket ? `
      <div class="col-12 mt-2">
        <label class="fw-bold text-navy small mb-1">Catatan / Keterangan:</label>
        <div class="p-2 bg-warning bg-opacity-10 border border-warning rounded small text-dark">${escapeHtml(item.ket)}</div>
      </div>` : ''}
    </div>
  `;

  var m = document.getElementById('modalDetailKTP');
  if (m) bootstrap.Modal.getOrCreateInstance(m).show();
}

function confirmDeleteData(idData) {
  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  if (role !== 'ADMINISTRATOR') {
    Swal.fire('Akses Ditolak', 'Hanya Administrator yang dapat menghapus data pengajuan KTP.', 'error');
    return;
  }

  Swal.fire({
    title: 'Hapus Data?',
    text: 'Data dengan ID ' + idData + ' akan dihapus permanen!',
    icon: 'warning',
    showCancelButton: true,
    confirmButtonColor: '#dc3545',
    confirmButtonText: 'Ya, Hapus'
  }).then(function(res) {
    if (res.isConfirmed) {
      var reqToken = currentToken;
      showLoadingSwal_('Menghapus Data...');
      google.script.run
        .withSuccessHandler(function(response) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (response && response.success) {
            Swal.fire('Terhapus', response.message, 'success');
            loadAllPengajuanData();
          } else {
            if (handleAuthFailureIfExpired_(response, reqToken)) return;
            Swal.fire('Gagal', (response && response.message) || 'Gagal hapus', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .deletePengajuan(reqToken, idData);
    }
  });
}


// ==========================================================
// 8. MODUL KELOLA PENGGUNA (USER MANAGEMENT)
// ==========================================================
function loadUserList() {
  if (!currentToken) return;

  var tbody = document.getElementById('userTableBody');
  if (tbody) {
    tbody.innerHTML = '<tr><td colspan="4" class="text-center text-muted py-3"><div class="spinner-border spinner-border-sm me-2"></div>Memuat data user...</td></tr>';
  }

  google.script.run
    .withSuccessHandler(function(res) {
      if (!tbody) return;
      tbody.innerHTML = '';

      if (!res || !res.success) {
        if (handleAuthFailureIfExpired_(res)) return;
        tbody.innerHTML = '<tr><td colspan="4" class="text-center text-danger py-3">' + escapeHtml((res && res.message) || 'Gagal memuat daftar user.') + '</td></tr>';
        return;
      }

      if (!res.data || res.data.length === 0) {
        tbody.innerHTML = '<tr><td colspan="4" class="text-center text-muted py-3">Belum ada user yang terdaftar.</td></tr>';
        return;
      }

      res.data.forEach(function(u) {
        var safeId = encodeJsParam(u.idUser);
        var safeNama = encodeJsParam(u.nama);
        var safeUser = encodeJsParam(u.username);
        var safeRole = encodeJsParam(u.jenisUser);
        var badgeClass = (u.jenisUser === 'ADMINISTRATOR') ? 'bg-primary' : 'bg-secondary';

        tbody.innerHTML += `
          <tr>
            <td>${escapeHtml(u.nama)}</td>
            <td class="font-monospace">${escapeHtml(u.username)}</td>
            <td><span class="badge ${badgeClass}">${escapeHtml(u.jenisUser)}</span></td>
            <td class="text-center text-nowrap">
              <button type="button" class="btn btn-outline-primary btn-sm py-0 px-2 me-1" onclick="openEditUserModal(decodeURIComponent('${safeId}'), '${safeNama}', decodeURIComponent('${safeUser}'), decodeURIComponent('${safeRole}'))">
                <i class="bi bi-pencil"></i> Edit
              </button>
              <button type="button" class="btn btn-outline-warning btn-sm py-0 px-2 me-1" onclick="promptResetPassword(decodeURIComponent('${safeId}'), decodeURIComponent('${safeUser}'))">
                <i class="bi bi-key"></i> Password
              </button>
              <button type="button" class="btn btn-outline-secondary btn-sm py-0 px-2 me-1" title="Reset Google Authenticator (2FA)" onclick="confirmReset2FAUser(decodeURIComponent('${safeId}'), decodeURIComponent('${safeUser}'))">
                <i class="bi bi-shield-x"></i> Reset 2FA
              </button>
              <button type="button" class="btn btn-outline-danger btn-sm py-0 px-2" onclick="confirmDeleteUser(decodeURIComponent('${safeId}'))">
                <i class="bi bi-trash"></i>
              </button>
            </td>
          </tr>
        `;
      });
    })
    .withFailureHandler(function(err) {
      if (tbody) {
        tbody.innerHTML = '<tr><td colspan="4" class="text-center text-danger py-3">Terjadi error: ' + escapeHtml(err.toString()) + '</td></tr>';
      }
    })
    .getUserList(currentToken);
}

function handleTambahUser(e) {
  if (e) {
    e.preventDefault();
    e.stopPropagation();
  }

  var namaEl = document.getElementById('uNama');
  var usernameEl = document.getElementById('uUsername');
  var passwordEl = document.getElementById('uPassword');
  var jenisUserEl = document.getElementById('uJenisUser');

  var form = {
    nama: namaEl ? namaEl.value.trim().toUpperCase() : '',
    username: usernameEl ? usernameEl.value.trim().toLowerCase() : '',
    password: passwordEl ? passwordEl.value : '',
    jenisUser: jenisUserEl ? jenisUserEl.value : 'OPERATOR'
  };

  if (!form.nama || !form.username || !form.password) {
    Swal.fire('Validasi Gagal', 'Harap lengkapi semua field input.', 'warning');
    return false;
  }

  if (form.password.length < 8) {
    Swal.fire('Validasi Password', 'Password minimal harus 8 karakter.', 'warning');
    return false;
  }

  Swal.fire({
    title: 'Menyimpan User...',
    allowOutsideClick: false,
    didOpen: function() { Swal.showLoading(); }
  });

  google.script.run
    .withSuccessHandler(function(res) {
      Swal.close();
      if (res && res.success) {
        Swal.fire('Berhasil', res.message, 'success');
        var f = document.getElementById('formTambahUser');
        if (f) f.reset();
        loadUserList();
      } else {
        if (handleAuthFailureIfExpired_(res)) return;
        Swal.fire('Gagal', (res && res.message) || 'Gagal menyimpan user baru.', 'error');
      }
    })
    .withFailureHandler(function(err) {
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .simpanUser(currentToken, form);

  return false;
}

function openEditUserModal(idUser, escapedNama, username, jenisUser) {
  var idEl = document.getElementById('editUserId');
  var uEl = document.getElementById('editUserUsername');
  var nEl = document.getElementById('editUserNama');
  var jEl = document.getElementById('editUserJenis');

  if (idEl) idEl.value = idUser;
  if (uEl) uEl.value = username;
  if (nEl) nEl.value = decodeURIComponent(escapedNama);
  if (jEl) jEl.value = jenisUser;

  var m = document.getElementById('modalEditUser');
  if (!m) return;
  bootstrap.Modal.getOrCreateInstance(m).show();
}

function submitEditUser() {
  var idUser = (document.getElementById('editUserId') || {}).value;
  var nama = ((document.getElementById('editUserNama') || {}).value || '').trim();
  var jenisUser = (document.getElementById('editUserJenis') || {}).value;

  if (!nama) {
    Swal.fire('Validasi', 'Nama tidak boleh kosong.', 'warning');
    return;
  }

  var reqToken = currentToken;
  showLoadingSwal_('Menyimpan Perubahan...');
  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      Swal.close();
      if (res && res.success) {
        safeHideModal('modalEditUser');
        Swal.fire('Berhasil', res.message, 'success');
        loadUserList();
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Gagal', (res && res.message) || 'Gagal mengubah data user.', 'error');
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .updateUserProfile(reqToken, idUser, nama, jenisUser);
}

function promptResetPassword(idUser, username) {
  Swal.fire({
    title: 'Reset Password (' + escapeHtml(username) + ')',
    input: 'password',
    inputLabel: 'Masukkan Password Baru (Min. 8 Karakter)',
    inputPlaceholder: '••••••••',
    showCancelButton: true,
    confirmButtonText: 'Ubah Password',
    cancelButtonText: 'Batal',
    inputValidator: function(val) {
      if (!val || val.length < 8) return 'Password minimal 8 karakter!';
    }
  }).then(function(res) {
    if (res.isConfirmed && res.value) {
      var reqToken = currentToken;
      showLoadingSwal_('Mereset Password...');
      google.script.run
        .withSuccessHandler(function(response) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (response && response.success) {
            Swal.fire('Berhasil', response.message, 'success');
          } else {
            if (handleAuthFailureIfExpired_(response, reqToken)) return;
            Swal.fire('Gagal', (response && response.message) || 'Gagal mereset password.', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .resetPasswordUser(reqToken, idUser, res.value);
    }
  });
}

function confirmDeleteUser(idUser) {
  Swal.fire({
    title: 'Hapus User?',
    text: 'Pengguna ini tidak akan bisa login lagi ke sistem!',
    icon: 'warning',
    showCancelButton: true,
    confirmButtonColor: '#dc3545',
    confirmButtonText: 'Ya, Hapus',
    cancelButtonText: 'Batal'
  }).then(function(res) {
    if (res.isConfirmed) {
      var reqToken = currentToken;
      showLoadingSwal_('Menghapus User...');
      google.script.run
        .withSuccessHandler(function(response) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (response && response.success) {
            Swal.fire('Berhasil', response.message, 'success');
            loadUserList();
          } else {
            if (handleAuthFailureIfExpired_(response, reqToken)) return;
            Swal.fire('Gagal', (response && response.message) || 'Gagal menghapus user.', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .deleteUser(reqToken, idUser);
    }
  });
}


// ==========================================================
// 9. MODUL PENGAJUAN KARTU KELUARGA (KK)
// ==========================================================
function resetFormKK() {
  var f = document.getElementById('formPengajuanKK');
  if (f) f.reset();
  var tgl = document.getElementById('kkTglPengajuan');
  if (tgl) tgl.value = getTodayWIBString();
}

function handleSimpanKK(e) {
  if (e) {
    e.preventDefault();
    e.stopPropagation();
  }

  var tglPengajuanEl = document.getElementById('kkTglPengajuan');
  var noKkEl = document.getElementById('kkNoKk');
  var namaKepalaEl = document.getElementById('kkNamaKepala');
  var noHpEl = document.getElementById('kkNoHp');
  var kelurahanEl = document.getElementById('kkKelurahan');
  var rtEl = document.getElementById('kkRt');
  var rwEl = document.getElementById('kkRw');
  var alamatEl = document.getElementById('kkAlamat');
  var jnsPengajuanEl = document.getElementById('kkJnsPengajuan');
  var statusEl = document.getElementById('kkStatus');

  var form = {
    tglPengajuan: tglPengajuanEl ? tglPengajuanEl.value : '',
    noKk: noKkEl ? noKkEl.value.trim() : '',
    namaKepala: namaKepalaEl ? namaKepalaEl.value.trim() : '',
    noHp: noHpEl ? noHpEl.value.trim() : '',
    kelurahan: kelurahanEl ? kelurahanEl.value : '',
    rt: rtEl ? rtEl.value.trim() : '',
    rw: rwEl ? rwEl.value.trim() : '',
    alamat: alamatEl ? alamatEl.value.trim() : '',
    jnsPengajuan: jnsPengajuanEl ? jnsPengajuanEl.value : '',
    status: statusEl ? statusEl.value : 'PROSES'
  };

  if (!form.tglPengajuan) {
    Swal.fire('Validasi Gagal', 'Tanggal Pengajuan wajib diisi.', 'warning');
    return false;
  }

  if (!/^\d{16}$/.test(form.noKk)) {
    Swal.fire('Validasi Gagal', 'Nomor Kartu Keluarga harus terdiri dari 16 digit angka.', 'warning');
    return false;
  }

  if (!form.namaKepala) {
    Swal.fire('Validasi Gagal', 'Nama Kepala Keluarga wajib diisi.', 'warning');
    return false;
  }

  if (!formatNomorWaIndonesia_(form.noHp)) {
    Swal.fire('Validasi Gagal', 'No. WhatsApp / HP wajib diisi dengan format valid (8–15 digit angka).', 'warning');
    return false;
  }

  var reqToken = currentToken;
  showLoadingSwal_('Menyimpan Data...');

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      Swal.close();
      if (res && res.success) {
        Swal.fire('Berhasil', res.message, 'success');
        resetFormKK();
        loadDataPengajuanKK();
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Gagal Menyimpan', (res && res.message) || 'Terjadi kesalahan sistem.', 'error');
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .simpanPengajuanKK(reqToken, form);

  return false;
}

function loadDataPengajuanKK() {
  if (!currentToken) return;
  var reqToken = currentToken;
  var infoEl = document.getElementById('kkPaginationInfo');
  if (infoEl) infoEl.innerText = 'Memuat data...';

  if (typeof fetchOperatorEditPermissions === 'function') {
    fetchOperatorEditPermissions(function() {
      if (allKKList.length > 0) renderKKTable();
    });
  }

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      if (!res || !res.success) {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        if (infoEl) infoEl.innerText = 'Gagal memuat data';
        return;
      }
      allKKList = res.data || [];
      filteredKKList = allKKList.slice();
      currentKKPage = 1;
      applyKKFilters();
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      if (infoEl) infoEl.innerText = 'Error server: ' + err.toString();
    })
    .getDataPengajuanKK(reqToken);
}

function applyKKFilters() {
  var kw = ((document.getElementById('kkSearchInput') || {}).value || '').toLowerCase().trim();
  var st = normalizeStatusKey_((document.getElementById('kkFilterStatus') || {}).value);
  var kel = (document.getElementById('kkFilterKelurahan') || {}).value || '';
  var sDate = (document.getElementById('kkFilterStart') || {}).value || '';
  var eDate = (document.getElementById('kkFilterEnd') || {}).value || '';

  if (sDate && eDate && sDate > eDate) {
    Swal.fire('Validasi', 'Tanggal awal tidak boleh lebih besar dari tanggal akhir.', 'warning');
    return;
  }

  filteredKKList = (allKKList || []).filter(function(row) {
    if (!row) return false;
    var noKkStr = (row.noKk || '').toString().toLowerCase();
    var namaStr = (row.namaKepala || '').toString().toLowerCase();
    var noHpStr = (row.noHp || '').toString().toLowerCase();
    if (kw && noKkStr.indexOf(kw) === -1 && namaStr.indexOf(kw) === -1 && noHpStr.indexOf(kw) === -1) {
      return false;
    }
    if (st && normalizeStatusKey_(row.status) !== st) return false;
    if (kel && (row.kelurahan || '').toString().toUpperCase().trim() !== kel.toUpperCase().trim()) return false;

    if (sDate || eDate) {
      var rowTime = parseDateStrToTime(row.tglPengajuan) || parseDateStrToTime(row.createdAt);
      if (!rowTime) return false;
      if (sDate) {
        var sp = sDate.split('-');
        var startTime = new Date(sp[0], parseInt(sp[1], 10) - 1, sp[2], 0, 0, 0).getTime();
        if (rowTime < startTime) return false;
      }
      if (eDate) {
        var ep = eDate.split('-');
        var endTime = new Date(ep[0], parseInt(ep[1], 10) - 1, ep[2], 23, 59, 59).getTime();
        if (rowTime > endTime) return false;
      }
    }
    return true;
  });

  currentKKPage = 1;
  renderKKTable();
}

function resetKKFilters() {
  var setEmpty = function(id) {
    var el = document.getElementById(id);
    if (el) el.value = '';
  };
  setEmpty('kkSearchInput');
  setEmpty('kkFilterStatus');
  setEmpty('kkFilterKelurahan');
  setEmpty('kkFilterStart');
  setEmpty('kkFilterEnd');
  applyKKFilters();
}

function renderKKTable() {
  var tbody = document.getElementById('kkTableBody');
  if (!tbody) return;
  tbody.innerHTML = '';

  var total = filteredKKList.length;
  var start = (currentKKPage - 1) * kkPageSize;
  var end = Math.min(start + kkPageSize, total);
  var pageItems = filteredKKList.slice(start, end);

  if (pageItems.length === 0) {
    tbody.innerHTML = '<tr><td colspan="11" class="text-center text-muted py-3">Tidak ada data.</td></tr>';
  } else {
    var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
    var isSuper = (role === 'ADMINISTRATOR');

    tbody.innerHTML = pageItems.map(function(r) {
      var stUpper = normalizeStatusKey_(r.status);
      var isSelesai = (stUpper === 'SELESAI');
      var isSudahDiambil = (stUpper === 'SUDAH DIAMBIL');
      var isLocked = (!isSuper && isSudahDiambil);
      var canEditKk = isSuper || (canUserEdit('kk') && !isSudahDiambil);
      var hasWaNo = !!formatNomorWaIndonesia_(r.noHp);
      var safeId = encodeJsParam(r.idData);
      var safeSt = encodeJsParam(stUpper || r.status);

      var waBtnHtml = isSelesai
        ? `
            <button type="button" class="btn btn-outline-success" title="${hasWaNo ? 'Kirim Pesan WA (KK Selesai)' : 'No. WA belum diisi — klik untuk input manual'}" onclick="kirimWaKKSelesai(decodeURIComponent('${safeId}'))">
              <i class="bi bi-whatsapp"></i>
            </button>
        `
        : '';

      var editBtnHtml = canEditKk
        ? `
            <button type="button" class="btn btn-outline-primary" title="${isSuper ? 'Koreksi Admin' : 'Edit Data KK'}" onclick="openEditAllKKModal(decodeURIComponent('${safeId}'))">
              <i class="bi bi-gear"></i>
            </button>
        `
        : '';

      var deleteBtnHtml = isSuper
        ? `
            <button type="button" class="btn btn-outline-danger" title="Hapus Data KK" onclick="confirmDeleteKK(decodeURIComponent('${safeId}'))">
              <i class="bi bi-trash"></i>
            </button>
        `
        : '';

      return `
        <tr>
          <td class="font-monospace fw-semibold text-nowrap">${escapeHtml(r.idData)}</td>
          <td class="text-nowrap">${escapeHtml(r.tglPengajuan || '-')}</td>
          <td class="font-monospace text-nowrap">${escapeHtml(r.noKk)}</td>
          <td class="fw-semibold">${escapeHtml(r.namaKepala)}</td>
          <td class="font-monospace text-nowrap">${escapeHtml(r.noHp || '-')}</td>
          <td class="text-nowrap">${escapeHtml(r.kelurahan)}</td>
          <td class="text-nowrap">${escapeHtml(r.rt)}/${escapeHtml(r.rw)}</td>
          <td>${escapeHtml(r.jnsPengajuan)}</td>
          <td class="text-nowrap">${renderBadgeStatus(r.status)}</td>
          <td class="text-nowrap">${escapeHtml(r.operator || '-')}</td>
          <td class="text-center text-nowrap">
            <div class="btn-group btn-group-sm" role="group">
              <button type="button" class="btn btn-outline-info" title="Lihat Detail" onclick="openDetailKKModal(decodeURIComponent('${safeId}'))">
                <i class="bi bi-eye"></i>
              </button>
              <button type="button" class="btn btn-outline-warning" title="${isLocked ? 'Terkunci: Data sudah DIAMBIL' : 'Ubah Status'}" onclick="ubahStatusKKModal(decodeURIComponent('${safeId}'), decodeURIComponent('${safeSt}'))" ${isLocked ? 'disabled style="opacity: 0.45; cursor: not-allowed;"' : ''}>
                <i class="bi ${isLocked ? 'bi-lock-fill' : 'bi-pencil-square'}"></i>
              </button>
              ${waBtnHtml}
              ${editBtnHtml}
              ${deleteBtnHtml}
            </div>
          </td>
        </tr>
      `;
    }).join('');
  }

  var infoEl = document.getElementById('kkPaginationInfo');
  if (infoEl) {
    if (total === 0) infoEl.innerText = 'Menampilkan 0 data';
    else infoEl.innerText = `Menampilkan ${start + 1} - ${end} dari ${total} data`;
  }

  renderKKPaginationControls(Math.ceil(total / kkPageSize));
}

function renderKKPaginationControls(totalPages) {
  var nav = document.getElementById('kkPaginationNav');
  if (!nav) return;
  if (totalPages === 0) totalPages = 1;

  var prevDisabled = (currentKKPage <= 1) ? 'disabled' : '';
  var nextDisabled = (currentKKPage >= totalPages) ? 'disabled' : '';

  nav.innerHTML = `
    <button type="button" class="btn btn-outline-secondary btn-sm" ${prevDisabled} onclick="changeKKPage(${currentKKPage - 1})">
      Sebelumnya
    </button>
    <button type="button" class="btn btn-outline-secondary btn-sm" ${nextDisabled} onclick="changeKKPage(${currentKKPage + 1})">
      Berikutnya
    </button>
  `;
}

function changeKKPage(p) {
  var totalPages = Math.ceil((filteredKKList || []).length / kkPageSize) || 1;
  if (p < 1 || p > totalPages) return;
  currentKKPage = p;
  renderKKTable();
}
function changeKKPageSize(size) { kkPageSize = parseInt(size, 10) || 10; currentKKPage = 1; renderKKTable(); }

function formatNomorWaIndonesia_(rawNoHp) {
  var rawDigits = String(rawNoHp || '').replace(/\D/g, '').trim();
  if (!rawDigits || rawDigits.length < 8 || rawDigits.length > 15) return '';
  var digits = rawDigits;
  if (digits.indexOf('0') === 0) {
    digits = '62' + digits.substring(1);
  } else if (digits.indexOf('8') === 0) {
    digits = '62' + digits;
  }
  if (digits.length < 9 || digits.length > 17) return '';
  return digits;
}

function maskNoKkWa_(noKk) {
  var clean = String(noKk || '').replace(/\D/g, '').trim();
  if (clean.length >= 12) {
    return clean.substring(0, 4) + '********' + clean.substring(clean.length - 4);
  }
  return clean || '-';
}

function buildPesanWaKKSelesai_(item) {
  var nama = (item.namaKepala || 'Bapak/Ibu').toString().trim();
  var idData = (item.idData || '-').toString().trim();
  var noKkMasked = maskNoKkWa_(item.noKk);
  var jenis = (item.jnsPengajuan || 'Pengajuan Kartu Keluarga').toString().trim();

  return [
    'Yth. Bapak/Ibu ' + nama + ',',
    '',
    'Kami dari *Loket Pelayanan Umum Kecamatan Lubuk Baja, Kota Batam* menginformasikan bahwa pengajuan Kartu Keluarga (KK) Anda telah *SELESAI* dan siap diambil.',
    '',
    '*Rincian Berkas:*',
    '- ID Pengajuan : ' + idData,
    '- No. KK : ' + noKkMasked,
    '- Kepala Keluarga : ' + nama,
    '- Jenis Pengajuan : ' + jenis,
    '- Status : SELESAI',
    '',
    '*Jadwal Pengambilan:*',
    'Senin - Jumat, pukul 08.00 - 15.30 WIB',
    'Loket Pelayanan Umum Kantor Camat Lubuk Baja',
    '(Jl. Bunga Raya No. 03, Baloi Indah, Lubuk Baja, Kota Batam)',
    '',
    'Mohon membawa identitas diri (KTP-el / KK lama) saat pengambilan. Seluruh layanan *GRATIS* tanpa pungutan biaya.',
    '',
    'Terima kasih.'
  ].join('\n');
}

function kirimWaKKSelesai(idData, fallbackItem) {
  var cachedItem = (allKKList || []).find(function(x) { return x.idData === idData; });
  var item = fallbackItem
    ? Object.assign({}, cachedItem || {}, fallbackItem)
    : cachedItem;
  if (!item) {
    Swal.fire('Error', 'Data pengajuan KK tidak ditemukan.', 'error');
    return;
  }

  var stUpper = normalizeStatusKey_(item.status);
  if (stUpper !== 'SELESAI') {
    Swal.fire('Informasi', 'Tombol kirim WA hanya tersedia untuk pengajuan KK yang berstatus SELESAI.', 'info');
    return;
  }

  var openWaWithNumber = function(waNumber) {
    var pesan = buildPesanWaKKSelesai_(item);
    var url = 'https://wa.me/' + waNumber + '?text=' + encodeURIComponent(pesan);
    window.open(url, '_blank', 'noopener,noreferrer');
  };

  var waNumber = formatNomorWaIndonesia_(item.noHp);
  if (waNumber) {
    openWaWithNumber(waNumber);
    return;
  }

  Swal.fire({
    title: 'Masukkan Nomor WhatsApp',
    html: '<div class="small text-muted mb-2">Data KK atas nama <strong>' + escapeHtml(item.namaKepala || '-') + '</strong> belum memiliki nomor WA/HP. Masukkan nomor tujuan di bawah ini:</div>',
    input: 'tel',
    inputPlaceholder: 'Contoh: 081234567890',
    showCancelButton: true,
    confirmButtonText: '<i class="bi bi-whatsapp me-1"></i> Kirim WA',
    confirmButtonColor: '#198754',
    cancelButtonText: 'Batal',
    inputValidator: function(val) {
      if (!formatNomorWaIndonesia_(val)) {
        return 'Masukkan nomor WA/HP yang valid (8–15 digit angka).';
      }
    }
  }).then(function(res) {
    if (res.isConfirmed && res.value) {
      var manualNum = formatNomorWaIndonesia_(res.value);
      if (manualNum) openWaWithNumber(manualNum);
    }
  });
}

function ubahStatusKKModal(idData, currentStatus) {
  var normCurrent = normalizeStatusKey_(currentStatus) || 'PROSES';
  Swal.fire({
    title: 'Ubah Status Pengajuan KK',
    input: 'select',
    inputOptions: {
      'PROSES': 'PROSES',
      'SELESAI': 'SELESAI',
      'SUDAH DIAMBIL': 'SUDAH DIAMBIL'
    },
    inputValue: normCurrent,
    showCancelButton: true,
    confirmButtonText: 'Simpan',
    cancelButtonText: 'Batal'
  }).then(function(result) {
    if (result.isConfirmed && result.value) {
      var targetStatus = result.value;
      var existingItem = (allKKList || []).find(function(x) { return x.idData === idData; });
      var reqToken = currentToken;
      showLoadingSwal_('Menyimpan Status KK...');
      google.script.run
        .withSuccessHandler(function(res) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (res && res.success) {
            if (existingItem) existingItem.status = targetStatus;
            loadDataPengajuanKK();
            if (targetStatus === 'SELESAI') {
              var waItem = Object.assign({}, existingItem || { idData: idData }, { status: 'SELESAI' });
              Swal.fire({
                icon: 'success',
                title: 'Berhasil',
                text: res.message + ' Kirim notifikasi WhatsApp ke pemohon sekarang?',
                showCancelButton: true,
                confirmButtonText: '<i class="bi bi-whatsapp me-1"></i> Kirim Pesan WA',
                confirmButtonColor: '#198754',
                cancelButtonText: 'Nanti Saja'
              }).then(function(act) {
                if (act.isConfirmed) {
                  kirimWaKKSelesai(idData, waItem);
                }
              });
            } else {
              Swal.fire('Berhasil', res.message, 'success');
            }
          } else {
            if (handleAuthFailureIfExpired_(res, reqToken)) return;
            Swal.fire('Gagal', (res && res.message) || 'Gagal mengubah status', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .updateStatusKK(reqToken, idData, targetStatus);
    }
  });
}

function openDetailKKModal(idData) {
  var item = allKKList.find(function(x) { return x.idData === idData; });
  if (!item) {
    Swal.fire('Error', 'Data pengajuan KK tidak ditemukan.', 'error');
    return;
  }

  var modalBody = document.getElementById('detailKKContent');
  if (!modalBody) return;

  var isSelesai = normalizeStatusKey_(item.status) === 'SELESAI';
  var safeId = encodeJsParam(item.idData);
  var waActionHtml = isSelesai
    ? `
      <div class="col-12 mt-3 pt-3 border-top d-flex justify-content-between align-items-center flex-wrap gap-2">
        <div class="small text-muted"><i class="bi bi-check-circle-fill text-success me-1"></i>Berkas berstatus <strong>SELESAI</strong> dan siap diberitahukan ke pemohon.</div>
        <button type="button" class="btn btn-success btn-sm fw-semibold" onclick="kirimWaKKSelesai(decodeURIComponent('${safeId}'))">
          <i class="bi bi-whatsapp me-1"></i> Kirim Info WA (KK Siap Diambil)
        </button>
      </div>
    `
    : '';

  modalBody.innerHTML = `
    <div class="row g-3">
      <div class="col-md-6 border-end">
        <table class="table table-sm table-borderless mb-0">
          <tr><td class="text-muted fw-bold" style="width: 45%;">ID Pengajuan</td><td>: <span class="badge bg-primary font-monospace">${escapeHtml(item.idData)}</span></td></tr>
          <tr><td class="text-muted fw-bold">No. Kartu Keluarga</td><td>: <span class="font-monospace fw-bold">${escapeHtml(item.noKk)}</span></td></tr>
          <tr><td class="text-muted fw-bold">Kepala Keluarga</td><td>: <strong>${escapeHtml(item.namaKepala)}</strong></td></tr>
          <tr><td class="text-muted fw-bold">No. HP / WA</td><td>: <span class="font-monospace">${escapeHtml(item.noHp || '-')}</span></td></tr>
          <tr><td class="text-muted fw-bold">Kelurahan</td><td>: <span>${escapeHtml(item.kelurahan)}</span></td></tr>
          <tr><td class="text-muted fw-bold">RT / RW</td><td>: <span>${escapeHtml(item.rt)} / ${escapeHtml(item.rw)}</span></td></tr>
        </table>
      </div>
      <div class="col-md-6">
        <table class="table table-sm table-borderless mb-0">
          <tr><td class="text-muted fw-bold" style="width: 45%;">Jenis Pengajuan</td><td>: <span class="badge bg-info text-dark">${escapeHtml(item.jnsPengajuan)}</span></td></tr>
          <tr><td class="text-muted fw-bold">Status</td><td>: ${renderBadgeStatus(item.status)}</td></tr>
          <tr><td class="text-muted fw-bold">Tgl Pengajuan</td><td>: <span>${escapeHtml(item.tglPengajuan || '-')}</span></td></tr>
          <tr><td class="text-muted fw-bold">Operator</td><td>: <span>${escapeHtml(item.operator || '-')}</span></td></tr>
        </table>
      </div>
      <div class="col-12 mt-3 pt-3 border-top">
        <h6 class="fw-bold text-navy mb-2"><i class="bi bi-geo-alt-fill me-1"></i>Alamat Lengkap</h6>
        <div class="p-2 bg-light rounded small border">
          <div>${escapeHtml(item.alamat || '-')}</div>
        </div>
      </div>
      ${waActionHtml}
    </div>
  `;

  var m = document.getElementById('modalDetailKK');
  if (m) bootstrap.Modal.getOrCreateInstance(m).show();
}

function openEditAllKKModal(idData) {
  if (!canUserEdit('kk')) {
    Swal.fire('Akses Ditolak', 'Akses edit data KK sedang dinonaktifkan oleh Administrator.', 'error');
    return;
  }

  var item = allKKList.find(function(x) { return x.idData === idData; });
  if (!item) return;

  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  var st = normalizeStatusKey_(item.status) || 'PROSES';
  if (role !== 'ADMINISTRATOR' && st === 'SUDAH DIAMBIL') {
    Swal.fire('Terkunci', 'Data KK berstatus SUDAH DIAMBIL terkunci untuk Operator.', 'warning');
    return;
  }

  document.getElementById('editKKIdData').value = item.idData || '';
  document.getElementById('editKKNoKk').value = cleanSheetStr_(item.noKk);
  document.getElementById('editKKNamaKepala').value = item.namaKepala || '';
  var editNoHpEl = document.getElementById('editKKNoHp');
  if (editNoHpEl) editNoHpEl.value = cleanSheetStr_(item.noHp);
  document.getElementById('editKKKelurahan').value = item.kelurahan || '';
  document.getElementById('editKKRt').value = cleanSheetStr_(item.rt);
  document.getElementById('editKKRw').value = cleanSheetStr_(item.rw);
  document.getElementById('editKKAlamat').value = item.alamat || '';
  document.getElementById('editKKJnsPengajuan').value = item.jnsPengajuan || '';
  var kkStEl = document.getElementById('editKKStatus');
  if (kkStEl) {
    kkStEl.value = st;
    if (!kkStEl.value) kkStEl.value = 'PROSES';
  }

  var tglEl = document.getElementById('editKkTglPengajuan');
  if (tglEl) tglEl.value = formatToInputDate(item.tglPengajuan) || formatToInputDate(item.createdAt);

  var m = document.getElementById('modalEditAllKK');
  if (m) bootstrap.Modal.getOrCreateInstance(m).show();
}

function submitEditAllKK() {
  if (!canUserEdit('kk')) {
    Swal.fire('Akses Ditolak', 'Akses edit data KK sedang dinonaktifkan oleh Administrator.', 'error');
    return;
  }

  var form = {
    idData: document.getElementById('editKKIdData').value,
    tglPengajuan: (document.getElementById('editKkTglPengajuan') || {}).value || '',
    noKk: ((document.getElementById('editKKNoKk') || {}).value || '').trim(),
    namaKepala: ((document.getElementById('editKKNamaKepala') || {}).value || '').trim(),
    noHp: ((document.getElementById('editKKNoHp') || {}).value || '').trim(),
    kelurahan: (document.getElementById('editKKKelurahan') || {}).value,
    rt: ((document.getElementById('editKKRt') || {}).value || '').trim(),
    rw: ((document.getElementById('editKKRw') || {}).value || '').trim(),
    alamat: ((document.getElementById('editKKAlamat') || {}).value || '').trim(),
    jnsPengajuan: (document.getElementById('editKKJnsPengajuan') || {}).value,
    status: normalizeStatusKey_((document.getElementById('editKKStatus') || {}).value) || 'PROSES'
  };

  if (!form.tglPengajuan) {
    Swal.fire('Validasi', 'Tanggal Pengajuan wajib diisi.', 'warning');
    return;
  }

  if (!/^\d{16}$/.test(form.noKk)) {
    Swal.fire('Validasi', 'Nomor Kartu Keluarga (KK) harus terdiri dari 16 digit angka.', 'warning');
    return;
  }

  Swal.fire({
    title: 'Konfirmasi Perubahan',
    text: 'Simpan perubahan data pengajuan KK ini?',
    icon: 'question',
    showCancelButton: true,
    confirmButtonText: 'Ya, Simpan',
    cancelButtonText: 'Batal'
  }).then(function(result) {
    if (result.isConfirmed) {
      var reqToken = currentToken;
      showLoadingSwal_('Menyimpan Perubahan KK...');
      google.script.run
        .withSuccessHandler(function(res) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (res && res.success) {
            safeHideModal('modalEditAllKK');
            Swal.fire('Berhasil', res.message, 'success');
            loadDataPengajuanKK();
          } else {
            if (handleAuthFailureIfExpired_(res, reqToken)) return;
            Swal.fire('Gagal', (res && res.message) || 'Gagal mengubah data KK.', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .updateSeluruhDataKK(reqToken, form);
    }
  });
}

function confirmDeleteKK(idData) {
  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  if (role !== 'ADMINISTRATOR') {
    Swal.fire('Akses Ditolak', 'Hanya Administrator yang berhak menghapus data.', 'error');
    return;
  }

  Swal.fire({
    title: 'Hapus Data KK?',
    text: 'Data dengan ID ' + idData + ' akan dihapus permanen!',
    icon: 'warning',
    showCancelButton: true,
    confirmButtonColor: '#dc3545',
    confirmButtonText: 'Ya, Hapus Data',
    cancelButtonText: 'Batal'
  }).then(function(res) {
    if (res.isConfirmed) {
      var reqToken = currentToken;
      showLoadingSwal_('Menghapus Data KK...');
      google.script.run
        .withSuccessHandler(function(response) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (response && response.success) {
            Swal.fire('Terhapus', response.message, 'success');
            loadDataPengajuanKK();
          } else {
            if (handleAuthFailureIfExpired_(response, reqToken)) return;
            Swal.fire('Gagal Menghapus', (response && response.message) || 'Terjadi kesalahan sistem.', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .deletePengajuanKK(reqToken, idData);
    }
  });
}


// ==========================================================
// 10. MODUL PENGAJUAN AKTE KEMATIAN
// ==========================================================
function resetFormKematian() {
  var f = document.getElementById('formAkteKematian');
  if (f) f.reset();
  var tgl = document.getElementById('kmTglPengajuan');
  if (tgl) tgl.value = getTodayWIBString();
}

function handleSimpanKematian() {
  var noKkKm = (document.getElementById('kmNoKk').value || '').trim();
  var nikMeninggal = (document.getElementById('kmNikMeninggal').value || '').trim();
  var nikPelapor = (document.getElementById('kmNikPelapor').value || '').trim();
  var nikSaksi1 = (document.getElementById('kmNikSaksi1').value || '').trim();
  var nikSaksi2 = (document.getElementById('kmNikSaksi2').value || '').trim();

  if (!/^\d{16}$/.test(noKkKm)) {
    Swal.fire('Validasi', 'Nomor Kartu Keluarga (KK) harus terdiri dari 16 digit angka.', 'warning');
    return;
  }
  if (!/^\d{16}$/.test(nikMeninggal)) {
    Swal.fire('Validasi', 'NIK Meninggal harus terdiri dari 16 digit angka.', 'warning');
    return;
  }
  if (!/^\d{16}$/.test(nikPelapor)) {
    Swal.fire('Validasi', 'NIK Pelapor harus terdiri dari 16 digit angka.', 'warning');
    return;
  }
  if (!/^\d{16}$/.test(nikSaksi1)) {
    Swal.fire('Validasi', 'NIK Saksi 1 harus terdiri dari 16 digit angka.', 'warning');
    return;
  }
  if (!/^\d{16}$/.test(nikSaksi2)) {
    Swal.fire('Validasi', 'NIK Saksi 2 harus terdiri dari 16 digit angka.', 'warning');
    return;
  }

  var payload = {
    tglPengajuan: document.getElementById('kmTglPengajuan').value,
    namaKepala: document.getElementById('kmNamaKepala').value.trim().toUpperCase(),
    noKk: document.getElementById('kmNoKk').value.trim(),
    kelurahan: document.getElementById('kmKelurahan').value,
    kewarganegaraan: document.getElementById('kmKewarganegaraan').value,
    namaMeninggal: document.getElementById('kmNamaMeninggal').value.trim().toUpperCase(),
    anakKe: document.getElementById('kmAnakKe').value,
    nikMeninggal: nikMeninggal,
    tglKematian: document.getElementById('kmTglKematian').value,
    pklKematian: document.getElementById('kmPklKematian').value,
    tempatKematian: document.getElementById('kmTempatKematian').value.trim().toUpperCase(),
    sebabKematian: document.getElementById('kmSebabKematian').value,
    menerangkan: document.getElementById('kmMenerangkan').value,
    namaPelapor: document.getElementById('kmNamaPelapor').value.trim().toUpperCase(),
    nikPelapor: document.getElementById('kmNikPelapor').value.trim(),
    noHpPelapor: document.getElementById('kmNoHpPelapor').value.trim(),
    alamatPelapor: document.getElementById('kmAlamatPelapor').value.trim(),
    rt: document.getElementById('kmRtPelapor').value.trim(),
    rw: document.getElementById('kmRwPelapor').value.trim(),
    kelurahanPelapor: document.getElementById('kmKelurahanPelapor').value.trim().toUpperCase(),
    kecamatanPelapor: document.getElementById('kmKecamatanPelapor').value.trim().toUpperCase(),
    email: (document.getElementById('kmEmail').value || '').trim(),
    hubungan: document.getElementById('kmHubungan').value,
    nikSaksi1: document.getElementById('kmNikSaksi1').value.trim(),
    namaSaksi1: document.getElementById('kmNamaSaksi1').value.trim().toUpperCase(),
    nikSaksi2: document.getElementById('kmNikSaksi2').value.trim(),
    namaSaksi2: document.getElementById('kmNamaSaksi2').value.trim().toUpperCase(),
    status: document.getElementById('kmStatus').value,
    cetakKtp: document.getElementById('kmCetakKtp').value,
    cetakKk: document.getElementById('kmCetakKk').value,
    ket: (document.getElementById('kmKet').value || '').trim().toUpperCase()
  };

  var reqToken = currentToken;
  showLoadingSwal_('Menyimpan Data...');

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      Swal.close();
      if (res && res.success) {
        var idMatch = (res.message || '').match(/KM-\d{8}-\d{4}/);
        var savedId = idMatch ? idMatch[0] : '';
        var savedItem = {
          idData: savedId || '-',
          status: payload.status || 'MENUNGGU',
          tglPengajuan: formatDisplayDate(payload.tglPengajuan || getTodayWIBString()),
          namaKepala: payload.namaKepala || '',
          noKk: payload.noKk || '',
          namaMeninggal: payload.namaMeninggal || '',
          nikMeninggal: payload.nikMeninggal || '',
          tglKematian: formatDisplayDate(payload.tglKematian),
          tempatKematian: payload.tempatKematian || '',
          namaPelapor: payload.namaPelapor || '',
          nikPelapor: payload.nikPelapor || '',
          noHpPelapor: payload.noHpPelapor || '',
          hubungan: payload.hubungan || '',
          cetakKtp: payload.cetakKtp || 'TIDAK',
          cetakKk: payload.cetakKk || 'TIDAK',
          ket: payload.ket || '',
          createdBy: (currentUser && currentUser.nama) ? currentUser.nama : '-'
        };

        resetFormKematian();
        loadDataKematian();

        if (canPrintResiItem_(savedItem)) {
          Swal.fire({
            icon: 'success',
            title: 'Berhasil Disimpan',
            text: res.message,
            showCancelButton: true,
            confirmButtonText: '<i class="bi bi-printer me-1"></i> Cetak Resi',
            cancelButtonText: 'Tutup',
            confirmButtonColor: '#0d6efd'
          }).then(function(act) {
            if (act.isConfirmed) {
              printResiKematian(savedId, savedItem);
            }
          });
        } else {
          Swal.fire('Berhasil Disimpan', res.message, 'success');
        }
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Gagal', (res && res.message) || 'Gagal menyimpan.', 'error');
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .simpanPengajuanKematian(reqToken, payload);
}

function loadDataKematian() {
  if (!currentToken) return;
  var reqToken = currentToken;
  var infoEl = document.getElementById('kmPaginationInfo');
  if (infoEl) infoEl.innerText = 'Memuat data...';

  if (typeof fetchOperatorEditPermissions === 'function') {
    fetchOperatorEditPermissions(function() {
      if (allKematianList.length > 0) renderKematianTable();
    });
  }

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      if (!res || !res.success) {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        if (infoEl) infoEl.innerText = 'Gagal memuat data';
        return;
      }
      allKematianList = res.data || [];

      allKematianList.sort(function(a, b) {
        var timeA = parseDateStrToTime(a.createdAt) || parseDateStrToTime(a.tglPengajuan);
        var timeB = parseDateStrToTime(b.createdAt) || parseDateStrToTime(b.tglPengajuan);
        if (timeB !== timeA) return timeB - timeA;
        return (b.idData || '').toString().localeCompare((a.idData || '').toString(), undefined, { numeric: true });
      });

      filteredKematianList = allKematianList.slice();
      currentKmPage = 1;
      applyKematianFilters();
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      if (infoEl) infoEl.innerText = 'Error server: ' + err.toString();
    })
    .getDataPengajuanKematian(reqToken);
}

function applyKematianFilters() {
  var kw = ((document.getElementById('kmSearchInput') || {}).value || '').toLowerCase().trim();
  var st = normalizeStatusKey_((document.getElementById('kmFilterStatus') || {}).value);
  var kel = (document.getElementById('kmFilterKelurahan') || {}).value || '';
  var sDate = (document.getElementById('kmFilterStart') || {}).value || '';
  var eDate = (document.getElementById('kmFilterEnd') || {}).value || '';

  if (sDate && eDate && sDate > eDate) {
    Swal.fire('Validasi', 'Tanggal awal tidak boleh lebih besar dari tanggal akhir.', 'warning');
    return;
  }

  filteredKematianList = (allKematianList || []).filter(function(r) {
    if (!r) return false;
    var nikStr = (r.nikMeninggal || '').toString().toLowerCase();
    var namaStr = (r.namaMeninggal || '').toString().toLowerCase();
    if (kw && nikStr.indexOf(kw) === -1 && namaStr.indexOf(kw) === -1) {
      return false;
    }
    if (st && normalizeStatusKey_(r.status) !== st) return false;
    if (kel && (r.kelurahan || '').toString().toUpperCase().trim() !== kel.toUpperCase().trim()) return false;

    if (sDate || eDate) {
      var rowTime = parseDateStrToTime(r.tglPengajuan) || parseDateStrToTime(r.createdAt);
      if (!rowTime) return false;
      if (sDate) {
        var sp = sDate.split('-');
        var startTime = new Date(sp[0], parseInt(sp[1], 10) - 1, sp[2], 0, 0, 0).getTime();
        if (rowTime < startTime) return false;
      }
      if (eDate) {
        var ep = eDate.split('-');
        var endTime = new Date(ep[0], parseInt(ep[1], 10) - 1, ep[2], 23, 59, 59).getTime();
        if (rowTime > endTime) return false;
      }
    }
    return true;
  });

  currentKmPage = 1;
  renderKematianTable();
}

function resetKematianFilters() {
  if (document.getElementById('kmSearchInput')) document.getElementById('kmSearchInput').value = '';
  if (document.getElementById('kmFilterStatus')) document.getElementById('kmFilterStatus').value = '';
  if (document.getElementById('kmFilterKelurahan')) document.getElementById('kmFilterKelurahan').value = '';
  if (document.getElementById('kmFilterStart')) document.getElementById('kmFilterStart').value = '';
  if (document.getElementById('kmFilterEnd')) document.getElementById('kmFilterEnd').value = '';
  applyKematianFilters();
}

function renderKematianTable() {
  var tbody = document.getElementById('kmTableBody') ||
              document.getElementById('tableKematianBody') ||
              document.getElementById('kematianTableBody') ||
              document.querySelector('#adminSectionAkteKematian tbody');
  var infoEl = document.getElementById('kmPaginationInfo');

  if (!tbody) return;
  tbody.innerHTML = '';

  var total = filteredKematianList.length;
  if (total === 0) {
    tbody.innerHTML = '<tr><td colspan="10" class="text-center text-muted py-4">Tidak ada data pengajuan akte kematian.</td></tr>';
    if (infoEl) infoEl.innerText = 'Menampilkan 0 data';
    renderKematianPaginationNav(0);
    return;
  }

  var start = (currentKmPage - 1) * kmPageSize;
  var end = Math.min(start + kmPageSize, total);
  var pageItems = filteredKematianList.slice(start, end);

  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  var isSuper = (role === 'ADMINISTRATOR');

  tbody.innerHTML = pageItems.map(function(item) {
    var st = normalizeStatusKey_(item.status);
    var isSudahDiambil = (st === 'SUDAH DIAMBIL');
    var lockEdit1 = !isSuper && (st === 'SELESAI' || isSudahDiambil);
    var lockEdit2 = !isSuper && (st !== 'SELESAI');
    var canEditKm = isSuper || (canUserEdit('kematian') && !isSudahDiambil);
    var titleEdit2 = !isSuper
      ? (isSudahDiambil ? 'Terkunci: Berkas sudah DIAMBIL' : (st !== 'SELESAI' ? 'Terkunci: Status harus SELESAI terlebih dahulu' : 'Update Penyelesaian'))
      : 'Update Penyelesaian';
    var safeId = encodeJsParam(item.idData);

    return `
      <tr>
        <td class="font-monospace fw-bold text-nowrap">${escapeHtml(item.idData)}</td>
        <td class="fw-bold">${escapeHtml(item.namaMeninggal)}</td>
        <td class="font-monospace">${escapeHtml(item.nikMeninggal)}</td>
        <td class="text-nowrap">${escapeHtml(item.tglKematian || '-')}</td>
        <td>${escapeHtml(item.tempatKematian || item.kelurahan || '-')}</td>
        <td class="text-nowrap">${renderBadgeStatus(item.status)}</td>
        <td class="text-nowrap">${escapeHtml(item.tglPengajuan || '-')}</td>
        <td class="text-nowrap">${escapeHtml(item.tglPengambilan || '-')}</td>
        <td class="text-nowrap">
          <span class="badge bg-light text-navy border" title="Dibuat: ${escapeHtml(item.createdBy || '-')} | Diubah: ${escapeHtml(item.updatedBy || '-')}">
            <i class="bi bi-person me-1 text-primary"></i>${escapeHtml(item.createdBy || '-')}
          </span>
        </td>
        <td class="text-center text-nowrap">
          <div class="btn-group btn-group-sm" role="group">
            <button class="btn btn-outline-info" title="Lihat Detail" onclick="openDetailKematianModal(decodeURIComponent('${safeId}'))">
              <i class="bi bi-eye"></i>
            </button>
            <button class="btn btn-outline-warning" title="${lockEdit1 ? 'Terkunci: Status sudah SELESAI/DIAMBIL' : 'Ubah Status Awal'}"
              onclick="openEdit1KematianModal(decodeURIComponent('${safeId}'))" ${lockEdit1 ? 'disabled style="opacity: 0.45; cursor: not-allowed;"' : ''}>
              <i class="bi bi-pencil-square"></i>
            </button>
            <button class="btn btn-outline-success" title="${titleEdit2}"
              onclick="openEdit2KematianModal(decodeURIComponent('${safeId}'))" ${lockEdit2 ? 'disabled style="opacity: 0.45; cursor: not-allowed;"' : ''}>
              <i class="bi bi-check2-circle"></i>
            </button>
            ${canPrintResiItem_(item)
              ? `<button class="btn btn-outline-secondary" title="Cetak Resi Akte Kematian" onclick="printResiKematian(decodeURIComponent('${safeId}'))"><i class="bi bi-printer"></i></button>`
              : `<button class="btn btn-outline-secondary" disabled title="Operator hanya bisa cetak status Menunggu / Proses" style="opacity:0.4; cursor:not-allowed;"><i class="bi bi-printer"></i></button>`
            }
            ${canEditKm ? `
            <button class="btn btn-outline-primary" title="${isSuper ? 'Koreksi Admin' : 'Edit Data Akte Kematian'}" onclick="openEditAllKematianModal(decodeURIComponent('${safeId}'))">
              <i class="bi bi-gear"></i>
            </button>
            ` : ''}
            ${isSuper ? `
            <button class="btn btn-outline-danger" title="Hapus Data" onclick="confirmDeleteKematian(decodeURIComponent('${safeId}'))">
              <i class="bi bi-trash"></i>
            </button>
            ` : ''}
          </div>
        </td>
      </tr>
    `;
  }).join('');

  if (infoEl) {
    infoEl.innerText = `Menampilkan ${start + 1} - ${end} dari ${total} data`;
  }

  renderKematianPaginationNav(Math.ceil(total / kmPageSize));
}

function renderKematianPaginationNav(totalPages) {
  var nav = document.getElementById('kmPaginationNav');
  if (!nav) return;
  if (totalPages === 0) totalPages = 1;

  var prevDisabled = (currentKmPage <= 1) ? 'disabled' : '';
  var nextDisabled = (currentKmPage >= totalPages) ? 'disabled' : '';

  nav.innerHTML = `
    <button type="button" class="btn btn-outline-secondary btn-sm" ${prevDisabled} onclick="changeKmPage(${currentKmPage - 1})">
      Sebelumnya
    </button>
    <button type="button" class="btn btn-outline-secondary btn-sm" ${nextDisabled} onclick="changeKmPage(${currentKmPage + 1})">
      Berikutnya
    </button>
  `;
}

function changeKmPage(p) {
  var totalPages = Math.ceil((filteredKematianList || []).length / kmPageSize) || 1;
  if (p < 1 || p > totalPages) return;
  currentKmPage = p;
  renderKematianTable();
}
function changeKematianPageSize(size) { kmPageSize = parseInt(size, 10) || 10; currentKmPage = 1; renderKematianTable(); }

function openDetailKematianModal(idData) {
  var item = allKematianList.find(function(x) { return x.idData === idData; });
  if (!item) return;

  var waktuModified = (item.updatedAt && item.updatedAt !== '-' && item.updatedAt !== 'null')
    ? item.updatedAt
    : ((item.createdAt && item.createdAt !== '-') ? item.createdAt : (item.tglPengajuan || '-'));

  var body = document.getElementById('detailKematianContent');
  if (!body) return;

  var alamatPelaporFull = (item.alamatPelapor ? escapeHtml(item.alamatPelapor) + ', ' : '') +
    'RT ' + escapeHtml(item.rt || '-') + ' / RW ' + escapeHtml(item.rw || '-') + ', ' +
    escapeHtml(item.kelurahanPelapor || '-') + ', ' + escapeHtml(item.kecamatanPelapor || '-');

  body.innerHTML = `
    <div class="row g-3 small">
      <div class="col-md-6 border-end">
        <h6 class="fw-bold text-navy border-bottom pb-1">Data Jenazah &amp; Dokumen</h6>
        <table class="table table-sm table-borderless">
          <tr><td style="width:40%" class="text-muted">ID Data</td><td>: <span class="badge bg-primary font-monospace">${escapeHtml(item.idData)}</span></td></tr>
          <tr><td class="text-muted">Nama Almarhum</td><td>: <strong>${escapeHtml(item.namaMeninggal)}</strong></td></tr>
          <tr><td class="text-muted">NIK Meninggal</td><td>: <span class="font-monospace">${escapeHtml(item.nikMeninggal)}</span></td></tr>
          <tr><td class="text-muted">No KK / Kepala</td><td>: ${escapeHtml(item.noKk)} (${escapeHtml(item.namaKepala)})</td></tr>
          <tr><td class="text-muted">Kelurahan / WN</td><td>: ${escapeHtml(item.kelurahan)} (${escapeHtml(item.kewarganegaraan)})</td></tr>
          <tr><td class="text-muted">Waktu Kematian</td><td>: ${escapeHtml(item.tglKematian)} pkl ${escapeHtml(item.pklKematian)}</td></tr>
          <tr><td class="text-muted">Tempat / Sebab</td><td>: ${escapeHtml(item.tempatKematian)} (${escapeHtml(item.sebabKematian)})</td></tr>
          <tr><td class="text-muted">Yang Menerangkan</td><td>: ${escapeHtml(item.menerangkan)}</td></tr>
        </table>
      </div>
      <div class="col-md-6">
        <h6 class="fw-bold text-navy border-bottom pb-1">Pelapor &amp; Saksi</h6>
        <table class="table table-sm table-borderless">
          <tr><td style="width:40%" class="text-muted">Pelapor</td><td>: <strong>${escapeHtml(item.namaPelapor)}</strong> (${escapeHtml(item.hubungan)})</td></tr>
          <tr><td class="text-muted">NIK / Kontak</td><td>: ${escapeHtml(item.nikPelapor)} / ${escapeHtml(item.noHpPelapor)}</td></tr>
          <tr><td class="text-muted">Alamat Pelapor</td><td>: ${alamatPelaporFull}</td></tr>
          <tr><td class="text-muted">Saksi 1</td><td>: ${escapeHtml(item.namaSaksi1)} (${escapeHtml(item.nikSaksi1)})</td></tr>
          <tr><td class="text-muted">Saksi 2</td><td>: ${escapeHtml(item.namaSaksi2)} (${escapeHtml(item.nikSaksi2)})</td></tr>
          <tr><td class="text-muted">Cetak KTP / KK</td><td>: ${escapeHtml(item.cetakKtp)} / ${escapeHtml(item.cetakKk)}</td></tr>
          <tr><td class="text-muted">Status / Tgl Ambil</td><td>: ${renderBadgeStatus(item.status)} | ${escapeHtml(item.tglPengambilan || '-')}</td></tr>
          <tr>
            <td class="text-muted align-top">Dibuat Oleh</td>
            <td class="align-top">:
              <span class="badge bg-light text-secondary border">
                <i class="bi bi-person-plus me-1 text-primary"></i>${escapeHtml(item.createdBy || '-')}
              </span>
              <span class="text-muted font-monospace small ms-1" style="font-size: 0.72rem;">(${escapeHtml(item.createdAt || item.tglPengajuan || '-')})</span>
            </td>
          </tr>
          <tr>
            <td class="text-muted align-top">Modified</td>
            <td class="align-top">:
              <span class="badge bg-light text-navy border">
                <i class="bi bi-person-check-fill text-success me-1"></i>${escapeHtml(item.updatedBy || item.createdBy || '-')}
              </span>
              <div class="text-muted font-monospace mt-1" style="font-size: 0.75rem; padding-left: 8px;">
                <i class="bi bi-clock-history me-1 text-primary"></i>${escapeHtml(waktuModified)}
              </div>
            </td>
          </tr>
        </table>
      </div>
      ${item.ket ? `<div class="col-12 mt-2"><div class="p-2 bg-light border rounded"><strong>Catatan:</strong> ${escapeHtml(item.ket)}</div></div>` : ''}
    </div>
  `;
  bootstrap.Modal.getOrCreateInstance(document.getElementById('modalDetailKematian')).show();
}

function openEdit1KematianModal(idData) {
  var item = allKematianList.find(function(x) { return x.idData === idData; });
  if (!item) return;

  var curSt = normalizeStatusKey_(item.status);
  Swal.fire({
    title: 'Edit 1 - Perubahan Status',
    html: `
      <div class="text-start small">
        <p class="mb-2"><strong>ID:</strong> ${escapeHtml(item.idData)} - ${escapeHtml(item.namaMeninggal)}</p>
        <label class="fw-bold mb-1">Status Baru:</label>
        <select id="swalKmStatus1" class="form-select">
          <option value="PROSES" ${curSt === 'PROSES' ? 'selected' : ''}>PROSES</option>
          <option value="DITOLAK" ${curSt === 'DITOLAK' ? 'selected' : ''}>DITOLAK</option>
          <option value="SELESAI" ${curSt === 'SELESAI' ? 'selected' : ''}>SELESAI</option>
        </select>
      </div>
    `,
    showCancelButton: true,
    confirmButtonText: 'Simpan',
    cancelButtonText: 'Batal',
    preConfirm: function() {
      return document.getElementById('swalKmStatus1').value;
    }
  }).then(function(res) {
    if (res.isConfirmed && res.value) {
      var reqToken = currentToken;
      showLoadingSwal_('Menyimpan Status...');
      google.script.run
        .withSuccessHandler(function(resp) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (resp && resp.success) {
            Swal.fire('Berhasil', resp.message, 'success');
            loadDataKematian();
          } else {
            if (handleAuthFailureIfExpired_(resp, reqToken)) return;
            Swal.fire('Gagal', (resp && resp.message) || 'Gagal mengubah status.', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .updateStatusKematian1(reqToken, idData, res.value);
    }
  });
}

function openEdit2KematianModal(idData) {
  var item = allKematianList.find(function(x) { return x.idData === idData; });
  if (!item) return;

  var defDate = formatToInputDate(item.tglPengambilan);
  var curSt = normalizeStatusKey_(item.status);

  Swal.fire({
    title: 'Edit 2 - Penyelesaian',
    html: `
      <div class="text-start small">
        <p class="mb-2"><strong>ID:</strong> ${escapeHtml(item.idData)} - ${escapeHtml(item.namaMeninggal)}</p>
        <div class="mb-2">
          <label class="fw-bold mb-1">Status:</label>
          <select id="swalKmStatus2" class="form-select">
            <option value="SUDAH DIAMBIL" ${curSt === 'SUDAH DIAMBIL' ? 'selected' : ''}>SUDAH DIAMBIL</option>
          </select>
        </div>
        <div class="mb-2">
          <label class="fw-bold mb-1">Tanggal Pengambilan:</label>
          <input type="date" id="swalKmTglAmbil" class="form-control" value="${defDate}">
        </div>
        <div class="mb-2">
          <label class="fw-bold mb-1">Keterangan:</label>
          <textarea id="swalKmKet" class="form-control" rows="2">${escapeHtml(item.ket || '')}</textarea>
        </div>
      </div>
    `,
    showCancelButton: true,
    confirmButtonText: 'Simpan',
    cancelButtonText: 'Batal',
    preConfirm: function() {
      var st = normalizeStatusKey_(document.getElementById('swalKmStatus2').value);
      var tg = document.getElementById('swalKmTglAmbil').value;
      var kt = document.getElementById('swalKmKet').value.trim();

      if (st === 'SUDAH DIAMBIL' && !tg) {
        Swal.showValidationMessage('Tanggal pengambilan wajib diisi jika status "SUDAH DIAMBIL"!');
        return false;
      }
      return { status: st, tglAmbil: tg, ket: kt };
    }
  }).then(function(res) {
    if (res.isConfirmed && res.value) {
      var reqToken = currentToken;
      showLoadingSwal_('Menyimpan Penyelesaian...');
      google.script.run
        .withSuccessHandler(function(resp) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (resp && resp.success) {
            Swal.fire('Berhasil', resp.message, 'success');
            loadDataKematian();
          } else {
            if (handleAuthFailureIfExpired_(resp, reqToken)) return;
            Swal.fire('Gagal', (resp && resp.message) || 'Gagal menyimpan penyelesaian.', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .updateStatusKematian2(reqToken, idData, res.value.status, res.value.tglAmbil, res.value.ket);
    }
  });
}

function confirmDeleteKematian(idData) {
  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  if (role !== 'ADMINISTRATOR') {
    Swal.fire('Akses Ditolak', 'Hanya Administrator yang berhak menghapus data akte kematian.', 'error');
    return;
  }

  Swal.fire({
    title: 'Konfirmasi Hapus',
    text: 'Yakin ingin menghapus data pengajuan kematian ' + idData + '?',
    icon: 'warning',
    showCancelButton: true,
    confirmButtonColor: '#d33',
    confirmButtonText: 'Ya, Hapus!',
    cancelButtonText: 'Batal'
  }).then(function(res) {
    if (res.isConfirmed) {
      var reqToken = currentToken;
      showLoadingSwal_('Menghapus Data Kematian...');
      google.script.run
        .withSuccessHandler(function(resp) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (resp && resp.success) {
            Swal.fire('Terhapus', resp.message, 'success');
            loadDataKematian();
          } else {
            if (handleAuthFailureIfExpired_(resp, reqToken)) return;
            Swal.fire('Gagal', (resp && resp.message) || 'Gagal menghapus data.', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .deletePengajuanKematian(reqToken, idData);
    }
  });
}

function openEditAllKematianModal(idData) {
  if (!canUserEdit('kematian')) {
    Swal.fire('Akses Ditolak', 'Akses edit data Akte Kematian sedang dinonaktifkan oleh Administrator.', 'error');
    return;
  }

  var item = allKematianList.find(function(x) { return x.idData === idData; });
  if (!item) {
    Swal.fire('Error', 'Data pengajuan kematian tidak ditemukan.', 'error');
    return;
  }

  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  var isSuper = (role === 'ADMINISTRATOR');
  var st = normalizeStatusKey_(item.status) || 'MENUNGGU';
  if (!isSuper && st === 'SUDAH DIAMBIL') {
    Swal.fire('Terkunci', 'Data Akte Kematian berstatus SUDAH DIAMBIL terkunci untuk Operator.', 'warning');
    return;
  }

  document.getElementById('editAllKmIdData').value = item.idData || '';
  document.getElementById('editAllKmTglPengajuan').value = formatToInputDate(item.tglPengajuan) || formatToInputDate(item.createdAt);
  document.getElementById('editAllKmNamaKepala').value = item.namaKepala || '';
  document.getElementById('editAllKmNoKk').value = cleanSheetStr_(item.noKk);
  document.getElementById('editAllKmKelurahan').value = item.kelurahan || '';
  document.getElementById('editAllKmKewarganegaraan').value = item.kewarganegaraan || 'WNI';
  document.getElementById('editAllKmAnakKe').value = item.anakKe || 1;

  document.getElementById('editAllKmNikMeninggal').value = cleanSheetStr_(item.nikMeninggal);
  document.getElementById('editAllKmNamaMeninggal').value = item.namaMeninggal || '';
  document.getElementById('editAllKmTglKematian').value = formatToInputDate(item.tglKematian);
  document.getElementById('editAllKmPklKematian').value = item.pklKematian || '';
  document.getElementById('editAllKmTempat').value = item.tempatKematian || '';
  document.getElementById('editAllKmSebabKematian').value = item.sebabKematian || 'SAKIT BIASA/TUA';
  document.getElementById('editAllKmMenerangkan').value = item.menerangkan || 'DOKTER';

  document.getElementById('editAllKmNikPelapor').value = cleanSheetStr_(item.nikPelapor);
  document.getElementById('editAllKmNamaPelapor').value = item.namaPelapor || '';
  document.getElementById('editAllKmHubungan').value = item.hubungan || 'AYAH';
  document.getElementById('editAllKmNoHpPelapor').value = cleanSheetStr_(item.noHpPelapor);
  document.getElementById('editAllKmEmail').value = item.email || '';
  document.getElementById('editAllKmRt').value = cleanSheetStr_(item.rt);
  document.getElementById('editAllKmRw').value = cleanSheetStr_(item.rw);
  document.getElementById('editAllKmKelurahanPelapor').value = item.kelurahanPelapor || '';
  document.getElementById('editAllKmKecamatanPelapor').value = item.kecamatanPelapor || '';
  document.getElementById('editAllKmAlamatPelapor').value = item.alamatPelapor || '';

  document.getElementById('editAllKmNikSaksi1').value = cleanSheetStr_(item.nikSaksi1);
  document.getElementById('editAllKmNamaSaksi1').value = item.namaSaksi1 || '';
  document.getElementById('editAllKmNikSaksi2').value = cleanSheetStr_(item.nikSaksi2);
  document.getElementById('editAllKmNamaSaksi2').value = item.namaSaksi2 || '';

  document.getElementById('editAllKmCetakKtp').value = item.cetakKtp || 'TIDAK';
  document.getElementById('editAllKmCetakKk').value = item.cetakKk || 'TIDAK';

  var kmStEl = document.getElementById('editAllKmStatus');
  var kmTglAmbilEl = document.getElementById('editAllKmTglAmbil');
  if (kmStEl) {
    kmStEl.value = st;
    if (!kmStEl.value) kmStEl.value = 'MENUNGGU';
    kmStEl.disabled = !isSuper;
  }
  if (kmTglAmbilEl) {
    kmTglAmbilEl.value = formatToInputDate(item.tglPengambilan);
    kmTglAmbilEl.disabled = !isSuper;
  }
  document.getElementById('editAllKmKet').value = item.ket || '';

  var m = document.getElementById('modalEditAllKematian');
  if (m) bootstrap.Modal.getOrCreateInstance(m).show();
}

function submitEditAllKematian() {
  if (!canUserEdit('kematian')) {
    Swal.fire('Akses Ditolak', 'Akses edit data Akte Kematian sedang dinonaktifkan oleh Administrator.', 'error');
    return;
  }

  var idData = document.getElementById('editAllKmIdData').value;
  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  var isSuper = (role === 'ADMINISTRATOR');
  var existingItem = (allKematianList || []).find(function(x) { return x.idData === idData; });
  var statusVal = isSuper
    ? normalizeStatusKey_((document.getElementById('editAllKmStatus') || {}).value)
    : (normalizeStatusKey_(existingItem && existingItem.status) || normalizeStatusKey_((document.getElementById('editAllKmStatus') || {}).value));

  if (!isSuper && statusVal === 'SUDAH DIAMBIL') {
    Swal.fire('Terkunci', 'Data Akte Kematian berstatus SUDAH DIAMBIL terkunci untuk Operator.', 'warning');
    return;
  }

  var noKkKm = (document.getElementById('editAllKmNoKk').value || '').trim();
  var nikMeninggal = (document.getElementById('editAllKmNikMeninggal').value || '').trim();
  var nikPelapor = (document.getElementById('editAllKmNikPelapor').value || '').trim();
  var nikSaksi1 = (document.getElementById('editAllKmNikSaksi1').value || '').trim();
  var nikSaksi2 = (document.getElementById('editAllKmNikSaksi2').value || '').trim();

  if (!/^\d{16}$/.test(noKkKm)) {
    Swal.fire('Validasi', 'Nomor Kartu Keluarga (KK) harus terdiri dari 16 digit angka.', 'warning');
    return;
  }
  if (!/^\d{16}$/.test(nikMeninggal)) {
    Swal.fire('Validasi', 'NIK Meninggal harus terdiri dari 16 digit angka.', 'warning');
    return;
  }
  if (!/^\d{16}$/.test(nikPelapor)) {
    Swal.fire('Validasi', 'NIK Pelapor harus terdiri dari 16 digit angka.', 'warning');
    return;
  }
  if (!/^\d{16}$/.test(nikSaksi1)) {
    Swal.fire('Validasi', 'NIK Saksi 1 harus terdiri dari 16 digit angka.', 'warning');
    return;
  }
  if (!/^\d{16}$/.test(nikSaksi2)) {
    Swal.fire('Validasi', 'NIK Saksi 2 harus terdiri dari 16 digit angka.', 'warning');
    return;
  }

  var tglAmbilVal = isSuper
    ? (document.getElementById('editAllKmTglAmbil').value || '')
    : formatToInputDate(existingItem && existingItem.tglPengambilan);

  if (isSuper && statusVal === 'SUDAH DIAMBIL' && !tglAmbilVal) {
    Swal.fire('Validasi', 'Tanggal pengambilan wajib diisi jika status SUDAH DIAMBIL.', 'warning');
    return;
  }

  var payload = {
    tglPengajuan: document.getElementById('editAllKmTglPengajuan').value,
    namaKepala: document.getElementById('editAllKmNamaKepala').value.trim().toUpperCase(),
    noKk: noKkKm,
    kelurahan: document.getElementById('editAllKmKelurahan').value,
    kewarganegaraan: document.getElementById('editAllKmKewarganegaraan').value,
    anakKe: document.getElementById('editAllKmAnakKe').value,
    nikMeninggal: nikMeninggal,
    namaMeninggal: document.getElementById('editAllKmNamaMeninggal').value.trim().toUpperCase(),
    tglKematian: document.getElementById('editAllKmTglKematian').value,
    pklKematian: document.getElementById('editAllKmPklKematian').value,
    tempatKematian: document.getElementById('editAllKmTempat').value.trim().toUpperCase(),
    sebabKematian: document.getElementById('editAllKmSebabKematian').value,
    menerangkan: document.getElementById('editAllKmMenerangkan').value,
    nikPelapor: nikPelapor,
    namaPelapor: document.getElementById('editAllKmNamaPelapor').value.trim().toUpperCase(),
    hubungan: document.getElementById('editAllKmHubungan').value,
    noHpPelapor: document.getElementById('editAllKmNoHpPelapor').value.trim(),
    email: (document.getElementById('editAllKmEmail').value || '').trim(),
    rt: document.getElementById('editAllKmRt').value.trim(),
    rw: document.getElementById('editAllKmRw').value.trim(),
    kelurahanPelapor: document.getElementById('editAllKmKelurahanPelapor').value.trim().toUpperCase(),
    kecamatanPelapor: document.getElementById('editAllKmKecamatanPelapor').value.trim().toUpperCase(),
    alamatPelapor: document.getElementById('editAllKmAlamatPelapor').value.trim().toUpperCase(),
    nikSaksi1: nikSaksi1,
    namaSaksi1: document.getElementById('editAllKmNamaSaksi1').value.trim().toUpperCase(),
    nikSaksi2: nikSaksi2,
    namaSaksi2: document.getElementById('editAllKmNamaSaksi2').value.trim().toUpperCase(),
    cetakKtp: document.getElementById('editAllKmCetakKtp').value,
    cetakKk: document.getElementById('editAllKmCetakKk').value,
    status: statusVal,
    tglAmbil: tglAmbilVal,
    ket: (document.getElementById('editAllKmKet').value || '').trim().toUpperCase()
  };

  var reqToken = currentToken;
  showLoadingSwal_('Menyimpan Koreksi...');

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      Swal.close();
      if (res && res.success) {
        safeHideModal('modalEditAllKematian');
        Swal.fire('Berhasil', res.message, 'success');
        loadDataKematian();
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Gagal', (res && res.message) || 'Gagal menyimpan perubahan.', 'error');
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .updateKoreksiAdminKematian(reqToken, idData, payload);
}

function openExportKematianModal() {
  Swal.fire({
    title: 'Export Excel Akte Kematian',
    html: `
      <div class="text-start small">
        <div class="mb-2">
          <label class="fw-bold mb-1">Tanggal Pengajuan Awal:</label>
          <input type="date" id="swalKmExpStart" class="form-control form-control-sm">
        </div>
        <div class="mb-2">
          <label class="fw-bold mb-1">Tanggal Pengajuan Akhir:</label>
          <input type="date" id="swalKmExpEnd" class="form-control form-control-sm">
        </div>
        <div class="text-muted" style="font-size: 0.8rem;">
          File akan diunduh dalam format <strong>.xlsx</strong> berdasarkan tanggal pengajuan.
        </div>
      </div>
    `,
    showCancelButton: true,
    confirmButtonText: '<i class="bi bi-file-earmark-arrow-down me-1"></i> Download .xlsx',
    confirmButtonColor: '#198754',
    cancelButtonText: 'Batal',
    focusConfirm: false,
    preConfirm: function() {
      var s = (document.getElementById('swalKmExpStart') || {}).value;
      var e = (document.getElementById('swalKmExpEnd') || {}).value;
      if (!s || !e) {
        Swal.showValidationMessage('Harap tentukan tanggal awal dan tanggal akhir.');
        return false;
      }
      if (s > e) {
        Swal.showValidationMessage('Tanggal awal tidak boleh lebih besar dari tanggal akhir.');
        return false;
      }
      return { start: s, end: e };
    }
  }).then(function(res) {
    if (res.isConfirmed && res.value) {
      var sDate = res.value.start;
      var eDate = res.value.end;

      var rowsToExport = (allKematianList || []).filter(function(r) {
        if (!r) return false;
        var rowDateStr = extractIsoDateForExport(r.tglPengajuan, r.idData, /(?:KM|AK)-(\d{4})(\d{2})(\d{2})/);
        if (!rowDateStr) return false;
        return (rowDateStr >= sDate && rowDateStr <= eDate);
      });

      if (rowsToExport.length === 0) {
        Swal.fire('Pemberitahuan', 'Tidak ada data pengajuan kematian pada rentang tanggal ' + sDate + ' s.d. ' + eDate + '.', 'info');
        return;
      }

      if (typeof exportKematianInstant === 'function' && exportKematianInstant(rowsToExport, sDate, eDate)) {
        return;
      }

      var reqToken = currentToken;
      showLoadingSwal_('Membuat File Excel...', 'Sedang mengekspor ' + rowsToExport.length + ' data...');

      google.script.run
        .withSuccessHandler(function(resp) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (resp && resp.success && resp.base64) {
            downloadBase64Excel(resp.base64, resp.mimeType, resp.fileName || 'Data_Pengajuan_Kematian.xlsx');
            Swal.fire('Berhasil', 'File Excel Akte Kematian (' + rowsToExport.length + ' data) berhasil diunduh.', 'success');
          } else {
            if (handleAuthFailureIfExpired_(resp, reqToken)) return;
            Swal.fire('Pemberitahuan', (resp && resp.message) || 'Data tidak ditemukan.', 'info');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .generateExcelFromKematianRows(reqToken, rowsToExport, sDate, eDate);
    }
  });
}


// ==========================================================
// 11. MODUL PENGAJUAN SURAT PINDAH (ASAL, TUJUAN & JENIS KEPINDAHAN)
// ==========================================================
function renderBadgeJenisKepindahan(jenis) {
  var val = (jenis || '').toString().toUpperCase().trim();
  if (val === 'PINDAH KELUAR') {
    return '<span class="badge bg-warning text-dark"><i class="bi bi-box-arrow-up-right me-1"></i>PINDAH KELUAR</span>';
  }
  if (val === 'PINDAH DATANG') {
    return '<span class="badge bg-info text-dark"><i class="bi bi-box-arrow-in-down-left me-1"></i>PINDAH DATANG</span>';
  }
  return '<span class="badge bg-secondary">' + escapeHtml(val || '-') + '</span>';
}

function resetFormPindah() {
  var f = document.getElementById('formPengajuanPindah');
  if (f) f.reset();
  var tglEl = document.getElementById('pndTglPengajuan');
  if (tglEl) tglEl.value = getTodayWIBString();
  var containerAnggota = document.getElementById('containerAnggotaPindah');
  if (containerAnggota) containerAnggota.classList.add('d-none');
  var fieldsEl = document.getElementById('dynamicAnggotaFields');
  if (fieldsEl) fieldsEl.innerHTML = '';
}

function renderDynamicAnggotaInput(containerId, count, existingData) {
  var wrapper = document.getElementById(containerId);
  if (!wrapper) return;

  var isEdit = (containerId === 'editContainerAnggota');
  var fieldsContainer = isEdit
    ? document.getElementById('editDynamicAnggotaFields')
    : document.getElementById('dynamicAnggotaFields');
  var prefix = isEdit ? 'editAnggota' : 'anggota';

  var num = parseInt(count, 10);
  if (isNaN(num) || num < 1) {
    wrapper.classList.add('d-none');
    if (fieldsContainer) fieldsContainer.innerHTML = '';
    return;
  }

  var MAX_ANGGOTA = 15;
  if (num > MAX_ANGGOTA) {
    num = MAX_ANGGOTA;
    var countInput = document.getElementById(isEdit ? 'editPndJumlahAnggota' : 'pndJumlahAnggota');
    if (countInput) countInput.value = String(MAX_ANGGOTA);
  }

  wrapper.classList.remove('d-none');
  if (!fieldsContainer) return;

  // Pertahankan data yang sudah diketik user jika existingData tidak dikirim
  var sourceData = existingData;
  if (!Array.isArray(sourceData)) {
    sourceData = [];
    for (var k = 1; k <= MAX_ANGGOTA; k++) {
      var prevNikEl = document.getElementById(prefix + '_nik_' + k);
      var prevNamaEl = document.getElementById(prefix + '_nama_' + k);
      if (prevNikEl || prevNamaEl) {
        sourceData.push({
          nik: prevNikEl ? prevNikEl.value : '',
          nama: prevNamaEl ? prevNamaEl.value : ''
        });
      } else {
        break;
      }
    }
  }

  var htmlParts = [];
  for (var i = 1; i <= num; i++) {
    var exist = (sourceData && sourceData[i - 1]) ? sourceData[i - 1] : { nik: '', nama: '' };
    htmlParts.push(`
      <div class="col-md-6 mb-2">
        <label class="form-label small fw-bold">NIK Anggota ${i} *</label>
        <input type="text" id="${prefix}_nik_${i}" class="form-control form-control-sm font-monospace" maxlength="16" inputmode="numeric" placeholder="16 Digit NIK" oninput="this.value=this.value.replace(/[^0-9]/g,'')" value="${escapeHtml(cleanSheetStr_(exist.nik))}">
      </div>
      <div class="col-md-6 mb-2">
        <label class="form-label small fw-bold">Nama Anggota ${i} *</label>
        <input type="text" id="${prefix}_nama_${i}" class="form-control form-control-sm text-uppercase" placeholder="NAMA LENGKAP" value="${escapeHtml(exist.nama || '')}">
      </div>
    `);
  }
  fieldsContainer.innerHTML = htmlParts.join('');
}

function handleSimpanPindah(e) {
  if (e) e.preventDefault();

  var getVal = function(id) { return ((document.getElementById(id) || {}).value || '').trim(); };

  var tglPengajuan = getVal('pndTglPengajuan');
  var namaKepala = getVal('pndNamaKepala');
  var noKk = getVal('pndNoKk');
  var noHp = getVal('pndNoHp');

  var kecamatanAsal = getVal('pndKecamatanAsal');
  var kelurahanAsal = getVal('pndKelurahanAsal');
  var rtAsal = getVal('pndRtAsal');
  var rwAsal = getVal('pndRwAsal');
  var alamatAsal = getVal('pndAlamatAsal');

  var kecamatanTujuan = getVal('pndKecamatanTujuan');
  var kelurahanTujuan = getVal('pndKelurahanTujuan');
  var rtTujuan = getVal('pndRtTujuan');
  var rwTujuan = getVal('pndRwTujuan');
  var alamatTujuan = getVal('pndAlamatTujuan');

  var alasan = getVal('pndAlasan');
  var jenisKepindahan = getVal('pndJenisKepindahan').toUpperCase();
  var jml = parseInt(getVal('pndJumlahAnggota'), 10) || 0;
  var cetakKtp = getVal('pndCetakKtp') || 'TIDAK';
  var cetakKk = getVal('pndCetakKk') || 'TIDAK';
  var ket = getVal('pndKet');

  if (!tglPengajuan || !namaKepala || !noKk || !noHp ||
      !kecamatanAsal || !kelurahanAsal || !rtAsal || !rwAsal || !alamatAsal ||
      !kecamatanTujuan || !kelurahanTujuan || !rtTujuan || !rwTujuan || !alamatTujuan ||
      !alasan || !jenisKepindahan) {
    Swal.fire('Validasi Gagal', 'Harap lengkapi semua field wajib bertanda bintang (*) termasuk Jenis Kepindahan.', 'warning');
    return false;
  }

  if (jenisKepindahan !== 'PINDAH KELUAR' && jenisKepindahan !== 'PINDAH DATANG') {
    Swal.fire('Validasi Gagal', 'Jenis Kepindahan harus PINDAH KELUAR atau PINDAH DATANG.', 'warning');
    return false;
  }

  if (!/^\d{16}$/.test(noKk)) {
    Swal.fire('Validasi Gagal', 'Nomor Kartu Keluarga harus terdiri dari 16 digit angka.', 'warning');
    return false;
  }

  if (!jml || jml < 1 || jml > 15) {
    Swal.fire('Validasi Gagal', 'Jumlah Anggota Pindah harus antara 1 sampai 15 orang.', 'warning');
    return false;
  }

  var anggotaList = [];
  for (var i = 1; i <= jml; i++) {
    var nikVal = getVal('anggota_nik_' + i);
    var namaVal = getVal('anggota_nama_' + i).toUpperCase();

    if (!/^\d{16}$/.test(nikVal)) {
      Swal.fire('Validasi Gagal', 'NIK Anggota ke-' + i + ' harus 16 digit angka.', 'warning');
      return false;
    }
    if (!namaVal) {
      Swal.fire('Validasi Gagal', 'Nama Anggota ke-' + i + ' wajib diisi.', 'warning');
      return false;
    }
    anggotaList.push({ nik: nikVal, nama: namaVal });
  }

  var form = {
    tglPengajuan: tglPengajuan,
    namaKepala: namaKepala,
    noKk: noKk,
    noHpPelapor: noHp,
    kecamatanAsal: kecamatanAsal,
    kelurahanAsal: kelurahanAsal,
    rtAsal: rtAsal,
    rwAsal: rwAsal,
    alamatAsal: alamatAsal,
    kecamatanTujuan: kecamatanTujuan,
    kelurahanTujuan: kelurahanTujuan,
    rtTujuan: rtTujuan,
    rwTujuan: rwTujuan,
    alamatTujuan: alamatTujuan,
    alasanPindah: alasan,
    jenisKepindahan: jenisKepindahan,
    jumlahAnggota: jml,
    anggota: anggotaList,
    cetakKtp: cetakKtp,
    cetakKk: cetakKk,
    ket: ket
  };

  var reqToken = currentToken;
  showLoadingSwal_('Menyimpan Pengajuan...');

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      Swal.close();
      if (res && res.success) {
        Swal.fire('Berhasil', res.message, 'success');
        resetFormPindah();
        loadDataPengajuanPindah();
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Gagal Menyimpan', (res && res.message) || 'Terjadi kesalahan sistem.', 'error');
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .simpanPengajuanPindah(reqToken, form);

  return false;
}

function loadDataPengajuanPindah() {
  if (!currentToken) return;
  var reqToken = currentToken;
  var infoEl = document.getElementById('pndPaginationInfo');
  if (infoEl) infoEl.innerText = 'Memuat data...';

  if (typeof fetchOperatorEditPermissions === 'function') {
    fetchOperatorEditPermissions(function() {
      if (allPindahList.length > 0) renderPindahTable();
    });
  }

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      if (!res || !res.success) {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        if (infoEl) infoEl.innerText = 'Gagal memuat data';
        return;
      }
      allPindahList = res.data || [];
      applyPindahFilters();
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      if (infoEl) infoEl.innerText = 'Error server: ' + err.toString();
    })
    .getAdminPengajuanPindah(reqToken);
}

function applyPindahFilters() {
  var kw = ((document.getElementById('pndSearchInput') || {}).value || '').toLowerCase().trim();
  var kec = ((document.getElementById('pndFilterKecamatan') || {}).value || '').toLowerCase().trim();
  var jenisFilter = ((document.getElementById('pndFilterJenis') || {}).value || '').toUpperCase().trim();
  var sortDir = (document.getElementById('pndSortTanggal') || {}).value || 'DESC';

  filteredPindahList = (allPindahList || []).filter(function(row) {
    if (!row) return false;
    var noKkStr = (row.noKk || '').toString().toLowerCase();
    var namaStr = (row.namaKepala || '').toString().toLowerCase();
    if (kw && noKkStr.indexOf(kw) === -1 && namaStr.indexOf(kw) === -1) {
      return false;
    }
    if (kec) {
      var asalMatch = (row.kecamatanAsal || '').toString().toLowerCase().indexOf(kec) > -1;
      var tujuanMatch = (row.kecamatanTujuan || '').toString().toLowerCase().indexOf(kec) > -1;
      if (!asalMatch && !tujuanMatch) return false;
    }
    if (jenisFilter && (row.jenisKepindahan || '').toString().toUpperCase().trim() !== jenisFilter) {
      return false;
    }
    return true;
  });

  filteredPindahList.sort(function(a, b) {
    var timeA = parseDateStrToTime(a.createdAt) || parseDateStrToTime(a.tglPengajuan);
    var timeB = parseDateStrToTime(b.createdAt) || parseDateStrToTime(b.tglPengajuan);
    return sortDir === 'ASC' ? timeA - timeB : timeB - timeA;
  });

  currentPindahPage = 1;
  renderPindahTable();
}

function resetPindahFilters() {
  var setEmpty = function(id) {
    var el = document.getElementById(id);
    if (el) el.value = '';
  };
  setEmpty('pndSearchInput');
  setEmpty('pndFilterKecamatan');
  setEmpty('pndFilterJenis');
  applyPindahFilters();
}

function renderPindahTable() {
  var tbody = document.getElementById('pndTableBody');
  if (!tbody) return;
  tbody.innerHTML = '';

  var total = filteredPindahList.length;
  var start = (currentPindahPage - 1) * pindahPageSize;
  var end = Math.min(start + pindahPageSize, total);
  var pageItems = filteredPindahList.slice(start, end);

  if (pageItems.length === 0) {
    tbody.innerHTML = '<tr><td colspan="9" class="text-center text-muted py-3">Tidak ada data pengajuan surat pindah.</td></tr>';
  } else {
    var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
    var isSuper = (role === 'ADMINISTRATOR');
    var canEditPindah = isSuper || canUserEdit('pindah');

    tbody.innerHTML = pageItems.map(function(r) {
      var safeId = encodeJsParam(r.idData);
      var editBtnHtml = canEditPindah
        ? `
          <button class="btn btn-outline-primary btn-sm py-0 px-2 me-1" title="Edit Data" onclick="openEditPindahModal(decodeURIComponent('${safeId}'))">
            <i class="bi bi-pencil"></i> Edit
          </button>
        `
        : '';

      var deleteBtnHtml = isSuper
        ? `
          <button class="btn btn-outline-danger btn-sm py-0 px-2" title="Hapus Data" onclick="confirmDeletePindah(decodeURIComponent('${safeId}'))">
            <i class="bi bi-trash"></i>
          </button>
        `
        : '';

      return `
        <tr>
          <td class="font-monospace fw-semibold text-nowrap">${escapeHtml(r.idData)}</td>
          <td class="fw-semibold">${escapeHtml(r.namaKepala)}</td>
          <td class="font-monospace text-nowrap">${escapeHtml(r.noKk)}</td>
          <td class="font-monospace text-nowrap">${escapeHtml(r.noHpPelapor)}</td>
          <td class="text-nowrap">${escapeHtml(r.tglPengajuan || '-')}</td>
          <td class="text-nowrap">${renderBadgeJenisKepindahan(r.jenisKepindahan)}</td>
          <td class="text-nowrap">
            <span class="badge bg-light text-danger border">${escapeHtml(r.kecamatanAsal || '-')}</span>
            <i class="bi bi-arrow-right mx-1 text-muted"></i>
            <span class="badge bg-light text-success border">${escapeHtml(r.kecamatanTujuan || '-')}</span>
          </td>
          <td class="text-nowrap">${escapeHtml(r.operator || '-')}</td>
          <td class="text-center text-nowrap">
            <button class="btn btn-outline-info btn-sm py-0 px-2 me-1" title="Detail Data" onclick="openDetailPindahModal(decodeURIComponent('${safeId}'))">
              <i class="bi bi-eye"></i> Detail
            </button>
            ${editBtnHtml}
            ${deleteBtnHtml}
          </td>
        </tr>
      `;
    }).join('');
  }

  var infoEl = document.getElementById('pndPaginationInfo');
  if (infoEl) infoEl.innerText = `Menampilkan ${total === 0 ? 0 : start + 1} - ${end} dari ${total} data`;
  renderPindahPagination(Math.ceil(total / pindahPageSize));
}

function renderPindahPagination(totalPages) {
  var nav = document.getElementById('pndPaginationNav');
  if (!nav) return;
  if (totalPages === 0) totalPages = 1;

  var prevDisabled = (currentPindahPage <= 1) ? 'disabled' : '';
  var nextDisabled = (currentPindahPage >= totalPages) ? 'disabled' : '';

  nav.innerHTML = `
    <button type="button" class="btn btn-outline-secondary btn-sm" ${prevDisabled} onclick="changePindahPage(${currentPindahPage - 1})">
      Sebelumnya
    </button>
    <button type="button" class="btn btn-outline-secondary btn-sm" ${nextDisabled} onclick="changePindahPage(${currentPindahPage + 1})">
      Berikutnya
    </button>
  `;
}

function changePindahPage(p) {
  var totalPages = Math.ceil((filteredPindahList || []).length / pindahPageSize) || 1;
  if (p < 1 || p > totalPages) return;
  currentPindahPage = p;
  renderPindahTable();
}
function changePindahPageSize(s) { pindahPageSize = parseInt(s, 10) || 10; currentPindahPage = 1; renderPindahTable(); }

function openDetailPindahModal(idData) {
  var item = allPindahList.find(function(x) { return x.idData === idData; });
  if (!item) return;

  var modalContent = document.getElementById('detailPindahContent');
  if (!modalContent) return;
  var anggotaHtml = '';

  if (item.anggota && item.anggota.length > 0) {
    item.anggota.forEach(function(a, idx) {
      anggotaHtml += `
        <tr>
          <td>${idx + 1}</td>
          <td class="font-monospace">${escapeHtml(a.nik)}</td>
          <td>${escapeHtml(a.nama)}</td>
        </tr>
      `;
    });
  } else {
    anggotaHtml = '<tr><td colspan="3" class="text-center text-muted">Tidak ada data anggota.</td></tr>';
  }

  modalContent.innerHTML = `
    <div class="row g-3 small">
      <div class="col-md-6">
        <table class="table table-sm table-borderless mb-0">
          <tr><td class="fw-bold text-muted" width="42%">ID Data</td><td>: <span class="badge bg-primary font-monospace">${escapeHtml(item.idData)}</span></td></tr>
          <tr><td class="fw-bold text-muted">Tgl Pengajuan</td><td>: ${escapeHtml(item.tglPengajuan)}</td></tr>
          <tr><td class="fw-bold text-muted">Kepala Keluarga</td><td>: <strong class="text-navy">${escapeHtml(item.namaKepala)}</strong></td></tr>
          <tr><td class="fw-bold text-muted">No KK</td><td>: <span class="font-monospace">${escapeHtml(item.noKk)}</span></td></tr>
          <tr><td class="fw-bold text-muted">No HP Pelapor</td><td>: ${escapeHtml(item.noHpPelapor)}</td></tr>
        </table>
      </div>
      <div class="col-md-6">
        <table class="table table-sm table-borderless mb-0">
          <tr><td class="fw-bold text-muted" width="42%">Jenis Kepindahan</td><td>: ${renderBadgeJenisKepindahan(item.jenisKepindahan)}</td></tr>
          <tr><td class="fw-bold text-muted">Alasan Pindah</td><td>: <span class="badge bg-light text-dark border">${escapeHtml(item.alasanPindah)}</span></td></tr>
          <tr><td class="fw-bold text-muted">Cetak KTP / KK</td><td>: KTP: <strong>${escapeHtml(item.cetakKtp)}</strong> | KK: <strong>${escapeHtml(item.cetakKk)}</strong></td></tr>
          <tr><td class="fw-bold text-muted">Operator</td><td>: <span class="badge bg-light text-navy border"><i class="bi bi-person me-1"></i>${escapeHtml(item.operator || '-')}</span></td></tr>
          <tr><td class="fw-bold text-muted">Dibuat / Diubah</td><td>: <span class="font-monospace text-muted" style="font-size:0.75rem;">${escapeHtml(item.createdAt || '-')} / ${escapeHtml(item.updatedAt || '-')}</span></td></tr>
        </table>
      </div>

      <div class="col-md-6">
        <div class="p-3 bg-light border rounded h-100">
          <h6 class="fw-bold text-danger border-bottom pb-1 mb-2"><i class="bi bi-geo-alt me-1"></i>Alamat Asal</h6>
          <div><strong>Kecamatan:</strong> ${escapeHtml(item.kecamatanAsal || '-')}</div>
          <div><strong>Kelurahan:</strong> ${escapeHtml(item.kelurahanAsal || '-')}</div>
          <div><strong>RT / RW:</strong> ${escapeHtml(item.rtAsal || '-')} / ${escapeHtml(item.rwAsal || '-')}</div>
          <div class="mt-1"><strong>Alamat:</strong> ${escapeHtml(item.alamatAsal || '-')}</div>
        </div>
      </div>
      <div class="col-md-6">
        <div class="p-3 bg-light border rounded h-100">
          <h6 class="fw-bold text-success border-bottom pb-1 mb-2"><i class="bi bi-signpost-split me-1"></i>Alamat Tujuan</h6>
          <div><strong>Kecamatan:</strong> ${escapeHtml(item.kecamatanTujuan || '-')}</div>
          <div><strong>Kelurahan:</strong> ${escapeHtml(item.kelurahanTujuan || '-')}</div>
          <div><strong>RT / RW:</strong> ${escapeHtml(item.rtTujuan || '-')} / ${escapeHtml(item.rwTujuan || '-')}</div>
          <div class="mt-1"><strong>Alamat:</strong> ${escapeHtml(item.alamatTujuan || '-')}</div>
        </div>
      </div>

      <div class="col-12">
        <label class="fw-bold text-navy small">Keterangan:</label>
        <div class="p-2 bg-light border rounded small">${escapeHtml(item.ket || '-')}</div>
      </div>

      <div class="col-12">
        <h6 class="fw-bold text-navy mb-2"><i class="bi bi-people-fill me-1"></i>Daftar Anggota Keluarga yang Pindah (${escapeHtml(item.jumlahAnggota)} Orang)</h6>
        <div class="table-responsive">
          <table class="table table-bordered table-sm align-middle mb-0">
            <thead class="table-light"><tr><th width="8%">No</th><th>NIK</th><th>Nama Lengkap</th></tr></thead>
            <tbody>${anggotaHtml}</tbody>
          </table>
        </div>
      </div>
    </div>
  `;

  var m = document.getElementById('modalDetailPindah');
  if (m) bootstrap.Modal.getOrCreateInstance(m).show();
}

function openEditPindahModal(idData) {
  if (!canUserEdit('pindah')) {
    Swal.fire('Akses Ditolak', 'Akses edit data Surat Pindah sedang dinonaktifkan oleh Administrator.', 'error');
    return;
  }

  var item = allPindahList.find(function(x) { return x.idData === idData; });
  if (!item) {
    Swal.fire('Error', 'Data tidak ditemukan di memori.', 'error');
    return;
  }

  var setVal = function(id, val) {
    var el = document.getElementById(id);
    if (el) el.value = (val !== undefined && val !== null) ? val : '';
  };

  setVal('editPndIdData', item.idData);
  setVal('editPndNamaKepala', item.namaKepala);
  setVal('editPndNoKk', cleanSheetStr_(item.noKk));
  setVal('editPndNoHp', cleanSheetStr_(item.noHpPelapor));

  setVal('editPndKecamatanAsal', item.kecamatanAsal);
  setVal('editPndKelurahanAsal', item.kelurahanAsal);
  setVal('editPndRtAsal', cleanSheetStr_(item.rtAsal));
  setVal('editPndRwAsal', cleanSheetStr_(item.rwAsal));
  setVal('editPndAlamatAsal', item.alamatAsal);

  setVal('editPndKecamatanTujuan', item.kecamatanTujuan);
  setVal('editPndKelurahanTujuan', item.kelurahanTujuan);
  setVal('editPndRtTujuan', cleanSheetStr_(item.rtTujuan));
  setVal('editPndRwTujuan', cleanSheetStr_(item.rwTujuan));
  setVal('editPndAlamatTujuan', item.alamatTujuan);

  setVal('editPndAlasan', item.alasanPindah);
  var normJenis = (item.jenisKepindahan || '').toString().toUpperCase().trim();
  setVal('editPndJenisKepindahan', (normJenis === 'PINDAH DATANG') ? 'PINDAH DATANG' : 'PINDAH KELUAR');
  setVal('editPndJumlahAnggota', item.jumlahAnggota || 1);
  setVal('editPndCetakKtp', item.cetakKtp || 'TIDAK');
  setVal('editPndCetakKk', item.cetakKk || 'TIDAK');
  setVal('editPndKet', item.ket || '');

  var tglEl = document.getElementById('editPndTglPengajuan');
  if (tglEl) tglEl.value = formatToInputDate(item.tglPengajuan) || formatToInputDate(item.createdAt);

  var jmlAnggota = Math.min(Math.max(parseInt(item.jumlahAnggota, 10) || 1, 1), 15);
  renderDynamicAnggotaInput('editContainerAnggota', jmlAnggota, item.anggota || []);

  var modalEl = document.getElementById('modalEditPindah');
  if (!modalEl) return;
  bootstrap.Modal.getOrCreateInstance(modalEl).show();
}

function submitEditPindah() {
  if (!canUserEdit('pindah')) {
    Swal.fire('Akses Ditolak', 'Akses edit data Surat Pindah sedang dinonaktifkan oleh Administrator.', 'error');
    return;
  }

  var getVal = function(id) { return ((document.getElementById(id) || {}).value || '').trim(); };

  var idData = getVal('editPndIdData');
  var noKk = getVal('editPndNoKk');
  var jenisKepindahan = getVal('editPndJenisKepindahan').toUpperCase();

  if (!/^\d{16}$/.test(noKk)) {
    Swal.fire('Validasi', 'Nomor KK harus 16 digit angka.', 'warning');
    return;
  }

  if (jenisKepindahan !== 'PINDAH KELUAR' && jenisKepindahan !== 'PINDAH DATANG') {
    Swal.fire('Validasi', 'Jenis Kepindahan wajib dipilih (PINDAH KELUAR atau PINDAH DATANG).', 'warning');
    return;
  }

  var jml = parseInt(getVal('editPndJumlahAnggota'), 10) || 0;
  if (jml < 1 || jml > 15) {
    Swal.fire('Validasi', 'Jumlah anggota pindah harus antara 1 sampai 15 orang.', 'warning');
    return;
  }

  var anggotaList = [];
  for (var i = 1; i <= jml; i++) {
    var nikVal = getVal('editAnggota_nik_' + i);
    var namaVal = getVal('editAnggota_nama_' + i).toUpperCase();

    if (!/^\d{16}$/.test(nikVal)) {
      Swal.fire('Validasi', 'NIK Anggota ke-' + i + ' harus 16 digit angka.', 'warning');
      return;
    }
    if (!namaVal) {
      Swal.fire('Validasi', 'Nama Anggota ke-' + i + ' wajib diisi.', 'warning');
      return;
    }
    anggotaList.push({ nik: nikVal, nama: namaVal });
  }

  var payload = {
    idData: idData,
    tglPengajuan: getVal('editPndTglPengajuan'),
    namaKepala: getVal('editPndNamaKepala'),
    noKk: noKk,
    noHpPelapor: getVal('editPndNoHp'),
    kecamatanAsal: getVal('editPndKecamatanAsal'),
    kelurahanAsal: getVal('editPndKelurahanAsal'),
    rtAsal: getVal('editPndRtAsal'),
    rwAsal: getVal('editPndRwAsal'),
    alamatAsal: getVal('editPndAlamatAsal'),
    kecamatanTujuan: getVal('editPndKecamatanTujuan'),
    kelurahanTujuan: getVal('editPndKelurahanTujuan'),
    rtTujuan: getVal('editPndRtTujuan'),
    rwTujuan: getVal('editPndRwTujuan'),
    alamatTujuan: getVal('editPndAlamatTujuan'),
    alasanPindah: getVal('editPndAlasan'),
    jenisKepindahan: jenisKepindahan,
    jumlahAnggota: jml,
    anggota: anggotaList,
    cetakKtp: getVal('editPndCetakKtp') || 'TIDAK',
    cetakKk: getVal('editPndCetakKk') || 'TIDAK',
    ket: getVal('editPndKet')
  };

  Swal.fire({
    title: 'Konfirmasi Perubahan',
    text: 'Simpan perubahan data surat pindah ini?',
    icon: 'question',
    showCancelButton: true,
    confirmButtonText: 'Ya, Simpan',
    cancelButtonText: 'Batal'
  }).then(function(result) {
    if (result.isConfirmed) {
      var reqToken = currentToken;
      showLoadingSwal_('Menyimpan Perubahan...');
      google.script.run
        .withSuccessHandler(function(res) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (res && res.success) {
            safeHideModal('modalEditPindah');
            Swal.fire('Berhasil', res.message, 'success');
            loadDataPengajuanPindah();
          } else {
            if (handleAuthFailureIfExpired_(res, reqToken)) return;
            Swal.fire('Gagal', (res && res.message) || 'Gagal mengubah data.', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .updatePengajuanPindah(reqToken, payload);
    }
  });
}

function confirmDeletePindah(idData) {
  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  if (role !== 'ADMINISTRATOR') {
    Swal.fire('Akses Ditolak', 'Hanya Administrator yang berhak menghapus data surat pindah.', 'error');
    return;
  }

  Swal.fire({
    title: 'Hapus Data Surat Pindah?',
    text: 'Data dengan ID ' + idData + ' akan dihapus permanen!',
    icon: 'warning',
    showCancelButton: true,
    confirmButtonColor: '#dc3545',
    confirmButtonText: 'Ya, Hapus Data',
    cancelButtonText: 'Batal'
  }).then(function(res) {
    if (res.isConfirmed) {
      var reqToken = currentToken;
      showLoadingSwal_('Menghapus Data Surat Pindah...');
      google.script.run
        .withSuccessHandler(function(response) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (response && response.success) {
            Swal.fire('Terhapus', response.message, 'success');
            loadDataPengajuanPindah();
          } else {
            if (handleAuthFailureIfExpired_(response, reqToken)) return;
            Swal.fire('Gagal Menghapus', (response && response.message) || 'Terjadi kesalahan sistem.', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .deletePengajuanPindah(reqToken, idData);
    }
  });
}

function openExportPindahModal() {
  Swal.fire({
    title: 'Export Excel Surat Pindah',
    html: `
      <div class="text-start small">
        <div class="mb-2">
          <label class="fw-bold mb-1">Tanggal Pengajuan Awal:</label>
          <input type="date" id="swalPndExpStart" class="form-control form-control-sm">
        </div>
        <div class="mb-2">
          <label class="fw-bold mb-1">Tanggal Pengajuan Akhir:</label>
          <input type="date" id="swalPndExpEnd" class="form-control form-control-sm">
        </div>
        <div class="text-muted" style="font-size: 0.8rem;">
          File akan diunduh dalam format <strong>.xlsx</strong> berdasarkan tanggal pengajuan.
        </div>
      </div>
    `,
    showCancelButton: true,
    confirmButtonText: '<i class="bi bi-file-earmark-arrow-down me-1"></i> Download .xlsx',
    confirmButtonColor: '#198754',
    cancelButtonText: 'Batal',
    focusConfirm: false,
    preConfirm: function() {
      var s = (document.getElementById('swalPndExpStart') || {}).value;
      var e = (document.getElementById('swalPndExpEnd') || {}).value;
      if (!s || !e) {
        Swal.showValidationMessage('Harap pilih tanggal pengajuan awal dan tanggal akhir.');
        return false;
      }
      if (s > e) {
        Swal.showValidationMessage('Tanggal awal tidak boleh lebih besar dari tanggal akhir.');
        return false;
      }
      return { start: s, end: e };
    }
  }).then(function(res) {
    if (res.isConfirmed && res.value) {
      var sDate = res.value.start;
      var eDate = res.value.end;

      var rowsToExport = (allPindahList || []).filter(function(r) {
        if (!r) return false;
        var rowDateStr = extractIsoDateForExport(r.tglPengajuan, r.idData, /PND-(\d{4})(\d{2})(\d{2})/);
        if (!rowDateStr) return false;
        return (rowDateStr >= sDate && rowDateStr <= eDate);
      });

      if (rowsToExport.length === 0) {
        Swal.fire('Pemberitahuan', 'Tidak ada data pengajuan surat pindah pada rentang tanggal ' + sDate + ' s.d. ' + eDate + '.', 'info');
        return;
      }

      if (typeof exportPindahInstant === 'function' && exportPindahInstant(rowsToExport, sDate, eDate)) {
        return;
      }

      var reqToken = currentToken;
      showLoadingSwal_('Membuat File Excel...', 'Sedang mengekspor ' + rowsToExport.length + ' data...');

      google.script.run
        .withSuccessHandler(function(resp) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (resp && resp.success && resp.base64) {
            downloadBase64Excel(resp.base64, resp.mimeType, resp.fileName || 'Data_Pengajuan_Surat_Pindah.xlsx');
            Swal.fire('Berhasil', 'File Excel Surat Pindah (' + rowsToExport.length + ' data) berhasil diunduh.', 'success');
          } else {
            if (handleAuthFailureIfExpired_(resp, reqToken)) return;
            Swal.fire('Pemberitahuan', (resp && resp.message) || 'Gagal mengekspor data.', 'info');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .generateExcelFromPindahRows(reqToken, rowsToExport, sDate, eDate);
    }
  });
}


// ==========================================================
// 12. EXPORT EXCEL PENGAJUAN KTP & KK
// ==========================================================
function openExportModal() {
  var m = document.getElementById('modalExport');
  if (m) bootstrap.Modal.getOrCreateInstance(m).show();
}

function submitExportExcel() {
  var sDate = (document.getElementById('exportStartDate') || {}).value;
  var eDate = (document.getElementById('exportEndDate') || {}).value;

  if (sDate && eDate && sDate > eDate) {
    Swal.fire('Validasi', 'Tanggal awal tidak boleh lebih besar dari tanggal akhir.', 'warning');
    return;
  }

  if (typeof exportKtpInstant === 'function' && exportKtpInstant(sDate, eDate)) {
    safeHideModal('modalExport');
    return;
  }

  var reqToken = currentToken;
  showLoadingSwal_('Membuat File Excel KTP...');
  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      Swal.close();
      if (res && res.success && res.base64) {
        safeHideModal('modalExport');
        downloadBase64Excel(res.base64, res.mimeType, res.fileName);
        Swal.fire('Berhasil', 'File Excel KTP berhasil diunduh.', 'success');
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Export Gagal', (res && res.message) || 'Gagal export KTP', 'error');
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error', err.toString(), 'error');
    })
    .exportDataKeExcel(reqToken, sDate, eDate);
}

function openExportKKModal() {
  Swal.fire({
    title: 'Export Excel Pengajuan KK',
    html: `
      <div class="text-start small">
        <div class="mb-2">
          <label class="fw-bold mb-1">Tanggal Pengajuan Awal:</label>
          <input type="date" id="swalKKExpStart" class="form-control form-control-sm">
        </div>
        <div class="mb-2">
          <label class="fw-bold mb-1">Tanggal Pengajuan Akhir:</label>
          <input type="date" id="swalKKExpEnd" class="form-control form-control-sm">
        </div>
        <div class="text-muted" style="font-size: 0.8rem;">
          File akan diunduh dalam format <strong>.xlsx</strong> murni berdasarkan tanggal pengajuan.
        </div>
      </div>
    `,
    showCancelButton: true,
    confirmButtonText: '<i class="bi bi-file-earmark-arrow-down me-1"></i> Download .xlsx',
    confirmButtonColor: '#198754',
    cancelButtonText: 'Batal',
    focusConfirm: false,
    preConfirm: function() {
      var s = (document.getElementById('swalKKExpStart') || {}).value;
      var e = (document.getElementById('swalKKExpEnd') || {}).value;
      if (!s || !e) {
        Swal.showValidationMessage('Harap pilih tanggal pengajuan awal dan tanggal akhir.');
        return false;
      }
      if (s > e) {
        Swal.showValidationMessage('Tanggal awal tidak boleh lebih besar dari tanggal akhir.');
        return false;
      }
      return { start: s, end: e };
    }
  }).then(function(res) {
    if (res.isConfirmed && res.value) {
      var sDate = res.value.start;
      var eDate = res.value.end;

      var rowsToExport = (allKKList || []).filter(function(r) {
        if (!r) return false;
        var rowDateStr = extractIsoDateForExport(r.tglPengajuan, r.idData, /KK-(\d{4})(\d{2})(\d{2})/);
        if (!rowDateStr) return false;
        return (rowDateStr >= sDate && rowDateStr <= eDate);
      });

      if (rowsToExport.length === 0) {
        Swal.fire('Pemberitahuan', 'Tidak ada data pengajuan KK pada rentang tanggal ' + sDate + ' s.d. ' + eDate + '.', 'info');
        return;
      }

      if (typeof exportKKInstant === 'function' && exportKKInstant(rowsToExport, sDate, eDate)) {
        return;
      }

      var reqToken = currentToken;
      showLoadingSwal_('Membuat File Excel KK...', 'Sedang mengekspor ' + rowsToExport.length + ' data...');

      google.script.run
        .withSuccessHandler(function(resp) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (resp && resp.success && resp.base64) {
            downloadBase64Excel(resp.base64, resp.mimeType, resp.fileName || 'Data_Pengajuan_KK.xlsx');
            Swal.fire('Berhasil', 'File Excel KK (' + rowsToExport.length + ' data) berhasil diunduh.', 'success');
          } else {
            if (handleAuthFailureIfExpired_(resp, reqToken)) return;
            Swal.fire('Pemberitahuan', (resp && resp.message) || 'Gagal mengekspor file.', 'info');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .generateExcelFromKKRows(reqToken, rowsToExport, sDate, eDate);
    }
  });
}


// ==========================================================
// 13. TWO-WAY INTERACTIVE LIVE CHAT
// ==========================================================

// --- SISI WARGA (PUBLIK) ---
var isWargaChatFetching = false;
var isWargaMsgSending = false;
var wargaChatFetchSeq = 0;
var wargaWelcomeNama = '';
var isOperatorRoomsFetching = false;
var isOperatorConvFetching = false;
var isOperatorMsgSending = false;
var operatorConvFetchSeq = 0;

var wargaLastNotifiedReplyCount = null;
var wargaLatestReplyTotal = 0;
var wargaOriginalDocTitle = document.title;
var wargaLastSoundAt = 0;

function isAdminOrOperatorSender(senderType) {
  var st = (senderType || '').toString().toUpperCase().trim();
  return st === 'OPERATOR' || st === 'ADMINISTRATOR' || st === 'ADMIN';
}

function isWargaChatBoxOpen() {
  var box = document.getElementById('chatBoxContainer');
  if (!box) return false;
  return !box.classList.contains('d-none') && box.style.display !== 'none';
}

function getWargaReadKey(roomId) {
  return 'wargaChatReadReplyCount_' + (roomId || '');
}

function getWargaReadReplyCount(roomId) {
  if (!roomId) return null;
  try {
    var raw = sessionStorage.getItem(getWargaReadKey(roomId));
    if (raw === null || raw === '') return null;
    var num = parseInt(raw, 10);
    return isNaN(num) ? null : num;
  } catch (e) {
    return null;
  }
}

function setWargaReadReplyCount(roomId, count) {
  if (!roomId) return;
  try {
    sessionStorage.setItem(getWargaReadKey(roomId), String(Math.max(0, parseInt(count, 10) || 0)));
  } catch (e) {}
}

function ensureWargaUnreadBadge() {
  var badge = document.getElementById('wargaChatUnreadBadge');
  if (badge) return badge;

  var widget = document.getElementById('liveChatWidget');
  if (!widget) return null;

  var chatBox = document.getElementById('chatBoxContainer');
  var triggerBtn = document.getElementById('btnOpenChat');
  if (!triggerBtn) {
    var btns = widget.querySelectorAll('button');
    for (var i = 0; i < btns.length; i++) {
      if (!chatBox || !chatBox.contains(btns[i])) {
        triggerBtn = btns[i];
        break;
      }
    }
  }
  if (!triggerBtn) return null;

  if (window.getComputedStyle(triggerBtn).position === 'static') {
    triggerBtn.style.position = 'relative';
  }
  triggerBtn.style.overflow = 'visible';

  badge = document.createElement('span');
  badge.id = 'wargaChatUnreadBadge';
  badge.className = 'position-absolute top-0 start-100 translate-middle badge rounded-pill bg-danger border border-light shadow-sm d-none';
  badge.style.fontSize = '0.72rem';
  badge.style.zIndex = '1060';
  badge.innerText = '0';
  triggerBtn.appendChild(badge);
  return badge;
}

function updateWargaUnreadUI(unreadCount) {
  var count = parseInt(unreadCount, 10) || 0;
  var badge = ensureWargaUnreadBadge();

  if (badge) {
    if (count > 0) {
      badge.innerText = count > 99 ? '99+' : String(count);
      badge.classList.remove('d-none');
    } else {
      badge.innerText = '0';
      badge.classList.add('d-none');
    }
  }

  if (count > 0) {
    document.title = '(' + count + ') Balasan Live Chat — ' + wargaOriginalDocTitle;
  } else if (document.title !== wargaOriginalDocTitle) {
    document.title = wargaOriginalDocTitle;
  }
}

function clearWargaUnreadNotif() {
  if (wargaRoomId) {
    setWargaReadReplyCount(wargaRoomId, wargaLatestReplyTotal);
    wargaLastNotifiedReplyCount = wargaLatestReplyTotal;
  }
  updateWargaUnreadUI(0);
}

function playWargaReplySound() {
  var now = Date.now();
  if ((now - wargaLastSoundAt) < 2500) return;

  var playNotes = function(ctx) {
    if (!ctx || ctx.state !== 'running') return;
    try {
      wargaLastSoundAt = Date.now();
      var t0 = ctx.currentTime;
      var notes = [
        { freq: 784,  start: t0,        dur: 0.14, peak: 0.18 },
        { freq: 1046, start: t0 + 0.13, dur: 0.24, peak: 0.20 }
      ];
      notes.forEach(function(n) {
        var osc = ctx.createOscillator();
        var gain = ctx.createGain();
        osc.type = 'sine';
        osc.frequency.setValueAtTime(n.freq, n.start);
        gain.gain.setValueAtTime(0.0001, n.start);
        gain.gain.exponentialRampToValueAtTime(n.peak, n.start + 0.02);
        gain.gain.exponentialRampToValueAtTime(0.0001, n.start + n.dur);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(n.start);
        osc.stop(n.start + n.dur + 0.02);
      });
    } catch (e) {}
  };

  var ctx = initChatAudioContext();
  if (!ctx) return;
  if (ctx.state === 'running') {
    playNotes(ctx);
  } else if (ctx.state === 'suspended' && typeof ctx.resume === 'function') {
    ctx.resume().then(function() { playNotes(ctx); }).catch(function() {});
  }
}

function showWargaReplyToast(latestReply) {
  if (typeof Swal === 'undefined' || !latestReply) return;
  if (Swal.isVisible()) return;

  var stUpper = (latestReply.senderType || '').toString().toUpperCase().trim();
  var roleLabel = (stUpper === 'ADMINISTRATOR' || stUpper === 'ADMIN') ? 'Administrator' : 'Operator';
  var pengirim = latestReply.nama ? (latestReply.nama + ' (' + roleLabel + ')') : roleLabel;
  var isi = (latestReply.pesan || '').toString().trim();
  if (isi.length > 90) isi = isi.substring(0, 90) + '...';

  Swal.fire({
    toast: true,
    position: 'top-end',
    icon: 'info',
    title: 'Balasan Live Chat Baru',
    html:
      '<div class="small text-start" style="line-height:1.35;">' +
        '<div class="fw-bold text-primary">' + escapeHtml(pengirim) + '</div>' +
        '<div class="text-dark mt-1">' + escapeHtml(isi) + '</div>' +
        '<div class="text-muted mt-1" style="font-size:0.72rem;">Klik notifikasi ini untuk membuka chat</div>' +
      '</div>',
    showConfirmButton: false,
    showCloseButton: true,
    timer: 7000,
    timerProgressBar: true,
    didOpen: function(toastEl) {
      toastEl.style.cursor = 'pointer';
      toastEl.addEventListener('click', function(ev) {
        if (ev.target && ev.target.closest('.swal2-close')) return;
        Swal.close();
        if (!isWargaChatBoxOpen()) {
          toggleChatBox();
        }
      });
    }
  });
}

function initWargaBackgroundNotif() {
  var viewPub = document.getElementById('viewPublic');
  if (viewPub && viewPub.classList.contains('d-none')) return;

  var savedRoom = sessionStorage.getItem('wargaChatRoomId');
  var savedNama = sessionStorage.getItem('wargaChatNama');
  var savedDate = sessionStorage.getItem('wargaChatDate');
  var todayStr = getTodayWIBString();

  if (savedDate && savedDate !== todayStr) {
    sessionStorage.removeItem('wargaChatRoomId');
    sessionStorage.removeItem('wargaChatNama');
    sessionStorage.removeItem('wargaChatDate');
    if (savedRoom) sessionStorage.removeItem(getWargaReadKey(savedRoom));
    wargaRoomId = null;
    wargaWelcomeNama = '';
    wargaLastNotifiedReplyCount = null;
    wargaLatestReplyTotal = 0;
    updateWargaUnreadUI(0);
    stopWargaPolling();
    return;
  }

  if (savedRoom && savedNama) {
    wargaRoomId = savedRoom;
    wargaWelcomeNama = savedNama;
    ensureWargaUnreadBadge();
    startWargaPolling(!isWargaChatBoxOpen());
  }
}

function unlockWargaChatUI() {
  var inputMsg = document.getElementById('chatInputWargaMsg');
  var btnKirim = document.getElementById('btnKirimWargaMsg');
  var inputGroup = document.getElementById('chatInputGroupWarga');
  var lockedAlert = document.getElementById('chatLockedAlert');

  if (inputMsg) {
    inputMsg.disabled = false;
    inputMsg.value = '';
  }
  if (btnKirim) btnKirim.disabled = false;
  if (inputGroup) inputGroup.classList.remove('d-none');
  if (lockedAlert) lockedAlert.classList.add('d-none');
}

function toggleChatBox() {
  var box = document.getElementById('chatBoxContainer');
  if (!box) return;

  var isHidden = box.classList.contains('d-none') || box.style.display === 'none';

  if (isHidden) {
    box.classList.remove('d-none');
    box.style.display = 'block';

    var savedRoom = sessionStorage.getItem('wargaChatRoomId');
    var savedNama = sessionStorage.getItem('wargaChatNama');
    var savedDate = sessionStorage.getItem('wargaChatDate');
    var todayStr = getTodayWIBString();

    if (savedDate && savedDate !== todayStr) {
      sessionStorage.removeItem('wargaChatRoomId');
      sessionStorage.removeItem('wargaChatNama');
      sessionStorage.removeItem('wargaChatDate');
      if (savedRoom) sessionStorage.removeItem(getWargaReadKey(savedRoom));
      savedRoom = null;
      savedNama = null;
      wargaRoomId = null;
      wargaWelcomeNama = '';
      wargaLastNotifiedReplyCount = null;
      wargaLatestReplyTotal = 0;
      stopWargaPolling();
      updateWargaUnreadUI(0);
      var msgAreaReset = document.getElementById('chatMessagesArea');
      if (msgAreaReset) msgAreaReset.innerHTML = '';
      unlockWargaChatUI();
    }

    if (savedRoom && savedNama) {
      wargaRoomId = savedRoom;
      wargaWelcomeNama = savedNama;
      document.getElementById('chatRegisterStep').classList.add('d-none');
      document.getElementById('chatConversationStep').classList.remove('d-none');
      var btnEnd = document.getElementById('btnEndChatWarga');
      if (btnEnd) btnEnd.classList.remove('d-none');
      clearWargaUnreadNotif();
      startWargaPolling(false);
    } else {
      wargaRoomId = null;
      stopWargaPolling();
      unlockWargaChatUI();
      document.getElementById('chatRegisterStep').classList.remove('d-none');
      document.getElementById('chatConversationStep').classList.add('d-none');
      var btnEnd2 = document.getElementById('btnEndChatWarga');
      if (btnEnd2) btnEnd2.classList.add('d-none');
    }

    var statusEl = document.getElementById('chatStatusText');
    if (statusEl) statusEl.innerText = 'Memeriksa jam kerja...';

    google.script.run
      .withSuccessHandler(function(res) {
        var closedAlert = document.getElementById('chatClosedAlert');
        if (res && res.isOpen) {
          if (statusEl) statusEl.innerText = 'Online (Jam Kerja)';
          if (closedAlert) closedAlert.classList.add('d-none');
        } else {
          if (statusEl) statusEl.innerText = 'Offline (Luar Jam Kerja)';
          if (closedAlert) closedAlert.classList.remove('d-none');
        }
      })
      .withFailureHandler(function() {
        if (statusEl) statusEl.innerText = 'Status jam kerja tidak tersedia';
      })
      .checkJamKerjaLiveChat();

  } else {
    box.classList.add('d-none');
    box.style.display = 'none';

    var lockedAlert = document.getElementById('chatLockedAlert');
    var isLocked = lockedAlert && !lockedAlert.classList.contains('d-none');
    if (wargaRoomId && !isLocked) {
      startWargaPolling(true);
    } else {
      stopWargaPolling();
    }
  }
}

function startWargaChat() {
  var namaEl = document.getElementById('chatWargaNama');
  var nama = namaEl ? namaEl.value.trim() : '';

  if (!nama) {
    Swal.fire('Perhatian', 'Silakan masukkan nama Anda.', 'warning');
    return;
  }

  wargaRoomId = generateSecureRoomId();
  wargaWelcomeNama = nama;
  sessionStorage.setItem('wargaChatRoomId', wargaRoomId);
  sessionStorage.setItem('wargaChatNama', nama);
  sessionStorage.setItem('wargaChatDate', getTodayWIBString());
  setWargaReadReplyCount(wargaRoomId, 0);
  wargaLastNotifiedReplyCount = 0;
  wargaLatestReplyTotal = 0;
  updateWargaUnreadUI(0);

  unlockWargaChatUI();
  var areaEl = document.getElementById('chatMessagesArea');
  if (areaEl) areaEl.innerHTML = '';

  document.getElementById('chatRegisterStep').classList.add('d-none');
  document.getElementById('chatConversationStep').classList.remove('d-none');
  var btnEnd = document.getElementById('btnEndChatWarga');
  if (btnEnd) btnEnd.classList.remove('d-none');

  renderWargaMessageBubble('Sistem', 'Halo ' + nama + ', silakan sampaikan pertanyaan atau kendala Anda. Operator kami akan segera membalas.', false);
  startWargaPolling(false);
}

function sendWargaMessage() {
  if (!wargaRoomId || isWargaMsgSending) return;
  var inputEl = document.getElementById('chatInputWargaMsg');
  var btnKirim = document.getElementById('btnKirimWargaMsg');
  var pesan = inputEl ? inputEl.value.trim() : '';
  var nama = sessionStorage.getItem('wargaChatNama') || wargaWelcomeNama || 'Warga';

  if (!pesan) return;
  isWargaMsgSending = true;
  if (inputEl) {
    inputEl.value = '';
    inputEl.disabled = true;
  }
  if (btnKirim) btnKirim.disabled = true;

  var targetRoom = wargaRoomId;
  google.script.run
    .withSuccessHandler(function(res) {
      isWargaMsgSending = false;
      if (targetRoom !== wargaRoomId) return;
      if (inputEl) inputEl.disabled = false;
      if (btnKirim) btnKirim.disabled = false;

      if (!res || !res.success) {
        if (inputEl && !inputEl.value) inputEl.value = pesan;
        Swal.fire('Info', (res && res.message) || 'Gagal mengirim pesan', 'warning');
      } else {
        loadWargaChatMessages(true);
        if (inputEl) inputEl.focus();
      }
    })
    .withFailureHandler(function(err) {
      isWargaMsgSending = false;
      if (targetRoom !== wargaRoomId) return;
      if (inputEl) {
        inputEl.disabled = false;
        if (!inputEl.value) inputEl.value = pesan;
      }
      if (btnKirim) btnKirim.disabled = false;
      Swal.fire('Error', err.toString(), 'error');
    })
    .sendChatMessage(targetRoom, 'WARGA', nama, pesan, null);
}

function loadWargaChatMessages(force) {
  if (!wargaRoomId) return;

  var viewPub = document.getElementById('viewPublic');
  if (viewPub && viewPub.classList.contains('d-none')) {
    stopWargaPolling();
    return;
  }

  if (!force && isWargaChatFetching) return;

  isWargaChatFetching = true;
  var targetRoom = wargaRoomId;
  var reqSeq = ++wargaChatFetchSeq;

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqSeq === wargaChatFetchSeq) isWargaChatFetching = false;
      if (reqSeq !== wargaChatFetchSeq || targetRoom !== wargaRoomId || !res || !res.success) return;

      var msgs = res.messages || [];

      var adminReplies = msgs.filter(function(m) {
        return isAdminOrOperatorSender(m.senderType);
      });
      var totalReplies = adminReplies.length;
      wargaLatestReplyTotal = totalReplies;

      var storedRead = getWargaReadReplyCount(targetRoom);
      var boxOpen = isWargaChatBoxOpen();

      if (storedRead === null) {
        storedRead = totalReplies;
        setWargaReadReplyCount(targetRoom, storedRead);
      }
      if (wargaLastNotifiedReplyCount === null) {
        wargaLastNotifiedReplyCount = storedRead;
      }

      if (boxOpen && !document.hidden) {
        if (totalReplies > wargaLastNotifiedReplyCount) {
          playWargaReplySound();
        }
        setWargaReadReplyCount(targetRoom, totalReplies);
        wargaLastNotifiedReplyCount = totalReplies;
        updateWargaUnreadUI(0);
      } else {
        var unreadCount = Math.max(0, totalReplies - storedRead);
        updateWargaUnreadUI(unreadCount);

        if (totalReplies > wargaLastNotifiedReplyCount) {
          var latestReply = adminReplies[adminReplies.length - 1];
          playWargaReplySound();
          if (!boxOpen) {
            showWargaReplyToast(latestReply);
          }
          wargaLastNotifiedReplyCount = totalReplies;
        }
      }

      var box = document.getElementById('chatMessagesArea');
      if (box) {
        box.innerHTML = '';
        if (msgs.length === 0) {
          var wNama = wargaWelcomeNama || sessionStorage.getItem('wargaChatNama') || '';
          if (wNama) {
            renderWargaMessageBubble('Sistem', 'Halo ' + wNama + ', silakan sampaikan pertanyaan atau kendala Anda. Operator kami akan segera membalas.', false);
          } else {
            box.innerHTML = '<div class="text-muted text-center small my-auto">Tulis pesan untuk memulai obrolan</div>';
          }
        } else {
          msgs.forEach(function(m) {
            var isMe = (m.senderType === 'WARGA');
            var isSystem = (m.senderType === 'SYSTEM');

            if (isSystem) {
              box.innerHTML += `
                <div class="text-center my-2">
                  <span class="badge bg-secondary bg-opacity-75 text-white fw-normal px-2 py-1" style="font-size: 0.72rem; word-break: break-word;">
                    ${escapeHtml(m.pesan)}
                  </span>
                </div>
              `;
            } else {
              var defaultSender = ((m.senderType || '').toUpperCase().trim() === 'ADMINISTRATOR') ? 'Administrator' : 'Operator';
              renderWargaMessageBubble(isMe ? 'Saya' : (m.nama || defaultSender), m.pesan, isMe, m.waktu);
            }
          });
          box.scrollTop = box.scrollHeight;
        }
      }

      if (res.isClosed) {
        lockWargaChatUI();
      }
    })
    .withFailureHandler(function() {
      if (reqSeq === wargaChatFetchSeq) isWargaChatFetching = false;
    })
    .getChatMessagesByRoom(targetRoom, false, null);
}

function lockWargaChatUI() {
  stopWargaPolling();

  var inputMsg = document.getElementById('chatInputWargaMsg');
  var btnKirim = document.getElementById('btnKirimWargaMsg');
  var inputGroup = document.getElementById('chatInputGroupWarga');
  var lockedAlert = document.getElementById('chatLockedAlert');
  var btnEnd = document.getElementById('btnEndChatWarga');

  if (inputMsg) inputMsg.disabled = true;
  if (btnKirim) btnKirim.disabled = true;
  if (inputGroup) inputGroup.classList.add('d-none');
  if (lockedAlert) lockedAlert.classList.remove('d-none');
  if (btnEnd) btnEnd.classList.add('d-none');
}

function resetWargaChatBaru() {
  var oldRoom = wargaRoomId || sessionStorage.getItem('wargaChatRoomId');
  if (oldRoom) sessionStorage.removeItem(getWargaReadKey(oldRoom));

  sessionStorage.removeItem('wargaChatRoomId');
  sessionStorage.removeItem('wargaChatNama');
  sessionStorage.removeItem('wargaChatDate');
  wargaRoomId = null;
  wargaWelcomeNama = '';
  wargaLastNotifiedReplyCount = null;
  wargaLatestReplyTotal = 0;
  stopWargaPolling();
  updateWargaUnreadUI(0);

  document.getElementById('chatMessagesArea').innerHTML = '';
  document.getElementById('chatConversationStep').classList.add('d-none');
  document.getElementById('chatRegisterStep').classList.remove('d-none');

  unlockWargaChatUI();

  var namaInput = document.getElementById('chatWargaNama');
  if (namaInput) {
    namaInput.value = '';
    namaInput.focus();
  }
}

function confirmEndWargaChat() {
  if (!wargaRoomId) return;

  Swal.fire({
    title: 'Akhiri Percakapan?',
    text: 'Sesi chat ini akan ditutup. Anda harus mengisi nama kembali jika ingin memulai pertanyaan baru.',
    icon: 'question',
    showCancelButton: true,
    confirmButtonColor: '#dc3545',
    confirmButtonText: 'Ya, Akhiri Sesi',
    cancelButtonText: 'Batal'
  }).then(function(result) {
    if (result.isConfirmed) {
      var closingRoomId = wargaRoomId;
      stopWargaPolling();

      google.script.run
        .withSuccessHandler(function(res) {
          if (res && res.success === false) {
            if (wargaRoomId === closingRoomId) startWargaPolling(!isWargaChatBoxOpen());
            Swal.fire('Gagal', res.message || 'Gagal mengakhiri sesi percakapan.', 'error');
            return;
          }
          if (closingRoomId) sessionStorage.removeItem(getWargaReadKey(closingRoomId));
          sessionStorage.removeItem('wargaChatRoomId');
          sessionStorage.removeItem('wargaChatNama');
          sessionStorage.removeItem('wargaChatDate');
          wargaRoomId = null;
          wargaWelcomeNama = '';
          wargaLastNotifiedReplyCount = null;
          wargaLatestReplyTotal = 0;
          updateWargaUnreadUI(0);

          document.getElementById('chatMessagesArea').innerHTML = '';
          document.getElementById('chatConversationStep').classList.add('d-none');
          document.getElementById('chatRegisterStep').classList.remove('d-none');

          var btnEnd = document.getElementById('btnEndChatWarga');
          if (btnEnd) btnEnd.classList.add('d-none');

          var namaInput = document.getElementById('chatWargaNama');
          if (namaInput) namaInput.value = '';

          Swal.fire('Selesai', 'Terima kasih, sesi percakapan telah selesai.', 'success');
        })
        .withFailureHandler(function(err) {
          if (wargaRoomId === closingRoomId) startWargaPolling(!isWargaChatBoxOpen());
          Swal.fire('Error', err.toString(), 'error');
        })
        .endLiveChatSession(closingRoomId, 'WARGA', null);
    }
  });
}

function renderWargaMessageBubble(sender, text, isMe, time) {
  var box = document.getElementById('chatMessagesArea');
  if (!box) return;

  var align = isMe ? 'align-self-end text-end' : 'align-self-start text-start';
  var bg = isMe ? 'bg-primary text-white' : 'bg-white text-dark border';
  var t = time || new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });

  var html = `
    <div class="${align}" style="max-width: 82%;">
      <div class="p-2 rounded-3 ${bg} shadow-sm" style="word-break: break-word;">
        <div style="font-size: 0.72rem; font-weight: bold; opacity: 0.85;">${escapeHtml(sender)}</div>
        <div>${escapeHtml(text)}</div>
        <div style="font-size: 0.65rem; opacity: 0.75; margin-top: 2px;">${escapeHtml(t)}</div>
      </div>
    </div>
  `;
  box.innerHTML += html;
  box.scrollTop = box.scrollHeight;
}

function startWargaPolling(isBackground) {
  loadWargaChatMessages(true);
  if (wargaPollingTimer) clearInterval(wargaPollingTimer);
  var intervalMs = isBackground ? 8000 : 5000;
  wargaPollingTimer = setInterval(function() {
    loadWargaChatMessages(false);
  }, intervalMs);
}

function stopWargaPolling() {
  if (wargaPollingTimer) {
    clearInterval(wargaPollingTimer);
    wargaPollingTimer = null;
  }
}


// --- SISI OPERATOR / ADMIN PANEL ---
function updateLiveChatToggleUI(isEnabled) {
  var toggleEl = document.getElementById('toggleLiveChatAdmin');
  var labelEl = document.getElementById('labelLiveChatAdmin');
  if (toggleEl) toggleEl.checked = !!isEnabled;
  if (labelEl) {
    labelEl.innerText = isEnabled ? 'Chat: ON' : 'Chat: OFF';
    labelEl.className = 'form-check-label mb-0 text-nowrap' + (isEnabled ? '' : ' is-off');
  }
}

function handleToggleLiveChat(checkboxEl) {
  if (!currentToken) return;
  var targetState = checkboxEl.checked;
  var actionText = targetState ? 'MENGAKTIFKAN' : 'MENONAKTIFKAN';

  Swal.fire({
    title: (targetState ? 'Aktifkan' : 'Nonaktifkan') + ' Live Chat?',
    text: 'Anda akan ' + actionText + ' fitur Live Chat pada halaman publik masyarakat.',
    icon: 'question',
    showCancelButton: true,
    confirmButtonText: 'Ya, ' + (targetState ? 'Aktifkan' : 'Nonaktifkan'),
    cancelButtonText: 'Batal',
    confirmButtonColor: targetState ? '#198754' : '#dc3545'
  }).then(function(result) {
    if (!result.isConfirmed) {
      checkboxEl.checked = !targetState;
      return;
    }

    var reqToken = currentToken;
    checkboxEl.disabled = true;
    google.script.run
      .withSuccessHandler(function(res) {
        checkboxEl.disabled = false;
        if (reqToken !== currentToken) return;
        if (res && res.success) {
          updateLiveChatToggleUI(res.enabled);
          Swal.fire({
            toast: true,
            position: 'top-end',
            icon: 'success',
            title: res.message,
            showConfirmButton: false,
            timer: 2500
          });
        } else {
          checkboxEl.checked = !targetState;
          updateLiveChatToggleUI(!targetState);
          if (handleAuthFailureIfExpired_(res, reqToken)) return;
          Swal.fire('Gagal', (res && res.message) ? res.message : 'Gagal mengubah status.', 'error');
        }
      })
      .withFailureHandler(function() {
        checkboxEl.disabled = false;
        checkboxEl.checked = !targetState;
        updateLiveChatToggleUI(!targetState);
        Swal.fire('Error', 'Terjadi kesalahan koneksi ke server.', 'error');
      })
      .setLiveChatStatus(reqToken, targetState);
  });
}

function syncPublicLiveChatVisibility() {
  var viewPub = document.getElementById('viewPublic');
  if (!viewPub || viewPub.classList.contains('d-none')) return;

  try {
    google.script.run
      .withSuccessHandler(function(res) {
        var vPub = document.getElementById('viewPublic');
        if (!vPub || vPub.classList.contains('d-none')) return;

        var isEnabled = !(res && res.enabled === false);
        safeToggleDisplay('liveChatWidget', isEnabled);

        if (!isEnabled) {
          stopWargaPolling();
          updateWargaUnreadUI(0);
          var chatBox = document.getElementById('chatBoxContainer');
          if (chatBox) {
            chatBox.classList.add('d-none');
            chatBox.style.display = 'none';
          }
        } else {
          initWargaBackgroundNotif();
        }
      })
      .withFailureHandler(function() {
        var vPub = document.getElementById('viewPublic');
        if (!vPub || vPub.classList.contains('d-none')) return;
        safeToggleDisplay('liveChatWidget', true);
        initWargaBackgroundNotif();
      })
      .getLiveChatStatus();
  } catch (e) {
    var vPubCatch = document.getElementById('viewPublic');
    if (!vPubCatch || vPubCatch.classList.contains('d-none')) return;
    safeToggleDisplay('liveChatWidget', true);
    initWargaBackgroundNotif();
  }
}

// --- SUARA NOTIFIKASI LIVE CHAT (WEB AUDIO API) ---
var chatAudioCtx = null;
var chatSoundEnabled = true;
var lastUnreadChatTotal = null;
var lastConvMsgCountMap = {};
var lastChatSoundAt = 0;

try {
  if (localStorage.getItem('yanum_chat_sound') === 'OFF') {
    chatSoundEnabled = false;
  }
} catch (e) {}

function initChatAudioContext() {
  try {
    var AudioCtx = window.AudioContext || window.webkitAudioContext;
    if (!AudioCtx) return null;
    if (!chatAudioCtx) chatAudioCtx = new AudioCtx();
    if (chatAudioCtx.state === 'suspended' && typeof chatAudioCtx.resume === 'function') {
      chatAudioCtx.resume().catch(function() {});
    }
    return chatAudioCtx;
  } catch (e) {
    return null;
  }
}

['click', 'keydown', 'touchstart'].forEach(function(evtName) {
  document.addEventListener(evtName, function unlockOnce() {
    initChatAudioContext();
    document.removeEventListener(evtName, unlockOnce);
  }, { passive: true });
});

function updateChatSoundButtonUI() {
  var btn = document.getElementById('btnToggleChatSound');
  var icon = document.getElementById('iconChatSound');
  if (!btn || !icon) return;

  if (chatSoundEnabled) {
    icon.className = 'bi bi-volume-up';
    btn.classList.remove('is-muted');
    btn.title = 'Suara Notifikasi Chat: Aktif (Klik untuk bisukan)';
  } else {
    icon.className = 'bi bi-volume-mute';
    btn.classList.add('is-muted');
    btn.title = 'Suara Notifikasi Chat: Nonaktif (Klik untuk aktifkan)';
  }
}

function playChatNotifSound(forceTest) {
  if (!forceTest && !chatSoundEnabled) return;

  var now = Date.now();
  if (!forceTest && (now - lastChatSoundAt) < 2500) return;

  var playNotes = function(ctx) {
    if (!ctx || ctx.state !== 'running') return;
    try {
      lastChatSoundAt = Date.now();
      var t0 = ctx.currentTime;

      var notes = [
        { freq: 880,  start: t0,        dur: 0.16, peak: 0.22 },
        { freq: 1174, start: t0 + 0.14, dur: 0.28, peak: 0.25 }
      ];

      notes.forEach(function(n) {
        var osc = ctx.createOscillator();
        var gain = ctx.createGain();
        osc.type = 'sine';
        osc.frequency.setValueAtTime(n.freq, n.start);

        gain.gain.setValueAtTime(0.0001, n.start);
        gain.gain.exponentialRampToValueAtTime(n.peak, n.start + 0.02);
        gain.gain.exponentialRampToValueAtTime(0.0001, n.start + n.dur);

        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(n.start);
        osc.stop(n.start + n.dur + 0.02);
      });
    } catch (e) {}
  };

  var ctx = initChatAudioContext();
  if (!ctx) return;
  if (ctx.state === 'running') {
    playNotes(ctx);
  } else if (ctx.state === 'suspended' && typeof ctx.resume === 'function') {
    ctx.resume().then(function() { playNotes(ctx); }).catch(function() {});
  }
}

function toggleChatSound() {
  chatSoundEnabled = !chatSoundEnabled;
  try {
    localStorage.setItem('yanum_chat_sound', chatSoundEnabled ? 'ON' : 'OFF');
  } catch (e) {}
  updateChatSoundButtonUI();

  if (chatSoundEnabled) {
    playChatNotifSound(true);
  }
}

function openOperatorChatModal() {
  var modalEl = document.getElementById('modalOperatorChat');
  if (!modalEl) return;
  bootstrap.Modal.getOrCreateInstance(modalEl).show();

  loadOperatorRooms(true);
  if (operatorPollingTimer) clearInterval(operatorPollingTimer);
  operatorPollingTimer = setInterval(function() {
    if (document.hidden) return;
    loadOperatorRooms(false);
    if (activeOperatorRoomId) loadOperatorConversation(activeOperatorRoomId, false);
  }, 6000);
}

function closeOperatorChatModal() {
  if (operatorPollingTimer) {
    clearInterval(operatorPollingTimer);
    operatorPollingTimer = null;
  }
  activeOperatorRoomId = null;
  var titleEl = document.getElementById('operatorActiveUserTitle');
  if (titleEl) titleEl.innerHTML = 'Pilih percakapan di sebelah kiri';
  var box = document.getElementById('operatorChatArea');
  if (box) box.innerHTML = '<div class="text-center text-muted small my-auto">Pilih sesi percakapan warga di sebelah kiri untuk membalas.</div>';
  var msgInput = document.getElementById('operatorMsgInput');
  var btnSend = document.getElementById('btnOperatorSend');
  var btnEnd = document.getElementById('btnEndChatOperator');
  if (msgInput) { msgInput.disabled = true; msgInput.value = ''; }
  if (btnSend) btnSend.disabled = true;
  if (btnEnd) btnEnd.classList.add('d-none');
}

function applyOperatorRoomsResponse(res, reqToken) {
  if (!res) return;
  if (res.success === false) {
    handleAuthFailureIfExpired_(res, reqToken);
    return;
  }
  if (!res.success) return;

  var currentUnread = parseInt(res.totalUnread, 10) || 0;
  if (lastUnreadChatTotal !== null && currentUnread > lastUnreadChatTotal) {
    playChatNotifSound(false);
  }
  lastUnreadChatTotal = currentUnread;

  var badge = document.getElementById('notifPengaduanBadge');
  if (badge) {
    if (res.totalUnread > 0) {
      badge.innerText = res.totalUnread;
      badge.classList.remove('d-none');
    } else {
      badge.classList.add('d-none');
    }
  }

  var rooms = res.rooms || [];
  var roomCountEl = document.getElementById('badgeRoomCount');
  if (roomCountEl) roomCountEl.innerText = rooms.length + ' Sesi';

  var listEl = document.getElementById('operatorRoomList');
  if (!listEl) return;

  if (rooms.length === 0) {
    activeOperatorRoomId = null;
    listEl.innerHTML = '<div class="text-center text-muted small py-4">Belum ada pesan masuk</div>';
    return;
  }

  listEl.innerHTML = rooms.map(function(r) {
    var unread = r.unreadCount > 0 ? `<span class="badge bg-danger rounded-pill">${r.unreadCount}</span>` : '';
    var activeClass = (activeOperatorRoomId === r.roomId) ? 'border-primary bg-primary bg-opacity-10' : 'bg-white';
    var safeRoom = encodeJsParam(r.roomId);
    var safeNama = encodeJsParam(r.namaWarga || 'Warga');

    return `
      <div class="card mb-2 p-2 shadow-sm border ${activeClass}" style="cursor: pointer;" onclick="selectOperatorRoom(decodeURIComponent('${safeRoom}'), decodeURIComponent('${safeNama}'))">
        <div class="d-flex justify-content-between align-items-center">
          <strong class="text-truncate text-navy">${escapeHtml(r.namaWarga)}</strong>
          <small class="text-muted" style="font-size: 0.7rem;">${escapeHtml(r.lastTime)}</small>
        </div>
        <div class="d-flex justify-content-between align-items-center mt-1">
          <small class="text-muted text-truncate" style="max-width: 140px;">${escapeHtml(r.lastMsg)}</small>
          ${unread}
        </div>
      </div>
    `;
  }).join('');
}

function loadOperatorRooms(force) {
  if (!currentToken) return;
  if (!force && isOperatorRoomsFetching) return;
  isOperatorRoomsFetching = true;
  var reqToken = currentToken;

  google.script.run
    .withSuccessHandler(function(res) {
      isOperatorRoomsFetching = false;
      if (reqToken !== currentToken) return;
      applyOperatorRoomsResponse(res, reqToken);
    })
    .withFailureHandler(function() {
      isOperatorRoomsFetching = false;
    })
    .getActiveChatRooms(reqToken);
}

function selectOperatorRoom(roomId, namaWarga) {
  activeOperatorRoomId = roomId;

  var titleEl = document.getElementById('operatorActiveUserTitle');
  if (titleEl) titleEl.innerHTML = `<i class="bi bi-person-fill me-1 text-primary"></i> Sedang berbicara dengan: <b>${escapeHtml(namaWarga)}</b>`;

  var box = document.getElementById('operatorChatArea');
  if (box) box.innerHTML = '<div class="text-center text-muted small my-auto"><span class="spinner-border spinner-border-sm me-2"></span>Memuat percakapan...</div>';

  var btnEnd = document.getElementById('btnEndChatOperator');
  if (btnEnd) btnEnd.classList.add('d-none');

  var msgInput = document.getElementById('operatorMsgInput');
  var btnSend = document.getElementById('btnOperatorSend');
  if (msgInput) msgInput.disabled = true;
  if (btnSend) btnSend.disabled = true;

  loadOperatorConversation(roomId, true);
}

function loadOperatorConversation(roomId, force) {
  if (!roomId || !currentToken) return;
  if (!force && isOperatorConvFetching) return;
  isOperatorConvFetching = true;

  var reqToken = currentToken;
  var reqSeq = ++operatorConvFetchSeq;

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqSeq === operatorConvFetchSeq) isOperatorConvFetching = false;
      if (reqToken !== currentToken || reqSeq !== operatorConvFetchSeq || roomId !== activeOperatorRoomId) return;
      if (!res || !res.success) {
        handleAuthFailureIfExpired_(res, reqToken);
        return;
      }

      var box = document.getElementById('operatorChatArea');
      if (!box) return;

      var msgInput = document.getElementById('operatorMsgInput');
      var btnSend = document.getElementById('btnOperatorSend');
      var btnEnd = document.getElementById('btnEndChatOperator');

      if (res.isClosed) {
        if (msgInput) msgInput.disabled = true;
        if (btnSend) btnSend.disabled = true;
        if (btnEnd) btnEnd.classList.add('d-none');
      } else {
        if (msgInput && !isOperatorMsgSending) msgInput.disabled = false;
        if (btnSend && !isOperatorMsgSending) btnSend.disabled = false;
        if (btnEnd) btnEnd.classList.remove('d-none');
      }

      var msgList = res.messages || [];
      var prevCount = lastConvMsgCountMap[roomId];
      if (prevCount !== undefined && msgList.length > prevCount) {
        var latestMsg = msgList[msgList.length - 1];
        if (latestMsg && latestMsg.senderType === 'WARGA') {
          playChatNotifSound(false);
        }
      }
      lastConvMsgCountMap[roomId] = msgList.length;

      if (!res.messages || res.messages.length === 0) {
        box.innerHTML = '<div class="text-center text-muted small my-auto">Belum ada percakapan pada sesi ini</div>';
        return;
      }

      var html = '';
      res.messages.forEach(function(m) {
        var isMe = isAdminOrOperatorSender(m.senderType);
        var isSystem = (m.senderType === 'SYSTEM');

        if (isSystem) {
          html += `
            <div class="text-center my-2">
              <span class="badge bg-secondary bg-opacity-75 text-white fw-normal px-2 py-1" style="font-size: 0.72rem;">
                <i class="bi bi-info-circle me-1"></i>${escapeHtml(m.pesan)}
              </span>
            </div>
          `;
        } else {
          var align = isMe ? 'align-self-end text-end' : 'align-self-start text-start';
          var bg = isMe ? 'bg-primary text-white' : 'bg-white text-dark border';
          var stUpper = (m.senderType || '').toString().toUpperCase().trim();
          var staffTitle = (stUpper === 'ADMINISTRATOR' || stUpper === 'ADMIN') ? 'Administrator' : 'Operator';
          var senderLabel = isMe ? (m.nama ? m.nama + ' (' + staffTitle + ')' : 'Saya (' + staffTitle + ')') : (m.nama || 'Warga');

          html += `
            <div class="${align}" style="max-width: 75%; min-width: 140px;">
              <div class="p-2 px-3 rounded-3 ${bg} shadow-sm" style="word-break: break-word;">
                <div class="fw-bold mb-1" style="font-size: 0.72rem; opacity: 0.85;">${escapeHtml(senderLabel)}</div>
                <div style="font-size: 0.85rem; line-height: 1.35;">${escapeHtml(m.pesan)}</div>
                <div class="text-end" style="font-size: 0.65rem; opacity: 0.75; margin-top: 3px;">${escapeHtml(m.waktu)}</div>
              </div>
            </div>
          `;
        }
      });

      box.innerHTML = html;
      box.scrollTop = box.scrollHeight;
    })
    .withFailureHandler(function() {
      if (reqSeq === operatorConvFetchSeq) isOperatorConvFetching = false;
    })
    .getChatMessagesByRoom(roomId, true, reqToken);
}

function sendOperatorMessage() {
  if (!currentToken || !activeOperatorRoomId || isOperatorMsgSending) return;
  var inputEl = document.getElementById('operatorMsgInput');
  var btnSend = document.getElementById('btnOperatorSend');
  var pesan = inputEl ? inputEl.value.trim() : '';

  if (!pesan) return;
  var targetRoomId = activeOperatorRoomId;
  var reqToken = currentToken;
  isOperatorMsgSending = true;

  if (inputEl) {
    inputEl.value = '';
    inputEl.disabled = true;
  }
  if (btnSend) btnSend.disabled = true;

  google.script.run
    .withSuccessHandler(function(res) {
      isOperatorMsgSending = false;
      if (reqToken !== currentToken) return;
      if (targetRoomId === activeOperatorRoomId) {
        if (inputEl) inputEl.disabled = false;
        if (btnSend) btnSend.disabled = false;
      }

      if (!res || !res.success) {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        if (targetRoomId === activeOperatorRoomId && inputEl && !inputEl.value) {
          inputEl.value = pesan;
        }
        Swal.fire('Error', (res && res.message) || 'Gagal membalas pesan.', 'error');
      } else {
        if (targetRoomId === activeOperatorRoomId) {
          loadOperatorConversation(targetRoomId, true);
          if (inputEl) inputEl.focus();
        }
      }
    })
    .withFailureHandler(function(err) {
      isOperatorMsgSending = false;
      if (reqToken !== currentToken) return;
      if (targetRoomId === activeOperatorRoomId) {
        if (inputEl) {
          inputEl.disabled = false;
          if (!inputEl.value) inputEl.value = pesan;
        }
        if (btnSend) btnSend.disabled = false;
      }
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .sendChatMessage(targetRoomId, 'OPERATOR', 'Operator', pesan, reqToken);
}

function confirmEndOperatorChat() {
  if (!activeOperatorRoomId || !currentToken) return;

  var targetRoomId = activeOperatorRoomId;
  Swal.fire({
    title: 'Tutup Sesi Obrolan Ini?',
    text: 'Sesi warga ini akan ditandai berakhir di riwayat percakapan.',
    icon: 'warning',
    showCancelButton: true,
    confirmButtonColor: '#dc3545',
    confirmButtonText: 'Ya, Tutup Sesi',
    cancelButtonText: 'Batal'
  }).then(function(result) {
    if (result.isConfirmed) {
      var reqToken = currentToken;
      google.script.run
        .withSuccessHandler(function(res) {
          if (reqToken !== currentToken) return;
          if (res && res.success === false) {
            if (handleAuthFailureIfExpired_(res, reqToken)) return;
            Swal.fire('Gagal', res.message || 'Gagal mengakhiri sesi chat.', 'error');
            return;
          }

          Swal.fire('Ditutup', 'Sesi chat telah berhasil diakhiri.', 'success');

          if (targetRoomId === activeOperatorRoomId) {
            var msgInput = document.getElementById('operatorMsgInput');
            var btnSend = document.getElementById('btnOperatorSend');
            var btnEnd = document.getElementById('btnEndChatOperator');
            if (msgInput) msgInput.disabled = true;
            if (btnSend) btnSend.disabled = true;
            if (btnEnd) btnEnd.classList.add('d-none');
            loadOperatorConversation(targetRoomId, true);
          }
          loadOperatorRooms(true);
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.fire('Error Server', err.toString(), 'error');
        })
        .endLiveChatSession(targetRoomId, 'OPERATOR', reqToken);
    }
  });
}

function startNotifPolling(skipImmediate) {
  if (!skipImmediate) loadOperatorRooms(true);
  if (notifPollingInterval) clearInterval(notifPollingInterval);
  notifPollingInterval = setInterval(function() {
    if (document.hidden || operatorPollingTimer) return;
    loadOperatorRooms(false);
  }, 15000);
}

document.addEventListener('visibilitychange', function() {
  if (document.hidden) return;
  if (wargaPollingTimer && wargaRoomId) {
    loadWargaChatMessages(false);
  }
  if (operatorPollingTimer) {
    loadOperatorRooms(false);
    if (activeOperatorRoomId) loadOperatorConversation(activeOperatorRoomId, false);
  } else if (notifPollingInterval && currentToken) {
    loadOperatorRooms(false);
  }
});


// ==========================================================
// 14. AUDIT LOG AKTIVITAS (ADMIN)
// ==========================================================
function loadActivityLogs() {
  if (!currentToken) return;

  var tbody = document.getElementById('activityLogTableBody');
  if (tbody) {
    tbody.innerHTML = '<tr><td colspan="5" class="text-center text-muted py-4"><span class="spinner-border spinner-border-sm me-2"></span>Memuat log aktivitas...</td></tr>';
  }

  google.script.run
    .withSuccessHandler(function(res) {
      if (!tbody) return;
      tbody.innerHTML = '';

      if (handleAuthFailureIfExpired_(res)) return;
      if (!res || !res.success || !res.data || res.data.length === 0) {
        tbody.innerHTML = '<tr><td colspan="5" class="text-center text-muted py-4">Belum ada aktivitas tercatat untuk hari ini.</td></tr>';
        return;
      }

      tbody.innerHTML = res.data.map(function(item) {
        var badgeClass = 'bg-secondary';
        var act = (item.action || '').toUpperCase();
        if (act.indexOf('CREATE') > -1 || act.indexOf('TAMBAH') > -1) badgeClass = 'bg-success';
        else if (act.indexOf('UPDATE') > -1 || act.indexOf('EDIT') > -1) badgeClass = 'bg-primary';
        else if (act.indexOf('DELETE') > -1 || act.indexOf('HAPUS') > -1) badgeClass = 'bg-danger';
        else if (act.indexOf('LOGIN') > -1) badgeClass = 'bg-info text-dark';

        return `
          <tr>
            <td class="font-monospace small text-muted">${escapeHtml(item.waktu)}</td>
            <td class="fw-bold text-navy"><i class="bi bi-person me-1"></i>${escapeHtml(item.username)}</td>
            <td><span class="badge ${badgeClass}">${escapeHtml(item.action)}</span></td>
            <td class="font-monospace fw-semibold">${escapeHtml(item.targetId || '-')}</td>
            <td class="small text-secondary">${escapeHtml(item.details)}</td>
          </tr>
        `;
      }).join('');
    })
    .withFailureHandler(function(err) {
      if (tbody) tbody.innerHTML = '<tr><td colspan="5" class="text-center text-danger py-4">Gagal memuat: ' + escapeHtml(err.toString()) + '</td></tr>';
    })
    .getActivityLogs(currentToken);
}

function confirmClearAllLogs() {
  if (!currentToken) return;
  Swal.fire({
    title: 'Kosongkan Riwayat Log?',
    text: 'Semua catatan log aktivitas saat ini akan dibersihkan permanen.',
    icon: 'warning',
    showCancelButton: true,
    confirmButtonColor: '#dc3545',
    confirmButtonText: 'Ya, Kosongkan',
    cancelButtonText: 'Batal'
  }).then(function(result) {
    if (result.isConfirmed) {
      var reqToken = currentToken;
      showLoadingSwal_('Mengosongkan Riwayat Log...');
      google.script.run
        .withSuccessHandler(function(res) {
          if (reqToken !== currentToken) return;
          Swal.close();
          if (res && res.success) {
            Swal.fire('Berhasil', res.message, 'success');
            loadActivityLogs();
          } else {
            if (handleAuthFailureIfExpired_(res, reqToken)) return;
            Swal.fire('Gagal', (res && res.message) || 'Terjadi kesalahan.', 'error');
          }
        })
        .withFailureHandler(function(err) {
          if (reqToken !== currentToken) return;
          Swal.close();
          Swal.fire('Error', err.toString(), 'error');
        })
        .clearAllActivityLogs(reqToken);
    }
  });
}


// ==========================================================
// 14B. MODUL BACKUP & HAPUS DATA (KHUSUS ADMINISTRATOR)
// ==========================================================
var backupFilterState = {
  sheetName: '',
  startDate: '',
  endDate: '',
  totalMatched: 0,
  backedUp: false
};

function resetBackupPreviewState() {
  backupFilterState = {
    sheetName: '',
    startDate: '',
    endDate: '',
    totalMatched: 0,
    backedUp: false
  };

  var targetSheet = (document.getElementById('bkpTargetSheet') || {}).value || '';
  var statusDisp = document.getElementById('bkpStatusFilterDisplay');
  if (statusDisp) {
    statusDisp.value = (targetSheet === 'DATA_PINDAH')
      ? 'SEMUA DATA (TANPA STATUS)'
      : 'SUDAH DIAMBIL';
  }

  var btnBackup = document.getElementById('btnRunBackupExcel');
  var btnDelete = document.getElementById('btnRunDeleteBackup');
  var indicator = document.getElementById('bkpStatusIndicator');

  if (btnBackup) btnBackup.disabled = true;
  if (btnDelete) btnDelete.disabled = true;
  if (indicator) indicator.innerHTML = 'Silakan pilih tabel dan rentang tanggal, lalu klik <strong>Cek Data</strong>.';
  safeToggleDisplay('bkpPreviewCard', false);
}

function validateBackupFilterInput() {
  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  if (role !== 'ADMINISTRATOR') {
    Swal.fire('Akses Ditolak', 'Hanya Administrator yang memiliki izin pada halaman ini.', 'error');
    return null;
  }

  var sheetName = (document.getElementById('bkpTargetSheet') || {}).value || '';
  var startDate = (document.getElementById('bkpStartDate') || {}).value || '';
  var endDate = (document.getElementById('bkpEndDate') || {}).value || '';

  if (!sheetName || !startDate || !endDate) {
    Swal.fire('Validasi', 'Harap pilih tabel, tanggal pengajuan awal, dan tanggal pengajuan akhir.', 'warning');
    return null;
  }
  if (startDate > endDate) {
    Swal.fire('Validasi', 'Tanggal awal tidak boleh lebih besar dari tanggal akhir.', 'warning');
    return null;
  }
  return { sheetName: sheetName, startDate: startDate, endDate: endDate };
}

function isBackupFormSyncedWithState_() {
  var curSheet = (document.getElementById('bkpTargetSheet') || {}).value || '';
  var curStart = (document.getElementById('bkpStartDate') || {}).value || '';
  var curEnd = (document.getElementById('bkpEndDate') || {}).value || '';
  return (
    curSheet === backupFilterState.sheetName &&
    curStart === backupFilterState.startDate &&
    curEnd === backupFilterState.endDate
  );
}

function handlePreviewBackupData() {
  var input = validateBackupFilterInput();
  if (!input || !currentToken) return;

  var isPindah = (input.sheetName === 'DATA_PINDAH');
  resetBackupPreviewState();

  var reqToken = currentToken;
  showLoadingSwal_(
    'Memeriksa Data...',
    isPindah
      ? 'Mencari semua data Surat Pindah pada rentang tanggal terpilih.'
      : 'Mencari data berstatus SUDAH DIAMBIL pada rentang tanggal terpilih.'
  );

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      Swal.close();
      if (!res || !res.success) {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Gagal', (res && res.message) || 'Gagal memeriksa data.', 'error');
        return;
      }

      backupFilterState.sheetName = input.sheetName;
      backupFilterState.startDate = input.startDate;
      backupFilterState.endDate = input.endDate;
      backupFilterState.totalMatched = res.total || 0;
      backupFilterState.backedUp = false;

      var badge = document.getElementById('bkpTotalBadge');
      var tbody = document.getElementById('bkpPreviewTableBody');
      var note = document.getElementById('bkpPreviewNote');
      var indicator = document.getElementById('bkpStatusIndicator');
      var btnBackup = document.getElementById('btnRunBackupExcel');
      var btnDelete = document.getElementById('btnRunDeleteBackup');

      if (badge) badge.innerText = backupFilterState.totalMatched + ' Data Ditemukan';

      if (tbody) {
        if (backupFilterState.totalMatched === 0) {
          var emptyText = isPindah
            ? 'Tidak ada data Surat Pindah pada rentang tanggal tersebut.'
            : 'Tidak ada data berstatus SUDAH DIAMBIL pada rentang tanggal tersebut.';
          tbody.innerHTML = '<tr><td colspan="6" class="text-center text-muted py-4">' + emptyText + '</td></tr>';
        } else {
          tbody.innerHTML = (res.preview || []).map(function(row, idx) {
            return `
              <tr>
                <td class="text-center">${idx + 1}</td>
                <td class="font-monospace fw-bold text-nowrap">${escapeHtml(row.idData)}</td>
                <td class="text-nowrap">${escapeHtml(row.tglPengajuan)}</td>
                <td class="fw-semibold">${escapeHtml(row.nama)}</td>
                <td class="font-monospace">${escapeHtml(row.identitas)}</td>
                <td>${renderBadgeStatus(row.status)}</td>
              </tr>
            `;
          }).join('');
        }
      }

      if (note) {
        note.innerText = backupFilterState.totalMatched > 50
          ? 'Menampilkan 50 data pertama sebagai pratinjau dari total ' + backupFilterState.totalMatched + ' data.'
          : '';
      }

      safeToggleDisplay('bkpPreviewCard', true);

      if (backupFilterState.totalMatched > 0) {
        if (btnBackup) btnBackup.disabled = false;
        if (btnDelete) btnDelete.disabled = true;
        if (indicator) {
          indicator.innerHTML = '<span class="text-primary fw-semibold"><i class="bi bi-info-circle me-1"></i>Ditemukan ' + backupFilterState.totalMatched + ' data. Silakan klik Backup Excel terlebih dahulu.</span>';
        }
      } else {
        if (indicator) {
          indicator.innerHTML = '<span class="text-muted">Tidak ada data yang cocok dengan filter.</span>';
        }
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .previewBackupDeleteData(reqToken, input.sheetName, input.startDate, input.endDate);
}

function handleDownloadBackupExcel() {
  if (!currentToken) return;
  if (!backupFilterState.sheetName || backupFilterState.totalMatched <= 0 || !isBackupFormSyncedWithState_()) {
    Swal.fire('Perhatian', 'Filter telah berubah atau data belum diperiksa. Silakan klik Cek Data terlebih dahulu.', 'warning');
    return;
  }

  var reqToken = currentToken;
  var snapSheet = backupFilterState.sheetName;
  var snapStart = backupFilterState.startDate;
  var snapEnd = backupFilterState.endDate;

  showLoadingSwal_('Membuat File Backup Excel...', 'Sedang mengekspor ' + backupFilterState.totalMatched + ' data...');

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      Swal.close();
      if (res && res.success && res.base64) {
        var exportedTotal = parseInt(res.total, 10) || 0;
        if (exportedTotal <= 0) {
          Swal.fire('Perhatian', 'Tidak ada data yang diekspor ke file backup.', 'warning');
          return;
        }
        downloadBase64Excel(res.base64, res.mimeType, res.fileName);
        backupFilterState.totalMatched = exportedTotal;
        backupFilterState.backedUp = true;

        var badge = document.getElementById('bkpTotalBadge');
        if (badge) badge.innerText = exportedTotal + ' Data Ditemukan';

        var btnDelete = document.getElementById('btnRunDeleteBackup');
        var indicator = document.getElementById('bkpStatusIndicator');
        if (btnDelete) btnDelete.disabled = false;
        if (indicator) {
          indicator.innerHTML = '<span class="text-success fw-semibold"><i class="bi bi-check-circle-fill me-1"></i>Backup selesai (' + exportedTotal + ' data). Tombol Hapus Data sekarang aktif.</span>';
        }

        Swal.fire(
          'Backup Berhasil',
          'File backup (' + exportedTotal + ' data) telah diunduh. Periksa isi file Excel sebelum melanjutkan penghapusan.',
          'success'
        );
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Backup Gagal', (res && res.message) || 'Gagal membuat file backup.', 'error');
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .backupDataByFilterToExcel(reqToken, snapSheet, snapStart, snapEnd);
}

function handleDeleteFilteredData() {
  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  if (!currentToken || role !== 'ADMINISTRATOR') {
    Swal.fire('Akses Ditolak', 'Hanya Administrator yang memiliki izin untuk menghapus data.', 'error');
    return;
  }
  if (!backupFilterState.sheetName || backupFilterState.totalMatched <= 0 || !isBackupFormSyncedWithState_()) {
    Swal.fire('Perhatian', 'Filter tidak sesuai dengan hasil pemeriksaan terakhir. Silakan klik Cek Data dan Backup ulang.', 'warning');
    return;
  }
  if (!backupFilterState.backedUp) {
    Swal.fire('Backup Wajib Dilakukan', 'Anda wajib mengunduh file Backup Excel terlebih dahulu sebelum menghapus data.', 'warning');
    return;
  }

  var snapSheet = backupFilterState.sheetName;
  var snapStart = backupFilterState.startDate;
  var snapEnd = backupFilterState.endDate;
  var snapTotal = backupFilterState.totalMatched;

  var statusDesc = (snapSheet === 'DATA_PINDAH')
    ? 'semua status (berdasarkan tanggal pengajuan)'
    : 'berstatus <strong>SUDAH DIAMBIL</strong>';

  Swal.fire({
    title: 'Konfirmasi Hapus Permanen',
    html: `
      <div class="text-start small">
        <p class="mb-2">Anda akan menghapus permanen <strong>${snapTotal} data</strong> ${statusDesc} dari tabel <strong>${escapeHtml(snapSheet)}</strong> pada tanggal <strong>${escapeHtml(formatDisplayDate(snapStart))}</strong> s.d. <strong>${escapeHtml(formatDisplayDate(snapEnd))}</strong>.</p>
        <p class="text-danger fw-bold mb-1">Tindakan ini tidak dapat dibatalkan!</p>
        <p class="mb-0">Ketik <code>HAPUS</code> di bawah ini untuk melanjutkan:</p>
      </div>
    `,
    icon: 'warning',
    input: 'text',
    inputPlaceholder: 'Ketik HAPUS',
    showCancelButton: true,
    confirmButtonColor: '#dc3545',
    confirmButtonText: 'Ya, Hapus Permanen',
    cancelButtonText: 'Batal',
    inputValidator: function(val) {
      if ((val || '').trim().toUpperCase() !== 'HAPUS') {
        return 'Ketik kata HAPUS dengan benar untuk mengonfirmasi.';
      }
    }
  }).then(function(result) {
    if (!result.isConfirmed) return;

    var reqToken = currentToken;
    showLoadingSwal_('Memverifikasi Jumlah Data...', 'Memastikan tidak ada data baru sebelum penghapusan...');

    // Verifikasi ulang jumlah data agar data baru yang belum ter-backup tidak ikut terhapus (anti-TOCTOU)
    google.script.run
      .withSuccessHandler(function(checkRes) {
        if (reqToken !== currentToken) return;
        if (!checkRes || !checkRes.success) {
          Swal.close();
          if (handleAuthFailureIfExpired_(checkRes, reqToken)) return;
          Swal.fire('Gagal Verifikasi', (checkRes && checkRes.message) || 'Gagal memverifikasi jumlah data sebelum menghapus.', 'error');
          return;
        }

        var latestTotal = parseInt(checkRes.total, 10) || 0;
        if (latestTotal !== snapTotal) {
          Swal.close();
          backupFilterState.backedUp = false;
          backupFilterState.totalMatched = latestTotal;
          var btnDelete = document.getElementById('btnRunDeleteBackup');
          if (btnDelete) btnDelete.disabled = true;
          Swal.fire(
            'Jumlah Data Berubah',
            'Saat backup ada ' + snapTotal + ' data, sekarang ditemukan ' + latestTotal + ' data. Penghapusan dibatalkan demi keamanan — silakan lakukan Cek Data dan Backup Excel ulang.',
            'warning'
          );
          return;
        }

        showLoadingSwal_('Menghapus Data...');
        google.script.run
          .withSuccessHandler(function(res) {
            if (reqToken !== currentToken) return;
            Swal.close();
            if (res && res.success) {
              Swal.fire('Berhasil Dihapus', res.message, 'success');
              resetBackupPreviewState();
            } else {
              if (handleAuthFailureIfExpired_(res, reqToken)) return;
              Swal.fire('Gagal Menghapus', (res && res.message) || 'Terjadi kesalahan saat menghapus data.', 'error');
            }
          })
          .withFailureHandler(function(err) {
            if (reqToken !== currentToken) return;
            Swal.close();
            Swal.fire('Error Server', err.toString(), 'error');
          })
          .deleteDataByFilter(reqToken, snapSheet, snapStart, snapEnd);
      })
      .withFailureHandler(function(err) {
        if (reqToken !== currentToken) return;
        Swal.close();
        Swal.fire('Error Server', err.toString(), 'error');
      })
      .previewBackupDeleteData(reqToken, snapSheet, snapStart, snapEnd);
  });
}


// ==========================================================
// 14C. MODUL LAPORAN REKAP BULANAN, GRAFIK & CETAK PIMPINAN
// ==========================================================
var chartKelurahanInstance = null;
var chartStatusInstance = null;
var lastLaporanBulananData = null;

var NAMA_BULAN_ID = {
  '01': 'Januari', '02': 'Februari', '03': 'Maret', '04': 'April',
  '05': 'Mei', '06': 'Juni', '07': 'Juli', '08': 'Agustus',
  '09': 'September', '10': 'Oktober', '11': 'November', '12': 'Desember',
  'ALL': 'Semua Bulan (Januari - Desember)'
};

function initLaporanBulananFilters() {
  var selBulan = document.getElementById('lapFilterBulan');
  var selTahun = document.getElementById('lapFilterTahun');
  if (!selBulan || !selTahun) return;

  var now = new Date();
  var currMonth = ('0' + (now.getMonth() + 1)).slice(-2);
  var currYear = now.getFullYear().toString();

  if (!selBulan.dataset.initialized) {
    selBulan.value = currMonth;
    selBulan.dataset.initialized = '1';
  }

  if (selTahun.options.length === 0) {
    for (var y = now.getFullYear(); y >= now.getFullYear() - 3; y--) {
      var opt = document.createElement('option');
      opt.value = y.toString();
      opt.textContent = y.toString();
      selTahun.appendChild(opt);
    }
    selTahun.value = currYear;
  }
}

var laporanBulananReqSeq = 0;

function loadLaporanBulanan() {
  if (!currentToken) return;
  initLaporanBulananFilters();

  var reqSeq = ++laporanBulananReqSeq;
  var reqToken = currentToken;
  var bulan = (document.getElementById('lapFilterBulan') || {}).value || 'ALL';
  var tahun = (document.getElementById('lapFilterTahun') || {}).value || new Date().getFullYear().toString();
  var loadingEl = document.getElementById('lapBulananLoading');
  var btnCetak = document.getElementById('btnCetakLaporanBulanan');

  if (loadingEl) loadingEl.classList.remove('d-none');
  if (btnCetak) btnCetak.disabled = true;

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken || reqSeq !== laporanBulananReqSeq) return;
      if (loadingEl) loadingEl.classList.add('d-none');
      if (!res || !res.success || !res.period) {
        if (btnCetak) btnCetak.disabled = !lastLaporanBulananData;
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Gagal Memuat Laporan', (res && res.message) || 'Terjadi kesalahan.', 'error');
        return;
      }

      lastLaporanBulananData = res;
      syncLaporanYearOptions(res.availableYears || [], res.period.year || tahun);
      renderLaporanBulananUI(res);
      if (btnCetak) btnCetak.disabled = false;
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken || reqSeq !== laporanBulananReqSeq) return;
      if (loadingEl) loadingEl.classList.add('d-none');
      if (btnCetak) btnCetak.disabled = !lastLaporanBulananData;
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .getLaporanBulananDashboard(reqToken, bulan, tahun);
}

function syncLaporanYearOptions(years, selectedYear) {
  var selTahun = document.getElementById('lapFilterTahun');
  if (!selTahun || !Array.isArray(years) || !years.length) return;
  selTahun.innerHTML = years.map(function(y) {
    return '<option value="' + escapeHtml(y) + '"' + (String(y) === String(selectedYear) ? ' selected' : '') + '>' + escapeHtml(y) + '</option>';
  }).join('');
}

function renderLaporanBulananUI(res) {
  if (!res) return;
  var period = res.period || { month: 'ALL', year: new Date().getFullYear() };
  var summary = res.summary || { ktp: 0, kk: 0, kematian: 0, pindah: 0, total: 0 };
  var labelPeriode = (NAMA_BULAN_ID[period.month] || period.month) + ' ' + period.year;
  var subEl = document.getElementById('lapPeriodeSubtitle');
  if (subEl) subEl.innerText = 'Periode: ' + labelPeriode;

  var setVal = function(id, val) {
    var el = document.getElementById(id);
    if (el) el.innerText = val;
  };

  setVal('lapSumKtp', summary.ktp || 0);
  setVal('lapSumKk', summary.kk || 0);
  setVal('lapSumKematian', summary.kematian || 0);
  setVal('lapSumPindah', summary.pindah || 0);
  setVal('lapSumTotal', summary.total || 0);

  renderTabelRekapKelurahan(res);
  renderTabelRekapStatus(res);
  renderChartKelurahan(res);
  renderChartStatus(res);
}

function renderTabelRekapKelurahan(res) {
  var tbody = document.getElementById('tbodyRekapKelurahan');
  if (!tbody) return;

  var kelOrder = Array.isArray(res.kelurahanOrder) ? res.kelurahanOrder : [];
  var kelMap = res.kelurahan || {};
  var summary = res.summary || { ktp: 0, kk: 0, kematian: 0, pindah: 0, total: 0 };

  var rowsHtml = kelOrder.map(function(kel) {
    var d = kelMap[kel] || { ktp: 0, kk: 0, kematian: 0, pindah: 0, total: 0 };
    if (kel === 'LAINNYA' && d.total === 0) return '';
    return `
      <tr>
        <td class="fw-semibold">${escapeHtml(kel)}</td>
        <td class="text-center">${d.ktp}</td>
        <td class="text-center">${d.kk}</td>
        <td class="text-center">${d.kematian}</td>
        <td class="text-center">${d.pindah}</td>
        <td class="text-center fw-bold bg-light">${d.total}</td>
      </tr>
    `;
  }).join('');

  rowsHtml += `
    <tr class="table-primary fw-bold">
      <td>TOTAL KESELURUHAN</td>
      <td class="text-center">${summary.ktp || 0}</td>
      <td class="text-center">${summary.kk || 0}</td>
      <td class="text-center">${summary.kematian || 0}</td>
      <td class="text-center">${summary.pindah || 0}</td>
      <td class="text-center">${summary.total || 0}</td>
    </tr>
  `;

  tbody.innerHTML = rowsHtml;
}

function renderTabelRekapStatus(res) {
  var tbody = document.getElementById('tbodyRekapStatus');
  if (!tbody) return;

  var pKel = res.pindahPerKelurahan || {};
  var pJenis = res.pindahJenis || { datang: 0, keluar: 0, belum: 0, total: 0 };

  var rowsHtml = (res.kelurahanOrder || []).map(function(kel) {
    var d = pKel[kel] || { datang: 0, keluar: 0, belum: 0, total: 0 };
    if (kel === 'LAINNYA' && d.total === 0) return '';
    return `
      <tr>
        <td class="fw-semibold">${escapeHtml(kel)}</td>
        <td class="text-center"><span class="badge bg-info text-dark">${d.datang}</span></td>
        <td class="text-center"><span class="badge bg-warning text-dark">${d.keluar}</span></td>
        <td class="text-center fw-bold bg-light">${d.total}</td>
      </tr>
    `;
  }).join('');

  rowsHtml += `
    <tr class="table-primary fw-bold">
      <td>TOTAL SURAT PINDAH</td>
      <td class="text-center">${pJenis.datang}</td>
      <td class="text-center">${pJenis.keluar}</td>
      <td class="text-center">${pJenis.total}</td>
    </tr>
  `;

  if (pJenis.belum > 0) {
    rowsHtml += `
      <tr>
        <td colspan="4" class="small text-muted fst-italic">
          * Terdapat ${pJenis.belum} data lama surat pindah yang belum memiliki keterangan jenis kepindahan.
        </td>
      </tr>
    `;
  }

  tbody.innerHTML = rowsHtml;
}

function renderChartKelurahan(res) {
  var ctx = document.getElementById('chartSebaranKelurahan');
  if (!ctx || typeof Chart === 'undefined') return;
  if (chartKelurahanInstance) chartKelurahanInstance.destroy();

  var kelOrder = Array.isArray(res.kelurahanOrder) ? res.kelurahanOrder : [];
  var kelMap = res.kelurahan || {};
  var labels = kelOrder.filter(function(k) {
    return k !== 'LAINNYA' || (kelMap[k] && kelMap[k].total > 0);
  });

  chartKelurahanInstance = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: labels,
      datasets: [
        {
          label: 'KTP-el',
          data: labels.map(function(k) { return (kelMap[k] || {}).ktp || 0; }),
          backgroundColor: '#4472C4',
          borderRadius: 0,
          categoryPercentage: 0.55,
          barPercentage: 0.85,
          maxBarThickness: 22
        },
        {
          label: 'Kartu Keluarga',
          data: labels.map(function(k) { return (kelMap[k] || {}).kk || 0; }),
          backgroundColor: '#ED7D31',
          borderRadius: 0,
          categoryPercentage: 0.55,
          barPercentage: 0.85,
          maxBarThickness: 22
        },
        {
          label: 'Akte Kematian',
          data: labels.map(function(k) { return (kelMap[k] || {}).kematian || 0; }),
          backgroundColor: '#A5A5A5',
          borderRadius: 0,
          categoryPercentage: 0.55,
          barPercentage: 0.85,
          maxBarThickness: 22
        },
        {
          label: 'Surat Pindah',
          data: labels.map(function(k) { return (kelMap[k] || {}).pindah || 0; }),
          backgroundColor: '#FFC000',
          borderRadius: 0,
          categoryPercentage: 0.55,
          barPercentage: 0.85,
          maxBarThickness: 22
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      interaction: {
        mode: 'index',
        intersect: false
      },
      plugins: {
        legend: {
          position: 'bottom',
          labels: {
            boxWidth: 12,
            padding: 14,
            font: { size: 11 }
          }
        }
      },
      scales: {
        x: {
          stacked: false,
          grid: { display: false },
          border: { color: '#d9d9d9' },
          ticks: { font: { size: 10, weight: '600' } }
        },
        y: {
          stacked: false,
          beginAtZero: true,
          border: { display: false },
          grid: { color: '#d9d9d9' },
          ticks: { precision: 0, font: { size: 11 } }
        }
      }
    }
  });
}

function renderChartStatus(res) {
  var ctx = document.getElementById('chartRekapStatus');
  if (!ctx || typeof Chart === 'undefined') return;
  if (chartStatusInstance) chartStatusInstance.destroy();

  var pJenis = res.pindahJenis || { datang: 0, keluar: 0, belum: 0, total: 0 };
  var labels = [
    'PINDAH DATANG (' + pJenis.datang + ')',
    'PINDAH KELUAR (' + pJenis.keluar + ')'
  ];
  var values = [pJenis.datang, pJenis.keluar];
  var colors = ['#0dcaf0', '#ffc107'];

  if (pJenis.belum > 0) {
    labels.push('BELUM DIISI (' + pJenis.belum + ')');
    values.push(pJenis.belum);
    colors.push('#6c757d');
  }

  chartStatusInstance = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: labels,
      datasets: [{
        label: 'Jumlah Berkas',
        data: values,
        backgroundColor: colors,
        borderRadius: 4,
        maxBarThickness: 65
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { display: false },
        tooltip: {
          callbacks: {
            label: function(context) {
              var val = context.parsed.y || 0;
              var total = pJenis.total || 0;
              var pct = total > 0 ? ((val / total) * 100).toFixed(1) : '0.0';
              return ' ' + val + ' berkas (' + pct + '%)';
            }
          }
        }
      },
      scales: {
        x: {
          grid: { display: false },
          border: { color: '#d9d9d9' },
          ticks: { font: { size: 11, weight: '600' } }
        },
        y: {
          beginAtZero: true,
          border: { display: false },
          grid: { color: '#d9d9d9' },
          ticks: { precision: 0, font: { size: 11 } }
        }
      }
    }
  });
}

function printLaporanBulanan() {
  if (!lastLaporanBulananData) {
    Swal.fire('Perhatian', 'Data laporan belum dimuat.', 'warning');
    return;
  }

  var res = lastLaporanBulananData;
  var period = res.period || { month: 'ALL', year: new Date().getFullYear() };
  var kelMap = res.kelurahan || {};
  var kelOrder = Array.isArray(res.kelurahanOrder) ? res.kelurahanOrder : [];
  var labelPeriode = (NAMA_BULAN_ID[period.month] || period.month) + ' ' + period.year;
  var tglCetak = new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'long', year: 'numeric' });
  var pencetak = (currentUser && currentUser.nama) ? currentUser.nama : 'Administrator';

  var kelRows = kelOrder.map(function(kel, idx) {
    var d = kelMap[kel] || { ktp: 0, kk: 0, kematian: 0, pindah: 0, total: 0 };
    if (kel === 'LAINNYA' && d.total === 0) return '';
    return `
      <tr>
        <td style="text-align:center;">${idx + 1}</td>
        <td>${escapeHtml(kel)}</td>
        <td style="text-align:center;">${d.ktp}</td>
        <td style="text-align:center;">${d.kk}</td>
        <td style="text-align:center;">${d.kematian}</td>
        <td style="text-align:center;">${d.pindah}</td>
        <td style="text-align:center; font-weight:bold;">${d.total}</td>
      </tr>
    `;
  }).join('');

  var pKel = res.pindahPerKelurahan || {};
  var pJenis = res.pindahJenis || { datang: 0, keluar: 0, belum: 0, total: 0 };
  var pNo = 0;
  var pindahRows = (res.kelurahanOrder || []).map(function(kel) {
    var d = pKel[kel] || { datang: 0, keluar: 0, belum: 0, total: 0 };
    if (kel === 'LAINNYA' && d.total === 0) return '';
    pNo++;
    return `
      <tr>
        <td style="text-align:center;">${pNo}</td>
        <td>${escapeHtml(kel)}</td>
        <td style="text-align:center;">${d.datang}</td>
        <td style="text-align:center;">${d.keluar}</td>
        <td style="text-align:center; font-weight:bold;">${d.total}</td>
      </tr>
    `;
  }).join('');

  var logoBatamSvg = `
    <svg xmlns="http://www.w3.org/2000/svg" width="50" height="60" viewBox="244 0 536 724" style="filter: drop-shadow(0 2px 4px rgba(0,0,0,0.35));">
      <defs>
        <linearGradient id="green" x2="0" y2="1"><stop stop-color="#00ad38"/><stop offset="1" stop-color="#009b31"/></linearGradient>
        <linearGradient id="gold" x2="0" y2="1"><stop stop-color="#ffb14e"/><stop offset="1" stop-color="#ed8b35"/></linearGradient>
        <pattern id="waves" width="42" height="12" patternUnits="userSpaceOnUse"><path d="M-10 6 Q0 -2 10 6 T30 6 T50 6" fill="none" stroke="white" stroke-width="3"/></pattern>
        <g id="chainH"><rect x="0" y="0" width="55" height="34" rx="17" fill="none" stroke="#202020" stroke-width="9"/><rect x="0" y="0" width="55" height="34" rx="17" fill="none" stroke="url(#gold)" stroke-width="7"/></g>
        <g id="chainV"><rect x="0" y="0" width="34" height="55" rx="17" fill="none" stroke="#202020" stroke-width="9"/><rect x="0" y="0" width="34" height="55" rx="17" fill="none" stroke="url(#gold)" stroke-width="7"/></g>
      </defs>
      <path d="M249 0 H776 V469 C776 601 660 719 513 723 C366 719 249 601 249 469 Z" fill="#111" stroke="#555" stroke-width="2"/>
      <path d="M254 6 H770 V469 C770 597 657 713 513 717 C369 713 255 597 255 469 Z" fill="url(#green)" stroke="#080808" stroke-width="3"/>
      <g><use href="#chainH" x="276" y="27"/><use href="#chainH" x="322" y="27"/><use href="#chainH" x="366" y="27"/><use href="#chainH" x="411" y="27"/><use href="#chainH" x="454" y="27"/><use href="#chainH" x="497" y="27"/><use href="#chainH" x="539" y="27"/><use href="#chainH" x="582" y="27"/><use href="#chainH" x="625" y="27"/><use href="#chainH" x="668" y="27"/><use href="#chainH" x="711" y="27"/></g>
      <g><use href="#chainV" x="274" y="48"/><use href="#chainV" x="274" y="103"/><use href="#chainV" x="274" y="158"/><use href="#chainV" x="274" y="213"/><use href="#chainV" x="274" y="268"/><use href="#chainV" x="274" y="323"/><use href="#chainV" x="274" y="378"/><use href="#chainV" x="274" y="433"/><use href="#chainV" x="718" y="48"/><use href="#chainV" x="718" y="103"/><use href="#chainV" x="718" y="158"/><use href="#chainV" x="718" y="213"/><use href="#chainV" x="718" y="268"/><use href="#chainV" x="718" y="323"/><use href="#chainV" x="718" y="378"/><use href="#chainV" x="718" y="433"/></g>
      <g fill="none" stroke-linecap="round"><path d="M284 480 Q291 585 383 646 Q512 713 644 648 Q729 600 742 478" stroke="#222" stroke-width="12"/><path d="M284 480 Q291 585 383 646 Q512 713 644 648 Q729 600 742 478" stroke="#ee993c" stroke-width="7" stroke-dasharray="34 13"/></g>
      <path d="M513 81 L525 110 L555 110 L530 128 L540 158 L513 140 L486 158 L496 128 L471 110 L501 110 Z" fill="#f6a143" stroke="#171717" stroke-width="2"/>
      <g stroke="#ddd" stroke-width="4" fill="none"><path d="M352 173 L352 470 M366 173 L400 470"/><path d="M653 173 L620 470 M670 173 L677 470"/><path d="M355 184 L323 231 M355 184 L340 259 M355 184 L357 287 M355 184 L378 319 M355 184 L400 350 M355 184 L420 382 M355 184 L439 410"/><path d="M654 184 L699 231 M654 184 L682 259 M654 184 L661 287 M654 184 L641 319 M654 184 L620 350 M654 184 L600 382 M654 184 L580 410"/></g>
      <g fill="#f7f7f7" stroke="#161616" stroke-width="2.5"><path d="M346 163 L355 158 L363 469 L340 469 Z"/><path d="M357 162 L366 169 L399 469 L382 469 Z"/><path d="M644 169 L653 158 L644 469 L625 469 Z"/><path d="M657 158 L668 164 L684 469 L665 469 Z"/><path d="M347 161 L357 165 L356 186 L347 180 Z"/><path d="M365 163 L376 170 L376 190 L365 184 Z"/><path d="M644 165 L653 160 L657 184 L646 189 Z"/><path d="M665 165 L676 171 L675 191 L665 185 Z"/></g>
      <path d="M350 397 Q512 381 675 398 L678 410 Q510 393 351 410 Z" fill="#f5f5f5" stroke="#111" stroke-width="2"/>
      <path d="M506 194 Q493 220 507 248 L398 428 L613 431 Q601 344 513 249 Q506 230 506 194 Z" fill="#fff000" stroke="#161616" stroke-width="2.5"/>
      <path d="M515 255 Q590 328 612 430 L522 426 Z" fill="#ffec00" stroke="#111" stroke-width="1.5"/>
      <path d="M505 190 Q496 211 507 230 Q516 246 508 267 Q501 288 512 308 Q520 329 510 351 Q501 374 514 398 L524 420 L534 399 Q529 382 530 362 Q536 342 525 320 Q514 297 520 274 Q526 254 513 234 Q505 214 505 190 Z" fill="#191919" stroke="#a64b17" stroke-width="2"/>
      <path d="M514 251 Q502 280 514 306 Q522 332 515 356 Q513 377 520 395 Q525 367 531 352 Q530 329 521 307 Q514 284 514 251 Z" fill="#e87827"/>
      <path d="M520 374 Q508 395 511 421 L522 445 L531 417 Q526 399 533 383 Z" fill="#101010"/>
      <path d="M398 429 Q505 436 614 430 Q608 461 578 468 L435 468 Q405 463 398 429 Z" fill="#101010" stroke="#111" stroke-width="3"/>
      <path d="M399 430 Q506 436 614 430 Q573 425 543 426 Q472 433 399 430 Z" fill="#e72b1d"/>
      <path d="M404 439 Q458 450 507 439 Q560 428 609 437 Q579 456 551 459 L431 458 Z" fill="#00a83d" stroke="#111" stroke-width="1.5"/>
      <path d="M324 454 Q390 477 512 475 Q640 476 700 452 L690 497 Q635 522 512 516 Q386 522 336 496 Z" fill="#078ac0" stroke="#111" stroke-width="2"/>
      <path d="M330 460 Q390 486 512 481 Q635 485 695 458 L684 495 Q619 518 512 511 Q393 516 341 492 Z" fill="url(#waves)"/>
      <path d="M324 452 Q349 490 378 510 L343 501 L326 516 L376 538 L434 516 L429 495 L380 485 Q347 467 324 452 Z" fill="#e32620" stroke="#111" stroke-width="2.5"/>
      <path d="M700 452 Q675 490 646 510 L681 501 L698 516 L647 538 L591 516 L597 495 L645 485 Q677 467 700 452 Z" fill="#e32620" stroke="#111" stroke-width="2.5"/>
      <path d="M378 512 Q512 550 646 512 L665 568 Q512 612 362 566 Z" fill="#e32620" stroke="#111" stroke-width="3"/>
      <text x="514" y="575" font-family="Arial, Helvetica, sans-serif" font-size="48" font-weight="900" text-anchor="middle" fill="white" letter-spacing="0.5">BATAM</text>
    </svg>
  `;

  var printHtml = `
    <!DOCTYPE html>
    <html lang="id">
    <head>
      <meta charset="UTF-8">
      <title>Laporan Rekap Pelayanan Umum - ${escapeHtml(labelPeriode)}</title>
      <style>
        @page { size: A4 portrait; margin: 0; }
        * { box-sizing: border-box; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
        body {
          font-family: Arial, Helvetica, sans-serif;
          color: #000;
          font-size: 11px;
          line-height: 1.35;
          margin: 0;
          padding: 12mm 14mm;
        }
        .kop-wrapper {
          position: relative;
          width: 100%;
          min-height: 82px;
          display: flex;
          align-items: center;
          justify-content: center;
          padding-bottom: 10px;
          border-bottom: 3px solid #000;
          margin-bottom: 2px;
        }
        .kop-divider {
          width: 100%;
          border-bottom: 1px solid #000;
          margin-bottom: 14px;
        }
        .kop-logo {
          position: absolute;
          left: 4px;
          top: calc(50% - 5px);
          transform: translateY(-50%);
          display: flex;
          align-items: center;
          justify-content: center;
        }
        .kop-text { width: 100%; text-align: center; }
        .kop-title-top { font-size: 14pt; font-weight: 700; line-height: 1.2; letter-spacing: 0.4px; }
        .kop-title-main { font-size: 16pt; font-weight: 700; line-height: 1.2; letter-spacing: 0.5px; }
        .kop-addr { margin-top: 4px; font-size: 7.5pt; line-height: 1.45; color: #111; }
        .kop-addr-line { white-space: nowrap; }
        .judul { text-align: center; margin-bottom: 10px; }
        .judul h4 { margin: 0; font-size: 11.5pt; text-decoration: underline; font-weight: 700; letter-spacing: 0.2px; }
        .judul p { margin: 3px 0 0; font-weight: 700; font-size: 9.5pt; }
        h5 { margin: 10px 0 4px; font-size: 9pt; text-transform: uppercase; font-weight: 700; }
        table.data-table { width: 100%; border-collapse: collapse; margin-bottom: 6px; font-size: 9pt; }
        table.data-table th, table.data-table td { border: 1px solid #222; padding: 3.5px 7px; }
        table.data-table th { background: #e9ecef; font-weight: 700; text-align: center; }
        .total-row td { background: #f1f5f9; font-weight: 700; }
        .note { font-size: 8.5pt; color: #333; font-style: italic; margin-top: 2px; }
        .ttd-section { margin-top: 0; padding-top: 12mm; break-inside: avoid; page-break-inside: avoid; }
        table.ttd-table { width: 100%; border-collapse: collapse; font-size: 9.5pt; line-height: 1.45; }
        table.ttd-table td { border: none; width: 50%; vertical-align: top; text-align: center; padding: 0 12px; }
        .ttd-inner { display: inline-block; width: 225px; text-align: center; }
        .ttd-jabatan { font-weight: 700; margin-top: 3px; }
        .ttd-space { height: 62px; }
        .ttd-nama { font-weight: 700; border-bottom: 1px solid #000; padding-bottom: 2px; margin: 0 auto 4px auto; width: 200px; }
        .ttd-nip { font-size: 9pt; text-align: left; width: 200px; margin: 0 auto; }
        .footer-meta { margin-top: 24px; font-size: 8pt; color: #555; border-top: 1px dashed #999; padding-top: 6px; break-inside: avoid; page-break-inside: avoid; }
      </style>
    </head>
    <body>
      <div class="kop-wrapper">
        <div class="kop-logo">${logoBatamSvg}</div>
        <div class="kop-text">
          <div class="kop-title-top">PEMERINTAH KOTA BATAM</div>
          <div class="kop-title-main">KECAMATAN LUBUK BAJA</div>
          <div class="kop-addr">
            <div class="kop-addr-line">Alamat : Jl. Bunga Raya No.03, Baloi Indah, Lubuk Baja, Kota Batam, Kepulauan Riau 29444</div>
            <div class="kop-addr-line">Website : www.keclubukbaja.batam.go.id &nbsp;|&nbsp; Email : buletinlubukbaja@gmail.com &nbsp;|&nbsp; Telp: (0778) 458420</div>
          </div>
        </div>
      </div>
      <div class="kop-divider"></div>

      <div class="judul">
        <h4>LAPORAN REKAPITULASI PELAYANAN ADMINISTRASI KEPENDUDUKAN</h4>
        <p>Periode: ${escapeHtml(labelPeriode)}</p>
      </div>

      <h5>1. Rekapitulasi Pengajuan Per Kelurahan</h5>
      <table class="data-table">
        <thead>
          <tr>
            <th style="width: 34px;">No</th>
            <th>Kelurahan</th>
            <th style="width: 72px;">KTP-el</th>
            <th style="width: 72px;">KK</th>
            <th style="width: 88px;">Akte Kematian</th>
            <th style="width: 84px;">Surat Pindah</th>
            <th style="width: 72px;">Total</th>
          </tr>
        </thead>
        <tbody>
          ${kelRows}
          <tr class="total-row">
            <td colspan="2" style="text-align:center;">TOTAL KESELURUHAN</td>
            <td style="text-align:center;">${res.summary.ktp}</td>
            <td style="text-align:center;">${res.summary.kk}</td>
            <td style="text-align:center;">${res.summary.kematian}</td>
            <td style="text-align:center;">${res.summary.pindah}</td>
            <td style="text-align:center;">${res.summary.total}</td>
          </tr>
        </tbody>
      </table>

      <h5>2. Rekapitulasi Surat Pindah (Pindah Datang &amp; Pindah Keluar)</h5>
      <table class="data-table">
        <thead>
          <tr>
            <th style="width: 34px;">No</th>
            <th>Kelurahan</th>
            <th style="width: 110px;">Pindah Datang</th>
            <th style="width: 110px;">Pindah Keluar</th>
            <th style="width: 84px;">Total</th>
          </tr>
        </thead>
        <tbody>
          ${pindahRows}
          <tr class="total-row">
            <td colspan="2" style="text-align:center;">TOTAL SURAT PINDAH</td>
            <td style="text-align:center;">${pJenis.datang}</td>
            <td style="text-align:center;">${pJenis.keluar}</td>
            <td style="text-align:center;">${pJenis.total}</td>
          </tr>
        </tbody>
      </table>
      ${pJenis.belum > 0 ? `<div class="note">* Terdapat ${pJenis.belum} data lama surat pindah yang belum memiliki keterangan jenis kepindahan.</div>` : ''}
      <div class="ttd-section">
        <table class="ttd-table">
          <tr>
            <td>
              <div class="ttd-inner">
                <div>Mengetahui,</div>
                <div class="ttd-jabatan">Camat Lubuk Baja</div>
                <div class="ttd-space"></div>
                <div class="ttd-nama">&nbsp;</div>
                <div class="ttd-nip">NIP.</div>
              </div>
            </td>
            <td>
              <div class="ttd-inner">
                <div>Batam, ${escapeHtml(tglCetak)}</div>
                <div class="ttd-jabatan">Kasi Pelayanan Umum</div>
                <div class="ttd-space"></div>
                <div class="ttd-nama">&nbsp;</div>
                <div class="ttd-nip">NIP.</div>
              </div>
            </td>
          </tr>
        </table>

        <div class="footer-meta">
          Dicetak melalui Sistem Informasi Pelayanan Umum Kecamatan Lubuk Baja oleh ${escapeHtml(pencetak)} pada ${escapeHtml(tglCetak)}.
        </div>
      </div>
    </body>
    </html>
  `;

  var oldFrame = document.getElementById('printLaporanFrame');
  if (oldFrame) oldFrame.remove();

  var iframe = document.createElement('iframe');
  iframe.id = 'printLaporanFrame';
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  document.body.appendChild(iframe);

  var hasPrinted = false;
  function triggerLaporanPrint() {
    if (hasPrinted) return;
    if (!iframe || !iframe.isConnected || !iframe.contentWindow) return;
    hasPrinted = true;
    try {
      iframe.contentWindow.focus();
      iframe.contentWindow.print();
    } catch (e) {}
  }

  iframe.onload = function() {
    setTimeout(triggerLaporanPrint, 120);
  };

  var doc = iframe.contentWindow.document;
  doc.open();
  doc.write(printHtml);
  doc.close();

  setTimeout(triggerLaporanPrint, 500);
}


// ==========================================================
// 14D. MODUL BANNER PENGUMUMAN DINAMIS HALAMAN PUBLIK
// ==========================================================
var ANNOUNCEMENT_STYLE_MAP = {
  info:    { cls: 'alert-info',    icon: 'bi-info-circle-fill' },
  warning: { cls: 'alert-warning', icon: 'bi-exclamation-triangle-fill' },
  danger:  { cls: 'alert-danger',  icon: 'bi-exclamation-octagon-fill' },
  success: { cls: 'alert-success', icon: 'bi-check-circle-fill' }
};

var ANNOUNCEMENT_PRESETS = {
  LIBUR: {
    type: 'danger',
    title: 'PENGUMUMAN HARI LIBUR',
    message: 'Diberitahukan kepada masyarakat bahwa Loket Pelayanan Umum Kecamatan Lubuk Baja TUTUP pada tanggal [isi tanggal] sehubungan dengan Hari Libur Nasional. Layanan buka kembali pada hari kerja berikutnya pukul 08.00 WIB.'
  },
  SIAK: {
    type: 'warning',
    title: 'INFO GANGGUAN JARINGAN SIAK',
    message: 'Saat ini sedang terjadi gangguan jaringan SIAK terpusat sehingga proses cetak/perekaman KTP-el dan KK mengalami keterlambatan sementara. Mohon maaf atas ketidaknyamanannya.'
  },
  BLANGKO: {
    type: 'warning',
    title: 'INFO STOK BLANGKO KTP-EL',
    message: 'Stok blangko KTP-el saat ini terbatas. Bagi warga yang berkasnya telah berstatus SELESAI dapat langsung mengambil dokumen di loket, sedangkan pengajuan baru sementara akan diprioritaskan sesuai ketersediaan blangko.'
  },
  NORMAL: {
    type: 'success',
    title: 'INFO LAYANAN & STOK BLANGKO',
    message: 'Pelayanan administrasi kependudukan Kecamatan Lubuk Baja berjalan normal dan stok blangko KTP-el tersedia. Silakan datang pada jam kerja Senin–Jumat pukul 08.00–15.30 WIB.'
  }
};

function loadPublicAnnouncement() {
  google.script.run
    .withSuccessHandler(function(res) {
      if (!res || !res.success || !res.data) return;
      renderPublicBanner(res.data);
      populateAnnouncementForm(res.data);
    })
    .withFailureHandler(function() {})
    .getPublicAnnouncement();
}

function renderPublicBanner(data) {
  var wrap = document.getElementById('publicAnnouncementWrap');
  var box = document.getElementById('publicAnnouncementBox');
  var iconWrap = document.getElementById('publicAnnouncementIcon');
  var titleEl = document.getElementById('publicAnnouncementTitle');
  var msgEl = document.getElementById('publicAnnouncementMessage');
  var metaEl = document.getElementById('publicAnnouncementMeta');

  if (!wrap || !box) return;

  if (!data || !data.active || !data.message) {
    wrap.classList.add('d-none');
    return;
  }

  var cfg = ANNOUNCEMENT_STYLE_MAP[data.type] || ANNOUNCEMENT_STYLE_MAP.warning;
  box.className = 'alert ' + cfg.cls + ' border-0 shadow-sm rounded-4 mb-0 p-3 d-flex align-items-start gap-3';
  if (iconWrap) iconWrap.innerHTML = '<i class="bi ' + cfg.icon + '"></i>';
  if (titleEl) titleEl.innerText = data.title || 'PENGUMUMAN LAYANAN';
  if (msgEl) msgEl.innerHTML = escapeHtml(data.message).replace(/\n/g, '<br>');
  if (metaEl) metaEl.innerText = data.updatedAt ? ('Diperbarui: ' + data.updatedAt) : '';

  wrap.classList.remove('d-none');
}

function toggleAdminAnnouncementCard(skipFetch) {
  var card = document.getElementById('cardPengaturanPengumuman');
  if (!card) return;

  var roleUser = (typeof currentUser !== 'undefined' && currentUser && currentUser.role)
    ? currentUser.role.toString().toUpperCase().trim()
    : '';
  var badgeEl = document.getElementById('adminRoleBadge');
  var roleBadge = badgeEl ? badgeEl.innerText.toString().toUpperCase().trim() : '';
  var role = roleUser || roleBadge;

  if (role === 'ADMINISTRATOR' || role === 'ADMIN') {
    card.classList.remove('d-none');
    if (!skipFetch) loadPublicAnnouncement();
  } else {
    card.classList.add('d-none');
  }
}

function populateAnnouncementForm(data) {
  var sw = document.getElementById('annActiveSwitch');
  var sel = document.getElementById('annTypeSelect');
  var titleIn = document.getElementById('annTitleInput');
  var msgIn = document.getElementById('annMessageInput');
  var infoEl = document.getElementById('annLastUpdatedInfo');
  if (!sw) return;

  sw.checked = !!(data && data.active);
  if (sel) sel.value = (data && data.type) || 'warning';
  if (titleIn) titleIn.value = (data && data.title) || '';
  if (msgIn) msgIn.value = (data && data.message) || '';

  if (infoEl) {
    infoEl.innerText = (data && data.updatedAt)
      ? ('Terakhir diubah oleh ' + (data.updatedBy || 'Admin') + ' pada ' + data.updatedAt)
      : 'Belum ada riwayat pembaruan.';
  }
  updateAnnouncementPreview();
}

function applyAnnouncementPreset(key) {
  var p = ANNOUNCEMENT_PRESETS[key];
  if (!p) return;
  var sw = document.getElementById('annActiveSwitch');
  var sel = document.getElementById('annTypeSelect');
  var titleIn = document.getElementById('annTitleInput');
  var msgIn = document.getElementById('annMessageInput');

  if (sw) sw.checked = true;
  if (sel) sel.value = p.type;
  if (titleIn) titleIn.value = p.title;
  if (msgIn) {
    msgIn.value = p.message;
    msgIn.focus();
  }
  updateAnnouncementPreview();
}

function updateAnnouncementPreview() {
  var sw = document.getElementById('annActiveSwitch');
  var lbl = document.getElementById('annActiveLabel');
  var sel = document.getElementById('annTypeSelect');
  var titleIn = document.getElementById('annTitleInput');
  var msgIn = document.getElementById('annMessageInput');

  var pBox = document.getElementById('annPreviewBox');
  var pIcon = document.getElementById('annPreviewIcon');
  var pTitle = document.getElementById('annPreviewTitle');
  var pMsg = document.getElementById('annPreviewMessage');
  if (!sw || !pBox) return;

  var isActive = sw.checked;
  if (lbl) {
    lbl.innerText = isActive ? 'Aktif (Tampil di Publik)' : 'Nonaktif';
    lbl.className = 'form-check-label fw-semibold small ' + (isActive ? 'text-success' : 'text-muted');
  }

  if (!isActive) {
    pBox.className = 'alert alert-secondary border rounded-3 p-3 mb-0 small d-flex align-items-start gap-2 opacity-75';
    if (pIcon) pIcon.className = 'bi bi-eye-slash-fill fs-5 lh-1';
    if (pTitle) pTitle.innerText = 'BANNER NONAKTIF';
    if (pMsg) pMsg.innerText = 'Pengumuman tidak akan ditampilkan di halaman publik.';
    return;
  }

  var cfg = ANNOUNCEMENT_STYLE_MAP[(sel && sel.value) || 'warning'] || ANNOUNCEMENT_STYLE_MAP.warning;
  pBox.className = 'alert ' + cfg.cls + ' border-0 shadow-sm rounded-3 p-3 mb-0 small d-flex align-items-start gap-2';
  if (pIcon) pIcon.className = 'bi ' + cfg.icon + ' fs-5 lh-1';
  if (pTitle) pTitle.innerText = (titleIn && titleIn.value.trim()) ? titleIn.value.trim() : 'PENGUMUMAN LAYANAN';
  if (pMsg) {
    var rawMsg = (msgIn && msgIn.value.trim()) ? msgIn.value.trim() : '(Isi pengumuman belum ditulis)';
    pMsg.innerHTML = escapeHtml(rawMsg).replace(/\n/g, '<br>');
  }
}

function saveAnnouncementSettings() {
  if (!currentToken) return;
  var active = !!(document.getElementById('annActiveSwitch') || {}).checked;
  var type = (document.getElementById('annTypeSelect') || {}).value || 'warning';
  var title = ((document.getElementById('annTitleInput') || {}).value || '').trim();
  var message = ((document.getElementById('annMessageInput') || {}).value || '').trim();

  if (active && !message) {
    Swal.fire('Perhatian', 'Isi pengumuman wajib diisi sebelum mengaktifkan banner.', 'warning');
    return;
  }

  var btn = document.getElementById('btnSaveAnnouncement');
  if (btn) {
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span> Menyimpan...';
  }

  google.script.run
    .withSuccessHandler(function(res) {
      if (btn) {
        btn.disabled = false;
        btn.innerHTML = '<i class="bi bi-save me-1"></i> Simpan Pengumuman';
      }
      if (res && res.success) {
        renderPublicBanner(res.data);
        populateAnnouncementForm(res.data);
        Swal.fire({
          icon: 'success',
          title: 'Tersimpan',
          text: res.message,
          timer: 2000,
          showConfirmButton: false
        });
      } else {
        if (handleAuthFailureIfExpired_(res)) return;
        Swal.fire('Gagal', (res && res.message) || 'Tidak dapat menyimpan pengumuman.', 'error');
      }
    })
    .withFailureHandler(function(err) {
      if (btn) {
        btn.disabled = false;
        btn.innerHTML = '<i class="bi bi-save me-1"></i> Simpan Pengumuman';
      }
      Swal.fire('Error', err.toString(), 'error');
    })
    .savePublicAnnouncement(currentToken, {
      active: active,
      type: type,
      title: title,
      message: message
    });
}


// ==========================================================
// 14E. MODUL HAK AKSES EDIT DATA OPERATOR (PER LAYANAN)
// ==========================================================
function fetchOperatorEditPermissions(callback, forceFetch, onError) {
  if (!currentToken) return;

  var role = (currentUser && currentUser.role) ? currentUser.role.toString().toUpperCase().trim() : '';
  if (!forceFetch && role !== 'OPERATOR') {
    if (typeof callback === 'function') callback(operatorEditPerms);
    return;
  }

  var reqToken = currentToken;
  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      if (res && res.success && res.permissions) {
        operatorEditPerms = {
          ktp: res.permissions.ktp === true,
          kematian: res.permissions.kematian === true,
          kk: res.permissions.kk === true,
          pindah: res.permissions.pindah === true
        };
        if (typeof callback === 'function') callback(operatorEditPerms);
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        if (typeof onError === 'function') {
          onError((res && res.message) || 'Gagal memuat pengaturan hak akses dari server.');
        } else if (typeof callback === 'function') {
          callback(operatorEditPerms);
        }
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      if (typeof onError === 'function') {
        onError(err ? err.toString() : 'Gagal terhubung ke server.');
      } else if (typeof callback === 'function') {
        callback(operatorEditPerms);
      }
    })
    .getOperatorEditPermissions(reqToken);
}

function updatePermBadgeUI(key, isEnabled) {
  var badgeMap = {
    ktp: 'badgePermKtp',
    kematian: 'badgePermKematian',
    kk: 'badgePermKk',
    pindah: 'badgePermPindah'
  };
  var el = document.getElementById(badgeMap[key]);
  if (!el) return;
  if (isEnabled) {
    el.className = 'badge bg-success';
    el.innerText = 'AKTIF (Bisa Edit)';
  } else {
    el.className = 'badge bg-secondary';
    el.innerText = 'NONAKTIF (Terkunci)';
  }
}

function applyEditPermsToForm(perms) {
  var map = [
    { key: 'ktp', id: 'permEditKtp' },
    { key: 'kematian', id: 'permEditKematian' },
    { key: 'kk', id: 'permEditKk' },
    { key: 'pindah', id: 'permEditPindah' }
  ];
  map.forEach(function(item) {
    var cb = document.getElementById(item.id);
    var state = !!(perms && perms[item.key] === true);
    if (cb) cb.checked = state;
    updatePermBadgeUI(item.key, state);
  });
}

function setAllEditPermsUI(state) {
  applyEditPermsToForm({
    ktp: !!state,
    kematian: !!state,
    kk: !!state,
    pindah: !!state
  });
}

function loadOperatorEditPermissionsUI() {
  if (!currentUser || (currentUser.role || '').toUpperCase().trim() !== 'ADMINISTRATOR') {
    Swal.fire('Akses Ditolak', 'Halaman ini hanya untuk Administrator.', 'warning');
    navigateAdminSection('dashboard');
    return;
  }

  var btnSave = document.getElementById('btnSaveEditPerms');
  if (btnSave) btnSave.disabled = true;

  fetchOperatorEditPermissions(function(perms) {
    applyEditPermsToForm(perms);
    if (btnSave) btnSave.disabled = false;
  }, true, function(errMsg) {
    Swal.fire('Gagal Memuat Hak Akses', errMsg + ' Tombol simpan dinonaktifkan agar tidak menimpa pengaturan server.', 'error');
  });
}

function saveOperatorEditPermissionsUI() {
  if (!currentToken) return;
  var btn = document.getElementById('btnSaveEditPerms');
  var payload = {
    ktp: !!(document.getElementById('permEditKtp') && document.getElementById('permEditKtp').checked),
    kematian: !!(document.getElementById('permEditKematian') && document.getElementById('permEditKematian').checked),
    kk: !!(document.getElementById('permEditKk') && document.getElementById('permEditKk').checked),
    pindah: !!(document.getElementById('permEditPindah') && document.getElementById('permEditPindah').checked)
  };

  if (btn) {
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span>Menyimpan...';
  }

  google.script.run
    .withSuccessHandler(function(res) {
      if (btn) {
        btn.disabled = false;
        btn.innerHTML = '<i class="bi bi-save me-1"></i>Simpan Pengaturan Hak Akses';
      }
      if (res && res.success) {
        operatorEditPerms = res.permissions || payload;
        applyEditPermsToForm(operatorEditPerms);
        Swal.fire({
          icon: 'success',
          title: 'Berhasil Disimpan',
          text: res.message,
          timer: 2000,
          showConfirmButton: false
        });
      } else {
        if (handleAuthFailureIfExpired_(res)) return;
        Swal.fire('Gagal', (res && res.message) ? res.message : 'Gagal menyimpan hak akses.', 'error');
      }
    })
    .withFailureHandler(function() {
      if (btn) {
        btn.disabled = false;
        btn.innerHTML = '<i class="bi bi-save me-1"></i>Simpan Pengaturan Hak Akses';
      }
      Swal.fire('Error', 'Terjadi kesalahan koneksi ke server.', 'error');
    })
    .saveOperatorEditPermissions(currentToken, payload);
}


// ==========================================================
// 14F. MODUL STOK & SISA BLANGKO KTP-EL (BERSIH TANPA KOREKSI)
// ==========================================================
var isDeletingStokBlangko = false;

function loadStokBlangkoSummary() {
  if (!currentToken) return;
  var reqToken = currentToken;
  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      if (res && res.success && res.data) {
        renderStokBlangkoUI(res.data);
      } else if (res && res.success === false) {
        handleAuthFailureIfExpired_(res, reqToken);
      }
    })
    .withFailureHandler(function(err) {
      if (reqToken !== currentToken) return;
      console.error('Gagal memuat stok blangko:', err);
    })
    .getStokBlangkoSummary(reqToken);
}

function loadStokBlangko() {
  loadStokBlangkoSummary();
}

function renderStokBlangkoUI(data) {
  if (!data) return;

  var sisa = parseInt(data.sisaBlangko, 10) || 0;
  var masuk = parseInt(data.totalMasuk, 10) || 0;
  var terpakai = parseInt(data.totalTerpakai, 10) || 0;

  var elSisa = document.getElementById('stokBlangkoSisa');
  var elMasuk = document.getElementById('stokBlangkoMasuk');
  var elTerpakai = document.getElementById('stokBlangkoTerpakai');
  var elLast = document.getElementById('stokBlangkoLastMasuk');
  var elBadge = document.getElementById('stokBlangkoStatusBadge');

  if (elSisa) elSisa.innerText = sisa.toLocaleString('id-ID');
  if (elMasuk) elMasuk.innerText = masuk.toLocaleString('id-ID');
  if (elTerpakai) elTerpakai.innerText = terpakai.toLocaleString('id-ID');
  if (elLast) elLast.innerText = data.lastMasukInfo || '-';

  if (elBadge) {
    if (sisa <= 0) {
      elBadge.className = 'badge bg-danger px-3 py-2 rounded-pill';
      elBadge.innerText = 'Stok Habis';
    } else if (sisa <= 50) {
      elBadge.className = 'badge bg-warning text-dark px-3 py-2 rounded-pill';
      elBadge.innerText = 'Stok Menipis';
    } else {
      elBadge.className = 'badge bg-success px-3 py-2 rounded-pill';
      elBadge.innerText = 'Stok Aman';
    }
  }

  var tbody = document.getElementById('tbodyRiwayatBlangko');
  if (!tbody) return;

  var riwayat = Array.isArray(data.riwayat) ? data.riwayat : [];
  if (riwayat.length === 0) {
    tbody.innerHTML = '<tr><td colspan="5" class="text-center text-muted py-3">Belum ada riwayat pemasukan blangko.</td></tr>';
    return;
  }

  var isAdmin = currentUser && (currentUser.role || '').toUpperCase().trim() === 'ADMINISTRATOR';

  tbody.innerHTML = riwayat.map(function(item) {
    var isKurang = (item.jenis === 'KOREKSI' || item.jenis === 'KELUAR');
    var jmlNum = Math.abs(parseInt(item.jumlah, 10) || 0);
    var badgeJml = isKurang
      ? '<span class="badge bg-danger-subtle text-danger">-' + escapeHtml(String(jmlNum)) + '</span>'
      : '<span class="badge bg-success-subtle text-success">+' + escapeHtml(String(jmlNum)) + '</span>';

    var safeId = encodeJsParam(item.idStok || '');
    var btnHapus = isAdmin
      ? '<button type="button" class="btn btn-xs btn-outline-danger py-0 px-2" title="Hapus Riwayat" onclick="hapusRiwayatStokBlangko(decodeURIComponent(\'' + safeId + '\'))"><i class="bi bi-trash"></i></button>'
      : '<span class="text-muted">-</span>';

    return (
      '<tr>' +
        '<td>' + escapeHtml(item.tanggal || '-') + '</td>' +
        '<td class="text-center fw-bold">' + badgeJml + '</td>' +
        '<td>' + escapeHtml(item.keterangan || '-') + '</td>' +
        '<td>' + escapeHtml(item.operator || '-') + '</td>' +
        '<td class="text-center">' + btnHapus + '</td>' +
      '</tr>'
    );
  }).join('');
}

function openModalStokBlangko() {
  var tglEl = document.getElementById('inputBlangkoTanggal');
  var jmlEl = document.getElementById('inputBlangkoJumlah');
  var ketEl = document.getElementById('inputBlangkoKeterangan');

  if (tglEl && !tglEl.value) tglEl.value = getTodayWIBString();
  if (jmlEl) jmlEl.value = '';
  if (ketEl) ketEl.value = '';

  var modalEl = document.getElementById('modalStokBlangko');
  if (modalEl) bootstrap.Modal.getOrCreateInstance(modalEl).show();
  loadStokBlangkoSummary();
}

function openInputBlangkoModal() {
  openModalStokBlangko();
}

function submitBlangkoMasuk(e) {
  if (e && e.preventDefault) e.preventDefault();
  if (!currentToken) return;

  var tanggal = (document.getElementById('inputBlangkoTanggal') || {}).value || getTodayWIBString();
  var jumlah = parseInt((document.getElementById('inputBlangkoJumlah') || {}).value, 10);
  var keterangan = ((document.getElementById('inputBlangkoKeterangan') || {}).value || '').trim();

  if (isNaN(jumlah) || jumlah < 1) {
    Swal.fire('Validasi', 'Jumlah blangko masuk minimal 1.', 'warning');
    return;
  }
  if (!keterangan) {
    Swal.fire('Validasi', 'Keterangan wajib diisi.', 'warning');
    return;
  }

  var btn = document.getElementById('btnSimpanBlangko');
  if (btn) btn.disabled = true;
  var reqToken = currentToken;
  showLoadingSwal_('Menyimpan Stok Blangko...');

  google.script.run
    .withSuccessHandler(function(res) {
      if (btn) btn.disabled = false;
      if (reqToken !== currentToken) return;
      Swal.close();

      if (res && res.success) {
        var form = document.getElementById('formInputBlangko');
        if (form) form.reset();
        var tglEl = document.getElementById('inputBlangkoTanggal');
        if (tglEl) tglEl.value = getTodayWIBString();

        if (res.data) renderStokBlangkoUI(res.data);
        Swal.fire('Berhasil', res.message || 'Blangko masuk berhasil disimpan.', 'success');
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Gagal', (res && res.message) || 'Gagal menyimpan stok blangko.', 'error');
      }
    })
    .withFailureHandler(function(err) {
      if (btn) btn.disabled = false;
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error', err.toString(), 'error');
    })
    .simpanBlangkoMasuk(reqToken, {
      tanggal: tanggal,
      jenis: 'MASUK',
      jumlah: jumlah,
      keterangan: keterangan
    });
}

function hapusRiwayatStokBlangko(idStok) {
  if (!currentToken || !idStok || isDeletingStokBlangko) return;

  Swal.fire({
    title: 'Hapus Riwayat Stok?',
    text: 'Sisa blangko akan dihitung ulang otomatis setelah riwayat ini dihapus.',
    icon: 'warning',
    showCancelButton: true,
    confirmButtonColor: '#dc3545',
    confirmButtonText: 'Ya, Hapus',
    cancelButtonText: 'Batal'
  }).then(function(result) {
    if (!result.isConfirmed || isDeletingStokBlangko) return;

    isDeletingStokBlangko = true;
    var reqToken = currentToken;
    showLoadingSwal_('Menghapus Riwayat Stok...');
    google.script.run
      .withSuccessHandler(function(res) {
        isDeletingStokBlangko = false;
        if (reqToken !== currentToken) return;
        Swal.close();
        if (res && res.success) {
          if (res.data) renderStokBlangkoUI(res.data);
          Swal.fire('Terhapus', res.message || 'Riwayat stok berhasil dihapus.', 'success');
        } else {
          if (handleAuthFailureIfExpired_(res, reqToken)) return;
          Swal.fire('Gagal', (res && res.message) || 'Gagal menghapus riwayat.', 'error');
        }
      })
      .withFailureHandler(function(err) {
        isDeletingStokBlangko = false;
        if (reqToken !== currentToken) return;
        Swal.close();
        Swal.fire('Error', err.toString(), 'error');
      })
      .hapusRiwayatBlangko(reqToken, idStok);
  });
}


// ==========================================================
// 14G. EXPORT EXCEL INSTAN DI BROWSER (SHEETJS)
// ==========================================================
function exportToXlsxInstant(fileName, sheetName, headers, rows) {
  if (typeof XLSX === 'undefined') {
    return false;
  }

  var cleanRows = rows.map(function(row) {
    return row.map(function(cell) {
      if (cell === null || cell === undefined) return '';
      return String(cell).replace(/^'/, '');
    });
  });

  var ws = XLSX.utils.aoa_to_sheet([headers].concat(cleanRows));
  var range = XLSX.utils.decode_range(ws['!ref']);
  var colWidths = headers.map(function(h) { return String(h).length + 4; });

  for (var R = range.s.r; R <= range.e.r; R++) {
    for (var C = range.s.c; C <= range.e.c; C++) {
      var addr = XLSX.utils.encode_cell({ r: R, c: C });
      var cell = ws[addr];
      if (!cell) continue;
      cell.t = 's';
      cell.z = '@';
      var firstLine = String(cell.v || '').split('\n')[0];
      if (firstLine.length + 3 > (colWidths[C] || 10)) {
        colWidths[C] = Math.min(firstLine.length + 3, 45);
      }
    }
  }

  ws['!cols'] = colWidths.map(function(w) { return { wch: w }; });

  var wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName.substring(0, 31));
  XLSX.writeFile(wb, fileName.replace(/\.xlsx$/i, '') + '.xlsx');
  return true;
}

function extractIsoDateForExport(tglStr, idData, prefixRegex) {
  if (tglStr !== undefined && tglStr !== null) {
    var cleanDate = String(tglStr).trim().split('T')[0].split(' ')[0];
    var sep = cleanDate.indexOf('-') > -1 ? '-' : (cleanDate.indexOf('/') > -1 ? '/' : '');
    if (sep) {
      var p = cleanDate.split(sep);
      if (p.length === 3) {
        var pad2 = function(v) { return ('0' + String(v).trim()).slice(-2); };
        if (p[0].length === 4 && /^\d{4}$/.test(p[0]) && /^\d{1,2}$/.test(p[1]) && /^\d{1,2}$/.test(p[2])) {
          return p[0] + '-' + pad2(p[1]) + '-' + pad2(p[2]);
        }
        if (p[2].length === 4 && /^\d{1,2}$/.test(p[0]) && /^\d{1,2}$/.test(p[1]) && /^\d{4}$/.test(p[2])) {
          return p[2] + '-' + pad2(p[1]) + '-' + pad2(p[0]);
        }
      }
    }
  }
  if (idData && prefixRegex) {
    var m = String(idData).match(prefixRegex);
    if (m) return m[1] + '-' + m[2] + '-' + m[3];
  }
  return '';
}

function exportKtpInstant(startStr, endStr) {
  var list = (typeof allDataList !== 'undefined' && Array.isArray(allDataList)) ? allDataList : [];
  if (list.length === 0) return false;

  var filtered = list.filter(function(r) {
    if (!r) return false;
    var iso = extractIsoDateForExport(r.tglPengajuan, r.idData, /KTP-(\d{4})(\d{2})(\d{2})/);
    if (startStr && (!iso || iso < startStr)) return false;
    if (endStr && (!iso || iso > endStr)) return false;
    return true;
  });

  if (filtered.length === 0) {
    Swal.fire('Pemberitahuan', 'Tidak ada data KTP pada rentang tanggal yang dipilih.', 'info');
    return true;
  }

  var labelStart = startStr ? startStr.split('-').reverse().join('-') : 'AWAL';
  var labelEnd = endStr ? endStr.split('-').reverse().join('-') : 'AKHIR';
  var fileName = 'DATA_PENGAJUAN_KTP_' + labelStart + '_SAMPAI_' + labelEnd;

  var headers = [
    'ID DATA', 'NAMA', 'NO KK', 'NIK', 'KELURAHAN', 'ALAMAT', 'RT', 'RW',
    'NO HP', 'EMAIL', 'JNS PENGAJUAN', 'STATUS', 'TGL PENGAJUAN', 'TGL PENGAMBILAN',
    'JUMLAH BLANGKO', 'CATATAN', 'KET', 'OPERATOR'
  ];

  var rows = filtered.map(function(r) {
    return [
      r.idData || '',
      r.nama || '',
      r.noKk || '',
      r.nik || '',
      r.kelurahan || '',
      r.alamat || '',
      r.rt || '',
      r.rw || '',
      r.noHp || r.noWhatsapp || '',
      r.email || '',
      r.jnsPengajuan || '',
      r.status || '',
      r.tglPengajuan || '',
      r.tglPengambilan || '',
      r.jumlahBlangko || '',
      r.catatan || '',
      r.ket || '',
      r.createdBy || r.updatedBy || ''
    ];
  });

  if (!exportToXlsxInstant(fileName, 'DATA_KTP', headers, rows)) return false;
  Swal.fire('Berhasil', 'File Excel KTP (' + filtered.length + ' data) berhasil diunduh.', 'success');
  return true;
}

function exportKKInstant(rowsData, startStr, endStr) {
  var labelStart = startStr ? startStr.split('-').reverse().join('-') : 'AWAL';
  var labelEnd = endStr ? endStr.split('-').reverse().join('-') : 'AKHIR';
  var fileName = 'DATA_PENGAJUAN_KK_' + labelStart + '_SAMPAI_' + labelEnd;

  var headers = [
    'ID DATA', 'TGL PENGAJUAN', 'NO KK', 'KEPALA KELUARGA', 'NO HP / WA',
    'KELURAHAN', 'RT/RW', 'JENIS PENGAJUAN', 'STATUS', 'OPERATOR'
  ];

  var rows = (rowsData || []).map(function(r) {
    return [
      r.idData || '',
      r.tglPengajuan || '',
      r.noKk || '',
      r.namaKepala || '',
      r.noHp || '',
      r.kelurahan || '',
      r.rt ? (r.rt + '/' + (r.rw || '')) : (r.rtRw || ''),
      r.jnsPengajuan || '',
      r.status || 'PROSES',
      r.operator || ''
    ];
  });

  if (!exportToXlsxInstant(fileName, 'DATA_KK', headers, rows)) return false;
  Swal.fire('Berhasil', 'File Excel KK (' + rows.length + ' data) berhasil diunduh.', 'success');
  return true;
}

function exportKematianInstant(rowsData, startStr, endStr) {
  var labelStart = startStr ? startStr.split('-').reverse().join('-') : 'AWAL';
  var labelEnd = endStr ? endStr.split('-').reverse().join('-') : 'AKHIR';
  var fileName = 'DATA_PENGAJUAN_KEMATIAN_' + labelStart + '_SAMPAI_' + labelEnd;

  var headers = [
    'ID DATA', 'NAMA MENINGGAL', 'NIK MENINGGAL', 'TGL KEMATIAN',
    'TEMPAT KEMATIAN', 'STATUS', 'TGL PENGAJUAN', 'TGL AMBIL',
    'OPERATOR', 'NAMA PELAPOR', 'NO HP PELAPOR', 'KELURAHAN'
  ];

  var rows = (rowsData || []).map(function(r) {
    return [
      r.idData || '',
      r.namaMeninggal || '',
      r.nikMeninggal || '',
      r.tglKematian || '',
      r.tempatKematian || '',
      r.status || 'PROSES',
      r.tglPengajuan || '',
      r.tglPengambilan || '',
      r.createdBy || r.operator || r.updatedBy || '',
      r.namaPelapor || '',
      r.noHpPelapor || '',
      r.kelurahan || ''
    ];
  });

  if (!exportToXlsxInstant(fileName, 'AKTE_KEMATIAN', headers, rows)) return false;
  Swal.fire('Berhasil', 'File Excel Akte Kematian (' + rows.length + ' data) berhasil diunduh.', 'success');
  return true;
}

function exportPindahInstant(rowsData, startStr, endStr) {
  var labelStart = startStr ? startStr.split('-').reverse().join('-') : 'AWAL';
  var labelEnd = endStr ? endStr.split('-').reverse().join('-') : 'AKHIR';
  var fileName = 'DATA_SURAT_PINDAH_' + labelStart + '_SAMPAI_' + labelEnd;

  var headers = [
    'ID DATA', 'TGL PENGAJUAN', 'NAMA KEPALA KELUARGA', 'NO KK', 'NO HP PELAPOR',
    'KECAMATAN ASAL', 'KELURAHAN ASAL', 'RT ASAL', 'RW ASAL', 'ALAMAT ASAL',
    'KECAMATAN TUJUAN', 'KELURAHAN TUJUAN', 'RT TUJUAN', 'RW TUJUAN', 'ALAMAT TUJUAN',
    'ALASAN PINDAH', 'JENIS KEPINDAHAN', 'JUMLAH ANGGOTA', 'DAFTAR ANGGOTA (NIK - NAMA)',
    'CETAK KTP', 'CETAK KK', 'KETERANGAN', 'NAMA OPERATOR'
  ];

  var rows = (rowsData || []).map(function(r) {
    var anggotaStr = '';
    if (r.anggota && Array.isArray(r.anggota) && r.anggota.length > 0) {
      anggotaStr = r.anggota.map(function(a, idx) {
        return (idx + 1) + '. ' + (a.nik || '') + ' - ' + (a.nama || '');
      }).join('\n');
    }
    return [
      r.idData || '',
      r.tglPengajuan || '',
      r.namaKepala || '',
      r.noKk || '',
      r.noHpPelapor || '',
      r.kecamatanAsal || '',
      r.kelurahanAsal || '',
      r.rtAsal || '',
      r.rwAsal || '',
      r.alamatAsal || '',
      r.kecamatanTujuan || '',
      r.kelurahanTujuan || '',
      r.rtTujuan || '',
      r.rwTujuan || '',
      r.alamatTujuan || '',
      r.alasanPindah || '',
      r.jenisKepindahan || '-',
      String(r.jumlahAnggota || (r.anggota ? r.anggota.length : 0)),
      anggotaStr,
      r.cetakKtp || 'TIDAK',
      r.cetakKk || 'TIDAK',
      r.ket || '',
      r.operator || ''
    ];
  });

  if (!exportToXlsxInstant(fileName, 'SURAT_PINDAH', headers, rows)) return false;
  Swal.fire('Berhasil', 'File Excel Surat Pindah (' + rows.length + ' data) berhasil diunduh.', 'success');
  return true;
}


// ==========================================================
// 14H. MODUL CETAK RESI OTOMATIS (KTP & AKTE KEMATIAN — A4 PORTRAIT BAGI 2)
// ==========================================================

// Link gambar QR Code dari GitHub Pages (sesuai nama file: qrcode (1).png)
var RESI_QR_GITHUB_URL = 'https://repositoryrunning.github.io/YanumLbj/qrcode%20(1).png';

// Link cadangan (fallback) jika gambar gagal dimuat
var RESI_PORTAL_URL = 'https://repositoryrunning.github.io/YanumLbj/';

function getResiQrUrls_() {
  return {
    primary: RESI_QR_GITHUB_URL,
    fallback: 'https://quickchart.io/qr?text=' + encodeURIComponent(RESI_PORTAL_URL) + '&size=300&margin=1&ecLevel=M'
  };
}

// Preload QR Code agar siap cetak seketika
(function() {
  try {
    var qrUrls = getResiQrUrls_();
    var imgPreload = new Image();
    imgPreload.src = qrUrls.primary;
  } catch (e) {}
})();

function normalizeResiDateKey_(val) {
  if (!val) return '';
  var s = String(val).trim();
  var dmy = s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})/);
  if (dmy) {
    return dmy[3] + '-' + ('0' + dmy[2]).slice(-2) + '-' + ('0' + dmy[1]).slice(-2);
  }
  var ymd = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (ymd) {
    return ymd[1] + '-' + ('0' + ymd[2]).slice(-2) + '-' + ('0' + ymd[3]).slice(-2);
  }
  return s;
}

function isUserOperatorOnly_() {
  var role = ((currentUser && (currentUser.role || currentUser.level)) || '').toString().toUpperCase().trim();
  return role.indexOf('ADMIN') === -1;
}

function canPrintResiItem_(item) {
  if (!isUserOperatorOnly_()) return true;

  var st = ((item && item.status) ? item.status : 'MENUNGGU').toString().toUpperCase().trim();
  if (st.indexOf('DIAMBIL') > -1 || st.indexOf('SELESAI') > -1 || st.indexOf('TOLAK') > -1 || st.indexOf('BATAL') > -1) {
    return false;
  }
  return st.indexOf('MENUNGGU') > -1 || st.indexOf('PROSES') > -1;
}

function formatResiTgl_(val) {
  var key = normalizeResiDateKey_(val);
  var m = key.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return m[3] + '-' + m[2] + '-' + m[1];
  return (typeof formatDisplayDate === 'function') ? formatDisplayDate(val) : (val || '-');
}

function getResiLogoBatamSvg_() {
  return `
    <svg xmlns="http://www.w3.org/2000/svg" width="44" height="52" viewBox="244 0 536 724">
      <defs>
        <linearGradient id="rGreen" x2="0" y2="1"><stop stop-color="#00ad38"/><stop offset="1" stop-color="#009b31"/></linearGradient>
        <linearGradient id="rGold" x2="0" y2="1"><stop stop-color="#ffb14e"/><stop offset="1" stop-color="#ed8b35"/></linearGradient>
        <pattern id="rWaves" width="42" height="12" patternUnits="userSpaceOnUse"><path d="M-10 6 Q0 -2 10 6 T30 6 T50 6" fill="none" stroke="white" stroke-width="3"/></pattern>
        <g id="rChainH"><rect x="0" y="0" width="55" height="34" rx="17" fill="none" stroke="#202020" stroke-width="9"/><rect x="0" y="0" width="55" height="34" rx="17" fill="none" stroke="url(#rGold)" stroke-width="7"/></g>
        <g id="rChainV"><rect x="0" y="0" width="34" height="55" rx="17" fill="none" stroke="#202020" stroke-width="9"/><rect x="0" y="0" width="34" height="55" rx="17" fill="none" stroke="url(#rGold)" stroke-width="7"/></g>
      </defs>
      <path d="M249 0 H776 V469 C776 601 660 719 513 723 C366 719 249 601 249 469 Z" fill="#111" stroke="#555" stroke-width="2"/>
      <path d="M254 6 H770 V469 C770 597 657 713 513 717 C369 713 255 597 255 469 Z" fill="url(#rGreen)" stroke="#080808" stroke-width="3"/>
      <g><use href="#rChainH" x="276" y="27"/><use href="#rChainH" x="322" y="27"/><use href="#rChainH" x="366" y="27"/><use href="#rChainH" x="411" y="27"/><use href="#rChainH" x="454" y="27"/><use href="#rChainH" x="497" y="27"/><use href="#rChainH" x="539" y="27"/><use href="#rChainH" x="582" y="27"/><use href="#rChainH" x="625" y="27"/><use href="#rChainH" x="668" y="27"/><use href="#rChainH" x="711" y="27"/></g>
      <g><use href="#rChainV" x="274" y="48"/><use href="#rChainV" x="274" y="103"/><use href="#rChainV" x="274" y="158"/><use href="#rChainV" x="274" y="213"/><use href="#rChainV" x="274" y="268"/><use href="#rChainV" x="274" y="323"/><use href="#rChainV" x="274" y="378"/><use href="#rChainV" x="274" y="433"/><use href="#rChainV" x="718" y="48"/><use href="#rChainV" x="718" y="103"/><use href="#rChainV" x="718" y="158"/><use href="#rChainV" x="718" y="213"/><use href="#rChainV" x="718" y="268"/><use href="#rChainV" x="718" y="323"/><use href="#rChainV" x="718" y="378"/><use href="#rChainV" x="718" y="433"/></g>
      <g fill="none" stroke-linecap="round"><path d="M284 480 Q291 585 383 646 Q512 713 644 648 Q729 600 742 478" stroke="#222" stroke-width="12"/><path d="M284 480 Q291 585 383 646 Q512 713 644 648 Q729 600 742 478" stroke="#ee993c" stroke-width="7" stroke-dasharray="34 13"/></g>
      <path d="M513 81 L525 110 L555 110 L530 128 L540 158 L513 140 L486 158 L496 128 L471 110 L501 110 Z" fill="#f6a143" stroke="#171717" stroke-width="2"/>
      <g stroke="#ddd" stroke-width="4" fill="none"><path d="M352 173 L352 470 M366 173 L400 470"/><path d="M653 173 L620 470 M670 173 L677 470"/><path d="M355 184 L323 231 M355 184 L340 259 M355 184 L357 287 M355 184 L378 319 M355 184 L400 350 M355 184 L420 382 M355 184 L439 410"/><path d="M654 184 L699 231 M654 184 L682 259 M654 184 L661 287 M654 184 L641 319 M654 184 L620 350 M654 184 L600 382 M654 184 L580 410"/></g>
      <g fill="#f7f7f7" stroke="#161616" stroke-width="2.5"><path d="M346 163 L355 158 L363 469 L340 469 Z"/><path d="M357 162 L366 169 L399 469 L382 469 Z"/><path d="M644 169 L653 158 L644 469 L625 469 Z"/><path d="M657 158 L668 164 L684 469 L665 469 Z"/><path d="M347 161 L357 165 L356 186 L347 180 Z"/><path d="M365 163 L376 170 L376 190 L365 184 Z"/><path d="M644 165 L653 160 L657 184 L646 189 Z"/><path d="M665 165 L676 171 L675 191 L665 185 Z"/></g>
      <path d="M350 397 Q512 381 675 398 L678 410 Q510 393 351 410 Z" fill="#f5f5f5" stroke="#111" stroke-width="2"/>
      <path d="M506 194 Q493 220 507 248 L398 428 L613 431 Q601 344 513 249 Q506 230 506 194 Z" fill="#fff000" stroke="#161616" stroke-width="2.5"/>
      <path d="M515 255 Q590 328 612 430 L522 426 Z" fill="#ffec00" stroke="#111" stroke-width="1.5"/>
      <path d="M505 190 Q496 211 507 230 Q516 246 508 267 Q501 288 512 308 Q520 329 510 351 Q501 374 514 398 L524 420 L534 399 Q529 382 530 362 Q536 342 525 320 Q514 297 520 274 Q526 254 513 234 Q505 214 505 190 Z" fill="#191919" stroke="#a64b17" stroke-width="2"/>
      <path d="M514 251 Q502 280 514 306 Q522 332 515 356 Q513 377 520 395 Q525 367 531 352 Q530 329 521 307 Q514 284 514 251 Z" fill="#e87827"/>
      <path d="M520 374 Q508 395 511 421 L522 445 L531 417 Q526 399 533 383 Z" fill="#101010"/>
      <path d="M398 429 Q505 436 614 430 Q608 461 578 468 L435 468 Q405 463 398 429 Z" fill="#101010" stroke="#111" stroke-width="3"/>
      <path d="M399 430 Q506 436 614 430 Q573 425 543 426 Q472 433 399 430 Z" fill="#e72b1d"/>
      <path d="M404 439 Q458 450 507 439 Q560 428 609 437 Q579 456 551 459 L431 458 Z" fill="#00a83d" stroke="#111" stroke-width="1.5"/>
      <path d="M324 454 Q390 477 512 475 Q640 476 700 452 L690 497 Q635 522 512 516 Q386 522 336 496 Z" fill="#078ac0" stroke="#111" stroke-width="2"/>
      <path d="M330 460 Q390 486 512 481 Q635 485 695 458 L684 495 Q619 518 512 511 Q393 516 341 492 Z" fill="url(#rWaves)"/>
      <path d="M324 452 Q349 490 378 510 L343 501 L326 516 L376 538 L434 516 L429 495 L380 485 Q347 467 324 452 Z" fill="#e32620" stroke="#111" stroke-width="2.5"/>
      <path d="M700 452 Q675 490 646 510 L681 501 L698 516 L647 538 L591 516 L597 495 L645 485 Q677 467 700 452 Z" fill="#e32620" stroke="#111" stroke-width="2.5"/>
      <path d="M378 512 Q512 550 646 512 L665 568 Q512 612 362 566 Z" fill="#e32620" stroke="#111" stroke-width="3"/>
      <text x="514" y="575" font-family="Arial, Helvetica, sans-serif" font-size="48" font-weight="900" text-anchor="middle" fill="white" letter-spacing="0.5">BATAM</text>
    </svg>
  `;
}

function renderResiDigitBoxes_(val, count) {
  var digits = (val || '').toString().replace(/\D/g, '');
  var total = count || 16;
  var html = '<div class="digit-boxes">';
  for (var i = 0; i < total; i++) {
    html += '<span class="digit-cell">' + escapeHtml(digits.charAt(i) || '') + '</span>';
  }
  html += '</div>';
  return html;
}

function renderResiCheckItem_(checked, label) {
  return '<div class="chk-item"><span class="chk-box' + (checked ? ' is-checked' : '') + '">' + (checked ? '&#10003;' : '') + '</span><span>' + label + '</span></div>';
}

function buildResiHtmlShell_(cfg) {
  var qrUrls = getResiQrUrls_();
  return `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <title>${escapeHtml(cfg.docTitle)}</title>
  <style>
    @page { size: A4 portrait; margin: 0; }
    * { box-sizing: border-box; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
    html, body {
      margin: 0;
      padding: 0;
      width: 210mm;
      height: 297mm;
      font-family: Arial, Helvetica, sans-serif;
      color: #1e293b;
      background: #ffffff;
    }
    .resi-page {
      width: 210mm;
      height: 147mm;
      padding: 4.5mm 5mm 4mm 5mm;
      display: flex;
      border-bottom: 1px dashed #cbd5e1;
    }
    .resi-frame {
      width: 100%;
      height: 100%;
      border: 1.8px solid #1b365d;
      outline: 1px solid #c9a227;
      outline-offset: -4px;
      border-radius: 4px;
      padding: 8px 12px 9px 12px;
      display: flex;
      flex-direction: column;
      background: #ffffff;
    }
    .resi-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      border-bottom: 1.5px solid #cbd5e1;
      padding-bottom: 6px;
      margin-bottom: 5px;
      gap: 8px;
    }
    .header-left {
      display: flex;
      align-items: center;
      gap: 8px;
      width: 31%;
    }
    .instansi-text {
      font-size: 7.4pt;
      line-height: 1.25;
      color: #0f172a;
    }
    .instansi-text strong {
      display: block;
      font-size: 8pt;
      color: #1b365d;
    }
    .instansi-addr {
      font-size: 6.5pt;
      color: #475569;
      margin-top: 1px;
    }
    .header-center {
      flex: 1;
      text-align: center;
    }
    .resi-title {
      font-size: 15pt;
      font-weight: 800;
      color: #1b365d;
      letter-spacing: 0.7px;
      line-height: 1.1;
      padding-bottom: 2px;
      border-bottom: 2px solid #c9a227;
      display: inline-block;
      margin-bottom: 4px;
    }
    .resi-subtitle {
      font-size: 9.8pt;
      font-weight: 700;
      color: #0f172a;
      letter-spacing: 0.2px;
    }
    .resi-warning {
      display: inline-block;
      margin-top: 4px;
      padding: 2.5px 12px;
      border: 1px solid #c0392b;
      background: #fef2f2;
      color: #991b1b;
      border-radius: 3px;
      font-size: 7.4pt;
      font-weight: 700;
    }
    .header-right {
      width: 21%;
      display: flex;
      justify-content: flex-end;
      align-items: center;
    }
    .stamp-gratis {
      border: 2px solid #c0392b;
      outline: 1px solid #c0392b;
      outline-offset: -3.5px;
      border-radius: 5px;
      padding: 5px 9px;
      text-align: center;
      color: #c0392b;
      transform: rotate(6deg);
      background: rgba(254, 242, 242, 0.75);
    }
    .stamp-gratis-main {
      font-size: 13.5pt;
      font-weight: 900;
      letter-spacing: 1px;
      line-height: 1;
    }
    .stamp-gratis-sub {
      font-size: 5.6pt;
      font-weight: 700;
      letter-spacing: 0.3px;
      margin-top: 2px;
    }
    .meta-row {
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 8.2pt;
      margin-bottom: 6px;
      padding: 0 2px;
    }
    .meta-row strong {
      color: #1b365d;
    }
    .meta-val {
      font-family: 'Courier New', monospace;
      font-weight: 700;
      color: #0f172a;
      border-bottom: 1px dotted #64748b;
      padding: 0 8px;
      display: inline-block;
      min-width: 105px;
      margin-left: 4px;
    }
    .main-grid {
      display: flex;
      gap: 10px;
      flex: 1;
      min-height: 0;
    }
    .col-left {
      flex: 1;
      display: flex;
      flex-direction: column;
      gap: 7px;
      min-height: 0;
    }
    .col-right {
      width: 58mm;
      display: flex;
      flex-direction: column;
      gap: 7px;
      min-height: 0;
    }
    .sec-box {
      border: 1px solid #94a3b8;
      border-radius: 4px;
      overflow: hidden;
      background: #ffffff;
    }
    .sec-box.is-grow {
      flex: 1;
      display: flex;
      flex-direction: column;
      min-height: 0;
    }
    .sec-head {
      background: #1b365d;
      color: #ffffff;
      font-size: 7.8pt;
      font-weight: 700;
      letter-spacing: 0.4px;
      padding: 4px 9px;
      border-bottom: 2px solid #c9a227;
      text-transform: uppercase;
      flex-shrink: 0;
    }
    .sec-body {
      padding: 7px 9px;
      font-size: 8.2pt;
    }
    .sec-body.is-grow {
      flex: 1;
      display: flex;
      flex-direction: column;
      justify-content: center;
    }
    table.info-tbl {
      width: 100%;
      border-collapse: collapse;
    }
    table.info-tbl td {
      padding: 3.5px 0;
      vertical-align: middle;
    }
    .lbl-col {
      width: 118px;
      font-weight: 700;
      color: #334155;
      font-size: 7.8pt;
    }
    .sep-col {
      width: 10px;
      text-align: center;
      font-weight: 700;
    }
    .val-line {
      border-bottom: 1px dotted #94a3b8;
      font-weight: 700;
      color: #0f172a;
      padding-bottom: 2px;
      font-size: 8.4pt;
    }
    .digit-boxes {
      display: inline-flex;
      border: 1px solid #1b365d;
      border-radius: 2px;
      overflow: hidden;
      vertical-align: middle;
    }
    .digit-cell {
      width: 17.5px;
      height: 20px;
      line-height: 20px;
      text-align: center;
      font-family: 'Courier New', monospace;
      font-weight: 700;
      font-size: 9.5pt;
      border-right: 1px solid #94a3b8;
      color: #0f172a;
      background: #f8fafc;
    }
    .digit-cell:last-child { border-right: none; }
    .digit-note {
      font-size: 7pt;
      color: #64748b;
      margin-left: 5px;
      font-weight: 600;
    }
    .ktp-table-wrap {
      flex: 1;
      display: flex;
      flex-direction: column;
    }
    table.ktp-list {
      width: 100%;
      height: 100%;
      border-collapse: collapse;
      font-size: 8.3pt;
    }
    table.ktp-list th {
      background: #f1f5f9;
      color: #1b365d;
      font-weight: 700;
      font-size: 7.4pt;
      padding: 4.5px 6px;
      border-bottom: 1px solid #cbd5e1;
      border-right: 1px solid #cbd5e1;
      text-align: center;
      height: 22px;
    }
    table.ktp-list th:last-child { border-right: none; }
    table.ktp-list td {
      padding: 4px 7px;
      border-bottom: 1px dotted #cbd5e1;
      border-right: 1px solid #e2e8f0;
      font-weight: 600;
      color: #0f172a;
      vertical-align: middle;
    }
    table.ktp-list td:last-child { border-right: none; }
    table.ktp-list tr:last-child td { border-bottom: none; }
    .mono { font-family: 'Courier New', monospace; font-weight: 700; }
    .chk-grid {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 7px 14px;
      padding: 2px 0;
    }
    .chk-item {
      display: flex;
      align-items: center;
      gap: 6px;
      font-size: 8pt;
      font-weight: 600;
      color: #0f172a;
    }
    .chk-box {
      width: 13px;
      height: 13px;
      border: 1.2px solid #1b365d;
      border-radius: 2px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      font-size: 9pt;
      font-weight: 800;
      line-height: 1;
      background: #ffffff;
      color: #1b365d;
      flex-shrink: 0;
    }
    .chk-box.is-checked {
      background: #1b365d;
      color: #ffffff;
    }
    .qr-box {
      text-align: center;
      padding: 8px 9px;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
    }
    .qr-img {
      width: 31mm;
      height: 31mm;
      border: 1px solid #cbd5e1;
      padding: 2px;
      border-radius: 4px;
      background: #ffffff;
      display: block;
      margin-bottom: 5px;
      object-fit: contain;
    }
    .qr-title {
      font-size: 7.8pt;
      font-weight: 800;
      color: #1b365d;
      margin-bottom: 2px;
    }
    .qr-desc {
      font-size: 6.8pt;
      color: #475569;
      line-height: 1.35;
    }
    .ttd-box {
      flex: 1;
      display: flex;
      flex-direction: column;
    }
    .ttd-body {
      flex: 1;
      padding: 8px 9px 9px 9px;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      text-align: center;
    }
    .ttd-role {
      font-size: 7.8pt;
      font-weight: 700;
      color: #334155;
    }
    .ttd-space {
      flex: 1;
      min-height: 16mm;
    }
    .ttd-name {
      font-size: 8.4pt;
      font-weight: 700;
      color: #0f172a;
      border-bottom: 1px solid #334155;
      padding-bottom: 2px;
      margin: 0 8px;
    }
    .ttd-caption {
      font-size: 6.8pt;
      color: #64748b;
      margin-top: 2px;
    }
  </style>
</head>
<body>
  <div class="resi-page">
    <div class="resi-frame">
      <div class="resi-header">
        <div class="header-left">
          <div>${getResiLogoBatamSvg_()}</div>
          <div class="instansi-text">
            <strong>PEMERINTAH KOTA BATAM</strong>
            <strong>KECAMATAN LUBUK BAJA</strong>
            <div>LOKET PELAYANAN UMUM</div>
            <div class="instansi-addr">Jl. Bunga Raya No. 03, Baloi Indah, Lubuk Baja, Batam</div>
          </div>
        </div>

        <div class="header-center">
          <div class="resi-title">RESI PENGURUSAN</div>
          <div class="resi-subtitle">${escapeHtml(cfg.subtitle)}</div>
          <div class="resi-warning">Untuk Pengambilan Berkas WAJIB membawa resi ini.</div>
        </div>

        <div class="header-right">
          <div class="stamp-gratis">
            <div class="stamp-gratis-main">GRATIS</div>
            <div class="stamp-gratis-sub">BEBAS BIAYA / TANPA PUNGUTAN</div>
          </div>
        </div>
      </div>

      <div class="meta-row">
        <div><strong>TANGGAL PENGURUSAN :</strong> <span class="meta-val">${escapeHtml(cfg.tglPengajuan || '-')}</span></div>
        <div><strong>NO. RESI :</strong> <span class="meta-val">${escapeHtml(cfg.noResi || '-')}</span></div>
      </div>

      <div class="main-grid">
        <div class="col-left">
          ${cfg.leftHtml}
        </div>

        <div class="col-right">
          <div class="sec-box">
            <div class="sec-head">Cek Status Berkas Mandiri</div>
            <div class="qr-box">
              <img src="${qrUrls.primary}" alt="QR Cek Status" class="qr-img" data-fallback-src="${qrUrls.fallback}" onerror="if(!this.dataset.fallbackState){this.dataset.fallbackState='switching';this.src=this.dataset.fallbackSrc;}else{this.dataset.fallbackState='failed';this.onerror=null;}">
              <div class="qr-title">SCAN UNTUK CEK STATUS ONLINE</div>
              <div class="qr-desc">Scan memakai Kamera HP / Google Lens lalu masukkan NIK untuk melacak status berkas secara real-time.</div>
            </div>
          </div>

          <div class="sec-box ttd-box">
            <div class="sec-head">Tanda Terima &amp; Pengesahan</div>
            <div class="ttd-body">
              <div class="ttd-role">PETUGAS PELAYANAN</div>
              <div class="ttd-space"></div>
              <div>
                <div class="ttd-name">${escapeHtml(cfg.petugas || '-')}</div>
                <div class="ttd-caption">Tanda Tangan &amp; Nama Terang</div>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  </div>
</body>
</html>`;
}

var resiPrintFallbackTimer_ = null;
var resiPrintDelayTimer_ = null;

function openResiPrintFrame_(htmlContent) {
  if (resiPrintFallbackTimer_) {
    clearTimeout(resiPrintFallbackTimer_);
    resiPrintFallbackTimer_ = null;
  }
  if (resiPrintDelayTimer_) {
    clearTimeout(resiPrintDelayTimer_);
    resiPrintDelayTimer_ = null;
  }

  var oldFrame = document.getElementById('printResiFrame');
  if (oldFrame) oldFrame.remove();

  var iframe = document.createElement('iframe');
  iframe.id = 'printResiFrame';
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  document.body.appendChild(iframe);

  var hasPrinted = false;
  function triggerPrint() {
    if (hasPrinted) return;
    if (!iframe || !iframe.isConnected || !iframe.contentWindow) return;
    hasPrinted = true;
    if (resiPrintFallbackTimer_) {
      clearTimeout(resiPrintFallbackTimer_);
      resiPrintFallbackTimer_ = null;
    }
    resiPrintDelayTimer_ = setTimeout(function() {
      resiPrintDelayTimer_ = null;
      if (!iframe || !iframe.isConnected || !iframe.contentWindow) return;
      iframe.contentWindow.focus();
      iframe.contentWindow.print();
    }, 200);
  }

  iframe.onload = function() {
    if (!iframe || !iframe.isConnected || !iframe.contentWindow) return;
    var frameDoc = iframe.contentWindow.document;
    var img = frameDoc ? frameDoc.querySelector('.qr-img') : null;
    if (img) {
      var onImgDone = function() {
        triggerPrint();
      };
      var onImgError = function() {
        if (img.dataset.fallbackState === 'switching') {
          img.dataset.fallbackState = 'tried';
          return;
        }
        triggerPrint();
      };
      if (!img.complete) {
        img.addEventListener('load', onImgDone, { once: true });
        img.addEventListener('error', onImgError);
      } else if (img.naturalWidth === 0 && img.dataset.fallbackSrc && !img.dataset.fallbackState) {
        img.dataset.fallbackState = 'tried';
        img.addEventListener('load', onImgDone, { once: true });
        img.addEventListener('error', triggerPrint, { once: true });
        img.src = img.dataset.fallbackSrc;
      } else {
        triggerPrint();
      }
    } else {
      triggerPrint();
    }
  };

  var doc = iframe.contentWindow.document;
  doc.open();
  doc.write(htmlContent);
  doc.close();

  resiPrintFallbackTimer_ = setTimeout(triggerPrint, 3500);
}

function renderAndPrintResiKTP_(groupItems) {
  if (!groupItems || !groupItems.length) return;
  var primary = groupItems[0];
  var listToPrint = groupItems.slice(0, 5);

  var rowsHtml = '';
  var hasPemula = false, hasHilang = false, hasRusak = false, lainnyaLabels = [];
  var noHpGabung = '';

  for (var i = 0; i < 5; i++) {
    var g = listToPrint[i];
    if (g) {
      var hpVal = g.noHp || g.noWhatsapp || '';
      if (!noHpGabung && hpVal && hpVal !== '-') noHpGabung = hpVal;
      var jnsU = (g.jnsPengajuan || '').toString().toUpperCase().trim();
      if (jnsU.indexOf('PEMULA') > -1 || jnsU.indexOf('BARU') > -1) hasPemula = true;
      else if (jnsU.indexOf('HILANG') > -1) hasHilang = true;
      else if (jnsU.indexOf('RUSAK') > -1 || jnsU.indexOf('GANTI') > -1) hasRusak = true;
      else if (jnsU && lainnyaLabels.indexOf(jnsU) === -1) lainnyaLabels.push(jnsU);

      rowsHtml += `
        <tr>
          <td style="text-align:center; width:30px;">${i + 1}.</td>
          <td>${escapeHtml(g.nama || '-')}</td>
          <td class="mono" style="width:146px;">${escapeHtml(g.nik || '-')}</td>
        </tr>
      `;
    } else {
      rowsHtml += `
        <tr>
          <td style="text-align:center; width:30px; color:#94a3b8;">${i + 1}.</td>
          <td></td>
          <td style="width:146px;"></td>
        </tr>
      `;
    }
  }

  var petugas = (currentUser && currentUser.nama) ? currentUser.nama : (primary.createdBy || '-');
  var lainnyaText = lainnyaLabels.length > 0 ? ('LAINNYA: ' + escapeHtml(lainnyaLabels.join(', '))) : 'PERUBAHAN DATA / LAINNYA';
  var noResiLabel = primary.idData || '-';
  if (listToPrint.length > 1) {
    noResiLabel = (primary.idData || '-') + ' (+' + (listToPrint.length - 1) + ' berkas)';
  }

  var leftHtml = `
    <div class="sec-box">
      <div class="sec-head">Data Pemohon / Kartu Keluarga</div>
      <div class="sec-body">
        <table class="info-tbl">
          <tr>
            <td class="lbl-col">NO. KARTU KELUARGA</td>
            <td class="sep-col">:</td>
            <td>${renderResiDigitBoxes_(primary.noKk, 16)}<span class="digit-note">(16 DIGIT)</span></td>
          </tr>
          <tr>
            <td class="lbl-col">NO. HP / WA</td>
            <td class="sep-col">:</td>
            <td><div class="val-line mono">${escapeHtml(noHpGabung || '-')}</div></td>
          </tr>
        </table>
      </div>
    </div>

    <div class="sec-box is-grow">
      <div class="sec-head">Nama Yang Mengajukan KTP</div>
      <div class="ktp-table-wrap">
        <table class="ktp-list">
          <thead>
            <tr>
              <th style="width:30px;">NO.</th>
              <th>NAMA PEMOHON (KTP)</th>
              <th style="width:146px;">NIK (16 DIGIT)</th>
            </tr>
          </thead>
          <tbody>${rowsHtml}</tbody>
        </table>
      </div>
    </div>

    <div class="sec-box">
      <div class="sec-head">Jenis Permohonan</div>
      <div class="sec-body">
        <div class="chk-grid">
          ${renderResiCheckItem_(hasPemula, 'KTP PEMULA / BARU')}
          ${renderResiCheckItem_(hasHilang, 'KTP HILANG')}
          ${renderResiCheckItem_(hasRusak, 'KTP RUSAK / PERGANTIAN')}
          ${renderResiCheckItem_(lainnyaLabels.length > 0, lainnyaText)}
        </div>
      </div>
    </div>
  `;

  var html = buildResiHtmlShell_({
    docTitle: 'Resi KTP - ' + (primary.idData || primary.nama || ''),
    subtitle: 'KARTU TANDA PENDUDUK ELEKTRONIK (KTP-el)',
    tglPengajuan: formatResiTgl_(primary.tglPengajuan),
    noResi: noResiLabel,
    petugas: petugas,
    leftHtml: leftHtml
  });

  openResiPrintFrame_(html);
}

function printResiKTP(idData, fallbackItem) {
  var item = (allDataList || []).find(function(x) { return idData && x.idData === idData; }) || fallbackItem;
  if (!item) {
    Swal.fire('Error', 'Data pengajuan KTP tidak ditemukan.', 'error');
    return;
  }

  if (!canPrintResiItem_(item)) {
    Swal.fire('Akses Dibatasi', 'Akun Operator hanya dapat mencetak resi dengan status MENUNGGU atau PROSES.', 'warning');
    return;
  }

  var cleanKk = (item.noKk || '').toString().replace(/\D/g, '');
  var targetDateKey = normalizeResiDateKey_(item.tglPengajuan);
  var candidates = [];
  var seenKeys = {};

  function addCandidate(row, isSameDate) {
    if (!row) return;
    var nikKey = (row.nik || '').toString().replace(/\D/g, '');
    var dateKey = normalizeResiDateKey_(row.tglPengajuan);
    var idKey = (row.idData && row.idData !== '-') ? ('ID:' + row.idData) : ('NIK:' + nikKey + '|' + dateKey);
    var altKey = nikKey ? ('NIK:' + nikKey + '|' + dateKey) : '';
    if (seenKeys[idKey] || (altKey && seenKeys[altKey])) return;
    seenKeys[idKey] = true;
    if (altKey) seenKeys[altKey] = true;
    candidates.push({
      data: row,
      sameDate: isSameDate,
      isCurrent: (row.idData && item.idData && row.idData === item.idData) || (row === item)
    });
  }

  addCandidate(item, true);

  if (cleanKk.length === 16 && Array.isArray(allDataList)) {
    allDataList.forEach(function(row) {
      if (!row) return;
      if (!canPrintResiItem_(row)) return;

      var rowKk = (row.noKk || '').toString().replace(/\D/g, '');
      if (rowKk !== cleanKk) return;

      var rowDateKey = normalizeResiDateKey_(row.tglPengajuan);
      var isSameDate = (rowDateKey === targetDateKey);
      var isAktif = normalizeStatusKey_(row.status) !== 'SUDAH DIAMBIL';

      if (isSameDate || isAktif) {
        addCandidate(row, isSameDate);
      }
    });
  }

  if (candidates.length <= 1) {
    renderAndPrintResiKTP_([item]);
    return;
  }

  candidates.sort(function(a, b) {
    if (a.isCurrent !== b.isCurrent) return a.isCurrent ? -1 : 1;
    if (a.sameDate !== b.sameDate) return a.sameDate ? -1 : 1;
    return String(a.data.idData || '').localeCompare(String(b.data.idData || ''));
  });

  var checkedCount = 0;
  var listHtml = '<div class="text-start small">';
  listHtml += '<p class="mb-2">Ditemukan <strong>' + candidates.length + ' pengajuan KTP</strong> dengan No. KK <strong class="font-monospace">' + escapeHtml(cleanKk) + '</strong>. Centang pemohon yang ingin digabung ke dalam <strong>1 lembar resi</strong> (maks. 5 orang):</p>';
  listHtml += '<div style="max-height:240px; overflow-y:auto;" class="border rounded p-2 bg-light">';

  candidates.forEach(function(c, idx) {
    var shouldCheck = (c.isCurrent || c.sameDate) && checkedCount < 5;
    if (shouldCheck) checkedCount++;
    var badgeTgl = c.sameDate
      ? '<span class="badge bg-primary ms-1">Tgl Sama</span>'
      : '<span class="badge bg-secondary ms-1">' + escapeHtml(formatResiTgl_(c.data.tglPengajuan)) + '</span>';

    listHtml += `
      <label class="d-flex align-items-start gap-2 p-2 mb-1 bg-white border rounded" style="cursor:pointer;">
        <input type="checkbox" class="form-check-input mt-1 chk-resi-gabung" value="${idx}" ${shouldCheck ? 'checked' : ''}>
        <div class="flex-grow-1">
          <div class="fw-bold text-dark">${escapeHtml(c.data.nama || '-')} ${badgeTgl}</div>
          <div class="text-muted" style="font-size:11.5px;">
            NIK: <span class="font-monospace">${escapeHtml(c.data.nik || '-')}</span> &bull; ${escapeHtml(c.data.jnsPengajuan || '-')}
          </div>
        </div>
      </label>
    `;
  });

  listHtml += '</div></div>';

  Swal.fire({
    icon: 'question',
    title: 'Gabung 1 Resi Satu KK?',
    html: listHtml,
    width: 520,
    showDenyButton: true,
    showCancelButton: true,
    confirmButtonText: '<i class="bi bi-printer me-1"></i> Cetak 1 Resi Gabungan',
    denyButtonText: 'Cetak 1 Orang Saja',
    cancelButtonText: 'Batal',
    confirmButtonColor: '#0d6efd',
    denyButtonColor: '#6c757d',
    preConfirm: function() {
      var checkedEls = Swal.getPopup().querySelectorAll('.chk-resi-gabung:checked');
      if (!checkedEls.length) {
        Swal.showValidationMessage('Pilih minimal 1 pemohon untuk dicetak.');
        return false;
      }
      if (checkedEls.length > 5) {
        Swal.showValidationMessage('Maksimal 5 pemohon dalam 1 lembar resi.');
        return false;
      }
      var selected = [];
      checkedEls.forEach(function(el) {
        var i = parseInt(el.value, 10);
        if (candidates[i]) selected.push(candidates[i].data);
      });
      return selected;
    }
  }).then(function(res) {
    if (res.isConfirmed && res.value) {
      renderAndPrintResiKTP_(res.value);
    } else if (res.isDenied) {
      renderAndPrintResiKTP_([item]);
    }
  });
}

function printResiKematian(idData, fallbackItem) {
  var item = (allKematianList || []).find(function(x) { return idData && x.idData === idData; }) || fallbackItem;
  if (!item) {
    Swal.fire('Error', 'Data pengajuan Akte Kematian tidak ditemukan.', 'error');
    return;
  }

  if (!canPrintResiItem_(item)) {
    Swal.fire('Akses Dibatasi', 'Akun Operator hanya dapat mencetak resi dengan status MENUNGGU atau PROSES.', 'warning');
    return;
  }

  var petugas = (currentUser && currentUser.nama) ? currentUser.nama : (item.createdBy || item.operator || '-');
  var isCetakKtp = (item.cetakKtp || '').toString().toUpperCase().trim() === 'YA';
  var isCetakKk = (item.cetakKk || '').toString().toUpperCase().trim() === 'YA';

  var leftHtml = `
    <div class="sec-box is-grow">
      <div class="sec-head">Data Almarhum / Almarhumah</div>
      <div class="sec-body is-grow">
        <table class="info-tbl">
          <tr>
            <td class="lbl-col">NAMA ALMARHUM</td>
            <td class="sep-col">:</td>
            <td><div class="val-line">${escapeHtml(item.namaMeninggal || '-')}</div></td>
          </tr>
          <tr>
            <td class="lbl-col">NIK MENINGGAL</td>
            <td class="sep-col">:</td>
            <td>${renderResiDigitBoxes_(item.nikMeninggal, 16)}<span class="digit-note">(16 DIGIT)</span></td>
          </tr>
          <tr>
            <td class="lbl-col">NO. KK / KEPALA KEL.</td>
            <td class="sep-col">:</td>
            <td><div class="val-line"><span class="mono">${escapeHtml(item.noKk || '-')}</span> &bull; ${escapeHtml(item.namaKepala || '-')}</div></td>
          </tr>
          <tr>
            <td class="lbl-col">TGL / TEMPAT WAFAT</td>
            <td class="sep-col">:</td>
            <td><div class="val-line">${escapeHtml(formatResiTgl_(item.tglKematian))} &bull; ${escapeHtml(item.tempatKematian || '-')}</div></td>
          </tr>
        </table>
      </div>
    </div>

    <div class="sec-box">
      <div class="sec-head">Data Pelapor</div>
      <div class="sec-body">
        <table class="info-tbl">
          <tr>
            <td class="lbl-col">NAMA PELAPOR</td>
            <td class="sep-col">:</td>
            <td><div class="val-line">${escapeHtml(item.namaPelapor || '-')} (${escapeHtml(item.hubungan || '-')})</div></td>
          </tr>
          <tr>
            <td class="lbl-col">NIK PELAPOR</td>
            <td class="sep-col">:</td>
            <td><div class="val-line mono">${escapeHtml(item.nikPelapor || '-')}</div></td>
          </tr>
          <tr>
            <td class="lbl-col">NO. HP / WA PELAPOR</td>
            <td class="sep-col">:</td>
            <td><div class="val-line mono">${escapeHtml(item.noHpPelapor || '-')}</div></td>
          </tr>
        </table>
      </div>
    </div>

    <div class="sec-box">
      <div class="sec-head">Dokumen Yang Diurus</div>
      <div class="sec-body">
        <div class="chk-grid">
          ${renderResiCheckItem_(true, 'KUTIPAN AKTE KEMATIAN')}
          ${renderResiCheckItem_(isCetakKk, 'CETAK KARTU KELUARGA (KK)')}
          ${renderResiCheckItem_(isCetakKtp, 'CETAK KTP-el (PASANGAN)')}
        </div>
      </div>
    </div>
  `;

  var html = buildResiHtmlShell_({
    docTitle: 'Resi Akte Kematian - ' + (item.idData || item.namaMeninggal || ''),
    subtitle: 'PENGURUSAN AKTE KEMATIAN',
    tglPengajuan: formatResiTgl_(item.tglPengajuan),
    noResi: item.idData || '-',
    petugas: petugas,
    leftHtml: leftHtml
  });

  openResiPrintFrame_(html);
}


// ==========================================================
// INFO DATA DIPERBARUI SESUAI HASIL PENCARIAN PUBLIK
// ==========================================================
var activePublicSearchType = 'ktp';
var publicSearchReqSeq = 0;

function getPublicUpdateTargetEl_(mode) {
  var isKm = (mode || activePublicSearchType) === 'kematian';
  var elKm = document.getElementById('publicUpdateInfoKematian');
  var elMain = document.getElementById('publicUpdateInfo');
  return (isKm && elKm) ? elKm : elMain;
}

function hidePublicUpdateHint_() {
  publicSearchReqSeq++;
  ['publicUpdateInfo', 'publicUpdateInfoKematian'].forEach(function(id) {
    var el = document.getElementById(id);
    if (el) {
      el.classList.add('d-none');
      el.innerHTML = '';
    }
  });
}

function renderPublicUpdateResult_(info, mode) {
  var el = getPublicUpdateTargetEl_(mode);
  if (!el) return;

  if (!info) {
    el.classList.add('d-none');
    el.innerHTML = '';
    return;
  }

  el.innerHTML = 'Diperbarui ' + escapeHtml(info.updatedAt || '-');
  el.classList.remove('d-none');
}

function triggerPublicUpdateLookupUnified_(mode, keyword) {
  var cleanKw = String(keyword || '').trim();
  if (cleanKw.length < 4) {
    hidePublicUpdateHint_();
    return;
  }

  var reqId = ++publicSearchReqSeq;
  var targetMode = (String(mode || '').toLowerCase() === 'kematian') ? 'kematian' : 'ktp';

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqId !== publicSearchReqSeq) return;
      if (res && res.success && res.data) {
        renderPublicUpdateResult_(res.data, targetMode);
      } else {
        hidePublicUpdateHint_();
      }
    })
    .withFailureHandler(function() {
      if (reqId !== publicSearchReqSeq) return;
      hidePublicUpdateHint_();
    })
    .getPublicUpdateInfoByQuery(targetMode, cleanKw);
}

document.addEventListener('DOMContentLoaded', function() {
  hidePublicUpdateHint_();

  var unifiedInp = document.getElementById('publicSearchInputUnified');
  var clearBtn = document.getElementById('btnClearPublicSearch');
  if (unifiedInp) {
    unifiedInp.addEventListener('input', function() {
      var hasVal = !!(unifiedInp.value || '').trim();
      if (clearBtn) clearBtn.classList.toggle('d-none', !hasVal);
      if (!hasVal) {
        if (typeof publicMainSearchSeq !== 'undefined') publicMainSearchSeq++;
        safeToggleDisplay('publicSearchLoading', false);
        hidePublicUpdateHint_();
        safeToggleDisplay('publicResultContainerWrap', false);
        safeToggleDisplay('publicResultContainer', false);
      }
    });
  }
});


// ==========================================================
// MODUL LAPORAN PDF PENGAJUAN KTP (FILTER TANGGAL + TOTAL BLANGKO)
// ==========================================================
function getTodayYmdLocal_() {
  var d = new Date();
  var yyyy = d.getFullYear();
  var mm = ('0' + (d.getMonth() + 1)).slice(-2);
  var dd = ('0' + d.getDate()).slice(-2);
  return yyyy + '-' + mm + '-' + dd;
}

function isStatusLaporanKtpPdfValid_(statusVal) {
  var st = (statusVal || '').toString().toUpperCase().replace(/\s+/g, ' ').trim();
  return (st === 'SELESAI' || st === 'SUDAH DIAMBIL' || st === 'SUDAH DI AMBIL');
}

function filterLaporanKtpPdfRows_(res) {
  var statusById = {};
  if (typeof allDataList !== 'undefined' && Array.isArray(allDataList)) {
    allDataList.forEach(function(item) {
      if (item && item.idData) {
        statusById[String(item.idData).trim()] = item.status || '';
      }
    });
  }

  var rawRows = Array.isArray(res.rows) ? res.rows : [];
  var filteredRows = rawRows.filter(function(row) {
    if (!row) return false;
    var idKey = String(row.idData || '').trim();
    var st = (row.status !== undefined && row.status !== null && String(row.status).trim() !== '')
      ? row.status
      : (Object.prototype.hasOwnProperty.call(statusById, idKey) ? statusById[idKey] : '');

    if (st !== '') {
      return isStatusLaporanKtpPdfValid_(st);
    }

    // Fallback jika server belum mengirim field status dan baris belum ada di cache tabel
    var jml = parseInt(row.jumlahBlangko, 10) || 0;
    var hasTglCetak = row.tglCetak && String(row.tglCetak).trim() !== '' && String(row.tglCetak).trim() !== '-';
    return jml > 0 || hasTglCetak;
  });

  var totalBlangko = filteredRows.reduce(function(sum, r) {
    return sum + (parseInt(r.jumlahBlangko, 10) || 0);
  }, 0);

  return Object.assign({}, res, {
    rows: filteredRows,
    totalData: filteredRows.length,
    totalBlangko: totalBlangko
  });
}

function openModalLaporanKtpPdf() {
  var today = getTodayYmdLocal_();
  var firstDay = today.substring(0, 8) + '01';

  Swal.fire({
    title: '<i class="bi bi-file-earmark-pdf-fill text-danger me-2"></i>Laporan Pengajuan KTP (PDF)',
    html: `
      <div class="text-start small">
        <p class="text-muted mb-3">
          Pilih rentang <strong>Tanggal Pengajuan</strong>. Laporan ini hanya menampilkan data berstatus <strong>SELESAI</strong> dan <strong>SUDAH DIAMBIL</strong>, diurutkan dari tanggal awal ke tanggal akhir beserta <strong>Jumlah Keseluruhan Blangko</strong>.
        </p>
        <div class="row g-2">
          <div class="col-6">
            <label for="lapKtpTglAwal" class="form-label fw-bold mb-1">Tanggal Pengajuan Awal</label>
            <input type="date" id="lapKtpTglAwal" class="form-control form-control-sm" value="${firstDay}">
          </div>
          <div class="col-6">
            <label for="lapKtpTglAkhir" class="form-label fw-bold mb-1">Tanggal Pengajuan Akhir</label>
            <input type="date" id="lapKtpTglAkhir" class="form-control form-control-sm" value="${today}">
          </div>
        </div>
      </div>
    `,
    width: 480,
    showCancelButton: true,
    confirmButtonText: '<i class="bi bi-download me-1"></i> Unduh PDF',
    cancelButtonText: 'Batal',
    confirmButtonColor: '#dc3545',
    preConfirm: function() {
      var tglAwal = (document.getElementById('lapKtpTglAwal') || {}).value || '';
      var tglAkhir = (document.getElementById('lapKtpTglAkhir') || {}).value || '';
      if (!tglAwal || !tglAkhir) {
        Swal.showValidationMessage('Tanggal awal dan tanggal akhir wajib diisi.');
        return false;
      }
      if (tglAwal > tglAkhir) {
        Swal.showValidationMessage('Tanggal awal tidak boleh melebihi tanggal akhir.');
        return false;
      }
      return { tglAwal: tglAwal, tglAkhir: tglAkhir };
    }
  }).then(function(result) {
    if (!result.isConfirmed || !result.value) return;
    fetchAndGenerateLaporanKtpPdf_(result.value.tglAwal, result.value.tglAkhir);
  });
}

function fetchAndGenerateLaporanKtpPdf_(tglAwal, tglAkhir) {
  var reqToken = (typeof currentToken !== 'undefined' && currentToken) ? currentToken : '';
  if (!reqToken) {
    Swal.fire('Sesi Habis', 'Silakan login kembali terlebih dahulu.', 'error');
    return;
  }

  showLoadingSwal_(
    'Menyiapkan Laporan PDF...',
    'Mengambil & menyaring data berstatus SELESAI / SUDAH DIAMBIL'
  );

  google.script.run
    .withSuccessHandler(function(res) {
      if (currentToken !== reqToken) return;
      Swal.close();
      if (!res || !res.success) {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Gagal', (res && res.message) ? res.message : 'Gagal mengambil data laporan.', 'error');
        return;
      }

      var filteredRes = filterLaporanKtpPdfRows_(res);
      filteredRes.tglAwalYmd = filteredRes.tglAwalYmd || tglAwal;
      filteredRes.tglAkhirYmd = filteredRes.tglAkhirYmd || tglAkhir;

      if (!filteredRes.rows || filteredRes.rows.length === 0) {
        Swal.fire('Data Kosong', 'Tidak ada pengajuan KTP berstatus SELESAI atau SUDAH DIAMBIL pada periode ' + (filteredRes.tglAwal || tglAwal) + ' s.d. ' + (filteredRes.tglAkhir || tglAkhir) + '.', 'info');
        return;
      }

      var hasJsPdfAutoTable = !!(
        window.jspdf &&
        window.jspdf.jsPDF &&
        window.jspdf.jsPDF.API &&
        typeof window.jspdf.jsPDF.API.autoTable === 'function'
      );

      if (hasJsPdfAutoTable) {
        buildLaporanKtpJsPdf_(filteredRes);
      } else {
        printLaporanKtpFallback_(filteredRes);
      }
    })
    .withFailureHandler(function(err) {
      if (currentToken !== reqToken) return;
      Swal.close();
      Swal.fire('Error', err ? err.toString() : 'Terjadi kesalahan koneksi server.', 'error');
    })
    .getLaporanKtpPdfData(reqToken, tglAwal, tglAkhir);
}

function buildLaporanKtpJsPdf_(res) {
  var jsPDF = window.jspdf.jsPDF;
  var doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
  var pageW = doc.internal.pageSize.getWidth();
  var pageH = doc.internal.pageSize.getHeight();
  var petugas = (currentUser && currentUser.nama) ? currentUser.nama : '-';
  var nowStr = new Date().toLocaleString('id-ID', {
    day: '2-digit', month: '2-digit', year: 'numeric',
    hour: '2-digit', minute: '2-digit',
    timeZone: 'Asia/Jakarta'
  }) + ' WIB';

  doc.setTextColor(27, 54, 93);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(12);
  doc.text('PEMERINTAH KOTA BATAM - KECAMATAN LUBUK BAJA', pageW / 2, 12, { align: 'center' });

  doc.setFontSize(11);
  doc.text('LAPORAN PENGAJUAN KARTU TANDA PENDUDUK ELEKTRONIK (KTP-el)', pageW / 2, 17.5, { align: 'center' });

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.5);
  doc.setTextColor(71, 85, 105);
  doc.text('Loket Pelayanan Umum - Jl. Bunga Raya No. 03, Baloi Indah, Lubuk Baja, Kota Batam', pageW / 2, 22, { align: 'center' });

  doc.setDrawColor(27, 54, 93);
  doc.setLineWidth(0.6);
  doc.line(10, 24.5, pageW - 10, 24.5);
  doc.setDrawColor(201, 162, 39);
  doc.setLineWidth(0.3);
  doc.line(10, 25.5, pageW - 10, 25.5);

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.5);
  doc.setTextColor(15, 23, 42);
  doc.text('Periode Tanggal Pengajuan : ' + (res.tglAwal || '-') + ' s.d. ' + (res.tglAkhir || '-') + '   |   Status: SELESAI & SUDAH DIAMBIL', 10, 30.5);

  doc.setFont('helvetica', 'normal');
  doc.text('Total Data: ' + res.totalData + ' pengajuan  |  Dicetak: ' + nowStr, pageW - 10, 30.5, { align: 'right' });

  var bodyRows = res.rows.map(function(row, idx) {
    var jmlBlangko = (row.jumlahBlangko !== undefined && row.jumlahBlangko !== null && row.jumlahBlangko !== '')
      ? String(row.jumlahBlangko)
      : '-';
    return [
      idx + 1,
      row.idData || '-',
      row.nama || '-',
      row.noKk || '-',
      row.nik || '-',
      row.kelurahan || '-',
      row.jnsPengajuan || '-',
      row.tglPengajuan || '-',
      jmlBlangko,
      row.tglCetak || '-',
      row.catatan || '-'
    ];
  });

  bodyRows.push([
    {
      content: 'JUMLAH KESELURUHAN BLANGKO',
      colSpan: 8,
      styles: { halign: 'right', fontStyle: 'bold', fillColor: [226, 232, 240], textColor: [15, 23, 42] }
    },
    {
      content: String(res.totalBlangko),
      styles: { halign: 'center', fontStyle: 'bold', fillColor: [226, 232, 240], textColor: [27, 54, 93], fontSize: 8.5 }
    },
    {
      content: 'Total: ' + res.totalData + ' Berkas',
      colSpan: 2,
      styles: { halign: 'left', fontStyle: 'bold', fillColor: [226, 232, 240], textColor: [51, 65, 85] }
    }
  ]);

  doc.autoTable({
    startY: 33,
    margin: { left: 10, right: 10, bottom: 14 },
    head: [[
      'NO', 'ID DATA', 'NAMA', 'NO KK', 'NIK', 'KELURAHAN',
      'JENIS PENGAJUAN', 'TGL PENGAJUAN', 'JUMLAH BLANGKO', 'TGL CETAK', 'CATATAN'
    ]],
    body: bodyRows,
    theme: 'grid',
    styles: {
      font: 'helvetica',
      fontSize: 7.2,
      cellPadding: 1.8,
      valign: 'middle',
      lineColor: [203, 213, 225],
      lineWidth: 0.2,
      textColor: [15, 23, 42],
      overflow: 'linebreak'
    },
    headStyles: {
      fillColor: [27, 54, 93],
      textColor: [255, 255, 255],
      fontStyle: 'bold',
      halign: 'center',
      fontSize: 6.9
    },
    alternateRowStyles: {
      fillColor: [248, 250, 252]
    },
    columnStyles: {
      0:  { cellWidth: 9,  halign: 'center' },
      1:  { cellWidth: 28, halign: 'left' },
      2:  { cellWidth: 35, halign: 'left' },
      3:  { cellWidth: 30, halign: 'center' },
      4:  { cellWidth: 30, halign: 'center' },
      5:  { cellWidth: 25, halign: 'left' },
      6:  { cellWidth: 27, halign: 'left' },
      7:  { cellWidth: 22, halign: 'center' },
      8:  { cellWidth: 20, halign: 'center' },
      9:  { cellWidth: 21, halign: 'center' },
      10: { cellWidth: 30, halign: 'left' }
    }
  });

  var finalY = (doc.lastAutoTable && doc.lastAutoTable.finalY) ? doc.lastAutoTable.finalY + 8 : 150;
  if (finalY + 28 > pageH - 10) {
    doc.addPage();
    finalY = 20;
  }

  var signX = pageW - 45;
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.5);
  doc.setTextColor(15, 23, 42);
  doc.text('Batam, ' + new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'long', year: 'numeric', timeZone: 'Asia/Jakarta' }), signX, finalY, { align: 'center' });
  doc.text('Petugas Pelayanan,', signX, finalY + 5, { align: 'center' });

  doc.setFont('helvetica', 'bold');
  doc.text(petugas, signX, finalY + 22, { align: 'center' });
  doc.setDrawColor(51, 65, 85);
  doc.setLineWidth(0.3);
  doc.line(signX - 24, finalY + 23.2, signX + 24, finalY + 23.2);

  var totalPages = doc.internal.getNumberOfPages();
  for (var p = 1; p <= totalPages; p++) {
    doc.setPage(p);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.5);
    doc.setTextColor(100, 116, 139);
    doc.text('Laporan Pengajuan KTP - Kecamatan Lubuk Baja', 10, pageH - 6);
    doc.text('Halaman ' + p + ' dari ' + totalPages, pageW - 10, pageH - 6, { align: 'right' });
  }

  var startYmd = String(res.tglAwalYmd || res.tglAwal || 'AWAL').replace(/[^\w-]/g, '_');
  var endYmd = String(res.tglAkhirYmd || res.tglAkhir || 'AKHIR').replace(/[^\w-]/g, '_');
  var fileName = 'Laporan_Pengajuan_KTP_' + startYmd + '_sd_' + endYmd + '.pdf';
  doc.save(fileName);
}

function printLaporanKtpFallback_(res) {
  var petugas = (currentUser && currentUser.nama) ? currentUser.nama : '-';
  var trHtml = res.rows.map(function(row, idx) {
    var jmlBlangko = (row.jumlahBlangko !== undefined && row.jumlahBlangko !== null && row.jumlahBlangko !== '')
      ? String(row.jumlahBlangko)
      : '-';
    return `
      <tr>
        <td class="tc">${idx + 1}</td>
        <td>${escapeHtml(row.idData || '-')}</td>
        <td>${escapeHtml(row.nama || '-')}</td>
        <td class="tc mono">${escapeHtml(row.noKk || '-')}</td>
        <td class="tc mono">${escapeHtml(row.nik || '-')}</td>
        <td>${escapeHtml(row.kelurahan || '-')}</td>
        <td>${escapeHtml(row.jnsPengajuan || '-')}</td>
        <td class="tc">${escapeHtml(row.tglPengajuan || '-')}</td>
        <td class="tc fw">${escapeHtml(jmlBlangko)}</td>
        <td class="tc">${escapeHtml(row.tglCetak || '-')}</td>
        <td>${escapeHtml(row.catatan || '-')}</td>
      </tr>
    `;
  }).join('');

  var html = `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <title>Laporan Pengajuan KTP ${escapeHtml(res.tglAwal)} - ${escapeHtml(res.tglAkhir)}</title>
  <style>
    @page { size: A4 landscape; margin: 10mm; }
    * { box-sizing: border-box; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
    body { font-family: Arial, Helvetica, sans-serif; font-size: 8pt; color: #0f172a; margin: 0; }
    .kop { text-align: center; border-bottom: 2px solid #1b365d; padding-bottom: 6px; margin-bottom: 8px; }
    .kop h2 { margin: 0; font-size: 12pt; color: #1b365d; }
    .kop h3 { margin: 2px 0; font-size: 10.5pt; color: #1b365d; }
    .kop p { margin: 0; font-size: 8pt; color: #475569; }
    .meta { display: flex; justify-content: space-between; margin-bottom: 6px; font-weight: 700; }
    table { width: 100%; border-collapse: collapse; }
    th, td { border: 1px solid #cbd5e1; padding: 4px 5px; vertical-align: middle; }
    th { background: #1b365d; color: #fff; font-size: 7.2pt; text-align: center; }
    tbody tr:nth-child(even) { background: #f8fafc; }
    .total-row td { background: #e2e8f0 !important; font-weight: 700; }
    .tc { text-align: center; }
    .tr { text-align: right; }
    .fw { font-weight: 700; }
    .mono { font-family: 'Courier New', monospace; }
    .ttd { margin-top: 18px; width: 220px; margin-left: auto; text-align: center; }
    .ttd-space { height: 48px; }
    .ttd-name { font-weight: 700; border-bottom: 1px solid #334155; padding-bottom: 2px; }
  </style>
</head>
<body>
  <div class="kop">
    <h2>PEMERINTAH KOTA BATAM - KECAMATAN LUBUK BAJA</h2>
    <h3>LAPORAN PENGAJUAN KARTU TANDA PENDUDUK ELEKTRONIK (KTP-el)</h3>
    <p>Loket Pelayanan Umum - Jl. Bunga Raya No. 03, Baloi Indah, Lubuk Baja, Kota Batam</p>
  </div>
  <div class="meta">
    <div>Periode Tanggal Pengajuan: ${escapeHtml(res.tglAwal)} s.d. ${escapeHtml(res.tglAkhir)} | Status: SELESAI &amp; SUDAH DIAMBIL</div>
    <div>Total Data: ${res.totalData} Pengajuan</div>
  </div>
  <table>
    <thead>
      <tr>
        <th>NO</th><th>ID DATA</th><th>NAMA</th><th>NO KK</th><th>NIK</th><th>KELURAHAN</th>
        <th>JENIS PENGAJUAN</th><th>TGL PENGAJUAN</th><th>JUMLAH BLANGKO</th><th>TGL CETAK</th><th>CATATAN</th>
      </tr>
    </thead>
    <tbody>
      ${trHtml}
      <tr class="total-row">
        <td colspan="8" class="tr">JUMLAH KESELURUHAN BLANGKO</td>
        <td class="tc">${res.totalBlangko}</td>
        <td colspan="2">Total: ${res.totalData} Pengajuan</td>
      </tr>
    </tbody>
  </table>
  <div class="ttd">
    <div>Petugas Pelayanan,</div>
    <div class="ttd-space"></div>
    <div class="ttd-name">${escapeHtml(petugas)}</div>
  </div>
</body>
</html>`;

  openResiPrintFrame_(html);
}


// ==========================================================
// 15. INISIALISASI SESI & EVENT LISTENER SAAT DOM READY
// ==========================================================
function initAppSession() {
  var opChatModal = document.getElementById('modalOperatorChat');
  if (opChatModal) {
    opChatModal.addEventListener('hidden.bs.modal', function() {
      closeOperatorChatModal();
    });
  }

  var savedToken = sessionStorage.getItem('ktp_token');
  var savedUser = sessionStorage.getItem('ktp_user');

  if (savedToken && savedUser) {
    try {
      var parsedUser = JSON.parse(savedUser);
      if (!parsedUser || typeof parsedUser !== 'object') {
        throw new Error('Invalid session user');
      }
      currentToken = savedToken;
      currentUser = parsedUser;

      var nameEl = document.getElementById('adminNavName');
      var roleEl = document.getElementById('adminRoleBadge');
      if (nameEl) nameEl.innerText = currentUser.nama;
      if (roleEl) roleEl.innerText = currentUser.role;

      showAdminView();
      return;
    } catch (e) {
      currentToken = null;
      currentUser = null;
      sessionStorage.removeItem('ktp_token');
      sessionStorage.removeItem('ktp_user');
    }
  }

  // Jika dibuka dengan ?mode=operator, langsung tampilkan halaman Login
  var urlMode = '';
  try {
    urlMode = (new URLSearchParams(window.location.search).get('mode') || '').toLowerCase().trim();
  } catch (e) {}

  if (urlMode === 'operator' || (typeof APP_MODE !== 'undefined' && APP_MODE === 'operator')) {
    showLoginView();
  } else {
    showPublicView();
  }
}

if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', initAppSession);
} else {
  initAppSession();
}


// ==========================================================
// MODUL SALIN KOLOM NIK (SALIN SEMUA & KETUK 1 NIK LANGSUNG)
// ==========================================================
function copyTextToClipboardSafe_(text, onSuccess, onFail) {
  function fallbackCopy() {
    try {
      var ta = document.createElement('textarea');
      ta.value = text;
      ta.setAttribute('readonly', '');
      ta.style.position = 'fixed';
      ta.style.top = '0';
      ta.style.left = '-9999px';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.focus();
      ta.select();
      ta.setSelectionRange(0, 999999);
      var ok = document.execCommand('copy');
      document.body.removeChild(ta);
      if (ok) {
        if (onSuccess) onSuccess();
      } else if (onFail) {
        onFail();
      }
    } catch (e) {
      if (onFail) onFail();
    }
  }

  if (navigator.clipboard && window.isSecureContext) {
    navigator.clipboard.writeText(text).then(function() {
      if (onSuccess) onSuccess();
    }).catch(function() {
      fallbackCopy();
    });
  } else {
    fallbackCopy();
  }
}

function showCopyNikToast_(msg) {
  if (typeof Swal !== 'undefined') {
    Swal.fire({
      toast: true,
      position: 'top',
      icon: 'success',
      title: msg,
      showConfirmButton: false,
      timer: 1800,
      timerProgressBar: true
    });
  } else {
    alert(msg);
  }
}

function findTabelPengajuanKtp_() {
  var headings = document.querySelectorAll('h4, h5, h6');
  for (var i = 0; i < headings.length; i++) {
    if ((headings[i].textContent || '').toUpperCase().indexOf('DAFTAR PENGAJUAN KTP') > -1) {
      var card = headings[i].closest('.card');
      if (card) {
        var tbl = card.querySelector('table');
        if (tbl) return tbl;
      }
    }
  }
  return document.querySelector('table');
}

function salinSemuaNikKtp() {
  var nikList = [];

  if (typeof filteredDataList !== 'undefined' && Array.isArray(filteredDataList)) {
    filteredDataList.forEach(function(item) {
      if (!item) return;
      var raw = String(item.nik || '').replace(/\D/g, '');
      if (raw.length >= 16) {
        nikList.push(raw.substring(0, 16));
      }
    });
  } else {
    var table = findTabelPengajuanKtp_();
    if (!table) {
      Swal.fire('Info', 'Tabel Daftar Pengajuan KTP tidak ditemukan.', 'info');
      return;
    }

    var ths = table.querySelectorAll('thead th');
    var nikColIdx = -1;
    for (var i = 0; i < ths.length; i++) {
      var label = (ths[i].textContent || '').toUpperCase().replace(/[^A-Z]/g, '');
      if (label === 'NIK') {
        nikColIdx = i;
        break;
      }
    }

    if (nikColIdx === -1) {
      Swal.fire('Info', 'Kolom NIK tidak ditemukan pada tabel.', 'info');
      return;
    }

    var rows = Array.prototype.slice.call(table.querySelectorAll('tbody tr'));
    rows.forEach(function(tr) {
      if (tr.style && tr.style.display === 'none') return;
      var cells = tr.querySelectorAll('td');
      if (!cells || cells.length <= nikColIdx) return;
      var raw = (cells[nikColIdx].textContent || '').replace(/\D/g, '');
      if (raw.length >= 16) {
        nikList.push(raw.substring(0, 16));
      }
    });
  }

  if (nikList.length === 0) {
    Swal.fire('Data Kosong', 'Tidak ada NIK yang tampil untuk disalin.', 'info');
    return;
  }

  var joinedText = nikList.join('\n');
  copyTextToClipboardSafe_(
    joinedText,
    function() {
      showCopyNikToast_(nikList.length + ' NIK berhasil disalin!');
    },
    function() {
      Swal.fire({
        title: 'Salin ' + nikList.length + ' NIK',
        html: '<textarea id="manualCopyNikBox" class="form-control font-monospace small" rows="8" readonly>' + escapeHtml(joinedText) + '</textarea>',
        confirmButtonText: 'Tutup',
        didOpen: function() {
          var box = document.getElementById('manualCopyNikBox');
          if (box) { box.focus(); box.select(); }
        }
      });
    }
  );
}

document.addEventListener('click', function(e) {
  var td = e.target && e.target.closest ? e.target.closest('table tbody td') : null;
  if (!td) return;
  if (td.querySelector('button, a, input, select')) return;

  var rawText = (td.textContent || '').trim();
  if (!/^\d{16}$/.test(rawText)) return;

  var labelPrefix = 'NIK';
  var tbl = td.closest('table');
  if (tbl && typeof td.cellIndex === 'number') {
    var ths = tbl.querySelectorAll('thead th');
    var headerText = (ths && ths[td.cellIndex]) ? (ths[td.cellIndex].textContent || '').toUpperCase() : '';
    if (headerText.indexOf('KK') > -1 && headerText.indexOf('NIK') === -1) {
      labelPrefix = 'No. KK';
    } else if (!headerText) {
      var prevTd = td.previousElementSibling;
      var prevText = prevTd ? (prevTd.textContent || '').toUpperCase() : '';
      if (prevText.indexOf('KK') > -1 && prevText.indexOf('NIK') === -1) {
        labelPrefix = 'No. KK';
      }
    }
  }

  copyTextToClipboardSafe_(rawText, function() {
    if (td._copyFlashTimer) {
      clearTimeout(td._copyFlashTimer);
      td._copyFlashTimer = null;
    } else {
      td._copyOrigBg = td.style.backgroundColor || '';
    }
    td.style.transition = 'background-color 0.2s ease';
    td.style.backgroundColor = '#d1e7dd';
    td._copyFlashTimer = setTimeout(function() {
      td.style.backgroundColor = td._copyOrigBg || '';
      td._copyFlashTimer = null;
    }, 600);
    showCopyNikToast_(labelPrefix + ' ' + rawText + ' tersalin!');
  });
});


// ==========================================================
// 16. MODUL GANTI PASSWORD MANDIRI (ADMIN & OPERATOR)
// ==========================================================
function resetFormGantiPassword() {
  var form = document.getElementById('formGantiPasswordMandiri');
  if (form) form.reset();
  ['gpOldPassword', 'gpNewPassword', 'gpConfirmPassword'].forEach(function(id) {
    var inp = document.getElementById(id);
    if (inp) inp.type = 'password';
  });
  if (form) {
    form.querySelectorAll('button i.bi-eye-slash').forEach(function(icon) {
      icon.className = 'bi bi-eye';
    });
  }
  var strEl = document.getElementById('gpStrengthLabel');
  var matchEl = document.getElementById('gpMatchFeedback');
  if (strEl) { strEl.innerText = ''; strEl.className = 'fw-semibold'; }
  if (matchEl) { matchEl.innerText = ''; matchEl.className = 'd-block mt-1'; }
}

function toggleGpPassword(inputId, btn) {
  var input = document.getElementById(inputId);
  if (!input) return;
  var isHidden = input.type === 'password';
  input.type = isHidden ? 'text' : 'password';
  var icon = btn.querySelector('i');
  if (icon) {
    icon.className = isHidden ? 'bi bi-eye-slash' : 'bi bi-eye';
  }
}

function updateGpValidation() {
  var newVal = (document.getElementById('gpNewPassword') || {}).value || '';
  var confirmVal = (document.getElementById('gpConfirmPassword') || {}).value || '';
  var strEl = document.getElementById('gpStrengthLabel');
  var matchEl = document.getElementById('gpMatchFeedback');

  if (strEl) {
    if (!newVal) {
      strEl.innerText = '';
    } else if (newVal.length < 8) {
      strEl.innerText = 'Terlalu pendek';
      strEl.className = 'fw-semibold text-danger';
    } else if (/[A-Z]/.test(newVal) && /[0-9]/.test(newVal) && newVal.length >= 10) {
      strEl.innerText = 'Kuat';
      strEl.className = 'fw-semibold text-success';
    } else {
      strEl.innerText = 'Cukup';
      strEl.className = 'fw-semibold text-warning';
    }
  }

  if (matchEl) {
    if (!confirmVal) {
      matchEl.innerText = '';
    } else if (newVal === confirmVal) {
      matchEl.innerText = 'Password cocok.';
      matchEl.className = 'd-block mt-1 text-success fw-semibold';
    } else {
      matchEl.innerText = 'Konfirmasi password tidak cocok.';
      matchEl.className = 'd-block mt-1 text-danger fw-semibold';
    }
  }
}

function submitGantiPassword(event) {
  event.preventDefault();

  var oldPass = (document.getElementById('gpOldPassword') || {}).value || '';
  var newPass = (document.getElementById('gpNewPassword') || {}).value || '';
  var confirmPass = (document.getElementById('gpConfirmPassword') || {}).value || '';

  if (newPass.length < 8) {
    Swal.fire({ icon: 'warning', title: 'Perhatian', text: 'Password baru minimal 8 karakter.' });
    return;
  }
  if (newPass !== confirmPass) {
    Swal.fire({ icon: 'warning', title: 'Perhatian', text: 'Konfirmasi password baru tidak cocok.' });
    return;
  }
  if (newPass === oldPass) {
    Swal.fire({ icon: 'warning', title: 'Perhatian', text: 'Password baru tidak boleh sama dengan password lama.' });
    return;
  }

  var token = (typeof currentToken !== 'undefined' && currentToken) ? currentToken : '';
  if (!token) {
    Swal.fire({ icon: 'error', title: 'Sesi Habis', text: 'Silakan login kembali.' });
    return;
  }

  var btn = document.getElementById('btnSubmitGantiPassword');
  var originalHtml = btn ? btn.innerHTML : '';
  if (btn) {
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span> Menyimpan...';
  }

  google.script.run
    .withSuccessHandler(function(res) {
      if (btn) { btn.disabled = false; btn.innerHTML = originalHtml; }
      if (token !== currentToken) return;
      if (res && res.success) {
        resetFormGantiPassword();
        Swal.fire({ icon: 'success', title: 'Berhasil', text: res.message });
      } else {
        if (handleAuthFailureIfExpired_(res, token)) return;
        Swal.fire({ icon: 'error', title: 'Gagal', text: (res && res.message) ? res.message : 'Gagal mengganti password.' });
      }
    })
    .withFailureHandler(function(err) {
      if (btn) { btn.disabled = false; btn.innerHTML = originalHtml; }
      if (token !== currentToken) return;
      Swal.fire({ icon: 'error', title: 'Error', text: err ? err.toString() : 'Terjadi kesalahan server.' });
    })
    .changeOwnPassword(token, oldPass, newPass);
}

// Otomatis sembunyikan halaman Ganti Password saat menu sidebar lain diklik (kecuali tombol Logout)
(function() {
  document.addEventListener('click', function(e) {
    var link = e.target && e.target.closest ? e.target.closest('#adminSidebarMenu .nav-link') : null;
    if (!link || link.id === 'navGantiPassword') return;
    var onclickAttr = (link.getAttribute('onclick') || '').toLowerCase();
    if (onclickAttr.indexOf('handlelogout') > -1 || link.classList.contains('text-danger')) return;
    var gpSec = document.getElementById('adminSectionGantiPassword');
    if (gpSec) gpSec.classList.add('d-none');
    var gpNav = document.getElementById('navGantiPassword');
    if (gpNav) gpNav.classList.remove('active');
  }, true);
})();


// ==========================================================
// 17. MODUL PENGATURAN GOOGLE AUTHENTICATOR (2FA)
// ==========================================================
function render2FAStatusUI_(isEnabled) {
  var badge = document.getElementById('badge2FAStatus');
  var infoInactive = document.getElementById('info2FAInactive');
  var infoActive = document.getElementById('info2FAActive');
  var setupBox = document.getElementById('setup2FAContainer');
  var btnStart = document.getElementById('btnStartSetup2FA');
  var btnDisable = document.getElementById('btnDisableOwn2FA');

  if (setupBox) setupBox.classList.add('d-none');

  if (isEnabled) {
    if (badge) {
      badge.className = 'badge bg-success rounded-pill px-3 py-2';
      badge.innerText = 'AKTIF';
    }
    if (infoInactive) infoInactive.classList.add('d-none');
    if (infoActive) infoActive.classList.remove('d-none');
    if (btnStart) btnStart.classList.add('d-none');
    if (btnDisable) btnDisable.classList.remove('d-none');
  } else {
    if (badge) {
      badge.className = 'badge bg-secondary rounded-pill px-3 py-2';
      badge.innerText = 'NONAKTIF';
    }
    if (infoInactive) infoInactive.classList.remove('d-none');
    if (infoActive) infoActive.classList.add('d-none');
    if (btnStart) btnStart.classList.remove('d-none');
    if (btnDisable) btnDisable.classList.add('d-none');
  }
}

function load2FAStatusUI() {
  if (!currentToken) return;
  var reqToken = currentToken;
  var badge = document.getElementById('badge2FAStatus');
  var btnStart = document.getElementById('btnStartSetup2FA');
  var btnDisable = document.getElementById('btnDisableOwn2FA');

  if (badge) {
    badge.className = 'badge bg-secondary rounded-pill px-3 py-2';
    badge.innerText = 'Memuat...';
  }
  cancelSetup2FA();
  if (btnStart) btnStart.disabled = true;
  if (btnDisable) btnDisable.disabled = true;

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqToken !== currentToken) return;
      if (btnStart) btnStart.disabled = false;
      if (btnDisable) btnDisable.disabled = false;

      if (res && res.success) {
        render2FAStatusUI_(res.enabled === true);
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        if (badge) {
          badge.className = 'badge bg-warning text-dark rounded-pill px-3 py-2';
          badge.innerText = 'Gagal Memuat';
        }
        if (btnStart) btnStart.classList.add('d-none');
        if (btnDisable) btnDisable.classList.add('d-none');
      }
    })
    .withFailureHandler(function() {
      if (reqToken !== currentToken) return;
      if (btnStart) { btnStart.disabled = false; btnStart.classList.add('d-none'); }
      if (btnDisable) { btnDisable.disabled = false; btnDisable.classList.add('d-none'); }
      if (badge) {
        badge.className = 'badge bg-warning text-dark rounded-pill px-3 py-2';
        badge.innerText = 'Gagal Memuat';
      }
    })
    .get2FAStatus(reqToken);
}

function startSetup2FA() {
  if (!currentToken) return;
  var reqToken = currentToken;
  var btn = document.getElementById('btnStartSetup2FA');
  if (btn) btn.disabled = true;

  showLoadingSwal_('Membuat QR Code 2FA...');

  google.script.run
    .withSuccessHandler(function(res) {
      if (btn) btn.disabled = false;
      if (reqToken !== currentToken) return;
      Swal.close();

      if (!res || !res.success) {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Gagal', (res && res.message) || 'Gagal memulai setup 2FA.', 'error');
        return;
      }

      var setupBox = document.getElementById('setup2FAContainer');
      var qrEl = document.getElementById('qr2FACanvas');
      var secretEl = document.getElementById('setup2FASecretKey');
      var otpEl = document.getElementById('setup2FAOtpInput');

      if (secretEl) secretEl.value = res.secret || '';
      if (otpEl) otpEl.value = '';
      if (qrEl) {
        qrEl.innerHTML = '';
        if (typeof QRCode !== 'undefined' && res.otpAuthUrl) {
          try {
            new QRCode(qrEl, {
              text: res.otpAuthUrl,
              width: 185,
              height: 185,
              colorDark: '#0f172a',
              colorLight: '#ffffff',
              correctLevel: QRCode.CorrectLevel.M
            });
          } catch (qrErr) {
            qrEl.innerHTML = '<div class="small text-muted p-3">QR Code gagal dibuat otomatis. Gunakan kode kunci manual di bawah ini pada Google Authenticator.</div>';
          }
        } else {
          qrEl.innerHTML = '<div class="small text-muted p-3">QR library tidak termuat. Gunakan kode kunci manual di bawah ini di Google Authenticator.</div>';
        }
      }

      if (setupBox) setupBox.classList.remove('d-none');
      if (btn) btn.classList.add('d-none');
      if (otpEl) otpEl.focus();
    })
    .withFailureHandler(function(err) {
      if (btn) btn.disabled = false;
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .initSetup2FA(reqToken);
}

function cancelSetup2FA() {
  var setupBox = document.getElementById('setup2FAContainer');
  var qrEl = document.getElementById('qr2FACanvas');
  var secretEl = document.getElementById('setup2FASecretKey');
  var otpEl = document.getElementById('setup2FAOtpInput');
  var btnStart = document.getElementById('btnStartSetup2FA');
  var btnDisable = document.getElementById('btnDisableOwn2FA');

  if (setupBox) setupBox.classList.add('d-none');
  if (qrEl) qrEl.innerHTML = '';
  if (secretEl) secretEl.value = '';
  if (otpEl) otpEl.value = '';
  if (btnStart && btnDisable && btnDisable.classList.contains('d-none')) {
    btnStart.classList.remove('d-none');
  }
}

function copySetup2FASecret() {
  var secretEl = document.getElementById('setup2FASecretKey');
  var val = secretEl ? secretEl.value.trim() : '';
  if (!val) return;
  copyTextToClipboardSafe_(
    val,
    function() {
      showCopyNikToast_('Kunci setup 2FA berhasil disalin!');
    },
    function() {
      if (secretEl) { secretEl.focus(); secretEl.select(); }
      Swal.fire('Salin Manual', 'Browser menolak salin otomatis. Silakan tekan Ctrl+C untuk menyalin kunci setup 2FA yang tersorot.', 'info');
    }
  );
}

function confirmSetup2FAUI() {
  if (!currentToken) return;
  var otpEl = document.getElementById('setup2FAOtpInput');
  var otp = otpEl ? otpEl.value.replace(/\D/g, '').trim() : '';

  if (otp.length !== 6) {
    Swal.fire('Validasi', 'Masukkan tepat 6 digit kode dari Google Authenticator.', 'warning');
    if (otpEl) otpEl.focus();
    return;
  }

  var reqToken = currentToken;
  var btn = document.getElementById('btnConfirm2FA');
  if (btn) btn.disabled = true;

  showLoadingSwal_('Memverifikasi & Mengaktifkan 2FA...');

  google.script.run
    .withSuccessHandler(function(res) {
      if (btn) btn.disabled = false;
      if (reqToken !== currentToken) return;
      Swal.close();

      if (res && res.success) {
        cancelSetup2FA();
        render2FAStatusUI_(true);
        Swal.fire('Berhasil', res.message, 'success');
      } else {
        if (handleAuthFailureIfExpired_(res, reqToken)) return;
        Swal.fire('Verifikasi Gagal', (res && res.message) || 'Kode OTP tidak cocok.', 'error');
      }
    })
    .withFailureHandler(function(err) {
      if (btn) btn.disabled = false;
      if (reqToken !== currentToken) return;
      Swal.close();
      Swal.fire('Error Server', err.toString(), 'error');
    })
    .confirmSetup2FA(reqToken, otp);
}

function promptDisableOwn2FA() {
  if (!currentToken) return;

  Swal.fire({
    title: 'Nonaktifkan Google Authenticator?',
    html: `
      <div class="text-start small">
        <p class="text-muted mb-3">Untuk keamanan, masukkan <strong>Password saat ini</strong> dan <strong>6 digit kode Authenticator</strong> Anda:</p>
        <div class="mb-2">
          <label class="form-label fw-bold mb-1" for="swalDisable2FAPass">Password Saat Ini *</label>
          <input type="password" id="swalDisable2FAPass" class="form-control form-control-sm" placeholder="••••••••">
        </div>
        <div class="mb-1">
          <label class="form-label fw-bold mb-1" for="swalDisable2FAOtp">Kode 6 Digit Google Authenticator *</label>
          <input type="text" id="swalDisable2FAOtp" class="form-control form-control-sm font-monospace text-center fw-bold" maxlength="6" inputmode="numeric" placeholder="000000" style="letter-spacing: 5px;" oninput="this.value = this.value.replace(/[^0-9]/g, '').slice(0, 6)">
        </div>
      </div>
    `,
    icon: 'warning',
    showCancelButton: true,
    confirmButtonColor: '#dc3545',
    confirmButtonText: 'Ya, Nonaktifkan 2FA',
    cancelButtonText: 'Batal',
    preConfirm: function() {
      var pass = (document.getElementById('swalDisable2FAPass') || {}).value || '';
      var otp = ((document.getElementById('swalDisable2FAOtp') || {}).value || '').replace(/\D/g, '');
      if (!pass) {
        Swal.showValidationMessage('Password saat ini wajib diisi.');
        return false;
      }
      if (otp.length !== 6) {
        Swal.showValidationMessage('Kode 6 digit Authenticator wajib diisi.');
        return false;
      }
      return { pass: pass, otp: otp };
    }
  }).then(function(res) {
    if (!res.isConfirmed || !res.value) return;

    var reqToken = currentToken;
    showLoadingSwal_('Menonaktifkan 2FA...');
    google.script.run
      .withSuccessHandler(function(resp) {
        if (reqToken !== currentToken) return;
        Swal.close();
        if (resp && resp.success) {
          render2FAStatusUI_(false);
          Swal.fire('Berhasil', resp.message, 'success');
        } else {
          if (handleAuthFailureIfExpired_(resp, reqToken)) return;
          Swal.fire('Gagal', (resp && resp.message) || 'Gagal menonaktifkan 2FA.', 'error');
        }
      })
      .withFailureHandler(function(err) {
        if (reqToken !== currentToken) return;
        Swal.close();
        Swal.fire('Error Server', err.toString(), 'error');
      })
      .disableOwn2FA(reqToken, res.value.pass, res.value.otp);
  });
}

function confirmReset2FAUser(idUser, username) {
  Swal.fire({
    title: 'Reset 2FA (' + escapeHtml(username) + ')?',
    text: 'Google Authenticator pada akun ini akan dinonaktifkan agar pengguna bisa login ulang dengan password saja.',
    icon: 'warning',
    showCancelButton: true,
    confirmButtonColor: '#dc3545',
    confirmButtonText: 'Ya, Reset 2FA',
    cancelButtonText: 'Batal'
  }).then(function(res) {
    if (!res.isConfirmed) return;

    var reqToken = currentToken;
    showLoadingSwal_('Mereset 2FA Pengguna...');
    google.script.run
      .withSuccessHandler(function(resp) {
        if (reqToken !== currentToken) return;
        Swal.close();
        if (resp && resp.success) {
          Swal.fire('Berhasil', resp.message, 'success');
        } else {
          if (handleAuthFailureIfExpired_(resp, reqToken)) return;
          Swal.fire('Gagal', (resp && resp.message) || 'Gagal mereset 2FA pengguna.', 'error');
        }
      })
      .withFailureHandler(function(err) {
        if (reqToken !== currentToken) return;
        Swal.close();
        Swal.fire('Error Server', err.toString(), 'error');
      })
      .reset2FAUser(reqToken, idUser);
  });
}


// ==========================================================
// 18. MODUL LANDING PAGE PUBLIK (NAVBAR, ANIMASI, MODAL & DIAGRAM KELURAHAN)
// ==========================================================
var publicChartKelurahanInstance = null;
var isPublicLaporanLoading = false;
var publicRevealObserver = null;
var publicLaporanObserver = null;
var latestPublicLaporanRes = null;
var hasPlayedPublicLaporanAnim = false;
var publicKpiAnimFrames = {};

function prefersReducedMotion_() {
  try {
    return window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  } catch (e) {
    return false;
  }
}

function closePubMobileNav() {
  var el = document.getElementById('pubMobileNav');
  if (!el || typeof bootstrap === 'undefined') return;
  var inst = bootstrap.Collapse.getInstance(el);
  if (inst) inst.hide();
}

function openInfoLayananTab(collapseId) {
  var modalEl = document.getElementById('modalInfoLayanan');
  if (!modalEl || typeof bootstrap === 'undefined') return;

  bootstrap.Modal.getOrCreateInstance(modalEl).show();

  if (collapseId) {
    setTimeout(function() {
      var target = document.getElementById(collapseId);
      if (target) {
        bootstrap.Collapse.getOrCreateInstance(target, { toggle: false }).show();
      }
    }, 180);
  }
}

function updatePubNavbarScrollSpy_() {
  var viewPub = document.getElementById('viewPublic');
  if (!viewPub || viewPub.classList.contains('d-none')) return;

  var sectionIds = ['home', 'informasi', 'syarat-layanan', 'panduan', 'laporan'];
  var activeId = 'home';
  var scrollPos = window.scrollY + 150;

  for (var i = 0; i < sectionIds.length; i++) {
    var sec = document.getElementById(sectionIds[i]);
    if (!sec) continue;
    if (sec.offsetTop <= scrollPos) {
      activeId = sectionIds[i];
    }
  }

  if ((window.innerHeight + window.scrollY) >= (document.documentElement.scrollHeight - 40)) {
    activeId = 'laporan';
  }

  var navLinks = document.querySelectorAll('#pubLandingNavbar .yl-nav-link');
  navLinks.forEach(function(link) {
    var href = link.getAttribute('href') || '';
    link.classList.toggle('active', href === ('#' + activeId));
  });
}

function updatePubNavbarOnScroll_() {
  var nav = document.getElementById('pubLandingNavbar');
  if (!nav) return;
  var viewPub = document.getElementById('viewPublic');
  if (viewPub && viewPub.classList.contains('d-none')) return;
  nav.classList.toggle('is-scrolled', window.scrollY > 36);
  updatePubNavbarScrollSpy_();
}

function isPublicLaporanInViewport_() {
  var sec = document.getElementById('laporan');
  if (!sec) return false;
  var rect = sec.getBoundingClientRect();
  return rect.top < (window.innerHeight * 0.92) && rect.bottom > 0;
}

function animateNumberCountUp_(elementId, targetValue, durationMs) {
  var el = document.getElementById(elementId);
  if (!el) return;

  var target = Math.max(0, Math.round(Number(targetValue) || 0));
  if (publicKpiAnimFrames[elementId]) {
    cancelAnimationFrame(publicKpiAnimFrames[elementId]);
    delete publicKpiAnimFrames[elementId];
  }

  if (prefersReducedMotion_()) {
    el.innerText = target.toLocaleString('id-ID');
    return;
  }

  var currentText = (el.innerText || '0').replace(/[^\d]/g, '');
  var startVal = parseInt(currentText, 10);
  if (isNaN(startVal) || !hasPlayedPublicLaporanAnim) startVal = 0;

  if (startVal === target) {
    el.innerText = target.toLocaleString('id-ID');
    return;
  }

  var duration = durationMs || 780;
  var startTime = null;

  function step(ts) {
    if (!startTime) startTime = ts;
    var progress = Math.min((ts - startTime) / duration, 1);
    var eased = 1 - Math.pow(1 - progress, 3);
    var val = Math.round(startVal + (target - startVal) * eased);
    el.innerText = val.toLocaleString('id-ID');

    if (progress < 1) {
      publicKpiAnimFrames[elementId] = requestAnimationFrame(step);
    } else {
      el.innerText = target.toLocaleString('id-ID');
      delete publicKpiAnimFrames[elementId];
    }
  }

  publicKpiAnimFrames[elementId] = requestAnimationFrame(step);
}

function playPublicLaporanEntrance_(res) {
  if (!res || !res.summary) return;

  animateNumberCountUp_('pubLapSumKtp', res.summary.ktp, 760);
  animateNumberCountUp_('pubLapSumKk', res.summary.kk, 760);
  animateNumberCountUp_('pubLapSumKematian', res.summary.kematian, 760);
  animateNumberCountUp_('pubLapSumPindah', res.summary.pindah, 760);
  animateNumberCountUp_('pubLapSumTotal', res.summary.total, 880);

  renderPublicLaporanChart_(res);
  hasPlayedPublicLaporanAnim = true;
}

function initPublicLandingAnimations_() {
  var viewPub = document.getElementById('viewPublic');
  if (!viewPub || viewPub.classList.contains('d-none')) return;

  var reveals = viewPub.querySelectorAll('.yl-reveal');
  var reduced = prefersReducedMotion_();

  if (reduced || typeof IntersectionObserver === 'undefined') {
    reveals.forEach(function(el) { el.classList.add('is-visible'); });
  } else {
    if (publicRevealObserver) {
      publicRevealObserver.disconnect();
    }
    publicRevealObserver = new IntersectionObserver(function(entries) {
      entries.forEach(function(entry) {
        if (entry.isIntersecting) {
          entry.target.classList.add('is-visible');
          publicRevealObserver.unobserve(entry.target);
        }
      });
    }, {
      threshold: 0.12,
      rootMargin: '0px 0px -36px 0px'
    });

    reveals.forEach(function(el) {
      if (!el.classList.contains('is-visible')) {
        publicRevealObserver.observe(el);
      }
    });
  }

  var lapSection = document.getElementById('laporan');
  if (lapSection && !reduced && typeof IntersectionObserver !== 'undefined') {
    if (publicLaporanObserver) {
      publicLaporanObserver.disconnect();
    }
    publicLaporanObserver = new IntersectionObserver(function(entries) {
      entries.forEach(function(entry) {
        if (entry.isIntersecting && latestPublicLaporanRes && !hasPlayedPublicLaporanAnim) {
          playPublicLaporanEntrance_(latestPublicLaporanRes);
          publicLaporanObserver.unobserve(entry.target);
        }
      });
    }, {
      threshold: 0.18
    });
    publicLaporanObserver.observe(lapSection);
  }

  updatePubNavbarOnScroll_();
}

window.addEventListener('scroll', updatePubNavbarOnScroll_, { passive: true });
document.addEventListener('DOMContentLoaded', function() {
  initPublicLandingAnimations_();
});

function initPublicLaporanFilters() {
  var selBulan = document.getElementById('pubLapFilterBulan');
  var selTahun = document.getElementById('pubLapFilterTahun');
  if (!selBulan || !selTahun) return;

  var now = new Date();
  var currMonth = ('0' + (now.getMonth() + 1)).slice(-2);
  var currYear = now.getFullYear().toString();

  if (!selBulan.dataset.initialized) {
    selBulan.value = currMonth;
    selBulan.dataset.initialized = '1';
  }

  if (selTahun.options.length === 0) {
    for (var y = now.getFullYear(); y >= now.getFullYear() - 3; y--) {
      var opt = document.createElement('option');
      opt.value = y.toString();
      opt.textContent = y.toString();
      selTahun.appendChild(opt);
    }
    selTahun.value = currYear;
  }
}

function syncPublicLaporanYearOptions(years, selectedYear) {
  var selTahun = document.getElementById('pubLapFilterTahun');
  if (!selTahun || !Array.isArray(years) || !years.length) return;
  selTahun.innerHTML = years.map(function(y) {
    return '<option value="' + escapeHtml(y) + '"' + (String(y) === String(selectedYear) ? ' selected' : '') + '>' + escapeHtml(y) + '</option>';
  }).join('');
}

var publicLaporanReqSeq = 0;

function loadPublicLaporanSebaran(force) {
  var chartCanvas = document.getElementById('publicChartSebaranKelurahan');
  if (!chartCanvas) return;

  initPublicLaporanFilters();
  var reqSeq = ++publicLaporanReqSeq;
  isPublicLaporanLoading = true;

  var bulan = (document.getElementById('pubLapFilterBulan') || {}).value || 'ALL';
  var tahun = (document.getElementById('pubLapFilterTahun') || {}).value || new Date().getFullYear().toString();

  var loadingEl = document.getElementById('pubLapLoading');
  var contentEl = document.getElementById('pubLapContent');
  var emptyEl = document.getElementById('pubLapEmptyState');
  var emptyMsgEl = document.getElementById('pubLapEmptyMsg');
  var subEl = document.getElementById('pubLapPeriodeSubtitle');
  var updatedEl = document.getElementById('pubLapUpdatedAt');

  if (loadingEl) loadingEl.classList.remove('d-none');
  if (emptyEl) emptyEl.classList.add('d-none');
  if (subEl) subEl.innerText = 'Memuat data periode ' + (NAMA_BULAN_ID[bulan] || bulan) + ' ' + tahun + '...';

  google.script.run
    .withSuccessHandler(function(res) {
      if (reqSeq !== publicLaporanReqSeq) return;
      isPublicLaporanLoading = false;
      if (loadingEl) loadingEl.classList.add('d-none');

      if (!res || !res.success || !res.kelurahan || !res.summary) {
        if (contentEl) contentEl.classList.add('d-none');
        if (emptyEl) emptyEl.classList.remove('d-none');
        if (emptyMsgEl) {
          emptyMsgEl.innerText = (res && res.message)
            ? res.message
            : 'Data statistik sebaran layanan belum tersedia.';
        }
        if (subEl) subEl.innerText = 'Periode: ' + (NAMA_BULAN_ID[bulan] || bulan) + ' ' + tahun;
        return;
      }

      if (contentEl) contentEl.classList.remove('d-none');
      if (emptyEl) emptyEl.classList.add('d-none');

      syncPublicLaporanYearOptions(res.availableYears || [], (res.period && res.period.year) || tahun);

      var pMonth = (res.period && res.period.month) || bulan;
      var pYear = (res.period && res.period.year) || tahun;
      if (subEl) subEl.innerText = 'Periode: ' + (NAMA_BULAN_ID[pMonth] || pMonth) + ' ' + pYear;

      latestPublicLaporanRes = res;

      var shouldPlayNow = !!force || hasPlayedPublicLaporanAnim || prefersReducedMotion_() || typeof IntersectionObserver === 'undefined' || isPublicLaporanInViewport_();
      if (shouldPlayNow) {
        playPublicLaporanEntrance_(res);
      }

      if (updatedEl) {
        updatedEl.innerText = 'Diperbarui: ' + new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit', timeZone: 'Asia/Jakarta' }) + ' WIB';
      }
    })
    .withFailureHandler(function(err) {
      if (reqSeq !== publicLaporanReqSeq) return;
      isPublicLaporanLoading = false;
      if (loadingEl) loadingEl.classList.add('d-none');
      if (contentEl) contentEl.classList.add('d-none');
      if (emptyEl) emptyEl.classList.remove('d-none');
      if (emptyMsgEl) {
        var msg = (err && err.message) ? err.message : String(err || '');
        if (msg.toLowerCase().indexOf('tidak diizinkan') > -1) {
          emptyMsgEl.innerText = 'Endpoint publik laporan belum diaktifkan di server. Tambahkan fungsi getPublicLaporanSebaran pada database.gs & Code.gs lalu deploy ulang versi baru.';
        } else {
          emptyMsgEl.innerText = 'Tidak dapat terhubung ke server untuk memuat statistik layanan.';
        }
      }
      if (subEl) subEl.innerText = 'Periode: ' + (NAMA_BULAN_ID[bulan] || bulan) + ' ' + tahun;
    })
    .getPublicLaporanSebaran(bulan, tahun);
}

function renderPublicLaporanChart_(res) {
  var ctx = document.getElementById('publicChartSebaranKelurahan');
  if (!ctx || typeof Chart === 'undefined') return;
  if (publicChartKelurahanInstance) {
    publicChartKelurahanInstance.destroy();
    publicChartKelurahanInstance = null;
  }

  var order = Array.isArray(res.kelurahanOrder)
    ? res.kelurahanOrder
    : ['BALOI INDAH', 'BATU SELICIN', 'KAMPUNG PELITA', 'LUBUKBAJA KOTA', 'TANJUNG UMA'];

  var kelKeys = order.filter(function(k) {
    return k !== 'LAINNYA' || (res.kelurahan[k] && res.kelurahan[k].total > 0);
  });

  var xLabels = kelKeys.map(function(k) {
    var tot = (res.kelurahan[k] && res.kelurahan[k].total) ? res.kelurahan[k].total : 0;
    return [k, 'Total: ' + Number(tot).toLocaleString('id-ID')];
  });

  var reduced = prefersReducedMotion_();

  // Plugin ringan untuk menampilkan angka tepat di atas setiap batang (> 0)
  var barValueLabelPlugin = {
    id: 'publicBarValueLabels',
    afterDatasetsDraw: function(chart) {
      var c = chart.ctx;
      c.save();
      c.font = '700 11px Inter, system-ui, sans-serif';
      c.textAlign = 'center';
      c.textBaseline = 'bottom';
      c.fillStyle = '#334155';

      chart.data.datasets.forEach(function(dataset, dsIdx) {
        var meta = chart.getDatasetMeta(dsIdx);
        if (!meta || meta.hidden) return;
        meta.data.forEach(function(bar, idx) {
          var val = Number(dataset.data[idx] || 0);
          if (val > 0) {
            c.fillText(val.toLocaleString('id-ID'), bar.x, bar.y - 5);
          }
        });
      });

      c.restore();
    }
  };

  publicChartKelurahanInstance = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: xLabels,
      datasets: [
        {
          label: 'KTP-el',
          data: kelKeys.map(function(k) { return (res.kelurahan[k] || {}).ktp || 0; }),
          backgroundColor: '#4f7df3',
          hoverBackgroundColor: '#3558d6',
          borderRadius: { topLeft: 7, topRight: 7 },
          borderSkipped: 'bottom',
          categoryPercentage: 0.64,
          barPercentage: 0.84,
          maxBarThickness: 28
        },
        {
          label: 'Kartu Keluarga',
          data: kelKeys.map(function(k) { return (res.kelurahan[k] || {}).kk || 0; }),
          backgroundColor: '#ff7f50',
          hoverBackgroundColor: '#e86131',
          borderRadius: { topLeft: 7, topRight: 7 },
          borderSkipped: 'bottom',
          categoryPercentage: 0.64,
          barPercentage: 0.84,
          maxBarThickness: 28
        },
        {
          label: 'Akte Kematian',
          data: kelKeys.map(function(k) { return (res.kelurahan[k] || {}).kematian || 0; }),
          backgroundColor: '#7c5ce6',
          hoverBackgroundColor: '#6341d4',
          borderRadius: { topLeft: 7, topRight: 7 },
          borderSkipped: 'bottom',
          categoryPercentage: 0.64,
          barPercentage: 0.84,
          maxBarThickness: 28
        },
        {
          label: 'Surat Pindah',
          data: kelKeys.map(function(k) { return (res.kelurahan[k] || {}).pindah || 0; }),
          backgroundColor: '#14b8a6',
          hoverBackgroundColor: '#0d9488',
          borderRadius: { topLeft: 7, topRight: 7 },
          borderSkipped: 'bottom',
          categoryPercentage: 0.64,
          barPercentage: 0.84,
          maxBarThickness: 28
        }
      ]
    },
    plugins: [barValueLabelPlugin],
    options: {
      responsive: true,
      maintainAspectRatio: false,
      animation: reduced ? false : {
        duration: 850,
        easing: 'easeOutQuart'
      },
      layout: {
        padding: { top: 18, left: 4, right: 4, bottom: 2 }
      },
      interaction: {
        mode: 'index',
        intersect: false
      },
      plugins: {
        legend: {
          position: 'bottom',
          labels: {
            usePointStyle: true,
            pointStyle: 'circle',
            boxWidth: 8,
            boxHeight: 8,
            padding: 18,
            color: '#334155',
            font: { size: 12, weight: '600' }
          }
        },
        tooltip: {
          backgroundColor: 'rgba(15, 28, 77, 0.95)',
          titleFont: { size: 12, weight: '700' },
          bodyFont: { size: 12 },
          footerFont: { size: 12, weight: '700' },
          padding: 12,
          cornerRadius: 10,
          callbacks: {
            title: function(items) {
              if (!items || !items.length) return '';
              return kelKeys[items[0].dataIndex] || '';
            },
            footer: function(items) {
              if (!items || !items.length) return '';
              var idx = items[0].dataIndex;
              var tot = (res.kelurahan[kelKeys[idx]] || {}).total || 0;
              return 'Total Kelurahan: ' + Number(tot).toLocaleString('id-ID') + ' layanan';
            }
          }
        }
      },
      scales: {
        x: {
          grid: { display: false },
          border: { color: '#e2e8f0' },
          ticks: {
            padding: 6,
            font: { size: 11, weight: '600' },
            color: '#334155'
          }
        },
        y: {
          beginAtZero: true,
          grace: '14%',
          border: { display: false },
          grid: { color: '#edf2f7' },
          ticks: {
            precision: 0,
            padding: 8,
            font: { size: 11 },
            color: '#64748b'
          }
        }
      }
    }
  });
}
