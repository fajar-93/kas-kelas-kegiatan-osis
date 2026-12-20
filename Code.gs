/**
 * ============================================================================
 * BACKEND REST API - SISTEM MANAJEMEN KAS KELAS & KEGIATAN OSIS
 * ============================================================================
 * Platform : Google Apps Script (V8 Runtime)
 * Database : Google Sheets (Multi-Workspace + RBAC + Audit Trail)
 * Storage  : Google Drive (Bukti Transfer, Nota/Struk, Laporan PDF, Kuitansi)
 * Timezone : Asia/Jakarta (WIB / +07:00)
 *
 * Catatan Penting Arsitektur Google Apps Script Web App:
 * 1. GAS Web App hanya memiliki entry point doGet(e) dan doPost(e), serta tidak
 *    meneruskan HTTP header kustom (mis. Authorization) ke handler. Karena itu,
 *    token sesi dikirim melalui field JSON body `token` / `access_token` atau
 *    query parameter `?token=...`.
 * 2. Untuk menghindari preflight CORS (OPTIONS) dari browser (React/Next.js),
 *    disarankan mengirim request POST dengan Content-Type `text/plain;charset=utf-8`
 *    berisi JSON string. Backend tetap mendukung `application/json` dan form data.
 * 3. Script Properties yang dapat dikonfigurasi (Project Settings > Script Properties):
 *    - SPREADSHEET_ID       : ID Google Spreadsheet (opsional jika bound script)
 *    - DRIVE_ROOT_FOLDER_ID : ID folder root Drive (otomatis dibuat jika kosong)
 *    - SETUP_KEY            : Kunci opsional untuk memanggil endpoint system.setup
 *    - INITIAL_ADMIN_EMAIL_NIS / INITIAL_ADMIN_PASSWORD / INITIAL_ADMIN_NAME
 *                             untuk membuat akun Super Admin awal via createInitialSuperAdmin()
 * ============================================================================
 */

// ============================================================================
// 1. KONFIGURASI, KONSTANTA, DAN SKEMA DATABASE
// ============================================================================

const CONFIG = Object.freeze({
  APP_NAME: 'Sistem Manajemen Kas Kelas & Kegiatan OSIS',
  API_VERSION: '1.0.0',
  TIMEZONE: 'Asia/Jakarta',
  LOCK_TIMEOUT_MS: 30000,
  SESSION_TTL_HOURS: 168, // 7 hari
  DEFAULT_APPROVAL_THRESHOLD: 50000,
  DEFAULT_ROOT_FOLDER_NAME: 'KasKelasOSIS_Storage',
  MAX_UPLOAD_BYTES: 5 * 1024 * 1024, // 5 MB
  MAX_PDF_THUMBNAILS: 15,
  MAX_PDF_THUMBNAIL_BYTES: 1500 * 1024, // 1.5 MB per gambar
  DEFAULT_PAGE_SIZE: 50,
  MAX_PAGE_SIZE: 200,
  ALLOWED_UPLOAD_MIME_TYPES: Object.freeze([
    'image/jpeg',
    'image/jpg',
    'image/png',
    'image/webp',
    'application/pdf'
  ]),
  DEFAULT_EXPENSE_CATEGORIES: Object.freeze([
    'Konsumsi',
    'Perlengkapan',
    'Transportasi',
    'Dekorasi',
    'Dokumentasi',
    'Administrasi',
    'Kesekretariatan',
    'Lainnya'
  ]),
  PROP_KEYS: Object.freeze({
    SPREADSHEET_ID: 'SPREADSHEET_ID',
    DRIVE_ROOT_FOLDER_ID: 'DRIVE_ROOT_FOLDER_ID',
    SETUP_KEY: 'SETUP_KEY',
    INITIAL_ADMIN_NAME: 'INITIAL_ADMIN_NAME',
    INITIAL_ADMIN_EMAIL_NIS: 'INITIAL_ADMIN_EMAIL_NIS',
    INITIAL_ADMIN_PASSWORD: 'INITIAL_ADMIN_PASSWORD',
    INITIAL_ADMIN_EMAIL: 'INITIAL_ADMIN_EMAIL',
    INITIAL_ADMIN_PHONE: 'INITIAL_ADMIN_PHONE'
  })
});

const ENUMS = Object.freeze({
  USER_ROLES: Object.freeze(['SUPER_ADMIN', 'ADVISOR', 'TREASURER', 'MEMBER']),
  WORKSPACE_TYPES: Object.freeze(['CLASS', 'OSIS']),
  MEMBER_ROLES: Object.freeze(['TREASURER', 'ADVISOR', 'MEMBER']),
  BUDGET_STATUSES: Object.freeze(['DRAFT', 'ACTIVE', 'CLOSED']),
  BILLING_TYPES: Object.freeze(['WEEKLY', 'MONTHLY', 'INCIDENTAL']),
  INVOICE_STATUSES: Object.freeze(['UNPAID', 'PENDING', 'PAID', 'REJECTED']),
  PAYMENT_METHODS: Object.freeze(['CASH', 'TRANSFER', 'QRIS']),
  TRANSACTION_TYPES: Object.freeze(['IN', 'OUT']),
  TRANSACTION_STATUSES: Object.freeze(['APPROVED', 'PENDING_APPROVAL', 'REJECTED']),
  NOTIFICATION_TYPES: Object.freeze([
    'INVOICE_NEW',
    'INVOICE_REMINDER_H1',
    'INVOICE_REMINDER_DUE',
    'INVOICE_REMINDER_MANUAL',
    'PAYMENT_PENDING',
    'PAYMENT_VERIFIED',
    'PAYMENT_REJECTED',
    'EXPENSE_PENDING_APPROVAL',
    'EXPENSE_APPROVED',
    'EXPENSE_REJECTED',
    'PERIOD_CLOSED',
    'SYSTEM'
  ])
});

/**
 * Definisi nama sheet dan urutan kolom (sesuai rancangan database blueprint + kolom pendukung).
 */
const SHEETS = Object.freeze({
  USERS: 'users',
  WORKSPACES: 'workspaces',
  WORKSPACE_MEMBERS: 'workspace_members',
  BUDGETS: 'budgets',
  INVOICES: 'invoices',
  TRANSACTIONS: 'transactions',
  AUDIT_LOGS: 'audit_logs',
  ACADEMIC_YEARS: 'academic_years',
  SESSIONS: 'sessions',
  NOTIFICATIONS: 'notifications',
  PERIOD_CLOSURES: 'period_closures',
  SETTINGS: 'settings'
});

const SHEET_SCHEMAS = Object.freeze({
  users: [
    'id',
    'name',
    'email_nis',
    'password_hash',
    'role',
    'phone',
    'email',
    'nis',
    'is_active',
    'created_at',
    'updated_at'
  ],
  workspaces: [
    'id',
    'name',
    'type',
    'academic_year',
    'approval_threshold',
    'description',
    'is_active',
    'created_at',
    'updated_at'
  ],
  workspace_members: [
    'id',
    'workspace_id',
    'user_id',
    'member_role',
    'is_active',
    'joined_at',
    'created_at'
  ],
  budgets: [
    'id',
    'workspace_id',
    'title',
    'allocated_amount',
    'status',
    'description',
    'start_date',
    'end_date',
    'created_by',
    'created_at',
    'updated_at'
  ],
  invoices: [
    'id',
    'workspace_id',
    'user_id',
    'title',
    'amount',
    'due_date',
    'status',
    'invoice_batch_id',
    'budget_id',
    'billing_type',
    'period',
    'payment_method',
    'proof_url',
    'proof_file_id',
    'rejection_reason',
    'receipt_no',
    'receipt_pdf_url',
    'receipt_file_id',
    'discount_note',
    'paid_at',
    'verified_by',
    'verified_at',
    'transaction_id',
    'created_by',
    'created_at',
    'updated_at'
  ],
  transactions: [
    'id',
    'workspace_id',
    'budget_id',
    'type',
    'category',
    'amount',
    'description',
    'receipt_url',
    'status',
    'created_by',
    'approved_by',
    'created_at',
    'receipt_file_id',
    'transaction_date',
    'period',
    'invoice_id',
    'rejection_reason',
    'approved_at',
    'is_locked',
    'is_deleted',
    'updated_at',
    'updated_by'
  ],
  audit_logs: [
    'id',
    'user_id',
    'action',
    'target_table',
    'target_id',
    'changes_json',
    'created_at',
    'workspace_id'
  ],
  academic_years: [
    'id',
    'name',
    'start_date',
    'end_date',
    'is_active',
    'created_at',
    'updated_at'
  ],
  sessions: [
    'token_hash',
    'user_id',
    'created_at',
    'expires_at',
    'is_revoked'
  ],
  notifications: [
    'id',
    'user_id',
    'workspace_id',
    'type',
    'title',
    'message',
    'ref_table',
    'ref_id',
    'is_read',
    'created_at'
  ],
  period_closures: [
    'id',
    'workspace_id',
    'period',
    'opening_balance',
    'total_in',
    'total_out',
    'closing_balance',
    'unpaid_count',
    'unpaid_total',
    'pending_tx_count',
    'report_pdf_url',
    'report_file_id',
    'closed_by',
    'closed_at'
  ],
  settings: [
    'key',
    'value',
    'description',
    'updated_at'
  ]
});

/**
 * Kolom yang wajib diformat sebagai teks murni (`@`) agar nol di depan
 * nomor HP/NIS tidak hilang dan format periode `YYYY-MM` tidak dikonversi ke Date.
 */
const TEXT_FORMAT_COLUMNS = Object.freeze([
  'id',
  'workspace_id',
  'user_id',
  'budget_id',
  'invoice_id',
  'invoice_batch_id',
  'transaction_id',
  'target_id',
  'ref_id',
  'email_nis',
  'nis',
  'phone',
  'period',
  'due_date',
  'transaction_date',
  'start_date',
  'end_date',
  'academic_year',
  'receipt_no',
  'token_hash',
  'key',
  'value'
]);

const DEFAULT_SETTINGS = Object.freeze([
  {
    key: 'school_name',
    value: 'SMA MAMBAUL ULUM',
    description: 'Nama sekolah yang ditampilkan pada kop laporan PDF dan kuitansi digital'
  },
  {
    key: 'school_address',
    value: 'Tebul Timur, Pegantenan, Pamekasan.',
    description: 'Alamat sekolah pada kop laporan PDF'
  },
  {
    key: 'school_subtitle',
    value: 'Sistem Transparansi Kas Kelas & Kegiatan OSIS',
    description: 'Subjudul pada kop laporan PDF'
  },
  {
    key: 'default_approval_threshold',
    value: '50000',
    description: 'Ambang batas pengeluaran default (Rp) sebelum wajib persetujuan Wali Kelas/Pembina'
  },
  {
    key: 'allow_self_register',
    value: 'false',
    description: 'Izinkan pendaftaran akun mandiri tanpa login Super Admin (true/false)'
  },
  {
    key: 'enable_email_reminders',
    value: 'true',
    description: 'Aktifkan pengiriman email otomatis untuk pengingat tagihan (true/false)'
  },
  {
    key: 'currency_label',
    value: 'Rp',
    description: 'Label mata uang untuk laporan dan kuitansi'
  },
  {
    key: 'principal_label',
    value: 'Wali Kelas / Pembina OSIS',
    description: 'Label penanda tangan sebelah kanan pada laporan bulanan PDF'
  },
  {
    key: 'treasurer_label',
    value: 'Bendahara',
    description: 'Label penanda tangan sebelah kiri pada laporan bulanan PDF'
  }
]);

// ============================================================================
// 2. ENTRY POINT HTTP & ROUTER REST API
// ============================================================================

/**
 * Entry point untuk HTTP GET request.
 * Contoh: GET <WEB_APP_URL>?action=dashboard.summary&workspace_id=...&token=...
 *
 * @param {GoogleAppsScript.Events.DoGet} e
 * @returns {GoogleAppsScript.Content.TextOutput}
 */
function doGet(e) {
  try {
    const req = parseRequest_(e, 'GET');
    const result = dispatchRoute_('GET', req);
    return createJsonResponse_(true, result.status || 200, result.data, result.message || 'OK', result.meta || null);
  } catch (err) {
    return handleError_(err, 'doGet');
  }
}

/**
 * Entry point untuk HTTP POST request.
 * Mendukung payload JSON (Content-Type text/plain atau application/json) dan form-urlencoded.
 *
 * @param {GoogleAppsScript.Events.DoPost} e
 * @returns {GoogleAppsScript.Content.TextOutput}
 */
function doPost(e) {
  try {
    const req = parseRequest_(e, 'POST');
    const result = dispatchRoute_('POST', req);
    return createJsonResponse_(true, result.status || 200, result.data, result.message || 'OK', result.meta || null);
  } catch (err) {
    return handleError_(err, 'doPost');
  }
}

/**
 * Daftar rute REST API yang memetakan kombinasi HTTP method dan action ke handler.
 */
function dispatchRoute_(httpMethod, req) {
  const action = normalizeAction_(req.action);

  const routes = {
    // --- Sistem & Kesehatan API ---
    'GET:health': handleHealth_,
    'POST:system.setup': handleSystemSetup_,

    // --- Autentikasi & Profil ---
    'POST:auth.login': handleAuthLogin_,
    'POST:auth.logout': handleAuthLogout_,
    'GET:auth.me': handleAuthMe_,
    'POST:auth.change_password': handleAuthChangePassword_,
    'POST:auth.register': handleAuthRegister_,

    // --- Pengaturan & Tahun Ajaran ---
    'GET:settings.get': handleSettingsGet_,
    'POST:settings.update': handleSettingsUpdate_,
    'GET:academic_years.list': handleAcademicYearsList_,
    'POST:academic_years.create': handleAcademicYearsCreate_,
    'POST:academic_years.update': handleAcademicYearsUpdate_,
    'POST:academic_years.delete': handleAcademicYearsDelete_,

    // --- Pengguna & Import Siswa ---
    'GET:users.list': handleUsersList_,
    'GET:users.get': handleUsersGet_,
    'POST:users.create': handleUsersCreate_,
    'POST:users.update': handleUsersUpdate_,
    'POST:users.delete': handleUsersDelete_,
    'POST:users.import': handleUsersImport_,

    // --- Workspace (Kelas / OSIS) & Anggota ---
    'GET:workspaces.list': handleWorkspacesList_,
    'GET:workspaces.get': handleWorkspacesGet_,
    'POST:workspaces.create': handleWorkspacesCreate_,
    'POST:workspaces.update': handleWorkspacesUpdate_,
    'POST:workspaces.delete': handleWorkspacesDelete_,
    'POST:reset_workspace': handleResetWorkspace_,
    'GET:workspace_members.list': handleWorkspaceMembersList_,
    'POST:workspace_members.add': handleWorkspaceMembersAdd_,
    'POST:workspace_members.create_user': handleWorkspaceMembersCreateUser_,
    'POST:workspace_members.update': handleWorkspaceMembersUpdate_,
    'POST:workspace_members.remove': handleWorkspaceMembersRemove_,

    // --- Event / Pos Anggaran (Budgets) ---
    'GET:budgets.list': handleBudgetsList_,
    'GET:budgets.get': handleBudgetsGet_,
    'POST:budgets.create': handleBudgetsCreate_,
    'POST:budgets.update': handleBudgetsUpdate_,
    'POST:budgets.delete': handleBudgetsDelete_,

    // --- Tagihan & Iuran (Invoices) ---
    'GET:invoices.list': handleInvoicesList_,
    'GET:invoices.get': handleInvoicesGet_,
    'GET:invoices.my_summary': handleInvoicesMySummary_,
    'POST:invoices.create_bulk': handleInvoicesCreateBulk_,
    'POST:invoices.update': handleInvoicesUpdate_,
    'POST:invoices.delete': handleInvoicesDelete_,
    'POST:invoices.upload_proof': handleInvoicesUploadProof_,
    'POST:invoices.verify': handleInvoicesVerify_,
    'POST:invoices.pay_cash_bulk': handleInvoicesPayCashBulk_,
    'GET:invoices.receipt': handleInvoicesReceipt_,
    'POST:invoices.remind_unpaid': handleInvoicesRemindUnpaid_,

    // --- Buku Kas (Transactions), Approval & Open Ledger ---
    'GET:transactions.list': handleTransactionsList_,
    'GET:transactions.get': handleTransactionsGet_,
    'GET:transactions.ledger': handleTransactionsLedger_,
    'POST:transactions.create_income': handleTransactionsCreateIncome_,
    'POST:transactions.create_expense': handleTransactionsCreateExpense_,
    'POST:transactions.approve': handleTransactionsApprove_,
    'POST:transactions.update': handleTransactionsUpdate_,
    'POST:transactions.delete': handleTransactionsDelete_,

    // --- Utilitas Unggah File ---
    'POST:files.upload': handleFilesUpload_,

    // --- Dashboard, Agregat, Audit Log & Notifikasi ---
    'GET:dashboard.summary': handleDashboardSummary_,
    'GET:dashboard.aggregate': handleDashboardAggregate_,
    'GET:audit_logs.list': handleAuditLogsList_,
    'GET:notifications.list': handleNotificationsList_,
    'POST:notifications.mark_read': handleNotificationsMarkRead_,

    // --- Tutup Buku Bulanan & Ekspor Laporan ---
    'GET:periods.list': handlePeriodsList_,
    'POST:periods.close': handlePeriodsClose_,
    'GET:reports.export_pdf': handleReportsExportPdf_,
    'GET:reports.export_csv': handleReportsExportCsv_
  };

  const routeKey = httpMethod + ':' + action;
  const handler = routes[routeKey];

  if (!handler) {
    // Periksa apakah action tersedia pada HTTP method lain agar pesan error lebih informatif
    const altMethod = httpMethod === 'GET' ? 'POST' : 'GET';
    if (routes[altMethod + ':' + action]) {
      throw createApiError_(
        405,
        'METHOD_NOT_ALLOWED',
        `Action '${action}' hanya mendukung metode HTTP ${altMethod}.`
      );
    }
    throw createApiError_(
      404,
      'ROUTE_NOT_FOUND',
      `Endpoint '${httpMethod} ${action || '(kosong)'}' tidak ditemukan.`
    );
  }

  return handler(req);
}

/**
 * Mengurai parameter query dan body JSON/form dari event Apps Script.
 */
function parseRequest_(e, httpMethod) {
  const params = Object.assign({}, (e && e.parameter) || {});
  let body = {};

  if (httpMethod === 'POST' && e && e.postData && e.postData.contents) {
    const rawContent = String(e.postData.contents).trim();
    const contentType = String(e.postData.type || '').toLowerCase();

    if (rawContent) {
      if (contentType.indexOf('application/x-www-form-urlencoded') !== -1) {
        body = Object.assign({}, params);
      } else {
        try {
          const parsed = JSON.parse(rawContent);
          if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
            body = parsed;
          } else {
            throw new Error('Root JSON harus berupa objek.');
          }
        } catch (parseErr) {
          throw createApiError_(
            400,
            'INVALID_JSON',
            'Format JSON pada body request tidak valid.',
            { detail: parseErr.message }
          );
        }
      }
    }
  }

  const action = String(
    body.action || body.route || body.endpoint || params.action || params.route || params.endpoint || (httpMethod === 'GET' ? 'health' : '')
  ).trim();

  const token = String(
    body.token || body.access_token || params.token || params.access_token || ''
  ).trim();

  return {
    method: httpMethod,
    action: action,
    params: params,
    body: body,
    token: token
  };
}

/**
 * Normalisasi nama action (mendukung titik atau garis miring).
 */
function normalizeAction_(action) {
  return String(action || '')
    .trim()
    .toLowerCase()
    .replace(/^\/+|\/+$/g, '')
    .replace(/\//g, '.');
}

/**
 * Membentuk respons JSON standar REST API melalui ContentService.
 */
function createJsonResponse_(success, statusCode, data, message, meta) {
  const payload = {
    success: Boolean(success),
    status: statusCode,
    message: message || (success ? 'OK' : 'Error'),
    data: data !== undefined ? data : null,
    timestamp: nowIso_()
  };
  if (meta !== null && meta !== undefined) {
    payload.meta = meta;
  }
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Membuat error aplikasi terstruktur agar dapat ditangani rapi oleh catch global.
 */
function createApiError_(statusCode, code, message, details) {
  const err = new Error(message);
  err.isApiError = true;
  err.statusCode = statusCode || 500;
  err.code = code || 'INTERNAL_ERROR';
  err.details = details || null;
  return err;
}

/**
 * Penanganan error terpusat untuk semua entry point HTTP.
 */
function handleError_(err, context) {
  const isApi = Boolean(err && err.isApiError);
  const statusCode = isApi ? err.statusCode : 500;
  const code = isApi ? err.code : 'INTERNAL_ERROR';
  const message = isApi ? err.message : 'Terjadi kesalahan internal pada server.';
  const details = isApi ? err.details : null;

  console.error(`[${context}] ${code} (${statusCode}): ${err && err.message}`, err && err.stack ? err.stack : '');

  const payload = {
    success: false,
    status: statusCode,
    error: {
      code: code,
      message: message
    },
    timestamp: nowIso_()
  };
  if (details) {
    payload.error.details = details;
  }

  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================================
// 3. HELPER UTILITAS UMUM & VALIDASI
// ============================================================================

/**
 * Menghasilkan ID unik berbasis prefiks agar mudah dikenali saat audit.
 */
function generateId_(prefix) {
  const shortUuid = Utilities.getUuid().replace(/-/g, '').substring(0, 12).toUpperCase();
  const datePart = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyMMdd');
  return `${prefix}-${datePart}-${shortUuid}`;
}

/**
 * Mengembalikan waktu sekarang dalam format ISO 8601 zona Asia/Jakarta (+07:00).
 */
function nowIso_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd'T'HH:mm:ssXXX");
}

/**
 * Mengembalikan tanggal hari ini dalam format YYYY-MM-DD (WIB).
 */
function todayDateStr_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

/**
 * Mengembalikan periode bulan saat ini dalam format YYYY-MM (WIB).
 */
function currentPeriodStr_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM');
}

/**
 * Menghitung tanggal dengan selisih hari tertentu dari hari ini (YYYY-MM-DD).
 */
function addDaysToDateStr_(dateStr, days) {
  const d = parseDateOnly_(dateStr);
  d.setUTCDate(d.getUTCDate() + Number(days || 0));
  const year = d.getUTCFullYear();
  const month = String(d.getUTCMonth() + 1).padStart(2, '0');
  const day = String(d.getUTCDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

/**
 * Mengonversi string YYYY-MM-DD ke objek Date UTC agar bebas bug geser zona waktu.
 */
function parseDateOnly_(dateStr) {
  const m = String(dateStr || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) {
    throw createApiError_(400, 'INVALID_DATE', `Format tanggal harus YYYY-MM-DD (diterima: '${dateStr}').`);
  }
  const year = Number(m[1]);
  const month = Number(m[2]);
  const day = Number(m[3]);
  const d = new Date(Date.UTC(year, month - 1, day));
  if (d.getUTCFullYear() !== year || d.getUTCMonth() !== month - 1 || d.getUTCDate() !== day) {
    throw createApiError_(400, 'INVALID_DATE', `Tanggal '${dateStr}' tidak valid di kalender.`);
  }
  return d;
}

/**
 * Validasi format YYYY-MM-DD dan mengembalikan string yang telah dirapikan.
 */
function requireDateStr_(value, fieldName) {
  const s = String(value || '').trim();
  if (!s) {
    throw createApiError_(400, 'VALIDATION_ERROR', `Field '${fieldName}' wajib diisi (format YYYY-MM-DD).`);
  }
  parseDateOnly_(s);
  return s;
}

/**
 * Validasi format periode YYYY-MM.
 */
function requirePeriodStr_(value, fieldName) {
  const s = String(value || '').trim();
  const m = s.match(/^(\d{4})-(0[1-9]|1[0-2])$/);
  if (!m) {
    throw createApiError_(400, 'VALIDATION_ERROR', `Field '${fieldName || 'period'}' wajib berformat YYYY-MM.`);
  }
  return s;
}

/**
 * Mengembalikan tanggal akhir bulan dari periode YYYY-MM (format YYYY-MM-DD).
 */
function getPeriodEndDate_(period) {
  const p = requirePeriodStr_(period, 'period');
  const year = Number(p.substring(0, 4));
  const month = Number(p.substring(5, 7));
  const lastDay = new Date(Date.UTC(year, month, 0)).getUTCDate();
  return `${p}-${String(lastDay).padStart(2, '0')}`;
}

/**
 * Mengembalikan daftar periode `count` bulan terakhir berurutan naik hingga `endPeriod`.
 */
function getPreviousPeriods_(endPeriod, count) {
  const p = requirePeriodStr_(endPeriod, 'period');
  const year = Number(p.substring(0, 4));
  const month = Number(p.substring(5, 7));
  const result = [];
  for (let i = count - 1; i >= 0; i--) {
    const d = new Date(Date.UTC(year, month - 1 - i, 1));
    const y = d.getUTCFullYear();
    const m = String(d.getUTCMonth() + 1).padStart(2, '0');
    result.push(`${y}-${m}`);
  }
  return result;
}

/**
 * Memastikan string wajib tidak kosong.
 */
function requireNonEmptyString_(value, fieldName) {
  const s = String(value === undefined || value === null ? '' : value).trim();
  if (!s) {
    throw createApiError_(400, 'VALIDATION_ERROR', `Field '${fieldName}' wajib diisi.`);
  }
  return s;
}

/**
 * Memvalidasi nilai angka positif (> 0 atau >= 0 jika allowZero = true).
 */
function requireAmount_(value, fieldName, allowZero) {
  const num = parseNumber_(value, NaN);
  if (!isFinite(num)) {
    throw createApiError_(400, 'VALIDATION_ERROR', `Field '${fieldName}' harus berupa angka yang valid.`);
  }
  if (allowZero ? num < 0 : num <= 0) {
    throw createApiError_(
      400,
      'VALIDATION_ERROR',
      allowZero
        ? `Field '${fieldName}' tidak boleh bernilai negatif.`
        : `Field '${fieldName}' harus lebih besar dari 0.`
    );
  }
  return Math.round(num);
}

/**
 * Parsing angka aman dari string/number Google Sheets.
 */
function parseNumber_(value, fallback) {
  if (value === null || value === undefined || value === '') {
    return fallback !== undefined ? fallback : 0;
  }
  if (typeof value === 'number') {
    return isFinite(value) ? value : (fallback !== undefined ? fallback : 0);
  }
  const cleaned = String(value).replace(/\s+/g, '').replace(/Rp/gi, '').replace(/,/g, '');
  const num = Number(cleaned);
  return isFinite(num) ? num : (fallback !== undefined ? fallback : 0);
}

/**
 * Parsing boolean aman dari Google Sheets / query string / JSON.
 */
function parseBoolean_(value, defaultValue) {
  if (value === undefined || value === null || value === '') {
    return Boolean(defaultValue);
  }
  if (typeof value === 'boolean') return value;
  const s = String(value).trim().toLowerCase();
  if (s === 'true' || s === '1' || s === 'yes' || s === 'ya') return true;
  if (s === 'false' || s === '0' || s === 'no' || s === 'tidak') return false;
  return Boolean(defaultValue);
}

/**
 * Validasi enum dari daftar nilai yang diizinkan.
 */
function requireEnum_(value, allowedList, fieldName) {
  const normalized = String(value || '').trim().toUpperCase();
  if (allowedList.indexOf(normalized) === -1) {
    throw createApiError_(
      400,
      'VALIDATION_ERROR',
      `Nilai '${fieldName}' tidak valid. Pilihan yang diizinkan: ${allowedList.join(', ')}.`
    );
  }
  return normalized;
}

/**
 * Validasi URL HTTP/HTTPS sederhana.
 */
function isValidHttpUrl_(url) {
  const s = String(url || '').trim();
  return /^https?:\/\/[^\s]+$/i.test(s);
}

/**
 * Validasi format email sederhana.
 */
function isValidEmail_(email) {
  const s = String(email || '').trim();
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s);
}

/**
 * Escaping HTML untuk mencegah injeksi skrip/markup pada template PDF & kuitansi.
 */
function escapeHtml_(str) {
  return String(str === undefined || str === null ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * Mencegah formula injection pada sel CSV/Excel (owasp CSV Injection).
 */
function sanitizeCsvCell_(value) {
  let str = String(value === undefined || value === null ? '' : value);
  if (/^[=+\-@\t\r]/.test(str)) {
    str = "'" + str;
  }
  if (/[",\r\n]/.test(str)) {
    str = '"' + str.replace(/"/g, '""') + '"';
  }
  return str;
}

/**
 * Mencegah formula injection saat menulis nilai string ke Google Sheets.
 * Nilai boolean, number, atau null dibiarkan bertipe aslinya.
 */
function sanitizeSheetValue_(value, colName) {
  if (value === undefined || value === null) return '';
  const isTextCol = TEXT_FORMAT_COLUMNS.indexOf(colName) !== -1;
  if (typeof value === 'boolean') return value;
  if (typeof value === 'number') {
    return isTextCol ? "'" + String(value) : value;
  }
  let str = String(value);
  if (/^[=+\-@\t\r]/.test(str)) {
    return "'" + str;
  }
  // Cegah Google Sheets memangkas nol di depan atau mengubah YYYY-MM menjadi Date saat baris bertambah
  if (isTextCol && str !== '' && (/^0\d+$/.test(str) || /^\d{4}-\d{2}(-\d{2})?$/.test(str))) {
    return "'" + str;
  }
  return str;
}

/**
 * Normalisasi nilai yang dibaca dari Google Sheets (khususnya objek Date).
 */
function normalizeSheetReadValue_(value, colName) {
  if (value instanceof Date) {
    if (
      colName === 'due_date' ||
      colName === 'transaction_date' ||
      colName === 'start_date' ||
      colName === 'end_date'
    ) {
      return Utilities.formatDate(value, CONFIG.TIMEZONE, 'yyyy-MM-dd');
    }
    if (colName === 'period') {
      return Utilities.formatDate(value, CONFIG.TIMEZONE, 'yyyy-MM');
    }
    return Utilities.formatDate(value, CONFIG.TIMEZONE, "yyyy-MM-dd'T'HH:mm:ssXXX");
  }
  return value === undefined || value === null ? '' : value;
}

/**
 * Format angka ke tampilan Rupiah Indonesia (contoh: Rp 50.000).
 */
function formatRupiah_(amount, label) {
  const num = Math.round(parseNumber_(amount, 0));
  const prefix = label || 'Rp';
  const isNeg = num < 0;
  const formatted = Math.abs(num).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  return (isNeg ? '-' : '') + prefix + ' ' + formatted;
}

/**
 * Membuat peta pencarian (dictionary) berbasis kunci tertentu dari array baris.
 */
function buildLookupMap_(rows, keyField) {
  const map = {};
  for (let i = 0; i < rows.length; i++) {
    const k = String(rows[i][keyField] || '');
    if (k) {
      map[k] = rows[i];
    }
  }
  return map;
}

/**
 * Helper pagination untuk hasil list API.
 */
function paginateArray_(items, params) {
  const page = Math.max(1, Math.floor(parseNumber_(params.page, 1)));
  const limitRaw = Math.floor(parseNumber_(params.limit, CONFIG.DEFAULT_PAGE_SIZE));
  const limit = Math.min(CONFIG.MAX_PAGE_SIZE, Math.max(1, limitRaw));
  const total = items.length;
  const totalPages = Math.max(1, Math.ceil(total / limit));
  const start = (page - 1) * limit;
  return {
    items: items.slice(start, start + limit),
    meta: {
      page: page,
      limit: limit,
      total: total,
      total_pages: totalPages
    }
  };
}

/**
 * Parser CSV yang mendukung kutip ganda, koma di dalam nilai, dan UTF-8 BOM.
 */
function parseCsv_(csvContent) {
  const cleaned = String(csvContent || '').replace(/^\uFEFF/, '');
  if (!cleaned.trim()) return [];
  const rows = Utilities.parseCsv(cleaned);
  if (!rows || rows.length < 2) return [];

  const headers = rows[0].map(h => String(h || '').trim().toLowerCase().replace(/\s+/g, '_'));
  const result = [];
  for (let i = 1; i < rows.length; i++) {
    const cols = rows[i];
    const hasData = cols.some(c => String(c || '').trim() !== '');
    if (!hasData) continue;
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      if (headers[j]) {
        obj[headers[j]] = cols[j] !== undefined ? String(cols[j]).trim() : '';
      }
    }
    result.push(obj);
  }
  return result;
}

/**
 * Memformat nama file agar aman disimpan di Google Drive.
 */
function sanitizeFileName_(fileName, fallbackExt) {
  const clean = String(fileName || 'file')
    .replace(/[\\/:*?"<>|#%]/g, '_')
    .replace(/\s+/g, '_')
    .substring(0, 100);
  if (!clean) return 'file_' + Date.now() + (fallbackExt || '');
  return clean;
}

/**
 * Menghasilkan password sementara acak untuk akun hasil import massal.
 */
function generateTempPassword_() {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789';
  let pwd = '';
  for (let i = 0; i < 10; i++) {
    const rand = Utilities.getUuid().charCodeAt(i % 36) + Math.floor(Math.random() * chars.length);
    pwd += chars.charAt(rand % chars.length);
  }
  return pwd;
}

/**
 * Menghitung array label tanggal YYYY-MM dari string JSON/date atau fallback.
 */
function derivePeriod_(dateStr, fallbackPeriod) {
  if (fallbackPeriod && /^\d{4}-(0[1-9]|1[0-2])$/.test(String(fallbackPeriod).trim())) {
    return String(fallbackPeriod).trim();
  }
  const d = String(dateStr || todayDateStr_()).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(d)) {
    return d.substring(0, 7);
  }
  return currentPeriodStr_();
}

// ============================================================================
// 4. HELPER KEAMANAN, HASHING, AUTENTIKASI & RBAC
// ============================================================================

/**
 * Menghitung hash SHA-256 dan mengembalikannya sebagai string heksadesimal.
 */
function sha256Hex_(input) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(input),
    Utilities.Charset.UTF_8
  );
  let hex = '';
  for (let i = 0; i < bytes.length; i++) {
    const b = (bytes[i] < 0 ? bytes[i] + 256 : bytes[i]).toString(16);
    hex += b.length === 1 ? '0' + b : b;
  }
  return hex;
}

/**
 * Hash password menggunakan salt acak per pengguna (`salt$sha256_iterated`).
 */
function hashPassword_(plainPassword) {
  const pwd = String(plainPassword || '');
  if (pwd.length < 6) {
    throw createApiError_(400, 'WEAK_PASSWORD', 'Password minimal terdiri dari 6 karakter.');
  }
  const salt = Utilities.getUuid().replace(/-/g, '').substring(0, 24);
  let digest = salt + ':' + pwd;
  // Pengulangan hash sederhana untuk memperlambat brute-force offline
  for (let i = 0; i < 5; i++) {
    digest = sha256Hex_(salt + ':' + digest);
  }
  return salt + '$' + digest;
}

/**
 * Verifikasi password dengan perbandingan constant-time sederhana.
 */
function verifyPassword_(plainPassword, storedHash) {
  const parts = String(storedHash || '').split('$');
  if (parts.length !== 2) return false;
  const salt = parts[0];
  const expected = parts[1];
  let digest = salt + ':' + String(plainPassword || '');
  for (let i = 0; i < 5; i++) {
    digest = sha256Hex_(salt + ':' + digest);
  }
  return timingSafeEqual_(digest, expected);
}

/**
 * Perbandingan dua string dengan waktu konstan untuk menghindari timing leak.
 */
function timingSafeEqual_(a, b) {
  const sa = String(a || '');
  const sb = String(b || '');
  if (sa.length !== sb.length) return false;
  let diff = 0;
  for (let i = 0; i < sa.length; i++) {
    diff |= sa.charCodeAt(i) ^ sb.charCodeAt(i);
  }
  return diff === 0;
}

/**
 * Membuat token sesi acak yang aman (tidak disimpan plaintext di sheet).
 */
function generateSessionToken_() {
  const raw = Utilities.getUuid() + '-' + Utilities.getUuid() + '-' + Date.now();
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw)
  ).replace(/=+$/g, '') + Utilities.getUuid().replace(/-/g, '').substring(0, 16);
}

/**
 * Menyimpan sesi login baru ke sheet `sessions` dan mengembalikan token mentah.
 */
function createSession_(userId) {
  const token = generateSessionToken_();
  const tokenHash = sha256Hex_(token);
  const now = new Date();
  const expires = new Date(now.getTime() + CONFIG.SESSION_TTL_HOURS * 3600 * 1000);
  const expiresIso = Utilities.formatDate(expires, CONFIG.TIMEZONE, "yyyy-MM-dd'T'HH:mm:ssXXX");

  appendRowObject_(SHEETS.SESSIONS, {
    token_hash: tokenHash,
    user_id: userId,
    created_at: nowIso_(),
    expires_at: expiresIso,
    is_revoked: false
  });

  return { token: token, expires_at: expiresIso };
}

/**
 * Memvalidasi token sesi pada request dan mengembalikan data user aktif.
 */
function authenticateRequest_(req) {
  const token = req.token;
  if (!token) {
    throw createApiError_(401, 'UNAUTHORIZED', 'Token autentikasi wajib disertakan.');
  }

  const tokenHash = sha256Hex_(token);
  const sessions = getSheetRows_(SHEETS.SESSIONS);
  const session = sessions.find(s => String(s.token_hash) === tokenHash);

  if (!session || parseBoolean_(session.is_revoked, false)) {
    throw createApiError_(401, 'INVALID_TOKEN', 'Token tidak valid atau sesi telah berakhir.');
  }

  const expTime = new Date(session.expires_at).getTime();
  if (!isFinite(expTime) || expTime < Date.now()) {
    throw createApiError_(401, 'TOKEN_EXPIRED', 'Sesi login telah kedaluwarsa. Silakan login kembali.');
  }

  const user = getUserById_(session.user_id);
  if (!user || !parseBoolean_(user.is_active, true)) {
    throw createApiError_(401, 'USER_INACTIVE', 'Akun tidak ditemukan atau telah dinonaktifkan.');
  }

  return { user: user, tokenHash: tokenHash };
}

/**
 * Mencabut token sesi saat logout.
 */
function revokeSession_(tokenHash) {
  const ss = getSpreadsheet_();
  const sheet = getSheet_(ss, SHEETS.SESSIONS);
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return false;
  const headers = data[0];
  const hashCol = headers.indexOf('token_hash');
  const revokedCol = headers.indexOf('is_revoked');
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][hashCol]) === String(tokenHash)) {
      sheet.getRange(i + 1, revokedCol + 1).setValue(true);
      SpreadsheetApp.flush();
      return true;
    }
  }
  return false;
}

/**
 * Menghapus field sensitif (seperti password_hash) dari objek user sebelum dikirim ke klien.
 */
function sanitizeUser_(user) {
  if (!user) return null;
  return {
    id: String(user.id),
    name: String(user.name),
    email_nis: String(user.email_nis),
    role: String(user.role),
    phone: String(user.phone || ''),
    email: String(user.email || ''),
    nis: String(user.nis || ''),
    is_active: parseBoolean_(user.is_active, true),
    created_at: String(user.created_at || ''),
    updated_at: String(user.updated_at || '')
  };
}

/**
 * Mencari peran efektif pengguna pada suatu workspace.
 * SUPER_ADMIN memiliki akses penuh secara global (`SUPER_ADMIN`).
 */
function getUserWorkspaceRole_(user, workspaceId) {
  if (String(user.role) === 'SUPER_ADMIN') {
    return 'SUPER_ADMIN';
  }
  const members = getSheetRows_(SHEETS.WORKSPACE_MEMBERS);
  const membership = members.find(
    m =>
      String(m.workspace_id) === String(workspaceId) &&
      String(m.user_id) === String(user.id) &&
      parseBoolean_(m.is_active, true)
  );
  return membership ? String(membership.member_role) : null;
}

/**
 * Memastikan pengguna adalah SUPER_ADMIN global.
 */
function requireSuperAdmin_(user) {
  if (String(user.role) !== 'SUPER_ADMIN') {
    throw createApiError_(403, 'FORBIDDEN', 'Akses ditolak. Fitur ini khusus Super Admin.');
  }
}

/**
 * Memastikan pengguna memiliki akses ke workspace dan memegang salah satu peran yang diizinkan.
 * Mengembalikan { workspace, effectiveRole }.
 */
function requireWorkspaceAccess_(user, workspaceId, allowedRoles) {
  const wsId = requireNonEmptyString_(workspaceId, 'workspace_id');
  const workspace = getWorkspaceById_(wsId);
  if (!workspace) {
    throw createApiError_(404, 'WORKSPACE_NOT_FOUND', `Workspace '${wsId}' tidak ditemukan.`);
  }
  const effectiveRole = getUserWorkspaceRole_(user, wsId);
  if (!effectiveRole) {
    throw createApiError_(403, 'FORBIDDEN', 'Anda tidak terdaftar sebagai anggota pada workspace ini.');
  }
  if (allowedRoles && allowedRoles.indexOf(effectiveRole) === -1) {
    throw createApiError_(
      403,
      'FORBIDDEN',
      `Peran Anda (${effectiveRole}) tidak memiliki izin untuk aksi ini. Dibutuhkan: ${allowedRoles.join(', ')}.`
    );
  }
  return { workspace: workspace, effectiveRole: effectiveRole };
}

/**
 * Mengambil seluruh daftar workspace yang dapat diakses oleh user beserta perannya.
 */
function getUserWorkspaces_(user) {
  const workspaces = getSheetRows_(SHEETS.WORKSPACES).filter(w => parseBoolean_(w.is_active, true));
  const defaultThreshold = getDefaultApprovalThreshold_();

  if (String(user.role) === 'SUPER_ADMIN') {
    return workspaces.map(w => formatWorkspace_(w, 'SUPER_ADMIN', defaultThreshold));
  }

  const memberships = getSheetRows_(SHEETS.WORKSPACE_MEMBERS).filter(
    m => String(m.user_id) === String(user.id) && parseBoolean_(m.is_active, true)
  );
  const roleByWs = {};
  for (let i = 0; i < memberships.length; i++) {
    roleByWs[String(memberships[i].workspace_id)] = String(memberships[i].member_role);
  }

  return workspaces
    .filter(w => Boolean(roleByWs[String(w.id)]))
    .map(w => formatWorkspace_(w, roleByWs[String(w.id)], defaultThreshold));
}

// ============================================================================
// 5. HELPER LOCKSERVICE & AKSES GOOGLE SHEETS
// ============================================================================

/**
 * Menjalankan operasi kritikal di dalam LockService (Script Lock)
 * untuk mencegah race condition dan selisih saldo pada permintaan bersamaan.
 */
function withScriptLock_(fn, timeoutMs) {
  const lock = LockService.getScriptLock();
  const acquired = lock.tryLock(timeoutMs || CONFIG.LOCK_TIMEOUT_MS);
  if (!acquired) {
    throw createApiError_(
      423,
      'SERVER_BUSY',
      'Server sedang memproses transaksi lain. Silakan coba kembali beberapa saat lagi.'
    );
  }
  try {
    return fn();
  } finally {
    try {
      SpreadsheetApp.flush();
    } catch (flushErr) {
      console.warn('SpreadsheetApp.flush gagal:', flushErr.message);
    }
    lock.releaseLock();
  }
}

/**
 * Membuka objek Spreadsheet utama dari ScriptProperties atau active spreadsheet.
 */
function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const spreadsheetId = props.getProperty(CONFIG.PROP_KEYS.SPREADSHEET_ID);

  if (spreadsheetId) {
    try {
      return SpreadsheetApp.openById(spreadsheetId);
    } catch (err) {
      throw createApiError_(
        500,
        'SPREADSHEET_ERROR',
        'Gagal membuka Spreadsheet berdasarkan SPREADSHEET_ID. Periksa ID dan izin akses.',
        { detail: err.message }
      );
    }
  }

  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    return active;
  }

  throw createApiError_(
    500,
    'SPREADSHEET_NOT_CONFIGURED',
    'SPREADSHEET_ID belum diatur di Script Properties dan script tidak terikat pada Google Sheets.'
  );
}

/**
 * Memastikan seluruh sheet, header kolom, format kolom teks, dan settings default telah tersedia.
 * Aman dipanggil berulang kali (idempoten).
 */
function ensureDatabaseSetup_() {
  const ss = getSpreadsheet_();
  const createdSheets = [];

  Object.keys(SHEET_SCHEMAS).forEach(sheetName => {
    const headers = SHEET_SCHEMAS[sheetName];
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      createdSheets.push(sheetName);
    }

    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
    } else {
      // Pastikan kolom baru yang mungkin ditambahkan di versi lanjut tetap terpasang
      const existingHeaders = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
      const missingHeaders = headers.filter(h => existingHeaders.indexOf(h) === -1);
      if (missingHeaders.length > 0) {
        const startCol = existingHeaders.length + 1;
        sheet.getRange(1, startCol, 1, missingHeaders.length).setValues([missingHeaders]);
        sheet.getRange(1, startCol, 1, missingHeaders.length).setFontWeight('bold');
      }
    }

    // Format kolom teks khusus agar nol di depan & YYYY-MM tidak rusak
    const currentHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const maxRows = Math.max(2, sheet.getMaxRows());
    currentHeaders.forEach((h, idx) => {
      if (TEXT_FORMAT_COLUMNS.indexOf(String(h)) !== -1) {
        sheet.getRange(2, idx + 1, maxRows - 1, 1).setNumberFormat('@');
      }
    });
  });

  // Inisialisasi pengaturan default bila key belum ada
  const existingSettings = getSheetRows_(SHEETS.SETTINGS);
  const existingKeys = {};
  existingSettings.forEach(s => {
    existingKeys[String(s.key)] = true;
  });

  const missingSettings = [];
  DEFAULT_SETTINGS.forEach(def => {
    if (!existingKeys[def.key]) {
      missingSettings.push({
        key: def.key,
        value: def.value,
        description: def.description,
        updated_at: nowIso_()
      });
    }
  });
  if (missingSettings.length > 0) {
    appendRowObjectsBulk_(SHEETS.SETTINGS, missingSettings);
  }

  return { created_sheets: createdSheets, seeded_settings: missingSettings.length };
}

/**
 * Mengambil referensi sheet berdasarkan nama.
 */
function getSheet_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw createApiError_(
      500,
      'SHEET_MISSING',
      `Sheet '${sheetName}' belum tersedia. Jalankan fungsi setupSystem() terlebih dahulu.`
    );
  }
  return sheet;
}

/**
 * Membaca seluruh baris sheet menjadi array objek berdasarkan header baris pertama.
 */
function getSheetRows_(sheetName) {
  const ss = getSpreadsheet_();
  const sheet = getSheet_(ss, sheetName);
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  const headers = values[0].map(h => String(h || '').trim());
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const line = values[i];
    const obj = {};
    let hasValue = false;
    for (let j = 0; j < headers.length; j++) {
      const col = headers[j];
      if (!col) continue;
      const val = normalizeSheetReadValue_(line[j], col);
      obj[col] = val;
      if (val !== '') hasValue = true;
    }
    if (hasValue) {
      rows.push(obj);
    }
  }
  return rows;
}

/**
 * Menambahkan satu objek baris ke sheet.
 */
function appendRowObject_(sheetName, obj) {
  return appendRowObjectsBulk_(sheetName, [obj])[0];
}

/**
 * Menambahkan banyak objek baris secara batch (setValues) agar cepat dan hemat kuota.
 */
function appendRowObjectsBulk_(sheetName, objects) {
  if (!objects || objects.length === 0) return [];
  const ss = getSpreadsheet_();
  const sheet = getSheet_(ss, sheetName);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h || '').trim());

  const matrix = objects.map(obj =>
    headers.map(col => sanitizeSheetValue_(obj[col], col))
  );

  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, matrix.length, headers.length).setValues(matrix);
  return objects;
}

/**
 * Memperbarui satu baris berdasarkan nilai kolom kunci (default: `id`).
 */
function updateRowByKey_(sheetName, keyCol, keyVal, updates) {
  const ss = getSpreadsheet_();
  const sheet = getSheet_(ss, sheetName);
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return null;

  const headers = data[0].map(h => String(h || '').trim());
  const keyIdx = headers.indexOf(keyCol);
  if (keyIdx === -1) return null;

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][keyIdx]) === String(keyVal)) {
      const rowValues = data[i].slice();
      const updatedObj = {};
      headers.forEach((col, j) => {
        if (Object.prototype.hasOwnProperty.call(updates, col)) {
          rowValues[j] = sanitizeSheetValue_(updates[col], col);
          updatedObj[col] = updates[col];
        } else {
          updatedObj[col] = normalizeSheetReadValue_(rowValues[j], col);
        }
      });
      sheet.getRange(i + 1, 1, 1, headers.length).setValues([rowValues]);
      return updatedObj;
    }
  }
  return null;
}

/**
 * Shortcut update baris berdasarkan kolom `id`.
 */
function updateRowById_(sheetName, id, updates) {
  return updateRowByKey_(sheetName, 'id', id, updates);
}

/**
 * Memperbarui banyak baris sekaligus dalam satu kali pembacaan & penulisan terkelompok.
 * `updatesById`: objek `{ [id]: { field: value, ... } }`
 */
function updateRowsBulk_(sheetName, updatesById, keyCol) {
  const idField = keyCol || 'id';
  const ids = Object.keys(updatesById || {});
  if (ids.length === 0) return 0;

  const ss = getSpreadsheet_();
  const sheet = getSheet_(ss, sheetName);
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return 0;

  const headers = data[0].map(h => String(h || '').trim());
  const keyIdx = headers.indexOf(idField);
  if (keyIdx === -1) return 0;

  let changedCount = 0;
  let firstChangedRow = -1;
  let lastChangedRow = -1;

  for (let i = 1; i < data.length; i++) {
    const rowId = String(data[i][keyIdx]);
    if (Object.prototype.hasOwnProperty.call(updatesById, rowId)) {
      const patch = updatesById[rowId];
      headers.forEach((col, j) => {
        if (Object.prototype.hasOwnProperty.call(patch, col)) {
          data[i][j] = sanitizeSheetValue_(patch[col], col);
        }
      });
      if (firstChangedRow === -1) firstChangedRow = i;
      lastChangedRow = i;
      changedCount++;
    }
  }

  if (changedCount > 0) {
    const slice = data.slice(firstChangedRow, lastChangedRow + 1);
    sheet.getRange(firstChangedRow + 1, 1, slice.length, headers.length).setValues(slice);
  }
  return changedCount;
}

/**
 * Menghapus satu baris secara permanen berdasarkan kolom `id`.
 */
function deleteRowById_(sheetName, id) {
  const ss = getSpreadsheet_();
  const sheet = getSheet_(ss, sheetName);
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return false;

  const headers = data[0].map(h => String(h || '').trim());
  const idIdx = headers.indexOf('id');
  if (idIdx === -1) return false;

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]) === String(id)) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

/**
 * Menghapus seluruh baris milik `workspace_id` tertentu dari bawah ke atas
 * dan memindahkan file lampiran terkait di Google Drive ke Trash secara aman.
 */
function deleteRowsByWorkspace_(sheetName, workspaceId, fileIdCols) {
  const ss = getSpreadsheet_();
  const sheet = getSheet_(ss, sheetName);
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return 0;

  const headers = data[0].map(h => String(h || '').trim());
  const wsIdx = headers.indexOf('workspace_id');
  if (wsIdx === -1) return 0;

  const fileIdIndices = (fileIdCols || [])
    .map(col => headers.indexOf(col))
    .filter(idx => idx !== -1);

  let deletedCount = 0;
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][wsIdx]) === String(workspaceId)) {
      fileIdIndices.forEach(colIdx => {
        const fId = String(data[i][colIdx] || '').trim();
        if (fId) trashFileSafe_(fId);
      });
      sheet.deleteRow(i + 1);
      deletedCount++;
    }
  }
  return deletedCount;
}

/**
 * Mengambil seluruh pengaturan aplikasi sebagai peta `{ key: value }`.
 */
function getSettingsMap_() {
  const rows = getSheetRows_(SHEETS.SETTINGS);
  const map = {};
  DEFAULT_SETTINGS.forEach(d => {
    map[d.key] = d.value;
  });
  rows.forEach(r => {
    if (r.key) {
      map[String(r.key)] = String(r.value !== undefined && r.value !== null ? r.value : '');
    }
  });
  return map;
}

/**
 * Mengambil ambang batas approval default dari pengaturan global.
 */
function getDefaultApprovalThreshold_() {
  const settings = getSettingsMap_();
  const val = parseNumber_(settings.default_approval_threshold, CONFIG.DEFAULT_APPROVAL_THRESHOLD);
  return val >= 0 ? Math.round(val) : CONFIG.DEFAULT_APPROVAL_THRESHOLD;
}

/**
 * Mengambil ambang batas approval untuk workspace tertentu.
 */
function getWorkspaceThreshold_(workspace) {
  if (workspace && workspace.approval_threshold !== '' && workspace.approval_threshold !== null && workspace.approval_threshold !== undefined) {
    const num = parseNumber_(workspace.approval_threshold, NaN);
    if (isFinite(num) && num >= 0) return Math.round(num);
  }
  return getDefaultApprovalThreshold_();
}

/**
 * Lookup cepat entitas dasar.
 */
function getUserById_(userId) {
  const rows = getSheetRows_(SHEETS.USERS);
  return rows.find(u => String(u.id) === String(userId)) || null;
}

function getWorkspaceById_(workspaceId) {
  const rows = getSheetRows_(SHEETS.WORKSPACES);
  return rows.find(w => String(w.id) === String(workspaceId)) || null;
}

function getBudgetById_(budgetId) {
  const rows = getSheetRows_(SHEETS.BUDGETS);
  return rows.find(b => String(b.id) === String(budgetId)) || null;
}

function getInvoiceById_(invoiceId) {
  const rows = getSheetRows_(SHEETS.INVOICES);
  return rows.find(inv => String(inv.id) === String(invoiceId)) || null;
}

function getTransactionById_(txId) {
  const rows = getSheetRows_(SHEETS.TRANSACTIONS);
  return rows.find(t => String(t.id) === String(txId) && !parseBoolean_(t.is_deleted, false)) || null;
}

/**
 * Mengecek apakah periode YYYY-MM pada workspace sudah ditutup buku.
 */
function isPeriodClosed_(workspaceId, period) {
  const rows = getSheetRows_(SHEETS.PERIOD_CLOSURES);
  return rows.some(
    r => String(r.workspace_id) === String(workspaceId) && String(r.period) === String(period)
  );
}

/**
 * Memastikan periode YYYY-MM belum ditutup buku; lempar error 409 jika sudah terkunci.
 */
function assertPeriodOpen_(workspaceId, period) {
  if (isPeriodClosed_(workspaceId, period)) {
    throw createApiError_(
      409,
      'PERIOD_CLOSED',
      `Periode ${period} pada workspace ini sudah ditutup buku (terkunci) dan tidak dapat diubah lagi.`
    );
  }
}

// ============================================================================
// 6. HELPER GOOGLE DRIVE & UNGGAH FILE
// ============================================================================

/**
 * Mengambil atau membuat folder root penyimpanan aplikasi di Google Drive.
 */
function getOrCreateRootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const folderId = props.getProperty(CONFIG.PROP_KEYS.DRIVE_ROOT_FOLDER_ID);

  if (folderId) {
    try {
      const folder = DriveApp.getFolderById(folderId);
      if (!folder.isTrashed()) {
        return folder;
      }
    } catch (err) {
      console.warn('DRIVE_ROOT_FOLDER_ID tidak dapat diakses, akan mencoba membuat folder baru:', err.message);
    }
  }

  const existing = DriveApp.getFoldersByName(CONFIG.DEFAULT_ROOT_FOLDER_NAME);
  let rootFolder;
  if (existing.hasNext()) {
    rootFolder = existing.next();
  } else {
    rootFolder = DriveApp.createFolder(CONFIG.DEFAULT_ROOT_FOLDER_NAME);
  }
  props.setProperty(CONFIG.PROP_KEYS.DRIVE_ROOT_FOLDER_ID, rootFolder.getId());
  return rootFolder;
}

/**
 * Mengambil atau membuat subfolder bertingkat di dalam folder induk.
 */
function getOrCreateSubFolder_(parentFolder, folderName) {
  const safeName = sanitizeFileName_(folderName);
  const iter = parentFolder.getFoldersByName(safeName);
  if (iter.hasNext()) {
    return iter.next();
  }
  return parentFolder.createFolder(safeName);
}

/**
 * Mengatur izin berbagi file secara aman (menangani pembatasan domain Google Workspace sekolah).
 */
function setFileSharingSafe_(file) {
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return 'ANYONE_WITH_LINK';
  } catch (err1) {
    try {
      file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
      return 'DOMAIN_WITH_LINK';
    } catch (err2) {
      console.warn('Gagal mengatur sharing file Drive (menggunakan default privat):', err2.message);
      return 'PRIVATE';
    }
  }
}

/**
 * Mengunggah file berbasis base64 (termasuk data URI `data:image/jpeg;base64,...`) ke Google Drive.
 */
function uploadBase64File_(options) {
  const rawInput = String(options.base64Data || '').trim();
  if (!rawInput) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Data file base64 tidak boleh kosong.');
  }

  let mimeType = String(options.mimeType || '').trim().toLowerCase();
  let base64Body = rawInput;

  const dataUriMatch = rawInput.match(/^data:([^;]+);base64,(.+)$/i);
  if (dataUriMatch) {
    mimeType = dataUriMatch[1].toLowerCase();
    base64Body = dataUriMatch[2];
  }

  if (!mimeType) {
    mimeType = 'image/jpeg';
  }
  if (mimeType === 'image/jpg') {
    mimeType = 'image/jpeg';
  }
  if (CONFIG.ALLOWED_UPLOAD_MIME_TYPES.indexOf(mimeType) === -1) {
    throw createApiError_(
      400,
      'INVALID_FILE_TYPE',
      `Tipe file '${mimeType}' tidak didukung. Gunakan: ${CONFIG.ALLOWED_UPLOAD_MIME_TYPES.join(', ')}.`
    );
  }

  let decodedBytes;
  try {
    decodedBytes = Utilities.base64Decode(base64Body.replace(/\s+/g, ''));
  } catch (decErr) {
    throw createApiError_(400, 'INVALID_BASE64', 'Data file base64 tidak dapat didekode.');
  }

  if (!decodedBytes || decodedBytes.length === 0) {
    throw createApiError_(400, 'EMPTY_FILE', 'File yang diunggah kosong.');
  }
  if (decodedBytes.length > CONFIG.MAX_UPLOAD_BYTES) {
    throw createApiError_(
      413,
      'FILE_TOO_LARGE',
      `Ukuran file melebihi batas maksimal ${Math.round(CONFIG.MAX_UPLOAD_BYTES / 1024 / 1024)} MB.`
    );
  }

  const extMap = {
    'image/jpeg': '.jpg',
    'image/png': '.png',
    'image/webp': '.webp',
    'application/pdf': '.pdf'
  };
  const fallbackExt = extMap[mimeType] || '';
  let fileName = sanitizeFileName_(options.fileName || 'lampiran', fallbackExt);
  if (fileName.indexOf('.') === -1 && fallbackExt) {
    fileName += fallbackExt;
  }

  const root = getOrCreateRootFolder_();
  let targetFolder = getOrCreateSubFolder_(root, options.categoryFolder || 'uploads');
  if (options.workspaceId) {
    targetFolder = getOrCreateSubFolder_(targetFolder, options.workspaceId);
  }
  if (options.period) {
    targetFolder = getOrCreateSubFolder_(targetFolder, options.period);
  }

  const uniqueName = `${Date.now()}_${fileName}`;
  const blob = Utilities.newBlob(decodedBytes, mimeType, uniqueName);
  const file = targetFolder.createFile(blob);
  const sharingMode = setFileSharingSafe_(file);

  const fileId = file.getId();
  return {
    file_id: fileId,
    file_name: uniqueName,
    mime_type: mimeType,
    size_bytes: decodedBytes.length,
    url: `https://drive.google.com/file/d/${fileId}/view`,
    direct_image_url: mimeType.indexOf('image/') === 0 ? `https://drive.google.com/uc?export=view&id=${fileId}` : '',
    sharing: sharingMode
  };
}

/**
 * Menyimpan blob (PDF/CSV) ke subfolder terstruktur di Google Drive.
 */
function saveBlobToDrive_(blob, categoryFolder, workspaceId, period) {
  const root = getOrCreateRootFolder_();
  let folder = getOrCreateSubFolder_(root, categoryFolder || 'dokumen');
  if (workspaceId) folder = getOrCreateSubFolder_(folder, workspaceId);
  if (period) folder = getOrCreateSubFolder_(folder, period);

  const file = folder.createFile(blob);
  const sharing = setFileSharingSafe_(file);
  const fileId = file.getId();
  return {
    file_id: fileId,
    file_name: file.getName(),
    url: `https://drive.google.com/file/d/${fileId}/view`,
    download_url: `https://drive.google.com/uc?export=download&id=${fileId}`,
    sharing: sharing
  };
}

/**
 * Menghapus file yatim ke trash bila transaksi gagal setelah unggah selesai.
 */
function trashFileSafe_(fileId) {
  if (!fileId) return;
  try {
    DriveApp.getFileById(String(fileId)).setTrashed(true);
  } catch (err) {
    console.warn('Gagal menghapus file sementara di Drive:', err.message);
  }
}

/**
 * Ekstraksi fileId Google Drive dari URL jika tersedia.
 */
function extractDriveFileId_(url) {
  const s = String(url || '');
  const m1 = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/);
  if (m1) return m1[1];
  const m2 = s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  if (m2) return m2[1];
  return '';
}

/**
 * Membaca gambar dari Google Drive menjadi data URI base64 untuk thumbnail laporan PDF.
 */
function getDriveImageDataUri_(fileId) {
  if (!fileId) return null;
  try {
    const file = DriveApp.getFileById(String(fileId));
    const mime = String(file.getMimeType() || '').toLowerCase();
    if (mime.indexOf('image/') !== 0) return null;
    if (file.getSize() > CONFIG.MAX_PDF_THUMBNAIL_BYTES) return null;
    const base64 = Utilities.base64Encode(file.getBlob().getBytes());
    return `data:${mime};base64,${base64}`;
  } catch (err) {
    console.warn(`Gagal memuat thumbnail Drive (${fileId}):`, err.message);
    return null;
  }
}

// ============================================================================
// 7. HELPER AUDIT TRAIL, NOTIFIKASI & EMAIL
// ============================================================================

/**
 * Mencatat satu entri Audit Trail ke sheet `audit_logs`.
 */
function writeAuditLog_(userId, action, targetTable, targetId, changesObj, workspaceId) {
  appendRowObject_(SHEETS.AUDIT_LOGS, {
    id: generateId_('AUD'),
    user_id: String(userId || 'SYSTEM'),
    action: String(action),
    target_table: String(targetTable),
    target_id: String(targetId || ''),
    changes_json: JSON.stringify(changesObj || {}),
    created_at: nowIso_(),
    workspace_id: String(workspaceId || '')
  });
}

/**
 * Mencatat banyak entri Audit Trail sekaligus secara batch.
 */
function writeAuditLogsBulk_(entries) {
  if (!entries || entries.length === 0) return;
  const now = nowIso_();
  const rows = entries.map(e => ({
    id: generateId_('AUD'),
    user_id: String(e.user_id || 'SYSTEM'),
    action: String(e.action),
    target_table: String(e.target_table),
    target_id: String(e.target_id || ''),
    changes_json: JSON.stringify(e.changes || {}),
    created_at: now,
    workspace_id: String(e.workspace_id || '')
  }));
  appendRowObjectsBulk_(SHEETS.AUDIT_LOGS, rows);
}

/**
 * Membuat satu notifikasi real-time untuk pengguna.
 */
function createNotification_(params) {
  return appendRowObject_(SHEETS.NOTIFICATIONS, {
    id: generateId_('NTF'),
    user_id: String(params.user_id),
    workspace_id: String(params.workspace_id || ''),
    type: String(params.type || 'SYSTEM'),
    title: String(params.title || 'Notifikasi'),
    message: String(params.message || ''),
    ref_table: String(params.ref_table || ''),
    ref_id: String(params.ref_id || ''),
    is_read: false,
    created_at: nowIso_()
  });
}

/**
 * Membuat banyak notifikasi sekaligus secara batch.
 */
function createNotificationsBulk_(list) {
  if (!list || list.length === 0) return;
  const now = nowIso_();
  const rows = list.map(n => ({
    id: generateId_('NTF'),
    user_id: String(n.user_id),
    workspace_id: String(n.workspace_id || ''),
    type: String(n.type || 'SYSTEM'),
    title: String(n.title || 'Notifikasi'),
    message: String(n.message || ''),
    ref_table: String(n.ref_table || ''),
    ref_id: String(n.ref_id || ''),
    is_read: false,
    created_at: now
  }));
  appendRowObjectsBulk_(SHEETS.NOTIFICATIONS, rows);
}

/**
 * Mengirim notifikasi ke semua anggota aktif workspace dengan peran tertentu
 * (mis. semua `ADVISOR` saat ada pengajuan pengeluaran > threshold, atau `TREASURER` saat ada bukti bayar).
 */
function notifyWorkspaceRoles_(workspaceId, roles, notifPayload) {
  const members = getSheetRows_(SHEETS.WORKSPACE_MEMBERS).filter(
    m =>
      String(m.workspace_id) === String(workspaceId) &&
      parseBoolean_(m.is_active, true) &&
      roles.indexOf(String(m.member_role)) !== -1
  );

  const uniqueUserIds = {};
  members.forEach(m => {
    uniqueUserIds[String(m.user_id)] = true;
  });

  const batch = Object.keys(uniqueUserIds).map(uid =>
    Object.assign({}, notifPayload, {
      user_id: uid,
      workspace_id: workspaceId
    })
  );

  if (batch.length > 0) {
    createNotificationsBulk_(batch);
  }
  return batch.length;
}

/**
 * Mengirim email notifikasi secara aman (tidak menggagalkan proses utama bila kuota habis).
 */
function sendEmailSafe_(toEmail, subject, bodyText) {
  if (!isValidEmail_(toEmail)) return false;
  try {
    const remaining = MailApp.getRemainingDailyQuota();
    if (remaining <= 0) {
      console.warn('Kuota email harian MailApp habis.');
      return false;
    }
    MailApp.sendEmail({
      to: String(toEmail).trim(),
      subject: String(subject),
      body: String(bodyText)
    });
    return true;
  } catch (err) {
    console.warn(`Gagal mengirim email ke ${toEmail}:`, err.message);
    return false;
  }
}

// ============================================================================
// 8. HELPER KALKULASI KEUANGAN, KUITANSI & GENERATOR PDF/CSV
// ============================================================================

/**
 * Menghitung saldo kas aktual workspace (hanya transaksi `APPROVED` & belum dihapus).
 */
function calculateWorkspaceBalance_(workspaceId, allTransactionsOpt) {
  const txs = allTransactionsOpt || getSheetRows_(SHEETS.TRANSACTIONS);
  let totalIn = 0;
  let totalOut = 0;
  let pendingOut = 0;

  for (let i = 0; i < txs.length; i++) {
    const t = txs[i];
    if (String(t.workspace_id) !== String(workspaceId)) continue;
    if (parseBoolean_(t.is_deleted, false)) continue;
    const amt = parseNumber_(t.amount, 0);
    const status = String(t.status);
    const type = String(t.type);

    if (status === 'APPROVED') {
      if (type === 'IN') totalIn += amt;
      else if (type === 'OUT') totalOut += amt;
    } else if (status === 'PENDING_APPROVAL' && type === 'OUT') {
      pendingOut += amt;
    }
  }

  return {
    total_in: totalIn,
    total_out: totalOut,
    current_balance: totalIn - totalOut,
    pending_expense_amount: pendingOut
  };
}

/**
 * Menghitung ringkasan saldo awal, masuk, keluar, dan saldo akhir untuk satu periode YYYY-MM.
 */
function calculatePeriodSummary_(workspaceId, period, allTransactionsOpt) {
  const txs = allTransactionsOpt || getSheetRows_(SHEETS.TRANSACTIONS);
  let openingBalance = 0;
  let totalIn = 0;
  let totalOut = 0;
  let pendingTxCount = 0;
  const periodTxs = [];

  for (let i = 0; i < txs.length; i++) {
    const t = txs[i];
    if (String(t.workspace_id) !== String(workspaceId)) continue;
    if (parseBoolean_(t.is_deleted, false)) continue;

    const txPeriod = derivePeriod_(t.transaction_date || t.created_at, t.period);
    const amt = parseNumber_(t.amount, 0);
    const status = String(t.status);
    const type = String(t.type);

    if (txPeriod < period && status === 'APPROVED') {
      openingBalance += type === 'IN' ? amt : -amt;
    } else if (txPeriod === period) {
      periodTxs.push(t);
      if (status === 'APPROVED') {
        if (type === 'IN') totalIn += amt;
        else if (type === 'OUT') totalOut += amt;
      } else if (status === 'PENDING_APPROVAL') {
        pendingTxCount++;
      }
    }
  }

  periodTxs.sort((a, b) => String(a.transaction_date || a.created_at).localeCompare(String(b.transaction_date || b.created_at)));

  return {
    period: period,
    opening_balance: openingBalance,
    total_in: totalIn,
    total_out: totalOut,
    closing_balance: openingBalance + totalIn - totalOut,
    pending_tx_count: pendingTxCount,
    transactions: periodTxs
  };
}

/**
 * Membuat nomor kuitansi unik berformat `KWT/YYYYMM/XXXX`.
 */
function buildReceiptNumber_(period) {
  const p = String(period || currentPeriodStr_()).replace('-', '');
  const rand = Utilities.getUuid().replace(/-/g, '').substring(0, 6).toUpperCase();
  return `KWT/${p}/${rand}`;
}

/**
 * Menyusun data kuitansi digital terstruktur untuk satu tagihan yang sudah PAID.
 */
function buildReceiptData_(invoice, workspace, student, verifier, settings) {
  return {
    receipt_no: String(invoice.receipt_no || buildReceiptNumber_(invoice.period)),
    school_name: settings.school_name || 'SMA MAMBAUL ULUM',
    school_address: settings.school_address || 'Tebul Timur, Pegantenan, Pamekasan.',
    workspace_id: String(workspace.id),
    workspace_name: String(workspace.name),
    academic_year: String(workspace.academic_year || ''),
    invoice_id: String(invoice.id),
    title: String(invoice.title),
    amount: parseNumber_(invoice.amount, 0),
    amount_formatted: formatRupiah_(invoice.amount, settings.currency_label),
    payment_method: String(invoice.payment_method || 'CASH'),
    student_id: String(invoice.user_id),
    student_name: student ? String(student.name) : String(invoice.user_id),
    student_nis: student ? String(student.nis || student.email_nis || '') : '',
    due_date: String(invoice.due_date || ''),
    paid_at: String(invoice.paid_at || invoice.verified_at || ''),
    verified_by_name: verifier ? String(verifier.name) : String(invoice.verified_by || ''),
    transaction_id: String(invoice.transaction_id || ''),
    discount_note: String(invoice.discount_note || ''),
    status: String(invoice.status),
    pdf_url: String(invoice.receipt_pdf_url || '')
  };
}

/**
 * Membuat HTML kuitansi digital lalu mengonversinya ke PDF di Google Drive.
 */
function generateReceiptPdf_(receiptData, workspaceId, period) {
  const html = `
<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="UTF-8">
<style>
  @page { size: A5 landscape; margin: 14mm; }
  body { font-family: Arial, sans-serif; color: #1e293b; font-size: 11px; margin: 0; }
  .box { border: 2px solid #0f172a; padding: 16px 20px; border-radius: 6px; }
  .header { border-bottom: 2px solid #0f172a; padding-bottom: 8px; margin-bottom: 12px; }
  .school { font-size: 15px; font-weight: bold; margin: 0; }
  .addr { font-size: 10px; color: #475569; margin: 2px 0 0; }
  .title-table { width: 100%; border-collapse: collapse; margin-bottom: 10px; }
  .title { font-size: 14px; font-weight: bold; letter-spacing: 0.5px; }
  .badge { background: #dcfce7; color: #166534; padding: 4px 10px; border-radius: 12px; font-weight: bold; font-size: 10px; display: inline-block; }
  table { width: 100%; border-collapse: collapse; margin-top: 6px; }
  td { padding: 5px 4px; vertical-align: top; }
  .label { width: 32%; color: #475569; }
  .amount-box { margin-top: 12px; padding: 10px; background: #f1f5f9; border-left: 4px solid #0f766e; font-size: 14px; font-weight: bold; }
  .footer { margin-top: 18px; width: 100%; }
  .sig { text-align: right; font-size: 10px; }
</style>
</head>
<body>
  <div class="box">
    <div class="header">
      <p class="school">${escapeHtml_(receiptData.school_name || 'SMA MAMBAUL ULUM')}</p>
      <p class="addr">${escapeHtml_(receiptData.school_address || 'Tebul Timur, Pegantenan, Pamekasan.')}</p>
    </div>
    <table class="title-table">
      <tr>
        <td style="padding:0;"><span class="title">KUITANSI PEMBAYARAN DIGITAL</span></td>
        <td style="padding:0;text-align:right;"><span class="badge">LUNAS / PAID</span></td>
      </tr>
    </table>
    <table>
      <tr><td class="label">No. Kuitansi</td><td>: <strong>${escapeHtml_(receiptData.receipt_no)}</strong></td></tr>
      <tr><td class="label">Kelas / Kegiatan OSIS</td><td>: ${escapeHtml_(receiptData.workspace_name)} (${escapeHtml_(receiptData.academic_year)})</td></tr>
      <tr><td class="label">Telah Diterima Dari</td><td>: <strong>${escapeHtml_(receiptData.student_name)}</strong> ${receiptData.student_nis ? '(' + escapeHtml_(receiptData.student_nis) + ')' : ''}</td></tr>
      <tr><td class="label">Untuk Pembayaran</td><td>: ${escapeHtml_(receiptData.title)}</td></tr>
      <tr><td class="label">Metode Pembayaran</td><td>: ${escapeHtml_(receiptData.payment_method)}</td></tr>
      <tr><td class="label">Tanggal Lunas</td><td>: ${escapeHtml_(receiptData.paid_at)}</td></tr>
      <tr><td class="label">ID Transaksi Kas</td><td>: ${escapeHtml_(receiptData.transaction_id || '-')}</td></tr>
      ${receiptData.discount_note ? `<tr><td class="label">Catatan Keringanan</td><td>: ${escapeHtml_(receiptData.discount_note)}</td></tr>` : ''}
    </table>
    <div class="amount-box">Jumlah Diterima: ${escapeHtml_(receiptData.amount_formatted)}</div>
    <table class="footer">
      <tr>
        <td style="font-size:9px;color:#64748b;">Dokumen ini diterbitkan secara otomatis oleh sistem.<br>Dicetak pada: ${escapeHtml_(nowIso_())}</td>
        <td class="sig">Diverifikasi oleh,<br><br><br><strong>${escapeHtml_(receiptData.verified_by_name || 'Bendahara')}</strong></td>
      </tr>
    </table>
  </div>
</body>
</html>`;

  const fileName = sanitizeFileName_(`Kuitansi_${receiptData.receipt_no.replace(/\//g, '_')}.pdf`);
  const pdfBlob = HtmlService.createHtmlOutput(html).getAs(MimeType.PDF).setName(fileName);
  return saveBlobToDrive_(pdfBlob, 'kuitansi_pdf', workspaceId, period);
}

/**
 * Membangun laporan keuangan PDF lengkap (kop sekolah, ringkasan saldo,
 * tabel transaksi, lampiran thumbnail struk, daftar tunggakan, kolom tanda tangan).
 */
function generateMonthlyReportPdf_(options) {
  const {
    workspace,
    title,
    periodLabel,
    periodFolder,
    openingBalance,
    totalIn,
    totalOut,
    closingBalance,
    transactions,
    unpaidInvoices,
    usersMap,
    budgetsMap,
    settings,
    treasurerName,
    advisorName,
    includeThumbnails
  } = options;

  const currency = settings.currency_label || 'Rp';

  // Baris transaksi untuk tabel utama
  let txRowsHtml = '';
  const approvedList = transactions.filter(t => String(t.status) === 'APPROVED');
  const pendingList = transactions.filter(t => String(t.status) === 'PENDING_APPROVAL');
  let running = openingBalance;

  approvedList.forEach((t, idx) => {
    const amt = parseNumber_(t.amount, 0);
    const isIn = String(t.type) === 'IN';
    running += isIn ? amt : -amt;
    const budgetTitle = t.budget_id && budgetsMap[t.budget_id] ? budgetsMap[t.budget_id].title : '-';
    txRowsHtml += `
      <tr>
        <td class="center">${idx + 1}</td>
        <td>${escapeHtml_(t.transaction_date || String(t.created_at || '').substring(0, 10))}</td>
        <td>${escapeHtml_(t.category)}</td>
        <td>${escapeHtml_(t.description)}</td>
        <td>${escapeHtml_(budgetTitle)}</td>
        <td class="right in-amt">${isIn ? escapeHtml_(formatRupiah_(amt, currency)) : '-'}</td>
        <td class="right out-amt">${!isIn ? escapeHtml_(formatRupiah_(amt, currency)) : '-'}</td>
        <td class="right">${escapeHtml_(formatRupiah_(running, currency))}</td>
      </tr>`;
  });

  if (!txRowsHtml) {
    txRowsHtml = '<tr><td colspan="8" class="center muted">Tidak ada transaksi disetujui pada periode ini.</td></tr>';
  }

  // Baris daftar tunggakan iuran
  let unpaidRowsHtml = '';
  let unpaidTotal = 0;
  unpaidInvoices.forEach((inv, idx) => {
    const stu = usersMap[inv.user_id];
    const amt = parseNumber_(inv.amount, 0);
    unpaidTotal += amt;
    unpaidRowsHtml += `
      <tr>
        <td class="center">${idx + 1}</td>
        <td>${escapeHtml_(stu ? stu.name : inv.user_id)}</td>
        <td>${escapeHtml_(stu ? (stu.nis || stu.email_nis || '-') : '-')}</td>
        <td>${escapeHtml_(inv.title)}</td>
        <td class="center">${escapeHtml_(inv.due_date)}</td>
        <td class="center">${escapeHtml_(inv.status)}</td>
        <td class="right">${escapeHtml_(formatRupiah_(amt, currency))}</td>
      </tr>`;
  });

  if (!unpaidRowsHtml) {
    unpaidRowsHtml = '<tr><td colspan="7" class="center muted">Tidak ada tunggakan iuran pada periode ini.</td></tr>';
  }

  // Baris catatan pending approval bila ada
  let pendingSectionHtml = '';
  if (pendingList.length > 0) {
    let pRows = '';
    pendingList.forEach((p, idx) => {
      pRows += `<tr><td class="center">${idx + 1}</td><td>${escapeHtml_(p.transaction_date || '')}</td><td>${escapeHtml_(p.category)}</td><td>${escapeHtml_(p.description)}</td><td class="right">${escapeHtml_(formatRupiah_(p.amount, currency))}</td></tr>`;
    });
    pendingSectionHtml = `
      <h3>Catatan: Transaksi Menunggu Persetujuan (Belum Memotong Saldo)</h3>
      <table class="data">
        <thead><tr><th>No</th><th>Tanggal</th><th>Kategori</th><th>Keterangan</th><th>Nominal</th></tr></thead>
        <tbody>${pRows}</tbody>
      </table>`;
  }

  // Lampiran thumbnail struk/nota pengeluaran (layout tabel 2 kolom agar kompatibel dengan renderer PDF GAS)
  let thumbsHtml = '';
  if (includeThumbnails) {
    const expenseWithReceipt = approvedList.filter(t => String(t.type) === 'OUT' && (t.receipt_file_id || t.receipt_url));
    if (expenseWithReceipt.length > 0) {
      let thumbRows = '';
      let loadedCount = 0;
      const cards = expenseWithReceipt.map(t => {
        const fId = t.receipt_file_id || extractDriveFileId_(t.receipt_url);
        let imgTag = `<div class="no-img">Lampiran tidak tersedia inline.<br><a href="${escapeHtml_(t.receipt_url)}">Buka di Drive</a></div>`;
        if (fId && loadedCount < CONFIG.MAX_PDF_THUMBNAILS) {
          const dataUri = getDriveImageDataUri_(fId);
          if (dataUri) {
            imgTag = `<img src="${dataUri}" alt="Struk" class="thumb-img">`;
            loadedCount++;
          }
        }
        return `
          <div class="thumb-card">
            ${imgTag}
            <div class="thumb-caption">
              <strong>${escapeHtml_(t.transaction_date || '')} - ${escapeHtml_(t.category)}</strong><br>
              ${escapeHtml_(t.description)}<br>
              <span>${escapeHtml_(formatRupiah_(t.amount, currency))}</span>
            </div>
          </div>`;
      });

      for (let i = 0; i < cards.length; i += 2) {
        thumbRows += `<tr><td class="thumb-cell">${cards[i]}</td><td class="thumb-cell">${cards[i + 1] || ''}</td></tr>`;
      }
      thumbsHtml = `<div class="page-break"></div><h3>Lampiran Bukti Struk / Nota Pengeluaran</h3><table class="thumb-table"><tbody>${thumbRows}</tbody></table>`;
    }
  }

  const html = `
<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="UTF-8">
<style>
  @page { size: A4 portrait; margin: 14mm 12mm; }
  body { font-family: Arial, sans-serif; color: #0f172a; font-size: 9.5px; line-height: 1.35; }
  .kop { text-align: center; border-bottom: 3px double #0f172a; padding-bottom: 8px; margin-bottom: 12px; }
  .kop h1 { font-size: 16px; margin: 0; text-transform: uppercase; }
  .kop p { margin: 2px 0; font-size: 9.5px; color: #334155; }
  .doc-title { text-align: center; margin: 10px 0; }
  .doc-title h2 { font-size: 12.5px; margin: 0; }
  .doc-title span { font-size: 10px; color: #475569; }
  .summary-table { width: 100%; border-collapse: collapse; margin: 10px 0 14px; }
  .summary-table td { border: 1px solid #cbd5e1; padding: 6px 8px; background: #f8fafc; width: 25%; }
  .summary-label { font-size: 8.5px; color: #475569; display: block; }
  .summary-val { font-size: 11.5px; font-weight: bold; }
  h3 { font-size: 10.5px; margin: 12px 0 6px; border-left: 3px solid #0f766e; padding-left: 6px; }
  table.data { width: 100%; border-collapse: collapse; font-size: 8.8px; }
  table.data th { background: #0f172a; color: #ffffff; padding: 5px 4px; border: 1px solid #0f172a; }
  table.data td { border: 1px solid #cbd5e1; padding: 4px; vertical-align: top; }
  .center { text-align: center; }
  .right { text-align: right; white-space: nowrap; }
  .muted { color: #64748b; }
  .in-amt { color: #166534; }
  .out-amt { color: #991b1b; }
  .total-row td { font-weight: bold; background: #f1f5f9; }
  .sig-table { width: 100%; margin-top: 24px; }
  .sig-table td { width: 50%; text-align: center; vertical-align: top; font-size: 9.5px; }
  .page-break { page-break-before: always; }
  .thumb-table { width: 100%; border-collapse: separate; border-spacing: 8px; table-layout: fixed; }
  .thumb-cell { width: 50%; vertical-align: top; padding: 0; }
  .thumb-card { border: 1px solid #cbd5e1; padding: 6px; page-break-inside: avoid; }
  .thumb-img { max-width: 100%; max-height: 180px; display: block; margin: 0 auto 4px; }
  .no-img { background: #f8fafc; padding: 16px 8px; text-align: center; color: #64748b; font-size: 8.5px; }
  .thumb-caption { font-size: 8px; border-top: 1px solid #e2e8f0; padding-top: 4px; }
  .footnote { margin-top: 14px; font-size: 8px; color: #64748b; text-align: right; }
</style>
</head>
<body>
  <div class="kop">
    <h1>${escapeHtml_(settings.school_name || 'SMA MAMBAUL ULUM')}</h1>
    <p>${escapeHtml_(settings.school_address || 'Tebul Timur, Pegantenan, Pamekasan.')}</p>
    <p>${escapeHtml_(settings.school_subtitle || '')}</p>
  </div>

  <div class="doc-title">
    <h2>${escapeHtml_(title || 'LAPORAN KEUANGAN KAS')}</h2>
    <span>Workspace: <strong>${escapeHtml_(workspace.name)}</strong> (${escapeHtml_(workspace.type)}) | Tahun Ajaran: ${escapeHtml_(workspace.academic_year || '-')} | Periode: <strong>${escapeHtml_(periodLabel)}</strong></span>
  </div>

  <table class="summary-table">
    <tr>
      <td><span class="summary-label">Saldo Awal</span><span class="summary-val">${escapeHtml_(formatRupiah_(openingBalance, currency))}</span></td>
      <td><span class="summary-label">Total Pemasukan</span><span class="summary-val in-amt">${escapeHtml_(formatRupiah_(totalIn, currency))}</span></td>
      <td><span class="summary-label">Total Pengeluaran</span><span class="summary-val out-amt">${escapeHtml_(formatRupiah_(totalOut, currency))}</span></td>
      <td><span class="summary-label">Saldo Akhir</span><span class="summary-val">${escapeHtml_(formatRupiah_(closingBalance, currency))}</span></td>
    </tr>
  </table>

  <h3>Rincian Arus Kas (Buku Kas Terbuka)</h3>
  <table class="data">
    <thead>
      <tr>
        <th style="width:4%;">No</th>
        <th style="width:11%;">Tanggal</th>
        <th style="width:12%;">Kategori</th>
        <th>Keterangan</th>
        <th style="width:13%;">Pos Anggaran</th>
        <th style="width:12%;">Masuk</th>
        <th style="width:12%;">Keluar</th>
        <th style="width:12%;">Saldo</th>
      </tr>
    </thead>
    <tbody>
      <tr class="total-row">
        <td colspan="7" class="right">Saldo Awal Periode</td>
        <td class="right">${escapeHtml_(formatRupiah_(openingBalance, currency))}</td>
      </tr>
      ${txRowsHtml}
      <tr class="total-row">
        <td colspan="5" class="right">TOTAL PERIODE</td>
        <td class="right in-amt">${escapeHtml_(formatRupiah_(totalIn, currency))}</td>
        <td class="right out-amt">${escapeHtml_(formatRupiah_(totalOut, currency))}</td>
        <td class="right">${escapeHtml_(formatRupiah_(closingBalance, currency))}</td>
      </tr>
    </tbody>
  </table>

  ${pendingSectionHtml}

  <h3>Daftar Tunggakan Iuran (${unpaidInvoices.length} Tagihan)</h3>
  <table class="data">
    <thead>
      <tr>
        <th style="width:5%;">No</th>
        <th>Nama Siswa/Anggota</th>
        <th style="width:14%;">NIS / ID</th>
        <th>Judul Tagihan</th>
        <th style="width:12%;">Jatuh Tempo</th>
        <th style="width:11%;">Status</th>
        <th style="width:14%;">Nominal</th>
      </tr>
    </thead>
    <tbody>
      ${unpaidRowsHtml}
      <tr class="total-row">
        <td colspan="6" class="right">TOTAL TUNGGAKAN</td>
        <td class="right">${escapeHtml_(formatRupiah_(unpaidTotal, currency))}</td>
      </tr>
    </tbody>
  </table>

  <table class="sig-table">
    <tr>
      <td>Mengetahui / Dibuat oleh,<br>${escapeHtml_(settings.treasurer_label || 'Bendahara')}<br><br><br><br><strong>(${escapeHtml_(treasurerName || '_______________________')})</strong></td>
      <td>Menyetujui,<br>${escapeHtml_(settings.principal_label || 'Wali Kelas / Pembina OSIS')}<br><br><br><br><strong>(${escapeHtml_(advisorName || '_______________________')})</strong></td>
    </tr>
  </table>

  <div class="footnote">Dicetak otomatis oleh Sistem Kas Kelas & OSIS pada ${escapeHtml_(nowIso_())}</div>
  ${thumbsHtml}
</body>
</html>`;

  const fileName = sanitizeFileName_(`Laporan_${workspace.name}_${periodFolder}.pdf`);
  const pdfBlob = HtmlService.createHtmlOutput(html).getAs(MimeType.PDF).setName(fileName);
  return saveBlobToDrive_(pdfBlob, 'laporan_pdf', workspace.id, periodFolder);
}

/**
 * Mengonversi array objek ke string CSV dengan UTF-8 BOM dan proteksi formula injection.
 */
function buildCsvString_(headers, rowObjects) {
  const lines = [];
  lines.push(headers.map(h => sanitizeCsvCell_(h.label)).join(','));
  rowObjects.forEach(obj => {
    lines.push(headers.map(h => sanitizeCsvCell_(obj[h.key])).join(','));
  });
  return '\uFEFF' + lines.join('\r\n');
}

/**
 * Helper formatter entitas Workspace untuk respons API.
 */
function formatWorkspace_(w, effectiveRole, defaultThreshold) {
  const rawThreshold = w.approval_threshold;
  const threshold =
    rawThreshold !== '' && rawThreshold !== null && rawThreshold !== undefined && isFinite(parseNumber_(rawThreshold, NaN))
      ? Math.round(parseNumber_(rawThreshold, defaultThreshold))
      : defaultThreshold;
  return {
    id: String(w.id),
    name: String(w.name),
    type: String(w.type),
    academic_year: String(w.academic_year || ''),
    approval_threshold: threshold,
    description: String(w.description || ''),
    is_active: parseBoolean_(w.is_active, true),
    member_role: effectiveRole || null,
    created_at: String(w.created_at || ''),
    updated_at: String(w.updated_at || '')
  };
}

/**
 * Helper formatter entitas Transaksi untuk respons API.
 */
function formatTransaction_(t, usersMap, budgetsMap) {
  const creator = usersMap && usersMap[t.created_by];
  const approver = usersMap && usersMap[t.approved_by];
  const budget = budgetsMap && budgetsMap[t.budget_id];
  return {
    id: String(t.id),
    workspace_id: String(t.workspace_id),
    budget_id: String(t.budget_id || ''),
    budget_title: budget ? String(budget.title) : '',
    type: String(t.type),
    category: String(t.category),
    amount: Math.round(parseNumber_(t.amount, 0)),
    description: String(t.description || ''),
    receipt_url: String(t.receipt_url || ''),
    receipt_file_id: String(t.receipt_file_id || ''),
    status: String(t.status),
    transaction_date: String(t.transaction_date || String(t.created_at || '').substring(0, 10)),
    period: derivePeriod_(t.transaction_date || t.created_at, t.period),
    invoice_id: String(t.invoice_id || ''),
    rejection_reason: String(t.rejection_reason || ''),
    created_by: String(t.created_by || ''),
    created_by_name: creator ? String(creator.name) : '',
    approved_by: String(t.approved_by || ''),
    approved_by_name: approver ? String(approver.name) : '',
    approved_at: String(t.approved_at || ''),
    is_locked: parseBoolean_(t.is_locked, false),
    created_at: String(t.created_at || ''),
    updated_at: String(t.updated_at || ''),
    updated_by: String(t.updated_by || '')
  };
}

/**
 * Helper formatter entitas Invoice untuk respons API.
 */
function formatInvoice_(inv, usersMap, budgetsMap) {
  const student = usersMap && usersMap[inv.user_id];
  const verifier = usersMap && usersMap[inv.verified_by];
  const budget = budgetsMap && budgetsMap[inv.budget_id];
  return {
    id: String(inv.id),
    workspace_id: String(inv.workspace_id),
    user_id: String(inv.user_id),
    user_name: student ? String(student.name) : '',
    user_nis: student ? String(student.nis || student.email_nis || '') : '',
    invoice_batch_id: String(inv.invoice_batch_id || ''),
    budget_id: String(inv.budget_id || ''),
    budget_title: budget ? String(budget.title) : '',
    title: String(inv.title),
    amount: Math.round(parseNumber_(inv.amount, 0)),
    billing_type: String(inv.billing_type || 'INCIDENTAL'),
    due_date: String(inv.due_date || ''),
    period: derivePeriod_(inv.due_date || inv.created_at, inv.period),
    status: String(inv.status),
    payment_method: String(inv.payment_method || ''),
    proof_url: String(inv.proof_url || ''),
    proof_file_id: String(inv.proof_file_id || ''),
    rejection_reason: String(inv.rejection_reason || ''),
    receipt_no: String(inv.receipt_no || ''),
    receipt_pdf_url: String(inv.receipt_pdf_url || ''),
    discount_note: String(inv.discount_note || ''),
    paid_at: String(inv.paid_at || ''),
    verified_by: String(inv.verified_by || ''),
    verified_by_name: verifier ? String(verifier.name) : '',
    verified_at: String(inv.verified_at || ''),
    transaction_id: String(inv.transaction_id || ''),
    created_by: String(inv.created_by || ''),
    created_at: String(inv.created_at || ''),
    updated_at: String(inv.updated_at || '')
  };
}

// ============================================================================
// 9. HANDLER MODUL: SISTEM, AUTH, SETTINGS & TAHUN AJARAN
// ============================================================================

function handleHealth_() {
  return {
    status: 200,
    message: 'API aktif.',
    data: {
      app_name: CONFIG.APP_NAME,
      version: CONFIG.API_VERSION,
      timezone: CONFIG.TIMEZONE,
      server_time: nowIso_(),
      expense_categories: CONFIG.DEFAULT_EXPENSE_CATEGORIES
    }
  };
}

function handleSystemSetup_(req) {
  const props = PropertiesService.getScriptProperties();
  const configuredKey = props.getProperty(CONFIG.PROP_KEYS.SETUP_KEY);
  const suppliedKey = String(req.body.setup_key || req.params.setup_key || '');

  // Izinkan jika setup_key cocok, atau jika token adalah SUPER_ADMIN
  let authorized = Boolean(configuredKey && timingSafeEqual_(suppliedKey, configuredKey));
  if (!authorized) {
    const auth = authenticateRequest_(req);
    requireSuperAdmin_(auth.user);
    authorized = true;
  }

  return withScriptLock_(() => {
    const dbInfo = ensureDatabaseSetup_();
    const rootFolder = getOrCreateRootFolder_();
    return {
      status: 200,
      message: 'Inisialisasi database dan folder Google Drive berhasil.',
      data: Object.assign({}, dbInfo, {
        drive_root_folder_id: rootFolder.getId(),
        drive_root_folder_name: rootFolder.getName()
      })
    };
  });
}

function handleAuthLogin_(req) {
  const identifier = requireNonEmptyString_(req.body.email_nis || req.body.email || req.body.nis, 'email_nis').toLowerCase();
  const password = requireNonEmptyString_(req.body.password, 'password');

  const users = getSheetRows_(SHEETS.USERS);
  const user = users.find(u => {
    const matchMain = String(u.email_nis || '').trim().toLowerCase() === identifier;
    const matchEmail = String(u.email || '').trim().toLowerCase() === identifier;
    const matchNis = String(u.nis || '').trim().toLowerCase() === identifier;
    return matchMain || matchEmail || matchNis;
  });

  if (!user || !verifyPassword_(password, user.password_hash)) {
    throw createApiError_(401, 'INVALID_CREDENTIALS', 'Email/NIS atau password salah.');
  }
  if (!parseBoolean_(user.is_active, true)) {
    throw createApiError_(403, 'USER_INACTIVE', 'Akun Anda sedang dinonaktifkan. Hubungi Admin sekolah.');
  }

  const session = withScriptLock_(() => {
    const created = createSession_(user.id);
    writeAuditLog_(user.id, 'LOGIN', SHEETS.USERS, user.id, { email_nis: user.email_nis }, '');
    return created;
  });

  return {
    status: 200,
    message: 'Login berhasil.',
    data: {
      token: session.token,
      expires_at: session.expires_at,
      user: sanitizeUser_(user),
      workspaces: getUserWorkspaces_(user)
    }
  };
}

function handleAuthLogout_(req) {
  const auth = authenticateRequest_(req);
  withScriptLock_(() => {
    revokeSession_(auth.tokenHash);
    writeAuditLog_(auth.user.id, 'LOGOUT', SHEETS.USERS, auth.user.id, {}, '');
  });
  return { status: 200, message: 'Logout berhasil.', data: null };
}

function handleAuthMe_(req) {
  const auth = authenticateRequest_(req);
  const unreadNotif = getSheetRows_(SHEETS.NOTIFICATIONS).filter(
    n => String(n.user_id) === String(auth.user.id) && !parseBoolean_(n.is_read, false)
  ).length;

  return {
    status: 200,
    data: {
      user: sanitizeUser_(auth.user),
      workspaces: getUserWorkspaces_(auth.user),
      unread_notifications: unreadNotif
    }
  };
}

function handleAuthChangePassword_(req) {
  const auth = authenticateRequest_(req);
  const oldPassword = requireNonEmptyString_(req.body.old_password, 'old_password');
  const newPassword = requireNonEmptyString_(req.body.new_password, 'new_password');

  if (!verifyPassword_(oldPassword, auth.user.password_hash)) {
    throw createApiError_(400, 'WRONG_PASSWORD', 'Password lama tidak sesuai.');
  }
  const newHash = hashPassword_(newPassword);

  withScriptLock_(() => {
    updateRowById_(SHEETS.USERS, auth.user.id, {
      password_hash: newHash,
      updated_at: nowIso_()
    });
    writeAuditLog_(auth.user.id, 'CHANGE_PASSWORD', SHEETS.USERS, auth.user.id, {}, '');
  });

  return { status: 200, message: 'Password berhasil diperbarui.', data: null };
}

function handleAuthRegister_(req) {
  const settings = getSettingsMap_();
  const selfRegisterAllowed = parseBoolean_(settings.allow_self_register, false);
  let actorId = 'SELF_REGISTER';
  let requestedRole = 'MEMBER';
  let safeBody = Object.assign({}, req.body);

  if (req.token) {
    const auth = authenticateRequest_(req);
    requireSuperAdmin_(auth.user);
    actorId = auth.user.id;
    requestedRole = req.body.role ? requireEnum_(req.body.role, ENUMS.USER_ROLES, 'role') : 'MEMBER';
  } else if (!selfRegisterAllowed) {
    throw createApiError_(403, 'SELF_REGISTER_DISABLED', 'Registrasi mandiri dinonaktifkan. Hubungi Super Admin.');
  } else {
    // Saat registrasi mandiri, paksa peran MEMBER dan cegah pemilihan workspace/peran istimewa
    delete safeBody.workspace_id;
    delete safeBody.member_role;
  }

  return createUserInternal_(safeBody, requestedRole, actorId);
}

function handleSettingsGet_(req) {
  authenticateRequest_(req);
  const settings = getSettingsMap_();
  return {
    status: 200,
    data: Object.assign({}, settings, {
      expense_categories: CONFIG.DEFAULT_EXPENSE_CATEGORIES
    })
  };
}

function handleSettingsUpdate_(req) {
  const auth = authenticateRequest_(req);
  requireSuperAdmin_(auth.user);

  const updates = req.body.settings || req.body;
  const allowedKeys = DEFAULT_SETTINGS.map(d => d.key);
  const changed = {};

  return withScriptLock_(() => {
    const now = nowIso_();
    allowedKeys.forEach(key => {
      if (Object.prototype.hasOwnProperty.call(updates, key)) {
        let val = String(updates[key] === undefined || updates[key] === null ? '' : updates[key]).trim();
        if (key === 'default_approval_threshold') {
          val = String(requireAmount_(val, key, true));
        }
        const existing = updateRowByKey_(SHEETS.SETTINGS, 'key', key, { value: val, updated_at: now });
        if (!existing) {
          const def = DEFAULT_SETTINGS.find(d => d.key === key);
          appendRowObject_(SHEETS.SETTINGS, {
            key: key,
            value: val,
            description: def ? def.description : '',
            updated_at: now
          });
        }
        changed[key] = val;
      }
    });

    writeAuditLog_(auth.user.id, 'UPDATE_SETTINGS', SHEETS.SETTINGS, 'GLOBAL', changed, '');
    return { status: 200, message: 'Pengaturan berhasil disimpan.', data: getSettingsMap_() };
  });
}

function handleAcademicYearsList_(req) {
  authenticateRequest_(req);
  const rows = getSheetRows_(SHEETS.ACADEMIC_YEARS).map(r => ({
    id: String(r.id),
    name: String(r.name),
    start_date: String(r.start_date || ''),
    end_date: String(r.end_date || ''),
    is_active: parseBoolean_(r.is_active, false),
    created_at: String(r.created_at || ''),
    updated_at: String(r.updated_at || '')
  }));
  rows.sort((a, b) => b.name.localeCompare(a.name));
  return { status: 200, data: rows };
}

function handleAcademicYearsCreate_(req) {
  const auth = authenticateRequest_(req);
  requireSuperAdmin_(auth.user);

  const name = requireNonEmptyString_(req.body.name, 'name');
  const startDate = req.body.start_date ? requireDateStr_(req.body.start_date, 'start_date') : '';
  const endDate = req.body.end_date ? requireDateStr_(req.body.end_date, 'end_date') : '';
  const isActive = parseBoolean_(req.body.is_active, false);

  return withScriptLock_(() => {
    const existing = getSheetRows_(SHEETS.ACADEMIC_YEARS);
    if (existing.some(r => String(r.name).toLowerCase() === name.toLowerCase())) {
      throw createApiError_(409, 'DUPLICATE_ENTRY', `Tahun ajaran '${name}' sudah terdaftar.`);
    }

    const now = nowIso_();
    if (isActive) {
      const deactivate = {};
      existing.forEach(r => {
        if (parseBoolean_(r.is_active, false)) deactivate[String(r.id)] = { is_active: false, updated_at: now };
      });
      updateRowsBulk_(SHEETS.ACADEMIC_YEARS, deactivate);
    }

    const record = {
      id: generateId_('AY'),
      name: name,
      start_date: startDate,
      end_date: endDate,
      is_active: isActive,
      created_at: now,
      updated_at: now
    };
    appendRowObject_(SHEETS.ACADEMIC_YEARS, record);
    writeAuditLog_(auth.user.id, 'CREATE_ACADEMIC_YEAR', SHEETS.ACADEMIC_YEARS, record.id, record, '');
    return { status: 201, message: 'Tahun ajaran berhasil ditambahkan.', data: record };
  });
}

function handleAcademicYearsUpdate_(req) {
  const auth = authenticateRequest_(req);
  requireSuperAdmin_(auth.user);

  const id = requireNonEmptyString_(req.body.id, 'id');
  return withScriptLock_(() => {
    const rows = getSheetRows_(SHEETS.ACADEMIC_YEARS);
    const target = rows.find(r => String(r.id) === id);
    if (!target) {
      throw createApiError_(404, 'NOT_FOUND', `Tahun ajaran '${id}' tidak ditemukan.`);
    }

    const now = nowIso_();
    const updates = { updated_at: now };
    if (req.body.name !== undefined) updates.name = requireNonEmptyString_(req.body.name, 'name');
    if (req.body.start_date !== undefined) updates.start_date = req.body.start_date ? requireDateStr_(req.body.start_date, 'start_date') : '';
    if (req.body.end_date !== undefined) updates.end_date = req.body.end_date ? requireDateStr_(req.body.end_date, 'end_date') : '';
    if (req.body.is_active !== undefined) {
      const activate = parseBoolean_(req.body.is_active, false);
      updates.is_active = activate;
      if (activate) {
        const deactivate = {};
        rows.forEach(r => {
          if (String(r.id) !== id && parseBoolean_(r.is_active, false)) {
            deactivate[String(r.id)] = { is_active: false, updated_at: now };
          }
        });
        updateRowsBulk_(SHEETS.ACADEMIC_YEARS, deactivate);
      }
    }

    const updated = updateRowById_(SHEETS.ACADEMIC_YEARS, id, updates);
    writeAuditLog_(auth.user.id, 'UPDATE_ACADEMIC_YEAR', SHEETS.ACADEMIC_YEARS, id, updates, '');
    return { status: 200, message: 'Tahun ajaran berhasil diperbarui.', data: updated };
  });
}

function handleAcademicYearsDelete_(req) {
  const auth = authenticateRequest_(req);
  requireSuperAdmin_(auth.user);

  const id = requireNonEmptyString_(req.body.id, 'id');
  return withScriptLock_(() => {
    const target = getSheetRows_(SHEETS.ACADEMIC_YEARS).find(r => String(r.id) === id);
    if (!target) throw createApiError_(404, 'NOT_FOUND', `Tahun ajaran '${id}' tidak ditemukan.`);
    const usedByWs = getSheetRows_(SHEETS.WORKSPACES).some(
      w => String(w.academic_year) === String(target.name) && parseBoolean_(w.is_active, true)
    );
    if (usedByWs) {
      throw createApiError_(409, 'IN_USE', 'Tahun ajaran tidak dapat dihapus karena masih dipakai oleh workspace aktif.');
    }
    deleteRowById_(SHEETS.ACADEMIC_YEARS, id);
    writeAuditLog_(auth.user.id, 'DELETE_ACADEMIC_YEAR', SHEETS.ACADEMIC_YEARS, id, target, '');
    return { status: 200, message: 'Tahun ajaran berhasil dihapus.', data: null };
  });
}

// ============================================================================
// 10. HANDLER MODUL: USERS, IMPORT SISWA, WORKSPACE & ANGGOTA
// ============================================================================

function createUserInternal_(body, role, actorId) {
  const name = requireNonEmptyString_(body.name, 'name');
  const emailNis = requireNonEmptyString_(body.email_nis || body.email || body.nis, 'email_nis');
  const password = requireNonEmptyString_(body.password, 'password');
  const phone = String(body.phone || '').trim();
  const email = String(body.email || (isValidEmail_(emailNis) ? emailNis : '')).trim();
  const nis = String(body.nis || (!isValidEmail_(emailNis) ? emailNis : '')).trim();
  const passwordHash = hashPassword_(password);

  if (email && !isValidEmail_(email)) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Format email tidak valid.');
  }

  return withScriptLock_(() => {
    const users = getSheetRows_(SHEETS.USERS);
    const keyLower = emailNis.toLowerCase();
    if (users.some(u => String(u.email_nis).toLowerCase() === keyLower)) {
      throw createApiError_(409, 'DUPLICATE_USER', `Akun dengan email/NIS '${emailNis}' sudah terdaftar.`);
    }

    const now = nowIso_();
    const record = {
      id: generateId_('USR'),
      name: name,
      email_nis: emailNis,
      password_hash: passwordHash,
      role: role,
      phone: phone,
      email: email,
      nis: nis,
      is_active: true,
      created_at: now,
      updated_at: now
    };
    appendRowObject_(SHEETS.USERS, record);

    if (body.workspace_id) {
      const ws = getWorkspaceById_(body.workspace_id);
      if (ws) {
        const mRole = body.member_role
          ? requireEnum_(body.member_role, ENUMS.MEMBER_ROLES, 'member_role')
          : (role === 'ADVISOR' || role === 'TREASURER' ? role : 'MEMBER');
        appendRowObject_(SHEETS.WORKSPACE_MEMBERS, {
          id: generateId_('WSM'),
          workspace_id: String(ws.id),
          user_id: record.id,
          member_role: mRole,
          is_active: true,
          joined_at: todayDateStr_(),
          created_at: now
        });
      }
    }

    writeAuditLog_(
      actorId,
      'CREATE_USER',
      SHEETS.USERS,
      record.id,
      { name: name, email_nis: emailNis, role: role },
      body.workspace_id || ''
    );
    return { status: 201, message: 'Akun pengguna berhasil dibuat.', data: sanitizeUser_(record) };
  });
}

function handleUsersList_(req) {
  const auth = authenticateRequest_(req);
  const wsId = String(req.params.workspace_id || '').trim();
  const roleFilter = String(req.params.role || '').trim().toUpperCase();
  const search = String(req.params.search || '').trim().toLowerCase();

  let users = getSheetRows_(SHEETS.USERS);

  if (String(auth.user.role) !== 'SUPER_ADMIN') {
    if (!wsId) {
      throw createApiError_(403, 'FORBIDDEN', 'Parameter workspace_id wajib diisi untuk non-Super Admin.');
    }
    requireWorkspaceAccess_(auth.user, wsId, ['ADVISOR', 'TREASURER']);
  }

  if (wsId) {
    const memberIds = {};
    getSheetRows_(SHEETS.WORKSPACE_MEMBERS).forEach(m => {
      if (String(m.workspace_id) === wsId && parseBoolean_(m.is_active, true)) {
        memberIds[String(m.user_id)] = true;
      }
    });
    users = users.filter(u => Boolean(memberIds[String(u.id)]));
  }

  if (roleFilter) {
    users = users.filter(u => String(u.role) === roleFilter);
  }
  if (search) {
    users = users.filter(
      u =>
        String(u.name).toLowerCase().indexOf(search) !== -1 ||
        String(u.email_nis).toLowerCase().indexOf(search) !== -1 ||
        String(u.nis || '').toLowerCase().indexOf(search) !== -1 ||
        String(u.email || '').toLowerCase().indexOf(search) !== -1
    );
  }

  users.sort((a, b) => String(a.name).localeCompare(String(b.name)));
  const paged = paginateArray_(users.map(sanitizeUser_), req.params);
  return { status: 200, data: paged.items, meta: paged.meta };
}

function handleUsersGet_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.params.id, 'id');
  if (String(auth.user.role) !== 'SUPER_ADMIN' && String(auth.user.id) !== id) {
    throw createApiError_(403, 'FORBIDDEN', 'Anda tidak memiliki izin untuk melihat profil pengguna ini.');
  }
  const user = getUserById_(id);
  if (!user) throw createApiError_(404, 'USER_NOT_FOUND', `Pengguna '${id}' tidak ditemukan.`);
  return { status: 200, data: sanitizeUser_(user) };
}

function handleUsersCreate_(req) {
  const auth = authenticateRequest_(req);
  requireSuperAdmin_(auth.user);
  const role = req.body.role ? requireEnum_(req.body.role, ENUMS.USER_ROLES, 'role') : 'MEMBER';
  return createUserInternal_(req.body, role, auth.user.id);
}

function handleUsersUpdate_(req) {
  const auth = authenticateRequest_(req);
  const targetId = requireNonEmptyString_(req.body.id || auth.user.id, 'id');
  const isAdmin = String(auth.user.role) === 'SUPER_ADMIN';

  if (!isAdmin && String(auth.user.id) !== targetId) {
    throw createApiError_(403, 'FORBIDDEN', 'Anda hanya dapat memperbarui profil milik sendiri.');
  }

  return withScriptLock_(() => {
    const existing = getUserById_(targetId);
    if (!existing) throw createApiError_(404, 'USER_NOT_FOUND', `Pengguna '${targetId}' tidak ditemukan.`);

    const updates = { updated_at: nowIso_() };
    if (req.body.name !== undefined) updates.name = requireNonEmptyString_(req.body.name, 'name');
    if (req.body.phone !== undefined) updates.phone = String(req.body.phone || '').trim();
    if (req.body.email !== undefined) {
      const em = String(req.body.email || '').trim();
      if (em && !isValidEmail_(em)) throw createApiError_(400, 'VALIDATION_ERROR', 'Format email tidak valid.');
      updates.email = em;
    }

    if (isAdmin) {
      if (req.body.email_nis !== undefined) {
        const newKey = requireNonEmptyString_(req.body.email_nis, 'email_nis');
        const duplicate = getSheetRows_(SHEETS.USERS).some(
          u => String(u.id) !== targetId && String(u.email_nis).toLowerCase() === newKey.toLowerCase()
        );
        if (duplicate) throw createApiError_(409, 'DUPLICATE_USER', `Email/NIS '${newKey}' sudah digunakan.`);
        updates.email_nis = newKey;
      }
      if (req.body.nis !== undefined) updates.nis = String(req.body.nis || '').trim();
      if (req.body.role !== undefined) updates.role = requireEnum_(req.body.role, ENUMS.USER_ROLES, 'role');
      if (req.body.is_active !== undefined) updates.is_active = parseBoolean_(req.body.is_active, true);
      if (req.body.password) updates.password_hash = hashPassword_(req.body.password);
    }

    const updated = updateRowById_(SHEETS.USERS, targetId, updates);
    const auditPayload = Object.assign({}, updates);
    if (auditPayload.password_hash) auditPayload.password_hash = '[REDACTED]';
    writeAuditLog_(auth.user.id, 'UPDATE_USER', SHEETS.USERS, targetId, auditPayload, '');

    return { status: 200, message: 'Data pengguna berhasil diperbarui.', data: sanitizeUser_(updated) };
  });
}

function handleUsersDelete_(req) {
  const auth = authenticateRequest_(req);
  requireSuperAdmin_(auth.user);
  const targetId = requireNonEmptyString_(req.body.id, 'id');

  if (targetId === String(auth.user.id)) {
    throw createApiError_(400, 'INVALID_OPERATION', 'Super Admin tidak dapat menonaktifkan akunnya sendiri.');
  }

  return withScriptLock_(() => {
    const existing = getUserById_(targetId);
    if (!existing) throw createApiError_(404, 'USER_NOT_FOUND', `Pengguna '${targetId}' tidak ditemukan.`);

    updateRowById_(SHEETS.USERS, targetId, { is_active: false, updated_at: nowIso_() });
    writeAuditLog_(auth.user.id, 'DEACTIVATE_USER', SHEETS.USERS, targetId, { email_nis: existing.email_nis }, '');
    return { status: 200, message: 'Akun pengguna berhasil dinonaktifkan.', data: null };
  });
}

/**
 * Import massal siswa dari array JSON (`rows`) atau string CSV (`csv_content`).
 * Mendukung langsung pendaftaran otomatis ke `workspace_id`.
 */
function handleUsersImport_(req) {
  const auth = authenticateRequest_(req);
  const wsId = String(req.body.workspace_id || '').trim();

  if (String(auth.user.role) !== 'SUPER_ADMIN') {
    if (!wsId) throw createApiError_(403, 'FORBIDDEN', 'Super Admin diperlukan untuk import global tanpa workspace_id.');
    requireWorkspaceAccess_(auth.user, wsId, ['ADVISOR', 'TREASURER']);
  }

  let inputRows = [];
  if (Array.isArray(req.body.rows)) {
    inputRows = req.body.rows;
  } else if (req.body.csv_content) {
    inputRows = parseCsv_(req.body.csv_content);
  } else {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Sertakan array `rows` atau string `csv_content`.');
  }

  if (inputRows.length === 0) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Tidak ada baris data yang valid untuk diimpor.');
  }
  if (inputRows.length > 500) {
    throw createApiError_(400, 'LIMIT_EXCEEDED', 'Maksimal 500 baris per sekali import.');
  }

  return withScriptLock_(() => {
    if (wsId && !getWorkspaceById_(wsId)) {
      throw createApiError_(404, 'WORKSPACE_NOT_FOUND', `Workspace '${wsId}' tidak ditemukan.`);
    }

    const existingUsers = getSheetRows_(SHEETS.USERS);
    const userByKey = {};
    existingUsers.forEach(u => {
      userByKey[String(u.email_nis).trim().toLowerCase()] = u;
    });

    const existingMembers = wsId
      ? getSheetRows_(SHEETS.WORKSPACE_MEMBERS).filter(m => String(m.workspace_id) === wsId)
      : [];
    const memberUserIds = {};
    existingMembers.forEach(m => {
      memberUserIds[String(m.user_id)] = true;
    });

    const now = nowIso_();
    const today = todayDateStr_();
    const newUsers = [];
    const newMembers = [];
    const credentials = [];
    const skipped = [];
    let attachedExisting = 0;

    inputRows.forEach((raw, idx) => {
      const name = String(raw.name || raw.nama || '').trim();
      const emailNis = String(raw.email_nis || raw.nis || raw.email || '').trim();
      const phone = String(raw.phone || raw.no_hp || raw.telepon || '').trim();
      const email = String(raw.email || (isValidEmail_(emailNis) ? emailNis : '')).trim();
      const nis = String(raw.nis || (!isValidEmail_(emailNis) ? emailNis : '')).trim();
      const rawMemberRole = String(raw.member_role || 'MEMBER').trim().toUpperCase();
      const memberRole = ENUMS.MEMBER_ROLES.indexOf(rawMemberRole) !== -1 ? rawMemberRole : 'MEMBER';

      if (!name || !emailNis) {
        skipped.push({ row: idx + 1, reason: 'Nama atau email_nis/nis kosong.' });
        return;
      }

      const keyLower = emailNis.toLowerCase();
      if (userByKey[keyLower]) {
        const existing = userByKey[keyLower];
        if (wsId && !memberUserIds[String(existing.id)]) {
          newMembers.push({
            id: generateId_('WSM'),
            workspace_id: wsId,
            user_id: String(existing.id),
            member_role: memberRole,
            is_active: true,
            joined_at: today,
            created_at: now
          });
          memberUserIds[String(existing.id)] = true;
          attachedExisting++;
        } else {
          skipped.push({ row: idx + 1, email_nis: emailNis, reason: 'User sudah terdaftar.' });
        }
        return;
      }

      // Hanya SUPER_ADMIN yang boleh mengimpor member dengan peran selain MEMBER
      const safeMemberRole =
        String(auth.user.role) === 'SUPER_ADMIN' || memberRole === 'MEMBER' ? memberRole : 'MEMBER';
      const providedPwd = String(raw.password || '').trim();
      if (providedPwd && providedPwd.length < 6) {
        skipped.push({ row: idx + 1, email_nis: emailNis, reason: 'Password minimal 6 karakter.' });
        return;
      }
      const plainPwd = providedPwd || generateTempPassword_();
      const newUser = {
        id: generateId_('USR'),
        name: name,
        email_nis: emailNis,
        password_hash: hashPassword_(plainPwd),
        role: 'MEMBER',
        phone: phone,
        email: email,
        nis: nis,
        is_active: true,
        created_at: now,
        updated_at: now
      };
      newUsers.push(newUser);
      userByKey[keyLower] = newUser;

      if (!providedPwd) {
        credentials.push({
          id: newUser.id,
          name: name,
          email_nis: emailNis,
          temporary_password: plainPwd
        });
      }

      if (wsId) {
        newMembers.push({
          id: generateId_('WSM'),
          workspace_id: wsId,
          user_id: newUser.id,
          member_role: safeMemberRole,
          is_active: true,
          joined_at: today,
          created_at: now
        });
        memberUserIds[newUser.id] = true;
      }
    });

    if (newUsers.length > 0) appendRowObjectsBulk_(SHEETS.USERS, newUsers);
    if (newMembers.length > 0) appendRowObjectsBulk_(SHEETS.WORKSPACE_MEMBERS, newMembers);

    writeAuditLog_(
      auth.user.id,
      'IMPORT_USERS',
      SHEETS.USERS,
      wsId || 'GLOBAL',
      {
        created_users: newUsers.length,
        attached_existing: attachedExisting,
        skipped: skipped.length
      },
      wsId
    );

    return {
      status: 201,
      message: `Import selesai: ${newUsers.length} pengguna baru dibuat, ${attachedExisting} pengguna lama ditambahkan ke workspace.`,
      data: {
        created_count: newUsers.length,
        attached_existing_count: attachedExisting,
        skipped_count: skipped.length,
        skipped: skipped,
        generated_credentials: credentials
      }
    };
  });
}

function handleWorkspacesList_(req) {
  const auth = authenticateRequest_(req);
  let list = getUserWorkspaces_(auth.user);
  const typeFilter = String(req.params.type || '').trim().toUpperCase();
  const ayFilter = String(req.params.academic_year || '').trim();
  if (typeFilter) list = list.filter(w => w.type === typeFilter);
  if (ayFilter) list = list.filter(w => w.academic_year === ayFilter);
  return { status: 200, data: list };
}

function handleWorkspacesGet_(req) {
  const auth = authenticateRequest_(req);
  const access = requireWorkspaceAccess_(auth.user, req.params.id || req.params.workspace_id);
  const ws = access.workspace;
  const membersCount = getSheetRows_(SHEETS.WORKSPACE_MEMBERS).filter(
    m => String(m.workspace_id) === String(ws.id) && parseBoolean_(m.is_active, true)
  ).length;
  const balance = calculateWorkspaceBalance_(ws.id);
  const closedPeriods = getSheetRows_(SHEETS.PERIOD_CLOSURES)
    .filter(p => String(p.workspace_id) === String(ws.id))
    .map(p => String(p.period))
    .sort()
    .reverse();

  return {
    status: 200,
    data: Object.assign({}, formatWorkspace_(ws, access.effectiveRole, getDefaultApprovalThreshold_()), {
      members_count: membersCount,
      balance: balance,
      closed_periods: closedPeriods
    })
  };
}

function handleWorkspacesCreate_(req) {
  const auth = authenticateRequest_(req);
  requireSuperAdmin_(auth.user);

  const name = requireNonEmptyString_(req.body.name, 'name');
  const type = requireEnum_(req.body.type, ENUMS.WORKSPACE_TYPES, 'type');
  const academicYear = requireNonEmptyString_(req.body.academic_year, 'academic_year');
  const threshold =
    req.body.approval_threshold !== undefined && req.body.approval_threshold !== ''
      ? requireAmount_(req.body.approval_threshold, 'approval_threshold', true)
      : getDefaultApprovalThreshold_();
  const description = String(req.body.description || '').trim();

  return withScriptLock_(() => {
    const now = nowIso_();
    const record = {
      id: generateId_('WS'),
      name: name,
      type: type,
      academic_year: academicYear,
      approval_threshold: threshold,
      description: description,
      is_active: true,
      created_at: now,
      updated_at: now
    };
    appendRowObject_(SHEETS.WORKSPACES, record);

    // Opsional langsung pasang Pembina/Wali Kelas atau Bendahara saat membuat workspace
    const memberInserts = [];
    const advisorId = String(req.body.advisor_user_id || '').trim();
    const treasurerId = String(req.body.treasurer_user_id || '').trim();
    if (advisorId && getUserById_(advisorId)) {
      memberInserts.push({
        id: generateId_('WSM'),
        workspace_id: record.id,
        user_id: advisorId,
        member_role: 'ADVISOR',
        is_active: true,
        joined_at: todayDateStr_(),
        created_at: now
      });
    }
    if (treasurerId && treasurerId !== advisorId && getUserById_(treasurerId)) {
      memberInserts.push({
        id: generateId_('WSM'),
        workspace_id: record.id,
        user_id: treasurerId,
        member_role: 'TREASURER',
        is_active: true,
        joined_at: todayDateStr_(),
        created_at: now
      });
    }
    if (memberInserts.length > 0) {
      appendRowObjectsBulk_(SHEETS.WORKSPACE_MEMBERS, memberInserts);
    }

    writeAuditLog_(auth.user.id, 'CREATE_WORKSPACE', SHEETS.WORKSPACES, record.id, record, record.id);
    return {
      status: 201,
      message: 'Workspace berhasil dibuat.',
      data: formatWorkspace_(record, 'SUPER_ADMIN', getDefaultApprovalThreshold_())
    };
  });
}

function handleWorkspacesUpdate_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.body.id || req.body.workspace_id, 'id');
  const access = requireWorkspaceAccess_(auth.user, wsId, ['SUPER_ADMIN', 'ADVISOR']);
  const isSuperAdmin = access.effectiveRole === 'SUPER_ADMIN';

  return withScriptLock_(() => {
    const updates = { updated_at: nowIso_() };
    if (req.body.approval_threshold !== undefined) {
      updates.approval_threshold = requireAmount_(req.body.approval_threshold, 'approval_threshold', true);
    }
    if (req.body.description !== undefined) {
      updates.description = String(req.body.description || '').trim();
    }
    if (isSuperAdmin) {
      if (req.body.name !== undefined) updates.name = requireNonEmptyString_(req.body.name, 'name');
      if (req.body.type !== undefined) updates.type = requireEnum_(req.body.type, ENUMS.WORKSPACE_TYPES, 'type');
      if (req.body.academic_year !== undefined) updates.academic_year = requireNonEmptyString_(req.body.academic_year, 'academic_year');
      if (req.body.is_active !== undefined) updates.is_active = parseBoolean_(req.body.is_active, true);
    }

    const updated = updateRowById_(SHEETS.WORKSPACES, wsId, updates);
    writeAuditLog_(auth.user.id, 'UPDATE_WORKSPACE', SHEETS.WORKSPACES, wsId, updates, wsId);
    return {
      status: 200,
      message: 'Workspace berhasil diperbarui.',
      data: formatWorkspace_(updated, access.effectiveRole, getDefaultApprovalThreshold_())
    };
  });
}

function handleWorkspacesDelete_(req) {
  const auth = authenticateRequest_(req);
  requireSuperAdmin_(auth.user);
  const wsId = requireNonEmptyString_(req.body.id || req.body.workspace_id, 'id');

  return withScriptLock_(() => {
    const ws = getWorkspaceById_(wsId);
    if (!ws) throw createApiError_(404, 'WORKSPACE_NOT_FOUND', `Workspace '${wsId}' tidak ditemukan.`);
    updateRowById_(SHEETS.WORKSPACES, wsId, { is_active: false, updated_at: nowIso_() });
    writeAuditLog_(auth.user.id, 'DEACTIVATE_WORKSPACE', SHEETS.WORKSPACES, wsId, { name: ws.name }, wsId);
    return { status: 200, message: 'Workspace berhasil dinonaktifkan.', data: null };
  });
}

/**
 * Mengosongkan seluruh data transaksi, tagihan, dan arsip tutup buku pada workspace aktif
 * tanpa menghapus akun pengguna maupun keanggotaan workspace.
 * Khusus Super Admin.
 */
function handleResetWorkspace_(req) {
  const auth = authenticateRequest_(req);
  requireSuperAdmin_(auth.user);
  const wsId = requireNonEmptyString_(req.body.workspace_id || req.body.id, 'workspace_id');

  return withScriptLock_(() => {
    const ws = getWorkspaceById_(wsId);
    if (!ws) throw createApiError_(404, 'WORKSPACE_NOT_FOUND', `Workspace '${wsId}' tidak ditemukan.`);

    const deletedTransactions = deleteRowsByWorkspace_(SHEETS.TRANSACTIONS, wsId, ['receipt_file_id']);
    const deletedInvoices = deleteRowsByWorkspace_(SHEETS.INVOICES, wsId, ['proof_file_id', 'receipt_file_id']);
    const deletedClosures = deleteRowsByWorkspace_(SHEETS.PERIOD_CLOSURES, wsId, ['report_file_id']);

    writeAuditLog_(
      auth.user.id,
      'RESET_WORKSPACE_DATA',
      SHEETS.WORKSPACES,
      wsId,
      {
        workspace_name: ws.name,
        deleted_transactions: deletedTransactions,
        deleted_invoices: deletedInvoices,
        deleted_period_closures: deletedClosures
      },
      wsId
    );

    return {
      status: 200,
      message: `Data workspace '${ws.name}' berhasil direset (${deletedTransactions} transaksi, ${deletedInvoices} tagihan, ${deletedClosures} tutup buku dihapus). Akun user tetap aman.`,
      data: {
        workspace_id: wsId,
        deleted_transactions: deletedTransactions,
        deleted_invoices: deletedInvoices,
        deleted_period_closures: deletedClosures
      }
    };
  });
}

function handleWorkspaceMembersList_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.params.workspace_id, 'workspace_id');
  requireWorkspaceAccess_(auth.user, wsId);

  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const roleFilter = String(req.params.member_role || '').trim().toUpperCase();
  const includeInactive = parseBoolean_(req.params.include_inactive, false);

  let members = getSheetRows_(SHEETS.WORKSPACE_MEMBERS).filter(m => String(m.workspace_id) === wsId);
  if (!includeInactive) members = members.filter(m => parseBoolean_(m.is_active, true));
  if (roleFilter) members = members.filter(m => String(m.member_role) === roleFilter);

  const result = members.map(m => {
    const u = usersMap[String(m.user_id)];
    return {
      id: String(m.id),
      workspace_id: String(m.workspace_id),
      user_id: String(m.user_id),
      member_role: String(m.member_role),
      is_active: parseBoolean_(m.is_active, true),
      joined_at: String(m.joined_at || ''),
      user: u ? sanitizeUser_(u) : null
    };
  });

  result.sort((a, b) => String((a.user && a.user.name) || '').localeCompare(String((b.user && b.user.name) || '')));
  return { status: 200, data: result };
}

function handleWorkspaceMembersAdd_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.body.workspace_id, 'workspace_id');
  const access = requireWorkspaceAccess_(auth.user, wsId, ['SUPER_ADMIN', 'ADVISOR', 'TREASURER']);

  const entries = Array.isArray(req.body.members)
    ? req.body.members
    : [{ user_id: req.body.user_id, member_role: req.body.member_role }];

  if (entries.length === 0) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Minimal satu anggota harus disertakan.');
  }

  return withScriptLock_(() => {
    const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
    const existing = getSheetRows_(SHEETS.WORKSPACE_MEMBERS).filter(m => String(m.workspace_id) === wsId);
    const existingByUser = buildLookupMap_(existing, 'user_id');

    const now = nowIso_();
    const today = todayDateStr_();
    const toInsert = [];
    const toReactivate = {};
    const addedSummary = [];

    entries.forEach(item => {
      const uid = requireNonEmptyString_(item.user_id, 'user_id');
      if (!usersMap[uid]) {
        throw createApiError_(404, 'USER_NOT_FOUND', `Pengguna '${uid}' tidak ditemukan.`);
      }
      const mRole = item.member_role ? requireEnum_(item.member_role, ENUMS.MEMBER_ROLES, 'member_role') : 'MEMBER';
      if (access.effectiveRole !== 'SUPER_ADMIN' && mRole !== 'MEMBER') {
        throw createApiError_(
          403,
          'FORBIDDEN',
          'Hanya Super Admin yang dapat menetapkan peran ADVISOR atau TREASURER pada workspace.'
        );
      }

      if (existingByUser[uid]) {
        const ex = existingByUser[uid];
        if (!parseBoolean_(ex.is_active, true)) {
          toReactivate[String(ex.id)] = { is_active: true, member_role: mRole };
          addedSummary.push({ user_id: uid, member_role: mRole, reactivated: true });
        }
        return;
      }

      const rec = {
        id: generateId_('WSM'),
        workspace_id: wsId,
        user_id: uid,
        member_role: mRole,
        is_active: true,
        joined_at: today,
        created_at: now
      };
      toInsert.push(rec);
      existingByUser[uid] = rec;
      addedSummary.push({ id: rec.id, user_id: uid, member_role: mRole });
    });

    if (toInsert.length > 0) appendRowObjectsBulk_(SHEETS.WORKSPACE_MEMBERS, toInsert);
    if (Object.keys(toReactivate).length > 0) updateRowsBulk_(SHEETS.WORKSPACE_MEMBERS, toReactivate);

    writeAuditLog_(auth.user.id, 'ADD_WORKSPACE_MEMBERS', SHEETS.WORKSPACE_MEMBERS, wsId, { count: addedSummary.length, members: addedSummary }, wsId);
    return { status: 201, message: `${addedSummary.length} anggota berhasil ditambahkan.`, data: addedSummary };
  });
}

/**
 * Membuat akun pengguna baru sekaligus memasukkannya ke workspace aktif
 * dengan peran pilihan (TREASURER, ADVISOR, atau MEMBER) dalam satu transaksi LockService.
 * Khusus Super Admin.
 */
function handleWorkspaceMembersCreateUser_(req) {
  const auth = authenticateRequest_(req);
  requireSuperAdmin_(auth.user);

  const wsId = requireNonEmptyString_(req.body.workspace_id, 'workspace_id');
  const name = requireNonEmptyString_(req.body.name, 'name');
  const emailNis = requireNonEmptyString_(req.body.email_nis || req.body.email || req.body.nis, 'email_nis');
  const password = requireNonEmptyString_(req.body.password, 'password');
  const memberRole = req.body.member_role
    ? requireEnum_(req.body.member_role, ENUMS.MEMBER_ROLES, 'member_role')
    : 'MEMBER';
  const phone = String(req.body.phone || '').trim();
  const email = String(req.body.email || (isValidEmail_(emailNis) ? emailNis : '')).trim();
  const nis = String(req.body.nis || (!isValidEmail_(emailNis) ? emailNis : '')).trim();

  if (email && !isValidEmail_(email)) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Format email tidak valid.');
  }

  const passwordHash = hashPassword_(password);

  return withScriptLock_(() => {
    const ws = getWorkspaceById_(wsId);
    if (!ws || !parseBoolean_(ws.is_active, true)) {
      throw createApiError_(404, 'WORKSPACE_NOT_FOUND', `Workspace '${wsId}' tidak ditemukan atau tidak aktif.`);
    }

    const users = getSheetRows_(SHEETS.USERS);
    const keyLower = emailNis.toLowerCase();
    if (users.some(u => String(u.email_nis).toLowerCase() === keyLower)) {
      throw createApiError_(409, 'DUPLICATE_USER', `Akun dengan email/NIS '${emailNis}' sudah terdaftar.`);
    }

    const now = nowIso_();
    const today = todayDateStr_();
    const userRecord = {
      id: generateId_('USR'),
      name: name,
      email_nis: emailNis,
      password_hash: passwordHash,
      role: memberRole,
      phone: phone,
      email: email,
      nis: nis,
      is_active: true,
      created_at: now,
      updated_at: now
    };
    appendRowObject_(SHEETS.USERS, userRecord);

    const memberRecord = {
      id: generateId_('WSM'),
      workspace_id: wsId,
      user_id: userRecord.id,
      member_role: memberRole,
      is_active: true,
      joined_at: today,
      created_at: now
    };
    appendRowObject_(SHEETS.WORKSPACE_MEMBERS, memberRecord);

    writeAuditLog_(
      auth.user.id,
      'CREATE_USER_AND_ASSIGN_WORKSPACE',
      SHEETS.WORKSPACE_MEMBERS,
      memberRecord.id,
      { user_id: userRecord.id, name: name, email_nis: emailNis, member_role: memberRole, workspace_id: wsId },
      wsId
    );

    return {
      status: 201,
      message: `Pengguna '${name}' berhasil dibuat dan ditambahkan sebagai ${memberRole} di ${ws.name}.`,
      data: {
        user: sanitizeUser_(userRecord),
        member: memberRecord
      }
    };
  });
}

function handleWorkspaceMembersUpdate_(req) {
  const auth = authenticateRequest_(req);
  const memberId = requireNonEmptyString_(req.body.id, 'id');

  return withScriptLock_(() => {
    const member = getSheetRows_(SHEETS.WORKSPACE_MEMBERS).find(m => String(m.id) === memberId);
    if (!member) throw createApiError_(404, 'NOT_FOUND', `Data anggota '${memberId}' tidak ditemukan.`);

    const access = requireWorkspaceAccess_(auth.user, member.workspace_id, ['SUPER_ADMIN', 'ADVISOR']);
    const updates = {};
    if (req.body.member_role !== undefined) {
      if (access.effectiveRole !== 'SUPER_ADMIN') {
        throw createApiError_(403, 'FORBIDDEN', 'Hanya Super Admin yang dapat mengubah peran anggota.');
      }
      updates.member_role = requireEnum_(req.body.member_role, ENUMS.MEMBER_ROLES, 'member_role');
    }
    if (req.body.is_active !== undefined) {
      updates.is_active = parseBoolean_(req.body.is_active, true);
    }

    const updated = updateRowById_(SHEETS.WORKSPACE_MEMBERS, memberId, updates);
    writeAuditLog_(auth.user.id, 'UPDATE_WORKSPACE_MEMBER', SHEETS.WORKSPACE_MEMBERS, memberId, updates, member.workspace_id);
    return { status: 200, message: 'Data anggota workspace diperbarui.', data: updated };
  });
}

function handleWorkspaceMembersRemove_(req) {
  const auth = authenticateRequest_(req);
  const memberId = requireNonEmptyString_(req.body.id, 'id');

  return withScriptLock_(() => {
    const member = getSheetRows_(SHEETS.WORKSPACE_MEMBERS).find(m => String(m.id) === memberId);
    if (!member) throw createApiError_(404, 'NOT_FOUND', `Data anggota '${memberId}' tidak ditemukan.`);

    requireWorkspaceAccess_(auth.user, member.workspace_id, ['SUPER_ADMIN', 'ADVISOR']);
    updateRowById_(SHEETS.WORKSPACE_MEMBERS, memberId, { is_active: false });
    writeAuditLog_(auth.user.id, 'REMOVE_WORKSPACE_MEMBER', SHEETS.WORKSPACE_MEMBERS, memberId, { user_id: member.user_id }, member.workspace_id);
    return { status: 200, message: 'Anggota berhasil dinonaktifkan dari workspace.', data: null };
  });
}

// ============================================================================
// 11. HANDLER MODUL: POS ANGGARAN / EVENT OSIS (BUDGETS)
// ============================================================================

function computeBudgetStats_(budget, txs) {
  let spent = 0;
  let pending = 0;
  let income = 0;
  const bId = String(budget.id);

  for (let i = 0; i < txs.length; i++) {
    const t = txs[i];
    if (String(t.budget_id) !== bId || parseBoolean_(t.is_deleted, false)) continue;
    const amt = parseNumber_(t.amount, 0);
    if (String(t.status) === 'APPROVED') {
      if (String(t.type) === 'OUT') spent += amt;
      else if (String(t.type) === 'IN') income += amt;
    } else if (String(t.status) === 'PENDING_APPROVAL' && String(t.type) === 'OUT') {
      pending += amt;
    }
  }

  const allocated = Math.round(parseNumber_(budget.allocated_amount, 0));
  const remaining = allocated - spent;
  const pct = allocated > 0 ? Math.round((spent / allocated) * 10000) / 100 : 0;

  return {
    id: bId,
    workspace_id: String(budget.workspace_id),
    title: String(budget.title),
    allocated_amount: allocated,
    status: String(budget.status || 'ACTIVE'),
    description: String(budget.description || ''),
    start_date: String(budget.start_date || ''),
    end_date: String(budget.end_date || ''),
    income_amount: income,
    spent_amount: spent,
    pending_amount: pending,
    remaining_amount: remaining,
    utilization_pct: pct,
    is_over_budget: spent > allocated,
    created_by: String(budget.created_by || ''),
    created_at: String(budget.created_at || ''),
    updated_at: String(budget.updated_at || '')
  };
}

function handleBudgetsList_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.params.workspace_id, 'workspace_id');
  requireWorkspaceAccess_(auth.user, wsId);

  const statusFilter = String(req.params.status || '').trim().toUpperCase();
  let budgets = getSheetRows_(SHEETS.BUDGETS).filter(b => String(b.workspace_id) === wsId);
  if (statusFilter) budgets = budgets.filter(b => String(b.status) === statusFilter);

  const txs = getSheetRows_(SHEETS.TRANSACTIONS).filter(t => String(t.workspace_id) === wsId);
  const enriched = budgets.map(b => computeBudgetStats_(b, txs));
  enriched.sort((a, b) => b.created_at.localeCompare(a.created_at));
  return { status: 200, data: enriched };
}

function handleBudgetsGet_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.params.id, 'id');
  const budget = getBudgetById_(id);
  if (!budget) throw createApiError_(404, 'BUDGET_NOT_FOUND', `Pos anggaran '${id}' tidak ditemukan.`);

  const access = requireWorkspaceAccess_(auth.user, budget.workspace_id);
  const txs = getSheetRows_(SHEETS.TRANSACTIONS).filter(
    t => String(t.budget_id) === id && !parseBoolean_(t.is_deleted, false)
  );
  const visibleTxs =
    access.effectiveRole === 'MEMBER' ? txs.filter(t => String(t.status) === 'APPROVED') : txs;

  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const budgetsMap = {};
  budgetsMap[id] = budget;

  return {
    status: 200,
    data: Object.assign({}, computeBudgetStats_(budget, txs), {
      transactions: visibleTxs.map(t => formatTransaction_(t, usersMap, budgetsMap))
    })
  };
}

function handleBudgetsCreate_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.body.workspace_id, 'workspace_id');
  requireWorkspaceAccess_(auth.user, wsId, ['SUPER_ADMIN', 'TREASURER', 'ADVISOR']);

  const title = requireNonEmptyString_(req.body.title, 'title');
  const allocated = requireAmount_(req.body.allocated_amount, 'allocated_amount', true);
  const status = req.body.status ? requireEnum_(req.body.status, ENUMS.BUDGET_STATUSES, 'status') : 'ACTIVE';
  const startDate = req.body.start_date ? requireDateStr_(req.body.start_date, 'start_date') : '';
  const endDate = req.body.end_date ? requireDateStr_(req.body.end_date, 'end_date') : '';
  const description = String(req.body.description || '').trim();

  return withScriptLock_(() => {
    const now = nowIso_();
    const record = {
      id: generateId_('BDG'),
      workspace_id: wsId,
      title: title,
      allocated_amount: allocated,
      status: status,
      description: description,
      start_date: startDate,
      end_date: endDate,
      created_by: auth.user.id,
      created_at: now,
      updated_at: now
    };
    appendRowObject_(SHEETS.BUDGETS, record);
    writeAuditLog_(auth.user.id, 'CREATE_BUDGET', SHEETS.BUDGETS, record.id, record, wsId);
    return { status: 201, message: 'Pos anggaran / kegiatan berhasil dibuat.', data: computeBudgetStats_(record, []) };
  });
}

function handleBudgetsUpdate_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.body.id, 'id');

  return withScriptLock_(() => {
    const budget = getBudgetById_(id);
    if (!budget) throw createApiError_(404, 'BUDGET_NOT_FOUND', `Pos anggaran '${id}' tidak ditemukan.`);
    requireWorkspaceAccess_(auth.user, budget.workspace_id, ['SUPER_ADMIN', 'TREASURER', 'ADVISOR']);

    const updates = { updated_at: nowIso_() };
    if (req.body.title !== undefined) updates.title = requireNonEmptyString_(req.body.title, 'title');
    if (req.body.allocated_amount !== undefined) updates.allocated_amount = requireAmount_(req.body.allocated_amount, 'allocated_amount', true);
    if (req.body.status !== undefined) updates.status = requireEnum_(req.body.status, ENUMS.BUDGET_STATUSES, 'status');
    if (req.body.description !== undefined) updates.description = String(req.body.description || '').trim();
    if (req.body.start_date !== undefined) updates.start_date = req.body.start_date ? requireDateStr_(req.body.start_date, 'start_date') : '';
    if (req.body.end_date !== undefined) updates.end_date = req.body.end_date ? requireDateStr_(req.body.end_date, 'end_date') : '';

    const updated = updateRowById_(SHEETS.BUDGETS, id, updates);
    const txs = getSheetRows_(SHEETS.TRANSACTIONS).filter(t => String(t.workspace_id) === String(budget.workspace_id));
    writeAuditLog_(auth.user.id, 'UPDATE_BUDGET', SHEETS.BUDGETS, id, updates, budget.workspace_id);
    return { status: 200, message: 'Pos anggaran berhasil diperbarui.', data: computeBudgetStats_(updated, txs) };
  });
}

function handleBudgetsDelete_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.body.id, 'id');

  return withScriptLock_(() => {
    const budget = getBudgetById_(id);
    if (!budget) throw createApiError_(404, 'BUDGET_NOT_FOUND', `Pos anggaran '${id}' tidak ditemukan.`);
    requireWorkspaceAccess_(auth.user, budget.workspace_id, ['SUPER_ADMIN', 'ADVISOR']);

    const used = getSheetRows_(SHEETS.TRANSACTIONS).some(
      t => String(t.budget_id) === id && !parseBoolean_(t.is_deleted, false)
    );
    if (used) {
      throw createApiError_(
        409,
        'IN_USE',
        'Pos anggaran tidak dapat dihapus karena masih memiliki transaksi terkait. Ubah status menjadi CLOSED.'
      );
    }

    deleteRowById_(SHEETS.BUDGETS, id);
    writeAuditLog_(auth.user.id, 'DELETE_BUDGET', SHEETS.BUDGETS, id, budget, budget.workspace_id);
    return { status: 200, message: 'Pos anggaran berhasil dihapus.', data: null };
  });
}

// ============================================================================
// 12. HANDLER MODUL: TAGIHAN & IURAN (INVOICES)
// ============================================================================

function handleInvoicesList_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.params.workspace_id, 'workspace_id');
  const access = requireWorkspaceAccess_(auth.user, wsId);

  let invoices = getSheetRows_(SHEETS.INVOICES).filter(inv => String(inv.workspace_id) === wsId);

  // Siswa/Anggota hanya boleh melihat tagihan miliknya sendiri
  if (access.effectiveRole === 'MEMBER') {
    invoices = invoices.filter(inv => String(inv.user_id) === String(auth.user.id));
  } else if (req.params.user_id) {
    invoices = invoices.filter(inv => String(inv.user_id) === String(req.params.user_id));
  }

  if (req.params.status) {
    const st = String(req.params.status).trim().toUpperCase();
    invoices = invoices.filter(inv => String(inv.status) === st);
  }
  if (req.params.period) {
    const p = String(req.params.period).trim();
    invoices = invoices.filter(inv => derivePeriod_(inv.due_date || inv.created_at, inv.period) === p);
  }
  if (req.params.invoice_batch_id) {
    invoices = invoices.filter(inv => String(inv.invoice_batch_id) === String(req.params.invoice_batch_id));
  }
  if (req.params.budget_id) {
    invoices = invoices.filter(inv => String(inv.budget_id) === String(req.params.budget_id));
  }

  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const budgetsMap = buildLookupMap_(getSheetRows_(SHEETS.BUDGETS), 'id');

  if (req.params.search) {
    const q = String(req.params.search).trim().toLowerCase();
    invoices = invoices.filter(inv => {
      const stu = usersMap[inv.user_id];
      return (
        String(inv.title).toLowerCase().indexOf(q) !== -1 ||
        String(inv.receipt_no || '').toLowerCase().indexOf(q) !== -1 ||
        (stu && String(stu.name).toLowerCase().indexOf(q) !== -1) ||
        (stu && String(stu.nis || stu.email_nis || '').toLowerCase().indexOf(q) !== -1)
      );
    });
  }

  invoices.sort((a, b) => String(b.due_date || b.created_at).localeCompare(String(a.due_date || a.created_at)));
  const formatted = invoices.map(inv => formatInvoice_(inv, usersMap, budgetsMap));
  const paged = paginateArray_(formatted, req.params);
  return { status: 200, data: paged.items, meta: paged.meta };
}

function handleInvoicesGet_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.params.id, 'id');
  const inv = getInvoiceById_(id);
  if (!inv) throw createApiError_(404, 'INVOICE_NOT_FOUND', `Tagihan '${id}' tidak ditemukan.`);

  const access = requireWorkspaceAccess_(auth.user, inv.workspace_id);
  if (access.effectiveRole === 'MEMBER' && String(inv.user_id) !== String(auth.user.id)) {
    throw createApiError_(403, 'FORBIDDEN', 'Anda hanya dapat melihat tagihan milik Anda sendiri.');
  }

  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const budgetsMap = buildLookupMap_(getSheetRows_(SHEETS.BUDGETS), 'id');
  return { status: 200, data: formatInvoice_(inv, usersMap, budgetsMap) };
}

/**
 * Ringkasan status iuran pribadi + saldo kas workspace untuk Beranda Aplikasi Mobile.
 */
function handleInvoicesMySummary_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.params.workspace_id, 'workspace_id');
  requireWorkspaceAccess_(auth.user, wsId);

  const myInvoices = getSheetRows_(SHEETS.INVOICES).filter(
    inv => String(inv.workspace_id) === wsId && String(inv.user_id) === String(auth.user.id)
  );
  const balance = calculateWorkspaceBalance_(wsId);
  const budgetsMap = buildLookupMap_(getSheetRows_(SHEETS.BUDGETS), 'id');
  const usersMap = {};
  usersMap[String(auth.user.id)] = auth.user;

  const summary = {
    PAID: { count: 0, total: 0 },
    UNPAID: { count: 0, total: 0 },
    PENDING: { count: 0, total: 0 },
    REJECTED: { count: 0, total: 0 }
  };

  myInvoices.forEach(inv => {
    const st = String(inv.status);
    if (summary[st]) {
      summary[st].count++;
      summary[st].total += Math.round(parseNumber_(inv.amount, 0));
    }
  });

  const activeInvoices = myInvoices
    .filter(inv => String(inv.status) !== 'PAID')
    .sort((a, b) => String(a.due_date).localeCompare(String(b.due_date)))
    .map(inv => formatInvoice_(inv, usersMap, budgetsMap));

  return {
    status: 200,
    data: {
      workspace_balance: balance.current_balance,
      personal_status: summary,
      active_invoices: activeInvoices
    }
  };
}

/**
 * Generate tagihan otomatis (rutin mingguan/bulanan atau insidental) ke seluruh anggota aktif.
 * Mendukung `overrides`: [{ user_id, amount, discount_note }] untuk keringanan/beasiswa.
 */
function handleInvoicesCreateBulk_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.body.workspace_id, 'workspace_id');
  requireWorkspaceAccess_(auth.user, wsId, ['SUPER_ADMIN', 'TREASURER', 'ADVISOR']);

  const title = requireNonEmptyString_(req.body.title, 'title');
  const defaultAmount = requireAmount_(req.body.amount, 'amount', false);
  const dueDate = requireDateStr_(req.body.due_date, 'due_date');
  const billingType = req.body.billing_type
    ? requireEnum_(req.body.billing_type, ENUMS.BILLING_TYPES, 'billing_type')
    : 'INCIDENTAL';
  const period = derivePeriod_(dueDate, req.body.period);
  const budgetId = String(req.body.budget_id || '').trim();
  const includeRoles = Array.isArray(req.body.target_roles) && req.body.target_roles.length > 0
    ? req.body.target_roles.map(r => String(r).toUpperCase())
    : ['MEMBER'];
  const sendNotification = req.body.send_notification !== undefined ? parseBoolean_(req.body.send_notification, true) : true;

  // Peta keringanan / nominal berbeda per siswa
  const overrideMap = {};
  if (Array.isArray(req.body.overrides)) {
    req.body.overrides.forEach(ov => {
      if (ov && ov.user_id) {
        overrideMap[String(ov.user_id)] = {
          amount: requireAmount_(ov.amount, `overrides[${ov.user_id}].amount`, true),
          discount_note: String(ov.discount_note || '').trim()
        };
      }
    });
  }

  return withScriptLock_(() => {
    if (budgetId) {
      const budget = getBudgetById_(budgetId);
      if (!budget || String(budget.workspace_id) !== wsId) {
        throw createApiError_(404, 'BUDGET_NOT_FOUND', `Pos anggaran '${budgetId}' tidak ditemukan pada workspace ini.`);
      }
    }

    const members = getSheetRows_(SHEETS.WORKSPACE_MEMBERS).filter(
      m =>
        String(m.workspace_id) === wsId &&
        parseBoolean_(m.is_active, true) &&
        includeRoles.indexOf(String(m.member_role)) !== -1
    );

    if (members.length === 0) {
      throw createApiError_(400, 'NO_MEMBERS', 'Tidak ada anggota aktif dengan peran target pada workspace ini.');
    }

    // Jika target user spesifik diberikan, saring hanya yang masuk anggota aktif
    let targetMembers = members;
    if (Array.isArray(req.body.user_ids) && req.body.user_ids.length > 0) {
      const selected = {};
      req.body.user_ids.forEach(id => {
        selected[String(id)] = true;
      });
      targetMembers = members.filter(m => Boolean(selected[String(m.user_id)]));
      if (targetMembers.length === 0) {
        throw createApiError_(400, 'NO_MEMBERS', 'Tidak ada target siswa yang valid dalam workspace ini.');
      }
    }

    const now = nowIso_();
    const batchId = generateId_('BATCH');
    const newInvoices = [];
    const notifList = [];
    let totalBilled = 0;

    targetMembers.forEach(m => {
      const uid = String(m.user_id);
      const ov = overrideMap[uid];
      const finalAmount = ov ? ov.amount : defaultAmount;
      const discountNote = ov ? ov.discount_note : '';
      if (finalAmount <= 0) {
        // Keringanan penuh / beasiswa 100%: dilewati agar tidak membuat tagihan Rp 0
        return;
      }

      const inv = {
        id: generateId_('INV'),
        workspace_id: wsId,
        user_id: uid,
        title: title,
        amount: finalAmount,
        due_date: dueDate,
        status: 'UNPAID',
        invoice_batch_id: batchId,
        budget_id: budgetId,
        billing_type: billingType,
        period: period,
        payment_method: '',
        proof_url: '',
        proof_file_id: '',
        rejection_reason: '',
        receipt_no: '',
        receipt_pdf_url: '',
        receipt_file_id: '',
        discount_note: discountNote,
        paid_at: '',
        verified_by: '',
        verified_at: '',
        transaction_id: '',
        created_by: auth.user.id,
        created_at: now,
        updated_at: now
      };
      newInvoices.push(inv);
      totalBilled += finalAmount;

      if (sendNotification) {
        notifList.push({
          user_id: uid,
          workspace_id: wsId,
          type: 'INVOICE_NEW',
          title: 'Tagihan Baru: ' + title,
          message: `Tagihan sebesar ${formatRupiah_(finalAmount)} jatuh tempo pada ${dueDate}.`,
          ref_table: SHEETS.INVOICES,
          ref_id: inv.id
        });
      }
    });

    if (newInvoices.length > 0) appendRowObjectsBulk_(SHEETS.INVOICES, newInvoices);
    if (notifList.length > 0) createNotificationsBulk_(notifList);

    writeAuditLog_(
      auth.user.id,
      'CREATE_INVOICES_BULK',
      SHEETS.INVOICES,
      batchId,
      { title: title, billing_type: billingType, default_amount: defaultAmount, count: newInvoices.length, total_billed: totalBilled },
      wsId
    );

    return {
      status: 201,
      message: `${newInvoices.length} tagihan berhasil dibuat otomatis.`,
      data: {
        invoice_batch_id: batchId,
        title: title,
        created_count: newInvoices.length,
        total_amount: totalBilled,
        due_date: dueDate
      }
    };
  });
}

function handleInvoicesUpdate_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.body.id, 'id');

  return withScriptLock_(() => {
    const inv = getInvoiceById_(id);
    if (!inv) throw createApiError_(404, 'INVOICE_NOT_FOUND', `Tagihan '${id}' tidak ditemukan.`);
    requireWorkspaceAccess_(auth.user, inv.workspace_id, ['SUPER_ADMIN', 'TREASURER', 'ADVISOR']);

    if (String(inv.status) === 'PAID') {
      throw createApiError_(409, 'ALREADY_PAID', 'Tagihan yang sudah lunas (PAID) tidak dapat diubah.');
    }

    const updates = { updated_at: nowIso_() };
    if (req.body.title !== undefined) updates.title = requireNonEmptyString_(req.body.title, 'title');
    if (req.body.amount !== undefined) updates.amount = requireAmount_(req.body.amount, 'amount', false);
    if (req.body.due_date !== undefined) {
      updates.due_date = requireDateStr_(req.body.due_date, 'due_date');
      updates.period = derivePeriod_(updates.due_date, req.body.period);
    }
    if (req.body.discount_note !== undefined) updates.discount_note = String(req.body.discount_note || '').trim();

    const updated = updateRowById_(SHEETS.INVOICES, id, updates);
    writeAuditLog_(auth.user.id, 'UPDATE_INVOICE', SHEETS.INVOICES, id, updates, inv.workspace_id);
    return { status: 200, message: 'Tagihan berhasil diperbarui.', data: updated };
  });
}

function handleInvoicesDelete_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.body.id, 'id');

  return withScriptLock_(() => {
    const inv = getInvoiceById_(id);
    if (!inv) throw createApiError_(404, 'INVOICE_NOT_FOUND', `Tagihan '${id}' tidak ditemukan.`);
    requireWorkspaceAccess_(auth.user, inv.workspace_id, ['SUPER_ADMIN', 'TREASURER', 'ADVISOR']);

    if (String(inv.status) === 'PAID') {
      throw createApiError_(409, 'ALREADY_PAID', 'Tagihan yang sudah lunas tidak dapat dihapus demi integritas buku kas.');
    }

    if (inv.proof_file_id) trashFileSafe_(inv.proof_file_id);
    deleteRowById_(SHEETS.INVOICES, id);
    writeAuditLog_(auth.user.id, 'DELETE_INVOICE', SHEETS.INVOICES, id, { title: inv.title, amount: inv.amount }, inv.workspace_id);
    return { status: 200, message: 'Tagihan berhasil dihapus.', data: null };
  });
}

/**
 * Siswa mengunggah bukti bayar non-tunai (Transfer / QRIS).
 * Status berubah dari UNPAID / REJECTED menjadi PENDING (Menunggu Verifikasi).
 */
function handleInvoicesUploadProof_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.body.invoice_id || req.body.id, 'invoice_id');
  const invSnapshot = getInvoiceById_(id);
  if (!invSnapshot) throw createApiError_(404, 'INVOICE_NOT_FOUND', `Tagihan '${id}' tidak ditemukan.`);

  const access = requireWorkspaceAccess_(auth.user, invSnapshot.workspace_id);
  const isOwner = String(invSnapshot.user_id) === String(auth.user.id);
  const canOnBehalf = ['SUPER_ADMIN', 'TREASURER'].indexOf(access.effectiveRole) !== -1;

  if (!isOwner && !canOnBehalf) {
    throw createApiError_(403, 'FORBIDDEN', 'Anda tidak memiliki izin mengunggah bukti bayar untuk tagihan ini.');
  }
  if (String(invSnapshot.status) === 'PAID') {
    throw createApiError_(409, 'ALREADY_PAID', 'Tagihan ini sudah berstatus lunas.');
  }

  const paymentMethod = req.body.payment_method
    ? requireEnum_(req.body.payment_method, ['TRANSFER', 'QRIS'], 'payment_method')
    : 'TRANSFER';

  let proofUrl = String(req.body.proof_url || '').trim();
  let proofFileId = String(req.body.proof_file_id || '').trim();
  let uploadedHere = false;

  if (req.body.proof_base64) {
    const uploaded = uploadBase64File_({
      base64Data: req.body.proof_base64,
      mimeType: req.body.mime_type || 'image/jpeg',
      fileName: req.body.file_name || `bukti_${id}`,
      categoryFolder: 'bukti_bayar',
      workspaceId: invSnapshot.workspace_id,
      period: derivePeriod_(invSnapshot.due_date, invSnapshot.period)
    });
    proofUrl = uploaded.url;
    proofFileId = uploaded.file_id;
    uploadedHere = true;
  } else if (!proofUrl || !isValidHttpUrl_(proofUrl)) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Unggah file bukti transfer/QRIS (`proof_base64`) atau `proof_url` yang valid.');
  }

  try {
    return withScriptLock_(() => {
      const inv = getInvoiceById_(id);
      if (!inv) throw createApiError_(404, 'INVOICE_NOT_FOUND', `Tagihan '${id}' tidak ditemukan.`);
      if (String(inv.status) === 'PAID') {
        throw createApiError_(409, 'ALREADY_PAID', 'Tagihan ini sudah lunas.');
      }

      const oldFileId = inv.proof_file_id;
      const updates = {
        status: 'PENDING',
        payment_method: paymentMethod,
        proof_url: proofUrl,
        proof_file_id: proofFileId || extractDriveFileId_(proofUrl),
        rejection_reason: '',
        updated_at: nowIso_()
      };
      const updated = updateRowById_(SHEETS.INVOICES, id, updates);

      // Hapus file bukti lama jika diganti
      if (uploadedHere && oldFileId && oldFileId !== proofFileId) {
        trashFileSafe_(oldFileId);
      }

      notifyWorkspaceRoles_(inv.workspace_id, ['TREASURER'], {
        type: 'PAYMENT_PENDING',
        title: 'Bukti Pembayaran Baru Menunggu Verifikasi',
        message: `${auth.user.name} mengunggah bukti bayar (${paymentMethod}) untuk "${inv.title}" sebesar ${formatRupiah_(inv.amount)}.`,
        ref_table: SHEETS.INVOICES,
        ref_id: id
      });

      writeAuditLog_(
        auth.user.id,
        'UPLOAD_PAYMENT_PROOF',
        SHEETS.INVOICES,
        id,
        { payment_method: paymentMethod, proof_url: proofUrl, status: 'PENDING' },
        inv.workspace_id
      );

      return {
        status: 200,
        message: 'Bukti pembayaran berhasil diunggah dan menunggu verifikasi Bendahara.',
        data: updated
      };
    });
  } catch (err) {
    if (uploadedHere && proofFileId) {
      trashFileSafe_(proofFileId);
    }
    throw err;
  }
}

/**
 * Bendahara memverifikasi bukti pembayaran non-tunai.
 * - APPROVE: status -> PAID, buat transaksi IN APPROVED (saldo bertambah), buat kuitansi PDF, kirim notifikasi.
 * - REJECT : status -> REJECTED beserta catatan alasan, kirim notifikasi ke siswa.
 */
function handleInvoicesVerify_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.body.invoice_id || req.body.id, 'invoice_id');
  const decision = requireEnum_(req.body.decision, ['APPROVE', 'REJECT'], 'decision');
  const rejectionReason = String(req.body.rejection_reason || req.body.note || '').trim();
  const paymentDate = req.body.payment_date ? requireDateStr_(req.body.payment_date, 'payment_date') : todayDateStr_();

  if (decision === 'REJECT' && !rejectionReason) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Alasan penolakan (`rejection_reason`) wajib diisi.');
  }

  return withScriptLock_(() => {
    const inv = getInvoiceById_(id);
    if (!inv) throw createApiError_(404, 'INVOICE_NOT_FOUND', `Tagihan '${id}' tidak ditemukan.`);

    const access = requireWorkspaceAccess_(auth.user, inv.workspace_id, ['SUPER_ADMIN', 'TREASURER']);
    if (String(inv.status) === 'PAID') {
      throw createApiError_(409, 'ALREADY_PAID', 'Tagihan ini sudah diverifikasi lunas sebelumnya.');
    }
    if (String(inv.status) !== 'PENDING') {
      throw createApiError_(400, 'INVALID_STATUS', `Tagihan berstatus '${inv.status}', hanya tagihan 'PENDING' yang dapat diverifikasi bukti non-tunainya.`);
    }

    const now = nowIso_();
    if (decision === 'REJECT') {
      const updated = updateRowById_(SHEETS.INVOICES, id, {
        status: 'REJECTED',
        rejection_reason: rejectionReason,
        verified_by: auth.user.id,
        verified_at: now,
        updated_at: now
      });

      createNotification_({
        user_id: inv.user_id,
        workspace_id: inv.workspace_id,
        type: 'PAYMENT_REJECTED',
        title: 'Pembayaran Ditolak: ' + inv.title,
        message: `Bukti pembayaran Anda ditolak. Alasan: ${rejectionReason}`,
        ref_table: SHEETS.INVOICES,
        ref_id: id
      });

      writeAuditLog_(
        auth.user.id,
        'REJECT_PAYMENT',
        SHEETS.INVOICES,
        id,
        { rejection_reason: rejectionReason },
        inv.workspace_id
      );

      return { status: 200, message: 'Pembayaran ditolak dan catatan telah dikirim ke siswa.', data: updated };
    }

    // APPROVE: pastikan periode tanggal bayar belum ditutup buku
    const txPeriod = derivePeriod_(paymentDate);
    assertPeriodOpen_(inv.workspace_id, txPeriod);

    const student = getUserById_(inv.user_id);
    const amount = Math.round(parseNumber_(inv.amount, 0));
    const receiptNo = buildReceiptNumber_(txPeriod);
    const txId = generateId_('TX');

    const txRecord = {
      id: txId,
      workspace_id: String(inv.workspace_id),
      budget_id: String(inv.budget_id || ''),
      type: 'IN',
      category: 'Iuran Kas',
      amount: amount,
      description: `Pembayaran ${inv.payment_method || 'TRANSFER'}: ${inv.title} - ${student ? student.name : inv.user_id} (${receiptNo})`,
      receipt_url: String(inv.proof_url || ''),
      status: 'APPROVED',
      created_by: auth.user.id,
      approved_by: auth.user.id,
      created_at: now,
      receipt_file_id: String(inv.proof_file_id || ''),
      transaction_date: paymentDate,
      period: txPeriod,
      invoice_id: id,
      rejection_reason: '',
      approved_at: now,
      is_locked: false,
      is_deleted: false,
      updated_at: now,
      updated_by: auth.user.id
    };

    appendRowObject_(SHEETS.TRANSACTIONS, txRecord);

    // Buat PDF kuitansi otomatis (gagal PDF tidak membatalkan verifikasi pembayaran)
    let receiptPdfUrl = '';
    let receiptFileId = '';
    try {
      const settings = getSettingsMap_();
      const receiptData = buildReceiptData_(
        Object.assign({}, inv, {
          receipt_no: receiptNo,
          paid_at: now,
          verified_by: auth.user.id,
          transaction_id: txId,
          status: 'PAID'
        }),
        access.workspace,
        student,
        auth.user,
        settings
      );
      const pdfFile = generateReceiptPdf_(receiptData, inv.workspace_id, txPeriod);
      receiptPdfUrl = pdfFile.url;
      receiptFileId = pdfFile.file_id;
    } catch (pdfErr) {
      console.warn('Gagal generate PDF kuitansi otomatis:', pdfErr.message);
    }

    const updatedInv = updateRowById_(SHEETS.INVOICES, id, {
      status: 'PAID',
      rejection_reason: '',
      receipt_no: receiptNo,
      receipt_pdf_url: receiptPdfUrl,
      receipt_file_id: receiptFileId,
      paid_at: now,
      verified_by: auth.user.id,
      verified_at: now,
      transaction_id: txId,
      updated_at: now
    });

    createNotification_({
      user_id: inv.user_id,
      workspace_id: inv.workspace_id,
      type: 'PAYMENT_VERIFIED',
      title: 'Pembayaran Diverifikasi: ' + inv.title,
      message: `Pembayaran sebesar ${formatRupiah_(amount)} telah diverifikasi lunas (No. Kuitansi: ${receiptNo}).`,
      ref_table: SHEETS.INVOICES,
      ref_id: id
    });

    writeAuditLog_(
      auth.user.id,
      'VERIFY_PAYMENT',
      SHEETS.INVOICES,
      id,
      { transaction_id: txId, receipt_no: receiptNo, amount: amount, payment_method: inv.payment_method },
      inv.workspace_id
    );

    return {
      status: 200,
      message: 'Pembayaran berhasil diverifikasi lunas dan saldo kas telah bertambah.',
      data: {
        invoice: updatedInv,
        transaction: txRecord,
        receipt_no: receiptNo,
        receipt_pdf_url: receiptPdfUrl
      }
    };
  });
}

/**
 * Pencatatan pembayaran tunai cepat (mode checklist massal oleh Bendahara).
 */
function handleInvoicesPayCashBulk_(req) {
  const auth = authenticateRequest_(req);
  const rawIds = Array.isArray(req.body.invoice_ids)
    ? req.body.invoice_ids
    : (req.body.invoice_id ? [req.body.invoice_id] : []);
  const invoiceIds = [];
  const seen = {};
  rawIds.forEach(x => {
    const s = String(x || '').trim();
    if (s && !seen[s]) {
      seen[s] = true;
      invoiceIds.push(s);
    }
  });

  if (invoiceIds.length === 0) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Array `invoice_ids` wajib diisi minimal 1 tagihan.');
  }

  const paymentDate = req.body.payment_date ? requireDateStr_(req.body.payment_date, 'payment_date') : todayDateStr_();
  const txPeriod = derivePeriod_(paymentDate);
  const skipPaid = parseBoolean_(req.body.skip_paid, false);

  return withScriptLock_(() => {
    const allInvoices = getSheetRows_(SHEETS.INVOICES);
    const invMap = buildLookupMap_(allInvoices, 'id');
    const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');

    const targets = [];
    const skipped = [];
    let workspaceId = null;

    for (let i = 0; i < invoiceIds.length; i++) {
      const id = invoiceIds[i];
      const inv = invMap[id];
      if (!inv) {
        throw createApiError_(404, 'INVOICE_NOT_FOUND', `Tagihan '${id}' tidak ditemukan.`);
      }
      if (!workspaceId) {
        workspaceId = String(inv.workspace_id);
      } else if (String(inv.workspace_id) !== workspaceId) {
        throw createApiError_(400, 'MIXED_WORKSPACES', 'Semua tagihan dalam checklist massal harus berasal dari workspace yang sama.');
      }

      if (String(inv.status) === 'PAID') {
        if (skipPaid) {
          skipped.push({ id: id, reason: 'Sudah lunas (PAID)' });
          continue;
        }
        throw createApiError_(409, 'ALREADY_PAID', `Tagihan '${id}' (${inv.title}) sudah berstatus lunas.`);
      }
      targets.push(inv);
    }

    requireWorkspaceAccess_(auth.user, workspaceId, ['SUPER_ADMIN', 'TREASURER']);
    assertPeriodOpen_(workspaceId, txPeriod);

    const now = nowIso_();
    const newTxs = [];
    const invUpdates = {};
    const notifList = [];
    const auditEntries = [];
    let totalCollected = 0;

    targets.forEach(inv => {
      const student = usersMap[inv.user_id];
      const amount = Math.round(parseNumber_(inv.amount, 0));
      const receiptNo = buildReceiptNumber_(txPeriod);
      const txId = generateId_('TX');

      newTxs.push({
        id: txId,
        workspace_id: workspaceId,
        budget_id: String(inv.budget_id || ''),
        type: 'IN',
        category: 'Iuran Kas',
        amount: amount,
        description: `Pembayaran TUNAI: ${inv.title} - ${student ? student.name : inv.user_id} (${receiptNo})`,
        receipt_url: '',
        status: 'APPROVED',
        created_by: auth.user.id,
        approved_by: auth.user.id,
        created_at: now,
        receipt_file_id: '',
        transaction_date: paymentDate,
        period: txPeriod,
        invoice_id: String(inv.id),
        rejection_reason: '',
        approved_at: now,
        is_locked: false,
        is_deleted: false,
        updated_at: now,
        updated_by: auth.user.id
      });

      invUpdates[String(inv.id)] = {
        status: 'PAID',
        payment_method: 'CASH',
        rejection_reason: '',
        receipt_no: receiptNo,
        paid_at: now,
        verified_by: auth.user.id,
        verified_at: now,
        transaction_id: txId,
        updated_at: now
      };

      notifList.push({
        user_id: String(inv.user_id),
        workspace_id: workspaceId,
        type: 'PAYMENT_VERIFIED',
        title: 'Pembayaran Tunai Dicatat: ' + inv.title,
        message: `Pembayaran tunai sebesar ${formatRupiah_(amount)} telah dicatat lunas (No. Kuitansi: ${receiptNo}).`,
        ref_table: SHEETS.INVOICES,
        ref_id: String(inv.id)
      });

      auditEntries.push({
        user_id: auth.user.id,
        action: 'PAY_CASH_INVOICE',
        target_table: SHEETS.INVOICES,
        target_id: String(inv.id),
        changes: { transaction_id: txId, receipt_no: receiptNo, amount: amount, payment_date: paymentDate },
        workspace_id: workspaceId
      });

      totalCollected += amount;
    });

    if (newTxs.length > 0) appendRowObjectsBulk_(SHEETS.TRANSACTIONS, newTxs);
    if (Object.keys(invUpdates).length > 0) updateRowsBulk_(SHEETS.INVOICES, invUpdates);
    if (notifList.length > 0) createNotificationsBulk_(notifList);
    if (auditEntries.length > 0) writeAuditLogsBulk_(auditEntries);

    return {
      status: 200,
      message: `${newTxs.length} pembayaran tunai berhasil dicatat lunas.`,
      data: {
        paid_count: newTxs.length,
        skipped_count: skipped.length,
        skipped: skipped,
        total_collected: totalCollected,
        transactions: newTxs.map(t => ({ id: t.id, invoice_id: t.invoice_id, amount: t.amount }))
      }
    };
  });
}

/**
 * Mengambil data kuitansi digital otomatis setelah tagihan lunas.
 * Tambahkan `?generate_pdf=true` untuk membuat file PDF kuitansi di Google Drive bila belum ada.
 */
function handleInvoicesReceipt_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.params.invoice_id || req.params.id, 'invoice_id');
  const inv = getInvoiceById_(id);
  if (!inv) throw createApiError_(404, 'INVOICE_NOT_FOUND', `Tagihan '${id}' tidak ditemukan.`);

  const access = requireWorkspaceAccess_(auth.user, inv.workspace_id);
  if (access.effectiveRole === 'MEMBER' && String(inv.user_id) !== String(auth.user.id)) {
    throw createApiError_(403, 'FORBIDDEN', 'Anda hanya dapat mengunduh kuitansi milik Anda sendiri.');
  }
  if (String(inv.status) !== 'PAID') {
    throw createApiError_(400, 'NOT_PAID', 'Kuitansi digital hanya tersedia untuk tagihan yang sudah lunas (PAID).');
  }

  const settings = getSettingsMap_();
  const student = getUserById_(inv.user_id);
  const verifier = inv.verified_by ? getUserById_(inv.verified_by) : null;
  const receiptData = buildReceiptData_(inv, access.workspace, student, verifier, settings);

  const shouldGeneratePdf = parseBoolean_(req.params.generate_pdf, false);
  if (shouldGeneratePdf && (!receiptData.pdf_url || parseBoolean_(req.params.regenerate, false))) {
    const pdfFile = withScriptLock_(() => {
      const period = derivePeriod_(inv.paid_at || inv.due_date, inv.period);
      const created = generateReceiptPdf_(receiptData, inv.workspace_id, period);
      updateRowById_(SHEETS.INVOICES, id, {
        receipt_pdf_url: created.url,
        receipt_file_id: created.file_id,
        updated_at: nowIso_()
      });
      return created;
    });
    receiptData.pdf_url = pdfFile.url;
    receiptData.pdf_download_url = pdfFile.download_url;
  }

  return { status: 200, data: receiptData };
}

/**
 * Fitur Auto-Reminder manual: kirim notifikasi (dan opsi email) massal ke siswa yang belum lunas.
 */
function handleInvoicesRemindUnpaid_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.body.workspace_id, 'workspace_id');
  const access = requireWorkspaceAccess_(auth.user, wsId, ['SUPER_ADMIN', 'TREASURER', 'ADVISOR']);

  const settings = getSettingsMap_();
  const sendEmail = req.body.send_email !== undefined
    ? parseBoolean_(req.body.send_email, false)
    : parseBoolean_(settings.enable_email_reminders, false);
  const batchFilter = String(req.body.invoice_batch_id || '').trim();
  const periodFilter = String(req.body.period || '').trim();
  const customMessage = String(req.body.message || '').trim();

  let unpaid = getSheetRows_(SHEETS.INVOICES).filter(
    inv =>
      String(inv.workspace_id) === wsId &&
      ['UNPAID', 'REJECTED'].indexOf(String(inv.status)) !== -1
  );
  if (batchFilter) unpaid = unpaid.filter(inv => String(inv.invoice_batch_id) === batchFilter);
  if (periodFilter) unpaid = unpaid.filter(inv => derivePeriod_(inv.due_date, inv.period) === periodFilter);

  if (unpaid.length === 0) {
    return { status: 200, message: 'Tidak ada tagihan yang belum lunas untuk diingatkan.', data: { reminded_count: 0, emailed_count: 0 } };
  }

  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const notifList = [];
  let emailedCount = 0;

  unpaid.forEach(inv => {
    const stu = usersMap[inv.user_id];
    const msg =
      customMessage ||
      `Pengingat: Tagihan "${inv.title}" (${access.workspace.name}) sebesar ${formatRupiah_(inv.amount)} belum lunas. Jatuh tempo: ${inv.due_date}.`;

    notifList.push({
      user_id: String(inv.user_id),
      workspace_id: wsId,
      type: 'INVOICE_REMINDER_MANUAL',
      title: 'Pengingat Tagihan: ' + inv.title,
      message: msg,
      ref_table: SHEETS.INVOICES,
      ref_id: String(inv.id)
    });

    if (sendEmail && stu && isValidEmail_(stu.email)) {
      if (sendEmailSafe_(stu.email, `[Pengingat Kas] ${inv.title} - ${access.workspace.name}`, `Halo ${stu.name},\n\n${msg}\n\nTerima kasih.`)) {
        emailedCount++;
      }
    }
  });

  withScriptLock_(() => {
    createNotificationsBulk_(notifList);
    writeAuditLog_(
      auth.user.id,
      'SEND_INVOICE_REMINDERS',
      SHEETS.INVOICES,
      batchFilter || wsId,
      { reminded_count: notifList.length, emailed_count: emailedCount },
      wsId
    );
  });

  return {
    status: 200,
    message: `Pengingat berhasil dikirim untuk ${notifList.length} tagihan (${emailedCount} email terkirim).`,
    data: { reminded_count: notifList.length, emailed_count: emailedCount }
  };
}

// ============================================================================
// 13. HANDLER MODUL: BUKU KAS (TRANSACTIONS), APPROVAL & OPEN LEDGER
// ============================================================================

function handleTransactionsList_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.params.workspace_id, 'workspace_id');
  const access = requireWorkspaceAccess_(auth.user, wsId);

  let txs = getSheetRows_(SHEETS.TRANSACTIONS).filter(
    t => String(t.workspace_id) === wsId && !parseBoolean_(t.is_deleted, false)
  );

  // Siswa/Anggota hanya boleh melihat transaksi APPROVED (Open Ledger)
  if (access.effectiveRole === 'MEMBER') {
    txs = txs.filter(t => String(t.status) === 'APPROVED');
  } else if (req.params.status) {
    const st = String(req.params.status).trim().toUpperCase();
    txs = txs.filter(t => String(t.status) === st);
  }

  if (req.params.type) {
    const tp = String(req.params.type).trim().toUpperCase();
    txs = txs.filter(t => String(t.type) === tp);
  }
  if (req.params.period) {
    const p = String(req.params.period).trim();
    txs = txs.filter(t => derivePeriod_(t.transaction_date || t.created_at, t.period) === p);
  }
  if (req.params.category) {
    const cat = String(req.params.category).trim().toLowerCase();
    txs = txs.filter(t => String(t.category).toLowerCase() === cat);
  }
  if (req.params.budget_id) {
    txs = txs.filter(t => String(t.budget_id) === String(req.params.budget_id));
  }
  if (req.params.start_date) {
    const sd = String(req.params.start_date).trim();
    txs = txs.filter(t => String(t.transaction_date || String(t.created_at).substring(0, 10)) >= sd);
  }
  if (req.params.end_date) {
    const ed = String(req.params.end_date).trim();
    txs = txs.filter(t => String(t.transaction_date || String(t.created_at).substring(0, 10)) <= ed);
  }
  if (req.params.search) {
    const q = String(req.params.search).trim().toLowerCase();
    txs = txs.filter(
      t =>
        String(t.description).toLowerCase().indexOf(q) !== -1 ||
        String(t.category).toLowerCase().indexOf(q) !== -1 ||
        String(t.id).toLowerCase().indexOf(q) !== -1
    );
  }

  txs.sort((a, b) => {
    const da = String(a.transaction_date || a.created_at);
    const db = String(b.transaction_date || b.created_at);
    if (da !== db) return db.localeCompare(da);
    return String(b.created_at).localeCompare(String(a.created_at));
  });

  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const budgetsMap = buildLookupMap_(getSheetRows_(SHEETS.BUDGETS), 'id');
  const formatted = txs.map(t => formatTransaction_(t, usersMap, budgetsMap));
  const paged = paginateArray_(formatted, req.params);
  return { status: 200, data: paged.items, meta: paged.meta };
}

function handleTransactionsGet_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.params.id, 'id');
  const tx = getTransactionById_(id);
  if (!tx) throw createApiError_(404, 'TRANSACTION_NOT_FOUND', `Transaksi '${id}' tidak ditemukan.`);

  const access = requireWorkspaceAccess_(auth.user, tx.workspace_id);
  if (access.effectiveRole === 'MEMBER' && String(tx.status) !== 'APPROVED') {
    throw createApiError_(403, 'FORBIDDEN', 'Transaksi ini belum dipublikasikan ke Buku Kas Terbuka.');
  }

  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const budgetsMap = buildLookupMap_(getSheetRows_(SHEETS.BUDGETS), 'id');
  return { status: 200, data: formatTransaction_(tx, usersMap, budgetsMap) };
}

/**
 * Buku Kas Terbuka (Open Ledger) — hanya transaksi APPROVED dengan running balance.
 */
function handleTransactionsLedger_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.params.workspace_id, 'workspace_id');
  requireWorkspaceAccess_(auth.user, wsId);

  const period = req.params.period ? requirePeriodStr_(req.params.period, 'period') : currentPeriodStr_();
  const budgetId = String(req.params.budget_id || '').trim();
  const category = String(req.params.category || '').trim().toLowerCase();
  const typeFilter = String(req.params.type || '').trim().toUpperCase();

  const allTxs = getSheetRows_(SHEETS.TRANSACTIONS).filter(
    t => String(t.workspace_id) === wsId && !parseBoolean_(t.is_deleted, false)
  );
  const summary = calculatePeriodSummary_(wsId, period, allTxs);

  let approvedTxs = summary.transactions.filter(t => String(t.status) === 'APPROVED');
  let running = summary.opening_balance;
  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const budgetsMap = buildLookupMap_(getSheetRows_(SHEETS.BUDGETS), 'id');

  const ledgerEntries = approvedTxs.map(t => {
    const amt = Math.round(parseNumber_(t.amount, 0));
    running += String(t.type) === 'IN' ? amt : -amt;
    return Object.assign({}, formatTransaction_(t, usersMap, budgetsMap), {
      running_balance: running
    });
  });

  const filteredEntries = ledgerEntries.filter(item => {
    if (budgetId && item.budget_id !== budgetId) return false;
    if (category && item.category.toLowerCase() !== category) return false;
    if (typeFilter && item.type !== typeFilter) return false;
    return true;
  });

  return {
    status: 200,
    data: {
      period: period,
      is_closed: isPeriodClosed_(wsId, period),
      opening_balance: summary.opening_balance,
      total_in: summary.total_in,
      total_out: summary.total_out,
      closing_balance: summary.closing_balance,
      entries: filteredEntries
    }
  };
}

/**
 * Mencatat pemasukan manual (non-tagihan, misal donasi/sponsor/bunga).
 */
function handleTransactionsCreateIncome_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.body.workspace_id, 'workspace_id');
  requireWorkspaceAccess_(auth.user, wsId, ['SUPER_ADMIN', 'TREASURER', 'ADVISOR']);

  const amount = requireAmount_(req.body.amount, 'amount', false);
  const category = requireNonEmptyString_(req.body.category || 'Pemasukan Lain', 'category');
  const description = requireNonEmptyString_(req.body.description, 'description');
  const budgetId = String(req.body.budget_id || '').trim();
  const txDate = req.body.transaction_date ? requireDateStr_(req.body.transaction_date, 'transaction_date') : todayDateStr_();
  const txPeriod = derivePeriod_(txDate);

  // Cek awal sebelum upload agar hemat waktu
  assertPeriodOpen_(wsId, txPeriod);

  let receiptUrl = String(req.body.receipt_url || '').trim();
  let receiptFileId = String(req.body.receipt_file_id || '').trim();
  let uploadedHere = false;

  if (req.body.receipt_base64) {
    const uploaded = uploadBase64File_({
      base64Data: req.body.receipt_base64,
      mimeType: req.body.receipt_mime_type || req.body.mime_type || 'image/jpeg',
      fileName: req.body.receipt_file_name || req.body.file_name || 'bukti_masuk',
      categoryFolder: 'bukti_bayar',
      workspaceId: wsId,
      period: txPeriod
    });
    receiptUrl = uploaded.url;
    receiptFileId = uploaded.file_id;
    uploadedHere = true;
  } else if (receiptUrl && !isValidHttpUrl_(receiptUrl)) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'URL bukti pemasukan tidak valid.');
  }

  try {
    return withScriptLock_(() => {
      assertPeriodOpen_(wsId, txPeriod);
      if (budgetId) {
        const b = getBudgetById_(budgetId);
        if (!b || String(b.workspace_id) !== wsId) {
          throw createApiError_(404, 'BUDGET_NOT_FOUND', `Pos anggaran '${budgetId}' tidak ditemukan pada workspace ini.`);
        }
      }

      const now = nowIso_();
      const record = {
        id: generateId_('TX'),
        workspace_id: wsId,
        budget_id: budgetId,
        type: 'IN',
        category: category,
        amount: amount,
        description: description,
        receipt_url: receiptUrl,
        status: 'APPROVED',
        created_by: auth.user.id,
        approved_by: auth.user.id,
        created_at: now,
        receipt_file_id: receiptFileId || extractDriveFileId_(receiptUrl),
        transaction_date: txDate,
        period: txPeriod,
        invoice_id: '',
        rejection_reason: '',
        approved_at: now,
        is_locked: false,
        is_deleted: false,
        updated_at: now,
        updated_by: auth.user.id
      };

      appendRowObject_(SHEETS.TRANSACTIONS, record);
      writeAuditLog_(auth.user.id, 'CREATE_INCOME', SHEETS.TRANSACTIONS, record.id, { amount: amount, category: category, description: description }, wsId);

      const newBalance = calculateWorkspaceBalance_(wsId);
      return {
        status: 201,
        message: 'Pemasukan berhasil dicatat dan saldo kas telah bertambah.',
        data: {
          transaction: formatTransaction_(record, null, null),
          workspace_balance: newBalance.current_balance
        }
      };
    });
  } catch (err) {
    if (uploadedHere && receiptFileId) trashFileSafe_(receiptFileId);
    throw err;
  }
}

/**
 * Mencatat atau mengajukan pengeluaran (mendukung unggah nota base64 langsung dalam 1 request).
 * Aturan Bisnis Approval Berjenjang:
 * - nominal <= batas wewenang (default Rp 50.000): langsung APPROVED & memotong saldo.
 * - nominal >  batas wewenang: PENDING_APPROVAL, menunggu persetujuan Wali Kelas/Pembina.
 */
function handleTransactionsCreateExpense_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.body.workspace_id, 'workspace_id');
  const access = requireWorkspaceAccess_(auth.user, wsId, ['SUPER_ADMIN', 'TREASURER', 'ADVISOR']);

  const amount = requireAmount_(req.body.amount, 'amount', false);
  const category = requireNonEmptyString_(req.body.category, 'category');
  const description = requireNonEmptyString_(req.body.description, 'description');
  const budgetId = String(req.body.budget_id || '').trim();
  const txDate = req.body.transaction_date ? requireDateStr_(req.body.transaction_date, 'transaction_date') : todayDateStr_();
  const txPeriod = derivePeriod_(txDate);
  const strictBudget = parseBoolean_(req.body.strict_budget, false);

  // Wajib unggah foto nota/struk sesuai blueprint
  let receiptUrl = String(req.body.receipt_url || '').trim();
  let receiptFileId = String(req.body.receipt_file_id || '').trim();
  let uploadedHere = false;

  if (!req.body.receipt_base64 && !receiptUrl) {
    throw createApiError_(
      400,
      'RECEIPT_REQUIRED',
      'Foto struk/nota belanja wajib diunggah untuk setiap pencatatan pengeluaran.'
    );
  }
  if (!req.body.receipt_base64 && !isValidHttpUrl_(receiptUrl)) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Field `receipt_url` tidak valid.');
  }

  assertPeriodOpen_(wsId, txPeriod);

  if (req.body.receipt_base64) {
    const uploaded = uploadBase64File_({
      base64Data: req.body.receipt_base64,
      mimeType: req.body.receipt_mime_type || req.body.mime_type || 'image/jpeg',
      fileName: req.body.receipt_file_name || req.body.file_name || 'nota_pengeluaran',
      categoryFolder: 'nota_pengeluaran',
      workspaceId: wsId,
      period: txPeriod
    });
    receiptUrl = uploaded.url;
    receiptFileId = uploaded.file_id;
    uploadedHere = true;
  }

  try {
    return withScriptLock_(() => {
      assertPeriodOpen_(wsId, txPeriod);

      let budgetWarning = null;
      if (budgetId) {
        const budget = getBudgetById_(budgetId);
        if (!budget || String(budget.workspace_id) !== wsId) {
          throw createApiError_(404, 'BUDGET_NOT_FOUND', `Pos anggaran '${budgetId}' tidak ditemukan pada workspace ini.`);
        }
        const wsTxs = getSheetRows_(SHEETS.TRANSACTIONS).filter(t => String(t.workspace_id) === wsId);
        const stats = computeBudgetStats_(budget, wsTxs);
        if (stats.spent_amount + amount > stats.allocated_amount) {
          budgetWarning = `Pengeluaran ini melebihi sisa pagu anggaran "${budget.title}" (sisa saat ini: ${formatRupiah_(stats.remaining_amount)}).`;
          if (strictBudget) {
            throw createApiError_(409, 'OVER_BUDGET', budgetWarning);
          }
        }
      }

      const threshold = getWorkspaceThreshold_(access.workspace);
      // Evaluasi aturan approval berjenjang:
      // Jika pembuat adalah ADVISOR/SUPER_ADMIN atau nominal <= threshold -> langsung APPROVED
      const needsApproval = amount > threshold && ['ADVISOR', 'SUPER_ADMIN'].indexOf(access.effectiveRole) === -1;
      const status = needsApproval ? 'PENDING_APPROVAL' : 'APPROVED';

      const now = nowIso_();
      const record = {
        id: generateId_('TX'),
        workspace_id: wsId,
        budget_id: budgetId,
        type: 'OUT',
        category: category,
        amount: amount,
        description: description,
        receipt_url: receiptUrl,
        status: status,
        created_by: auth.user.id,
        approved_by: needsApproval ? '' : auth.user.id,
        created_at: now,
        receipt_file_id: receiptFileId || extractDriveFileId_(receiptUrl),
        transaction_date: txDate,
        period: txPeriod,
        invoice_id: '',
        rejection_reason: '',
        approved_at: needsApproval ? '' : now,
        is_locked: false,
        is_deleted: false,
        updated_at: now,
        updated_by: auth.user.id
      };

      appendRowObject_(SHEETS.TRANSACTIONS, record);

      if (needsApproval) {
        const approvalNotif = {
          type: 'EXPENSE_PENDING_APPROVAL',
          title: 'Persetujuan Pengeluaran Diperlukan',
          message: `${auth.user.name} mengajukan pengeluaran "${description}" (${category}) sebesar ${formatRupiah_(amount)} yang melebihi batas wewenang ${formatRupiah_(threshold)}.`,
          ref_table: SHEETS.TRANSACTIONS,
          ref_id: record.id
        };
        const notifiedAdvisors = notifyWorkspaceRoles_(wsId, ['ADVISOR'], approvalNotif);
        // Fallback ke seluruh Super Admin aktif jika workspace belum memiliki Wali Kelas/Pembina
        if (notifiedAdvisors === 0) {
          const superAdmins = getSheetRows_(SHEETS.USERS).filter(
            u => String(u.role) === 'SUPER_ADMIN' && parseBoolean_(u.is_active, true)
          );
          if (superAdmins.length > 0) {
            createNotificationsBulk_(
              superAdmins.map(sa => Object.assign({}, approvalNotif, { user_id: String(sa.id), workspace_id: wsId }))
            );
          }
        }
      }

      writeAuditLog_(
        auth.user.id,
        needsApproval ? 'SUBMIT_EXPENSE_PENDING' : 'CREATE_EXPENSE_APPROVED',
        SHEETS.TRANSACTIONS,
        record.id,
        { amount: amount, category: category, description: description, threshold: threshold, status: status },
        wsId
      );

      const newBalance = calculateWorkspaceBalance_(wsId);
      return {
        status: 201,
        message: needsApproval
          ? `Pengeluaran melebihi batas wewenang (${formatRupiah_(threshold)}) dan menunggu persetujuan Wali Kelas/Pembina.`
          : 'Pengeluaran disetujui otomatis dan saldo kas telah terpotong.',
        data: {
          transaction: formatTransaction_(record, null, null),
          approval_threshold: threshold,
          needs_approval: needsApproval,
          budget_warning: budgetWarning,
          workspace_balance: newBalance.current_balance
        }
      };
    });
  } catch (err) {
    if (uploadedHere && receiptFileId) trashFileSafe_(receiptFileId);
    throw err;
  }
}

/**
 * Validasi persetujuan pengeluaran (> batas wewenang) oleh Wali Kelas/Pembina atau Super Admin.
 */
function handleTransactionsApprove_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.body.transaction_id || req.body.id, 'transaction_id');
  const decision = requireEnum_(req.body.decision, ['APPROVE', 'REJECT'], 'decision');
  const rejectionReason = String(req.body.rejection_reason || req.body.note || '').trim();

  if (decision === 'REJECT' && !rejectionReason) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Alasan penolakan (`rejection_reason`) wajib diisi.');
  }

  return withScriptLock_(() => {
    const tx = getTransactionById_(id);
    if (!tx) throw createApiError_(404, 'TRANSACTION_NOT_FOUND', `Transaksi '${id}' tidak ditemukan.`);

    requireWorkspaceAccess_(auth.user, tx.workspace_id, ['SUPER_ADMIN', 'ADVISOR']);
    if (parseBoolean_(tx.is_locked, false)) {
      throw createApiError_(409, 'PERIOD_CLOSED', 'Transaksi telah dikunci oleh tutup buku bulanan.');
    }
    if (String(tx.status) !== 'PENDING_APPROVAL') {
      throw createApiError_(400, 'INVALID_STATUS', `Transaksi berstatus '${tx.status}', hanya transaksi 'PENDING_APPROVAL' yang dapat diproses.`);
    }

    const txPeriod = derivePeriod_(tx.transaction_date || tx.created_at, tx.period);
    assertPeriodOpen_(tx.workspace_id, txPeriod);

    const now = nowIso_();
    const newStatus = decision === 'APPROVE' ? 'APPROVED' : 'REJECTED';
    const updated = updateRowById_(SHEETS.TRANSACTIONS, id, {
      status: newStatus,
      approved_by: auth.user.id,
      approved_at: now,
      rejection_reason: decision === 'REJECT' ? rejectionReason : '',
      updated_at: now,
      updated_by: auth.user.id
    });

    createNotification_({
      user_id: tx.created_by,
      workspace_id: tx.workspace_id,
      type: decision === 'APPROVE' ? 'EXPENSE_APPROVED' : 'EXPENSE_REJECTED',
      title: decision === 'APPROVE' ? 'Pengeluaran Disetujui' : 'Pengeluaran Ditolak',
      message:
        decision === 'APPROVE'
          ? `Pengajuan "${tx.description}" sebesar ${formatRupiah_(tx.amount)} telah disetujui dan tampil di Buku Kas Terbuka.`
          : `Pengajuan "${tx.description}" sebesar ${formatRupiah_(tx.amount)} ditolak. Alasan: ${rejectionReason}`,
      ref_table: SHEETS.TRANSACTIONS,
      ref_id: id
    });

    writeAuditLog_(
      auth.user.id,
      decision === 'APPROVE' ? 'APPROVE_EXPENSE' : 'REJECT_EXPENSE',
      SHEETS.TRANSACTIONS,
      id,
      { previous_status: 'PENDING_APPROVAL', new_status: newStatus, amount: tx.amount, rejection_reason: rejectionReason },
      tx.workspace_id
    );

    const newBalance = calculateWorkspaceBalance_(tx.workspace_id);
    return {
      status: 200,
      message:
        decision === 'APPROVE'
          ? 'Pengeluaran disetujui, saldo kas terpotong, dan dipublikasikan ke Buku Kas Terbuka.'
          : 'Pengeluaran ditolak dan notifikasi telah dikirim ke Bendahara.',
      data: {
        transaction: formatTransaction_(updated, null, null),
        workspace_balance: newBalance.current_balance
      }
    };
  });
}

function handleTransactionsUpdate_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.body.id, 'id');

  return withScriptLock_(() => {
    const tx = getTransactionById_(id);
    if (!tx) throw createApiError_(404, 'TRANSACTION_NOT_FOUND', `Transaksi '${id}' tidak ditemukan.`);
    const access = requireWorkspaceAccess_(auth.user, tx.workspace_id, ['SUPER_ADMIN', 'TREASURER', 'ADVISOR']);

    if (parseBoolean_(tx.is_locked, false)) {
      throw createApiError_(409, 'PERIOD_CLOSED', 'Transaksi pada periode yang sudah ditutup buku tidak dapat diedit.');
    }
    const oldPeriod = derivePeriod_(tx.transaction_date || tx.created_at, tx.period);
    assertPeriodOpen_(tx.workspace_id, oldPeriod);

    const before = {
      category: tx.category,
      description: tx.description,
      amount: tx.amount,
      budget_id: tx.budget_id,
      transaction_date: tx.transaction_date,
      status: tx.status
    };

    const updates = { updated_at: nowIso_(), updated_by: auth.user.id };
    if (req.body.category !== undefined) updates.category = requireNonEmptyString_(req.body.category, 'category');
    if (req.body.description !== undefined) updates.description = requireNonEmptyString_(req.body.description, 'description');
    if (req.body.budget_id !== undefined) {
      const bId = String(req.body.budget_id || '').trim();
      if (bId) {
        const b = getBudgetById_(bId);
        if (!b || String(b.workspace_id) !== String(tx.workspace_id)) {
          throw createApiError_(404, 'BUDGET_NOT_FOUND', `Pos anggaran '${bId}' tidak valid.`);
        }
      }
      updates.budget_id = bId;
    }

    // Transaksi yang berasal dari pelunasan invoice tidak boleh diubah nominal/tanggalnya langsung
    const isLinkedInvoice = Boolean(tx.invoice_id);
    if (req.body.amount !== undefined) {
      if (isLinkedInvoice) {
        throw createApiError_(409, 'LINKED_INVOICE', 'Nominal transaksi dari pembayaran tagihan tidak dapat diubah langsung.');
      }
      const newAmount = requireAmount_(req.body.amount, 'amount', false);
      updates.amount = newAmount;

      // Evaluasi ulang ambang batas approval bila Bendahara menaikkan nominal pengeluaran
      if (String(tx.type) === 'OUT' && ['ADVISOR', 'SUPER_ADMIN'].indexOf(access.effectiveRole) === -1) {
        const threshold = getWorkspaceThreshold_(access.workspace);
        if (newAmount > threshold) {
          updates.status = 'PENDING_APPROVAL';
          updates.approved_by = '';
          updates.approved_at = '';
        }
      }
    }

    if (req.body.transaction_date !== undefined) {
      if (isLinkedInvoice) {
        throw createApiError_(409, 'LINKED_INVOICE', 'Tanggal transaksi dari pembayaran tagihan tidak dapat diubah langsung.');
      }
      const newDate = requireDateStr_(req.body.transaction_date, 'transaction_date');
      const newPeriod = derivePeriod_(newDate);
      assertPeriodOpen_(tx.workspace_id, newPeriod);
      updates.transaction_date = newDate;
      updates.period = newPeriod;
    }

    const updated = updateRowById_(SHEETS.TRANSACTIONS, id, updates);

    if (updates.status === 'PENDING_APPROVAL' && String(tx.status) === 'APPROVED') {
      notifyWorkspaceRoles_(tx.workspace_id, ['ADVISOR'], {
        type: 'EXPENSE_PENDING_APPROVAL',
        title: 'Perubahan Pengeluaran Memerlukan Persetujuan',
        message: `${auth.user.name} mengubah nominal "${updated.description}" menjadi ${formatRupiah_(updated.amount)}.`,
        ref_table: SHEETS.TRANSACTIONS,
        ref_id: id
      });
    }

    writeAuditLog_(auth.user.id, 'UPDATE_TRANSACTION', SHEETS.TRANSACTIONS, id, { before: before, after: updates }, tx.workspace_id);
    return { status: 200, message: 'Transaksi berhasil diperbarui.', data: formatTransaction_(updated, null, null) };
  });
}

function handleTransactionsDelete_(req) {
  const auth = authenticateRequest_(req);
  const id = requireNonEmptyString_(req.body.id, 'id');

  return withScriptLock_(() => {
    const tx = getTransactionById_(id);
    if (!tx) throw createApiError_(404, 'TRANSACTION_NOT_FOUND', `Transaksi '${id}' tidak ditemukan.`);
    requireWorkspaceAccess_(auth.user, tx.workspace_id, ['SUPER_ADMIN', 'TREASURER', 'ADVISOR']);

    if (parseBoolean_(tx.is_locked, false)) {
      throw createApiError_(409, 'PERIOD_CLOSED', 'Transaksi pada periode yang sudah ditutup buku tidak dapat dihapus.');
    }
    const txPeriod = derivePeriod_(tx.transaction_date || tx.created_at, tx.period);
    assertPeriodOpen_(tx.workspace_id, txPeriod);

    if (tx.invoice_id) {
      throw createApiError_(
        409,
        'LINKED_INVOICE',
        'Transaksi yang terhubung dengan tagihan siswa tidak dapat dihapus langsung demi menjaga konsistensi status lunas.'
      );
    }

    const now = nowIso_();
    updateRowById_(SHEETS.TRANSACTIONS, id, {
      is_deleted: true,
      updated_at: now,
      updated_by: auth.user.id
    });

    writeAuditLog_(
      auth.user.id,
      'DELETE_TRANSACTION',
      SHEETS.TRANSACTIONS,
      id,
      { type: tx.type, amount: tx.amount, category: tx.category, description: tx.description },
      tx.workspace_id
    );

    const newBalance = calculateWorkspaceBalance_(tx.workspace_id);
    return {
      status: 200,
      message: 'Transaksi berhasil dihapus (soft delete) dan tercatat di Audit Log.',
      data: { workspace_balance: newBalance.current_balance }
    };
  });
}

function handleFilesUpload_(req) {
  const auth = authenticateRequest_(req);
  const wsId = String(req.body.workspace_id || '').trim();
  if (wsId) requireWorkspaceAccess_(auth.user, wsId);

  const folder = String(req.body.folder || 'uploads').trim().toLowerCase();
  const allowedFolders = ['bukti_bayar', 'nota_pengeluaran', 'uploads'];
  const safeFolder = allowedFolders.indexOf(folder) !== -1 ? folder : 'uploads';

  const uploaded = uploadBase64File_({
    base64Data: req.body.file_base64 || req.body.base64,
    mimeType: req.body.mime_type || 'image/jpeg',
    fileName: req.body.file_name || 'lampiran',
    categoryFolder: safeFolder,
    workspaceId: wsId || 'general',
    period: currentPeriodStr_()
  });

  return { status: 201, message: 'File berhasil diunggah ke Google Drive.', data: uploaded };
}

// ============================================================================
// 14. HANDLER MODUL: DASHBOARD, AGREGAT, AUDIT LOG, TUTUP BUKU, LAPORAN & NOTIFIKASI
// ============================================================================

function handleDashboardSummary_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.params.workspace_id, 'workspace_id');
  const access = requireWorkspaceAccess_(auth.user, wsId);

  const period = req.params.period ? requirePeriodStr_(req.params.period, 'period') : currentPeriodStr_();
  const monthsCount = Math.min(12, Math.max(3, Math.floor(parseNumber_(req.params.months, 6))));

  const allTxs = getSheetRows_(SHEETS.TRANSACTIONS).filter(
    t => String(t.workspace_id) === wsId && !parseBoolean_(t.is_deleted, false)
  );
  const allInvoices = getSheetRows_(SHEETS.INVOICES).filter(inv => String(inv.workspace_id) === wsId);
  const budgets = getSheetRows_(SHEETS.BUDGETS).filter(b => String(b.workspace_id) === wsId);

  const balance = calculateWorkspaceBalance_(wsId, allTxs);
  const monthSummary = calculatePeriodSummary_(wsId, period, allTxs);

  let unpaidTotal = 0;
  let unpaidCount = 0;
  let pendingVerifyCount = 0;
  allInvoices.forEach(inv => {
    const st = String(inv.status);
    if (st === 'UNPAID' || st === 'REJECTED') {
      unpaidTotal += Math.round(parseNumber_(inv.amount, 0));
      unpaidCount++;
    } else if (st === 'PENDING') {
      pendingVerifyCount++;
    }
  });

  const pendingApprovalCount = allTxs.filter(t => String(t.status) === 'PENDING_APPROVAL').length;

  // Arus kas bulanan untuk grafik Cash Flow
  const chartPeriods = getPreviousPeriods_(period, monthsCount);
  const byPeriod = {};
  chartPeriods.forEach(p => {
    byPeriod[p] = { period: p, income: 0, expense: 0, net: 0 };
  });

  allTxs.forEach(t => {
    if (String(t.status) !== 'APPROVED') return;
    const p = derivePeriod_(t.transaction_date || t.created_at, t.period);
    if (byPeriod[p]) {
      const amt = Math.round(parseNumber_(t.amount, 0));
      if (String(t.type) === 'IN') byPeriod[p].income += amt;
      else if (String(t.type) === 'OUT') byPeriod[p].expense += amt;
    }
  });

  const cashFlowSeries = chartPeriods.map(p => {
    const row = byPeriod[p];
    row.net = row.income - row.expense;
    return row;
  });

  // Perbandingan realisasi antar pos anggaran kegiatan
  const budgetComparison = budgets.map(b => computeBudgetStats_(b, allTxs));

  // Ringkasan pengeluaran per kategori pada bulan berjalan
  const expenseByCategory = {};
  monthSummary.transactions.forEach(t => {
    if (String(t.status) === 'APPROVED' && String(t.type) === 'OUT') {
      const cat = String(t.category || 'Lainnya');
      expenseByCategory[cat] = (expenseByCategory[cat] || 0) + Math.round(parseNumber_(t.amount, 0));
    }
  });

  return {
    status: 200,
    data: {
      workspace: formatWorkspace_(access.workspace, access.effectiveRole, getDefaultApprovalThreshold_()),
      period: period,
      is_period_closed: isPeriodClosed_(wsId, period),
      cards: {
        total_balance: balance.current_balance,
        income_this_month: monthSummary.total_in,
        expense_this_month: monthSummary.total_out,
        total_unpaid_invoices: unpaidTotal,
        unpaid_invoice_count: unpaidCount,
        pending_payment_verifications: pendingVerifyCount,
        pending_expense_approvals: pendingApprovalCount
      },
      cash_flow_monthly: cashFlowSeries,
      budget_comparison: budgetComparison,
      expense_by_category: expenseByCategory
    }
  };
}

/**
 * Laporan agregat seluruh kelas dan OSIS (khusus Super Admin).
 */
function handleDashboardAggregate_(req) {
  const auth = authenticateRequest_(req);
  requireSuperAdmin_(auth.user);

  const period = req.params.period ? requirePeriodStr_(req.params.period, 'period') : currentPeriodStr_();
  const workspaces = getSheetRows_(SHEETS.WORKSPACES).filter(w => parseBoolean_(w.is_active, true));
  const allTxs = getSheetRows_(SHEETS.TRANSACTIONS).filter(t => !parseBoolean_(t.is_deleted, false));
  const allInvoices = getSheetRows_(SHEETS.INVOICES);
  const allClosures = getSheetRows_(SHEETS.PERIOD_CLOSURES);

  let grandBalance = 0;
  let grandIn = 0;
  let grandOut = 0;
  let grandUnpaid = 0;
  let grandPendingApproval = 0;

  const perWorkspace = workspaces.map(w => {
    const wsId = String(w.id);
    const bal = calculateWorkspaceBalance_(wsId, allTxs);
    const mSum = calculatePeriodSummary_(wsId, period, allTxs);
    const unpaid = allInvoices
      .filter(inv => String(inv.workspace_id) === wsId && ['UNPAID', 'REJECTED'].indexOf(String(inv.status)) !== -1)
      .reduce((acc, inv) => acc + Math.round(parseNumber_(inv.amount, 0)), 0);
    const pendingVerify = allInvoices.filter(inv => String(inv.workspace_id) === wsId && String(inv.status) === 'PENDING').length;
    const isClosed = allClosures.some(c => String(c.workspace_id) === wsId && String(c.period) === period);

    grandBalance += bal.current_balance;
    grandIn += mSum.total_in;
    grandOut += mSum.total_out;
    grandUnpaid += unpaid;
    grandPendingApproval += mSum.pending_tx_count;

    return {
      workspace_id: wsId,
      name: String(w.name),
      type: String(w.type),
      academic_year: String(w.academic_year || ''),
      total_balance: bal.current_balance,
      income_this_month: mSum.total_in,
      expense_this_month: mSum.total_out,
      total_unpaid: unpaid,
      pending_payment_verifications: pendingVerify,
      pending_expense_approvals: mSum.pending_tx_count,
      is_period_closed: isClosed
    };
  });

  return {
    status: 200,
    data: {
      period: period,
      totals: {
        workspace_count: workspaces.length,
        grand_balance: grandBalance,
        grand_income_this_month: grandIn,
        grand_expense_this_month: grandOut,
        grand_unpaid: grandUnpaid,
        grand_pending_approvals: grandPendingApproval
      },
      workspaces: perWorkspace
    }
  };
}

function handleAuditLogsList_(req) {
  const auth = authenticateRequest_(req);
  const wsId = String(req.params.workspace_id || '').trim();

  if (String(auth.user.role) !== 'SUPER_ADMIN') {
    if (!wsId) throw createApiError_(403, 'FORBIDDEN', 'Parameter workspace_id wajib diisi untuk non-Super Admin.');
    requireWorkspaceAccess_(auth.user, wsId, ['ADVISOR', 'TREASURER']);
  }

  let logs = getSheetRows_(SHEETS.AUDIT_LOGS);
  if (wsId) logs = logs.filter(l => String(l.workspace_id) === wsId);
  if (req.params.user_id) logs = logs.filter(l => String(l.user_id) === String(req.params.user_id));
  if (req.params.action_filter) {
    const af = String(req.params.action_filter).trim().toUpperCase();
    logs = logs.filter(l => String(l.action).toUpperCase().indexOf(af) !== -1);
  }
  if (req.params.target_table) logs = logs.filter(l => String(l.target_table) === String(req.params.target_table));
  if (req.params.target_id) logs = logs.filter(l => String(l.target_id) === String(req.params.target_id));
  if (req.params.start_date) {
    const sd = String(req.params.start_date).trim();
    logs = logs.filter(l => String(l.created_at).substring(0, 10) >= sd);
  }
  if (req.params.end_date) {
    const ed = String(req.params.end_date).trim();
    logs = logs.filter(l => String(l.created_at).substring(0, 10) <= ed);
  }

  logs.sort((a, b) => String(b.created_at).localeCompare(String(a.created_at)));
  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const enriched = logs.map(l => {
    let parsedChanges = {};
    try {
      parsedChanges = JSON.parse(String(l.changes_json || '{}'));
    } catch (e) {
      parsedChanges = { raw: String(l.changes_json || '') };
    }
    const actor = usersMap[String(l.user_id)];
    return {
      id: String(l.id),
      workspace_id: String(l.workspace_id || ''),
      user_id: String(l.user_id),
      user_name: actor ? String(actor.name) : String(l.user_id),
      action: String(l.action),
      target_table: String(l.target_table),
      target_id: String(l.target_id),
      changes: parsedChanges,
      created_at: String(l.created_at)
    };
  });

  const paged = paginateArray_(enriched, req.params);
  return { status: 200, data: paged.items, meta: paged.meta };
}

function handleNotificationsList_(req) {
  const auth = authenticateRequest_(req);
  const unreadOnly = parseBoolean_(req.params.unread_only, false);
  const wsId = String(req.params.workspace_id || '').trim();

  let list = getSheetRows_(SHEETS.NOTIFICATIONS).filter(n => String(n.user_id) === String(auth.user.id));
  const unreadCount = list.filter(n => !parseBoolean_(n.is_read, false)).length;

  if (wsId) list = list.filter(n => String(n.workspace_id) === wsId);
  if (unreadOnly) list = list.filter(n => !parseBoolean_(n.is_read, false));

  list.sort((a, b) => String(b.created_at).localeCompare(String(a.created_at)));
  const formatted = list.map(n => ({
    id: String(n.id),
    workspace_id: String(n.workspace_id || ''),
    type: String(n.type),
    title: String(n.title),
    message: String(n.message),
    ref_table: String(n.ref_table || ''),
    ref_id: String(n.ref_id || ''),
    is_read: parseBoolean_(n.is_read, false),
    created_at: String(n.created_at)
  }));

  const paged = paginateArray_(formatted, req.params);
  return {
    status: 200,
    data: paged.items,
    meta: Object.assign({}, paged.meta, { unread_count: unreadCount })
  };
}

function handleNotificationsMarkRead_(req) {
  const auth = authenticateRequest_(req);
  const markAll = parseBoolean_(req.body.mark_all, false);
  const notifId = String(req.body.notification_id || req.body.id || '').trim();

  if (!markAll && !notifId) {
    throw createApiError_(400, 'VALIDATION_ERROR', 'Sertakan `notification_id` atau `mark_all: true`.');
  }

  return withScriptLock_(() => {
    const mine = getSheetRows_(SHEETS.NOTIFICATIONS).filter(n => String(n.user_id) === String(auth.user.id));
    if (markAll) {
      const updates = {};
      mine.forEach(n => {
        if (!parseBoolean_(n.is_read, false)) updates[String(n.id)] = { is_read: true };
      });
      const count = updateRowsBulk_(SHEETS.NOTIFICATIONS, updates);
      return { status: 200, message: `${count} notifikasi ditandai telah dibaca.`, data: { updated_count: count } };
    }

    const target = mine.find(n => String(n.id) === notifId);
    if (!target) throw createApiError_(404, 'NOT_FOUND', 'Notifikasi tidak ditemukan.');
    updateRowById_(SHEETS.NOTIFICATIONS, notifId, { is_read: true });
    return { status: 200, message: 'Notifikasi ditandai telah dibaca.', data: { updated_count: 1 } };
  });
}

function handlePeriodsList_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.params.workspace_id, 'workspace_id');
  requireWorkspaceAccess_(auth.user, wsId);

  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const rows = getSheetRows_(SHEETS.PERIOD_CLOSURES)
    .filter(p => String(p.workspace_id) === wsId)
    .sort((a, b) => String(b.period).localeCompare(String(a.period)))
    .map(p => ({
      id: String(p.id),
      workspace_id: String(p.workspace_id),
      period: String(p.period),
      opening_balance: Math.round(parseNumber_(p.opening_balance, 0)),
      total_in: Math.round(parseNumber_(p.total_in, 0)),
      total_out: Math.round(parseNumber_(p.total_out, 0)),
      closing_balance: Math.round(parseNumber_(p.closing_balance, 0)),
      unpaid_count: Math.round(parseNumber_(p.unpaid_count, 0)),
      unpaid_total: Math.round(parseNumber_(p.unpaid_total, 0)),
      pending_tx_count: Math.round(parseNumber_(p.pending_tx_count, 0)),
      report_pdf_url: String(p.report_pdf_url || ''),
      closed_by: String(p.closed_by || ''),
      closed_by_name: usersMap[String(p.closed_by)] ? String(usersMap[String(p.closed_by)].name) : '',
      closed_at: String(p.closed_at || '')
    }));

  return { status: 200, data: rows };
}

/**
 * Alur Tutup Buku Bulanan (Audit):
 * 1. Hitung Saldo Awal, Total Masuk, Total Keluar, Saldo Akhir, dan daftar tunggakan.
 * 2. Kunci seluruh transaksi pada periode tersebut (`is_locked = true`).
 * 3. Hasilkan laporan PDF bulanan lengkap dengan kop sekolah, tanda tangan, dan thumbnail struk.
 * 4. Catat di `period_closures`, tulis Audit Log, dan umumkan ke seluruh anggota aktif.
 */
function handlePeriodsClose_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.body.workspace_id, 'workspace_id');
  const access = requireWorkspaceAccess_(auth.user, wsId, ['SUPER_ADMIN', 'TREASURER', 'ADVISOR']);
  const period = requirePeriodStr_(req.body.period, 'period');
  const includeThumbnails = req.body.include_thumbnails !== undefined
    ? parseBoolean_(req.body.include_thumbnails, true)
    : true;

  return withScriptLock_(() => {
    if (isPeriodClosed_(wsId, period)) {
      throw createApiError_(409, 'ALREADY_CLOSED', `Periode ${period} pada workspace ini sudah ditutup buku.`);
    }

    const allTxs = getSheetRows_(SHEETS.TRANSACTIONS).filter(
      t => String(t.workspace_id) === wsId && !parseBoolean_(t.is_deleted, false)
    );
    const summary = calculatePeriodSummary_(wsId, period, allTxs);
    const endOfPeriod = getPeriodEndDate_(period);

    const allInvoices = getSheetRows_(SHEETS.INVOICES).filter(inv => String(inv.workspace_id) === wsId);
    const unpaidInvoices = allInvoices.filter(
      inv =>
        String(inv.status) !== 'PAID' &&
        (String(inv.due_date) <= endOfPeriod || derivePeriod_(inv.due_date, inv.period) <= period)
    );
    const unpaidTotal = unpaidInvoices.reduce((acc, inv) => acc + Math.round(parseNumber_(inv.amount, 0)), 0);

    const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
    const budgetsMap = buildLookupMap_(getSheetRows_(SHEETS.BUDGETS), 'id');
    const members = getSheetRows_(SHEETS.WORKSPACE_MEMBERS).filter(
      m => String(m.workspace_id) === wsId && parseBoolean_(m.is_active, true)
    );

    const advisorMember = members.find(m => String(m.member_role) === 'ADVISOR');
    const treasurerMember = members.find(m => String(m.member_role) === 'TREASURER');
    const settings = getSettingsMap_();

    // Generate Laporan PDF Bulanan ke Google Drive
    const pdfFile = generateMonthlyReportPdf_({
      workspace: access.workspace,
      title: `LAPORAN TUTUP BUKU BULANAN`,
      periodLabel: period,
      periodFolder: period,
      openingBalance: summary.opening_balance,
      totalIn: summary.total_in,
      totalOut: summary.total_out,
      closingBalance: summary.closing_balance,
      transactions: summary.transactions,
      unpaidInvoices: unpaidInvoices,
      usersMap: usersMap,
      budgetsMap: budgetsMap,
      settings: settings,
      treasurerName: treasurerMember && usersMap[treasurerMember.user_id] ? usersMap[treasurerMember.user_id].name : auth.user.name,
      advisorName: advisorMember && usersMap[advisorMember.user_id] ? usersMap[advisorMember.user_id].name : '',
      includeThumbnails: includeThumbnails
    });

    // Kunci seluruh transaksi pada bulan yang ditutup
    const lockUpdates = {};
    summary.transactions.forEach(t => {
      lockUpdates[String(t.id)] = { is_locked: true };
    });
    const lockedCount = updateRowsBulk_(SHEETS.TRANSACTIONS, lockUpdates);

    const closureRecord = {
      id: generateId_('CLS'),
      workspace_id: wsId,
      period: period,
      opening_balance: summary.opening_balance,
      total_in: summary.total_in,
      total_out: summary.total_out,
      closing_balance: summary.closing_balance,
      unpaid_count: unpaidInvoices.length,
      unpaid_total: unpaidTotal,
      pending_tx_count: summary.pending_tx_count,
      report_pdf_url: pdfFile.url,
      report_file_id: pdfFile.file_id,
      closed_by: auth.user.id,
      closed_at: nowIso_()
    };
    appendRowObject_(SHEETS.PERIOD_CLOSURES, closureRecord);

    // Umumkan laporan bulanan siap dilihat kepada seluruh anggota aktif workspace
    const notifs = members.map(m => ({
      user_id: String(m.user_id),
      workspace_id: wsId,
      type: 'PERIOD_CLOSED',
      title: `Laporan Bulanan ${period} Siap Dilihat`,
      message: `Tutup buku periode ${period} (${access.workspace.name}) selesai. Saldo akhir: ${formatRupiah_(summary.closing_balance)}.`,
      ref_table: SHEETS.PERIOD_CLOSURES,
      ref_id: closureRecord.id
    }));
    if (notifs.length > 0) createNotificationsBulk_(notifs);

    writeAuditLog_(
      auth.user.id,
      'CLOSE_PERIOD',
      SHEETS.PERIOD_CLOSURES,
      closureRecord.id,
      {
        period: period,
        locked_transactions: lockedCount,
        opening_balance: summary.opening_balance,
        total_in: summary.total_in,
        total_out: summary.total_out,
        closing_balance: summary.closing_balance,
        unpaid_count: unpaidInvoices.length,
        report_pdf_url: pdfFile.url
      },
      wsId
    );

    return {
      status: 201,
      message: `Tutup buku periode ${period} selesai. ${lockedCount} transaksi telah dikunci dan laporan PDF tersedia.`,
      data: Object.assign({}, closureRecord, {
        locked_transaction_count: lockedCount,
        report_pdf_download_url: pdfFile.download_url
      })
    };
  });
}

function handleReportsExportPdf_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.params.workspace_id, 'workspace_id');
  const access = requireWorkspaceAccess_(auth.user, wsId, ['SUPER_ADMIN', 'ADVISOR', 'TREASURER']);
  const period = req.params.period ? requirePeriodStr_(req.params.period, 'period') : currentPeriodStr_();
  const regenerate = parseBoolean_(req.params.regenerate, false);
  const includeThumbnails = req.params.include_thumbnails !== undefined
    ? parseBoolean_(req.params.include_thumbnails, true)
    : true;

  // Gunakan arsip PDF bila periode sudah ditutup dan tidak meminta regenerate
  if (!regenerate) {
    const closure = getSheetRows_(SHEETS.PERIOD_CLOSURES).find(
      c => String(c.workspace_id) === wsId && String(c.period) === period
    );
    if (closure && closure.report_pdf_url) {
      return {
        status: 200,
        message: 'Menggunakan arsip PDF laporan tutup buku.',
        data: {
          from_archive: true,
          period: period,
          file_id: String(closure.report_file_id || ''),
          url: String(closure.report_pdf_url),
          download_url: closure.report_file_id
            ? `https://drive.google.com/uc?export=download&id=${closure.report_file_id}`
            : String(closure.report_pdf_url)
        }
      };
    }
  }

  const allTxs = getSheetRows_(SHEETS.TRANSACTIONS).filter(
    t => String(t.workspace_id) === wsId && !parseBoolean_(t.is_deleted, false)
  );
  const summary = calculatePeriodSummary_(wsId, period, allTxs);
  const endOfPeriod = getPeriodEndDate_(period);
  const unpaidInvoices = getSheetRows_(SHEETS.INVOICES).filter(
    inv =>
      String(inv.workspace_id) === wsId &&
      String(inv.status) !== 'PAID' &&
      (String(inv.due_date) <= endOfPeriod || derivePeriod_(inv.due_date, inv.period) <= period)
  );

  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const budgetsMap = buildLookupMap_(getSheetRows_(SHEETS.BUDGETS), 'id');
  const members = getSheetRows_(SHEETS.WORKSPACE_MEMBERS).filter(
    m => String(m.workspace_id) === wsId && parseBoolean_(m.is_active, true)
  );
  const advisorMember = members.find(m => String(m.member_role) === 'ADVISOR');
  const treasurerMember = members.find(m => String(m.member_role) === 'TREASURER');
  const settings = getSettingsMap_();

  const pdfFile = generateMonthlyReportPdf_({
    workspace: access.workspace,
    title: 'LAPORAN KEUANGAN KAS BULANAN',
    periodLabel: period,
    periodFolder: period,
    openingBalance: summary.opening_balance,
    totalIn: summary.total_in,
    totalOut: summary.total_out,
    closingBalance: summary.closing_balance,
    transactions: summary.transactions,
    unpaidInvoices: unpaidInvoices,
    usersMap: usersMap,
    budgetsMap: budgetsMap,
    settings: settings,
    treasurerName: treasurerMember && usersMap[treasurerMember.user_id] ? usersMap[treasurerMember.user_id].name : auth.user.name,
    advisorName: advisorMember && usersMap[advisorMember.user_id] ? usersMap[advisorMember.user_id].name : '',
    includeThumbnails: includeThumbnails
  });

  return {
    status: 200,
    message: 'Laporan PDF berhasil dibuat di Google Drive.',
    data: Object.assign({ from_archive: false, period: period }, pdfFile)
  };
}

function handleReportsExportCsv_(req) {
  const auth = authenticateRequest_(req);
  const wsId = requireNonEmptyString_(req.params.workspace_id, 'workspace_id');
  const access = requireWorkspaceAccess_(auth.user, wsId, ['SUPER_ADMIN', 'ADVISOR', 'TREASURER']);
  const exportType = String(req.params.type || 'transactions').trim().toLowerCase();
  const period = req.params.period ? requirePeriodStr_(req.params.period, 'period') : '';
  const saveToDrive = parseBoolean_(req.params.save_to_drive, false);

  const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');
  const budgetsMap = buildLookupMap_(getSheetRows_(SHEETS.BUDGETS), 'id');

  let headers = [];
  let rows = [];
  let filePrefix = 'Ekspor';

  if (exportType === 'transactions') {
    filePrefix = 'Transaksi';
    let txs = getSheetRows_(SHEETS.TRANSACTIONS).filter(
      t => String(t.workspace_id) === wsId && !parseBoolean_(t.is_deleted, false)
    );
    if (period) txs = txs.filter(t => derivePeriod_(t.transaction_date || t.created_at, t.period) === period);
    headers = [
      { key: 'id', label: 'ID Transaksi' },
      { key: 'transaction_date', label: 'Tanggal' },
      { key: 'period', label: 'Periode' },
      { key: 'type', label: 'Tipe' },
      { key: 'category', label: 'Kategori' },
      { key: 'budget_title', label: 'Pos Anggaran' },
      { key: 'amount', label: 'Nominal' },
      { key: 'status', label: 'Status' },
      { key: 'description', label: 'Keterangan' },
      { key: 'created_by_name', label: 'Dicatat Oleh' },
      { key: 'approved_by_name', label: 'Disetujui Oleh' },
      { key: 'receipt_url', label: 'URL Bukti' },
      { key: 'is_locked', label: 'Terkunci' }
    ];
    rows = txs.map(t => formatTransaction_(t, usersMap, budgetsMap));
  } else if (exportType === 'invoices' || exportType === 'unpaid') {
    filePrefix = exportType === 'unpaid' ? 'Tunggakan' : 'Tagihan';
    let invs = getSheetRows_(SHEETS.INVOICES).filter(inv => String(inv.workspace_id) === wsId);
    if (exportType === 'unpaid') {
      invs = invs.filter(inv => String(inv.status) !== 'PAID');
    }
    if (period) invs = invs.filter(inv => derivePeriod_(inv.due_date, inv.period) === period);
    headers = [
      { key: 'id', label: 'ID Tagihan' },
      { key: 'user_name', label: 'Nama Siswa' },
      { key: 'user_nis', label: 'NIS/Email' },
      { key: 'title', label: 'Judul Tagihan' },
      { key: 'billing_type', label: 'Jenis' },
      { key: 'amount', label: 'Nominal' },
      { key: 'due_date', label: 'Jatuh Tempo' },
      { key: 'status', label: 'Status' },
      { key: 'payment_method', label: 'Metode' },
      { key: 'receipt_no', label: 'No Kuitansi' },
      { key: 'paid_at', label: 'Tanggal Lunas' },
      { key: 'discount_note', label: 'Catatan Keringanan' }
    ];
    rows = invs.map(inv => formatInvoice_(inv, usersMap, budgetsMap));
  } else {
    throw createApiError_(400, 'VALIDATION_ERROR', "Parameter `type` harus salah satu dari: 'transactions', 'invoices', 'unpaid'.");
  }

  const csvContent = buildCsvString_(headers, rows);
  const fileName = sanitizeFileName_(`${filePrefix}_${access.workspace.name}_${period || 'semua'}.csv`);
  const responseData = {
    file_name: fileName,
    row_count: rows.length,
    csv_content: csvContent
  };

  if (saveToDrive) {
    const blob = Utilities.newBlob(csvContent, 'text/csv;charset=utf-8', fileName);
    const saved = saveBlobToDrive_(blob, 'ekspor_csv', wsId, period || 'all');
    responseData.drive_file = saved;
  }

  return { status: 200, message: 'Ekspor CSV berhasil dibuat.', data: responseData };
}

// ============================================================================
// 15. FUNGSI SETUP EDITOR & TIME-DRIVEN TRIGGER (AUTO-REMINDER H-1 & H-0)
// ============================================================================

/**
 * Jalankan fungsi ini SEKALI secara manual dari editor Google Apps Script
 * untuk menginisialisasi seluruh sheet, header, format kolom, settings default,
 * dan folder root Google Drive.
 */
function setupSystem() {
  return withScriptLock_(() => {
    const dbInfo = ensureDatabaseSetup_();
    const rootFolder = getOrCreateRootFolder_();
    const result = Object.assign({}, dbInfo, {
      drive_root_folder_id: rootFolder.getId(),
      drive_root_folder_name: rootFolder.getName()
    });
    console.log('Setup sistem selesai:', JSON.stringify(result));
    return result;
  });
}

/**
 * Membuat akun Super Admin pertama dari Script Properties:
 * INITIAL_ADMIN_NAME, INITIAL_ADMIN_EMAIL_NIS, INITIAL_ADMIN_PASSWORD,
 * (opsional) INITIAL_ADMIN_EMAIL, INITIAL_ADMIN_PHONE.
 *
 * Atau dapat dipanggil dari editor dengan parameter eksplisit.
 */
function createInitialSuperAdmin(nameArg, emailNisArg, passwordArg, emailArg, phoneArg) {
  const props = PropertiesService.getScriptProperties();
  const name = nameArg || props.getProperty(CONFIG.PROP_KEYS.INITIAL_ADMIN_NAME);
  const emailNis = emailNisArg || props.getProperty(CONFIG.PROP_KEYS.INITIAL_ADMIN_EMAIL_NIS);
  const password = passwordArg || props.getProperty(CONFIG.PROP_KEYS.INITIAL_ADMIN_PASSWORD);
  const email = emailArg || props.getProperty(CONFIG.PROP_KEYS.INITIAL_ADMIN_EMAIL) || '';
  const phone = phoneArg || props.getProperty(CONFIG.PROP_KEYS.INITIAL_ADMIN_PHONE) || '';

  if (!name || !emailNis || !password) {
    throw new Error(
      'Set Script Properties INITIAL_ADMIN_NAME, INITIAL_ADMIN_EMAIL_NIS, dan INITIAL_ADMIN_PASSWORD terlebih dahulu, atau kirim sebagai argumen fungsi.'
    );
  }

  ensureDatabaseSetup_();
  const res = createUserInternal_(
    { name: name, email_nis: emailNis, password: password, email: email, phone: phone },
    'SUPER_ADMIN',
    'SCRIPT_INIT'
  );
  console.log('Super Admin awal berhasil dibuat:', JSON.stringify(res.data));
  return res.data;
}

/**
 * Memasang Time-Driven Trigger harian (setiap pukul 07:00 WIB) untuk pengingat tagihan H-1 dan H-0.
 */
function setupDailyReminderTrigger() {
  removeDailyReminderTrigger();
  ScriptApp.newTrigger('runDailyInvoiceReminders')
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .inTimezone(CONFIG.TIMEZONE)
    .create();
  console.log('Trigger harian runDailyInvoiceReminders berhasil dipasang (07:00 WIB).');
}

/**
 * Menghapus trigger harian runDailyInvoiceReminders yang sudah ada.
 */
function removeDailyReminderTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  triggers.forEach(tr => {
    if (tr.getHandlerFunction() === 'runDailyInvoiceReminders') {
      ScriptApp.deleteTrigger(tr);
      removed++;
    }
  });
  console.log(`Trigger dihapus: ${removed}`);
}

/**
 * Job terjadwal harian: mengirim notifikasi pengingat H-1 dan jatuh tempo (H-0)
 * untuk seluruh tagihan berstatus UNPAID atau REJECTED tanpa duplikasi di hari yang sama.
 */
function runDailyInvoiceReminders() {
  return withScriptLock_(() => {
    const today = todayDateStr_();
    const tomorrow = addDaysToDateStr_(today, 1);

    const settings = getSettingsMap_();
    const emailEnabled = parseBoolean_(settings.enable_email_reminders, true);
    const invoices = getSheetRows_(SHEETS.INVOICES);
    const workspacesMap = buildLookupMap_(getSheetRows_(SHEETS.WORKSPACES), 'id');
    const usersMap = buildLookupMap_(getSheetRows_(SHEETS.USERS), 'id');

    // Cegah duplikasi pengingat untuk tagihan & tipe yang sama pada hari ini
    const sentToday = {};
    getSheetRows_(SHEETS.NOTIFICATIONS).forEach(n => {
      if (String(n.created_at).substring(0, 10) === today && String(n.ref_table) === SHEETS.INVOICES) {
        sentToday[`${n.ref_id}|${n.type}`] = true;
      }
    });

    const newNotifs = [];
    let emailedCount = 0;

    invoices.forEach(inv => {
      const status = String(inv.status);
      if (status !== 'UNPAID' && status !== 'REJECTED') return;

      const dueDate = String(inv.due_date || '');
      let type = '';
      let label = '';
      if (dueDate === tomorrow) {
        type = 'INVOICE_REMINDER_H1';
        label = 'Pengingat H-1 Jatuh Tempo';
      } else if (dueDate === today) {
        type = 'INVOICE_REMINDER_DUE';
        label = 'Tagihan Jatuh Tempo Hari Ini';
      } else {
        return;
      }

      const dedupKey = `${inv.id}|${type}`;
      if (sentToday[dedupKey]) return;

      const ws = workspacesMap[inv.workspace_id];
      const stu = usersMap[inv.user_id];
      const wsName = ws ? ws.name : '';
      const msg = `Tagihan "${inv.title}" (${wsName}) sebesar ${formatRupiah_(inv.amount)} jatuh tempo pada ${dueDate}. Segera lakukan pembayaran dan unggah bukti bayar.`;

      newNotifs.push({
        user_id: String(inv.user_id),
        workspace_id: String(inv.workspace_id),
        type: type,
        title: `${label}: ${inv.title}`,
        message: msg,
        ref_table: SHEETS.INVOICES,
        ref_id: String(inv.id)
      });
      sentToday[dedupKey] = true;

      if (emailEnabled && stu && isValidEmail_(stu.email)) {
        if (sendEmailSafe_(stu.email, `[${label}] ${inv.title} - ${wsName}`, `Halo ${stu.name},\n\n${msg}\n\nTerima kasih.`)) {
          emailedCount++;
        }
      }
    });

    if (newNotifs.length > 0) {
      createNotificationsBulk_(newNotifs);
      writeAuditLog_('SYSTEM', 'DAILY_INVOICE_REMINDERS', SHEETS.INVOICES, today, {
        notifications_created: newNotifs.length,
        emails_sent: emailedCount
      }, '');
    }

    console.log(`Reminder harian selesai: ${newNotifs.length} notifikasi, ${emailedCount} email.`);
    return { notifications_created: newNotifs.length, emails_sent: emailedCount };
  });
}
