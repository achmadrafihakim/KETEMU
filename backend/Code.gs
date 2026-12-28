const CONFIG = Object.freeze({
  FIXED_SPREADSHEET_ID: "1LAdlrYG9MTXEP8ozcxrh_rBArF80Pvl-TbLWkPZus6Y",
  SPREADSHEET_PROP_KEY: "KETEMU_SPREADSHEET_ID",
  DRIVE_FOLDER_PROP_KEY: "KETEMU_DRIVE_FOLDER_ID",
  SYSTEM_PEPPER_PROP_KEY: "KETEMU_SYSTEM_PEPPER",
  DATABASE_NAME: "salinan_KETEMU_DATABASE",
  DRIVE_FOLDER_NAME: "KETEMU_UPLOADS_PRIVATE",
  TIMEZONE: "Asia/Jakarta",
  SESSION_TTL_HOURS: 24,
  MAX_LOGIN_ATTEMPTS: 5,
  LOCKOUT_MINUTES: 15,
  MAX_FILE_BYTES: 3 * 1024 * 1024, // 3 MB
  ALLOWED_IMAGE_MIMES: ["image/jpeg", "image/png", "image/webp"]
});

const RETURNED_STATUSES_ = Object.freeze([
  "SERAH_TERIMA_SELESAI",
  "SELESAI",
  "SELESAI_DITERIMA",
  "DITERIMA_PEMILIK",
  "DIKEMBALIKAN",
  "COMPLETED",
  "RETURNED"
]);

const SCHEMAS = Object.freeze({
  Users: [
    "user_id", "full_name", "email", "phone_encrypted",
    "password_hash", "password_salt", "role", "region_id",
    "status", "failed_attempts", "locked_until", "created_at", "updated_at"
  ],
  Sessions: [
    "token_hash", "user_id", "role", "expires_at", "created_at", "user_agent"
  ],
  LostReports: [
    "lost_id", "user_id", "title", "category_id", "color", "brand",
    "public_description", "private_item_details", "photo_file_id",
    "lost_date", "lost_time", "city", "district", "approximate_location",
    "latitude_approx", "longitude_approx", "status", "is_demo", "created_at", "updated_at"
  ],
  FoundReports: [
    "found_id", "finder_id", "title", "category_id", "color", "brand",
    "public_description", "private_item_details", "verification_questions",
    "photo_file_id", "found_date", "found_time", "city", "district",
    "approximate_location", "latitude_approx", "longitude_approx",
    "secure_storage_location", "status", "is_demo", "created_at", "updated_at"
  ],
  Categories: [
    "category_id", "name", "slug", "icon", "is_active"
  ],
  Regions: [
    "region_id", "province", "city", "district", "lat_center", "lng_center", "is_active"
  ],
  Claims: [
    "claim_id", "lost_id", "found_id", "claimant_id", "claimant_phone",
    "verification_answers", "supporting_file_id", "claim_status",
    "reviewed_by", "review_notes_private", "created_at", "updated_at"
  ],
  Matches: [
    "match_id", "lost_id", "found_id", "match_score", "match_reasons", "status", "created_at"
  ],
  Officers: [
    "officer_id", "user_id", "badge_number", "assigned_city",
    "assigned_location", "is_active", "created_at"
  ],
  Assignments: [
    "assignment_id", "claim_id", "found_id", "officer_id", "assigned_by", "status", "created_at"
  ],
  Notifications: [
    "notification_id", "user_id", "title", "message",
    "notification_type", "reference_id", "is_read", "created_at"
  ],
  HandoverRecords: [
    "handover_id", "claim_id", "officer_id", "meeting_point_public",
    "scheduled_at", "handover_token", "finder_confirmed", "claimant_confirmed",
    "officer_confirmed", "proof_file_id", "handover_status", "created_at"
  ],
  AbuseReports: [
    "abuse_id", "reporter_id", "target_type", "target_id",
    "reason_category", "details", "status", "resolved_by", "created_at"
  ],
  AccessLogs: [
    "log_id", "actor_id", "actor_role", "action",
    "target_resource", "target_id", "timestamp"
  ],
  Settings: [
    "setting_key", "setting_value", "updated_by", "updated_at"
  ],
  Complete: [
    "id", "report_type", "title", "category_id",
    "city", "approximate_location", "status", "completed_at", "completed_by"
  ],
  ChatMessages: [
    "message_id", "thread_id", "report_id", "sender_id", "sender_name",
    "recipient_id", "recipient_name", "message_text", "is_read", "created_at"
  ]
});

function nowJakartaIso_() {
  const tz = (typeof CONFIG !== "undefined" && CONFIG.TIMEZONE)
    ? CONFIG.TIMEZONE
    : (Session.getScriptTimeZone() || "Asia/Jakarta");
  return Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss+07:00");
}

function jakartaOffsetIsoFromMs_(ms) {
  const tz = (typeof CONFIG !== "undefined" && CONFIG.TIMEZONE)
    ? CONFIG.TIMEZONE
    : (Session.getScriptTimeZone() || "Asia/Jakarta");
  return Utilities.formatDate(new Date(ms), tz, "yyyy-MM-dd'T'HH:mm:ss+07:00");
}

// ============================================================================
// 1. INITIALIZATION, CONFIGURATION & SEEDING
// ============================================================================

function initializeDatabase() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(CONFIG.SPREADSHEET_PROP_KEY, CONFIG.FIXED_SPREADSHEET_ID);

  const ss = SpreadsheetApp.openById(CONFIG.FIXED_SPREADSHEET_ID);

  if (!props.getProperty(CONFIG.SYSTEM_PEPPER_PROP_KEY)) {
    props.setProperty(
      CONFIG.SYSTEM_PEPPER_PROP_KEY,
      Utilities.getUuid() + "-" + Utilities.getUuid()
    );
  }

  let folderId = props.getProperty(CONFIG.DRIVE_FOLDER_PROP_KEY);
  let folder = null;
  if (folderId) {
    try {
      folder = DriveApp.getFolderById(folderId);
    } catch (err) {
      folder = null;
    }
  }

  if (!folder) {
    const existingFolders = DriveApp.getFoldersByName(CONFIG.DRIVE_FOLDER_NAME);
    if (existingFolders.hasNext()) {
      folder = existingFolders.next();
    } else {
      folder = DriveApp.createFolder(CONFIG.DRIVE_FOLDER_NAME);
    }
    folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    folderId = folder.getId();
    props.setProperty(CONFIG.DRIVE_FOLDER_PROP_KEY, folderId);
  }

  Object.keys(SCHEMAS).forEach(function (sheetName) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    const headers = SCHEMAS[sheetName];
    const currentHeaders = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    const headerMismatch = headers.some(function (h, idx) {
      return currentHeaders[idx] !== h;
    });

    if (headerMismatch) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight("bold")
        .setBackground("#245B45")
        .setFontColor("#FFFFFF");
      sheet.setFrozenRows(1);
    }
  });

  const defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  setupConfiguration_(ss, CONFIG.FIXED_SPREADSHEET_ID, folderId);
  seedCategories_(ss);
  seedRegions_(ss);
  seedDefaultAccountsAndDemo_(ss);

  Logger.log("Berhasil terhubung ke Spreadsheet: " + ss.getName() + " (" + ss.getId() + ")");
  return {
    spreadsheet_id: ss.getId(),
    spreadsheet_name: ss.getName(),
    drive_folder_id: folderId
  };
}

function setupConfiguration(session) {
  requireRole_(session, ["ADMIN"]);
  const ss = getDb_();
  const props = PropertiesService.getScriptProperties();
  return setupConfiguration_(
    ss,
    CONFIG.FIXED_SPREADSHEET_ID,
    props.getProperty(CONFIG.DRIVE_FOLDER_PROP_KEY),
    session.user_id
  );
}

function setupConfiguration_(ss, ssId, folderId, actorId) {
  const settingsSheet = ss.getSheetByName("Settings");
  const now = nowJakartaIso_();
  const defaults = [
    ["PLATFORM_NAME", "KETEMU", actorId || "SYSTEM", now],
    ["LAUNCH_REGION", "DKI Jakarta", actorId || "SYSTEM", now],
    ["SPREADSHEET_ID", ssId || CONFIG.FIXED_SPREADSHEET_ID, actorId || "SYSTEM", now],
    ["PRIVATE_DRIVE_FOLDER_ID", folderId || "", actorId || "SYSTEM", now],
    ["MAX_UPLOAD_MB", String(CONFIG.MAX_FILE_BYTES / (1024 * 1024)), actorId || "SYSTEM", now],
    ["SESSION_TTL_HOURS", String(CONFIG.SESSION_TTL_HOURS), actorId || "SYSTEM", now],
    ["DEFAULT_MEETING_POINT", "Pos Keamanan / Layanan Pelanggan Lokasi Terdekat", actorId || "SYSTEM", now],
    ["MIN_SMART_MATCH_SCORE", "60", actorId || "SYSTEM", now],
    ["REQUIRE_ADMIN_APPROVAL", "true", actorId || "SYSTEM", now],
    ["REQUIRE_CLAIM_PHONE", "true", actorId || "SYSTEM", now]
  ];

  const existing = getSheetObjects_(settingsSheet);
  const existingKeys = new Set(existing.map(function (s) { return s.setting_key; }));
  defaults.forEach(function (row) {
    if (!existingKeys.has(row[0])) {
      settingsSheet.appendRow(row);
    }
  });

  return { configured: true, updated_at: now };
}

function seedCategories_(ss) {
  const catSheet = ss.getSheetByName("Categories");
  if (catSheet.getLastRow() > 1) return;

  const categories = [
    ["CAT-01", "Dompet dan uang", "dompet-uang", "fa-wallet", true],
    ["CAT-02", "Smartphone", "smartphone", "fa-mobile-screen-button", true],
    ["CAT-03", "Laptop dan elektronik", "laptop-elektronik", "fa-laptop", true],
    ["CAT-04", "Tas dan koper", "tas-koper", "fa-briefcase", true],
    ["CAT-05", "Kartu identitas", "kartu-identitas", "fa-id-card", true],
    ["CAT-06", "Dokumen", "dokumen", "fa-file-lines", true],
    ["CAT-07", "Kunci kendaraan", "kunci-kendaraan", "fa-key", true],
    ["CAT-08", "Perhiasan", "perhiasan", "fa-gem", true],
    ["CAT-09", "Aksesori", "aksesori", "fa-glasses", true],
    ["CAT-10", "Pakaian", "pakaian", "fa-shirt", true],
    ["CAT-11", "Barang lainnya", "barang-lainnya", "fa-box-open", true]
  ];
  catSheet.getRange(2, 1, categories.length, SCHEMAS.Categories.length).setValues(categories);
}

function seedRegions_(ss) {
  const regSheet = ss.getSheetByName("Regions");
  if (regSheet.getLastRow() > 1) return;

  const regions = [
    ["REG-JKT-PUS", "DKI Jakarta", "Jakarta Pusat", "Gambir / Menteng / Tanah Abang / Kemayoran", -6.186486, 106.834091, true],
    ["REG-JKT-UTR", "DKI Jakarta", "Jakarta Utara", "Kelapa Gading / Tanjung Priok / Penjaringan", -6.138414, 106.863956, true],
    ["REG-JKT-BRT", "DKI Jakarta", "Jakarta Barat", "Grogol Petamburan / Kebon Jeruk / Kembangan", -6.167431, 106.763724, true],
    ["REG-JKT-SLT", "DKI Jakarta", "Jakarta Selatan", "Kebayoran Baru / Setiabudi / Tebet / Pasar Minggu", -6.261493, 106.810600, true],
    ["REG-JKT-TMR", "DKI Jakarta", "Jakarta Timur", "Jatinegara / Cakung / Matraman / Kramat Jati", -6.225014, 106.900447, true],
    ["REG-JKT-KPS", "DKI Jakarta", "Kabupaten Administrasi Kepulauan Seribu", "Kepulauan Seribu Utara / Selatan", -5.798527, 106.498119, true]
  ];
  regSheet.getRange(2, 1, regions.length, SCHEMAS.Regions.length).setValues(regions);
}

function seedDefaultAccountsAndDemo_(ss) {
  const now = nowJakartaIso_();
  const userSheet = ss.getSheetByName("Users");

  if (userSheet.getLastRow() <= 1) {
    const adminSalt = generateSalt_();
    const adminHash = hashPassword_("KetemuAdmin#2026!", adminSalt);
    const officerSalt = generateSalt_();
    const officerHash = hashPassword_("KetemuPetugas#2026!", officerSalt);

    userSheet.getRange(2, 1, 2, SCHEMAS.Users.length).setValues([
      [
        "USR-ADMIN-01", "Administrator KETEMU", "admin@ketemu.id", "081200000001",
        adminHash, adminSalt, "ADMIN", "REG-JKT-PUS", "ACTIVE", 0, "", now, now
      ],
      [
        "USR-PTG-01", "Petugas Pos MRT Bundaran HI", "petugas.hi@ketemu.id", "081200000002",
        officerHash, officerSalt, "PETUGAS", "REG-JKT-PUS", "ACTIVE", 0, "", now, now
      ]
    ]);
  }

  const officerSheet = ss.getSheetByName("Officers");
  if (officerSheet.getLastRow() <= 1) {
    officerSheet.appendRow([
      "OFC-01", "USR-PTG-01", "PTG-JKT-001", "Jakarta Pusat",
      "Pos Keamanan & Layanan Pelanggan Bundaran HI", true, now
    ]);
  }

  const foundSheet = ss.getSheetByName("FoundReports");
  if (foundSheet.getLastRow() <= 1) {
    const demoFound = [
      [
        "FND-DEMO-001", "USR-PTG-01", "[DEMO] Dompet Kulit Hitam Ditemukan di Area Monas",
        "CAT-01", "Hitam", "Eiger",
        "Ditemukan dompet lipat kulit berwarna hitam di sekitar pintu masuk Silang Monas Barat Daya.",
        "Berisi kartu ATM BCA atas nama inisial R.P., STNK motor Honda Beat, dan uang tunai Rp 150.000.",
        "Sebutkan 4 digit terakhir kartu bank atau nomor plat kendaraan di dalam dompet?",
        "", "2026-11-28", "14:30", "Jakarta Pusat", "Gambir",
        "Area Taman Silang Monas Barat Daya, Jakarta Pusat", -6.176655, 106.824964,
        "Pos Keamanan Pintu Barat Daya Monas - Loker B2", "TERVERIFIKASI", true, now, now
      ],
      [
        "FND-DEMO-002", "USR-PTG-01", "[DEMO] Tumbler Stainless Putih Tertinggal di Stasiun Sudirman",
        "CAT-09", "Putih", "Corkcicle",
        "Tumbler ukuran 16oz warna putih doff ditemukan di bangku peron 1 Stasiun KRL Sudirman.",
        "Terdapat stiker kecil komunitas lari di bagian bawah botol dan goresan halus di tutup.",
        "Stiker apa yang menempel di bagian bawah tumbler?",
        "", "2026-11-29", "08:45", "Jakarta Pusat", "Tanah Abang",
        "Area Peron Stasiun Sudirman, Jakarta Pusat", -6.202367, 106.823532,
        "Ruang Kepala Stasiun Sudirman - Lemari Barang Temuan", "TERVERIFIKASI", true, now, now
      ],
      [
        "FND-DEMO-003", "USR-PTG-01", "[DEMO] Kunci Motor Keyless Honda Ditemukan di Taman Suropati",
        "CAT-07", "Hitam", "Honda",
        "Satu set remote keyless motor Honda dengan gantungan kulit cokelat ditemukan di jalur jogging.",
        "Nomor seri tag darurat pada gantungan kunci: K-88412, disertai kunci gembok cakram.",
        "Apa warna gantungan kulit dan kunci tambahan yang terpasang?",
        "", "2026-11-30", "17:15", "Jakarta Pusat", "Menteng",
        "Area Taman Suropati, Menteng, Jakarta Pusat", -6.199374, 106.832619,
        "Pos Pamdal Taman Suropati", "TERVERIFIKASI", true, now, now
      ],
      [
        "FND-DEMO-004", "USR-PTG-01", "[DEMO] Tas Ransel Abu-abu Tertinggal di Area Mall Kota Kasablanka",
        "CAT-04", "Abu-abu", "Bodypack",
        "Tas ransel warna abu-abu ditemukan di area tempat duduk umum lantai LG pusat perbelanjaan.",
        "Terdapat buku catatan kerja bersampul biru tua, charger USB-C 65W, dan pouch kabel.",
        "Apa isi di dalam kompartemen utama dan warna buku catatan yang ada di dalamnya?",
        "", "2026-12-01", "19:45", "Jakarta Selatan", "Tebet",
        "Area Pusat Perbelanjaan Kota Kasablanka, Tebet, Jakarta Selatan", -6.224148, 106.842172,
        "Customer Service Desk Lantai LG - Ruang Penyimpanan Aman", "TERVERIFIKASI", true, now, now
      ]
    ];
    foundSheet.getRange(2, 1, demoFound.length, SCHEMAS.FoundReports.length).setValues(demoFound);
  }

  const lostSheet = ss.getSheetByName("LostReports");
  if (lostSheet.getLastRow() <= 1) {
    const demoLost = [
      [
        "LST-DEMO-001", "USR-ADMIN-01", "[DEMO] Hilang Dompet Kulit Hitam Merek Eiger",
        "CAT-01", "Hitam", "Eiger",
        "Kehilangan dompet kulit warna hitam saat berjalan kaki dari halte TransJakarta menuju area Monas.",
        "Di dalam dompet ada STNK motor B 4321 XYZ dan kartu ATM BCA.",
        "", "2026-11-28", "14:00", "Jakarta Pusat", "Gambir",
        "Sekitar Jalan Medan Merdeka Barat / Monas, Jakarta Pusat", -6.175800, 106.823500,
        "AKTIF", true, now, now
      ],
      [
        "LST-DEMO-002", "USR-ADMIN-01", "[DEMO] Tas Ransel Abu-abu Tertinggal di Area Mall Kota Kasablanka",
        "CAT-04", "Abu-abu", "Bodypack",
        "Tas ransel laptop warna abu-abu tertinggal di area food court lantai LG.",
        "Berisi buku catatan kerja bersampul biru tua, charger USB-C 65W, dan pouch kabel.",
        "", "2026-12-01", "19:30", "Jakarta Selatan", "Tebet",
        "Area Pusat Perbelanjaan Kota Kasablanka, Tebet, Jakarta Selatan", -6.224148, 106.842172,
        "AKTIF", true, now, now
      ]
    ];
    lostSheet.getRange(2, 1, demoLost.length, SCHEMAS.LostReports.length).setValues(demoLost);
  }
}

// ============================================================================
// 2. HTTP ENTRYPOINTS (doGet & doPost)
// ============================================================================

function doGet(e) {
  return handleRequest_("GET", e);
}

function doPost(e) {
  return handleRequest_("POST", e);
}

function getReportPhoto_(payload) {
  let fileId = sanitizeStr_((payload && (payload.file_id || payload.photo_file_id || payload.proof_file_id)) || "");
  const reportId = sanitizeStr_((payload && (payload.id || payload.report_id)) || "").toUpperCase();
  const handoverId = sanitizeStr_((payload && payload.handover_id) || "").toUpperCase();

  if (!fileId && handoverId) {
    const ss = getDb_();
    const hRow = getSheetObjects_(ss.getSheetByName("HandoverRecords")).find(function (h) {
      return String(h.handover_id || "").toUpperCase() === handoverId;
    });
    if (hRow) fileId = sanitizeStr_(hRow.proof_file_id || "");
  }

  if (!fileId && reportId) {
    const ss = getDb_();
    if (reportId.startsWith("LST-")) {
      const foundRow = getSheetObjects_(ss.getSheetByName("LostReports")).find(function (r) {
        return String(r.lost_id || "").toUpperCase() === reportId;
      });
      if (foundRow) fileId = sanitizeStr_(foundRow.photo_file_id || "");
    } else if (reportId.startsWith("FND-")) {
      const foundRow = getSheetObjects_(ss.getSheetByName("FoundReports")).find(function (r) {
        return String(r.found_id || "").toUpperCase() === reportId;
      });
      if (foundRow) fileId = sanitizeStr_(foundRow.photo_file_id || "");
    } else if (!reportId.startsWith("HND-")) {
      fileId = sanitizeStr_((payload && payload.id) || "");
    }
  }

  if (!fileId) {
    return { has_photo: false, data_url: "" };
  }

  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  const mimeType = blob.getContentType() || "image/jpeg";
  const base64 = Utilities.base64Encode(blob.getBytes());

  return {
    has_photo: true,
    file_id: fileId,
    mime_type: mimeType,
    data_url: "data:" + mimeType + ";base64," + base64
  };
}

function requestAdminVerification_(session, payload) {
  const reportId = sanitizeStr_((payload && (payload.report_id || payload.id)) || "").toUpperCase();
  const message = sanitizeStr_((payload && payload.message) || "");

  if (!reportId) {
    throw new Error("ID laporan wajib diisi.");
  }
  if (message.length < 4) {
    throw new Error("Pesan untuk admin minimal 4 karakter.");
  }

  return withLock_(function () {
    const ss = getDb_();
    const isLost = reportId.startsWith("LST-");
    const isFound = reportId.startsWith("FND-");

    if (!isLost && !isFound) {
      throw new Error("Format ID laporan tidak valid.");
    }

    const sheetName = isLost ? "LostReports" : "FoundReports";
    const idField = isLost ? "lost_id" : "found_id";
    const ownerField = isLost ? "user_id" : "finder_id";

    const report = getSheetObjects_(ss.getSheetByName(sheetName)).find(function (r) {
      return String(r[idField] || "").toUpperCase() === reportId;
    });

    if (!report) {
      throw new Error("Laporan tidak ditemukan.");
    }

    const isOwner = String(report[ownerField] || "") === String(session.user_id || "");
    const isStaff = ["ADMIN", "PETUGAS"].includes(String(session.role || "").toUpperCase());
    if (!isOwner && !isStaff) {
      throw new Error("Anda hanya dapat mengirim permintaan verifikasi untuk laporan milik Anda sendiri.");
    }

    const users = getSheetObjects_(ss.getSheetByName("Users"));
    const sender = users.find(function (u) {
      return String(u.user_id || "") === String(session.user_id || "");
    });
    const senderName = (sender && sender.full_name) ? sender.full_name : session.user_id;

    const recipients = users.filter(function (u) {
      const role = String(u.role || "").toUpperCase();
      const status = String(u.status || "ACTIVE").toUpperCase();
      return (role === "ADMIN" || role === "PETUGAS") && status === "ACTIVE";
    });

    const targetUserIds = recipients.length
      ? recipients.map(function (u) { return String(u.user_id); })
      : ["USR-ADMIN-01"];

    const notifTitle = "Permintaan Verifikasi Laporan " + reportId;
    const notifBody =
      "Dari " + senderName + " (" + session.user_id + ") untuk '" +
      (report.title || reportId) + "' [Status: " + (report.status || "-") + "]: " + message;

    const uniqueTargets = Array.from(new Set(targetUserIds));
    uniqueTargets.forEach(function (targetUid) {
      createNotificationInternal_(
        ss,
        targetUid,
        notifTitle,
        notifBody,
        "ADMIN_VERIFICATION_REQUEST",
        reportId
      );
    });

    SpreadsheetApp.flush();
    writeActivityLog_(session.user_id, session.role, "REQUEST_ADMIN_VERIFICATION", sheetName, reportId);

    return {
      report_id: reportId,
      notified_count: uniqueTargets.length,
      sent_at: nowJakartaIso_()
    };
  });
}

function createHandover_(session, payload) {
  const role = sanitizeStr_((payload && (payload.role || payload.initiator_role)) || "LOST_OWNER").toUpperCase();
  const lostId = sanitizeStr_((payload && payload.lost_id) || "").toUpperCase();
  const foundId = sanitizeStr_((payload && payload.found_id) || "").toUpperCase();
  const meetingPoint = sanitizeStr_((payload && (payload.meeting_point_public || payload.meeting_point)) || "");
  const scheduledAt = sanitizeStr_((payload && (payload.scheduled_at || payload.schedule_time)) || "");
  const notes = sanitizeStr_((payload && payload.notes) || "");

  if (!meetingPoint) {
    throw new Error("Titik temu / lokasi serah terima wajib diisi.");
  }
  if (!scheduledAt) {
    throw new Error("Waktu rencana serah terima wajib diisi.");
  }
  if (!lostId && !foundId) {
    throw new Error("Pilih laporan kehilangan atau barang temuan terkait.");
  }

  return withLock_(function () {
    const ss = getDb_();
    const foundList = getSheetObjects_(ss.getSheetByName("FoundReports"));
    const lostList = getSheetObjects_(ss.getSheetByName("LostReports"));
    const claimsList = getSheetObjects_(ss.getSheetByName("Claims"));

    const foundObj = foundId
      ? foundList.find(function (f) { return String(f.found_id || "").toUpperCase() === foundId; })
      : null;
    const lostObj = lostId
      ? lostList.find(function (l) { return String(l.lost_id || "").toUpperCase() === lostId; })
      : null;

    const matchedClaim = claimsList.find(function (c) {
      const sameFound = foundId && String(c.found_id || "").toUpperCase() === foundId;
      const sameLost = lostId && String(c.lost_id || "").toUpperCase() === lostId;
      if (foundId && lostId) return sameFound && sameLost;
      return sameFound || sameLost;
    });

    let claimId = matchedClaim ? String(matchedClaim.claim_id || "") : "";
    const now = nowJakartaIso_();

    if (!claimId) {
      claimId = "CLM-" + Utilities.getUuid().slice(0, 8).toUpperCase();
      const claimantId = (role === "LOST_OWNER" || !foundObj || foundObj.finder_id !== session.user_id)
        ? session.user_id
        : (lostObj ? lostObj.user_id : session.user_id);

      const userObj = getSheetObjects_(ss.getSheetByName("Users")).find(function (u) {
        return u.user_id === claimantId;
      });
      const phone = userObj ? String(userObj.phone_encrypted || "") : "";

      ss.getSheetByName("Claims").appendRow([
        claimId,
        lostId,
        foundId,
        claimantId,
        phone,
        notes || "Dijadwalkan langsung melalui fitur Jadwal Serah Terima.",
        "",
        "DISETUJUI",
        session.user_id,
        notes,
        now,
        now
      ]);
    }

    const handoverId = "HND-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const qrToken = "KETEMU-HND-" + Utilities.getUuid().slice(0, 10).toUpperCase();
    const finderConfirmed = role === "FINDER" || (foundObj && foundObj.finder_id === session.user_id);
    const claimantConfirmed = role === "LOST_OWNER" && (!foundObj || foundObj.finder_id !== session.user_id);

    ss.getSheetByName("HandoverRecords").appendRow([
      handoverId,
      claimId,
      "",
      meetingPoint,
      scheduledAt,
      qrToken,
      Boolean(finderConfirmed),
      Boolean(claimantConfirmed),
      false,
      "",
      "DIJADWALKAN",
      now
    ]);

    const targetNotifyUser = (role === "LOST_OWNER")
      ? (foundObj ? foundObj.finder_id : "")
      : (lostObj ? lostObj.user_id : (matchedClaim ? matchedClaim.claimant_id : ""));

    if (targetNotifyUser && targetNotifyUser !== session.user_id) {
      createNotificationInternal_(
        ss,
        targetNotifyUser,
        "Jadwal Serah Terima Baru (" + handoverId + ")",
        "Jadwal serah terima dibuat di '" + meetingPoint + "' pada " + scheduledAt + (notes ? ". Catatan: " + notes : "."),
        "HANDOVER_SCHEDULED",
        handoverId
      );
    }

    SpreadsheetApp.flush();
    writeActivityLog_(session.user_id, session.role, "CREATE_HANDOVER", "HandoverRecords", handoverId);

    return {
      handover_id: handoverId,
      claim_id: claimId,
      meeting_point_public: meetingPoint,
      scheduled_at: scheduledAt,
      handover_status: "DIJADWALKAN"
    };
  });
}

function handleRequest_(method, e) {
  try {
    let payload = {};
    if (method === "GET") {
      payload = (e && e.parameter) ? e.parameter : {};
    } else if (method === "POST" && e && e.postData && e.postData.contents) {
      payload = JSON.parse(e.postData.contents);
    }

    const action = sanitizeStr_(payload.action || "");
    const token = sanitizeStr_(payload.token || "");

    switch (action) {
      case "getReportPhoto":
        return jsonResponse_(true, "OK", getReportPhoto_(payload));
      case "ping":
        return jsonResponse_(true, "KETEMU API Online", {
          version: "1.7.2",
          spreadsheet_id: CONFIG.FIXED_SPREADSHEET_ID,
          timestamp: nowJakartaIso_()
        });
      case "getPublicHomeData":
        return jsonResponse_(true, "OK", getPublicHomeData_());
      case "getCompleteReports":
        return jsonResponse_(true, "OK", getCompleteReports_());
      case "getLostReports":
        return jsonResponse_(true, "OK", getLostReportsPublic_(payload));
      case "getFoundReports":
        return jsonResponse_(true, "OK", getFoundReportsPublic_(payload));
      case "getReportsPublic":
        return jsonResponse_(true, "OK", getReportsPublic_(payload));
      case "getReportDetail":
        return jsonResponse_(true, "OK", getReportDetail_(payload, token));
      case "getMapReports":
        return jsonResponse_(true, "OK", getMapReports_(payload));
      case "getStatistics":
        return jsonResponse_(true, "OK", getStatisticsPublic_());
      case "registerUser":
        return jsonResponse_(true, "Registrasi berhasil. Silakan masuk.", registerUser_(payload));
      case "loginUser":
        return jsonResponse_(true, "Login berhasil.", loginUser_(payload));
    }

    const session = requireAuth_(token);

    switch (action) {
      case "getChatThreads":
        return jsonResponse_(true, "OK", getChatThreads_(session, payload));
      case "getChatMessages":
        return jsonResponse_(true, "OK", getChatMessages_(session, payload));
      case "sendChatMessage":
        return jsonResponse_(true, "Pesan terkirim.", sendChatMessage_(session, payload));
      case "deleteChatThread":
        return jsonResponse_(true, "Percakapan berhasil dihapus.", deleteChatThread_(session, payload));
      case "deleteChatMessage":
        return jsonResponse_(true, "Pesan berhasil dihapus.", deleteChatMessage_(session, payload));
      case "createHandover":
      case "scheduleHandover":
      case "addHandover":
        return jsonResponse_(true, "Jadwal serah terima berhasil dibuat.", createHandover_(session, payload));
      case "requestAdminVerification":
        return jsonResponse_(true, "Pesan verifikasi berhasil dikirim ke admin.", requestAdminVerification_(session, payload));
      case "getHandovers":
        return jsonResponse_(true, "OK", getHandovers_(session));
      case "getClaimProofPhoto":
        return jsonResponse_(true, "OK", getClaimProofPhoto_(session, payload));
      case "logoutUser":
        return jsonResponse_(true, "Logout berhasil.", logoutUser_(session, token));
      case "validateSession":
        return jsonResponse_(true, "Sesi valid.", { valid: true, user: getCurrentUser_(session) });
      case "getAdminReports":
        return jsonResponse_(true, "OK", getAdminReports_(session, payload));
      case "getAdminUsers":
        return jsonResponse_(true, "OK", getAdminUsers_(session, payload));
      case "getAdminClaims":
        return jsonResponse_(true, "OK", getAdminClaims_(session, payload));
      case "updateUserRole":
        return jsonResponse_(true, "Data pengguna diperbarui.", updateUserRole_(session, payload));
      case "updateAdminSettings":
        return jsonResponse_(true, "Pengaturan admin disimpan.", updateAdminSettings_(session, payload));
      case "completeHandover":
        return jsonResponse_(true, "Barang berhasil ditandai sudah kembali dan dicatat ke sheet Complete.", completeHandover_(session, payload));
      case "getCurrentUser":
        return jsonResponse_(true, "OK", getCurrentUser_(session));
      case "updateProfile":
        return jsonResponse_(true, "Profil berhasil diperbarui.", updateProfile_(session, payload));
      case "changePassword":
        return jsonResponse_(true, "Kata sandi berhasil diubah.", changePassword_(session, payload));
      case "getDashboardData":
        return jsonResponse_(true, "OK", getDashboardData_(session));
      case "createLostReport":
        return jsonResponse_(true, "Laporan kehilangan berhasil dikirim.", createLostReport_(session, payload));
      case "createFoundReport":
        return jsonResponse_(true, "Laporan penemuan berhasil dikirim.", createFoundReport_(session, payload));
      case "updateLostReportStatus":
      case "markLostReceived":
        return jsonResponse_(true, "Status laporan kehilangan diperbarui.", updateLostReportStatus_(session, payload));
      case "updateFoundReportStatus":
      case "markFoundStatus":
        return jsonResponse_(true, "Status laporan penemuan diperbarui.", updateFoundReportStatus_(session, payload));
      case "updateReport":
        return jsonResponse_(true, "Laporan berhasil diperbarui.", updateReport_(session, payload));
      case "deleteOwnReport":
        return jsonResponse_(true, "Laporan berhasil dihapus.", deleteOwnReport_(session, payload));
      case "generateSmartMatches":
        return jsonResponse_(true, "Smart Match diperbarui.", generateSmartMatches_(session, payload));
      case "getSmartMatches":
        return jsonResponse_(true, "OK", getSmartMatches_(session, payload));
      case "createClaim":
      case "submitClaim":
        return jsonResponse_(true, "Pengajuan klaim berhasil dikirim.", createClaim_(session, payload));
      case "reviewClaim":
        return jsonResponse_(true, "Keputusan klaim berhasil disimpan.", reviewClaim_(session, payload));
      case "getNotifications":
        return jsonResponse_(true, "OK", getNotifications_(session));
      case "markNotificationRead":
        return jsonResponse_(true, "Notifikasi dibaca.", markNotificationRead_(session, payload));
      case "assignOfficer":
        requireRole_(session, ["ADMIN"]);
        return jsonResponse_(true, "Petugas berhasil ditugaskan.", assignOfficer_(session, payload));
      case "updateHandover":
        requireRole_(session, ["ADMIN", "PETUGAS", "USER"]);
        return jsonResponse_(true, "Status penyerahan diperbarui.", updateHandover_(session, payload));
      case "approveReport":
        requireRole_(session, ["ADMIN", "PETUGAS"]);
        return jsonResponse_(true, "Laporan disetujui dan diverifikasi.", approveReport_(session, payload));
      case "rejectReport":
        requireRole_(session, ["ADMIN", "PETUGAS"]);
        return jsonResponse_(true, "Laporan ditolak.", rejectReport_(session, payload));
      case "reportAbuse":
        return jsonResponse_(true, "Laporan penyalahgunaan diterima.", reportAbuse_(session, payload));
      case "purgeDemoData":
        requireRole_(session, ["ADMIN"]);
        return jsonResponse_(true, "Seluruh data DEMO berhasil dihapus.", purgeDemoData_(session));
      case "setupConfiguration":
        return jsonResponse_(true, "Konfigurasi diperbarui.", setupConfiguration(session));
      default:
        return jsonResponse_(false, "Action tidak dikenali.", null);
    }
  } catch (err) {
    const safeMessage = (err && err.message) ? err.message : "Terjadi kesalahan internal pada server.";
    return jsonResponse_(false, safeMessage, null);
  }
}

function jsonResponse_(success, message, data) {
  return ContentService
    .createTextOutput(JSON.stringify({
      success: Boolean(success),
      message: String(message),
      data: data
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================================
// 3. AUTHENTICATION, SESSION MANAGEMENT & RBAC
// ============================================================================

function generateSalt_() {
  return Utilities.base64EncodeWebSafe(Utilities.getUuid() + ":" + Math.random());
}

function hashPassword_(plainPassword, salt) {
  const pepper = PropertiesService.getScriptProperties().getProperty(CONFIG.SYSTEM_PEPPER_PROP_KEY) || "KETEMU_SYSTEM_PEPPER";
  let digest = Utilities.computeHmacSha256Signature(String(plainPassword) + ":" + String(salt), pepper);
  for (let i = 0; i < 80; i++) {
    digest = Utilities.computeHmacSha256Signature(Utilities.base64Encode(digest), String(salt) + ":" + i);
  }
  return Utilities.base64EncodeWebSafe(digest);
}

function hashToken_(rawToken) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(rawToken), Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(digest);
}

function deleteChatThread_(session, payload) {
  const peerId = sanitizeStr_((payload && (payload.peer_id || payload.recipient_id)) || "").trim().toUpperCase();
  const threadId = sanitizeStr_((payload && payload.thread_id) || "").trim();
  const reportId = sanitizeStr_((payload && payload.report_id) || "").trim().toUpperCase();

  if (!peerId && !threadId && !reportId) {
    throw new Error("Target percakapan untuk dihapus tidak valid.");
  }

  return withLock_(function () {
    const ss = getDb_();
    const chatSheet = ensureChatMessagesSheet_(ss);
    const data = chatSheet.getDataRange().getValues();
    if (data.length <= 1) return { deleted_count: 0 };

    const headers = data[0];
    const sIdx = headers.indexOf("sender_id");
    const rIdx = headers.indexOf("recipient_id");
    const tIdx = headers.indexOf("thread_id");
    const repIdx = headers.indexOf("report_id");

    const meUpper = String(session.user_id || "").trim().toUpperCase();
    let deletedCount = 0;

    for (let i = data.length - 1; i >= 1; i--) {
      const row = data[i];
      const sId = String(row[sIdx] || "").trim().toUpperCase();
      const rId = String(row[rIdx] || "").trim().toUpperCase();
      const tId = tIdx !== -1 ? String(row[tIdx] || "").trim() : "";
      const repId = repIdx !== -1 ? String(row[repIdx] || "").trim().toUpperCase() : "";

      const involvesMe = (sId === meUpper || rId === meUpper);
      if (!involvesMe) continue;

      const matchPeer = peerId && ((sId === meUpper && rId === peerId) || (rId === meUpper && sId === peerId));
      const matchThread = threadId && tId === threadId;
      const matchReport = !peerId && !threadId && reportId && repId === reportId;

      if (matchPeer || matchThread || matchReport) {
        chatSheet.deleteRow(i + 1);
        deletedCount++;
      }
    }

    if (deletedCount > 0) {
      SpreadsheetApp.flush();
      writeActivityLog_(session.user_id, session.role, "DELETE_CHAT_THREAD", "ChatMessages", peerId || threadId || reportId);
    }

    return { deleted_count: deletedCount };
  });
}

function deleteChatMessage_(session, payload) {
  const messageId = sanitizeStr_((payload && payload.message_id) || "").trim();
  if (!messageId) throw new Error("ID pesan wajib diisi.");

  return withLock_(function () {
    const ss = getDb_();
    const chatSheet = ensureChatMessagesSheet_(ss);
    const data = chatSheet.getDataRange().getValues();
    if (data.length <= 1) throw new Error("Pesan tidak ditemukan.");

    const headers = data[0];
    const idIdx = headers.indexOf("message_id");
    const senderIdx = headers.indexOf("sender_id");
    const meUpper = String(session.user_id || "").trim().toUpperCase();

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][idIdx] || "").trim() === messageId) {
        const senderId = String(data[i][senderIdx] || "").trim().toUpperCase();
        if (senderId !== meUpper && session.role !== "ADMIN") {
          throw new Error("Anda hanya dapat menghapus pesan milik Anda sendiri.");
        }
        chatSheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        writeActivityLog_(session.user_id, session.role, "DELETE_CHAT_MESSAGE", "ChatMessages", messageId);
        return { message_id: messageId, deleted: true };
      }
    }

    throw new Error("Pesan tidak ditemukan.");
  });
}

function registerUser_(payload) {
  const fullName = sanitizeStr_(payload.full_name);
  const email = sanitizeStr_(payload.email).toLowerCase();
  const phone = sanitizeStr_(payload.phone);
  const password = String(payload.password || "");
  const regionId = sanitizeStr_(payload.region_id || "REG-JKT-PUS");

  if (fullName.length < 3 || fullName.length > 120) {
    throw new Error("Nama lengkap harus antara 3 hingga 120 karakter.");
  }
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    throw new Error("Format email tidak valid.");
  }
  if (!/^[0-9+\-\s]{9,18}$/.test(phone)) {
    throw new Error("Nomor telepon tidak valid.");
  }
  if (password.length < 8) {
    throw new Error("Kata sandi minimal 8 karakter.");
  }

  return withLock_(function () {
    const ss = getDb_();
    let userSheet = ss.getSheetByName("Users");
    if (!userSheet) {
      initializeDatabase();
      userSheet = ss.getSheetByName("Users");
    }

    const existingUsers = getSheetObjects_(userSheet);
    const duplicate = existingUsers.some(function (u) {
      return String(u.email || "").toLowerCase() === email;
    });
    if (duplicate) {
      throw new Error("Email sudah terdaftar. Silakan masuk menggunakan akun tersebut.");
    }

    const userId = "USR-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const salt = generateSalt_();
    const passwordHash = hashPassword_(password, salt);
    const now = nowJakartaIso_();

    const targetRow = userSheet.getLastRow() + 1;
    userSheet.getRange(targetRow, 1, 1, SCHEMAS.Users.length).setValues([[
      userId, fullName, email, phone, passwordHash, salt,
      "USER", regionId, "ACTIVE", 0, "", now, now
    ]]);
    SpreadsheetApp.flush();

    writeActivityLog_(userId, "USER", "REGISTER", "Users", userId);
    return {
      user_id: userId,
      full_name: fullName,
      email: email,
      phone: phone,
      role: "USER",
      region_id: regionId
    };
  });
}

function loginUser_(payload) {
  const email = sanitizeStr_(payload.email).toLowerCase();
  const password = String(payload.password || "");
  const userAgent = sanitizeStr_(payload.user_agent || "WebClient");

  if (!email || !password) {
    throw new Error("Email dan kata sandi wajib diisi.");
  }

  return withLock_(function () {
    const ss = getDb_();
    let userSheet = ss.getSheetByName("Users");
    if (!userSheet) {
      initializeDatabase();
      userSheet = ss.getSheetByName("Users");
    }

    const data = userSheet.getDataRange().getValues();
    const headers = data[0].map(function (h) { return String(h || "").trim(); });
    const emailIdx = headers.indexOf("email");
    const attemptsIdx = headers.indexOf("failed_attempts");
    const lockedIdx = headers.indexOf("locked_until");
    const updatedIdx = headers.indexOf("updated_at");

    let rowIndex = -1;
    let userObj = null;

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][emailIdx] || "").trim().toLowerCase() === email) {
        rowIndex = i + 1;
        userObj = rowToObject_(headers, data[i]);
        break;
      }
    }

    if (!userObj) {
      throw new Error("Email atau kata sandi salah.");
    }
    if (String(userObj.status || "").trim().toUpperCase() === "SUSPENDED") {
      throw new Error("Akun Anda sedang dibekukan karena pelanggaran kebijakan KETEMU.");
    }
    if (userObj.locked_until && new Date(userObj.locked_until) > new Date()) {
      throw new Error("Terlalu banyak percobaan login gagal. Coba kembali dalam 15 menit.");
    }

    const computedHash = hashPassword_(password, userObj.password_salt);
    if (computedHash !== userObj.password_hash) {
      const nextAttempts = Number(userObj.failed_attempts || 0) + 1;
      userSheet.getRange(rowIndex, attemptsIdx + 1).setValue(nextAttempts);
      if (nextAttempts >= CONFIG.MAX_LOGIN_ATTEMPTS) {
        const lockUntil = jakartaOffsetIsoFromMs_(Date.now() + CONFIG.LOCKOUT_MINUTES * 60000);
        userSheet.getRange(rowIndex, lockedIdx + 1).setValue(lockUntil);
      }
      throw new Error("Email atau kata sandi salah.");
    }

    const cleanUserId = String(userObj.user_id || "").trim();
    if (!cleanUserId) {
      throw new Error("user_id pada akun tidak valid di sheet Users.");
    }
    const cleanRole = String(userObj.role || "USER").trim().toUpperCase();

    const nowMs = Date.now();
    const nowIso = jakartaOffsetIsoFromMs_(nowMs);
    userSheet.getRange(rowIndex, attemptsIdx + 1).setValue(0);
    userSheet.getRange(rowIndex, lockedIdx + 1).setValue("");
    if (updatedIdx >= 0) {
      userSheet.getRange(rowIndex, updatedIdx + 1).setValue(nowIso);
    }

    const rawToken = Utilities.getUuid() + "." + Utilities.getUuid();
    const tokenHash = hashToken_(rawToken);
    const expiresAt = jakartaOffsetIsoFromMs_(nowMs + CONFIG.SESSION_TTL_HOURS * 3600000);

    let sessionSheet = ss.getSheetByName("Sessions");
    if (!sessionSheet) {
      sessionSheet = ss.insertSheet("Sessions");
      sessionSheet.getRange(1, 1, 1, SCHEMAS.Sessions.length).setValues([SCHEMAS.Sessions]);
    }
    const nextRow = Math.max(2, sessionSheet.getLastRow() + 1);
    sessionSheet.getRange(nextRow, 1, 1, 6).setValues([[
      String(tokenHash).trim(),
      cleanUserId,
      cleanRole,
      String(expiresAt),
      String(nowIso),
      String(userAgent || "WebClient")
    ]]);
    SpreadsheetApp.flush();

    writeActivityLog_(cleanUserId, cleanRole, "LOGIN_SUCCESS", "Users", cleanUserId);

    return {
      token: rawToken,
      expires_at: expiresAt,
      user: {
        user_id: cleanUserId,
        full_name: String(userObj.full_name || "").trim(),
        email: String(userObj.email || "").trim(),
        phone: String(userObj.phone_encrypted || ""),
        role: cleanRole,
        region_id: String(userObj.region_id || "").trim()
      }
    };
  });
}

function requireAuth_(rawToken) {
  const cleanToken = sanitizeStr_(rawToken || "");
  if (!cleanToken) {
    throw new Error("Sesi tidak ditemukan. Silakan masuk terlebih dahulu.");
  }
  const tokenHash = hashToken_(cleanToken);
  const ss = getDb_();
  const sessions = getSheetObjects_(ss.getSheetByName("Sessions"));
  const found = sessions.find(function (s) {
    return String(s.token_hash || "").trim() === tokenHash;
  });

  if (!found) {
    throw new Error("Sesi tidak valid atau sudah keluar.");
  }
  if (new Date(found.expires_at) <= new Date()) {
    throw new Error("Masa berlaku sesi telah berakhir. Silakan masuk kembali.");
  }

  const userId = String(found.user_id || "").trim();
  if (!userId) {
    throw new Error("Sesi tidak memiliki user_id. Silakan masuk ulang.");
  }

  const users = getSheetObjects_(ss.getSheetByName("Users"));
  const userObj = users.find(function (u) {
    return String(u.user_id || "").trim().toUpperCase() === userId.toUpperCase();
  });
  if (!userObj) {
    throw new Error("Akun pengguna pada sesi tidak ditemukan.");
  }
  if (String(userObj.status || "ACTIVE").trim().toUpperCase() === "SUSPENDED") {
    throw new Error("Akun Anda sedang dibekukan.");
  }

  return {
    user_id: String(userObj.user_id || userId).trim(),
    role: String(userObj.role || found.role || "USER").trim().toUpperCase()
  };
}

function requireRole_(session, allowedRoles) {
  if (!allowedRoles.includes(session.role)) {
    writeActivityLog_(session.user_id, session.role, "UNAUTHORIZED_ACCESS", "RBAC", allowedRoles.join(","));
    throw new Error("Akses ditolak: Anda tidak memiliki hak akses untuk operasi ini.");
  }
}

function logoutUser_(session, rawToken) {
  const tokenHash = hashToken_(rawToken);
  return withLock_(function () {
    const ss = getDb_();
    const sheet = ss.getSheetByName("Sessions");
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === tokenHash) {
        sheet.deleteRow(i + 1);
        break;
      }
    }
    writeActivityLog_(session.user_id, session.role, "LOGOUT", "Sessions", session.user_id);
    return { logged_out: true };
  });
}

function getCurrentUser_(session) {
  const ss = getDb_();
  const users = getSheetObjects_(ss.getSheetByName("Users"));
  const user = users.find(function (u) { return u.user_id === session.user_id; });
  if (!user) throw new Error("Pengguna tidak ditemukan.");

  return {
    user_id: user.user_id,
    full_name: user.full_name,
    email: user.email,
    phone: String(user.phone_encrypted || ""),
    role: user.role,
    region_id: user.region_id,
    status: user.status,
    created_at: user.created_at
  };
}

function updateProfile_(session, payload) {
  const fullName = sanitizeStr_(payload.full_name);
  const phone = sanitizeStr_(payload.phone);
  const regionId = sanitizeStr_(payload.region_id);

  if (fullName.length < 3) throw new Error("Nama lengkap minimal 3 karakter.");
  if (!/^[0-9+\-\s]{9,18}$/.test(phone)) throw new Error("Nomor telepon tidak valid.");

  return withLock_(function () {
    const ss = getDb_();
    const sheet = ss.getSheetByName("Users");
    const data = sheet.getDataRange().getValues();
    const headers = data[0];

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === session.user_id) {
        const rowIdx = i + 1;
        sheet.getRange(rowIdx, headers.indexOf("full_name") + 1).setValue(fullName);
        sheet.getRange(rowIdx, headers.indexOf("phone_encrypted") + 1).setValue(phone);
        if (regionId) {
          sheet.getRange(rowIdx, headers.indexOf("region_id") + 1).setValue(regionId);
        }
        sheet.getRange(rowIdx, headers.indexOf("updated_at") + 1).setValue(nowJakartaIso_());
        writeActivityLog_(session.user_id, session.role, "UPDATE_PROFILE", "Users", session.user_id);
        return { full_name: fullName, phone: phone, region_id: regionId };
      }
    }
    throw new Error("Profil pengguna tidak ditemukan.");
  });
}

function changePassword_(session, payload) {
  const currentPassword = String(payload.current_password || "");
  const newPassword = String(payload.new_password || "");

  if (newPassword.length < 8) {
    throw new Error("Kata sandi baru minimal 8 karakter.");
  }

  return withLock_(function () {
    const ss = getDb_();
    const sheet = ss.getSheetByName("Users");
    const data = sheet.getDataRange().getValues();
    const headers = data[0];

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === session.user_id) {
        const userObj = rowToObject_(headers, data[i]);
        if (hashPassword_(currentPassword, userObj.password_salt) !== userObj.password_hash) {
          throw new Error("Kata sandi saat ini tidak sesuai.");
        }
        const newSalt = generateSalt_();
        const newHash = hashPassword_(newPassword, newSalt);
        const rowIdx = i + 1;
        sheet.getRange(rowIdx, headers.indexOf("password_hash") + 1).setValue(newHash);
        sheet.getRange(rowIdx, headers.indexOf("password_salt") + 1).setValue(newSalt);
        sheet.getRange(rowIdx, headers.indexOf("updated_at") + 1).setValue(nowJakartaIso_());
        writeActivityLog_(session.user_id, session.role, "CHANGE_PASSWORD", "Users", session.user_id);
        return { changed: true };
      }
    }
    throw new Error("Pengguna tidak ditemukan.");
  });
}

// ============================================================================
// 4. PUBLIC DATA & PRIVACY SANITIZATION (KETEMU TRUST & SAFE)
// ============================================================================

function isReturnedStatus_(statusVal) {
  const st = String(statusVal || "").trim().toUpperCase();
  return RETURNED_STATUSES_.indexOf(st) !== -1;
}

function sanitizePublicLostReport_(r) {
  return {
    report_type: "LOST",
    photo_file_id: r.photo_file_id || "",
    id: r.lost_id,
    title: r.title,
    category_id: r.category_id,
    color: r.color,
    brand: r.brand,
    public_description: r.public_description,
    date: normalizeSheetDate_(r.lost_date),
    time: String(r.lost_time || "").trim(),
    city: r.city,
    district: r.district,
    approximate_location: r.approximate_location,
    latitude_approx: Number(r.latitude_approx || 0),
    longitude_approx: Number(r.longitude_approx || 0),
    status: r.status,
    is_demo: isDemoFlag_(r.is_demo),
    created_at: r.created_at
  };
}

function sanitizePublicFoundReport_(r) {
  return {
    report_type: "FOUND",
    photo_file_id: r.photo_file_id || "",
    id: r.found_id,
    title: r.title,
    category_id: r.category_id,
    color: r.color,
    brand: r.brand,
    public_description: r.public_description,
    verification_questions: r.verification_questions,
    date: normalizeSheetDate_(r.found_date),
    time: String(r.found_time || "").trim(),
    city: r.city,
    district: r.district,
    approximate_location: r.approximate_location,
    latitude_approx: Number(r.latitude_approx || 0),
    longitude_approx: Number(r.longitude_approx || 0),
    status: r.status,
    is_demo: isDemoFlag_(r.is_demo),
    created_at: r.created_at
  };
}

function getCompleteReports_() {
  const ss = getTargetSpreadsheet_();
  const completeSheet = ss.getSheetByName("Complete");
  const rows = completeSheet
    ? readSheetObjectsWithDisplayTime_(completeSheet, []).filter(function (r) {
        return Boolean(String(r.id || "").trim() || String(r.title || "").trim());
      })
    : [];

  return {
    count: rows.length,
    items: rows.map(function (r) {
      const rawCompleted = String(r.completed_at_display || r.completed_at || "").trim();
      return {
        id: String(r.id || "").trim(),
        report_type: String(r.report_type || "").trim(),
        title: String(r.title || "").trim(),
        category_id: String(r.category_id || "").trim(),
        city: String(r.city || "").trim(),
        approximate_location: String(r.approximate_location || "").trim(),
        status: String(r.status || "").trim(),
        completed_at: normalizeSheetDate_(r.completed_at) || rawCompleted,
        completed_by: String(r.completed_by || "").trim()
      };
    })
  };
}

function getPublicHomeData_() {
  const ss = getTargetSpreadsheet_();
  const lost = getSheetObjects_(ss.getSheetByName("LostReports")).filter(function (r) {
    return Boolean(String(r.lost_id || "").trim() || String(r.title || "").trim());
  });
  const found = getSheetObjects_(ss.getSheetByName("FoundReports")).filter(function (r) {
    return Boolean(String(r.found_id || "").trim() || String(r.title || "").trim());
  });
  const completeSheet = ss.getSheetByName("Complete");
  const completeRows = completeSheet
    ? getSheetObjects_(completeSheet).filter(function (r) {
        return Boolean(String(r.id || "").trim() || String(r.title || "").trim());
      })
    : [];

  const activeLost = lost.filter(function (r) {
    const st = normalizeReportStatus_(r.status);
    return !isReturnedStatus_(st) && ["AKTIF", "MENDAPAT_KECOCOKAN", "DALAM_PROSES_KLAIM"].indexOf(st) !== -1;
  });

  const activeFound = found.filter(function (r) {
    const st = normalizeReportStatus_(r.status);
    return !isReturnedStatus_(st) && ["TERVERIFIKASI", "MENUNGGU_PEMILIK", "PROSES_KLAIM", "SUDAH_DIAMANKAN"].indexOf(st) !== -1;
  });

  const includesDemo =
    activeLost.some(function (r) { return isDemoFlag_(r.is_demo); }) ||
    activeFound.some(function (r) { return isDemoFlag_(r.is_demo); });

  return {
    stats: {
      total_lost: activeLost.length,
      total_found: activeFound.length,
      total_returned: completeRows.length,
      includes_demo: includesDemo
    },
    latest_found: activeFound.slice(-6).reverse().map(sanitizePublicFoundReport_),
    latest_lost: activeLost.slice(-6).reverse().map(sanitizePublicLostReport_)
  };
}

function getLostReportsPublic_(payload) {
  const ss = getDb_();
  const q = sanitizeStr_(payload.q || "").toLowerCase();
  const city = sanitizeStr_(payload.city || "");
  const category = sanitizeStr_(payload.category_id || "");

  return getSheetObjects_(ss.getSheetByName("LostReports"))
    .filter(function (r) {
      const st = normalizeReportStatus_(r.status);
      return !isReturnedStatus_(st) && ["AKTIF", "MENDAPAT_KECOCOKAN", "DALAM_PROSES_KLAIM"].indexOf(st) !== -1;
    })
    .map(sanitizePublicLostReport_)
    .filter(function (item) {
      if (city && item.city !== city) return false;
      if (category && item.category_id !== category) return false;
      if (q) {
        const hay = (item.title + " " + item.public_description + " " + item.approximate_location + " " + item.brand).toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
}

function getFoundReportsPublic_(payload) {
  const ss = getDb_();
  const q = sanitizeStr_(payload.q || "").toLowerCase();
  const city = sanitizeStr_(payload.city || "");
  const category = sanitizeStr_(payload.category_id || "");

  return getSheetObjects_(ss.getSheetByName("FoundReports"))
    .filter(function (r) {
      const st = normalizeReportStatus_(r.status);
      return !isReturnedStatus_(st) && ["TERVERIFIKASI", "MENUNGGU_PEMILIK", "PROSES_KLAIM", "SUDAH_DIAMANKAN"].indexOf(st) !== -1;
    })
    .map(sanitizePublicFoundReport_)
    .filter(function (item) {
      if (city && item.city !== city) return false;
      if (category && item.category_id !== category) return false;
      if (q) {
        const hay = (item.title + " " + item.public_description + " " + item.approximate_location + " " + item.brand).toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
}

function getReportsPublic_(payload) {
  const type = sanitizeStr_(payload.type || "ALL").toUpperCase();
  let list = [];
  if (type === "ALL" || type === "FOUND") {
    list = list.concat(getFoundReportsPublic_(payload));
  }
  if (type === "ALL" || type === "LOST") {
    list = list.concat(getLostReportsPublic_(payload));
  }
  return list;
}

function getMapReports_(payload) {
  return getReportsPublic_(payload).filter(function (i) {
    return !isNaN(i.latitude_approx) && !isNaN(i.longitude_approx) && i.latitude_approx !== 0;
  });
}

function getReportDetail_(payload, rawToken) {
  const id = sanitizeStr_(payload.id || payload.report_id || "").toUpperCase();
  const ss = getDb_();
  let session = null;
  try {
    if (rawToken) session = requireAuth_(rawToken);
  } catch (err) {
    session = null;
  }

  const users = getSheetObjects_(ss.getSheetByName("Users"));
  const userMap = new Map();
  users.forEach(function (u) {
    const uid = String(u.user_id || "").trim();
    if (uid) {
      userMap.set(uid.toUpperCase(), String(u.full_name || uid).trim());
    }
  });

  if (id.startsWith("LST-")) {
    const lost = getSheetObjects_(ss.getSheetByName("LostReports")).find(function (r) {
      return String(r.lost_id || "").trim().toUpperCase() === id;
    });
    if (!lost) throw new Error("Laporan kehilangan tidak ditemukan.");

    const ownerUid = String(lost.user_id || "").trim();
    const ownerName = userMap.get(ownerUid.toUpperCase()) || ownerUid;
    const canViewPrivate = session && (session.user_id === lost.user_id || ["ADMIN", "PETUGAS"].includes(session.role));

    if (canViewPrivate) {
      writeActivityLog_(session.user_id, session.role, "VIEW_PRIVATE_LOST", "LostReports", id);
      return Object.assign({}, lost, {
        reporter_id: ownerUid,
        reporter_name: ownerName
      });
    }

    return Object.assign({}, sanitizePublicLostReport_(lost), {
      user_id: ownerUid,
      reporter_id: ownerUid,
      reporter_name: ownerName
    });
  }

  if (id.startsWith("FND-")) {
    const found = getSheetObjects_(ss.getSheetByName("FoundReports")).find(function (r) {
      return String(r.found_id || "").trim().toUpperCase() === id;
    });
    if (!found) throw new Error("Laporan penemuan tidak ditemukan.");

    const finderUid = String(found.finder_id || "").trim();
    const finderName = userMap.get(finderUid.toUpperCase()) || finderUid;
    const canViewPrivate = session && (session.user_id === found.finder_id || ["ADMIN", "PETUGAS"].includes(session.role));

    if (canViewPrivate) {
      writeActivityLog_(session.user_id, session.role, "VIEW_PRIVATE_FOUND", "FoundReports", id);
      return Object.assign({}, found, {
        reporter_id: finderUid,
        reporter_name: finderName
      });
    }

    return Object.assign({}, sanitizePublicFoundReport_(found), {
      finder_id: finderUid,
      reporter_id: finderUid,
      reporter_name: finderName
    });
  }

  throw new Error("Format ID laporan tidak valid.");
}

function getStatisticsPublic_() {
  const ss = getDb_();
  const lost = getSheetObjects_(ss.getSheetByName("LostReports")).filter(function (r) {
    return Boolean(String(r.lost_id || "").trim() || String(r.title || "").trim());
  });
  const found = getSheetObjects_(ss.getSheetByName("FoundReports")).filter(function (r) {
    return Boolean(String(r.found_id || "").trim() || String(r.title || "").trim());
  });
  const completeRows = ss.getSheetByName("Complete")
    ? getSheetObjects_(ss.getSheetByName("Complete")).filter(function (r) {
        return Boolean(String(r.id || "").trim() || String(r.title || "").trim());
      })
    : [];

  const activeLost = lost.filter(function (r) {
    return !isReturnedStatus_(r.status);
  });
  const activeFound = found.filter(function (r) {
    return !isReturnedStatus_(r.status);
  });

  const byCity = {};
  const byCategory = {};

  activeLost.concat(activeFound).forEach(function (r) {
    const cityKey = r.city || "Tidak Diketahui";
    byCity[cityKey] = (byCity[cityKey] || 0) + 1;

    const catKey = r.category_id || "CAT-11";
    byCategory[catKey] = (byCategory[catKey] || 0) + 1;
  });

  return {
    total_lost_reports: activeLost.length,
    total_found_reports: activeFound.length,
    total_verified_found: activeFound.filter(function (f) { return f.status === "TERVERIFIKASI" || f.status === "SUDAH_DIAMANKAN"; }).length,
    total_completed_handovers: completeRows.length,
    by_city: byCity,
    by_category: byCategory
  };
}

// ============================================================================
// 5. SMART MATCH ENGINE (RULE-BASED SCORING 0-100)
// ============================================================================

function computeSmartMatchScore_(lost, found) {
  let score = 0;
  const reasons = [];

  if (lost.category_id && found.category_id && lost.category_id === found.category_id) {
    score += 30;
    reasons.push("Kategori barang sama (30/30 poin)");
  }

  if (lost.color && found.color && String(lost.color).toLowerCase().trim() === String(found.color).toLowerCase().trim()) {
    score += 20;
    reasons.push("Warna barang sama: " + found.color + " (20/20 poin)");
  }

  if (lost.brand && found.brand && String(lost.brand).toLowerCase().trim() === String(found.brand).toLowerCase().trim()) {
    score += 15;
    reasons.push("Merek barang sama: " + found.brand + " (15/15 poin)");
  }

  if (lost.city && found.city && String(lost.city) === String(found.city)) {
    if (lost.district && found.district && String(lost.district).toLowerCase() === String(found.district).toLowerCase()) {
      score += 20;
      reasons.push("Lokasi kecamatan & kota sama: " + found.district + ", " + found.city + " (20/20 poin)");
    } else {
      score += 12;
      reasons.push("Berada di wilayah kota sama: " + found.city + " (12/20 poin)");
    }
  }

  if (lost.lost_date && found.found_date) {
    const dLost = new Date(lost.lost_date);
    const dFound = new Date(found.found_date);
    const diffDays = (dFound - dLost) / (1000 * 3600 * 24);
    if (diffDays >= 0 && diffDays <= 3) {
      score += 10;
      reasons.push("Ditemukan dalam 0–3 hari setelah tanggal hilang (10/10 poin)");
    } else if (diffDays > 3 && diffDays <= 7) {
      score += 5;
      reasons.push("Ditemukan dalam 4–7 hari setelah tanggal hilang (5/10 poin)");
    }
  }

  const lostWords = new Set(String(lost.public_description || "").toLowerCase().split(/\W+/).filter(function (w) { return w.length > 3; }));
  const foundWords = String(found.public_description || "").toLowerCase().split(/\W+/).filter(function (w) { return w.length > 3; });
  if (foundWords.some(function (w) { return lostWords.has(w); })) {
    score += 5;
    reasons.push("Terdapat kesamaan kata kunci deskripsi publik (5/5 poin)");
  }

  const finalScore = Math.min(100, score);
  let level = "Kecocokan rendah";
  if (finalScore >= 80) level = "Kecocokan tinggi";
  else if (finalScore >= 60) level = "Potensi cocok";

  return {
    score: finalScore,
    level: level,
    reasons: reasons
  };
}

function generateSmartMatches_(session, payload) {
  const targetLostId = sanitizeStr_(payload.lost_id || "");
  return withLock_(function () {
    const ss = getDb_();
    const lostList = getSheetObjects_(ss.getSheetByName("LostReports")).filter(function (l) {
      if (targetLostId) return l.lost_id === targetLostId;
      return l.user_id === session.user_id && ["AKTIF", "MENDAPAT_KECOCOKAN"].includes(l.status);
    });
    const foundList = getSheetObjects_(ss.getSheetByName("FoundReports")).filter(function (f) {
      return ["TERVERIFIKASI", "MENUNGGU_PEMILIK", "SUDAH_DIAMANKAN"].includes(f.status);
    });

    const matchSheet = ss.getSheetByName("Matches");
    const existingMatches = getSheetObjects_(matchSheet);
    const existingPairs = new Set(existingMatches.map(function (m) { return m.lost_id + "::" + m.found_id; }));
    const now = nowJakartaIso_();
    let createdCount = 0;

    lostList.forEach(function (l) {
      foundList.forEach(function (f) {
        const res = computeSmartMatchScore_(l, f);
        if (res.score >= 60) {
          const pairKey = l.lost_id + "::" + f.found_id;
          if (!existingPairs.has(pairKey)) {
            const matchId = "MTC-" + Utilities.getUuid().slice(0, 8).toUpperCase();
            matchSheet.appendRow([
              matchId, l.lost_id, f.found_id, res.score,
              res.reasons.join("; "), "SUGGESTED", now
            ]);
            existingPairs.add(pairKey);
            createdCount++;

            createNotificationInternal_(
              ss, l.user_id,
              "Potensi Kecocokan Barang Ditemukan (" + res.score + "%)",
              "Laporan '" + l.title + "' memiliki kemiripan skor " + res.score + "/100 dengan '" + f.title + "'.",
              "SMART_MATCH", matchId
            );
          }
        }
      });
    });

    return { new_matches_created: createdCount };
  });
}

function getSmartMatches_(session, payload) {
  const ss = getDb_();
  const lostList = getSheetObjects_(ss.getSheetByName("LostReports")).filter(function (l) {
    return l.user_id === session.user_id && !isReturnedStatus_(l.status);
  });
  const foundList = getSheetObjects_(ss.getSheetByName("FoundReports")).filter(function (f) {
    return ["TERVERIFIKASI", "MENUNGGU_PEMILIK", "PROSES_KLAIM", "SUDAH_DIAMANKAN"].includes(f.status);
  });

  const results = [];
  lostList.forEach(function (l) {
    foundList.forEach(function (f) {
      const calc = computeSmartMatchScore_(l, f);
      if (calc.score >= 60) {
        results.push({
          lost_id: l.lost_id,
          lost_title: l.title,
          found_item: sanitizePublicFoundReport_(f),
          finder_id: String(f.finder_id || "").trim(),
          match_score: calc.score,
          match_level: calc.level,
          match_reasons: calc.reasons
        });
      }
    });
  });

  return results.sort(function (a, b) { return b.match_score - a.match_score; });
}

// ============================================================================
// 6. REPORTS, PRIVATE DRIVE STORAGE, CLAIMS, HANDOVER, ADMIN & MODERATION
// ============================================================================

function getOrCreatePrivateUploadFolder_() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty(CONFIG.DRIVE_FOLDER_PROP_KEY);
  let folder = null;

  if (folderId) {
    try {
      folder = DriveApp.getFolderById(folderId);
    } catch (err) {
      folder = null;
    }
  }

  if (!folder) {
    const existing = DriveApp.getFoldersByName(CONFIG.DRIVE_FOLDER_NAME);
    folder = existing.hasNext() ? existing.next() : DriveApp.createFolder(CONFIG.DRIVE_FOLDER_NAME);
    folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    props.setProperty(CONFIG.DRIVE_FOLDER_PROP_KEY, folder.getId());
  }

  return folder;
}

function savePrivateImage_(base64Data, mimeType, prefix) {
  if (!base64Data) return "";
  if (!CONFIG.ALLOWED_IMAGE_MIMES.includes(mimeType)) {
    throw new Error("Tipe file tidak diizinkan. Gunakan JPG, PNG, atau WEBP.");
  }
  const bytes = Utilities.base64Decode(base64Data);
  if (bytes.length > CONFIG.MAX_FILE_BYTES) {
    throw new Error("Ukuran gambar melebihi batas maksimal 3 MB.");
  }

  const folder = getOrCreatePrivateUploadFolder_();
  const blob = Utilities.newBlob(bytes, mimeType, prefix + "_" + Date.now());
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  return file.getId();
}

function buildInputJakartaIso_(dateStr, timeStr) {
  const dMatch = String(dateStr || "").trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!dMatch) {
    return nowJakartaIso_();
  }

  const yyyy = dMatch[1];
  const mm = dMatch[2];
  const dd = dMatch[3];

  const tRaw = String(timeStr || "").trim();
  const tMatch = tRaw.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!tMatch) {
    return nowJakartaIso_();
  }

  const hhNum = Number(tMatch[1]);
  const minNum = Number(tMatch[2]);
  const secNum = tMatch[3] ? Number(tMatch[3]) : 0;

  if (hhNum < 0 || hhNum > 23 || minNum < 0 || minNum > 59 || secNum < 0 || secNum > 59) {
    return nowJakartaIso_();
  }

  const hh = String(hhNum).padStart(2, "0");
  const min = String(minNum).padStart(2, "0");
  const sec = String(secNum).padStart(2, "0");

  return `${yyyy}-${mm}-${dd}T${hh}:${min}:${sec}+07:00`;
}

function createLostReport_(session, payload) {
  const actorUserId = String((session && session.user_id) || "").trim();
  if (!actorUserId) throw new Error("Sesi tidak memiliki user_id. Silakan masuk ulang.");

  const title = sanitizeStr_(payload.title);
  const categoryId = sanitizeStr_(payload.category_id);
  const city = sanitizeStr_(payload.city);
  const approxLoc = sanitizeStr_(payload.approximate_location);
  const lostDate = sanitizeStr_(payload.lost_date);
  const lostTime = sanitizeStr_(payload.lost_time);

  if (title.length < 3) throw new Error("Nama/judul barang hilang minimal 3 karakter.");
  if (!categoryId) throw new Error("Kategori barang wajib dipilih.");
  if (!city || !approxLoc) throw new Error("Kota administrasi dan lokasi perkiraan wajib diisi.");

  return withLock_(function () {
    const ss = getDb_();
    const sheet = ss.getSheetByName("LostReports");
    const lostId = "LST-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const eventIso = buildInputJakartaIso_(lostDate, lostTime);
    const photoId = savePrivateImage_(payload.photo_base64, payload.photo_mime, lostId);
    const initialStatus = session.role === "ADMIN" ? "AKTIF" : "MENUNGGU_VERIFIKASI";

    sheet.appendRow([
      lostId, actorUserId, title, categoryId,
      sanitizeStr_(payload.color), sanitizeStr_(payload.brand),
      sanitizeStr_(payload.public_description), sanitizeStr_(payload.private_item_details),
      photoId, lostDate, lostTime,
      city, sanitizeStr_(payload.district), approxLoc,
      Number(payload.latitude_approx || 0), Number(payload.longitude_approx || 0),
      initialStatus, false, eventIso, eventIso
    ]);
    SpreadsheetApp.flush();

    writeActivityLog_(actorUserId, session.role, "CREATE_LOST_REPORT", "LostReports", lostId);
    return { lost_id: lostId, user_id: actorUserId, status: initialStatus };
  });
}

function createFoundReport_(session, payload) {
  const actorUserId = String((session && session.user_id) || "").trim();
  if (!actorUserId) throw new Error("Sesi tidak memiliki user_id. Silakan masuk ulang.");

  const title = sanitizeStr_(payload.title);
  const categoryId = sanitizeStr_(payload.category_id);
  const city = sanitizeStr_(payload.city);
  const approxLoc = sanitizeStr_(payload.approximate_location);
  const storageLoc = sanitizeStr_(payload.secure_storage_location);
  const foundDate = sanitizeStr_(payload.found_date);
  const foundTime = sanitizeStr_(payload.found_time);

  if (title.length < 3) throw new Error("Nama/judul barang ditemukan minimal 3 karakter.");
  if (!categoryId) throw new Error("Kategori barang wajib dipilih.");
  if (!city || !approxLoc) throw new Error("Wilayah dan lokasi perkiraan wajib diisi.");

  return withLock_(function () {
    const ss = getDb_();
    const sheet = ss.getSheetByName("FoundReports");
    const foundId = "FND-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const eventIso = buildInputJakartaIso_(foundDate, foundTime);
    const photoId = savePrivateImage_(payload.photo_base64, payload.photo_mime, foundId);
    const initialStatus = ["ADMIN", "PETUGAS"].includes(session.role) ? "TERVERIFIKASI" : "MENUNGGU_VERIFIKASI";

    sheet.appendRow([
      foundId, actorUserId, title, categoryId,
      sanitizeStr_(payload.color), sanitizeStr_(payload.brand),
      sanitizeStr_(payload.public_description), sanitizeStr_(payload.private_item_details),
      sanitizeStr_(payload.verification_questions), photoId,
      foundDate, foundTime,
      city, sanitizeStr_(payload.district), approxLoc,
      Number(payload.latitude_approx || 0), Number(payload.longitude_approx || 0),
      storageLoc, initialStatus, false, eventIso, eventIso
    ]);
    SpreadsheetApp.flush();

    writeActivityLog_(actorUserId, session.role, "CREATE_FOUND_REPORT", "FoundReports", foundId);
    return { found_id: foundId, finder_id: actorUserId, status: initialStatus };
  });
}

function updateLostReportStatus_(session, payload) {
  const lostId = sanitizeStr_((payload && (payload.lost_id || payload.id)) || "").toUpperCase();
  const nextStatus = sanitizeStr_((payload && payload.status) || "SELESAI_DITERIMA").toUpperCase();
  if (!lostId) throw new Error("ID laporan kehilangan wajib diisi.");

  return withLock_(function () {
    const ss = getDb_();
    const sheet = ss.getSheetByName("LostReports");
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const statusIdx = headers.indexOf("status");
    const updatedIdx = headers.indexOf("updated_at");

    for (let i = 1; i < data.length; i++) {
      const obj = rowToObject_(headers, data[i]);
      if (String(obj.lost_id || "").toUpperCase() === lostId) {
        if (obj.user_id !== session.user_id && !["ADMIN", "PETUGAS"].includes(session.role)) {
          throw new Error("Anda tidak memiliki izin mengubah status laporan kehilangan ini.");
        }
        const rowIdx = i + 1;
        sheet.getRange(rowIdx, statusIdx + 1).setValue(nextStatus);
        if (updatedIdx !== -1) {
          sheet.getRange(rowIdx, updatedIdx + 1).setValue(nowJakartaIso_());
        }

        if (isReturnedStatus_(nextStatus)) {
          const tz = CONFIG.TIMEZONE || Session.getScriptTimeZone() || "Asia/Jakarta";
          appendToCompleteSheet_(ss, {
            id: obj.lost_id,
            report_type: "LOST",
            title: obj.title || "",
            category_id: obj.category_id || "",
            city: obj.city || "",
            approximate_location: obj.approximate_location || "",
            status: nextStatus,
            completed_at: Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss"),
            completed_by: session.user_id
          });
        }

        SpreadsheetApp.flush();
        writeActivityLog_(session.user_id, session.role, "UPDATE_LOST_STATUS", "LostReports", lostId);
        return { lost_id: obj.lost_id, status: nextStatus };
      }
    }
    throw new Error("Laporan kehilangan tidak ditemukan.");
  });
}

function updateFoundReportStatus_(session, payload) {
  const foundId = sanitizeStr_((payload && (payload.found_id || payload.id)) || "").toUpperCase();
  const nextStatus = sanitizeStr_((payload && payload.status) || "SUDAH_DIAMANKAN").toUpperCase();
  const allowed = ["SUDAH_DIAMANKAN", "DITERIMA_PEMILIK", "TERVERIFIKASI", "SERAH_TERIMA_SELESAI"];
  if (!foundId) throw new Error("ID laporan penemuan wajib diisi.");
  if (!allowed.includes(nextStatus)) throw new Error("Status laporan penemuan tidak valid.");

  return withLock_(function () {
    const ss = getDb_();
    const sheet = ss.getSheetByName("FoundReports");
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const statusIdx = headers.indexOf("status");
    const updatedIdx = headers.indexOf("updated_at");

    for (let i = 1; i < data.length; i++) {
      const obj = rowToObject_(headers, data[i]);
      if (String(obj.found_id || "").toUpperCase() === foundId) {
        if (obj.finder_id !== session.user_id && !["ADMIN", "PETUGAS"].includes(session.role)) {
          throw new Error("Anda tidak memiliki izin mengubah status laporan penemuan ini.");
        }
        const rowIdx = i + 1;
        sheet.getRange(rowIdx, statusIdx + 1).setValue(nextStatus);
        if (updatedIdx !== -1) {
          sheet.getRange(rowIdx, updatedIdx + 1).setValue(nowJakartaIso_());
        }

        if (isReturnedStatus_(nextStatus)) {
          const tz = CONFIG.TIMEZONE || Session.getScriptTimeZone() || "Asia/Jakarta";
          appendToCompleteSheet_(ss, {
            id: obj.found_id,
            report_type: "FOUND",
            title: obj.title || "",
            category_id: obj.category_id || "",
            city: obj.city || "",
            approximate_location: obj.approximate_location || "",
            status: nextStatus,
            completed_at: Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss"),
            completed_by: session.user_id
          });
        }

        SpreadsheetApp.flush();
        writeActivityLog_(session.user_id, session.role, "UPDATE_FOUND_STATUS", "FoundReports", foundId);
        return { found_id: obj.found_id, status: nextStatus };
      }
    }
    throw new Error("Laporan penemuan tidak ditemukan.");
  });
}

function updateReport_(session, payload) {
  const id = sanitizeStr_(payload.id);
  return withLock_(function () {
    const ss = getDb_();
    const isLost = id.startsWith("LST-");
    const sheet = ss.getSheetByName(isLost ? "LostReports" : "FoundReports");
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const ownerField = isLost ? "user_id" : "finder_id";

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        const obj = rowToObject_(headers, data[i]);
        if (obj[ownerField] !== session.user_id && !["ADMIN", "PETUGAS"].includes(session.role)) {
          throw new Error("Anda tidak memiliki izin mengubah laporan ini.");
        }
        const rowIdx = i + 1;
        if (payload.title) sheet.getRange(rowIdx, headers.indexOf("title") + 1).setValue(sanitizeStr_(payload.title));
        if (payload.public_description) {
          sheet.getRange(rowIdx, headers.indexOf("public_description") + 1).setValue(sanitizeStr_(payload.public_description));
        }
        sheet.getRange(rowIdx, headers.indexOf("updated_at") + 1).setValue(nowJakartaIso_());
        writeActivityLog_(session.user_id, session.role, "UPDATE_REPORT", sheet.getName(), id);
        return { id: id, updated: true };
      }
    }
    throw new Error("Laporan tidak ditemukan.");
  });
}

function deleteOwnReport_(session, payload) {
  const id = sanitizeStr_(payload.id);
  return withLock_(function () {
    const ss = getDb_();
    const isLost = id.startsWith("LST-");
    const sheet = ss.getSheetByName(isLost ? "LostReports" : "FoundReports");
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const ownerField = isLost ? "user_id" : "finder_id";

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        const obj = rowToObject_(headers, data[i]);
        if (obj[ownerField] !== session.user_id && session.role !== "ADMIN") {
          throw new Error("Anda tidak berhak menghapus laporan milik pengguna lain.");
        }
        sheet.deleteRow(i + 1);
        writeActivityLog_(session.user_id, session.role, "DELETE_REPORT", sheet.getName(), id);
        return { id: id, deleted: true };
      }
    }
    throw new Error("Laporan tidak ditemukan.");
  });
}

function approveReport_(session, payload) {
  return moderateReportInternal_(session, payload, "APPROVE");
}

function rejectReport_(session, payload) {
  return moderateReportInternal_(session, payload, "REJECT");
}

function moderateReportInternal_(session, payload, mode) {
  const id = sanitizeStr_(payload.id);
  return withLock_(function () {
    const ss = getDb_();
    const isLost = id.startsWith("LST-");
    const sheet = ss.getSheetByName(isLost ? "LostReports" : "FoundReports");
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const statusCol = headers.indexOf("status") + 1;
    const updatedCol = headers.indexOf("updated_at") + 1;

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        const obj = rowToObject_(headers, data[i]);
        const newStatus = mode === "APPROVE"
          ? (isLost ? "AKTIF" : "TERVERIFIKASI")
          : "DITOLAK";
        sheet.getRange(i + 1, statusCol).setValue(newStatus);
        sheet.getRange(i + 1, updatedCol).setValue(nowJakartaIso_());

        const ownerId = isLost ? obj.user_id : obj.finder_id;
        createNotificationInternal_(
          ss, ownerId,
          mode === "APPROVE" ? "Laporan Diverifikasi" : "Laporan Ditolak Moderasi",
          "Laporan " + id + " (" + obj.title + ") berstatus: " + newStatus + ".",
          "REPORT_MODERATION", id
        );

        writeActivityLog_(session.user_id, session.role, "MODERATE_" + mode, sheet.getName(), id);
        return { id: id, status: newStatus };
      }
    }
    throw new Error("Laporan tidak ditemukan.");
  });
}

function completeHandover_(session, payload) {
  requireRole_(session, ["ADMIN", "PETUGAS"]);

  const rawId = sanitizeStr_((payload && (payload.id || payload.report_id)) || "").trim().toUpperCase();
  const explicitType = sanitizeStr_((payload && payload.report_type) || "").trim().toUpperCase();

  if (!rawId) {
    throw new Error("ID laporan wajib diisi.");
  }

  let reportType = explicitType;
  if (reportType !== "LOST" && reportType !== "FOUND") {
    if (rawId.startsWith("LST-")) reportType = "LOST";
    else if (rawId.startsWith("FND-")) reportType = "FOUND";
  }

  return withLock_(function () {
    const ss = getTargetSpreadsheet_();
    const candidates = [];
    if (reportType === "LOST") {
      candidates.push({ sheetName: "LostReports", idCol: "lost_id", type: "LOST" });
    } else if (reportType === "FOUND") {
      candidates.push({ sheetName: "FoundReports", idCol: "found_id", type: "FOUND" });
    } else {
      candidates.push({ sheetName: "LostReports", idCol: "lost_id", type: "LOST" });
      candidates.push({ sheetName: "FoundReports", idCol: "found_id", type: "FOUND" });
    }

    const tz = CONFIG.TIMEZONE || Session.getScriptTimeZone() || "Asia/Jakarta";
    const nowStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");
    const newStatus = "SERAH_TERIMA_SELESAI";

    for (let c = 0; c < candidates.length; c++) {
      const info = candidates[c];
      const sheet = ss.getSheetByName(info.sheetName);
      if (!sheet) continue;

      const lastRow = sheet.getLastRow();
      const lastCol = sheet.getLastColumn();
      if (lastRow < 2 || lastCol < 1) continue;

      const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
        return String(h || "").trim();
      });

      const idIdx = headers.indexOf(info.idCol) !== -1 ? headers.indexOf(info.idCol) : headers.indexOf("id");
      const statusIdx = headers.indexOf("status");
      const updatedIdx = headers.indexOf("updated_at");
      if (idIdx === -1 || statusIdx === -1) continue;

      const dataRows = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
      for (let r = 0; r < dataRows.length; r++) {
        const cellId = String(dataRows[r][idIdx] || "").trim().toUpperCase();
        if (cellId === rawId) {
          const sheetRowNumber = r + 2;
          sheet.getRange(sheetRowNumber, statusIdx + 1).setValue(newStatus);
          if (updatedIdx !== -1) {
            sheet.getRange(sheetRowNumber, updatedIdx + 1).setValue(nowJakartaIso_());
          }

          const rowMap = {};
          for (let h = 0; h < headers.length; h++) {
            if (headers[h]) rowMap[headers[h]] = dataRows[r][h];
          }

          appendToCompleteSheet_(ss, {
            id: rawId,
            report_type: info.type,
            title: rowMap.title || "",
            category_id: rowMap.category_id || rowMap.category || "",
            city: rowMap.city || "",
            approximate_location: rowMap.approximate_location || "",
            status: newStatus,
            completed_at: nowStr,
            completed_by: session.user_id || "ADMIN"
          });

          SpreadsheetApp.flush();
          writeActivityLog_(session.user_id, session.role, "COMPLETE_HANDOVER", "Complete", rawId);

          return {
            id: rawId,
            report_type: info.type,
            status: newStatus,
            completed_at: nowStr,
            sheet: "Complete"
          };
        }
      }
    }

    throw new Error("Laporan dengan ID " + rawId + " tidak ditemukan di sheet.");
  });
}

function appendToCompleteSheet_(ss, record) {
  let completeSheet = ss.getSheetByName("Complete");
  const expectedHeaders = SCHEMAS.Complete;

  if (!completeSheet) {
    completeSheet = ss.insertSheet("Complete");
  }

  if (completeSheet.getLastRow() === 0) {
    completeSheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    completeSheet.getRange(1, 1, 1, expectedHeaders.length)
      .setFontWeight("bold")
      .setBackground("#245B45")
      .setFontColor("#FFFFFF");
    completeSheet.setFrozenRows(1);
  }

  const lastCol = Math.max(completeSheet.getLastColumn(), expectedHeaders.length);
  const headers = completeSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
    return String(h || "").trim();
  });

  if (completeSheet.getLastRow() >= 2) {
    const idColIdx = headers.indexOf("id");
    if (idColIdx !== -1) {
      const existingIds = completeSheet
        .getRange(2, idColIdx + 1, completeSheet.getLastRow() - 1, 1)
        .getValues()
        .map(function (row) { return String(row[0] || "").trim().toUpperCase(); });
      if (existingIds.indexOf(record.id) !== -1) {
        return;
      }
    }
  }

  const rowToAppend = headers.map(function (h) {
    return record[h] !== undefined ? record[h] : "";
  });
  completeSheet.appendRow(rowToAppend);
}

function createClaim_(session, payload) {
  const foundId = sanitizeStr_(payload.found_id);
  const lostId = sanitizeStr_(payload.lost_id || "");
  const answers = sanitizeStr_(payload.verification_answers);
  let claimantPhone = sanitizeStr_(payload.claimant_phone || payload.phone || "");

  if (!foundId) throw new Error("ID laporan barang temuan wajib diisi.");
  if (answers.length < 10) {
    throw new Error("Jawaban verifikasi kepemilikan wajib diisi secara jelas (minimal 10 karakter).");
  }

  return withLock_(function () {
    const ss = getDb_();
    const found = getSheetObjects_(ss.getSheetByName("FoundReports")).find(function (f) { return f.found_id === foundId; });
    if (!found) throw new Error("Barang temuan tidak ditemukan.");
    if (found.finder_id === session.user_id) {
      throw new Error("Anda tidak dapat mengajukan klaim atas laporan temuan Anda sendiri.");
    }

    if (!claimantPhone) {
      const userObj = getSheetObjects_(ss.getSheetByName("Users")).find(function (u) {
        return u.user_id === session.user_id;
      });
      if (userObj && userObj.phone_encrypted) {
        claimantPhone = sanitizeStr_(userObj.phone_encrypted);
      }
    }

    const claimId = "CLM-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const now = nowJakartaIso_();
    const proofFileId = savePrivateImage_(payload.proof_base64, payload.proof_mime, claimId);

    ss.getSheetByName("Claims").appendRow([
      claimId, lostId, foundId, session.user_id, claimantPhone,
      answers, proofFileId, "MENUNGGU_VERIFIKASI", "", "", now, now
    ]);
    SpreadsheetApp.flush();

    createNotificationInternal_(
      ss, found.finder_id,
      "Pengajuan Klaim Baru (" + claimId + ")",
      "Pengguna mengajukan klaim atas barang '" + found.title + "'" + (claimantPhone ? " (Kontak: " + claimantPhone + ")" : "") + ". Periksa jawaban verifikasi di dashboard.",
      "CLAIM_SUBMITTED", claimId
    );

    writeActivityLog_(session.user_id, session.role, "CREATE_CLAIM", "Claims", claimId);
    return { claim_id: claimId, claimant_phone: claimantPhone, status: "MENUNGGU_VERIFIKASI" };
  });
}

function reviewClaim_(session, payload) {
  const claimId = sanitizeStr_(payload.claim_id);
  const decision = sanitizeStr_(payload.decision).toUpperCase();
  const notes = sanitizeStr_(payload.review_notes || "");
  const meetingPoint = sanitizeStr_(payload.meeting_point_public || "Pos Keamanan / Layanan Pelanggan Lokasi Terdekat");
  const scheduledAt = sanitizeStr_(payload.scheduled_at || "");

  if (!["APPROVED", "REJECTED"].includes(decision)) {
    throw new Error("Keputusan klaim tidak valid.");
  }

  return withLock_(function () {
    const ss = getDb_();
    const claimSheet = ss.getSheetByName("Claims");
    const data = claimSheet.getDataRange().getValues();
    const headers = data[0];

    let rowIdx = -1;
    let claim = null;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === claimId) {
        rowIdx = i + 1;
        claim = rowToObject_(headers, data[i]);
        break;
      }
    }
    if (!claim) throw new Error("Data klaim tidak ditemukan.");

    const found = getSheetObjects_(ss.getSheetByName("FoundReports")).find(function (f) { return f.found_id === claim.found_id; });
    const authorized = ["ADMIN", "PETUGAS"].includes(session.role) || (found && found.finder_id === session.user_id);
    if (!authorized) {
      throw new Error("Anda tidak berwenang meninjau klaim ini.");
    }

    const now = nowJakartaIso_();
    const newStatus = decision === "APPROVED" ? "DISETUJUI" : "DITOLAK";

    claimSheet.getRange(rowIdx, headers.indexOf("claim_status") + 1).setValue(newStatus);
    claimSheet.getRange(rowIdx, headers.indexOf("reviewed_by") + 1).setValue(session.user_id);
    claimSheet.getRange(rowIdx, headers.indexOf("review_notes_private") + 1).setValue(notes);
    claimSheet.getRange(rowIdx, headers.indexOf("updated_at") + 1).setValue(now);

    let handoverId = "";
    if (decision === "APPROVED") {
      handoverId = "HND-" + Utilities.getUuid().slice(0, 8).toUpperCase();
      const qrToken = "KETEMU-HND-" + Utilities.getUuid().slice(0, 10).toUpperCase();
      ss.getSheetByName("HandoverRecords").appendRow([
        handoverId, claimId, "", meetingPoint, scheduledAt, qrToken,
        false, false, false, "", "DIJADWALKAN", now
      ]);
    }

    createNotificationInternal_(
      ss, claim.claimant_id,
      decision === "APPROVED" ? "Klaim Disetujui — Jadwal Penyerahan Dibuat" : "Klaim Belum Disetujui",
      decision === "APPROVED"
        ? "Klaim " + claimId + " disetujui. Titik penyerahan umum: " + meetingPoint + (scheduledAt ? " (" + scheduledAt + ")" : "")
        : "Jawaban verifikasi belum memenuhi persyaratan kepemilikan.",
      "CLAIM_REVIEWED", claimId
    );

    writeActivityLog_(session.user_id, session.role, "REVIEW_CLAIM_" + decision, "Claims", claimId);
    return { claim_id: claimId, status: newStatus, handover_id: handoverId };
  });
}

function assignOfficer_(session, payload) {
  const claimId = sanitizeStr_(payload.claim_id);
  const officerId = sanitizeStr_(payload.officer_id);
  if (!claimId || !officerId) throw new Error("ID klaim dan ID petugas wajib diisi.");

  return withLock_(function () {
    const ss = getDb_();
    const claim = getSheetObjects_(ss.getSheetByName("Claims")).find(function (c) { return c.claim_id === claimId; });
    if (!claim) throw new Error("Klaim tidak ditemukan.");

    const officer = getSheetObjects_(ss.getSheetByName("Officers")).find(function (o) { return o.officer_id === officerId; });
    if (!officer) throw new Error("Petugas tidak ditemukan.");

    const assignmentId = "ASG-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const now = nowJakartaIso_();
    ss.getSheetByName("Assignments").appendRow([
      assignmentId, claimId, claim.found_id, officerId, session.user_id, "ASSIGNED", now
    ]);

    const hSheet = ss.getSheetByName("HandoverRecords");
    const hData = hSheet.getDataRange().getValues();
    const hHeaders = hData[0];
    const hClaimIdx = hHeaders.indexOf("claim_id");
    const hOfficerIdx = hHeaders.indexOf("officer_id");
    for (let i = 1; i < hData.length; i++) {
      if (hData[i][hClaimIdx] === claimId) {
        hSheet.getRange(i + 1, hOfficerIdx + 1).setValue(officerId);
        break;
      }
    }

    createNotificationInternal_(
      ss, officer.user_id,
      "Tugas Verifikasi & Serah Terima Baru",
      "Anda ditugaskan mendampingi penyerahan untuk klaim " + claimId + ".",
      "OFFICER_ASSIGNED", assignmentId
    );

    writeActivityLog_(session.user_id, session.role, "ASSIGN_OFFICER", "Assignments", assignmentId);
    return { assignment_id: assignmentId, officer_id: officerId };
  });
}

function updateHandover_(session, payload) {
  const handoverId = sanitizeStr_(payload.handover_id);
  const confirmRole = sanitizeStr_(payload.confirm_role || "").toUpperCase();
  if (!handoverId) throw new Error("ID serah terima wajib diisi.");

  return withLock_(function () {
    const ss = getDb_();
    const sheet = ss.getSheetByName("HandoverRecords");
    const data = sheet.getDataRange().getValues();
    const headers = data[0];

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === handoverId) {
        const rowIdx = i + 1;

        if (confirmRole === "FINDER") {
          sheet.getRange(rowIdx, headers.indexOf("finder_confirmed") + 1).setValue(true);
        } else if (confirmRole === "CLAIMANT" || confirmRole === "RECEIVER") {
          sheet.getRange(rowIdx, headers.indexOf("claimant_confirmed") + 1).setValue(true);
        } else if (["ADMIN", "PETUGAS"].includes(session.role)) {
          sheet.getRange(rowIdx, headers.indexOf("finder_confirmed") + 1).setValue(true);
          sheet.getRange(rowIdx, headers.indexOf("claimant_confirmed") + 1).setValue(true);
        }

        if (payload.proof_base64 && payload.proof_mime) {
          const proofId = savePrivateImage_(payload.proof_base64, payload.proof_mime, handoverId);
          sheet.getRange(rowIdx, headers.indexOf("proof_file_id") + 1).setValue(proofId);
        }

        const updatedRow = sheet.getRange(rowIdx, 1, 1, headers.length).getValues()[0];
        const obj = rowToObject_(headers, updatedRow);
        let newStatus = obj.handover_status;

        const finderOk = obj.finder_confirmed === true || String(obj.finder_confirmed).toUpperCase() === "TRUE";
        const receiverOk = obj.claimant_confirmed === true || String(obj.claimant_confirmed).toUpperCase() === "TRUE";

        if (finderOk && receiverOk) {
          newStatus = "SELESAI";
          sheet.getRange(rowIdx, headers.indexOf("handover_status") + 1).setValue("SELESAI");

          const claimId = String(obj.claim_id || "").trim();
          const claimRow = getSheetObjects_(ss.getSheetByName("Claims")).find(function (c) {
            return String(c.claim_id || "").trim() === claimId;
          });

          if (claimRow && claimRow.found_id) {
            const foundSheet = ss.getSheetByName("FoundReports");
            const fData = foundSheet.getDataRange().getValues();
            const fHeaders = fData[0];
            const fIdIdx = fHeaders.indexOf("found_id");
            const fStatusIdx = fHeaders.indexOf("status");
            const fUpdatedIdx = fHeaders.indexOf("updated_at");
            const tz = CONFIG.TIMEZONE || Session.getScriptTimeZone() || "Asia/Jakarta";
            const nowStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");

            for (let f = 1; f < fData.length; f++) {
              if (String(fData[f][fIdIdx] || "").trim() === String(claimRow.found_id).trim()) {
                const fObj = rowToObject_(fHeaders, fData[f]);
                foundSheet.getRange(f + 1, fStatusIdx + 1).setValue("SERAH_TERIMA_SELESAI");
                if (fUpdatedIdx !== -1) foundSheet.getRange(f + 1, fUpdatedIdx + 1).setValue(nowJakartaIso_());
                appendToCompleteSheet_(ss, {
                  id: String(claimRow.found_id).trim(),
                  report_type: "FOUND",
                  title: fObj.title || "",
                  category_id: fObj.category_id || "",
                  city: fObj.city || "",
                  approximate_location: fObj.approximate_location || "",
                  status: "SERAH_TERIMA_SELESAI",
                  completed_at: nowStr,
                  completed_by: session.user_id
                });
                break;
              }
            }
          }
        }
        writeActivityLog_(session.user_id, session.role, "UPDATE_HANDOVER", "HandoverRecords", handoverId);
        return { handover_id: handoverId, handover_status: newStatus };
      }
    }
    throw new Error("Catatan serah terima tidak ditemukan.");
  });
}

function getHandovers_(session) {
  const ss = getDb_();
  const handovers = getSheetObjects_(ss.getSheetByName("HandoverRecords"));
  const claims = getSheetObjects_(ss.getSheetByName("Claims"));
  const foundReports = getSheetObjects_(ss.getSheetByName("FoundReports"));
  const assignments = getSheetObjects_(ss.getSheetByName("Assignments"));
  const officers = getSheetObjects_(ss.getSheetByName("Officers"));

  const claimMap = new Map();
  claims.forEach(function (c) {
    if (c.claim_id) claimMap.set(String(c.claim_id), c);
  });

  const foundMap = new Map();
  foundReports.forEach(function (f) {
    if (f.found_id) foundMap.set(String(f.found_id), f);
  });

  const assignByClaim = new Map();
  assignments.forEach(function (a) {
    if (a.claim_id) assignByClaim.set(String(a.claim_id), a);
  });

  const officerByUserId = new Map();
  officers.forEach(function (o) {
    if (o.user_id) officerByUserId.set(String(o.user_id), String(o.officer_id || ""));
  });

  const myOfficerId = officerByUserId.get(String(session.user_id)) || "";
  const isStaff = ["ADMIN", "PETUGAS"].includes(String(session.role || "").toUpperCase());

  return handovers
    .map(function (h) {
      const claim = claimMap.get(String(h.claim_id || "")) || {};
      const found = foundMap.get(String(claim.found_id || "")) || {};
      const assign = assignByClaim.get(String(h.claim_id || "")) || {};
      const resolvedOfficerId = String(h.officer_id || assign.officer_id || "").trim();

      return Object.assign({}, h, {
        officer_id: resolvedOfficerId,
        found_id: String(claim.found_id || "").trim(),
        found_title: String(found.title || "").trim(),
        finder_id: String(found.finder_id || "").trim(),
        claimant_id: String(claim.claimant_id || "").trim(),
        finder_confirmed: h.finder_confirmed === true || String(h.finder_confirmed).toUpperCase() === "TRUE",
        claimant_confirmed: h.claimant_confirmed === true || String(h.claimant_confirmed).toUpperCase() === "TRUE",
        officer_confirmed: h.officer_confirmed === true || String(h.officer_confirmed).toUpperCase() === "TRUE"
      });
    })
    .filter(function (item) {
      if (isStaff) return true;
      return (
        item.finder_id === session.user_id ||
        item.claimant_id === session.user_id ||
        (myOfficerId && item.officer_id === myOfficerId)
      );
    })
    .reverse();
}

function getClaimProofPhoto_(session, payload) {
  const claimId = sanitizeStr_((payload && payload.claim_id) || "");
  if (!claimId) throw new Error("ID klaim wajib diisi.");

  const ss = getDb_();
  const claim = getSheetObjects_(ss.getSheetByName("Claims")).find(function (c) {
    return String(c.claim_id || "") === claimId;
  });
  if (!claim) throw new Error("Data klaim tidak ditemukan.");

  const found = getSheetObjects_(ss.getSheetByName("FoundReports")).find(function (f) {
    return String(f.found_id || "") === String(claim.found_id || "");
  });

  const isStaff = ["ADMIN", "PETUGAS"].includes(String(session.role || "").toUpperCase());
  const isOwner =
    session.user_id === claim.claimant_id ||
    (found && session.user_id === found.finder_id);

  if (!isStaff && !isOwner) {
    throw new Error("Anda tidak memiliki akses melihat bukti klaim ini.");
  }

  const fileId = sanitizeStr_(claim.supporting_file_id || "");
  if (!fileId) return { has_photo: false, data_url: "" };

  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  const mimeType = blob.getContentType() || "image/jpeg";
  return {
    has_photo: true,
    file_id: fileId,
    mime_type: mimeType,
    data_url: "data:" + mimeType + ";base64," + Utilities.base64Encode(blob.getBytes())
  };
}

function getDashboardData_(session) {
  const ss = getDb_();
  const lost = getSheetObjects_(ss.getSheetByName("LostReports"));
  const found = getSheetObjects_(ss.getSheetByName("FoundReports"));
  const claims = getSheetObjects_(ss.getSheetByName("Claims"));
  const users = getSheetObjects_(ss.getSheetByName("Users"));
  const userPhoneMap = new Map();
  users.forEach(function (u) {
    if (u.user_id) {
      userPhoneMap.set(String(u.user_id), String(u.phone_encrypted || ""));
    }
  });

  const enrichedClaims = claims.map(function (c) {
    const fallbackPhone = userPhoneMap.get(String(c.claimant_id || "")) || "";
    const resolvedPhone = String(c.claimant_phone || fallbackPhone || "").trim();
    return Object.assign({}, c, {
      claimant_phone: resolvedPhone,
      phone: resolvedPhone
    });
  });

  const notifs = getSheetObjects_(ss.getSheetByName("Notifications")).filter(function (n) {
    return n.user_id === session.user_id;
  });

  const myLost = lost.filter(function (r) { return r.user_id === session.user_id; });
  const myFound = found.filter(function (r) { return r.finder_id === session.user_id; });
  const myClaims = enrichedClaims.filter(function (c) { return c.claimant_id === session.user_id; });

  const myFoundIds = new Set(myFound.map(function (f) { return f.found_id; }));
  const incomingClaims = enrichedClaims.filter(function (c) { return myFoundIds.has(c.found_id); });

  const smartMatches = getSmartMatches_(session, {});

  return {
    my_lost: myLost,
    my_found: myFound,
    my_claims: myClaims,
    incoming_claims: incomingClaims,
    smart_matches: smartMatches,
    unread_notifications: notifs.filter(function (n) { return !n.is_read; }).length,
    notifications: notifs.slice(-15).reverse()
  };
}

function getNotifications_(session) {
  return getSheetObjects_(getDb_().getSheetByName("Notifications"))
    .filter(function (n) { return n.user_id === session.user_id; })
    .reverse();
}

function markNotificationRead_(session, payload) {
  const notifId = sanitizeStr_(payload.notification_id);
  return withLock_(function () {
    const ss = getDb_();
    const sheet = ss.getSheetByName("Notifications");
    const data = sheet.getDataRange().getValues();
    const headers = data[0] || [];
    const readIdx = headers.indexOf("is_read");
    const readCol = readIdx !== -1 ? readIdx + 1 : 7;

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === notifId && data[i][1] === session.user_id) {
        sheet.getRange(i + 1, readCol).setValue(true);
        return { notification_id: notifId, is_read: true };
      }
    }
    throw new Error("Notifikasi tidak ditemukan.");
  });
}

function reportAbuse_(session, payload) {
  const targetType = sanitizeStr_(payload.target_type || "REPORT");
  const targetId = sanitizeStr_(payload.target_id || "");
  const reason = sanitizeStr_(payload.reason_category || "PENIPUAN_TEBUSAN");
  const details = sanitizeStr_(payload.details || "");

  if (details.length < 8) {
    throw new Error("Jelaskan indikasi penyalahgunaan minimal 8 karakter.");
  }

  return withLock_(function () {
    const ss = getDb_();
    const abuseId = "ABS-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    ss.getSheetByName("AbuseReports").appendRow([
      abuseId, session.user_id, targetType, targetId,
      reason, details, "OPEN", "", nowJakartaIso_()
    ]);
    writeActivityLog_(session.user_id, session.role, "REPORT_ABUSE", "AbuseReports", abuseId);
    return { abuse_id: abuseId, status: "OPEN" };
  });
}

function normalizeReportStatus_(statusVal) {
  const s = String(statusVal || "").trim().toUpperCase();
  return s || "MENUNGGU_VERIFIKASI";
}

function isDemoFlag_(val) {
  if (val === true) return true;
  const s = String(val || "").trim().toUpperCase();
  return s === "TRUE" || s === "1" || s === "DEMO" || s === "YA";
}

function readSheetObjectsWithDisplayTime_(sheetOrName, timeCols) {
  let sheet = null;
  if (sheetOrName && typeof sheetOrName.getDataRange === "function") {
    sheet = sheetOrName;
  } else if (sheetOrName) {
    const ss = getTargetSpreadsheet_();
    sheet = ss ? ss.getSheetByName(String(sheetOrName)) : null;
  }
  if (!sheet) return [];

  const range = sheet.getDataRange();
  const values = range.getValues();
  if (!values || values.length < 2) return [];

  const displayValues = range.getDisplayValues();
  const headers = values[0].map(function (h) {
    return String(h || "").trim();
  });

  const timeSet = new Set(Array.isArray(timeCols) ? timeCols : []);
  const tz = CONFIG.TIMEZONE || Session.getScriptTimeZone() || "Asia/Jakarta";

  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const rowVals = values[i];
    const rowDisp = displayValues[i] || [];
    const hasAnyValue = rowVals.some(function (cell) {
      return String(cell || "").trim() !== "";
    });
    if (!hasAnyValue) continue;

    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      const key = headers[c];
      if (!key) continue;

      let val = rowVals[c];
      if (timeSet.has(key) && Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
        val = Utilities.formatDate(val, tz, "HH:mm");
      }
      obj[key] = val;
      obj[key + "_display"] = rowDisp[c] !== undefined ? rowDisp[c] : val;
    }
    rows.push(obj);
  }
  return rows;
}

function getTargetSpreadsheet_() {
  if (CONFIG && CONFIG.FIXED_SPREADSHEET_ID) {
    return SpreadsheetApp.openById(CONFIG.FIXED_SPREADSHEET_ID);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getAdminReports_(session, payload) {
  requireRole_(session, ["ADMIN"]);
  const ss = getTargetSpreadsheet_();
  const statusFilter = String((payload && payload.status) || "ALL").trim().toUpperCase();
  const typeFilter = String((payload && payload.type) || "ALL").trim().toUpperCase();

  const lostSheet = ss.getSheetByName("LostReports");
  const foundSheet = ss.getSheetByName("FoundReports");
  const completeSheet = ss.getSheetByName("Complete");

  const lostRows = readSheetObjectsWithDisplayTime_(lostSheet, ["lost_time"])
    .filter(function (r) { return Boolean(r.lost_id || r.title); })
    .map(function (r) {
      return {
        id: String(r.lost_id || "").trim(),
        report_type: "LOST",
        title: String(r.title || "").trim(),
        category_id: String(r.category_id || "").trim(),
        city: String(r.city || "").trim(),
        approximate_location: String(r.approximate_location || "").trim(),
        date: normalizeSheetDate_(r.lost_date),
        time: String(r.lost_time || "").trim(),
        status: normalizeReportStatus_(r.status),
        is_demo: isDemoFlag_(r.is_demo)
      };
    });

  const foundRows = readSheetObjectsWithDisplayTime_(foundSheet, ["found_time"])
    .filter(function (r) { return Boolean(r.found_id || r.title); })
    .map(function (r) {
      return {
        id: String(r.found_id || "").trim(),
        report_type: "FOUND",
        title: String(r.title || "").trim(),
        category_id: String(r.category_id || "").trim(),
        city: String(r.city || "").trim(),
        approximate_location: String(r.approximate_location || "").trim(),
        date: normalizeSheetDate_(r.found_date),
        time: String(r.found_time || "").trim(),
        status: normalizeReportStatus_(r.status),
        is_demo: isDemoFlag_(r.is_demo)
      };
    });

  const completeRows = readSheetObjectsWithDisplayTime_(completeSheet, [])
    .filter(function (r) { return Boolean(r.id || r.title); })
    .map(function (r) {
      const rowId = String(r.id || "").trim();
      let inferredType = String(r.report_type || "").trim().toUpperCase();
      if (inferredType !== "LOST" && inferredType !== "FOUND") {
        if (rowId.toUpperCase().indexOf("LST-") === 0) inferredType = "LOST";
        else if (rowId.toUpperCase().indexOf("FND-") === 0) inferredType = "FOUND";
        else inferredType = "UNKNOWN";
      }
      const rawCompletedAt = String(r.completed_at_display || r.completed_at || "").trim();
      return {
        id: rowId,
        report_type: inferredType,
        title: String(r.title || "").trim(),
        category_id: String(r.category_id || "").trim(),
        city: String(r.city || "").trim(),
        approximate_location: String(r.approximate_location || "").trim(),
        date: normalizeSheetDate_(r.completed_at) || rawCompletedAt,
        completed_at: rawCompletedAt,
        completed_by: String(r.completed_by || "").trim(),
        time: "",
        status: normalizeReportStatus_(r.status),
        is_demo: false,
        from_complete: true
      };
    });

  const mergedMap = new Map();
  lostRows.concat(foundRows).forEach(function (item) {
    const key = String(item.id || "").trim().toUpperCase();
    if (key) mergedMap.set(key, item);
  });

  completeRows.forEach(function (cItem) {
    const key = String(cItem.id || "").trim().toUpperCase();
    if (!key) return;
    const existing = mergedMap.get(key);
    mergedMap.set(key, Object.assign({}, existing || {}, cItem, {
      status: cItem.status || (existing ? existing.status : "")
    }));
  });

  let combined = Array.from(mergedMap.values());

  if (typeFilter === "LOST" || typeFilter === "FOUND") {
    combined = combined.filter(function (item) { return item.report_type === typeFilter; });
  }

  if (statusFilter && statusFilter !== "ALL") {
    if (statusFilter === "MENUNGGU_VERIFIKASI") {
      combined = combined.filter(function (item) {
        const st = String(item.status || "").toUpperCase();
        return st === "MENUNGGU_VERIFIKASI" || st === "PENDING" || st === "BARU" || st === "BELUM_DISETUJUI";
      });
    } else if (statusFilter === "SERAH_TERIMA_SELESAI") {
      const returnedSet = new Set([
        "SERAH_TERIMA_SELESAI",
        "SELESAI_DITERIMA",
        "DITERIMA_PEMILIK",
        "SELESAI",
        "DIKEMBALIKAN",
        "COMPLETED",
        "RETURNED"
      ]);
      combined = combined.filter(function (item) {
        return item.from_complete === true || returnedSet.has(String(item.status || "").trim().toUpperCase());
      });
    } else {
      combined = combined.filter(function (item) {
        return String(item.status || "").toUpperCase() === statusFilter;
      });
    }
  }

  return combined;
}

function getAdminUsers_(session, payload) {
  requireRole_(session, ["ADMIN"]);
  const ss = getTargetSpreadsheet_();
  const userSheet = ss.getSheetByName("Users");
  if (!userSheet) return [];

  const roleFilter = String((payload && payload.role) || "ALL").trim().toUpperCase();
  const q = String((payload && payload.q) || "").trim().toLowerCase();

  return getSheetObjects_(userSheet)
    .filter(function (u) {
      return Boolean(String(u.user_id || u.email || "").trim());
    })
    .map(function (u) {
      const phoneVal = String(u.phone_encrypted || u.phone || "").trim();
      return {
        user_id: String(u.user_id || "").trim(),
        full_name: String(u.full_name || "").trim(),
        email: String(u.email || "").trim(),
        phone: phoneVal,
        phone_encrypted: phoneVal,
        role: String(u.role || "USER").trim().toUpperCase(),
        region_id: String(u.region_id || "").trim(),
        status: String(u.status || "ACTIVE").trim().toUpperCase(),
        created_at: String(u.created_at || "").trim(),
        updated_at: String(u.updated_at || "").trim()
      };
    })
    .filter(function (u) {
      if (roleFilter && roleFilter !== "ALL" && u.role !== roleFilter) {
        return false;
      }
      if (q) {
        const hay = (u.user_id + " " + u.full_name + " " + u.email + " " + u.phone + " " + u.role).toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
}

function getAdminClaims_(session, payload) {
  requireRole_(session, ["ADMIN", "PETUGAS"]);
  const ss = getTargetSpreadsheet_();
  const claimSheet = ss.getSheetByName("Claims");
  if (!claimSheet) return [];

  const statusFilter = String((payload && payload.status) || "ALL").trim().toUpperCase();
  const q = String((payload && payload.q) || "").trim().toLowerCase();

  const users = getSheetObjects_(ss.getSheetByName("Users"));
  const userMap = new Map();
  users.forEach(function (u) {
    if (u.user_id) {
      userMap.set(String(u.user_id).trim(), {
        full_name: String(u.full_name || "").trim(),
        email: String(u.email || "").trim(),
        phone: String(u.phone_encrypted || u.phone || "").trim()
      });
    }
  });

  const foundRows = getSheetObjects_(ss.getSheetByName("FoundReports"));
  const foundMap = new Map();
  foundRows.forEach(function (f) {
    if (f.found_id) {
      foundMap.set(String(f.found_id).trim(), {
        title: String(f.title || "").trim(),
        city: String(f.city || "").trim(),
        approximate_location: String(f.approximate_location || "").trim(),
        status: String(f.status || "").trim()
      });
    }
  });

  const handovers = getSheetObjects_(ss.getSheetByName("HandoverRecords"));
  const handoverByClaim = new Map();
  handovers.forEach(function (h) {
    if (h.claim_id) {
      handoverByClaim.set(String(h.claim_id).trim(), {
        handover_id: String(h.handover_id || "").trim(),
        officer_id: String(h.officer_id || "").trim(),
        meeting_point_public: String(h.meeting_point_public || "").trim(),
        handover_status: String(h.handover_status || "").trim()
      });
    }
  });

  return getSheetObjects_(claimSheet)
    .filter(function (c) {
      return Boolean(String(c.claim_id || c.found_id || "").trim());
    })
    .map(function (c) {
      const claimId = String(c.claim_id || "").trim();
      const foundId = String(c.found_id || "").trim();
      const claimantId = String(c.claimant_id || "").trim();
      const uInfo = userMap.get(claimantId) || { full_name: "", email: "", phone: "" };
      const fInfo = foundMap.get(foundId) || { title: "", city: "", approximate_location: "", status: "" };
      const hInfo = handoverByClaim.get(claimId) || {
        handover_id: "",
        officer_id: "",
        meeting_point_public: "",
        handover_status: ""
      };

      const resolvedPhone = String(c.claimant_phone || uInfo.phone || "").trim();
      const claimStatus = String(c.claim_status || c.status || "MENUNGGU_VERIFIKASI").trim().toUpperCase();

      return {
        claim_id: claimId,
        lost_id: String(c.lost_id || "").trim(),
        found_id: foundId,
        found_title: fInfo.title,
        found_city: fInfo.city,
        found_location: fInfo.approximate_location,
        found_status: fInfo.status,
        claimant_id: claimantId,
        claimant_name: uInfo.full_name,
        claimant_email: uInfo.email,
        claimant_phone: resolvedPhone,
        phone: resolvedPhone,
        verification_answers: String(c.verification_answers || "").trim(),
        supporting_file_id: String(c.supporting_file_id || "").trim(),
        claim_status: claimStatus,
        status: claimStatus,
        reviewed_by: String(c.reviewed_by || "").trim(),
        review_notes_private: String(c.review_notes_private || "").trim(),
        handover_id: hInfo.handover_id,
        officer_id: hInfo.officer_id,
        meeting_point_public: hInfo.meeting_point_public,
        handover_status: hInfo.handover_status,
        created_at: String(c.created_at || "").trim(),
        updated_at: String(c.updated_at || "").trim()
      };
    })
    .filter(function (c) {
      if (statusFilter && statusFilter !== "ALL" && c.claim_status !== statusFilter) {
        return false;
      }
      if (q) {
        const hay = (
          c.claim_id + " " +
          c.found_id + " " +
          c.found_title + " " +
          c.claimant_id + " " +
          c.claimant_name + " " +
          c.claimant_email + " " +
          c.claimant_phone + " " +
          c.verification_answers + " " +
          c.officer_id
        ).toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    })
    .reverse();
}

function updateUserRole_(session, payload) {
  requireRole_(session, ["ADMIN"]);
  const userId = sanitizeStr_((payload && (payload.user_id || payload.id)) || "").trim();
  let nextRole = sanitizeStr_((payload && payload.role) || "").trim().toUpperCase();
  if (nextRole === "OFFICER") nextRole = "PETUGAS";
  const nextStatus = sanitizeStr_((payload && payload.status) || "").trim().toUpperCase();

  if (!userId) throw new Error("ID pengguna wajib diisi.");

  return withLock_(function () {
    const ss = getTargetSpreadsheet_();
    const sheet = ss.getSheetByName("Users");
    if (!sheet) throw new Error("Sheet Users tidak ditemukan.");

    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idIdx = headers.indexOf("user_id");
    const roleIdx = headers.indexOf("role");
    const statusIdx = headers.indexOf("status");
    const updatedIdx = headers.indexOf("updated_at");

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][idIdx] || "").trim() === userId) {
        const rowNumber = i + 1;
        if (nextRole && ["ADMIN", "PETUGAS", "USER"].includes(nextRole) && roleIdx !== -1) {
          sheet.getRange(rowNumber, roleIdx + 1).setValue(nextRole);
        }
        if (nextStatus && ["ACTIVE", "SUSPENDED"].includes(nextStatus) && statusIdx !== -1) {
          sheet.getRange(rowNumber, statusIdx + 1).setValue(nextStatus);
        }
        if (updatedIdx !== -1) {
          sheet.getRange(rowNumber, updatedIdx + 1).setValue(nowJakartaIso_());
        }
        SpreadsheetApp.flush();
        writeActivityLog_(session.user_id, session.role, "UPDATE_USER", "Users", userId);
        return {
          user_id: userId,
          role: nextRole || data[i][roleIdx],
          status: nextStatus || data[i][statusIdx]
        };
      }
    }

    throw new Error("Pengguna dengan ID " + userId + " tidak ditemukan.");
  });
}

function updateAdminSettings_(session, payload) {
  requireRole_(session, ["ADMIN"]);
  return withLock_(function () {
    const ss = getTargetSpreadsheet_();
    let sheet = ss.getSheetByName("Settings");
    if (!sheet) {
      sheet = ss.insertSheet("Settings");
      sheet.getRange(1, 1, 1, SCHEMAS.Settings.length).setValues([SCHEMAS.Settings]);
    }

    const now = nowJakartaIso_();
    const pairs = [
      ["DEFAULT_MEETING_POINT", sanitizeStr_(payload.defaultMeetingPoint || "")],
      ["MIN_SMART_MATCH_SCORE", String(Number(payload.minSmartMatchScore || 60))],
      ["REQUIRE_ADMIN_APPROVAL", String(Boolean(payload.requireAdminApproval))],
      ["REQUIRE_CLAIM_PHONE", String(Boolean(payload.requireClaimPhone))]
    ];

    const data = sheet.getDataRange().getValues();
    const keyIdx = data[0].indexOf("setting_key");
    const valIdx = data[0].indexOf("setting_value");
    const byIdx = data[0].indexOf("updated_by");
    const atIdx = data[0].indexOf("updated_at");

    pairs.forEach(function (pair) {
      const k = pair[0];
      const v = pair[1];
      let foundRow = -1;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][keyIdx] || "").trim() === k) {
          foundRow = i + 1;
          break;
        }
      }
      if (foundRow > 0) {
        if (valIdx !== -1) sheet.getRange(foundRow, valIdx + 1).setValue(v);
        if (byIdx !== -1) sheet.getRange(foundRow, byIdx + 1).setValue(session.user_id);
        if (atIdx !== -1) sheet.getRange(foundRow, atIdx + 1).setValue(now);
      } else {
        sheet.appendRow([k, v, session.user_id, now]);
      }
    });

    SpreadsheetApp.flush();
    writeActivityLog_(session.user_id, session.role, "UPDATE_SETTINGS", "Settings", "ADMIN");
    return { saved: true, updated_at: now };
  });
}

function normalizeSheetDate_(val) {
  if (!val) return "";
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, CONFIG.TIMEZONE || "Asia/Jakarta", "yyyy-MM-dd");
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const d = new Date(s);
  if (!isNaN(d.getTime())) {
    return Utilities.formatDate(d, CONFIG.TIMEZONE || "Asia/Jakarta", "yyyy-MM-dd");
  }
  return s;
}

function purgeDemoData_(session) {
  return withLock_(function () {
    const ss = getDb_();
    let deletedRows = 0;

    ["LostReports", "FoundReports"].forEach(function (sheetName) {
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet) return;
      const data = sheet.getDataRange().getValues();
      const demoIdx = data[0].indexOf("is_demo");
      if (demoIdx === -1) return;

      for (let i = data.length - 1; i >= 1; i--) {
        const val = data[i][demoIdx];
        if (val === true || String(val).toUpperCase() === "TRUE") {
          sheet.deleteRow(i + 1);
          deletedRows++;
        }
      }
    });

    writeActivityLog_(session.user_id, session.role, "PURGE_DEMO_DATA", "Database", String(deletedRows));
    return { purged_rows: deletedRows };
  });
}

// ============================================================================
// USER-TO-USER CHAT ENGINE
// ============================================================================

function ensureChatMessagesSheet_(ss) {
  let sheet = ss.getSheetByName("ChatMessages");
  const headers = SCHEMAS.ChatMessages;
  if (!sheet) {
    sheet = ss.insertSheet("ChatMessages");
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight("bold")
      .setBackground("#245B45")
      .setFontColor("#FFFFFF");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function buildChatThreadId_(userA, userB, reportId) {
  const pair = [String(userA || "").trim(), String(userB || "").trim()].sort();
  const rep = String(reportId || "GENERAL").trim().toUpperCase();
  return "THR-" + pair[0] + "-" + pair[1] + "-" + rep;
}

function resolveReportPeerInfo_(ss, reportId, currentUserId) {
  const cleanId = String(reportId || "").trim().toUpperCase();
  if (!cleanId) return null;

  const users = getSheetObjects_(ss.getSheetByName("Users"));
  const userById = new Map();
  users.forEach(function (u) {
    const uid = String(u.user_id || "").trim().toUpperCase();
    if (uid) userById.set(uid, u);
  });

  const meUpper = String(currentUserId || "").trim().toUpperCase();

  if (cleanId.startsWith("LST-")) {
    const lost = getSheetObjects_(ss.getSheetByName("LostReports")).find(function (r) {
      return String(r.lost_id || "").trim().toUpperCase() === cleanId;
    });
    if (lost) {
      const peerId = String(lost.user_id || "").trim();
      const uObj = peerId ? userById.get(peerId.toUpperCase()) : null;
      const peerName = (uObj && uObj.full_name) ? String(uObj.full_name).trim() : "";
      return {
        report_id: String(lost.lost_id || cleanId).trim(),
        report_title: String(lost.title || cleanId).trim(),
        peer_id: peerId,
        peer_name: peerName || "Pelapor Barang Hilang",
        context_label: "Pelapor Barang Hilang",
        is_self: Boolean(meUpper && peerId && peerId.toUpperCase() === meUpper)
      };
    }
  }

  if (cleanId.startsWith("FND-")) {
    const found = getSheetObjects_(ss.getSheetByName("FoundReports")).find(function (r) {
      return String(r.found_id || "").trim().toUpperCase() === cleanId;
    });
    if (found) {
      const peerId = String(found.finder_id || "").trim();
      const uObj = peerId ? userById.get(peerId.toUpperCase()) : null;
      const peerName = (uObj && uObj.full_name) ? String(uObj.full_name).trim() : "";
      return {
        report_id: String(found.found_id || cleanId).trim(),
        report_title: String(found.title || cleanId).trim(),
        peer_id: peerId,
        peer_name: peerName || "Penemu Barang",
        context_label: "Penemu Barang",
        is_self: Boolean(meUpper && peerId && peerId.toUpperCase() === meUpper)
      };
    }
  }

  return null;
}

function getChatThreads_(session, payload) {
  const ss = getDb_();
  const chatSheet = ensureChatMessagesSheet_(ss);
  const messages = getSheetObjects_(chatSheet);
  const users = getSheetObjects_(ss.getSheetByName("Users"));
  const claims = getSheetObjects_(ss.getSheetByName("Claims"));
  const lostReports = getSheetObjects_(ss.getSheetByName("LostReports"));
  const foundReports = getSheetObjects_(ss.getSheetByName("FoundReports"));

  const me = String(session.user_id || "").trim();
  const meUpper = me.toUpperCase();

  const userMap = new Map();
  const userIdsByName = new Map();

  users.forEach(function (u) {
    const uid = String(u.user_id || "").trim();
    if (!uid) return;
    const uname = String(u.full_name || uid).trim();
    userMap.set(uid.toUpperCase(), {
      user_id: uid,
      full_name: uname,
      role: String(u.role || "USER").trim()
    });

    const nameKey = uname.toLowerCase();
    if (!userIdsByName.has(nameKey)) userIdsByName.set(nameKey, new Set());
    userIdsByName.get(nameKey).add(uid.toUpperCase());
  });

  const meObj = userMap.get(meUpper) || { user_id: me, full_name: me, role: "USER" };
  const myAliases = new Set([meUpper]);
  const myNameKey = String(meObj.full_name || "").trim().toLowerCase();
  if (myNameKey && userIdsByName.has(myNameKey)) {
    userIdsByName.get(myNameKey).forEach(function (idVal) { myAliases.add(idVal); });
  }

  function isMeId_(idStr) {
    return myAliases.has(String(idStr || "").trim().toUpperCase());
  }

  function canonicalPeerKey_(peerId, peerName) {
    const cleanId = String(peerId || "").trim().toUpperCase();
    if (cleanId) return "ID::" + cleanId;
    const cleanName = String(peerName || "").trim();
    if (cleanName) return "NAME::" + cleanName.toLowerCase();
    return "UNKNOWN";
  }

  const foundMap = new Map();
  foundReports.forEach(function (f) {
    if (f.found_id) foundMap.set(String(f.found_id).trim().toUpperCase(), f);
  });

  const lostMap = new Map();
  lostReports.forEach(function (l) {
    if (l.lost_id) lostMap.set(String(l.lost_id).trim().toUpperCase(), l);
  });

  const threadMap = new Map();

  function upsertThread(peerId, peerName, reportId, reportTitle, sourceLabel) {
    const pId = String(peerId || "").trim();
    if (!pId || isMeId_(pId)) return;

    const uObj = userMap.get(pId.toUpperCase());
    const resolvedName = String(peerName || (uObj && uObj.full_name) || pId).trim();
    if (myNameKey && resolvedName.toLowerCase() === myNameKey) return;

    const key = canonicalPeerKey_(pId, resolvedName);
    const repId = String(reportId || "").trim().toUpperCase();

    if (!threadMap.has(key)) {
      threadMap.set(key, {
        thread_id: key,
        peer_id: pId,
        peer_name: resolvedName,
        peer_role: (uObj && uObj.role) || "USER",
        report_id: repId,
        report_title: reportTitle || (repId ? "Laporan " + repId : "Obrolan Langsung"),
        context_label: sourceLabel || "Obrolan",
        last_message: "",
        last_time: "",
        unread_count: 0
      });
    } else {
      const existing = threadMap.get(key);
      if (resolvedName && !existing.peer_name) existing.peer_name = resolvedName;
      if (repId && !existing.report_id) existing.report_id = repId;
      if (reportTitle && (!existing.report_title || existing.report_title.startsWith("Laporan "))) {
        existing.report_title = reportTitle;
      }
      if (sourceLabel === "Pelapor" || sourceLabel === "Pelapor Barang Hilang" || sourceLabel === "Penemu Barang") {
        existing.context_label = sourceLabel;
      }
    }
  }

  claims.forEach(function (c) {
    const found = foundMap.get(String(c.found_id || "").trim().toUpperCase());
    if (!found) return;
    const finderId = String(found.finder_id || "").trim();
    const claimantId = String(c.claimant_id || "").trim();
    if (isMeId_(finderId) && claimantId && !isMeId_(claimantId)) {
      upsertThread(claimantId, "", found.found_id, found.title, "Klaim Barang Temuan");
    } else if (isMeId_(claimantId) && finderId && !isMeId_(finderId)) {
      upsertThread(finderId, "", found.found_id, found.title, "Klaim Anda");
    }
  });

  const myLost = lostReports.filter(function (l) { return isMeId_(l.user_id); });
  const myFound = foundReports.filter(function (f) { return isMeId_(f.finder_id); });

  myLost.forEach(function (l) {
    foundReports.forEach(function (f) {
      if (isMeId_(f.finder_id)) return;
      const calc = computeSmartMatchScore_(l, f);
      if (calc.score >= 60) {
        upsertThread(f.finder_id, "", f.found_id, f.title, "Smart Match (" + calc.score + "%)");
      }
    });
  });

  myFound.forEach(function (f) {
    lostReports.forEach(function (l) {
      if (isMeId_(l.user_id)) return;
      const calc = computeSmartMatchScore_(l, f);
      if (calc.score >= 60) {
        upsertThread(l.user_id, "", f.found_id, f.title, "Smart Match (" + calc.score + "%)");
      }
    });
  });

  messages.forEach(function (m) {
    const sId = String(m.sender_id || "").trim();
    const rId = String(m.recipient_id || "").trim();
    const sName = String(m.sender_name || "").trim();
    const rName = String(m.recipient_name || "").trim();

    const sentByMe = isMeId_(sId) || (myNameKey && sName.toLowerCase() === myNameKey);
    const recvByMe = isMeId_(rId) || (myNameKey && rName.toLowerCase() === myNameKey);

    if (!sentByMe && !recvByMe) return;

    const peerId = sentByMe ? rId : sId;
    const peerName = sentByMe ? rName : sName;
    const repId = String(m.report_id || "").trim().toUpperCase();

    let repTitle = "";
    if (repId && foundMap.has(repId)) repTitle = foundMap.get(repId).title;
    else if (repId && lostMap.has(repId)) repTitle = lostMap.get(repId).title;

    upsertThread(peerId, peerName, repId, repTitle, "Pelapor");
    const entry = threadMap.get(canonicalPeerKey_(peerId, peerName));
    if (entry) {
      entry.last_message = String(m.message_text || "");
      entry.last_time = String(m.created_at || "");
      const isRead = m.is_read === true || String(m.is_read).toUpperCase() === "TRUE";
      if (recvByMe && !isRead) {
        entry.unread_count += 1;
      }
    }
  });

  const requestedReportId = sanitizeStr_((payload && (payload.report_id || payload.id)) || "").trim().toUpperCase();
  let reportTarget = null;
  if (requestedReportId) {
    reportTarget = resolveReportPeerInfo_(ss, requestedReportId, me);
    if (reportTarget && reportTarget.peer_id && !reportTarget.is_self) {
      upsertThread(
        reportTarget.peer_id,
        reportTarget.peer_name,
        reportTarget.report_id,
        reportTarget.report_title,
        reportTarget.context_label
      );
    }
  }

  const seenNames = new Set();
  const availableContacts = [];
  users.forEach(function (u) {
    const uid = String(u.user_id || "").trim();
    const uname = String(u.full_name || uid).trim();
    const st = String(u.status || "ACTIVE").trim().toUpperCase();
    if (!uid || isMeId_(uid) || st !== "ACTIVE") return;
    if (myNameKey && uname.toLowerCase() === myNameKey) return;
    const nKey = uname.toLowerCase();
    if (seenNames.has(nKey)) return;
    seenNames.add(nKey);
    availableContacts.push({
      user_id: uid,
      full_name: uname,
      role: String(u.role || "USER").trim()
    });
  });

  const threads = Array.from(threadMap.values()).sort(function (a, b) {
    if (reportTarget && !reportTarget.is_self) {
      const aMatch = canonicalPeerKey_(a.peer_id, a.peer_name) === canonicalPeerKey_(reportTarget.peer_id, reportTarget.peer_name);
      const bMatch = canonicalPeerKey_(b.peer_id, b.peer_name) === canonicalPeerKey_(reportTarget.peer_id, reportTarget.peer_name);
      if (aMatch && !bMatch) return -1;
      if (!aMatch && bMatch) return 1;
    }
    if (a.last_time && b.last_time) return b.last_time.localeCompare(a.last_time);
    if (a.last_time) return -1;
    if (b.last_time) return 1;
    return a.peer_name.localeCompare(b.peer_name);
  });

  return {
    threads: threads,
    contacts: availableContacts,
    report_target: reportTarget
  };
}

function getChatMessages_(session, payload) {
  let peerId = sanitizeStr_((payload && payload.peer_id) || "").trim();
  const peerNameParam = sanitizeStr_((payload && payload.peer_name) || "").trim();
  const reportId = sanitizeStr_((payload && payload.report_id) || "").trim().toUpperCase();

  const ss = getDb_();
  const users = getSheetObjects_(ss.getSheetByName("Users"));
  const userMap = new Map();
  const userIdsByName = new Map();

  users.forEach(function (u) {
    const uid = String(u.user_id || "").trim();
    if (!uid) return;
    const uname = String(u.full_name || uid).trim();
    userMap.set(uid.toUpperCase(), { user_id: uid, full_name: uname });
    const nKey = uname.toLowerCase();
    if (!userIdsByName.has(nKey)) userIdsByName.set(nKey, new Set());
    userIdsByName.get(nKey).add(uid.toUpperCase());
  });

  if (!peerId && reportId) {
    const repInfo = resolveReportPeerInfo_(ss, reportId, session.user_id);
    if (repInfo && repInfo.peer_id) peerId = repInfo.peer_id;
  }

  if (!peerId && !peerNameParam) {
    return [];
  }

  const me = String(session.user_id || "").trim();
  const meUpper = me.toUpperCase();
  const meObj = userMap.get(meUpper) || { user_id: me, full_name: me };
  const myNameKey = String(meObj.full_name || "").trim().toLowerCase();

  const myAliases = new Set([meUpper]);
  if (myNameKey && userIdsByName.has(myNameKey)) {
    userIdsByName.get(myNameKey).forEach(function (idVal) { myAliases.add(idVal); });
  }

  const peerObj = peerId ? userMap.get(peerId.toUpperCase()) : null;
  const resolvedPeerName = peerNameParam || (peerObj && peerObj.full_name) || "";
  const peerNameKey = String(resolvedPeerName || "").trim().toLowerCase();

  const peerAliases = new Set();
  if (peerId) peerAliases.add(peerId.toUpperCase());
  if (peerNameKey && userIdsByName.has(peerNameKey)) {
    userIdsByName.get(peerNameKey).forEach(function (idVal) { peerAliases.add(idVal); });
  }

  const chatSheet = ensureChatMessagesSheet_(ss);
  const data = chatSheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  const headers = data[0];
  const isReadColIdx = headers.indexOf("is_read");

  function isMeSide_(idVal, nameVal) {
    const idUp = String(idVal || "").trim().toUpperCase();
    const nmLow = String(nameVal || "").trim().toLowerCase();
    return (idUp && myAliases.has(idUp)) || (myNameKey && nmLow && nmLow === myNameKey);
  }

  function isPeerSide_(idVal, nameVal) {
    const idUp = String(idVal || "").trim().toUpperCase();
    const nmLow = String(nameVal || "").trim().toLowerCase();
    return (idUp && peerAliases.has(idUp)) || (peerNameKey && nmLow && nmLow === peerNameKey);
  }

  const result = [];
  let updatedRead = false;

  for (let i = 1; i < data.length; i++) {
    const obj = rowToObject_(headers, data[i]);
    const sId = String(obj.sender_id || "").trim();
    const rId = String(obj.recipient_id || "").trim();
    const sName = String(obj.sender_name || "").trim();
    const rName = String(obj.recipient_name || "").trim();

    const meToPeer = isMeSide_(sId, sName) && isPeerSide_(rId, rName);
    const peerToMe = isPeerSide_(sId, sName) && isMeSide_(rId, rName);

    if (meToPeer || peerToMe) {
      if (peerToMe && isReadColIdx !== -1 && obj.is_read !== true && String(obj.is_read).toUpperCase() !== "TRUE") {
        chatSheet.getRange(i + 1, isReadColIdx + 1).setValue(true);
        updatedRead = true;
      }
      const isMine = meToPeer;
      result.push({
        message_id: String(obj.message_id || ""),
        thread_id: String(obj.thread_id || ""),
        report_id: String(obj.report_id || ""),
        sender_id: sId,
        sender_name: isMine ? "Anda" : (sName || resolvedPeerName || "Pengguna"),
        recipient_id: rId,
        recipient_name: rName || resolvedPeerName || "Pengguna",
        message_text: String(obj.message_text || ""),
        is_mine: isMine,
        created_at: String(obj.created_at || "")
      });
    }
  }

  if (updatedRead) {
    SpreadsheetApp.flush();
  }

  return result;
}

function sendChatMessage_(session, payload) {
  const actorUserId = String((session && session.user_id) || "").trim();
  if (!actorUserId) throw new Error("Sesi tidak memiliki user_id. Silakan masuk ulang.");

  let recipientId = sanitizeStr_((payload && (payload.recipient_id || payload.peer_id)) || "").trim();
  const recipientNameInput = sanitizeStr_((payload && payload.recipient_name) || "").trim();
  const reportId = sanitizeStr_((payload && payload.report_id) || "").trim().toUpperCase();
  const messageText = sanitizeStr_((payload && payload.message_text) || "").trim();

  if (!messageText) throw new Error("Isi pesan tidak boleh kosong.");
  if (messageText.length > 1000) throw new Error("Pesan maksimal 1000 karakter.");

  return withLock_(function () {
    const ss = getDb_();
    const chatSheet = ensureChatMessagesSheet_(ss);
    const users = getSheetObjects_(ss.getSheetByName("Users"));

    if (!recipientId && reportId) {
      const repInfo = resolveReportPeerInfo_(ss, reportId, actorUserId);
      if (repInfo && repInfo.peer_id) {
        recipientId = String(repInfo.peer_id).trim();
      }
    }

    let recipientObj = null;

    if (recipientId) {
      recipientObj = users.find(function (u) {
        return String(u.user_id || "").trim().toUpperCase() === recipientId.toUpperCase();
      });
    }

    const genericLabels = ["pelapor barang", "pelapor barang hilang", "penemu barang", "pengguna", "pelapor", "penemu"];
    const isGenericLabel = genericLabels.indexOf(recipientNameInput.toLowerCase()) !== -1;

    if (!recipientObj && recipientNameInput && !isGenericLabel) {
      recipientObj = users.find(function (u) {
        return String(u.full_name || "").trim().toLowerCase() === recipientNameInput.toLowerCase();
      });
      if (!recipientObj) {
        recipientObj = users.find(function (u) {
          return String(u.user_id || "").trim().toUpperCase() === recipientNameInput.toUpperCase();
        });
      }
    }

    if (!recipientObj) {
      const hint = reportId ? " untuk laporan " + reportId : "";
      throw new Error(
        "Pengguna penerima tidak ditemukan" +
        hint +
        (recipientId ? " (ID: " + recipientId + ")." : ". Pastikan kolom user_id/finder_id terisi di sheet Users.")
      );
    }

    const actualRecipientId = String(recipientObj.user_id || "").trim();
    if (!actualRecipientId) {
      throw new Error("ID pengguna penerima tidak valid.");
    }

    if (actualRecipientId.toUpperCase() === actorUserId.toUpperCase()) {
      throw new Error("Tidak dapat mengirim pesan ke akun sendiri.");
    }

    const senderObj = users.find(function (u) {
      return String(u.user_id || "").trim().toUpperCase() === actorUserId.toUpperCase();
    });

    const senderName = (senderObj && senderObj.full_name)
      ? String(senderObj.full_name).trim()
      : actorUserId;
    const recipientName = (recipientObj.full_name)
      ? String(recipientObj.full_name).trim()
      : actualRecipientId;

    const threadId = buildChatThreadId_(actorUserId, actualRecipientId, reportId);
    const messageId = "MSG-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const now = nowJakartaIso_();

    chatSheet.appendRow([
      messageId,
      threadId,
      reportId,
      actorUserId,
      senderName,
      actualRecipientId,
      recipientName,
      messageText,
      false,
      now
    ]);

    createNotificationInternal_(
      ss,
      actualRecipientId,
      "Pesan Baru dari " + senderName,
      messageText.slice(0, 120),
      "CHAT_MESSAGE",
      reportId || messageId
    );

    SpreadsheetApp.flush();
    return {
      message_id: messageId,
      thread_id: threadId,
      report_id: reportId,
      sender_id: actorUserId,
      sender_name: "Anda",
      recipient_id: actualRecipientId,
      recipient_name: recipientName,
      message_text: messageText,
      is_mine: true,
      created_at: now
    };
  });
}

// ============================================================================
// 7. INTERNAL HELPERS & AUDIT LOGGING
// ============================================================================

function getDb_() {
  return SpreadsheetApp.openById(CONFIG.FIXED_SPREADSHEET_ID);
}

function withLock_(callback) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error("Sistem sedang memproses permintaan lain. Silakan coba beberapa saat lagi.");
  }
  try {
    return callback();
  } finally {
    lock.releaseLock();
  }
}

function getSheetObjects_(sheet) {
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  const headers = values[0].map(function (h) {
    return String(h || "").trim();
  });
  return values.slice(1).map(function (row) {
    return rowToObject_(headers, row);
  });
}

function rowToObject_(headers, row) {
  const obj = {};
  for (let i = 0; i < headers.length; i++) {
    obj[headers[i]] = row[i];
  }
  return obj;
}

function sanitizeStr_(val) {
  if (val === null || val === undefined) return "";
  return String(val).replace(/[<>]/g, "").trim();
}

function createNotificationInternal_(ss, userId, title, message, type, refId) {
  try {
    const sheet = ss.getSheetByName("Notifications");
    if (!sheet || !userId) return;
    sheet.appendRow([
      "NTF-" + Utilities.getUuid().slice(0, 8).toUpperCase(),
      userId, title, message, type, refId, false, nowJakartaIso_()
    ]);
  } catch (err) {
    // Non-blocking notification error
  }
}

function writeActivityLog_(actorId, actorRole, action, resource, targetId) {
  try {
    const ss = getDb_();
    const sheet = ss.getSheetByName("AccessLogs");
    if (!sheet) return;
    sheet.appendRow([
      "LOG-" + Utilities.getUuid().slice(0, 8).toUpperCase(),
      actorId, actorRole, action, resource, targetId, nowJakartaIso_()
    ]);
  } catch (err) {
    // Non-blocking audit log error
  }
}
