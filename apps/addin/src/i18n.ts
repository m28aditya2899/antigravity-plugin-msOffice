import type { AppLanguage, HostApp } from '@antigravity-office/shared';

export type { AppLanguage };

export interface SkillSuggestion {
  command: string;
  prompt: string;
}

const LANGUAGE_STORAGE_KEY = 'antigravity_office_lang';

export function loadStoredLanguage(): AppLanguage {
  try {
    return localStorage.getItem(LANGUAGE_STORAGE_KEY) === 'id' ? 'id' : 'en';
  } catch {
    return 'en';
  }
}

export function saveStoredLanguage(lang: AppLanguage): AppLanguage {
  const normalized: AppLanguage = lang === 'id' ? 'id' : 'en';
  try {
    localStorage.setItem(LANGUAGE_STORAGE_KEY, normalized);
  } catch {
    // ignore storage restriction
  }
  return normalized;
}

export interface AddinStrings {
  boot: {
    connecting: string;
    auth: string;
    session: string;
  };
  health: {
    title: string;
    subtitle: string;
    checking: string;
    serviceLabel: string;
    serviceOk: (port: number | undefined, secureLabel: string) => string;
    serviceDown: string;
    appLabel: string;
    appOk: string;
    appMissing: string;
    accountLabel: string;
    accountOk: string;
    accountMissing: string;
    signInOpening: string;
    signInBtn: string;
    downloadAgyBtn: string;
    retryBtn: string;
  };
  welcome: {
    titleLine1: string;
    titleLine2: string;
    defaultTier: string;
    quotaPrefix: string;
    skills: Record<HostApp, SkillSuggestion[]>;
  };
  chat: {
    processing: string;
    applyingInOffice: string;
    reasoning: string;
    permissionTitle: (title: string) => string;
    allow: string;
    deny: string;
    allowed: string;
    denied: string;
    statusApplied: string;
    statusUndone: string;
    statusDeclined: string;
    statusPreview: string;
    undoTitle: string;
    undoBtn: string;
    applyBtn: string;
    declineBtn: string;
  };
  composer: {
    disclaimer: string;
    removeLinkedFile: (title: string) => string;
    disconnectFileTitle: string;
    useFullDocAria: string;
    ignoreSelectionTitle: string;
    inputAria: string;
    inputPlaceholder: string;
    stopAria: string;
    stopTitle: string;
    sendAria: string;
    sendTitle: string;
    newChat: string;
    modeDirect: string;
    modeTrackChanges: string;
    modePreview: string;
    changeApplyModeAria: string;
    hubDialogAria: string;
    hubTitle: string;
    hubEmptyTip: string;
    hubConnectedTooltip: (count: number) => string;
    hubConnectTooltip: string;
    hubConnectAria: string;
    modelDialogAria: string;
    modelLabel: string;
    reasoningLabel: string;
    languageLabel: string;
    refreshConnection: string;
    modelTriggerTitle: string;
    langToggleTitle: string;
  };
  app: {
    previewBar: string;
    connectError: string;
    signInError: string;
    readContextError: string;
    applyErrorPrefix: (summary: string, errMsg: string) => string;
    applyLinkedError: string;
    remoteSummarySuffix: (fromTitle: string) => string;
    wordDocTarget: string;
    wordSelectionTarget: string;
    wordCommentTarget: string;
    excelBatchTarget: string;
    excelSheetPrefix: (sheetName: string) => string;
    pptDeckTarget: string;
    pptNotesTarget: (slideIndex: number | string) => string;
    unsavedTitle: Record<HostApp, string>;
    simHostLabel: Record<HostApp, string>;
  };
}

const EN_STRINGS: AddinStrings = {
  boot: {
    connecting: 'Connecting to Antigravity...',
    auth: 'Checking your Google account...',
    session: 'Preparing workspace...',
  },
  health: {
    title: 'Connect Antigravity',
    subtitle: 'Uses your official Google subscription directly, no API key required.',
    checking: 'Checking Antigravity service and Google account...',
    serviceLabel: '1. Antigravity Background Service',
    serviceOk: (port, secureLabel) => `Running on port ${port ?? 3791} (${secureLabel})`,
    serviceDown: 'Service is not running. Open the Antigravity for Office app first.',
    appLabel: '2. Google Antigravity App',
    appOk: 'Detected and ready on this PC',
    appMissing: 'Google Antigravity was not found on this PC.',
    accountLabel: '3. Google Account',
    accountOk: 'Signed in with an active Google account.',
    accountMissing: 'Please sign in with your subscribed Google account.',
    signInOpening: 'Opening Google Sign-In...',
    signInBtn: 'Sign in with Google',
    downloadAgyBtn: 'Download Google Antigravity',
    retryBtn: 'Check Again',
  },
  welcome: {
    titleLine1: 'Get started with',
    titleLine2: 'a quick action:',
    defaultTier: 'Google Subscription',
    quotaPrefix: 'Quota',
    skills: {
      excel: [
        {
          command: '/analyze-sheet',
          prompt:
            'Analyze this sheet/range, highlight key insights, and flag any number or formula issues.',
        },
        {
          command: '/clean-data',
          prompt:
            'Check data cleanliness in this sheet/range and fix inconsistent values or formatting directly in Excel.',
        },
        {
          command: '/write-formulas',
          prompt:
            'Create the right Excel formulas for this table/range and write them directly into the sheet.',
        },
        {
          command: '/workbook-summary',
          prompt:
            'Create an executive summary worksheet across all sheets in this workbook using Excel actions.',
        },
      ],
      word: [
        {
          command: '/polish-document',
          prompt:
            'Review and improve the structure, spelling, and clarity of this Word document directly.',
        },
        {
          command: '/summarize-doc',
          prompt: 'Create a clear bullet-point executive summary of this document.',
        },
        {
          command: '/improve-tone',
          prompt: 'Refine the grammar and tone of the selected text to sound clear and professional.',
        },
        {
          command: '/review-comments',
          prompt: 'Add helpful review comments on the active section in Word.',
        },
      ],
      powerpoint: [
        {
          command: '/structure-deck',
          prompt: 'Review the presentation flow and improve or complete the slides directly.',
        },
        {
          command: '/polish-slides',
          prompt: 'Improve the structure and wording across all slides in this presentation.',
        },
        {
          command: '/speaker-notes',
          prompt: 'Write natural speaker notes for every slide in this presentation.',
        },
        {
          command: '/summary-slide',
          prompt: 'Add a conclusion and next-steps slide based on the full presentation.',
        },
      ],
    },
  },
  chat: {
    processing: 'Thinking...',
    applyingInOffice: 'Applying changes in Office...',
    reasoning: 'Reasoning',
    permissionTitle: (title) => `Permission Request: ${title}`,
    allow: 'Allow',
    deny: 'Deny',
    allowed: 'Allowed',
    denied: 'Denied',
    statusApplied: 'Applied',
    statusUndone: 'Undone',
    statusDeclined: 'Declined',
    statusPreview: 'Preview',
    undoTitle: 'Undo change',
    undoBtn: 'Undo',
    applyBtn: 'Apply',
    declineBtn: 'Decline',
  },
  composer: {
    disclaimer: 'Antigravity is AI and can make mistakes.',
    removeLinkedFile: (title) => `Disconnect ${title}`,
    disconnectFileTitle: 'Disconnect this file',
    useFullDocAria: 'Use full document instead',
    ignoreSelectionTitle: 'Clear selection focus',
    inputAria: 'Message Antigravity',
    inputPlaceholder: 'Ask Antigravity to help...',
    stopAria: 'Stop',
    stopTitle: 'Stop response',
    sendAria: 'Send',
    sendTitle: 'Send (Enter)',
    newChat: 'New chat',
    modeDirect: 'Direct Edit: On (click for Preview before applying)',
    modeTrackChanges: 'Word Track Changes: On (click for Preview before applying)',
    modePreview: 'Preview Changes: On (click for Direct Edit)',
    changeApplyModeAria: 'Switch edit mode',
    hubDialogAria: 'Connected Office Files',
    hubTitle: 'Connected Office files',
    hubEmptyTip:
      'Open another Word, Excel, or PowerPoint file and open Antigravity there to connect them.',
    hubConnectedTooltip: (count) => `${count} Office file(s) connected`,
    hubConnectTooltip: 'Connect another Word, Excel, or PowerPoint file',
    hubConnectAria: 'Connect another Office file',
    modelDialogAria: 'Model, Reasoning, and Language',
    modelLabel: 'Model',
    reasoningLabel: 'Reasoning',
    languageLabel: 'Language',
    refreshConnection: 'Refresh connection and quota',
    modelTriggerTitle: 'Model, Reasoning, and Language',
    langToggleTitle: 'Switch language (English / Bahasa Indonesia)',
  },
  app: {
    previewBar: 'Preview:',
    connectError: 'Unable to reach the Antigravity background app.',
    signInError: 'Unable to start Google Sign-In.',
    readContextError: 'Unable to read the document content.',
    applyErrorPrefix: (summary, errMsg) => `Failed to apply "${summary}": ${errMsg}`,
    applyLinkedError: 'Failed to apply changes to the connected file.',
    remoteSummarySuffix: (fromTitle) => `(from ${fromTitle})`,
    wordDocTarget: 'Entire Word Document',
    wordSelectionTarget: 'Word Selection',
    wordCommentTarget: 'Word Selection Comment',
    excelBatchTarget: 'Excel Range Update',
    excelSheetPrefix: (sheetName) => `Sheet: ${sheetName}`,
    pptDeckTarget: 'PowerPoint Presentation',
    pptNotesTarget: (slideIndex) => `Slide ${slideIndex} Notes`,
    unsavedTitle: {
      word: 'Word (Unsaved)',
      excel: 'Excel (Unsaved)',
      powerpoint: 'PowerPoint (Unsaved)',
    },
    simHostLabel: {
      word: 'Word',
      excel: 'Excel',
      powerpoint: 'PowerPoint',
    },
  },
};

const ID_STRINGS: AddinStrings = {
  boot: {
    connecting: 'Menghubungkan ke Antigravity...',
    auth: 'Memeriksa akun Google...',
    session: 'Menyiapkan ruang chat...',
  },
  health: {
    title: 'Hubungkan Antigravity',
    subtitle: 'Menggunakan langganan Google resmi Anda secara langsung, tanpa API Key.',
    checking: 'Memeriksa layanan Antigravity dan akun Google...',
    serviceLabel: '1. Layanan Latar Antigravity',
    serviceOk: (port, secureLabel) => `Aktif di port ${port ?? 3791} (${secureLabel})`,
    serviceDown: 'Layanan belum aktif. Buka aplikasi Antigravity for Office terlebih dahulu.',
    appLabel: '2. Aplikasi Google Antigravity',
    appOk: 'Terdeteksi dan siap di komputer ini',
    appMissing: 'Aplikasi Google Antigravity belum ditemukan di komputer ini.',
    accountLabel: '3. Akun Google',
    accountOk: 'Terhubung dengan akun Google aktif.',
    accountMissing: 'Silakan masuk dengan akun Google berlangganan.',
    signInOpening: 'Membuka Login Google...',
    signInBtn: 'Masuk dengan Akun Google',
    downloadAgyBtn: 'Unduh Google Antigravity',
    retryBtn: 'Periksa Ulang',
  },
  welcome: {
    titleLine1: 'Mulai cepat dengan',
    titleLine2: 'perintah berikut:',
    defaultTier: 'Langganan Google',
    quotaPrefix: 'Kuota',
    skills: {
      excel: [
        {
          command: '/analisis-sheet',
          prompt:
            'Analisis isi sheet/range aktif ini, temukan insight utama, dan deteksi jika ada anomali angka atau rumus.',
        },
        {
          command: '/bersihkan-data',
          prompt:
            'Periksa kebersihan data pada sheet/range ini dan rapikan format atau isi yang tidak konsisten langsung di Excel.',
        },
        {
          command: '/buat-rumus',
          prompt:
            'Buatkan rumus Excel yang tepat untuk tabel/range aktif dan tuliskan hasilnya langsung ke sheet.',
        },
        {
          command: '/ringkasan-workbook',
          prompt:
            'Buat worksheet ringkasan eksekutif dari seluruh sheet di workbook ini.',
        },
      ],
      word: [
        {
          command: '/revisi-dokumen',
          prompt:
            'Periksa, rapikan struktur, ejaan, dan kejelasan seluruh dokumen Word ini secara langsung.',
        },
        {
          command: '/ringkas-dokumen',
          prompt: 'Buat ringkasan eksekutif dari dokumen ini dalam poin-poin yang jelas.',
        },
        {
          command: '/perbaiki-bahasa',
          prompt: 'Sempurnakan tata bahasa dan gaya penulisan teks yang dipilih agar lebih profesional.',
        },
        {
          command: '/review-komentar',
          prompt: 'Berikan komentar review kritis pada bagian aktif di Word.',
        },
      ],
      powerpoint: [
        {
          command: '/susun-deck',
          prompt: 'Evaluasi alur presentasi dan susun ulang atau lengkapi isi seluruh slide agar lebih kuat.',
        },
        {
          command: '/rapikan-slide',
          prompt: 'Perbaiki struktur dan ketajaman teks seluruh slide presentasi ini secara langsung.',
        },
        {
          command: '/speaker-notes',
          prompt: 'Buatkan speaker notes yang natural untuk setiap slide pada presentasi ini.',
        },
        {
          command: '/slide-kesimpulan',
          prompt: 'Tambahkan slide kesimpulan dan langkah tindak lanjut berdasarkan isi seluruh presentasi.',
        },
      ],
    },
  },
  chat: {
    processing: 'Sedang memproses...',
    applyingInOffice: 'Menjalankan perubahan di Office...',
    reasoning: 'Penalaran',
    permissionTitle: (title) => `Konfirmasi Izin: ${title}`,
    allow: 'Izinkan',
    deny: 'Tolak',
    allowed: 'Diizinkan',
    denied: 'Ditolak',
    statusApplied: 'Diterapkan',
    statusUndone: 'Diurungkan',
    statusDeclined: 'Ditolak',
    statusPreview: 'Pratinjau',
    undoTitle: 'Urungkan perubahan',
    undoBtn: 'Urungkan',
    applyBtn: 'Terapkan',
    declineBtn: 'Tolak',
  },
  composer: {
    disclaimer: 'Antigravity adalah AI dan dapat membuat kesalahan.',
    removeLinkedFile: (title) => `Lepas koneksi ${title}`,
    disconnectFileTitle: 'Putuskan koneksi file ini',
    useFullDocAria: 'Gunakan konteks seluruh dokumen',
    ignoreSelectionTitle: 'Abaikan seleksi',
    inputAria: 'Tulis pesan untuk Antigravity',
    inputPlaceholder: 'Tanya Antigravity untuk membantu...',
    stopAria: 'Hentikan',
    stopTitle: 'Hentikan respons',
    sendAria: 'Kirim',
    sendTitle: 'Kirim (Enter)',
    newChat: 'Percakapan baru',
    modeDirect: 'Edit Langsung: Aktif (klik untuk Pratinjau sebelum diterapkan)',
    modeTrackChanges: 'Track Changes Word: Aktif (klik untuk Pratinjau sebelum diterapkan)',
    modePreview: 'Pratinjau Perubahan: Aktif (klik untuk Edit Langsung)',
    changeApplyModeAria: 'Ubah mode penerapan edit',
    hubDialogAria: 'File Office Terhubung',
    hubTitle: 'File Office terhubung',
    hubEmptyTip:
      'Buka file Word, Excel, atau PowerPoint lain lalu buka panel Antigravity di sana untuk menyambungkannya.',
    hubConnectedTooltip: (count) => `${count} file Office terhubung`,
    hubConnectTooltip: 'Hubungkan file Word, Excel, atau PowerPoint lain',
    hubConnectAria: 'Hubungkan file Office lain',
    modelDialogAria: 'Pilih Model, Penalaran, dan Bahasa',
    modelLabel: 'Model',
    reasoningLabel: 'Tingkat penalaran',
    languageLabel: 'Bahasa',
    refreshConnection: 'Periksa ulang koneksi dan kuota',
    modelTriggerTitle: 'Pilih Model, Penalaran, dan Bahasa',
    langToggleTitle: 'Ganti bahasa (English / Bahasa Indonesia)',
  },
  app: {
    previewBar: 'Simulasi:',
    connectError: 'Tidak dapat terhubung ke aplikasi Antigravity di desktop.',
    signInError: 'Gagal memulai login Google.',
    readContextError: 'Gagal membaca isi dokumen.',
    applyErrorPrefix: (summary, errMsg) => `Gagal menerapkan "${summary}": ${errMsg}`,
    applyLinkedError: 'Gagal menerapkan perubahan ke file terhubung.',
    remoteSummarySuffix: (fromTitle) => `(dari ${fromTitle})`,
    wordDocTarget: 'Seluruh Dokumen Word',
    wordSelectionTarget: 'Seleksi Word',
    wordCommentTarget: 'Komentar Seleksi Word',
    excelBatchTarget: 'Pembaruan Range Excel',
    excelSheetPrefix: (sheetName) => `Sheet: ${sheetName}`,
    pptDeckTarget: 'Presentasi PowerPoint',
    pptNotesTarget: (slideIndex) => `Catatan Slide ${slideIndex}`,
    unsavedTitle: {
      word: 'Word (Belum Disimpan)',
      excel: 'Excel (Belum Disimpan)',
      powerpoint: 'PowerPoint (Belum Disimpan)',
    },
    simHostLabel: {
      word: 'Word',
      excel: 'Excel',
      powerpoint: 'PowerPoint',
    },
  },
};

export function getStrings(lang: AppLanguage): AddinStrings {
  return lang === 'id' ? ID_STRINGS : EN_STRINGS;
}
