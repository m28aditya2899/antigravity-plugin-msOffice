# Product Requirements Document (PRD)

**Project**: Antigravity for Microsoft Office (Office Add-in + Windows Tray ACP Bridge)  
**Version**: 1.0.0  
**Status**: Approved (Siap Implementasi)  
**Created**: 2026-12-10  
**Last Updated**: 2026-12-10  

---

## 1. Ringkasan Eksekutif (Executive Summary)

**Antigravity for Microsoft Office** adalah Add-in native untuk **Microsoft Word, Microsoft Excel, dan Microsoft PowerPoint** di **Windows Desktop** yang memungkinkan pengguna menjalankan agen AI **Google Antigravity** langsung di dalam Task Pane Office, dengan kemampuan membaca dan memodifikasi dokumen, workbook, maupun presentasi secara menyeluruh.  

Alih-alih mewajibkan Gemini API Key berbayar terpisah atau teknik *scraping* cookie yang berisiko, produk ini memanfaatkan **sesi autentikasi langganan Google resmi** yang dikelola oleh **Antigravity CLI (`agy`)** melalui **Agent Client Protocol (`agy acp`)** dalam **Office-Only Mode** (`--include-default-customizations=false`), yang dikemas bersama **Windows Installer & System Tray Companion App** berbasis arsitektur **Local-First Bridge** (`127.0.0.1`).

---

## 2. Pernyataan Masalah (Problem Statement)

**Masalah**:  
Pengguna Microsoft Word, Excel, dan PowerPoint di Windows yang sudah berlangganan Google AI / Google Antigravity belum dapat menjalankan agen Antigravity langsung di dalam dokumen kerja mereka. Selama ini mereka harus menyalin teks, tabel, atau materi slide bolak-balik secara manual antara aplikasi Office dan Antigravity/browser, atau dipaksa membeli Gemini API Key terpisah yang menimbulkan biaya ganda, risiko kebocoran kredensial, dan kehilangan konteks penuh dokumen/workbook/presentasi.

**Target Pengguna**:  
- Knowledge workers, analis data/keuangan, tim legal/administrasi, presenter/manajemen, konsultan, dan profesional Windows yang menggunakan Microsoft Office Desktop serta berlangganan Google Antigravity.

**Pain Points Saat Ini**:
- **Copy-paste manual & hilangnya struktur**: Memindahkan isi dokumen Word, tabel/rumus Excel, atau konten slide PowerPoint secara manual merusak format, referensi sel, dan hierarki dokumen.
- **Biaya ganda (Double Billing)**: Pengguna berlangganan tetap harus membayar API token terpisah untuk integrasi di aplikasi perkantoran.
- **Pengeditan terbatas hanya pada potongan teks**: Banyak add-in AI hanya bisa membalas di chat tanpa mampu merestrukturisasi dokumen, menulis rumus multi-sheet, atau menyusun ulang seluruh deck slide secara langsung.
- **Risiko privasi & kepatuhan**: Mengunggah dokumen internal ke server SaaS pihak ketiga atau menggunakan ekstraksi cookie browser melanggar kebijakan keamanan perusahaan.

---

## 3. Tujuan & Metrik Keberhasilan (Goals & Success Metrics)

| Tujuan | Metrik | Target |
|---|---|---|
| Onboarding mulus via Windows Installer | Waktu setup hingga sesi chat pertama berhasil (tanpa API Key) | `< 3 menit` (0 input API Key) |
| Responsivitas Task Pane Office | Time-to-First-Token (TTFT) di luar latensi jaringan model | `< 2.5 detik` |
| Akurasi modifikasi menyeluruh | Keberhasilan apply dokumen/workbook/slide tanpa korupsi format (didukung rollback & Track Changes) | `> 98%` zero-corruption apply rate |
| Isolasi keamanan & sandbox | Eksekusi tool OS/shell tidak sah di luar izin eksplisit pengguna | `0` kejadian (`--sandbox` aktif) |
| Keterlibatan & retensi pengguna | Retensi D7 pada pengguna pilot Windows | `> 45%` |

---

## 4. Persona Pengguna (User Personas)

### Persona 1: Analis Bisnis & Keuangan (Excel Heavy)
- **Peran**: Financial Analyst / Operations Analyst yang mengelola workbook multi-sheet dan rumus kompleks di Windows.
- **Tujuan**: Menganalisis seluruh sheet atau range tertentu, menulis rumus massal dari bahasa alami, menormalisasi data, membuat serta memformat tabel, hingga menambah atau memperbarui worksheet.
- **Frustrasi**: Sulit mendeskripsikan relasi antar-sheet secara manual di chat terpisah dan rawan salah referensi sel saat menyalin rumus.
- **Perilaku Kunci**: Memberi instruksi tingkat workbook atau range, meninjau preview perubahan atau menerapkan langsung, dan mengandalkan Undo/rollback jika ingin membatalkan batch perubahan.

### Persona 2: Penulis Dokumen / Legal / Staf Administrasi (Word Heavy)
- **Peran**: Legal Counsel, Policy Writer, atau Office Administrator yang menyusun kontrak, SOP, dan laporan panjang.
- **Tujuan**: Melakukan drafting, proofreading, parafrase, ringkasan, komentar review, serta restrukturisasi menyeluruh (heading, paragraf, tabel) di seluruh dokumen Word.
- **Frustrasi**: Format dokumen rusak saat copy-paste dan sulit melacak perubahan AI pada dokumen resmi.
- **Perilaku Kunci**: Memilih mode **Preview Diff**, **Direct Apply**, atau **Word Track Changes** agar setiap revisi di seluruh dokumen mudah ditinjau atau di-Accept/Reject.

### Persona 3: Presenter / Manajemen / Konsultan (PowerPoint & Multi-Office Heavy)
- **Peran**: Manager, Management Consultant, atau Trainer yang menyusun presentasi eksekutif serta laporan lintas dokumen.
- **Tujuan**: Membaca struktur seluruh deck, membuat atau menyusun ulang slide, menulis isi slide dan speaker notes secara menyeluruh berdasarkan ringkasan materi.
- **Frustrasi**: Menyalin poin satu per satu dari chat AI ke puluhan slide memakan waktu lama dan tidak konsisten.
- **Perilaku Kunci**: Memerintahkan agen merancang ulang alur presentasi atau melengkapi speaker notes seluruh deck dalam satu sesi Task Pane.

---

## 5. Persyaratan Fitur (Feature Requirements)

### MVP Features (Must Have — v1.0)

- [ ] **Google Subscription Session Auth (Zero API Key)**  
  Deteksi otomatis instalasi `agy` CLI dan status sesi login Google menggunakan perintah resmi (`agy usage --json` dan `agy models`). Jika belum login, Task Pane menampilkan tombol 1-klik **"Login dengan Akun Google"** yang memicu alur OAuth resmi `agy acp --login` di browser sistem.  
  *Acceptance Criteria*: Add-in tidak pernah meminta API Key dan tidak pernah membaca, menyalin, atau mengekstrak cookie/token OAuth Google dari browser atau OS keyring secara manual.

- [ ] **Windows Installer & System Tray Companion App**  
  Distribusi khusus Windows berupa installer `.exe` (NSIS) / `.msi` menggunakan **Tauri v2** yang membundel sidecar Local Bridge Node.js/TypeScript. Menyediakan fitur auto-start Windows, ikon System Tray (status koneksi, restart bridge, buka log, keluar), auto-provisioning sertifikat HTTPS localhost terpercaya di Windows Certificate Store, dan utilitas registrasi manifest add-in untuk Word, Excel, dan PowerPoint.  
  *Acceptance Criteria*: Pengguna Windows dapat menginstal dan mengaktifkan bridge + sertifikat localhost terpercaya tanpa menjalankan perintah terminal manual.

- [ ] **Local Antigravity ACP Engine — Office-Only Mode (`127.0.0.1`)**  
  Layanan companion lokal (HTTPS + WebSocket `wss://127.0.0.1:<port>`) yang men-spawn dan mengelola proses `agy acp --stdio --process-per-session --sandbox --include-default-customizations=false` (hanya mengaktifkan kapabilitas khusus Office di MVP, tanpa memuat custom skills/MCP eksternal user), dengan fallback stateless `agy -p --input-format stream-json --output-format stream-json` untuk quick-actions cepat.  
  *Acceptance Criteria*: Bridge hanya mengikat loopback `127.0.0.1`, memvalidasi header `Origin` secara ketat, mewajibkan pairing token lokal, dan otomatis membersihkan worker `agy` saat sesi/dokumen ditutup.

- [ ] **Task Pane Chat Interface (Responsive 320px–450px)**  
  Antarmuka chat berbasis React 19 + Fluent UI v9 yang menyatu dengan tema Light/Dark Office Windows. Mendukung streaming Markdown, blok thinking/reasoning yang dapat dilipat, kartu status eksekusi tool Office, pemilih model (`agy models`), level reasoning (`--effort`), indikator kuota langganan (`agy usage --json`), serta pemilih mode penerapan (**Preview & Konfirmasi**, **Direct Apply**, dan **Track Changes** untuk Word).  
  *Acceptance Criteria*: Streaming teks tetap responsif tanpa membekukan UI Office, seluruh kontrol muat rapi pada lebar 320px, dan pengguna dapat berpindah mode penerapan kapan saja.

- [ ] **Integrasi Penuh Microsoft Word (`Word.run`)**  
  Membaca seleksi, paragraf aktif, outline, tabel, hingga isi seluruh dokumen. Mendukung modifikasi menyeluruh atas dokumen: Insert, Replace seleksi atau seluruh dokumen, restrukturisasi heading dan tabel, penambahan Comments, serta dukungan **Word Track Changes** native dan **Preview Diff**.  
  *Acceptance Criteria*: Sebelum menulis perubahan besar (seluruh dokumen), sistem menyimpan snapshot/mendukung Undo Office dan memastikan hasil bebas korupsi struktur XML dokumen.

- [ ] **Integrasi Penuh Microsoft Excel (`Excel.run`)**  
  Membaca range terpilih, metadata tabel, struktur sheet, hingga multi-sheet workbook (dengan chunking cerdas agar efisien). Mendukung modifikasi menyeluruh: menulis nilai & rumus secara batch/massal, membuat & memformat tabel, normalisasi data, serta menambah/memperbarui worksheet.  
  *Acceptance Criteria*: Penulisan massal dieksekusi dalam batch terukur agar tidak memicu timeout/freeze Excel, dengan pratinjau target sel/sheet atau snapshot rollback sebelum perubahan diterapkan.

- [ ] **Integrasi Penuh Microsoft PowerPoint (`PowerPoint.run`)**  
  Membaca struktur, teks, dan speaker notes dari slide aktif maupun seluruh presentasi. Mendukung modifikasi menyeluruh: membuat slide baru, mengedit isi teks & judul slide, menghapus atau menyusun ulang urutan slide, serta memperbarui speaker notes seluruh deck.  
  *Acceptance Criteria*: Agen dapat memodifikasi satu atau banyak slide sekaligus melalui API `PowerPoint.run` yang tervalidasi tanpa merusak layout dasar master slide.

- [ ] **Curated Office-Only MCP Server (Full Office Capabilities + Sandbox Guard)**  
  Local Bridge mengekspos MCP Server terkurasi khusus Word, Excel, dan PowerPoint ke sesi `agy acp` agar agen dapat membaca konteks dokumen/workbook/deck dan mengeksekusi rencana perubahan secara terstruktur. Akses OS/shell/filesystem di luar MCP Office tetap terkunci di dalam `--sandbox` dan diblokir kecuali mendapat persetujuan eksplisit pengguna.  
  *Acceptance Criteria*: Agen hanya memiliki akses tool Office yang terdaftar pada MVP; permintaan tool non-Office otomatis dijeda dan membutuhkan kartu persetujuan eksplisit di Task Pane.

- [ ] **Riwayat Percakapan per Dokumen**  
  Menghubungkan `conversationId` Antigravity ke properti kustom file `.docx`, `.xlsx`, dan `.pptx` (`Office.context.document.settings` / `CustomProperty`) sehingga membuka kembali dokumen yang sama menawarkan lanjutan sesi (`--conversation` / `agy conversations list`).  
  *Acceptance Criteria*: Pengguna dapat melanjutkan percakapan lama yang terikat pada dokumen atau memulai sesi baru secara instan.

- [ ] **Onboarding & Health Check Panel**  
  Panel diagnostik 3-langkah otomatis di Task Pane untuk memeriksa: (1) Status Windows Tray Bridge & Sertifikat HTTPS, (2) Ketersediaan `agy` CLI, dan (3) Status Sesi Langganan Google, disertai tombol aksi perbaikan 1-klik.  
  *Acceptance Criteria*: Setiap kegagalan prasyarat menampilkan indikator yang tepat dan tombol aksi langsung (mis. jalankan bridge atau login Google).

### Phase 2 Features (Should Have — v1.x)

- [ ] **Integrasi Microsoft Outlook**: Drafting balasan email, ringkasan thread panjang, dan ekstraksi action items di Outlook Windows.
- [ ] **Opt-in Antigravity Customizations (`--include-default-customizations=true`)**: Mengizinkan pengguna mengaktifkan custom skills, workflows, `/` slash commands, `@` mentions, dan MCP server eksternal Antigravity lokal dari dalam Task Pane.
- [ ] **Multi-File / Cross-Office Workspace Context (`--add-dir`)**: Melampirkan file referensi lokal lain (mis. PDF/CSV/dokumen lain) untuk diproses bersama dokumen Office yang sedang dibuka.
- [ ] **Auto-Update Windows Companion App**: Pembaruan otomatis untuk aplikasi Tray Companion dan sidecar Bridge.

### Future Features (Nice to Have — v2.0+)

- [ ] **Unified Manifest for Microsoft 365 & Enterprise Deployment**: Migrasi ke Unified Manifest dan distribusi terpusat melalui Microsoft 365 Admin Center.
- [ ] **Dukungan macOS Office & Office on the Web**: Perluasan lintas platform termasuk pairing bridge lokal secara opt-in untuk Office Web.
- [ ] **Multi-Agent / Cross-Office Workflow Mode**: Orkestrasi multi-agen untuk audit dokumen panjang atau sinkronisasi otomatis data Excel ke laporan Word dan deck PowerPoint.

---

## 6. Arsitektur Teknis (Technical Architecture)

### Diagram Arsitektur

```mermaid
flowchart LR
    Office["Microsoft Office Windows (Word / Excel / PowerPoint)"] <-->|"Office.js API"| Pane["Task Pane UI (React 19 + Fluent UI v9)"]
    Pane <-->|"HTTPS + WSS 127.0.0.1 (Bearer Token + Strict Origin)"| Tray["Windows Tray Companion (Tauri v2) + Local Bridge (Node.js + Office-Only MCP)"]
    Tray <-->|"JSON-RPC stdio (agy acp --stdio --sandbox --include-default-customizations=false)"| Agy["Antigravity CLI (agy)"]
    Agy <-->|"OS Keyring OAuth Session"| Cloud["Google Antigravity Cloud (Subscription)"]
```

### Keputusan Stack (Stack Decision)

| Layer | Teknologi | Rasional |
|---|---|---|
| Office Add-in UI | React 19 + TypeScript + Vite + Fluent UI React v9 + Tailwind CSS v4 | UI responsif 320px–450px dengan komponen Fluent v9 yang konsisten dengan tema Windows & Microsoft Office. |
| Office Host Integration | `@microsoft/office-js` + Multi-Host Add-in-Only XML Manifest | Mendukung Word, Excel, dan PowerPoint Windows Desktop secara stabil dan deterministik untuk sideloading/registrasi lokal. |
| Desktop Shell & Installer | Tauri v2 (Windows System Tray + NSIS/MSI Installer) | Ringan, native Windows, mengelola auto-start, system tray, setup sertifikat HTTPS localhost, dan membundel sidecar Local Bridge. |
| Local Bridge Sidecar | Node.js 22+ LTS + TypeScript + Fastify/Hono + `ws` | Menangani streaming WebSocket dua arah, manajemen proses `agy acp`, pairing token, dan server Office MCP lokal. |
| Local HTTPS / TLS | `office-addin-dev-certs` (dev) & Windows Cert Store installer helper (prod) | WebView2 Microsoft Office mewajibkan endpoint `https://` dan `wss://` ber-sertifikat tepercaya di Windows. |
| Agent Runtime Engine | Official Antigravity CLI (`agy acp`, `agy -p`, `agy usage --json`, `agy models`, `agy conversations`) | Memanfaatkan sesi langganan Google di OS keyring secara resmi tanpa API key terpisah atau scraping. |
| Agent-to-Office Tooling | Curated Office-Only MCP Server (Word, Excel, PowerPoint) | Memberi agen akses terstruktur penuh terhadap konten Office sambil tetap mengisolasi sistem OS lewat `--sandbox`. |
| Testing & QA | Vitest + Playwright (mock Office.js) + Windows Office Sideloading QA | Pengujian unit protokol bridge/MCP, E2E UI Task Pane, serta verifikasi langsung di Word, Excel, dan PowerPoint Windows. |

### Architecture Decisions (ADRs)

- **ADR-001: Autentikasi Resmi `agy acp` dalam Office-Only Mode**  
  Menggunakan `agy acp` dan subperintah resmi `agy` CLI sebagai jembatan ke langganan Google pengguna, dengan `--include-default-customizations=false` pada MVP v1.0. Menjamin kepatuhan penuh, nol biaya API ganda, keamanan kredensial di OS keyring resmi `agy`, serta fokus agen murni untuk kapabilitas Office sebelum ekspansi di Fase 2.
- **ADR-002: Arsitektur Two-Layer dengan Windows Tray Companion (Tauri v2 + Node.js Sidecar)**  
  WebView2 pada Office Add-in tidak dapat men-spawn proses CLI atau mengakses `stdio`. Bundling sidecar Node.js Bridge di dalam Tauri v2 Windows Tray App menghilangkan kebutuhan pengguna menjalankan terminal secara manual dan otomatis menyiapkan sertifikat HTTPS localhost serta registrasi manifest.
- **ADR-003: Full-Scope Editing dengan Keamanan Berlapis (Layered Safety)**  
  Karena agen diizinkan mengubah seluruh dokumen Word, workbook Excel, atau presentasi PowerPoint, keamanan dijamin melalui tiga lapis: (1) mode penerapan fleksibel (**Preview Diff**, **Direct Apply**, atau **Word Track Changes**), (2) mekanisme **Pre-Apply Snapshot Rollback** + Office Undo stack, dan (3) **`--sandbox` aktif default** + delimiter batas XML anti-prompt-injection agar konten dokumen eksternal tidak bisa memicu eksekusi shell/OS tanpa izin.
- **ADR-004: Multi-Host XML Manifest Khusus Windows Desktop**  
  Menggunakan Add-in-Only XML Manifest yang mencakup host `Document` (Word), `Workbook` (Excel), dan `Presentation` (PowerPoint) pada MVP agar kompatibel di Microsoft 365 & Office 2021+ Windows Desktop, dengan jalur migrasi ke Unified Manifest di v2.0.

### Detail Protokol Komunikasi & Kontrak Endpoint Bridge

**REST Endpoints (`https://127.0.0.1:<port>`)**:
- `GET /health` — Memeriksa status Windows Tray Bridge, status sertifikat, versi protokol, dan ketersediaan binary `agy` CLI.
- `GET /auth/status` — Mengecek status sesi langganan Google melalui `agy`.
- `POST /auth/login` — Memicu alur login Google interaktif resmi (`agy acp --login`).
- `GET /models` — Mengambil daftar model aktif untuk akun langganan (`agy models`).
- `GET /usage` — Mengambil sisa kuota langganan (`agy usage --json`).
- `GET /conversations` — Mengambil daftar percakapan (`agy conversations list`) untuk dipetakan ke dokumen.
- `POST /snapshots/rollback` — Mengembalikan state/metadata snapshot pra-eksekusi bila pengguna membatalkan perubahan batch besar.

**WebSocket Stream (`wss://127.0.0.1:<port>/ws/session`)**:
- Autentikasi via pairing token lokal (`Authorization: Bearer <token>` / subprotocol handshake) dan validasi header `Origin` ketat.
- Mendukung event dua arah: pengiriman prompt + `OfficeContextSnapshot`, streaming thinking & text delta, pemanggilan & hasil **Office-Only MCP Tools** (read/write Word, Excel, PowerPoint), pengiriman `PendingEditProposal` (untuk Preview/Track Changes/Direct Apply), serta `tool_permission_request` (`approve`/`deny`) untuk akses di luar Office.

---

## 7. Model Data (High-Level)

```text
LocalBridgeConfig (1) ──manages──> (*) AgentSession
OfficeDocumentBinding (1) ──links_to──> (*) AgentSession
AgentSession (1) ──receives──> (*) OfficeContextSnapshot
AgentSession (1) ──proposes──> (*) PendingEditProposal
PendingEditProposal (1) ──references──> (0..1) DocumentBackupSnapshot
```

**Entitas Utama**:
- **`LocalBridgeConfig`**: `port`, `pairingTokenHash`, `certThumbprint`, `defaultSandbox` (`true`), `includeDefaultCustomizations` (`false`).
- **`OfficeDocumentBinding`**: `documentId`, `hostApp` (`word` | `excel` | `powerpoint`), `lastConversationId`, `preferredApplyMode` (`preview` | `direct` | `track_changes`).
- **`AgentSession`**: `sessionId`, `conversationId`, `model`, `effort`, `acpPid`, `status` (`idle` | `running` | `awaiting_approval` | `error`).
- **`OfficeContextSnapshot`**: `hostApp`, `scope` (`selection` | `full_document` | `workbook` | `deck`), `addressOrSectionRef`, `chunkedContent`, `tokenEstimate`.
- **`PendingEditProposal`**: `proposalId`, `hostApp`, `applyMode`, `actionType` (`word_replace_all` | `word_insert` | `word_track_changes` | `word_comment` | `excel_write_batch` | `excel_manage_sheet` | `ppt_edit_slides` | `ppt_reorder_slides` | `ppt_speaker_notes`), `targetRef`, `diffPreview`, `status` (`pending` | `applied` | `rolled_back` | `rejected`).
- **`DocumentBackupSnapshot`**: `snapshotId`, `hostApp`, `capturedAt`, `payloadRef` (disimpan sementara dalam memori/temp lokal terenkripsi untuk rollback sesi aktif).

**Prinsip Penyimpanan Lokal**:  
Bridge hanya menyimpan konfigurasi lokal, metadata binding dokumen–percakapan, serta snapshot rollback sementara di penyimpanan lokal Windows. Konten dokumen sensitif tidak dikirim ke server eksternal selain melalui kanal resmi `agy` milik sesi langganan Google pengguna.

---

## 8. Alur Pengguna (User Flows)

### Flow 1: Windows Installer, System Tray & Login Langganan Google
1. Pengguna menjalankan Windows Installer (`AntigravityOfficeSetup.exe` / `.msi`) → aplikasi memasang Windows System Tray Companion, Local Bridge sidecar, sertifikat HTTPS localhost, serta mendaftarkan XML Manifest ke Office.
2. Pengguna membuka Word, Excel, atau PowerPoint di Windows dan mengklik tombol **Antigravity** di Ribbon.
3. Task Pane menjalankan Health Check 3-langkah (`Tray Bridge` → `agy CLI` → `Google Session`).
4. Jika belum login, pengguna menekan **"Login dengan Akun Google"** → Bridge menjalankan `agy acp --login` → pengguna menyelesaikan login resmi Google di browser.
5. Task Pane otomatis menampilkan status terhubung, daftar model (`agy models`), dan indikator kuota (`agy usage --json`).

### Flow 2: Modifikasi Menyeluruh Dokumen / Workbook / Presentasi
1. Pengguna memilih mode penerapan (**Preview Diff**, **Direct Apply**, atau **Track Changes** untuk Word) dan mengirim instruksi di Task Pane (mis. *"Restrukturisasi seluruh laporan ini"*, *"Buat sheet ringkasan keuangan dari data Sheet1-Sheet3"*, atau *"Buat 10 slide presentasi beserta speaker notes dari ringkasan ini"*).
2. Add-in mengambil `OfficeContextSnapshot` (seleksi atau seluruh dokumen/workbook/deck secara ter-chunk) via `Office.js`, membungkusnya dengan tag batas XML aman, lalu mengirim ke Bridge lewat `wss://127.0.0.1:<port>/ws/session`.
3. Bridge meneruskan ke `agy acp --stdio` (Office-Only Mode). Agen membaca konteks tambahan lewat Office MCP Server dan menghasilkan rencana perubahan (`PendingEditProposal`).
4. Jika mode **Preview Diff** aktif, pengguna meninjau diff/daftar slide/range target lalu klik **Terapkan**; jika mode **Direct Apply** atau **Track Changes** aktif, Task Pane menyimpan snapshot pra-eksekusi dan mengeksekusi perubahan via `Office.js` secara batch/atomic.
5. Pengguna dapat menekan **Urungkan (Rollback)** jika ingin mengembalikan dokumen ke state sebelum batch dijalankan.

```mermaid
sequenceDiagram
    participant U as Pengguna
    participant UI as "Task Pane UI (Office.js)"
    participant B as "Windows Tray Bridge (127.0.0.1)"
    participant A as "agy acp Worker (Office-Only Sandbox)"

    U->>UI: Pilih mode apply & kirim instruksi penuh
    UI->>UI: Ambil konteks Office.js & bungkus tag XML aman
    UI->>B: WSS prompt + OfficeContextSnapshot
    B->>A: JSON-RPC turn request (Office MCP Tools)
    A-->>B: Stream thinking & text delta / EditProposal
    B-->>UI: Stream respon & rencana modifikasi penuh
    alt Mode Preview Diff
        U->>UI: Tinjau diff/target & klik "Terapkan"
    else Mode Direct Apply / Track Changes
        UI->>UI: Simpan snapshot pra-eksekusi otomatis
    end
    UI->>UI: Eksekusi batch Word.run / Excel.run / PowerPoint.run
```

### Flow 3: Isolasi Sandbox & Prompt Injection Guard
1. Saat membaca dokumen/workbook/slide dari pihak eksternal yang mengandung teks instruksi berbahaya (*prompt injection*), agen mencoba memanggil tool di luar cakupan Office-Only MCP (mis. perintah shell atau baca file sistem).
2. Flag `--sandbox` dan Bridge memblokir/menjeda eksekusi otomatis tersebut serta mengirim `tool_permission_request` ke Task Pane.
3. Pengguna melihat peringatan risiko beserta detail argumen dan dapat langsung menekan **Tolak** sehingga dokumen tetap aman tanpa kebocoran data lokal.

---

## 9. Persyaratan Non-Fungsional (Non-Functional Requirements)

| Kategori | Persyaratan & Target |
|---|---|
| **Performa & Batching** | Waktu muat awal Task Pane `< 1.5 detik`; overhead routing Bridge `< 50ms`; eksekusi penulisan menyeluruh di Word/Excel/PowerPoint dipecah dalam batch aman agar Office UI tidak *Not Responding*. |
| **Keamanan & Privasi** | Bind eksklusif `127.0.0.1`; pairing token per instalasi; validasi `Origin` ketat; HTTPS/WSS wajib dengan sertifikat Windows terpercaya; `agy acp --sandbox --include-default-customizations=false` aktif secara default; nol ekstraksi cookie/token browser; proteksi *prompt injection* dengan tag batas XML. |
| **Keandalan** | Auto-reconnect WebSocket dengan exponential backoff; pembersihan proses child `agy` saat dokumen/tray ditutup; penanganan jelas saat kuota langganan (`agy usage`) habis; dukungan rollback snapshot pada modifikasi penuh. |
| **Kompatibilitas OS & Office** | **Windows 10 / Windows 11** (64-bit) dengan **Microsoft 365 / Office 2021+ Desktop** (Word, Excel, PowerPoint) berbasis **WebView2 Runtime** dan binary resmi `agy` CLI. |
| **Batas Payload & Chunking** | Chunking cerdas dan ringkasan struktur otomatis saat membaca dokumen Word panjang, workbook multi-sheet besar, atau deck puluhan slide agar tetap masuk batas konteks secara optimal. |

---

## 10. Di Luar Ruang Lingkup (Out of Scope — v1.0)

- Tidak mendukung input atau penggunaan Gemini API Key manual maupun penagihan Vertex AI pada MVP v1.0 (fokus penuh pada sesi langganan Google via `agy`).
- Tidak melakukan *reverse-engineering* endpoint web internal Google, pencurian cookie browser, atau bypass mekanisme autentikasi/kuota langganan.
- Tidak menyediakan backend cloud atau server SaaS perantara; seluruh jembatan komunikasi berjalan 100% lokal di perangkat Windows pengguna.
- Tidak mendukung Microsoft Office Desktop versi lama berbasis mesin browser IE11 atau EdgeHTML (wajib WebView2).
- Tidak menargetkan publikasi ke Microsoft AppSource publik pada v1.0 karena ketergantungan pada Windows Local Bridge dan `agy` CLI lokal (distribusi via Windows Installer lokal / internal).
- Tidak mencakup dukungan **macOS**, **Office on the Web**, integrasi **Microsoft Outlook**, maupun pemuatan **custom skills & MCP server eksternal Antigravity** (`--include-default-customizations=true`) pada MVP v1.0 (semuanya dijadwalkan pada Fase 2/3).

---

## 11. Keputusan Terkunci (Resolved Open Questions)

- [x] **Target Aplikasi Office MVP**: Langsung mendukung **Microsoft Word + Microsoft Excel + Microsoft PowerPoint** secara bersamaan di v1.0.
- [x] **Target Sistem Operasi**: Fokus **Windows saja** (Windows 10/11 Desktop) untuk MVP v1.0.
- [x] **Format Distribusi Local Bridge**: Langsung membangun **Windows Installer + System Tray Companion App** untuk pengalaman instalasi dan penggunaan native.
- [x] **Mode & Cakupan Edit di Office**: Mendukung **modifikasi menyeluruh** (seluruh dokumen, workbook, dan presentasi) dengan pilihan **Preview Diff**, **Direct Apply**, dan **Word Track Changes** disertai pengaman snapshot rollback & OS `--sandbox`.
- [x] **Cakupan Customizations Antigravity di MVP**: Menggunakan **Office-Only Mode** terlebih dahulu (`--include-default-customizations=false`) agar ringan, stabil, dan ketat ke kapabilitas Office; custom skills/MCP lokal Antigravity masuk Fase 2.

---

## 12. Persetujuan & Sign-off (Approval & Sign-off)

| Pemangku Kepentingan | Peran | Status |
|---|---|---|
| User (Pemilik Proyek) | Product Owner | ✅ Approved (v1.0.0) |
| Antigravity | Architecture & Engineering | ✅ Approved (v1.0.0) |
