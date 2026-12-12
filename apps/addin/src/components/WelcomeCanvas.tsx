import type { HostApp, TierInfo, UsageResponse } from '@antigravity-office/shared';

interface SkillSuggestion {
  command: string;
  prompt: string;
}

const HOST_SKILLS: Record<HostApp, SkillSuggestion[]> = {
  excel: [
    {
      command: '/analisis-sheet',
      prompt:
        'Analisis isi sheet/range aktif ini, temukan insight utama, dan deteksi jika ada anomali angka atau rumus.',
    },
    {
      command: '/bersihkan-data',
      prompt:
        'Periksa kebersihan data pada sheet/range ini dan rapikan format atau isi yang tidak konsisten menggunakan tool Excel.',
    },
    {
      command: '/buat-rumus',
      prompt:
        'Buatkan rumus Excel yang tepat untuk tabel/range aktif dan tuliskan hasilnya dengan excel_write_batch.',
    },
    {
      command: '/ringkasan-workbook',
      prompt:
        'Buat worksheet ringkasan eksekutif dari seluruh sheet di workbook ini menggunakan tool Excel.',
    },
  ],
  word: [
    {
      command: '/revisi-dokumen',
      prompt:
        'Periksa, rapikan struktur, ejaan, dan kejelasan seluruh dokumen Word ini menggunakan tool Word.',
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
      prompt: 'Berikan komentar review kritis pada bagian aktif menggunakan word_add_comment.',
    },
  ],
  powerpoint: [
    {
      command: '/susun-deck',
      prompt: 'Evaluasi alur presentasi dan susun ulang atau lengkapi isi seluruh slide agar lebih kuat.',
    },
    {
      command: '/rapikan-slide',
      prompt: 'Perbaiki struktur dan ketajaman teks seluruh slide presentasi ini menggunakan ppt_edit_slides.',
    },
    {
      command: '/speaker-notes',
      prompt: 'Buatkan speaker notes yang natural untuk setiap slide pada deck ini menggunakan ppt_update_notes.',
    },
    {
      command: '/slide-kesimpulan',
      prompt: 'Tambahkan slide kesimpulan dan langkah tindak lanjut berdasarkan isi seluruh presentasi.',
    },
  ],
};

interface WelcomeCanvasProps {
  hostApp: HostApp;
  disabled: boolean;
  tier?: TierInfo;
  usage?: UsageResponse;
  onSelectSkill: (prompt: string) => void;
}

function AntigravityMark() {
  return (
    <svg width="40" height="40" viewBox="0 0 40 40" fill="none" aria-hidden="true">
      <defs>
        <linearGradient id="agSparkGrad" x1="4" y1="4" x2="36" y2="36" gradientUnits="userSpaceOnUse">
          <stop offset="0%" stopColor="#38bdf8" />
          <stop offset="50%" stopColor="#6378ff" />
          <stop offset="100%" stopColor="#9d6bff" />
        </linearGradient>
      </defs>
      <circle
        cx="20"
        cy="20"
        r="17"
        stroke="url(#agSparkGrad)"
        strokeOpacity="0.28"
        strokeWidth="1.5"
      />
      <path
        d="M20 5.5C20.9 13.7 26.3 19.1 34.5 20C26.3 20.9 20.9 26.3 20 34.5C19.1 26.3 13.7 20.9 5.5 20C13.7 19.1 19.1 13.7 20 5.5Z"
        fill="url(#agSparkGrad)"
      />
    </svg>
  );
}

export function WelcomeCanvas(props: WelcomeCanvasProps) {
  const geminiBucket = props.usage?.groups
    .find((g) => g.name.toLowerCase().includes('gemini'))
    ?.buckets.find((b) => b.window === '5h' || b.window === 'weekly');
  const quotaPct =
    geminiBucket !== undefined ? `${Math.round(geminiBucket.remainingFraction * 100)}%` : null;

  return (
    <div className="welcome-wrap">
      <AntigravityMark />
      <h1 className="welcome-title">
        Mulai cepat dengan
        <br />
        perintah berikut:
      </h1>

      <div className="welcome-skills">
        {HOST_SKILLS[props.hostApp].map((skill) => (
          <button
            key={skill.command}
            type="button"
            className="skill-pill"
            disabled={props.disabled}
            onClick={() => props.onSelectSkill(skill.prompt)}
          >
            {skill.command}
          </button>
        ))}
      </div>

      <div className="welcome-sub">
        {props.tier?.name ?? 'Sesi Langganan Google'}
        {quotaPct ? ` • Kuota ${quotaPct}` : ''}
      </div>
    </div>
  );
}
