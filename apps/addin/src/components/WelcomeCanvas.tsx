import type { AppLanguage, HostApp, TierInfo, UsageResponse } from '@antigravity-office/shared';
import { getStrings } from '../i18n.js';

interface WelcomeCanvasProps {
  lang: AppLanguage;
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
  const t = getStrings(props.lang).welcome;
  const geminiBucket = props.usage?.groups
    .find((g) => g.name.toLowerCase().includes('gemini'))
    ?.buckets.find((b) => b.window === '5h' || b.window === 'weekly');
  const quotaPct =
    geminiBucket !== undefined ? `${Math.round(geminiBucket.remainingFraction * 100)}%` : null;

  return (
    <div className="welcome-wrap">
      <AntigravityMark />
      <h1 className="welcome-title">
        {t.titleLine1}
        <br />
        {t.titleLine2}
      </h1>

      <div className="welcome-skills">
        {t.skills[props.hostApp].map((skill) => (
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
        {props.tier?.name ?? t.defaultTier}
        {quotaPct ? ` • ${t.quotaPrefix} ${quotaPct}` : ''}
      </div>
    </div>
  );
}
