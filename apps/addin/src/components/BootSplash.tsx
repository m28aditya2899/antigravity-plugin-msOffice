interface BootSplashProps {
  label: string;
}

export function BootSplash({ label }: BootSplashProps) {
  return (
    <div className="boot-splash" role="status" aria-live="polite">
      <div className="boot-logo-wrap">
        <svg className="boot-ring" width="60" height="60" viewBox="0 0 60 60" fill="none" aria-hidden="true">
          <defs>
            <linearGradient id="agBootGrad" x1="6" y1="6" x2="54" y2="54" gradientUnits="userSpaceOnUse">
              <stop offset="0%" stopColor="#38bdf8" />
              <stop offset="50%" stopColor="#6378ff" />
              <stop offset="100%" stopColor="#9d6bff" />
            </linearGradient>
          </defs>
          <circle
            cx="30"
            cy="30"
            r="26"
            stroke="url(#agBootGrad)"
            strokeWidth="2"
            strokeLinecap="round"
            strokeDasharray="110 54"
          />
        </svg>

        <svg className="boot-star" width="32" height="32" viewBox="0 0 40 40" fill="none" aria-hidden="true">
          <defs>
            <linearGradient id="agBootStar" x1="4" y1="4" x2="36" y2="36" gradientUnits="userSpaceOnUse">
              <stop offset="0%" stopColor="#38bdf8" />
              <stop offset="50%" stopColor="#6378ff" />
              <stop offset="100%" stopColor="#9d6bff" />
            </linearGradient>
          </defs>
          <path
            d="M20 4.5C21 13.4 26.6 19 35.5 20C26.6 21 21 26.6 20 35.5C19 26.6 13.4 21 4.5 20C13.4 19 19 13.4 20 4.5Z"
            fill="url(#agBootStar)"
          />
        </svg>
      </div>

      <div className="boot-label">{label}</div>

      <div className="boot-bar" aria-hidden="true">
        <div className="boot-bar-fill" />
      </div>
    </div>
  );
}
