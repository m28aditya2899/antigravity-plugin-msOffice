import { Button, Spinner, Text } from '@fluentui/react-components';
import {
  CheckmarkCircleRegular,
  DismissCircleRegular,
  PersonAccountsRegular,
} from '@fluentui/react-icons';
import type { AppLanguage, AuthStatusResponse, HealthResponse } from '@antigravity-office/shared';
import { getStrings } from '../i18n.js';

interface HealthGateProps {
  lang: AppLanguage;
  onChangeLang: (lang: AppLanguage) => void;
  loading: boolean;
  loginBusy: boolean;
  health: HealthResponse | null;
  auth: AuthStatusResponse | null;
  error: string | null;
  onRetry: () => void;
  onLogin: () => void;
}

function StepStatus({ ok, label, detail }: { ok: boolean; label: string; detail: string }) {
  return (
    <div style={{ display: 'flex', alignItems: 'flex-start', gap: '8px' }}>
      {ok ? (
        <CheckmarkCircleRegular style={{ color: '#2ea043', fontSize: 18, flexShrink: 0 }} />
      ) : (
        <DismissCircleRegular style={{ color: 'var(--ag-error)', fontSize: 18, flexShrink: 0 }} />
      )}
      <div style={{ display: 'flex', flexDirection: 'column', gap: '2px', minWidth: 0 }}>
        <Text weight="semibold" size={200} style={{ color: 'var(--ag-text)' }}>
          {label}
        </Text>
        <Text size={100} style={{ color: 'var(--ag-muted)' }}>
          {detail}
        </Text>
      </div>
    </div>
  );
}

export function HealthGate(props: HealthGateProps) {
  const t = getStrings(props.lang).health;
  const bridgeOk = Boolean(props.health?.ok);
  const agyOk = Boolean(props.health?.agyFound);
  const authOk = Boolean(props.auth?.authenticated);

  return (
    <main className="pane-main" style={{ justifyContent: 'center' }}>
      <div className="action-card" style={{ padding: '16px', gap: '12px' }}>
        <div className="health-header-row">
          <h1 className="welcome-title" style={{ fontSize: '20px', textAlign: 'left' }}>
            {t.title}
          </h1>
          <div className="health-lang-group" role="group" aria-label="Language">
            {(['en', 'id'] as AppLanguage[]).map((code) => (
              <button
                key={code}
                type="button"
                className={`effort-btn ${props.lang === code ? 'active' : ''}`}
                aria-pressed={props.lang === code}
                onClick={() => props.onChangeLang(code)}
                style={{ padding: '3px 8px' }}
              >
                {code.toUpperCase()}
              </button>
            ))}
          </div>
        </div>

        <Text size={200} style={{ color: 'var(--ag-muted)' }}>
          {t.subtitle}
        </Text>

        {props.loading ? (
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
            <Spinner size="tiny" />
            <Text size={200} style={{ color: 'var(--ag-muted)' }}>
              {t.checking}
            </Text>
          </div>
        ) : (
          <div style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
            <StepStatus
              ok={bridgeOk}
              label={t.serviceLabel}
              detail={
                bridgeOk
                  ? t.serviceOk(props.health?.port, props.health?.tlsEnabled ? 'HTTPS' : 'HTTP')
                  : t.serviceDown
              }
            />
            <StepStatus
              ok={agyOk}
              label={t.appLabel}
              detail={agyOk ? t.appOk : t.appMissing}
            />
            <StepStatus
              ok={authOk}
              label={t.accountLabel}
              detail={authOk ? t.accountOk : props.auth?.reason ?? t.accountMissing}
            />
          </div>
        )}

        {props.error ? (
          <Text size={100} style={{ color: 'var(--ag-error)' }}>
            {props.error}
          </Text>
        ) : null}

        <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
          {bridgeOk && !agyOk ? (
            <Button
              appearance="primary"
              onClick={() => window.open('https://antigravity.google', '_blank', 'noopener,noreferrer')}
            >
              {t.downloadAgyBtn}
            </Button>
          ) : null}
          {bridgeOk && agyOk && !authOk ? (
            <Button
              appearance="primary"
              icon={<PersonAccountsRegular />}
              disabled={props.loginBusy}
              onClick={props.onLogin}
            >
              {props.loginBusy ? t.signInOpening : t.signInBtn}
            </Button>
          ) : null}
          <Button appearance="secondary" onClick={props.onRetry} disabled={props.loading}>
            {t.retryBtn}
          </Button>
        </div>
      </div>
    </main>
  );
}
