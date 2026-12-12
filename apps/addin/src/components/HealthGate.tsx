import { Button, Spinner, Text } from '@fluentui/react-components';
import {
  CheckmarkCircleRegular,
  DismissCircleRegular,
  PersonAccountsRegular,
} from '@fluentui/react-icons';
import type { AuthStatusResponse, HealthResponse } from '@antigravity-office/shared';

interface HealthGateProps {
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
  const bridgeOk = Boolean(props.health?.ok);
  const agyOk = Boolean(props.health?.agyFound);
  const authOk = Boolean(props.auth?.authenticated);

  return (
    <main className="pane-main" style={{ justifyContent: 'center' }}>
      <div className="action-card" style={{ padding: '16px', gap: '12px' }}>
        <h1 className="welcome-title" style={{ fontSize: '20px', textAlign: 'left' }}>
          Hubungkan Antigravity
        </h1>

        <Text size={200} style={{ color: 'var(--ag-muted)' }}>
          Menggunakan sesi langganan Google resmi melalui Antigravity CLI tanpa API Key.
        </Text>

        {props.loading ? (
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
            <Spinner size="tiny" />
            <Text size={200} style={{ color: 'var(--ag-muted)' }}>
              Memeriksa Local Bridge & sesi Google...
            </Text>
          </div>
        ) : (
          <div style={{ display: 'flex', flexDirection: 'column', gap: '10px' }}>
            <StepStatus
              ok={bridgeOk}
              label="1. Windows Local Bridge"
              detail={
                bridgeOk
                  ? `Aktif di port ${props.health?.port} (${props.health?.tlsEnabled ? 'HTTPS' : 'HTTP'})`
                  : 'Layanan belum aktif. Jalankan aplikasi Antigravity for Office.'
              }
            />
            <StepStatus
              ok={agyOk}
              label="2. Antigravity CLI (agy)"
              detail={
                agyOk
                  ? `Terdeteksi: ${props.health?.agyPath ?? 'agy'}`
                  : 'Binary agy.exe belum ditemukan.'
              }
            />
            <StepStatus
              ok={authOk}
              label="3. Sesi Langganan Google"
              detail={
                authOk
                  ? 'Terhubung dengan akun Google aktif.'
                  : props.auth?.reason ?? 'Silakan login dengan akun Google berlangganan.'
              }
            />
          </div>
        )}

        {props.error ? (
          <Text size={100} style={{ color: 'var(--ag-error)' }}>
            {props.error}
          </Text>
        ) : null}

        <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
          {bridgeOk && agyOk && !authOk ? (
            <Button
              appearance="primary"
              icon={<PersonAccountsRegular />}
              disabled={props.loginBusy}
              onClick={props.onLogin}
            >
              {props.loginBusy ? 'Membuka Login Google...' : 'Login dengan Akun Google'}
            </Button>
          ) : null}
          <Button appearance="secondary" onClick={props.onRetry} disabled={props.loading}>
            Periksa Ulang
          </Button>
        </div>
      </div>
    </main>
  );
}
