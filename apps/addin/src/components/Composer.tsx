import { Button, Textarea } from '@fluentui/react-components';
import { SendRegular, StopRegular } from '@fluentui/react-icons';

interface ComposerProps {
  value: string;
  onChange: (val: string) => void;
  onSend: () => void;
  onStop: () => void;
  streaming: boolean;
  disabled: boolean;
}

export function Composer(props: ComposerProps) {
  return (
    <div
      style={{
        padding: '8px 12px 10px',
        borderTop: '1px solid var(--colorNeutralStroke2)',
        display: 'flex',
        flexDirection: 'column',
        gap: '6px',
      }}
    >
      <Textarea
        resize="vertical"
        placeholder="Ketik instruksi untuk Word, Excel, atau PowerPoint..."
        value={props.value}
        disabled={props.disabled}
        onChange={(_, data) => props.onChange(data.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            if (!props.streaming && !props.disabled && props.value.trim()) {
              props.onSend();
            }
          }
        }}
        rows={3}
      />

      <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '6px' }}>
        {props.streaming ? (
          <Button size="small" appearance="secondary" icon={<StopRegular />} onClick={props.onStop}>
            Hentikan
          </Button>
        ) : (
          <Button
            size="small"
            appearance="primary"
            icon={<SendRegular />}
            disabled={props.disabled || !props.value.trim()}
            onClick={props.onSend}
          >
            Kirim
          </Button>
        )}
      </div>
    </div>
  );
}
