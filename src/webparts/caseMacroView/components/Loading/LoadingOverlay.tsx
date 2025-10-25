import * as React from 'react';
import { Spinner, SpinnerSize } from '@fluentui/react';
import { useLoading } from './LoadingContext';

export const LoadingOverlay: React.FC = () => {
  const { active, message } = useLoading();
  if (!active) return null;

  return (
    <div
      style={{
        position: 'absolute',
        inset: 0,
        background: 'rgba(255,255,255,0.65)',
        backdropFilter: 'blur(2px)',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        zIndex: 10,
      }}
      aria-live="polite"
      aria-busy="true"
    >
      <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 10 }}>
        <Spinner size={SpinnerSize.large} />
        {message && <div style={{ fontWeight: 600 }}>{message}</div>}
      </div>
    </div>
  );
};