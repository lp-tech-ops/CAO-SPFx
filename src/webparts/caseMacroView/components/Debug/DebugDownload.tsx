import * as React from 'react';
import { logger } from '../../utils/logger';

/** Tiny, unobtrusive link that appears only when ?caseDebug=on (or session enabled). */
export const DebugDownload: React.FC = () => {
  const enabled = !!(window as any).__CASE_DEBUG__;
  if (!enabled) return null;

  return (
    <div style={{
      position: 'absolute',
      bottom: 6,
      right: 8,
      fontSize: 12,
      opacity: 0.8,
      zIndex: 2,
      background: 'rgba(255,255,255,.7)',
      backdropFilter: 'blur(2px)',
      borderRadius: 4,
      padding: '2px 6px',
      boxShadow: '0 1px 3px rgba(0,0,0,.12)'
    }}>
      <a
        href="#"
        onClick={(e) => { e.preventDefault(); logger.dump('case-diagnostics.json'); }}
        title="Download diagnostics JSON"
        style={{ textDecoration: 'none' }}
      >
        ⬇ Download diagnostics
      </a>
    </div>
  );
};
