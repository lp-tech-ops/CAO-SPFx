import { logger } from './logger';

function readQueryParam(name: string): string | null {
  try { return new URLSearchParams(window.location.search).get(name); }
  catch { return null; }
}

function parseUrlFlag(): boolean | null {
  const v = readQueryParam('caseDebug');
  if (v == null) return null;
  if (/^(1|true|on|yes)$/i.test(v)) return true;
  if (/^(0|false|off|no)$/i.test(v)) return false;
  return true; // any other value -> treat as "on"
}

function setEnabled(v: boolean, persist: boolean) {
  (window as any).__CASE_DEBUG__ = v;
  if (persist) sessionStorage.setItem('caseDebug', v ? '1' : '0');
  if (v) logger.reset(); // start clean each time it's enabled
}

function initialEnabled(): boolean {
  const urlFlag = parseUrlFlag();
  if (urlFlag !== null) return urlFlag;
  return sessionStorage.getItem('caseDebug') === '1';
}

/** Call once at app start. Returns a cleanup (noop here, kept for symmetry). */
export function installDebugControls(): () => void {
  setEnabled(initialEnabled(), false);

  // Optional tiny API if someone *does* have console access:
  (window as any).CASE_DEBUG = {
    on:  () => setEnabled(true,  true),
    off: () => setEnabled(false, true),
    dump: (name?: string) => logger.dump(name || 'case-diagnostics.json'),
    reset: () => logger.reset(),
    status: () => ({ enabled: !!(window as any).__CASE_DEBUG__, events: logger.snapshot().length }),
  };

  return () => { /* nothing to remove */ };
}
