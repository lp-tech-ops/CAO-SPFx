// In-memory event logger + JSON download.
// NO-OP unless (window as any).__CASE_DEBUG__ === true.

export type LogEvent = { t: string; type: string; data?: any };

class CaseLogger {
  private events: LogEvent[] = [];

  private enabled(): boolean {
    return !!(window as any).__CASE_DEBUG__;
  }

  reset() { this.events = []; }

  add(type: string, data?: any) {
    if (!this.enabled()) return;
    this.events.push({ t: new Date().toISOString(), type, data });
  }

  snapshot(): LogEvent[] {
    return [...this.events];
  }

  dump(filename = 'case-diagnostics.json') {
    const blob = new Blob([JSON.stringify(this.events, null, 2)], { type: 'application/json' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }
}

export const logger = new CaseLogger();
