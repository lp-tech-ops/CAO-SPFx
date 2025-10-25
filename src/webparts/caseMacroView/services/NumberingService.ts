import { SearchService } from './SearchService';
import { NUMBERING } from '../config/numbering.config';
import { COLUMN_MAP } from '../config/columns.map';
import { LIBRARIES } from '../config/libraries.config';
import { CaseService } from './CaseService';

const REGEX = /^CAODOC-(?<group>\d+)-(?<seq>\d+)$/i;

export class NumberingService {
  static async computeNext(): Promise<string> {
    const cfg: any = NUMBERING;
    const caseField = COLUMN_MAP.caseNumber || 'CaseNumber';
    const urls = LIBRARIES.filter(l => l.enabled !== false).map(l => l.serverRelativeUrl);
    const nums = await SearchService.queryMaxNumbers(urls, caseField);
    let maxSeq = 0;
    const groupCounts = new Map<string, number>();

    for (const n of nums) {
      const m = REGEX.exec(n);
      if (!m || !m.groups) continue;
      const g = m.groups.group;
      const s = parseInt(m.groups.seq, 10) || 0;
      if (s > maxSeq) maxSeq = s;
      groupCounts.set(g, (groupCounts.get(g) || 0) + 1);
    }
    let group = cfg.group;
    if (!group) {
      let best: [string, number] | null = null;
      for (const entry of groupCounts.entries()) {
        if (!best || entry[1] > best[1]) best = entry as [string, number];
      }
      group = best ? best[0] : "000000000";
    }
    return `CAODOC-${group}-${maxSeq + 1}`;
  }

  static async assign(docSet: { listId:string; itemId:number; }): Promise<string> {
    const next = await NumberingService.computeNext();
    await CaseService.setCaseNumber(docSet, next);
    return next;
  }
}
