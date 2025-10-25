import { getSP } from "../utils/spfx";
import "@pnp/sp/search";

export class SearchService {
  static async queryMaxNumbers(scopeUrlOrUrls: string|string[], caseField: string): Promise<string[]> {
    const scopes = Array.isArray(scopeUrlOrUrls) ? scopeUrlOrUrls : [scopeUrlOrUrls];
    const sp = getSP();
    const results: string[] = [];
    for (const s of scopes) {
      const query = `(Path:"${s}") AND (${caseField}:*)`;
      const r: any = await (sp as any).search({ Querytext: query, RowLimit: 200, SelectProperties: [caseField] });
      for (const row of (r?.PrimarySearchResults ?? [])) {
        const v = row[caseField];
        if (v) results.push(String(v));
      }
    }
    return results;
  }
}
