/* eslint-disable @typescript-eslint/no-explicit-any */
import { getSP } from "../utils/spfx";
import { logger } from "../utils/logger";

import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/views";
import "@pnp/sp/fields";
import "@pnp/sp/folders";

export type ListView = { id: string; title: string; personal: boolean; defaultView: boolean; };
export type RenderRow = { [k: string]: any };

/* ---------- Config ---------- */
/** If true, only items directly inside the selected folder/doc set. If false, include nested contents. */
const FIRST_LEVEL_ONLY = true;

/* ---------- helpers ---------- */
function isGuid(id: string) { return /^[0-9a-fA-F-]{36}$/.test(id); }
function getList(listIdOrTitle: string) {
  const sp = getSP();
  return isGuid(listIdOrTitle)
    ? sp.web.lists.getById(listIdOrTitle)
    : sp.web.lists.getByTitle(listIdOrTitle);
}
function findAll(re: RegExp, s: string): RegExpExecArray[] {
  const out: RegExpExecArray[] = [];
  const flags = re.flags.includes("g") ? re.flags : re.flags + "g";
  const rx = new RegExp(re.source, flags);
  let m: RegExpExecArray | null;
  while ((m = rx.exec(s)) !== null) out.push(m);
  return out;
}
function extractViewFieldNames(viewXml?: string): string[] {
  if (!viewXml) return [];
  const vf = viewXml.match(/<ViewFields>[\s\S]*?<\/ViewFields>/i);
  if (!vf) return [];
  return findAll(/<FieldRef[^>]*Name="([^"]+)"[^>]*\/>/gi, vf[0]).map(m => m[1]);
}
function extractOrderBy(viewXml?: string): string | null {
  if (!viewXml) return null;
  const q = viewXml.match(/<Query>[\s\S]*?<\/Query>/i)?.[0] || "";
  const ob = q.match(/<OrderBy>[\s\S]*?<\/OrderBy>/i)?.[0] || null;
  return ob;
}
function extractWhere(viewXml?: string): string | null {
  if (!viewXml) return null;
  const q = viewXml.match(/<Query>[\s\S]*?<\/Query>/i)?.[0] || "";
  const w = q.match(/<Where>[\s\S]*?<\/Where>/i)?.[0] || null;
  return w;
}
function hash32(s: string) { let h = 0; for (let i = 0; i < s.length; i++) h = (h << 5) - h + s.charCodeAt(i) | 0; return (h >>> 0).toString(16); }

/* ---------- public API ---------- */
export class ViewService {
  /** Views for dropdown (exclude hidden, system, personal) */
  static async getViews(listIdOrTitle: string): Promise<ListView[]> {
    const SYSTEM_TITLES = new Set(["Merge Documents", "Relink Documents", "assetLibTemp"]);
    const raw: any[] = await getList(listIdOrTitle).views
      .select("Id,Title,PersonalView,DefaultView,Hidden")();

    const views = (raw || [])
      .filter(v => !v.Hidden && !v.PersonalView && !SYSTEM_TITLES.has(v.Title))
      .map(v => ({ id: v.Id, title: v.Title, personal: !!v.PersonalView, defaultView: !!v.DefaultView })) as ListView[];

    logger.add("ViewService.getViews", { listIdOrTitle, count: views.length });
    return views;
  }

  /** Ordered internal names from <ViewFields> (for column headers) */
  static async getViewFieldInternalNames(listIdOrTitle: string, viewId: string): Promise<string[]> {
    try {
      const meta: any = await getList(listIdOrTitle).views.getById(viewId).select("ListViewXml")();
      const names = extractViewFieldNames(String(meta?.ListViewXml || ""));
      logger.add("ViewService.getViewFieldInternalNames", { listIdOrTitle, viewId, names });
      return names;
    } catch (e: any) {
      logger.add("ViewService.getViewFieldInternalNames.error", { viewId, error: String(e?.message || e) });
      return [];
    }
  }

  /** Internal → display title map for column headers */
  static async getListFieldTitles(listIdOrTitle: string): Promise<Record<string, string>> {
    const fields: any[] = await getList(listIdOrTitle).fields.select("InternalName,Title")();
    const map: Record<string, string> = {};
    for (const f of fields || []) map[f.InternalName] = f.Title || f.InternalName;

    // sensible fallbacks
    map["FileLeafRef"] = map["FileLeafRef"] || "Name";
    map["Modified"] = map["Modified"] || "Modified";
    map["Editor"] = map["Editor"] || "Modified By";
    map["FileRef"] = map["FileRef"] || "Path";

    logger.add("ViewService.getListFieldTitles", { listIdOrTitle, count: Object.keys(map).length });
    return map;
  }

  /**
   * Render rows with RenderListDataAsStream:
   *  - SharePoint applies view columns & sorting via ViewId
   *  - We forcibly scope to the selected folder/doc set by injecting FileDirRef in an override Query
   */
  static async renderAtFolder(
    listIdOrTitle: string,
    viewId: string,
    folderServerRelativeUrl: string
  ): Promise<RenderRow[]> {
    const list = getList(listIdOrTitle);
    const folderUrl = (folderServerRelativeUrl || "").replace(/\/{2,}/g, "/").replace(/\/$/, "");

    logger.add("ViewService.RLDAS.start", { listIdOrTitle, viewId, folderServerRelativeUrl, folderUrl });

    // Read the original view XML (to pick up its OrderBy and existing Where)
    let viewXml = "";
    try {
      const v: any = await list.views.getById(viewId).select("Title,ListViewXml")();
      viewXml = String(v?.ListViewXml || "");
      logger.add("ViewService.RLDAS.viewXml", { viewId, hasXml: !!viewXml, head: viewXml.slice(0, 240) });
    } catch (e: any) {
      logger.add("ViewService.RLDAS.viewXml.error", { error: String(e?.message || e) });
    }

    const originalWhere = extractWhere(viewXml);  // e.g. <Where>...</Where>
    const orderBy = extractOrderBy(viewXml) || "<OrderBy><FieldRef Name=\"FileLeafRef\" Ascending=\"TRUE\"/></OrderBy>";

    // Force folder scope; FIRST_LEVEL_ONLY => Eq; else => BeginsWith (recursive)
    const folderClause = FIRST_LEVEL_ONLY
      ? `<Eq><FieldRef Name="FileDirRef" /><Value Type="Text">${folderUrl}</Value></Eq>`
      : `<BeginsWith><FieldRef Name="FileDirRef" /><Value Type="Text">${folderUrl}</Value></BeginsWith>`;

    // Compose Where: (folderScope) AND (originalWhereInner?)
    const originalInner = originalWhere ? originalWhere.replace(/^<Where>|<\/Where>$/g, "") : "";
    const where =
      originalInner
        ? `<Where><And>${folderClause}${originalInner}</And></Where>`
        : `<Where>${folderClause}</Where>`;

    // Build a very small override ViewXml:
    //  - NO <ViewFields> here → columns come from ViewId
    //  - We set Scope to Recursive or HTML default; sorting kept from the view.
    const overrideViewXml =
      FIRST_LEVEL_ONLY
        ? `<View><Query>${where}${orderBy}</Query></View>`
        : `<View Scope="Recursive"><Query>${where}${orderBy}</Query></View>`;

    const rldasParams: any = {
      ViewId: viewId,                       // use this view’s columns
      ViewXml: overrideViewXml,             // but force folder scoping in the query
      FolderServerRelativeUrl: folderUrl,   // some tenants honor this, keep it anyway
      AddRequiredFields: true,
      DatesInUtc: false
    };

    try {
      const res: any = await (list as any).renderListDataAsStream(rldasParams);
      const listData = res?.ListData || res?.listData || {};
      const rows: any[] = listData?.Row || listData?.row || [];

      logger.add("ViewService.RLDAS.ok", {
        count: rows.length,
        sampleKeys: rows[0] ? Object.keys(rows[0]).slice(0, 20) : [],
        paramsHash: hash32(JSON.stringify({ viewId, FIRST_LEVEL_ONLY }))
      });

      // Normalize essentials
      const normalized: RenderRow[] = rows.map((r: any) => {
        const out: any = { ...r };
        const name =
          r.LinkFilename || r.FileLeafRef || r.LinkTitle || r.Title || r.mvOriginal_x0020_FileName || "";
        out.LinkFilename = name;
        out.FileLeafRef = r.FileLeafRef || name;
        out.LinkTitle = r.LinkTitle || name;

        out.FileRef =
          r.FileRef || r["FileRef.url"] || r["FileRef.displayValue"] ||
          r.ServerRedirectedEmbedUrl || r.ServerRedirectedEmbedUri || "";

        out.FSObjType = Number(r.FSObjType ?? r.FileSystemObjectType ?? 0);

        if (typeof r.File_x0020_Size === "number") {
          const b = r.File_x0020_Size;
          const u = ["B", "KB", "MB", "GB", "TB"]; let n = b, i = 0;
          while (n >= 1024 && i < u.length - 1) { n /= 1024; i++; }
          out.FileSizeDisplay = `${n.toFixed(n < 10 && i > 0 ? 1 : 0)} ${u[i]}`;
        }

        return out;
      });

      return normalized;
    } catch (e: any) {
      logger.add("ViewService.RLDAS.error", {
        error: String(e?.message || e),
        paramsHash: hash32(JSON.stringify(rldasParams || {}))
      });
      return [];
    }
  }
}