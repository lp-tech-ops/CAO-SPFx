import { getSP } from "../utils/spfx";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { LIBRARIES, USE_DYNAMIC_LIBRARIES } from "../config/libraries.config";

export type LibraryNode = {
  title: string;
  serverRelativeUrl: string;
  listId: string;
};

export type ChildNode =
  | { kind: "docset"; id: number; name: string; serverRelativeUrl: string }
  | { kind: "folder"; id: number; name: string; serverRelativeUrl: string }
  | { kind: "file";   id: number; name: string; serverRelativeUrl: string };

const DOCSET_PREFIX = "0x0120D520"; // Document Set content type prefix
const MANAGED_BY_INTERNAL = "mvManagedBy"; // people field internal name

export class TreeService {
  /** Existing: discover libraries (whitelist or dynamic) */
  static async getLibraries(): Promise<LibraryNode[]> {
    const sp = getSP();

    if (LIBRARIES && LIBRARIES.length > 0) {
      const nodes: LibraryNode[] = [];
      for (const l of LIBRARIES) {
        if (l.enabled === false) continue;
        const list = await sp.web
          .getList(l.serverRelativeUrl)
          .select("Id","Title","RootFolder/ServerRelativeUrl")
          .expand("RootFolder")();
        nodes.push({
          title: list.Title,
          serverRelativeUrl: list.RootFolder?.ServerRelativeUrl ?? l.serverRelativeUrl,
          listId: list.Id
        });
      }
      return nodes;
    }

    if (USE_DYNAMIC_LIBRARIES) {
      const lists = await sp.web.lists
        .select("Id","Title","BaseTemplate","Hidden","RootFolder/ServerRelativeUrl")
        .expand("RootFolder")();

      return lists
        .filter((l: any) => l.BaseTemplate === 101 && !l.Hidden)
        .map((l: any) => ({
          title: l.Title,
          serverRelativeUrl: l.RootFolder?.ServerRelativeUrl,
          listId: l.Id
        }));
    }

    return [];
  }

  /** Existing: unfiltered children at library root */
  static async getChildren(lib: LibraryNode): Promise<ChildNode[]> {
    const sp = getSP();
    const esc = lib.serverRelativeUrl.replace(/'/g, "''");
    const rows = await sp.web.lists
      .getById(lib.listId)
      .items
      .select("Id","FileLeafRef","FileRef","FSObjType","ContentTypeId","FileDirRef")
      .filter(`FileDirRef eq '${esc}'`)
      .top(5000)();

    return rows.map((r: any) => {
      const isFolder = r.FSObjType === 1;
      const isDocSet = isFolder && String(r.ContentTypeId || "").startsWith(DOCSET_PREFIX);
      const kind: ChildNode["kind"] = isDocSet ? "docset" : (isFolder ? "folder" : "file");
      return { kind, id: r.Id, name: r.FileLeafRef, serverRelativeUrl: r.FileRef };
    });
  }

  /** NEW: filtered children at library root by mvManagedById */
  static async getChildrenFiltered(lib: LibraryNode, userId: number): Promise<ChildNode[]> {
    const sp = getSP();
    const esc = lib.serverRelativeUrl.replace(/'/g, "''");
    const rows = await sp.web.lists
      .getById(lib.listId)
      .items
      .select("Id","FileLeafRef","FileRef","FSObjType","ContentTypeId","FileDirRef", `${MANAGED_BY_INTERNAL}Id`)
      .filter(`FileDirRef eq '${esc}' and ${MANAGED_BY_INTERNAL}Id eq ${userId}`)
      .top(5000)();

    return rows.map((r: any) => {
      const isFolder = r.FSObjType === 1;
      const isDocSet = isFolder && String(r.ContentTypeId || "").startsWith(DOCSET_PREFIX);
      const kind: ChildNode["kind"] = isDocSet ? "docset" : (isFolder ? "folder" : "file");
      return { kind, id: r.Id, name: r.FileLeafRef, serverRelativeUrl: r.FileRef };
    });
  }

  /** NEW: quick existence check to hide libraries with no matches */
  static async hasAnyMatchAtRoot(lib: LibraryNode, userId: number): Promise<boolean> {
    const sp = getSP();
    const esc = lib.serverRelativeUrl.replace(/'/g, "''");
    const rows = await sp.web.lists
      .getById(lib.listId)
      .items
      .select("Id")
      .filter(`FileDirRef eq '${esc}' and ${MANAGED_BY_INTERNAL}Id eq ${userId}`)
      .top(1)();
    return (rows?.length ?? 0) > 0;
  }
}
