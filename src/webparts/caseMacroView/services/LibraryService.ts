import { LibraryConfig } from "../config/libraries.config";
import { getSP } from "../utils/spfx";

import "@pnp/sp/webs";
import "@pnp/sp/folders";
import "@pnp/sp/files";
import "@pnp/sp/lists";
import "@pnp/sp/items";

export type DocSetRef = { webUrl: string; listId: string; itemId: number; serverRelativeUrl: string };

export class LibraryService {
  static async getLibraries(): Promise<LibraryConfig[]> {
    const { LIBRARIES } = await import('../config/libraries.config');
    return LIBRARIES;
  }

  static async createDocumentSet(lib: LibraryConfig, name: string): Promise<DocSetRef> {
    const sp = getSP();

    await sp.web.getFolderByServerRelativePath(lib.serverRelativeUrl).folders.addUsingPath(name);

    const list = await sp.web.getList(lib.serverRelativeUrl).select("Id")();

    const item = await sp.web.getFileByServerRelativePath(`${lib.serverRelativeUrl}/${name}`).getItem();
    const itemData = await item.select("Id")();

    const web = await sp.web.select("Url")();

    return { webUrl: web.Url, listId: list.Id, itemId: itemData.Id, serverRelativeUrl: `${lib.serverRelativeUrl}/${name}` };
  }
}
