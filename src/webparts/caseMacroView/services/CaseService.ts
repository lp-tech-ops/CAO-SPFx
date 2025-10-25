import { getSP } from "../utils/spfx";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { COLUMN_MAP } from "../config/columns.map";

export class CaseService {
  static async setCaseNumber(docSet: { listId:string; itemId:number; }, value: string): Promise<void> {
    const sp = getSP();
    const list = sp.web.lists.getById(docSet.listId);
    const field = COLUMN_MAP.caseNumber || 'CaseNumber';
    await list.items.getById(docSet.itemId).update({ [field]: value });
  }
}
