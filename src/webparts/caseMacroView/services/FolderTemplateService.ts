import { getSP } from "../utils/spfx";
import "@pnp/sp/webs";
import "@pnp/sp/folders";
import "@pnp/sp/files";
import { FOLDER_TEMPLATES, AssignmentType } from "../config/folderTemplates.config";

export class FolderTemplateService {
  /**
   * Applies a folder template (by assignment type) inside the created Document Set folder.
   * Expects docSet.serverRelativeUrl to point to the Doc Set folder.
   */
  static async applyTemplate(docSet: { serverRelativeUrl: string }, type: AssignmentType): Promise<void> {
    const tmpl = FOLDER_TEMPLATES.find(t => t.type === type);
    if (!tmpl) return;

    const sp = getSP();
    const parent = sp.web.getFolderByServerRelativePath(docSet.serverRelativeUrl);

    for (const name of tmpl.folders) {
      try {
        await parent.folders.addUsingPath(name);
      } catch (e) {
        // Ignore if the folder already exists; makes the operation idempotent
      }
    }
  }
}
