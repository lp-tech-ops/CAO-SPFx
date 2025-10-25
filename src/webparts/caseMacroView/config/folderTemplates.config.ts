export type AssignmentType = "Litigation" | "Non-Litigation" | "Board Report";

export type FolderTemplate = {
  type: AssignmentType;
  folders: string[];
};

export const FOLDER_TEMPLATES: FolderTemplate[] = [
  { type: "Litigation", folders: ["Case Notes","Correspondence","Drafts","Pleadings","Discovery","Transcripts","Research"] },
  { type: "Non-Litigation", folders: ["Case Notes","Correspondence","Drafts","Research"] },
  { type: "Board Report", folders: ["Drafts","Final Report"] }
];
