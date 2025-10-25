export type NumberingPattern =
  | { kind: "CAODOC_GROUP_SEQ"; prefix: "CAODOC"; group?: string }
  | { kind: "YEAR_SERIES_SEQ"; series: "CAO" | "BR" };

export const NUMBERING: NumberingPattern = {
  kind: "CAODOC_GROUP_SEQ",
  prefix: "CAODOC",
  group: undefined
};
