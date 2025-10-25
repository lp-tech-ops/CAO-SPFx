/* eslint-disable @typescript-eslint/no-explicit-any */
import * as React from "react";
import {
  DetailsList,
  DetailsListLayoutMode,
  SelectionMode,
  IColumn,
  Dropdown,
  IDropdownOption,
  Stack,
  Text
} from "@fluentui/react";
import { ViewService, ListView, RenderRow } from "../../services/ViewService";
import { useLoading } from "../Loading/LoadingContext";
import { logger } from "../../utils/logger";

type SelectedContainer = { listId: string; name: string; serverRelativeUrl: string; };
type Props = { container: SelectedContainer | null; managedByUserId?: number; context?: any; onClear?: () => void; };

function formatSpDate(val: any, ctx?: any): string {
  if (!val) return "";
  let d: Date | null = null;
  if (val instanceof Date) d = val;
  else if (typeof val === "string") {
    const m = val.match(/\/Date\((\d+)\)\//);
    if (m) d = new Date(Number(m[1]));
    else { const t = Date.parse(val); if (!isNaN(t)) d = new Date(t); }
  }
  if (!d) return String(val);
  const locale = ctx?.pageContext?.cultureInfo?.currentUICultureName || navigator.language || "en-US";
  return d.toLocaleString(locale, { year: "numeric", month: "short", day: "2-digit", hour: "2-digit", minute: "2-digit" });
}

function coerceCellValue(val: any, ctx?: any, internalName?: string, wholeRow?: any): React.ReactNode {
  if (val == null) {
    if (internalName === "FileSizeDisplay" && wholeRow) {
      const rawBytes = wholeRow["File_x0020_Size"] ?? wholeRow["SMTotalFileStreamSize"] ?? wholeRow["SMTotalFileStreamSize.displayValue"];
      const bytes = typeof rawBytes === "number" ? rawBytes : Number(rawBytes || 0);
      if (bytes > 0) {
        return bytes < 1024 ? `${bytes} B`
          : bytes < 1024 * 1024 ? `${(bytes / 1024).toFixed(1)} KB`
          : bytes < 1024 * 1024 * 1024 ? `${(bytes / (1024 * 1024)).toFixed(1)} MB`
          : `${(bytes / (1024 * 1024 * 1024)).toFixed(1)} GB`;
      }
    }
    return "";
  }
  if (internalName && /^(Modified|Created|Last_x0020_Modified|EditTimeStamp)$/i.test(internalName)) {
    return formatSpDate(val, ctx);
  }
  if (typeof val === "string" || typeof val === "number" || typeof val === "boolean") return String(val);
  if (Array.isArray(val)) {
    const parts = val.map(v => {
      if (v == null) return "";
      if (typeof v === "string" || typeof v === "number" || typeof v === "boolean") return String(v);
      if (typeof v === "object") {
        if ("Label" in v) return (v as any).Label ?? "";
        if ("Title" in v) return (v as any).Title ?? "";
        if ("DisplayText" in v) return (v as any).DisplayText ?? "";
        if ("lookupValue" in v) return (v as any).lookupValue ?? "";
      }
      return "";
    }).filter(Boolean);
    return parts.join(", ");
  }
  if (typeof val === "object") {
    if ("Label" in (val as any)) return (val as any).Label ?? "";
    if ("Title" in (val as any)) return (val as any).Title ?? "";
    if ("DisplayText" in (val as any)) return (val as any).DisplayText ?? "";
    if ("lookupValue" in (val as any)) return (val as any).lookupValue ?? "";
    if ("url" in (val as any) && typeof (val as any).url === "string") {
      const u = (val as any).url as string;
      return <a href={u} target="_blank" rel="noreferrer">{u}</a>;
    }
    try { return JSON.stringify(val); } catch { return String(val); }
  }
  return String(val);
}

function extractName(item: any): string {
  const cands = [
    item["LinkFilename"],
    item["FileLeafRef"],
    item["LinkTitle"],
    item["FileLeafRef.displayValue"],
    item["LinkFilename.displayValue"],
    item["LinkTitle.displayValue"],
    item["File"]?.Name,
    item["Name"],
    item["Title"] // sometimes Title stores filename
  ];
  const first = cands.find(Boolean);
  return typeof first === "string" ? first : String(first ?? "");
}
function extractHref(item: any): string {
  const cands = [
    item["FileRef"],
    item["FileRef.url"],
    item["FileRef.displayValue"],
    item["ServerRedirectedEmbedUrl"],
    item["ServerRedirectedEmbedUri"]
  ];
  const first = cands.find(Boolean);
  return typeof first === "string" ? first : "";
}

/** Hide DocIcon (“Type”) and a few noisy computed fields */
const COLUMN_DENY = new Set(["DocIcon", "_dlc_DocIdUrl", "FileSizeDisplay", "_UIVersionString", "CheckoutUser"]);

export const CenterGrid: React.FC<Props> = ({ container, managedByUserId, context }) => {
  const { start: showBusy, stop: hideBusy } = useLoading?.() ?? { start: () => {}, stop: () => {} };

  const [views, setViews] = React.useState<ListView[]>([]);
  const [selectedViewId, setSelectedViewId] = React.useState<string | null>(null);
  const [rows, setRows] = React.useState<RenderRow[]>([]);
  const [columns, setColumns] = React.useState<IColumn[]>([]);
  const [fieldTitleMap, setFieldTitleMap] = React.useState<Record<string, string>>({});
  const [error, setError] = React.useState<string | null>(null);

  React.useEffect(() => {
    let alive = true;
    (async () => {
      try {
        if (!container) { setViews([]); setSelectedViewId(null); setRows([]); setColumns([]); setError(null); return; }
        setError(null); showBusy("Loading views…");

        const vs = await ViewService.getViews(container.listId);
        const def = vs.find(v => v.defaultView) || vs[0] || null;
        setViews(vs); setSelectedViewId(def ? def.id : null);

        const titles = await ViewService.getListFieldTitles(container.listId);
        if (!alive) return;
        setFieldTitleMap(titles);
        logger.add("CenterGrid.viewsLoaded", { container, count: vs.length, defaultViewId: def?.id || null });
      } catch (e: any) {
        const msg = e?.message || String(e);
        setError(msg);
        logger.add("CenterGrid.viewsLoad.error", { error: msg, container });
      } finally { hideBusy(); }
    })();
    return () => { alive = false; };
  }, [container]); // eslint-disable-line react-hooks/exhaustive-deps

  React.useEffect(() => {
    let alive = true;
    (async () => {
      try {
        if (!container || !selectedViewId) { setRows([]); setColumns([]); return; }
        setError(null); showBusy("Loading view data…");

        // 1) order from <ViewFields> (from the view)
        let order: string[] = [];
        try { order = await ViewService.getViewFieldInternalNames(container.listId, selectedViewId); }
        catch (e: any) { logger.add("CenterGrid.getViewFieldInternalNames.error", { selectedViewId, error: String(e) }); order = []; }

        // remove noisy/computed
        order = order.filter(n => !COLUMN_DENY.has(n));

        // ensure a Name column first
        const hasName = order.includes("FileLeafRef") || order.includes("LinkTitle") || order.includes("LinkFilename");
        if (!hasName) order = ["FileLeafRef", ...order];

        // 2) build columns
        const cols: IColumn[] = order.map((internal) => ({
          key: internal,
          name: fieldTitleMap[internal] || internal,
          fieldName: internal,
          minWidth: (internal === "FileLeafRef" || internal === "LinkTitle" || internal === "LinkFilename") ? 260 : 120,
          isResizable: true,
          isMultiline: true,
          onRender: (item?: any) => {
            if (!item) return null;

            if (internal === "FileLeafRef" || internal === "LinkTitle" || internal === "LinkFilename") {
              const isFolder = String(item["FSObjType"]) === "1";
              const name = extractName(item);
              const href = extractHref(item);
              return (
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <span aria-hidden style={{ opacity: 0.85 }}>{isFolder ? "📁" : "📄"}</span>
                  {href ? <a href={href} target="_blank" rel="noreferrer">{name}</a> : <span>{name}</span>}
                </div>
              );
            }

            if (internal === "FileSizeDisplay") {
              const rawBytes = item["File_x0020_Size"] ?? item["SMTotalFileStreamSize"] ?? item["SMTotalFileStreamSize.displayValue"];
              const bytes = typeof rawBytes === "number" ? rawBytes : Number(rawBytes || 0);
              const human = !bytes ? "" :
                bytes < 1024 ? `${bytes} B` :
                bytes < 1024 * 1024 ? `${(bytes / 1024).toFixed(1)} KB` :
                bytes < 1024 * 1024 * 1024 ? `${(bytes / (1024 * 1024)).toFixed(1)} MB` :
                `${(bytes / (1024 * 1024 * 1024)).toFixed(1)} GB`;
              return human;
            }

            const raw =
              item[internal] ??
              item[`${internal}.displayValue`] ??
              item[`${internal}.url`] ??
              item[`${internal}.lookupValue`] ??
              item[`${internal}.Label`] ?? "";
            return coerceCellValue(raw, context, internal, item);
          },
        }));
        setColumns(cols);

        // 3) rows via RLDaS
        const data = await ViewService.renderAtFolder(container.listId, selectedViewId, container.serverRelativeUrl);
        if (!alive) return;

        if (data && data[0]) {
          logger.add("CenterGrid.sampleRow", { keys: Object.keys(data[0]).slice(0, 20) });
        }
        setRows(Array.isArray(data) ? data : []);
        logger.add("CenterGrid.rowsFetched", { count: data?.length ?? 0 });
      } catch (e: any) {
        const msg = e?.message || String(e);
        setError(msg);
        logger.add("CenterGrid.effect.error", { error: msg, container, selectedViewId });
      } finally { hideBusy(); }
    })();
    return () => { alive = false; };
  }, [container, selectedViewId, fieldTitleMap]); // eslint-disable-line react-hooks/exhaustive-deps

  const viewOptions: IDropdownOption[] = views.map(v => ({
    key: v.id, text: v.title + (v.personal ? " (Personal)" : "") + (v.defaultView ? " • Default" : "")
  }));

  return (
    <div style={{ display: "flex", flexDirection: "column", height: "100%", minHeight: 0 }}>
      <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 8 }} style={{ padding: "4px 0" }}>
        <Text variant="mediumPlus" styles={{ root: { fontWeight: 600 } }}>
          {container ? container.name : "Select a folder or document set"}
        </Text>
        <div style={{ flex: 1 }} />
        <Dropdown
          styles={{ dropdown: { width: 340 } }}
          placeholder="Choose a view"
          options={viewOptions}
          selectedKey={selectedViewId || undefined}
          onChange={(_, opt) => setSelectedViewId((opt?.key as string) || null)}
          disabled={!container || views.length === 0}
        />
      </Stack>

      {error && <div style={{ color: "crimson", marginBottom: 6 }}>Error: {error}</div>}

      <div style={{ flex: 1, minHeight: 0 }}>
        <DetailsList
          key={`${container?.listId || "none"}-${selectedViewId || "noview"}-${columns.length}-${rows.length}`}
          items={rows}
          columns={columns}
          compact
          selectionMode={SelectionMode.none}
          layoutMode={DetailsListLayoutMode.justified}
        />
      </div>
    </div>
  );
};