import powerbi from "powerbi-visuals-api";
import type { FormMode } from "@easyform/shared";

export interface ConnectionSettingsInput {
  ignoreRls?: boolean;
  apiBaseUrl: string;
  fallbackListUrl: string;
  recordKeyField: string;
  formMode: FormMode;
}

export interface VisualBindings {
  apiBaseUrl: string;
  listUrl: string;
  recordKeyField: string;
  recordKeyValue: string;
  currentUser: string;
  formMode: FormMode;
  contextValues: Record<string, string | number | boolean | null>;
  rowCount: number;
}

export function extractVisualBindings(
  dataView: powerbi.DataView | undefined,
  settings: ConnectionSettingsInput
): VisualBindings {
  const apiBaseUrl = settings.apiBaseUrl.trim().replace(/\/+$/, "");
  let listUrl = settings.fallbackListUrl.trim();
  let recordKeyValue = "";
  let currentUser = "";
  const contextValues: Record<string, string | number | boolean | null> = {};

  if (settings.ignoreRls) {
    return {
      apiBaseUrl,
      listUrl,
      recordKeyField: settings.recordKeyField.trim() || "RecordKey",
      recordKeyValue: "",
      currentUser: "",
      formMode: settings.formMode,
      contextValues: {},
      rowCount: 0,
    };
  }

  const table = dataView?.table;
  const rows = table?.rows ?? [];
  const columns = table?.columns ?? [];

  if (rows.length > 0) {
    const firstRow = rows[0];
    columns.forEach((col, idx) => {
      const cell = firstRow[idx];
      const roles = col.roles ?? {};

      if (roles.listUrl && cell !== null && cell !== undefined && String(cell).trim()) {
        listUrl = String(cell).trim();
      } else if (roles.recordKey && cell !== null && cell !== undefined) {
        recordKeyValue = String(cell).trim();
      } else if (roles.currentUser && cell !== null && cell !== undefined) {
        currentUser = String(cell).trim();
      } else if (roles.contextFields) {
        contextValues[col.displayName] =
          cell === undefined ? null : (cell as string | number | boolean | null);
      }
    });
  }

  return {
    apiBaseUrl,
    listUrl,
    recordKeyField: settings.recordKeyField.trim() || "RecordKey",
    recordKeyValue,
    currentUser,
    formMode: settings.formMode,
    contextValues,
    rowCount: rows.length,
  };
}
