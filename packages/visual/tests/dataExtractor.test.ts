import { describe, it, expect } from "vitest";
import { extractVisualBindings } from "../src/dataExtractor";

describe("extractVisualBindings", () => {
  it("extracts RLS-filtered listUrl, recordKey, currentUser, and contextFields from table DataView", () => {
    const dataView = {
      table: {
        columns: [
          { displayName: "ListURL", roles: { listUrl: true } },
          { displayName: "RecordID", roles: { recordKey: true } },
          { displayName: "User", roles: { currentUser: true } },
          { displayName: "Department", roles: { contextFields: true } },
        ],
        rows: [
          [
            "https://sp.corp.local/sites/fin/Lists/BudgetFeedback",
            "FIN-2026-Q1",
            "alice@corp.local",
            "Finance",
          ],
        ],
      },
    };

    const bindings = extractVisualBindings(dataView as never, {
      apiBaseUrl: "https://easyform.corp.local:8443/",
      fallbackListUrl: "https://sp.corp.local/sites/fallback/Lists/Default",
      recordKeyField: "RecordKey",
      formMode: "auto",
    });

    expect(bindings).toEqual({
      apiBaseUrl: "https://easyform.corp.local:8443",
      listUrl: "https://sp.corp.local/sites/fin/Lists/BudgetFeedback",
      recordKeyField: "RecordKey",
      recordKeyValue: "FIN-2026-Q1",
      currentUser: "alice@corp.local",
      formMode: "auto",
      contextValues: { Department: "Finance" },
      rowCount: 1,
    });
  });

  it("falls back to formatting pane listUrl when no listUrl data role is bound", () => {
    const bindings = extractVisualBindings(undefined, {
      apiBaseUrl: "https://easyform.corp.local:8443",
      fallbackListUrl: "https://sp.corp.local/sites/fallback/Lists/Default",
      recordKeyField: "RecordKey",
      formMode: "create",
    });

    expect(bindings.listUrl).toBe("https://sp.corp.local/sites/fallback/Lists/Default");
    expect(bindings.rowCount).toBe(0);
  });

  it("ignores bound RLS data rows when ignoreRls is true", () => {
    const dataView = {
      table: {
        columns: [
          { displayName: "ListURL", roles: { listUrl: true } },
          { displayName: "RecordID", roles: { recordKey: true } },
        ],
        rows: [
          ["https://sp.corp.local/sites/rls/Lists/RLSTable", "RLS-001"],
          ["https://sp.corp.local/sites/rls/Lists/RLSTable", "RLS-002"],
        ],
      },
    };

    const bindings = extractVisualBindings(dataView as never, {
      ignoreRls: true,
      apiBaseUrl: "https://localhost:8443",
      fallbackListUrl: "https://contoso.sharepoint.com/sites/fin/Lists/BudgetFeedback",
      recordKeyField: "RecordKey",
      formMode: "auto",
    });

    expect(bindings).toEqual({
      apiBaseUrl: "https://localhost:8443",
      listUrl: "https://contoso.sharepoint.com/sites/fin/Lists/BudgetFeedback",
      recordKeyField: "RecordKey",
      recordKeyValue: "",
      currentUser: "",
      formMode: "auto",
      contextValues: {},
      rowCount: 0,
    });
  });
});
