import { describe, it, expect, vi } from "vitest";
import {
  SharePointOnlineGraphAdapter,
  mapGraphColumnsToSchema,
  serializeValuesForGraph,
  type GraphColumnDefinition,
} from "../src/adapters/SharePointOnlineGraphAdapter";

describe("mapGraphColumnsToSchema & serializeValuesForGraph", () => {
  it("maps Graph columns to FormSchema, hides system/managed fields, and respects columnLinks order", () => {
    const columns: GraphColumnDefinition[] = [
      { name: "ID", displayName: "ID", readOnly: true, hidden: false },
      { name: "Comments", displayName: "Comments", text: { allowMultipleLines: true }, description: "Extra notes" },
      { name: "Title", displayName: "Summary", required: true, text: { allowMultipleLines: false, maxLength: 100 } },
      { name: "Status", displayName: "Status", required: true, choice: { choices: ["Approved", "Rejected"], displayAs: "dropDownMenu" }, defaultValue: { value: "Approved" } },
      { name: "Tags", displayName: "Tags", choice: { choices: ["Risk", "Urgent"], displayAs: "checkBoxes" } },
      { name: "Budget", displayName: "Budget", currency: {} },
      { name: "TargetDate", displayName: "Target Date", dateTime: { format: "dateOnly" } },
      { name: "Approved", displayName: "Approved", boolean: {} },
      { name: "RecordKey", displayName: "RecordKey", text: { allowMultipleLines: false } },
      { name: "SubmittedBy", displayName: "SubmittedBy", text: { allowMultipleLines: false } },
    ];

    const schema = mapGraphColumnsToSchema({
      listUrl: "https://contoso.sharepoint.com/sites/fin/Lists/BudgetFeedback",
      listTitle: "Budget Feedback",
      recordKeyField: "RecordKey",
      systemManagedFields: ["RecordKey", "SubmittedBy"],
      columns,
      orderedNames: ["Title", "Status", "Budget", "TargetDate", "Approved", "Tags", "Comments"],
    });

    expect(schema.fields.map((f) => f.internalName)).toEqual([
      "Title",
      "Status",
      "Budget",
      "TargetDate",
      "Approved",
      "Tags",
      "Comments",
    ]);
    expect(schema.fields[0]).toMatchObject({ kind: "text", required: true, maxLength: 100 });
    expect(schema.fields[1]).toMatchObject({ kind: "choice", choices: ["Approved", "Rejected"], defaultValue: "Approved" });
    expect(schema.fields[2]).toMatchObject({ kind: "currency" });
    expect(schema.fields[3]).toMatchObject({ kind: "date" });
    expect(schema.fields[4]).toMatchObject({ kind: "boolean" });
    expect(schema.fields[5]).toMatchObject({ kind: "multichoice", choices: ["Risk", "Urgent"] });
    expect(schema.fields[6]).toMatchObject({ kind: "multiline", description: "Extra notes" });
  });

  it("serializes multichoice with @odata.type Collection(Edm.String) for Graph API", () => {
    const schema = mapGraphColumnsToSchema({
      listUrl: "https://contoso.sharepoint.com/sites/fin/Lists/BudgetFeedback",
      listTitle: "Budget Feedback",
      recordKeyField: "RecordKey",
      systemManagedFields: ["RecordKey"],
      columns: [
        { name: "Title", displayName: "Title", required: true, text: { allowMultipleLines: false } },
        { name: "Tags", displayName: "Tags", choice: { choices: ["A", "B"], displayAs: "checkBoxes" } },
      ],
    });

    const fields = serializeValuesForGraph(
      schema,
      { Title: "Q1", Tags: ["A", "B"] },
      { RecordKey: "FIN-01", SubmittedBy: "alice@contoso.com" }
    );

    expect(fields).toEqual({
      Title: "Q1",
      "Tags@odata.type": "Collection(Edm.String)",
      Tags: ["A", "B"],
      RecordKey: "FIN-01",
      SubmittedBy: "alice@contoso.com",
    });
  });
});

describe("SharePointOnlineGraphAdapter", () => {
  it("acquires an Entra ID token, resolves site/list, fetches schema, creates and updates items", async () => {
    const calls: Array<{ url: string; method: string; headers?: Record<string, string>; body?: string }> = [];

    const mockFetch = vi.fn(async (input: string | URL, init?: RequestInit) => {
      const url = String(input);
      const method = init?.method ?? "GET";
      calls.push({
        url,
        method,
        headers: init?.headers as Record<string, string> | undefined,
        body: typeof init?.body === "string" ? init.body : undefined,
      });

      if (url.includes("login.microsoftonline.com")) {
        return new Response(JSON.stringify({ access_token: "GRAPH_TOKEN_123", expires_in: 3600 }), { status: 200 });
      }
      if (url.includes("/v1.0/sites/contoso.sharepoint.com:/sites/fin:")) {
        return new Response(JSON.stringify({ id: "site-id-1" }), { status: 200 });
      }
      if (url.endsWith("/sites/site-id-1/lists?$select=id,name,displayName")) {
        return new Response(
          JSON.stringify({ value: [{ id: "list-id-9", name: "BudgetFeedback", displayName: "Budget Feedback" }] }),
          { status: 200 }
        );
      }
      if (url.endsWith("/lists/list-id-9/columns")) {
        return new Response(
          JSON.stringify({
            value: [
              { name: "Title", displayName: "Summary", required: true, text: { allowMultipleLines: false } },
              { name: "RecordKey", displayName: "RecordKey", text: { allowMultipleLines: false } },
            ],
          }),
          { status: 200 }
        );
      }
      if (url.includes("/contentTypes")) {
        return new Response(JSON.stringify({ value: [{ columnLinks: [{ name: "Title" }] }] }), { status: 200 });
      }
      if (method === "POST" && url.endsWith("/lists/list-id-9/items")) {
        return new Response(JSON.stringify({ id: "101" }), { status: 201 });
      }
      if (method === "PATCH" && url.endsWith("/lists/list-id-9/items/101/fields")) {
        return new Response(JSON.stringify({ Title: "Updated" }), { status: 200 });
      }
      if (url.includes("/items?$expand=fields")) {
        return new Response(
          JSON.stringify({
            value: [{ id: "101", lastModifiedDateTime: "2026-12-10T00:00:00Z", fields: { Title: "Created" } }],
          }),
          { status: 200 }
        );
      }
      return new Response("Not found", { status: 404 });
    });

    const adapter = new SharePointOnlineGraphAdapter({
      tenantId: "tenant-1",
      clientId: "client-1",
      clientSecret: "secret-1",
      submittedByField: "SubmittedBy",
      fetchImpl: mockFetch as never,
    });

    const listUrl = "https://contoso.sharepoint.com/sites/fin/Lists/BudgetFeedback/AllItems.aspx";
    const schema = await adapter.getSchema(listUrl, "RecordKey");
    expect(schema.listTitle).toBe("Budget Feedback");
    expect(schema.fields.map((f) => f.internalName)).toEqual(["Title"]);

    const created = await adapter.createItem(listUrl, schema, { Title: "Created" }, { RecordKey: "R1" });
    expect(created.itemId).toBe(101);

    const found = await adapter.getItemByKey(listUrl, schema, "RecordKey", "R1");
    expect(found).toMatchObject({ found: true, itemId: 101, values: { Title: "Created" } });

    const updated = await adapter.updateItem(listUrl, schema, 101, { Title: "Updated" }, { RecordKey: "R1" });
    expect(updated.itemId).toBe(101);

    // Token should only have been requested once (cached across calls)
    expect(calls.filter((c) => c.url.includes("login.microsoftonline.com"))).toHaveLength(1);
  });
});
