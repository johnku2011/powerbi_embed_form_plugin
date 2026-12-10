import { describe, it, expect, vi } from "vitest";
import { SharePointOnPremAdapter, type HttpTransport } from "../src/adapters/SharePointOnPremAdapter";

describe("SharePointOnPremAdapter", () => {
  it("fetches list metadata, ContentType FieldLinks order, and fields via SharePoint REST API", async () => {
    const transport: HttpTransport = {
      request: vi.fn(async ({ url }) => {
        if (url.includes("/fields")) {
          return {
            statusCode: 200,
            body: JSON.stringify({
              d: {
                results: [
                  { InternalName: "Notes", Title: "Notes", FieldTypeKind: 3, Hidden: false, ReadOnlyField: false, Required: false },
                  { InternalName: "Title", Title: "Title", FieldTypeKind: 2, Hidden: false, ReadOnlyField: false, Required: true },
                ],
              },
            }),
          };
        }
        if (url.includes("/contenttypes")) {
          return {
            statusCode: 200,
            body: JSON.stringify({
              d: {
                results: [
                  {
                    FieldLinks: {
                      results: [{ Name: "Title" }, { Name: "Notes" }],
                    },
                  },
                ],
              },
            }),
          };
        }
        return {
          statusCode: 200,
          body: JSON.stringify({
            d: {
              Title: "Budget Feedback",
              ListItemEntityTypeFullName: "SP.Data.BudgetFeedbackListItem",
            },
          }),
        };
      }),
    };

    const adapter = new SharePointOnPremAdapter({
      transport,
      submittedByField: "SubmittedBy",
    });

    const schema = await adapter.getSchema(
      "https://sp.corp.local/sites/fin/Lists/BudgetFeedback/AllItems.aspx",
      "RecordKey"
    );

    expect(schema.listTitle).toBe("Budget Feedback");
    expect(schema.fields.map((f) => f.internalName)).toEqual(["Title", "Notes"]);
  });

  it("fetches X-RequestDigest and updates an item with X-HTTP-Method: MERGE", async () => {
    const calls: Array<{ method: string; url: string; headers: Record<string, string> }> = [];
    const transport: HttpTransport = {
      request: vi.fn(async ({ method, url, headers }) => {
        calls.push({ method, url, headers });
        if (url.endsWith("/_api/contextinfo")) {
          return {
            statusCode: 200,
            body: JSON.stringify({ d: { GetContextWebInformation: { FormDigestValue: "DIGEST_123" } } }),
          };
        }
        return { statusCode: 204, body: "" };
      }),
    };

    const adapter = new SharePointOnPremAdapter({ transport, submittedByField: "SubmittedBy" });
    const res = await adapter.updateItem(
      "https://sp.corp.local/sites/fin/Lists/BudgetFeedback",
      {
        listUrl: "https://sp.corp.local/sites/fin/Lists/BudgetFeedback",
        listTitle: "Budget Feedback",
        entityTypeFullName: "SP.Data.BudgetFeedbackListItem",
        recordKeyField: "RecordKey",
        fields: [{ internalName: "Title", title: "Title", kind: "text", required: true }],
      },
      42,
      { Title: "Updated" },
      { RecordKey: "REC-42" }
    );

    expect(res.itemId).toBe(42);
    expect(calls[0].url).toBe("https://sp.corp.local/sites/fin/_api/contextinfo");
    expect(calls[1].headers["X-RequestDigest"]).toBe("DIGEST_123");
    expect(calls[1].headers["X-HTTP-Method"]).toBe("MERGE");
    expect(calls[1].headers["IF-MATCH"]).toBe("*");
  });
});
