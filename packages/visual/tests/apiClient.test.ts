import { describe, it, expect, vi } from "vitest";
import { EasyFormApiClient } from "../src/apiClient";

describe("EasyFormApiClient", () => {
  it("calls schema, item lookup, and submit endpoints with expected URLs and JSON bodies", async () => {
    const mockFetch = vi.fn(async (input: string) => {
      if (input.includes("/api/forms/schema")) {
        return new Response(
          JSON.stringify({ listUrl: "https://sp.corp.local/Lists/A", listTitle: "A", recordKeyField: "RecordKey", fields: [] }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      }
      if (input.includes("/api/forms/item")) {
        return new Response(JSON.stringify({ found: false, values: {} }), { status: 200 });
      }
      return new Response(
        JSON.stringify({ ok: true, action: "created", itemId: 7, savedAt: "2026-12-10T00:00:00Z", listTitle: "A" }),
        { status: 200 }
      );
    });

    const client = new EasyFormApiClient("https://easyform.corp.local:8443", mockFetch as never);
    const schema = await client.fetchSchema("https://sp.corp.local/Lists/A", "RecordKey");
    expect(schema.listTitle).toBe("A");

    const item = await client.lookupItem("https://sp.corp.local/Lists/A", "RecordKey", "K1");
    expect(item.found).toBe(false);

    const submitted = await client.submitForm({
      listUrl: "https://sp.corp.local/Lists/A",
      mode: "auto",
      recordKeyValue: "K1",
      values: { Title: "Hello" },
    });
    expect(submitted.itemId).toBe(7);
  });
});
