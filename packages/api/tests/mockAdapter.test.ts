import { describe, it, expect } from "vitest";
import { MockSharePointAdapter } from "../src/adapters/MockSharePointAdapter";

describe("MockSharePointAdapter", () => {
  it("creates, looks up by RecordKey, and updates an existing item", async () => {
    const adapter = new MockSharePointAdapter({ defaultRecordKeyField: "RecordKey", submittedByField: "SubmittedBy" });
    const listUrl = "https://sp.corp.local/sites/fin/Lists/BudgetFeedback";

    const schema = await adapter.getSchema(listUrl, "RecordKey");
    expect(schema.fields.length).toBeGreaterThan(0);

    const created = await adapter.createItem(
      listUrl,
      schema,
      { Title: "Q1 Approved", Status: "Approved", Amount: 500 },
      { RecordKey: "DEPT-EAST-2026Q1", SubmittedBy: "alice@corp.local" }
    );
    expect(created.itemId).toBe(1);

    const found = await adapter.getItemByKey(listUrl, schema, "RecordKey", "DEPT-EAST-2026Q1");
    expect(found.found).toBe(true);
    expect(found.itemId).toBe(1);
    expect(found.values.Title).toBe("Q1 Approved");

    await adapter.updateItem(
      listUrl,
      schema,
      created.itemId,
      { Title: "Q1 Revised", Status: "Needs Review", Amount: 650 },
      { RecordKey: "DEPT-EAST-2026Q1", SubmittedBy: "alice@corp.local" }
    );

    const updated = await adapter.getItemByKey(listUrl, schema, "RecordKey", "DEPT-EAST-2026Q1");
    expect(updated.values.Title).toBe("Q1 Revised");
    expect(updated.values.Amount).toBe(650);
  });
});
