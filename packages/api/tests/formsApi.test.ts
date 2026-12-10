import { describe, it, expect } from "vitest";
import request from "supertest";
import { createApp } from "../src/app";
import { loadConfig } from "../src/config";
import { MockSharePointAdapter } from "../src/adapters/MockSharePointAdapter";

describe("Easyform HTTP API", () => {
  const listUrl = "https://sp.corp.local/sites/fin/Lists/BudgetFeedback/AllItems.aspx";

  function buildTestApp() {
    const config = loadConfig({
      SP_MODE: "mock",
      ALLOWED_SP_HOSTS: "sp.corp.local",
      DEFAULT_RECORD_KEY_FIELD: "RecordKey",
      SUBMITTED_BY_FIELD: "SubmittedBy",
    });
    const adapter = new MockSharePointAdapter({
      defaultRecordKeyField: config.defaultRecordKeyField,
      submittedByField: config.submittedByField,
    });
    return { app: createApp({ config, adapter }), adapter };
  }

  it("allows CORS preflight from Origin: null (Power BI custom visual sandbox)", async () => {
    const { app } = buildTestApp();
    const res = await request(app)
      .options("/api/forms/submit")
      .set("Origin", "null")
      .set("Access-Control-Request-Method", "POST");

    expect(res.status).toBe(204);
    expect(res.headers["access-control-allow-origin"]).toBe("null");
  });

  it("fetches schema, creates an item in auto mode, then updates it on second submit with same recordKey", async () => {
    const { app } = buildTestApp();

    const schemaRes = await request(app).get("/api/forms/schema").query({ listUrl });
    expect(schemaRes.status).toBe(200);
    expect(schemaRes.body.listTitle).toBe("BudgetFeedback");

    const createRes = await request(app)
      .post("/api/forms/submit")
      .send({
        listUrl,
        mode: "auto",
        recordKeyValue: "DEPT-NORTH-2026",
        currentUser: "john@corp.local",
        values: { Title: "Initial Forecast", Status: "Approved", Amount: 1200 },
      });
    expect(createRes.status).toBe(200);
    expect(createRes.body.action).toBe("created");
    expect(createRes.body.itemId).toBe(1);

    const lookupRes = await request(app)
      .get("/api/forms/item")
      .query({ listUrl, recordKeyValue: "DEPT-NORTH-2026" });
    expect(lookupRes.status).toBe(200);
    expect(lookupRes.body.found).toBe(true);
    expect(lookupRes.body.values.Title).toBe("Initial Forecast");

    const updateRes = await request(app)
      .post("/api/forms/submit")
      .send({
        listUrl,
        mode: "auto",
        recordKeyValue: "DEPT-NORTH-2026",
        currentUser: "john@corp.local",
        values: { Title: "Updated Forecast", Status: "Needs Review", Amount: 1500 },
      });
    expect(updateRes.status).toBe(200);
    expect(updateRes.body.action).toBe("updated");
    expect(updateRes.body.itemId).toBe(1);
  });

  it("rejects disallowed SharePoint hosts with 403", async () => {
    const { app } = buildTestApp();
    const res = await request(app)
      .get("/api/forms/schema")
      .query({ listUrl: "https://untrusted.example.com/Lists/Bad" });
    expect(res.status).toBe(403);
  });

  it("returns 400 with field errors when required fields fail validation", async () => {
    const { app } = buildTestApp();
    const res = await request(app)
      .post("/api/forms/submit")
      .send({
        listUrl,
        mode: "create",
        values: { Title: "", Status: "Invalid" },
      });
    expect(res.status).toBe(400);
    expect(res.body.errors.Title).toBeDefined();
    expect(res.body.errors.Status).toBeDefined();
  });
});
