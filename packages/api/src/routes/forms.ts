import { Router, type Request, type Response } from "express";
import { validateSubmission, type SubmitRequest, type FormField } from "@easyform/shared";
import type { ApiConfig } from "../config";
import type { SharePointAdapter } from "../adapters/SharePointAdapter";
import { MockSharePointAdapter } from "../adapters/MockSharePointAdapter";
import { assertAllowedSharePointUrl } from "../security";

function getErrorStatus(err: unknown): number {
  const msg = err instanceof Error ? err.message : "";
  if (msg.includes("ALLOWED_SP_HOSTS")) return 403;
  if (msg.includes("Invalid SharePoint List URL") || msg.includes("must contain /Lists/")) return 400;
  return 500;
}

export function createFormsRouter(deps: {
  config: ApiConfig;
  adapter: SharePointAdapter;
}): Router {
  const router = Router();
  const { config, adapter } = deps;

  router.get("/forms/schema", async (req: Request, res: Response) => {
    try {
      const listUrl = String(req.query.listUrl ?? "").trim();
      const recordKeyField =
        String(req.query.recordKeyField ?? "").trim() || config.defaultRecordKeyField;

      assertAllowedSharePointUrl(listUrl, config.allowedSpHosts);
      const schema = await adapter.getSchema(listUrl, recordKeyField);
      res.json(schema);
    } catch (err) {
      const status = getErrorStatus(err);
      res.status(status).json({ error: err instanceof Error ? err.message : "Unexpected error" });
    }
  });

  router.get("/forms/item", async (req: Request, res: Response) => {
    try {
      const listUrl = String(req.query.listUrl ?? "").trim();
      const recordKeyField =
        String(req.query.recordKeyField ?? "").trim() || config.defaultRecordKeyField;
      const recordKeyValue = String(req.query.recordKeyValue ?? "").trim();

      assertAllowedSharePointUrl(listUrl, config.allowedSpHosts);
      if (!recordKeyValue) {
        res.json({ found: false, values: {} });
        return;
      }

      const schema = await adapter.getSchema(listUrl, recordKeyField);
      const result = await adapter.getItemByKey(listUrl, schema, recordKeyField, recordKeyValue);
      res.json(result);
    } catch (err) {
      const status = getErrorStatus(err);
      res.status(status).json({ error: err instanceof Error ? err.message : "Unexpected error" });
    }
  });

  router.post("/forms/submit", async (req: Request, res: Response) => {
    try {
      const body = req.body as SubmitRequest;
      const listUrl = String(body.listUrl ?? "").trim();
      const mode = body.mode ?? "auto";
      const recordKeyField = body.recordKeyField?.trim() || config.defaultRecordKeyField;
      const recordKeyValue = body.recordKeyValue?.trim() || "";

      assertAllowedSharePointUrl(listUrl, config.allowedSpHosts);
      const schema = await adapter.getSchema(listUrl, recordKeyField);

      const validation = validateSubmission(schema, body.values ?? {});
      if (!validation.valid) {
        res.status(400).json({ error: "Validation failed", errors: validation.errors });
        return;
      }

      const systemValues: Record<string, unknown> = {};
      if (recordKeyField && recordKeyValue) {
        systemValues[recordKeyField] = recordKeyValue;
      }
      if (config.submittedByField && body.currentUser) {
        systemValues[config.submittedByField] = body.currentUser;
      }

      let existingId: number | undefined;
      if ((mode === "auto" || mode === "update") && recordKeyValue) {
        const lookup = await adapter.getItemByKey(listUrl, schema, recordKeyField, recordKeyValue);
        if (lookup.found && lookup.itemId !== undefined) {
          existingId = lookup.itemId;
        }
      }

      if (mode === "update" && existingId === undefined) {
        res.status(404).json({
          error: `No existing SharePoint item found for ${recordKeyField}="${recordKeyValue}".`,
        });
        return;
      }

      if (existingId !== undefined && mode !== "create") {
        const updated = await adapter.updateItem(
          listUrl,
          schema,
          existingId,
          body.values,
          systemValues
        );
        res.json({
          ok: true,
          action: "updated",
          itemId: updated.itemId,
          savedAt: updated.savedAt,
          listTitle: schema.listTitle,
        });
        return;
      }

      const created = await adapter.createItem(listUrl, schema, body.values, systemValues);
      res.json({
        ok: true,
        action: "created",
        itemId: created.itemId,
        savedAt: created.savedAt,
        listTitle: schema.listTitle,
      });
    } catch (err) {
      const status = getErrorStatus(err);
      res.status(status).json({ error: err instanceof Error ? err.message : "Unexpected error" });
    }
  });

  if (adapter instanceof MockSharePointAdapter) {
    router.put("/mock/schema", (req: Request, res: Response) => {
      try {
        const { listUrl, fields } = req.body as { listUrl: string; fields: FormField[] };
        assertAllowedSharePointUrl(listUrl, config.allowedSpHosts);
        adapter.setMockFields(listUrl, fields);
        res.json({ ok: true, count: fields.length });
      } catch (err) {
        res.status(400).json({ error: err instanceof Error ? err.message : "Invalid request" });
      }
    });

    router.get("/mock/items", (req: Request, res: Response) => {
      try {
        const listUrl = String(req.query.listUrl ?? "").trim();
        assertAllowedSharePointUrl(listUrl, config.allowedSpHosts);
        res.json({ items: adapter.getMockItems(listUrl) });
      } catch (err) {
        res.status(400).json({ error: err instanceof Error ? err.message : "Invalid request" });
      }
    });
  }

  return router;
}
