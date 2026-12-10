import {
  parseSharePointListUrl,
  type FieldKind,
  type FormField,
  type FormSchema,
  type LookupItemResponse,
} from "@easyform/shared";
import type { SharePointAdapter, WriteItemResult } from "./SharePointAdapter";

export interface GraphColumnDefinition {
  name: string;
  displayName: string;
  description?: string;
  hidden?: boolean;
  readOnly?: boolean;
  required?: boolean;
  defaultValue?: { value?: string };
  text?: { allowMultipleLines?: boolean; maxLength?: number };
  choice?: { choices?: string[]; displayAs?: string };
  number?: { minimum?: number; maximum?: number };
  currency?: Record<string, unknown>;
  dateTime?: { format?: string };
  boolean?: Record<string, unknown>;
  hyperlinkOrPicture?: { isPicture?: boolean };
}

const EXCLUDED_GRAPH_COLUMNS = new Set([
  "ContentType",
  "Attachments",
  "_ModerationComments",
  "_UIVersionString",
  "Edit",
  "LinkTitleNoMenu",
  "LinkTitle",
  "DocIcon",
  "ItemChildCount",
  "FolderChildCount",
  "ComplianceAssetId",
  "_ColorTag",
  "AppAuthor",
  "AppEditor",
]);

function mapGraphColumnKind(col: GraphColumnDefinition): FieldKind | null {
  if (col.text) return col.text.allowMultipleLines ? "multiline" : "text";
  if (col.choice) return col.choice.displayAs === "checkBoxes" ? "multichoice" : "choice";
  if (col.currency) return "currency";
  if (col.number) return "number";
  if (col.dateTime) return col.dateTime.format === "dateTime" ? "datetime" : "date";
  if (col.boolean) return "boolean";
  if (col.hyperlinkOrPicture && !col.hyperlinkOrPicture.isPicture) return "url";
  return null;
}

export function mapGraphColumnsToSchema(input: {
  listUrl: string;
  listTitle: string;
  recordKeyField: string;
  systemManagedFields?: string[];
  columns: GraphColumnDefinition[];
  orderedNames?: string[];
}): FormSchema {
  const managedSet = new Set(
    (input.systemManagedFields ?? [input.recordKeyField]).map((s) => s.toLowerCase())
  );

  const fields: FormField[] = [];
  for (const col of input.columns) {
    if (col.hidden || col.readOnly) continue;
    if (EXCLUDED_GRAPH_COLUMNS.has(col.name)) continue;
    if (managedSet.has(col.name.toLowerCase())) continue;

    const kind = mapGraphColumnKind(col);
    if (!kind) continue;

    fields.push({
      internalName: col.name,
      title: col.displayName || col.name,
      kind,
      required: Boolean(col.required),
      description: col.description || undefined,
      defaultValue: col.defaultValue?.value ?? undefined,
      choices: col.choice?.choices,
      min: col.number?.minimum,
      max: col.number?.maximum,
      maxLength: col.text?.maxLength,
    });
  }

  if (input.orderedNames && input.orderedNames.length > 0) {
    const orderIndex = new Map(
      input.orderedNames.map((name, idx) => [name.toLowerCase(), idx])
    );
    fields.sort((a, b) => {
      const idxA = orderIndex.get(a.internalName.toLowerCase()) ?? Number.MAX_SAFE_INTEGER;
      const idxB = orderIndex.get(b.internalName.toLowerCase()) ?? Number.MAX_SAFE_INTEGER;
      return idxA - idxB;
    });
  }

  return {
    listUrl: input.listUrl,
    listTitle: input.listTitle,
    recordKeyField: input.recordKeyField,
    fields,
  };
}

export function serializeValuesForGraph(
  schema: FormSchema,
  values: Record<string, unknown>,
  systemValues: Record<string, unknown> = {}
): Record<string, unknown> {
  const payload: Record<string, unknown> = {};

  for (const field of schema.fields) {
    if (!(field.internalName in values)) continue;
    const raw = values[field.internalName];
    if (raw === undefined) continue;

    if (field.kind === "multichoice") {
      payload[`${field.internalName}@odata.type`] = "Collection(Edm.String)";
      payload[field.internalName] = Array.isArray(raw) ? raw.map(String) : [];
    } else if (field.kind === "url") {
      const urlStr = raw ? String(raw).trim() : "";
      payload[field.internalName] = urlStr ? { Url: urlStr, Description: urlStr } : null;
    } else if (field.kind === "number" || field.kind === "currency") {
      payload[field.internalName] = raw === "" || raw === null ? null : Number(raw);
    } else if (field.kind === "boolean") {
      payload[field.internalName] = Boolean(raw);
    } else {
      payload[field.internalName] = raw === "" ? null : raw;
    }
  }

  for (const [k, v] of Object.entries(systemValues)) {
    if (k && v !== undefined && v !== "") {
      payload[k] = v;
    }
  }

  return payload;
}

function normalizeGraphItemValues(
  schema: FormSchema,
  fieldsObj: Record<string, unknown>
): Record<string, unknown> {
  const normalized: Record<string, unknown> = {};
  for (const field of schema.fields) {
    const raw = fieldsObj[field.internalName];
    if (raw === undefined || raw === null) {
      normalized[field.internalName] =
        field.kind === "multichoice" ? [] : field.kind === "boolean" ? false : "";
      continue;
    }
    if (field.kind === "multichoice") {
      normalized[field.internalName] = Array.isArray(raw) ? raw.map(String) : [];
    } else if (
      field.kind === "url" &&
      typeof raw === "object" &&
      "Url" in (raw as Record<string, unknown>)
    ) {
      normalized[field.internalName] = String((raw as { Url?: string }).Url ?? "");
    } else if (field.kind === "date" && typeof raw === "string") {
      normalized[field.internalName] = raw.slice(0, 10);
    } else {
      normalized[field.internalName] = raw;
    }
  }
  return normalized;
}

function escapeOData(val: string): string {
  return val.replace(/'/g, "''");
}

export interface GraphAdapterOptions {
  tenantId: string;
  clientId: string;
  clientSecret: string;
  submittedByField: string;
  fetchImpl?: typeof fetch;
}

export class SharePointOnlineGraphAdapter implements SharePointAdapter {
  private readonly tenantId: string;
  private readonly clientId: string;
  private readonly clientSecret: string;
  private readonly submittedByField: string;
  private readonly fetchImpl: typeof fetch;
  private cachedToken?: { accessToken: string; expiresAt: number };
  private resolvedLists = new Map<string, { siteId: string; listId: string; displayName: string }>();

  constructor(options: GraphAdapterOptions) {
    this.tenantId = options.tenantId;
    this.clientId = options.clientId;
    this.clientSecret = options.clientSecret;
    this.submittedByField = options.submittedByField;
    this.fetchImpl = options.fetchImpl ?? fetch;
  }

  private async getAccessToken(): Promise<string> {
    if (this.cachedToken && Date.now() < this.cachedToken.expiresAt) {
      return this.cachedToken.accessToken;
    }

    if (!this.tenantId || !this.clientId || !this.clientSecret) {
      throw new Error(
        "M365 Graph credentials missing: set M365_TENANT_ID, M365_CLIENT_ID, and M365_CLIENT_SECRET."
      );
    }

    const body = new URLSearchParams({
      grant_type: "client_credentials",
      client_id: this.clientId,
      client_secret: this.clientSecret,
      scope: "https://graph.microsoft.com/.default",
    });

    const res = await this.fetchImpl(
      `https://login.microsoftonline.com/${encodeURIComponent(this.tenantId)}/oauth2/v2.0/token`,
      {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: body.toString(),
      }
    );

    const text = await res.text();
    if (!res.ok) {
      throw new Error(`Entra ID token error (${res.status}): ${text.slice(0, 300)}`);
    }

    const json = JSON.parse(text) as { access_token: string; expires_in: number };
    this.cachedToken = {
      accessToken: json.access_token,
      expiresAt: Date.now() + Math.max(60, (json.expires_in ?? 3600) - 60) * 1000,
    };
    return this.cachedToken.accessToken;
  }

  private async graphRequest<T>(
    path: string,
    init: { method?: string; headers?: Record<string, string>; body?: string } = {}
  ): Promise<T> {
    const token = await this.getAccessToken();
    const res = await this.fetchImpl(`https://graph.microsoft.com/v1.0${path}`, {
      method: init.method ?? "GET",
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: "application/json",
        ...(init.body ? { "Content-Type": "application/json" } : {}),
        ...(init.headers ?? {}),
      },
      body: init.body,
    });

    const text = await res.text();
    if (!res.ok) {
      throw new Error(`Microsoft Graph error (${res.status}): ${text.slice(0, 300)}`);
    }
    return text ? (JSON.parse(text) as T) : ({} as T);
  }

  private async resolveSiteAndList(
    listUrl: string
  ): Promise<{ siteId: string; listId: string; displayName: string }> {
    const parsed = parseSharePointListUrl(listUrl);
    const cacheKey = `${parsed.siteUrl.toLowerCase()}|${parsed.listSlug.toLowerCase()}`;
    const cached = this.resolvedLists.get(cacheKey);
    if (cached) return cached;

    const sitePath = new URL(parsed.siteUrl).pathname.replace(/\/$/, "");
    const siteEndpoint = sitePath
      ? `/sites/${parsed.host}:${sitePath}:?$select=id`
      : `/sites/${parsed.host}:?$select=id`;
    const site = await this.graphRequest<{ id: string }>(siteEndpoint);

    const listsRes = await this.graphRequest<{
      value: Array<{ id: string; name: string; displayName: string }>;
    }>(`/sites/${site.id}/lists?$select=id,name,displayName`);

    const targetSlug = parsed.listSlug.toLowerCase();
    const match = listsRes.value.find(
      (l) =>
        l.name?.toLowerCase() === targetSlug || l.displayName?.toLowerCase() === targetSlug
    );
    if (!match) {
      throw new Error(`SharePoint list "${parsed.listSlug}" not found at ${parsed.siteUrl}`);
    }

    const resolved = { siteId: site.id, listId: match.id, displayName: match.displayName || match.name };
    this.resolvedLists.set(cacheKey, resolved);
    return resolved;
  }

  async getSchema(listUrl: string, recordKeyField: string): Promise<FormSchema> {
    const { siteId, listId, displayName } = await this.resolveSiteAndList(listUrl);

    const [colsRes, ctRes] = await Promise.all([
      this.graphRequest<{ value: GraphColumnDefinition[] }>(
        `/sites/${siteId}/lists/${listId}/columns`
      ),
      this.graphRequest<{ value: Array<{ columnLinks?: Array<{ name: string }> }> }>(
        `/sites/${siteId}/lists/${listId}/contentTypes?$expand=columnLinks`
      ).catch(() => ({ value: [] })),
    ]);

    const orderedNames = ctRes.value?.[0]?.columnLinks?.map((cl) => cl.name) ?? [];

    return mapGraphColumnsToSchema({
      listUrl,
      listTitle: displayName,
      recordKeyField,
      systemManagedFields: [recordKeyField, this.submittedByField],
      columns: colsRes.value,
      orderedNames,
    });
  }

  async getItemByKey(
    listUrl: string,
    schema: FormSchema,
    recordKeyField: string,
    recordKeyValue: string
  ): Promise<LookupItemResponse> {
    const { siteId, listId } = await this.resolveSiteAndList(listUrl);
    const filter = encodeURIComponent(
      `fields/${recordKeyField} eq '${escapeOData(recordKeyValue)}'`
    );
    const res = await this.graphRequest<{
      value: Array<{ id: string; lastModifiedDateTime?: string; fields?: Record<string, unknown> }>;
    }>(`/sites/${siteId}/lists/${listId}/items?$expand=fields&$filter=${filter}&$top=1`, {
      headers: { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" },
    });

    const row = res.value?.[0];
    if (!row) {
      return { found: false, values: {} };
    }

    return {
      found: true,
      itemId: Number(row.id),
      values: normalizeGraphItemValues(schema, row.fields ?? {}),
      modified: row.lastModifiedDateTime,
    };
  }

  async createItem(
    listUrl: string,
    schema: FormSchema,
    values: Record<string, unknown>,
    systemValues: Record<string, unknown>
  ): Promise<WriteItemResult> {
    const { siteId, listId } = await this.resolveSiteAndList(listUrl);
    const fields = serializeValuesForGraph(schema, values, systemValues);
    const res = await this.graphRequest<{ id: string }>(`/sites/${siteId}/lists/${listId}/items`, {
      method: "POST",
      body: JSON.stringify({ fields }),
    });

    return {
      itemId: Number(res.id),
      savedAt: new Date().toISOString(),
    };
  }

  async updateItem(
    listUrl: string,
    schema: FormSchema,
    itemId: number,
    values: Record<string, unknown>,
    systemValues: Record<string, unknown>
  ): Promise<WriteItemResult> {
    const { siteId, listId } = await this.resolveSiteAndList(listUrl);
    const fields = serializeValuesForGraph(schema, values, systemValues);
    await this.graphRequest(`/sites/${siteId}/lists/${listId}/items/${itemId}/fields`, {
      method: "PATCH",
      body: JSON.stringify(fields),
    });

    return {
      itemId,
      savedAt: new Date().toISOString(),
    };
  }
}
