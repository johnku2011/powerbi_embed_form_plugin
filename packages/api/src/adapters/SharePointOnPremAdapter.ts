import httpntlm from "httpntlm";
import https from "https";
import { parseSharePointListUrl, type FormSchema, type LookupItemResponse } from "@easyform/shared";
import type { ApiConfig } from "../config";
import type { SharePointAdapter, WriteItemResult } from "./SharePointAdapter";
import {
  mapSharePointFieldsToSchema,
  normalizeSharePointItemValues,
  serializeValuesForSharePoint,
  type RawSharePointField,
} from "./fieldMapper";

export interface HttpTransportRequest {
  method: "GET" | "POST";
  url: string;
  headers: Record<string, string>;
  body?: string;
}

export interface HttpTransport {
  request(req: HttpTransportRequest): Promise<{ statusCode: number; body: string }>;
}

export function createOnPremTransport(config: ApiConfig): HttpTransport {
  const agent = new https.Agent({ rejectUnauthorized: !config.spAllowInsecureTls });

  if (config.spAuthMode === "ntlm") {
    return {
      request: (req) =>
        new Promise((resolve, reject) => {
          const fn = req.method === "POST" ? httpntlm.post : httpntlm.get;
          fn(
            {
              url: req.url,
              username: config.spUsername,
              password: config.spPassword,
              domain: config.spDomain,
              workstation: config.spWorkstation,
              headers: req.headers,
              body: req.body,
              agent,
            },
            (err, res) => {
              if (err) return reject(err);
              resolve({ statusCode: res.statusCode, body: String(res.body ?? "") });
            }
          );
        }),
    };
  }

  return {
    request: async (req) => {
      const headers: Record<string, string> = { ...req.headers };
      if (config.spAuthMode === "basic") {
        const token = Buffer.from(`${config.spUsername}:${config.spPassword}`).toString("base64");
        headers.Authorization = `Basic ${token}`;
      } else if (config.spAuthMode === "header" && config.spAuthHeader) {
        headers.Authorization = config.spAuthHeader;
      }

      const response = await fetch(req.url, {
        method: req.method,
        headers,
        body: req.body,
      });
      return {
        statusCode: response.status,
        body: await response.text(),
      };
    },
  };
}

function escapeODataString(val: string): string {
  return val.replace(/'/g, "''");
}

function buildListApiBase(listUrl: string): { siteUrl: string; listApiBase: string } {
  const parsed = parseSharePointListUrl(listUrl);
  const sitePath = new URL(parsed.siteUrl).pathname.replace(/\/$/, "");
  const serverRelListUrl = `${sitePath}/Lists/${parsed.listSlug}`;
  const listApiBase = `${parsed.siteUrl}/_api/web/GetList('${escapeODataString(serverRelListUrl)}')`;
  return { siteUrl: parsed.siteUrl, listApiBase };
}

export class SharePointOnPremAdapter implements SharePointAdapter {
  private readonly transport: HttpTransport;
  private readonly submittedByField: string;

  constructor(options: { transport: HttpTransport; submittedByField: string }) {
    this.transport = options.transport;
    this.submittedByField = options.submittedByField;
  }

  private async requestJson<T>(req: HttpTransportRequest): Promise<T> {
    const res = await this.transport.request(req);
    if (res.statusCode < 200 || res.statusCode >= 300) {
      throw new Error(`SharePoint REST error (${res.statusCode}): ${res.body.slice(0, 300)}`);
    }
    return res.body ? (JSON.parse(res.body) as T) : ({} as T);
  }

  private async getRequestDigest(siteUrl: string): Promise<string> {
    const json = await this.requestJson<{
      d?: { GetContextWebInformation?: { FormDigestValue?: string } };
    }>({
      method: "POST",
      url: `${siteUrl}/_api/contextinfo`,
      headers: { Accept: "application/json;odata=verbose" },
    });
    const digest = json.d?.GetContextWebInformation?.FormDigestValue;
    if (!digest) {
      throw new Error("Failed to obtain SharePoint FormDigestValue from /_api/contextinfo");
    }
    return digest;
  }

  async getSchema(listUrl: string, recordKeyField: string): Promise<FormSchema> {
    const { listApiBase } = buildListApiBase(listUrl);
    const headers = { Accept: "application/json;odata=verbose" };

    const [metaRes, fieldsRes, ctRes] = await Promise.all([
      this.requestJson<{ d: { Title: string; ListItemEntityTypeFullName: string } }>({
        method: "GET",
        url: `${listApiBase}?$select=Title,ListItemEntityTypeFullName`,
        headers,
      }),
      this.requestJson<{ d: { results: RawSharePointField[] } }>({
        method: "GET",
        url: `${listApiBase}/fields?$filter=Hidden eq false and ReadOnlyField eq false`,
        headers,
      }),
      this.requestJson<{
        d: { results: Array<{ FieldLinks?: { results?: Array<{ Name: string }> } }> };
      }>({
        method: "GET",
        url: `${listApiBase}/contenttypes?$expand=FieldLinks`,
        headers,
      }).catch(() => ({ d: { results: [] } })),
    ]);

    const orderedInternalNames =
      ctRes.d?.results?.[0]?.FieldLinks?.results?.map((fl) => fl.Name) ?? [];

    return mapSharePointFieldsToSchema({
      listUrl,
      listTitle: metaRes.d.Title,
      entityTypeFullName: metaRes.d.ListItemEntityTypeFullName,
      recordKeyField,
      systemManagedFields: [recordKeyField, this.submittedByField],
      rawFields: fieldsRes.d.results,
      orderedInternalNames,
    });
  }

  async getItemByKey(
    listUrl: string,
    schema: FormSchema,
    recordKeyField: string,
    recordKeyValue: string
  ): Promise<LookupItemResponse> {
    const { listApiBase } = buildListApiBase(listUrl);
    const filter = encodeURIComponent(
      `${recordKeyField} eq '${escapeODataString(recordKeyValue)}'`
    );
    const res = await this.requestJson<{ d: { results: Array<Record<string, unknown>> } }>({
      method: "GET",
      url: `${listApiBase}/items?$filter=${filter}&$top=1`,
      headers: { Accept: "application/json;odata=verbose" },
    });

    const row = res.d.results?.[0];
    if (!row) {
      return { found: false, values: {} };
    }

    return {
      found: true,
      itemId: Number(row.Id ?? row.ID),
      values: normalizeSharePointItemValues(schema, row),
      modified: row.Modified ? String(row.Modified) : undefined,
    };
  }

  async createItem(
    listUrl: string,
    schema: FormSchema,
    values: Record<string, unknown>,
    systemValues: Record<string, unknown>
  ): Promise<WriteItemResult> {
    const { siteUrl, listApiBase } = buildListApiBase(listUrl);
    const digest = await this.getRequestDigest(siteUrl);
    const payload = serializeValuesForSharePoint(schema, values, systemValues);

    const res = await this.requestJson<{ d: { Id?: number; ID?: number } }>({
      method: "POST",
      url: `${listApiBase}/items`,
      headers: {
        Accept: "application/json;odata=verbose",
        "Content-Type": "application/json;odata=verbose",
        "X-RequestDigest": digest,
      },
      body: JSON.stringify(payload),
    });

    return {
      itemId: Number(res.d.Id ?? res.d.ID),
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
    const { siteUrl, listApiBase } = buildListApiBase(listUrl);
    const digest = await this.getRequestDigest(siteUrl);
    const payload = serializeValuesForSharePoint(schema, values, systemValues);

    await this.requestJson({
      method: "POST",
      url: `${listApiBase}/items(${itemId})`,
      headers: {
        Accept: "application/json;odata=verbose",
        "Content-Type": "application/json;odata=verbose",
        "X-RequestDigest": digest,
        "X-HTTP-Method": "MERGE",
        "IF-MATCH": "*",
      },
      body: JSON.stringify(payload),
    });

    return {
      itemId,
      savedAt: new Date().toISOString(),
    };
  }
}
