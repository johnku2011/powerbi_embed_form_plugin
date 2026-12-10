import type {
  FormSchema,
  LookupItemResponse,
  SubmitRequest,
  SubmitResponse,
} from "@easyform/shared";

export class ApiValidationError extends Error {
  public readonly fieldErrors: Record<string, string>;
  constructor(message: string, fieldErrors: Record<string, string>) {
    super(message);
    this.fieldErrors = fieldErrors;
  }
}

export class EasyFormApiClient {
  private readonly baseUrl: string;
  private readonly fetchImpl: typeof fetch;

  constructor(baseUrl: string, fetchImpl: typeof fetch = fetch.bind(window)) {
    this.baseUrl = baseUrl.replace(/\/+$/, "");
    this.fetchImpl = fetchImpl;
  }

  async fetchSchema(listUrl: string, recordKeyField: string): Promise<FormSchema> {
    const params = new URLSearchParams({ listUrl, recordKeyField });
    const res = await this.fetchImpl(`${this.baseUrl}/api/forms/schema?${params.toString()}`);
    const body = await res.json();
    if (!res.ok) {
      throw new Error(body.error ?? `Failed to load form schema (${res.status})`);
    }
    return body as FormSchema;
  }

  async lookupItem(
    listUrl: string,
    recordKeyField: string,
    recordKeyValue: string
  ): Promise<LookupItemResponse> {
    const params = new URLSearchParams({ listUrl, recordKeyField, recordKeyValue });
    const res = await this.fetchImpl(`${this.baseUrl}/api/forms/item?${params.toString()}`);
    const body = await res.json();
    if (!res.ok) {
      throw new Error(body.error ?? `Failed to look up existing item (${res.status})`);
    }
    return body as LookupItemResponse;
  }

  async submitForm(payload: SubmitRequest): Promise<SubmitResponse> {
    const res = await this.fetchImpl(`${this.baseUrl}/api/forms/submit`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const body = await res.json();
    if (!res.ok) {
      if (res.status === 400 && body.errors) {
        throw new ApiValidationError(body.error ?? "Validation failed", body.errors);
      }
      throw new Error(body.error ?? `Submission failed (${res.status})`);
    }
    return body as SubmitResponse;
  }
}
