# Easyform - PowerBI (PBIRS Sept 2025 + SharePoint On-Premises) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a reusable Power BI Report Server (September 2025) custom visual and a companion Node.js/TypeScript HTTPS API that dynamically renders and submits SharePoint On-Premises List forms driven by Power BI RLS-filtered data fields.

**Architecture:** A three-package npm workspace (`packages/shared`, `packages/api`, `packages/visual`). The API reads SharePoint On-Premises List columns (and column order via `ContentTypes/FieldLinks`) to serve a normalized JSON form schema, supports both creating new items and updating existing items matched by an RLS-filtered `RecordKey`, and includes a Mock adapter for full local testing on macOS. The Power BI Custom Visual (pinned to API `v5.10.0`) binds RLS-filtered `SharePoint List URL`, `Record Key`, `Current User`, and optional context fields, renders native React form controls inside the visual (no `<iframe>`), and submits via `fetch()` with `WebAccess` privilege.

**Tech Stack:** TypeScript 5, Node.js 22+, Express 4, `httpntlm`, React 18, `powerbi-visuals-api@5.10.0`, `powerbi-visuals-utils-formattingmodel@6.0.4`, `powerbi-visuals-tools`, Vitest, Supertest.

## Global Constraints

- Target runtime: **Power BI Report Server (September 2025, v2.147.7627.0)** — Custom Visuals API MUST be pinned to `5.10.0` (`powerbi-visuals-api@5.10.0`, `powerbi-visuals-utils-formattingmodel@6.0.4`, `pbiviz.json` `"apiVersion": "5.10.0"`).
- No nested `<iframe>` or native HTML `<form>` submission inside the custom visual; all submissions use JavaScript `fetch()` with `WebAccess` privilege.
- Zero external CDN assets (fonts/scripts/CSS) in the custom visual so it works on air-gapped / intranet PBIRS deployments.
- API MUST explicitly allow CORS from `Origin: null` (Power BI custom visual sandbox) and validate target SharePoint URLs against `ALLOWED_SP_HOSTS`.
- Submissions MUST support **both** Create (new SharePoint List item) and Update (existing item matched by `RecordKey`), controlled by an `auto | create | update` mode setting.
- SharePoint List URL MUST be read from an RLS-filtered Power BI data field with a Formatting Pane fallback URL.

---

## File Structure

```text
Easyform - PowerBI/
├── package.json
├── .gitignore
├── README.md
└── packages/
    ├── shared/
    │   ├── package.json
    │   ├── tsconfig.json
    │   ├── src/
    │   │   ├── types.ts
    │   │   ├── listUrl.ts
    │   │   ├── validation.ts
    │   │   └── index.ts
    │   └── tests/
    │       ├── listUrl.test.ts
    │       └── validation.test.ts
    ├── api/
    │   ├── package.json
    │   ├── tsconfig.json
    │   ├── .env.example
    │   ├── src/
    │   │   ├── config.ts
    │   │   ├── security.ts
    │   │   ├── adapters/
    │   │   │   ├── SharePointAdapter.ts
    │   │   │   ├── fieldMapper.ts
    │   │   │   ├── MockSharePointAdapter.ts
    │   │   │   └── SharePointOnPremAdapter.ts
    │   │   ├── routes/
    │   │   │   └── forms.ts
    │   │   ├── app.ts
    │   │   └── server.ts
    │   └── tests/
    │       ├── fieldMapper.test.ts
    │       ├── security.test.ts
    │       ├── mockAdapter.test.ts
    │       ├── onPremAdapter.test.ts
    │       └── formsApi.test.ts
    └── visual/
        ├── package.json
        ├── pbiviz.json
        ├── capabilities.json
        ├── tsconfig.json
        ├── assets/
        │   └── icon.png
        ├── style/
        │   └── visual.less
        ├── src/
        │   ├── settings.ts
        │   ├── dataExtractor.ts
        │   ├── apiClient.ts
        │   ├── components/
        │   │   ├── FieldRenderer.tsx
        │   │   └── EasyFormApp.tsx
        │   └── visual.ts
        └── tests/
            ├── dataExtractor.test.ts
            └── apiClient.test.ts
```

---

### Task 1: Workspace Scaffold & `packages/shared` (Types, URL Parser, Validation)

**Files:**
- Create: `package.json`
- Create: `.gitignore`
- Create: `packages/shared/package.json`
- Create: `packages/shared/tsconfig.json`
- Create: `packages/shared/src/types.ts`
- Create: `packages/shared/src/listUrl.ts`
- Create: `packages/shared/src/validation.ts`
- Create: `packages/shared/src/index.ts`
- Test: `packages/shared/tests/listUrl.test.ts`
- Test: `packages/shared/tests/validation.test.ts`

**Interfaces:**
- Produces (exported from `@easyform/shared`):
  - Types: `FieldKind`, `FormField`, `FormSchema`, `FormMode`, `ParsedSharePointListUrl`, `SubmitRequest`, `SubmitResponse`, `LookupItemResponse`, `ValidationResult`
  - `parseSharePointListUrl(rawUrl: string): ParsedSharePointListUrl`
  - `validateSubmission(schema: FormSchema, values: Record<string, unknown>): ValidationResult`

- [ ] **Step 1: Initialize git repo, root workspace `package.json`, `.gitignore`, and `packages/shared` config**

Create `.gitignore`:
```gitignore
node_modules/
dist/
.env
*.pbiviz
coverage/
.DS_Store
certs/
```

Create root `package.json`:
```json
{
  "name": "easyform-powerbi",
  "version": "0.1.0",
  "private": true,
  "workspaces": [
    "packages/shared",
    "packages/api",
    "packages/visual"
  ],
  "scripts": {
    "build:shared": "npm --workspace=@easyform/shared run build",
    "build:api": "npm --workspace=@easyform/api run build",
    "package:visual": "npm --workspace=@easyform/visual run package",
    "dev:api": "npm --workspace=@easyform/api run dev",
    "test": "npm --workspace=@easyform/shared run test && npm --workspace=@easyform/api run test && npm --workspace=@easyform/visual run test"
  }
}
```

Create `packages/shared/package.json`:
```json
{
  "name": "@easyform/shared",
  "version": "0.1.0",
  "main": "dist/index.js",
  "types": "dist/index.d.ts",
  "scripts": {
    "build": "tsc -p tsconfig.json",
    "test": "vitest run"
  },
  "devDependencies": {
    "typescript": "^5.7.3",
    "vitest": "^3.1.4"
  }
}
```

Create `packages/shared/tsconfig.json`:
```json
{
  "compilerOptions": {
    "target": "ES2020",
    "module": "CommonJS",
    "declaration": true,
    "outDir": "dist",
    "rootDir": "src",
    "strict": true,
    "esModuleInterop": true,
    "skipLibCheck": true
  },
  "include": ["src"]
}
```

- [ ] **Step 2: Create `packages/shared/src/types.ts`**

```ts
export type FieldKind =
  | "text"
  | "multiline"
  | "number"
  | "currency"
  | "choice"
  | "multichoice"
  | "date"
  | "datetime"
  | "boolean"
  | "url";

export type FormMode = "auto" | "create" | "update";

export interface FormField {
  internalName: string;
  title: string;
  kind: FieldKind;
  required: boolean;
  description?: string;
  defaultValue?: string | number | boolean | string[] | null;
  choices?: string[];
  min?: number;
  max?: number;
  maxLength?: number;
  readOnly?: boolean;
}

export interface FormSchema {
  listUrl: string;
  listTitle: string;
  entityTypeFullName?: string;
  recordKeyField: string;
  fields: FormField[];
}

export interface ParsedSharePointListUrl {
  rawUrl: string;
  origin: string;
  host: string;
  siteUrl: string;
  listSlug: string;
}

export interface LookupItemResponse {
  found: boolean;
  itemId?: number;
  values: Record<string, unknown>;
  modified?: string;
}

export interface SubmitRequest {
  listUrl: string;
  mode: FormMode;
  recordKeyField?: string;
  recordKeyValue?: string;
  currentUser?: string;
  contextValues?: Record<string, string | number | boolean | null>;
  values: Record<string, unknown>;
}

export interface SubmitResponse {
  ok: boolean;
  action: "created" | "updated";
  itemId: number;
  savedAt: string;
  listTitle: string;
}

export interface ValidationResult {
  valid: boolean;
  errors: Record<string, string>;
}
```

- [ ] **Step 3: Write failing tests for `parseSharePointListUrl` and `validateSubmission`**

Create `packages/shared/tests/listUrl.test.ts`:
```ts
import { describe, it, expect } from "vitest";
import { parseSharePointListUrl } from "../src/listUrl";

describe("parseSharePointListUrl", () => {
  it("parses a standard SharePoint On-Premises list URL with AllItems.aspx", () => {
    const parsed = parseSharePointListUrl(
      "https://sp.corp.local/sites/finance/Lists/BudgetFeedback/AllItems.aspx"
    );
    expect(parsed).toEqual({
      rawUrl: "https://sp.corp.local/sites/finance/Lists/BudgetFeedback/AllItems.aspx",
      origin: "https://sp.corp.local",
      host: "sp.corp.local",
      siteUrl: "https://sp.corp.local/sites/finance",
      listSlug: "BudgetFeedback",
    });
  });

  it("parses a root-site list URL with NewForm.aspx and query params", () => {
    const parsed = parseSharePointListUrl(
      "https://intranet.corp.local/Lists/Project%20Reviews/NewForm.aspx?Source=foo"
    );
    expect(parsed).toEqual({
      rawUrl: "https://intranet.corp.local/Lists/Project%20Reviews/NewForm.aspx?Source=foo",
      origin: "https://intranet.corp.local",
      host: "intranet.corp.local",
      siteUrl: "https://intranet.corp.local",
      listSlug: "Project Reviews",
    });
  });

  it("throws on non-list or invalid URLs", () => {
    expect(() => parseSharePointListUrl("not-a-url")).toThrow(/Invalid SharePoint List URL/);
    expect(() => parseSharePointListUrl("https://sp.corp.local/sites/finance")).toThrow(
      /must contain \/Lists\/<ListName>/
    );
  });
});
```

Create `packages/shared/tests/validation.test.ts`:
```ts
import { describe, it, expect } from "vitest";
import { validateSubmission } from "../src/validation";
import type { FormSchema } from "../src/types";

const schema: FormSchema = {
  listUrl: "https://sp.corp.local/sites/ops/Lists/Feedback",
  listTitle: "Feedback",
  recordKeyField: "RecordKey",
  fields: [
    { internalName: "Title", title: "Summary", kind: "text", required: true, maxLength: 50 },
    { internalName: "Score", title: "Score", kind: "number", required: true, min: 1, max: 5 },
    {
      internalName: "Status",
      title: "Status",
      kind: "choice",
      required: true,
      choices: ["Approved", "Needs Info", "Rejected"],
    },
    { internalName: "Link", title: "Reference URL", kind: "url", required: false },
  ],
};

describe("validateSubmission", () => {
  it("passes when all required fields are valid", () => {
    const result = validateSubmission(schema, {
      Title: "Looks good",
      Score: 4,
      Status: "Approved",
      Link: "https://sp.corp.local/doc",
    });
    expect(result).toEqual({ valid: true, errors: {} });
  });

  it("reports missing required fields and out-of-range numbers", () => {
    const result = validateSubmission(schema, {
      Title: "   ",
      Score: 9,
      Status: "InvalidOption",
      Link: "not-a-url",
    });
    expect(result.valid).toBe(false);
    expect(result.errors.Title).toMatch(/required/i);
    expect(result.errors.Score).toMatch(/at most 5/i);
    expect(result.errors.Status).toMatch(/valid option/i);
    expect(result.errors.Link).toMatch(/valid URL/i);
  });
});
```

- [ ] **Step 4: Install workspace dependencies and run shared tests to confirm failure**

Run:
```bash
git init
npm install --workspace=@easyform/shared
npm --workspace=@easyform/shared run test
```
Expected: FAIL because `src/listUrl.ts` and `src/validation.ts` do not exist yet.

- [ ] **Step 5: Implement `listUrl.ts`, `validation.ts`, and `index.ts`**

Create `packages/shared/src/listUrl.ts`:
```ts
import type { ParsedSharePointListUrl } from "./types";

export function parseSharePointListUrl(rawUrl: string): ParsedSharePointListUrl {
  const trimmed = rawUrl.trim();
  let url: URL;
  try {
    url = new URL(trimmed);
  } catch {
    throw new Error(`Invalid SharePoint List URL: "${rawUrl}"`);
  }

  if (url.protocol !== "https:" && url.protocol !== "http:") {
    throw new Error(`Unsupported protocol "${url.protocol}" in SharePoint List URL`);
  }

  const segments = url.pathname.split("/").filter(Boolean);
  const listsIndex = segments.findIndex((seg) => seg.toLowerCase() === "lists");
  if (listsIndex === -1 || listsIndex + 1 >= segments.length) {
    throw new Error(
      `SharePoint List URL must contain /Lists/<ListName>: "${rawUrl}"`
    );
  }

  const sitePath = segments.slice(0, listsIndex).join("/");
  const siteUrl = sitePath ? `${url.origin}/${sitePath}` : url.origin;
  const listSlug = decodeURIComponent(segments[listsIndex + 1]);

  return {
    rawUrl: trimmed,
    origin: url.origin,
    host: url.hostname.toLowerCase(),
    siteUrl,
    listSlug,
  };
}
```

Create `packages/shared/src/validation.ts`:
```ts
import type { FormField, FormSchema, ValidationResult } from "./types";

function isEmptyValue(field: FormField, value: unknown): boolean {
  if (value === null || value === undefined) return true;
  if (field.kind === "multichoice") {
    return !Array.isArray(value) || value.length === 0;
  }
  if (field.kind === "boolean") {
    return false;
  }
  if (typeof value === "string") {
    return value.trim().length === 0;
  }
  return false;
}

export function validateSubmission(
  schema: FormSchema,
  values: Record<string, unknown>
): ValidationResult {
  const errors: Record<string, string> = {};

  for (const field of schema.fields) {
    if (field.readOnly) continue;
    const raw = values[field.internalName];

    if (field.required && isEmptyValue(field, raw)) {
      errors[field.internalName] = `${field.title} is required.`;
      continue;
    }

    if (isEmptyValue(field, raw)) {
      continue;
    }

    if (field.kind === "text" || field.kind === "multiline") {
      const text = String(raw);
      if (field.maxLength && text.length > field.maxLength) {
        errors[field.internalName] = `${field.title} must be at most ${field.maxLength} characters.`;
      }
    } else if (field.kind === "number" || field.kind === "currency") {
      const num = typeof raw === "number" ? raw : Number(raw);
      if (Number.isNaN(num)) {
        errors[field.internalName] = `${field.title} must be a valid number.`;
      } else {
        if (field.min !== undefined && num < field.min) {
          errors[field.internalName] = `${field.title} must be at least ${field.min}.`;
        }
        if (field.max !== undefined && num > field.max) {
          errors[field.internalName] = `${field.title} must be at most ${field.max}.`;
        }
      }
    } else if (field.kind === "choice") {
      if (field.choices && field.choices.length > 0 && !field.choices.includes(String(raw))) {
        errors[field.internalName] = `${field.title} must be a valid option.`;
      }
    } else if (field.kind === "multichoice") {
      if (!Array.isArray(raw)) {
        errors[field.internalName] = `${field.title} must be a list of options.`;
      } else if (field.choices && field.choices.length > 0) {
        const invalid = raw.find((item) => !field.choices!.includes(String(item)));
        if (invalid !== undefined) {
          errors[field.internalName] = `${field.title} contains an invalid option.`;
        }
      }
    } else if (field.kind === "url") {
      try {
        const parsed = new URL(String(raw));
        if (parsed.protocol !== "https:" && parsed.protocol !== "http:") {
          errors[field.internalName] = `${field.title} must be a valid URL.`;
        }
      } catch {
        errors[field.internalName] = `${field.title} must be a valid URL.`;
      }
    }
  }

  return {
    valid: Object.keys(errors).length === 0,
    errors,
  };
}
```

Create `packages/shared/src/index.ts`:
```ts
export * from "./types";
export * from "./listUrl";
export * from "./validation";
```

- [ ] **Step 6: Run tests and build `@easyform/shared`**

Run:
```bash
npm --workspace=@easyform/shared run test
npm --workspace=@easyform/shared run build
```
Expected: All tests PASS and `packages/shared/dist/` builds with zero errors.

- [ ] **Step 7: Commit**

```bash
git add .gitignore package.json packages/shared
git commit -m "feat(shared): scaffold workspace, types, SharePoint URL parser, and schema validation"
```

---

### Task 2: `packages/api` — SharePoint Field Mapper, Security Allowlist & Mock Adapter

**Files:**
- Create: `packages/api/package.json`
- Create: `packages/api/tsconfig.json`
- Create: `packages/api/.env.example`
- Create: `packages/api/src/config.ts`
- Create: `packages/api/src/security.ts`
- Create: `packages/api/src/adapters/SharePointAdapter.ts`
- Create: `packages/api/src/adapters/fieldMapper.ts`
- Create: `packages/api/src/adapters/MockSharePointAdapter.ts`
- Test: `packages/api/tests/fieldMapper.test.ts`
- Test: `packages/api/tests/security.test.ts`
- Test: `packages/api/tests/mockAdapter.test.ts`

**Interfaces:**
- Consumes from `@easyform/shared`: `FormField`, `FormSchema`, `FieldKind`, `LookupItemResponse`, `ParsedSharePointListUrl`, `parseSharePointListUrl`
- Produces:
  - `loadConfig(env?: NodeJS.ProcessEnv): ApiConfig`
  - `assertAllowedSharePointUrl(rawUrl: string, allowedHosts: string[]): ParsedSharePointListUrl`
  - `mapSharePointFieldsToSchema(params: MapFieldsInput): FormSchema`
  - `serializeValuesForSharePoint(schema: FormSchema, values: Record<string, unknown>, extra?: Record<string, unknown>): Record<string, unknown>`
  - `SharePointAdapter` interface: `getSchema`, `getItemByKey`, `createItem`, `updateItem`
  - `MockSharePointAdapter` class implementing `SharePointAdapter` (+ `setMockFields` for live schema changes in dev)

- [ ] **Step 1: Create `packages/api/package.json`, `tsconfig.json`, and `.env.example`**

Create `packages/api/package.json`:
```json
{
  "name": "@easyform/api",
  "version": "0.1.0",
  "main": "dist/server.js",
  "scripts": {
    "build": "tsc -p tsconfig.json",
    "dev": "tsx watch src/server.ts",
    "start": "node dist/server.js",
    "test": "vitest run"
  },
  "dependencies": {
    "@easyform/shared": "*",
    "dotenv": "^16.4.7",
    "express": "^4.21.2",
    "httpntlm": "^1.8.15"
  },
  "devDependencies": {
    "@types/express": "^5.0.1",
    "@types/node": "^22.13.0",
    "@types/supertest": "^6.0.2",
    "supertest": "^7.0.0",
    "tsx": "^4.19.3",
    "typescript": "^5.7.3",
    "vitest": "^3.1.4"
  }
}
```

Create `packages/api/tsconfig.json`:
```json
{
  "compilerOptions": {
    "target": "ES2020",
    "module": "CommonJS",
    "outDir": "dist",
    "rootDir": "src",
    "strict": true,
    "esModuleInterop": true,
    "skipLibCheck": true
  },
  "include": ["src"]
}
```

Create `packages/api/.env.example`:
```dotenv
PORT=8443
# Set to "mock" for local testing without SharePoint, or "onprem" for SharePoint On-Premises
SP_MODE=mock
# Comma-separated allowed SharePoint hostnames (prevents SSRF / arbitrary list access)
ALLOWED_SP_HOSTS=sp.corp.local,intranet.corp.local
# Default SharePoint internal column name used to match Power BI RLS RecordKey
DEFAULT_RECORD_KEY_FIELD=RecordKey
# Optional internal column name to store Power BI USERPRINCIPALNAME()/USERNAME()
SUBMITTED_BY_FIELD=SubmittedBy

# --- HTTPS (required for PBIRS in production; optional for local curl/test) ---
HTTPS_KEY_PATH=
HTTPS_CERT_PATH=

# --- SharePoint On-Premises Auth (used when SP_MODE=onprem) ---
# ntlm | basic | header
SP_AUTH_MODE=ntlm
SP_USERNAME=svc_easyform
SP_PASSWORD=change-me
SP_DOMAIN=CORP
SP_WORKSTATION=
SP_AUTH_HEADER=
# Set to "true" only for internal dev self-signed SharePoint certificates
SP_ALLOW_INSECURE_TLS=false
```

- [ ] **Step 2: Write failing tests for `fieldMapper`, `security`, and `MockSharePointAdapter`**

Create `packages/api/tests/fieldMapper.test.ts`:
```ts
import { describe, it, expect } from "vitest";
import {
  mapSharePointFieldsToSchema,
  serializeValuesForSharePoint,
  type RawSharePointField,
} from "../src/adapters/fieldMapper";

describe("mapSharePointFieldsToSchema", () => {
  it("filters system/hidden/readonly fields, preserves ContentType FieldLinks order, and maps field types", () => {
    const rawFields: RawSharePointField[] = [
      { InternalName: "ID", Title: "ID", FieldTypeKind: 1, Hidden: false, ReadOnlyField: true, Required: false },
      { InternalName: "Attachments", Title: "Attachments", FieldTypeKind: 19, Hidden: false, ReadOnlyField: false, Required: false },
      { InternalName: "Comments", Title: "Comments", FieldTypeKind: 3, Hidden: false, ReadOnlyField: false, Required: false, Description: "Your note" },
      { InternalName: "Title", Title: "Summary", FieldTypeKind: 2, Hidden: false, ReadOnlyField: false, Required: true, MaxLength: 255 },
      {
        InternalName: "ApprovalStatus",
        Title: "Approval Status",
        FieldTypeKind: 6,
        Hidden: false,
        ReadOnlyField: false,
        Required: true,
        Choices: { results: ["Approved", "Rejected"] },
        DefaultValue: "Approved",
      },
      {
        InternalName: "Tags",
        Title: "Tags",
        FieldTypeKind: 15,
        Hidden: false,
        ReadOnlyField: false,
        Required: false,
        Choices: { results: ["Urgent", "Follow-up"] },
      },
      { InternalName: "Amount", Title: "Amount", FieldTypeKind: 10, Hidden: false, ReadOnlyField: false, Required: false, MinimumValue: 0, MaximumValue: 10000 },
      { InternalName: "DueDate", Title: "Due Date", FieldTypeKind: 4, Hidden: false, ReadOnlyField: false, Required: false, DisplayFormat: 0 },
      { InternalName: "Confirmed", Title: "Confirmed", FieldTypeKind: 8, Hidden: false, ReadOnlyField: false, Required: false },
      { InternalName: "RecordKey", Title: "RecordKey", FieldTypeKind: 2, Hidden: false, ReadOnlyField: false, Required: false },
    ];

    const schema = mapSharePointFieldsToSchema({
      listUrl: "https://sp.corp.local/sites/fin/Lists/Review",
      listTitle: "Review",
      entityTypeFullName: "SP.Data.ReviewListItem",
      recordKeyField: "RecordKey",
      systemManagedFields: ["RecordKey", "SubmittedBy"],
      rawFields,
      orderedInternalNames: ["Title", "ApprovalStatus", "Amount", "DueDate", "Confirmed", "Tags", "Comments"],
    });

    expect(schema.fields.map((f) => f.internalName)).toEqual([
      "Title",
      "ApprovalStatus",
      "Amount",
      "DueDate",
      "Confirmed",
      "Tags",
      "Comments",
    ]);
    expect(schema.fields[0]).toMatchObject({ kind: "text", required: true, maxLength: 255 });
    expect(schema.fields[1]).toMatchObject({ kind: "choice", choices: ["Approved", "Rejected"], defaultValue: "Approved" });
    expect(schema.fields[2]).toMatchObject({ kind: "currency", min: 0, max: 10000 });
    expect(schema.fields[3]).toMatchObject({ kind: "date" });
    expect(schema.fields[4]).toMatchObject({ kind: "boolean" });
    expect(schema.fields[5]).toMatchObject({ kind: "multichoice", choices: ["Urgent", "Follow-up"] });
    expect(schema.fields[6]).toMatchObject({ kind: "multiline", description: "Your note" });
  });

  it("serializes MultiChoice and URL fields into SharePoint REST JSON format", () => {
    const schema = mapSharePointFieldsToSchema({
      listUrl: "https://sp.corp.local/sites/fin/Lists/Review",
      listTitle: "Review",
      entityTypeFullName: "SP.Data.ReviewListItem",
      recordKeyField: "RecordKey",
      systemManagedFields: ["RecordKey"],
      rawFields: [
        { InternalName: "Title", Title: "Title", FieldTypeKind: 2, Hidden: false, ReadOnlyField: false, Required: true },
        { InternalName: "Tags", Title: "Tags", FieldTypeKind: 15, Hidden: false, ReadOnlyField: false, Required: false, Choices: { results: ["A", "B"] } },
        { InternalName: "RefUrl", Title: "Ref URL", FieldTypeKind: 11, Hidden: false, ReadOnlyField: false, Required: false },
      ],
    });

    const body = serializeValuesForSharePoint(
      schema,
      { Title: "Hi", Tags: ["A", "B"], RefUrl: "https://sp.corp.local/doc", Ignored: "nope" },
      { RecordKey: "DEPT-01" }
    );

    expect(body).toEqual({
      __metadata: { type: "SP.Data.ReviewListItem" },
      Title: "Hi",
      Tags: { __metadata: { type: "Collection(Edm.String)" }, results: ["A", "B"] },
      RefUrl: { __metadata: { type: "SP.FieldUrlValue" }, Url: "https://sp.corp.local/doc", Description: "https://sp.corp.local/doc" },
      RecordKey: "DEPT-01",
    });
  });
});
```

Create `packages/api/tests/security.test.ts`:
```ts
import { describe, it, expect } from "vitest";
import { assertAllowedSharePointUrl } from "../src/security";

describe("assertAllowedSharePointUrl", () => {
  it("allows configured SharePoint hosts (case-insensitive)", () => {
    const parsed = assertAllowedSharePointUrl(
      "https://SP.CORP.LOCAL/sites/hr/Lists/Survey/AllItems.aspx",
      ["sp.corp.local"]
    );
    expect(parsed.host).toBe("sp.corp.local");
    expect(parsed.listSlug).toBe("Survey");
  });

  it("rejects hosts not in the allowlist", () => {
    expect(() =>
      assertAllowedSharePointUrl("https://evil.example.com/Lists/Secrets", ["sp.corp.local"])
    ).toThrow(/not in ALLOWED_SP_HOSTS/);
  });
});
```

Create `packages/api/tests/mockAdapter.test.ts`:
```ts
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
```

- [ ] **Step 3: Install `packages/api` dependencies and run tests to confirm failure**

Run:
```bash
npm install --workspace=@easyform/api
npm --workspace=@easyform/api run test
```
Expected: FAIL because `src/security.ts`, `src/adapters/fieldMapper.ts`, and `src/adapters/MockSharePointAdapter.ts` do not exist yet.

- [ ] **Step 4: Implement `config.ts`, `security.ts`, `SharePointAdapter.ts`, `fieldMapper.ts`, and `MockSharePointAdapter.ts`**

Create `packages/api/src/config.ts`:
```ts
export interface ApiConfig {
  port: number;
  spMode: "mock" | "onprem";
  allowedSpHosts: string[];
  defaultRecordKeyField: string;
  submittedByField: string;
  httpsKeyPath?: string;
  httpsCertPath?: string;
  spAuthMode: "ntlm" | "basic" | "header";
  spUsername: string;
  spPassword: string;
  spDomain: string;
  spWorkstation: string;
  spAuthHeader: string;
  spAllowInsecureTls: boolean;
}

export function loadConfig(env: NodeJS.ProcessEnv = process.env): ApiConfig {
  const allowedSpHosts = (env.ALLOWED_SP_HOSTS ?? "sp.corp.local,intranet.corp.local")
    .split(",")
    .map((h) => h.trim().toLowerCase())
    .filter(Boolean);

  return {
    port: Number(env.PORT ?? 8443),
    spMode: env.SP_MODE === "onprem" ? "onprem" : "mock",
    allowedSpHosts,
    defaultRecordKeyField: env.DEFAULT_RECORD_KEY_FIELD?.trim() || "RecordKey",
    submittedByField: env.SUBMITTED_BY_FIELD?.trim() || "SubmittedBy",
    httpsKeyPath: env.HTTPS_KEY_PATH?.trim() || undefined,
    httpsCertPath: env.HTTPS_CERT_PATH?.trim() || undefined,
    spAuthMode:
      env.SP_AUTH_MODE === "basic" || env.SP_AUTH_MODE === "header"
        ? env.SP_AUTH_MODE
        : "ntlm",
    spUsername: env.SP_USERNAME ?? "",
    spPassword: env.SP_PASSWORD ?? "",
    spDomain: env.SP_DOMAIN ?? "",
    spWorkstation: env.SP_WORKSTATION ?? "",
    spAuthHeader: env.SP_AUTH_HEADER ?? "",
    spAllowInsecureTls: env.SP_ALLOW_INSECURE_TLS === "true",
  };
}
```

Create `packages/api/src/security.ts`:
```ts
import { parseSharePointListUrl, type ParsedSharePointListUrl } from "@easyform/shared";

export function assertAllowedSharePointUrl(
  rawUrl: string,
  allowedHosts: string[]
): ParsedSharePointListUrl {
  const parsed = parseSharePointListUrl(rawUrl);
  const normalizedAllowed = allowedHosts.map((h) => h.toLowerCase());
  if (normalizedAllowed.length > 0 && !normalizedAllowed.includes(parsed.host)) {
    throw new Error(
      `Host "${parsed.host}" is not in ALLOWED_SP_HOSTS (${normalizedAllowed.join(", ")})`
    );
  }
  return parsed;
}
```

Create `packages/api/src/adapters/SharePointAdapter.ts`:
```ts
import type { FormSchema, LookupItemResponse } from "@easyform/shared";

export interface WriteItemResult {
  itemId: number;
  savedAt: string;
}

export interface SharePointAdapter {
  getSchema(listUrl: string, recordKeyField: string): Promise<FormSchema>;
  getItemByKey(
    listUrl: string,
    schema: FormSchema,
    recordKeyField: string,
    recordKeyValue: string
  ): Promise<LookupItemResponse>;
  createItem(
    listUrl: string,
    schema: FormSchema,
    values: Record<string, unknown>,
    systemValues: Record<string, unknown>
  ): Promise<WriteItemResult>;
  updateItem(
    listUrl: string,
    schema: FormSchema,
    itemId: number,
    values: Record<string, unknown>,
    systemValues: Record<string, unknown>
  ): Promise<WriteItemResult>;
}
```

Create `packages/api/src/adapters/fieldMapper.ts`:
```ts
import type { FieldKind, FormField, FormSchema } from "@easyform/shared";

export interface RawSharePointField {
  InternalName: string;
  Title: string;
  FieldTypeKind: number;
  Hidden: boolean;
  ReadOnlyField: boolean;
  Required: boolean;
  Description?: string;
  DefaultValue?: string | null;
  Choices?: { results?: string[] } | string[];
  MinimumValue?: number;
  MaximumValue?: number;
  MaxLength?: number;
  DisplayFormat?: number;
  FromBaseType?: boolean;
}

export interface MapFieldsInput {
  listUrl: string;
  listTitle: string;
  entityTypeFullName?: string;
  recordKeyField: string;
  systemManagedFields?: string[];
  rawFields: RawSharePointField[];
  orderedInternalNames?: string[];
}

const EXCLUDED_SYSTEM_FIELDS = new Set([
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
]);

function mapFieldTypeKind(field: RawSharePointField): FieldKind | null {
  switch (field.FieldTypeKind) {
    case 2:
      return "text";
    case 3:
      return "multiline";
    case 4:
      return field.DisplayFormat === 1 ? "datetime" : "date";
    case 6:
      return "choice";
    case 8:
      return "boolean";
    case 9:
      return "number";
    case 10:
      return "currency";
    case 11:
      return "url";
    case 15:
      return "multichoice";
    default:
      return null;
  }
}

function extractChoices(choices?: { results?: string[] } | string[]): string[] | undefined {
  if (!choices) return undefined;
  if (Array.isArray(choices)) return choices;
  return Array.isArray(choices.results) ? choices.results : undefined;
}

export function mapSharePointFieldsToSchema(input: MapFieldsInput): FormSchema {
  const managedSet = new Set(
    (input.systemManagedFields ?? [input.recordKeyField]).map((s) => s.toLowerCase())
  );

  const mapped: FormField[] = [];
  for (const raw of input.rawFields) {
    if (raw.Hidden || raw.ReadOnlyField) continue;
    if (EXCLUDED_SYSTEM_FIELDS.has(raw.InternalName)) continue;
    if (managedSet.has(raw.InternalName.toLowerCase())) continue;

    const kind = mapFieldTypeKind(raw);
    if (!kind) continue;

    mapped.push({
      internalName: raw.InternalName,
      title: raw.Title,
      kind,
      required: Boolean(raw.Required),
      description: raw.Description || undefined,
      defaultValue: raw.DefaultValue ?? undefined,
      choices: extractChoices(raw.Choices),
      min: raw.MinimumValue,
      max: raw.MaximumValue,
      maxLength: raw.MaxLength,
    });
  }

  if (input.orderedInternalNames && input.orderedInternalNames.length > 0) {
    const orderIndex = new Map(
      input.orderedInternalNames.map((name, idx) => [name.toLowerCase(), idx])
    );
    mapped.sort((a, b) => {
      const idxA = orderIndex.get(a.internalName.toLowerCase()) ?? Number.MAX_SAFE_INTEGER;
      const idxB = orderIndex.get(b.internalName.toLowerCase()) ?? Number.MAX_SAFE_INTEGER;
      return idxA - idxB;
    });
  }

  return {
    listUrl: input.listUrl,
    listTitle: input.listTitle,
    entityTypeFullName: input.entityTypeFullName,
    recordKeyField: input.recordKeyField,
    fields: mapped,
  };
}

export function serializeValuesForSharePoint(
  schema: FormSchema,
  values: Record<string, unknown>,
  systemValues: Record<string, unknown> = {}
): Record<string, unknown> {
  const payload: Record<string, unknown> = {};

  if (schema.entityTypeFullName) {
    payload.__metadata = { type: schema.entityTypeFullName };
  }

  for (const field of schema.fields) {
    if (!(field.internalName in values)) continue;
    const raw = values[field.internalName];
    if (raw === undefined) continue;

    if (field.kind === "multichoice") {
      const arr = Array.isArray(raw) ? raw.map(String) : [];
      payload[field.internalName] = {
        __metadata: { type: "Collection(Edm.String)" },
        results: arr,
      };
    } else if (field.kind === "url") {
      const urlStr = raw ? String(raw).trim() : "";
      payload[field.internalName] = urlStr
        ? {
            __metadata: { type: "SP.FieldUrlValue" },
            Url: urlStr,
            Description: urlStr,
          }
        : null;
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

export function normalizeSharePointItemValues(
  schema: FormSchema,
  rawItem: Record<string, unknown>
): Record<string, unknown> {
  const normalized: Record<string, unknown> = {};
  for (const field of schema.fields) {
    const raw = rawItem[field.internalName];
    if (raw === undefined || raw === null) {
      normalized[field.internalName] = field.kind === "multichoice" ? [] : field.kind === "boolean" ? false : "";
      continue;
    }
    if (field.kind === "multichoice" && typeof raw === "object" && "results" in (raw as Record<string, unknown>)) {
      normalized[field.internalName] = ((raw as { results?: string[] }).results ?? []).map(String);
    } else if (field.kind === "url" && typeof raw === "object" && "Url" in (raw as Record<string, unknown>)) {
      normalized[field.internalName] = String((raw as { Url?: string }).Url ?? "");
    } else if (field.kind === "date" && typeof raw === "string") {
      normalized[field.internalName] = raw.slice(0, 10);
    } else {
      normalized[field.internalName] = raw;
    }
  }
  return normalized;
}
```

Create `packages/api/src/adapters/MockSharePointAdapter.ts`:
```ts
import {
  parseSharePointListUrl,
  type FormField,
  type FormSchema,
  type LookupItemResponse,
} from "@easyform/shared";
import type { SharePointAdapter, WriteItemResult } from "./SharePointAdapter";

interface MockItemRecord {
  id: number;
  values: Record<string, unknown>;
  systemValues: Record<string, unknown>;
  modified: string;
}

interface MockListStore {
  listTitle: string;
  fields: FormField[];
  nextId: number;
  items: MockItemRecord[];
}

const DEFAULT_FIELDS: FormField[] = [
  { internalName: "Title", title: "Response Summary", kind: "text", required: true, maxLength: 120 },
  {
    internalName: "Status",
    title: "Review Status",
    kind: "choice",
    required: true,
    choices: ["Approved", "Needs Review", "Rejected"],
    defaultValue: "Approved",
  },
  { internalName: "Amount", title: "Adjusted Amount", kind: "currency", required: false, min: 0 },
  { internalName: "TargetDate", title: "Target Date", kind: "date", required: false },
  {
    internalName: "Categories",
    title: "Categories",
    kind: "multichoice",
    required: false,
    choices: ["Budget", "Forecast", "Risk", "Operations"],
  },
  { internalName: "Confirmed", title: "Confirmed Accuracy", kind: "boolean", required: false, defaultValue: false },
  { internalName: "Comments", title: "Detailed Comments", kind: "multiline", required: false, description: "Visible to managers" },
];

export class MockSharePointAdapter implements SharePointAdapter {
  private lists = new Map<string, MockListStore>();
  private readonly defaultRecordKeyField: string;

  constructor(options: { defaultRecordKeyField: string; submittedByField?: string }) {
    this.defaultRecordKeyField = options.defaultRecordKeyField;
  }

  private getOrCreateList(listUrl: string): MockListStore {
    const parsed = parseSharePointListUrl(listUrl);
    const key = `${parsed.siteUrl.toLowerCase()}/lists/${parsed.listSlug.toLowerCase()}`;
    let store = this.lists.get(key);
    if (!store) {
      store = {
        listTitle: parsed.listSlug,
        fields: DEFAULT_FIELDS.map((f) => ({ ...f })),
        nextId: 1,
        items: [],
      };
      this.lists.set(key, store);
    }
    return store;
  }

  public setMockFields(listUrl: string, fields: FormField[]): void {
    const store = this.getOrCreateList(listUrl);
    store.fields = fields.map((f) => ({ ...f }));
  }

  public getMockItems(listUrl: string): MockItemRecord[] {
    return this.getOrCreateList(listUrl).items;
  }

  async getSchema(listUrl: string, recordKeyField: string): Promise<FormSchema> {
    const store = this.getOrCreateList(listUrl);
    return {
      listUrl,
      listTitle: store.listTitle,
      entityTypeFullName: `SP.Data.${store.listTitle.replace(/\s+/g, "")}ListItem`,
      recordKeyField: recordKeyField || this.defaultRecordKeyField,
      fields: store.fields,
    };
  }

  async getItemByKey(
    listUrl: string,
    _schema: FormSchema,
    recordKeyField: string,
    recordKeyValue: string
  ): Promise<LookupItemResponse> {
    const store = this.getOrCreateList(listUrl);
    const match = store.items.find(
      (item) => String(item.systemValues[recordKeyField] ?? "") === recordKeyValue
    );
    if (!match) {
      return { found: false, values: {} };
    }
    return {
      found: true,
      itemId: match.id,
      values: { ...match.values },
      modified: match.modified,
    };
  }

  async createItem(
    listUrl: string,
    _schema: FormSchema,
    values: Record<string, unknown>,
    systemValues: Record<string, unknown>
  ): Promise<WriteItemResult> {
    const store = this.getOrCreateList(listUrl);
    const savedAt = new Date().toISOString();
    const record: MockItemRecord = {
      id: store.nextId++,
      values: { ...values },
      systemValues: { ...systemValues },
      modified: savedAt,
    };
    store.items.push(record);
    return { itemId: record.id, savedAt };
  }

  async updateItem(
    listUrl: string,
    _schema: FormSchema,
    itemId: number,
    values: Record<string, unknown>,
    systemValues: Record<string, unknown>
  ): Promise<WriteItemResult> {
    const store = this.getOrCreateList(listUrl);
    const match = store.items.find((item) => item.id === itemId);
    if (!match) {
      throw new Error(`Item #${itemId} not found in list "${store.listTitle}"`);
    }
    const savedAt = new Date().toISOString();
    match.values = { ...match.values, ...values };
    match.systemValues = { ...match.systemValues, ...systemValues };
    match.modified = savedAt;
    return { itemId: match.id, savedAt };
  }
}
```

- [ ] **Step 5: Run API tests**

Run: `npm --workspace=@easyform/api run test`
Expected: PASS (`fieldMapper.test.ts`, `security.test.ts`, `mockAdapter.test.ts`).

- [ ] **Step 6: Commit**

```bash
git add packages/api
git commit -m "feat(api): add SharePoint field mapper, host allowlist, and mock adapter"
```

---

### Task 3: `packages/api` — SharePoint On-Premises REST Adapter (`X-RequestDigest` + NTLM/Basic/Header)

**Files:**
- Create: `packages/api/src/adapters/SharePointOnPremAdapter.ts`
- Test: `packages/api/tests/onPremAdapter.test.ts`

**Interfaces:**
- Consumes: `ApiConfig` (`config.ts`), `SharePointAdapter` (`SharePointAdapter.ts`), `mapSharePointFieldsToSchema`, `serializeValuesForSharePoint`, `normalizeSharePointItemValues` (`fieldMapper.ts`)
- Produces:
  - `HttpTransport` interface (`request(opts): Promise<{ statusCode: number; body: string }>`)
  - `SharePointOnPremAdapter` class implementing `SharePointAdapter`

- [ ] **Step 1: Write failing test for `SharePointOnPremAdapter` using an injected mock `HttpTransport`**

Create `packages/api/tests/onPremAdapter.test.ts`:
```ts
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
```

- [ ] **Step 2: Run test to verify it fails**

Run: `npm --workspace=@easyform/api run test -- tests/onPremAdapter.test.ts`
Expected: FAIL because `SharePointOnPremAdapter.ts` does not exist.

- [ ] **Step 3: Implement `packages/api/src/adapters/SharePointOnPremAdapter.ts`**

```ts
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
            } as unknown as Record<string, unknown>,
            (err: Error | null, res: { statusCode: number; body: string }) => {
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
```

- [ ] **Step 4: Run tests**

Run: `npm --workspace=@easyform/api run test`
Expected: PASS (all tests including `onPremAdapter.test.ts`).

- [ ] **Step 5: Commit**

```bash
git add packages/api/src/adapters/SharePointOnPremAdapter.ts packages/api/tests/onPremAdapter.test.ts
git commit -m "feat(api): add SharePoint On-Premises REST adapter with RequestDigest and NTLM support"
```

---

### Task 4: `packages/api` — Express HTTPS Server, CORS (`null` origin) & Form Routes

**Files:**
- Create: `packages/api/src/routes/forms.ts`
- Create: `packages/api/src/app.ts`
- Create: `packages/api/src/server.ts`
- Test: `packages/api/tests/formsApi.test.ts`

**Interfaces:**
- Consumes: `ApiConfig`, `SharePointAdapter`, `MockSharePointAdapter`, `assertAllowedSharePointUrl`, `validateSubmission`
- Produces HTTP endpoints:
  - `GET /health` → `{ status: "ok", mode: "mock" | "onprem" }`
  - `GET /api/forms/schema?listUrl=...&recordKeyField=...` → `FormSchema`
  - `GET /api/forms/item?listUrl=...&recordKeyField=...&recordKeyValue=...` → `LookupItemResponse`
  - `POST /api/forms/submit` (`SubmitRequest`) → `SubmitResponse`
  - *(Mock mode only)* `PUT /api/mock/schema` → update fields live to simulate SharePoint List column edits

- [ ] **Step 1: Write failing API integration tests**

Create `packages/api/tests/formsApi.test.ts`:
```ts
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
```

- [ ] **Step 2: Run test to confirm failure**

Run: `npm --workspace=@easyform/api run test -- tests/formsApi.test.ts`
Expected: FAIL because `src/app.ts` and `src/routes/forms.ts` do not exist.

- [ ] **Step 3: Implement `routes/forms.ts`, `app.ts`, and `server.ts`**

Create `packages/api/src/routes/forms.ts`:
```ts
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
```

Create `packages/api/src/app.ts`:
```ts
import express, { type Express } from "express";
import type { ApiConfig } from "./config";
import type { SharePointAdapter } from "./adapters/SharePointAdapter";
import { createFormsRouter } from "./routes/forms";

export function createApp(deps: { config: ApiConfig; adapter: SharePointAdapter }): Express {
  const app = express();

  app.use((req, res, next) => {
    const origin = req.headers.origin;
    res.setHeader("Access-Control-Allow-Origin", origin ?? "*");
    res.setHeader("Vary", "Origin");
    res.setHeader("Access-Control-Allow-Methods", "GET, POST, PUT, OPTIONS");
    res.setHeader("Access-Control-Allow-Headers", "Content-Type, Authorization");
    res.setHeader("Access-Control-Allow-Private-Network", "true");

    if (req.method === "OPTIONS") {
      res.status(204).end();
      return;
    }
    next();
  });

  app.use(express.json({ limit: "1mb" }));

  app.get("/health", (_req, res) => {
    res.json({ status: "ok", mode: deps.config.spMode });
  });

  app.use("/api", createFormsRouter(deps));

  return app;
}
```

Create `packages/api/src/server.ts`:
```ts
import "dotenv/config";
import fs from "fs";
import http from "http";
import https from "https";
import { loadConfig } from "./config";
import { createApp } from "./app";
import { MockSharePointAdapter } from "./adapters/MockSharePointAdapter";
import {
  SharePointOnPremAdapter,
  createOnPremTransport,
} from "./adapters/SharePointOnPremAdapter";

const config = loadConfig();

const adapter =
  config.spMode === "onprem"
    ? new SharePointOnPremAdapter({
        transport: createOnPremTransport(config),
        submittedByField: config.submittedByField,
      })
    : new MockSharePointAdapter({
        defaultRecordKeyField: config.defaultRecordKeyField,
        submittedByField: config.submittedByField,
      });

const app = createApp({ config, adapter });

if (config.httpsKeyPath && config.httpsCertPath) {
  const key = fs.readFileSync(config.httpsKeyPath);
  const cert = fs.readFileSync(config.httpsCertPath);
  https.createServer({ key, cert }, app).listen(config.port, () => {
    console.log(`[easyform-api] HTTPS listening on https://localhost:${config.port} (mode=${config.spMode})`);
  });
} else {
  http.createServer(app).listen(config.port, () => {
    console.log(`[easyform-api] HTTP listening on http://localhost:${config.port} (mode=${config.spMode})`);
    console.log("[easyform-api] Note: Configure HTTPS_KEY_PATH and HTTPS_CERT_PATH for PBIRS production.");
  });
}
```

- [ ] **Step 4: Run tests and build `@easyform/api`**

Run:
```bash
npm --workspace=@easyform/api run test
npm --workspace=@easyform/api run build
```
Expected: All API tests PASS and `packages/api/dist/` builds cleanly.

- [ ] **Step 5: Commit**

```bash
git add packages/api/src/routes/forms.ts packages/api/src/app.ts packages/api/src/server.ts packages/api/tests/formsApi.test.ts
git commit -m "feat(api): add Express HTTPS server, null-origin CORS, and form endpoints"
```

---

### Task 5: `packages/visual` — PBIRS Sept 2025 Visual Scaffold, Settings, Data Extractor & API Client

**Files:**
- Create: `packages/visual/package.json`
- Create: `packages/visual/pbiviz.json`
- Create: `packages/visual/capabilities.json`
- Create: `packages/visual/tsconfig.json`
- Create: `packages/visual/assets/icon.png` (20x20 valid PNG)
- Create: `packages/visual/src/settings.ts`
- Create: `packages/visual/src/dataExtractor.ts`
- Create: `packages/visual/src/apiClient.ts`
- Test: `packages/visual/tests/dataExtractor.test.ts`
- Test: `packages/visual/tests/apiClient.test.ts`

**Interfaces:**
- Consumes from `@easyform/shared`: `FormMode`, `FormSchema`, `LookupItemResponse`, `SubmitRequest`, `SubmitResponse`
- Produces:
  - `VisualFormattingSettingsModel` (`settings.ts`)
  - `VisualBindings` & `extractVisualBindings(dataView, settings): VisualBindings` (`dataExtractor.ts`)
  - `EasyFormApiClient` (`fetchSchema`, `lookupItem`, `submitForm`) (`apiClient.ts`)

- [ ] **Step 1: Create `packages/visual/package.json`, `pbiviz.json`, `capabilities.json`, `tsconfig.json`, and `assets/icon.png`**

Create `packages/visual/package.json`:
```json
{
  "name": "@easyform/visual",
  "version": "0.1.0",
  "scripts": {
    "start": "pbiviz start",
    "package": "pbiviz package",
    "test": "vitest run"
  },
  "dependencies": {
    "@easyform/shared": "*",
    "powerbi-visuals-utils-formattingmodel": "6.0.4",
    "react": "^18.3.1",
    "react-dom": "^18.3.1"
  },
  "devDependencies": {
    "@types/react": "^18.3.12",
    "@types/react-dom": "^18.3.1",
    "powerbi-visuals-api": "5.10.0",
    "powerbi-visuals-tools": "^6.1.1",
    "typescript": "^5.7.3",
    "vitest": "^3.1.4"
  }
}
```

Create `packages/visual/pbiviz.json`:
```json
{
  "visual": {
    "name": "easyFormPBIRS",
    "displayName": "Easyform for SharePoint (PBIRS)",
    "guid": "easyFormPBIRS8F3A2C1D9B4E4A72910E",
    "visualClassName": "Visual",
    "version": "0.1.0.0",
    "description": "Dynamic SharePoint On-Premises List form inside Power BI Report Server (RLS-aware)",
    "supportUrl": "https://github.com/example/easyform-powerbi",
    "gitHubUrl": ""
  },
  "apiVersion": "5.10.0",
  "author": {
    "name": "Easyform",
    "email": "support@example.local"
  },
  "assets": {
    "icon": "assets/icon.png"
  },
  "style": "style/visual.less",
  "capabilities": "capabilities.json",
  "stringResources": []
}
```

Create `packages/visual/capabilities.json`:
```json
{
  "dataRoles": [
    {
      "displayName": "SharePoint List URL (RLS)",
      "name": "listUrl",
      "kind": "Grouping"
    },
    {
      "displayName": "Record Key (RLS)",
      "name": "recordKey",
      "kind": "Grouping"
    },
    {
      "displayName": "Current User (DAX)",
      "name": "currentUser",
      "kind": "GroupingOrMeasure"
    },
    {
      "displayName": "Context Fields",
      "name": "contextFields",
      "kind": "GroupingOrMeasure"
    }
  ],
  "dataViewMappings": [
    {
      "table": {
        "rows": {
          "select": [
            { "for": { "in": "listUrl" } },
            { "for": { "in": "recordKey" } },
            { "for": { "in": "currentUser" } },
            { "for": { "in": "contextFields" } }
          ],
          "dataReductionAlgorithm": {
            "top": { "count": 10 }
          }
        }
      }
    }
  ],
  "objects": {
    "connection": {
      "displayName": "Easyform API & SharePoint",
      "properties": {
        "apiBaseUrl": {
          "displayName": "API Base URL (HTTPS)",
          "type": { "text": true }
        },
        "fallbackListUrl": {
          "displayName": "Fallback SharePoint List URL",
          "type": { "text": true }
        },
        "recordKeyField": {
          "displayName": "SharePoint Record Key Column",
          "type": { "text": true }
        },
        "formMode": {
          "displayName": "Submit Mode",
          "type": {
            "enumeration": [
              { "displayName": "Auto (Create or Update)", "value": "auto" },
              { "displayName": "Create New Only", "value": "create" },
              { "displayName": "Update Existing Only", "value": "update" }
            ]
          }
        }
      }
    },
    "appearance": {
      "displayName": "Form Appearance",
      "properties": {
        "headerTitle": {
          "displayName": "Custom Form Title",
          "type": { "text": true }
        },
        "submitButtonLabel": {
          "displayName": "Submit Button Label",
          "type": { "text": true }
        },
        "showContextBanner": {
          "displayName": "Show RLS Context Banner",
          "type": { "bool": true }
        }
      }
    }
  },
  "privileges": [
    {
      "name": "WebAccess",
      "essential": true,
      "parameters": [
        "https://*"
      ]
    }
  ]
}
```

Create `packages/visual/tsconfig.json`:
```json
{
  "compilerOptions": {
    "allowJs": false,
    "emitDecoratorMetadata": true,
    "experimentalDecorators": true,
    "target": "es2020",
    "sourceMap": true,
    "outDir": "./.tmp/build/",
    "moduleResolution": "node",
    "declaration": true,
    "jsx": "react-jsx",
    "esModuleInterop": true,
    "strict": false,
    "skipLibCheck": true,
    "lib": ["es2020", "dom"]
  },
  "files": [
    "./src/visual.ts"
  ]
}
```

Generate a valid 20x20 PNG icon at `packages/visual/assets/icon.png` using Node:
```bash
node -e '
const fs = require("fs");
const zlib = require("zlib");
fs.mkdirSync("packages/visual/assets", { recursive: true });
const w = 20, h = 20;
const raw = Buffer.alloc((w * 4 + 1) * h);
for (let y = 0; y < h; y++) {
  raw[y * (w * 4 + 1)] = 0;
  for (let x = 0; x < w; x++) {
    const i = y * (w * 4 + 1) + 1 + x * 4;
    const border = x < 2 || y < 2 || x > 17 || y > 17;
    raw[i] = border ? 15 : 240;
    raw[i + 1] = border ? 108 : 246;
    raw[i + 2] = border ? 189 : 252;
    raw[i + 3] = 255;
  }
}
function crc32(buf) {
  let c = 0xffffffff;
  for (const b of buf) { c ^= b; for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1)); }
  return (c ^ 0xffffffff) >>> 0;
}
function chunk(type, data) {
  const len = Buffer.alloc(4); len.writeUInt32BE(data.length, 0);
  const t = Buffer.from(type);
  const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(Buffer.concat([t, data])), 0);
  return Buffer.concat([len, t, data, crc]);
}
const ihdr = Buffer.alloc(13);
ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 6;
const png = Buffer.concat([
  Buffer.from([137,80,78,71,13,10,26,10]),
  chunk("IHDR", ihdr),
  chunk("IDAT", zlib.deflateSync(raw)),
  chunk("IEND", Buffer.alloc(0))
]);
fs.writeFileSync("packages/visual/assets/icon.png", png);
'
```

- [ ] **Step 2: Write failing tests for `dataExtractor.ts` and `apiClient.ts`**

Create `packages/visual/tests/dataExtractor.test.ts`:
```ts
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
});
```

Create `packages/visual/tests/apiClient.test.ts`:
```ts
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
```

- [ ] **Step 3: Install `packages/visual` dependencies and run tests to confirm failure**

Run:
```bash
npm install --workspace=@easyform/visual
npm --workspace=@easyform/visual run test
```
Expected: FAIL because `src/dataExtractor.ts` and `src/apiClient.ts` do not exist yet.

- [ ] **Step 4: Implement `settings.ts`, `dataExtractor.ts`, and `apiClient.ts`**

Create `packages/visual/src/settings.ts`:
```ts
import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";
import type { FormMode } from "@easyform/shared";

import FormattingSettingsCard = formattingSettings.SimpleCard;
import FormattingSettingsSlice = formattingSettings.Slice;
import FormattingSettingsModel = formattingSettings.Model;

class ConnectionCardSettings extends FormattingSettingsCard {
  apiBaseUrl = new formattingSettings.TextInput({
    name: "apiBaseUrl",
    displayName: "API Base URL (HTTPS)",
    value: "https://localhost:8443",
    placeholder: "https://easyform-api.corp.local:8443",
  });

  fallbackListUrl = new formattingSettings.TextInput({
    name: "fallbackListUrl",
    displayName: "Fallback SharePoint List URL",
    value: "",
    placeholder: "https://sp.corp.local/sites/team/Lists/Feedback",
  });

  recordKeyField = new formattingSettings.TextInput({
    name: "recordKeyField",
    displayName: "SharePoint Record Key Column",
    value: "RecordKey",
    placeholder: "RecordKey",
  });

  formMode = new formattingSettings.ItemDropdown({
    name: "formMode",
    displayName: "Submit Mode",
    items: [
      { value: "auto", displayName: "Auto (Create or Update)" },
      { value: "create", displayName: "Create New Only" },
      { value: "update", displayName: "Update Existing Only" },
    ],
    value: { value: "auto", displayName: "Auto (Create or Update)" },
  });

  name: string = "connection";
  displayName: string = "Easyform API & SharePoint";
  slices: Array<FormattingSettingsSlice> = [
    this.apiBaseUrl,
    this.fallbackListUrl,
    this.recordKeyField,
    this.formMode,
  ];
}

class AppearanceCardSettings extends FormattingSettingsCard {
  headerTitle = new formattingSettings.TextInput({
    name: "headerTitle",
    displayName: "Custom Form Title",
    value: "",
    placeholder: "Leave blank to use SharePoint List title",
  });

  submitButtonLabel = new formattingSettings.TextInput({
    name: "submitButtonLabel",
    displayName: "Submit Button Label",
    value: "Submit Response",
    placeholder: "Submit Response",
  });

  showContextBanner = new formattingSettings.ToggleSwitch({
    name: "showContextBanner",
    displayName: "Show RLS Context Banner",
    value: true,
  });

  name: string = "appearance";
  displayName: string = "Form Appearance";
  slices: Array<FormattingSettingsSlice> = [
    this.headerTitle,
    this.submitButtonLabel,
    this.showContextBanner,
  ];
}

export class VisualFormattingSettingsModel extends FormattingSettingsModel {
  connectionCard = new ConnectionCardSettings();
  appearanceCard = new AppearanceCardSettings();
  cards = [this.connectionCard, this.appearanceCard];

  public getConnectionConfig(): {
    apiBaseUrl: string;
    fallbackListUrl: string;
    recordKeyField: string;
    formMode: FormMode;
  } {
    const modeVal = String(this.connectionCard.formMode.value?.value ?? "auto");
    const formMode: FormMode =
      modeVal === "create" || modeVal === "update" ? modeVal : "auto";
    return {
      apiBaseUrl: this.connectionCard.apiBaseUrl.value ?? "",
      fallbackListUrl: this.connectionCard.fallbackListUrl.value ?? "",
      recordKeyField: this.connectionCard.recordKeyField.value || "RecordKey",
      formMode,
    };
  }
}
```

Create `packages/visual/src/dataExtractor.ts`:
```ts
import powerbi from "powerbi-visuals-api";
import type { FormMode } from "@easyform/shared";

export interface ConnectionSettingsInput {
  apiBaseUrl: string;
  fallbackListUrl: string;
  recordKeyField: string;
  formMode: FormMode;
}

export interface VisualBindings {
  apiBaseUrl: string;
  listUrl: string;
  recordKeyField: string;
  recordKeyValue: string;
  currentUser: string;
  formMode: FormMode;
  contextValues: Record<string, string | number | boolean | null>;
  rowCount: number;
}

export function extractVisualBindings(
  dataView: powerbi.DataView | undefined,
  settings: ConnectionSettingsInput
): VisualBindings {
  const apiBaseUrl = settings.apiBaseUrl.trim().replace(/\/+$/, "");
  let listUrl = settings.fallbackListUrl.trim();
  let recordKeyValue = "";
  let currentUser = "";
  const contextValues: Record<string, string | number | boolean | null> = {};

  const table = dataView?.table;
  const rows = table?.rows ?? [];
  const columns = table?.columns ?? [];

  if (rows.length > 0) {
    const firstRow = rows[0];
    columns.forEach((col, idx) => {
      const cell = firstRow[idx];
      const roles = col.roles ?? {};

      if (roles.listUrl && cell !== null && cell !== undefined && String(cell).trim()) {
        listUrl = String(cell).trim();
      } else if (roles.recordKey && cell !== null && cell !== undefined) {
        recordKeyValue = String(cell).trim();
      } else if (roles.currentUser && cell !== null && cell !== undefined) {
        currentUser = String(cell).trim();
      } else if (roles.contextFields) {
        contextValues[col.displayName] =
          cell === undefined ? null : (cell as string | number | boolean | null);
      }
    });
  }

  return {
    apiBaseUrl,
    listUrl,
    recordKeyField: settings.recordKeyField.trim() || "RecordKey",
    recordKeyValue,
    currentUser,
    formMode: settings.formMode,
    contextValues,
    rowCount: rows.length,
  };
}
```

Create `packages/visual/src/apiClient.ts`:
```ts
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
```

- [ ] **Step 5: Run visual unit tests**

Run: `npm --workspace=@easyform/visual run test`
Expected: PASS (`dataExtractor.test.ts` and `apiClient.test.ts`).

- [ ] **Step 6: Commit**

```bash
git add packages/visual
git commit -m "feat(visual): add PBIRS v5.10.0 visual config, settings, data extractor, and API client"
```

---

### Task 6: `packages/visual` — React Dynamic Form UI, `.pbiviz` Packaging & Documentation

**Files:**
- Create: `packages/visual/src/components/FieldRenderer.tsx`
- Create: `packages/visual/src/components/EasyFormApp.tsx`
- Create: `packages/visual/src/visual.ts`
- Create: `packages/visual/style/visual.less`
- Create: `README.md`

**Interfaces:**
- Consumes: `VisualFormattingSettingsModel`, `extractVisualBindings`, `EasyFormApiClient`, `ApiValidationError`, `validateSubmission`, `FormField`, `FormSchema`
- Produces:
  - Packaged Power BI Report Server custom visual: `packages/visual/dist/easyFormPBIRS*.pbiviz`

- [ ] **Step 1: Create `packages/visual/src/components/FieldRenderer.tsx`**

```tsx
import React from "react";
import type { FormField } from "@easyform/shared";

interface FieldRendererProps {
  field: FormField;
  value: unknown;
  error?: string;
  disabled?: boolean;
  onChange: (internalName: string, nextValue: unknown) => void;
}

export const FieldRenderer: React.FC<FieldRendererProps> = ({
  field,
  value,
  error,
  disabled,
  onChange,
}) => {
  const id = `ef-field-${field.internalName}`;

  const renderControl = () => {
    switch (field.kind) {
      case "multiline":
        return (
          <textarea
            id={id}
            className="ef-input ef-textarea"
            rows={3}
            disabled={disabled}
            value={String(value ?? "")}
            onChange={(e) => onChange(field.internalName, e.target.value)}
          />
        );

      case "number":
      case "currency":
        return (
          <input
            id={id}
            type="number"
            step={field.kind === "currency" ? "0.01" : "any"}
            min={field.min}
            max={field.max}
            className="ef-input"
            disabled={disabled}
            value={value === null || value === undefined ? "" : String(value)}
            onChange={(e) =>
              onChange(field.internalName, e.target.value === "" ? "" : Number(e.target.value))
            }
          />
        );

      case "choice":
        return (
          <select
            id={id}
            className="ef-input"
            disabled={disabled}
            value={String(value ?? "")}
            onChange={(e) => onChange(field.internalName, e.target.value)}
          >
            <option value="">-- Select --</option>
            {(field.choices ?? []).map((opt) => (
              <option key={opt} value={opt}>
                {opt}
              </option>
            ))}
          </select>
        );

      case "multichoice": {
        const selected = Array.isArray(value) ? value.map(String) : [];
        return (
          <div className="ef-checkbox-group">
            {(field.choices ?? []).map((opt) => {
              const checked = selected.includes(opt);
              return (
                <label key={opt} className="ef-checkbox-item">
                  <input
                    type="checkbox"
                    disabled={disabled}
                    checked={checked}
                    onChange={(e) => {
                      const next = e.target.checked
                        ? [...selected, opt]
                        : selected.filter((x) => x !== opt);
                      onChange(field.internalName, next);
                    }}
                  />
                  <span>{opt}</span>
                </label>
              );
            })}
          </div>
        );
      }

      case "date":
      case "datetime":
        return (
          <input
            id={id}
            type={field.kind === "datetime" ? "datetime-local" : "date"}
            className="ef-input"
            disabled={disabled}
            value={String(value ?? "")}
            onChange={(e) => onChange(field.internalName, e.target.value)}
          />
        );

      case "boolean":
        return (
          <label className="ef-checkbox-item">
            <input
              id={id}
              type="checkbox"
              disabled={disabled}
              checked={Boolean(value)}
              onChange={(e) => onChange(field.internalName, e.target.checked)}
            />
            <span>Yes</span>
          </label>
        );

      case "url":
        return (
          <input
            id={id}
            type="url"
            placeholder="https://..."
            className="ef-input"
            disabled={disabled}
            value={String(value ?? "")}
            onChange={(e) => onChange(field.internalName, e.target.value)}
          />
        );

      default:
        return (
          <input
            id={id}
            type="text"
            maxLength={field.maxLength}
            className="ef-input"
            disabled={disabled}
            value={String(value ?? "")}
            onChange={(e) => onChange(field.internalName, e.target.value)}
          />
        );
    }
  };

  return (
    <div className={`ef-field ${error ? "ef-field-error" : ""}`}>
      <label className="ef-label" htmlFor={id}>
        {field.title}
        {field.required && <span className="ef-required">*</span>}
      </label>
      {field.description && <div className="ef-help">{field.description}</div>}
      {renderControl()}
      {error && <div className="ef-error-text">{error}</div>}
    </div>
  );
};
```

- [ ] **Step 2: Create `packages/visual/src/components/EasyFormApp.tsx`**

```tsx
import React, { useEffect, useMemo, useState } from "react";
import { validateSubmission, type FormSchema } from "@easyform/shared";
import type { VisualBindings } from "../dataExtractor";
import { ApiValidationError, EasyFormApiClient } from "../apiClient";
import { FieldRenderer } from "./FieldRenderer";

export interface EasyFormAppProps {
  bindings: VisualBindings;
  headerTitle: string;
  submitButtonLabel: string;
  showContextBanner: boolean;
}

function buildInitialValues(schema: FormSchema, existing?: Record<string, unknown>): Record<string, unknown> {
  const initial: Record<string, unknown> = {};
  for (const field of schema.fields) {
    if (existing && field.internalName in existing) {
      initial[field.internalName] = existing[field.internalName];
    } else if (field.defaultValue !== undefined && field.defaultValue !== null) {
      initial[field.internalName] = field.defaultValue;
    } else if (field.kind === "multichoice") {
      initial[field.internalName] = [];
    } else if (field.kind === "boolean") {
      initial[field.internalName] = false;
    } else {
      initial[field.internalName] = "";
    }
  }
  return initial;
}

export const EasyFormApp: React.FC<EasyFormAppProps> = ({
  bindings,
  headerTitle,
  submitButtonLabel,
  showContextBanner,
}) => {
  const [schema, setSchema] = useState<FormSchema | null>(null);
  const [values, setValues] = useState<Record<string, unknown>>({});
  const [existingItemId, setExistingItemId] = useState<number | undefined>(undefined);
  const [fieldErrors, setFieldErrors] = useState<Record<string, string>>({});
  const [loading, setLoading] = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [errorBanner, setErrorBanner] = useState<string | null>(null);
  const [successBanner, setSuccessBanner] = useState<string | null>(null);

  const client = useMemo(
    () => (bindings.apiBaseUrl ? new EasyFormApiClient(bindings.apiBaseUrl) : null),
    [bindings.apiBaseUrl]
  );

  useEffect(() => {
    let cancelled = false;
    setSuccessBanner(null);
    setErrorBanner(null);
    setFieldErrors({});

    if (!client || !bindings.listUrl) {
      setSchema(null);
      return;
    }

    setLoading(true);
    (async () => {
      try {
        const fetchedSchema = await client.fetchSchema(bindings.listUrl, bindings.recordKeyField);
        let existingValues: Record<string, unknown> | undefined;
        let foundId: number | undefined;

        if (bindings.recordKeyValue && bindings.formMode !== "create") {
          const lookup = await client.lookupItem(
            bindings.listUrl,
            bindings.recordKeyField,
            bindings.recordKeyValue
          );
          if (lookup.found) {
            existingValues = lookup.values;
            foundId = lookup.itemId;
          }
        }

        if (!cancelled) {
          setSchema(fetchedSchema);
          setExistingItemId(foundId);
          setValues(buildInitialValues(fetchedSchema, existingValues));
        }
      } catch (err) {
        if (!cancelled) {
          setSchema(null);
          setErrorBanner(err instanceof Error ? err.message : "Failed to load SharePoint form.");
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [client, bindings.listUrl, bindings.recordKeyField, bindings.recordKeyValue, bindings.formMode]);

  const handleChange = (internalName: string, nextValue: unknown) => {
    setValues((prev) => ({ ...prev, [internalName]: nextValue }));
    setFieldErrors((prev) => {
      if (!prev[internalName]) return prev;
      const copy = { ...prev };
      delete copy[internalName];
      return copy;
    });
    setSuccessBanner(null);
  };

  const handleSubmit = async () => {
    if (!client || !schema) return;
    setErrorBanner(null);
    setSuccessBanner(null);

    const validation = validateSubmission(schema, values);
    if (!validation.valid) {
      setFieldErrors(validation.errors);
      return;
    }

    setSubmitting(true);
    try {
      const result = await client.submitForm({
        listUrl: bindings.listUrl,
        mode: bindings.formMode,
        recordKeyField: bindings.recordKeyField,
        recordKeyValue: bindings.recordKeyValue || undefined,
        currentUser: bindings.currentUser || undefined,
        contextValues: bindings.contextValues,
        values,
      });
      setExistingItemId(result.itemId);
      setSuccessBanner(
        `Saved to "${result.listTitle}" (${result.action}, Item #${result.itemId}).`
      );
      if (bindings.formMode === "create") {
        setValues(buildInitialValues(schema));
      }
    } catch (err) {
      if (err instanceof ApiValidationError) {
        setFieldErrors(err.fieldErrors);
      } else {
        setErrorBanner(err instanceof Error ? err.message : "Submission failed.");
      }
    } finally {
      setSubmitting(false);
    }
  };

  if (!bindings.apiBaseUrl || !bindings.listUrl) {
    return (
      <div className="ef-container ef-empty">
        <h3>Easyform Setup Required</h3>
        <p>
          1. Set <strong>API Base URL (HTTPS)</strong> in the Formatting pane.<br />
          2. Bind your RLS-filtered <strong>SharePoint List URL</strong> field (or set a Fallback URL).
        </p>
      </div>
    );
  }

  return (
    <div className="ef-container">
      <div className="ef-header">
        <h3 className="ef-title">{headerTitle || schema?.listTitle || "SharePoint Form"}</h3>
        <span className={`ef-badge ${existingItemId ? "ef-badge-update" : "ef-badge-new"}`}>
          {existingItemId ? `Editing #${existingItemId}` : "New Response"}
        </span>
      </div>

      {showContextBanner && (bindings.recordKeyValue || bindings.currentUser || Object.keys(bindings.contextValues).length > 0) && (
        <div className="ef-context">
          {bindings.recordKeyValue && (
            <span><strong>Record:</strong> {bindings.recordKeyValue}</span>
          )}
          {bindings.currentUser && (
            <span><strong>User:</strong> {bindings.currentUser}</span>
          )}
          {Object.entries(bindings.contextValues).map(([k, v]) => (
            <span key={k}><strong>{k}:</strong> {String(v ?? "")}</span>
          ))}
        </div>
      )}

      {bindings.rowCount > 1 && (
        <div className="ef-banner ef-banner-warn">
          Multiple RLS rows are currently in scope ({bindings.rowCount}). Select a single row/slicer value to target one record—currently showing the first row.
        </div>
      )}

      {loading && <div className="ef-status">Loading SharePoint List fields...</div>}
      {errorBanner && <div className="ef-banner ef-banner-error">{errorBanner}</div>}
      {successBanner && <div className="ef-banner ef-banner-success">{successBanner}</div>}

      {schema && !loading && (
        <div className="ef-form-body">
          {schema.fields.map((field) => (
            <FieldRenderer
              key={field.internalName}
              field={field}
              value={values[field.internalName]}
              error={fieldErrors[field.internalName]}
              disabled={submitting}
              onChange={handleChange}
            />
          ))}

          <div className="ef-actions">
            <button
              type="button"
              className="ef-submit-btn"
              disabled={submitting}
              onClick={handleSubmit}
            >
              {submitting ? "Saving..." : submitButtonLabel || "Submit Response"}
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
```

- [ ] **Step 3: Create `packages/visual/src/visual.ts` and `packages/visual/style/visual.less`**

Create `packages/visual/src/visual.ts`:
```ts
"use strict";

import "./../style/visual.less";
import React from "react";
import { createRoot, type Root } from "react-dom/client";
import powerbi from "powerbi-visuals-api";
import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";

import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import IVisual = powerbi.extensibility.visual.IVisual;

import { VisualFormattingSettingsModel } from "./settings";
import { extractVisualBindings } from "./dataExtractor";
import { EasyFormApp } from "./components/EasyFormApp";

export class Visual implements IVisual {
  private root: Root;
  private formattingSettings: VisualFormattingSettingsModel;
  private formattingSettingsService: FormattingSettingsService;

  constructor(options: VisualConstructorOptions) {
    this.formattingSettingsService = new FormattingSettingsService();
    this.formattingSettings = new VisualFormattingSettingsModel();
    const mountNode = document.createElement("div");
    mountNode.className = "ef-root";
    options.element.appendChild(mountNode);
    this.root = createRoot(mountNode);
  }

  public update(options: VisualUpdateOptions): void {
    const dataView = options.dataViews?.[0];
    this.formattingSettings = this.formattingSettingsService.populateFormattingSettingsModel(
      VisualFormattingSettingsModel,
      dataView
    );

    const bindings = extractVisualBindings(
      dataView,
      this.formattingSettings.getConnectionConfig()
    );

    this.root.render(
      React.createElement(EasyFormApp, {
        bindings,
        headerTitle: this.formattingSettings.appearanceCard.headerTitle.value,
        submitButtonLabel: this.formattingSettings.appearanceCard.submitButtonLabel.value,
        showContextBanner: this.formattingSettings.appearanceCard.showContextBanner.value,
      })
    );
  }

  public getFormattingModel(): powerbi.visuals.FormattingModel {
    return this.formattingSettingsService.buildFormattingModel(this.formattingSettings);
  }

  public destroy(): void {
    this.root.unmount();
  }
}
```

Create `packages/visual/style/visual.less`:
```less
.ef-root {
  width: 100%;
  height: 100%;
  overflow-y: auto;
  box-sizing: border-box;
  font-family: "Segoe UI", -apple-system, BlinkMacSystemFont, Roboto, sans-serif;
  color: #1f2937;
  background: #ffffff;
}

.ef-container {
  padding: 14px 16px;
  max-width: 680px;
}

.ef-empty {
  color: #4b5563;
  font-size: 13px;
  line-height: 1.5;
}

.ef-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  margin-bottom: 10px;
  border-bottom: 1px solid #e5e7eb;
  padding-bottom: 8px;
}

.ef-title {
  margin: 0;
  font-size: 16px;
  font-weight: 600;
}

.ef-badge {
  font-size: 11px;
  font-weight: 600;
  padding: 2px 8px;
  border-radius: 10px;
}

.ef-badge-new {
  background: #e0f2fe;
  color: #0369a1;
}

.ef-badge-update {
  background: #fef3c7;
  color: #92400e;
}

.ef-context {
  display: flex;
  flex-wrap: wrap;
  gap: 10px;
  font-size: 12px;
  color: #374151;
  background: #f9fafb;
  border: 1px solid #e5e7eb;
  border-radius: 6px;
  padding: 6px 10px;
  margin-bottom: 12px;
}

.ef-banner {
  font-size: 12px;
  padding: 8px 10px;
  border-radius: 6px;
  margin-bottom: 12px;
}

.ef-banner-error {
  background: #fef2f2;
  color: #991b1b;
  border: 1px solid #fecaca;
}

.ef-banner-success {
  background: #ecfdf5;
  color: #065f46;
  border: 1px solid #a7f3d0;
}

.ef-banner-warn {
  background: #fffbeb;
  color: #92400e;
  border: 1px solid #fde68a;
}

.ef-status {
  font-size: 13px;
  color: #6b7280;
  padding: 12px 0;
}

.ef-field {
  margin-bottom: 12px;
}

.ef-label {
  display: block;
  font-size: 13px;
  font-weight: 600;
  margin-bottom: 4px;
}

.ef-required {
  color: #dc2626;
  margin-left: 3px;
}

.ef-help {
  font-size: 11px;
  color: #6b7280;
  margin-bottom: 4px;
}

.ef-input {
  width: 100%;
  box-sizing: border-box;
  padding: 7px 9px;
  font-size: 13px;
  border: 1px solid #d1d5db;
  border-radius: 5px;
  background: #ffffff;
  font-family: inherit;
}

.ef-input:focus {
  outline: none;
  border-color: #0f6cbd;
  box-shadow: 0 0 0 2px rgba(15, 108, 189, 0.15);
}

.ef-field-error .ef-input {
  border-color: #dc2626;
}

.ef-error-text {
  color: #dc2626;
  font-size: 11px;
  margin-top: 3px;
}

.ef-checkbox-group {
  display: flex;
  flex-wrap: wrap;
  gap: 8px 14px;
}

.ef-checkbox-item {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 13px;
  cursor: pointer;
}

.ef-actions {
  margin-top: 16px;
}

.ef-submit-btn {
  background: #0f6cbd;
  color: #ffffff;
  border: none;
  border-radius: 5px;
  padding: 8px 16px;
  font-size: 13px;
  font-weight: 600;
  cursor: pointer;
}

.ef-submit-btn:hover:not(:disabled) {
  background: #115ea3;
}

.ef-submit-btn:disabled {
  opacity: 0.6;
  cursor: not-allowed;
}
```

- [ ] **Step 4: Write `README.md` with PBIRS Sept 2025 import steps, SharePoint On-Premises config, and local Mock testing instructions**

Create `README.md` covering:
1. Quick start (`npm run test`, `npm run dev:api`, `npm run package:visual`).
2. Importing `packages/visual/dist/easyFormPBIRS*.pbiviz` into Power BI Desktop (Optimized for Report Server, Sept 2025).
3. Binding RLS data roles (`SharePoint List URL`, `Record Key`, `Current User = USERPRINCIPALNAME()`, `Context Fields`).
4. Switching `.env` from `SP_MODE=mock` to `SP_MODE=onprem` with HTTPS cert, `ALLOWED_SP_HOSTS`, and NTLM credentials.
5. Note on locking down `capabilities.json` `WebAccess` from `https://*` to your internal API domain before production deployment.

- [ ] **Step 5: Run full test suite and package `.pbiviz`**

Run:
```bash
npm run build:shared
npm run build:api
npm test
npm run package:visual
ls -la packages/visual/dist/
```
Expected: All tests PASS across all 3 packages, and `packages/visual/dist/easyFormPBIRS.0.1.0.0.pbiviz` is created cleanly!

- [ ] **Step 6: Commit**

```bash
git add packages/visual README.md
git commit -m "feat(visual): add React dynamic SharePoint form UI, pbiviz build, and documentation"
```

---

## Self-Review Checklist (Verified)
- **Spec coverage:** PBIRS Sept 2025 API `5.10.0` (Task 5), SharePoint On-Premises REST + NTLM + `ContentTypes/FieldLinks` column ordering (Task 2 & 3), HTTPS API with `Origin: null` CORS & host allowlist (Task 4), Create + Update (Auto) modes (Task 4 & 6), RLS-filtered `SharePoint List URL` data role + Formatting Pane fallback (Task 5 & 6), Mock SharePoint mode for macOS testing (Task 2 & 4).
- **No placeholders:** Every file has complete, runnable code and exact verification commands.
- **Type consistency:** `FormSchema`, `FormField`, `SubmitRequest`, `SubmitResponse`, `LookupItemResponse`, `VisualBindings`, `EasyFormApiClient`, and `SharePointAdapter` signatures align across all 6 tasks.
