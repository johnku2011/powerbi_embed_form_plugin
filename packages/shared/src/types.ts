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
