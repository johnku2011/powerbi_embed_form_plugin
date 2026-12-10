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
      normalized[field.internalName] =
        field.kind === "multichoice" ? [] : field.kind === "boolean" ? false : "";
      continue;
    }
    if (
      field.kind === "multichoice" &&
      typeof raw === "object" &&
      "results" in (raw as Record<string, unknown>)
    ) {
      normalized[field.internalName] = ((raw as { results?: string[] }).results ?? []).map(String);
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
