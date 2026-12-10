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
