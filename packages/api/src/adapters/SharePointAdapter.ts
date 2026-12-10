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
