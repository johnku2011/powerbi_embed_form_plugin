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
