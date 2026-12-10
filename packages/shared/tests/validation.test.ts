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
