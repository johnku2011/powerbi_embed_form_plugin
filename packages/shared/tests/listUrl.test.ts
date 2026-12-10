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
