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
