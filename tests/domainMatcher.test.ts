import { describe, expect, it } from "vitest";
import {
  extractEmailDomain,
  isInternalDomain,
  normalizeDomain,
  parseDomainList,
} from "../src/core/domainMatcher";

describe("normalizeDomain", () => {
  it("normalizes casing and whitespace", () => {
    expect(normalizeDomain("  MyDomain.COM  ")).toBe("mydomain.com");
  });

  it("strips leading @, *., or URL schemes", () => {
    expect(normalizeDomain("@mydomain.com")).toBe("mydomain.com");
    expect(normalizeDomain("*.mydomain.com")).toBe("mydomain.com");
    expect(normalizeDomain("https://MyDomain.com/path")).toBe("mydomain.com");
    expect(normalizeDomain("alice@mydomain2.com")).toBe("mydomain2.com");
  });

  it("returns null for invalid domains", () => {
    expect(normalizeDomain("")).toBeNull();
    expect(normalizeDomain("not_a_domain")).toBeNull();
    expect(normalizeDomain("localhost")).toBeNull();
  });
});

describe("parseDomainList", () => {
  it("parses comma, space, and newline separated domains and deduplicates", () => {
    const result = parseDomainList(
      "mydomain.com, mydomain2.com\n@MyDomain.COM bad_entry"
    );
    expect(result.valid).toEqual(["mydomain.com", "mydomain2.com"]);
    expect(result.invalid).toEqual(["bad_entry"]);
  });
});

describe("extractEmailDomain", () => {
  it("extracts domain from valid email", () => {
    expect(extractEmailDomain("User@Sub.MyDomain.com")).toBe(
      "sub.mydomain.com"
    );
  });

  it("returns null for missing or malformed email", () => {
    expect(extractEmailDomain(undefined)).toBeNull();
    expect(extractEmailDomain("")).toBeNull();
    expect(extractEmailDomain("nodomain")).toBeNull();
    expect(extractEmailDomain("user@")).toBeNull();
  });
});

describe("isInternalDomain", () => {
  const internal = ["mydomain.com", "mydomain2.com"];

  it("matches exact domains regardless of subdomain setting", () => {
    expect(isInternalDomain("mydomain.com", internal, false)).toBe(true);
    expect(isInternalDomain("mydomain2.com", internal, true)).toBe(true);
  });

  it("handles subdomains according to includeSubdomains flag", () => {
    expect(isInternalDomain("mail.mydomain.com", internal, true)).toBe(true);
    expect(isInternalDomain("a.b.mydomain.com", internal, true)).toBe(true);
    expect(isInternalDomain("mail.mydomain.com", internal, false)).toBe(false);
  });

  it("does not match partial suffix lookalikes", () => {
    expect(isInternalDomain("notmydomain.com", internal, true)).toBe(false);
    expect(isInternalDomain("evil-mydomain.com", internal, true)).toBe(false);
  });

  it("rejects external domains", () => {
    expect(isInternalDomain("gmail.com", internal, true)).toBe(false);
  });
});
