import { describe, expect, it } from "vitest";
import {
  filterAllRecipientFields,
  filterRecipients,
  formatRemovalSummary,
  RecipientLike,
} from "../src/core/recipientFilter";
import { buildInitialSettings } from "../src/core/settingsStore";

const makeRecipient = (
  emailAddress?: string,
  displayName?: string
): RecipientLike => ({
  emailAddress,
  displayName: displayName ?? emailAddress,
  recipientType: "other",
});

describe("filterRecipients", () => {
  const baseConfig = {
    internalDomains: ["mydomain.com", "mydomain2.com"],
    includeSubdomains: true,
    keepUnresolved: true,
  };

  it("removes external recipients and keeps internal + subdomain recipients", () => {
    const list = [
      makeRecipient("alice@mydomain.com"),
      makeRecipient("bob@gmail.com"),
      makeRecipient("carol@eng.mydomain2.com"),
    ];

    const result = filterRecipients(list, baseConfig);
    expect(result.changed).toBe(true);
    expect(result.kept.map((r) => r.emailAddress)).toEqual([
      "alice@mydomain.com",
      "carol@eng.mydomain2.com",
    ]);
    expect(result.removed.map((r) => r.emailAddress)).toEqual([
      "bob@gmail.com",
    ]);
  });

  it("respects keepUnresolved flag", () => {
    const list = [makeRecipient(undefined, "Unresolved Contact")];

    const keptResult = filterRecipients(list, baseConfig);
    expect(keptResult.kept).toHaveLength(1);
    expect(keptResult.unresolvedCount).toBe(1);
    expect(keptResult.changed).toBe(false);

    const removedResult = filterRecipients(list, {
      ...baseConfig,
      keepUnresolved: false,
    });
    expect(removedResult.kept).toHaveLength(0);
    expect(removedResult.removed).toHaveLength(1);
    expect(removedResult.changed).toBe(true);
  });
});

describe("filterAllRecipientFields & formatRemovalSummary", () => {
  it("filters To, CC, and BCC and formats summary", () => {
    const summary = filterAllRecipientFields(
      {
        to: [
          makeRecipient("alice@mydomain.com"),
          makeRecipient("ext1@external.org"),
        ],
        cc: [
          makeRecipient("ext2@yahoo.com"),
          makeRecipient("ext3@hotmail.com"),
        ],
        bcc: [makeRecipient("bob@mydomain2.com")],
      },
      {
        internalDomains: ["mydomain.com", "mydomain2.com"],
        includeSubdomains: true,
        keepUnresolved: true,
      }
    );

    expect(summary.totalRemoved).toBe(3);
    expect(summary.to.changed).toBe(true);
    expect(summary.cc.changed).toBe(true);
    expect(summary.bcc.changed).toBe(false);
    expect(formatRemovalSummary(summary)).toBe(
      "Removed 3 external recipient(s) (1 from To, 2 from CC)."
    );
  });

  it("reports when no external recipients are found", () => {
    const summary = filterAllRecipientFields(
      {
        to: [makeRecipient("alice@mydomain.com")],
        cc: [],
        bcc: [],
      },
      {
        internalDomains: ["mydomain.com"],
        includeSubdomains: true,
        keepUnresolved: true,
      }
    );

    expect(summary.totalRemoved).toBe(0);
    expect(formatRemovalSummary(summary)).toBe("No external recipients found.");
  });
});

describe("buildInitialSettings", () => {
  it("seeds internalDomains from user email and defaults includeSubdomains to true", () => {
    const initial = buildInitialSettings("jane.doe@AcmeCorp.com");
    expect(initial.internalDomains).toEqual(["acmecorp.com"]);
    expect(initial.includeSubdomains).toBe(true);
    expect(initial.keepUnresolved).toBe(true);
    expect(initial.initialized).toBe(true);
  });

  it("handles missing user email gracefully", () => {
    const initial = buildInitialSettings(undefined);
    expect(initial.internalDomains).toEqual([]);
    expect(initial.initialized).toBe(true);
  });
});
