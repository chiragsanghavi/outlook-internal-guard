import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { removeExternalParticipants } from "../src/core/outlookComposeService";
import { loadSettings } from "../src/core/settingsStore";
import { applySensitivityLabelIfConfigured } from "../src/core/sensitivityService";

vi.mock("../src/core/settingsStore", () => ({ loadSettings: vi.fn() }));
vi.mock("../src/core/sensitivityService", () => ({
  applySensitivityLabelIfConfigured: vi.fn(),
}));

type Recipient = Pick<Office.EmailAddressDetails, "emailAddress" | "displayName" | "recipientType">;
const address = (emailAddress: string, recipientType = "other"): Recipient =>
  ({ emailAddress, displayName: emailAddress, recipientType });
const internal = address("internal@company.test");
const external = address("external@example.test");

function field(initial: Recipient[], options: { failWrite?: boolean; failReadback?: boolean } = {}) {
  let recipients = initial;
  let writes = 0;
  return {
    getAsync: vi.fn((callback) => {
      if (writes && options.failReadback) callback({ status: "failed" });
      else callback({ status: "succeeded", value: recipients });
    }),
    setAsync: vi.fn((updated: Recipient[], callback) => queueMicrotask(() => {
      writes += 1;
      if (!options.failWrite) recipients = updated;
      callback({ status: options.failWrite ? "failed" : "succeeded" });
    })),
  };
}

function mockCompose(to = field([]), cc = field([]), bcc = field([])) {
  const notify = vi.fn((_key, _details, callback) => callback());
  vi.stubGlobal("Office", {
    AsyncResultStatus: { Succeeded: "succeeded" },
    MailboxEnums: {
      ItemNotificationMessageType: { ErrorMessage: "error", InformationalMessage: "info" },
    },
    context: { mailbox: { item: { to, cc, bcc, notificationMessages: { replaceAsync: notify } } } },
  });
  return { to, cc, bcc, notify };
}

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(loadSettings).mockResolvedValue({
    internalDomains: ["company.test"],
    includeSubdomains: true,
    initialized: true,
  });
  vi.mocked(applySensitivityLabelIfConfigured).mockResolvedValue({ applied: false });
});

afterEach(() => vi.unstubAllGlobals());

describe("Remove External in Outlook compose", () => {
  it("stops all writes when one field would exceed the write limit", async () => {
    const crowded = Array.from({ length: 101 }, (_, index) => address(`member${index}@company.test`));
    const { to, cc, bcc } = mockCompose(
      field([internal, external]), field([...crowded, external]), field([external])
    );

    await expect(removeExternalParticipants()).resolves.toMatchObject({
      intent: "warning",
      totalRemoved: 0,
      summaryText: expect.stringContaining("CC would exceed the 100-recipient write limit"),
    });
    expect(to.setAsync).not.toHaveBeenCalled();
    expect(cc.setAsync).not.toHaveBeenCalled();
    expect(bcc.setAsync).not.toHaveBeenCalled();
  });

  it("waits for all writes and reports the fields Outlook could verify", async () => {
    const { to, cc, bcc } = mockCompose(
      field([internal, external]),
      field([external], { failWrite: true }),
      field([external], { failReadback: true })
    );
    await expect(removeExternalParticipants()).resolves.toEqual({
      intent: "warning",
      totalRemoved: 1,
      summaryText: "Updated To. Review CC, BCC.",
    });
    for (const recipientField of [to, cc, bcc]) {
      expect(recipientField.setAsync).toHaveBeenCalledTimes(1);
      expect(recipientField.getAsync).toHaveBeenCalledTimes(2);
    }
    expect(applySensitivityLabelIfConfigured).not.toHaveBeenCalled();
  });

  it("reports an internal distribution list that remains after cleanup", async () => {
    const group = address("staff@company.test", "distributionList");
    const { to } = mockCompose(field([group, external]));
    await expect(removeExternalParticipants()).resolves.toMatchObject({
      intent: "warning",
      totalRemoved: 1,
      summaryText: expect.stringContaining("Review distribution lists in To."),
    });
    expect(to.setAsync.mock.calls[0][0]).toEqual([
      { emailAddress: group.emailAddress, displayName: group.displayName },
    ]);
  });

  it("does not replace a field containing an address Outlook cannot rewrite", async () => {
    const { to } = mockCompose(field([address(""), external]));
    await expect(removeExternalParticipants()).resolves.toMatchObject({
      totalRemoved: 0,
      summaryText: "No fields updated. Resolve addresses in To first.",
    });
    expect(to.setAsync).not.toHaveBeenCalled();
  });
});
