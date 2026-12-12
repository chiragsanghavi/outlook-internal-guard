import { afterEach, describe, expect, it, vi } from "vitest";
import { onMessageSend } from "../src/core/sendGuard";

afterEach(() => vi.unstubAllGlobals());

function setup(label = "INTERNAL", configured: string | null = "internal") {
  const read = (value: unknown) => ({
    getAsync: vi.fn(callback => callback({ status: "ok", value })),
  });
  const item = {
    sensitivityLabel: read(label),
    to: read([{ emailAddress: "user@team.example.org" }]),
    cc: read([]),
    bcc: read([]),
  };
  const settings = {
    initialized: true,
    internalDomains: ["example.org"],
    includeSubdomains: true,
    targetSensitivityLabelId: "internal",
    internalSendLabelId: configured ?? undefined,
  };
  vi.stubGlobal("Office", {
    AsyncResultStatus: { Succeeded: "ok" },
    context: { mailbox: { item }, roamingSettings: { get: () => settings } },
  });
  const completed = vi.fn();
  async function send() {
    await onMessageSend({ completed });
    expect(completed).toHaveBeenCalledTimes(1);
    return completed.mock.calls[0][0];
  }
  return { item, settings, send };
}

describe("internal message send check", () => {
  it("leaves older profiles off even with a cleanup label", async () => {
    const { item, send } = setup("internal", null);
    expect(await send()).toEqual({ allowEvent: true });
    expect(item.sensitivityLabel.getAsync).not.toHaveBeenCalled();
  });

  it.each(["", "public"])("skips recipient reads for label '%s'", async label => {
    const { item, send } = setup(label);
    expect(await send()).toEqual({ allowEvent: true });
    expect(item.to.getAsync).not.toHaveBeenCalled();
  });

  it("allows internal subdomains when enabled", async () => {
    expect(await setup().send()).toEqual({ allowEvent: true });
  });

  it("honors disabled subdomain matching", async () => {
    const { settings, send } = setup();
    settings.includeSubdomains = false;
    expect((await send()).allowEvent).toBe(false);
  });

  it.each(["to", "cc", "bcc"] as const)("stops external addresses in %s", async field => {
    const { item, send } = setup();
    item[field].getAsync.mockImplementation(callback =>
      callback({ status: "ok", value: [{ emailAddress: "private@outside.org" }] })
    );
    const result = await send();
    expect(result.allowEvent).toBe(false);
    expect(result.errorMessage.toLowerCase()).toContain("from " + field);
    expect(result.errorMessage).not.toContain("private@outside.org");
  });

  it("requires review for missing addresses", async () => {
    const { item, send } = setup();
    item.cc.getAsync.mockImplementation(callback => callback({ status: "ok", value: [{}] }));
    expect((await send()).allowEvent).toBe(false);
  });

  it.each(["sensitivityLabel", "bcc"] as const)("stops on a failed %s read", async field => {
    const { item, send } = setup();
    item[field].getAsync.mockImplementation(callback => callback({ status: "failed" }));
    expect((await send()).allowEvent).toBe(false);
  });
});
