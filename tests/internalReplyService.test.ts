import { afterEach, describe, expect, it, vi } from "vitest";
import { createInternalReplyDraft } from "../src/core/internalReplyService";

const options = {
  accessToken: "test-access-token",
  sourceId: "source",
  ownAddress: "me@company.test",
  groupAddresses: ["everyone@company.test"],
  settings: { internalDomains: ["company.test"], includeSubdomains: true },
};

const recipient = (address: string) => ({ emailAddress: { address } });
const draft = {
  id: "reply",
  isDraft: true,
  toRecipients: [recipient("external@example.test"), recipient("one@company.test")],
  ccRecipients: [recipient("ONE@company.test"), recipient("two@sub.company.test"),
    recipient("me@company.test"), recipient("everyone@company.test")],
  bccRecipients: [recipient("hidden@company.test")],
};
const filtered = {
  toRecipients: [recipient("one@company.test")],
  ccRecipients: [recipient("two@sub.company.test")],
  bccRecipients: [],
};

function mockGraph() {
  const fetch = vi.fn<typeof globalThis.fetch>();
  vi.stubGlobal("fetch", fetch);
  fetch.mockResolvedValueOnce(Response.json({ isDraft: false }));
  return fetch;
}

afterEach(() => vi.unstubAllGlobals());

describe("createInternalReplyDraft", () => {
  it("updates the new threaded draft and verifies To, CC, and BCC before returning it", async () => {
    const fetch = mockGraph()
      .mockResolvedValueOnce(Response.json(draft, { status: 201 }))
      .mockResolvedValueOnce(Response.json({ ...draft, ...filtered }))
      .mockResolvedValueOnce(Response.json({ ...draft, ...filtered }));

    await expect(createInternalReplyDraft(options)).resolves.toEqual({
      id: "reply",
      removedCount: 5,
      excludedGroupCount: 1,
    });
    expect(fetch.mock.calls[1]).toEqual([
      "https://graph.microsoft.com/v1.0/me/messages/source/createReplyAll",
      { method: "POST", headers: { Authorization: "Bearer test-access-token" } },
    ]);
    expect(fetch.mock.calls[2]?.[1]).toMatchObject({
      method: "PATCH",
      body: JSON.stringify(filtered),
    });
    expect(fetch.mock.calls[3]?.[0]).toContain("/reply?$select=");
    expect(fetch).toHaveBeenCalledTimes(4);
  });

  it("discards an empty reply", async () => {
    const fetch = mockGraph()
      .mockResolvedValueOnce(Response.json({
        ...draft,
        toRecipients: [recipient("external@example.test")],
        ccRecipients: [],
      }))
      .mockResolvedValueOnce(new Response(null, { status: 204 }));

    await expect(createInternalReplyDraft(options)).resolves.toBeNull();
    expect(fetch.mock.calls[2]?.[1]?.method).toBe("DELETE");
  });

  it("discards a draft when the filtered recipients cannot be verified", async () => {
    const fetch = mockGraph()
      .mockResolvedValueOnce(Response.json(draft))
      .mockResolvedValueOnce(Response.json(draft))
      .mockResolvedValueOnce(Response.json(draft))
      .mockResolvedValueOnce(new Response(null, { status: 204 }));

    await expect(createInternalReplyDraft(options)).rejects.toThrow(
      "Outlook did not confirm the filtered recipient list."
    );
    expect(fetch.mock.calls[4]?.[1]?.method).toBe("DELETE");
  });

  it("refuses a source that is itself a draft", async () => {
    const fetch = vi.fn().mockResolvedValue(Response.json({ isDraft: true }));
    vi.stubGlobal("fetch", fetch);
    await expect(createInternalReplyDraft(options)).rejects.toThrow("Open a received email");
    expect(fetch).toHaveBeenCalledTimes(1);
  });
});
