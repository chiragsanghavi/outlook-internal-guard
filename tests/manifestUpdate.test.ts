import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

const settingsUrl = new URL(
  "https://example.test/outlook-internal-guard/src/taskpane/index.html?manifestVersion=1.1.2.0"
);
const day = 24 * 60 * 60 * 1000;
let clock: ReturnType<typeof vi.spyOn>;

beforeEach(() => {
  vi.resetModules();
  const storage = new Map<string, string>();
  vi.stubGlobal("window", {
    localStorage: {
      getItem: (key: string) => storage.get(key) ?? null,
      setItem: (key: string, value: string) => storage.set(key, value),
    },
  });
  clock = vi.spyOn(Date, "now").mockReturnValue(day);
});

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

describe("manifest update notice", () => {
  it("checks deployed metadata once per day, including after reopening the pane", async () => {
    const fetch = vi.fn()
      .mockResolvedValueOnce(Response.json({ version: "1.1.10.0" }))
      .mockResolvedValueOnce(Response.json({ version: "1.1.2.0" }));
    vi.stubGlobal("fetch", fetch);
    const first = await import("../src/core/manifestUpdate");
    await expect(first.getAvailableManifestUpdate(settingsUrl)).resolves.toBe("1.1.10.0");
    expect(fetch.mock.calls[0][0].href).toBe(
      "https://example.test/outlook-internal-guard/manifest-version.json"
    );
    vi.resetModules();
    const reopened = await import("../src/core/manifestUpdate");
    clock.mockReturnValue(2 * day - 1);
    await expect(reopened.getAvailableManifestUpdate(settingsUrl)).resolves.toBe("1.1.10.0");
    expect(fetch).toHaveBeenCalledTimes(1);
    clock.mockReturnValue(2 * day);
    await expect(reopened.getAvailableManifestUpdate(settingsUrl)).resolves.toBeNull();
    expect(fetch).toHaveBeenCalledTimes(2);
  });

  it("handles earlier manifests that had no version in the settings URL", async () => {
    vi.stubGlobal("fetch", vi.fn().mockResolvedValue(Response.json({ version: "1.1.2.0" })));
    const { getAvailableManifestUpdate } = await import("../src/core/manifestUpdate");
    await expect(getAvailableManifestUpdate(new URL(settingsUrl.pathname, settingsUrl)))
      .resolves.toBe("1.1.2.0");
  });

  it("does not check Marketplace installations", async () => {
    const fetch = vi.fn();
    vi.stubGlobal("fetch", fetch);
    const { getAvailableManifestUpdate } = await import("../src/core/manifestUpdate");
    await expect(getAvailableManifestUpdate(new URL(`${settingsUrl}&updateChannel=marketplace`)))
      .resolves.toBeNull();
    expect(fetch).not.toHaveBeenCalled();
  });

  it("skips the network check if the client cannot keep the daily timestamp", async () => {
    const fetch = vi.fn();
    vi.stubGlobal("fetch", fetch);
    vi.stubGlobal("window", {
      localStorage: {
        getItem: () => null,
        setItem: () => { throw new Error("Storage unavailable"); },
      },
    });
    const { getAvailableManifestUpdate } = await import("../src/core/manifestUpdate");
    await expect(getAvailableManifestUpdate(settingsUrl)).resolves.toBeNull();
    expect(fetch).not.toHaveBeenCalled();
  });

  it("silently handles an unavailable feed and avoids an immediate retry", async () => {
    const fetch = vi.fn().mockRejectedValue(new Error("Offline"));
    vi.stubGlobal("fetch", fetch);
    const { getAvailableManifestUpdate } = await import("../src/core/manifestUpdate");
    const results = await Promise.all([
      getAvailableManifestUpdate(settingsUrl),
      getAvailableManifestUpdate(settingsUrl),
    ]);
    expect(results).toEqual([null, null]);
    await expect(getAvailableManifestUpdate(settingsUrl)).resolves.toBeNull();
    expect(fetch).toHaveBeenCalledTimes(1);
  });
});
