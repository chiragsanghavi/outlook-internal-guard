const CACHE_KEY = "internalGuard.manifestUpdate";
const CHECK_INTERVAL_MS = 24 * 60 * 60 * 1000;
// Settings URLs from previously distributed manifests did not identify their version.
const LAST_UNVERSIONED_MANIFEST = "1.1.1.0";

interface CachedCheck {
  checkedAt: number;
  version: string | null;
}

let pendingCheck: Promise<string | null> | undefined;

function isVersion(value: unknown): value is string {
  return typeof value === "string" && /^(?:[0-9]{1,5}\.){3}[0-9]{1,5}$/.test(value);
}

function isNewerVersion(published: string, installed: string): boolean {
  const installedParts = installed.split(".").map(Number);
  const firstDifference = published.split(".")
    .map((part, index) => Number(part) - installedParts[index])
    .find((difference) => difference !== 0);
  return (firstDifference ?? 0) > 0;
}

function readCache(): CachedCheck | undefined {
  try {
    const raw = window.localStorage.getItem(CACHE_KEY);
    const saved: Partial<CachedCheck> | null = raw ? JSON.parse(raw) : null;
    if (saved && typeof saved.checkedAt === "number" && Number.isFinite(saved.checkedAt) &&
      (saved.version === null || isVersion(saved.version))) {
      return { checkedAt: saved.checkedAt, version: saved.version };
    }
  } catch {
    // Some Office webviews restrict access to browser storage.
  }
}

function saveCache(cache: CachedCheck): boolean {
  try {
    window.localStorage.setItem(CACHE_KEY, JSON.stringify(cache));
    return true;
  } catch {
    return false;
  }
}

async function fetchPublishedVersion(url: URL, check: CachedCheck): Promise<string | null> {
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 5_000);
  try {
    const response = await fetch(url, {
      cache: "no-cache",
      credentials: "omit",
      redirect: "error",
      referrerPolicy: "no-referrer",
      signal: controller.signal,
    });
    if (response.ok) {
      const metadata: { version?: unknown } | null = await response.json();
      if (isVersion(metadata?.version)) {
        saveCache({ ...check, version: metadata.version });
        return metadata.version;
      }
    }
  } catch {
    // An unavailable update feed must not interrupt add-in use.
  } finally {
    clearTimeout(timeout);
  }
  return check.version;
}

export async function getAvailableManifestUpdate(settingsUrl: URL): Promise<string | null> {
  if (settingsUrl.searchParams.get("updateChannel") === "marketplace") return null;

  const installed = settingsUrl.searchParams.get("manifestVersion") ?? LAST_UNVERSIONED_MANIFEST;
  if (!isVersion(installed)) return null;

  if (!pendingCheck) {
    const cached = readCache();
    const now = Date.now();
    if (cached && cached.checkedAt <= now && now - cached.checkedAt < CHECK_INTERVAL_MS) {
      return cached.version && isNewerVersion(cached.version, installed) ? cached.version : null;
    }

    const attempt = { checkedAt: now, version: cached?.version ?? null };
    // Skip the network check if this client cannot remember when it last checked.
    if (!saveCache(attempt)) return null;
    const metadataUrl = new URL("../../manifest-version.json", settingsUrl);
    pendingCheck = fetchPublishedVersion(metadataUrl, attempt).finally(() => {
      pendingCheck = undefined;
    });
  }
  const published = await pendingCheck;
  return published && isNewerVersion(published, installed) ? published : null;
}
