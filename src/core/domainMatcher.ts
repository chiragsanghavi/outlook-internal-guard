const DOMAIN_REGEX =
  /^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?)+$/;

/**
 * Normalizes a user-supplied domain string (e.g. "@MyDomain.com", "https://mydomain.com/",
 * or "user@mydomain.com") into a lowercase domain name, or returns null if invalid.
 */
export function normalizeDomain(rawInput: string): string | null {
  let value = rawInput.trim().toLowerCase();
  if (!value) {
    return null;
  }

  // Strip URL scheme and path if a URL was pasted
  value = value.replace(/^https?:\/\//, "").split("/")[0];

  // If an email address or "@domain" was pasted, take the part after '@'
  const atIndex = value.lastIndexOf("@");
  if (atIndex !== -1) {
    value = value.slice(atIndex + 1);
  }

  // Strip leading wildcard or dot (e.g. "*.mydomain.com" -> "mydomain.com")
  value = value.replace(/^\*?\./, "");

  if (!DOMAIN_REGEX.test(value)) {
    return null;
  }

  return value;
}

/**
 * Parses a bulk string of domains separated by commas, semicolons, spaces, or newlines.
 * Returns deduplicated valid domains and any invalid tokens.
 */
export function parseDomainList(rawInput: string): {
  valid: string[];
  invalid: string[];
} {
  const tokens = rawInput
    .split(/[\s,;]+/)
    .map((t) => t.trim())
    .filter(Boolean);

  const validSet = new Set<string>();
  const invalid: string[] = [];

  for (const token of tokens) {
    const normalized = normalizeDomain(token);
    if (normalized) {
      validSet.add(normalized);
    } else {
      invalid.push(token);
    }
  }

  return {
    valid: Array.from(validSet),
    invalid,
  };
}

/**
 * Extracts and lowercases the domain portion of an email address.
 * Returns null if the address is missing or malformed.
 */
export function extractEmailDomain(
  emailAddress: string | undefined | null
): string | null {
  if (!emailAddress) {
    return null;
  }

  const trimmed = emailAddress.trim().toLowerCase();
  const atIndex = trimmed.lastIndexOf("@");
  if (atIndex <= 0 || atIndex === trimmed.length - 1) {
    return null;
  }

  const domain = trimmed.slice(atIndex + 1);
  return DOMAIN_REGEX.test(domain) ? domain : null;
}

/**
 * Checks whether a recipient's email domain matches any configured internal domain.
 */
export function isInternalDomain(
  emailDomain: string,
  internalDomains: readonly string[],
  includeSubdomains: boolean
): boolean {
  const normalizedTarget = emailDomain.trim().toLowerCase();
  if (!normalizedTarget) {
    return false;
  }

  for (const rawDomain of internalDomains) {
    const configured = rawDomain.trim().toLowerCase();
    if (!configured) {
      continue;
    }

    if (normalizedTarget === configured) {
      return true;
    }

    if (includeSubdomains && normalizedTarget.endsWith(`.${configured}`)) {
      return true;
    }
  }

  return false;
}
