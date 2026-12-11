import { extractEmailDomain, isInternalDomain } from "./domainMatcher";

export interface RecipientLike {
  emailAddress?: string;
  displayName?: string;
  recipientType?: string;
}

export function isDistributionList(recipient: RecipientLike): boolean {
  return recipient.recipientType === "distributionList";
}

export function sameRecipientAddresses(
  actual: readonly (string | undefined)[],
  expected: readonly (string | undefined)[]
): boolean {
  if (actual.length !== expected.length) return false;
  const normalize = (addresses: readonly (string | undefined)[]) =>
    addresses.map((address) => address?.trim().toLowerCase() ?? "").sort();
  const normalizedExpected = normalize(expected);
  return normalize(actual).every((address, index) => address === normalizedExpected[index]);
}

export interface FilterConfig {
  internalDomains: readonly string[];
  includeSubdomains: boolean;
  keepUnresolved: boolean;
}

export interface FieldFilterResult<T extends RecipientLike> {
  kept: T[];
  removed: T[];
  unresolvedCount: number;
  changed: boolean;
}

export interface ComposeFilterSummary<T extends RecipientLike> {
  to: FieldFilterResult<T>;
  cc: FieldFilterResult<T>;
  bcc: FieldFilterResult<T>;
  totalRemoved: number;
  totalUnresolvedKept: number;
}

/**
 * Filters a single recipient list (To, CC, or BCC), keeping internal recipients
 * (and optionally unresolved recipients without a valid email address).
 */
export function filterRecipients<T extends RecipientLike>(
  recipients: readonly T[],
  config: FilterConfig
): FieldFilterResult<T> {
  const kept: T[] = [];
  const removed: T[] = [];
  let unresolvedCount = 0;

  for (const recipient of recipients) {
    const domain = extractEmailDomain(recipient.emailAddress);

    if (!domain) {
      if (config.keepUnresolved) {
        kept.push(recipient);
        unresolvedCount += 1;
      } else {
        removed.push(recipient);
      }
      continue;
    }

    if (
      isInternalDomain(domain, config.internalDomains, config.includeSubdomains)
    ) {
      kept.push(recipient);
    } else {
      removed.push(recipient);
    }
  }

  return {
    kept,
    removed,
    unresolvedCount,
    changed: removed.length > 0,
  };
}

/**
 * Filters To, CC, and BCC recipient lists together and produces a summary.
 */
export function filterAllRecipientFields<T extends RecipientLike>(
  fields: {
    to: readonly T[];
    cc: readonly T[];
    bcc: readonly T[];
  },
  config: FilterConfig
): ComposeFilterSummary<T> {
  const to = filterRecipients(fields.to, config);
  const cc = filterRecipients(fields.cc, config);
  const bcc = filterRecipients(fields.bcc, config);

  return {
    to,
    cc,
    bcc,
    totalRemoved: to.removed.length + cc.removed.length + bcc.removed.length,
    totalUnresolvedKept:
      to.unresolvedCount + cc.unresolvedCount + bcc.unresolvedCount,
  };
}

/**
 * Formats a concise human-readable summary for the Outlook notification banner.
 */
export function formatRemovalSummary<T extends RecipientLike>(
  summary: ComposeFilterSummary<T>
): string {
  if (summary.totalRemoved === 0) {
    if (summary.totalUnresolvedKept > 0) {
      return "No external addresses found among resolved recipients. Review entries without a valid address.";
    }
    return "No external addresses found among resolved recipients.";
  }

  const breakdown: string[] = [];
  if (summary.to.removed.length > 0) {
    breakdown.push(`${summary.to.removed.length} from To`);
  }
  if (summary.cc.removed.length > 0) {
    breakdown.push(`${summary.cc.removed.length} from CC`);
  }
  if (summary.bcc.removed.length > 0) {
    breakdown.push(`${summary.bcc.removed.length} from BCC`);
  }

  const base = `Removed ${summary.totalRemoved} external recipient(s) (${breakdown.join(", ")}).`;
  if (summary.totalUnresolvedKept > 0) {
    return `${base} Review entries without a valid address.`;
  }
  return base;
}
