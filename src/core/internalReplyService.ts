import { filterRecipients } from "./recipientFilter";
import type { FilterConfig } from "./recipientFilter";

interface GraphRecipient {
  emailAddress?: { address?: string; name?: string };
}

interface ReplyDraft {
  id: string;
  isDraft: boolean;
  toRecipients: GraphRecipient[];
  ccRecipients: GraphRecipient[];
  bccRecipients: GraphRecipient[];
}

interface DraftRecipients {
  toRecipients: GraphRecipient[];
  ccRecipients: GraphRecipient[];
  bccRecipients: GraphRecipient[];
}

interface InternalReplyOptions {
  accessToken: string;
  sourceId: string;
  ownAddress: string;
  groupAddresses: readonly string[];
  settings: Pick<FilterConfig, "internalDomains" | "includeSubdomains">;
}

export interface InternalReplyDraft {
  id: string;
  removedCount: number;
  excludedGroupCount: number;
}

const messagesUrl = "https://graph.microsoft.com/v1.0/me/messages";

function addressOf(recipient: GraphRecipient): string {
  return recipient.emailAddress?.address?.trim().toLowerCase() ?? "";
}

function sameAddresses(actual: GraphRecipient[], expected: GraphRecipient[]) {
  const actualAddresses = actual.map(addressOf).sort();
  const expectedAddresses = expected.map(addressOf).sort();
  return (
    actualAddresses.length === expectedAddresses.length &&
    actualAddresses.every((address, index) => address === expectedAddresses[index])
  );
}

function matchesRecipients(draft: ReplyDraft, recipients: DraftRecipients) {
  return (
    draft.isDraft &&
    sameAddresses(draft.toRecipients, recipients.toRecipients) &&
    sameAddresses(draft.ccRecipients, recipients.ccRecipients) &&
    sameAddresses(draft.bccRecipients, recipients.bccRecipients)
  );
}

export async function createInternalReplyDraft({
  accessToken,
  sourceId,
  ownAddress,
  groupAddresses,
  settings,
}: InternalReplyOptions): Promise<InternalReplyDraft | null> {
  if (settings.internalDomains.length === 0) {
    throw new Error("Configure at least one internal domain before creating an internal reply.");
  }

  const headers = { Authorization: `Bearer ${accessToken}` };
  const original = await fetch(
    `${messagesUrl}/${encodeURIComponent(sourceId)}?$select=isDraft`,
    { headers }
  );
  if (!original.ok) {
    throw new Error(`Could not read the selected message in your mailbox (Microsoft Graph ${original.status}).`);
  }
  const source: { isDraft?: boolean } = await original.json();
  if (source.isDraft !== false) {
    throw new Error("Open a received email to use Reply Internally.");
  }

  const create = await fetch(
    `${messagesUrl}/${encodeURIComponent(sourceId)}/createReplyAll`,
    { method: "POST", headers }
  );
  if (!create.ok) {
    throw new Error(`Could not create the reply draft (Microsoft Graph ${create.status}).`);
  }

  const draft: ReplyDraft = await create.json();
  if (!draft.id || draft.id === sourceId || draft.isDraft !== true) {
    throw new Error("Outlook did not return a new reply draft. Check Drafts before retrying.");
  }

  const draftUrl = `${messagesUrl}/${encodeURIComponent(draft.id)}`;
  try {
    const seen = new Set([ownAddress.trim().toLowerCase()]);
    const groups = new Set(groupAddresses.map((address) => address.trim().toLowerCase()));
    const excludedGroups = new Set<string>();
    const filter = (recipients: GraphRecipient[]) => {
      const candidates = recipients.map((recipient) => ({
        recipient,
        emailAddress: addressOf(recipient),
      }));
      return filterRecipients(candidates, { ...settings, keepUnresolved: false })
        .kept.filter(({ emailAddress }) => {
          if (groups.has(emailAddress)) {
            excludedGroups.add(emailAddress);
            return false;
          }
          if (seen.has(emailAddress)) return false;
          seen.add(emailAddress);
          return true;
        })
        .map(({ recipient }) => recipient);
    };

    const expected = {
      toRecipients: filter(draft.toRecipients),
      ccRecipients: filter(draft.ccRecipients),
      bccRecipients: [],
    };
    const keptCount = expected.toRecipients.length + expected.ccRecipients.length;
    const removedCount = draft.toRecipients.length + draft.ccRecipients.length +
      draft.bccRecipients.length - keptCount;

    if (keptCount > 0) {
      if (!matchesRecipients(draft, expected)) {
        const update = await fetch(draftUrl, {
          method: "PATCH",
          headers: { ...headers, "Content-Type": "application/json" },
          body: JSON.stringify(expected),
        });
        if (!update.ok) {
          throw new Error(`Could not filter the reply recipients (Microsoft Graph ${update.status}).`);
        }

        const check = await fetch(
          `${draftUrl}?$select=id,isDraft,toRecipients,ccRecipients,bccRecipients`,
          { headers }
        );
        if (!check.ok) {
          throw new Error(`Could not verify the reply recipients (Microsoft Graph ${check.status}).`);
        }
        const verified: ReplyDraft = await check.json();
        if (verified.id !== draft.id || !matchesRecipients(verified, expected)) {
          throw new Error("Outlook did not confirm the filtered recipient list.");
        }
      }
      return { id: draft.id, removedCount, excludedGroupCount: excludedGroups.size };
    }
  } catch (error) {
    await discardDraft(draftUrl, headers);
    throw error;
  }

  await discardDraft(draftUrl, headers);
  return null;
}

async function discardDraft(url: string, headers: { Authorization: string }) {
  try {
    const result = await fetch(url, { method: "DELETE", headers });
    if (result.ok || result.status === 404) return;
  } catch {
    // A disconnected client can't confirm deletion.
  }
  throw new Error("Could not remove the unverified reply draft. Check Drafts and discard it before retrying.");
}
