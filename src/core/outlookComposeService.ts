import {
  filterAllRecipientFields,
  formatRemovalSummary,
  isDistributionList,
  sameRecipientAddresses,
} from "./recipientFilter";
import { applySensitivityLabelIfConfigured } from "./sensitivityService";
import { loadSettings } from "./settingsStore";

const NOTIFICATION_KEY = "removeExternalStatus";
const MAX_RECIPIENTS_PER_WRITE = 100;
const FIELDS = [
  { key: "to", name: "To" },
  { key: "cc", name: "CC" },
  { key: "bcc", name: "BCC" },
] as const;

export function getRecipientsAsync(
  field: Office.Recipients
): Promise<Office.EmailAddressDetails[]> {
  return new Promise((resolve, reject) => {
    field.getAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded && Array.isArray(result.value)) {
        resolve(result.value);
      } else {
        reject(
          new Error(result.error?.message || "Failed to read recipients.")
        );
      }
    });
  });
}

function setRecipientsAsync(
  field: Office.Recipients,
  recipients: Office.EmailAddressDetails[]
): Promise<void> {
  return new Promise((resolve, reject) => {
    const payload = recipients.map((r) => ({
      displayName: r.displayName || r.emailAddress,
      emailAddress: r.emailAddress,
    }));

    field.setAsync(payload, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
      } else {
        reject(
          new Error(result.error?.message || "Failed to update recipients.")
        );
      }
    });
  });
}

export function showComposeNotification(
  item: Office.MessageCompose,
  message: string,
  isError = false
): Promise<void> {
  return new Promise((resolve) => {
    const bannerMessage = message.length > 150 ? `${message.slice(0, 149)}…` : message;
    const details: Office.NotificationMessageDetails = isError
      ? {
          type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
          message: bannerMessage,
        }
      : {
          type: Office.MailboxEnums.ItemNotificationMessageType
            .InformationalMessage,
          message: bannerMessage,
          icon: "Icon.16x16",
          persistent: false,
        };

    item.notificationMessages.replaceAsync(NOTIFICATION_KEY, details, () => {
      resolve();
    });
  });
}

export interface RemoveExternalOutcome {
  summaryText: string;
  totalRemoved: number;
  intent: "success" | "warning";
}

/**
 * Loads the user's internal domain configuration, filters To/CC/BCC on the active
 * compose message, updates any modified fields, and posts a status notification.
 */
export async function removeExternalParticipants(): Promise<RemoveExternalOutcome> {
  const activeItem = Office.context?.mailbox?.item as
    | Office.MessageCompose
    | undefined;

  if (!activeItem || !activeItem.to || !activeItem.cc || !activeItem.bcc) {
    throw new Error(
      "This action is only available when composing an email message."
    );
  }
  const item = activeItem;

  async function finish(
    summaryText: string,
    totalRemoved = 0,
    intent: RemoveExternalOutcome["intent"] = "warning"
  ): Promise<RemoveExternalOutcome> {
    await showComposeNotification(item, summaryText, intent === "warning");
    return { summaryText, totalRemoved, intent };
  }

  const settings = await loadSettings();

  if (settings.internalDomains.length === 0) {
    return finish("No internal domains configured. Open Internal Domains to add one.");
  }

  const read = (key: typeof FIELDS[number]["key"], name: string) =>
    getRecipientsAsync(item[key]).catch(() => {
      throw new Error(`Could not read ${name}. No recipient fields were updated.`);
    });
  const [toList, ccList, bccList] = await Promise.all([
    read("to", "To"),
    read("cc", "CC"),
    read("bcc", "BCC"),
  ]);

  const original = { to: toList, cc: ccList, bcc: bccList };
  const summary = filterAllRecipientFields(original, {
    internalDomains: settings.internalDomains,
    includeSubdomains: settings.includeSubdomains,
    keepUnresolved: true,
  });
  const planned = FIELDS.filter(({ key }) => summary[key].changed);
  const problems: string[] = [];
  const incompleteFields = FIELDS.filter(({ key }) => {
    // Some desktop clients can stop returning results at either of these sizes.
    const count = original[key].length;
    return count === 500 || count === 1000;
  }).map(({ name }) => name);
  if (incompleteFields.length) {
    problems.push(`Outlook may have omitted addresses in ${incompleteFields.join(", ")}.`);
  }

  const oversized = planned.filter(({ key }) => summary[key].kept.length > MAX_RECIPIENTS_PER_WRITE)
    .map(({ name }) => name);
  if (oversized.length) {
    problems.push(`${oversized.join(", ")} would exceed the ${MAX_RECIPIENTS_PER_WRITE}-recipient write limit.`);
  }
  const invalid = planned.filter(({ key }) => summary[key].unresolvedCount > 0)
    .map(({ name }) => name);
  if (invalid.length) {
    problems.push(`Resolve addresses in ${invalid.join(", ")} first.`);
  }
  const groupFields = FIELDS.filter(({ key }) => summary[key].kept.some(isDistributionList))
    .map(({ name }) => name);
  const groupNote = groupFields.length
    ? ` Review distribution lists in ${groupFields.join(", ")}.`
    : "";
  if (problems.length) {
    return finish(`No fields updated. ${problems.join(" ")}${groupNote}`);
  }

  await Promise.allSettled(planned.map(({ key }) => setRecipientsAsync(item[key], summary[key].kept)));
  const verified = await Promise.allSettled(planned.map(({ key }) => getRecipientsAsync(item[key])));
  const updatedFields: string[] = [];
  const reviewFields: string[] = [];
  let totalRemoved = 0;
  planned.forEach(({ key, name }, index) => {
    const actual = verified[index];
    if (actual.status === "fulfilled" && sameRecipientAddresses(
      actual.value.map(({ emailAddress }) => emailAddress),
      summary[key].kept.map(({ emailAddress }) => emailAddress)
    )) {
      updatedFields.push(name);
      totalRemoved += summary[key].removed.length;
    } else {
      reviewFields.push(name);
    }
  });
  if (reviewFields.length) {
    const updated = updatedFields.length
      ? `Updated ${updatedFields.join(", ")}.`
      : "No recipient updates verified.";
    return finish(`${updated} Review ${reviewFields.join(", ")}.${groupNote}`, totalRemoved);
  }

  const labelOutcome = await applySensitivityLabelIfConfigured(
    item,
    settings.targetSensitivityLabelId
  );

  let summaryText = `${formatRemovalSummary(summary)}${groupNote}`;
  if (labelOutcome.applied) {
    summaryText = `${summaryText} Sensitivity label updated.`;
  } else if (labelOutcome.errorMessage) {
    summaryText = `${summaryText} (${labelOutcome.errorMessage})`;
  }

  const needsReview = groupFields.length > 0 || summary.totalUnresolvedKept > 0 || Boolean(labelOutcome.errorMessage);
  return finish(summaryText, totalRemoved, needsReview ? "warning" : "success");
}
