import {
  filterAllRecipientFields,
  formatRemovalSummary,
} from "./recipientFilter";
import { applySensitivityLabelIfConfigured } from "./sensitivityService";
import { loadSettings } from "./settingsStore";

const NOTIFICATION_KEY = "removeExternalStatus";

function getRecipientsAsync(
  field: Office.Recipients
): Promise<Office.EmailAddressDetails[]> {
  return new Promise((resolve, reject) => {
    field.getAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value || []);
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
    const details: Office.NotificationMessageDetails = isError
      ? {
          type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
          message,
        }
      : {
          type: Office.MailboxEnums.ItemNotificationMessageType
            .InformationalMessage,
          message,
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
  noDomainsConfigured: boolean;
}

/**
 * Loads the user's internal domain configuration, filters To/CC/BCC on the active
 * compose message, updates any modified fields, and posts a status notification.
 */
export async function removeExternalParticipants(): Promise<RemoveExternalOutcome> {
  const item = Office.context?.mailbox?.item as
    | Office.MessageCompose
    | undefined;

  if (!item || !item.to || !item.cc || !item.bcc) {
    throw new Error(
      "This action is only available when composing an email message."
    );
  }

  const settings = await loadSettings();

  if (settings.internalDomains.length === 0) {
    const msg =
      "No internal domains configured. Open 'Internal Domains' to add at least one.";
    await showComposeNotification(item, msg, true);
    return {
      summaryText: msg,
      totalRemoved: 0,
      noDomainsConfigured: true,
    };
  }

  const [toList, ccList, bccList] = await Promise.all([
    getRecipientsAsync(item.to),
    getRecipientsAsync(item.cc),
    getRecipientsAsync(item.bcc),
  ]);

  const summary = filterAllRecipientFields(
    { to: toList, cc: ccList, bcc: bccList },
    {
      internalDomains: settings.internalDomains,
      includeSubdomains: settings.includeSubdomains,
      keepUnresolved: settings.keepUnresolved,
    }
  );

  const updates: Promise<void>[] = [];
  if (summary.to.changed) {
    updates.push(setRecipientsAsync(item.to, summary.to.kept));
  }
  if (summary.cc.changed) {
    updates.push(setRecipientsAsync(item.cc, summary.cc.kept));
  }
  if (summary.bcc.changed) {
    updates.push(setRecipientsAsync(item.bcc, summary.bcc.kept));
  }

  if (updates.length > 0) {
    await Promise.all(updates);
  }

  const labelOutcome = await applySensitivityLabelIfConfigured(
    item,
    settings.targetSensitivityLabelId
  );

  let summaryText = formatRemovalSummary(summary);
  if (labelOutcome.applied) {
    summaryText = `${summaryText} Sensitivity label updated.`;
  } else if (labelOutcome.errorMessage) {
    summaryText = `${summaryText} (${labelOutcome.errorMessage})`;
  }

  await showComposeNotification(item, summaryText, false);

  return {
    summaryText,
    totalRemoved: summary.totalRemoved,
    noDomainsConfigured: false,
  };
}
