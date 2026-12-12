import { getRecipientsAsync } from "./outlookComposeService";
import { filterAllRecipientFields } from "./recipientFilter";
import { loadSettings } from "./settingsStore";

async function checkMessage(): Promise<string | undefined> {
  const settings = await loadSettings({ initialize: false });
  if (!settings.internalSendLabelId) return;

  const item = Office.context.mailbox.item as Office.MessageCompose;
  const label = await new Promise<string>((resolve, reject) => {
    item.sensitivityLabel.getAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value ?? "");
      } else {
        reject(result.error);
      }
    });
  });
  if (label.toLowerCase() !== settings.internalSendLabelId.toLowerCase()) return;

  const [to, cc, bcc] = await Promise.all([
    getRecipientsAsync(item.to),
    getRecipientsAsync(item.cc),
    getRecipientsAsync(item.bcc),
  ]);
  const summary = filterAllRecipientFields(
    { to, cc, bcc },
    { ...settings, keepUnresolved: true }
  );
  if (summary.totalRemoved) {
    const fields = [
      summary.to.changed && "To",
      summary.cc.changed && "Cc",
      summary.bcc.changed && "Bcc",
    ].filter(Boolean).join(", ");
    return `This message is marked internal. Remove external recipients from ${fields} before sending.`;
  }
  if (summary.totalUnresolvedKept) {
    return "This message is marked internal. Resolve or remove recipients without valid email addresses before sending.";
  }
}

export async function onMessageSend(event: Office.MailboxEvent) {
  let errorMessage: string | undefined;
  try {
    errorMessage = await checkMessage();
  } catch {
    errorMessage = "Internal Guard couldn't verify the sensitivity label or recipients. Check your settings and try sending again.";
  }
  event.completed(errorMessage ? { allowEvent: false, errorMessage } : { allowEvent: true });
}
