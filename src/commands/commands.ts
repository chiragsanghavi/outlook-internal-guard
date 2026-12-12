import "./send";
import {
  removeExternalParticipants,
  showComposeNotification,
} from "../core/outlookComposeService";

async function removeExternalAction(event: Office.AddinCommands.Event) {
  try {
    await removeExternalParticipants();
  } catch (error) {
    const item = Office.context?.mailbox?.item as
      | Office.MessageCompose
      | undefined;
    if (item?.notificationMessages) {
      const message =
        error instanceof Error
          ? error.message
          : "Failed to remove external participants.";
      await showComposeNotification(item, message, true);
    }
  } finally {
    event.completed();
  }
}

Office.onReady(() => {
  Office.actions.associate("removeExternalAction", removeExternalAction);
});
