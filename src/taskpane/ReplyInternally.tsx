import { useCallback, useEffect, useRef, useState } from "react";
import {
  Button,
  MessageBar,
  MessageBarBody,
  Text,
  Title3,
  makeStyles,
} from "@fluentui/react-components";
import { ArrowReplyAll24Regular } from "@fluentui/react-icons";
import { createInternalReplyDraft } from "../core/internalReplyService";
import { isDistributionList } from "../core/recipientFilter";
import { loadSettings } from "../core/settingsStore";
import { getReplyAccessToken, replyClientId } from "./replyAuth";

const useStyles = makeStyles({
  pane: { display: "flex", flexDirection: "column", gap: "12px", padding: "12px" },
});

function getReadMessage(): Office.MessageRead | undefined {
  if (typeof Office === "undefined") return;
  const item = Office.context?.mailbox?.item;
  if (item?.itemType === Office.MailboxEnums.ItemType.Message && "displayReplyAllForm" in item) {
    return item;
  }
}

async function openReplyDraft(mailbox: Office.Mailbox, graphId: string) {
  const ewsId = mailbox.convertToEwsId(graphId, Office.MailboxEnums.RestVersion.v2_0);
  if (!mailbox.displayMessageFormAsync) {
    mailbox.displayMessageForm(ewsId);
    return;
  }

  await new Promise<void>((resolve, reject) => {
    mailbox.displayMessageFormAsync(ewsId, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
      } else {
        reject(new Error("Outlook could not open the draft."));
      }
    });
  });
}

export default function ReplyInternally({ openOnLaunch }: { openOnLaunch: boolean }) {
  const styles = useStyles();
  const running = useRef(false);
  const startedOnLaunch = useRef(false);
  const [busy, setBusy] = useState(false);
  const [draftId, setDraftId] = useState<string>();
  const [status, setStatus] = useState<{
    intent: "success" | "warning" | "error";
    text: string;
  }>();
  const item = getReadMessage();

  const handleReply = useCallback(async () => {
    if (!item || !replyClientId || running.current) return;
    running.current = true;
    setBusy(true);
    setStatus(undefined);
    let filteredDraftId = draftId;
    try {
      const mailbox = Office.context.mailbox;
      if (!filteredDraftId) {
        const ownAddress = mailbox.userProfile.emailAddress;
        const sourceId = mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0);
        const groupAddresses = [item.from, ...item.to, ...item.cc]
          .filter((recipient) => recipient && isDistributionList(recipient))
          .map((recipient) => recipient.emailAddress);
        const settings = await loadSettings();
        if (settings.internalDomains.length === 0) {
          throw new Error("Open Internal Domains from an Outlook compose window and configure at least one domain.");
        }
        const accessToken = await getReplyAccessToken(ownAddress);
        const draft = await createInternalReplyDraft({
          accessToken,
          sourceId,
          ownAddress,
          groupAddresses,
          settings,
        });
        if (!draft) {
          setStatus({ intent: "warning", text: "No eligible internal recipients found." });
          return;
        }
        filteredDraftId = draft.id;
        setDraftId(draft.id);
        await openReplyDraft(mailbox, draft.id);
        const groupNote = draft.excludedGroupCount
          ? ` Skipped ${draft.excludedGroupCount} known distribution list(s).`
          : "";
        setStatus({
          intent: "success",
          text: `Reply saved in Drafts. ${draft.removedCount} recipient(s) excluded.${groupNote} Edit it from Drafts if it doesn't open in compose mode.`,
        });
      } else {
        await openReplyDraft(mailbox, filteredDraftId);
        setStatus({ intent: "success", text: "Your internal reply is saved in Drafts." });
      }
    } catch (error) {
      setStatus(filteredDraftId
        ? { intent: "warning", text: "The filtered reply is in Drafts. Open it there if Outlook couldn't display it." }
        : { intent: "error", text: error instanceof Error ? error.message : "Could not create the internal reply." });
    } finally {
      running.current = false;
      setBusy(false);
    }
  }, [draftId, item]);

  useEffect(() => {
    if (!openOnLaunch || !item || !replyClientId || startedOnLaunch.current) return;
    startedOnLaunch.current = true;
    void handleReply();
  }, [handleReply, item, openOnLaunch]);

  const unavailable = !item
    ? "Open a received email in Outlook to use Reply Internally."
    : !replyClientId
      ? "Reply Internally needs a Microsoft Entra application ID configured by the add-in administrator."
      : null;

  return (
    <section className={styles.pane}>
      <Title3>Reply Internally</Title3>
      <Text>Create an unsent reply with eligible internal recipients from this conversation.</Text>
      {unavailable ? (
        <MessageBar intent="warning"><MessageBarBody>{unavailable}</MessageBarBody></MessageBar>
      ) : (
        <Button
          appearance="primary"
          icon={<ArrowReplyAll24Regular />}
          onClick={handleReply}
          disabled={busy}
        >
          {busy ? "Preparing reply…" : draftId ? "Open draft" : "Create internal reply"}
        </Button>
      )}
      {status && (
        <MessageBar intent={status.intent}><MessageBarBody>{status.text}</MessageBarBody></MessageBar>
      )}
    </section>
  );
}
