import { useEffect, useState } from "react";
import {
  Button,
  Checkbox,
  Divider,
  Input,
  MessageBar,
  MessageBarBody,
  Spinner,
  Text,
  Title3,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import {
  Add24Regular,
  Delete20Regular,
  PersonDelete24Regular,
} from "@fluentui/react-icons";
import { parseDomainList } from "../core/domainMatcher";
import { removeExternalParticipants } from "../core/outlookComposeService";
import {
  AddInSettings,
  DEFAULT_SETTINGS,
  loadSettings,
  saveSettings,
} from "../core/settingsStore";

const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    gap: "14px",
    padding: "16px",
    minHeight: "100vh",
    boxSizing: "border-box",
    backgroundColor: tokens.colorNeutralBackground1,
  },
  inputRow: {
    display: "flex",
    gap: "8px",
  },
  inputField: {
    flexGrow: 1,
  },
  domainList: {
    display: "flex",
    flexDirection: "column",
    gap: "6px",
  },
  domainItem: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    padding: "6px 10px",
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground2,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  checkboxGroup: {
    display: "flex",
    flexDirection: "column",
    gap: "6px",
  },
  muted: {
    color: tokens.colorNeutralForeground3,
  },
});

export default function App() {
  const styles = useStyles();
  const [settings, setSettings] = useState<AddInSettings>(DEFAULT_SETTINGS);
  const [loading, setLoading] = useState(true);
  const [domainInput, setDomainInput] = useState("");
  const [statusMessage, setStatusMessage] = useState<{
    intent: "success" | "warning" | "error" | "info";
    text: string;
  } | null>(null);
  const [runningAction, setRunningAction] = useState(false);

  const isInOutlookCompose = Boolean(
    typeof Office !== "undefined" && Office.context?.mailbox?.item
  );

  useEffect(() => {
    let mounted = true;
    loadSettings()
      .then((loaded) => {
        if (mounted) {
          setSettings(loaded);
          setLoading(false);
        }
      })
      .catch((err) => {
        if (mounted) {
          setStatusMessage({
            intent: "error",
            text:
              err instanceof Error
                ? err.message
                : "Could not load saved settings.",
          });
          setLoading(false);
        }
      });
    return () => {
      mounted = false;
    };
  }, []);

  async function persist(next: AddInSettings, confirmationText?: string) {
    setSettings(next);
    try {
      await saveSettings(next);
      if (confirmationText) {
        setStatusMessage({ intent: "success", text: confirmationText });
      }
    } catch (err) {
      setStatusMessage({
        intent: "error",
        text:
          err instanceof Error ? err.message : "Failed to save configuration.",
      });
    }
  }

  function handleAddDomains() {
    const { valid, invalid } = parseDomainList(domainInput);

    if (valid.length === 0 && invalid.length === 0) {
      return;
    }

    if (invalid.length > 0 && valid.length === 0) {
      setStatusMessage({
        intent: "warning",
        text: `Invalid domain(s): ${invalid.join(", ")}`,
      });
      return;
    }

    const existing = new Set(settings.internalDomains);
    const newlyAdded = valid.filter((d) => !existing.has(d));
    const updatedDomains = [...settings.internalDomains, ...newlyAdded];

    setDomainInput("");
    const msg =
      invalid.length > 0
        ? `Added ${newlyAdded.length} domain(s). Skipped invalid: ${invalid.join(", ")}`
        : newlyAdded.length > 0
          ? `Added ${newlyAdded.join(", ")}.`
          : "Domain(s) already in list.";

    void persist({ ...settings, internalDomains: updatedDomains }, msg);
  }

  function handleRemoveDomain(domainToRemove: string) {
    const updatedDomains = settings.internalDomains.filter(
      (d) => d !== domainToRemove
    );
    void persist(
      { ...settings, internalDomains: updatedDomains },
      `Removed ${domainToRemove}.`
    );
  }

  async function handleRunNow() {
    setRunningAction(true);
    try {
      const outcome = await removeExternalParticipants();
      setStatusMessage({
        intent: outcome.noDomainsConfigured ? "warning" : "success",
        text: outcome.summaryText,
      });
    } catch (err) {
      setStatusMessage({
        intent: "error",
        text:
          err instanceof Error
            ? err.message
            : "Failed to remove external participants.",
      });
    } finally {
      setRunningAction(false);
    }
  }

  if (loading) {
    return (
      <div className={styles.container}>
        <Spinner label="Loading internal domains..." />
      </div>
    );
  }

  return (
    <div className={styles.container}>
      <div>
        <Title3>Internal Domains</Title3>
        <Text size={200} block className={styles.muted}>
          Recipients outside these domains are removed from To, CC, and BCC when
          you click Remove External.
        </Text>
      </div>

      {statusMessage && (
        <MessageBar intent={statusMessage.intent}>
          <MessageBarBody>{statusMessage.text}</MessageBarBody>
        </MessageBar>
      )}

      <div className={styles.inputRow}>
        <Input
          className={styles.inputField}
          placeholder="e.g. mydomain.com, mydomain2.com"
          value={domainInput}
          onChange={(_, data) => setDomainInput(data.value)}
          onKeyDown={(e) => {
            if (e.key === "Enter") {
              handleAddDomains();
            }
          }}
        />
        <Button
          appearance="primary"
          icon={<Add24Regular />}
          onClick={handleAddDomains}
        >
          Add
        </Button>
      </div>

      <div className={styles.domainList}>
        {settings.internalDomains.length === 0 ? (
          <Text size={200} className={styles.muted}>
            No internal domains configured yet. Add at least one domain above.
          </Text>
        ) : (
          settings.internalDomains.map((domain) => (
            <div key={domain} className={styles.domainItem}>
              <Text weight="medium">{domain}</Text>
              <Button
                appearance="subtle"
                size="small"
                aria-label={`Remove ${domain}`}
                icon={<Delete20Regular />}
                onClick={() => handleRemoveDomain(domain)}
              />
            </div>
          ))
        )}
      </div>

      <Divider />

      <div className={styles.checkboxGroup}>
        <Checkbox
          checked={settings.includeSubdomains}
          label="Treat subdomains as internal (e.g. mail.mydomain.com)"
          onChange={(_, data) => {
            void persist({
              ...settings,
              includeSubdomains: Boolean(data.checked),
            });
          }}
        />
        <Checkbox
          checked={settings.keepUnresolved}
          label="Keep unresolved recipients without an email address"
          onChange={(_, data) => {
            void persist({
              ...settings,
              keepUnresolved: Boolean(data.checked),
            });
          }}
        />
      </div>

      <Divider />

      <Button
        appearance="primary"
        icon={<PersonDelete24Regular />}
        disabled={!isInOutlookCompose || runningAction}
        onClick={handleRunNow}
      >
        {runningAction
          ? "Removing External..."
          : "Remove External Participants Now"}
      </Button>

      {!isInOutlookCompose && (
        <Text size={200} className={styles.muted}>
          Open this pane inside an Outlook compose window to run the cleanup
          action directly.
        </Text>
      )}
    </div>
  );
}
