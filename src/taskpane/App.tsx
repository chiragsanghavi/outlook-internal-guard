import { useEffect, useState } from "react";
import {
  Button,
  Checkbox,
  Divider,
  Input,
  Label,
  MessageBar,
  MessageBarBody,
  Select,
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
  Settings20Regular,
} from "@fluentui/react-icons";
import { parseDomainList } from "../core/domainMatcher";
import ManifestUpdateNotice from "./ManifestUpdateNotice";
import { removeExternalParticipants } from "../core/outlookComposeService";
import {
  getAvailableSensitivityLabels,
  SensitivityLabelOption,
} from "../core/sensitivityService";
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
    gap: "12px",
    padding: "12px",
    maxWidth: "280px",
    minHeight: "100vh",
    boxSizing: "border-box",
    backgroundColor: tokens.colorNeutralBackground1,
  },
  twoButtonRow: {
    display: "grid",
    gridTemplateColumns: "1fr 1fr",
    gap: "8px",
  },
  inputRow: {
    display: "flex",
    flexDirection: "column",
    gap: "6px",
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
    padding: "6px 8px",
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground2,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  section: {
    display: "flex",
    flexDirection: "column",
    gap: "8px",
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
  const [showSettings, setShowSettings] = useState(true);
  const [sensitivityLabels, setSensitivityLabels] = useState<
    SensitivityLabelOption[]
  >([]);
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
    Promise.all([loadSettings(), getAvailableSensitivityLabels()])
      .then(([loaded, labels]) => {
        if (mounted) {
          setSettings(loaded);
          setSensitivityLabels(labels);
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
        intent: outcome.intent,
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
        <Spinner label="Loading Internal Guard..." />
      </div>
    );
  }

  return (
    <div className={styles.container}>
      <div>
        <Title3>Internal Guard</Title3>
        <Text size={200} block className={styles.muted}>
          Resolve recipient names before running cleanup. Outlook exposes resolved addresses.
        </Text>
      </div>

      {/* Two-button-wide primary action bar */}
      <div className={styles.twoButtonRow}>
        <Button
          appearance="primary"
          size="small"
          icon={<PersonDelete24Regular />}
          disabled={!isInOutlookCompose || runningAction}
          onClick={handleRunNow}
        >
          {runningAction ? "Removing..." : "Remove Ext."}
        </Button>
        <Button
          appearance="secondary"
          size="small"
          icon={<Settings20Regular />}
          onClick={() => setShowSettings((prev) => !prev)}
        >
          {showSettings ? "Hide Config" : "Show Config"}
        </Button>
      </div>

      {statusMessage && (
        <MessageBar intent={statusMessage.intent}>
          <MessageBarBody>{statusMessage.text}</MessageBarBody>
        </MessageBar>
      )}

      {!isInOutlookCompose && (
        <Text size={200} className={styles.muted}>
          Open this pane in an Outlook compose window to run cleanup directly.
        </Text>
      )}

      {showSettings && (
        <>
          <ManifestUpdateNotice />
          <Divider />

          <div className={styles.inputRow}>
            <Label htmlFor="domain-input" weight="semibold">
              Internal Domains
            </Label>
            <Input
              id="domain-input"
              placeholder="mydomain.com, mydomain2.com"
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
              size="small"
              icon={<Add24Regular />}
              onClick={handleAddDomains}
            >
              Add Domain
            </Button>
          </div>

          <div className={styles.domainList}>
            {settings.internalDomains.length === 0 ? (
              <Text size={200} className={styles.muted}>
                No internal domains configured yet.
              </Text>
            ) : (
              settings.internalDomains.map((domain) => (
                <div key={domain} className={styles.domainItem}>
                  <Text size={200} weight="medium">
                    {domain}
                  </Text>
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

          <div className={styles.section}>
            <Checkbox
              checked={settings.includeSubdomains}
              label="Treat subdomains as internal"
              onChange={(_, data) => {
                void persist({
                  ...settings,
                  includeSubdomains: Boolean(data.checked),
                });
              }}
            />
          </div>

          <Divider />

          <div className={styles.section}>
            <Label htmlFor="sensitivity-select" weight="semibold">
              Label to apply after Remove External
            </Label>
            {sensitivityLabels.length > 0 ? (
              <Select
                id="sensitivity-select"
                value={settings.targetSensitivityLabelId ?? ""}
                onChange={(_, data) => {
                  const nextId = data.value ? data.value : undefined;
                  void persist(
                    { ...settings, targetSensitivityLabelId: nextId },
                    nextId
                      ? "Sensitivity label preference saved."
                      : "Sensitivity label cleared."
                  );
                }}
              >
                <option value="">None (don't change)</option>
                {sensitivityLabels.map((label) => (
                  <option key={label.id} value={label.id}>
                    {label.name}
                  </option>
                ))}
              </Select>
            ) : (
              <Text size={200} className={styles.muted}>
                No Purview sensitivity labels available in this Outlook
                client/account.
              </Text>
            )}
          </div>
          <Divider />
          <div className={styles.section}>
            <Label htmlFor="send-label" weight="semibold">Before sending</Label>
            {new URLSearchParams(window.location.search).get("sendCheck") === "1" ? (
              <>
                <Text size={200}>
                  Choose the label that marks a message as internal. Sending stops
                  if To, Cc, or Bcc includes an address outside your internal domains.
                  Group members are not checked.
                </Text>
                <Select
                  id="send-label"
                  value={settings.internalSendLabelId ?? ""}
                  disabled={!sensitivityLabels.length && !settings.internalSendLabelId}
                  onChange={(_, data) => {
                    void persist(
                      { ...settings, internalSendLabelId: data.value || undefined },
                      data.value ? "Send check saved." : "Send check turned off."
                    );
                  }}
                >
                  <option value="">Off</option>
                  {settings.internalSendLabelId &&
                    !sensitivityLabels.some(label => label.id === settings.internalSendLabelId) && (
                      <option value={settings.internalSendLabelId}>Saved label unavailable</option>
                    )}
                  {sensitivityLabels.map(label => (
                    <option key={label.id} value={label.id}>{label.name}</option>
                  ))}
                </Select>
              </>
            ) : (
              <Text size={200}>
                Send checks require manifest 1.2.0.0 or later and Outlook with Mailbox 1.13 support.
              </Text>
            )}
          </div>
        </>
      )}
    </div>
  );
}
