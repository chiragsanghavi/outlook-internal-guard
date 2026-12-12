import { extractEmailDomain, normalizeDomain } from "./domainMatcher";

export interface AddInSettings {
  internalDomains: string[];
  includeSubdomains: boolean;
  internalSendLabelId?: string;
  targetSensitivityLabelId?: string;
  initialized: boolean;
}

const SETTINGS_KEY = "removeExternalSettings";

export const DEFAULT_SETTINGS: AddInSettings = {
  internalDomains: [],
  includeSubdomains: true,
  initialized: false,
};

/**
 * Determines the initial internal domains list from the user's own email address
 * when no prior configuration has been saved.
 */
export function buildInitialSettings(userEmail?: string | null): AddInSettings {
  const userDomain = extractEmailDomain(userEmail);
  return {
    internalDomains: userDomain ? [userDomain] : [],
    includeSubdomains: true,
    initialized: true,
  };
}

/**
 * Reads settings from Office.context.roamingSettings.
 * If this is the first run, seeds internalDomains with the user's email domain and persists it unless initialization is disabled.
 */
export async function loadSettings({ initialize = true } = {}): Promise<AddInSettings> {
  const roaming = Office.context?.roamingSettings;
  const userEmail = Office.context?.mailbox?.userProfile?.emailAddress;

  if (!roaming) {
    return buildInitialSettings(userEmail);
  }

  const raw = roaming.get(SETTINGS_KEY) as Partial<AddInSettings> | undefined;

  if (!raw || !raw.initialized) {
    const initial = buildInitialSettings(userEmail);
    if (initialize) await saveSettings(initial);
    return initial;
  }

  const normalizedDomains = Array.isArray(raw.internalDomains)
    ? Array.from(
        new Set(
          raw.internalDomains
            .map((d) => normalizeDomain(String(d)))
            .filter((d): d is string => d !== null)
        )
      )
    : [];

  return {
    internalDomains: normalizedDomains,
    includeSubdomains:
      typeof raw.includeSubdomains === "boolean" ? raw.includeSubdomains : true,
    internalSendLabelId:
      typeof raw.internalSendLabelId === "string"
        ? raw.internalSendLabelId.trim() || undefined
        : undefined,
    targetSensitivityLabelId:
      typeof raw.targetSensitivityLabelId === "string" &&
      raw.targetSensitivityLabelId.trim()
        ? raw.targetSensitivityLabelId.trim()
        : undefined,
    initialized: true,
  };
}

/**
 * Persists settings to Office.context.roamingSettings.
 */
export function saveSettings(settings: AddInSettings): Promise<void> {
  return new Promise((resolve, reject) => {
    const roaming = Office.context?.roamingSettings;
    if (!roaming) {
      resolve();
      return;
    }

    const payload: AddInSettings = {
      ...settings,
      initialized: true,
    };

    roaming.set(SETTINGS_KEY, payload);
    roaming.saveAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
      } else {
        reject(new Error(result.error?.message || "Failed to save settings."));
      }
    });
  });
}
