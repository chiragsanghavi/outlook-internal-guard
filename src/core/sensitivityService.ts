export interface SensitivityLabelOption {
  id: string;
  name: string;
}

/**
 * Flattens Outlook's sensitivity label hierarchy (including sublabels) into
 * selectable leaf options.
 */
export function flattenSensitivityLabels(
  labels: readonly Office.SensitivityLabelDetails[],
  parentPrefix = ""
): SensitivityLabelOption[] {
  const result: SensitivityLabelOption[] = [];

  for (const label of labels) {
    const displayName = parentPrefix
      ? `${parentPrefix} / ${label.name}`
      : label.name;

    if (Array.isArray(label.children) && label.children.length > 0) {
      result.push(...flattenSensitivityLabels(label.children, displayName));
    } else if (label.id) {
      result.push({ id: label.id, name: displayName });
    }
  }

  return result;
}

/**
 * Returns the sensitivity labels available to the current user in Outlook,
 * or an empty array if the client/tenant does not support sensitivity labels.
 */
export async function getAvailableSensitivityLabels(): Promise<
  SensitivityLabelOption[]
> {
  const catalog = Office.context?.sensitivityLabelsCatalog;
  if (!catalog || typeof catalog.getIsEnabledAsync !== "function") {
    return [];
  }

  const isEnabled = await new Promise<boolean>((resolve) => {
    catalog.getIsEnabledAsync((result) => {
      resolve(
        result.status === Office.AsyncResultStatus.Succeeded &&
          Boolean(result.value)
      );
    });
  });

  if (!isEnabled || typeof catalog.getAsync !== "function") {
    return [];
  }

  return new Promise<SensitivityLabelOption[]>((resolve) => {
    catalog.getAsync((result) => {
      if (
        result.status === Office.AsyncResultStatus.Succeeded &&
        Array.isArray(result.value)
      ) {
        resolve(flattenSensitivityLabels(result.value));
      } else {
        resolve([]);
      }
    });
  });
}

/**
 * Applies the configured sensitivity label to the compose message if supported.
 */
export async function applySensitivityLabelIfConfigured(
  item: Office.MessageCompose,
  labelId?: string
): Promise<{ applied: boolean; errorMessage?: string }> {
  if (!labelId) {
    return { applied: false };
  }

  const sensitivityApi = item.sensitivityLabel;
  if (!sensitivityApi || typeof sensitivityApi.setAsync !== "function") {
    return {
      applied: false,
      errorMessage: "Sensitivity labels are not supported in this Outlook client.",
    };
  }

  return new Promise((resolve) => {
    sensitivityApi.setAsync(labelId, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve({ applied: true });
      } else {
        resolve({
          applied: false,
          errorMessage:
            result.error?.message || "Could not apply sensitivity label.",
        });
      }
    });
  });
}
