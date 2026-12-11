import { useEffect, useState } from "react";
import { Link, MessageBar, MessageBarBody } from "@fluentui/react-components";
import { getAvailableManifestUpdate } from "../core/manifestUpdate";

export default function ManifestUpdateNotice() {
  const [availableVersion, setAvailableVersion] = useState<string | null>(null);

  useEffect(() => {
    if (import.meta.env.DEV) return;

    let mounted = true;
    void getAvailableManifestUpdate(new URL(window.location.href)).then((version) => {
      if (mounted) setAvailableVersion(version);
    });
    return () => { mounted = false; };
  }, []);

  if (!availableVersion) return null;

  return (
    <MessageBar intent="info">
      <MessageBarBody>
        Internal Guard {availableVersion} is available.{" "}
        <Link href={new URL("../../manifest.xml", window.location.href).href} download="manifest.xml">
          Download updated manifest
        </Link>
      </MessageBarBody>
    </MessageBar>
  );
}
