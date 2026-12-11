import { defineConfig, type Plugin } from "vite";
import react from "@vitejs/plugin-react";
import { readFileSync } from "node:fs";
import { resolve } from "path";
import devCerts from "office-addin-dev-certs";

const publishManifest: Plugin = {
  name: "publish-manifest",
  apply: "build",
  generateBundle() {
    const manifest = readFileSync(resolve(__dirname, "manifest.xml"), "utf8");
    const version = manifest.match(/<Version>((?:[0-9]{1,5}\.){3}[0-9]{1,5})<\/Version>/)?.[1];
    const settingsVersions = Array.from(manifest.matchAll(/\bmanifestVersion=([0-9.]+)(?="|&amp;)/g));
    if (!version || settingsVersions.length !== 2 ||
      settingsVersions.some((match) => match[1] !== version)) {
      throw new Error("The manifest version must match both Internal Domains URLs.");
    }
    this.emitFile({ type: "asset", fileName: "manifest.xml", source: manifest });
    this.emitFile({
      type: "asset",
      fileName: "manifest-version.json",
      source: JSON.stringify({ version }),
    });
  },
};

async function getHttpsConfig() {
  try {
    const httpsOptions = await devCerts.getHttpsServerOptions();
    return {
      ca: httpsOptions.ca,
      key: httpsOptions.key,
      cert: httpsOptions.cert,
    };
  } catch {
    return undefined;
  }
}

export default defineConfig(async ({ command }) => {
  const https = command === "serve" ? await getHttpsConfig() : undefined;

  return {
    base: "./",
    plugins: [react(), publishManifest],
    server: {
      port: 3000,
      https,
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
    },
    build: {
      outDir: "dist",
      emptyOutDir: true,
      rollupOptions: {
        input: {
          taskpane: resolve(__dirname, "src/taskpane/index.html"),
          replyAuth: resolve(__dirname, "src/taskpane/reply-auth.html"),
          commands: resolve(__dirname, "src/commands/commands.html"),
        },
      },
    },
  };
});
