import { build as bundle } from "esbuild";
import { defineConfig, type Plugin } from "vite";
import react from "@vitejs/plugin-react";
import { readFileSync } from "node:fs";
import { resolve } from "path";
import devCerts from "office-addin-dev-certs";

// Classic Outlook runs the send handler in a JS-only runtime without module imports.
async function buildSendScript() {
  const result = await bundle({
    entryPoints: [resolve(__dirname, "src/commands/send.ts")],
    bundle: true,
    format: "iife",
    target: "es2016",
    write: false,
  });
  return result.outputFiles[0].text;
}

const publishManifest: Plugin = {
  name: "publish-manifest",
  configureServer(server) {
    server.middlewares.use("/send.js", async (_req, res, next) => {
      try {
        res.setHeader("Content-Type", "application/javascript");
        res.end(await buildSendScript());
      } catch (error) {
        next(error);
      }
    });
  },
  async generateBundle() {
    const manifest = readFileSync(resolve(__dirname, "manifest.xml"), "utf8");
    const version = manifest.match(/<Version>((?:[0-9]{1,5}\.){3}[0-9]{1,5})<\/Version>/)?.[1];
    const settingsVersions = Array.from(manifest.matchAll(/\bmanifestVersion=([0-9.]+)(?="|&amp;)/g));
    if (!version || settingsVersions.length !== 3 ||
      settingsVersions.some((match) => match[1] !== version)) {
      throw new Error("The manifest version must match all Internal Domains URLs.");
    }
    this.emitFile({ type: "asset", fileName: "send.js", source: await buildSendScript() });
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
