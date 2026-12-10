import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { resolve } from "path";
import devCerts from "office-addin-dev-certs";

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
    plugins: [react()],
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
