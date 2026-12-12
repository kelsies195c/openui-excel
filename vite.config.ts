import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { defineConfig } from "vite";
import { chatProxyPlugin } from "./src/server/dev-proxy";

// Plain HTTP by default. Excel sideload needs HTTPS: set HTTPS_CERT and HTTPS_KEY to a
// certificate you trust (see README). Do not install a system CA.
const { HTTPS_CERT, HTTPS_KEY } = process.env;
const https = HTTPS_CERT && HTTPS_KEY ? { cert: readFileSync(HTTPS_CERT), key: readFileSync(HTTPS_KEY) } : undefined;

export default defineConfig({
  plugins: [chatProxyPlugin()],
  root: resolve(__dirname),
  publicDir: "public",
  build: {
    outDir: "dist",
    emptyOutDir: true,
    rollupOptions: {
      input: resolve(__dirname, "taskpane.html"),
    },
  },
  server: {
    port: 3000,
    host: "127.0.0.1",
    strictPort: true,
    https,
  },
});
