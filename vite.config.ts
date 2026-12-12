import { resolve } from "node:path";
import { defineConfig } from "vite";

// Plain HTTP. Excel sideload needs HTTPS; see README. Do not install a system CA.
export default defineConfig({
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
  },
});
