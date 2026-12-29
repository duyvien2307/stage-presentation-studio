import { defineConfig } from "vite";
import { fileURLToPath } from "node:url";
import { remoteControlPlugin } from "./server/remote-server-plugin.js";

export default defineConfig({
  plugins: [remoteControlPlugin()],
  optimizeDeps: {
    include: ["pptx-preview"]
  },
  server: {
    allowedHosts: ["40d0b79e-582c-46e2-8618-f79ecc0e5491--4173.southcentralus.adcproxy.io"]
  },
  build: {
    rollupOptions: {
      input: {
        main: fileURLToPath(new URL("./index.html", import.meta.url)),
        projection: fileURLToPath(new URL("./projection.html", import.meta.url)),
        remote: fileURLToPath(new URL("./remote.html", import.meta.url))
      }
    }
  }
});
