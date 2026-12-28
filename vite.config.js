import { defineConfig } from "vite";
import { fileURLToPath } from "node:url";

export default defineConfig({
  server: {
    allowedHosts: ["40d0b79e-582c-46e2-8618-f79ecc0e5491--4173.southcentralus.adcproxy.io"]
  },
  build: {
    rollupOptions: {
      input: {
        main: fileURLToPath(new URL("./index.html", import.meta.url)),
        projection: fileURLToPath(new URL("./projection.html", import.meta.url))
      }
    }
  }
});
