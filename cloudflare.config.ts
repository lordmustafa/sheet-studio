import { bindings, defineConfig } from "cf/config";
import * as entrypoint from "./worker/index.ts" with { type: "cf-worker" };

export default defineConfig({
  worker: {
    name: "sheet-studio",
    entrypoint,
    compatibilityDate: "2026-12-03",
    domains: ["sheet-studio.m0stafa.dev"],
    observability: {
      enabled: true,
      traces: {
        enabled: true,
      },
    },
    assets: {
      notFoundHandling: "single-page-application",
      runWorkerFirst: [
        "/",
        "/app",
        "/app/",
        "/SheetStudio_Cloud_Manifest.xml",
        "/robots.txt",
        "/sitemap.xml",
        "/addin",
      ],
    },
    env: {
      ASSETS: bindings.assets(),
    },
  },
});
