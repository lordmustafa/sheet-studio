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
      htmlHandling: "none",
      notFoundHandling: "single-page-application",
      runWorkerFirst: [
        "/",
        "/landing",
        "/landing/",
        "/landing.html",
        "/app",
        "/app/",
        "/index.html",
        "/SheetStudio_Cloud_Manifest.xml",
        "/robots.txt",
        "/sitemap.xml",
        "/addin",
        "/addin/",
        "/addin.html",
      ],
    },
    env: {
      ASSETS: bindings.assets(),
    },
  },
});
