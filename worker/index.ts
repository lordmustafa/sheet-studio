import { env } from "cloudflare:workers";
import manifestTemplate from "../addin/manifest.cloud.xml?raw";

function renderManifest(origin: string): string {
  const cleanOrigin = origin.replace(/\/+$/, "");
  return manifestTemplate
    .replaceAll("https://lordmustafa.github.io/sheet-studio", cleanOrigin)
    .replaceAll("https://lordmustafa.github.io", cleanOrigin)
    .replaceAll("__SITE_BASE_URL__", cleanOrigin)
    .replaceAll("__SITE_ORIGIN__", cleanOrigin);
}

function renderRobots(origin: string): string {
  const cleanOrigin = origin.replace(/\/+$/, "");
  return `User-agent: *\nAllow: /\n\nSitemap: ${cleanOrigin}/sitemap.xml\n`;
}

function renderSitemap(origin: string): string {
  const cleanOrigin = origin.replace(/\/+$/, "");
  return `<?xml version="1.0" encoding="UTF-8"?>
<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">
  <url>
    <loc>${cleanOrigin}/</loc>
    <changefreq>weekly</changefreq>
    <priority>1.0</priority>
  </url>
  <url>
    <loc>${cleanOrigin}/index.html</loc>
    <changefreq>weekly</changefreq>
    <priority>0.95</priority>
  </url>
  <url>
    <loc>${cleanOrigin}/addin.html</loc>
    <changefreq>weekly</changefreq>
    <priority>0.9</priority>
  </url>
</urlset>
`;
}

const SECURITY_HEADERS: Record<string, string> = {
  "strict-transport-security": "max-age=31536000; includeSubDomains",
  "x-content-type-options": "nosniff",
  "referrer-policy": "strict-origin-when-cross-origin",
  "x-frame-options": "DENY",
};

export default {
  async fetch(request: Request): Promise<Response> {
    const url = new URL(request.url);
    const { pathname, origin, search } = url;

    if (pathname === "/") {
      const landingUrl = new URL("/landing.html", origin);
      return env.ASSETS.fetch(new Request(landingUrl, request));
    }

    if (pathname === "/app" || pathname === "/app/") {
      return Response.redirect(`${origin}/index.html${search}`, 302);
    }

    if (pathname === "/SheetStudio_Cloud_Manifest.xml") {
      return new Response(renderManifest(origin), {
        headers: {
          ...SECURITY_HEADERS,
          "content-type": "application/xml; charset=utf-8",
          "cache-control": "public, max-age=300",
        },
      });
    }

    if (pathname === "/robots.txt") {
      return new Response(renderRobots(origin), {
        headers: {
          ...SECURITY_HEADERS,
          "content-type": "text/plain; charset=utf-8",
          "cache-control": "public, max-age=300",
        },
      });
    }

    if (pathname === "/sitemap.xml") {
      return new Response(renderSitemap(origin), {
        headers: {
          ...SECURITY_HEADERS,
          "content-type": "application/xml; charset=utf-8",
          "cache-control": "public, max-age=300",
        },
      });
    }

    if (pathname === "/addin") {
      return Response.redirect(`${origin}/addin.html`, 302);
    }

    return env.ASSETS.fetch(request);
  },
} satisfies ExportedHandler;
