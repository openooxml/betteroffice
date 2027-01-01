import path from "node:path";
import type { NextConfig } from "next";
import { SITES } from "./lib/sites";

const root = path.resolve(import.meta.dirname, "../..");
const installed = (file: string) => `./node_modules/${file}`;

/** `bun run export` writes plain files; hosts are then told apart by folder, not by rewrite. */
const exporting = process.env.SITES_EXPORT === "1";

const config: NextConfig = {
  output: exporting ? "export" : undefined,
  reactStrictMode: true,
  poweredByHeader: false,
  agentRules: false,
  devIndicators: false,
  turbopack: {
    root,
    resolveAlias: {
      "@betteroffice/fonts": installed("@betteroffice/fonts/dist/index.js"),
      "@betteroffice/pptx-react": installed("@betteroffice/pptx-react/dist/index.js"),
      "@betteroffice/xlsx-react": installed("@betteroffice/xlsx-react/dist/index.js"),
      "@betteroffice/docx-react": installed("@betteroffice/docx-react/dist/index.mjs"),
    },
  },
  ...(!exporting && {
    // Rules in beforeFiles run one after the other, so the root rule has to come last.
    async rewrites() {
      return {
        beforeFiles: SITES.flatMap((site) =>
          [site.host, `${site.key}.localhost`].flatMap((host) => [
            {
              source: "/:path((?!_next/|samples/|img/|__next).+)",
              has: [{ type: "host" as const, value: host }],
              destination: `/${site.key}/:path`,
            },
            { source: "/", has: [{ type: "host" as const, value: host }], destination: `/${site.key}` },
          ]),
        ),
        afterFiles: [],
        fallback: [],
      };
    },
  }),
};

export default config;
