import { readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import type { NextConfig } from "next";
import { createMDX } from "fumadocs-mdx/next";
import { initOpenNextCloudflareForDev } from "@opennextjs/cloudflare";

const withMDX = createMDX();

function hasPublishedPost(): boolean {
  try {
    const dir = join(process.cwd(), "../web", process.env.BETTEROFFICE_BLOG_DIR ?? "content/blog");
    return readdirSync(dir).some((file) => {
      if (!file.endsWith(".md")) return false;
      const source = readFileSync(join(dir, file), "utf8");
      const frontmatter = source.match(/^---\r?\n([\s\S]*?)\r?\n---[ \t]*(?:\r?\n|$)/)?.[1];
      if (!frontmatter) return false;
      const firstKey = frontmatter.match(/^( *)["']?[a-zA-Z]+["']?[ \t]*:/m);
      if (!firstKey) return false;
      const draft = frontmatter.match(new RegExp(`^${firstKey[1]}(?:draft|"draft"|'draft')[ \\t]*:(.*)$`, "m"));
      return !draft || /^\s*false\s*(?:#.*)?$/i.test(draft[1]);
    });
  } catch {
    return false;
  }
}

const config: NextConfig = {
  reactStrictMode: true,
  env: { BETTEROFFICE_BLOG_LIVE: String(hasPublishedPost()) },
};

export default withMDX(config);

if (process.env.NODE_ENV === "development") {
  initOpenNextCloudflareForDev();
}
