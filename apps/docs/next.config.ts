import { join } from "node:path";
import type { NextConfig } from "next";
import { createMDX } from "fumadocs-mdx/next";
import { initOpenNextCloudflareForDev } from "@opennextjs/cloudflare";
import { loadPosts } from "../web/lib/blog-source";

const withMDX = createMDX();
const web = join(process.cwd(), "../web");
const posts = loadPosts(join(web, process.env.BETTEROFFICE_BLOG_DIR ?? "content/blog"), {
  drafts: false,
  publicDir: join(web, "public"),
});

const config: NextConfig = {
  reactStrictMode: true,
  env: { BETTEROFFICE_BLOG_LIVE: String(posts.length > 0) },
};

export default withMDX(config);

if (process.env.NODE_ENV === "development") {
  initOpenNextCloudflareForDev();
}
