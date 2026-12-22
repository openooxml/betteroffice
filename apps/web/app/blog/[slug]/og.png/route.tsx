import { ImageResponse } from "next/og";
import { OG_SIZE, authorNames, blogPosts, formatDate } from "../../../../lib/blog";
import { ogCard } from "../../../../../../shared/site/og-card";

export const dynamic = "force-static";

export function generateStaticParams() {
  return blogPosts().map((post) => ({ slug: post.slug }));
}

export async function GET(_request: Request, { params }: { params: Promise<{ slug: string }> }) {
  const { slug } = await params;
  const post = blogPosts().find((candidate) => candidate.slug === slug);
  if (!post) return new Response("Not found\n", { status: 404 });
  return new ImageResponse(
    ogCard(post.title, "BetterOffice blog", `${formatDate(post.date)} · ${authorNames(post)}`),
    { ...OG_SIZE, headers: { "Cache-Control": "public, max-age=0, s-maxage=86400" } },
  );
}
