import { defineConfig, defineDocs } from 'fumadocs-mdx/config';
import { metaSchema, pageSchema } from 'fumadocs-core/source/schema';

// You can customize Zod schemas for frontmatter and `meta.json` here
// see https://fumadocs.dev/docs/mdx/collections
export const docs = defineDocs({
  dir: 'content/docs',
  docs: {
    schema: pageSchema,
    postprocess: {
      includeProcessedMarkdown: true,
    },
  },
  meta: {
    schema: metaSchema,
  },
});

const palettes = {
  light: { surface: '#f7f7f6', ink: '#555555', fg: '#0b0b0b', dim: '#6b6b6b', accent: '#047857' },
  dark: { surface: '#111111', ink: '#a6a6a6', fg: '#f2f2f0', dim: '#8c8c8c', accent: '#34d399' },
};

function theme(type: keyof typeof palettes) {
  const { surface, ink, fg, dim, accent } = palettes[type];
  return {
    name: `betteroffice-${type}`,
    type,
    colors: { 'editor.background': surface, 'editor.foreground': ink },
    tokenColors: [
      { scope: ['keyword', 'storage', 'entity.name.function'], settings: { foreground: fg } },
      { scope: 'comment', settings: { foreground: dim } },
      {
        scope: ['string.unquoted', 'meta.argument.shell', 'meta.function-call.arguments.shell', 'meta.template.expression'],
        settings: { foreground: ink },
      },
      { scope: ['string.quoted', 'string.template'], settings: { foreground: accent } },
    ],
  };
}

export default defineConfig({
  mdxOptions: {
    rehypeCodeOptions: {
      defaultColor: false,
      themes: {
        light: theme('light'),
        dark: theme('dark'),
      },
    },
  },
});
