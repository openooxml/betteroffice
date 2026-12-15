import defaultMdxComponents from 'fumadocs-ui/mdx';
import { CodeBlock, Pre } from 'fumadocs-ui/components/codeblock';
import { Tab, Tabs } from 'fumadocs-ui/components/tabs';
import type { MDXComponents } from 'mdx/types';

export function getMDXComponents(components?: MDXComponents) {
  return {
    ...defaultMdxComponents,
    Tab,
    Tabs,
    pre: ({ children, ...props }: React.ComponentPropsWithoutRef<'pre'>) => (
      <CodeBlock {...props} viewportProps={{ 'aria-label': props.title || 'Code example' }}>
        <Pre>{children}</Pre>
      </CodeBlock>
    ),
    table: (props: React.ComponentPropsWithoutRef<'table'>) => (
      <div className="post-table" role="region" tabIndex={0} aria-label={props['aria-label'] || 'Data table'}>
        <table {...props} />
      </div>
    ),
    ...components,
  } satisfies MDXComponents;
}

export const useMDXComponents = getMDXComponents;

declare global {
  type MDXProvidedComponents = ReturnType<typeof getMDXComponents>;
}
