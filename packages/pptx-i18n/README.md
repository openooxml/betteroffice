# @betteroffice/pptx-i18n

UI strings, locale types and translation helpers for the
[`@betteroffice/pptx-react`](https://www.npmjs.com/package/@betteroffice/pptx-react) editor. `en` defines
the strings; the other locales override them.

## Install

```bash
bun add @betteroffice/pptx-i18n
```

## Usage

Pass a locale to the editor's `i18n` prop:

```tsx
import { de } from '@betteroffice/pptx-i18n';
import { PptxEditor, type PptxAsyncEditorProps } from '@betteroffice/pptx-react';

export function Editor({ file, fonts }: Pick<PptxAsyncEditorProps, 'file' | 'fonts'>) {
  return <PptxEditor file={file} fonts={fonts} i18n={de} />;
}
```

Override individual strings by spreading a locale. Keys that are missing or `null` in an override fall
back to English.

```ts
const custom = { ...de, toolbar: { ...de.toolbar, addSlide: 'Neue Folie' } };
```

## Locales

`en` (source), `ar`, `da`, `de`, `es`, `fr`, `he`, `hi`, `id`, `it`, `ja`, `ko`, `nl`, `pl`, `pt-BR`, `ru`,
`tr`, `uk`, `vi`, `zh-CN` and `zh-TW`. The exports for `pt-BR`, `zh-CN` and `zh-TW` are `ptBR`,
`zhCN` and `zhTW`. A string a locale has not translated yet appears in English.

Each locale is also its own subpath, for example `@betteroffice/pptx-i18n/pl`, so an app that picks
the locale at runtime can load only the one it needs. `locales` maps every tag to its strings and
bundles all of them.

## Helpers

The package exports the types `LocaleStrings`, `PartialLocaleStrings`, `Translations`,
`TranslationKey`, `LocaleCode` and `TFunction`, and the functions `createT` and `deepMerge`.
Outside React, build a typed `t()` directly:

```ts
import { createT, deepMerge, en, de, type LocaleStrings } from '@betteroffice/pptx-i18n';

const t = createT(deepMerge(en, de) as LocaleStrings, 'de');
t('toolbar.addSlide'); // 'Folie hinzufügen'
```

## Documentation

- [JavaScript guide](https://docs.betteroffice.dev/docs/javascript)
- [`@betteroffice/pptx-react`](https://www.npmjs.com/package/@betteroffice/pptx-react)
- [Changelog](https://github.com/openooxml/betteroffice/blob/main/packages/pptx-i18n/CHANGELOG.md)
