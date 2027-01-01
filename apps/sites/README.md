# Sites

One Next.js app that builds three static sites: docx-editor.ai, xlsx-editor.ai and pptx-editor.ai. It uses the published
packages from npm, not the workspace, so it has its own lockfile.

```sh
bun install
bun run dev        # http://docx.localhost:3000, http://xlsx.localhost:3000, http://pptx.localhost:3000
bun run export     # the finished sites in dist/
```

After a release, set the new versions in `engine.json`, then run `bun run engine` and `bun run measure`. `measure` writes the
figures that the pages print and fails when a stated limit is no longer true.
