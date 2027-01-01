import type { Piece } from "@/components/FreePackage";
import { Runnable } from "@/components/live/Runnable";
import { Code } from "@/components/Parts";
import { DOCS, REPO } from "@/lib/sites";

export const lead = (
  <>
    Tracked changes, comments, live collaboration and agent edits are often sold as an extra. Here they are free, all in{" "}
    <code>@betteroffice/docx-react</code> under Apache-2.0. <a className="textlink" href="/compare">See what is free and what costs extra</a>, or
    try the examples below.
  </>
);

export const pieces: Piece[] = [
  {
    id: "collaboration",
    title: "Live collaboration",
    text: (
      <p>
        Both people can see each other’s cursor. You provide the connection and sign-in.
        The repository includes sample relays for{" "}
        <a href={`${REPO}/tree/main/apps/relay`}>Cloudflare</a> and <a href={`${REPO}/tree/main/examples/node-relay`}>Node</a>.
      </p>
    ),
    docs: { href: `${DOCS}/docs/collaboration`, label: "Set up collaboration" },
    live: null,
    action: <a className="textlink" href="#agreement">Try it at the top</a>,
    wide: true,
  },
  {
    id: "agents",
    title: "Agent editing",
    text: (
      <p>
        An agent works with typed calls instead of keystrokes. Each call names the version it has read, so a late answer cannot
        overwrite what a person just typed. The result is a proposal, and a person decides.
      </p>
    ),
    docs: { href: `${DOCS}/docs/agents`, label: "Connect an agent" },
    live: (
      <div className="grid grid-cols-1 gap-item">
        <Runnable id="docx/agent-proposal" title="Let an agent rename your agreement" action="Let the agent propose" />
        <Code label="Or give your agent a folder, through MCP">{`bunx --package @betteroffice/agents betteroffice-mcp --root /path/to/documents`}</Code>
      </div>
    ),
  },
  {
    id: "tracked-changes",
    title: "Tracked changes",
    text: (
      <p>
        People suggest changes in the page, and others accept or reject them. A suggestion carries a name and a date.
      </p>
    ),
    docs: { href: "/tracked-changes", label: "How tracked changes work" },
    live: <Runnable id="docx/suggest-change" title="Suggest a sentence for a fresh copy" action="Suggest it" />,
  },
  {
    id: "comments",
    title: "Comments",
    text: <p>Add, answer, resolve and delete. Threads are saved in the file, where Word finds them.</p>,
    docs: { href: `${DOCS}/docs/javascript`, label: "Comments in the documentation" },
    live: <Runnable id="docx/add-comment" title="Ask about the meal" action="Add comment" />,
  },
];
