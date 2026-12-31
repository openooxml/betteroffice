import { Bullets, Code, Handover, Section } from "@/components/Parts";
import { BETTEROFFICE, DOCS, type Site } from "@/lib/sites";
import release from "../engine.json";
import { CHECKED } from "@/lib/checked";
import generated from "./generated/samples.json";


type Tally = Record<string, { count: number; withAuthor: number }>;
const sample = generated.samples.find(({ id }) => id === "docx/tracked-changes")!;
const { before, after } = (sample as unknown as { revisions: { before: Tally; after: Tally } }).revisions;
const { total, identical } = (sample as unknown as { paragraphs: { total: number; identical: number } }).paragraphs;

const KINDS: [name: string, tag: string, example: string][] = [
  ["Inserted text", "w:ins", `<w:ins w:author="Client Reviewer" w:date="2026-01-08T10:12:00Z">…ten…</w:ins>`],
  ["Deleted text", "w:del", `<w:del w:author="Client Reviewer" w:date="2026-01-08T10:12:00Z">…five…</w:del>`],
  ["Moved away from here", "w:moveFrom", `<w:moveFrom w:author="Supplier Reviewer" …>…</w:moveFrom>`],
  ["Moved to here", "w:moveTo", `<w:moveTo w:author="Supplier Reviewer" …>…</w:moveTo>`],
  ["Changed formatting", "w:rPrChange", `<w:rPrChange w:author="Supplier Reviewer" …>old formatting</w:rPrChange>`],
];

export function TrackedChanges({ site }: { site: Site }) {
  return (
    <>
      <section aria-labelledby="title">
        <div className="wrap pt-open pb-row">
          <h1 id="title" className="max-w-[17ch] text-[clamp(2.25rem,5.4vw,4.25rem)] leading-[0.96] font-[580] tracking-[-0.048em]">
            Tracked changes and comments in a web app
          </h1>
          <div className="prose mt-head">
            <p>
              Set <code>mode=&quot;suggesting&quot;</code> and pass the reviewer&rsquo;s name as <code>author</code>: from then on,
              typing and deleting become suggestions under that name. Accepting, rejecting and comments are built in, in the free package.
            </p>
            <p>
              Below are the React code for a review, the same from a script, and what was left in a sample contract after saving.{" "}
              <a href="/editor?file=tracked-changes">Open that contract in the editor</a> to try it first.
            </p>
          </div>
        </div>
      </section>

      <Section id="react" heading="Review in React">
        <div className="grid grid-cols-1 gap-item">
          <Code label="Review.tsx">{`
import { DocxEditor } from "@betteroffice/docx-react";
import "@betteroffice/docx-react/styles.css";

export function Review({ file, user }: { file: File; user: string }) {
  return (
    <div style={{ height: 720 }}>
      <DocxEditor
        documentBuffer={file}
        mode="suggesting"
        author={user}
        trackedChanges={{ appearance: "word" }}
        downloadOnSave={false}
        onSave={(saved) => fetch("/contracts/42", { method: "PUT", body: saved })}
      />
    </div>
  );
}`}</Code>
          <Bullets>
            {[
              <>
                <code>mode=&quot;suggesting&quot;</code> records what the user types and deletes as tracked changes.
                With <code>&quot;editing&quot;</code> edits are final, with <code>&quot;viewing&quot;</code> nothing can
                be changed.
              </>,
              <>
                <code>author</code> is the name written into the file. The editor does not know who is signed in to your
                app, so pass it.
              </>,
              <>
                <code>appearance: &quot;word&quot;</code> follows the look of Word&rsquo;s All Markup: a colour per
                author, insertions underlined, deletions struck through, a bar in the margin.
              </>,
              <>
                Changes have cards beside the page to accept or reject them, and one button accepts all changes in the list.
              </>,
            ]}
          </Bullets>
        </div>
      </Section>

      <Section id="comments" heading="Comments">
        <div className="grid grid-cols-1 gap-item">
          <div className="prose">
            <p>
              Comments stand beside the page. Users can add one to selected text, answer it, mark it as done or delete it.
              They are saved in the file, so you need no code for them. If your app wants to know, for example to send a
              notification, it can listen:
            </p>
          </div>
          <Code label="Comments.tsx">{`
<DocxEditor
  documentBuffer={file}
  author={user}
  onCommentAdd={(comment) => notify("New comment", comment)}
  onCommentReply={(reply, parent) => notify("New answer", reply, parent)}
  onCommentResolve={(comment) => notify("Done", comment)}
/>`}</Code>
          <div className="prose">
            <p>
              We added an answer to our{" "}
              <a href="/samples/docx/comments.docx" download>
                sample with three comments
              </a>{" "}
              and saved it. The three are unchanged, and the new one is linked to the comment it answers.{" "}
              <a href="/editor?file=comments">Try it in the editor</a>.
            </p>
          </div>
        </div>
      </Section>

      <Section id="code" heading="Accept or reject from code">
        <div className="grid grid-cols-1 gap-item">
          <div className="prose">
            <p>
              Without an editor on screen, for example when your side has agreed to everything one party asked for, use
              the engine package. This accepts all changes of one author and leaves the others open:
            </p>
          </div>
          <Code label="accept.ts">{`
import { createYrsSession, saveYrsDocx } from "@betteroffice/docx/yrs";

const session = await createYrsSession();
session.openDocx(bytes, true);

// one change can stand in several places, so take each id once
const ids = new Set(
  session
    .listRevisions()
    .filter((change) => change.author === "Client Reviewer")
    .map((change) => change.revisionId),
);
for (const revisionId of ids) session.acceptChange({ revisionId });

const { bytes: saved } = await saveYrsDocx(session);
session.destroy();`}</Code>
          <div className="prose">
            <p>
              <code>rejectChange</code> takes the same argument. To turn two versions of a document into tracked changes,
              see <a href={`${DOCS}/docs/javascript#compare-docx-files-into-tracked-changes`}>Compare DOCX files</a> in
              the BetterOffice documentation; it compares changes inside paragraphs and refuses files where whole
              paragraphs were added, removed or moved.
            </p>
          </div>
        </div>
      </Section>

      <Section id="result" heading="What is left after saving">
        <div className="grid grid-cols-1 gap-item">
          <div className="prose">
            <p>
              We took the sample contract with changes from two reviewers, accepted one insertion, rejected one deletion
              and saved. Everything not decided on should still be there, with its author. Checked with version{" "}
              {release.engine} on <time dateTime={CHECKED.iso}>{CHECKED.text}</time>:
            </p>
          </div>
          <div className="overflow-x-auto" tabIndex={0} role="region" aria-label="Table of results">
            <table className="datatable">
              <thead>
                <tr>
                  <th scope="col">Elements in the file</th>
                  <th scope="col">Before</th>
                  <th scope="col">After</th>
                  <th scope="col">Still with author</th>
                </tr>
              </thead>
              <tbody>
                {KINDS.map(([name, tag]) => (
                  <tr key={tag}>
                    <th scope="row">
                      {name} <code className="font-normal text-dim">{tag}</code>
                    </th>
                    <td className="tabular-nums">{before[tag].count}</td>
                    <td className="tabular-nums">{after[tag].count}</td>
                    <td className="tabular-nums">
                      {after[tag].withAuthor} of {after[tag].count}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="prose">
            <p>
              One insertion and one deletion fewer: the two we decided on. {identical} of {total} paragraphs are
              identical byte for byte; the other two are the ones we touched. In the whole file, {sample.partsIdentical}{" "}
              of {sample.partsTotal} parts are unchanged. Besides the text, only the date of the last change differs.
            </p>
            <p>
              A moved or inserted paragraph counts twice, once for its text and once for its paragraph mark.
            </p>
            <p>
              This is the editor&rsquo;s own way of saving, and the same as <code>saveYrsDocx</code> above. The packages
              also have <code>repackDocx</code>, which writes a document from its parsed model. It can lose details, such as
              the marks of a moved paragraph, so do not use it for contracts.
            </p>
          </div>
        </div>
      </Section>

      <Section id="storage" heading="How the file stores a change">
        <div className="grid grid-cols-1 gap-item">
          <div className="prose">
            <p>
              A .docx file is a zip archive, and the text is in <code>word/document.xml</code>. Each change is an element
              around the words it concerns. These come from the sample contract, shortened:
            </p>
          </div>
          <div className="overflow-x-auto" tabIndex={0} role="region" aria-label="Table of storage tags">
            <table className="datatable stack">
              <thead>
                <tr>
                  <th scope="col">Change</th>
                  <th scope="col">Example</th>
                </tr>
              </thead>
              <tbody>
                {KINDS.map(([name, tag, example]) => (
                  <tr key={tag}>
                    <th scope="row" className="whitespace-nowrap">
                      {name}
                    </th>
                    <td>
                      <code className="text-xs text-ink">{example}</code>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="prose">
            <p>
              Comments are stored apart, in <code>word/comments.xml</code>; the text only holds marks for where each one
              starts and ends. Replies are linked in <code>word/commentsExtended.xml</code>. A program that reads just
              the visible text loses all of this when it writes the file again.
            </p>
          </div>
        </div>
      </Section>

      <Section id="limits" heading="What to know">
        <Bullets>
          {[
            <>
              <code>listRevisions</code> reports a move as one deletion and one insertion. In the saved file it is still a
              move.
            </>,
            <>
              A reply to a comment changes more than the comment itself: in our{" "}
              <a href="/samples/docx/comments.docx" download>
                sample with comments
              </a>{" "}
              it touched six parts of the file and added two, which newer versions of Word use for replies.
            </>,
            <>
              The sample has changes by two people next to one another. Other combinations are not part of this test. The saved files
              were opened again with our own engine. A repeat in Word itself is still to come, so test with
              your own contracts before you rely on it.
            </>,
          ]}
        </Bullets>
      </Section>

      <Section id="next" heading="Try it, then build it">
        <div className="grid gap-4">
          <p className="prose">
            <a href="/editor?file=tracked-changes">Open the sample contract</a>, or{" "}
            <a href="/samples/docx/tracked-changes.docx" download>
              download it
            </a>{" "}
            and compare it in Word. How agents can propose changes that a person then accepts is described under{" "}
            <a href={`${DOCS}/docs/agents`}>agents</a> in the documentation.
          </p>
          <Handover site={site}>
            This site is about Word files. The same project makes editors for Excel and PowerPoint:{" "}
            <a href={`${BETTEROFFICE}/`}>see all three at betteroffice.dev</a>.
          </Handover>
        </div>
      </Section>
    </>
  );
}
