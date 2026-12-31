import { Bullets, Code, Section } from "@/components/Parts";
import changes from "@/content/generated/docx-changes.json";
import { ReviewTool } from "@/examples/docx/ReviewTool";
import { DOCS, type Site } from "@/lib/sites";
import { Article } from "./Article";

export function AcceptTrackedChanges({ site }: { site: Site }) {
  return (
    <Article
      site={site}
      path="examples/accept-tracked-changes"
      lead={
        <>
          <p>
            One command accepts the tracked changes in a Word file and writes a clean copy. It runs without Word, on one file or on
            a folder:
          </p>
          <p>
            <code>betteroffice accept contract.docx --all -o clean.docx</code>
          </p>
          <p>For a single file you can also do it right here. The file stays in your browser.</p>
        </>
      }
      answer={<ReviewTool sample={changes} />}
    >
      <Section id="install" heading="Install the command">
        <div className="grid grid-cols-1 gap-item">
          <Code label="Terminal, Node.js 22.12 or newer">npm install -g @betteroffice/cli</Code>
          <p className="prose">
            To follow along, take <a href="/samples/docx/tracked-changes.docx" download>tracked-changes.docx</a>, a two-page contract
            with 13 changes by two people. The editor shows them as 10 cards, because a replaced word is one card there and two changes here.
          </p>
        </div>
      </Section>
      <Section id="look" heading="Look before you accept">
        <div className="grid grid-cols-1 gap-item">
          <Code label="Terminal">{`
$ betteroffice review tracked-changes.docx
id   kind       author             date                  text
101  insertion  Client Reviewer    2026-01-08T10:05:00Z   before 12:15
105  deletion   Client Reviewer    2026-01-08T10:12:00Z  five
106  insertion  Client Reviewer    2026-01-08T10:12:00Z  ten
116  deletion   Supplier Reviewer  2026-01-09T09:44:00Z  EUR 50,000
117  insertion  Supplier Reviewer  2026-01-09T09:44:00Z  EUR 25,000
…`}</Code>
          <p className="prose">
            Five of the 13 lines. The last two halve the liability in the contract. That is why the list comes first. Add <code>--json</code>{" "}
            to hand it to another program.
          </p>
        </div>
      </Section>
      <Section id="accept" heading="Accept all, reject all, or one">
        <div className="grid grid-cols-1 gap-item">
          <Code label="Terminal">{`
$ betteroffice accept tracked-changes.docx --all -o clean.docx
Accepted 13 tracked changes.

$ betteroffice reject tracked-changes.docx --all -o original.docx
Rejected 13 tracked changes.

$ betteroffice accept tracked-changes.docx --id 101 -o one.docx
Accepted 1 tracked change.`}</Code>
          <p className="prose">
            The file you start from is not touched. If the output exists already, the command stops with{" "}
            <code>OUTPUT_EXISTS</code> instead of writing over it; <code>--force</code> allows that.
          </p>
        </div>
      </Section>
      <Section id="folder" heading="A whole folder">
        <Code label="Terminal, macOS and Linux">{`
mkdir -p clean
for file in contracts/*.docx; do
  betteroffice accept "$file" --all -o "clean/$(basename "$file")"
done`}</Code>
      </Section>
      <Section id="check" heading="Check the result">
        <div className="grid grid-cols-1 gap-item">
          <Code label="Terminal">{`
$ betteroffice review clean.docx
id  kind  author  date  text

$ betteroffice verify clean.docx
ok`}</Code>
          <p className="prose">
            An empty list means that the command finds no more tracked changes. <code>verify</code> checks that the file is sound. It cannot tell you
            whether you wanted those changes.
          </p>
        </div>
      </Section>
      <Section id="limits" heading="Two things to know">
        <Bullets>
          {[
            <>
              <strong>Look at moved paragraphs.</strong> When somebody has moved a whole paragraph, an empty paragraph stays at the old
              place, in the sample at clause 1.3. Delete it by hand.
            </>,
            <>
              <strong>Comments stay.</strong> Accepting changes does not remove them. <code>review</code> lists them with the changes.
            </>,
          ]}
        </Bullets>
      </Section>
      <Section id="other" heading="When another way is better">
        <div className="prose">
          <p>
            For one file that is open in Word anyway, use Word: Review, Accept, Accept All Changes. In a .NET program, Microsoft&rsquo;s{" "}
            <a href="https://learn.microsoft.com/en-us/office/open-xml/word/how-to-accept-all-revisions-in-a-word-processing-document">
              Open XML SDK has an example
            </a>{" "}
            that works on the XML itself. For a person who should decide change by change, put{" "}
            <a href="/tracked-changes">tracked changes in a web page</a>.
          </p>
          <p>
            <a href={`${DOCS}/docs/cli`}>Every command</a> is in the documentation. The same tool reads and edits Excel and PowerPoint files.
          </p>
        </div>
      </Section>
    </Article>
  );
}
