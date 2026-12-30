import { Bullets, Handover, Section } from "@/components/Parts";
import { DOCS, type Site } from "@/lib/sites";
import type { SaveTest } from "@/lib/docx-save-tests";
import { SaveTests } from "@/pieces/docx/SaveTests";
import release from "../engine.json";
import results from "./generated/docx-save-tests.json";
import { SAMPLES } from "./samples";

const rows = SAMPLES.docx.map(({ file, label }) => ({ file, title: label, result: (results as unknown as Record<string, SaveTest>)[file] }));

export function DocxCompatibility({ site }: { site: Site }) {
  return (
    <>
      <section aria-labelledby="title">
        <div className="wrap pt-open pb-row">
          <h1 id="title" className="max-w-[16ch] text-[clamp(2.25rem,5.4vw,4.25rem)] leading-[0.96] font-[580] tracking-[-0.048em]">
            Does the file survive?
          </h1>
          <div className="prose mt-head mb-part">
            <p>
              A Word editor for the web should save what it was given, plus your change. We add one word in the editor, rebuild
              the file it saved and compare both files with the original. We count each kind of XML element in the text.
              In these five documents, no count fell after the editor saved the file. Some fell after rebuilding.
            </p>
          </div>
          <SaveTests rows={rows} />
        </div>
      </section>
      <Section id="why" heading="Why the two differ">
        <div className="prose">
          <p>
            The editor keeps the original file. It writes the paragraphs you touched and copies the rest.
          </p>
          <p>
            <code>repackDocx</code> reads the document into a model and writes it out again. What the model does not know is lost, such as
            the marks of a moved paragraph in the first sample. Use it to build new documents. To change a file that somebody sent you, use
            the editor or <a href={`${DOCS}/docs/javascript#edit-docx-in-version-checked-batches`}>edits from code</a>, which save the first way.
          </p>
        </div>
      </Section>
      <Section id="limits" heading="What this test does not show">
        <Bullets>
          {[
            "It counts elements in the text of the document. It does not compare their order or every setting inside them.",
            "It does not open the result in Word. Do that with your own file before you decide.",
            `Five small documents of ours are examples, not proof for every file. Version ${release.engine} of the packages was used.`,
            <>
              Old .doc files do not open. Page breaks can differ from Word&rsquo;s; the <a href="/#proof">front page has the figures</a>.
            </>,
          ]}
        </Bullets>
      </Section>
      <Section id="next" heading="Going further">
        <Handover site={site} />
      </Section>
    </>
  );
}
