import { Bullets, Code, Handover, Section } from "@/components/Parts";
import { BETTEROFFICE, DOCS, type Site } from "@/lib/sites";
import release from "../engine.json";
import { CHECKED } from "@/lib/checked";
import generated from "./generated/samples.json";

interface Difference {
  before?: string;
  after?: string;
}

const decks = generated.samples
  .filter((sample) => sample.format === "pptx")
  .map((sample) => ({
    ...sample,
    slug: sample.id.split("/")[1],
    difference: Object.values(sample.differences as Record<string, Difference | undefined>)[0],
  }));


const FEATURES: [name: string, shown: string, edit: string, sample: string][] = [
  ["Text", "Yes", "Yes: words, font, size, colour, bold, italic, underline, alignment", "text-and-shapes"],
  ["Shapes and lines", "Yes", "Yes: add, move, resize, fill, outline, order", "text-and-shapes"],
  ["Tables", "Yes", "Yes: cell text, add and delete rows and columns", "table"],
  ["Pictures", "Yes", "Yes: insert, move, resize", "pictures"],
  ["Charts", "Yes", "No. The numbers cannot be changed in the editor; the chart and its workbook are kept", "chart"],
  ["Masters, layouts, themes", "Yes", "A new slide can use a layout of the deck; the master itself is kept as it is", "layouts-and-theme"],
  ["Speaker notes", "Yes", "Yes, below the slide", "speaker-notes"],
  ["Transitions and animations", "No, slides are shown still", "No. They stay in the file", "transitions-and-animation"],
];

export function Compatibility({ site }: { site: Site }) {
  return (
    <>
      <section aria-labelledby="title">
        <div className="wrap pt-open pb-row">
          <h1 id="title" className="max-w-[16ch] text-[clamp(2.25rem,5.4vw,4.25rem)] leading-[0.96] font-[580] tracking-[-0.048em]">
            What works in a PPTX file
          </h1>
          <div className="prose mt-head">
            <p>
              Text, shapes, tables, pictures and speaker notes can be edited. Charts are drawn but their numbers cannot
              be changed. Transitions and animations stay in the file but do not play in the editor. What you do not
              edit is saved back unchanged.
            </p>
            <p>
              The seven sample decks below show it. Each was opened, changed in one place, saved and opened again with
              version {release.engine} on <time dateTime={CHECKED.iso}>{CHECKED.text}</time>.
            </p>
          </div>
        </div>
      </section>

      <section aria-labelledby="features">
        <div className="wrap rule py-row">
          <h2 id="features" className="text-[clamp(1.625rem,3vw,2.375rem)] leading-[1.05] font-[560] tracking-[-0.035em]">
            Feature by feature
          </h2>
          <div className="mt-head">
            <table className="datatable stack">
              <thead>
                <tr>
                  <th scope="col">Part of a deck</th>
                  <th scope="col">Shown</th>
                  <th scope="col">Can it be edited?</th>
                  <th scope="col">Sample</th>
                </tr>
              </thead>
              <tbody>
                {FEATURES.map(([name, shown, edit, sample]) => (
                  <tr key={name}>
                    <th scope="row">{name}</th>
                    <td className="text-ink" data-label="Shown">{shown}</td>
                    <td className="text-ink" data-label="Edit">{edit}</td>
                    <td data-label="Sample">
                      <a href={`#${sample}`} className="textlink whitespace-nowrap">
                        {decks.find((deck) => deck.slug === sample)?.title}
                      </a>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </section>

      <section aria-labelledby="decks">
        <div className="wrap rule py-row">
          <h2 id="decks" className="text-[clamp(1.625rem,3vw,2.375rem)] leading-[1.05] font-[560] tracking-[-0.035em]">
            Seven decks, edited and saved
          </h2>
          <ol className="mt-part grid list-none gap-feature">
            {decks.map((deck, index) => (
              <li key={deck.id} id={deck.slug} className="grid scroll-mt-6 items-start gap-x-10 gap-y-item lg:grid-cols-12">
                <a href={`/editor?file=${deck.slug}`} className="block border border-line lg:col-span-6" aria-label={`Open the deck ${deck.title} in the editor`}>
                  <img
                    src={`/img/pptx/${deck.slug}.webp`}
                    alt={`First slide of the sample deck: ${deck.description}`}
                    width={960}
                    height={540}
                    loading={index < 1 ? "eager" : "lazy"}
                    className="block h-auto w-full"
                  />
                </a>
                <div className="lg:col-span-6">
                  <h3 className="text-xl font-[560] tracking-[-0.025em]">{deck.title}</h3>
                  <p className="mt-2 max-w-[34rem] text-ink">{deck.description}</p>
                  <dl className="mt-4 grid grid-cols-[7rem_1fr] gap-x-4 gap-y-2 text-sm">
                    <dt className="text-dim">Change made</dt>
                    <dd>{deck.edit}</dd>
                    <dt className="text-dim">Parts in the file</dt>
                    <dd>
                      {deck.partsTotal}, of which {deck.partsIdentical} are identical byte for byte after saving
                    </dd>
                    <dt className="text-dim">Part changed</dt>
                    <dd className="font-mono text-xs leading-6 break-all">{deck.partsChanged.join(", ")}</dd>
                    <dt className="text-dim">Opened again</dt>
                    <dd>{deck.reopened && deck.editFound ? "Yes, with the change in place" : "No"}</dd>
                  </dl>
                  <p className="mt-5 flex flex-wrap gap-x-6 gap-y-2 text-sm">
                    <a href={`/editor?file=${deck.slug}`} className="textlink">
                      Open in the editor
                    </a>
                    <a href={deck.file} download className="textlink">
                      Download {deck.slug}.pptx
                    </a>
                  </p>
                </div>
              </li>
            ))}
          </ol>
        </div>
      </section>

      <Section id="how" heading="Check it yourself">
        <div className="grid grid-cols-1 gap-item">
          <div className="prose">
            <p>
              A .pptx file is a zip archive of small files, called parts: one per slide, one per picture, one for the
              theme and so on. To see what an editor did to a deck, compare the parts before and after.
            </p>
            <ol>
              <li>Download one of the decks above.</li>
              <li>
                Open it in the <a href="/editor">editor</a>, change one word and choose &ldquo;Save a copy&rdquo;.
              </li>
              <li>Unpack both files and compare the folders.</li>
            </ol>
          </div>
          <Code label="Terminal">{`
unzip -q table.pptx -d before
unzip -q "table (1).pptx" -d after
diff -rq before after`}</Code>
          <div className="prose">
            <p>
              If you changed text on one slide, only that slide should be listed. The same works with your own decks and with any other editor or
              library.
            </p>
          </div>
        </div>
      </Section>

      <Section id="unchecked" heading="What these decks do not show">
        <Bullets>
          {[
            "Video, sound, SmartArt and embedded objects are not in the samples, so nothing is claimed about them here.",
            "The saved files were opened again with our own engine. A repeat in PowerPoint itself is still to come.",
            <>
              Seven small decks are examples, not a test of every deck. Try your own before you decide, in the{" "}
              <a href="/editor">editor</a>. The file stays with you.
            </>,
          ]}
        </Bullets>
      </Section>

      <Section id="next" heading="Going further">
        <div className="grid gap-4">
          <p className="prose">
            To make such changes from code, read{" "}
            <a href={`${DOCS}/docs/javascript#edit-pptx-in-version-checked-batches`}>
              Edit PPTX in version-checked batches
            </a>{" "}
            in the BetterOffice documentation.
          </p>
          <Handover site={site}>
            This site is about PowerPoint files. The same project makes editors for Word and Excel:{" "}
            <a href={`${BETTEROFFICE}/`}>see all three at betteroffice.dev</a>.
          </Handover>
        </div>
      </Section>
    </>
  );
}
