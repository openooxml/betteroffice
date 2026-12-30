import generated from "@/content/generated/samples.json";
import { BENCHMARKS, CORPUS } from "@/lib/sites";
import LightTable, { type Sample } from "./LightTable";

const covers: Record<string, string> = {
  "text-and-shapes": "From field to front door in one day",
  table: "Three of four depots did better than in Q3",
  chart: "Every quarter was busier than the year before",
  "layouts-and-theme": "Welcome to the workshop",
  "speaker-notes": "Open until nine: what the trial showed",
  pictures: "A tea room with the best morning view",
  "transitions-and-animation": "A better print room",
};

function recordedEdit(label: string): Sample["edit"] {
  if (label === "Replaced the speaker notes of slide 1") {
    return { slide: 1, label, to: "Start with the visitors, then the cost.\nThe count comes from the door sensor, minus staff." };
  }
  const match = /slide (\d+) from “(.+)” to “(.+)”$/.exec(label);
  if (!match) throw new Error(`Unknown recorded edit: ${label}`);
  return { slide: Number(match[1]), from: match[2], to: match[3], label };
}

const samples: Sample[] = generated.samples.filter((item) => item.format === "pptx").map((item) => {
  const slug = item.id.split("/")[1];
  return {
    slug, title: item.title, file: item.file, cover: covers[slug],
    edit: recordedEdit(item.edit), partsTotal: item.partsTotal, partsIdentical: item.partsIdentical,
    partsChanged: item.partsChanged, partsAdded: item.partsAdded, partsRemoved: item.partsRemoved,
  };
});

export default function PptxProof() {
  return (
    <section aria-labelledby="proof">
      <div className="wrap rule py-section">
        <div className="mb-part grid items-end gap-head lg:grid-cols-[1.4fr_1fr] lg:gap-12">
          <div>
            <h2 id="proof" className="max-w-[13ch] text-[clamp(2.25rem,6vw,4.5rem)] leading-[0.95] font-[590] tracking-[-0.05em]">
              Now an ordinary deck
            </h2>
            <p className="mt-head max-w-[50ch] text-lg leading-snug text-ink">
              A .pptx stores slides, pictures and themes in separate parts. Pick a deck to see which parts change after one edit.
            </p>
          </div>
          <aside className="border-l-2 border-acc pl-4 text-ink">
            <h3 className="mb-1 font-semibold text-fg">What’s missing?</h3>
            Charts are shown, but their numbers can’t be edited here. For bars you can change, draw them as shapes, like the ones on “Plot me”.
            The slide master can’t be edited. Animations stay in the file but don’t play.
            The editor has no comment controls and can’t export a PDF.{" "}
            <a className="textlink" href="/compatibility#features">See what you can edit</a>
          </aside>
        </div>
        <LightTable samples={samples} />
        <p className="prose mt-part">
          <strong>How close are the slides?</strong> The structural similarity index (SSIM) compares brightness,
          contrast and detail in each slide image with PowerPoint’s rendering of the same slide. A score of 1 means
          the images match. Across 656 decks, BetterOffice averaged 0.92 and LibreOffice 0.90.{" "}
          <a href={`${BENCHMARKS}/#pptx`}>Figures and method</a>. Most decks are unpublished.{" "}
          <a href={CORPUS}>103 sample decks</a> are public.
        </p>
      </div>
    </section>
  );
}
