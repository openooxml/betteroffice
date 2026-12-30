import { BENCHMARKS, CORPUS } from "@/lib/sites";
import type { Proof } from "@/lib/docx-proof";
import first from "@/content/generated/docx-proof.json";
import { SaveCheck } from "./SaveCheck";

export default function DocxProof() {
  return (
    <section aria-labelledby="proof">
      <div className="wrap rule py-section">
        <h2 id="proof" className="mb-part max-w-[18ch] text-[clamp(2.25rem,6vw,4.5rem)] leading-[0.95] font-[590] tracking-[-0.05em]">
          What does saving change?
        </h2>
        <SaveCheck first={first as Proof} />
        <p className="prose mt-part max-w-[62ch]">
          <strong>And the pages?</strong> They can break differently from Word. On 1,776 documents the number of pages is the same as in Word for
          1,537, with LibreOffice for 1,353 (<a href={`${BENCHMARKS}/#docx`}>figures and method</a>). Most of these documents are not public;{" "}
          <a href={CORPUS}>63 sample documents</a> are.
        </p>
      </div>
    </section>
  );
}
