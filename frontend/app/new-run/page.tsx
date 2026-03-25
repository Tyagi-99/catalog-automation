import { NewRunForm } from "@/components/new-run-form";
import { SectionCard } from "@/components/section-card";
import { StatusPill } from "@/components/status-pill";

export default function NewRunPage() {
  return (
    <div className="page-stack">
      <section className="hero">
        <div className="hero-grid">
          <div>
            <span className="eyebrow">Batch intake</span>
            <h1>Launch a clean catalog run.</h1>
            <p>
              The upload flow should feel like handing a coordinator a folder of product cards and getting a tracked run back, not like filing a support ticket.
            </p>
          </div>
          <div className="metric-band">
            <span>Recommended path</span>
            <strong>Start with 20 items</strong>
            <div className="tiny">Pilot the extraction quality, approve the review queue, then scale to 100+ products.</div>
          </div>
        </div>
      </section>

      <div className="grid cols-2">
        <SectionCard
          title="New processing run"
          description="Upload your workbook, attach product images, and start the backend pipeline."
          aside={<StatusPill tone="info">Live API</StatusPill>}
        >
          <NewRunForm />
        </SectionCard>

        <SectionCard title="Run guardrails" description="These are the defaults I’d keep visible to operators in v1.">
          <div className="list">
            <div className="list-row">
              <div>
                <strong>Confidence threshold</strong>
                <p>Anything under roughly 0.72 lands in review automatically.</p>
              </div>
              <StatusPill tone="warning">72%</StatusPill>
            </div>
            <div className="list-row">
              <div>
                <strong>Vendor fetch behavior</strong>
                <p>Vendor pages are enrichment only. The run still succeeds if image OCR already has enough detail.</p>
              </div>
              <StatusPill tone="info">Optional</StatusPill>
            </div>
            <div className="list-row">
              <div>
                <strong>PowerPoint delivery</strong>
                <p>Exports can be regenerated after review changes, so the workbook, deck, and JSON stay aligned.</p>
              </div>
              <StatusPill tone="success">Regenerates</StatusPill>
            </div>
          </div>
        </SectionCard>
      </div>
    </div>
  );
}


