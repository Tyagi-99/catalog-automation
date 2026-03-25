import { SectionCard } from "@/components/section-card";
import { StatusPill } from "@/components/status-pill";
import { RerunButton } from "@/components/rerun-button";
import { getRuns } from "@/lib/server-api";

export default async function RunsPage() {
  const runs = await getRuns();

  return (
    <div className="page-stack">
      <section className="hero">
        <div className="hero-grid">
          <div>
            <span className="eyebrow">Run tracking</span>
            <h1>See every batch as it moves to export.</h1>
            <p>
              Operators need run-level visibility before they need charts. Keep the timeline readable, the blockers obvious, and the review burden easy to spot.
            </p>
          </div>
          <div className="metric-band">
            <span>Active backlog</span>
            <strong>{runs.length} runs</strong>
            <div className="tiny">Each run keeps its own workbook, images, records, and export artifacts.</div>
          </div>
        </div>
      </section>

      <SectionCard title="All runs" description="A clean operator table for current and recent catalog batches.">
        <div className="list">
          {runs.length ? runs.map((run) => (
            <div className="list-row" key={run.id}>
              <div>
                <h4>{run.name}</h4>
                <p>
                  {run.uploadedAt} · {run.totalProducts} products · {run.flaggedProducts} flagged · average confidence {Math.round(run.averageConfidence * 100)}%
                </p>
                <div className="meter" style={{ marginTop: 10, maxWidth: 360 }}>
                  <span style={{ width: `${run.totalProducts ? (run.processedProducts / run.totalProducts) * 100 : 0}%` }} />
                </div>
              </div>
              <div style={{ display: "grid", gap: 10, justifyItems: "end" }}>
                <StatusPill tone={run.status === "complete" ? "success" : run.status === "review" ? "warning" : run.status === "failed" ? "danger" : "info"}>
                  {run.status}
                </StatusPill>
                <div style={{ display: "flex", gap: 10, flexWrap: "wrap", justifyContent: "flex-end" }}>
                  <a href={`/runs/${run.id}`} className="button secondary">Open run</a>
                  <RerunButton runId={run.id} />
                </div>
              </div>
            </div>
          )) : <div className="subtle-copy">No runs found yet. Start one from the New Run screen.</div>}
        </div>
      </SectionCard>
    </div>
  );
}


