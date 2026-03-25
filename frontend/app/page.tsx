import { RerunButton } from "@/components/rerun-button";
import { SectionCard } from "@/components/section-card";
import { StatusPill } from "@/components/status-pill";
import { dashboardStats as fallbackStats, pipelineStages } from "@/lib/mock-data";
import { getDashboardData } from "@/lib/server-api";
import { ProductReviewItem, RunSummary } from "@/lib/types";

export default async function DashboardPage() {
  const dashboard = await getDashboardData();
  const stats = dashboard.stats || fallbackStats;
  const recentRuns: RunSummary[] = dashboard.recentRuns || [];
  const reviewQueue: ProductReviewItem[] = dashboard.reviewQueue || [];

  return (
    <div className="page-stack">
      <section className="hero">
        <div className="hero-grid">
          <div>
            <span className="eyebrow">Image-first workflow</span>
            <h1>Turn product cards into clean catalog data.</h1>
            <p>
              Upload product images, route low-confidence records into review, and ship consistent Excel and PowerPoint
              exports without rebuilding the same slides by hand.
            </p>
            <div className="hero-actions">
              <a href="/new-run" className="button primary">Start a new run</a>
              <a href="/review" className="button secondary">Open review queue</a>
            </div>
          </div>

          <div className="hero-metrics">
            <div className="metric-band">
              <span>Products in automation memory</span>
              <strong>{stats.productsInLibrary}</strong>
              <div className="metric-inline">
                <div className="metric-chip">
                  <strong>{stats.successRate}%</strong>
                  <span>successful extraction</span>
                </div>
                <div className="metric-chip">
                  <strong>{stats.averageRuntime}</strong>
                  <span>batch turnaround</span>
                </div>
              </div>
            </div>
            <div className="metric-band">
              <span>Current freshness</span>
              <strong>{stats.exportFreshness}</strong>
              <div className="tiny">Exports are regenerated after approval or batch completion.</div>
            </div>
          </div>
        </div>
      </section>

      <div className="grid cols-4">
        <section className="card compact"><div className="subtle-copy">Processed today</div><div className="stat-value">{stats.processedToday}</div><div className="subtle-copy">Products passed through OCR and AI structuring.</div><div style={{ marginTop: 14 }}><span className="trend up">Live run activity</span></div></section>
        <section className="card compact"><div className="subtle-copy">Review queue</div><div className="stat-value">{stats.reviewQueue}</div><div className="subtle-copy">Products waiting on human approval.</div><div style={{ marginTop: 14 }}><span className="trend warn">Needs reviewer attention</span></div></section>
        <section className="card compact"><div className="subtle-copy">Success rate</div><div className="stat-value">{stats.successRate}%</div><div className="subtle-copy">Records that did not require manual correction.</div></section>
        <section className="card compact"><div className="subtle-copy">Average runtime</div><div className="stat-value">{stats.averageRuntime}</div><div className="subtle-copy">Based on completed production runs.</div></section>
      </div>

      <div className="grid cols-2">
        <SectionCard title="Recent Runs" description="Track the batches that matter right now and jump into the one that needs attention.">
          <div className="list">
            {recentRuns.length ? recentRuns.map((run: RunSummary) => (
              <div className="list-row" key={run.id}>
                <div>
                  <h4>{run.name}</h4>
                  <p>
                    {run.uploadedAt} · {run.processedProducts}/{run.totalProducts} products processed · {run.flaggedProducts} flagged
                  </p>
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
            )) : <div className="subtle-copy">No runs yet. Start a new run to see live activity here.</div>}
          </div>
        </SectionCard>

        <SectionCard title="Pipeline Activity" description="A compact view of what the system is doing across the latest batch.">
          <div className="stage-list">
            {pipelineStages.map((stage) => (
              <div className="stage" key={stage.label}>
                <div className="stage-top">
                  <strong>{stage.label}</strong>
                  <span className="tiny">{stage.progress}%</span>
                </div>
                <div className="tiny">{stage.detail}</div>
                <div className="meter"><span style={{ width: `${stage.progress}%` }} /></div>
              </div>
            ))}
          </div>
        </SectionCard>
      </div>

      <SectionCard title="Review Snapshot" description="The first few products currently waiting for a decision.">
        <div className="list">
          {reviewQueue.length ? reviewQueue.map((item: ProductReviewItem) => (
            <div className="list-row" key={item.id}>
              <div>
                <strong>{item.productId} · {item.title}</strong>
                <p>{item.notes[0] || "Needs reviewer confirmation."}</p>
              </div>
              <div style={{ display: "grid", gap: 8, justifyItems: "end" }}>
                <StatusPill tone={item.status === "approved" ? "success" : item.status === "failed" ? "danger" : "warning"}>
                  {item.status.replace("_", " ")}
                </StatusPill>
                <div className="tiny">{Math.round(item.confidence * 100)}% confidence</div>
              </div>
            </div>
          )) : <div className="subtle-copy">No items currently need review.</div>}
        </div>
      </SectionCard>
    </div>
  );
}
