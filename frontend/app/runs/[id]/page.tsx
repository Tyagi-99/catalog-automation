import { RerunButton } from "@/components/rerun-button";
import { SectionCard } from "@/components/section-card";
import { StatusPill } from "@/components/status-pill";
import { getRunDetail } from "@/lib/server-api";

export default async function RunDetailPage({ params }: { params: Promise<{ id: string }> }) {
  const { id } = await params;
  const detail = await getRunDetail(id);

  if (!detail) {
    return (
      <div className="page-stack">
        <SectionCard title="Run not found" description="This run could not be loaded from the backend.">
          <div className="subtle-copy">Check that the API is running and the run id is valid.</div>
        </SectionCard>
      </div>
    );
  }

  const run = detail.run;
  const products = detail.products || [];
  const exports = detail.exports || [];

  return (
    <div className="page-stack">
      <section className="hero">
        <div className="hero-grid">
          <div>
            <span className="eyebrow">Run detail</span>
            <h1>{run.name}</h1>
            <p>
              Uploaded {new Date(run.uploaded_at).toLocaleString()} · {run.processed_products}/{run.total_products} products
              processed · {run.flagged_products} flagged for review.
            </p>
            <div style={{ display: "flex", gap: 12, marginTop: 18, flexWrap: "wrap" }}>
              <a href="/runs" className="button secondary">Back to runs</a>
              <RerunButton runId={run.id} />
            </div>
          </div>
          <div className="metric-band">
            <span>Status</span>
            <strong>{run.status}</strong>
            <div className="tiny">Average confidence {Math.round((run.average_confidence || 0) * 100)}%</div>
          </div>
        </div>
      </section>

      <div className="grid cols-2">
        <SectionCard title="Exports" description="Download generated artifacts as soon as they are ready.">
          <div className="list">
            {exports.map((item: any) => (
              <div className="list-row" key={item.id}>
                <div>
                  <strong>{item.label}</strong>
                  <p>{item.generated_at ? new Date(item.generated_at).toLocaleString() : "Pending"} · {item.size_label}</p>
                </div>
                <div style={{ display: "grid", gap: 8, justifyItems: "end" }}>
                  <StatusPill tone={item.ready ? "success" : "warning"}>{item.type}</StatusPill>
                  {item.ready ? (
                    <a className="button secondary" href={`${process.env.NEXT_PUBLIC_API_BASE_URL || "http://localhost:8000"}${item.download_url}`}>
                      Download
                    </a>
                  ) : null}
                </div>
              </div>
            ))}
          </div>
        </SectionCard>

        <SectionCard title="Run settings" description="These values control branding and extraction behavior for this batch.">
          <div className="list">
            <div className="list-row"><div><strong>Company name</strong><p>{run.company_name}</p></div></div>
            <div className="list-row"><div><strong>Catalog title</strong><p>{run.catalog_title}</p></div></div>
            <div className="list-row"><div><strong>Skip vendor fetch</strong><p>{run.skip_vendor_fetch ? "Yes" : "No"}</p></div></div>
            <div className="list-row"><div><strong>Workbook</strong><p>{run.workbook_name}</p></div></div>
          </div>
        </SectionCard>
      </div>

      <SectionCard title="Products" description="A compact list of extracted products in this run.">
        <div className="list">
          {products.map((product: any) => (
            <div className="list-row" key={product.product_id}>
              <div>
                <strong>{product.product_id} · {product.title}</strong>
                <p>{product.subtitle || product.source.input_description || "No subtitle available"}</p>
              </div>
              <div style={{ display: "grid", gap: 8, justifyItems: "end" }}>
                <StatusPill tone={product.source.needs_review ? "warning" : product.source.extraction_method === "failed" ? "danger" : "success"}>
                  {product.source.needs_review ? "needs review" : "ready"}
                </StatusPill>
                <div className="tiny">{Math.round((product.source.extraction_confidence || 0) * 100)}% confidence</div>
              </div>
            </div>
          ))}
        </div>
      </SectionCard>
    </div>
  );
}
