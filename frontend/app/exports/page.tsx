import { SectionCard } from "@/components/section-card";
import { getExports, getRuns } from "@/lib/server-api";

export default async function ExportsPage() {
  const runs = await getRuns();
  const latestRun = runs[0];
  const exportsReady = await getExports(latestRun?.id);

  return (
    <div className="page-stack">
      <section className="hero">
        <div className="hero-grid">
          <div>
            <span className="eyebrow">Deliverables</span>
            <h1>Ship polished outputs without leaving the browser.</h1>
            <p>
              Exports should feel like the last step of a controlled workflow: review, approve, download, and hand off. No extra spreadsheet cleanup after the fact.
            </p>
          </div>
          <div className="metric-band">
            <span>Current source</span>
            <strong>{latestRun ? latestRun.name : "No run yet"}</strong>
            <div className="tiny">Excel, PowerPoint, and JSON all come from the same normalized record set.</div>
          </div>
        </div>
      </section>

      <SectionCard title="Available exports" description="Each artifact is traceable to the same approved product set.">
        <div className="export-grid">
          {exportsReady.map((item) => (
            <div className="export-card" key={item.id}>
              <span className={`pill ${item.ready ? "success" : "warning"}`}>{item.type}</span>
              <h4 style={{ marginTop: 14 }}>{item.label}</h4>
              <p className="subtle-copy">Generated {item.generatedAt}</p>
              <p className="tiny">Size: {item.sizeLabel}</p>
              <div className="toolbar" style={{ marginTop: 16 }}>
                {item.downloadUrl ? <a className="button primary" href={item.downloadUrl}>Download</a> : <button className="button primary" disabled>Download</button>}
              </div>
            </div>
          ))}
        </div>
      </SectionCard>
    </div>
  );
}


