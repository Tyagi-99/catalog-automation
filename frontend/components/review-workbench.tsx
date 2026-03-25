"use client";

import { useMemo, useState, useTransition } from "react";
import { useRouter } from "next/navigation";
import { ProductReviewItem } from "@/lib/types";
import { INTERNAL_API_BASE_URL } from "@/lib/server-api";
import { StatusPill } from "@/components/status-pill";

export function ReviewWorkbench({ items }: { items: ProductReviewItem[] }) {
  const router = useRouter();
  const [selectedId, setSelectedId] = useState(items[0]?.id || "");
  const [note, setNote] = useState("");
  const [message, setMessage] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [isPending, startTransition] = useTransition();

  const current = useMemo(() => items.find((item) => item.id === selectedId) || items[0], [items, selectedId]);

  if (!current) {
    return <div className="subtle-copy">No products currently need review.</div>;
  }

  const approve = () => {
    setError(null);
    setMessage(null);
    startTransition(async () => {
      try {
        const response = await fetch(`${INTERNAL_API_BASE_URL}/runs/${current.id.split(":")[0]}/products/${current.productId}`, {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ approve: true, note: note || "Approved from review queue" })
        });
        if (!response.ok) {
          const payload = await response.json().catch(() => ({ detail: "Failed to update product" }));
          throw new Error(payload.detail || "Failed to update product");
        }
        setMessage("Product approved. Exports are being refreshed from the updated record set.");
        setNote("");
        router.refresh();
      } catch (approvalError) {
        setError(approvalError instanceof Error ? approvalError.message : "Failed to update product");
      }
    });
  };

  return (
    <>
      <div className="grid cols-2">
        <section className="card">
          <div className="card-header">
            <div>
              <h2>Queue</h2>
              <p>Filtered, sortable, and optimized for speed in the connected version.</p>
            </div>
          </div>
          <div className="list">
            {items.map((item) => (
              <button
                key={item.id}
                type="button"
                className="list-row"
                style={{ background: item.id === current.id ? "rgba(55,90,127,.06)" : "transparent", border: 0, textAlign: "left", cursor: "pointer" }}
                onClick={() => setSelectedId(item.id)}
              >
                <div>
                  <strong>{item.productId} · {item.title}</strong>
                  <p>{item.notes[0] || "Needs reviewer confirmation."}</p>
                </div>
                <div style={{ display: "grid", gap: 8, justifyItems: "end" }}>
                  <StatusPill tone={item.status === "approved" ? "success" : item.status === "failed" ? "danger" : "warning"}>{item.status.replace("_", " ")}</StatusPill>
                  <div className="tiny">{Math.round(item.confidence * 100)}% confidence</div>
                </div>
              </button>
            ))}
          </div>
        </section>

        <section className="card">
          <div className="card-header">
            <div>
              <h2>Reviewer actions</h2>
              <p>Add a note, approve the cleaned record, and regenerate exports.</p>
            </div>
          </div>
          <div className="field">
            <label htmlFor="review-note">Approval note</label>
            <textarea id="review-note" className="textarea" value={note} onChange={(event) => setNote(event.target.value)} placeholder="Optional reviewer note" />
          </div>
          <div className="toolbar" style={{ marginTop: 16 }}>
            <button type="button" className="button olive" disabled={isPending} onClick={approve}>{isPending ? "Saving..." : "Approve product"}</button>
          </div>
          {message ? <div style={{ marginTop: 12 }} className="pill success">{message}</div> : null}
          {error ? <div style={{ marginTop: 12 }} className="pill danger">{error}</div> : null}
        </section>
      </div>

      <div className="review-layout">
        <section className="card">
          <div className="card-header">
            <div>
              <h2>{current.productId} preview</h2>
              <p>Original image context, OCR trace, and confidence in one place.</p>
            </div>
            <StatusPill tone="warning">{Math.round(current.confidence * 100)}% confidence</StatusPill>
          </div>
          <div className="stack">
            <div className="image-preview"><img src={current.imageUrl} alt={current.title} /></div>
            <div className="detail-block">
              <h4>OCR preview</h4>
              <div className="tiny">{current.ocrPreview}</div>
            </div>
            {current.vendorPreview ? <div className="detail-block"><h4>Vendor preview</h4><div className="tiny">{current.vendorPreview}</div></div> : null}
            <div className="detail-block">
              <h4>Reviewer notes</h4>
              <div className="list">
                {current.notes.map((item) => <div className="list-row" key={item}><div><strong>{item}</strong></div></div>)}
              </div>
            </div>
          </div>
        </section>

        <section className="card">
          <div className="card-header">
            <div>
              <h2>Structured extraction</h2>
              <p>These sections map directly to the backend schema and export templates.</p>
            </div>
          </div>
          <div className="stack">
            <div className="detail-block">
              <h4>Product overview</h4>
              <div className="two-col-list">
                {current.extractedSections.overview.map((item) => <div key={item.label} className="detail-item"><span>{item.label}</span><strong>{item.value}</strong></div>)}
              </div>
            </div>
            <div className="detail-block">
              <h4>Key features</h4>
              <div className="list">
                {current.extractedSections.features.map((feature) => <div className="list-row" key={feature}><div><strong>{feature}</strong></div></div>)}
              </div>
            </div>
            <div className="detail-block">
              <h4>Specifications and dimensions</h4>
              <div className="two-col-list">
                {current.extractedSections.specifications.concat(current.extractedSections.dimensions).map((item) => <div key={`${item.label}-${item.value}`} className="detail-item"><span>{item.label}</span><strong>{item.value}</strong></div>)}
              </div>
            </div>
            <div className="detail-block">
              <h4>Additional details</h4>
              <div className="two-col-list">
                {current.extractedSections.additionalDetails.map((item) => <div key={`${item.label}-${item.value}`} className="detail-item"><span>{item.label}</span><strong>{item.value}</strong></div>)}
              </div>
            </div>
          </div>
        </section>
      </div>
    </>
  );
}


