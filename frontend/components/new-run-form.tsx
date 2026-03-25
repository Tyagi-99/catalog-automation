"use client";

import { useState, useTransition } from "react";
import { useRouter } from "next/navigation";
import { INTERNAL_API_BASE_URL } from "@/lib/server-api";

export function NewRunForm() {
  const router = useRouter();
  const [isPending, startTransition] = useTransition();
  const [message, setMessage] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  return (
    <form
      className="form-grid"
      onSubmit={(event) => {
        event.preventDefault();
        setError(null);
        setMessage(null);

        const formElement = event.currentTarget;
        const formData = new FormData(formElement);

        startTransition(async () => {
          try {
            const response = await fetch(`${INTERNAL_API_BASE_URL}/runs`, {
              method: "POST",
              body: formData
            });
            if (!response.ok) {
              const payload = await response.json().catch(() => ({ detail: "Failed to create run" }));
              throw new Error(payload.detail || "Failed to create run");
            }
            const run = await response.json();
            setMessage("Run created. Processing started in the background.");
            router.push(`/runs/${run.id}`);
            router.refresh();
          } catch (submissionError) {
            setError(submissionError instanceof Error ? submissionError.message : "Failed to create run");
          }
        });
      }}
    >
      <div className="field">
        <label htmlFor="run-name">Run name</label>
        <input id="run-name" name="name" className="input" defaultValue="School Furniture Batch" required />
      </div>
      <div className="field">
        <label htmlFor="company-name">Company branding</label>
        <input id="company-name" name="company_name" className="input" defaultValue="Catalog Automation" />
      </div>
      <div className="field full">
        <label htmlFor="catalog-title">Catalog title</label>
        <input id="catalog-title" name="catalog_title" className="input" defaultValue="Product Catalog" />
      </div>
      <div className="field full">
        <label htmlFor="workbook">Workbook upload</label>
        <input id="workbook" name="workbook" type="file" className="input" accept=".xlsx" />
      </div>
      <div className="field full">
        <label htmlFor="images">Product images</label>
        <input id="images" name="images" type="file" className="input" accept="image/*" multiple />
      </div>
      <div className="field">
        <label htmlFor="max-products">Max products for this run</label>
        <input id="max-products" name="max_products" type="number" min="1" className="input" placeholder="Optional" />
      </div>
      <div className="field">
        <label htmlFor="skip-vendor-fetch">Vendor fetch</label>
        <select id="skip-vendor-fetch" name="skip_vendor_fetch" className="select" defaultValue="false">
          <option value="false">Use vendor enrichment when URLs exist</option>
          <option value="true">Skip vendor fetch and stay image-first</option>
        </select>
      </div>
      <div className="field full">
        <div className="dropzone">
          <strong>Use a workbook, images, or both</strong>
          <p className="subtle-copy">If you upload only images, the backend will generate a workbook automatically.</p>
        </div>
      </div>
      {message ? <div className="field full"><div className="pill success">{message}</div></div> : null}
      {error ? <div className="field full"><div className="pill danger">{error}</div></div> : null}
      <div className="field full">
        <div className="toolbar">
          <button type="submit" className="button primary" disabled={isPending}>
            {isPending ? "Creating run..." : "Create run"}
          </button>
        </div>
      </div>
    </form>
  );
}


