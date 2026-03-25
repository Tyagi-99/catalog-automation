import { ReviewWorkbench } from "@/components/review-workbench";
import { getReviewQueue } from "@/lib/server-api";

export default async function ReviewPage() {
  const items = await getReviewQueue();

  return (
    <div className="page-stack">
      <section className="hero">
        <div className="hero-grid">
          <div>
            <span className="eyebrow">Quality review</span>
            <h1>Approve what’s right, fix what’s risky.</h1>
            <p>
              This screen is the heart of the product. It helps a reviewer compare the original image, OCR trace, and structured output without feeling buried in raw JSON.
            </p>
          </div>
          <div className="metric-band">
            <span>Queue status</span>
            <strong>{items.length} products</strong>
            <div className="tiny">Prioritize failed items first, then low-confidence cards with missing specifications.</div>
          </div>
        </div>
      </section>

      <ReviewWorkbench items={items} />
    </div>
  );
}


