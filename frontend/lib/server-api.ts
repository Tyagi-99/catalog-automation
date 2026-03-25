import { dashboardStats, exportsReady, recentRuns, reviewItems } from "@/lib/mock-data";
import { ExportFile, ProductReviewItem, RunSummary } from "@/lib/types";

const INTERNAL_API_BASE_URL = process.env.API_BASE_URL_INTERNAL || process.env.NEXT_PUBLIC_API_BASE_URL || "http://localhost:8000";
const PUBLIC_API_BASE_URL = process.env.NEXT_PUBLIC_API_BASE_URL || "http://localhost:8000";

async function request<T>(path: string): Promise<T> {
  const response = await fetch(`${INTERNAL_API_BASE_URL}${path}`, {
    cache: "no-store"
  });

  if (!response.ok) {
    throw new Error(`API request failed: ${response.status}`);
  }

  return response.json() as Promise<T>;
}

function mapRun(run: any): RunSummary {
  return {
    id: run.id,
    name: run.name,
    uploadedAt: new Date(run.uploaded_at).toLocaleString(),
    status: run.status,
    totalProducts: run.total_products,
    processedProducts: run.processed_products,
    flaggedProducts: run.flagged_products,
    averageConfidence: run.average_confidence
  };
}

function mapReview(item: any): ProductReviewItem {
  return {
    id: item.id,
    productId: item.product_id,
    title: item.title,
    imageUrl: `${PUBLIC_API_BASE_URL}${item.image_url}`,
    status: item.status,
    confidence: item.confidence,
    extractedSections: {
      overview: item.extracted_sections.overview || [],
      features: item.extracted_sections.features || [],
      specifications: item.extracted_sections.specifications || [],
      dimensions: item.extracted_sections.dimensions || [],
      additionalDetails: item.extracted_sections.additionalDetails || []
    },
    ocrPreview: item.ocr_preview,
    vendorPreview: item.vendor_preview,
    notes: item.notes || []
  };
}

function mapExport(item: any): ExportFile {
  return {
    id: item.id,
    label: item.label,
    type: item.type,
    generatedAt: item.generated_at ? new Date(item.generated_at).toLocaleString() : "Pending",
    sizeLabel: item.size_label,
    ready: item.ready,
    downloadUrl: `${PUBLIC_API_BASE_URL}${item.download_url}`
  };
}

export async function getDashboardData() {
  try {
    const response = await request<any>("/dashboard");
    return {
      stats: {
        productsInLibrary: response.stats.products_in_library,
        processedToday: response.stats.processed_today,
        reviewQueue: response.stats.review_queue,
        successRate: response.stats.success_rate,
        averageRuntime: response.stats.average_runtime,
        exportFreshness: response.stats.export_freshness
      },
      recentRuns: (response.recent_runs || []).map(mapRun),
      reviewQueue: (response.review_queue || []).map(mapReview)
    };
  } catch {
    return {
      stats: dashboardStats,
      recentRuns,
      reviewQueue: reviewItems
    };
  }
}

export async function getRuns(): Promise<RunSummary[]> {
  try {
    const response = await request<any[]>("/runs");
    return response.map(mapRun);
  } catch {
    return recentRuns;
  }
}

export async function getRunDetail(runId: string) {
  try {
    return await request<any>(`/runs/${runId}`);
  } catch {
    return null;
  }
}

export async function getReviewQueue(): Promise<ProductReviewItem[]> {
  try {
    const response = await request<any[]>("/review");
    return response.map(mapReview);
  } catch {
    return reviewItems;
  }
}

export async function getExports(runId?: string): Promise<ExportFile[]> {
  if (!runId) {
    return exportsReady;
  }
  try {
    const response = await request<any[]>(`/runs/${runId}/exports`);
    return response.map(mapExport);
  } catch {
    return exportsReady;
  }
}

export { INTERNAL_API_BASE_URL, PUBLIC_API_BASE_URL };


