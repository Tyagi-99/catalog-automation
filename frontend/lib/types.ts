export type RunStatus = "queued" | "processing" | "review" | "complete" | "failed";

export type RunSummary = {
  id: string;
  name: string;
  uploadedAt: string;
  status: RunStatus;
  totalProducts: number;
  processedProducts: number;
  flaggedProducts: number;
  averageConfidence: number;
};

export type ProductReviewItem = {
  id: string;
  productId: string;
  title: string;
  imageUrl: string;
  status: "approved" | "needs_review" | "failed";
  confidence: number;
  extractedSections: {
    overview: Array<{ label: string; value: string }>;
    features: string[];
    specifications: Array<{ label: string; value: string }>;
    dimensions: Array<{ label: string; value: string }>;
    additionalDetails: Array<{ label: string; value: string }>;
  };
  ocrPreview: string;
  vendorPreview?: string;
  notes: string[];
};

export type ExportFile = {
  id: string;
  label: string;
  type: "excel" | "powerpoint" | "json";
  generatedAt: string;
  sizeLabel: string;
  ready: boolean;
  downloadUrl?: string;
};

export type DashboardStats = {
  productsInLibrary: number;
  processedToday: number;
  reviewQueue: number;
  successRate: number;
  averageRuntime: string;
  exportFreshness: string;
};


