import { DashboardStats, ExportFile, ProductReviewItem, RunSummary } from "@/lib/types";

export const dashboardStats: DashboardStats = {
  productsInLibrary: 1248,
  processedToday: 118,
  reviewQueue: 23,
  successRate: 92,
  averageRuntime: "7.4 min / 100 items",
  exportFreshness: "updated 12 minutes ago"
};

export const recentRuns: RunSummary[] = [
  {
    id: "run-240324-a",
    name: "School Furniture Batch",
    uploadedAt: "24 Mar 2026, 09:10",
    status: "processing",
    totalProducts: 120,
    processedProducts: 78,
    flaggedProducts: 11,
    averageConfidence: 0.81
  },
  {
    id: "run-240323-b",
    name: "Classroom Seating Refresh",
    uploadedAt: "23 Mar 2026, 17:42",
    status: "review",
    totalProducts: 64,
    processedProducts: 64,
    flaggedProducts: 15,
    averageConfidence: 0.76
  },
  {
    id: "run-240323-a",
    name: "Training Center Desks",
    uploadedAt: "23 Mar 2026, 10:05",
    status: "complete",
    totalProducts: 96,
    processedProducts: 96,
    flaggedProducts: 6,
    averageConfidence: 0.89
  }
];

export const pipelineStages = [
  { label: "Input ingest", detail: "Excel rows, image paths, vendor URLs", progress: 100 },
  { label: "OCR extraction", detail: "RapidOCR reads visible catalog-card text", progress: 100 },
  { label: "AI structuring", detail: "Structured Outputs maps sections into JSON", progress: 65 },
  { label: "Review queue", detail: "Low-confidence products wait for approval", progress: 41 },
  { label: "Exports", detail: "Excel, PPT, and JSON deliverables", progress: 28 }
];

export const reviewItems: ProductReviewItem[] = [
  {
    id: "item-sd109",
    productId: "SD-109",
    title: "Student Desk",
    imageUrl: "/sample-product-card.svg",
    status: "needs_review",
    confidence: 0.74,
    extractedSections: {
      overview: [
        { label: "Product", value: "Student Desk with Attached Chair" },
        { label: "Model", value: "SD-109" },
        { label: "Origin", value: "China" },
        { label: "Weight", value: "Approx. 50 kg" }
      ],
      features: [
        "Durable wooden desk top with powder-coated steel frame",
        "Scratch-resistant coated surface for long-term use",
        "Integrated storage basket under desk for books and supplies",
        "Available in multiple colors"
      ],
      specifications: [
        { label: "Desk Top Material", value: "Wooden laminated board" },
        { label: "Frame Material", value: "Powder-coated steel structure" },
        { label: "Chair Material", value: "Reinforced plastic seat with steel legs" },
        { label: "Application", value: "Schools, classrooms, training centers, study rooms" }
      ],
      dimensions: [
        { label: "Desk Width", value: "72 cm" },
        { label: "Chair Depth", value: "49 cm" },
        { label: "Chair Height", value: "76 cm" },
        { label: "Seat Width", value: "43 cm" }
      ],
      additionalDetails: [
        { label: "Surface Finish", value: "Scratch-resistant coating" },
        { label: "Storage", value: "Metal book rack under the desk" },
        { label: "Assembly", value: "Delivered flat packed with installation instructions" }
      ]
    },
    ocrPreview:
      "SD-109 Student Desk Product Overview Product: Student Desk with Attached Chair Model: SD-109 Origin: China Weight: Approx. 50 kg...",
    vendorPreview: "No vendor URL supplied. Image-first extraction path was used.",
    notes: ["Color list is visible but partially truncated in OCR.", "Dimensions were extracted cleanly."]
  },
  {
    id: "item-sd203",
    productId: "SD-203",
    title: "Classroom Study Desk Set",
    imageUrl: "/sample-product-card.svg",
    status: "failed",
    confidence: 0.42,
    extractedSections: {
      overview: [{ label: "Product", value: "Desk and chair classroom set" }],
      features: [],
      specifications: [],
      dimensions: [],
      additionalDetails: []
    },
    ocrPreview: "Low text quality detected. Several blocks were unreadable due to blur.",
    notes: ["Re-run with a sharper image.", "No vendor URL available for fallback search."]
  }
];

export const exportsReady: ExportFile[] = [
  {
    id: "excel-current",
    label: "Master Catalog Workbook",
    type: "excel",
    generatedAt: "24 Mar 2026, 09:28",
    sizeLabel: "248 KB",
    ready: true
  },
  {
    id: "ppt-current",
    label: "Sales Slide Deck",
    type: "powerpoint",
    generatedAt: "24 Mar 2026, 09:28",
    sizeLabel: "5.1 MB",
    ready: true
  },
  {
    id: "json-current",
    label: "Structured Product JSON",
    type: "json",
    generatedAt: "24 Mar 2026, 09:28",
    sizeLabel: "96 KB",
    ready: true
  }
];

export const activityFeed = [
  "11 products moved into review because dimensions were missing.",
  "Vendor text fetch succeeded for 32 products in the latest batch.",
  "The OCR stage is performing above baseline on classroom furniture cards.",
  "PowerPoint export template was refreshed with the current company branding."
];



