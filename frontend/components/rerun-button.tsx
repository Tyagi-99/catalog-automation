"use client";

import { useRouter } from "next/navigation";
import { useState } from "react";

const API_BASE_URL = process.env.NEXT_PUBLIC_API_BASE_URL || "http://localhost:8000";

type RerunButtonProps = {
  runId: string;
  className?: string;
  label?: string;
};

export function RerunButton({ runId, className = "button secondary", label = "Run again" }: RerunButtonProps) {
  const router = useRouter();
  const [loading, setLoading] = useState(false);

  async function handleClick() {
    try {
      setLoading(true);
      const response = await fetch(`${API_BASE_URL}/runs/${runId}/rerun`, {
        method: "POST",
        cache: "no-store"
      });

      if (!response.ok) {
        throw new Error("Failed to rerun batch");
      }

      const run = await response.json();
      router.push(`/runs/${run.id}`);
      router.refresh();
    } catch (error) {
      console.error(error);
      window.alert("Could not start the rerun. Please try again.");
      setLoading(false);
    }
  }

  return (
    <button type="button" className={className} onClick={handleClick} disabled={loading}>
      {loading ? "Starting..." : label}
    </button>
  );
}
