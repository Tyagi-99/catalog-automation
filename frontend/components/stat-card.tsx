import { ReactNode } from "react";

type StatCardProps = {
  label: string;
  value: string;
  detail: string;
  trend?: ReactNode;
};

export function StatCard({ label, value, detail, trend }: StatCardProps) {
  return (
    <section className="card compact">
      <div className="subtle-copy">{label}</div>
      <div className="stat-value">{value}</div>
      <div className="subtle-copy">{detail}</div>
      {trend ? <div style={{ marginTop: 14 }}>{trend}</div> : null}
    </section>
  );
}


