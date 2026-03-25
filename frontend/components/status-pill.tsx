type StatusPillProps = {
  tone: "success" | "warning" | "danger" | "info";
  children: React.ReactNode;
};

export function StatusPill({ tone, children }: StatusPillProps) {
  return <span className={`pill ${tone}`}>{children}</span>;
}



