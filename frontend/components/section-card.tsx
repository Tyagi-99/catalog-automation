import { ReactNode } from "react";

type SectionCardProps = {
  title: string;
  description?: string;
  aside?: ReactNode;
  children: ReactNode;
  compact?: boolean;
};

export function SectionCard({ title, description, aside, children, compact = false }: SectionCardProps) {
  return (
    <section className={`card${compact ? " compact" : ""}`}>
      <div className="card-header">
        <div>
          <h2>{title}</h2>
          {description ? <p>{description}</p> : null}
        </div>
        {aside}
      </div>
      {children}
    </section>
  );
}



