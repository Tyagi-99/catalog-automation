"use client";

import Link from "next/link";
import { usePathname } from "next/navigation";

const links = [
  { href: "/", label: "Dashboard", meta: "Overview" },
  { href: "/new-run", label: "New Run", meta: "Upload" },
  { href: "/runs", label: "Runs", meta: "Tracking" },
  { href: "/review", label: "Review Queue", meta: "Quality" },
  { href: "/exports", label: "Exports", meta: "Deliverables" }
];

export function Sidebar() {
  const pathname = usePathname();

  return (
    <aside className="sidebar">
      <div className="brand">
        <span className="brand-kicker">Catalog OS</span>
        <div className="brand-title">Atlas Desk</div>
        <p className="brand-copy">
          A control room for OCR extraction, product review, and polished catalog exports.
        </p>
      </div>

      <nav className="sidebar-nav">
        {links.map((link) => {
          const active = pathname === link.href;
          return (
            <Link key={link.href} href={link.href} className={`nav-link${active ? " active" : ""}`}>
              <span>{link.label}</span>
              <span className="nav-meta">{link.meta}</span>
            </Link>
          );
        })}
      </nav>

      <div className="sidebar-panel">
        <h3>Pipeline posture</h3>
        <p>
          Keep the happy path image-first. Use vendor fetch only as enrichment, and push low-confidence items into review before export.
        </p>
      </div>
    </aside>
  );
}



