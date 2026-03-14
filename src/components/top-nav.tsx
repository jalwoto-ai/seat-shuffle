"use client";

import Link from "next/link";
import { usePathname } from "next/navigation";
import type { ReactNode } from "react";

const items = [
  { href: "/", label: "메인" },
  { href: "/materials", label: "자료관리" },
  { href: "/students", label: "학생 관리" },
];

export function TopNav({ actions }: { actions?: ReactNode }) {
  const pathname = usePathname();

  return (
    <nav className="rounded-[28px] border border-white/80 bg-white/88 p-3 shadow-[0_14px_40px_rgba(99,102,241,0.08)] backdrop-blur">
      <div className="flex flex-col gap-3 md:flex-row md:items-center md:justify-between">
        <div>
          <p className="text-sm font-black text-slate-800">Seat Shuffle</p>
          <p className="text-xs text-slate-500">예쁘고 깔끔한 교실 자리 바꾸기</p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          {items.map((item) => {
            const active = pathname === item.href;
            return (
              <Link
                key={item.href}
                href={item.href}
                className={`rounded-full px-4 py-2 text-sm font-semibold transition ${
                  active
                    ? "bg-[linear-gradient(135deg,#6366f1_0%,#8b5cf6_100%)] text-white shadow-[0_10px_20px_rgba(99,102,241,0.24)]"
                    : "bg-white text-slate-600 shadow-[0_6px_18px_rgba(15,23,42,0.06)] hover:bg-[#f8f7ff]"
                }`}
              >
                {item.label}
              </Link>
            );
          })}
          {actions}
        </div>
      </div>
    </nav>
  );
}
