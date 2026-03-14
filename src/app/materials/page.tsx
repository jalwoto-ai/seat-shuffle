"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import { TopNav } from "@/components/top-nav";
import type { AppState } from "@/lib/seat-shuffle-storage";
import { sanitizeState } from "@/lib/seat-shuffle-storage";

type SavedLayout = {
  id: string;
  name: string;
  savedAt: string;
  state: AppState;
  linkedRouletteId?: string;
};

type RouletteHistory = {
  id: string;
  name: string;
  createdAt: string;
  picks: string[];
  filter: "전체" | "남학생" | "여학생";
  linkedLayoutId?: string;
};

const LAYOUTS_KEY = "seat-shuffle-layouts-v1";
const ROULETTE_HISTORY_KEY = "seat-shuffle-roulette-history-v1";

export default function MaterialsPage() {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [savedLayouts, setSavedLayouts] = useState<SavedLayout[]>([]);
  const [status, setStatus] = useState("저장된 자료를 불러오는 중입니다.");
  const [editingNames, setEditingNames] = useState<Record<string, string>>({});
  const [previewLayout, setPreviewLayout] = useState<SavedLayout | null>(null);
  const [search, setSearch] = useState("");
  const [sortMode, setSortMode] = useState<"latest" | "oldest" | "name">("latest");

  useEffect(() => {
    const timer = window.setTimeout(() => {
      try {
        const raw = window.localStorage.getItem(LAYOUTS_KEY);
        if (!raw) {
          setSavedLayouts([]);
          setStatus("저장된 자리배치 자료가 없습니다.");
          return;
        }
        const layouts = (JSON.parse(raw) as SavedLayout[]).map((layout) => ({
          ...layout,
          state: sanitizeState(layout.state),
        }));
        setSavedLayouts(layouts);
        setStatus(`저장된 자리배치 ${layouts.length}건을 불러왔습니다.`);
      } catch {
        setStatus("자료를 읽는 중 문제가 발생했습니다.");
      }
    }, 0);

    return () => window.clearTimeout(timer);
  }, []);

  const totalStudents = useMemo(
    () => savedLayouts.reduce((sum, layout) => sum + layout.state.students.length, 0),
    [savedLayouts],
  );

  const filteredLayouts = useMemo(() => {
    const filtered = savedLayouts.filter((layout) => layout.name.toLowerCase().includes(search.trim().toLowerCase()));
    const sorted = [...filtered];
    if (sortMode === "latest") sorted.sort((a, b) => +new Date(b.savedAt) - +new Date(a.savedAt));
    if (sortMode === "oldest") sorted.sort((a, b) => +new Date(a.savedAt) - +new Date(b.savedAt));
    if (sortMode === "name") sorted.sort((a, b) => a.name.localeCompare(b.name, "ko"));
    return sorted;
  }, [savedLayouts, search, sortMode]);

  function persistLayouts(nextLayouts: SavedLayout[]) {
    setSavedLayouts(nextLayouts);
    window.localStorage.setItem(LAYOUTS_KEY, JSON.stringify(nextLayouts));
  }

  function exportLayoutExcel(layout: SavedLayout) {
    const rows = layout.state.zones.flatMap((zone) =>
      (layout.state.assignments[zone.id] ?? []).map((seat, index) => {
        const student = layout.state.students.find((item) => item.id === seat.studentId);
        return {
          저장이름: layout.name,
          저장시각: new Date(layout.savedAt).toLocaleString("ko-KR"),
          분단: zone.name,
          줄: Math.floor(index / zone.cols) + 1,
          칸: (index % zone.cols) + 1,
          학생이름: student?.name ?? "",
          성별: student?.gender ?? "",
          사용안함: seat.blocked ? "Y" : "N",
          자리속성: seat.seatGender ?? "혼합",
        };
      }),
    );

    const worksheet = XLSX.utils.json_to_sheet(rows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "자리배치기록");
    XLSX.writeFile(workbook, `${layout.name}.xlsx`);
    setStatus(`'${layout.name}' 자료를 엑셀 파일로 내보냈습니다.`);
  }

  function exportAllLayoutsExcel() {
    if (savedLayouts.length === 0) {
      setStatus("내보낼 저장 자료가 없습니다.");
      return;
    }

    const rows = savedLayouts.flatMap((layout) =>
      layout.state.zones.flatMap((zone) =>
        (layout.state.assignments[zone.id] ?? []).map((seat, index) => {
          const student = layout.state.students.find((item) => item.id === seat.studentId);
          return {
            저장이름: layout.name,
            저장시각: new Date(layout.savedAt).toLocaleString("ko-KR"),
            분단: zone.name,
            줄: Math.floor(index / zone.cols) + 1,
            칸: (index % zone.cols) + 1,
            학생이름: student?.name ?? "",
            성별: student?.gender ?? "",
            사용안함: seat.blocked ? "Y" : "N",
            자리속성: seat.seatGender ?? "혼합",
          };
        }),
      ),
    );

    const worksheet = XLSX.utils.json_to_sheet(rows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "자리배치자료");
    XLSX.writeFile(workbook, "seat-shuffle-materials.xlsx");
    setStatus("저장된 자리배치 자료를 엑셀로 내보냈습니다.");
  }

  async function importLayoutFile(file: File) {
    const text = await file.text();
    const parsed = JSON.parse(text);

    const importedLayouts: SavedLayout[] = Array.isArray(parsed)
      ? parsed.map((layout) => ({ ...layout, state: sanitizeState(layout.state) }))
      : [{ ...parsed, state: sanitizeState(parsed.state) }];

    const nextLayouts = [...importedLayouts, ...savedLayouts].reduce<SavedLayout[]>((acc, layout) => {
      if (acc.some((item) => item.id === layout.id)) return acc;
      acc.push(layout);
      return acc;
    }, []);

    persistLayouts(nextLayouts);
    setStatus(`${importedLayouts.length}건의 자료를 가져왔습니다.`);
  }

  function renameLayout(layoutId: string) {
    const nextName = editingNames[layoutId]?.trim();
    if (!nextName) {
      setStatus("제목을 입력해주세요.");
      return;
    }

    const nextLayouts = savedLayouts.map((layout) =>
      layout.id === layoutId ? { ...layout, name: nextName } : layout,
    );
    persistLayouts(nextLayouts);
    setStatus("저장된 자리배치 제목을 변경했습니다.");
  }

  function duplicateLayout(layoutId: string) {
    const target = savedLayouts.find((layout) => layout.id === layoutId);
    if (!target) return;
    const duplicated: SavedLayout = {
      ...target,
      id: `${target.id}-copy-${Date.now()}`,
      name: `${target.name} 복사본`,
      savedAt: new Date().toISOString(),
    };
    persistLayouts([duplicated, ...savedLayouts]);
    setStatus("저장 기록을 복제했습니다.");
  }

  function loadLayoutToWorkspace(layoutId: string) {
    const target = savedLayouts.find((layout) => layout.id === layoutId);
    if (!target) return;
    window.localStorage.setItem("seat-shuffle-state-v2", JSON.stringify(target.state));
    setStatus("선택한 자리배치 기록을 현재 작업 상태로 불러왔습니다. 메인 페이지에서 확인할 수 있습니다.");
  }

  function deleteLayout(layoutId: string) {
    const target = savedLayouts.find((layout) => layout.id === layoutId);
    const nextLayouts = savedLayouts.filter((layout) => layout.id !== layoutId);
    persistLayouts(nextLayouts);

    try {
      const rawHistory = window.localStorage.getItem(ROULETTE_HISTORY_KEY);
      if (rawHistory) {
        const nextHistory = (JSON.parse(rawHistory) as RouletteHistory[]).filter((history) => {
          if (history.linkedLayoutId === layoutId) return false;
          if (target?.linkedRouletteId && history.id === target.linkedRouletteId) return false;
          return true;
        });
        window.localStorage.setItem(ROULETTE_HISTORY_KEY, JSON.stringify(nextHistory));
      }
    } catch {
      // ignore sync cleanup errors
    }

    setStatus("선택한 자료를 삭제했습니다.");
  }

  return (
    <main className="min-h-screen bg-[linear-gradient(180deg,#fff8fb_0%,#f5f7ff_45%,#f8fbf1_100%)] px-4 py-6">
      <div className="mx-auto max-w-6xl space-y-6">
        <TopNav />

        <div className="rounded-[30px] border border-white/80 bg-white/90 p-6 shadow-[0_18px_60px_rgba(99,102,241,0.10)]">
          <div className="flex flex-col gap-4 md:flex-row md:items-center md:justify-between">
            <div>
              <p className="inline-flex rounded-full bg-emerald-100 px-3 py-1 text-sm font-semibold text-emerald-700">자료관리 페이지</p>
              <h1 className="mt-3 text-3xl font-black text-slate-800">자리배치 자료 관리</h1>
              <p className="mt-2 text-sm text-slate-500">저장된 자리배치 기록 확인, 파일 업로드/다운로드, 엑셀 내보내기를 한곳에서 관리합니다.</p>
            </div>
            <div className="rounded-2xl bg-[#f0fdf4] px-4 py-3 text-sm text-slate-600 shadow-[0_8px_20px_rgba(16,185,129,0.10)]">
              저장 자료 <b>{savedLayouts.length}건</b><br />
              누적 학생 <b>{totalStudents}명</b>
            </div>
          </div>
        </div>

        <div className="grid gap-6 xl:grid-cols-[360px_minmax(0,1fr)]">
          <section className="rounded-[28px] border border-white/80 bg-white/92 p-5 shadow-[0_16px_50px_rgba(99,102,241,0.08)]">
            <h2 className="text-xl font-black text-slate-800">파일 작업</h2>
            <div className="mt-4 space-y-3">
              <button onClick={exportAllLayoutsExcel} className="w-full rounded-2xl bg-[linear-gradient(135deg,#10b981_0%,#22c55e_100%)] px-4 py-3 text-sm font-semibold text-white">엑셀 파일로 내보내기</button>
              <button onClick={() => fileInputRef.current?.click()} className="w-full rounded-2xl bg-white px-4 py-3 text-sm font-semibold text-slate-700 shadow-[0_6px_18px_rgba(15,23,42,0.06)]">파일 업로드로 가져오기</button>
              <input
                ref={fileInputRef}
                type="file"
                accept=".json"
                className="hidden"
                onChange={async (e) => {
                  const input = e.currentTarget;
                  const file = input.files?.[0];
                  if (!file) return;
                  await importLayoutFile(file);
                  input.value = "";
                }}
              />
              <div className="rounded-2xl bg-[#f8fafc] px-4 py-4 text-sm leading-6 text-slate-600">
                지원 파일:
                <br />- 개별 자리배치 JSON 파일
                <br />- 여러 저장 자료가 들어 있는 JSON 배열 파일
                <br />- 엑셀은 현재 저장 자료 전체를 한 번에 다운로드합니다.
              </div>
            </div>
          </section>

          <section className="rounded-[28px] border border-white/80 bg-white/92 p-5 shadow-[0_16px_50px_rgba(99,102,241,0.08)]">
            <div className="flex items-center justify-between gap-3">
              <h2 className="text-xl font-black text-slate-800">저장된 자리배치 기록</h2>
              <span className="rounded-full bg-[#f7f7ff] px-3 py-1 text-sm font-semibold text-violet-600">{filteredLayouts.length}건</span>
            </div>
            <p className="mt-2 text-sm text-slate-500">{status}</p>
            <div className="mt-4 grid gap-2 sm:grid-cols-[1fr_140px]">
              <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="제목 검색" className="field" />
              <select value={sortMode} onChange={(e) => setSortMode(e.target.value as "latest" | "oldest" | "name")} className="field">
                <option value="latest">최신순</option>
                <option value="oldest">오래된순</option>
                <option value="name">이름순</option>
              </select>
            </div>
            <div className="mt-4 space-y-3">
              {filteredLayouts.length === 0 ? (
                <div className="rounded-2xl bg-[#f8fafc] px-4 py-5 text-sm text-slate-500">아직 저장된 자료가 없습니다.</div>
              ) : (
                filteredLayouts.map((layout) => (
                  <div key={layout.id} className="rounded-[24px] bg-[#fbfbff] px-4 py-4 shadow-[0_8px_20px_rgba(15,23,42,0.05)]">
                    <div className="flex flex-col gap-4">
                      <div>
                        <p className="text-xs font-semibold tracking-wide text-slate-400 uppercase">저장 기록</p>
                        <input
                          value={editingNames[layout.id] ?? layout.name}
                          onChange={(e) => setEditingNames((prev) => ({ ...prev, [layout.id]: e.target.value }))}
                          className="mt-2 field"
                        />
                        <p className="mt-2 text-xs text-slate-400">{new Date(layout.savedAt).toLocaleString("ko-KR")}</p>
                        <p className="mt-2 text-sm text-slate-500">학생 {layout.state.students.length}명 · 분단 {layout.state.zones.length}개</p>
                      </div>
                      <div className="flex flex-wrap gap-2">
                        <button onClick={() => renameLayout(layout.id)} className="rounded-xl bg-violet-50 px-3 py-2 text-xs font-semibold text-violet-700">제목 저장</button>
                        <button onClick={() => setPreviewLayout(layout)} className="rounded-xl bg-white px-3 py-2 text-xs font-semibold text-slate-700 shadow-[0_6px_18px_rgba(15,23,42,0.06)]">미리보기</button>
                        <button onClick={() => loadLayoutToWorkspace(layout.id)} className="rounded-xl bg-emerald-50 px-3 py-2 text-xs font-semibold text-emerald-700">불러오기</button>
                        <button onClick={() => duplicateLayout(layout.id)} className="rounded-xl bg-sky-50 px-3 py-2 text-xs font-semibold text-sky-700">복제</button>
                        <button onClick={() => exportLayoutExcel(layout)} className="rounded-xl bg-white px-3 py-2 text-xs font-semibold text-slate-700 shadow-[0_6px_18px_rgba(15,23,42,0.06)]">엑셀 다운로드</button>
                        <button onClick={() => deleteLayout(layout.id)} className="rounded-xl bg-rose-50 px-3 py-2 text-xs font-semibold text-rose-500">삭제</button>
                      </div>
                    </div>
                  </div>
                ))
              )}
            </div>
          </section>
        </div>
        {previewLayout && (
          <div className="fixed inset-0 z-50 flex items-start justify-center bg-black/35 px-4 py-8 backdrop-blur-sm">
            <div className="max-h-[90vh] w-full max-w-5xl overflow-auto rounded-[30px] border border-black/10 bg-white p-8 shadow-[0_24px_80px_rgba(0,0,0,0.25)]">
              <div className="flex items-start justify-between gap-4">
                <div>
                  <h2 className="text-3xl font-black text-slate-900">자리배치 미리보기</h2>
                  <p className="mt-2 text-slate-500">{previewLayout.name}</p>
                </div>
                <div className="flex gap-2">
                  <button type="button" onClick={() => loadLayoutToWorkspace(previewLayout.id)} className="rounded-2xl bg-emerald-50 px-4 py-2 text-sm font-semibold text-emerald-700">이 배치 불러오기</button>
                  <button type="button" onClick={() => setPreviewLayout(null)} className="rounded-full bg-zinc-100 px-3 py-2 text-lg font-bold text-zinc-500">×</button>
                </div>
              </div>

              <div className="mt-6 space-y-4">
                <div className="rounded-[22px] bg-[#2b2b2b] px-5 py-4 text-center text-lg font-black text-white">칠판</div>
                <div className="grid gap-4 md:grid-cols-3">
                  {previewLayout.state.zones.map((zone) => (
                    <div key={zone.id} className="rounded-[24px] border border-zinc-200 bg-white p-4 shadow-[0_8px_20px_rgba(15,23,42,0.05)]">
                      <div className="mb-3 flex items-center justify-between">
                        <h3 className="text-lg font-black text-slate-800">{zone.name}</h3>
                        <span className="rounded-full bg-zinc-100 px-3 py-1 text-xs font-semibold text-zinc-500">{zone.rows}×{zone.cols}</span>
                      </div>
                      <div className="grid gap-2" style={{ gridTemplateColumns: `repeat(${zone.cols}, minmax(0, 1fr))` }}>
                        {(previewLayout.state.assignments[zone.id] ?? []).map((seat, index) => {
                          const student = previewLayout.state.students.find((item) => item.id === seat.studentId);
                          return (
                            <div key={`${zone.id}-${index}`} className="rounded-[18px] border border-zinc-200 bg-[#faf8f3] p-3 text-center">
                              <p className="text-[11px] text-zinc-400">{Math.floor(index / zone.cols) + 1}줄 · {(index % zone.cols) + 1}번</p>
                              <p className="mt-2 text-sm font-bold text-slate-700">{student?.name ?? (seat.blocked ? "사용 안 함" : "빈 자리")}</p>
                              {student && <p className="mt-1 text-xs text-zinc-400">{student.gender}학생</p>}
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          </div>
        )}
      </div>
    </main>
  );
}
