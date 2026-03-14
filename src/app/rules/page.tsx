"use client";

import { useEffect, useMemo, useState } from "react";
import { TopNav } from "@/components/top-nav";
import { type AppState, loadState, makeId, saveState } from "@/lib/seat-shuffle-storage";

export default function RulesPage() {
  const [state, setState] = useState<AppState>(loadState);
  const [pairA, setPairA] = useState("");
  const [pairB, setPairB] = useState("");

  useEffect(() => {
    saveState(state);
  }, [state]);

  const studentMap = useMemo(
    () => Object.fromEntries(state.students.map((student) => [student.id, student])),
    [state.students],
  );

  function addPairRule() {
    if (!pairA || !pairB || pairA === pairB) return;
    setState((prev) => ({
      ...prev,
      pairRules: [...prev.pairRules, { id: makeId("pair"), studentA: pairA, studentB: pairB }],
    }));
    setPairA("");
    setPairB("");
  }

  function removePairRule(ruleId: string) {
    setState((prev) => ({ ...prev, pairRules: prev.pairRules.filter((rule) => rule.id !== ruleId) }));
  }

  return (
    <main className="min-h-screen bg-[linear-gradient(180deg,#fff8fb_0%,#f5f7ff_45%,#f8fbf1_100%)] px-4 py-6">
      <div className="mx-auto max-w-4xl space-y-6">
        <TopNav />
        <div className="rounded-[30px] border border-white/80 bg-white/90 p-6 shadow-[0_18px_60px_rgba(99,102,241,0.10)]">
          <div className="flex flex-col gap-4 md:flex-row md:items-center md:justify-between">
            <div>
              <p className="inline-flex rounded-full bg-amber-100 px-3 py-1 text-sm font-semibold text-amber-700">규칙 관리 페이지</p>
              <h1 className="mt-3 text-3xl font-black text-slate-800">함께 앉기 금지 규칙</h1>
              <p className="mt-2 text-sm text-slate-500">메인 화면과 분리해서 더 깔끔하고 정돈된 방식으로 규칙을 관리할 수 있습니다.</p>
            </div>
            <div className="rounded-2xl bg-[#fff7ed] px-4 py-3 text-sm text-slate-600 shadow-[0_8px_20px_rgba(245,158,11,0.10)]">
              등록 규칙 <b>{state.pairRules.length}개</b>
            </div>
          </div>
        </div>

        <div className="grid gap-3 md:grid-cols-2">
          <div className="rounded-[24px] bg-[linear-gradient(135deg,#fff7ed_0%,#ffffff_100%)] p-4 shadow-[0_10px_24px_rgba(245,158,11,0.08)]">
            <p className="text-xs font-black uppercase tracking-wide text-amber-500">전체 규칙</p>
            <p className="mt-2 text-2xl font-black text-slate-800">{state.pairRules.length}개</p>
          </div>
          <div className="rounded-[24px] bg-[linear-gradient(135deg,#eef2ff_0%,#ffffff_100%)] p-4 shadow-[0_10px_24px_rgba(99,102,241,0.08)]">
            <p className="text-xs font-black uppercase tracking-wide text-violet-500">학생 데이터 연동</p>
            <p className="mt-2 text-base font-black text-slate-800">등록 학생 {state.students.length}명 기준으로 규칙 관리</p>
          </div>
        </div>

        <section className="rounded-[28px] border border-white/80 bg-white/92 p-5 shadow-[0_16px_50px_rgba(99,102,241,0.08)]">
          <h2 className="text-xl font-bold text-slate-800">금지 조합 추가</h2>
          <div className="mt-4 grid gap-2 sm:grid-cols-2">
            <select value={pairA} onChange={(e) => setPairA(e.target.value)} className="field">
              <option value="">학생 선택</option>
              {state.students.map((student) => <option key={student.id} value={student.id}>{student.name}</option>)}
            </select>
            <select value={pairB} onChange={(e) => setPairB(e.target.value)} className="field">
              <option value="">학생 선택</option>
              {state.students.map((student) => <option key={student.id} value={student.id}>{student.name}</option>)}
            </select>
          </div>
          <button onClick={addPairRule} className="mt-3 w-full rounded-2xl bg-[linear-gradient(135deg,#f59e0b_0%,#f97316_100%)] px-4 py-3 text-sm font-semibold text-white">금지 조합 추가</button>
        </section>

        <section className="rounded-[28px] border border-white/80 bg-white/92 p-5 shadow-[0_16px_50px_rgba(99,102,241,0.08)]">
          <h2 className="text-xl font-bold text-slate-800">등록된 금지 규칙</h2>
          <div className="mt-4 space-y-2">
            {state.pairRules.length === 0 ? (
              <p className="text-sm text-slate-500">등록된 규칙이 없습니다.</p>
            ) : (
              state.pairRules.map((rule) => (
                <div key={rule.id} className="flex items-center justify-between rounded-2xl bg-[#f8f7ff] px-4 py-3 text-sm">
                  <span className="font-semibold text-slate-700">{studentMap[rule.studentA]?.name} · {studentMap[rule.studentB]?.name}</span>
                  <button onClick={() => removePairRule(rule.id)} className="rounded-xl bg-rose-50 px-3 py-2 text-xs font-semibold text-rose-500">삭제</button>
                </div>
              ))
            )}
          </div>
        </section>
      </div>
    </main>
  );
}
