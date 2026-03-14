"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import { TopNav } from "@/components/top-nav";
import {
  type AppState,
  type Gender,
  loadState,
  makeId,
  saveState,
} from "@/lib/seat-shuffle-storage";

type StudentSnapshot = {
  id: string;
  name: string;
  savedAt: string;
  students: AppState["students"];
};

const STUDENT_SNAPSHOTS_KEY = "seat-shuffle-student-snapshots-v1";

export default function StudentsPage() {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [state, setState] = useState<AppState>(loadState);
  const [name, setName] = useState("");
  const [gender, setGender] = useState<Gender>("여");
  const [search, setSearch] = useState("");
  const [filter, setFilter] = useState<"전체" | "남" | "여">("전체");
  const [saveTitle, setSaveTitle] = useState("");
  const [status, setStatus] = useState("학생 정보를 관리할 수 있습니다.");
  const [studentSnapshots, setStudentSnapshots] = useState<StudentSnapshot[]>([]);

  useEffect(() => {
    saveState(state);
  }, [state]);

  useEffect(() => {
    const timer = window.setTimeout(() => {
      try {
        const raw = window.localStorage.getItem(STUDENT_SNAPSHOTS_KEY);
        if (!raw) return;
        setStudentSnapshots(JSON.parse(raw) as StudentSnapshot[]);
      } catch {
        setStatus("저장된 학생 관리 기록을 읽는 중 문제가 발생했습니다.");
      }
    }, 0);
    return () => window.clearTimeout(timer);
  }, []);

  const filtered = useMemo(
    () =>
      state.students.filter(
        (student) =>
          student.name.includes(search.trim()) &&
          (filter === "전체" || student.gender === filter),
      ),
    [state.students, search, filter],
  );

  function persistSnapshots(nextSnapshots: StudentSnapshot[]) {
    setStudentSnapshots(nextSnapshots);
    window.localStorage.setItem(STUDENT_SNAPSHOTS_KEY, JSON.stringify(nextSnapshots));
  }

  function addStudent() {
    const trimmed = name.trim();
    if (!trimmed) return;
    setState((prev) => ({
      ...prev,
      students: [...prev.students, { id: makeId("student"), name: trimmed, gender }],
    }));
    setName("");
    setStatus(`${trimmed} 학생을 추가했습니다.`);
  }

  function updateStudent(id: string, patch: Record<string, unknown>) {
    setState((prev) => ({
      ...prev,
      students: prev.students.map((student) =>
        student.id === id ? { ...student, ...patch } : student,
      ),
    }));
    setStatus("학생 정보를 수정했습니다.");
  }

  function removeStudent(id: string) {
    setState((prev) => ({
      ...prev,
      students: prev.students.filter((student) => student.id !== id),
      pairRules: prev.pairRules.filter((rule) => rule.studentA !== id && rule.studentB !== id),
    }));
    setStatus("학생을 삭제했습니다.");
  }

  function saveStudentSnapshot() {
    const title = saveTitle.trim();
    if (!title) {
      setStatus("저장할 제목을 입력해주세요.");
      return;
    }

    const snapshot: StudentSnapshot = {
      id: makeId("students"),
      name: title,
      savedAt: new Date().toISOString(),
      students: state.students,
    };
    const nextSnapshots = [snapshot, ...studentSnapshots].slice(0, 50);
    persistSnapshots(nextSnapshots);
    setSaveTitle("");
    setStatus(`'${title}' 이름으로 학생 목록을 저장했습니다.`);
  }

  function loadStudentSnapshot(snapshotId: string) {
    const target = studentSnapshots.find((snapshot) => snapshot.id === snapshotId);
    if (!target) return;
    setState((prev) => ({ ...prev, students: target.students }));
    setStatus(`'${target.name}' 학생 목록을 불러왔습니다.`);
  }

  function duplicateStudentSnapshot(snapshotId: string) {
    const target = studentSnapshots.find((snapshot) => snapshot.id === snapshotId);
    if (!target) return;
    const duplicated: StudentSnapshot = {
      ...target,
      id: makeId("students-copy"),
      name: `${target.name} 복사본`,
      savedAt: new Date().toISOString(),
    };
    persistSnapshots([duplicated, ...studentSnapshots]);
    setStatus("학생 목록 저장본을 복제했습니다.");
  }

  function deleteStudentSnapshot(snapshotId: string) {
    const nextSnapshots = studentSnapshots.filter((snapshot) => snapshot.id !== snapshotId);
    persistSnapshots(nextSnapshots);
    setStatus("학생 목록 저장본을 삭제했습니다.");
  }

  function renameStudentSnapshot(snapshotId: string, nextName: string) {
    const trimmed = nextName.trim();
    if (!trimmed) {
      setStatus("제목은 비워둘 수 없습니다.");
      return;
    }
    const nextSnapshots = studentSnapshots.map((snapshot) =>
      snapshot.id === snapshotId ? { ...snapshot, name: trimmed } : snapshot,
    );
    persistSnapshots(nextSnapshots);
    setStatus("학생 목록 저장본 제목을 변경했습니다.");
  }

  function downloadStudentExcel() {
    const rows = state.students.map((student) => ({
      이름: student.name,
      성별: student.gender,
      맨뒤제외: student.avoidBack ? "Y" : "N",
      앞줄우선: student.preferFront ? "Y" : "N",
      혼자앉기금지: student.avoidSolo ? "Y" : "N",
    }));
    const worksheet = XLSX.utils.json_to_sheet(rows.length > 0 ? rows : [{ 이름: "", 성별: "여", 맨뒤제외: "N", 앞줄우선: "N", 혼자앉기금지: "N" }]);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "학생목록");
    XLSX.writeFile(workbook, "seat-shuffle-students.xlsx");
    setStatus("학생 목록을 엑셀로 다운로드했습니다.");
  }

  function downloadSampleTemplate() {
    const sampleRows = [
      { 이름: "김하늘", 성별: "여", 맨뒤제외: "N", 앞줄우선: "Y", 혼자앉기금지: "N" },
      { 이름: "박준호", 성별: "남", 맨뒤제외: "Y", 앞줄우선: "N", 혼자앉기금지: "Y" },
    ];
    const worksheet = XLSX.utils.json_to_sheet(sampleRows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "샘플양식");
    XLSX.writeFile(workbook, "학생정보-샘플작성양식.xlsx");
    setStatus("샘플 작성 양식을 엑셀 파일로 다운로드했습니다.");
  }

  async function importStudentExcel(file: File) {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    const worksheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json<Record<string, string | number | boolean>>(worksheet, { defval: "" });
    const students = rows
      .map((row) => {
        const studentName = String(row["이름"] ?? "").trim();
        if (!studentName) return null;
        return {
          id: makeId("student"),
          name: studentName,
          gender: String(row["성별"] ?? "여") === "남" ? "남" : "여",
          avoidBack: ["Y", "y", "1", "true", "예"].includes(String(row["맨뒤제외"] ?? "N")),
          preferFront: ["Y", "y", "1", "true", "예"].includes(String(row["앞줄우선"] ?? "N")),
          avoidSolo: ["Y", "y", "1", "true", "예"].includes(String(row["혼자앉기금지"] ?? "N")),
        } as AppState["students"][number];
      })
      .filter((student): student is AppState["students"][number] => Boolean(student));

    setState((prev) => ({ ...prev, students }));
    setStatus(`엑셀에서 학생 ${students.length}명을 불러왔습니다.`);
  }

  return (
    <main className="min-h-screen bg-[linear-gradient(180deg,#fff8fb_0%,#f5f7ff_45%,#f8fbf1_100%)] px-4 py-6">
      <div className="mx-auto max-w-6xl space-y-6">
        <TopNav />
        <div className="rounded-[30px] border border-white/80 bg-white/90 p-6 shadow-[0_18px_60px_rgba(99,102,241,0.10)]">
          <div className="flex flex-col gap-4 md:flex-row md:items-center md:justify-between">
            <div>
              <p className="inline-flex rounded-full bg-violet-100 px-3 py-1 text-sm font-semibold text-violet-700">학생 관리 페이지</p>
              <h1 className="mt-3 text-3xl font-black text-slate-800">학생 정보 관리</h1>
              <p className="mt-2 text-sm text-slate-500">업로드하거나 수정한 학생 목록을 저장하고 다시 불러와서 관리할 수 있습니다.</p>
            </div>
            <div className="rounded-2xl bg-[#f7f7ff] px-4 py-3 text-sm text-slate-600 shadow-[0_8px_20px_rgba(99,102,241,0.08)]">
              등록 학생 <b>{state.students.length}명</b><br />
              저장본 <b>{studentSnapshots.length}개</b>
            </div>
          </div>
        </div>

        <div className="grid gap-3 md:grid-cols-3">
          <div className="rounded-[24px] bg-[linear-gradient(135deg,#eef2ff_0%,#ffffff_100%)] p-4 shadow-[0_10px_24px_rgba(99,102,241,0.08)]">
            <p className="text-xs font-black uppercase tracking-wide text-violet-500">전체</p>
            <p className="mt-2 text-2xl font-black text-slate-800">{state.students.length}명</p>
          </div>
          <div className="rounded-[24px] bg-[linear-gradient(135deg,#e0f2fe_0%,#ffffff_100%)] p-4 shadow-[0_10px_24px_rgba(56,189,248,0.08)]">
            <p className="text-xs font-black uppercase tracking-wide text-sky-500">남학생</p>
            <p className="mt-2 text-2xl font-black text-slate-800">{state.students.filter((student) => student.gender === "남").length}명</p>
          </div>
          <div className="rounded-[24px] bg-[linear-gradient(135deg,#fdf2f8_0%,#ffffff_100%)] p-4 shadow-[0_10px_24px_rgba(236,72,153,0.08)]">
            <p className="text-xs font-black uppercase tracking-wide text-pink-500">여학생</p>
            <p className="mt-2 text-2xl font-black text-slate-800">{state.students.filter((student) => student.gender === "여").length}명</p>
          </div>
        </div>

        <div className="grid gap-6 xl:grid-cols-[340px_minmax(0,1fr)]">
          <section className="space-y-6">
            <div className="rounded-[28px] border border-white/80 bg-white/92 p-5 shadow-[0_16px_50px_rgba(99,102,241,0.08)]">
              <h2 className="text-xl font-bold text-slate-800">파일 작업</h2>
              <div className="mt-4 space-y-3">
                <button onClick={downloadStudentExcel} className="w-full rounded-2xl bg-[linear-gradient(135deg,#10b981_0%,#22c55e_100%)] px-4 py-3 text-sm font-semibold text-white">엑셀 파일로 내보내기</button>
                <button onClick={() => fileInputRef.current?.click()} className="w-full rounded-2xl bg-white px-4 py-3 text-sm font-semibold text-slate-700 shadow-[0_6px_18px_rgba(15,23,42,0.06)]">파일 업로드로 가져오기</button>
                <button onClick={downloadSampleTemplate} className="w-full rounded-2xl bg-violet-50 px-4 py-3 text-sm font-semibold text-violet-700">샘플 작성 양식 다운로드</button>
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={async (e) => {
                    const input = e.currentTarget;
                    const file = input.files?.[0];
                    if (!file) return;
                    await importStudentExcel(file);
                    input.value = "";
                  }}
                />
                <div className="rounded-2xl bg-[#f8fafc] px-4 py-4 text-sm leading-6 text-slate-600">
                  지원 컬럼: 이름, 성별, 맨뒤제외, 앞줄우선, 혼자앉기금지
                  <br />성별은 여/남, 옵션은 Y/N 형식으로 작성하면 됩니다.
                </div>
              </div>
            </div>

            <section className="rounded-[28px] border border-white/80 bg-white/92 p-5 shadow-[0_16px_50px_rgba(99,102,241,0.08)]">
              <h2 className="text-xl font-bold text-slate-800">학생 빠른 추가</h2>
              <div className="mt-4 space-y-3">
                <input value={name} onChange={(e) => setName(e.target.value)} placeholder="학생 이름" className="field" />
                <div className="flex gap-2">
                  <select value={gender} onChange={(e) => setGender(e.target.value as Gender)} className="field flex-1">
                    <option value="여">여학생</option>
                    <option value="남">남학생</option>
                  </select>
                  <button onClick={addStudent} className="rounded-2xl bg-[linear-gradient(135deg,#6366f1_0%,#8b5cf6_100%)] px-5 py-3 text-sm font-semibold text-white">추가</button>
                </div>
              </div>
            </section>
          </section>

          <section className="space-y-6">
            <section className="rounded-[28px] border border-white/80 bg-white/92 p-5 shadow-[0_16px_50px_rgba(99,102,241,0.08)]">
              <div className="grid gap-3 md:grid-cols-[1fr_auto]">
                <input value={saveTitle} onChange={(e) => setSaveTitle(e.target.value)} placeholder="예: 2학기 1반 학생목록" className="field" />
                <button onClick={saveStudentSnapshot} className="rounded-2xl bg-[#232323] px-5 py-3 text-sm font-semibold text-white">현재 목록 저장</button>
              </div>
              <p className="mt-3 text-sm text-slate-500">{status}</p>
            </section>

            <section className="rounded-[28px] border border-white/80 bg-white/92 p-5 shadow-[0_16px_50px_rgba(99,102,241,0.08)]">
              <div className="grid gap-2 sm:grid-cols-[1fr_120px]">
                <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="학생 검색" className="field" />
                <select value={filter} onChange={(e) => setFilter(e.target.value as "전체" | "남" | "여")} className="field">
                  <option value="전체">전체</option>
                  <option value="남">남학생</option>
                  <option value="여">여학생</option>
                </select>
              </div>
              <div className="mt-3 rounded-2xl bg-[#f7f7ff] px-4 py-3 text-sm text-slate-600">표시 학생 {filtered.length}명 / 전체 {state.students.length}명</div>
              <div className="mt-4 max-h-[420px] overflow-auto rounded-2xl border border-zinc-200">
                <table className="min-w-full border-collapse text-sm">
                  <thead className="sticky top-0 bg-[#f7f5ef] text-zinc-600">
                    <tr>
                      <th className="border-b border-zinc-200 px-3 py-3 text-left">이름</th>
                      <th className="border-b border-zinc-200 px-3 py-3 text-left">성별</th>
                      <th className="border-b border-zinc-200 px-3 py-3 text-left">맨뒤제외</th>
                      <th className="border-b border-zinc-200 px-3 py-3 text-left">앞줄우선</th>
                      <th className="border-b border-zinc-200 px-3 py-3 text-left">혼자금지</th>
                      <th className="border-b border-zinc-200 px-3 py-3 text-left">관리</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filtered.map((student) => (
                      <tr key={student.id} className="bg-white">
                        <td className="border-b border-zinc-100 px-2 py-2"><input value={student.name} onChange={(e) => updateStudent(student.id, { name: e.target.value })} className="tableField" /></td>
                        <td className="border-b border-zinc-100 px-2 py-2"><select value={student.gender} onChange={(e) => updateStudent(student.id, { gender: e.target.value })} className="tableField"><option value="여">여</option><option value="남">남</option></select></td>
                        <td className="border-b border-zinc-100 px-2 py-2 text-center"><input type="checkbox" checked={Boolean(student.avoidBack)} onChange={(e) => updateStudent(student.id, { avoidBack: e.target.checked })} /></td>
                        <td className="border-b border-zinc-100 px-2 py-2 text-center"><input type="checkbox" checked={Boolean(student.preferFront)} onChange={(e) => updateStudent(student.id, { preferFront: e.target.checked })} /></td>
                        <td className="border-b border-zinc-100 px-2 py-2 text-center"><input type="checkbox" checked={Boolean(student.avoidSolo)} onChange={(e) => updateStudent(student.id, { avoidSolo: e.target.checked })} /></td>
                        <td className="border-b border-zinc-100 px-2 py-2"><button onClick={() => removeStudent(student.id)} className="rounded-xl bg-rose-50 px-3 py-2 text-xs font-semibold text-rose-500">삭제</button></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>

            <section className="rounded-[28px] border border-white/80 bg-white/92 p-5 shadow-[0_16px_50px_rgba(99,102,241,0.08)]">
              <div className="flex items-center justify-between gap-3">
                <h2 className="text-xl font-bold text-slate-800">저장된 학생 목록</h2>
                <span className="rounded-full bg-[#f7f7ff] px-3 py-1 text-sm font-semibold text-violet-600">{studentSnapshots.length}건</span>
              </div>
              <div className="mt-4 space-y-3">
                {studentSnapshots.length === 0 ? (
                  <div className="rounded-2xl bg-[#f8fafc] px-4 py-5 text-sm text-slate-500">아직 저장된 학생 목록이 없습니다.</div>
                ) : (
                  studentSnapshots.map((snapshot) => (
                    <div key={snapshot.id} className="rounded-[24px] bg-[#fbfbff] px-4 py-4 shadow-[0_8px_20px_rgba(15,23,42,0.05)]">
                      <div className="flex flex-col gap-3 md:flex-row md:items-center md:justify-between">
                        <div className="min-w-0 flex-1">
                          <input
                            value={snapshot.name}
                            onChange={(e) => renameStudentSnapshot(snapshot.id, e.target.value)}
                            className="field"
                          />
                          <p className="mt-2 text-xs text-slate-400">{new Date(snapshot.savedAt).toLocaleString("ko-KR")}</p>
                          <p className="mt-2 text-sm text-slate-500">학생 {snapshot.students.length}명</p>
                        </div>
                        <div className="flex flex-wrap gap-2">
                          <button onClick={() => loadStudentSnapshot(snapshot.id)} className="rounded-xl bg-emerald-50 px-3 py-2 text-xs font-semibold text-emerald-700">불러오기</button>
                          <button onClick={() => duplicateStudentSnapshot(snapshot.id)} className="rounded-xl bg-sky-50 px-3 py-2 text-xs font-semibold text-sky-700">복제</button>
                          <button onClick={() => deleteStudentSnapshot(snapshot.id)} className="rounded-xl bg-rose-50 px-3 py-2 text-xs font-semibold text-rose-500">삭제</button>
                        </div>
                      </div>
                    </div>
                  ))
                )}
              </div>
            </section>
          </section>
        </div>
      </div>
    </main>
  );
}
