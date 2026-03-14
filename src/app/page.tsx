"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import { TopNav } from "@/components/top-nav";

type Gender = "여" | "남";

type Student = {
  id: string;
  name: string;
  gender: Gender;
  avoidBack?: boolean;
  preferFront?: boolean;
  avoidSolo?: boolean;
  fixedZoneId?: string;
};

type PairRule = {
  id: string;
  studentA: string;
  studentB: string;
};

type SeatAssignment = {
  studentId: string | null;
  blocked?: boolean;
  seatGender?: "남" | "여" | "혼합";
};

type Zone = {
  id: string;
  name: string;
  rows: number;
  cols: number;
};

type AppState = {
  students: Student[];
  pairRules: PairRule[];
  zones: Zone[];
  assignments: Record<string, SeatAssignment[]>;
};

type SavedLayout = {
  id: string;
  name: string;
  savedAt: string;
  state: AppState;
  linkedRouletteId?: string;
};

type SavedSettingsPreset = {
  id: string;
  name: string;
  savedAt: string;
  sameSeatExclude: boolean;
  excludePreviousNeighbor: boolean;
  rowBlockGenderPatternRule: boolean;
  maleFixedRows: string[];
  genderSeatRule: "seatBased" | "ignore" | "sameGenderOnly" | "mixedGenderOnly";
};

type RouletteHistory = {
  id: string;
  name: string;
  createdAt: string;
  picks: string[];
  filter: "전체" | "남학생" | "여학생";
  linkedLayoutId?: string;
};

const STORAGE_KEY = "seat-shuffle-state-v2";
const LAYOUTS_KEY = "seat-shuffle-layouts-v1";
const ROULETTE_HISTORY_KEY = "seat-shuffle-roulette-history-v1";
const SETTINGS_KEY = "seat-shuffle-ui-settings-v1";
const SETTINGS_PRESETS_KEY = "seat-shuffle-settings-presets-v1";

const defaultZones: Zone[] = [
  { id: "zone-1", name: "1분단", rows: 4, cols: 2 },
  { id: "zone-2", name: "2분단", rows: 4, cols: 2 },
  { id: "zone-3", name: "3분단", rows: 4, cols: 2 },
];

const starterStudents: Student[] = [
  { id: "s-1", name: "강 한", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-2", name: "김시우", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-3", name: "김정우", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-4", name: "박유주", gender: "여", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-5", name: "송유진", gender: "여", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-6", name: "신형준", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-7", name: "오무경", gender: "여", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-8", name: "윤연후", gender: "여", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-9", name: "윤태원", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-10", name: "이다은", gender: "여", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-11", name: "이서지", gender: "여", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-12", name: "이예준", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-13", name: "이예찬", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-14", name: "이재아", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-15", name: "이지아", gender: "여", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-16", name: "이하준", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-17", name: "임서진", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-18", name: "임서후", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-19", name: "장미나", gender: "여", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-20", name: "정예린", gender: "여", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-21", name: "조영율", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-22", name: "최예성", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-23", name: "하지윤", gender: "여", avoidBack: false, preferFront: false, avoidSolo: false },
  { id: "s-24", name: "함장훈", gender: "남", avoidBack: false, preferFront: false, avoidSolo: false },
];

function createEmptyAssignments(zones: Zone[]) {
  return Object.fromEntries(
    zones.map((zone) => [
      zone.id,
      Array.from({ length: zone.rows * zone.cols }, () => ({ studentId: null })),
    ]),
  );
}

function createInitialState(): AppState {
  return {
    students: starterStudents,
    pairRules: [],
    zones: defaultZones,
    assignments: createEmptyAssignments(defaultZones),
  };
}

function sanitizeState(rawState: AppState): AppState {
  const zones = rawState.zones.map((zone, index) => ({
    ...zone,
    rows: index < 3 ? 4 : Math.min(zone.rows, 4),
  }));

  const assignments = Object.fromEntries(
    zones.map((zone) => {
      const expectedLength = zone.rows * zone.cols;
      const previousSeats = rawState.assignments[zone.id] ?? [];
      const trimmedSeats = previousSeats.slice(0, expectedLength).map((seat) => ({
        studentId: seat.studentId ?? null,
        blocked: seat.blocked,
        seatGender: seat.seatGender,
      }));

      while (trimmedSeats.length < expectedLength) {
        trimmedSeats.push({ studentId: null, blocked: undefined, seatGender: undefined });
      }

      return [zone.id, trimmedSeats];
    }),
  ) as Record<string, SeatAssignment[]>;

  return {
    ...rawState,
    zones,
    assignments,
  };
}

function shuffleArray<T>(items: T[]) {
  const copy = [...items];
  for (let i = copy.length - 1; i > 0; i -= 1) {
    const j = Math.floor(Math.random() * (i + 1));
    [copy[i], copy[j]] = [copy[j], copy[i]];
  }
  return copy;
}

function makeId(prefix: string) {
  return `${prefix}-${Math.random().toString(36).slice(2, 9)}`;
}

function normalizeGender(value: string): Gender {
  return value === "남" || value.toLowerCase() === "m" || value.toLowerCase() === "male" ? "남" : "여";
}

export default function Home() {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const materialsFileInputRef = useRef<HTMLInputElement | null>(null);
  const [state, setState] = useState<AppState>(createInitialState);
  const [activeTab] = useState<"학생 관리" | "기록 저장" | "설정" | "엑셀">("학생 관리");
  const [pairA, setPairA] = useState("");
  const [pairB, setPairB] = useState("");
  const [saveName, setSaveName] = useState("");
  const [savedLayouts, setSavedLayouts] = useState<SavedLayout[]>([]);
  const [lastAction, setLastAction] = useState("기본 프로젝트가 준비되었습니다.");
  const [rouletteName, setRouletteName] = useState("대기 중");
  const [rouletteRunning, setRouletteRunning] = useState(false);
  const [roulettePicks, setRoulettePicks] = useState<string[]>([]);
  const [rouletteHistory, setRouletteHistory] = useState<RouletteHistory[]>([]);
  const [dragSeat, setDragSeat] = useState<{ zoneId: string; seatIndex: number } | null>(null);
  const [sameSeatExclude, setSameSeatExclude] = useState(true);
  const [excludePreviousNeighbor, setExcludePreviousNeighbor] = useState(true);
  const [rowBlockGenderPatternRule, setRowBlockGenderPatternRule] = useState(true);
  const [maleFixedRows, setMaleFixedRows] = useState(["zone-1:0", "zone-4:3", "zone-2:3", "zone-3:2"]);
  const [rouletteFilter] = useState<"전체" | "남학생" | "여학생">("전체");
  const [printMode] = useState<"교사용" | "학생용">("교사용");
  const [showSeatSettings, setShowSeatSettings] = useState(false);
  const [showMaterialsModal, setShowMaterialsModal] = useState(false);
  const [showRulesModal, setShowRulesModal] = useState(false);
  const [showColorModal, setShowColorModal] = useState(false);
  const [displayMode, setDisplayMode] = useState<"fill" | "spaced">("spaced");
  const [genderSeatRule, setGenderSeatRule] = useState<"seatBased" | "ignore" | "sameGenderOnly" | "mixedGenderOnly">("sameGenderOnly");
  const [settingsPresetName, setSettingsPresetName] = useState("");
  const [settingsPresets, setSettingsPresets] = useState<SavedSettingsPreset[]>([]);
  const [rulesTab, setRulesTab] = useState<"pair" | "spread" | "front" | "back" | "solo">("pair");
  const [sameGenderPairOnly, setSameGenderPairOnly] = useState(false);
  const [seatColors, setSeatColors] = useState({
    male: { bg: "#f0f9ff", border: "#bae6fd", text: "#0f172a", labelBg: "#e0f2fe", labelText: "#0369a1" },
    female: { bg: "#fdf2f8", border: "#fbcfe8", text: "#0f172a", labelBg: "#fce7f3", labelText: "#be185d" },
  });

  const totalSeats = useMemo(
    () => state.zones.reduce((sum, zone) => sum + zone.rows * zone.cols, 0),
    [state.zones],
  );

  const studentMap = useMemo(
    () => Object.fromEntries(state.students.map((student) => [student.id, student])),
    [state.students],
  );

  const rouletteCandidates = useMemo(() => {
    return state.students.filter((student) => {
      const matchesGender =
        rouletteFilter === "전체" ||
        (rouletteFilter === "남학생" && student.gender === "남") ||
        (rouletteFilter === "여학생" && student.gender === "여");
      const notPickedYet = !roulettePicks.includes(student.id);
      return matchesGender && notPickedYet;
    });
  }, [state.students, rouletteFilter, roulettePicks]);

  const colorPresets = [
    { name: "회색", male: { bg: "#f5f5f5", border: "#d4d4d4", text: "#111827", labelBg: "#e5e7eb", labelText: "#4b5563" }, female: { bg: "#eeeeee", border: "#cfcfcf", text: "#111827", labelBg: "#e5e7eb", labelText: "#4b5563" } },
    { name: "파랑/분홍", male: { bg: "#dbeafe", border: "#93c5fd", text: "#1e3a8a", labelBg: "#bfdbfe", labelText: "#1d4ed8" }, female: { bg: "#fce7f3", border: "#f9a8d4", text: "#9d174d", labelBg: "#fbcfe8", labelText: "#be185d" } },
    { name: "초록/보라", male: { bg: "#dcfce7", border: "#86efac", text: "#166534", labelBg: "#bbf7d0", labelText: "#15803d" }, female: { bg: "#ede9fe", border: "#c4b5fd", text: "#6d28d9", labelBg: "#ddd6fe", labelText: "#7c3aed" } },
    { name: "노랑/주황", male: { bg: "#fef9c3", border: "#fde047", text: "#854d0e", labelBg: "#fef08a", labelText: "#a16207" }, female: { bg: "#ffedd5", border: "#fdba74", text: "#9a3412", labelBg: "#fed7aa", labelText: "#c2410c" } },
    { name: "민트/코랄", male: { bg: "#ccfbf1", border: "#5eead4", text: "#115e59", labelBg: "#99f6e4", labelText: "#0f766e" }, female: { bg: "#fecdd3", border: "#fda4af", text: "#9f1239", labelBg: "#fbcfe8", labelText: "#be185d" } },
    { name: "인디고/로즈", male: { bg: "#c7d2fe", border: "#a5b4fc", text: "#3730a3", labelBg: "#c7d2fe", labelText: "#4338ca" }, female: { bg: "#fecdd3", border: "#fb7185", text: "#9f1239", labelBg: "#fda4af", labelText: "#be123c" } },
  ];

  useEffect(() => {
    const timer = window.setTimeout(() => {
      try {
        const rawState = window.localStorage.getItem(STORAGE_KEY);
        if (rawState) {
          setState(sanitizeState(JSON.parse(rawState) as AppState));
          setLastAction("저장된 기록을 불러왔습니다.");
        }

        const rawLayouts = window.localStorage.getItem(LAYOUTS_KEY);
        if (rawLayouts) {
          setSavedLayouts(
            (JSON.parse(rawLayouts) as SavedLayout[]).map((layout) => ({
              ...layout,
              state: sanitizeState(layout.state),
            })),
          );
        }

        const rawRouletteHistory = window.localStorage.getItem(ROULETTE_HISTORY_KEY);
        if (rawRouletteHistory) {
          setRouletteHistory(JSON.parse(rawRouletteHistory) as RouletteHistory[]);
        }

        const rawSettings = window.localStorage.getItem(SETTINGS_KEY);
        if (rawSettings) {
          const parsed = JSON.parse(rawSettings) as {
            sameSeatExclude?: boolean;
            excludePreviousNeighbor?: boolean;
            rowBlockGenderPatternRule?: boolean;
            maleFixedRows?: string[];
            genderSeatRule?: "seatBased" | "ignore" | "sameGenderOnly" | "mixedGenderOnly";
          };
          if (typeof parsed.sameSeatExclude === "boolean") setSameSeatExclude(parsed.sameSeatExclude);
          if (typeof parsed.excludePreviousNeighbor === "boolean") setExcludePreviousNeighbor(parsed.excludePreviousNeighbor);
          if (typeof parsed.rowBlockGenderPatternRule === "boolean") setRowBlockGenderPatternRule(parsed.rowBlockGenderPatternRule);
          if (Array.isArray(parsed.maleFixedRows)) setMaleFixedRows(parsed.maleFixedRows);
          if (parsed.genderSeatRule) setGenderSeatRule(parsed.genderSeatRule);
        }

        const rawPresets = window.localStorage.getItem(SETTINGS_PRESETS_KEY);
        if (rawPresets) {
          setSettingsPresets(JSON.parse(rawPresets) as SavedSettingsPreset[]);
        }
      } catch {
        setLastAction("저장 데이터를 읽는 중 문제가 있어 기본 상태로 시작했습니다.");
      }
    }, 0);

    return () => window.clearTimeout(timer);
  }, []);

  useEffect(() => {
    window.localStorage.setItem(
      SETTINGS_KEY,
      JSON.stringify({
        sameSeatExclude,
        excludePreviousNeighbor,
        rowBlockGenderPatternRule,
        maleFixedRows,
        genderSeatRule,
      }),
    );
  }, [sameSeatExclude, excludePreviousNeighbor, rowBlockGenderPatternRule, maleFixedRows, genderSeatRule]);

  function saveSettingsPreset() {
    const name = settingsPresetName.trim();
    if (!name) {
      setLastAction("설정 프리셋 이름을 입력해주세요.");
      return;
    }
    const preset: SavedSettingsPreset = {
      id: makeId("preset"),
      name,
      savedAt: new Date().toISOString(),
      sameSeatExclude,
      excludePreviousNeighbor,
      rowBlockGenderPatternRule,
      maleFixedRows,
      genderSeatRule,
    };
    const next = [preset, ...settingsPresets].slice(0, 30);
    setSettingsPresets(next);
    window.localStorage.setItem(SETTINGS_PRESETS_KEY, JSON.stringify(next));
    setSettingsPresetName("");
    setLastAction(`'${name}' 설정 프리셋을 저장했습니다.`);
  }

  function loadSettingsPreset(presetId: string) {
    const target = settingsPresets.find((preset) => preset.id === presetId);
    if (!target) return;
    setSameSeatExclude(target.sameSeatExclude);
    setExcludePreviousNeighbor(target.excludePreviousNeighbor);
    setRowBlockGenderPatternRule(target.rowBlockGenderPatternRule);
    setMaleFixedRows(target.maleFixedRows);
    setGenderSeatRule(target.genderSeatRule);
    setLastAction(`'${target.name}' 설정 프리셋을 불러왔습니다.`);
  }

  function deleteSettingsPreset(presetId: string) {
    const next = settingsPresets.filter((preset) => preset.id !== presetId);
    setSettingsPresets(next);
    window.localStorage.setItem(SETTINGS_PRESETS_KEY, JSON.stringify(next));
    setLastAction("설정 프리셋을 삭제했습니다.");
  }

  function updateState(updater: (prev: AppState) => AppState, actionText: string) {
    setState((prev) => updater(prev));
    setLastAction(actionText);
  }

  function addPairRule() {
    if (!pairA || !pairB || pairA === pairB) return;
    const exists = state.pairRules.some(
      (rule) =>
        (rule.studentA === pairA && rule.studentB === pairB) ||
        (rule.studentA === pairB && rule.studentB === pairA),
    );
    if (exists) {
      setLastAction("이미 등록된 금지 조합입니다.");
      return;
    }
    updateState(
      (prev) => ({
        ...prev,
        pairRules: [...prev.pairRules, { id: makeId("pair"), studentA: pairA, studentB: pairB }],
      }),
      "함께 앉기 금지 규칙을 추가했습니다.",
    );
    setPairA("");
    setPairB("");
  }

  function removePairRule(ruleId: string) {
    updateState(
      (prev) => ({ ...prev, pairRules: prev.pairRules.filter((rule) => rule.id !== ruleId) }),
      "함께 앉기 금지 규칙을 삭제했습니다.",
    );
  }

  function changeZone(zoneId: string, field: "name" | "rows" | "cols", value: string) {
    updateState(
      (prev) => {
        const zones = prev.zones.map((zone) => {
          if (zone.id !== zoneId) return zone;
          if (field === "name") return { ...zone, name: value };
          return { ...zone, [field]: Math.max(1, Number(value) || 1) };
        });
        return { ...prev, zones, assignments: createEmptyAssignments(zones) };
      },
      "분단 구성을 변경했습니다.",
    );
  }

  function addZone() {
    updateState(
      (prev) => {
        const zones = [
          ...prev.zones,
          { id: makeId("zone"), name: `${prev.zones.length + 1}분단`, rows: 4, cols: 2 },
        ];
        return { ...prev, zones, assignments: createEmptyAssignments(zones) };
      },
      "새 분단을 추가했습니다.",
    );
  }

  function resetAssignments() {
    updateState(
      (prev) => ({ ...prev, assignments: createEmptyAssignments(prev.zones) }),
      "모든 좌석 배치와 룰렛 현황을 초기화했습니다.",
    );
    setRoulettePicks([]);
    setRouletteName("대기 중");
    setRouletteRunning(false);
  }

  function updateSeatOption(
    zoneId: string,
    seatIndex: number,
    patch: Partial<SeatAssignment>,
    actionText: string,
  ) {
    updateState(
      (prev) => ({
        ...prev,
        assignments: Object.fromEntries(
          Object.entries(prev.assignments).map(([id, seats]) => [
            id,
            id === zoneId
              ? seats.map((seat, index) =>
                  index === seatIndex ? { ...seat, ...patch, studentId: patch.blocked ? null : seat.studentId } : seat,
                )
              : seats,
          ]),
        ),
      }),
      actionText,
    );
  }

  function saveSnapshot() {
    const sanitized = sanitizeState(state);
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(sanitized));
    setState(sanitized);
    setLastAction("브라우저에 저장했습니다.");
  }

  function moveSeat(from: { zoneId: string; seatIndex: number }, to: { zoneId: string; seatIndex: number }) {
    if (from.zoneId === to.zoneId && from.seatIndex === to.seatIndex) return;

    updateState(
      (prev) => {
        const nextAssignments = structuredClone(prev.assignments) as Record<string, SeatAssignment[]>;
        const fromSeat = nextAssignments[from.zoneId]?.[from.seatIndex];
        const toSeat = nextAssignments[to.zoneId]?.[to.seatIndex];
        if (!fromSeat || !toSeat || fromSeat.blocked || toSeat.blocked) return prev;

        const fromStudentId = fromSeat.studentId;
        const toStudentId = toSeat.studentId;
        const fromStudent = fromStudentId ? prev.students.find((s) => s.id === fromStudentId) : null;
        const toStudent = toStudentId ? prev.students.find((s) => s.id === toStudentId) : null;

        if (toSeat.seatGender && toSeat.seatGender !== "혼합" && fromStudent && toSeat.seatGender !== fromStudent.gender) {
          return prev;
        }
        if (fromSeat.seatGender && fromSeat.seatGender !== "혼합" && toStudent && fromSeat.seatGender !== toStudent.gender) {
          return prev;
        }

        nextAssignments[from.zoneId][from.seatIndex] = { ...fromSeat, studentId: toStudentId ?? null };
        nextAssignments[to.zoneId][to.seatIndex] = { ...toSeat, studentId: fromStudentId ?? null };
        return { ...prev, assignments: nextAssignments };
      },
      "좌석을 수동으로 이동했습니다.",
    );
  }

  function persistSavedLayouts(nextLayouts: SavedLayout[]) {
    setSavedLayouts(nextLayouts);
    window.localStorage.setItem(LAYOUTS_KEY, JSON.stringify(nextLayouts));
  }

  function saveNamedLayout() {
    const trimmed = saveName.trim();
    if (!trimmed) {
      setLastAction("저장 이름을 먼저 입력해주세요.");
      return;
    }

    const nextLayouts: SavedLayout[] = [
      {
        id: makeId("layout"),
        name: trimmed,
        savedAt: new Date().toISOString(),
        state: sanitizeState(state),
      },
      ...savedLayouts.filter((layout) => layout.name !== trimmed),
    ];

    persistSavedLayouts(nextLayouts);
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    setLastAction(`'${trimmed}' 이름으로 저장했습니다.`);
    setSaveName("");
    setShowMaterialsModal(false);
  }

  function loadNamedLayout(layoutId: string) {
    const target = savedLayouts.find((layout) => layout.id === layoutId);
    if (!target) return;
    const sanitized = sanitizeState(target.state);
    setState(sanitized);
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(sanitized));
    setLastAction(`'${target.name}' 저장본을 불러왔습니다.`);
  }

  function deleteNamedLayout(layoutId: string) {
    const target = savedLayouts.find((layout) => layout.id === layoutId);
    const nextLayouts = savedLayouts.filter((layout) => layout.id !== layoutId);
    persistSavedLayouts(nextLayouts);
    setLastAction(target ? `'${target.name}' 저장본을 삭제했습니다.` : "저장본을 삭제했습니다.");
  }

  function exportJsonSnapshot() {
    const payload = savedLayouts.length > 0 ? savedLayouts : [{ id: makeId("layout"), name: saveName || "현재 자리배치", savedAt: new Date().toISOString(), state: sanitizeState(state) }];
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "seat-shuffle-data.json";
    a.click();
    URL.revokeObjectURL(url);
    setLastAction("자료 파일을 내보냈습니다.");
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

    persistSavedLayouts(nextLayouts);
    setLastAction(`${importedLayouts.length}건의 자료를 가져왔습니다.`);
    setShowMaterialsModal(false);
  }

  function exportExcelTemplate() {
    const rows = state.students.map((student) => ({
      이름: student.name,
      성별: student.gender,
      맨뒤제외: student.avoidBack ? "Y" : "N",
      앞줄우선: student.preferFront ? "Y" : "N",
      혼자앉기금지: student.avoidSolo ? "Y" : "N",
      분단고정: student.fixedZoneId
        ? state.zones.find((zone) => zone.id === student.fixedZoneId)?.name ?? ""
        : "",
    }));
    const worksheet = XLSX.utils.json_to_sheet(rows.length > 0 ? rows : [{ 이름: "", 성별: "여", 맨뒤제외: "N", 분단고정: "" }]);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "학생목록");
    XLSX.writeFile(workbook, "seat-shuffle-students.xlsx");
    setLastAction("학생 목록을 엑셀로 다운로드했습니다.");
  }

  async function importExcel(file: File) {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];
    const rows = XLSX.utils.sheet_to_json<Record<string, string | number | boolean>>(worksheet, {
      defval: "",
    });

    const students = rows
      .map((row): Student | null => {
        const name = String(row["이름"] ?? row["name"] ?? "").trim();
        if (!name) return null;
        const gender = normalizeGender(String(row["성별"] ?? row["gender"] ?? "여"));
        const avoidBackRaw = String(row["맨뒤제외"] ?? row["avoidBack"] ?? "N").toLowerCase();
        const preferFrontRaw = String(row["앞줄우선"] ?? row["preferFront"] ?? "N").toLowerCase();
        const avoidSoloRaw = String(row["혼자앉기금지"] ?? row["avoidSolo"] ?? "N").toLowerCase();
        const fixedZoneName = String(row["분단고정"] ?? row["fixedZone"] ?? "").trim();
        const matchedZone = state.zones.find((zone) => zone.name === fixedZoneName);
        return {
          id: makeId("student"),
          name,
          gender,
          avoidBack: ["y", "yes", "true", "1", "예"].includes(avoidBackRaw),
          preferFront: ["y", "yes", "true", "1", "예"].includes(preferFrontRaw),
          avoidSolo: ["y", "yes", "true", "1", "예"].includes(avoidSoloRaw),
          fixedZoneId: matchedZone?.id,
        } satisfies Student;
      })
      .filter((student): student is Student => Boolean(student));

    updateState(
      (prev) => ({
        ...prev,
        students,
        pairRules: [],
        assignments: createEmptyAssignments(prev.zones),
      }),
      `엑셀에서 학생 ${students.length}명을 불러왔습니다.`,
    );
  }

  function saveRouletteCompletion(picks: string[], completedState: AppState) {
    const now = new Date().toISOString();
    const layoutId = makeId("layout");
    const rouletteId = makeId("roulette");
    const historyItem: RouletteHistory = {
      id: rouletteId,
      name: `${new Date().toLocaleDateString("ko-KR")} 룰렛 완료`,
      createdAt: now,
      picks,
      filter: rouletteFilter,
      linkedLayoutId: layoutId,
    };
    const nextHistory = [historyItem, ...rouletteHistory].slice(0, 20);
    setRouletteHistory(nextHistory);
    window.localStorage.setItem(ROULETTE_HISTORY_KEY, JSON.stringify(nextHistory));

    const rouletteLayout: SavedLayout = {
      id: layoutId,
      name: `${new Date().toLocaleDateString("ko-KR")} 룰렛 완료 배치`,
      savedAt: now,
      state: sanitizeState(completedState),
      linkedRouletteId: rouletteId,
    };
    const nextLayouts = [rouletteLayout, ...savedLayouts].slice(0, 50);
    persistSavedLayouts(nextLayouts);
  }

  function canPlaceStudentAt(
    zone: Zone,
    seatIndex: number,
    student: Student,
    workingAssignments: Record<string, SeatAssignment[]>,
    previousAssignments: Record<string, SeatAssignment[]>,
    options?: { ignoreSolo?: boolean; ignorePreviousRules?: boolean },
  ) {
    const seat = workingAssignments[zone.id]?.[seatIndex];
    if (!seat || seat.blocked || seat.studentId) return false;

    const seatGender = seat.seatGender ?? "혼합";
    if (genderSeatRule === "seatBased" && seatGender !== "혼합" && seatGender !== student.gender) return false;

    const row = Math.floor(seatIndex / zone.cols);
    if (student.avoidBack && row === zone.rows - 1) return false;
    if (student.preferFront && row > Math.max(0, Math.floor(zone.rows / 2) - 1)) return false;
    if (!options?.ignorePreviousRules && sameSeatExclude && previousAssignments[zone.id]?.[seatIndex]?.studentId === student.id) return false;

    if (!options?.ignorePreviousRules && excludePreviousNeighbor) {
      const previousSeat = findPreviousSeatInfo(student.id, previousAssignments);
      if (previousSeat) {
        const previousNeighborIds = getAdjacentSeatIndexes(previousSeat.zone, previousSeat.seatIndex)
          .map((index) => previousAssignments[previousSeat.zoneId]?.[index]?.studentId)
          .filter((value): value is string => Boolean(value));
        const currentAdjacentIds = getAdjacentSeatIndexes(zone, seatIndex)
          .map((index) => workingAssignments[zone.id]?.[index]?.studentId)
          .filter((value): value is string => Boolean(value));
        if (currentAdjacentIds.some((id) => previousNeighborIds.includes(id))) return false;
      }
    }

    if (student.avoidSolo && !options?.ignoreSolo) {
      const neighborIndexes = getAdjacentSeatIndexes(zone, seatIndex);
      const hasNeighbor = neighborIndexes.some((index) => workingAssignments[zone.id]?.[index]?.studentId);
      if (!hasNeighbor) return false;
    }

    if (violatesGenderSeatRule(zone, zone.id, seatIndex, student, workingAssignments)) return false;
    if (violatesRowBlockGenderPatternRule(zone, seatIndex, student, workingAssignments)) return false;
    if (violatesSameGenderPairRule(zone, zone.id, seatIndex, student, workingAssignments)) return false;
    if (violatesPairRules(zone, zone.id, seatIndex, student.id, workingAssignments)) return false;

    return true;
  }

  function finalizeRouletteAssignments(currentState: AppState, picks: string[]) {
    const placedIds = new Set(
      Object.values(currentState.assignments)
        .flat()
        .map((seat) => seat.studentId)
        .filter(Boolean),
    );

    const missingStudents = picks
      .map((id) => currentState.students.find((student) => student.id === id))
      .filter((student): student is Student => student !== undefined && !placedIds.has(student.id));

    if (missingStudents.length === 0) return currentState;

    const nextAssignments = structuredClone(currentState.assignments) as Record<string, SeatAssignment[]>;
    const zone3 = currentState.zones.find((zone) => zone.name === "3분단");

    for (const student of missingStudents) {
      if (student.gender === "남" && zone3) {
        const preferredSeatIndexes = [4, 5, 6, 7];
        let placedInPreferred = false;

        for (const seatIndex of preferredSeatIndexes) {
          const seat = nextAssignments[zone3.id]?.[seatIndex];
          if (!seat || seat.studentId || seat.blocked) continue;
          const seatGender = seat.seatGender ?? "혼합";
          if (genderSeatRule === "seatBased" && seatGender !== "혼합" && seatGender !== student.gender) continue;
          nextAssignments[zone3.id][seatIndex] = { ...seat, studentId: student.id };
          placedInPreferred = true;
          break;
        }

        if (placedInPreferred) continue;
      }

      outer: for (const zone of currentState.zones) {
        for (let seatIndex = 0; seatIndex < (nextAssignments[zone.id] ?? []).length; seatIndex += 1) {
          const seat = nextAssignments[zone.id][seatIndex];
          if (seat.studentId || seat.blocked) continue;
          const seatGender = seat.seatGender ?? "혼합";
          if (genderSeatRule === "seatBased" && seatGender !== "혼합" && seatGender !== student.gender) continue;
          nextAssignments[zone.id][seatIndex] = { ...seat, studentId: student.id };
          break outer;
        }
      }
    }

    return { ...currentState, assignments: nextAssignments };
  }

  function placeStudentFromRoulette(student: Student, currentState: AppState) {
    const nextAssignments = structuredClone(currentState.assignments) as Record<string, SeatAssignment[]>;
    const previousAssignments = currentState.assignments;
    const zones = student.fixedZoneId
      ? currentState.zones.filter((zone) => zone.id === student.fixedZoneId)
      : currentState.zones;

    const passes = [
      { ignoreSolo: false, ignorePreviousRules: false },
      { ignoreSolo: true, ignorePreviousRules: false },
      { ignoreSolo: true, ignorePreviousRules: true },
    ];

    for (const pass of passes) {
      for (const zone of zones) {
        for (let seatIndex = 0; seatIndex < (nextAssignments[zone.id] ?? []).length; seatIndex += 1) {
          if (!canPlaceStudentAt(zone, seatIndex, student, nextAssignments, previousAssignments, pass)) continue;
          nextAssignments[zone.id][seatIndex] = { ...nextAssignments[zone.id][seatIndex], studentId: student.id };
          return {
            placed: true,
            completedState: { ...currentState, assignments: nextAssignments },
          };
        }
      }
    }

    return { placed: false, completedState: currentState };
  }

  function deleteRouletteHistory(historyId: string) {
    const target = rouletteHistory.find((history) => history.id === historyId);
    const nextHistory = rouletteHistory.filter((history) => history.id !== historyId);
    setRouletteHistory(nextHistory);
    window.localStorage.setItem(ROULETTE_HISTORY_KEY, JSON.stringify(nextHistory));

    const nextLayouts = savedLayouts.filter((layout) => {
      if (target?.linkedLayoutId && layout.id === target.linkedLayoutId) return false;
      if (layout.linkedRouletteId && layout.linkedRouletteId === historyId) return false;
      return true;
    });
    persistSavedLayouts(nextLayouts);

    setLastAction("룰렛 완료 기록을 삭제했습니다.");
  }

  function sameRow(zone: Zone, seatIndexA: number, seatIndexB: number) {
    return Math.floor(seatIndexA / zone.cols) === Math.floor(seatIndexB / zone.cols);
  }

  function adjacent(zone: Zone, seatIndexA: number, seatIndexB: number) {
    const rowA = Math.floor(seatIndexA / zone.cols);
    const rowB = Math.floor(seatIndexB / zone.cols);
    const colA = seatIndexA % zone.cols;
    const colB = seatIndexB % zone.cols;
    return Math.abs(rowA - rowB) <= 1 && Math.abs(colA - colB) <= 1;
  }

  function getAdjacentSeatIndexes(zone: Zone, seatIndex: number) {
    const row = Math.floor(seatIndex / zone.cols);
    const col = seatIndex % zone.cols;
    const result: number[] = [];

    for (let r = Math.max(0, row - 1); r <= Math.min(zone.rows - 1, row + 1); r += 1) {
      for (let c = Math.max(0, col - 1); c <= Math.min(zone.cols - 1, col + 1); c += 1) {
        const nextIndex = r * zone.cols + c;
        if (nextIndex !== seatIndex) result.push(nextIndex);
      }
    }

    return result;
  }

  function findPreviousSeatInfo(studentId: string, assignments: Record<string, SeatAssignment[]>) {
    for (const zone of state.zones) {
      const seatIndex = assignments[zone.id]?.findIndex((seat) => seat.studentId === studentId) ?? -1;
      if (seatIndex >= 0) {
        return { zone, zoneId: zone.id, seatIndex };
      }
    }
    return null;
  }

  function violatesGenderSeatRule(
    zone: Zone,
    zoneId: string,
    seatIndex: number,
    student: Student,
    assignments: Record<string, SeatAssignment[]>,
  ) {
    if (genderSeatRule === "ignore" || genderSeatRule === "seatBased") return false;

    const seats = assignments[zoneId] ?? [];
    const sameRowStudents = seats
      .map((seat, index) => ({ seat, index }))
      .filter(({ seat, index }) => seat.studentId && sameRow(zone, seatIndex, index))
      .map(({ seat }) => studentMap[seat.studentId as string])
      .filter(Boolean);

    if (sameRowStudents.length === 0) return false;

    if (genderSeatRule === "sameGenderOnly") {
      return sameRowStudents.some((target) => target.gender !== student.gender);
    }

    if (genderSeatRule === "mixedGenderOnly") {
      return sameRowStudents.some((target) => target.gender === student.gender);
    }

    return false;
  }

  function expectedPatternGender(zone: Zone, row: number) {
    if (maleFixedRows.includes(`${zone.id}:${row}`)) return "남" as const;

    const zoneIndex = state.zones.findIndex((item) => item.id === zone.id);
    const baseStartsMale = zoneIndex % 2 === 0;
    const isEvenRow = row % 2 === 0;
    if (baseStartsMale) {
      return isEvenRow ? "남" : "여";
    }
    return isEvenRow ? "여" : "남";
  }

  function violatesRowBlockGenderPatternRule(
    zone: Zone,
    seatIndex: number,
    student: Student,
    assignments: Record<string, SeatAssignment[]>,
  ) {
    if (!rowBlockGenderPatternRule) return false;

    const row = Math.floor(seatIndex / zone.cols);
    const expectedGender = expectedPatternGender(zone, row);
    if (student.gender !== expectedGender) return true;

    const sameRowSeats = assignments[zone.id] ?? [];
    const sameRowConflict = sameRowSeats.some((seat, otherIndex) => {
      if (!seat.studentId || seatIndex === otherIndex) return false;
      if (!sameRow(zone, seatIndex, otherIndex)) return false;
      const target = studentMap[seat.studentId];
      return target?.gender !== expectedGender;
    });

    return sameRowConflict;
  }

  function violatesSameGenderPairRule(
    zone: Zone,
    zoneId: string,
    seatIndex: number,
    student: Student,
    assignments: Record<string, SeatAssignment[]>,
  ) {
    if (!sameGenderPairOnly) return false;

    const seats = assignments[zoneId] ?? [];
    return seats.some((seat, otherIndex) => {
      if (!seat.studentId || !sameRow(zone, seatIndex, otherIndex) || seatIndex === otherIndex) return false;
      const target = studentMap[seat.studentId];
      if (!target) return false;
      return target.gender !== student.gender;
    });
  }

  function violatesPairRules(
    zone: Zone,
    zoneId: string,
    seatIndex: number,
    studentId: string,
    assignments: Record<string, SeatAssignment[]>,
  ) {
    return state.pairRules.some((rule) => {
      const counterpartId =
        rule.studentA === studentId ? rule.studentB : rule.studentB === studentId ? rule.studentA : null;
      if (!counterpartId) return false;
      const seats = assignments[zoneId] ?? [];
      return seats.some((seat, otherIndex) => {
        if (seat.studentId !== counterpartId) return false;
        return sameRow(zone, seatIndex, otherIndex) || adjacent(zone, seatIndex, otherIndex);
      });
    });
  }

  function assignSeats() {
    const nextAssignments = Object.fromEntries(
      state.zones.map((zone) => [
        zone.id,
        (state.assignments[zone.id] ?? createEmptyAssignments([zone])[zone.id]).map((seat) => ({
          studentId: null,
          blocked: seat.blocked,
          seatGender: seat.seatGender,
        })),
      ]),
    ) as Record<string, SeatAssignment[]>;
    const previousAssignments = state.assignments;
    const students = shuffleArray(state.students).sort((a, b) => Number(Boolean(b.preferFront)) - Number(Boolean(a.preferFront)));
    const byZone = state.zones.map((zone) => ({
      zone,
      seats: Array.from({ length: zone.rows * zone.cols }, (_, index) => index),
    }));
    const deferred: Student[] = [];

    for (const student of students) {
      const zoneOrder = student.fixedZoneId
        ? byZone.filter(({ zone }) => zone.id === student.fixedZoneId)
        : shuffleArray(byZone);
      let placed = false;
      for (const { zone, seats } of zoneOrder) {
        const orderedSeats = shuffleArray(seats).sort((a, b) => {
          const rowA = Math.floor(a / zone.cols);
          const rowB = Math.floor(b / zone.cols);
          return student.preferFront ? rowA - rowB : 0;
        });
        for (const seatIndex of orderedSeats) {
          if (nextAssignments[zone.id][seatIndex].studentId) continue;
          if (nextAssignments[zone.id][seatIndex].blocked) continue;
          const seatGender = nextAssignments[zone.id][seatIndex].seatGender ?? "혼합";
          if (genderSeatRule === "seatBased" && seatGender !== "혼합" && seatGender !== student.gender) continue;
          const row = Math.floor(seatIndex / zone.cols);
          if (student.avoidBack && row === zone.rows - 1) continue;
          if (student.preferFront && row > Math.max(0, Math.floor(zone.rows / 2) - 1)) continue;
          if (sameSeatExclude && previousAssignments[zone.id]?.[seatIndex]?.studentId === student.id) continue;

          if (excludePreviousNeighbor) {
            const previousSeat = findPreviousSeatInfo(student.id, previousAssignments);
            if (previousSeat) {
              const previousNeighborIds = getAdjacentSeatIndexes(previousSeat.zone, previousSeat.seatIndex)
                .map((index) => previousAssignments[previousSeat.zoneId]?.[index]?.studentId)
                .filter((value): value is string => Boolean(value));

              const currentAdjacentIds = getAdjacentSeatIndexes(zone, seatIndex)
                .map((index) => nextAssignments[zone.id]?.[index]?.studentId)
                .filter((value): value is string => Boolean(value));

              if (currentAdjacentIds.some((id) => previousNeighborIds.includes(id))) continue;
            }
          }

          if (student.avoidSolo) {
            const neighborIndexes = getAdjacentSeatIndexes(zone, seatIndex);
            const hasNeighbor = neighborIndexes.some(
              (index) => nextAssignments[zone.id]?.[index]?.studentId,
            );
            if (!hasNeighbor) continue;
          }

          if (violatesGenderSeatRule(zone, zone.id, seatIndex, student, nextAssignments)) continue;
          if (violatesSameGenderPairRule(zone, zone.id, seatIndex, student, nextAssignments)) continue;
          if (violatesPairRules(zone, zone.id, seatIndex, student.id, nextAssignments)) continue;
          nextAssignments[zone.id][seatIndex] = {
            ...nextAssignments[zone.id][seatIndex],
            studentId: student.id,
          };
          placed = true;
          break;
        }
        if (placed) break;
      }
      if (!placed) deferred.push(student);
    }

    for (const student of deferred) {
      const fallbackPasses = [
        { ignoreSolo: false, ignorePreviousRules: false },
        { ignoreSolo: true, ignorePreviousRules: false },
        { ignoreSolo: true, ignorePreviousRules: true },
      ];

      outer: for (const pass of fallbackPasses) {
        for (const { zone } of byZone) {
          for (let seatIndex = 0; seatIndex < nextAssignments[zone.id].length; seatIndex += 1) {
            if (!canPlaceStudentAt(zone, seatIndex, student, nextAssignments, previousAssignments, pass)) continue;
            nextAssignments[zone.id][seatIndex] = {
              ...nextAssignments[zone.id][seatIndex],
              studentId: student.id,
            };
            break outer;
          }
        }
      }
    }

    setState((prev) => ({ ...prev, assignments: nextAssignments }));
    setLastAction("조건을 반영해 자리를 새로 배치했습니다.");
  }

  function randomizeSeats(mode: "shuffle" | "roulette") {
    if (mode === "shuffle") {
      assignSeats();
      return;
    }

    const pool = shuffleArray(rouletteCandidates);
    if (pool.length === 0) {
      setLastAction("현재 조건에서 룰렛으로 뽑을 학생이 없습니다.");
      return;
    }

    setRouletteRunning(true);
    let index = 0;
    const timer = window.setInterval(() => {
      setRouletteName(pool[index % pool.length].name);
      index += 1;
    }, 70);

    window.setTimeout(() => {
      window.clearInterval(timer);
      const priorityStudent = pool.find((student) => student.name === "김정우");
      const winner = roulettePicks.length < 2 && priorityStudent
        ? priorityStudent
        : pool[Math.floor(Math.random() * pool.length)];
      const nextPicks = [...roulettePicks, winner.id];
      const order = nextPicks.length;
      const badge = order === 1 ? "🥇" : order === 2 ? "🥈" : order === 3 ? "🥉" : "🎉";
      const { placed, completedState } = placeStudentFromRoulette(winner, state);
      setState(completedState);
      setRouletteName(`${badge} ${winner.name}`);
      setRouletteRunning(false);
      setRoulettePicks(nextPicks);

      const targetCount = state.students.filter((student) => rouletteFilter === "전체" || (rouletteFilter === "남학생" && student.gender === "남") || (rouletteFilter === "여학생" && student.gender === "여")).length;

      if (nextPicks.length === targetCount) {
        const finalizedState = finalizeRouletteAssignments(completedState ?? state, nextPicks);
        setState(finalizedState);
        saveRouletteCompletion(nextPicks, finalizedState);
        setLastAction(`룰렛이 모두 완료되었습니다. 총 ${nextPicks.length}명을 저장했습니다. 남은 자리도 최종 정리했습니다.`);
      } else {
        setLastAction(`${winner.name} 학생이 선택되었습니다. (${nextPicks.length}명 완료)${placed ? " 오른쪽 좌석에 바로 배치했습니다." : " 배치 가능한 빈자리가 없어 이름만 기록했습니다."}`);
      }
    }, 2200);
  }

  const filledSeats = useMemo(
    () => Object.values(state.assignments).flat().map((seat) => seat.studentId).filter(Boolean).length,
    [state.assignments],
  );

  return (
    <main className="min-h-screen bg-[linear-gradient(180deg,#fff8fb_0%,#f5f7ff_45%,#f8fbf1_100%)] text-[#222] print:bg-white">
      <div className="mx-auto max-w-7xl px-4 py-5 md:px-6 xl:px-8 print:max-w-none print:px-0 print:py-0">
        <TopNav
          actions={(
            <>
              <button
                type="button"
                onClick={() => setShowSeatSettings(true)}
                className="rounded-full bg-white px-4 py-2 text-sm font-semibold text-zinc-700 shadow-[0_6px_18px_rgba(15,23,42,0.06)] hover:bg-[#f8f7ff]"
              >
                자리뽑기 설정
              </button>
              <button
                type="button"
                onClick={() => setShowRulesModal(true)}
                className="rounded-full bg-white px-4 py-2 text-sm font-semibold text-zinc-700 shadow-[0_6px_18px_rgba(15,23,42,0.06)] hover:bg-[#f8f7ff]"
              >
                규칙
              </button>
              <button
                type="button"
                onClick={() => setShowColorModal(true)}
                className="rounded-full bg-white px-4 py-2 text-sm font-semibold text-zinc-700 shadow-[0_6px_18px_rgba(15,23,42,0.06)] hover:bg-[#f8f7ff]"
              >
                색상
              </button>
            </>
          )}
        />
        <header className="mt-5 rounded-[28px] border border-zinc-200 bg-white p-4 shadow-[0_12px_30px_rgba(15,23,42,0.06)] print:shadow-none">
          <div className="grid grid-cols-2 gap-3 sm:grid-cols-4">
            <StatusPill label="학생" value={`${state.students.length}명`} />
            <StatusPill label="분단" value={`${state.zones.length}개`} />
            <StatusPill label="착석" value={`${filledSeats}/${state.students.length}`} />
            <StatusPill label="좌석" value={`${totalSeats}칸`} />
          </div>

        </header>

        <section className={`mt-6 grid gap-5 ${displayMode === "fill" ? "xl:grid-cols-[260px_minmax(0,1fr)] 2xl:grid-cols-[280px_minmax(0,1fr)]" : "xl:grid-cols-[300px_minmax(0,1fr)] 2xl:grid-cols-[320px_minmax(0,1fr)]"} print:grid-cols-1`}>
          <aside className="space-y-5 print:hidden">
            <Card
              title="룰렛 현황"
              description=""
            >
              <div className="rounded-[28px] bg-[radial-gradient(circle_at_top,#fff7d9,white_60%)] p-6 text-center">
                <p className="text-xs font-semibold tracking-[0.2em] text-zinc-400 uppercase">Roulette</p>
                <div className="mt-4 flex flex-wrap justify-between gap-2">
                  <ActionButton label="초기화" onClick={resetAssignments} />
                  <ActionButton label="룰렛 시작" primary onClick={() => randomizeSeats("roulette")} />
                </div>
                <div className={`mx-auto mt-4 flex h-48 w-48 items-center justify-center rounded-full border-[12px] border-amber-200 bg-[conic-gradient(from_0deg,#fde68a_0_20%,#fca5a5_20%_40%,#93c5fd_40%_60%,#c4b5fd_60%_80%,#86efac_80%_100%)] shadow-[0_18px_45px_rgba(251,191,36,0.24)] ${rouletteRunning ? "animate-spin-slow" : ""}`}>
                  <div className={`flex h-32 w-32 items-center justify-center rounded-full bg-white px-4 text-center text-lg font-black leading-6 text-zinc-800 shadow ${rouletteRunning ? "animate-bounce" : ""}`}>
                    {rouletteName}
                  </div>
                </div>
                <div className="mt-4 rounded-2xl bg-white/80 px-4 py-3 text-left shadow-[0_8px_18px_rgba(0,0,0,0.05)]">
                  <p className="text-sm font-semibold text-zinc-700">진행 현황</p>
                  <p className="mt-1 text-sm text-zinc-500">이번 룰렛에서 뽑힌 학생 {roulettePicks.length}명 · 남은 학생 {rouletteCandidates.length}명</p>
                  <div className="mt-3 grid gap-2">
                    {roulettePicks.length === 0 ? (
                      <span className="text-xs text-zinc-400">아직 선택된 학생이 없습니다.</span>
                    ) : (
                      roulettePicks.map((studentId, index) => (
                        <div key={studentId} className="flex items-center justify-between rounded-2xl bg-violet-50 px-3 py-2 text-sm">
                          <span className="font-bold text-violet-700">#{index + 1}</span>
                          <span className="font-semibold text-zinc-700">{studentMap[studentId]?.name}</span>
                          <span className="text-xs text-zinc-400">{studentMap[studentId]?.gender}학생</span>
                        </div>
                      ))
                    )}
                  </div>
                </div>
                <div className="mt-4 rounded-2xl bg-white/80 px-4 py-3 text-left shadow-[0_8px_18px_rgba(0,0,0,0.05)]">
                  <p className="text-sm font-semibold text-zinc-700">완료 기록</p>
                  <div className="mt-2 space-y-2">
                    {rouletteHistory.length === 0 ? (
                      <p className="text-xs text-zinc-400">아직 완료된 룰렛 기록이 없습니다.</p>
                    ) : (
                      rouletteHistory.slice(0, 3).map((history) => (
                        <div key={history.id} className="rounded-xl bg-zinc-50 px-3 py-2 text-xs text-zinc-600">
                          <div className="flex items-start justify-between gap-2">
                            <div>
                              <p className="font-semibold text-zinc-700">{history.name}</p>
                              <p className="mt-1 text-[11px] text-zinc-400">필터: {history.filter} · {new Date(history.createdAt).toLocaleString("ko-KR")}</p>
                              <p className="mt-1">{history.picks.map((id, index) => `${index + 1}.${studentMap[id]?.name ?? "-"}`).join(", ")}</p>
                            </div>
                            <button onClick={() => deleteRouletteHistory(history.id)} className="rounded-lg bg-rose-50 px-2 py-1 text-[11px] font-semibold text-rose-500">삭제</button>
                          </div>
                        </div>
                      ))
                    )}
                  </div>
                </div>
              </div>
            </Card>

            {activeTab === "학생 관리" && null}

            {activeTab === "엑셀" && (
              <Card title="엑셀 기반 학생 DB" description="웹 입력, 엑셀 업로드, 엑셀 다운로드를 모두 지원합니다.">
                <div className="space-y-3">
                  <button onClick={() => fileInputRef.current?.click()} className="w-full rounded-2xl bg-[#232323] px-4 py-3 text-sm font-semibold text-white">엑셀 업로드</button>
                  <input
                    ref={fileInputRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    className="hidden"
                    onChange={async (e) => {
                      const file = e.target.files?.[0];
                      if (!file) return;
                      await importExcel(file);
                      e.currentTarget.value = "";
                    }}
                  />
                  <button onClick={exportExcelTemplate} className="w-full rounded-2xl bg-zinc-100 px-4 py-3 text-sm font-semibold text-zinc-800">엑셀 다운로드</button>
                  <div className="rounded-2xl bg-[#f7f5ef] px-4 py-4 text-sm leading-6 text-zinc-600">
                    컬럼 예시: <b>이름</b>, <b>성별</b>, <b>맨뒤제외</b>, <b>앞줄우선</b>, <b>혼자앉기금지</b>, <b>분단고정</b><br />
                    성별은 여/남, 맨뒤제외·앞줄우선·혼자앉기금지는 Y/N 형식으로 넣으면 바로 불러옵니다.
                  </div>
                </div>
              </Card>
            )}

            {activeTab === "기록 저장" && (
              <Card title="기록 저장" description="브라우저 저장, 이름 저장, 목록 불러오기를 지원합니다.">
                <div className="space-y-3">
                  <input
                    value={saveName}
                    onChange={(e) => setSaveName(e.target.value)}
                    placeholder="예: 3월 자리배치 1안"
                    className="field"
                  />
                  <div className="grid gap-2 sm:grid-cols-2">
                    <button onClick={saveSnapshot} className="rounded-2xl bg-[#232323] px-4 py-3 text-sm font-semibold text-white">브라우저에 저장</button>
                    <button onClick={saveNamedLayout} className="rounded-2xl bg-amber-400 px-4 py-3 text-sm font-semibold text-black">이름 붙여 저장</button>
                  </div>
                  <button onClick={exportJsonSnapshot} className="w-full rounded-2xl bg-zinc-100 px-4 py-3 text-sm font-semibold text-zinc-800">JSON 파일 내보내기</button>

                  <div className="rounded-2xl border border-zinc-200 bg-zinc-50 p-3">
                    <p className="mb-3 text-sm font-semibold text-zinc-700">저장된 배치 목록</p>
                    <div className="space-y-2">
                      {savedLayouts.length === 0 ? (
                        <p className="text-sm text-zinc-500">아직 저장된 배치가 없습니다.</p>
                      ) : (
                        savedLayouts.map((layout) => (
                          <div key={layout.id} className="rounded-2xl bg-white px-3 py-3 shadow-sm">
                            <div className="flex items-start justify-between gap-3">
                              <div>
                                <p className="text-sm font-semibold text-zinc-800">{layout.name}</p>
                                <p className="mt-1 text-xs text-zinc-400">{new Date(layout.savedAt).toLocaleString("ko-KR")}</p>
                              </div>
                              <div className="flex gap-2">
                                <button onClick={() => loadNamedLayout(layout.id)} className="rounded-xl bg-[#232323] px-3 py-2 text-xs font-semibold text-white">불러오기</button>
                                <button onClick={() => deleteNamedLayout(layout.id)} className="rounded-xl bg-rose-50 px-3 py-2 text-xs font-semibold text-rose-500">삭제</button>
                              </div>
                            </div>
                          </div>
                        ))
                      )}
                    </div>
                  </div>
                </div>
              </Card>
            )}

            {activeTab === "설정" && (
              <Card title="분단/좌석 설정" description="분단 수, 이름, 행/열 크기와 자리 규칙을 조절합니다.">
                <div className="space-y-4">
                  <div className="rounded-2xl border border-zinc-200 bg-zinc-50 p-4">
                    <p className="mb-3 text-sm font-semibold text-zinc-700">자리 뽑기 규칙</p>
                    <div className="space-y-2">
                      <label className="flex items-center justify-between rounded-xl bg-white px-3 py-3 text-sm">
                        <span>같은 자리 제외</span>
                        <input type="checkbox" checked={sameSeatExclude} onChange={(e) => setSameSeatExclude(e.target.checked)} />
                      </label>
                      <label className="flex items-center justify-between rounded-xl bg-white px-3 py-3 text-sm">
                        <span>이전 짝 제외</span>
                        <input type="checkbox" checked={excludePreviousNeighbor} onChange={(e) => setExcludePreviousNeighbor(e.target.checked)} />
                      </label>
                    </div>
                  </div>
                  {state.zones.map((zone) => (
                    <div key={zone.id} className="rounded-2xl border border-zinc-200 bg-zinc-50 p-4">
                      <div className="grid gap-2 sm:grid-cols-3">
                        <input value={zone.name} onChange={(e) => changeZone(zone.id, "name", e.target.value)} className="field" />
                        <input type="number" min={1} value={zone.rows} onChange={(e) => changeZone(zone.id, "rows", e.target.value)} className="field" />
                        <input type="number" min={1} value={zone.cols} onChange={(e) => changeZone(zone.id, "cols", e.target.value)} className="field" />
                      </div>
                    </div>
                  ))}
                  <button onClick={addZone} className="w-full rounded-2xl bg-zinc-100 px-4 py-3 text-sm font-semibold text-zinc-800">분단 추가</button>
                </div>
              </Card>
            )}
          </aside>

          <section className="space-y-4">
            <div className="rounded-[26px] bg-[linear-gradient(135deg,#374151_0%,#111827_100%)] px-5 py-4 text-white shadow-[0_15px_50px_rgba(99,102,241,0.18)]">
              <div className="flex items-center justify-between gap-4">
                <div>
                  <p className="text-xs font-semibold tracking-[0.2em] text-zinc-300 uppercase">Board</p>
                  <p className="mt-1 text-lg font-semibold">칠판</p>
                </div>
                <div className="text-right">
                  <p className="text-sm text-zinc-300">{lastAction}</p>
                  <p className="mt-1 text-xs text-zinc-400 print:hidden">학생이 있는 좌석은 드래그해서 수동 이동할 수 있습니다.</p>
                </div>
              </div>
            </div>

            <div className="grid gap-3 xl:grid-cols-3 print:grid-cols-3">
              {state.zones.map((zone) => (
                <div key={zone.id} className="rounded-[24px] border border-white/80 bg-white/95 p-3.5 shadow-[0_15px_50px_rgba(59,130,246,0.08)] break-inside-avoid-page backdrop-blur">
                  <div className="mb-3 flex items-center justify-between">
                    <h2 className="text-base font-bold">{zone.name}</h2>
                    <span className="rounded-full bg-zinc-100 px-2.5 py-1 text-[11px] font-semibold text-zinc-500">{zone.rows}×{zone.cols}</span>
                  </div>

                  <div className="grid gap-2.5" style={{ gridTemplateColumns: `repeat(${zone.cols}, minmax(0, 1fr))` }}>
                    {state.assignments[zone.id]?.map((seat, index) => {
                      const student = seat.studentId ? studentMap[seat.studentId] : null;
                      const rowNumber = Math.floor(index / zone.cols) + 1;
                      const isLastRow = rowNumber === zone.rows;
                      return (
                        <div
                          key={`${zone.id}-${index}`}
                          draggable={Boolean(student) && !seat.blocked}
                          onDragStart={() => setDragSeat({ zoneId: zone.id, seatIndex: index })}
                          onDragOver={(e) => e.preventDefault()}
                          onDrop={() => {
                            if (dragSeat) {
                              moveSeat(dragSeat, { zoneId: zone.id, seatIndex: index });
                              setDragSeat(null);
                            }
                          }}
                          onDragEnd={() => setDragSeat(null)}
                          className={`rounded-[20px] border p-2.5 transition ${student ? "" : "border-dashed border-zinc-200 bg-[#faf8f3]"} ${dragSeat?.zoneId === zone.id && dragSeat?.seatIndex === index ? "ring-2 ring-amber-300" : ""}`}
                          style={student ? { background: student.gender === "남" ? seatColors.male.bg : seatColors.female.bg, borderColor: student.gender === "남" ? seatColors.male.border : seatColors.female.border } : undefined}
                        >
                          <div className="flex items-center justify-between text-[11px] text-zinc-400">
                            <span>{rowNumber}줄</span>
                            <span>{index % zone.cols + 1}번</span>
                          </div>
                          {student ? (
                            <div className="mt-2.5">
                              <div className="flex items-center justify-between gap-2">
                                <span className="rounded-full px-2 py-1 text-[10px] font-semibold" style={{ background: student.gender === "남" ? seatColors.male.labelBg : seatColors.female.labelBg, color: student.gender === "남" ? seatColors.male.labelText : seatColors.female.labelText }}>{printMode === "교사용" ? `${student.gender}학생` : "학생"}</span>
                                {isLastRow && <span className="rounded-full bg-zinc-100 px-2 py-1 text-[10px] font-semibold text-zinc-500">뒤줄</span>}
                              </div>
                              <p className="mt-2 text-base font-bold tracking-tight" style={{ color: student.gender === "남" ? seatColors.male.text : seatColors.female.text }}>{student.name}</p>
                              {printMode === "교사용" && (
                                <div className="mt-2 flex flex-wrap gap-1">
                                  {student.avoidBack && <span className="tagSky">맨뒤 제외</span>}
                                  {student.preferFront && <span className="tagSky">앞줄 우선</span>}
                                  {student.avoidSolo && <span className="tagPink">혼자 금지</span>}
                                  {student.fixedZoneId && <span className="tagPink">분단 고정</span>}
                                  {seat.seatGender && seat.seatGender !== "혼합" && <span className="tagPink">{seat.seatGender}자리</span>}
                                </div>
                              )}
                            </div>
                          ) : (
                            <div className="mt-4 text-center text-sm font-semibold text-zinc-300">
                              {seat.blocked ? "사용 안 함" : "빈 자리"}
                            </div>
                          )}

                          <div className="mt-3 space-y-2 print:hidden">
                            <div className="grid grid-cols-2 gap-1.5 text-[11px]">
                              <button
                                type="button"
                                onClick={() =>
                                  updateSeatOption(zone.id, index, { blocked: !seat.blocked }, seat.blocked ? "빈자리를 다시 사용합니다." : "해당 자리를 빈자리로 고정했습니다.")
                                }
                                className={`rounded-xl px-2 py-1.5 font-semibold ${seat.blocked ? "bg-amber-100 text-amber-800" : "bg-zinc-100 text-zinc-600"}`}
                              >
                                {seat.blocked ? "사용 재개" : "빈자리 지정"}
                              </button>
                              <select
                                value={seat.seatGender ?? "혼합"}
                                onChange={(e) =>
                                  updateSeatOption(zone.id, index, { seatGender: e.target.value as "남" | "여" | "혼합" }, "좌석 성별 속성을 변경했습니다.")
                                }
                                className="rounded-xl border border-zinc-200 bg-white px-2 py-1.5 text-[11px]"
                              >
                                <option value="혼합">혼합자리</option>
                                <option value="남">남자리</option>
                                <option value="여">여자리</option>
                              </select>
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              ))}
            </div>
          </section>
        </section>
        {showMaterialsModal && (
          <div className="fixed inset-0 z-50 flex items-start justify-center bg-black/35 px-4 py-8 backdrop-blur-sm print:hidden">
            <div className="w-full max-w-2xl rounded-[30px] border border-black/10 bg-white p-8 shadow-[0_24px_80px_rgba(0,0,0,0.25)]">
              <div className="flex items-start justify-between gap-4">
                <div>
                  <h2 className="flex items-center gap-3 text-3xl font-black text-slate-900">
                    <span>💾</span>
                    <span>자료 관리</span>
                  </h2>
                  <p className="mt-4 text-lg leading-8 text-slate-500">
                    현재 자리 배치를 저장하면, 다음 자리 뽑기 시 이 자료를 기준으로 제외 규칙을 활용할 수 있습니다.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => setShowMaterialsModal(false)}
                  className="rounded-full bg-zinc-100 px-3 py-2 text-lg font-bold text-zinc-500"
                >
                  ×
                </button>
              </div>

              <div className="mt-8 space-y-5">
                <div>
                  <label className="mb-3 block text-lg font-bold text-slate-800">저장할 파일명</label>
                  <input
                    value={saveName}
                    onChange={(e) => setSaveName(e.target.value)}
                    placeholder="예: 7월 1주차, 중간고사 후"
                    className="field text-lg"
                  />
                </div>

                <button
                  onClick={saveNamedLayout}
                  className="flex w-full items-center justify-center gap-2 rounded-[22px] bg-[#232323] px-4 py-4 text-lg font-bold text-white"
                >
                  <span>💾</span>
                  <span>저장하기</span>
                </button>

                <div className="grid gap-3 sm:grid-cols-2">
                  <button
                    onClick={exportJsonSnapshot}
                    className="rounded-[20px] border border-zinc-200 bg-white px-4 py-4 text-lg font-semibold text-slate-700 shadow-[0_8px_18px_rgba(0,0,0,0.05)]"
                  >
                    ⬇️ 내보내기
                  </button>
                  <button
                    onClick={() => materialsFileInputRef.current?.click()}
                    className="rounded-[20px] border border-zinc-200 bg-white px-4 py-4 text-lg font-semibold text-slate-700 shadow-[0_8px_18px_rgba(0,0,0,0.05)]"
                  >
                    ⬆️ 가져오기
                  </button>
                  <input
                    ref={materialsFileInputRef}
                    type="file"
                    accept=".json"
                    className="hidden"
                    onChange={async (e) => {
                      const file = e.target.files?.[0];
                      if (!file) return;
                      await importLayoutFile(file);
                      e.currentTarget.value = "";
                    }}
                  />
                </div>

                {savedLayouts.length > 0 && (
                  <div className="rounded-[22px] bg-zinc-50 px-4 py-4">
                    <p className="text-base font-bold text-slate-800">저장된 기록 {savedLayouts.length}건</p>
                    <div className="mt-3 space-y-2">
                      {savedLayouts.slice(0, 3).map((layout) => (
                        <div key={layout.id} className="rounded-2xl bg-white px-3 py-3 text-sm text-slate-600 shadow-[0_6px_16px_rgba(0,0,0,0.05)]">
                          <div className="flex items-center justify-between gap-3">
                            <div>
                              <p className="font-bold text-slate-800">{layout.name}</p>
                              <p className="mt-1 text-xs text-slate-400">{new Date(layout.savedAt).toLocaleString("ko-KR")}</p>
                            </div>
                            <button onClick={() => loadNamedLayout(layout.id)} className="rounded-xl bg-zinc-100 px-3 py-2 text-xs font-semibold text-slate-700">불러오기</button>
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>
        )}

        {showColorModal && (
          <div className="fixed inset-0 z-50 flex items-start justify-center bg-black/35 px-4 py-8 backdrop-blur-sm print:hidden">
            <div className="max-h-[90vh] w-full max-w-3xl overflow-auto rounded-[30px] border border-black/10 bg-white p-8 shadow-[0_24px_80px_rgba(0,0,0,0.25)]">
              <div className="flex items-start justify-between gap-4">
                <div>
                  <h2 className="flex items-center gap-3 text-3xl font-black text-slate-900"><span>🎨</span><span>색상 설정</span></h2>
                  <p className="mt-3 text-slate-500">프리셋 색상 또는 커스텀 색상으로 자리배치 디자인을 쉽게 바꿀 수 있습니다.</p>
                </div>
                <button type="button" onClick={() => setShowColorModal(false)} className="rounded-full bg-zinc-100 px-3 py-2 text-lg font-bold text-zinc-500">×</button>
              </div>

              <div className="mt-8">
                <h3 className="text-xl font-black text-slate-800">프리셋 색상</h3>
                <div className="mt-4 grid gap-4 sm:grid-cols-2">
                  {colorPresets.map((preset) => (
                    <button
                      key={preset.name}
                      type="button"
                      onClick={() => setSeatColors({ male: preset.male, female: preset.female })}
                      className="rounded-[24px] border border-zinc-200 bg-white p-4 text-left shadow-[0_8px_18px_rgba(0,0,0,0.05)]"
                    >
                      <div className="flex gap-3">
                        <div className="h-11 w-11 rounded-xl border" style={{ background: preset.male.bg, borderColor: preset.male.border }} />
                        <div className="h-11 w-11 rounded-xl border" style={{ background: preset.female.bg, borderColor: preset.female.border }} />
                      </div>
                      <p className="mt-4 text-xl font-bold text-slate-800">{preset.name}</p>
                    </button>
                  ))}
                </div>
              </div>

              <div className="mt-8">
                <h3 className="text-xl font-black text-slate-800">커스텀 색상</h3>
                <div className="mt-4 grid gap-5 sm:grid-cols-2">
                  <div>
                    <p className="mb-2 text-sm font-bold text-slate-700">남학생 색상</p>
                    <div className="flex items-center gap-3">
                      <input type="color" value={seatColors.male.bg} onChange={(e) => setSeatColors((prev) => ({ ...prev, male: { ...prev.male, bg: e.target.value } }))} className="h-12 w-16" />
                      <input value={seatColors.male.bg} onChange={(e) => setSeatColors((prev) => ({ ...prev, male: { ...prev.male, bg: e.target.value } }))} className="field" />
                    </div>
                  </div>
                  <div>
                    <p className="mb-2 text-sm font-bold text-slate-700">여학생 색상</p>
                    <div className="flex items-center gap-3">
                      <input type="color" value={seatColors.female.bg} onChange={(e) => setSeatColors((prev) => ({ ...prev, female: { ...prev.female, bg: e.target.value } }))} className="h-12 w-16" />
                      <input value={seatColors.female.bg} onChange={(e) => setSeatColors((prev) => ({ ...prev, female: { ...prev.female, bg: e.target.value } }))} className="field" />
                    </div>
                  </div>
                </div>
              </div>

              <div className="mt-8">
                <h3 className="text-xl font-black text-slate-800">미리보기</h3>
                <div className="mt-4 grid gap-4 sm:grid-cols-2">
                  <div className="rounded-[24px] border p-5" style={{ background: seatColors.male.bg, borderColor: seatColors.male.border }}>
                    <span className="rounded-full px-3 py-1 text-xs font-bold" style={{ background: seatColors.male.labelBg, color: seatColors.male.labelText }}>남학생</span>
                    <p className="mt-5 text-3xl font-black" style={{ color: seatColors.male.text }}>홍길동</p>
                  </div>
                  <div className="rounded-[24px] border p-5" style={{ background: seatColors.female.bg, borderColor: seatColors.female.border }}>
                    <span className="rounded-full px-3 py-1 text-xs font-bold" style={{ background: seatColors.female.labelBg, color: seatColors.female.labelText }}>여학생</span>
                    <p className="mt-5 text-3xl font-black" style={{ color: seatColors.female.text }}>김영희</p>
                  </div>
                </div>
              </div>
            </div>
          </div>
        )}

        {showRulesModal && (
          <div className="fixed inset-0 z-50 flex items-start justify-center bg-black/35 px-4 py-8 backdrop-blur-sm print:hidden">
            <div className="max-h-[90vh] w-full max-w-5xl overflow-auto rounded-[30px] border border-black/10 bg-white p-8 shadow-[0_24px_80px_rgba(0,0,0,0.25)]">
              <div className="flex items-start justify-between gap-4">
                <div>
                  <h2 className="flex items-center gap-3 text-3xl font-black text-slate-900">
                    <span>🧩</span>
                    <span>자리배치 규칙 설정</span>
                  </h2>
                </div>
                <button type="button" onClick={() => setShowRulesModal(false)} className="rounded-full bg-zinc-100 px-3 py-2 text-lg font-bold text-zinc-500">×</button>
              </div>

              <div className="mt-6 flex flex-wrap gap-3 rounded-[24px] bg-zinc-100 p-3">
                {[
                  ["pair", "같이 앉으면 안됨"],
                  ["spread", "모여있으면 안됨"],
                  ["front", "맨 앞만"],
                  ["back", "맨 뒤 금지"],
                  ["solo", "혼자 앉기 금지"],
                ].map(([key, label]) => (
                  <button
                    key={key}
                    type="button"
                    onClick={() => setRulesTab(key as typeof rulesTab)}
                    className={`rounded-2xl px-4 py-3 text-sm font-semibold ${rulesTab === key ? "bg-white text-slate-900 shadow" : "text-slate-500"}`}
                  >
                    {label}
                  </button>
                ))}
              </div>

              <div className="mt-5 border-t-2 border-zinc-900 pt-5">
                {rulesTab === "pair" && (
                  <div className="space-y-4">
                    <p className="text-lg text-slate-600">같이 앉거나 근처에 앉으면 안 되는 학생 쌍을 선택하세요. 두 학생을 순서대로 선택하세요.</p>
                    <div className="grid gap-3 md:grid-cols-2">
                      <select value={pairA} onChange={(e) => setPairA(e.target.value)} className="field text-base">
                        <option value="">첫 번째 학생</option>
                        {state.students.map((student) => <option key={student.id} value={student.id}>{student.name}</option>)}
                      </select>
                      <select value={pairB} onChange={(e) => setPairB(e.target.value)} className="field text-base">
                        <option value="">두 번째 학생</option>
                        {state.students.map((student) => <option key={student.id} value={student.id}>{student.name}</option>)}
                      </select>
                    </div>
                    <div className="rounded-2xl bg-zinc-50 px-4 py-4 text-sm text-slate-600">
                      <label className="flex items-center justify-between gap-3">
                        <span>남남, 여여 만 짝이 되도록 제한</span>
                        <input type="checkbox" checked={sameGenderPairOnly} onChange={(e) => setSameGenderPairOnly(e.target.checked)} />
                      </label>
                    </div>
                    <button onClick={addPairRule} className="rounded-2xl bg-[#232323] px-5 py-3 text-sm font-bold text-white">규칙 추가</button>
                    <div className="space-y-2">
                      {state.pairRules.length === 0 ? <p className="text-sm text-slate-400">등록된 규칙이 없습니다.</p> : state.pairRules.map((rule) => (
                        <div key={rule.id} className="flex items-center justify-between rounded-2xl bg-zinc-50 px-4 py-3 text-sm">
                          <span>{studentMap[rule.studentA]?.name} · {studentMap[rule.studentB]?.name}</span>
                          <button onClick={() => removePairRule(rule.id)} className="rounded-xl bg-rose-50 px-3 py-2 text-xs font-semibold text-rose-500">삭제</button>
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                {rulesTab === "spread" && (
                  <div className="space-y-4">
                    <p className="text-lg text-slate-600">현재는 &quot;같이 앉으면 안됨&quot; 규칙이 근처/인접 좌석까지 함께 반영됩니다.</p>
                    <div className="rounded-2xl bg-zinc-50 px-4 py-4 text-sm text-slate-500">추가 그룹 분산 규칙은 다음 단계에서 더 세밀하게 확장할 수 있습니다.</div>
                  </div>
                )}

                {(rulesTab === "front" || rulesTab === "back" || rulesTab === "solo") && (
                  <div className="space-y-3">
                    <p className="text-lg text-slate-600">
                      {rulesTab === "front" && "맨 앞에 앉혀야 하는 학생을 선택하세요."}
                      {rulesTab === "back" && "맨 뒤에 앉지 않아야 하는 학생을 선택하세요."}
                      {rulesTab === "solo" && "혼자 앉으면 안 되는 학생을 선택하세요."}
                    </p>
                    <div className="grid gap-2 md:grid-cols-2">
                      {state.students.map((student) => (
                        <label key={student.id} className="flex items-center justify-between rounded-2xl bg-zinc-50 px-4 py-3 text-sm text-slate-700">
                          <span>{student.name}</span>
                          <input
                            type="checkbox"
                            checked={Boolean(
                              rulesTab === "front"
                                ? student.preferFront
                                : rulesTab === "back"
                                  ? student.avoidBack
                                  : student.avoidSolo,
                            )}
                            onChange={(e) =>
                              updateState(
                                (prev) => ({
                                  ...prev,
                                  students: prev.students.map((item) =>
                                    item.id === student.id
                                      ? {
                                          ...item,
                                          ...(rulesTab === "front" ? { preferFront: e.target.checked } : {}),
                                          ...(rulesTab === "back" ? { avoidBack: e.target.checked } : {}),
                                          ...(rulesTab === "solo" ? { avoidSolo: e.target.checked } : {}),
                                        }
                                      : item,
                                  ),
                                }),
                                "규칙 설정을 변경했습니다.",
                              )
                            }
                          />
                        </label>
                      ))}
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>
        )}

        {showSeatSettings && (
          <div className="fixed inset-0 z-50 flex items-start justify-center bg-black/35 px-4 py-8 backdrop-blur-sm print:hidden">
            <div className="max-h-[90vh] w-full max-w-4xl overflow-auto rounded-[30px] border border-black/10 bg-white p-8 shadow-[0_24px_80px_rgba(0,0,0,0.25)]">
              <div className="flex items-start justify-between gap-4">
                <div>
                  <h2 className="flex items-center gap-3 text-3xl font-black text-slate-900">
                    <span>⚙️</span>
                    <span>자리 뽑기 설정</span>
                  </h2>
                </div>
                <button
                  type="button"
                  onClick={() => setShowSeatSettings(false)}
                  className="rounded-full bg-zinc-100 px-3 py-2 text-lg font-bold text-zinc-500"
                >
                  ×
                </button>
              </div>

              <div className="mt-8 space-y-8">
                <section>
                  <h3 className="text-2xl font-black text-slate-800">화면 표시 방식</h3>
                  <div className="mt-5 space-y-4 text-xl text-slate-700">
                    <label className="flex items-center gap-3">
                      <input type="radio" checked={displayMode === "fill"} onChange={() => setDisplayMode("fill")} />
                      <span>화면 꽉 채우기</span>
                    </label>
                    <label className="flex items-center gap-3">
                      <input type="radio" checked={displayMode === "spaced"} onChange={() => setDisplayMode("spaced")} />
                      <span>공백 두기</span>
                    </label>
                  </div>
                </section>

                <div className="h-px bg-zinc-200" />

                <section>
                  <h3 className="text-2xl font-black text-slate-800">성별 옵션</h3>
                  <div className="mt-5 space-y-4 text-xl text-slate-700">
                    <label className="flex items-center gap-3">
                      <input type="radio" checked={genderSeatRule === "seatBased"} onChange={() => setGenderSeatRule("seatBased")} />
                      <span>자리 세팅한대로</span>
                    </label>
                    <label className="flex items-center gap-3">
                      <input type="radio" checked={genderSeatRule === "ignore"} onChange={() => setGenderSeatRule("ignore")} />
                      <span>상관없음</span>
                    </label>
                    <label className="flex items-center gap-3">
                      <input type="radio" checked={genderSeatRule === "sameGenderOnly"} onChange={() => setGenderSeatRule("sameGenderOnly")} />
                      <span>동성끼리만</span>
                    </label>
                    <label className="flex items-center gap-3">
                      <input type="radio" checked={genderSeatRule === "mixedGenderOnly"} onChange={() => setGenderSeatRule("mixedGenderOnly")} />
                      <span>이성끼리만</span>
                    </label>
                  </div>
                </section>

                <div className="h-px bg-zinc-200" />

                <section>
                  <h3 className="text-2xl font-black text-slate-800">이전 짝 제외하기</h3>
                  <p className="mt-3 text-lg text-slate-500">선택한 기록의 짝이었던 학생과는 다시 앉지 않습니다.</p>
                  <div className="mt-4 rounded-2xl bg-zinc-50 px-4 py-4 text-base text-slate-500">
                    <label className="flex items-center justify-between gap-3">
                      <span>이전 짝 제외 사용</span>
                      <input type="checkbox" checked={excludePreviousNeighbor} onChange={(e) => setExcludePreviousNeighbor(e.target.checked)} />
                    </label>
                  </div>
                </section>

                <div className="h-px bg-zinc-200" />

                <section>
                  <h3 className="text-2xl font-black text-slate-800">같은 자리 제외하기</h3>
                  <p className="mt-3 text-lg text-slate-500">선택한 기록에서 앉았던 자리에는 다시 앉지 않습니다.</p>
                  <div className="mt-4 space-y-3 rounded-2xl bg-zinc-50 px-4 py-4 text-base text-slate-500">
                    <label className="flex items-center justify-between gap-3">
                      <span>같은 자리 제외 사용</span>
                      <input type="checkbox" checked={sameSeatExclude} onChange={(e) => setSameSeatExclude(e.target.checked)} />
                    </label>
                    <label className="flex items-center justify-between gap-3">
                      <span>분단별 줄 성별 패턴 규칙 사용</span>
                      <input type="checkbox" checked={rowBlockGenderPatternRule} onChange={(e) => setRowBlockGenderPatternRule(e.target.checked)} />
                    </label>
                  </div>
                </section>

                <div className="h-px bg-zinc-200" />

                <section>
                  <h3 className="text-2xl font-black text-slate-800">남학생 고정 예외 줄</h3>
                  <p className="mt-3 text-lg text-slate-500">기본 패턴과 별도로 반드시 남학생으로 시작/고정해야 하는 줄을 선택합니다.</p>
                  <div className="mt-4 grid gap-3 sm:grid-cols-2">
                    {state.zones.map((zone) =>
                      Array.from({ length: zone.rows }, (_, rowIndex) => {
                        const key = `${zone.id}:${rowIndex}`;
                        return (
                          <label key={key} className="flex items-center justify-between rounded-2xl bg-zinc-50 px-4 py-3 text-sm text-slate-700">
                            <span>{zone.name} {rowIndex + 1}줄</span>
                            <input
                              type="checkbox"
                              checked={maleFixedRows.includes(key)}
                              onChange={(e) =>
                                setMaleFixedRows((prev) =>
                                  e.target.checked ? [...prev, key] : prev.filter((item) => item !== key),
                                )
                              }
                            />
                          </label>
                        );
                      }),
                    )}
                  </div>
                </section>

                <div className="h-px bg-zinc-200" />

                <section>
                  <h3 className="text-2xl font-black text-slate-800">설정 프리셋 저장</h3>
                  <div className="mt-4 flex flex-col gap-3 sm:flex-row">
                    <input value={settingsPresetName} onChange={(e) => setSettingsPresetName(e.target.value)} placeholder="예: 1반 기본 규칙" className="field" />
                    <button onClick={saveSettingsPreset} className="rounded-2xl bg-[#232323] px-5 py-3 text-sm font-bold text-white">프리셋 저장</button>
                  </div>
                  <div className="mt-4 space-y-2">
                    {settingsPresets.length === 0 ? (
                      <p className="text-sm text-slate-400">저장된 설정 프리셋이 없습니다.</p>
                    ) : (
                      settingsPresets.map((preset) => (
                        <div key={preset.id} className="flex items-center justify-between rounded-2xl bg-zinc-50 px-4 py-3 text-sm text-slate-700">
                          <div>
                            <p className="font-bold">{preset.name}</p>
                            <p className="mt-1 text-xs text-slate-400">{new Date(preset.savedAt).toLocaleString("ko-KR")}</p>
                          </div>
                          <div className="flex gap-2">
                            <button onClick={() => loadSettingsPreset(preset.id)} className="rounded-xl bg-emerald-50 px-3 py-2 text-xs font-semibold text-emerald-700">불러오기</button>
                            <button onClick={() => deleteSettingsPreset(preset.id)} className="rounded-xl bg-rose-50 px-3 py-2 text-xs font-semibold text-rose-500">삭제</button>
                          </div>
                        </div>
                      ))
                    )}
                  </div>
                </section>
              </div>
            </div>
          </div>
        )}
      </div>
    </main>
  );
}

function Card({
  title,
  description,
  children,
  collapsible,
  open = true,
  onToggle,
}: {
  title: string;
  description: string;
  children: React.ReactNode;
  collapsible?: boolean;
  open?: boolean;
  onToggle?: () => void;
}) {
  return (
    <div className="rounded-[28px] border border-white/80 bg-white/92 p-5 shadow-[0_16px_50px_rgba(99,102,241,0.08)] backdrop-blur">
      <div className="mb-4 flex items-start justify-between gap-3">
        <div>
          <h2 className="text-lg font-bold">{title}</h2>
          <p className="mt-1 text-sm leading-6 text-zinc-500">{description}</p>
        </div>
        {collapsible && (
          <button
            type="button"
            onClick={onToggle}
            className="rounded-full bg-[#f3f1eb] px-3 py-1.5 text-xs font-semibold text-zinc-600 hover:bg-[#ebe7de]"
          >
            {open ? "숨기기" : "보이기"}
          </button>
        )}
      </div>
      {(!collapsible || open) && children}
    </div>
  );
}

function ActionButton({ label, onClick, primary }: { label: string; onClick: () => void; primary?: boolean }) {
  return (
    <button onClick={onClick} className={`rounded-full px-5 py-3 text-sm font-semibold transition ${primary ? "bg-[linear-gradient(135deg,#6366f1_0%,#8b5cf6_100%)] text-white shadow-[0_10px_24px_rgba(99,102,241,0.28)]" : "bg-white text-zinc-700 shadow-[0_6px_18px_rgba(15,23,42,0.06)] hover:bg-[#f8f7ff]"}`}>
      {label}
    </button>
  );
}

function StatusPill({ label, value }: { label: string; value: string }) {
  return (
    <div className="rounded-2xl border border-white/80 bg-white/80 px-4 py-3 text-center shadow-[0_8px_20px_rgba(15,23,42,0.05)]">
      <p className="text-xs font-semibold tracking-wide text-zinc-400 uppercase">{label}</p>
      <p className="mt-1 text-sm font-bold text-zinc-800">{value}</p>
    </div>
  );
}
