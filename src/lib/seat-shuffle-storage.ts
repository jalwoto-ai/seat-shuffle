export type Gender = "여" | "남";

export type Student = {
  id: string;
  name: string;
  gender: Gender;
  avoidBack?: boolean;
  preferFront?: boolean;
  avoidSolo?: boolean;
  fixedZoneId?: string;
};

export type PairRule = {
  id: string;
  studentA: string;
  studentB: string;
};

export type SeatAssignment = {
  studentId: string | null;
  blocked?: boolean;
  seatGender?: "남" | "여" | "혼합";
};

export type Zone = {
  id: string;
  name: string;
  rows: number;
  cols: number;
};

export type AppState = {
  students: Student[];
  pairRules: PairRule[];
  zones: Zone[];
  assignments: Record<string, SeatAssignment[]>;
};

export const STORAGE_KEY = "seat-shuffle-state-v2";

export const defaultZones: Zone[] = [
  { id: "zone-1", name: "1분단", rows: 4, cols: 2 },
  { id: "zone-2", name: "2분단", rows: 4, cols: 2 },
  { id: "zone-3", name: "3분단", rows: 4, cols: 2 },
];

export const starterStudents: Student[] = [
  { id: "s-1", name: "김하늘", gender: "여" },
  { id: "s-2", name: "박준호", gender: "남" },
  { id: "s-3", name: "이서연", gender: "여" },
  { id: "s-4", name: "최민재", gender: "남" },
  { id: "s-5", name: "정유진", gender: "여" },
  { id: "s-6", name: "한지후", gender: "남" },
  { id: "s-7", name: "윤아린", gender: "여" },
  { id: "s-8", name: "강도윤", gender: "남" },
  { id: "s-9", name: "오채원", gender: "여" },
  { id: "s-10", name: "서현우", gender: "남" },
  { id: "s-11", name: "문지민", gender: "여" },
  { id: "s-12", name: "임건우", gender: "남" },
];

export function createEmptyAssignments(zones: Zone[]) {
  return Object.fromEntries(
    zones.map((zone) => [
      zone.id,
      Array.from({ length: zone.rows * zone.cols }, () => ({ studentId: null })),
    ]),
  ) as Record<string, SeatAssignment[]>;
}

export function createInitialState(): AppState {
  return {
    students: starterStudents,
    pairRules: [],
    zones: defaultZones,
    assignments: createEmptyAssignments(defaultZones),
  };
}

export function sanitizeState(rawState: AppState): AppState {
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

  return { ...rawState, zones, assignments };
}

export function loadState(): AppState {
  if (typeof window === "undefined") return createInitialState();
  const raw = window.localStorage.getItem(STORAGE_KEY);
  if (!raw) return createInitialState();
  try {
    return sanitizeState(JSON.parse(raw) as AppState);
  } catch {
    return createInitialState();
  }
}

export function saveState(state: AppState) {
  if (typeof window === "undefined") return;
  window.localStorage.setItem(STORAGE_KEY, JSON.stringify(sanitizeState(state)));
}

export function makeId(prefix: string) {
  return `${prefix}-${Math.random().toString(36).slice(2, 9)}`;
}
