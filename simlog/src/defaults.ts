import type { AnalysisType, Physics, Status } from "./types";

export const PHYSICS: { id: Physics; label: string; short: string }[] = [
  { id: "magnetic", label: "자계", short: "자계" },
  { id: "electric", label: "전계", short: "전계" },
  { id: "thermal", label: "열", short: "열" },
  { id: "coupled", label: "연성", short: "연성" },
  { id: "other", label: "기타", short: "기타" },
];

export const physicsLabel = (p: string) => PHYSICS.find((x) => x.id === p)?.label ?? "기타";

export const STATUSES: { id: Status; label: string }[] = [
  { id: "planned", label: "계획" },
  { id: "running", label: "진행 중" },
  { id: "done", label: "완료" },
  { id: "failed", label: "실패" },
  { id: "hold", label: "보류" },
];

export const statusLabel = (s: string) => STATUSES.find((x) => x.id === s)?.label ?? s;

export const PROJECT_COLORS = ["blue", "teal", "green", "amber", "red", "purple", "gray"] as const;

export const DEFAULT_TOOLS = ["Simcenter Magnet", "ElecNet", "Ansys Maxwell", "COMSOL", "JMAG", "자체 해석 툴", "기타"];

const f = (name: string, unit = "") => ({ name, unit });

/** 처음 실행할 때 깔아 두는 해석 종류. 설정에서 얼마든지 고칠 수 있다. */
export const DEFAULT_TYPES: AnalysisType[] = [
  {
    id: "t-magnetostatic",
    name: "정자계",
    physics: "magnetic",
    conditions: [f("전류", "A"), f("턴 수", "turn"), f("공극", "mm"), f("코어 재질")],
    results: [f("힘", "N"), f("토크", "N·m"), f("인덕턴스", "mH"), f("최대 자속밀도", "T"), f("쇄교자속", "Wb")],
  },
  {
    id: "t-magnetic-harmonic",
    name: "시간조화 자계",
    physics: "magnetic",
    conditions: [f("주파수", "Hz"), f("전류", "A"), f("도체 재질")],
    results: [f("인덕턴스", "mH"), f("교류 저항", "mΩ"), f("와전류 손실", "W"), f("최대 자속밀도", "T")],
  },
  {
    id: "t-magnetic-transient",
    name: "과도 자계",
    physics: "magnetic",
    conditions: [f("회전속도", "rpm"), f("전류", "Arms"), f("전류 위상각", "deg"), f("시간 간격", "ms")],
    results: [f("평균 토크", "N·m"), f("토크 리플", "%"), f("역기전력", "Vrms"), f("철손", "W"), f("동손", "W")],
  },
  {
    id: "t-electrostatic",
    name: "정전계",
    physics: "electric",
    conditions: [f("인가 전압", "kV"), f("절연 거리", "mm"), f("절연 재질 (비유전율)")],
    results: [f("최대 전계", "kV/mm"), f("평균 전계", "kV/mm"), f("정전용량", "pF"), f("전계 여유율", "%")],
  },
  {
    id: "t-electric-harmonic",
    name: "시간조화 전계",
    physics: "electric",
    conditions: [f("주파수", "Hz"), f("인가 전압", "kV")],
    results: [f("최대 전계", "kV/mm"), f("누설 전류", "mA"), f("유전 손실", "W")],
  },
  {
    id: "t-electric-transient",
    name: "과도 전계 (임펄스)",
    physics: "electric",
    conditions: [f("임펄스 전압", "kV"), f("파형", "µs")],
    results: [f("최대 전계", "kV/mm"), f("최대 전위", "kV")],
  },
  {
    id: "t-thermal",
    name: "열 (온도 상승)",
    physics: "thermal",
    conditions: [f("손실 입력", "W"), f("주위 온도", "°C"), f("냉각 조건")],
    results: [f("최고 온도", "°C"), f("온도 상승", "K")],
  },
];
