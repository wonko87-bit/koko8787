// 브라우저 미리보기(npm run dev)에서 보여 줄 예시 기록장과 그림

import { DEFAULT_TOOLS, DEFAULT_TYPES } from "./defaults";
import type { Entry, Log, Value } from "./types";

const svg = (body: string) => `data:image/svg+xml;utf8,${encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 320 220">${body}</svg>`)}`;

/** 자속밀도 분포처럼 보이는 그림 */
const fluxPlot = (hot: string) =>
  svg(`<defs><radialGradient id="g" cx="50%" cy="50%" r="60%"><stop offset="0" stop-color="${hot}"/><stop offset=".35" stop-color="#f5d33b"/><stop offset=".6" stop-color="#3bc46d"/><stop offset="1" stop-color="#1d3f9c"/></radialGradient></defs>
  <rect width="320" height="220" fill="#0e1b3a"/><circle cx="160" cy="110" r="96" fill="url(#g)"/><circle cx="160" cy="110" r="40" fill="#0e1b3a"/>
  ${Array.from({ length: 8 }, (_, i) => `<rect x="152" y="18" width="16" height="30" fill="#c9d3e6" transform="rotate(${i * 45} 160 110)"/>`).join("")}
  <rect x="290" y="20" width="12" height="180" fill="url(#g)"/><text x="10" y="210" fill="#fff" font-size="12" font-family="sans-serif">|B| [T]</text>`);

/** 등전위선 그림 */
const fieldPlot = (lines: number) =>
  svg(`<rect width="320" height="220" fill="#fbfaf6"/><rect x="20" y="30" width="80" height="160" rx="10" fill="#b8402f"/><rect x="220" y="30" width="80" height="160" rx="10" fill="#4664a8"/>
  ${Array.from({ length: lines }, (_, i) => `<path d="M${110 + i * (100 / lines)} 20 C ${130 + i * 5} 90, ${130 + i * 5} 130, ${110 + i * (100 / lines)} 200" stroke="hsl(${20 + i * 22},70%,45%)" stroke-width="2" fill="none"/>`).join("")}
  <text x="10" y="16" fill="#333" font-size="12" font-family="sans-serif">등전위선 · 최대 전계 지점</text><circle cx="104" cy="40" r="6" fill="none" stroke="#e11" stroke-width="2"/>`);

export const previewImages: Record<string, string> = {
  "images/ex1/자속밀도 정격.png": fluxPlot("#e8343a"),
  "images/ex2/자속밀도 과부하.png": fluxPlot("#ff1d8f"),
  "images/ex3/등전위선 3mm.png": fieldPlot(8),
  "images/ex4/등전위선 4mm.png": fieldPlot(6),
};

const v = (name: string, value: string, unit = ""): Value => ({ name, value, unit });

const entry = (e: Partial<Entry> & Pick<Entry, "id" | "title" | "date">): Entry => ({
  createdAt: `${e.date}T09:00:00.000Z`,
  updatedAt: `${e.date}T09:00:00.000Z`,
  projectId: "",
  typeId: "",
  tool: "",
  status: "done",
  modelPath: "",
  conditions: [],
  results: [],
  setup: "",
  runtime: "",
  memo: "",
  tags: [],
  images: [],
  files: [],
  ...e,
});

export const previewLog: Log = {
  version: 1,
  projects: [
    { id: "p1", name: "IPM 모터 A", color: "blue" },
    { id: "p2", name: "GIS 스페이서", color: "amber" },
  ],
  types: DEFAULT_TYPES,
  settings: { tools: DEFAULT_TOOLS, sourceDirs: ["D:\\해석"], theme: "system" },
  entries: [
    entry({
      id: "ex1",
      date: "2026-12-03",
      title: "정격 부하 3000rpm",
      projectId: "p1",
      typeId: "t-magnetic-transient",
      tool: "Simcenter Magnet",
      modelPath: "D:\\해석\\IPM_A\\motor_a_v3.mn",
      conditions: [v("회전속도", "3000", "rpm"), v("전류", "120", "Arms"), v("전류 위상각", "35", "deg"), v("시간 간격", "0.05", "ms")],
      results: [v("평균 토크", "48.2", "N·m"), v("토크 리플", "7.8", "%"), v("역기전력", "182", "Vrms"), v("철손", "312", "W"), v("동손", "455", "W")],
      setup: "공극 4층 메시, 최대 요소 0.5 mm / 2주기 해석, 마지막 1주기 평균",
      runtime: "1시간 12분",
      memo: "리플이 목표(5%)보다 큼 → 노치 형상 검토 필요",
      tags: ["정격", "v3"],
      images: [{ file: "images/ex1/자속밀도 정격.png", caption: "t = 10 ms 자속밀도" }],
      files: [{ file: "files/ex1/motor_a_v3.mn", source: "D:\\해석\\IPM_A\\motor_a_v3.mn", size: 38_412, modified: "2026-12-03 08:51", copiedAt: "2026-12-03 10:24" }],
    }),
    entry({
      id: "ex2",
      date: "2026-12-04",
      title: "과부하 150% 3000rpm",
      projectId: "p1",
      typeId: "t-magnetic-transient",
      tool: "Simcenter Magnet",
      modelPath: "D:\\해석\\IPM_A\\motor_a_v3.mn",
      conditions: [v("회전속도", "3000", "rpm"), v("전류", "180", "Arms"), v("전류 위상각", "42", "deg"), v("시간 간격", "0.05", "ms")],
      results: [v("평균 토크", "66.9", "N·m"), v("토크 리플", "9.4", "%"), v("역기전력", "182", "Vrms"), v("철손", "348", "W"), v("동손", "1024", "W")],
      setup: "공극 4층 메시, 최대 요소 0.5 mm / 2주기 해석, 마지막 1주기 평균",
      runtime: "1시간 20분",
      memo: "티스 끝 포화 심함",
      tags: ["과부하", "v3"],
      images: [{ file: "images/ex2/자속밀도 과부하.png", caption: "티스 끝 포화" }],
    }),
    entry({
      id: "ex3",
      date: "2026-12-05",
      title: "절연 거리 3mm, 10kV",
      projectId: "p2",
      typeId: "t-electrostatic",
      tool: "ElecNet",
      modelPath: "D:\\해석\\GIS\\spacer_3mm.en",
      conditions: [v("인가 전압", "10", "kV"), v("절연 거리", "3", "mm"), v("절연 재질 (비유전율)", "에폭시 4.2")],
      results: [v("최대 전계", "4.12", "kV/mm"), v("평균 전계", "3.33", "kV/mm"), v("정전용량", "18.6", "pF"), v("전계 여유율", "-3", "%")],
      setup: "전극 모서리 국부 세분화 0.05 mm",
      runtime: "4분 10초",
      memo: "전극 모서리 R0.5 에서 최대 → 여유율 부족",
      tags: ["절연"],
      images: [{ file: "images/ex3/등전위선 3mm.png", caption: "" }],
    }),
    entry({
      id: "ex4",
      date: "2026-12-06",
      title: "절연 거리 4mm, 10kV",
      projectId: "p2",
      typeId: "t-electrostatic",
      tool: "자체 해석 툴",
      status: "running",
      modelPath: "D:\\해석\\GIS\\spacer_4mm.model",
      conditions: [v("인가 전압", "10", "kV"), v("절연 거리", "4", "mm"), v("절연 재질 (비유전율)", "에폭시 4.2")],
      results: [v("최대 전계", "3.21", "kV/mm"), v("평균 전계", "2.50", "kV/mm"), v("정전용량", "14.1", "pF"), v("전계 여유율", "", "%")],
      setup: "전극 모서리 국부 세분화 0.05 mm",
      tags: ["절연"],
      images: [{ file: "images/ex4/등전위선 4mm.png", caption: "" }],
    }),
  ],
};
