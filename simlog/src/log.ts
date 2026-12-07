// 기록장을 다루는 순수 함수들. 화면 상태와 분리해 두어 이해 · 시험하기 쉽게 한다.

import { DEFAULT_TOOLS, DEFAULT_TYPES, physicsLabel, statusLabel } from "./defaults";
import type { Entry, Field, Log, Value } from "./types";

export const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);

const pad = (n: number) => String(n).padStart(2, "0");
export const today = () => {
  const d = new Date();
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
};
export const nowIso = () => new Date().toISOString();

/** 처음 실행했거나 손으로 비운 기록장에 기본 해석 종류 · 툴을 채운다. */
export function withDefaults(log: Log): Log {
  return {
    ...log,
    types: log.types.length > 0 ? log.types : DEFAULT_TYPES,
    settings: {
      ...log.settings,
      tools: log.settings.tools.length > 0 ? log.settings.tools : DEFAULT_TOOLS,
      sourceDirs: log.settings.sourceDirs ?? [],
      theme: log.settings.theme || "system",
    },
  };
}

export const findType = (log: Log, id: string) => log.types.find((t) => t.id === id);
export const findProject = (log: Log, id: string) => log.projects.find((p) => p.id === id);

const sameField = (a: Field, b: Field) => a.name.trim() === b.name.trim();
const blank = (fields: Field[]): Value[] => fields.map((f) => ({ name: f.name, unit: f.unit, value: "" }));

/**
 * 해석 종류를 바꾸면 그 종류의 조건 · 결과 칸을 채운다.
 * 이미 값을 적은 줄은 남기고, 값 없이 이전 틀에서만 온 줄은 지운다.
 */
export function applyTemplate(values: Value[], fields: Field[]): Value[] {
  const kept = values.filter((v) => v.value.trim() !== "" || fields.some((f) => sameField(f, v)));
  // 틀의 순서를 따르고, 틀에 없는 줄은 뒤에 둔다.
  const ordered = fields.map((f) => {
    const found = kept.find((v) => sameField(f, v));
    return found ? { ...found, unit: found.unit || f.unit } : { ...f, value: "" };
  });
  const extra = kept.filter((v) => !fields.some((f) => sameField(f, v)));
  return [...ordered, ...extra];
}

export function newEntry(log: Log, init: Partial<Entry> = {}): Entry {
  const type = findType(log, init.typeId ?? "") ?? log.types[0];
  const now = nowIso();
  return {
    id: newId(),
    date: today(),
    createdAt: now,
    updatedAt: now,
    title: "",
    projectId: "",
    typeId: type?.id ?? "",
    tool: "",
    status: "done",
    modelPath: "",
    conditions: blank(type?.conditions ?? []),
    results: blank(type?.results ?? []),
    setup: "",
    runtime: "",
    memo: "",
    tags: [],
    images: [],
    files: [],
    ...init,
  };
}

/** 조건 · 설정은 그대로, 결과 값과 그림은 비운 새 케이스. 조건 하나만 바꿔 다시 돌릴 때 쓴다. */
export function duplicateEntry(entry: Entry): Entry {
  const now = nowIso();
  return {
    ...entry,
    id: newId(),
    date: today(),
    createdAt: now,
    updatedAt: now,
    title: `${entry.title} (복사)`.trim(),
    status: "running",
    conditions: entry.conditions.map((v) => ({ ...v })),
    results: entry.results.map((v) => ({ ...v, value: "" })),
    runtime: "",
    images: [],
    files: [],
    tags: [...entry.tags],
  };
}

export function updateEntry(log: Log, id: string, patch: Partial<Entry>): Log {
  return {
    ...log,
    entries: log.entries.map((e) => (e.id === id ? { ...e, ...patch, updatedAt: nowIso() } : e)),
  };
}

export const fileName = (path: string) => path.split(/[\\/]/).pop() ?? path;

export const formatSize = (bytes: number) =>
  bytes < 1024 ? `${bytes} B` : bytes < 1024 * 1024 ? `${(bytes / 1024).toFixed(1)} KB` : `${(bytes / 1024 / 1024).toFixed(1)} MB`;

export const sortEntries = (entries: Entry[]) =>
  [...entries].sort((a, b) => b.date.localeCompare(a.date) || b.createdAt.localeCompare(a.createdAt));

// ---------------------------------------------------------------------------
// 찾기
// ---------------------------------------------------------------------------

export interface Filters {
  query: string;
  projectId: string;
  /** "" | "physics:magnetic" | "type:<id>" */
  kind: string;
  status: string;
}

export const NO_FILTERS: Filters = { query: "", projectId: "", kind: "", status: "" };

const valueText = (v: Value) => `${v.name} ${v.value} ${v.unit}`;

export function haystack(log: Log, e: Entry): string {
  const type = findType(log, e.typeId);
  return [
    e.title,
    e.memo,
    e.setup,
    e.tool,
    e.modelPath,
    e.runtime,
    e.date,
    statusLabel(e.status),
    findProject(log, e.projectId)?.name ?? "",
    type?.name ?? "",
    physicsLabel(type?.physics ?? ""),
    ...e.tags.map((t) => `#${t}`),
    ...e.conditions.map(valueText),
    ...e.results.map(valueText),
    ...e.images.map((i) => i.caption),
    ...e.files.map((f) => fileName(f.file)),
  ]
    .join("\n")
    .toLowerCase();
}

export function matches(log: Log, e: Entry, filters: Filters): boolean {
  if (filters.projectId === "none" ? e.projectId !== "" : filters.projectId && e.projectId !== filters.projectId) return false;
  if (filters.status && e.status !== filters.status) return false;
  if (filters.kind.startsWith("type:") && e.typeId !== filters.kind.slice(5)) return false;
  if (filters.kind.startsWith("physics:") && findType(log, e.typeId)?.physics !== filters.kind.slice(8)) return false;
  const words = filters.query.toLowerCase().split(/\s+/).filter(Boolean);
  if (words.length === 0) return true;
  const text = haystack(log, e);
  return words.every((w) => text.includes(w));
}

/** 목록에 보여 줄 대표 결과 몇 개 */
export const resultSummary = (e: Entry, count = 3) =>
  e.results
    .filter((v) => v.value.trim() !== "")
    .slice(0, count)
    .map((v) => `${v.name} ${v.value}${v.unit ? ` ${v.unit}` : ""}`);

/** "1.2e3", "1,234.5", " 12 " 같은 글자를 숫자로. 숫자가 아니면 null */
export function toNumber(text: string): number | null {
  const s = text.trim().replace(/,/g, "");
  if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(s)) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

// ---------------------------------------------------------------------------
// 비교 · 내보내기
// ---------------------------------------------------------------------------

export interface CompareRow {
  section: "조건" | "결과";
  name: string;
  unit: string;
  values: string[];
  /** 케이스마다 값이 다른지 */
  differs: boolean;
}

const key = (v: Field) => `${v.name.trim()}\u0000${v.unit.trim()}`;

/** 여러 케이스의 조건 · 결과를 이름(+단위)으로 맞춰 한 표로 만든다. */
export function compareRows(entries: Entry[]): CompareRow[] {
  const rows: CompareRow[] = [];
  for (const section of ["조건", "결과"] as const) {
    const pick = (e: Entry) => (section === "조건" ? e.conditions : e.results);
    const keys: Field[] = [];
    for (const e of entries) for (const v of pick(e)) if (v.name.trim() && !keys.some((k) => key(k) === key(v))) keys.push(v);
    for (const k of keys) {
      const values = entries.map((e) => pick(e).find((v) => key(v) === key(k))?.value.trim() ?? "");
      if (values.every((v) => v === "")) continue;
      rows.push({ section, name: k.name.trim(), unit: k.unit.trim(), values, differs: new Set(values).size > 1 });
    }
  }
  return rows;
}

/** 기준 값 대비 변화율(%). 둘 다 숫자가 아니면 null */
export function changePercent(base: string, value: string): number | null {
  const a = toNumber(base);
  const b = toNumber(value);
  if (a === null || b === null || a === 0) return null;
  return ((b - a) / Math.abs(a)) * 100;
}

export interface Sheet {
  name: string;
  columns: string[];
  widths: number[];
  rows: string[][];
}

const label = (v: Field) => (v.unit.trim() ? `${v.name.trim()} [${v.unit.trim()}]` : v.name.trim());

/** 목록을 엑셀 시트 한 장으로. 조건 · 결과는 항목마다 칸을 따로 둔다. */
export function listSheet(log: Log, entries: Entry[]): Sheet {
  const columnsOf = (pick: (e: Entry) => Value[]) => {
    const keys: Field[] = [];
    for (const e of entries) for (const v of pick(e)) if (v.name.trim() && v.value.trim() && !keys.some((k) => key(k) === key(v))) keys.push(v);
    return keys;
  };
  const conditionKeys = columnsOf((e) => e.conditions);
  const resultKeys = columnsOf((e) => e.results);
  const valueOf = (values: Value[], k: Field) => values.find((v) => key(v) === key(k))?.value.trim() ?? "";
  const fixed = ["날짜", "케이스", "프로젝트", "해석 종류", "물리", "툴", "상태"];
  const tail = ["해석 시간", "메시·솔버 설정", "모델 파일", "해석 파일", "태그", "메모", "그림 수"];
  return {
    name: "해석 목록",
    columns: [...fixed, ...conditionKeys.map((k) => `조건: ${label(k)}`), ...resultKeys.map((k) => `결과: ${label(k)}`), ...tail],
    widths: [11, 30, 16, 16, 7, 16, 8, ...conditionKeys.map(() => 13), ...resultKeys.map(() => 13), 10, 30, 36, 30, 16, 40, 7],
    rows: entries.map((e) => {
      const type = findType(log, e.typeId);
      return [
        e.date,
        e.title,
        findProject(log, e.projectId)?.name ?? "",
        type?.name ?? "",
        physicsLabel(type?.physics ?? ""),
        e.tool,
        statusLabel(e.status),
        ...conditionKeys.map((k) => valueOf(e.conditions, k)),
        ...resultKeys.map((k) => valueOf(e.results, k)),
        e.runtime,
        e.setup,
        e.modelPath,
        e.files.map((f) => fileName(f.file)).join(", "),
        e.tags.join(", "),
        e.memo,
        String(e.images.length),
      ];
    }),
  };
}

/** 비교표를 엑셀 시트로 */
export function compareSheet(log: Log, entries: Entry[]): Sheet {
  const head = (name: string, pick: (e: Entry) => string) => ["", name, "", ...entries.map(pick)];
  const rows = [
    head("날짜", (e) => e.date),
    head("프로젝트", (e) => findProject(log, e.projectId)?.name ?? ""),
    head("해석 종류", (e) => findType(log, e.typeId)?.name ?? ""),
    head("툴", (e) => e.tool),
    head("상태", (e) => statusLabel(e.status)),
    ...compareRows(entries).map((r) => [r.section, r.name, r.unit, ...r.values]),
    head("해석 시간", (e) => e.runtime),
    head("메시·솔버 설정", (e) => e.setup),
    head("메모", (e) => e.memo),
  ];
  return {
    name: "케이스 비교",
    columns: ["구분", "항목", "단위", ...entries.map((e) => e.title || "(이름 없음)")],
    widths: [7, 20, 9, ...entries.map(() => 22)],
    rows,
  };
}
