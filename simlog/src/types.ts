// 백엔드(src-tauri/src/model.rs)와 같은 모양

export type Physics = "magnetic" | "electric" | "thermal" | "coupled" | "other";
export type Status = "planned" | "running" | "done" | "failed" | "hold";

export interface Field {
  name: string;
  unit: string;
}

export interface Value extends Field {
  value: string;
}

export interface AnalysisType {
  id: string;
  name: string;
  physics: Physics;
  conditions: Field[];
  results: Field[];
}

export interface Project {
  id: string;
  name: string;
  color: string;
}

export interface Image {
  /** 데이터 폴더 기준 경로 (images/<기록 id>/<파일 이름>) */
  file: string;
  caption: string;
}

/** 기록에 복사해 둔 해석 파일 */
export interface Attachment {
  /** 데이터 폴더 기준 경로 (files/<기록 id>/<파일 이름>) */
  file: string;
  /** 복사해 온 원본 경로 */
  source: string;
  size: number;
  /** 원본을 마지막으로 고친 때 */
  modified: string;
  copiedAt: string;
}

/** 해석 폴더에서 찾은 파일 */
export interface FoundFile {
  path: string;
  name: string;
  folder: string;
  size: number;
  modified: string;
}

export interface SearchResult {
  files: FoundFile[];
  /** 이름이 꼭 맞는 파일이 없어 이름에 그 글자가 들어간 파일을 보여 주는지 */
  partial: boolean;
  truncated: boolean;
  missingDirs: string[];
}

export interface Entry {
  id: string;
  /** YYYY-MM-DD */
  date: string;
  createdAt: string;
  updatedAt: string;
  title: string;
  projectId: string;
  typeId: string;
  tool: string;
  status: Status;
  modelPath: string;
  conditions: Value[];
  results: Value[];
  /** 메시 · 솔버 설정 */
  setup: string;
  runtime: string;
  memo: string;
  tags: string[];
  images: Image[];
  files: Attachment[];
}

export interface Settings {
  tools: string[];
  /** 해석 파일을 찾을 폴더들 (하위 폴더 포함) */
  sourceDirs: string[];
  theme: "system" | "light" | "dark" | "";
}

export interface Log {
  version: number;
  projects: Project[];
  types: AnalysisType[];
  entries: Entry[];
  settings: Settings;
}

