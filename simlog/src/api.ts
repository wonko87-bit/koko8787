// 백엔드(Tauri)와 이야기하는 유일한 통로.
// 브라우저에서 `npm run dev` 로만 띄웠을 때는 localStorage 로 흉내 내서 화면 작업을 할 수 있게 한다.

import { getVersion } from "@tauri-apps/api/app";
import { convertFileSrc, invoke } from "@tauri-apps/api/core";
import { getCurrentWebview } from "@tauri-apps/api/webview";
import { getCurrentWindow } from "@tauri-apps/api/window";
import { open, save } from "@tauri-apps/plugin-dialog";
import type { Sheet } from "./log";
import { previewLog, previewImages } from "./preview";
import type { Attachment, Log, SearchResult } from "./types";

/** 탐색기에서 파일을 끌어 창 위로 가져왔을 때의 일. 좌표는 CSS 픽셀이다. */
export type FileDrop = { type: "over"; x: number; y: number } | { type: "drop"; x: number; y: number; paths: string[] } | { type: "leave" };

export type Folder = "data" | "backups" | "images" | "files" | "exports";

export interface Api {
  /** 미리보기(브라우저)인지 */
  preview: boolean;
  loadLog(): Promise<Log>;
  saveLog(log: Log): Promise<void>;
  /** 데이터 폴더 기준 그림 경로를 화면에 쓸 주소로 */
  imageUrl(file: string): string;
  savePastedImage(entryId: string, blob: Blob): Promise<string>;
  importImages(entryId: string, paths: string[]): Promise<{ files: string[]; errors: string[] }>;
  pickImages(): Promise<string[]>;
  pickModelFile(): Promise<string | null>;
  pickFolder(): Promise<string | null>;
  /** 해석 폴더들에서 이름이 맞는 파일을 찾는다. */
  searchFiles(dirs: string[], query: string): Promise<SearchResult>;
  /** 찾은 파일을 기록의 보관 폴더로 복사한다. */
  attachFile(entryId: string, source: string): Promise<Attachment>;
  /** 파일을 기본 프로그램으로 연다. 데이터 폴더 기준 그림 경로도 받는다. */
  openPath(path: string): Promise<void>;
  revealPath(path: string): Promise<void>;
  openFolder(folder: Folder): Promise<void>;
  /** 엑셀 파일을 만들고 저장한 경로를 돌려준다. */
  exportXlsx(sheets: Sheet[], name: string): Promise<string>;
  exportLog(): Promise<string | null>;
  importLog(): Promise<Log | null>;
  dataDir(): Promise<string>;
  onFileDrop(handler: (drop: FileDrop) => void): Promise<() => void>;
  /** 창을 닫기 직전에 (저장하지 않은 내용을 쓰는 데) */
  onClose(handler: () => Promise<void>): Promise<() => void>;
  version(): Promise<string>;
}

const IMAGE_FILTER = [{ name: "그림", extensions: ["png", "jpg", "jpeg", "gif", "bmp", "webp", "svg"] }];
const BACKUP_FILTER = [{ name: "SimLog 백업", extensions: ["json"] }];

const blobToBase64 = (blob: Blob) =>
  new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result).replace(/^data:[^,]*,/, ""));
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(blob);
  });

const extensionOf = (blob: Blob) => (blob.type.split("/")[1] ?? "png").replace("jpeg", "jpg").replace("svg+xml", "svg");

const stamp = () => {
  const d = new Date();
  const p = (n: number) => String(n).padStart(2, "0");
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}`;
};

let root = "";

const tauriApi: Api = {
  preview: false,
  async loadLog() {
    root = await invoke<string>("data_dir");
    return invoke<Log>("load_log");
  },
  saveLog: (log) => invoke("save_log", { log }),
  imageUrl: (file) => convertFileSrc(`${root}\\${file.replace(/\//g, "\\")}`),
  async savePastedImage(entryId, blob) {
    return invoke<string>("save_pasted_image", { entryId, data: await blobToBase64(blob), ext: extensionOf(blob) });
  },
  importImages: (entryId, paths) => invoke("import_images", { entryId, paths }),
  async pickImages() {
    const picked = await open({ multiple: true, directory: false, title: "그림 파일 선택", filters: IMAGE_FILTER });
    return picked ?? [];
  },
  pickModelFile: () => open({ multiple: false, directory: false, title: "모델 파일 선택" }),
  pickFolder: () => open({ multiple: false, directory: true, title: "해석 파일 폴더 선택" }),
  searchFiles: (dirs, query) => invoke<SearchResult>("search_files", { dirs, query }),
  attachFile: (entryId, source) => invoke<Attachment>("attach_file", { entryId, source }),
  openPath: (path) => invoke("open_path", { path }),
  revealPath: (path) => invoke("reveal_path", { path }),
  openFolder: (folder) => invoke("open_folder", { kind: folder }),
  exportXlsx: (sheets, name) => invoke<string>("export_xlsx", { sheets, name }),
  async exportLog() {
    const path = await save({ title: "기록장 내보내기", defaultPath: `simlog-${stamp()}.json`, filters: BACKUP_FILTER });
    if (!path) return null;
    await invoke("export_log", { path });
    return path;
  },
  async importLog() {
    // 자동 백업 폴더에서 시작한다. 되살릴 때 고를 파일이 대개 거기 있다.
    const defaultPath = await invoke<string>("backup_dir").catch(() => undefined);
    const path = await open({ multiple: false, directory: false, title: "기록장 가져오기", filters: BACKUP_FILTER, defaultPath });
    return path ? invoke<Log>("import_log", { path }) : null;
  },
  dataDir: () => invoke<string>("data_dir"),
  onFileDrop(handler) {
    return getCurrentWebview().onDragDropEvent(({ payload }) => {
      if (payload.type === "leave") return handler({ type: "leave" });
      const scale = window.devicePixelRatio || 1;
      const x = payload.position.x / scale;
      const y = payload.position.y / scale;
      if (payload.type === "drop") handler({ type: "drop", x, y, paths: payload.paths });
      else handler({ type: "over", x, y });
    });
  },
  onClose(handler) {
    // 처리기가 끝날 때까지 기다린 뒤 창이 닫힌다.
    return getCurrentWindow().onCloseRequested(() => handler());
  },
  version: () => getVersion(),
};

// ---------------------------------------------------------------------------
// 브라우저 미리보기용 흉내
// ---------------------------------------------------------------------------

const STORAGE_KEY = "simlog.preview.log";
const images: Record<string, string> = { ...previewImages };
const notInPreview = () => Promise.reject(new Error("브라우저 미리보기에서는 쓸 수 없습니다. 앱에서 해 보세요."));

const previewApi: Api = {
  preview: true,
  async loadLog() {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) return JSON.parse(saved) as Log;
    } catch {
      // 저장소를 못 쓰면 예시로 시작한다
    }
    return structuredClone(previewLog);
  },
  async saveLog(log) {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(log));
    } catch {
      // 미리보기에서는 저장하지 못해도 괜찮다
    }
  },
  imageUrl: (file) => images[file] ?? "",
  async savePastedImage(entryId, blob) {
    const file = `images/${entryId}/캡처 ${Date.now()}.${extensionOf(blob)}`;
    images[file] = URL.createObjectURL(blob);
    return file;
  },
  importImages: async () => ({ files: [], errors: ["브라우저 미리보기에서는 파일을 가져올 수 없습니다."] }),
  pickImages: async () => [],
  pickModelFile: async () => "D:\\해석\\motor_a.mn",
  pickFolder: async () => "D:\\해석",
  async searchFiles(dirs, query) {
    if (!dirs.length) throw new Error("해석 파일을 찾을 폴더를 먼저 설정에서 지정하세요.");
    const stem = query.trim().replace(/\.[^.]*$/, "") || "motor_a";
    const file = (name: string, folder: string, size: number, modified: string) => ({ path: `${folder}\\${name}`, name, folder, size, modified });
    return {
      files: [file(`${stem}.mn`, `${dirs[0]}\\IPM_A`, 38_412, "2026-12-06 17:42"), file(`${stem}.mn`, `${dirs[0]}\\IPM_A\\old`, 35_020, "2026-11-28 10:05"), file(`${stem}.res`, `${dirs[0]}\\IPM_A`, 12_880, "2026-12-06 17:42")],
      partial: false,
      truncated: false,
      missingDirs: [],
    };
  },
  async attachFile(entryId, source) {
    const name = source.split("\\").pop() ?? source;
    return { file: `files/${entryId}/${name}`, source, size: 38_412, modified: "2026-12-06 17:42", copiedAt: "2026-12-07 10:20" };
  },
  openPath: notInPreview,
  revealPath: notInPreview,
  openFolder: notInPreview,
  async exportXlsx(sheets) {
    // 미리보기에서는 첫 시트를 CSV 로 내려받는다 (엑셀에서 열림).
    const sheet = sheets[0];
    const cell = (v: string) => (/[",\n]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v);
    const csv = [sheet.columns, ...sheet.rows].map((row) => row.map(cell).join(",")).join("\r\n");
    const url = URL.createObjectURL(new Blob(["\uFEFF" + csv], { type: "text/csv" }));
    const a = Object.assign(document.createElement("a"), { href: url, download: `${sheet.name}.csv` });
    a.click();
    URL.revokeObjectURL(url);
    return `${sheet.name}.csv`;
  },
  exportLog: async () => null,
  importLog: async () => null,
  dataDir: async () => "C:\\Users\\me\\Documents\\SimLog",
  onFileDrop: async () => () => {},
  onClose: async () => () => {},
  version: async () => "미리보기",
};

export const api: Api = "__TAURI_INTERNALS__" in window ? tauriApi : previewApi;
