import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { api } from "./api";
import type { FileDrop } from "./api";
import { Compare } from "./components/Compare";
import { EntryEditor } from "./components/EntryEditor";
import { EntryList } from "./components/EntryList";
import { Lightbox } from "./components/Lightbox";
import { SettingsPanel } from "./components/Settings";
import type { SettingsTab } from "./components/Settings";
import { PHYSICS, STATUSES } from "./defaults";
import * as ops from "./log";
import type { Filters } from "./log";
import type { Entry, Image, Log } from "./types";

interface Toast {
  text: string;
  kind: "error" | "info";
  action?: { label: string; run: () => void };
}

const SAVE_DELAY_MS = 400;
const TOAST_MS = 8000;
const COMPARE_MAX = 8;

const IMAGE_EXT = /\.(png|jpe?g|gif|bmp|webp|svg)$/i;

export default function App() {
  const [log, setLog] = useState<Log | null>(null);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [filters, setFilters] = useState<Filters>(ops.NO_FILTERS);
  const [compareIds, setCompareIds] = useState<string[]>([]);
  const [view, setView] = useState<"edit" | "compare">("edit");
  const [settingsTab, setSettingsTab] = useState<SettingsTab | null>(null);
  const [toast, setToast] = useState<Toast | null>(null);
  const [dropping, setDropping] = useState(false);
  const [lightbox, setLightbox] = useState<{ entryId: string; index: number } | null>(null);
  const searchRef = useRef<HTMLInputElement>(null);
  const logRef = useRef<Log | null>(null);
  logRef.current = log;
  const savedRef = useRef<Log | null>(null);
  const selectedRef = useRef<string | null>(null);
  selectedRef.current = selectedId;

  const change = useCallback((apply: (log: Log) => Log) => setLog((current) => (current ? apply(current) : current)), []);
  const showError = useCallback((e: unknown) => setToast({ text: e instanceof Error ? e.message : String(e), kind: "error" }), []);
  const notify = useCallback((text: string) => setToast({ text, kind: "info" }), []);

  // ---- 불러오기 · 저장 ----

  useEffect(() => {
    api.loadLog().then(
      (loaded) => {
        const ready = ops.withDefaults(loaded);
        savedRef.current = loaded;
        setLog(ready);
        setSelectedId(ops.sortEntries(ready.entries)[0]?.id ?? null);
      },
      (e) => setLoadError(String(e)),
    );
  }, []);

  const flush = useCallback(async () => {
    const current = logRef.current;
    if (!current || current === savedRef.current) return;
    await api.saveLog(current);
    savedRef.current = current;
  }, []);

  useEffect(() => {
    if (!log || log === savedRef.current) return;
    const timer = window.setTimeout(() => flush().catch(showError), SAVE_DELAY_MS);
    return () => window.clearTimeout(timer);
  }, [log, flush, showError]);

  useEffect(() => {
    let stop: (() => void) | undefined;
    let cancelled = false;
    api.onClose(() => flush().catch(() => {})).then((unlisten) => (cancelled ? unlisten() : (stop = unlisten)), () => {});
    return () => {
      cancelled = true;
      stop?.();
    };
  }, [flush]);

  useEffect(() => {
    const theme = log?.settings.theme;
    if (theme === "light" || theme === "dark") document.documentElement.dataset.theme = theme;
    else delete document.documentElement.dataset.theme;
  }, [log?.settings.theme]);

  // 알림은 잠시 뒤 사라진다. 되돌리기가 달린 알림도 마찬가지.
  useEffect(() => {
    if (!toast) return;
    const timer = window.setTimeout(() => setToast(null), toast.kind === "error" ? TOAST_MS * 1.5 : TOAST_MS);
    return () => window.clearTimeout(timer);
  }, [toast]);

  // ---- 목록 ----

  const visible = useMemo(
    () => (log ? ops.sortEntries(log.entries.filter((e) => ops.matches(log, e, filters))) : []),
    [log, filters],
  );
  const selected = log?.entries.find((e) => e.id === selectedId) ?? null;
  const compareEntries = useMemo(
    () => compareIds.map((id) => log?.entries.find((e) => e.id === id)).filter((e): e is Entry => !!e),
    [log, compareIds],
  );

  const patchEntry = useCallback((id: string, patch: Partial<Entry>) => change((l) => ops.updateEntry(l, id, patch)), [change]);

  const addEntry = useCallback(() => {
    if (!log) return;
    // 지금 보고 있는 기록(또는 거르기)과 같은 프로젝트 · 종류 · 툴로 시작한다.
    const base = selected;
    const typeId = filters.kind.startsWith("type:") ? filters.kind.slice(5) : base?.typeId;
    const entry = ops.newEntry(log, {
      projectId: filters.projectId && filters.projectId !== "none" ? filters.projectId : base?.projectId ?? "",
      typeId,
      tool: base?.tool ?? "",
      modelPath: base?.modelPath ?? "",
    });
    change((l) => ({ ...l, entries: [...l.entries, entry] }));
    setFilters((f) => ({ ...f, query: "", status: "" }));
    setSelectedId(entry.id);
    setView("edit");
    window.setTimeout(() => document.querySelector<HTMLInputElement>(".editor-title")?.focus(), 30);
  }, [log, selected, filters, change]);

  const duplicate = useCallback((entry: Entry) => {
    const copy = ops.duplicateEntry(entry);
    change((l) => ({ ...l, entries: [...l.entries, copy] }));
    setSelectedId(copy.id);
    setView("edit");
    window.setTimeout(() => document.querySelector<HTMLInputElement>(".editor-title")?.select(), 30);
  }, [change]);

  const remove = useCallback((entry: Entry) => {
    change((l) => ({ ...l, entries: l.entries.filter((e) => e.id !== entry.id) }));
    setCompareIds((ids) => ids.filter((id) => id !== entry.id));
    const index = visible.findIndex((e) => e.id === entry.id);
    setSelectedId(visible[index + 1]?.id ?? visible[index - 1]?.id ?? null);
    setToast({
      text: `"${entry.title || "이름 없는 기록"}" 을(를) 지웠습니다.`,
      kind: "info",
      action: {
        label: "되돌리기",
        run: () => {
          change((l) => ({ ...l, entries: [...l.entries, entry] }));
          setSelectedId(entry.id);
          setToast(null);
        },
      },
    });
  }, [change, visible]);

  const toggleCompare = useCallback((id: string) => {
    setCompareIds((ids) => {
      if (ids.includes(id)) return ids.filter((x) => x !== id);
      if (ids.length >= COMPARE_MAX) {
        notify(`한 번에 ${COMPARE_MAX}건까지 비교할 수 있습니다.`);
        return ids;
      }
      return [...ids, id];
    });
  }, [notify]);

  // ---- 그림 ----

  const addImages = useCallback((entryId: string, files: string[]) => {
    if (files.length === 0) return;
    change((l) => {
      const entry = l.entries.find((e) => e.id === entryId);
      if (!entry) return l;
      const images: Image[] = [...entry.images, ...files.map((file) => ({ file, caption: "" }))];
      return ops.updateEntry(l, entryId, { images });
    });
  }, [change]);

  const importImageFiles = useCallback(async (entryId: string, paths: string[]) => {
    const result = await api.importImages(entryId, paths);
    addImages(entryId, result.files);
    if (result.errors.length) showError(result.errors.join(" / "));
    else if (result.files.length) notify(`그림 ${result.files.length}장을 붙였습니다.`);
  }, [addImages, showError, notify]);

  // Win+Shift+S 로 캡처한 그림을 Ctrl+V 로 붙인다. 글을 쓰는 중에 글자를 붙여 넣는 것은 그대로 둔다.
  useEffect(() => {
    const onPaste = async (e: ClipboardEvent) => {
      const id = selectedRef.current;
      const data = e.clipboardData;
      if (!id || !data) return;
      const inText = (e.target as HTMLElement | null)?.closest("input, textarea");
      if (inText && data.types.includes("text/plain")) return;
      const files = Array.from(data.items).filter((i) => i.kind === "file" && i.type.startsWith("image/")).map((i) => i.getAsFile()).filter((f): f is File => !!f);
      if (files.length === 0) return;
      e.preventDefault();
      try {
        const saved = await Promise.all(files.map((f) => api.savePastedImage(id, f)));
        addImages(id, saved);
        notify("그림을 붙였습니다. 아래 그림 칸에서 설명을 적을 수 있습니다.");
      } catch (err) {
        showError(err);
      }
    };
    window.addEventListener("paste", onPaste);
    return () => window.removeEventListener("paste", onPaste);
  }, [addImages, notify, showError]);

  // 탐색기에서 끌어다 놓은 파일: 그림은 지금 기록에 붙이고, 모델 파일 칸에 놓으면 그 경로를 적는다.
  useEffect(() => {
    let stop: (() => void) | undefined;
    let cancelled = false;
    const onDrop = (drop: FileDrop) => {
      if (drop.type === "leave") return setDropping(false);
      if (drop.type === "over") return setDropping(!!selectedRef.current);
      setDropping(false);
      const id = selectedRef.current;
      if (!id) return notify("먼저 기록을 고르거나 새로 만든 뒤 놓아 주세요.");
      const overModel = document.elementFromPoint(drop.x, drop.y)?.closest("[data-drop='model']");
      const images = drop.paths.filter((p) => IMAGE_EXT.test(p));
      const others = drop.paths.filter((p) => !IMAGE_EXT.test(p));
      if (overModel || (images.length === 0 && others.length === 1)) {
        if (others[0] ?? drop.paths[0]) patchEntry(id, { modelPath: others[0] ?? drop.paths[0] });
        if (images.length === 0) return;
      }
      if (images.length > 0) importImageFiles(id, images).catch(showError);
      else notify("그림 파일(png, jpg 등)만 붙일 수 있습니다.");
    };
    api.onFileDrop(onDrop).then((unlisten) => (cancelled ? unlisten() : (stop = unlisten)), () => {});
    return () => {
      cancelled = true;
      stop?.();
    };
  }, [importImageFiles, patchEntry, notify, showError]);

  // ---- 단축키 ----

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!e.ctrlKey || e.altKey) return;
      const k = e.key.toLowerCase();
      if (k === "n") {
        e.preventDefault();
        addEntry();
      } else if (k === "f") {
        e.preventDefault();
        searchRef.current?.focus();
        searchRef.current?.select();
      } else if (k === "z" && toast?.action && !(e.target as HTMLElement | null)?.closest("input, textarea")) {
        e.preventDefault();
        toast.action.run();
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [addEntry, toast]);

  const exportList = useCallback(async () => {
    if (!log) return;
    if (visible.length === 0) return notify("내보낼 기록이 없습니다.");
    try {
      const path = await api.exportXlsx([ops.listSheet(log, visible)], `해석 목록 ${ops.today()}`);
      notify(`엑셀로 내보냈습니다: ${path}`);
    } catch (e) {
      showError(e);
    }
  }, [log, visible, notify, showError]);

  if (loadError) return <div className="fatal">기록장을 읽지 못했습니다: {loadError}</div>;
  if (!log) return <div className="fatal muted">불러오는 중…</div>;

  const lightboxEntry = lightbox ? log.entries.find((e) => e.id === lightbox.entryId) : undefined;
  const filtered = filters.query || filters.projectId || filters.kind || filters.status;

  return (
    <div className="app">
      <header className="topbar">
        <div className="brand">
          <span className="brand-mark" aria-hidden>
            ⌁
          </span>
          SimLog
        </div>
        <input
          ref={searchRef}
          className="search"
          type="search"
          placeholder="찾기 (Ctrl+F) — 케이스, 조건, 결과, 메모, #태그"
          value={filters.query}
          onChange={(e) => setFilters({ ...filters, query: e.target.value })}
        />
        <select value={filters.projectId} onChange={(e) => setFilters({ ...filters, projectId: e.target.value })} aria-label="프로젝트">
          <option value="">모든 프로젝트</option>
          {log.projects.map((p) => (
            <option key={p.id} value={p.id}>
              {p.name}
            </option>
          ))}
          <option value="none">프로젝트 없음</option>
        </select>
        <select value={filters.kind} onChange={(e) => setFilters({ ...filters, kind: e.target.value })} aria-label="해석 종류">
          <option value="">모든 해석</option>
          {PHYSICS.filter((p) => log.types.some((t) => t.physics === p.id)).map((p) => (
            <optgroup key={p.id} label={p.label}>
              <option value={`physics:${p.id}`}>{p.label} 전체</option>
              {log.types
                .filter((t) => t.physics === p.id)
                .map((t) => (
                  <option key={t.id} value={`type:${t.id}`}>
                    {t.name}
                  </option>
                ))}
            </optgroup>
          ))}
        </select>
        <select value={filters.status} onChange={(e) => setFilters({ ...filters, status: e.target.value })} aria-label="상태">
          <option value="">모든 상태</option>
          {STATUSES.map((s) => (
            <option key={s.id} value={s.id}>
              {s.label}
            </option>
          ))}
        </select>
        {filtered && (
          <button className="ghost small" onClick={() => setFilters(ops.NO_FILTERS)}>
            거르기 풀기
          </button>
        )}
        <div className="spacer" />
        <button className={view === "compare" ? "active" : ""} disabled={compareIds.length < 1} onClick={() => setView(view === "compare" ? "edit" : "compare")} title="목록의 체크 칸으로 고른 케이스를 나란히 봅니다">
          비교{compareIds.length ? ` ${compareIds.length}` : ""}
        </button>
        <button onClick={exportList} title="지금 목록에 보이는 기록을 엑셀로">
          엑셀
        </button>
        <button className="primary" onClick={addEntry} title="Ctrl+N">
          + 새 해석
        </button>
        <button className="icon" onClick={() => setSettingsTab("types")} title="설정" aria-label="설정">
          ⚙
        </button>
      </header>

      <main className="body">
        <EntryList
          log={log}
          entries={visible}
          total={log.entries.length}
          selectedId={view === "edit" ? selectedId : null}
          compareIds={compareIds}
          onSelect={(id) => {
            setSelectedId(id);
            setView("edit");
          }}
          onToggleCompare={toggleCompare}
          onClearCompare={() => setCompareIds([])}
          onNew={addEntry}
        />
        <section className="detail">
          {view === "compare" ? (
            <Compare
              log={log}
              entries={compareEntries}
              onOpen={(id) => {
                setSelectedId(id);
                setView("edit");
              }}
              onRemove={toggleCompare}
              onReorder={setCompareIds}
              onImage={(entryId, index) => setLightbox({ entryId, index })}
              onExport={async () => {
                try {
                  notify(`엑셀로 내보냈습니다: ${await api.exportXlsx([ops.compareSheet(log, compareEntries)], `케이스 비교 ${ops.today()}`)}`);
                } catch (e) {
                  showError(e);
                }
              }}
              onClose={() => setView("edit")}
            />
          ) : selected ? (
            <EntryEditor
              key={selected.id}
              log={log}
              entry={selected}
              inCompare={compareIds.includes(selected.id)}
              onPatch={(patch) => patchEntry(selected.id, patch)}
              onChangeLog={change}
              onDuplicate={() => duplicate(selected)}
              onDelete={() => remove(selected)}
              onToggleCompare={() => toggleCompare(selected.id)}
              onImage={(index) => setLightbox({ entryId: selected.id, index })}
              onPatchWithUndo={(patch, message) => {
                // 바꾸기 전 값을 기억해 두었다가 되돌린다.
                const before = Object.fromEntries(Object.keys(patch).map((k) => [k, selected[k as keyof Entry]])) as Partial<Entry>;
                patchEntry(selected.id, patch);
                setToast({
                  text: message,
                  kind: "info",
                  action: { label: "되돌리기", run: () => { patchEntry(selected.id, before); setToast(null); } },
                });
              }}
              onOpenSettings={() => setSettingsTab("folders")}
              onPickImages={async () => {
                try {
                  await importImageFiles(selected.id, await api.pickImages());
                } catch (e) {
                  showError(e);
                }
              }}
              onError={showError}
            />
          ) : (
            <div className="empty-detail">
              <p>왼쪽에서 기록을 고르거나 새 해석을 기록하세요.</p>
              <button className="primary" onClick={addEntry}>
                + 새 해석 (Ctrl+N)
              </button>
            </div>
          )}
        </section>
      </main>

      {dropping && (
        <div className="drop-overlay">
          <div>
            그림은 <b>지금 기록</b>에 붙이고, 모델 파일은 <b>모델 파일 칸</b>에 놓으세요
          </div>
        </div>
      )}

      {lightbox && lightboxEntry && lightboxEntry.images.length > 0 && (
        <Lightbox
          entry={lightboxEntry}
          index={Math.min(lightbox.index, lightboxEntry.images.length - 1)}
          onIndex={(index) => setLightbox({ ...lightbox, index })}
          onCaption={(index, caption) =>
            patchEntry(lightboxEntry.id, { images: lightboxEntry.images.map((img, i) => (i === index ? { ...img, caption } : img)) })
          }
          onError={showError}
          onClose={() => setLightbox(null)}
        />
      )}

      {settingsTab && (
        <SettingsPanel
          log={log}
          initialTab={settingsTab}
          onChange={change}
          onReplace={(next) => {
            const ready = ops.withDefaults(next);
            savedRef.current = next;
            setLog(ready);
            setSelectedId(ops.sortEntries(ready.entries)[0]?.id ?? null);
            setCompareIds([]);
          }}
          onError={showError}
          onNotify={notify}
          onClose={() => setSettingsTab(null)}
        />
      )}

      {toast && (
        <div className={`toast ${toast.kind}`} role="status">
          <span>{toast.text}</span>
          {toast.action && <button onClick={toast.action.run}>{toast.action.label}</button>}
          <button className="toast-close" onClick={() => setToast(null)} aria-label="닫기">
            ×
          </button>
        </div>
      )}
    </div>
  );
}
