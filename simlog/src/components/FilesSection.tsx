import { useState } from "react";
import { api } from "../api";
import { fileName, formatSize } from "../log";
import type { Attachment, Entry, Log, SearchResult } from "../types";

interface Props {
  log: Log;
  entry: Entry;
  onPatch(patch: Partial<Entry>): void;
  onPatchWithUndo(patch: Partial<Entry>, message: string): void;
  onError(e: unknown): void;
  onOpenSettings(): void;
}

/** 모델 파일 경로에서 이름만 (확장자 빼고) — 찾기 칸의 처음 값으로 쓴다. */
const stemOf = (path: string) => fileName(path.trim()).replace(/\.[^.]*$/, "");

/**
 * 해석 파일 가져오기: 파일 이름을 입력하면 설정한 해석 폴더들에서 찾아 보여 주고,
 * 고른 파일을 이 기록의 보관 폴더로 복사해 붙인다.
 */
export function FilesSection({ log, entry, onPatch, onPatchWithUndo, onError, onOpenSettings }: Props) {
  const [query, setQuery] = useState(() => (entry.files.length === 0 ? stemOf(entry.modelPath) : ""));
  const [result, setResult] = useState<SearchResult | null>(null);
  const [busy, setBusy] = useState(false);
  const dirs = log.settings.sourceDirs.filter((d) => d.trim());

  const search = async () => {
    if (!query.trim()) return;
    setBusy(true);
    try {
      setResult(await api.searchFiles(dirs, query));
    } catch (e) {
      onError(e);
    } finally {
      setBusy(false);
    }
  };

  const attach = async (sources: string[]) => {
    setBusy(true);
    const added: Attachment[] = [];
    try {
      for (const source of sources) added.push(await api.attachFile(entry.id, source));
    } catch (e) {
      onError(e);
    } finally {
      setBusy(false);
      if (added.length) {
        onPatch({ files: [...entry.files, ...added] });
        setResult(null);
      }
    }
  };

  /** 원본에서 다시 복사해 이 파일을 새 내용으로 바꾼다 (예전 복사본은 시작할 때 휴지통으로 간다). */
  const refresh = async (index: number) => {
    const old = entry.files[index];
    try {
      const fresh = await api.attachFile(entry.id, old.source);
      onPatchWithUndo({ files: entry.files.map((f, i) => (i === index ? fresh : f)) }, `${fileName(old.source)} 을(를) 원본에서 다시 복사했습니다.`);
    } catch (e) {
      onError(e);
    }
  };

  const attached = new Set(entry.files.map((f) => f.source.toLowerCase()));
  const candidates = result?.files ?? [];
  const fresh = candidates.filter((f) => !attached.has(f.path.toLowerCase()));

  return (
    <div className="block files">
      <div className="section-title">
        해석 파일 <span className="muted small">이름으로 찾아 이 기록의 보관 폴더에 복사해 둡니다. 원본은 그대로입니다.</span>
      </div>

      {dirs.length === 0 ? (
        <div className="files-setup">
          <span>해석 파일을 찾을 폴더가 아직 없습니다.</span>
          <button className="small primary" onClick={onOpenSettings}>
            폴더 지정하기
          </button>
        </div>
      ) : (
        <div className="files-search">
          <input
            value={query}
            placeholder="파일 이름 — motor_a, motor_a.mn, *_3000rpm*"
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={(e) => e.key === "Enter" && search()}
          />
          <button className="small" disabled={busy || !query.trim()} onClick={search}>
            {busy ? "찾는 중…" : "찾기"}
          </button>
          <span className="muted small ellipsis" title={dirs.join("\n")}>
            찾는 곳: {dirs.length === 1 ? dirs[0] : `${dirs[0]} 외 ${dirs.length - 1}곳`}
          </span>
        </div>
      )}

      {result && (
        <div className="found">
          {result.missingDirs.length > 0 && <p className="warn small">찾을 수 없는 폴더: {result.missingDirs.join(", ")}</p>}
          {candidates.length === 0 ? (
            <p className="muted small">"{query}" 와(과) 맞는 파일이 없습니다.</p>
          ) : (
            <>
              <div className="found-head">
                <span className="small">
                  {result.partial ? `이름이 꼭 맞는 파일이 없어 "${query}" 이(가) 들어간 파일을 보여 줍니다.` : `${candidates.length}개 찾음`}
                  {result.truncated && " (폴더가 커서 일부만 찾았습니다)"}
                </span>
                {fresh.length > 1 && !result.partial && (
                  <button className="small" disabled={busy} onClick={() => attach(fresh.map((f) => f.path))}>
                    모두 가져오기 ({fresh.length})
                  </button>
                )}
                <button className="link small" onClick={() => setResult(null)}>
                  닫기
                </button>
              </div>
              {candidates.map((f) => {
                const done = attached.has(f.path.toLowerCase());
                return (
                  <div key={f.path} className="found-row">
                    <div className="found-name">
                      <b>{f.name}</b>
                      <span className="muted small ellipsis" title={f.folder}>
                        {f.folder}
                      </span>
                    </div>
                    <span className="muted small">{formatSize(f.size)}</span>
                    <span className="muted small">{f.modified}</span>
                    <button className="small" disabled={busy || done} onClick={() => attach([f.path])}>
                      {done ? "붙어 있음" : "가져오기"}
                    </button>
                  </div>
                );
              })}
            </>
          )}
        </div>
      )}

      {entry.files.length > 0 && (
        <div className="attached">
          {entry.files.map((f, i) => (
            <div key={f.file} className="attached-row">
              <span className="file-icon" aria-hidden>
                ▤
              </span>
              <div className="found-name">
                <b>{fileName(f.file)}</b>
                <span className="muted small ellipsis" title={f.source}>
                  원본 {f.source} · 원본 수정 {f.modified} · 복사 {f.copiedAt}
                </span>
              </div>
              <span className="muted small">{formatSize(f.size)}</span>
              <button className="small" onClick={() => api.openPath(f.file).catch(onError)} title="보관해 둔 복사본을 해석 툴로 열기">
                열기
              </button>
              <button className="small" onClick={() => api.revealPath(f.file).catch(onError)} title="보관 폴더에서 보기">
                폴더
              </button>
              <button className="small" onClick={() => refresh(i)} title="원본에서 다시 복사해 최신 내용으로 바꾸기">
                다시 복사
              </button>
              <button
                className="icon tiny"
                aria-label="파일 빼기"
                title="이 기록에서 빼기"
                onClick={() => onPatchWithUndo({ files: entry.files.filter((_, j) => j !== i) }, `${fileName(f.file)} 을(를) 뺐습니다.`)}
              >
                ×
              </button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
