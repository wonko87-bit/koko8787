import { useState } from "react";
import { api } from "../api";
import { PHYSICS, PROJECT_COLORS, STATUSES } from "../defaults";
import { applyTemplate, findType, newId } from "../log";
import type { Entry, Log } from "../types";
import { FilesSection } from "./FilesSection";
import { ValueTable } from "./ValueTable";

interface Props {
  log: Log;
  entry: Entry;
  inCompare: boolean;
  onPatch(patch: Partial<Entry>): void;
  /** 바꾸고 나서 잠시 되돌릴 수 있게 알린다 (빼기 · 다시 복사) */
  onPatchWithUndo(patch: Partial<Entry>, message: string): void;
  onChangeLog(apply: (log: Log) => Log): void;
  onDuplicate(): void;
  onDelete(): void;
  onToggleCompare(): void;
  onImage(index: number): void;
  onPickImages(): void;
  onOpenSettings(): void;
  onError(e: unknown): void;
}

const NEW_PROJECT = "__new";

export function EntryEditor(props: Props) {
  const { log, entry, inCompare, onPatch, onPatchWithUndo, onChangeLog, onDuplicate, onDelete, onToggleCompare, onImage, onPickImages, onOpenSettings, onError } = props;
  const [newProject, setNewProject] = useState<string | null>(null);
  const [tagDraft, setTagDraft] = useState("");

  const changeType = (typeId: string) => {
    const type = findType(log, typeId);
    if (!type) return;
    onPatch({ typeId, conditions: applyTemplate(entry.conditions, type.conditions), results: applyTemplate(entry.results, type.results) });
  };

  const addProject = () => {
    const name = newProject?.trim();
    if (!name) return setNewProject(null);
    const existing = log.projects.find((p) => p.name === name);
    const id = existing?.id ?? newId();
    if (!existing) {
      const color = PROJECT_COLORS[log.projects.length % PROJECT_COLORS.length];
      onChangeLog((l) => ({ ...l, projects: [...l.projects, { id, name, color }] }));
    }
    onPatch({ projectId: id });
    setNewProject(null);
  };

  const addTags = (text: string) => {
    const tags = text.split(/[,#\s]+/).map((t) => t.trim()).filter((t) => t && !entry.tags.includes(t));
    if (tags.length) onPatch({ tags: [...entry.tags, ...tags] });
    setTagDraft("");
  };

  const open = (path: string) => api.openPath(path).catch(onError);
  const reveal = (path: string) => api.revealPath(path).catch(onError);

  return (
    <div className="editor">
      <input className="editor-title" value={entry.title} placeholder="케이스 이름 (예: 정격 부하 3000rpm, 절연 거리 3mm)" onChange={(e) => onPatch({ title: e.target.value })} />

      <div className="meta-grid">
        <label>
          <span>날짜</span>
          <input type="date" value={entry.date} onChange={(e) => e.target.value && onPatch({ date: e.target.value })} />
        </label>
        <label>
          <span>프로젝트</span>
          {newProject === null ? (
            <select value={entry.projectId} onChange={(e) => (e.target.value === NEW_PROJECT ? setNewProject("") : onPatch({ projectId: e.target.value }))}>
              <option value="">(없음)</option>
              {log.projects.map((p) => (
                <option key={p.id} value={p.id}>
                  {p.name}
                </option>
              ))}
              <option value={NEW_PROJECT}>+ 새 프로젝트…</option>
            </select>
          ) : (
            <span className="inline-new">
              <input
                autoFocus
                value={newProject}
                placeholder="새 프로젝트 이름"
                onChange={(e) => setNewProject(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === "Enter") addProject();
                  if (e.key === "Escape") setNewProject(null);
                }}
              />
              <button className="small" onClick={addProject}>
                추가
              </button>
            </span>
          )}
        </label>
        <label>
          <span>해석 종류</span>
          <select value={entry.typeId} onChange={(e) => changeType(e.target.value)}>
            {!findType(log, entry.typeId) && <option value={entry.typeId}>(지워진 종류)</option>}
            {PHYSICS.filter((p) => log.types.some((t) => t.physics === p.id)).map((p) => (
              <optgroup key={p.id} label={p.label}>
                {log.types
                  .filter((t) => t.physics === p.id)
                  .map((t) => (
                    <option key={t.id} value={t.id}>
                      {t.name}
                    </option>
                  ))}
              </optgroup>
            ))}
          </select>
        </label>
        <label>
          <span>해석 툴</span>
          <input list="simlog-tools" value={entry.tool} placeholder="툴 이름" onChange={(e) => onPatch({ tool: e.target.value })} />
          <datalist id="simlog-tools">
            {log.settings.tools.map((t) => (
              <option key={t} value={t} />
            ))}
          </datalist>
        </label>
        <div className="meta-status">
          <span>상태</span>
          <div className="segmented">
            {STATUSES.map((s) => (
              <button key={s.id} className={`${s.id}${entry.status === s.id ? " on" : ""}`} onClick={() => onPatch({ status: s.id })}>
                {s.label}
              </button>
            ))}
          </div>
        </div>
      </div>

      <div className="model-row" data-drop="model">
        <span>모델 파일</span>
        <input value={entry.modelPath} placeholder="해석 모델 파일 경로 — 탐색기에서 끌어다 놓아도 됩니다" onChange={(e) => onPatch({ modelPath: e.target.value })} />
        <button
          className="small"
          onClick={async () => {
            try {
              const path = await api.pickModelFile();
              if (path) onPatch({ modelPath: path });
            } catch (e) {
              onError(e);
            }
          }}
        >
          찾기
        </button>
        <button className="small" disabled={!entry.modelPath.trim()} onClick={() => open(entry.modelPath)} title="해석 툴로 열기">
          열기
        </button>
        <button className="small" disabled={!entry.modelPath.trim()} onClick={() => reveal(entry.modelPath)} title="탐색기에서 보기">
          폴더
        </button>
      </div>

      <FilesSection log={log} entry={entry} onPatch={onPatch} onPatchWithUndo={onPatchWithUndo} onError={onError} onOpenSettings={onOpenSettings} />

      <div className="tables">
        <ValueTable title="조건" hint="바꾼 변수 · 입력 조건" values={entry.conditions} onChange={(conditions) => onPatch({ conditions })} />
        <ValueTable title="결과" hint="값을 적고 Enter 로 다음 줄" values={entry.results} onChange={(results) => onPatch({ results })} />
      </div>

      <div className="two-col">
        <label className="block">
          <span className="section-title">메시 · 솔버 설정</span>
          <textarea rows={3} value={entry.setup} placeholder="메시 크기, 세분화 영역, 솔버 · 수렴 조건, 시간 간격 …" onChange={(e) => onPatch({ setup: e.target.value })} />
        </label>
        <label className="block">
          <span className="section-title">해석 시간</span>
          <input value={entry.runtime} placeholder="예: 1시간 20분" onChange={(e) => onPatch({ runtime: e.target.value })} />
          <span className="section-title tags-title">태그</span>
          <div className="tags">
            {entry.tags.map((t) => (
              <span key={t} className="tag">
                #{t}
                <button aria-label={`${t} 태그 지우기`} onClick={() => onPatch({ tags: entry.tags.filter((x) => x !== t) })}>
                  ×
                </button>
              </span>
            ))}
            <input
              value={tagDraft}
              placeholder={entry.tags.length ? "" : "태그 입력 후 Enter"}
              onChange={(e) => (/[,\s]$/.test(e.target.value) ? addTags(e.target.value) : setTagDraft(e.target.value))}
              onKeyDown={(e) => {
                if (e.key === "Enter") addTags(tagDraft);
                if (e.key === "Backspace" && !tagDraft && entry.tags.length) onPatch({ tags: entry.tags.slice(0, -1) });
              }}
              onBlur={() => tagDraft && addTags(tagDraft)}
            />
          </div>
        </label>
      </div>

      <label className="block">
        <span className="section-title">메모 · 결론</span>
        <textarea rows={4} value={entry.memo} placeholder="결과 해석, 문제점, 다음에 바꿔 볼 것 …" onChange={(e) => onPatch({ memo: e.target.value })} />
      </label>

      <div className="block">
        <div className="section-title">
          그림 <span className="muted small">Win+Shift+S 로 캡처한 뒤 Ctrl+V · 그림 파일을 창에 끌어다 놓기</span>
        </div>
        <div className="gallery">
          {entry.images.map((img, i) => (
            <figure key={img.file} className="shot">
              <button className="shot-img" onClick={() => onImage(i)} title="크게 보기">
                <img src={api.imageUrl(img.file)} alt={img.caption || `그림 ${i + 1}`} loading="lazy" />
              </button>
              <input
                className="shot-caption"
                value={img.caption}
                placeholder="설명"
                onChange={(e) => onPatch({ images: entry.images.map((x, j) => (j === i ? { ...x, caption: e.target.value } : x)) })}
              />
              <button className="shot-remove icon tiny" title="그림 빼기" aria-label="그림 빼기" onClick={() => onPatchWithUndo({ images: entry.images.filter((_, j) => j !== i) }, "그림을 뺐습니다.")}>
                ×
              </button>
            </figure>
          ))}
          <button className="shot-add" onClick={onPickImages}>
            <span>＋</span>
            그림 파일 추가
          </button>
        </div>
      </div>

      <div className="editor-foot">
        <button onClick={onDuplicate} title="조건 · 설정은 그대로 두고 결과만 비운 새 케이스">
          복제해서 새 케이스
        </button>
        <button className={inCompare ? "active" : ""} onClick={onToggleCompare}>
          {inCompare ? "비교에서 빼기" : "비교에 넣기"}
        </button>
        <div className="spacer" />
        <span className="muted small">
          만든 때 {entry.createdAt.slice(0, 10)} · 고친 때 {new Date(entry.updatedAt).toLocaleString("ko-KR", { dateStyle: "short", timeStyle: "short" })}
        </span>
        <button className="danger" onClick={onDelete}>
          삭제
        </button>
      </div>
    </div>
  );
}
