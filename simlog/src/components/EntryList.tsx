import { api } from "../api";
import { physicsLabel, statusLabel } from "../defaults";
import { findProject, findType, resultSummary } from "../log";
import type { Entry, Log } from "../types";

interface Props {
  log: Log;
  entries: Entry[];
  total: number;
  selectedId: string | null;
  compareIds: string[];
  onSelect(id: string): void;
  onToggleCompare(id: string): void;
  onClearCompare(): void;
  onNew(): void;
}

export function EntryList({ log, entries, total, selectedId, compareIds, onSelect, onToggleCompare, onClearCompare, onNew }: Props) {
  return (
    <aside className="list">
      <div className="list-head">
        <span>
          기록 <b>{entries.length}</b>건{entries.length !== total && <span className="muted"> / 전체 {total}</span>}
        </span>
        {compareIds.length > 0 && (
          <button className="link small" onClick={onClearCompare}>
            비교 선택 {compareIds.length}건 비우기
          </button>
        )}
      </div>
      <div className="list-scroll">
        {entries.length === 0 && (
          <div className="list-empty">
            {total === 0 ? (
              <>
                <p>아직 기록이 없습니다.</p>
                <button className="primary" onClick={onNew}>
                  + 첫 해석 기록하기
                </button>
              </>
            ) : (
              <p>조건에 맞는 기록이 없습니다.</p>
            )}
          </div>
        )}
        {entries.map((e) => {
          const type = findType(log, e.typeId);
          const project = findProject(log, e.projectId);
          const summary = resultSummary(e);
          const thumb = e.images[0];
          const checked = compareIds.includes(e.id);
          return (
            <div
              key={e.id}
              className={`item${e.id === selectedId ? " selected" : ""}`}
              onClick={() => onSelect(e.id)}
              onKeyDown={(k) => k.key === "Enter" && onSelect(e.id)}
              tabIndex={0}
              role="button"
            >
              <label className="item-check" title="비교할 케이스로 고르기" onClick={(ev) => ev.stopPropagation()}>
                <input type="checkbox" checked={checked} onChange={() => onToggleCompare(e.id)} />
                {checked && <span className="item-order">{compareIds.indexOf(e.id) + 1}</span>}
              </label>
              <div className="item-main">
                <div className="item-title">
                  <span className={`status-dot ${e.status}`} title={statusLabel(e.status)} />
                  <span className="ellipsis">{e.title || <span className="muted">이름 없는 기록</span>}</span>
                </div>
                <div className="item-meta">
                  <span>{e.date.slice(2).replace(/-/g, ".")}</span>
                  {type && <span className={`physics-badge ${type.physics}`}>{physicsLabel(type.physics)}</span>}
                  {type && <span className="ellipsis">{type.name}</span>}
                  {project && <span className={`project-chip ${project.color}`}>{project.name}</span>}
                </div>
                {summary.length > 0 && <div className="item-results ellipsis">{summary.join(" · ")}</div>}
              </div>
              {thumb && (
                <div className="item-thumb">
                  <img src={api.imageUrl(thumb.file)} alt="" loading="lazy" />
                  {e.images.length > 1 && <span>+{e.images.length - 1}</span>}
                </div>
              )}
            </div>
          );
        })}
      </div>
    </aside>
  );
}
