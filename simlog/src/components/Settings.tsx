import { useEffect, useState } from "react";
import { api } from "../api";
import { DEFAULT_TYPES, PHYSICS, PROJECT_COLORS } from "../defaults";
import { newId } from "../log";
import type { AnalysisType, Field, Log, Physics } from "../types";

export type SettingsTab = "types" | "projects" | "folders" | "tools" | "general";

interface Props {
  log: Log;
  initialTab?: SettingsTab;
  onChange(apply: (log: Log) => Log): void;
  /** 백업을 가져와 기록장을 통째로 바꿨을 때 */
  onReplace(log: Log): void;
  onError(e: unknown): void;
  onNotify(text: string): void;
  onClose(): void;
}

const TABS: { id: SettingsTab; label: string }[] = [
  { id: "types", label: "해석 종류" },
  { id: "projects", label: "프로젝트" },
  { id: "folders", label: "해석 파일 폴더" },
  { id: "tools", label: "해석 툴" },
  { id: "general", label: "일반 · 백업" },
];

const COLOR_NAMES: Record<string, string> = { blue: "파랑", teal: "청록", green: "초록", amber: "주황", red: "빨강", purple: "보라", gray: "회색" };

export function SettingsPanel({ log, initialTab = "types", onChange, onReplace, onError, onNotify, onClose }: Props) {
  const [tab, setTab] = useState<SettingsTab>(initialTab);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => e.key === "Escape" && onClose();
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose]);

  return (
    <div className="modal-backdrop" onMouseDown={(e) => e.target === e.currentTarget && onClose()}>
      <div className="modal settings" role="dialog" aria-label="설정">
        <div className="modal-head">
          <h2>설정</h2>
          <div className="tabs">
            {TABS.map((t) => (
              <button key={t.id} className={tab === t.id ? "on" : ""} onClick={() => setTab(t.id)}>
                {t.label}
              </button>
            ))}
          </div>
          <button className="icon" onClick={onClose} aria-label="닫기">
            ×
          </button>
        </div>
        <div className="modal-body">
          {tab === "types" && <TypesTab log={log} onChange={onChange} onNotify={onNotify} />}
          {tab === "projects" && <ProjectsTab log={log} onChange={onChange} onNotify={onNotify} />}
          {tab === "folders" && <FoldersTab log={log} onChange={onChange} onError={onError} />}
          {tab === "tools" && <ToolsTab log={log} onChange={onChange} />}
          {tab === "general" && <GeneralTab log={log} onChange={onChange} onReplace={onReplace} onError={onError} onNotify={onNotify} />}
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------

function TypesTab({ log, onChange, onNotify }: Pick<Props, "log" | "onChange" | "onNotify">) {
  const [selectedId, setSelectedId] = useState(log.types[0]?.id ?? "");
  const type = log.types.find((t) => t.id === selectedId) ?? log.types[0];
  const used = (id: string) => log.entries.filter((e) => e.typeId === id).length;

  const patch = (p: Partial<AnalysisType>) => onChange((l) => ({ ...l, types: l.types.map((t) => (t.id === type.id ? { ...t, ...p } : t)) }));
  const add = (physics: Physics) => {
    const t: AnalysisType = { id: newId(), name: "새 해석 종류", physics, conditions: [], results: [] };
    onChange((l) => ({ ...l, types: [...l.types, t] }));
    setSelectedId(t.id);
  };
  const remove = () => {
    const count = used(type.id);
    if (count > 0) return onNotify(`이 종류로 남긴 기록이 ${count}건 있어 지울 수 없습니다. 이름을 바꿔 쓰세요.`);
    if (log.types.length <= 1) return onNotify("해석 종류는 하나 이상 있어야 합니다.");
    onChange((l) => ({ ...l, types: l.types.filter((t) => t.id !== type.id) }));
    setSelectedId(log.types.find((t) => t.id !== type.id)?.id ?? "");
  };
  const restoreDefaults = () => {
    const missing = DEFAULT_TYPES.filter((d) => !log.types.some((t) => t.id === d.id || t.name === d.name));
    if (missing.length === 0) return onNotify("기본 해석 종류가 모두 있습니다.");
    onChange((l) => ({ ...l, types: [...l.types, ...missing] }));
    onNotify(`기본 해석 종류 ${missing.length}개를 되살렸습니다.`);
  };

  return (
    <div className="types-tab">
      <div className="types-list">
        {PHYSICS.map((p) => (
          <div key={p.id} className="types-group">
            <div className="types-group-head">
              <span className={`physics-badge ${p.id}`}>{p.label}</span>
              <button className="link small" onClick={() => add(p.id)}>
                + 추가
              </button>
            </div>
            {log.types
              .filter((t) => t.physics === p.id)
              .map((t) => (
                <button key={t.id} className={`types-item${t.id === type?.id ? " on" : ""}`} onClick={() => setSelectedId(t.id)}>
                  <span className="ellipsis">{t.name || "(이름 없음)"}</span>
                  <span className="muted small">{used(t.id) || ""}</span>
                </button>
              ))}
          </div>
        ))}
        <button className="link small" onClick={restoreDefaults}>
          기본 해석 종류 되살리기
        </button>
      </div>
      {type && (
        <div className="types-edit">
          <p className="muted small">새 기록에서 이 종류를 고르면 아래 항목이 조건 · 결과 칸에 미리 들어갑니다. 이미 남긴 기록은 바뀌지 않습니다.</p>
          <div className="row">
            <label className="grow">
              <span>이름</span>
              <input value={type.name} onChange={(e) => patch({ name: e.target.value })} />
            </label>
            <label>
              <span>물리</span>
              <select value={type.physics} onChange={(e) => patch({ physics: e.target.value as Physics })}>
                {PHYSICS.map((p) => (
                  <option key={p.id} value={p.id}>
                    {p.label}
                  </option>
                ))}
              </select>
            </label>
          </div>
          <div className="two-col">
            <FieldList title="조건 항목" fields={type.conditions} onChange={(conditions) => patch({ conditions })} />
            <FieldList title="결과 항목" fields={type.results} onChange={(results) => patch({ results })} />
          </div>
          <div className="row end">
            <button className="danger" onClick={remove}>
              이 해석 종류 지우기
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

function FieldList({ title, fields, onChange }: { title: string; fields: Field[]; onChange(fields: Field[]): void }) {
  const set = (i: number, p: Partial<Field>) => onChange(fields.map((f, j) => (j === i ? { ...f, ...p } : f)));
  const move = (i: number, by: number) => {
    const j = i + by;
    if (j < 0 || j >= fields.length) return;
    const next = [...fields];
    [next[i], next[j]] = [next[j], next[i]];
    onChange(next);
  };
  return (
    <div className="field-list">
      <div className="section-title">{title}</div>
      {fields.map((f, i) => (
        <div key={i} className="field-row">
          <input value={f.name} placeholder="항목 이름" onChange={(e) => set(i, { name: e.target.value })} />
          <input className="unit" value={f.unit} placeholder="단위" onChange={(e) => set(i, { unit: e.target.value })} />
          <button className="icon tiny" onClick={() => move(i, -1)} aria-label="위로" disabled={i === 0}>
            ↑
          </button>
          <button className="icon tiny" onClick={() => move(i, 1)} aria-label="아래로" disabled={i === fields.length - 1}>
            ↓
          </button>
          <button className="icon tiny" onClick={() => onChange(fields.filter((_, j) => j !== i))} aria-label="지우기">
            ×
          </button>
        </div>
      ))}
      <button className="link small" onClick={() => onChange([...fields, { name: "", unit: "" }])}>
        + 항목 추가
      </button>
    </div>
  );
}

// ---------------------------------------------------------------------------

function ProjectsTab({ log, onChange, onNotify }: Pick<Props, "log" | "onChange" | "onNotify">) {
  const used = (id: string) => log.entries.filter((e) => e.projectId === id).length;
  const patch = (id: string, p: object) => onChange((l) => ({ ...l, projects: l.projects.map((x) => (x.id === id ? { ...x, ...p } : x)) }));
  return (
    <div className="simple-list">
      <p className="muted small">프로젝트는 기록 화면에서 "+ 새 프로젝트…" 로도 만들 수 있습니다. 이름을 바꾸면 그 프로젝트의 기록에 모두 반영됩니다.</p>
      {log.projects.length === 0 && <p className="muted">아직 프로젝트가 없습니다.</p>}
      {log.projects.map((p) => (
        <div key={p.id} className="simple-row">
          <select className={`color-select ${p.color}`} value={p.color} onChange={(e) => patch(p.id, { color: e.target.value })} aria-label="색">
            {PROJECT_COLORS.map((c) => (
              <option key={c} value={c}>
                {COLOR_NAMES[c]}
              </option>
            ))}
          </select>
          <input className="grow" value={p.name} onChange={(e) => patch(p.id, { name: e.target.value })} />
          <span className="muted small">기록 {used(p.id)}건</span>
          <button
            className="icon tiny"
            aria-label="지우기"
            onClick={() =>
              used(p.id) > 0
                ? onNotify(`이 프로젝트의 기록이 ${used(p.id)}건 있어 지울 수 없습니다.`)
                : onChange((l) => ({ ...l, projects: l.projects.filter((x) => x.id !== p.id) }))
            }
          >
            ×
          </button>
        </div>
      ))}
      <button
        className="link small"
        onClick={() => onChange((l) => ({ ...l, projects: [...l.projects, { id: newId(), name: "새 프로젝트", color: PROJECT_COLORS[l.projects.length % PROJECT_COLORS.length] }] }))}
      >
        + 프로젝트 추가
      </button>
    </div>
  );
}

function FoldersTab({ log, onChange, onError }: Pick<Props, "log" | "onChange" | "onError">) {
  const dirs = log.settings.sourceDirs;
  const setDirs = (sourceDirs: string[]) => onChange((l) => ({ ...l, settings: { ...l.settings, sourceDirs } }));
  const pick = async (index?: number) => {
    try {
      const dir = await api.pickFolder();
      if (!dir) return;
      if (index === undefined) {
        if (!dirs.includes(dir)) setDirs([...dirs, dir]);
      } else setDirs(dirs.map((d, i) => (i === index ? dir : d)));
    } catch (e) {
      onError(e);
    }
  };
  return (
    <div className="simple-list">
      <p className="muted small">
        기록 화면의 <b>해석 파일</b> 칸에서 파일 이름을 입력하면 이 폴더들을 <b>하위 폴더까지</b> 찾아봅니다. 고른 파일은
        <code> 문서\SimLog\files\</code> 아래 그 기록의 폴더로 복사되고, 원본은 그대로 둡니다. 한 파일에 20 MB 까지 복사합니다.
      </p>
      {dirs.map((d, i) => (
        <div key={i} className="simple-row">
          <input className="grow" value={d} placeholder="D:\해석" onChange={(e) => setDirs(dirs.map((x, j) => (j === i ? e.target.value : x)))} />
          <button className="small" onClick={() => pick(i)}>
            바꾸기
          </button>
          <button className="icon tiny" aria-label="빼기" onClick={() => setDirs(dirs.filter((_, j) => j !== i))}>
            ×
          </button>
        </div>
      ))}
      <div className="row">
        <button className="primary small" onClick={() => pick()}>
          + 폴더 추가
        </button>
        <button className="small" onClick={() => api.openFolder("files").catch(onError)}>
          보관 폴더 열기
        </button>
      </div>
    </div>
  );
}

function ToolsTab({ log, onChange }: Pick<Props, "log" | "onChange">) {
  const tools = log.settings.tools;
  const setTools = (next: string[]) => onChange((l) => ({ ...l, settings: { ...l.settings, tools: next } }));
  return (
    <div className="simple-list">
      <p className="muted small">기록 화면의 "해석 툴" 칸에서 고를 수 있는 목록입니다. 목록에 없는 이름도 직접 적을 수 있습니다.</p>
      {tools.map((t, i) => (
        <div key={i} className="simple-row">
          <input className="grow" value={t} onChange={(e) => setTools(tools.map((x, j) => (j === i ? e.target.value : x)))} />
          <button className="icon tiny" aria-label="지우기" onClick={() => setTools(tools.filter((_, j) => j !== i))}>
            ×
          </button>
        </div>
      ))}
      <button className="link small" onClick={() => setTools([...tools, ""])}>
        + 툴 추가
      </button>
    </div>
  );
}

function GeneralTab({ log, onChange, onReplace, onError, onNotify }: Omit<Props, "onClose" | "initialTab">) {
  const [version, setVersion] = useState("");
  const [dataDir, setDataDir] = useState("");
  const [confirmImport, setConfirmImport] = useState(false);
  useEffect(() => {
    api.version().then(setVersion, () => {});
    api.dataDir().then(setDataDir, () => {});
  }, []);
  const images = log.entries.reduce((n, e) => n + e.images.length, 0);
  const files = log.entries.reduce((n, e) => n + e.files.length, 0);

  return (
    <div className="general">
      <div className="row">
        <span className="label">화면</span>
        <div className="segmented">
          {(["system", "light", "dark"] as const).map((t) => (
            <button key={t} className={log.settings.theme === t ? "on" : ""} onClick={() => onChange((l) => ({ ...l, settings: { ...l.settings, theme: t } }))}>
              {{ system: "Windows 설정 따라", light: "밝게", dark: "어둡게" }[t]}
            </button>
          ))}
        </div>
      </div>
      <div className="row">
        <span className="label">데이터 폴더</span>
        <code className="grow ellipsis">{dataDir}</code>
        <button className="small" onClick={() => api.openFolder("data").catch(onError)}>
          열기
        </button>
      </div>
      <p className="muted small">
        기록 {log.entries.length}건 · 그림 {images}장 · 해석 파일 {files}개. 기록은 <code>simlog.json</code> 한 파일에 자동 저장되고, 하루 한 번
        저장 직전 상태를 <code>backups</code> 에 30일 치 남깁니다. 기록에서 뺀 그림 · 해석 파일은 다음에 앱을 켤 때 <code>trash</code> 로 옮겨 30일 뒤
        지웁니다.
      </p>
      <div className="row">
        <button
          onClick={async () => {
            try {
              const path = await api.exportLog();
              if (path) onNotify(`내보냈습니다: ${path}`);
            } catch (e) {
              onError(e);
            }
          }}
        >
          기록장 내보내기 (.json)
        </button>
        {confirmImport ? (
          <span className="confirm-inline">
            <span className="warn small">지금 기록을 모두 백업 파일 내용으로 바꿉니다.</span>
            <button
              className="danger small"
              onClick={async () => {
                setConfirmImport(false);
                try {
                  const next = await api.importLog();
                  if (next) {
                    onReplace(next);
                    onNotify("백업에서 기록장을 되살렸습니다.");
                  }
                } catch (e) {
                  onError(e);
                }
              }}
            >
              계속
            </button>
            <button className="small" onClick={() => setConfirmImport(false)}>
              취소
            </button>
          </span>
        ) : (
          <button onClick={() => setConfirmImport(true)}>백업에서 되살리기…</button>
        )}
        <button className="small" onClick={() => api.openFolder("backups").catch(onError)}>
          자동 백업 폴더
        </button>
      </div>
      <p className="muted small">SimLog {version}</p>
    </div>
  );
}
