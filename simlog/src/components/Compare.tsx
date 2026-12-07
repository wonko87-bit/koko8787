import { Fragment } from "react";
import { api } from "../api";
import { physicsLabel, statusLabel } from "../defaults";
import { changePercent, compareRows, findProject, findType } from "../log";
import type { Entry, Log } from "../types";

interface Props {
  log: Log;
  entries: Entry[];
  onOpen(id: string): void;
  onRemove(id: string): void;
  onReorder(ids: string[]): void;
  onImage(entryId: string, index: number): void;
  onExport(): void;
  onClose(): void;
}

const formatChange = (pct: number) => `${pct > 0 ? "+" : ""}${Math.abs(pct) >= 100 ? pct.toFixed(0) : pct.toFixed(1)}%`;

/** 고른 케이스들을 나란히 놓고, 첫 번째 케이스(기준) 대비 달라진 값을 표시한다. */
export function Compare({ log, entries, onOpen, onRemove, onReorder, onImage, onExport, onClose }: Props) {
  if (entries.length === 0) {
    return (
      <div className="empty-detail">
        <p>목록 왼쪽의 체크 칸으로 비교할 케이스를 고르세요.</p>
        <button onClick={onClose}>돌아가기</button>
      </div>
    );
  }
  const rows = compareRows(entries);
  const base = entries[0];
  const makeBase = (id: string) => onReorder([id, ...entries.map((e) => e.id).filter((x) => x !== id)]);

  return (
    <div className="compare">
      <div className="compare-head">
        <h2>케이스 비교</h2>
        <span className="muted small">첫 번째 열이 기준입니다. 결과는 기준 대비 변화율을 함께 보여 주고, 서로 다른 값은 색으로 표시합니다.</span>
        <div className="spacer" />
        <button onClick={onExport}>엑셀로 내보내기</button>
        <button onClick={onClose}>닫기</button>
      </div>
      <div className="compare-scroll">
        <table className="compare-table">
          <thead>
            <tr>
              <th className="sticky-col">항목</th>
              {entries.map((e, i) => (
                <th key={e.id} className={i === 0 ? "base" : ""}>
                  <button className="link strong" onClick={() => onOpen(e.id)} title="이 기록 열기">
                    {e.title || "이름 없는 기록"}
                  </button>
                  <div className="th-tools">
                    {i === 0 ? <span className="base-badge">기준</span> : <button className="link small" onClick={() => makeBase(e.id)}>기준으로</button>}
                    <button className="link small" onClick={() => onRemove(e.id)}>
                      빼기
                    </button>
                  </div>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            <InfoRow label="날짜" entries={entries} pick={(e) => e.date} />
            <InfoRow label="프로젝트" entries={entries} pick={(e) => findProject(log, e.projectId)?.name ?? ""} />
            <InfoRow
              label="해석 종류"
              entries={entries}
              pick={(e) => {
                const t = findType(log, e.typeId);
                return t ? `${physicsLabel(t.physics)} · ${t.name}` : "";
              }}
            />
            <InfoRow label="툴" entries={entries} pick={(e) => e.tool} />
            <InfoRow label="상태" entries={entries} pick={(e) => statusLabel(e.status)} />
            {(["조건", "결과"] as const).map((section) => (
              <Fragment key={section}>
                <tr className="group">
                  <td colSpan={entries.length + 1}>{section}</td>
                </tr>
                {rows
                  .filter((r) => r.section === section)
                  .map((r) => (
                    <tr key={`${section}-${r.name}-${r.unit}`} className={r.differs ? "differs" : ""}>
                      <th className="sticky-col">
                        {r.name}
                        {r.unit && <span className="unit"> [{r.unit}]</span>}
                      </th>
                      {r.values.map((value, i) => {
                        const pct = i > 0 && section === "결과" ? changePercent(r.values[0], value) : null;
                        const changed = i > 0 && value !== r.values[0];
                        return (
                          <td key={i} className={changed ? "changed" : ""}>
                            {value || <span className="muted">—</span>}
                            {pct !== null && Math.abs(pct) >= 0.05 && <span className={`delta ${pct > 0 ? "up" : "down"}`}>{formatChange(pct)}</span>}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
              </Fragment>
            ))}
            <tr className="group">
              <td colSpan={entries.length + 1}>설정 · 메모</td>
            </tr>
            <InfoRow label="해석 시간" entries={entries} pick={(e) => e.runtime} />
            <InfoRow label="메시 · 솔버" entries={entries} pick={(e) => e.setup} wrap />
            <InfoRow label="메모" entries={entries} pick={(e) => e.memo} wrap />
            <tr>
              <th className="sticky-col">그림</th>
              {entries.map((e) => (
                <td key={e.id} className="compare-shots">
                  {e.images.length === 0 && <span className="muted">—</span>}
                  {e.images.map((img, i) => (
                    <button key={img.file} className="shot-img" onClick={() => onImage(e.id, i)} title={img.caption || "크게 보기"}>
                      <img src={api.imageUrl(img.file)} alt={img.caption} loading="lazy" />
                    </button>
                  ))}
                </td>
              ))}
            </tr>
          </tbody>
        </table>
      </div>
      {entries.length === 1 && <p className="muted small compare-tip">케이스를 하나 더 고르면 나란히 비교합니다. (기준: {base.title || "이름 없는 기록"})</p>}
    </div>
  );
}

function InfoRow({ label, entries, pick, wrap }: { label: string; entries: Entry[]; pick(e: Entry): string; wrap?: boolean }) {
  const values = entries.map(pick);
  return (
    <tr className={new Set(values).size > 1 ? "differs" : ""}>
      <th className="sticky-col">{label}</th>
      {values.map((v, i) => (
        <td key={i} className={wrap ? "wrap" : ""}>
          {v || <span className="muted">—</span>}
        </td>
      ))}
    </tr>
  );
}
