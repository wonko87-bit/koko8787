import type { Value } from "../types";

interface Props {
  title: string;
  hint: string;
  values: Value[];
  onChange(values: Value[]): void;
}

/** 조건 · 결과 표. 항목 이름 · 값 · 단위를 한 줄씩 적는다. */
export function ValueTable({ title, hint, values, onChange }: Props) {
  const set = (index: number, patch: Partial<Value>) => onChange(values.map((v, i) => (i === index ? { ...v, ...patch } : v)));
  const add = () => {
    onChange([...values, { name: "", value: "", unit: "" }]);
    // 새 줄의 이름 칸으로 바로 간다.
    window.setTimeout(() => {
      const inputs = document.querySelectorAll<HTMLInputElement>(`[data-table="${title}"] .vt-name`);
      inputs[inputs.length - 1]?.focus();
    }, 20);
  };
  return (
    <div className="value-table" data-table={title}>
      <div className="section-title">
        {title}
        <span className="muted small">{hint}</span>
      </div>
      <div className="vt-grid">
        {values.map((v, i) => (
          <div className="vt-row" key={i}>
            <input className="vt-name" value={v.name} placeholder="항목" onChange={(e) => set(i, { name: e.target.value })} />
            <input
              className="vt-value"
              value={v.value}
              placeholder="값"
              onChange={(e) => set(i, { value: e.target.value })}
              onKeyDown={(e) => {
                // 값 칸에서 Enter 를 누르면 다음 줄 값 칸으로 내려간다 (엑셀처럼).
                if (e.key !== "Enter") return;
                e.preventDefault();
                const all = Array.from(document.querySelectorAll<HTMLInputElement>(`[data-table="${title}"] .vt-value`));
                const next = all[all.indexOf(e.currentTarget) + 1];
                if (next) next.focus();
                else add();
              }}
            />
            <input className="vt-unit" value={v.unit} placeholder="단위" onChange={(e) => set(i, { unit: e.target.value })} />
            <button className="icon tiny" title="이 줄 지우기" aria-label="이 줄 지우기" onClick={() => onChange(values.filter((_, j) => j !== i))}>
              ×
            </button>
          </div>
        ))}
      </div>
      <button className="link small" onClick={add}>
        + 항목 추가
      </button>
    </div>
  );
}
