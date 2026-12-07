import { useEffect } from "react";
import { api } from "../api";
import type { Entry } from "../types";

interface Props {
  entry: Entry;
  index: number;
  onIndex(index: number): void;
  onCaption(index: number, caption: string): void;
  onError(e: unknown): void;
  onClose(): void;
}

/** 그림을 크게 본다. ← → 로 넘기고 Esc 로 닫는다. */
export function Lightbox({ entry, index, onIndex, onCaption, onError, onClose }: Props) {
  const image = entry.images[index];
  const count = entry.images.length;

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
      if ((e.target as HTMLElement | null)?.closest("input")) return;
      if (e.key === "ArrowRight") onIndex((index + 1) % count);
      if (e.key === "ArrowLeft") onIndex((index - 1 + count) % count);
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [index, count, onIndex, onClose]);

  if (!image) return null;
  return (
    <div className="lightbox" onClick={onClose}>
      <div className="lightbox-frame" onClick={(e) => e.stopPropagation()}>
        <div className="lightbox-head">
          <b className="ellipsis">{entry.title || "이름 없는 기록"}</b>
          <span className="muted">
            {index + 1} / {count}
          </span>
          <div className="spacer" />
          <button className="small" onClick={() => api.openPath(image.file).catch(onError)}>
            그림 프로그램으로 열기
          </button>
          <button className="small" onClick={() => api.revealPath(image.file).catch(onError)}>
            폴더에서 보기
          </button>
          <button className="icon" onClick={onClose} aria-label="닫기">
            ×
          </button>
        </div>
        <div className="lightbox-body">
          {count > 1 && (
            <button className="nav prev" onClick={() => onIndex((index - 1 + count) % count)} aria-label="이전 그림">
              ‹
            </button>
          )}
          <img src={api.imageUrl(image.file)} alt={image.caption} />
          {count > 1 && (
            <button className="nav next" onClick={() => onIndex((index + 1) % count)} aria-label="다음 그림">
              ›
            </button>
          )}
        </div>
        <input className="lightbox-caption" value={image.caption} placeholder="그림 설명" onChange={(e) => onCaption(index, e.target.value)} />
      </div>
    </div>
  );
}
