import { useEffect, useMemo, useRef, useState } from "react";
import {
  ChevronLeft,
  ChevronRight,
  Download,
  ImageDown,
  LayoutGrid,
  Maximize2,
  Minimize2,
  Pause,
  Play,
  Presentation,
  X,
} from "lucide-react";
import { deckDownloadUrl, deckSlidePreviewUrl } from "../api";
import type { GenerateDeckResponse } from "../types";

interface DeckPreviewerProps {
  deck: GenerateDeckResponse;
  outputName: string;
  defaultAutoPlaySeconds?: number;
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function DeckPreviewer({
  deck,
  outputName,
  defaultAutoPlaySeconds = 3,
}: DeckPreviewerProps) {
  const [slideIndex, setSlideIndex] = useState(0);
  const [viewMode, setViewMode] = useState<"single" | "grid">("single");
  const [isPlaying, setIsPlaying] = useState(false);
  const [playIntervalSec, setPlayIntervalSec] = useState(
    Math.max(1, Math.min(15, Math.round(defaultAutoPlaySeconds) || 3)),
  );
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [gridLimit, setGridLimit] = useState(24);
  const activeThumbRef = useRef<HTMLButtonElement | null>(null);

  // Reset to slide 0 when a brand-new deck is generated
  useEffect(() => {
    setSlideIndex(0);
    setIsPlaying(false);
    setGridLimit(24);
  }, [deck.deck_id]);

  // Preload adjacent slides for instant next/prev navigation
  useEffect(() => {
    const nextIdx = slideIndex + 1;
    if (nextIdx < deck.slide_count) {
      const img = new Image();
      img.src = deckSlidePreviewUrl(deck.deck_id, nextIdx, 1280);
    }
    const prevIdx = slideIndex - 1;
    if (prevIdx >= 0) {
      const img = new Image();
      img.src = deckSlidePreviewUrl(deck.deck_id, prevIdx, 1280);
    }
  }, [deck.deck_id, deck.slide_count, slideIndex]);

  // Auto-play timer
  useEffect(() => {
    if (!isPlaying) return;
    const timer = window.setInterval(() => {
      setSlideIndex((current) => {
        if (current >= deck.slide_count - 1) {
          setIsPlaying(false);
          return current;
        }
        return current + 1;
      });
    }, playIntervalSec * 1000);
    return () => window.clearInterval(timer);
  }, [isPlaying, playIntervalSec, deck.slide_count]);

  // Scroll active filmstrip thumbnail cleanly into view
  useEffect(() => {
    if (viewMode === "single" && activeThumbRef.current) {
      activeThumbRef.current.scrollIntoView({
        behavior: "smooth",
        block: "nearest",
        inline: "center",
      });
    }
  }, [slideIndex, viewMode]);

  // Keyboard shortcuts (Left/Right, Space play/pause, Esc close fullscreen)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.target instanceof HTMLInputElement || e.target instanceof HTMLSelectElement) {
        return;
      }
      if (e.key === "ArrowLeft") {
        setSlideIndex((i) => Math.max(0, i - 1));
      } else if (e.key === "ArrowRight") {
        setSlideIndex((i) => Math.min(deck.slide_count - 1, i + 1));
      } else if (e.key === " " && isFullscreen) {
        e.preventDefault();
        setIsPlaying((p) => !p);
      } else if (e.key === "Escape" && isFullscreen) {
        setIsFullscreen(false);
        setIsPlaying(false);
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [deck.slide_count, isFullscreen]);

  const allIndices = useMemo(
    () => Array.from({ length: deck.slide_count }, (_, idx) => idx),
    [deck.slide_count],
  );

  const mainImageUrl = deckSlidePreviewUrl(deck.deck_id, slideIndex, 1280);

  return (
    <>
      <section className="card preview-card">
        <div className="card-header" style={{ flexWrap: "wrap", gap: 10 }}>
          <div>
            <h2 className="card-title">Xem trước bản trình chiếu</h2>
            <p className="card-sub" style={{ marginBottom: 0 }}>
              {deck.slide_count} slide · {formatBytes(deck.size_bytes)} · tạo trong {deck.elapsed_ms} ms
            </p>
          </div>

          <div className="preview-toolbar-actions">
            <div className="segmented" style={{ marginBottom: 0 }}>
              <button
                type="button"
                className={viewMode === "single" ? "active" : ""}
                onClick={() => setViewMode("single")}
                title="Chế độ xem từng slide lớn"
              >
                <Presentation size={13} style={{ verticalAlign: "-2px", marginRight: 4 }} />
                Trình chiếu
              </button>
              <button
                type="button"
                className={viewMode === "grid" ? "active" : ""}
                onClick={() => {
                  setIsPlaying(false);
                  setViewMode("grid");
                }}
                title="Xem dạng lưới nhiều slide cùng lúc"
              >
                <LayoutGrid size={13} style={{ verticalAlign: "-2px", marginRight: 4 }} />
                Lưới slide
              </button>
            </div>

            <button
              type="button"
              className={`btn btn-sm ${isPlaying ? "btn-primary" : ""}`}
              onClick={() => {
                if (viewMode === "grid") setViewMode("single");
                if (slideIndex >= deck.slide_count - 1) setSlideIndex(0);
                setIsPlaying((p) => !p);
              }}
              title="Phát thử tự động"
            >
              {isPlaying ? <Pause size={14} /> : <Play size={14} />}
              {isPlaying ? "Dừng" : "Phát thử"}
            </button>

            <select
              className="select"
              style={{ width: 72, padding: "5px 6px" }}
              value={playIntervalSec}
              onChange={(e) => setPlayIntervalSec(Number(e.target.value))}
              title="Tốc độ chuyển slide khi phát thử"
            >
              {[2, 3, 5, 8].map((sec) => (
                <option key={sec} value={sec}>
                  {sec}s
                </option>
              ))}
            </select>

            <button
              type="button"
              className="btn btn-sm"
              onClick={() => setIsFullscreen(true)}
              title="Mở chế độ toàn màn hình (phím Esc để thoát)"
            >
              <Maximize2 size={14} /> Toàn màn hình
            </button>

            <a
              className="btn btn-sm"
              href={mainImageUrl}
              download={`slide_${slideIndex + 1}.png`}
              title="Lưu ảnh PNG của slide đang xem"
            >
              <ImageDown size={14} /> PNG
            </a>

            <a
              className="btn btn-primary btn-sm"
              href={deckDownloadUrl(deck.deck_id, outputName)}
              download
            >
              <Download size={14} /> Tải .pptx
            </a>
          </div>
        </div>

        {viewMode === "single" ? (
          <>
            <div className="preview-stage-wrapper">
              <button
                type="button"
                className="stage-arrow stage-arrow-left"
                disabled={slideIndex <= 0}
                onClick={() => setSlideIndex((i) => Math.max(0, i - 1))}
                aria-label="Slide trước"
              >
                <ChevronLeft size={22} />
              </button>

              <img
                src={mainImageUrl}
                alt={`Slide ${slideIndex + 1}`}
                className="preview-stage-img"
                onDoubleClick={() => setIsFullscreen(true)}
              />

              <button
                type="button"
                className="stage-arrow stage-arrow-right"
                disabled={slideIndex >= deck.slide_count - 1}
                onClick={() => setSlideIndex((i) => Math.min(deck.slide_count - 1, i + 1))}
                aria-label="Slide tiếp"
              >
                <ChevronRight size={22} />
              </button>

              <span className="stage-counter-pill">
                {slideIndex === 0 ? "Bìa · " : ""}Slide {slideIndex + 1} / {deck.slide_count}
              </span>
            </div>

            <div className="preview-nav">
              <button
                type="button"
                className="btn btn-sm"
                disabled={slideIndex <= 0}
                onClick={() => setSlideIndex((i) => Math.max(0, i - 1))}
              >
                <ChevronLeft size={14} /> Trước
              </button>
              <input
                type="range"
                min={0}
                max={Math.max(0, deck.slide_count - 1)}
                value={slideIndex}
                onChange={(e) => setSlideIndex(Number(e.target.value))}
              />
              <div className="jump-slide-box">
                <input
                  type="number"
                  className="input"
                  min={1}
                  max={deck.slide_count}
                  value={slideIndex + 1}
                  onChange={(e) => {
                    const num = Number(e.target.value);
                    if (Number.isFinite(num)) {
                      setSlideIndex(Math.max(0, Math.min(deck.slide_count - 1, num - 1)));
                    }
                  }}
                />
                <span className="muted-note">/ {deck.slide_count}</span>
              </div>
              <button
                type="button"
                className="btn btn-sm"
                disabled={slideIndex >= deck.slide_count - 1}
                onClick={() => setSlideIndex((i) => Math.min(deck.slide_count - 1, i + 1))}
              >
                Tiếp <ChevronRight size={14} />
              </button>
            </div>

            {/* Filmstrip Thumbnail Strip */}
            <div className="filmstrip-scroll" role="tablist" aria-label="Danh sách slide thu nhỏ">
              {allIndices.map((idx) => {
                const isActive = idx === slideIndex;
                return (
                  <button
                    key={idx}
                    ref={isActive ? activeThumbRef : null}
                    type="button"
                    className={`filmstrip-item ${isActive ? "active" : ""}`}
                    title="Nhấn để chọn · Double-click để phóng to toàn màn hình"
                    onClick={() => setSlideIndex(idx)}
                    onDoubleClick={() => {
                      setSlideIndex(idx);
                      setIsFullscreen(true);
                    }}
                  >
                    <img
                      src={deckSlidePreviewUrl(deck.deck_id, idx, 320)}
                      alt={`Slide ${idx + 1}`}
                      loading="lazy"
                    />
                    <span className="filmstrip-num">
                      {idx === 0 ? "1 · Bìa" : idx + 1}
                    </span>
                  </button>
                );
              })}
            </div>
          </>
        ) : (
          <>
            <div className="slide-sorter-grid">
              {allIndices.slice(0, gridLimit).map((idx) => (
                <button
                  key={idx}
                  type="button"
                  className={`sorter-card ${idx === slideIndex ? "active" : ""}`}
                  onClick={() => {
                    setSlideIndex(idx);
                    setViewMode("single");
                  }}
                  onDoubleClick={() => {
                    setSlideIndex(idx);
                    setIsFullscreen(true);
                  }}
                >
                  <img
                    src={deckSlidePreviewUrl(deck.deck_id, idx, 420)}
                    alt={`Slide ${idx + 1}`}
                    loading="lazy"
                  />
                  <div className="sorter-card-footer">
                    <span>{idx === 0 ? "Slide 1 (Bìa)" : `Slide ${idx + 1}`}</span>
                  </div>
                </button>
              ))}
            </div>
            {gridLimit < deck.slide_count && (
              <div style={{ textAlign: "center", marginTop: 12 }}>
                <button
                  type="button"
                  className="btn btn-sm"
                  onClick={() => setGridLimit((n) => Math.min(deck.slide_count, n + 24))}
                >
                  Hiện thêm slide ({gridLimit}/{deck.slide_count})
                </button>
              </div>
            )}
          </>
        )}
      </section>

      {/* Fullscreen Presenter Modal */}
      {isFullscreen && (
        <div className="presenter-lightbox" role="dialog" aria-modal="true">
          <div className="presenter-topbar">
            <span className="presenter-title">
              Slide {slideIndex + 1} / {deck.slide_count} · {outputName}
            </span>
            <div style={{ display: "flex", gap: 8 }}>
              <button
                type="button"
                className={`btn btn-sm ${isPlaying ? "btn-primary" : ""}`}
                onClick={() => setIsPlaying((p) => !p)}
              >
                {isPlaying ? <Pause size={14} /> : <Play size={14} />}
                {isPlaying ? "Dừng (Space)" : "Phát (Space)"}
              </button>
              <button
                type="button"
                className="btn btn-sm"
                onClick={() => {
                  setIsFullscreen(false);
                  setIsPlaying(false);
                }}
              >
                <Minimize2 size={14} /> Thu nhỏ (Esc)
              </button>
              <button
                type="button"
                className="icon-btn"
                onClick={() => {
                  setIsFullscreen(false);
                  setIsPlaying(false);
                }}
              >
                <X size={16} />
              </button>
            </div>
          </div>

          <div className="presenter-stage">
            <button
              type="button"
              className="stage-arrow stage-arrow-left"
              disabled={slideIndex <= 0}
              onClick={() => setSlideIndex((i) => Math.max(0, i - 1))}
            >
              <ChevronLeft size={26} />
            </button>

            <img
              src={mainImageUrl}
              alt={`Slide ${slideIndex + 1}`}
              className="presenter-img"
            />

            <button
              type="button"
              className="stage-arrow stage-arrow-right"
              disabled={slideIndex >= deck.slide_count - 1}
              onClick={() => setSlideIndex((i) => Math.min(deck.slide_count - 1, i + 1))}
            >
              <ChevronRight size={26} />
            </button>
          </div>
        </div>
      )}
    </>
  );
}
