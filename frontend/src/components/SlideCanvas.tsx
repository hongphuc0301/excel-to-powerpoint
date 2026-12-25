import { useMemo, useState } from "react";
import { X } from "lucide-react";
import type { TemplateSlideInspect } from "../types";
import { templateSlideImageUrl } from "../api";

interface SlideCanvasProps {
  inspect: TemplateSlideInspect;
  selectedShapeId: number | null;
  shapeMap: Record<string, string[]>;
  separator: string;
  rowsPerSlide: number;
  previewRows: Record<string, string>[];
  previewGroupIndex: number;
  showLiveData: boolean;
  imageColumn?: string;
  imagePosition?: string;
  onSelectShape: (shapeId: number) => void;
  onDropColumn: (shapeId: number, columnName: string) => void;
  onClearShape: (shapeId: number) => void;
}

const IMAGE_ZONES: Record<string, { left: number; top: number; width: number; height: number }> = {
  right_panel: { left: 54.5, top: 27.5, width: 40, height: 62 },
  bottom_right: { left: 64, top: 50, width: 30, height: 40 },
  top_right: { left: 66, top: 14, width: 28, height: 34 },
  bottom_left: { left: 6, top: 50, width: 30, height: 40 },
  center: { left: 28, top: 24, width: 44, height: 52 },
};

function resolvePreviewText(
  assignedColumns: string[],
  previewRows: Record<string, string>[],
  groupIndex: number,
  rowsPerSlide: number,
  separator: string,
): string {
  if (!assignedColumns.length || !previewRows.length) return "";
  const start = groupIndex * rowsPerSlide;
  const group = previewRows.slice(start, start + rowsPerSlide);
  if (!group.length) return "";

  const values: string[] = [];
  for (const col of assignedColumns) {
    if (rowsPerSlide > 1) {
      const dotIdx = col.lastIndexOf(".");
      if (dotIdx > 0) {
        const baseCol = col.slice(0, dotIdx);
        const rowNum = Number(col.slice(dotIdx + 1));
        if (Number.isInteger(rowNum) && rowNum >= 1 && rowNum <= group.length) {
          const val = (group[rowNum - 1][baseCol] || "").trim();
          if (val) values.push(val);
          continue;
        }
      }
    }
    const direct = (group[0][col] || "").trim();
    if (direct) values.push(direct);
  }
  return values.join(separator);
}

export function SlideCanvas({
  inspect,
  selectedShapeId,
  shapeMap,
  separator,
  rowsPerSlide,
  previewRows,
  previewGroupIndex,
  showLiveData,
  imageColumn = "",
  imagePosition = "right_panel",
  onSelectShape,
  onDropColumn,
  onClearShape,
}: SlideCanvasProps) {
  const [dragOverId, setDragOverId] = useState<number | null>(null);
  const bgUrl = templateSlideImageUrl(inspect.template_id, inspect.slide_index);
  const activePreviewRow = previewRows[previewGroupIndex * rowsPerSlide];
  const rawImageSrc = imageColumn && activePreviewRow ? (activePreviewRow[imageColumn] || "").trim() : "";
  const liveImageUrl = /^https?:\/\//i.test(rawImageSrc) ? rawImageSrc : "";
  const imageZone = IMAGE_ZONES[imagePosition] || IMAGE_ZONES.right_panel;

  // Order shapes from largest area (back) to smallest area (front) so inner
  // textboxes always sit above enclosing card/background shapes and remain
  // clickable & droppable even when an outer shape is hovered or selected.
  const layeredShapes = useMemo(() => {
    const withArea = inspect.shapes.map((shape) => ({
      shape,
      area: Math.max(0, shape.width_pct) * Math.max(0, shape.height_pct),
    }));
    withArea.sort((a, b) => b.area - a.area || a.shape.index - b.shape.index);

    return withArea.map(({ shape, area }, layerIdx) => {
      const enclosesInner = inspect.shapes.some(
        (other) =>
          other.shape_id !== shape.shape_id &&
          other.width_pct * other.height_pct < area &&
          other.left_pct >= shape.left_pct - 0.5 &&
          other.top_pct >= shape.top_pct - 0.5 &&
          other.left_pct + other.width_pct <= shape.left_pct + shape.width_pct + 0.5 &&
          other.top_pct + other.height_pct <= shape.top_pct + shape.height_pct + 0.5,
      );
      return { shape, zIndex: 10 + layerIdx * 2, enclosesInner };
    });
  }, [inspect.shapes]);

  return (
    <div
      className="slide-canvas-stage"
      style={{ aspectRatio: String(inspect.aspect_ratio || 16 / 9) }}
    >
      <img
        src={bgUrl}
        alt="Slide mẫu"
        className="slide-canvas-bg"
        draggable={false}
      />

      <div className="slide-canvas-overlay">
        {imageColumn && (
          <div
            className="canvas-image-zone"
            style={{
              left: `${imageZone.left}%`,
              top: `${imageZone.top}%`,
              width: `${imageZone.width}%`,
              height: `${imageZone.height}%`,
            }}
          >
            {showLiveData && liveImageUrl ? (
              <img src={liveImageUrl} alt="Hình minh họa" className="canvas-live-img" />
            ) : (
              <span className="canvas-image-zone-label">
                {rawImageSrc ? `Ảnh: ${rawImageSrc.slice(0, 28)}` : `Khung hình minh họa (${imageColumn})`}
              </span>
            )}
          </div>
        )}
        {layeredShapes.map(({ shape, zIndex, enclosesInner }) => {
          const sid = String(shape.shape_id);
          const assigned = shapeMap[sid] || [];
          const isSelected = selectedShapeId === shape.shape_id;
          const isMapped = assigned.length > 0;
          const isDropTarget = dragOverId === shape.shape_id;

          const liveValue =
            showLiveData && isMapped
              ? resolvePreviewText(
                  assigned,
                  previewRows,
                  previewGroupIndex,
                  rowsPerSlide,
                  separator,
                )
              : "";

          return (
            <div
              key={shape.shape_id}
              className={[
                "canvas-shape-box",
                enclosesInner ? "enclosing-shape" : "",
                isSelected ? "selected" : "",
                isMapped ? "mapped" : "",
                isDropTarget ? "drop-target" : "",
              ]
                .filter(Boolean)
                .join(" ")}
              style={{
                left: `${shape.left_pct}%`,
                top: `${shape.top_pct}%`,
                width: `${shape.width_pct}%`,
                height: `${shape.height_pct}%`,
                zIndex: isDropTarget ? zIndex + 1 : zIndex,
              }}
              onClick={(e) => {
                e.stopPropagation();
                onSelectShape(shape.shape_id);
              }}
              onDragOver={(e) => {
                e.preventDefault();
                e.stopPropagation();
                e.dataTransfer.dropEffect = "copy";
                if (dragOverId !== shape.shape_id) {
                  setDragOverId(shape.shape_id);
                }
              }}
              onDragLeave={(e) => {
                e.stopPropagation();
                if (dragOverId === shape.shape_id) {
                  setDragOverId(null);
                }
              }}
              onDrop={(e) => {
                e.preventDefault();
                e.stopPropagation();
                setDragOverId(null);
                const col = e.dataTransfer.getData("text/plain");
                if (col) {
                  onDropColumn(shape.shape_id, col);
                  onSelectShape(shape.shape_id);
                }
              }}
              title={`Vùng ${shape.index}${assigned.length ? ` → ${assigned.join(", ")}` : " (kéo cột thả vào đây)"}`}
            >
              <span className="shape-badge">
                #{shape.index}
                {isMapped ? ` · ${assigned.length}` : ""}
              </span>

              {isMapped && (
                <button
                  type="button"
                  className="shape-clear-btn"
                  title="Xóa cột khỏi vùng này"
                  onClick={(e) => {
                    e.stopPropagation();
                    onClearShape(shape.shape_id);
                  }}
                >
                  <X size={10} />
                </button>
              )}

              <div className="shape-preview-body">
                {showLiveData && liveValue ? (
                  <span className="shape-live-text">{liveValue}</span>
                ) : isMapped ? (
                  <span className="shape-mapped-tags">{assigned.join(" · ")}</span>
                ) : (
                  <span className="shape-placeholder-text">
                    {shape.text ? shape.text.slice(0, 48) : enclosesInner ? "Khung nền" : "Vùng trống"}
                  </span>
                )}
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}
