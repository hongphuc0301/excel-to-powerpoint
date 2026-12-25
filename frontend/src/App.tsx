import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  Archive,
  ArrowDown,
  ArrowUp,
  BookmarkPlus,
  Check,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  Download,
  Eye,
  FileSpreadsheet,
  FolderOpen,
  GripVertical,
  Layers,
  Rocket,
  RotateCcw,
  Sliders,
  Trash2,
  Upload,
  X,
} from "lucide-react";
import {
  builtinTemplateThumbnailUrl,
  deleteSavedTemplate,
  exportPresetBlob,
  fetchMeta,
  generateBatchZipBlob,
  generateDeck,
  inspectTemplateSlide,
  loadGoogleSheet,
  parsePresetFile,
  previewSampleSlideBlob,
  savedTemplateThumbnailUrl,
  saveTemplateToLibrary,
  selectTemplate,
  switchSheet,
  uploadDataFile,
  uploadLogoFile,
  uploadTemplateFile,
} from "./api";
import { DeckPreviewer } from "./components/DeckPreviewer";
import { SlideCanvas } from "./components/SlideCanvas";
import type {
  AppMeta,
  DatasetResponse,
  GenerateDeckPayload,
  GenerateDeckResponse,
  TemplateSelectionResponse,
  TemplateSlideInspect,
} from "./types";

function formatExportDate(): string {
  const now = new Date();
  const pad = (n: number) => String(n).padStart(2, "0");
  return `${pad(now.getDate())}-${pad(now.getMonth() + 1)}-${now.getFullYear()}`;
}

function buildSuggestedFilename(sourceName: string | undefined, ext: "pptx" | "zip"): string {
  const raw = (sourceName || "").trim();
  const withoutExt = raw.replace(/\.(xlsx|xls|csv)$/i, "").trim();
  const cleaned = withoutExt.replace(/[\\/:*?"<>|]+/g, "_").trim() || "slides";
  return `${cleaned}_${formatExportDate()}.${ext}`;
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function triggerBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

export default function App() {
  const [meta, setMeta] = useState<AppMeta | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [toast, setToast] = useState<string | null>(null);
  const [busyMessage, setBusyMessage] = useState<string | null>(null);

  // Data source state
  const [dataSource, setDataSource] = useState<"file" | "gsheet">("file");
  const [gsheetInput, setGsheetInput] = useState("");
  const [dataset, setDataset] = useState<DatasetResponse | null>(null);
  const [showDataPreview, setShowDataPreview] = useState(false);

  // Template state
  const [templateMode, setTemplateMode] = useState<"upload" | "saved" | "builtin" | "none">("builtin");
  const [templateCategoryFilter, setTemplateCategoryFilter] = useState<"all" | "teaching" | "general">("all");
  const [selectedBuiltinKey, setSelectedBuiltinKey] = useState("jp_sakura_flashcard");
  const [selectedSavedFilename, setSelectedSavedFilename] = useState("");
  const [templateInfo, setTemplateInfo] = useState<TemplateSelectionResponse | null>(null);
  const [coverIndex, setCoverIndex] = useState(0);
  const [bodyIndex, setBodyIndex] = useState(1);
  const [slideInspect, setSlideInspect] = useState<TemplateSlideInspect | null>(null);

  // Content & presentation settings
  const [deckTitle, setDeckTitle] = useState("Vocabulary Deck");
  const [titleCol, setTitleCol] = useState("");
  const [subtitleCol, setSubtitleCol] = useState("");
  const [contentCols, setContentCols] = useState<string[]>([]);
  const [imageCol, setImageCol] = useState("");
  const [imagePosition, setImagePosition] = useState("right_panel");
  const [showSettings, setShowSettings] = useState(false);
  const [themeName, setThemeName] = useState("Ocean");
  const [layoutMode, setLayoutMode] = useState("auto");
  const [backgroundStyle, setBackgroundStyle] = useState("soft_shapes");
  const [maxSlides, setMaxSlides] = useState(0);
  const [enableAutoAdvance, setEnableAutoAdvance] = useState(false);
  const [autoAdvanceSeconds, setAutoAdvanceSeconds] = useState(5);
  const [useDefaultLogo, setUseDefaultLogo] = useState(true);
  const [uploadedLogo, setUploadedLogo] = useState<{ logo_id: string; name: string } | null>(null);
  const [logoPosition, setLogoPosition] = useState("top_right");
  const [logoWidthInches, setLogoWidthInches] = useState(1.0);

  // Mapping studio state
  const [selectedShapeId, setSelectedShapeId] = useState<number | null>(null);
  const [shapeMap, setShapeMap] = useState<Record<string, string[]>>({});
  const [shapeFontSizes, setShapeFontSizes] = useState<Record<string, number>>({});
  const [separator, setSeparator] = useState("\n");
  const [textFontName, setTextFontName] = useState("Giữ font template");
  const [rowsPerSlide, setRowsPerSlide] = useState(1);
  const [revealShapes, setRevealShapes] = useState(false);
  const [showLiveData, setShowLiveData] = useState(true);
  const [previewGroupIndex, setPreviewGroupIndex] = useState(0);
  const [columnFilter, setColumnFilter] = useState("");

  // Template lightbox preview (opened on double-click of any template thumbnail)
  const [zoomedTemplate, setZoomedTemplate] = useState<{
    kind: "builtin" | "saved";
    id: string;
    name: string;
    description?: string;
    hasAnimations?: boolean;
    deletable?: boolean;
    slide: number;
  } | null>(null);
  const [confirmDeleteFilename, setConfirmDeleteFilename] = useState<string | null>(null);
  const [defaultSampleUrl, setDefaultSampleUrl] = useState<string | null>(null);
  const [defaultSampleLoading, setDefaultSampleLoading] = useState(false);
  const [defaultSampleIndex, setDefaultSampleIndex] = useState(0);
  const [defaultSampleDirty, setDefaultSampleDirty] = useState(false);
  const [zoomedSampleImage, setZoomedSampleImage] = useState<string | null>(null);
  // Export & preview state
  const [outputName, setOutputName] = useState(() => buildSuggestedFilename("slides", "pptx"));
  const [zipName, setZipName] = useState(() => buildSuggestedFilename("slides_batch", "zip"));
  const [generatedDeck, setGeneratedDeck] = useState<GenerateDeckResponse | null>(null);

  const presetInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (!zoomedTemplate && !zoomedSampleImage) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") {
        setZoomedTemplate(null);
        setZoomedSampleImage(null);
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [zoomedTemplate, zoomedSampleImage]);

  // Clear sample image when dataset changes or user switches back to a template,
  // and mark existing sample as stale when settings change (never auto-regenerate).
  useEffect(() => {
    if (!dataset || templateInfo?.template_id) {
      setDefaultSampleUrl((prev) => {
        if (prev) URL.revokeObjectURL(prev);
        return null;
      });
      setDefaultSampleDirty(false);
      return;
    }
    if (defaultSampleUrl) {
      setDefaultSampleDirty(true);
    }
  }, [
    dataset,
    templateInfo?.template_id,
    deckTitle,
    titleCol,
    subtitleCol,
    contentCols,
    themeName,
    layoutMode,
    backgroundStyle,
    separator,
    rowsPerSlide,
    uploadedLogo?.logo_id,
    useDefaultLogo,
    logoPosition,
    logoWidthInches,
    imageCol,
    imagePosition,
  ]);

  const handleRenderDefaultSample = async (targetIndex = defaultSampleIndex) => {
    if (!dataset) return;
    setError(null);
    setDefaultSampleLoading(true);
    try {
      const samplePayload: GenerateDeckPayload = {
        data_id: dataset.data_id,
        sheet_name: dataset.current_sheet,
        template_id: null,
        deck_title: deckTitle.trim() || "Generated Deck",
        title_col: titleCol || dataset.columns[0],
        subtitle_col: subtitleCol || null,
        content_cols: contentCols,
        theme_name: themeName,
        layout_mode: layoutMode,
        background_style: backgroundStyle,
        cover_index: 0,
        body_index: 0,
        shape_column_map: null,
        shape_value_separator: separator,
        shape_font_size_map: null,
        text_font_name: null,
        rows_per_slide: rowsPerSlide,
        reveal_shapes: false,
        auto_advance_seconds: null,
        logo_id: uploadedLogo?.logo_id || null,
        use_default_logo: useDefaultLogo,
        logo_position: logoPosition,
        logo_width_inches: logoWidthInches,
        image_column: imageCol || null,
        image_position: imagePosition,
        max_slides: 1,
      };
      const blob = await previewSampleSlideBlob(samplePayload, targetIndex, 800);
      const nextUrl = URL.createObjectURL(blob);
      setDefaultSampleUrl((prev) => {
        if (prev) URL.revokeObjectURL(prev);
        return nextUrl;
      });
      setDefaultSampleIndex(targetIndex);
      setDefaultSampleDirty(false);
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "Không thể tạo ảnh mẫu slide.");
    } finally {
      setDefaultSampleLoading(false);
    }
  };

  const notify = useCallback((msg: string) => {
    setToast(msg);
    window.setTimeout(() => {
      setToast((current) => (current === msg ? null : current));
    }, 3500);
  }, []);

  // Load app metadata and default built-in template on mount
  useEffect(() => {
    let active = true;
    fetchMeta()
      .then((m) => {
        if (!active) return;
        setMeta(m);
        if (m.saved_templates.length > 0) {
          setSelectedSavedFilename(m.saved_templates[0].filename);
        }
        return selectTemplate("builtin", "jp_sakura_flashcard");
      })
      .then((tpl) => {
        if (!active || !tpl) return;
        setTemplateInfo(tpl);
        setCoverIndex(0);
        setBodyIndex(tpl.slides.length > 1 ? 1 : 0);
      })
      .catch((ex: unknown) => {
        if (active) setError(ex instanceof Error ? ex.message : "Không kết nối được backend FastAPI.");
      });
    return () => {
      active = false;
    };
  }, []);

  // Inspect template body slide whenever template or bodyIndex changes
  useEffect(() => {
    const tid = templateInfo?.template_id;
    if (!tid) {
      setSlideInspect(null);
      setSelectedShapeId(null);
      return;
    }
    let active = true;
    inspectTemplateSlide(tid, bodyIndex)
      .then((inspect) => {
        if (!active) return;
        setSlideInspect(inspect);
        setSelectedShapeId((prev) =>
          inspect.shapes.some((s) => s.shape_id === prev)
            ? prev
            : inspect.shapes[0]?.shape_id ?? null,
        );
      })
      .catch((ex: unknown) => {
        if (active) setError(ex instanceof Error ? ex.message : "Không thể đọc cấu trúc slide mẫu.");
      });
    return () => {
      active = false;
    };
  }, [templateInfo?.template_id, bodyIndex]);

  const applyDataset = useCallback((ds: DatasetResponse, updateFilenames = false) => {
    setDataset(ds);
    setTitleCol(ds.suggested.title_col || ds.columns[0] || "");
    setSubtitleCol(ds.suggested.subtitle_col || "");
    setContentCols(ds.suggested.content_cols || []);
    const autoImg =
      ds.columns.find((c) => /(image|img|photo|picture|hinh|anh|ảnh|hình)/i.test(c)) || "";
    setImageCol(autoImg);
    if (updateFilenames) {
      setOutputName(buildSuggestedFilename(ds.file_name, "pptx"));
      setZipName(buildSuggestedFilename(ds.file_name, "zip"));
    }
    setPreviewGroupIndex(0);
    setGeneratedDeck(null);
    setError(null);
  }, []);

  const handleDataUpload = async (file: File) => {
    setError(null);
    setBusyMessage(`Đang đọc ${file.name}...`);
    try {
      const ds = await uploadDataFile(file);
      applyDataset(ds, true);
      notify(`Đã nạp ${ds.row_count} dòng từ ${ds.file_name}`);
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "Lỗi đọc file dữ liệu.");
    } finally {
      setBusyMessage(null);
    }
  };

  const handleSheetChange = async (sheetName: string) => {
    if (!dataset) return;
    setError(null);
    setBusyMessage(`Đang chuyển sang sheet "${sheetName}"...`);
    try {
      const ds = await switchSheet(dataset.data_id, sheetName);
      applyDataset(ds, false);
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "Không thể chuyển sheet.");
    } finally {
      setBusyMessage(null);
    }
  };

  const handleGoogleSheetLoad = async () => {
    if (!gsheetInput.trim()) return;
    setError(null);
    setBusyMessage("Đang tải dữ liệu từ Google Sheets...");
    try {
      const ds = await loadGoogleSheet(gsheetInput.trim());
      applyDataset(ds, true);
      notify(`Đã tải ${ds.row_count} dòng từ Google Sheets.`);
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "Không thể tải Google Sheets.");
    } finally {
      setBusyMessage(null);
    }
  };

  const applyTemplateResponse = (tpl: TemplateSelectionResponse) => {
    setTemplateInfo(tpl);
    setCoverIndex(0);
    setBodyIndex(tpl.slides.length > 1 ? 1 : 0);
    setShapeMap({});
    setShapeFontSizes({});
    if (tpl.saved_templates && meta) {
      setMeta({ ...meta, saved_templates: tpl.saved_templates });
    }
  };

  const handleTemplateModeChange = async (mode: "upload" | "saved" | "builtin" | "none") => {
    setTemplateMode(mode);
    setError(null);
    try {
      if (mode === "none") {
        const tpl = await selectTemplate("none");
        applyTemplateResponse(tpl);
      } else if (mode === "builtin") {
        const tpl = await selectTemplate("builtin", selectedBuiltinKey);
        applyTemplateResponse(tpl);
      } else if (mode === "saved" && selectedSavedFilename) {
        const tpl = await selectTemplate("saved", selectedSavedFilename);
        applyTemplateResponse(tpl);
      }
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "Không thể chuyển nguồn template.");
    }
  };

  const handleTemplateUpload = async (file: File) => {
    setError(null);
    setBusyMessage(`Đang phân tích template ${file.name}...`);
    try {
      const tpl = await uploadTemplateFile(file, false);
      applyTemplateResponse(tpl);
      notify(`Đã nạp template ${tpl.name} (${tpl.slide_count} slide)`);
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "Template PPTX không hợp lệ.");
    } finally {
      setBusyMessage(null);
    }
  };

  const handleSaveTemplate = async () => {
    if (!templateInfo?.template_id) return;
    try {
      const res = await saveTemplateToLibrary(templateInfo.template_id);
      if (meta) {
        setMeta({ ...meta, saved_templates: res.saved_templates });
        setSelectedSavedFilename(res.saved_filename);
      }
      notify(`Đã lưu template "${res.saved_filename}" vào thư viện.`);
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "Không thể lưu template.");
    }
  };

  const handleDeleteSavedTemplate = async (filename: string) => {
    try {
      const res = await deleteSavedTemplate(filename);
      setConfirmDeleteFilename(null);
      if (zoomedTemplate?.kind === "saved" && zoomedTemplate.id === filename) {
        setZoomedTemplate(null);
      }
      if (meta) {
        setMeta({ ...meta, saved_templates: res.saved_templates });
      }
      if (selectedSavedFilename === filename || !res.saved_templates.some((t) => t.filename === selectedSavedFilename)) {
        const next = res.saved_templates[0]?.filename || "";
        setSelectedSavedFilename(next);
        if (next) {
          const tpl = await selectTemplate("saved", next);
          applyTemplateResponse(tpl);
        } else {
          setTemplateMode("builtin");
          const tpl = await selectTemplate("builtin", selectedBuiltinKey);
          applyTemplateResponse(tpl);
        }
      }
      notify(`Đã xóa template "${filename}".`);
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "Không thể xóa template.");
    }
  };

  // Assignable columns (supports grouped rows_per_slide > 1)
  const assignableColumns = useMemo(() => {
    if (!dataset) return [];
    if (rowsPerSlide <= 1) return dataset.columns;
    const list: string[] = [];
    for (let r = 1; r <= rowsPerSlide; r += 1) {
      for (const col of dataset.columns) {
        list.push(`${col}.${r}`);
      }
    }
    return list;
  }, [dataset, rowsPerSlide]);

  const filteredColumns = useMemo(() => {
    const q = columnFilter.trim().toLowerCase();
    if (!q) return assignableColumns;
    return assignableColumns.filter((c) => c.toLowerCase().includes(q));
  }, [assignableColumns, columnFilter]);

  const usedColumnSet = useMemo(() => {
    const s = new Set<string>();
    Object.values(shapeMap).forEach((cols) => cols.forEach((c) => s.add(c)));
    return s;
  }, [shapeMap]);

  const assignColumnToShape = useCallback((shapeId: number, col: string) => {
    const sid = String(shapeId);
    setShapeMap((prev) => {
      const current = prev[sid] || [];
      if (current.includes(col)) return prev;
      return { ...prev, [sid]: [...current, col] };
    });
  }, []);

  const removeColumnFromShape = useCallback((shapeId: number, col: string) => {
    const sid = String(shapeId);
    setShapeMap((prev) => {
      const next = (prev[sid] || []).filter((c) => c !== col);
      const copy = { ...prev };
      if (next.length) copy[sid] = next;
      else delete copy[sid];
      return copy;
    });
  }, []);

  const moveColumnInShape = useCallback((shapeId: number, index: number, delta: -1 | 1) => {
    const sid = String(shapeId);
    setShapeMap((prev) => {
      const arr = [...(prev[sid] || [])];
      const target = index + delta;
      if (target < 0 || target >= arr.length) return prev;
      [arr[index], arr[target]] = [arr[target], arr[index]];
      return { ...prev, [sid]: arr };
    });
  }, []);

  const clearShape = useCallback((shapeId: number) => {
    const sid = String(shapeId);
    setShapeMap((prev) => {
      const copy = { ...prev };
      delete copy[sid];
      return copy;
    });
  }, []);

  const handleImportPreset = async (file: File) => {
    setError(null);
    try {
      const parsed = await parsePresetFile(file);
      setShapeMap(parsed.template_shape_column_map || {});
      setShapeFontSizes(parsed.template_shape_font_size_map || {});
      setSeparator(parsed.template_shape_value_separator || "\n");
      setTextFontName(parsed.template_text_font_name || "Giữ font template");
      setRowsPerSlide(parsed.template_group_rows_per_slide || 1);
      setRevealShapes(Boolean(parsed.reveal_template_shapes));
      if (parsed.auto_advance_seconds) {
        setEnableAutoAdvance(true);
        setAutoAdvanceSeconds(parsed.auto_advance_seconds);
      }
      if (parsed.logo_position) setLogoPosition(parsed.logo_position);
      if (parsed.logo_width_inches) setLogoWidthInches(parsed.logo_width_inches);
      notify(`Đã nạp preset từ ${file.name}`);
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "File preset không hợp lệ.");
    }
  };

  const handleExportPreset = async () => {
    try {
      const blob = await exportPresetBlob({
        template_name: templateInfo?.name || "template.pptx",
        template_cover_layout_index: coverIndex,
        template_body_layout_index: bodyIndex,
        template_shape_column_map: shapeMap,
        template_shape_value_separator: separator,
        template_shape_font_size_map: shapeFontSizes,
        template_text_font_name: textFontName === "Giữ font template" ? null : textFontName,
        template_group_rows_per_slide: rowsPerSlide,
        reveal_template_shapes: revealShapes,
        theme_name: themeName,
        layout_mode: layoutMode,
        background_style: backgroundStyle,
        auto_advance_seconds: enableAutoAdvance ? autoAdvanceSeconds : null,
        logo_position: logoPosition,
        logo_width_inches: logoWidthInches,
      });
      const base = (templateInfo?.name || "template").replace(/\.pptx$/i, "");
      triggerBlobDownload(blob, `preset_${base}.json`);
      notify("Đã xuất file preset JSON.");
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "Không thể xuất preset JSON.");
    }
  };

  const hasShapeMapping = Object.keys(shapeMap).length > 0;
  const isExportReady = Boolean(dataset && (contentCols.length > 0 || hasShapeMapping));

  const buildGeneratePayload = (): GenerateDeckPayload => {
    if (!dataset) throw new Error("Chưa có dữ liệu.");
    return {
      data_id: dataset.data_id,
      sheet_name: dataset.current_sheet,
      template_id: templateInfo?.template_id || null,
      deck_title: deckTitle.trim() || "Generated Deck",
      title_col: titleCol || dataset.columns[0],
      subtitle_col: subtitleCol || null,
      content_cols: contentCols,
      theme_name: themeName,
      layout_mode: layoutMode,
      background_style: backgroundStyle,
      cover_index: coverIndex,
      body_index: bodyIndex,
      shape_column_map: hasShapeMapping ? shapeMap : null,
      shape_value_separator: separator,
      shape_font_size_map: Object.keys(shapeFontSizes).length ? shapeFontSizes : null,
      text_font_name: textFontName === "Giữ font template" ? null : textFontName,
      rows_per_slide: rowsPerSlide,
      reveal_shapes: revealShapes,
      auto_advance_seconds: enableAutoAdvance ? autoAdvanceSeconds : null,
      logo_id: uploadedLogo?.logo_id || null,
      use_default_logo: useDefaultLogo,
      logo_position: logoPosition,
      logo_width_inches: logoWidthInches,
      image_column: imageCol || null,
      image_position: imagePosition,
      max_slides: maxSlides > 0 ? maxSlides : null,
    };
  };

  const handleGenerate = async () => {
    if (!isExportReady) return;
    setError(null);
    setBusyMessage("Đang tạo bài trình chiếu PowerPoint...");
    try {
      const res = await generateDeck(buildGeneratePayload());
      setGeneratedDeck(res);
      notify(`Đã tạo ${res.slide_count} slide trong ${res.elapsed_ms} ms (${formatBytes(res.size_bytes)})`);
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "Lỗi khi tạo file PowerPoint.");
    } finally {
      setBusyMessage(null);
    }
  };

  const handleBatchZip = async () => {
    if (!isExportReady) return;
    setError(null);
    setBusyMessage("Đang xuất song song ZIP từ tất cả các sheet...");
    try {
      const finalName = zipName.toLowerCase().endsWith(".zip") ? zipName : `${zipName}.zip`;
      const blob = await generateBatchZipBlob(buildGeneratePayload(), finalName);
      triggerBlobDownload(blob, finalName);
      notify(`Đã tải xong ${finalName}`);
    } catch (ex: unknown) {
      setError(ex instanceof Error ? ex.message : "Lỗi khi tạo file ZIP.");
    } finally {
      setBusyMessage(null);
    }
  };

  const activeStep = generatedDeck ? 3 : hasShapeMapping ? 2 : dataset ? 1 : 0;
  const maxPreviewGroups = dataset
    ? Math.max(1, Math.ceil(dataset.preview_rows.length / Math.max(rowsPerSlide, 1)))
    : 1;
  const selectedShape = slideInspect?.shapes.find((s) => s.shape_id === selectedShapeId) || null;
  const selectedAssigned = selectedShape ? shapeMap[String(selectedShape.shape_id)] || [] : [];
  const sortedShapes = useMemo(() => {
    if (!slideInspect) return [];
    return [...slideInspect.shapes].sort((a, b) => a.top - b.top || a.left - b.left);
  }, [slideInspect]);

  const savedEntry = meta?.saved_templates.find((t) => t.filename === selectedSavedFilename);

  return (
    <div className="app-shell">
      <header className="app-header">
        <div className="brand">
          <div className="brand-icon" aria-hidden="true">
            <img src="/favicon.svg" alt="" width={40} height={40} />
          </div>
          <div>
            <h1>Excel to PowerPoint Studio</h1>
            <p>Kéo thả trực tiếp từ Excel / Sheets lên slide mẫu, xem dữ liệu & hiệu ứng tức thì</p>
          </div>
        </div>
        <div className="header-badge">
          <Layers size={14} />
          {busyMessage ? busyMessage : "FastAPI v2 · Sẵn sàng"}
        </div>
      </header>

      <div className="steps-bar">
        {["1. Nguồn dữ liệu", "2. Chọn mẫu slide", "3. Ánh xạ trực tiếp", "4. Xuất & xem trước"].map(
          (label, idx) => (
            <div
              key={label}
              className={`step-item ${idx < activeStep ? "done" : idx === activeStep ? "active" : ""}`}
            >
              <span className="step-num">{idx < activeStep ? <Check size={12} /> : idx + 1}</span>
              <span>{label}</span>
            </div>
          ),
        )}
      </div>

      {error && (
        <div className="error-banner">
          <span>{error}</span>
          <button type="button" className="icon-btn" onClick={() => setError(null)}>
            <X size={14} />
          </button>
        </div>
      )}

      {toast && (
        <div className="toast-banner">
          <span>{toast}</span>
          <button type="button" className="icon-btn" onClick={() => setToast(null)}>
            <X size={14} />
          </button>
        </div>
      )}

      <div className="workspace-grid">
        {/* LEFT CONFIG RAIL */}
        <aside className="left-rail">
          {/* 1. Data Source */}
          <section className="card">
            <div className="card-header">
              <h2 className="card-title">Nguồn dữ liệu</h2>
              {dataset && (
                <span className="muted-note">
                  {dataset.row_count} dòng · {dataset.columns.length} cột
                </span>
              )}
            </div>
            <div className="segmented">
              <button
                type="button"
                className={dataSource === "file" ? "active" : ""}
                onClick={() => setDataSource("file")}
              >
                Excel / CSV
              </button>
              <button
                type="button"
                className={dataSource === "gsheet" ? "active" : ""}
                onClick={() => setDataSource("gsheet")}
              >
                Google Sheets
              </button>
            </div>

            {dataSource === "file" ? (
              <label
                className="dropzone"
                onDragOver={(e) => e.preventDefault()}
                onDrop={(e) => {
                  e.preventDefault();
                  const file = e.dataTransfer.files?.[0];
                  if (file) handleDataUpload(file);
                }}
              >
                <FileSpreadsheet size={20} />
                <span>{dataset ? `Đổi file (${dataset.file_name})` : "Chọn hoặc kéo thả file .xlsx / .csv"}</span>
                <input
                  type="file"
                  accept=".xlsx,.csv"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) handleDataUpload(f);
                    e.target.value = "";
                  }}
                />
              </label>
            ) : (
              <div className="field">
                <label>URL hoặc Sheet ID (công khai / Publish to web)</label>
                <input
                  className="input"
                  placeholder="https://docs.google.com/spreadsheets/d/..."
                  value={gsheetInput}
                  onChange={(e) => setGsheetInput(e.target.value)}
                />
                <button
                  type="button"
                  className="btn btn-primary btn-sm"
                  disabled={!gsheetInput.trim() || Boolean(busyMessage)}
                  onClick={handleGoogleSheetLoad}
                >
                  Tải dữ liệu Google Sheets
                </button>
              </div>
            )}

            {dataset && dataset.sheets.length > 1 && (
              <div className="field" style={{ marginTop: 10 }}>
                <label>Chọn sheet ({dataset.sheets.length} sheet)</label>
                <select
                  className="select"
                  value={dataset.current_sheet}
                  onChange={(e) => handleSheetChange(e.target.value)}
                >
                  {dataset.sheets.map((s) => (
                    <option key={s} value={s}>
                      {s}
                    </option>
                  ))}
                </select>
              </div>
            )}

            {dataset && (
              <div style={{ marginTop: 10 }}>
                <button
                  type="button"
                  className="collapsible-head"
                  onClick={() => setShowDataPreview((v) => !v)}
                >
                  <span className="muted-note">Xem trước bảng dữ liệu (30 dòng đầu)</span>
                  {showDataPreview ? <ChevronUp size={15} /> : <ChevronDown size={15} />}
                </button>
                {showDataPreview && (
                  <div className="table-wrap">
                    <table className="data-table">
                      <thead>
                        <tr>
                          <th>#</th>
                          {dataset.columns.map((c) => (
                            <th key={c}>{c}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {dataset.preview_rows.slice(0, 20).map((row, idx) => (
                          <tr key={idx}>
                            <td>{idx + 1}</td>
                            {dataset.columns.map((c) => (
                              <td key={c} title={row[c]}>
                                {row[c]}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}
          </section>

          {/* 2. Template Selector */}
          <section className="card">
            <h2 className="card-title">Mẫu PowerPoint</h2>
            <p className="card-sub">Chọn mẫu tích hợp, thư viện đã lưu hoặc tải file .pptx riêng.</p>
            <div className="segmented">
              <button
                type="button"
                className={templateMode === "upload" ? "active" : ""}
                onClick={() => handleTemplateModeChange("upload")}
              >
                Upload
              </button>
              <button
                type="button"
                className={templateMode === "saved" ? "active" : ""}
                disabled={!meta?.saved_templates.length}
                onClick={() => handleTemplateModeChange("saved")}
              >
                Đã lưu
              </button>
              <button
                type="button"
                className={templateMode === "builtin" ? "active" : ""}
                onClick={() => handleTemplateModeChange("builtin")}
              >
                Có sẵn
              </button>
              <button
                type="button"
                className={templateMode === "none" ? "active" : ""}
                onClick={() => handleTemplateModeChange("none")}
              >
                Mặc định
              </button>
            </div>

            {templateMode === "upload" && (
              <>
                <label className="dropzone">
                  <Upload size={18} />
                  <span>{templateInfo?.name ? `Đổi mẫu (${templateInfo.name})` : "Tải lên file template .pptx"}</span>
                  <input
                    type="file"
                    accept=".pptx"
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      if (f) handleTemplateUpload(f);
                      e.target.value = "";
                    }}
                  />
                </label>
                {templateInfo?.template_id && (
                  <button
                    type="button"
                    className="btn btn-sm btn-block"
                    style={{ marginTop: 8 }}
                    onClick={handleSaveTemplate}
                  >
                    <BookmarkPlus size={14} /> Lưu vào thư viện
                  </button>
                )}
              </>
            )}

            {templateMode === "saved" && meta && (
              <div className="field">
                <label>Template trong thư viện ({meta.saved_templates.length})</label>
                <div className="template-gallery-grid">
                  {meta.saved_templates.map((t) => {
                    const active = selectedSavedFilename === t.filename;
                    const canDelete = t.deletable !== false;
                    return (
                      <div
                        key={t.filename}
                        className={`template-thumb-card ${active ? "active" : ""}`}
                        role="button"
                        tabIndex={0}
                        title="Nhấn để chọn · Double-click để phóng to xem chi tiết"
                        onClick={async () => {
                          setSelectedSavedFilename(t.filename);
                          setConfirmDeleteFilename(null);
                          try {
                            const tpl = await selectTemplate("saved", t.filename);
                            applyTemplateResponse(tpl);
                          } catch (ex: unknown) {
                            setError(ex instanceof Error ? ex.message : "Không thể tải template.");
                          }
                        }}
                        onKeyDown={async (e) => {
                          if (e.key === "Enter" || e.key === " ") {
                            e.preventDefault();
                            setSelectedSavedFilename(t.filename);
                            const tpl = await selectTemplate("saved", t.filename);
                            applyTemplateResponse(tpl);
                          }
                        }}
                        onDoubleClick={(e) => {
                          e.stopPropagation();
                          setZoomedTemplate({
                            kind: "saved",
                            id: t.filename,
                            name: t.name,
                            description: t.managed ? "Template do bạn lưu trong thư viện" : "Template có sẵn trong thư mục templates/",
                            deletable: canDelete,
                            slide: 0,
                          });
                        }}
                      >
                        <div className="template-thumb-img-wrap">
                          <img
                            src={savedTemplateThumbnailUrl(t.filename, 0, 360)}
                            alt={t.name}
                            loading="lazy"
                          />
                          {canDelete && (
                            <button
                              type="button"
                              className="template-delete-icon"
                              title={`Xóa template "${t.name}"`}
                              onClick={(e) => {
                                e.stopPropagation();
                                setConfirmDeleteFilename(t.filename);
                              }}
                            >
                              <Trash2 size={12} />
                            </button>
                          )}
                        </div>
                        <div className="template-thumb-meta">
                          <strong>{t.name}</strong>
                          <span>{t.managed ? "Tự lưu" : "Thư mục templates"}</span>
                        </div>
                      </div>
                    );
                  })}
                </div>

                {confirmDeleteFilename ? (
                  <div className="confirm-delete-bar">
                    <span>
                      Xóa <strong>{confirmDeleteFilename}</strong>?
                    </span>
                    <div style={{ display: "flex", gap: 6 }}>
                      <button
                        type="button"
                        className="btn btn-danger btn-sm"
                        onClick={() => handleDeleteSavedTemplate(confirmDeleteFilename)}
                      >
                        Xóa ngay
                      </button>
                      <button
                        type="button"
                        className="btn btn-sm"
                        onClick={() => setConfirmDeleteFilename(null)}
                      >
                        Hủy
                      </button>
                    </div>
                  </div>
                ) : (
                  savedEntry && savedEntry.deletable !== false && (
                    <button
                      type="button"
                      className="btn btn-danger btn-sm btn-block"
                      style={{ marginTop: 8 }}
                      onClick={() => setConfirmDeleteFilename(savedEntry.filename)}
                    >
                      <Trash2 size={13} /> Xóa template đang chọn ({savedEntry.name})
                    </button>
                  )
                )}
              </div>
            )}

            {templateMode === "builtin" && meta && (
              <div className="field">
                <label>Thư viện mẫu giảng dạy & trình chiếu</label>
                <div className="template-filter-pills">
                  {[
                    { id: "all", label: "Tất cả" },
                    { id: "teaching", label: "Giảng dạy ✦" },
                    { id: "general", label: "Tổng hợp" },
                  ].map((tab) => (
                    <button
                      key={tab.id}
                      type="button"
                      className={`filter-pill-btn ${templateCategoryFilter === tab.id ? "active" : ""}`}
                      onClick={() => setTemplateCategoryFilter(tab.id as "all" | "teaching" | "general")}
                    >
                      {tab.label}
                    </button>
                  ))}
                </div>

                <div className="template-gallery-grid">
                  {meta.builtin_templates
                    .filter((t) => {
                      if (templateCategoryFilter === "teaching") {
                        return (t.category || "").includes("Giảng dạy");
                      }
                      if (templateCategoryFilter === "general") {
                        return !(t.category || "").includes("Giảng dạy");
                      }
                      return true;
                    })
                    .map((t) => {
                      const active = selectedBuiltinKey === t.key;
                      return (
                        <button
                          key={t.key}
                          type="button"
                          className={`template-thumb-card ${active ? "active" : ""}`}
                          title={`${t.description}\n(Double-click để phóng to xem chi tiết)`}
                          onClick={async () => {
                            setSelectedBuiltinKey(t.key);
                            if (t.recommended_rows_per_slide) {
                              setRowsPerSlide(t.recommended_rows_per_slide);
                              setPreviewGroupIndex(0);
                            }
                            try {
                              const tpl = await selectTemplate("builtin", t.key);
                              applyTemplateResponse(tpl);
                            } catch (ex: unknown) {
                              setError(ex instanceof Error ? ex.message : "Không thể nạp mẫu tích hợp.");
                            }
                          }}
                          onDoubleClick={(e) => {
                            e.stopPropagation();
                            setZoomedTemplate({
                              kind: "builtin",
                              id: t.key,
                              name: t.name,
                              description: t.description,
                              hasAnimations: t.has_animations,
                              slide: 1,
                            });
                          }}
                        >
                          <div className="template-thumb-img-wrap">
                            <img
                              src={builtinTemplateThumbnailUrl(t.key, 1, 360)}
                              alt={t.name}
                              loading="lazy"
                            />
                            {t.has_animations && (
                              <span className="template-anim-badge">✦ Hiệu ứng</span>
                            )}
                          </div>
                          <div className="template-thumb-meta">
                            <strong>{t.name}</strong>
                            <span>{t.category || "Tổng hợp"}</span>
                          </div>
                        </button>
                      );
                    })}
                </div>

                {(() => {
                  const activeTpl = meta.builtin_templates.find((t) => t.key === selectedBuiltinKey);
                  if (!activeTpl) return null;
                  return (
                    <div className="template-active-desc">
                      {activeTpl.has_animations && (
                        <span
                          className="status-chip ready"
                          style={{ width: "fit-content", marginBottom: 4, fontSize: 11 }}
                        >
                          ✦ Có hiệu ứng chuyển slide & mở đáp án khi click
                        </span>
                      )}
                      <span className="muted-note">{activeTpl.description}</span>
                    </div>
                  );
                })()}
              </div>
            )}

            {templateInfo && templateInfo.slides.length > 0 && (
              <div className="row-2" style={{ marginTop: 10 }}>
                <div className="field">
                  <label>Slide bìa (Cover)</label>
                  <select
                    className="select"
                    value={coverIndex}
                    onChange={(e) => setCoverIndex(Number(e.target.value))}
                  >
                    {templateInfo.slides.map((s) => (
                      <option key={s.index} value={s.index}>
                        {s.index}: {s.title}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="field">
                  <label>Slide nội dung (Body)</label>
                  <select
                    className="select"
                    value={bodyIndex}
                    onChange={(e) => {
                      setBodyIndex(Number(e.target.value));
                      setShapeMap({});
                      setShapeFontSizes({});
                    }}
                  >
                    {templateInfo.slides.map((s) => (
                      <option key={s.index} value={s.index}>
                        {s.index}: {s.title}
                      </option>
                    ))}
                  </select>
                </div>
              </div>
            )}
          </section>

          {/* 3. Content & Presentation Settings */}
          {dataset && (
            <section className="card">
              <h2 className="card-title">Nội dung bộ slide</h2>
              <div className="field" style={{ marginTop: 8 }}>
                <label>Tên bộ slide</label>
                <input
                  className="input"
                  value={deckTitle}
                  onChange={(e) => setDeckTitle(e.target.value)}
                />
              </div>
              <div className="row-2">
                <div className="field">
                  <label>Cột tiêu đề</label>
                  <select
                    className="select"
                    value={titleCol}
                    onChange={(e) => setTitleCol(e.target.value)}
                  >
                    {dataset.columns.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="field">
                  <label>Cột phụ đề</label>
                  <select
                    className="select"
                    value={subtitleCol}
                    onChange={(e) => setSubtitleCol(e.target.value)}
                  >
                    <option value="">(Không dùng)</option>
                    {dataset.columns.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div className="row-2" style={{ marginTop: 8 }}>
                <div className="field">
                  <label>Cột hình minh họa (URL / path)</label>
                  <select
                    className="select"
                    value={imageCol}
                    onChange={(e) => setImageCol(e.target.value)}
                  >
                    <option value="">(Không chèn hình)</option>
                    {dataset.columns.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="field">
                  <label>Vị trí hình minh họa</label>
                  <select
                    className="select"
                    disabled={!imageCol}
                    value={imagePosition}
                    onChange={(e) => setImagePosition(e.target.value)}
                  >
                    {(
                      meta?.image_positions || [
                        { label: "Khung phải", value: "right_panel" },
                        { label: "Góc dưới phải", value: "bottom_right" },
                      ]
                    ).map((p) => (
                      <option key={p.value} value={p.value}>
                        {p.label}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div className="field">
                <label>Cột nội dung bullet (khi không map tay)</label>
                <div className="pill-list">
                  {dataset.columns
                    .filter((c) => c !== titleCol)
                    .map((col) => {
                      const active = contentCols.includes(col);
                      return (
                        <button
                          key={col}
                          type="button"
                          className={`col-pill ${active ? "used" : ""}`}
                          onClick={() =>
                            setContentCols((prev) =>
                              prev.includes(col) ? prev.filter((x) => x !== col) : [...prev, col],
                            )
                          }
                        >
                          {col}
                        </button>
                      );
                    })}
                </div>
              </div>

              <div style={{ marginTop: 12, paddingTop: 10, borderTop: "1px solid var(--border)" }}>
                <button
                  type="button"
                  className="collapsible-head"
                  onClick={() => setShowSettings((v) => !v)}
                >
                  <span style={{ display: "inline-flex", alignItems: "center", gap: 6, fontSize: 12.5 }}>
                    <Sliders size={14} /> Cài đặt nâng cao (Logo, tự chuyển slide, giao diện)
                  </span>
                  {showSettings ? <ChevronUp size={15} /> : <ChevronDown size={15} />}
                </button>
                {showSettings && meta && (
                  <div style={{ marginTop: 10 }}>
                    <div className="row-2">
                      <div className="field">
                        <label>Chủ đề màu</label>
                        <select
                          className="select"
                          value={themeName}
                          onChange={(e) => setThemeName(e.target.value)}
                        >
                          {meta.themes.map((t) => (
                            <option key={t} value={t}>
                              {t}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div className="field">
                        <label>Kiểu bố cục</label>
                        <select
                          className="select"
                          value={layoutMode}
                          onChange={(e) => setLayoutMode(e.target.value)}
                        >
                          {meta.layout_modes.map((m) => (
                            <option key={m} value={m}>
                              {m}
                            </option>
                          ))}
                        </select>
                      </div>
                    </div>
                    <div className="row-2">
                      <div className="field">
                        <label>Kiểu nền</label>
                        <select
                          className="select"
                          value={backgroundStyle}
                          onChange={(e) => setBackgroundStyle(e.target.value)}
                        >
                          {meta.background_styles.map((b) => (
                            <option key={b} value={b}>
                              {b}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div className="field">
                        <label>Số slide tối đa (0 = hết)</label>
                        <input
                          type="number"
                          className="input"
                          min={0}
                          value={maxSlides}
                          onChange={(e) => setMaxSlides(Math.max(0, Number(e.target.value)))}
                        />
                      </div>
                    </div>

                    <label className="checkbox-row">
                      <input
                        type="checkbox"
                        checked={enableAutoAdvance}
                        onChange={(e) => setEnableAutoAdvance(e.target.checked)}
                      />
                      Tự động chuyển slide (giây)
                    </label>
                    {enableAutoAdvance && (
                      <input
                        type="number"
                        className="input"
                        min={1}
                        max={60}
                        step={0.5}
                        style={{ marginTop: 6 }}
                        value={autoAdvanceSeconds}
                        onChange={(e) => setAutoAdvanceSeconds(Number(e.target.value))}
                      />
                    )}

                    <label className="checkbox-row" style={{ marginTop: 10 }}>
                      <input
                        type="checkbox"
                        checked={useDefaultLogo}
                        onChange={(e) => setUseDefaultLogo(e.target.checked)}
                      />
                      Dùng logo trên mỗi slide ({uploadedLogo ? uploadedLogo.name : meta.default_logo.name || "chưa có"})
                    </label>
                    <div className="row-2" style={{ marginTop: 8 }}>
                      <div className="field">
                        <label>Vị trí logo</label>
                        <select
                          className="select"
                          value={logoPosition}
                          onChange={(e) => setLogoPosition(e.target.value)}
                        >
                          {meta.logo_positions.map((p) => (
                            <option key={p.value} value={p.value}>
                              {p.label}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div className="field">
                        <label>Rộng logo (inch)</label>
                        <input
                          type="number"
                          className="input"
                          min={0.2}
                          max={4}
                          step={0.1}
                          value={logoWidthInches}
                          onChange={(e) => setLogoWidthInches(Number(e.target.value))}
                        />
                      </div>
                    </div>
                    <label className="btn btn-sm btn-block" style={{ marginTop: 8 }}>
                      <Upload size={13} /> {uploadedLogo ? `Đổi logo (${uploadedLogo.name})` : "Tải lên logo riêng"}
                      <input
                        type="file"
                        accept=".png,.jpg,.jpeg,.webp"
                        style={{ display: "none" }}
                        onChange={async (e) => {
                          const f = e.target.files?.[0];
                          if (!f) return;
                          try {
                            const res = await uploadLogoFile(f);
                            setUploadedLogo(res);
                            setUseDefaultLogo(true);
                            notify(`Đã tải logo ${res.name}`);
                          } catch (ex: unknown) {
                            setError(ex instanceof Error ? ex.message : "Lỗi tải logo.");
                          }
                          e.target.value = "";
                        }}
                      />
                    </label>
                  </div>
                )}
              </div>
            </section>
          )}
        </aside>

        {/* MAIN INTERACTIVE WORKSPACE */}
        <main>
          {!dataset ? (
            <section className="card empty-state">
              <FileSpreadsheet size={42} color="#7b8cff" />
              <h2>Bắt đầu bằng cách tải file Excel/CSV hoặc Google Sheets</h2>
              <p>
                Sau khi nạp dữ liệu, bạn có thể kéo trực tiếp từng cột thả vào đúng khung văn bản trên slide
                mẫu và xem kết quả dữ liệu thật ngay lập tức.
              </p>
            </section>
          ) : (
            <>
              <section className="card">
                <div className="card-header">
                  <div>
                    <h2 className="card-title">Ánh xạ trực tiếp lên slide mẫu</h2>
                    <p className="card-sub" style={{ marginBottom: 0 }}>
                      Kéo cột dữ liệu bên phải thả thẳng vào bất kỳ khung nào trên slide, hoặc click vùng để chọn nhanh.
                    </p>
                  </div>
                  <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                    <input
                      ref={presetInputRef}
                      type="file"
                      accept=".json"
                      style={{ display: "none" }}
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        if (f) handleImportPreset(f);
                        e.target.value = "";
                      }}
                    />
                    <button
                      type="button"
                      className="btn btn-sm"
                      onClick={() => presetInputRef.current?.click()}
                    >
                      <FolderOpen size={14} /> Nạp Preset
                    </button>
                    <button
                      type="button"
                      className="btn btn-sm"
                      disabled={!templateInfo?.template_id}
                      onClick={handleExportPreset}
                    >
                      <Download size={14} /> Lưu Preset
                    </button>
                    <button
                      type="button"
                      className="btn btn-sm"
                      disabled={!hasShapeMapping && !Object.keys(shapeFontSizes).length}
                      onClick={() => {
                        setShapeMap({});
                        setShapeFontSizes({});
                      }}
                    >
                      <RotateCcw size={14} /> Xóa ánh xạ
                    </button>
                  </div>
                </div>

                {templateInfo?.template_id && slideInspect ? (
                  <>
                    <div className="studio-toolbar">
                      <div className="field">
                        <label>Nối nhiều cột bằng</label>
                        <select
                          className="select"
                          value={separator}
                          onChange={(e) => setSeparator(e.target.value)}
                        >
                          {(meta?.separators || [{ label: "Xuống dòng", value: "\n" }]).map((s) => (
                            <option key={s.label} value={s.value}>
                              {s.label}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div className="field">
                        <label>Font chữ đầu ra</label>
                        <select
                          className="select"
                          value={textFontName}
                          onChange={(e) => setTextFontName(e.target.value)}
                        >
                          {(meta?.fonts || ["Giữ font template"]).map((f) => (
                            <option key={f} value={f}>
                              {f}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div className="field" style={{ minWidth: 100, maxWidth: 120 }}>
                        <label>Số dòng / slide</label>
                        <input
                          type="number"
                          className="input"
                          min={1}
                          max={20}
                          value={rowsPerSlide}
                          onChange={(e) => {
                            setRowsPerSlide(Math.max(1, Math.min(20, Number(e.target.value) || 1)));
                            setPreviewGroupIndex(0);
                          }}
                        />
                      </div>
                      <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 8 }}>
                        <label className="checkbox-row" style={{ marginTop: 0 }}>
                          <input
                            type="checkbox"
                            checked={showLiveData}
                            onChange={(e) => setShowLiveData(e.target.checked)}
                          />
                          <Eye size={14} /> Xem dữ liệu thật trên slide
                        </label>
                      </div>
                    </div>

                    {slideInspect.shapes.length === 0 ? (
                      <p className="muted-note">Slide nội dung mẫu không có vùng văn bản nào để ánh xạ.</p>
                    ) : (
                      <>
                        <div className="studio-split">
                          {/* Interactive Live Canvas */}
                          <div>
                            <div className="pane-label">
                              <span>Khung slide mẫu (kéo thả trực tiếp)</span>
                              {showLiveData && (
                                <span style={{ display: "inline-flex", alignItems: "center", gap: 6 }}>
                                  <button
                                    type="button"
                                    className="icon-btn"
                                    disabled={previewGroupIndex <= 0}
                                    onClick={() => setPreviewGroupIndex((i) => Math.max(0, i - 1))}
                                  >
                                    <ChevronLeft size={13} />
                                  </button>
                                  <span style={{ fontWeight: 600, textTransform: "none" }}>
                                    Slide thử {previewGroupIndex + 1}/{maxPreviewGroups}
                                  </span>
                                  <button
                                    type="button"
                                    className="icon-btn"
                                    disabled={previewGroupIndex >= maxPreviewGroups - 1}
                                    onClick={() =>
                                      setPreviewGroupIndex((i) => Math.min(maxPreviewGroups - 1, i + 1))
                                    }
                                  >
                                    <ChevronRight size={13} />
                                  </button>
                                </span>
                              )}
                            </div>

                            <SlideCanvas
                              inspect={slideInspect}
                              selectedShapeId={selectedShapeId}
                              shapeMap={shapeMap}
                              separator={separator}
                              rowsPerSlide={rowsPerSlide}
                              previewRows={dataset.preview_rows}
                              previewGroupIndex={previewGroupIndex}
                              showLiveData={showLiveData}
                              imageColumn={imageCol}
                              imagePosition={imagePosition}
                              onSelectShape={setSelectedShapeId}
                              onDropColumn={assignColumnToShape}
                              onClearShape={clearShape}
                            />

                            <div className="shape-nav-grid">
                              {sortedShapes.map((shape) => {
                                const assigned = shapeMap[String(shape.shape_id)] || [];
                                return (
                                  <button
                                    key={shape.shape_id}
                                    type="button"
                                    className={[
                                      "shape-nav-btn",
                                      assigned.length ? "mapped" : "",
                                      selectedShapeId === shape.shape_id ? "selected" : "",
                                    ]
                                      .filter(Boolean)
                                      .join(" ")}
                                    onClick={() => setSelectedShapeId(shape.shape_id)}
                                  >
                                    <strong>
                                      Vùng #{shape.index} {assigned.length ? `(${assigned.length})` : ""}
                                    </strong>
                                    <small>
                                      {assigned.length
                                        ? assigned.join(", ")
                                        : shape.text || "(rỗng)"}
                                    </small>
                                  </button>
                                );
                              })}
                            </div>
                          </div>

                          {/* Column Palette & Selected Shape Inspector */}
                          <div>
                            <div className="inspector-box">
                              <div className="pane-label">
                                <span>Cột dữ liệu ({assignableColumns.length})</span>
                                <span style={{ textTransform: "none", fontWeight: 500 }}>
                                  Kéo thả vào slide hoặc nhấn để gán
                                </span>
                              </div>
                              {assignableColumns.length > 8 && (
                                <input
                                  className="input"
                                  placeholder="Tìm nhanh tên cột..."
                                  style={{ marginBottom: 8 }}
                                  value={columnFilter}
                                  onChange={(e) => setColumnFilter(e.target.value)}
                                />
                              )}
                              <div className="col-palette">
                                {filteredColumns.map((col) => {
                                  const isUsed = usedColumnSet.has(col);
                                  return (
                                    <button
                                      key={col}
                                      type="button"
                                      draggable
                                      className={`col-pill ${isUsed ? "used" : ""}`}
                                      onDragStart={(e) => {
                                        e.dataTransfer.setData("text/plain", col);
                                        e.dataTransfer.effectAllowed = "copy";
                                      }}
                                      onClick={() => {
                                        if (selectedShapeId !== null) {
                                          assignColumnToShape(selectedShapeId, col);
                                        }
                                      }}
                                      title="Kéo thả vào khung trên slide hoặc nhấn để gán vào vùng đang chọn"
                                    >
                                      <GripVertical size={12} />
                                      {col}
                                    </button>
                                  );
                                })}
                              </div>
                            </div>

                            {selectedShape && (
                              <div className="inspector-box">
                                <div className="selected-banner">
                                  <strong>Vùng #{selectedShape.index} đang chọn</strong>
                                  <span>
                                    Mẫu gốc: {selectedShape.text ? selectedShape.text.slice(0, 70) : "(trống)"}
                                  </span>
                                </div>

                                <div className="pane-label">
                                  <span>Cột đã gán ({selectedAssigned.length})</span>
                                </div>
                                {selectedAssigned.length === 0 ? (
                                  <p className="muted-note" style={{ margin: "4px 0 10px" }}>
                                    Chưa gán cột nào. Kéo thả từ danh sách trên hoặc nhấn vào tên cột.
                                  </p>
                                ) : (
                                  <div className="assigned-chip-list">
                                    {selectedAssigned.map((col, idx) => (
                                      <div key={col} className="assigned-chip">
                                        <span>{col}</span>
                                        <span className="chip-actions">
                                          <button
                                            type="button"
                                            className="icon-btn"
                                            disabled={idx === 0}
                                            onClick={() => moveColumnInShape(selectedShape.shape_id, idx, -1)}
                                          >
                                            <ArrowUp size={12} />
                                          </button>
                                          <button
                                            type="button"
                                            className="icon-btn"
                                            disabled={idx === selectedAssigned.length - 1}
                                            onClick={() => moveColumnInShape(selectedShape.shape_id, idx, 1)}
                                          >
                                            <ArrowDown size={12} />
                                          </button>
                                          <button
                                            type="button"
                                            className="icon-btn"
                                            onClick={() => removeColumnFromShape(selectedShape.shape_id, col)}
                                          >
                                            <X size={12} />
                                          </button>
                                        </span>
                                      </div>
                                    ))}
                                  </div>
                                )}

                                <div className="field">
                                  <label>Cỡ chữ riêng cho vùng này (pt — để 0 để giữ mặc định)</label>
                                  <input
                                    type="number"
                                    className="input"
                                    min={0}
                                    max={120}
                                    step={1}
                                    value={shapeFontSizes[String(selectedShape.shape_id)] || 0}
                                    onChange={(e) => {
                                      const val = Number(e.target.value);
                                      const sid = String(selectedShape.shape_id);
                                      setShapeFontSizes((prev) => {
                                        const copy = { ...prev };
                                        if (val > 0) copy[sid] = val;
                                        else delete copy[sid];
                                        return copy;
                                      });
                                    }}
                                  />
                                </div>

                                <label className="checkbox-row">
                                  <input
                                    type="checkbox"
                                    disabled={!hasShapeMapping}
                                    checked={revealShapes}
                                    onChange={(e) => setRevealShapes(e.target.checked)}
                                  />
                                  Hiệu ứng xuất hiện lần lượt các vùng đã gán
                                </label>
                              </div>
                            )}
                          </div>
                        </div>

                        {/* Summary Table */}
                        <div style={{ marginTop: 14 }}>
                          <div className="pane-label">
                            <span>Tổng quan ánh xạ ({Object.keys(shapeMap).length}/{sortedShapes.length} vùng đã gán)</span>
                          </div>
                          <div className="table-wrap">
                            <table className="data-table">
                              <thead>
                                <tr>
                                  <th>Vùng</th>
                                  <th>Nội dung mẫu</th>
                                  <th>Cột dữ liệu được gán</th>
                                  <th>Cỡ chữ</th>
                                </tr>
                              </thead>
                              <tbody>
                                {sortedShapes.map((s) => {
                                  const cols = shapeMap[String(s.shape_id)] || [];
                                  const pt = shapeFontSizes[String(s.shape_id)];
                                  return (
                                    <tr
                                      key={s.shape_id}
                                      className={cols.length ? "mapped-row" : ""}
                                      style={{ cursor: "pointer" }}
                                      onClick={() => setSelectedShapeId(s.shape_id)}
                                    >
                                      <td>Vùng #{s.index}</td>
                                      <td>{s.text || "(rỗng)"}</td>
                                      <td>{cols.length ? cols.join(", ") : "Chưa gán"}</td>
                                      <td>{pt ? `${pt} pt` : "Mặc định"}</td>
                                    </tr>
                                  );
                                })}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      </>
                    )}
                  </>
                ) : (
                  <div style={{ padding: "6px 0" }}>
                    <div
                      style={{
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        flexWrap: "wrap",
                        gap: 8,
                        marginBottom: 12,
                      }}
                    >
                      <span className="status-chip ready">
                        ✦ Tự động bố cục thẻ 16:9 · Chuyển slide Fade & mở từng thẻ khi click
                      </span>
                      <span className="muted-note">
                        Dự kiến:{" "}
                        <strong>
                          {Math.ceil(dataset.row_count / Math.max(1, rowsPerSlide)) + 1} slide
                        </strong>{" "}
                        (1 bìa + {Math.ceil(dataset.row_count / Math.max(1, rowsPerSlide))} nội dung · {rowsPerSlide}{" "}
                        dòng/slide)
                      </span>
                    </div>

                    {meta && (
                      <div className="studio-toolbar" style={{ marginBottom: 12 }}>
                        <div className="field" style={{ flex: "1 1 130px" }}>
                          <label>Chủ đề màu</label>
                          <select
                            className="select"
                            value={themeName}
                            onChange={(e) => setThemeName(e.target.value)}
                          >
                            {meta.themes.map((t) => (
                              <option key={t} value={t}>
                                {t}
                              </option>
                            ))}
                          </select>
                        </div>
                        <div className="field" style={{ flex: "1 1 170px" }}>
                          <label>Kiểu bố cục</label>
                          <select
                            className="select"
                            value={layoutMode}
                            disabled={rowsPerSlide > 1}
                            onChange={(e) => setLayoutMode(e.target.value)}
                          >
                            {meta.layout_modes.map((m) => (
                              <option key={m} value={m}>
                                {m === "auto"
                                  ? "auto (Tự chọn)"
                                  : m === "cards"
                                    ? "cards (Thẻ theo cột)"
                                    : m === "two_columns"
                                      ? "two_columns (2 cột)"
                                      : m === "quote"
                                        ? "quote (Trích dẫn)"
                                        : "bullets (Danh sách)"}
                              </option>
                            ))}
                          </select>
                        </div>
                        <div className="field" style={{ flex: "1 1 125px" }}>
                          <label>Kiểu nền</label>
                          <select
                            className="select"
                            value={backgroundStyle}
                            onChange={(e) => setBackgroundStyle(e.target.value)}
                          >
                            {meta.background_styles.map((b) => (
                              <option key={b} value={b}>
                                {b}
                              </option>
                            ))}
                          </select>
                        </div>
                        <div className="field" style={{ minWidth: 155 }}>
                          <label>Số dòng / slide (1–20)</label>
                          <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                            <input
                              type="number"
                              className="input"
                              style={{ width: 64 }}
                              min={1}
                              max={20}
                              value={rowsPerSlide}
                              onChange={(e) => {
                                setRowsPerSlide(Math.max(1, Math.min(20, Number(e.target.value) || 1)));
                                setDefaultSampleIndex(0);
                              }}
                            />
                            {[1, 2, 4, 6].map((presetNum) => (
                              <button
                                key={presetNum}
                                type="button"
                                className={`btn btn-sm ${rowsPerSlide === presetNum ? "btn-primary" : ""}`}
                                style={{ padding: "5px 7px" }}
                                onClick={() => {
                                  setRowsPerSlide(presetNum);
                                  setDefaultSampleIndex(0);
                                }}
                              >
                                {presetNum}
                              </button>
                            ))}
                          </div>
                        </div>
                      </div>
                    )}

                    {/* Manual 1-slide sample preview (only renders on button click) */}
                    <div>
                      <div className="pane-label" style={{ flexWrap: "wrap", gap: 8 }}>
                        <span>Xem mẫu 1 slide (nhấn nút để tạo, double-click ảnh để phóng to)</span>
                        <span style={{ display: "inline-flex", alignItems: "center", gap: 6 }}>
                          <button
                            type="button"
                            className={`btn btn-sm ${!defaultSampleUrl || defaultSampleDirty ? "btn-primary" : ""}`}
                            disabled={defaultSampleLoading}
                            onClick={() => handleRenderDefaultSample(defaultSampleIndex)}
                          >
                            <Eye size={14} />
                            {defaultSampleLoading
                              ? "Đang tạo mẫu..."
                              : defaultSampleUrl
                                ? defaultSampleDirty
                                  ? "Cập nhật mẫu 1 slide"
                                  : "Tạo lại mẫu"
                                : "Tạo ảnh xem mẫu 1 slide"}
                          </button>
                          {defaultSampleUrl && (
                            <>
                              <button
                                type="button"
                                className="icon-btn"
                                disabled={defaultSampleIndex <= 0 || defaultSampleLoading}
                                onClick={() => handleRenderDefaultSample(Math.max(0, defaultSampleIndex - 1))}
                              >
                                <ChevronLeft size={13} />
                              </button>
                              <span style={{ fontWeight: 600, textTransform: "none" }}>
                                {defaultSampleIndex + 1}/
                                {Math.max(1, Math.ceil(dataset.row_count / Math.max(1, rowsPerSlide)))}
                              </span>
                              <button
                                type="button"
                                className="icon-btn"
                                disabled={
                                  defaultSampleLoading ||
                                  defaultSampleIndex >=
                                    Math.max(1, Math.ceil(dataset.row_count / Math.max(1, rowsPerSlide))) - 1
                                }
                                onClick={() =>
                                  handleRenderDefaultSample(
                                    Math.min(
                                      Math.max(1, Math.ceil(dataset.row_count / Math.max(1, rowsPerSlide))) - 1,
                                      defaultSampleIndex + 1,
                                    ),
                                  )
                                }
                              >
                                <ChevronRight size={13} />
                              </button>
                            </>
                          )}
                        </span>
                      </div>

                      {defaultSampleDirty && defaultSampleUrl && (
                        <p className="muted-note" style={{ margin: "4px 0 6px", color: "#fbbf24" }}>
                          Cấu hình vừa thay đổi — nhấn <strong>Cập nhật mẫu 1 slide</strong> khi bạn chỉnh xong.
                        </p>
                      )}

                      {defaultSampleUrl ? (
                        <div className="preview-stage-wrapper" style={{ marginTop: 6, minHeight: 260 }}>
                          <img
                            src={defaultSampleUrl}
                            alt="Xem mẫu 1 slide mặc định"
                            className="preview-stage-img"
                            style={{ opacity: defaultSampleLoading ? 0.55 : 1, transition: "opacity 0.15s ease" }}
                            onDoubleClick={() => setZoomedSampleImage(defaultSampleUrl)}
                            title="Double-click để phóng to xem chi tiết"
                          />
                        </div>
                      ) : (
                        <div
                          className="preview-stage-wrapper"
                          style={{ marginTop: 6, minHeight: 160, padding: 24, flexDirection: "column", gap: 10 }}
                        >
                          <span className="muted-note">
                            Chỉnh xong Chủ đề màu, Kiểu bố cục, Số dòng/slide rồi nhấn nút bên dưới để xem thử 1 slide.
                          </span>
                          <button
                            type="button"
                            className="btn btn-primary btn-sm"
                            disabled={defaultSampleLoading}
                            onClick={() => handleRenderDefaultSample(0)}
                          >
                            <Eye size={14} /> {defaultSampleLoading ? "Đang tạo ảnh mẫu..." : "Tạo ảnh xem mẫu 1 slide"}
                          </button>
                        </div>
                      )}
                    </div>
                  </div>
                )}
              </section>

              {/* EXPORT FOOTER */}
              <section className="card export-card">
                <div className="card-header">
                  <h2 className="card-title">Xuất bản trình chiếu</h2>
                  <span className={`status-chip ${isExportReady ? "ready" : ""}`}>
                    {isExportReady ? "Sẵn sàng xuất file" : "Cần chọn cột nội dung hoặc ánh xạ"}
                  </span>
                </div>
                <div className="export-bar">
                  <div className="field" style={{ flex: "1 1 240px", marginBottom: 0 }}>
                    <label>Tên file tải xuống (.pptx)</label>
                    <input
                      className="input"
                      value={outputName}
                      onChange={(e) => setOutputName(e.target.value)}
                    />
                  </div>
                  {!dataset.is_csv && dataset.sheets.length > 1 && (
                    <>
                      <div className="field" style={{ flex: "1 1 200px", marginBottom: 0 }}>
                        <label>Tên file ZIP ({dataset.sheets.length} sheet)</label>
                        <input
                          className="input"
                          value={zipName}
                          onChange={(e) => setZipName(e.target.value)}
                        />
                      </div>
                      <button
                        type="button"
                        className="btn"
                        disabled={!isExportReady || Boolean(busyMessage)}
                        onClick={handleBatchZip}
                      >
                        <Archive size={15} /> Tạo ZIP tất cả sheet
                      </button>
                    </>
                  )}
                  <button
                    type="button"
                    className="btn btn-primary"
                    disabled={!isExportReady || Boolean(busyMessage)}
                    onClick={handleGenerate}
                  >
                    <Rocket size={15} /> Tạo file PowerPoint
                  </button>
                </div>
              </section>

              {/* GENERATED SLIDESHOW PREVIEW */}
              {generatedDeck && (
                <DeckPreviewer
                  deck={generatedDeck}
                  outputName={outputName}
                  defaultAutoPlaySeconds={enableAutoAdvance ? autoAdvanceSeconds : 3}
                />
              )}
            </>
          )}
        </main>
      </div>

      {/* Default-mode Sample Slide Zoom Lightbox */}
      {zoomedSampleImage && (
        <div
          className="template-lightbox"
          role="dialog"
          aria-modal="true"
          onClick={() => setZoomedSampleImage(null)}
        >
          <div className="template-lightbox-dialog" onClick={(e) => e.stopPropagation()}>
            <div className="template-lightbox-header">
              <strong>
                Xem mẫu slide mặc định · {themeName} ({rowsPerSlide} dòng/slide)
              </strong>
              <button
                type="button"
                className="icon-btn"
                onClick={() => setZoomedSampleImage(null)}
                title="Đóng (Esc)"
              >
                <X size={16} />
              </button>
            </div>
            <div className="template-lightbox-stage">
              <img src={zoomedSampleImage} alt="Mẫu slide mặc định phóng to" />
            </div>
          </div>
        </div>
      )}

      {/* Template Zoom Lightbox (opened via double-click on any template card) */}
      {zoomedTemplate && (
        <div
          className="template-lightbox"
          role="dialog"
          aria-modal="true"
          onClick={() => setZoomedTemplate(null)}
        >
          <div className="template-lightbox-dialog" onClick={(e) => e.stopPropagation()}>
            <div className="template-lightbox-header">
              <div>
                <strong>{zoomedTemplate.name}</strong>
                {zoomedTemplate.hasAnimations && (
                  <span className="status-chip ready" style={{ marginLeft: 8, padding: "2px 8px", fontSize: 11 }}>
                    ✦ Có hiệu ứng trình chiếu
                  </span>
                )}
                {zoomedTemplate.description && (
                  <p className="muted-note" style={{ margin: "4px 0 0" }}>
                    {zoomedTemplate.description}
                  </p>
                )}
              </div>
              <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                {zoomedTemplate.kind === "builtin" && (
                  <div className="segmented" style={{ marginBottom: 0 }}>
                    <button
                      type="button"
                      className={zoomedTemplate.slide === 0 ? "active" : ""}
                      onClick={() => setZoomedTemplate({ ...zoomedTemplate, slide: 0 })}
                    >
                      Slide bìa
                    </button>
                    <button
                      type="button"
                      className={zoomedTemplate.slide === 1 ? "active" : ""}
                      onClick={() => setZoomedTemplate({ ...zoomedTemplate, slide: 1 })}
                    >
                      Slide nội dung
                    </button>
                  </div>
                )}
                {zoomedTemplate.kind === "saved" && zoomedTemplate.deletable && (
                  <button
                    type="button"
                    className="btn btn-danger btn-sm"
                    onClick={() => handleDeleteSavedTemplate(zoomedTemplate.id)}
                  >
                    <Trash2 size={13} /> Xóa mẫu này
                  </button>
                )}
                <button
                  type="button"
                  className="btn btn-primary btn-sm"
                  onClick={async () => {
                    const target = zoomedTemplate;
                    setZoomedTemplate(null);
                    try {
                      if (target.kind === "builtin") {
                        setSelectedBuiltinKey(target.id);
                        const picked = meta?.builtin_templates.find((item) => item.key === target.id);
                        if (picked?.recommended_rows_per_slide) {
                          setRowsPerSlide(picked.recommended_rows_per_slide);
                          setPreviewGroupIndex(0);
                        }
                        const tpl = await selectTemplate("builtin", target.id);
                        applyTemplateResponse(tpl);
                      } else {
                        setSelectedSavedFilename(target.id);
                        const tpl = await selectTemplate("saved", target.id);
                        applyTemplateResponse(tpl);
                      }
                    } catch (ex: unknown) {
                      setError(ex instanceof Error ? ex.message : "Không thể chọn mẫu.");
                    }
                  }}
                >
                  Dùng mẫu này
                </button>
                <button
                  type="button"
                  className="icon-btn"
                  onClick={() => setZoomedTemplate(null)}
                  title="Đóng (Esc)"
                >
                  <X size={16} />
                </button>
              </div>
            </div>

            <div className="template-lightbox-stage">
              <img
                src={
                  zoomedTemplate.kind === "builtin"
                    ? builtinTemplateThumbnailUrl(zoomedTemplate.id, zoomedTemplate.slide, 1280)
                    : savedTemplateThumbnailUrl(zoomedTemplate.id, zoomedTemplate.slide, 1280)
                }
                alt={zoomedTemplate.name}
              />
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
