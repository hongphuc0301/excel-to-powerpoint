import type {
  AppMeta,
  DatasetResponse,
  GenerateDeckPayload,
  GenerateDeckResponse,
  ParsedPreset,
  SavedTemplate,
  TemplateSelectionResponse,
  TemplateSlideInspect,
} from "./types";

async function parseJsonOrThrow<T>(res: Response): Promise<T> {
  if (!res.ok) {
    let detail = `Lỗi HTTP ${res.status}`;
    try {
      const err = await res.json();
      if (err && typeof err.detail === "string") {
        detail = err.detail;
      }
    } catch {
      // ignore non-json errors
    }
    throw new Error(detail);
  }
  return (await res.json()) as T;
}

export async function fetchMeta(): Promise<AppMeta> {
  const res = await fetch("/api/meta");
  return parseJsonOrThrow<AppMeta>(res);
}

export async function uploadDataFile(file: File): Promise<DatasetResponse> {
  const form = new FormData();
  form.append("file", file);
  const res = await fetch("/api/data/upload", { method: "POST", body: form });
  return parseJsonOrThrow<DatasetResponse>(res);
}

export async function switchSheet(dataId: string, sheetName: string): Promise<DatasetResponse> {
  const params = new URLSearchParams({ name: sheetName });
  const res = await fetch(`/api/data/${encodeURIComponent(dataId)}/sheet?${params.toString()}`);
  return parseJsonOrThrow<DatasetResponse>(res);
}

export async function loadGoogleSheet(urlOrId: string): Promise<DatasetResponse> {
  const res = await fetch("/api/data/google-sheet", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ url_or_id: urlOrId }),
  });
  return parseJsonOrThrow<DatasetResponse>(res);
}

export async function uploadTemplateFile(file: File, saveToLibrary = false): Promise<TemplateSelectionResponse> {
  const form = new FormData();
  form.append("file", file);
  form.append("save_to_library", String(saveToLibrary));
  const res = await fetch("/api/templates/upload", { method: "POST", body: form });
  return parseJsonOrThrow<TemplateSelectionResponse>(res);
}

export async function saveTemplateToLibrary(
  templateId: string,
): Promise<{ saved_filename: string; saved_templates: SavedTemplate[] }> {
  const res = await fetch(`/api/templates/${encodeURIComponent(templateId)}/save`, { method: "POST" });
  return parseJsonOrThrow(res);
}

export async function selectTemplate(
  source: "builtin" | "saved" | "none",
  keyOrName = "",
): Promise<TemplateSelectionResponse> {
  const res = await fetch("/api/templates/select", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ source, key_or_name: keyOrName }),
  });
  return parseJsonOrThrow<TemplateSelectionResponse>(res);
}

export async function deleteSavedTemplate(
  filename: string,
): Promise<{ deleted: string; saved_templates: SavedTemplate[] }> {
  const res = await fetch(`/api/templates/saved/${encodeURIComponent(filename)}`, { method: "DELETE" });
  return parseJsonOrThrow(res);
}

export async function inspectTemplateSlide(
  templateId: string,
  slideIndex: number,
): Promise<TemplateSlideInspect> {
  const res = await fetch(`/api/templates/${encodeURIComponent(templateId)}/slides/${slideIndex}/inspect`);
  return parseJsonOrThrow<TemplateSlideInspect>(res);
}

export function templateSlideImageUrl(templateId: string, slideIndex: number): string {
  return `/api/templates/${encodeURIComponent(templateId)}/slides/${slideIndex}/image`;
}

export function builtinTemplateThumbnailUrl(key: string, slide = 1, width = 420): string {
  return `/api/templates/builtin/${encodeURIComponent(key)}/thumbnail?slide=${slide}&w=${width}`;
}

export function savedTemplateThumbnailUrl(filename: string, slide = 0, width = 420): string {
  return `/api/templates/saved/${encodeURIComponent(filename)}/thumbnail?slide=${slide}&w=${width}`;
}

export async function uploadLogoFile(file: File): Promise<{ logo_id: string; name: string; size_bytes: number }> {
  const form = new FormData();
  form.append("file", file);
  const res = await fetch("/api/logo/upload", { method: "POST", body: form });
  return parseJsonOrThrow(res);
}

export async function parsePresetFile(file: File): Promise<ParsedPreset> {
  const form = new FormData();
  form.append("file", file);
  const res = await fetch("/api/presets/parse", { method: "POST", body: form });
  return parseJsonOrThrow<ParsedPreset>(res);
}

export async function exportPresetBlob(payload: Record<string, unknown>): Promise<Blob> {
  const res = await fetch("/api/presets/export", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  if (!res.ok) {
    throw new Error("Không thể xuất preset JSON.");
  }
  return await res.blob();
}

export async function generateDeck(payload: GenerateDeckPayload): Promise<GenerateDeckResponse> {
  const res = await fetch("/api/deck/generate", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  return parseJsonOrThrow<GenerateDeckResponse>(res);
}

export async function previewSampleSlideBlob(
  payload: GenerateDeckPayload,
  sampleIndex = 0,
  width = 960,
  signal?: AbortSignal,
): Promise<Blob> {
  const params = new URLSearchParams({
    sample_index: String(sampleIndex),
    w: String(width),
  });
  const res = await fetch(`/api/deck/preview-sample?${params.toString()}`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
    signal,
  });
  if (!res.ok) {
    let detail = `Không thể xem mẫu slide (${res.status}).`;
    try {
      const err = await res.json();
      if (err && typeof err.detail === "string") {
        detail =
          res.status === 404 && err.detail === "Not Found"
            ? "Backend đang chạy bản cũ chưa có API xem mẫu — hãy khởi động lại uvicorn (nên thêm --reload)."
            : err.detail;
      }
    } catch {
      // ignore non-json error body
    }
    throw new Error(detail);
  }
  return await res.blob();
}

export function deckDownloadUrl(deckId: string, filename: string): string {
  const params = new URLSearchParams({ filename });
  return `/api/deck/${encodeURIComponent(deckId)}/download?${params.toString()}`;
}

export function deckSlidePreviewUrl(deckId: string, slideIndex: number, width = 1280): string {
  return `/api/deck/${encodeURIComponent(deckId)}/slides/${slideIndex}/preview?w=${width}`;
}

export async function generateBatchZipBlob(payload: GenerateDeckPayload, filename: string): Promise<Blob> {
  const params = new URLSearchParams({ filename });
  const res = await fetch(`/api/deck/batch-zip?${params.toString()}`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  if (!res.ok) {
    let detail = `Lỗi HTTP ${res.status}`;
    try {
      const err = await res.json();
      if (err && typeof err.detail === "string") detail = err.detail;
    } catch {
      // ignore
    }
    throw new Error(detail);
  }
  return await res.blob();
}
