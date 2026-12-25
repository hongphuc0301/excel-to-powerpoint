export interface BuiltinTemplate {
  key: string;
  name: string;
  description: string;
  category?: string;
  has_animations?: boolean;
  recommended_rows_per_slide?: number;
}

export interface SavedTemplate {
  filename: string;
  name: string;
  managed: boolean;
  deletable?: boolean;
  size_bytes: number;
}

export interface OptionItem {
  label: string;
  value: string;
}

export interface AppMeta {
  themes: string[];
  layout_modes: string[];
  background_styles: string[];
  builtin_templates: BuiltinTemplate[];
  saved_templates: SavedTemplate[];
  default_logo: { available: boolean; name: string };
  fonts: string[];
  separators: OptionItem[];
  logo_positions: OptionItem[];
  image_positions?: OptionItem[];
}

export interface DatasetResponse {
  data_id: string;
  file_name: string;
  is_csv: boolean;
  sheets: string[];
  current_sheet: string;
  columns: string[];
  row_count: number;
  preview_rows: Record<string, string>[];
  suggested: {
    title_col: string;
    content_cols: string[];
    subtitle_col: string | null;
  };
}

export interface TemplateSlideTitle {
  index: number;
  title: string;
}

export interface TemplateSelectionResponse {
  template_id: string | null;
  name: string;
  slides: TemplateSlideTitle[];
  slide_count: number;
  saved_filename?: string | null;
  saved_templates?: SavedTemplate[];
}

export interface TemplateShape {
  index: number;
  shape_id: number;
  name: string;
  text: string;
  is_label: boolean;
  left: number;
  top: number;
  width: number;
  height: number;
  slide_width: number;
  slide_height: number;
  font_size: number | null;
  left_pct: number;
  top_pct: number;
  width_pct: number;
  height_pct: number;
}

export interface TemplateSlideInspect {
  template_id: string;
  slide_index: number;
  slide_width: number;
  slide_height: number;
  aspect_ratio: number;
  shapes: TemplateShape[];
}

export interface ParsedPreset {
  version: number;
  template_name: string;
  template_cover_layout_index: number;
  template_body_layout_index: number;
  template_shape_column_map: Record<string, string[]>;
  template_shape_value_separator: string;
  template_shape_font_size_map: Record<string, number>;
  template_text_font_name: string | null;
  template_group_rows_per_slide: number;
  reveal_template_shapes: boolean;
  theme_name: string | null;
  layout_mode: string | null;
  background_style: string | null;
  auto_advance_seconds: number | null;
  logo_position: string | null;
  logo_width_inches: number | null;
}

export interface GenerateDeckPayload {
  data_id: string;
  sheet_name: string | null;
  template_id: string | null;
  deck_title: string;
  title_col: string;
  subtitle_col: string | null;
  content_cols: string[];
  theme_name: string;
  layout_mode: string;
  background_style: string;
  cover_index: number;
  body_index: number;
  shape_column_map: Record<string, string[]> | null;
  shape_value_separator: string;
  shape_font_size_map: Record<string, number> | null;
  text_font_name: string | null;
  rows_per_slide: number;
  reveal_shapes: boolean;
  auto_advance_seconds: number | null;
  logo_id: string | null;
  use_default_logo: boolean;
  logo_position: string;
  logo_width_inches: number;
  image_column: string | null;
  image_position: string;
  max_slides: number | null;
}

export interface GenerateDeckResponse {
  deck_id: string;
  slide_count: number;
  size_bytes: number;
  elapsed_ms: number;
}
