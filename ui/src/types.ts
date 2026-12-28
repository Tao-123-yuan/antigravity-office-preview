export interface EngineStatus {
  office: {
    available: boolean;
    word: boolean;
    powerpoint: boolean;
    label: string;
  };
  libreoffice: {
    available: boolean;
    path: string;
    label: string;
  };
}

export interface RecentFile {
  file_path: string;
  file_name: string;
  file_type: 'ppt' | 'word' | string;
  ext: string;
  page_count: number;
  engine_used: string;
  file_size: number;
  last_opened: string;
  exists?: boolean;
}

export interface QuickFolder {
  label: string;
  path: string;
}

export interface AppStateData {
  engines: EngineStatus;
  preferred_engine: 'auto' | 'office' | 'libreoffice';
  recent_files: RecentFile[];
  quick_folders: QuickFolder[];
  supported_extensions: string[];
  webp_supported: boolean;
}

export interface PageMeta {
  page: number;
  width: number;
  height: number;
  aspect: number;
  title: string;
  has_notes: boolean;
  is_hidden: boolean;
}

export interface OutlineItem {
  level: number;
  title: string;
  page: number;
}

export interface FileStatInfo {
  exists?: boolean;
  file_size: number;
  mtime_ns: number;
}

export interface DocumentMeta {
  doc_key: string;
  comment_key: string;
  file_path: string;
  file_name: string;
  file_type: 'ppt' | 'word' | string;
  ext: string;
  file_size: number;
  modified_at: string;
  title: string;
  author: string;
  page_count: number;
  pages: PageMeta[];
  outline: OutlineItem[];
  engine_requested: string;
  engine_used: string;
  conversion_ms: number;
  cache_hit: boolean;
  is_virtual_blob?: boolean;
  warnings: string[];
}

export interface HostFileRef {
  name: string;
  resourceUri: string;
}

export type DocumentSource =
  | { kind: 'none' }
  | { kind: 'host_file'; ref: HostFileRef; contentHash: string; blobSize: number }
  | { kind: 'disk'; path: string; stat: FileStatInfo | null }
  | { kind: 'upload'; name: string; contentHash: string };

export interface RenderedPage {
  doc_key: string;
  page: number;
  dpi: number;
  width: number;
  height: number;
  mime_type: string;
  data_uri: string;
  cached: boolean;
}

export interface ThumbnailItem {
  page: number;
  width: number;
  height: number;
  data_uri: string;
}

export interface SearchPageMatch {
  page: number;
  count: number;
  snippet: string;
  in_notes: boolean;
  highlights: number[][];
}

export interface SearchResultData {
  doc_key: string;
  query: string;
  total_matches: number;
  results: SearchPageMatch[];
}

export interface PageTextData {
  doc_key: string;
  file_name: string;
  file_path: string;
  file_type: string;
  page: number;
  page_count: number;
  title: string;
  text: string;
  notes: string;
}

/** Normalized [x0, y0, x1, y1, text] for transparent text selection overlay. */
export type PageWordSpan = [number, number, number, number, string];

export interface DirEntry {
  name: string;
  path: string;
  is_dir: boolean;
  ext?: string;
  file_type?: string;
  file_size?: number;
  modified_at?: string;
}

export interface DirectoryListing {
  current_path: string;
  parent_path: string;
  quick_folders: QuickFolder[];
  entries: DirEntry[];
}

export interface RegionExtractResult {
  doc_key: string;
  page: number;
  box: [number, number, number, number];
  text: string;
  crop_path: string;
  preview_data_uri: string;
  width: number;
  height: number;
}

export interface BoxComment {
  id: string;
  page: number;
  box: [number, number, number, number];
  comment: string;
  text: string;
  crop_path: string;
  preview_data_uri: string;
  created_at: string;
}

export interface DraftCommentState {
  seq: number;
  mode: 'create' | 'edit';
  editId?: string;
  page: number;
  box: [number, number, number, number];
  anchorX: number;
  anchorY: number;
  extracting: boolean;
  text: string;
  crop_path: string;
  preview_data_uri: string;
  comment: string;
}
