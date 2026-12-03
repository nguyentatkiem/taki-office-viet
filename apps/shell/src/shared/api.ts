import type {
  AiProviderId,
  DocFormat,
  DocumentRef,
  ErrorPayload,
  ExportFormat,
  FileFingerprint,
  RecentEntry,
  RecoverySnapshotMeta,
  SniffResult,
  TemplateRecord,
  UserSettings,
} from "@taki/core";

/** Kết quả IPC: không ném lỗi qua ranh giới, luôn trả payload có mã. */
export type Result<T> = { ok: true; value: T } | { ok: false; error: ErrorPayload };

/** COLLAB-01: khóa sửa của người/máy khác trên tệp (TAKI, Microsoft Office, LibreOffice). */
export interface ForeignLock {
  kind: "taki" | "office" | "libreoffice";
  user: string;
  device?: string;
  since?: number;
  lastSave?: number;
}

/** COLLAB-01: cách mở một đường dẫn — sửa (mặc định), chỉ đọc, hoặc bản sao chưa đặt tên. */
export type OpenMode = "edit" | "readOnly" | "copy";

/** COLLAB-01: kết quả kiểm khóa trước khi mở. */
export interface CollabCheck {
  path: string;
  lock: ForeignLock | null;
  /** Chính sách bắt buộc tôn trọng khóa — không có lựa chọn "Vẫn sửa". */
  enforce: boolean;
}

/** Tài liệu được chuyển từ định dạng cũ/ODF/có macro (bản sao chưa đặt tên; tệp gốc không đổi). */
export interface ConversionInfo {
  from: string;
  sourceName: string;
  engine: "builtin" | "libreoffice";
  fidelity: string;
  notes: string[];
  fonts: string[];
  legacyVnFonts: string[];
  libreOffice: boolean;
}

export interface OpenedDocument {
  /** Có khi tài liệu là bản sao chuyển từ tệp định dạng cũ/ODF/có macro. */
  converted?: ConversionInfo;
  /** COLLAB-01: tài liệu mở chỉ đọc vì đang có người khác sửa. */
  lockedBy?: ForeignLock;
  /** COLLAB-01: mở chỉ đọc theo lựa chọn khi tệp đang bị khóa (khác với thiếu quyền ghi). */
  collabReadOnly?: boolean;
  ref: DocumentRef;
  bytes: Uint8Array;
  sniff: SniffResult;
}

export interface ClassifiedFile {
  path: string;
  name: string;
  size: number;
  sniff: SniffResult;
}

export interface AiStatusInfo {
  enabled: boolean;
  provider?: string;
  model?: string;
  local: boolean;
  reason?: string;
  /** Máy chủ nhận dữ liệu (ví dụ api.anthropic.com hoặc 127.0.0.1:11434). */
  host: string;
  /** Đã lưu khóa API cho nhà cung cấp hiện tại (khóa không bao giờ trả về renderer). */
  hasKey: boolean;
  /** Hệ điều hành có kho bảo mật để mã hóa khóa. */
  secureStore: boolean;
  needsConsent: boolean;
}

export interface IntegrationStatus {
  id: "claude" | "codex";
  installed: boolean;
  registered: boolean;
  detail?: string;
}

export interface McpLaunch {
  command: string;
  args: string[];
  env?: Record<string, string>;
}

export type SaveMode = "save" | "saveAs" | "saveCopy";

export interface SaveRequest {
  docId: string;
  mode: SaveMode;
  bytes: Uint8Array;
  format: DocFormat;
  suggestedName: string;
  /** Bỏ qua kiểm tra fingerprint (người dùng đã xác nhận ghi đè). */
  force?: boolean;
}

export interface SaveResult {
  ref: DocumentRef;
  path: string;
}

export interface ExportRequest {
  docId: string | null;
  format: ExportFormat;
  suggestedName: string;
  /** Bytes đã tuần tự hóa sẵn (html/md/docx/csv) hoặc html in để main chuyển PDF. */
  bytes?: Uint8Array;
  printHtml?: string;
  pdfOptions?: {
    landscape?: boolean;
    pageSize?: "A4" | "A3" | "Letter" | { width: number; height: number };
    /** Mẫu HTML đầu/chân trang (DOC-05) theo loại trang; span.pageNumber / span.totalPages là số trang. */
    headerFooter?: { default: { header: string; footer: string }; first?: { header: string; footer: string }; even?: { header: string; footer: string } };
    /** DOC-05: PDF theo từng section (khổ trang, đầu/chân trang, đánh số riêng). */
    sections?: import("../main/wordpdf").PdfSection[];
    evenAndOdd?: boolean;
  };
}

export interface ExportResult {
  path: string;
  name: string;
}

export interface AppInfo {
  version: string;
  platform: NodeJS.Platform;
  arch: string;
  electron: string;
  userData: string;
  cliHint: string;
}

/** SYNC-01 · trạng thái đồng bộ qua thư mục. */
export interface SyncStatus {
  /** Đồng bộ đang bật (có thư mục và không bị chính sách tắt). */
  enabled: boolean;
  folder: string | null;
  folderSource: "user" | "policy" | null;
  disabledByPolicy: boolean;
  /** Người dùng được chọn/đổi/tắt thư mục. */
  canChangeFolder: boolean;
  running: boolean;
  lastSync: number | null;
  lastReport: {
    pushed: number;
    pulled: number;
    gcRemoved: number;
    conflicts: number;
    skipped: { file: string; reason: string }[];
    tooLargeLocal: string[];
  } | null;
  /** Lỗi lượt gần nhất: folderUnreachable, formatNewer, formatForeign, io. */
  error: { code: string; detail?: string } | null;
  itemCount: number;
  devices: { deviceId: string; name: string; lastSync: number; self: boolean }[];
  deviceId: string;
  deviceName: string;
  conflictCount: number;
  namespaces: readonly string[];
}

export interface SyncConflict {
  ns: string;
  id: string;
  device: string;
  time: number;
  file: string;
}

/** Sự kiện main → renderer. */
export type ShellEvent =
  | { type: "open-paths"; paths: string[] }
  | { type: "file-changed"; docId: string; fingerprint: FileFingerprint | null; deleted: boolean; by?: string }
  /** COLLAB-01: người khác đang giữ khóa sửa tài liệu (null: không còn). */
  | { type: "collab"; docId: string; lock: ForeignLock | null }
  | { type: "menu"; command: MenuCommand }
  | { type: "before-quit" }
  /** SYNC-01: dữ liệu cục bộ vừa được cập nhật từ thư mục đồng bộ (namespace kv hoặc "settings"). */
  | { type: "sync-applied"; namespaces: string[] }
  /** SYNC-01: trạng thái đồng bộ đổi (đang chạy/xong/lỗi) — gọi sync.status() để lấy chi tiết. */
  | { type: "sync-status" };

export type MenuCommand =
  | "new-docx" | "new-xlsx" | "new-pptx" | "new-html" | "new-md"
  | "open" | "save" | "save-as" | "save-copy" | "export-pdf" | "print"
  | "close-tab" | "next-tab" | "prev-tab" | "home" | "settings"
  | "undo" | "redo" | "find" | "replace" | "zoom-in" | "zoom-out" | "zoom-reset"
  | "palette" | "history";

export interface SessionTab {
  path: string;
}

/**
 * Nội dung bảng tạm hệ thống cho thao tác Dán (nút ruy-băng PowerPoint). Main chỉ trả các định dạng mà đường dán
 * của Slides nhận, theo thứ tự ưu tiên: dữ liệu Taki (JSON, chưa kiểm — renderer kiểm lược đồ chặt) → ảnh PNG → HTML + văn bản.
 * Phần vượt giới hạn bị bỏ và ghi tên ở `tooLarge`.
 */
export interface ClipboardPaste {
  taki?: string;
  image?: Uint8Array;
  html?: string;
  text?: string;
  tooLarge?: ("taki" | "image" | "html" | "text")[];
}

/** API preload phơi cho renderer (window.taki). Renderer không truy cập filesystem trực tiếp. */
export interface TakiBridge {
  info(): Promise<AppInfo>;
  /** Chính sách tổ chức hiệu lực (P2 · ORG-01); `present: false` khi không có tệp. */
  policy(): Promise<import("@taki/core").PolicyState>;
  /** Hộp thoại chọn tệp; trả về đường dẫn đã được cấp quyền. */
  pickFiles(): Promise<string[]>;
  /** Phân loại trước khi mở (UI-02). */
  classify(paths: string[]): Promise<ClassifiedFile[]>;
  /** `modes` (COLLAB-01): cách mở theo từng đường dẫn; thiếu → "edit". */
  openPaths(paths: string[], modes?: Record<string, OpenMode>): Promise<Result<OpenedDocument | null>[]>;
  legacy: {
    /** Chuyển lại tài liệu đã chuyển bằng LibreOffice trên máy (chất lượng cao hơn) → tài liệu mới. */
    reconvertWithLibreOffice(docId: string): Promise<Result<OpenedDocument>>;
    /** Mở lại tệp DOC/XLS/PPT có mật khẩu (đường dẫn đã được cấp quyền). Mật khẩu không được lưu. */
    openWithPassword(path: string, password: string): Promise<Result<OpenedDocument>>;
  };
  collab: {
    /** Kiểm khóa của người khác trước khi mở (COLLAB-01). */
    check(paths: string[]): Promise<CollabCheck[]>;
  };
  /** Đường dẫn của File thả vào (webUtils). */
  pathForFile(file: File): string;
  reload(docId: string): Promise<Result<OpenedDocument>>;
  save(req: SaveRequest): Promise<Result<SaveResult | null>>;
  exportDoc(req: ExportRequest): Promise<Result<ExportResult | null>>;
  print(html: string): Promise<Result<boolean>>;
  /** Dựng PDF từ HTML in (không ghi tệp) — dùng để in tài liệu Word có đầu/chân trang theo section. */
  renderPdf(req: { printHtml?: string; pdfOptions?: ExportRequest["pdfOptions"] }): Promise<Result<Uint8Array>>;
  closeDoc(docId: string): Promise<void>;
  registerUntitled(format: DocFormat, displayName: string): Promise<DocumentRef>;
  recent: {
    list(): Promise<RecentEntry[]>;
    pin(path: string, pinned: boolean): Promise<RecentEntry[]>;
    remove(path: string): Promise<RecentEntry[]>;
    locate(oldPath: string): Promise<Result<OpenedDocument | null>>;
  };
  settings: {
    get(): Promise<UserSettings>;
    set(patch: Partial<UserSettings>): Promise<UserSettings>;
    reset(): Promise<UserSettings>;
    chooseOutputFolder(): Promise<string | null>;
  };
  recovery: {
    write(meta: Omit<RecoverySnapshotMeta, "checksum" | "time" | "size">, bytes: Uint8Array): Promise<void>;
    list(): Promise<RecoverySnapshotMeta[]>;
    read(docId: string): Promise<Result<{ meta: RecoverySnapshotMeta; bytes: Uint8Array }>>;
    discard(docId: string): Promise<void>;
  };
  session: {
    save(tabs: SessionTab[]): Promise<void>;
    load(): Promise<SessionTab[]>;
  };
  templates: {
    list(): Promise<TemplateRecord[]>;
    read(id: string): Promise<Result<{ record: TemplateRecord; bytes: Uint8Array }>>;
  };
  /** TPL-01 · Kho mẫu trực tuyến. Renderer chỉ gửi URL/id; Main tải, xác thực chữ ký và cài. */
  catalog: {
    state(): Promise<import("../main/catalog").CatalogState>;
    fetch(url: string): Promise<Result<import("../main/catalog").CatalogView>>;
    preview(url: string, entryId: string): Promise<Result<string | null>>;
    probe(url: string): Promise<Result<import("../main/catalog").CatalogProbe>>;
    add(url: string, key: string): Promise<Result<import("../main/catalog").CatalogState>>;
    remove(url: string): Promise<Result<import("../main/catalog").CatalogState>>;
    install(url: string, entryId: string): Promise<Result<TemplateRecord>>;
    uninstall(id: string): Promise<Result<void>>;
  };
  /** Kho JSON cục bộ cho công cụ (hồ sơ doanh nghiệp, cấu hình đối soát…). */
  history: {
    list(docId: string): Promise<{ id: string; time: number; size: number; name: string }[]>;
    read(docId: string, id: string): Promise<Result<Uint8Array>>;
  };
  ai: {
    status(): Promise<AiStatusInfo>;
    run(id: string, req: import("../../../../packages/ui/src/ai").AiRequest): Promise<Result<import("../../../../packages/ui/src/ai").AiResult>>;
    cancel(id: string): Promise<void>;
    /** AG-07: mở lượt hàng loạt; Main kiểm chính sách/giới hạn/máy chủ và cấp mã lượt. */
    batchBegin(b: { id: string; total: number; chars: number; host: string }): Promise<Result<{ token: string }>>;
    listModels(cfg: { provider: AiProviderId; baseUrl?: string }): Promise<Result<string[]>>;
    test(cfg: { provider: AiProviderId; baseUrl?: string; model?: string }): Promise<Result<{ ok: true; model: string }>>;
    /** Khóa gắn với origin của baseUrl (mặc định: máy chủ đang cấu hình); chỉ gửi tới đúng origin đó. */
    setKey(provider: AiProviderId, key: string | null, baseUrl?: string): Promise<Result<boolean>>;
  };
  /** SYNC-01 · Đồng bộ qua thư mục (docs/P2_DAC_TA.md §3). */
  sync: {
    status(): Promise<SyncStatus>;
    /** Mở hộp thoại chọn thư mục ở Main rồi bật đồng bộ. Hủy hộp thoại → trạng thái hiện tại. */
    chooseFolder(): Promise<Result<SyncStatus>>;
    disable(): Promise<Result<SyncStatus>>;
    syncNow(): Promise<SyncStatus>;
    conflicts(): Promise<SyncConflict[]>;
    openConflictsFolder(): Promise<Result<boolean>>;
  };
  kv: {
    get(ns: string): Promise<unknown>;
    set(ns: string, value: unknown): Promise<void>;
  };
  integrations: {
    status(): Promise<IntegrationStatus[]>;
    launch(): Promise<McpLaunch>;
    register(id: "claude" | "codex"): Promise<Result<string>>;
  };
  /** Đọc bảng tạm hệ thống để dán (chỉ khung chính của cửa sổ đang có tiêu điểm; renderer không có quyền clipboard-read). */
  clipboard: {
    readForPaste(): Promise<Result<ClipboardPaste>>;
  };
  shell: {
    showInFolder(path: string): Promise<void>;
    openExternalFile(path: string): Promise<void>;
  };
  setDirtyCount(n: number): void;
  setTitle(title: string): void;
  confirmQuit(): void;
  on(listener: (e: ShellEvent) => void): () => void;
  /** Lấy (một lần) các tệp được mở trước khi giao diện sẵn sàng: dòng lệnh, Open With, open-file. */
  takePendingPaths(): Promise<string[]>;
}

export const IPC = {
  info: "taki:info",
  takePendingPaths: "taki:take-pending-paths",
  policyGet: "taki:policy-get",
  legacyReconvert: "taki:legacy-reconvert",
  legacyOpenWithPassword: "taki:legacy-open-password",
  pickFiles: "taki:pick-files",
  kvGet: "taki:kv-get",
  syncStatus: "taki:sync-status",
  syncChooseFolder: "taki:sync-choose-folder",
  syncDisable: "taki:sync-disable",
  syncNow: "taki:sync-now",
  syncConflicts: "taki:sync-conflicts",
  syncOpenConflicts: "taki:sync-open-conflicts",
  aiStatus: "taki:ai-status",
  aiRun: "taki:ai-run",
  aiCancel: "taki:ai-cancel",
  aiBatchBegin: "taki:ai-batch-begin",
  aiModels: "taki:ai-models",
  aiTest: "taki:ai-test",
  aiSetKey: "taki:ai-set-key",
  historyList: "taki:history-list",
  historyRead: "taki:history-read",
  kvSet: "taki:kv-set",
  classify: "taki:classify",
  integrationsStatus: "taki:integrations-status",
  integrationsLaunch: "taki:integrations-launch",
  integrationsRegister: "taki:integrations-register",
  openPaths: "taki:open-paths",
  collabCheck: "taki:collab-check",
  reload: "taki:reload",
  save: "taki:save",
  exportDoc: "taki:export",
  print: "taki:print",
  renderPdf: "taki:render-pdf",
  closeDoc: "taki:close-doc",
  registerUntitled: "taki:register-untitled",
  recentList: "taki:recent-list",
  recentPin: "taki:recent-pin",
  recentRemove: "taki:recent-remove",
  recentLocate: "taki:recent-locate",
  grantDropped: "taki:grant-dropped",
  settingsGet: "taki:settings-get",
  settingsSet: "taki:settings-set",
  settingsReset: "taki:settings-reset",
  settingsOutputFolder: "taki:settings-output-folder",
  recoveryWrite: "taki:recovery-write",
  recoveryList: "taki:recovery-list",
  recoveryRead: "taki:recovery-read",
  recoveryDiscard: "taki:recovery-discard",
  sessionSave: "taki:session-save",
  sessionLoad: "taki:session-load",
  templatesList: "taki:templates-list",
  templatesRead: "taki:templates-read",
  catalogState: "taki:catalog-state",
  catalogFetch: "taki:catalog-fetch",
  catalogPreview: "taki:catalog-preview",
  catalogProbe: "taki:catalog-probe",
  catalogAdd: "taki:catalog-add",
  catalogRemove: "taki:catalog-remove",
  catalogInstall: "taki:catalog-install",
  catalogUninstall: "taki:catalog-uninstall",
  clipboardReadForPaste: "taki:clipboard-read-paste",
  showInFolder: "taki:show-in-folder",
  openExternalFile: "taki:open-external",
  dirtyCount: "taki:dirty-count",
  setTitle: "taki:set-title",
  confirmQuit: "taki:confirm-quit",
  event: "taki:event",
} as const;
