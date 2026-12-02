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

export interface OpenedDocument {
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
  pdfOptions?: { landscape?: boolean; pageSize?: "A4" | "A3" | "Letter" | { width: number; height: number } };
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

/** Sự kiện main → renderer. */
export type ShellEvent =
  | { type: "open-paths"; paths: string[] }
  | { type: "file-changed"; docId: string; fingerprint: FileFingerprint | null; deleted: boolean }
  | { type: "menu"; command: MenuCommand }
  | { type: "before-quit" };

export type MenuCommand =
  | "new-docx" | "new-xlsx" | "new-pptx" | "new-html" | "new-md"
  | "open" | "save" | "save-as" | "save-copy" | "export-pdf" | "print"
  | "close-tab" | "next-tab" | "prev-tab" | "home" | "settings"
  | "undo" | "redo" | "find" | "replace" | "zoom-in" | "zoom-out" | "zoom-reset"
  | "palette" | "history";

export interface SessionTab {
  path: string;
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
  openPaths(paths: string[]): Promise<Result<OpenedDocument | null>[]>;
  /** Đường dẫn của File thả vào (webUtils). */
  pathForFile(file: File): string;
  reload(docId: string): Promise<Result<OpenedDocument>>;
  save(req: SaveRequest): Promise<Result<SaveResult | null>>;
  exportDoc(req: ExportRequest): Promise<Result<ExportResult | null>>;
  print(html: string): Promise<Result<boolean>>;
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
  /** Kho JSON cục bộ cho công cụ (hồ sơ doanh nghiệp, cấu hình đối soát…). */
  history: {
    list(docId: string): Promise<{ id: string; time: number; size: number; name: string }[]>;
    read(docId: string, id: string): Promise<Result<Uint8Array>>;
  };
  ai: {
    status(): Promise<AiStatusInfo>;
    run(id: string, req: import("../../../../packages/ui/src/ai").AiRequest): Promise<Result<import("../../../../packages/ui/src/ai").AiResult>>;
    cancel(id: string): Promise<void>;
    listModels(cfg: { provider: AiProviderId; baseUrl?: string }): Promise<Result<string[]>>;
    test(cfg: { provider: AiProviderId; baseUrl?: string; model?: string }): Promise<Result<{ ok: true; model: string }>>;
    /** Khóa gắn với origin của baseUrl (mặc định: máy chủ đang cấu hình); chỉ gửi tới đúng origin đó. */
    setKey(provider: AiProviderId, key: string | null, baseUrl?: string): Promise<Result<boolean>>;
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
  shell: {
    showInFolder(path: string): Promise<void>;
    openExternalFile(path: string): Promise<void>;
  };
  setDirtyCount(n: number): void;
  setTitle(title: string): void;
  confirmQuit(): void;
  on(listener: (e: ShellEvent) => void): () => void;
}

export const IPC = {
  info: "taki:info",
  policyGet: "taki:policy-get",
  pickFiles: "taki:pick-files",
  kvGet: "taki:kv-get",
  aiStatus: "taki:ai-status",
  aiRun: "taki:ai-run",
  aiCancel: "taki:ai-cancel",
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
  reload: "taki:reload",
  save: "taki:save",
  exportDoc: "taki:export",
  print: "taki:print",
  closeDoc: "taki:close-doc",
  registerUntitled: "taki:register-untitled",
  recentList: "taki:recent-list",
  recentPin: "taki:recent-pin",
  recentRemove: "taki:recent-remove",
  recentLocate: "taki:recent-locate",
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
  showInFolder: "taki:show-in-folder",
  openExternalFile: "taki:open-external",
  dirtyCount: "taki:dirty-count",
  setTitle: "taki:set-title",
  confirmQuit: "taki:confirm-quit",
  event: "taki:event",
} as const;
