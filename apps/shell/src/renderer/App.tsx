import { LegacyPasswordDialog, type PasswordRequest } from "./LegacyPasswordDialog";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { NATIVE_SAVE, replaceExt, type DocFormat, type ErrorPayload, type ExportFormat, type RecoverySnapshotMeta, type UserSettings } from "@taki/core";
import { setLocale, t } from "@taki/i18n";
import { netErrorText } from "../shared/neterrors";
import { Icon, isComposing, mod, nextAiRequestId, type AiService, type EditorHandle, type EditorHost, type ExportPayload, type ToolHost } from "@taki/ui";
import type { ClassifiedFile, ForeignLock, MenuCommand, OpenedDocument, Result, SaveMode } from "../shared/api";
import { taki } from "./bridge";
import { needsPdfPrint, pdfToPrintHtml } from "./printPdf";
import { withEmbeddedFonts } from "./fonts";
import { CommandBar } from "./CommandBar";
import { CommandPalette, type PaletteCommand } from "./CommandPalette";
import { chooseOpenModes, lockText, presenceText } from "./collab";
import { ConfirmDialog, ConflictDialog, ExportDialog, HistoryDialog, OpenFilesDialog, QuitDialog, RecoveryDialog, type ConfirmRequest, type ExportJob } from "./dialogs";
import { EditorPane } from "./EditorPane";
import { Home, type HomePage } from "./Home";
import { SettingsPage } from "./Settings";
import { ToolPane } from "./ToolPane";
import { TOOLS, toolOffReason } from "./tools";
import { isDirty, makeTab, type Tab } from "./state";
import { TabBar } from "./TabBar";
import { Toasts, toast } from "./toasts";

export function errorText(e: ErrorPayload): string {
  const base = t(e.messageKey);
  if (e.detail && (e.detail.startsWith("sniff.") || e.detail.startsWith("legacy."))) return t(e.detail, { actual: "" });
  return base;
}

const AI_DETAIL: Record<string, string> = {
  aiAuth: "Khóa API không hợp lệ hoặc không có quyền",
  aiNoKey: "Chưa lưu khóa API",
  aiModelNotFound: "Không tìm thấy mô hình",
  aiNoModel: "Chưa chọn mô hình",
  aiTooLong: "Nội dung quá dài (tối đa 20.000 ký tự) — hãy chọn phạm vi nhỏ hơn",
  aiEmpty: "Phạm vi đang trống",
  aiTimeout: "Hết thời gian chờ phản hồi",
  aiConnect: "Không kết nối được tới nhà cung cấp",
  aiRateLimited: "Nhà cung cấp đang giới hạn số yêu cầu, thử lại sau",
  aiEmptyResponse: "Mô hình không trả về nội dung",
  aiBadResponse: "Phản hồi không hợp lệ",
  aiNoSecureStore: "Hệ điều hành không có kho bảo mật để lưu khóa",
  aiInsecureHttp: "Máy chủ ngoài máy này phải dùng https://",
  aiUrlUserinfo: "Địa chỉ máy chủ không được chứa tên người dùng hoặc mật khẩu",
  aiBadUrl: "Địa chỉ máy chủ không hợp lệ",
  aiDuplicateRun: "Yêu cầu đang chạy — hãy chờ hoặc bấm Dừng",
  aiOrgDisabled: "Tổ chức của bạn đã tắt Trợ lý AI",
  aiOrgBlocked: "Tổ chức của bạn không cho phép nhà cung cấp hoặc máy chủ này",
  orgProfilesLocked: "Hồ sơ doanh nghiệp do tổ chức quản lý — không sửa được",
  orgMcpBlocked: "Tổ chức của bạn không cho phép đăng ký MCP",
  orgFeatureDisabled: "Tổ chức của bạn đã tắt chức năng này",
  aiBatchOrgDisabled: "Tổ chức của bạn đã tắt chạy AI hàng loạt",
  aiBatchTooLarge: "Lượt hàng loạt vượt giới hạn (tối đa 300 mục, 300.000 ký tự)",
  aiBatchNoToken: "Lượt hàng loạt chưa được mở hoặc đã hết hạn — bấm Bắt đầu lại",
  aiBatchHostChanged: "Máy chủ AI đã đổi sau khi bạn đồng ý — hãy xem lại và đồng ý lại",
  aiLocalRateLimited: "Quá nhiều yêu cầu AI trong một phút — đang chờ rồi thử lại",
  aiRedirect: "Máy chủ AI trả về chuyển hướng — ứng dụng không theo chuyển hướng để tránh gửi nội dung/khóa sang máy khác; hãy nhập đúng địa chỉ cuối",
};

export function aiErrorText(e: ErrorPayload): string {
  if (e.detail && AI_DETAIL[e.detail]) return AI_DETAIL[e.detail];
  const net = netErrorText(e.detail);
  if (net) return net;
  if (e.detail && /Cài đặt/.test(e.detail)) return e.detail;
  return t(e.messageKey);
}

function warningMessages(keys: string[]): string[] {
  const map: Record<string, string> = { macro: "sniff.macroWarning", signature: "sniff.signatureWarning", form: "sniff.formWarning", encrypted: "sniff.encryptedWarning" };
  return keys.filter((k) => map[k]).map((k) => t(map[k]));
}

export function App() {
  const [tabs, setTabs] = useState<Tab[]>([]);
  const [active, setActive] = useState<string>("home");
  const [settings, setSettings] = useState<UserSettings | null>(null);
  const [homePage, setHomePage] = useState<HomePage>("home");
  const [homeQuery, setHomeQuery] = useState("");
  const [homeStatus, setHomeStatus] = useState("");
  const [classified, setClassified] = useState<ClassifiedFile[] | null>(null);
  const [exportFor, setExportFor] = useState<string | null>(null);
  const [exportPreview, setExportPreview] = useState<string | null>(null);
  const [jobs, setJobs] = useState<ExportJob[]>([]);
  const [palette, setPalette] = useState(false);
  const [historyFor, setHistoryFor] = useState<{ tabId: string; name: string; items: { id: string; time: number; size: number }[] } | null>(null);
  const [toolTabs, setToolTabs] = useState<{ id: string; toolId: string; title: string; icon: string; status: string; args?: Record<string, string> }[]>([]);
  const [confirmReq, setConfirmReq] = useState<ConfirmRequest | null>(null);
  const [pwReq, setPwReq] = useState<PasswordRequest | null>(null);
  /** Hỏi mật khẩu tệp Office 97–2003 (CORE-13); null = người dùng hủy. */
  const askPassword = useCallback(
    (name: string, wrong: boolean) =>
      new Promise<string | null>((resolve) =>
        setPwReq({
          name,
          wrong,
          resolve: (v) => {
            setPwReq(null);
            resolve(v);
          },
        }),
      ),
    [],
  );
  const [recoveryList, setRecoveryList] = useState<RecoverySnapshotMeta[]>([]);
  const [conflict, setConflict] = useState<{ tabId: string; mode: SaveMode } | null>(null);
  const [quitting, setQuitting] = useState(false);
  const [dragOver, setDragOver] = useState(false);
  const [homeVersion, setHomeVersion] = useState(0);
  const handles = useRef(new Map<string, EditorHandle>());
  const tabsRef = useRef(tabs);
  tabsRef.current = tabs;
  const toolTabsRef = useRef(toolTabs);
  toolTabsRef.current = toolTabs;
  const activeRef = useRef(active);
  activeRef.current = active;
  const savingRef = useRef(new Set<string>());

  const update = useCallback((id: string, fn: (t: Tab) => Tab) => {
    setTabs((list) => list.map((x) => (x.id === id ? fn(x) : x)));
  }, []);

  const confirm = useCallback(
    (req: Omit<ConfirmRequest, "resolve">) =>
      new Promise<string | null>((resolve) => setConfirmReq({ ...req, resolve: (v) => (setConfirmReq(null), resolve(v)) })),
    [],
  );

  // ---------- Theme & settings ----------
  useEffect(() => {
    void taki.settings.get().then((s) => {
      setSettings(s);
      setLocale(s.locale);
    });
  }, []);
  // SYNC-01: cài đặt vừa nhận từ thư mục đồng bộ → nạp lại.
  useEffect(
    () =>
      taki.on((e) => {
        if (e.type === "sync-applied" && e.namespaces.includes("settings"))
          void taki.settings.get().then((s) => {
            setSettings(s);
            setLocale(s.locale);
          });
      }),
    [],
  );
  useEffect(() => {
    if (!settings) return;
    const root = document.documentElement;
    if (settings.theme === "system") root.removeAttribute("data-theme");
    else root.setAttribute("data-theme", settings.theme);
    setLocale(settings.locale);
  }, [settings]);

  // ---------- Open ----------
  const addOpened = useCallback((d: OpenedDocument) => {
    const existing = tabsRef.current.find((x) => x.id === d.ref.id);
    if (existing) {
      setActive(existing.id);
      toast(t("toast.alreadyOpen", { name: d.ref.displayName }));
      return;
    }
    const warn = warningMessages(d.sniff.warnings);
    setTabs((list) => [...list, makeTab(d.ref, d.bytes, d.sniff.warnings, { ...(d.lockedBy || d.collabReadOnly ? { collab: d.lockedBy ?? null, lockReadOnly: true } : {}), ...(d.converted ? { converted: d.converted } : {}) })]);
    setActive(d.ref.id);
    warn.forEach((w) => toast(w, "warning"));
  }, []);

  const handleOpenResults = useCallback(
    (results: Result<OpenedDocument | null>[], names: string[]) => {
      results.forEach((r, i) => {
        if (r.ok) {
          if (r.value) addOpened(r.value);
        } else toast(t("toast.openFailed", { name: names[i] ?? "", reason: errorText(r.error) }), "error");
      });
      setHomeVersion((v) => v + 1);
    },
    [addOpened],
  );

  const openPaths = useCallback(
    async (paths: string[]) => {
      if (!paths.length) return;
      // COLLAB-01: tệp đang được người khác sửa → hỏi mở chỉ đọc / bản sao / vẫn sửa.
      const checks = await taki.collab.check(paths).catch(() => []);
      const chosen = await chooseOpenModes(paths, checks, confirm);
      if (!chosen.paths.length) return;
      const res = await taki.openPaths(chosen.paths, chosen.modes);
      const names = chosen.paths.map((p) => p.split(/[\\/]/).pop() ?? p);
      // Tệp DOC/XLS/PPT có mật khẩu: hỏi mật khẩu rồi mở lại; hủy = bỏ qua tệp đó, không báo lỗi.
      for (let i = 0; i < res.length; i++) {
        let r = res[i];
        let wrong = false;
        while (!r.ok && r.error.code === "PASSWORD_REQUIRED" && (r.error.detail === "legacy.passwordNeeded" || r.error.detail === "legacy.passwordWrong" || r.error.detail === "legacy.xlsEncrypted")) {
          const pw = await askPassword(names[i], wrong || r.error.detail === "legacy.passwordWrong");
          if (pw === null) {
            r = { ok: true, value: null };
            break;
          }
          r = await taki.legacy.openWithPassword(chosen.paths[i], pw);
          wrong = true;
        }
        res[i] = r;
      }
      handleOpenResults(res, names);
    },
    [handleOpenResults, confirm, askPassword],
  );

  /** Nhiều tệp: phân loại trước rồi cho chọn mở (UI-02); một tệp: mở thẳng. */
  const openWithClassify = useCallback(
    async (paths: string[]) => {
      if (paths.length <= 1) return openPaths(paths);
      setClassified(await taki.classify(paths));
    },
    [openPaths],
  );

  const openDialog = useCallback(async () => {
    const paths = await taki.pickFiles();
    await openWithClassify(paths);
  }, [openWithClassify]);

  const newDoc = useCallback(
    async (format: DocFormat, bytes: Uint8Array | null = null, name?: string) => {
      if (format === "pdf") return openDialog();
      const displayName = name ?? t(`untitled.${format}`);
      const ref = await taki.registerUntitled(format, displayName);
      setTabs((list) => [...list, makeTab(ref, bytes, [])]);
      setActive(ref.id);
    },
    [openDialog],
  );

  const openTool = useCallback((toolId: string, args?: Record<string, string>) => {
    const e = TOOLS.find((t) => t.id === toolId);
    if (!e) return;
    const off = toolOffReason(e);
    if (off) return void toast(off, "warning");
    const id = `tool:${toolId}`;
    const a = args ? { ...args, nonce: String(Date.now()) } : undefined;
    setToolTabs((l) => (l.some((x) => x.id === id) ? l.map((x) => (x.id === id && a ? { ...x, args: a } : x)) : [...l, { id, toolId, title: e.title, icon: e.icon, status: "", args: a }]));
    setActive(id);
  }, []);

  const closeToolTab = useCallback((id: string) => {
    setToolTabs((l) => l.filter((x) => x.id !== id));
    if (activeRef.current === id) setActive("home");
  }, []);

  const openTemplate = useCallback(
    async (id: string) => {
      // Mẫu có trường điền (VN-04) → mở công cụ Hồ sơ và điền mẫu thay vì để lộ {{…}}.
      const rec = (await taki.templates.list()).find((x) => x.id === id) as { fields?: unknown[] } | undefined;
      if (rec && Array.isArray(rec.fields) && rec.fields.length) return openTool("profile", { templateId: id });
      const r = await taki.templates.read(id);
      if (!r.ok) return toast(errorText(r.error), "error");
      // Mẫu luôn mở thành bản sao chưa đặt tên — mẫu gốc không đổi.
      await newDoc(r.value.record.format, r.value.bytes, r.value.record.title);
      const tab = tabsRef.current[tabsRef.current.length - 1];
      void tab;
    },
    [newDoc, openTool],
  );

  // ---------- Save ----------
  const saveTab = useCallback(
    async (tabId: string, mode: SaveMode, force = false): Promise<boolean> => {
      const tab = tabsRef.current.find((x) => x.id === tabId);
      const h = handles.current.get(tabId);
      if (!tab || !h) return false;
      if (savingRef.current.has(tabId)) return false;
      const format = NATIVE_SAVE[tab.editor];
      const warns = h.saveWarnings?.() ?? [];
      if (warns.length && !tab.warningsAcked && mode !== "saveCopy") {
        const ok = await confirm({
          title: "Lưu tài liệu",
          message: warns.join("\n") + "\n\nBạn có thể chọn Lưu bản sao để giữ nguyên tệp gốc.",
          buttons: [
            { id: "save", label: "Vẫn lưu", primary: true },
            { id: "copy", label: "Lưu bản sao…" },
          ],
        });
        if (!ok) return false;
        if (ok === "copy") mode = "saveCopy";
        else update(tabId, (x) => ({ ...x, warningsAcked: true }));
      }
      if (tab.staleSource && mode === "save" && !force) {
        setConflict({ tabId, mode });
        update(tabId, (x) => ({ ...x, state: "conflict" }));
        return false;
      }
      const revAtStart = tab.revision;
      savingRef.current.add(tabId);
      update(tabId, (x) => ({ ...x, state: "saving" }));
      try {
        let bytes: Uint8Array;
        try {
          bytes = await h.serialize();
        } catch (e) {
          console.error(e);
          toast(t("toast.saveFailed", { reason: t("errors.PROCESS_FAILED") }), "error");
          return false;
        }
        const suggested = replaceExt(tab.ref.displayName, "." + format);
        const r = await taki.save({ docId: tabId, mode, bytes, format, suggestedName: suggested, force });
        if (!r.ok) {
          if (r.error.code === "FILE_CHANGED") {
            setConflict({ tabId, mode });
            update(tabId, (x) => ({ ...x, state: "conflict" }));
            return false;
          }
          toast(t("toast.saveFailed", { reason: errorText(r.error) }), "error", [{ label: t("actions.saveAs"), run: () => void saveTab(tabId, "saveAs") }]);
          return false;
        }
        if (!r.value) return false; // hủy dialog
        const saved = r.value;
        if (mode === "saveCopy") {
          toast(t("toast.saved", { name: saved.path.split(/[\\/]/).pop() ?? "" }), "success", [
            { label: t("actions.showInFolder"), run: () => void taki.shell.showInFolder(saved.path) },
          ]);
        } else {
          update(tabId, (x) => ({
            ...x,
            ref: { ...saved.ref },
            doc: { ...x.doc, displayName: saved.ref.displayName, format: saved.ref.format, readOnly: false },
            savedRevision: revAtStart,
            snapshotRevision: Math.min(x.snapshotRevision, revAtStart),
            external: undefined,
            staleSource: false,
            // COLLAB-01: Lưu thành sang tệp mới → không còn là bản chỉ đọc của tệp người khác đang sửa.
            ...(saved.ref.path !== x.ref.path ? { lockReadOnly: false, collab: null } : {}),
          }));
          if (tab.recoveredFrom) void taki.recovery.discard(tab.recoveredFrom);
          toast(t("toast.saved", { name: saved.ref.displayName }), "success");
        }
        setHomeVersion((v) => v + 1);
        return mode !== "saveCopy";
      } finally {
        savingRef.current.delete(tabId);
        update(tabId, (x) => (x.state === "conflict" ? x : { ...x, state: x.ref.access === "read" ? "readOnly" : isDirty(x) ? "dirty" : "clean" }));
      }
    },
    [confirm, update],
  );

  // ---------- Export / print ----------
  const jobSeq = useRef(1);
  const exportTab = useCallback(async (tabId: string, format: ExportFormat | DocFormat, name?: string, openAfter = false) => {
    const tab = tabsRef.current.find((x) => x.id === tabId);
    const h = handles.current.get(tabId);
    if (!tab || !h) return;
    const suggestedName = name ?? replaceExt(tab.ref.displayName, "." + format);
    const jobId = jobSeq.current++;
    const setJob = (patch: Partial<ExportJob>) => setJobs((l) => l.map((j) => (j.id === jobId ? { ...j, ...patch } : j)));
    setJobs((l) => [{ id: jobId, name: suggestedName, format, state: "running" as const }, ...l].slice(0, 20));
    try {
      // Chốt snapshot trước khi hỏi đường dẫn — thay đổi sau đó không lọt vào bản xuất.
      const raw = format === NATIVE_SAVE[tab.editor] ? { bytes: await h.serialize() } : await h.exportAs(format as ExportFormat);
      // PDF: nhúng phông tiếng Việt đóng gói vào HTML in (cửa sổ in không đọc được tệp phông của ứng dụng).
      const payload = format === "pdf" ? await withEmbeddedFonts(raw) : raw;
      if (!payload.bytes && !("printHtml" in payload && payload.printHtml) && !("pdfOptions" in payload && payload.pdfOptions?.sections?.length)) {
        setJob({ state: "failed", error: t("errors.FEATURE_UNAVAILABLE") });
        toast(t("errors.FEATURE_UNAVAILABLE"), "warning");
        return;
      }
      const r = await taki.exportDoc({ docId: tabId, format: format as ExportFormat, suggestedName, ...payload });
      if (!r.ok) {
        setJob({ state: "failed", error: errorText(r.error) });
        return toast(t("toast.exportFailed", { reason: errorText(r.error) }), "error", [{ label: t("actions.retry"), run: () => void exportTab(tabId, format, name) }]);
      }
      if (!r.value) return setJob({ state: "canceled" });
      const out = r.value;
      setJob({ state: "done", path: out.path, name: out.name });
      if (openAfter) void taki.shell.openExternalFile(out.path);
      toast(t("toast.exported", { name: out.name }), "success", [
        { label: t("actions.openFile"), run: () => void taki.shell.openExternalFile(out.path) },
        { label: t("actions.showInFolder"), run: () => void taki.shell.showInFolder(out.path) },
      ]);
    } catch (e) {
      console.error(e);
      setJob({ state: "failed", error: t("errors.PROCESS_FAILED") });
      toast(t("toast.exportFailed", { reason: t("errors.PROCESS_FAILED") }), "error");
    }
  }, []);

  const printTab = useCallback(async (tabId: string) => {
    const h = handles.current.get(tabId);
    if (!h) return;
    if (tabsRef.current.find((x) => x.id === tabId)?.editor === "pdf") return toast("In PDF trực tiếp chưa hỗ trợ — dùng Lưu bản sao rồi in bằng trình đọc PDF của hệ thống.", "info");
    const payload = await withEmbeddedFonts(await h.exportAs("pdf").catch(() => ({}) as ExportPayload));
    const secs = payload.pdfOptions?.sections;
    if (!payload.printHtml && !secs?.length) return toast(t("errors.FEATURE_UNAVAILABLE"), "warning");
    let html = payload.printHtml ?? "";
    if (secs?.length && !needsPdfPrint(payload.pdfOptions!) && !html) html = secs[0].html;
    // DOC-05: Word nhiều section / có đầu-chân trang → in đúng bản PDF đã dựng (khổ, đầu/chân trang từng trang).
    else if (secs?.length && needsPdfPrint(payload.pdfOptions!)) {
      const job = { canceled: false };
      toast("Đang chuẩn bị bản in…", "info", [{ label: "Hủy", run: () => void (job.canceled = true) }]);
      const pdf = await taki.renderPdf({ pdfOptions: payload.pdfOptions });
      if (!pdf.ok) return toast(errorText(pdf.error), "error");
      if (job.canceled) return;
      try {
        const out = await pdfToPrintHtml(pdf.value, { isCanceled: () => job.canceled });
        if (!out) return toast("Đã hủy in.", "info");
        html = out;
      } catch (e) {
        console.error(e);
        return toast(t("errors.PROCESS_FAILED"), "error");
      }
    }
    const r = await taki.print(html);
    if (!r.ok) toast(errorText(r.error), "error");
  }, []);

  // ---------- Close ----------
  const closeTab = useCallback(
    async (tabId: string) => {
      const tab = tabsRef.current.find((x) => x.id === tabId);
      if (!tab) return;
      if (isDirty(tab)) {
        const choice = await confirm({
          title: t("dialogs.closeDirtyTitle"),
          message: t("dialogs.closeDirtyBody", { name: tab.ref.displayName }),
          buttons: [
            { id: "save", label: t("actions.save"), primary: true },
            { id: "discard", label: t("actions.dontSave"), danger: true },
          ],
        });
        if (!choice) return; // hủy đóng giữ trạng thái
        if (choice === "save") {
          const ok = await saveTab(tabId, "save");
          if (!ok) return;
        }
      }
      await taki.recovery.discard(tabId).catch(() => undefined);
      if (tab.recoveredFrom) await taki.recovery.discard(tab.recoveredFrom).catch(() => undefined);
      await taki.closeDoc(tabId);
      handles.current.delete(tabId);
      setTabs((list) => {
        const idx = list.findIndex((x) => x.id === tabId);
        const next = list.filter((x) => x.id !== tabId);
        if (activeRef.current === tabId) setActive(next[Math.min(idx, next.length - 1)]?.id ?? "home");
        return next;
      });
    },
    [confirm, saveTab],
  );

  /** Chuyển lại bản sao từ tệp cũ bằng LibreOffice: mở tab mới; tab cũ chưa sửa thì đóng. */
  const reconvertTab = useCallback(
    async (tabId: string) => {
      update(tabId, (x) => ({ ...x, reconverting: true }));
      const r = await taki.legacy.reconvertWithLibreOffice(tabId);
      update(tabId, (x) => ({ ...x, reconverting: false }));
      if (!r.ok) return toast(errorText(r.error), "error");
      const old = tabsRef.current.find((x) => x.id === tabId);
      addOpened(r.value);
      if (old && !isDirty(old)) await closeTab(tabId);
      toast("Đã chuyển lại bằng LibreOffice — tệp gốc vẫn giữ nguyên.");
    },
    [update, addOpened, closeTab],
  );

  const reloadTab = useCallback(
    async (tabId: string) => {
      const r = await taki.reload(tabId);
      if (!r.ok) return toast(errorText(r.error), "error");
      update(tabId, (x) => ({
        ...makeTab(r.value.ref, r.value.bytes, r.value.sniff.warnings),
        mountKey: x.mountKey + 1,
      }));
    },
    [update],
  );

  // ---------- Commands ----------
  const runCommand = useCallback(
    (command: MenuCommand | string) => {
      const id = activeRef.current;
      const h = id !== "home" ? handles.current.get(id) : undefined;
      switch (command) {
        case "new-docx":
          return void newDoc("docx");
        case "new-xlsx":
          return void newDoc("xlsx");
        case "new-pptx":
          return void newDoc("pptx");
        case "new-html":
          return void newDoc("html");
        case "new-md":
          return void newDoc("md");
        case "open":
          return void openDialog();
        case "home":
          setHomePage("home");
          return setActive("home");
        case "settings":
          setHomePage("settings");
          return setActive("home");
        case "templates":
          setHomePage("templates");
          return setActive("home");
        case "palette":
          return setPalette(true);
        case "next-tab":
        case "prev-tab": {
          const ids = ["home", ...tabsRef.current.map((x) => x.id), ...toolTabsRef.current.map((x) => x.id)];
          const i = ids.indexOf(id);
          return setActive(ids[(i + (command === "next-tab" ? 1 : -1) + ids.length) % ids.length]);
        }
      }
      if (id === "home") return;
      switch (command) {
        case "save":
          return void saveTab(id, "save");
        case "save-as":
          return void saveTab(id, "saveAs");
        case "save-copy":
          return void saveTab(id, "saveCopy");
        case "export-pdf":
          return void exportTab(id, "pdf");
        case "export":
          setExportPreview(null);
          return setExportFor(id);
        case "history": {
          const tab = tabsRef.current.find((x) => x.id === id);
          if (!tab) return;
          if (!tab.ref.path) return toast("Tài liệu chưa được lưu vào đĩa nên chưa có lịch sử phiên bản.", "info");
          void taki.history.list(id).then((items) => setHistoryFor({ tabId: id, name: tab.ref.displayName, items }));
          return;
        }
        case "print":
          return void printTab(id);
        case "close-tab":
          if (id.startsWith("tool:")) return closeToolTab(id);
          return void closeTab(id);
        case "undo":
          return h?.undo();
        case "redo":
          return h?.redo();
        case "find":
          return h?.find?.(false);
        case "replace":
          return h?.find?.(true);
        case "zoom-in":
          return h?.zoom?.(1);
        case "zoom-out":
          return h?.zoom?.(-1);
        case "zoom-reset":
          return h?.zoom?.(0);
        default:
          if (command.startsWith("export-")) return void exportTab(id, command.slice(7) as ExportFormat);
      }
    },
    [closeTab, closeToolTab, exportTab, newDoc, openDialog, printTab, saveTab],
  );

  // ---------- Shell events ----------
  useEffect(() => {
    return taki.on((e) => {
      if (e.type === "open-paths") void openWithClassify(e.paths);
      else if (e.type === "menu") runCommand(e.command);
      else if (e.type === "file-changed") update(e.docId, (x) => ({ ...x, external: { deleted: e.deleted, by: e.by } }));
      else if (e.type === "collab") update(e.docId, (x) => ({ ...x, collab: e.lock }));
      else if (e.type === "before-quit") setQuitting(true);
    });
  }, [openWithClassify, runCommand, update]);

  // Tệp mở từ dòng lệnh / Open With / open-file trước khi giao diện sẵn sàng: lấy một lần sau khi đã đăng ký nhận sự kiện.
  const openRef = useRef(openWithClassify);
  openRef.current = openWithClassify;
  useEffect(() => {
    void taki.takePendingPaths().then((p) => {
      if (p.length) void openRef.current(p);
    });
  }, []);

  // Phím tắt khi menu hệ thống không bắt (ví dụ trong môi trường kiểm thử).
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (isComposing(e)) return;
      // Alt+Q như Office; Ctrl/Cmd+Shift+P như trình soạn mã
      if ((e.altKey && !e.ctrlKey && !e.metaKey && e.code === "KeyQ") || (mod(e) && e.shiftKey && e.code === "KeyP")) {
        e.preventDefault();
        setPalette(true);
        return;
      }
      if (!mod(e)) return;
      if (e.key === "Tab") {
        e.preventDefault();
        runCommand(e.shiftKey ? "prev-tab" : "next-tab");
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [runCommand]);

  // ---------- Startup: recovery + session ----------
  useEffect(() => {
    void (async () => {
      const snaps = await taki.recovery.list();
      if (snaps.length) setRecoveryList(snaps);
      const s = await taki.settings.get();
      if (s.restoreSession) {
        const sessionTabs = await taki.session.load();
        const recoveredPaths = new Set(snaps.map((x) => x.sourcePath).filter(Boolean));
        const paths = sessionTabs.map((x) => x.path).filter((p) => !recoveredPaths.has(p));
        // Một tệp lỗi không chặn khôi phục các tab khác.
        if (paths.length) await openPaths(paths);
      }
    })();
  }, [openPaths]);

  // Lưu danh sách tab của phiên.
  useEffect(() => {
    const paths = tabs.filter((x) => x.ref.path).map((x) => ({ path: x.ref.path! }));
    void taki.session.save(paths);
    const dirty = tabs.filter(isDirty).length;
    taki.setDirtyCount(dirty);
    const at = tabs.find((x) => x.id === active);
    taki.setTitle(at ? `${isDirty(at) ? "● " : ""}${at.ref.displayName} — TAKI Office Việt` : "TAKI Office Việt");
  }, [tabs, active]);

  // Snapshot phục hồi: throttled, khi idle ≥ 2 s và revision đổi (CORE-06).
  useEffect(() => {
    const secs = settings?.autosaveRecoverySeconds ?? 15;
    const timer = setInterval(async () => {
      for (const tab of tabsRef.current) {
        if (!isDirty(tab) || tab.revision === tab.snapshotRevision || Date.now() - tab.lastChangeAt < 2000) continue;
        const h = handles.current.get(tab.id);
        if (!h) continue;
        try {
          const rev = tab.revision;
          const bytes = await h.serialize();
          await taki.recovery.write(
            { docId: tab.id, revision: rev, format: NATIVE_SAVE[tab.editor], displayName: tab.ref.displayName, sourcePath: tab.ref.path, sourceFingerprint: tab.ref.fingerprint },
            bytes,
          );
          const now = tabsRef.current.find((x) => x.id === tab.id);
          if (!now || !isDirty(now) || now.savedRevision >= rev) await taki.recovery.discard(tab.id);
          else update(tab.id, (x) => ({ ...x, snapshotRevision: rev }));
        } catch (e) {
          console.warn("snapshot failed", e);
        }
      }
    }, Math.max(5, secs) * 1000);
    return () => clearInterval(timer);
  }, [settings?.autosaveRecoverySeconds, update]);

  const restoreSnapshot = useCallback(
    async (meta: RecoverySnapshotMeta, action: "recover" | "original" | "discard") => {
      setRecoveryList((l) => l.filter((x) => x.docId !== meta.docId));
      if (action === "discard") return void taki.recovery.discard(meta.docId);
      if (action === "original") {
        if (meta.sourcePath) await openPaths([meta.sourcePath]);
        return; // giữ snapshot cho đến khi người dùng bỏ
      }
      const r = await taki.recovery.read(meta.docId);
      if (!r.ok) return toast(errorText(r.error), "error");
      let ref;
      let lockedBy: ForeignLock | undefined;
      let collabReadOnly = false;
      if (meta.sourcePath) {
        // COLLAB-01: cùng hộp thoại khóa như khi mở tệp; chọn "bản sao" → khôi phục vào tài liệu chưa đặt tên.
        const checks = await taki.collab.check([meta.sourcePath]).catch(() => []);
        const chosen = await chooseOpenModes([meta.sourcePath], checks, confirm);
        if (!chosen.paths.length) return; // hủy: bản khôi phục vẫn được giữ, hỏi lại lần mở ứng dụng sau
        if (chosen.modes[meta.sourcePath] !== "copy") {
          const opened = await taki.openPaths([meta.sourcePath], chosen.modes);
          const o = opened[0];
          if (o?.ok && o.value) {
            ref = o.value.ref;
            lockedBy = o.value.lockedBy;
            collabReadOnly = !!o.value.collabReadOnly;
          }
        }
      }
      if (!ref) ref = await taki.registerUntitled(meta.format, `${meta.displayName} (khôi phục)`);
      const a = meta.sourceFingerprint;
      const b = ref.fingerprint;
      const sourceChanged = !!meta.sourcePath && !!a && (!b || a.size !== b.size || a.mtimeMs !== b.mtimeMs);
      const existing = tabsRef.current.find((x) => x.id === ref!.id);
      const tab = makeTab(ref, r.value.bytes, [], {
        revision: 1,
        savedRevision: 0,
        recoveredFrom: meta.docId,
        lastChangeAt: Date.now(),
        mountKey: (existing?.mountKey ?? 0) + 1,
        staleSource: sourceChanged,
        external: sourceChanged ? { deleted: false } : undefined,
        ...(lockedBy || collabReadOnly ? { collab: lockedBy ?? null, lockReadOnly: true } : {}),
      });
      tab.state = "dirty";
      setTabs((list) => [...list.filter((x) => x.id !== ref!.id), tab]);
      if (sourceChanged) toast(t("dialogs.recoverySourceChanged") + " Khi lưu, ứng dụng sẽ hỏi trước khi ghi đè.", "warning");
      setActive(ref.id);
      toast("Đã mở bản khôi phục. Hãy lưu để giữ thay đổi.", "info");
    },
    [openPaths, confirm],
  );

  // ---------- Host for editors ----------
  /** Trợ lý AI qua cầu IPC: AbortSignal → ai.cancel; lỗi trả về dạng Error có thông báo tiếng Việt. */
  const aiService = useMemo<AiService>(
    () => ({
      status: () => taki.ai.status(),
      run: async (req, signal) => {
        const id = nextAiRequestId();
        const onAbort = () => void taki.ai.cancel(id);
        signal?.addEventListener("abort", onAbort, { once: true });
        try {
          const r = await taki.ai.run(id, req);
          // Giữ mã lỗi để luồng hàng loạt (AG-07) biết lỗi nào thử lại được (giới hạn tốc độ, hết giờ…).
          if (!r.ok) throw Object.assign(new Error(r.error.code === "CANCELED" ? "Đã dừng" : aiErrorText(r.error)), { code: r.error.code, detail: r.error.detail, retryable: r.error.retryable, retryAfterMs: r.error.retryAfterMs });
          return r.value;
        } finally {
          signal?.removeEventListener("abort", onAbort);
        }
      },
      beginBatch: async (b) => {
        const r = await taki.ai.batchBegin(b);
        if (!r.ok) throw Object.assign(new Error(aiErrorText(r.error)), { code: r.error.code, detail: r.error.detail });
        return r.value;
      },
    }),
    [],
  );

  const hostFor = useCallback(
    (tabId: string): EditorHost => ({
      ai: aiService,
      changed: () =>
        update(tabId, (x) => ({ ...x, revision: x.revision + 1, lastChangeAt: Date.now(), state: x.state === "saving" ? "saving" : x.ref.access === "read" ? "readOnly" : "dirty" })),
      notify: (m, k) => toast(m, k),
      setStatus: (s) => update(tabId, (x) => (x.status === s ? x : { ...x, status: s })),
      confirm: async (message, opts) =>
        (await confirm({ title: opts?.title ?? "Xác nhận", message, buttons: [{ id: "ok", label: opts?.okLabel ?? t("actions.ok"), primary: !opts?.danger, danger: opts?.danger }] })) === "ok",
      command: (c) => {
        setActive(tabId);
        runCommand(c);
      },
      saveOutput: async (format, bytes, suggestedName) => {
        const r = await taki.exportDoc({ docId: tabId, format: format as ExportFormat, suggestedName, bytes });
        if (!r.ok) {
          toast(t("toast.exportFailed", { reason: errorText(r.error) }), "error");
          return false;
        }
        if (r.value) {
          const out = r.value;
          toast(t("toast.exported", { name: out.name }), "success", [{ label: t("actions.showInFolder"), run: () => void taki.shell.showInFolder(out.path) }]);
        }
        return !!r.value;
      },
    }),
    [aiService, confirm, runCommand, update],
  );
  const hosts = useMemo(() => new Map<string, EditorHost>(), []);
  const toolHosts = useMemo(() => new Map<string, ToolHost>(), []);
  const getToolHost = (id: string): ToolHost => {
    let h = toolHosts.get(id);
    if (!h) {
      h = {
        openDocument: (format, bytes, name) => newDoc(format, bytes, name),
        saveOutput: async (format, bytes, suggestedName) => {
          const r = await taki.exportDoc({ docId: null, format: format as ExportFormat, suggestedName, bytes });
          if (!r.ok) {
            toast(t("toast.exportFailed", { reason: errorText(r.error) }), "error");
            return false;
          }
          if (r.value) {
            const out = r.value;
            toast(t("toast.exported", { name: out.name }), "success", [
              { label: t("actions.openFile"), run: () => void taki.shell.openExternalFile(out.path) },
              { label: t("actions.showInFolder"), run: () => void taki.shell.showInFolder(out.path) },
            ]);
          }
          return !!r.value;
        },
        notify: (m, k) => toast(m, k),
        confirm: async (message, opts) =>
          (await confirm({ title: opts?.title ?? "Xác nhận", message, buttons: [{ id: "ok", label: opts?.okLabel ?? t("actions.ok"), primary: !opts?.danger, danger: opts?.danger }] })) === "ok",
        kv: {
          get: async <T,>(ns: string) => (await taki.kv.get(ns)) as T | null,
          set: (ns, value) => taki.kv.set(ns, value),
        },
        onKvChanged: (cb) =>
          taki.on((e) => {
            if (e.type === "sync-applied") cb(e.namespaces);
          }),
        setStatus: (s) => setToolTabs((l) => l.map((x) => (x.id === id && x.status !== s ? { ...x, status: s } : x))),
      };
      toolHosts.set(id, h);
    }
    return h;
  };
  const getHost = (id: string) => {
    let h = hosts.get(id);
    if (!h) {
      h = hostFor(id);
      hosts.set(id, h);
    }
    return h;
  };

  // ---------- Drag & drop ----------
  const onDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setDragOver(false);
    const paths = [...e.dataTransfer.files].map((f) => taki.pathForFile(f)).filter(Boolean);
    void openWithClassify(paths);
  };

  const activeTab = tabs.find((x) => x.id === active);

  // ---------- Bảng lệnh: phản ánh đúng ngữ cảnh ----------
  const paletteCommands = useMemo<PaletteCommand[]>(() => {
    const noDoc = activeTab ? undefined : "Cần mở một tài liệu";
    const c = (id: string, label: string, group: string, icon: string, run: () => void, extra: Partial<PaletteCommand> = {}): PaletteCommand => ({ id, label, group, icon, run, ...extra });
    const cmds: PaletteCommand[] = [
      c("new-docx", "Văn bản mới", "Tạo mới", "doc", () => runCommand("new-docx"), { shortcut: "Ctrl+N", keywords: "word docx tai lieu" }),
      c("new-xlsx", "Bảng tính mới", "Tạo mới", "sheet", () => runCommand("new-xlsx"), { keywords: "excel xlsx" }),
      c("new-pptx", "Trình chiếu mới", "Tạo mới", "slide", () => runCommand("new-pptx"), { keywords: "powerpoint pptx slide" }),
      c("new-html", "Trang HTML mới", "Tạo mới", "html", () => runCommand("new-html")),
      c("new-md", "Ghi chú Markdown mới", "Tạo mới", "md", () => runCommand("new-md")),
      c("open", "Mở tệp…", "Tệp", "folder", () => runCommand("open"), { shortcut: "Ctrl+O" }),
      c("save", "Lưu", "Tệp", "save", () => runCommand("save"), { shortcut: "Ctrl+S", disabledReason: noDoc ?? (activeTab?.doc.readOnly ? "Tệp chỉ đọc — dùng Lưu thành" : undefined) }),
      c("save-as", "Lưu thành…", "Tệp", "copyDoc", () => runCommand("save-as"), { shortcut: "Ctrl+Shift+S", disabledReason: noDoc }),
      c("save-copy", "Lưu bản sao…", "Tệp", "copyDoc", () => runCommand("save-copy"), { disabledReason: noDoc }),
      c("export", "Xuất…", "Tệp", "export", () => runCommand("export"), { disabledReason: noDoc, keywords: "pdf docx html md csv" }),
      c("export-pdf", "Xuất PDF", "Tệp", "pdf", () => runCommand("export-pdf"), { shortcut: "Ctrl+Shift+E", disabledReason: noDoc ?? (activeTab?.editor === "pdf" ? "Đã là PDF — dùng Lưu bản sao" : undefined) }),
      c("print", "In…", "Tệp", "print", () => runCommand("print"), { shortcut: "Ctrl+P", disabledReason: noDoc ?? (activeTab?.editor === "pdf" ? "In PDF trực tiếp chưa hỗ trợ — dùng Lưu bản sao rồi in bằng trình đọc PDF của hệ thống" : undefined) }),
      c("history", "Lịch sử phiên bản…", "Tệp", "clock", () => runCommand("history"), { disabledReason: noDoc ?? (activeTab && !activeTab.ref.path ? "Tài liệu chưa được lưu vào đĩa" : undefined), keywords: "phien ban khoi phuc version" }),
      c("close-tab", "Đóng tab", "Tệp", "close", () => runCommand("close-tab"), { shortcut: "Ctrl+W", disabledReason: active === "home" ? "Không có tab để đóng" : undefined }),
      c("undo", "Hoàn tác", "Sửa", "undo", () => runCommand("undo"), { shortcut: "Ctrl+Z", disabledReason: noDoc }),
      c("redo", "Làm lại", "Sửa", "redo", () => runCommand("redo"), { shortcut: "Ctrl+Y", disabledReason: noDoc }),
      c("find", "Tìm…", "Sửa", "search", () => runCommand("find"), { shortcut: "Ctrl+F", disabledReason: noDoc }),
      c("replace", "Thay thế…", "Sửa", "search", () => runCommand("replace"), { shortcut: "Ctrl+H", disabledReason: noDoc ?? (activeTab?.editor === "pdf" ? "PDF không hỗ trợ thay thế" : undefined) }),
      c("zoom-in", "Phóng to", "Xem", "plus", () => runCommand("zoom-in"), { shortcut: "Ctrl+=", disabledReason: noDoc }),
      c("zoom-out", "Thu nhỏ", "Xem", "minus", () => runCommand("zoom-out"), { shortcut: "Ctrl+-", disabledReason: noDoc }),
      c("home", "Trang chủ", "Đi tới", "home", () => runCommand("home")),
      c("templates", "Kho mẫu", "Đi tới", "template", () => runCommand("templates"), { keywords: "mau bao gia thu chi" }),
      c("recent", "Tệp gần đây", "Đi tới", "clock", () => {
        setHomePage("recent");
        setActive("home");
      }),
      c("settings", "Cài đặt", "Đi tới", "settings", () => runCommand("settings"), { shortcut: "Ctrl+,", keywords: "giao dien toi sang theme" }),
      ...TOOLS.map((tl) => c(`tool-${tl.id}`, tl.title, "Công cụ", tl.icon, () => openTool(tl.id), { keywords: tl.description, disabledReason: toolOffReason(tl) })),
      ...tabs.map((x) => c(`tab-${x.id}`, `Chuyển tới: ${x.ref.displayName}`, "Tab đang mở", "doc", () => setActive(x.id))),
    ];
    return cmds;
  }, [activeTab, active, tabs, runCommand, openTool]);

  return (
    <div
      className="sh-app"
      onDragOver={(e) => {
        if (e.dataTransfer.types.includes("Files")) {
          e.preventDefault();
          setDragOver(true);
        }
      }}
      onDragLeave={(e) => {
        if (e.currentTarget === e.target || !e.relatedTarget) setDragOver(false);
      }}
      onDrop={onDrop}
    >
      <TabBar
        tabs={tabs}
        active={active}
        onActivate={setActive}
        onClose={(id) => void closeTab(id)}
        onReorder={(from, to) =>
          setTabs((l) => {
            const n = [...l];
            const [m] = n.splice(from, 1);
            n.splice(to, 0, m);
            return n;
          })
        }
        onNew={(f) => void newDoc(f)}
        toolTabs={toolTabs}
        onCloseTool={closeToolTab}
      />
      <CommandBar
        onHome={active === "home"}
        canSave={!!activeTab}
        printReason={activeTab?.editor === "pdf" ? "In PDF trực tiếp chưa hỗ trợ — dùng Lưu bản sao rồi in bằng trình đọc PDF của hệ thống" : undefined}
        dirty={!!activeTab && isDirty(activeTab)}
        query={homeQuery}
        onQuery={(q) => {
          setHomeQuery(q);
          if (q && homePage !== "recent") setHomePage("recent");
          setActive("home");
        }}
        onNew={(f) => void newDoc(f)}
        run={runCommand}
      />
      <main className="sh-main">
        <section className="sh-view" hidden={active !== "home"} aria-label={t("home.title")}>
          <Home
            page={homePage}
            setPage={setHomePage}
            version={homeVersion}
            query={homeQuery}
            onNew={(f) => void newDoc(f)}
            onOpen={() => void openDialog()}
            onOpenPath={(p) => void openPaths([p])}
            onTemplate={(id) => void openTemplate(id)}
            onOpenResult={(r) => handleOpenResults([r], [""])}
            onStatus={setHomeStatus}
            onTool={openTool}
            settingsSlot={
              settings && (
                <SettingsPage
                  settings={settings}
                  onChange={async (patch) => {
                    try {
                      setSettings(await taki.settings.set(patch));
                    } catch (e) {
                      // Main từ chối (vd. chính sách tổ chức chặn nhà cung cấp AI) — báo, giữ cài đặt cũ.
                      const d = /aiOrg\w+/.exec(String((e as Error)?.message ?? ""))?.[0];
                      toast(d && AI_DETAIL[d] ? AI_DETAIL[d] : "Không lưu được cài đặt", "error");
                    }
                  }}
                  onReset={async () => {
                    if ((await confirm({ title: t("settings.reset"), message: t("settings.resetConfirm"), buttons: [{ id: "ok", label: t("settings.reset"), danger: true }] })) === "ok")
                      setSettings(await taki.settings.reset());
                  }}
                />
              )
            }
          />
        </section>
        {tabs.map((tab) => (
          <section key={tab.id} className="sh-view" hidden={tab.id !== active} aria-label={tab.ref.displayName}>
            <EditorPane
              key={tab.mountKey}
              tab={tab}
              active={tab.id === active}
              host={getHost(tab.id)}
              onHandle={(h) => (h ? handles.current.set(tab.id, h) : handles.current.delete(tab.id))}
              onReload={() => void reloadTab(tab.id)}
              onSaveCopy={() => void saveTab(tab.id, "saveCopy")}
              onDismissExternal={() => update(tab.id, (x) => ({ ...x, external: undefined }))}
              onReconvert={() => void reconvertTab(tab.id)}
              onDismissConverted={() => update(tab.id, (x) => ({ ...x, converted: null }))}
            />
          </section>
        ))}
        {toolTabs.map((tt) => (
          <section key={tt.id} className="sh-view" hidden={tt.id !== active} aria-label={tt.title}>
            <ToolPane toolId={tt.toolId} host={getToolHost(tt.id)} active={tt.id === active} args={tt.args} />
          </section>
        ))}
      </main>
      <StatusBar tab={activeTab} homeStatus={toolTabs.find((x) => x.id === active)?.status || homeStatus} onZoom={(d) => handles.current.get(active)?.zoom?.(d)} />
      {dragOver && (
        <div className="sh-drop" aria-hidden="true">
          <Icon name="folder" size={40} />
          <div>{t("home.dropHint")}</div>
        </div>
      )}
      {classified && (
        <OpenFilesDialog
          files={classified}
          onCancel={() => setClassified(null)}
          onOpen={(paths) => {
            setClassified(null);
            void openPaths(paths);
          }}
        />
      )}
      {exportFor && tabs.find((x) => x.id === exportFor) && (
        <ExportDialog
          editor={tabs.find((x) => x.id === exportFor)!.editor}
          displayName={tabs.find((x) => x.id === exportFor)!.ref.displayName}
          preview={exportPreview}
          jobs={jobs}
          onPreview={async () => {
            const h = handles.current.get(exportFor);
            const raw = await h?.exportAs("pdf").catch(() => null);
            const p = raw ? await withEmbeddedFonts(raw) : null;
            setExportPreview(p?.printHtml ?? p?.pdfOptions?.sections?.[0]?.html ?? "<p style='font-family:sans-serif;padding:16px'>Không dựng được bản xem trước.</p>");
          }}
          onExport={(f, name, openAfter) => void exportTab(exportFor, f, name, openAfter)}
          onShow={(p) => void taki.shell.showInFolder(p)}
          onClearDone={() => setJobs((l) => l.filter((j) => j.state === "running"))}
          onClose={() => setExportFor(null)}
        />
      )}
      {recoveryList.length > 0 && <RecoveryDialog items={recoveryList} onAction={(m, a) => void restoreSnapshot(m, a)} onClose={() => setRecoveryList([])} />}
      {conflict && (
        <ConflictDialog
          name={tabs.find((x) => x.id === conflict.tabId)?.ref.displayName ?? ""}
          onChoose={async (c) => {
            const { tabId, mode } = conflict;
            setConflict(null);
            update(tabId, (x) => ({ ...x, state: isDirty(x) ? "dirty" : "clean" }));
            if (c === "copy") await saveTab(tabId, "saveCopy");
            else if (c === "overwrite") await saveTab(tabId, mode, true);
            else if (c === "reload") await reloadTab(tabId);
          }}
        />
      )}
      {quitting && (
        <QuitDialog
          names={tabs.filter(isDirty).map((x) => x.ref.displayName)}
          onCancel={() => setQuitting(false)}
          onQuit={async (keepDrafts) => {
            if (!keepDrafts)
              for (const x of tabsRef.current) {
                await taki.recovery.discard(x.id).catch(() => undefined);
                if (x.recoveredFrom) await taki.recovery.discard(x.recoveredFrom).catch(() => undefined);
              }
            taki.confirmQuit();
          }}
        />
      )}
      {palette && <CommandPalette commands={paletteCommands} onClose={() => setPalette(false)} />}
      {historyFor && (
        <HistoryDialog
          name={historyFor.name}
          items={historyFor.items}
          onClose={() => setHistoryFor(null)}
          onOpen={async (vid) => {
            const tab = tabsRef.current.find((x) => x.id === historyFor.tabId);
            const r = await taki.history.read(historyFor.tabId, vid);
            setHistoryFor(null);
            if (!r.ok || !tab) return toast(r.ok ? t("errors.NOT_FOUND") : errorText(r.error), "error");
            const when = new Date(Number(vid.split("-")[0])).toLocaleString("vi-VN", { dateStyle: "short", timeStyle: "short" });
            await newDoc(NATIVE_SAVE[tab.editor], r.value, `${tab.ref.displayName} (phiên bản ${when})`);
          }}
        />
      )}
      {confirmReq && <ConfirmDialog req={confirmReq} />}
      {pwReq && <LegacyPasswordDialog req={pwReq} />}
      <Toasts />
    </div>
  );
}

function StatusBar({ tab, homeStatus, onZoom }: { tab?: Tab; homeStatus: string; onZoom: (d: 1 | -1 | 0) => void }) {
  if (!tab)
    return (
      <footer className="sh-status">
        <span>{homeStatus || "Sẵn sàng"}</span>
        <span className="sh-status-spacer" />
        <span className="sh-status-muted">{t("home.offline")}</span>
      </footer>
    );
  const dirty = isDirty(tab);
  const stateLabel = tab.state === "saving" ? t("status.saving") : tab.state === "conflict" ? t("status.conflict") : dirty ? t("status.dirty") : t("status.saved");
  return (
    <footer className="sh-status">
      <span className="sh-status-extra">{tab.status || tab.ref.displayName}</span>
      <span className="sh-status-sep" />
      <span className={`sh-chip ${tab.doc.readOnly ? "is-ro" : ""}`}>{tab.doc.readOnly ? t("status.readOnly") : t("status.editable")}</span>
      {tab.collab && (
        <span className="sh-chip is-collab" title={lockText(tab.collab)} data-testid="collab-presence">
          {presenceText(tab.collab)}
        </span>
      )}
      <span className={`sh-savestate ${dirty ? "is-dirty" : ""}`} aria-live="polite">
        {stateLabel}
      </span>
      <span className="sh-status-spacer" />
      <span className="sh-status-path" title={tab.ref.path ?? ""}>
        {tab.ref.path ?? "Chưa lưu vào đĩa"}
      </span>
      <span className="sh-status-sep" />
      <span className="sh-zoom" role="group" aria-label="Thu phóng">
        <button type="button" className="tk-tool" aria-label={t("actions.zoomOut")} onClick={() => onZoom(-1)}>
          <Icon name="minus" size={15} />
        </button>
        <button type="button" className="sh-zoom-reset" title="Về 100%" onClick={() => onZoom(0)}>
          100%
        </button>
        <button type="button" className="tk-tool" aria-label={t("actions.zoomIn")} onClick={() => onZoom(1)}>
          <Icon name="plus" size={15} />
        </button>
      </span>
    </footer>
  );
}
