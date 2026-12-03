import { contextBridge, ipcRenderer, webUtils } from "electron";
import { IPC, type ShellEvent, type TakiBridge } from "../shared/api";

const inv = <T>(ch: string, ...args: unknown[]) => ipcRenderer.invoke(ch, ...args) as Promise<T>;

const bridge: TakiBridge = {
  info: () => inv(IPC.info),
  policy: () => inv(IPC.policyGet),
  pickFiles: () => inv(IPC.pickFiles),
  classify: (paths) => inv(IPC.classify, paths),
  openPaths: (paths, modes) => inv(IPC.openPaths, paths, modes),
  collab: { check: (paths) => inv(IPC.collabCheck, paths) },
  legacy: { reconvertWithLibreOffice: (docId) => inv(IPC.legacyReconvert, docId), openWithPassword: (p, pw) => inv(IPC.legacyOpenWithPassword, p, pw) },
  // Kéo thả: chỉ File thật (do người dùng thả) mới có đường dẫn; báo cho Main cấp quyền đúng đường dẫn đó.
  pathForFile: (file) => {
    const p = webUtils.getPathForFile(file);
    if (p) ipcRenderer.send(IPC.grantDropped, [p]);
    return p;
  },
  reload: (docId) => inv(IPC.reload, docId),
  save: (req) => inv(IPC.save, req),
  exportDoc: (req) => inv(IPC.exportDoc, req),
  print: (html) => inv(IPC.print, html),
  renderPdf: (req) => inv(IPC.renderPdf, req),
  closeDoc: (docId) => inv(IPC.closeDoc, docId),
  registerUntitled: (format, name) => inv(IPC.registerUntitled, format, name),
  recent: {
    list: () => inv(IPC.recentList),
    pin: (p, pinned) => inv(IPC.recentPin, p, pinned),
    remove: (p) => inv(IPC.recentRemove, p),
    locate: (p) => inv(IPC.recentLocate, p),
  },
  settings: {
    get: () => inv(IPC.settingsGet),
    set: (patch) => inv(IPC.settingsSet, patch),
    reset: () => inv(IPC.settingsReset),
    chooseOutputFolder: () => inv(IPC.settingsOutputFolder),
  },
  recovery: {
    write: (meta, bytes) => inv(IPC.recoveryWrite, meta, bytes),
    list: () => inv(IPC.recoveryList),
    read: (docId) => inv(IPC.recoveryRead, docId),
    discard: (docId) => inv(IPC.recoveryDiscard, docId),
  },
  session: {
    save: (tabs) => inv(IPC.sessionSave, tabs),
    load: () => inv(IPC.sessionLoad),
  },
  templates: {
    list: () => inv(IPC.templatesList),
    read: (id) => inv(IPC.templatesRead, id),
  },
  catalog: {
    state: () => inv(IPC.catalogState),
    fetch: (url: string) => inv(IPC.catalogFetch, url),
    preview: (url: string, entryId: string) => inv(IPC.catalogPreview, url, entryId),
    probe: (url: string) => inv(IPC.catalogProbe, url),
    add: (url: string, key: string) => inv(IPC.catalogAdd, url, key),
    remove: (url: string) => inv(IPC.catalogRemove, url),
    install: (url: string, entryId: string) => inv(IPC.catalogInstall, url, entryId),
    uninstall: (id: string) => inv(IPC.catalogUninstall, id),
  },
  history: {
    list: (docId) => inv(IPC.historyList, docId),
    read: (docId, id) => inv(IPC.historyRead, docId, id),
  },
  ai: {
    status: () => inv(IPC.aiStatus),
    run: (id, req) => inv(IPC.aiRun, id, req),
    cancel: (id) => inv(IPC.aiCancel, id),
    batchBegin: (b) => inv(IPC.aiBatchBegin, b),
    listModels: (cfg) => inv(IPC.aiModels, cfg),
    test: (cfg) => inv(IPC.aiTest, cfg),
    setKey: (provider, key, baseUrl) => inv(IPC.aiSetKey, provider, key, baseUrl),
  },
  sync: {
    status: () => inv(IPC.syncStatus),
    chooseFolder: () => inv(IPC.syncChooseFolder),
    disable: () => inv(IPC.syncDisable),
    syncNow: () => inv(IPC.syncNow),
    conflicts: () => inv(IPC.syncConflicts),
    openConflictsFolder: () => inv(IPC.syncOpenConflicts),
  },
  kv: {
    get: (ns) => inv(IPC.kvGet, ns),
    set: (ns, value) => inv(IPC.kvSet, ns, value),
  },
  integrations: {
    status: () => inv(IPC.integrationsStatus),
    launch: () => inv(IPC.integrationsLaunch),
    register: (id) => inv(IPC.integrationsRegister, id),
  },
  clipboard: { readForPaste: () => inv(IPC.clipboardReadForPaste) },
  shell: {
    showInFolder: (p) => inv(IPC.showInFolder, p),
    openExternalFile: (p) => inv(IPC.openExternalFile, p),
  },
  setDirtyCount: (n) => ipcRenderer.send(IPC.dirtyCount, n),
  setTitle: (title) => ipcRenderer.send(IPC.setTitle, title),
  confirmQuit: () => ipcRenderer.send(IPC.confirmQuit),
  takePendingPaths: () => inv(IPC.takePendingPaths),
  on: (listener) => {
    const h = (_e: unknown, ev: ShellEvent) => listener(ev);
    ipcRenderer.on(IPC.event, h);
    return () => ipcRenderer.removeListener(IPC.event, h);
  },
};

contextBridge.exposeInMainWorld("taki", bridge);
