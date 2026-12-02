import type { Dict } from "./vi";
import { vi } from "./vi";

/** English strings (partial; falls back to Vietnamese for missing keys). */
export const en: DeepPartial<Dict> = {
  app: { tagline: "Free office suite that runs on your computer" },
  home: {
    title: "Home",
    create: "Create",
    open: "Open file…",
    dropHint: "Drop files here to open",
    templates: "Templates",
    recent: "Recent",
    pinned: "Pinned",
    searchPlaceholder: "Search by name or location",
    filterAll: "All",
    emptyRecent: "No recent files yet.",
    noResult: "No files match.",
    pin: "Pin",
    unpin: "Unpin",
    remove: "Remove from list",
  },
  actions: { save: "Save", saveAs: "Save as…", saveCopy: "Save a copy…", export: "Export", print: "Print", close: "Close", cancel: "Cancel", settings: "Settings", home: "Home" },
  settings: { title: "Settings", language: "Language", theme: "Theme", themeSystem: "System", themeLight: "Light", themeDark: "Dark" },
};
void vi;

type DeepPartial<T> = { [K in keyof T]?: T[K] extends object ? DeepPartial<T[K]> : T[K] };
