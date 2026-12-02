import { useEffect, useMemo, useState, type ReactNode } from "react";
import { EDITOR_FOR_FORMAT, getCapability, type DocFormat, type RecentEntry, type TemplateRecord } from "@taki/core";
import { formatBytes, t } from "@taki/i18n";
import { Icon } from "@taki/ui";
import { vnIncludes } from "@taki/vn-tools";
import type { OpenedDocument, Result } from "../shared/api";
import { taki } from "./bridge";
import { FileBadge, FormatTag } from "./FileBadge";
import { NEW_FORMATS } from "./state";
import { catalogErrorText, OnlineTemplates } from "./OnlineTemplates";
import { toast } from "./toasts";
import { TOOLS as TOOL_ENTRIES, toolOffReason } from "./tools";

export type HomePage = "home" | "recent" | "pinned" | "templates" | "tools" | "settings";

const CARD_DESC: Record<string, string> = {
  docx: "Tạo tệp DOCX để soạn thảo, định dạng và xử lý văn bản.",
  xlsx: "Tạo tệp XLSX để tính toán, thống kê và phân tích dữ liệu.",
  pptx: "Tạo tệp PPTX để thiết kế và trình bày bài thuyết trình.",
  pdf: "Mở PDF để đọc, tìm, chú thích và tổ chức trang.",
  html: "Tạo tệp HTML để xây dựng trang web tĩnh đơn giản.",
  md: "Tạo tệp MD để ghi chú, soạn thảo tài liệu nhẹ.",
};
const CARD_TITLE: Record<string, string> = {
  docx: "Tài liệu văn bản",
  xlsx: "Bảng tính",
  pptx: "Trình chiếu",
  pdf: "Tài liệu PDF",
  html: "Trang web HTML",
  md: "Ghi chú Markdown",
};
const FILTERS: (DocFormat | "all")[] = ["all", "docx", "xlsx", "pptx", "pdf", "html", "md"];

export function formatWhen(ms?: number): string {
  if (!ms) return "—";
  const d = new Date(ms);
  const now = new Date();
  const time = d.toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });
  const sameDay = d.toDateString() === now.toDateString();
  const y = new Date(now);
  y.setDate(now.getDate() - 1);
  if (sameDay) return `Hôm nay ${time}`;
  if (d.toDateString() === y.toDateString()) return `Hôm qua ${time}`;
  return `${d.toLocaleDateString("vi-VN", { day: "2-digit", month: "2-digit", year: "numeric" })} ${time}`;
}

function dirOf(p: string) {
  const i = Math.max(p.lastIndexOf("/"), p.lastIndexOf("\\"));
  return i > 0 ? p.slice(0, i) : p;
}

export function Home({ page, setPage, version, onNew, onOpen, onOpenPath, onTemplate, onOpenResult, query, settingsSlot, onStatus, onTool }: {
  onTool: (id: string) => void;
  page: HomePage;
  setPage: (p: HomePage) => void;
  version: number;
  onNew: (f: DocFormat) => void;
  onOpen: () => void;
  onOpenPath: (p: string) => void;
  onTemplate: (id: string) => void;
  onOpenResult: (r: Result<OpenedDocument | null>) => void;
  query: string;
  settingsSlot: ReactNode;
  onStatus: (s: string) => void;
}) {
  const [recent, setRecent] = useState<RecentEntry[]>([]);
  const [templates, setTemplates] = useState<TemplateRecord[]>([]);
  useEffect(() => {
    void taki.recent.list().then(setRecent);
  }, [version]);
  useEffect(() => {
    void taki.templates.list().then(setTemplates);
  }, []);

  const actions = {
    pin: async (e: RecentEntry) => setRecent(await taki.recent.pin(e.path, !e.pinned)),
    remove: async (e: RecentEntry) => setRecent(await taki.recent.remove(e.path)),
    locate: async (e: RecentEntry) => {
      const r = await taki.recent.locate(e.path);
      onOpenResult(r);
      setRecent(await taki.recent.list());
    },
  };

  const nav: { id: HomePage; icon: string; label: string }[] = [
    { id: "home", icon: "home", label: "Trang chủ" },
    { id: "recent", icon: "clock", label: "Gần đây" },
    { id: "pinned", icon: "pin", label: "Đã ghim" },
    { id: "templates", icon: "template", label: "Kho mẫu" },
    { id: "tools", icon: "tools", label: "Công cụ" },
  ];

  useEffect(() => {
    if (page === "home" || page === "recent") onStatus(`${recent.length} tệp gần đây · ${recent.filter((r) => r.pinned).length} tệp đã ghim`);
    else if (page === "templates") onStatus(`${templates.length} mẫu`);
    else onStatus("Sẵn sàng");
  }, [page, recent, templates, onStatus]);

  return (
    <div className="hm">
      <nav className="hm-side" aria-label="Điều hướng">
        <ul>
          {nav.map((n) => (
            <li key={n.id}>
              <button type="button" className={`hm-nav ${page === n.id ? "is-active" : ""}`} aria-current={page === n.id ? "page" : undefined} onClick={() => setPage(n.id)}>
                <Icon name={n.icon} size={19} />
                <span>{n.label}</span>
              </button>
            </li>
          ))}
        </ul>
        <div className="hm-side-sep" />
        <div className="hm-side-title">Tạo nhanh</div>
        <ul>
          {NEW_FORMATS.map((f) => (
            <li key={f.format}>
              <button type="button" className="hm-nav hm-nav-sm" onClick={() => (f.format === "pdf" ? onOpen() : onNew(f.format))}>
                <FileBadge format={f.format} size={22} />
                <span>{f.format === "pdf" ? "Tệp PDF" : `${f.label} (${f.format.toUpperCase()})`}</span>
              </button>
            </li>
          ))}
        </ul>
        <div className="hm-side-sep" />
        <ul>
          <li>
            <button type="button" className={`hm-nav ${page === "settings" ? "is-active" : ""}`} onClick={() => setPage("settings")}>
              <Icon name="settings" size={19} />
              <span>Cài đặt</span>
            </button>
          </li>
        </ul>
      </nav>
      <div className="hm-content">
        {page === "home" && (
          <div className="hm-page">
            <h1>Chào mừng đến với TAKI Office Việt</h1>
            <p className="hm-sub">Bộ ứng dụng văn phòng gọn nhẹ, dành cho người Việt — chạy trên máy bạn, không cần đăng nhập.</p>
            <div className="hm-cards">
              {NEW_FORMATS.map((f) => (
                <button key={f.format} type="button" className="hm-card" onClick={() => (f.format === "pdf" ? onOpen() : onNew(f.format))}>
                  <FileBadge format={f.format} size={56} />
                  <span className="hm-card-text">
                    <span className="hm-card-title">{CARD_TITLE[f.format]}</span>
                    <span className="hm-card-desc">{CARD_DESC[f.format]}</span>
                  </span>
                </button>
              ))}
            </div>
            <div className="hm-drop">
              <Icon name="folder" size={18} />
              <span>{t("home.dropHint")} — hoặc</span>
              <button type="button" className="tk-btn tk-btn-primary" onClick={onOpen}>
                <Icon name="folder" size={16} />
                <span>Mở tệp…</span>
              </button>
            </div>
            <h2 className="hm-h2">Tệp gần đây</h2>
            <RecentTable items={recent.slice(0, 8)} query={query} onOpenPath={onOpenPath} actions={actions} empty={t("home.emptyRecent")} />
          </div>
        )}
        {(page === "recent" || page === "pinned") && <RecentPage page={page} recent={recent} onOpenPath={onOpenPath} actions={actions} initialQuery={query} />}
        {page === "templates" && <TemplatesPage templates={templates} onTemplate={onTemplate} onReload={() => void taki.templates.list().then(setTemplates)} />}
        {page === "tools" && <ToolsPage onTool={onTool} />}
        {page === "settings" && settingsSlot}
      </div>
    </div>
  );
}

type RecentActions = { pin: (e: RecentEntry) => void; remove: (e: RecentEntry) => void; locate: (e: RecentEntry) => void };

function RecentPage({ page, recent, onOpenPath, actions, initialQuery }: { page: "recent" | "pinned"; recent: RecentEntry[]; onOpenPath: (p: string) => void; actions: RecentActions; initialQuery: string }) {
  const [q, setQ] = useState(initialQuery);
  const [filter, setFilter] = useState<DocFormat | "all">("all");
  useEffect(() => setQ(initialQuery), [initialQuery]);
  const match = (e: RecentEntry) =>
    (filter === "all" || e.format === filter || (filter === "xlsx" && (e.format === "csv" || e.format === "tsv"))) && (vnIncludes(e.name, q) || vnIncludes(e.path, q));
  const pinned = recent.filter((e) => e.pinned && match(e));
  const rest = recent.filter((e) => !e.pinned && match(e));
  return (
    <div className="hm-page">
      <h1>{page === "pinned" ? "Đã ghim" : "Tệp gần đây"}</h1>
      <div className="hm-filters">
        <div className="hm-search">
          <Icon name="search" size={17} />
          <input value={q} onChange={(e) => setQ(e.target.value)} placeholder={t("home.searchPlaceholder")} aria-label="Tìm tệp gần đây" />
          {q && (
            <button type="button" className="tk-tool" aria-label="Xóa tìm kiếm" onClick={() => setQ("")}>
              <Icon name="close" size={14} />
            </button>
          )}
        </div>
        <span className="hm-filter-label">Định dạng:</span>
        <div className="hm-chips" role="group" aria-label="Lọc theo định dạng">
          {FILTERS.map((f) => (
            <button key={f} type="button" className={`hm-chip ${filter === f ? "is-active" : ""}`} aria-pressed={filter === f} onClick={() => setFilter(f)}>
              {f !== "all" && <FileBadge format={f} size={16} />}
              {f === "all" ? "Tất cả" : f.toUpperCase()}
            </button>
          ))}
        </div>
      </div>
      <section className="hm-group">
        <h2 className="hm-h3">
          <Icon name="pin" size={17} /> Đã ghim ({pinned.length})
        </h2>
        <RecentTable items={pinned} query="" onOpenPath={onOpenPath} actions={actions} empty="Chưa ghim tệp nào. Bấm biểu tượng ghim ở một tệp để giữ nó luôn ở đầu danh sách." />
      </section>
      {page === "recent" && (
        <section className="hm-group">
          <h2 className="hm-h3">
            <Icon name="clock" size={17} /> Tệp gần đây ({rest.length})
          </h2>
          <RecentTable items={rest} query="" onOpenPath={onOpenPath} actions={actions} empty={q ? t("home.noResult") : t("home.emptyRecent")} />
        </section>
      )}
    </div>
  );
}

function RecentTable({ items, query, onOpenPath, actions, empty }: { items: RecentEntry[]; query: string; onOpenPath: (p: string) => void; actions: RecentActions; empty: string }) {
  const [menu, setMenu] = useState<string | null>(null);
  const list = useMemo(() => items.filter((e) => !query || vnIncludes(e.name, query) || vnIncludes(e.path, query)), [items, query]);
  if (!list.length) return <div className="hm-empty">{query ? t("home.noResult") : empty}</div>;
  return (
    <div className="hm-table" role="table" aria-label="Danh sách tệp">
      <div className="hm-tr hm-th" role="row">
        <span role="columnheader">Tên tệp</span>
        <span role="columnheader">Định dạng</span>
        <span role="columnheader">Vị trí</span>
        <span role="columnheader" className="hm-num">Kích thước</span>
        <span role="columnheader">Sửa đổi gần nhất</span>
        <span role="columnheader" className="sr-only">Thao tác</span>
      </div>
      {list.map((e) => (
        <div key={e.path} className={`hm-tr ${e.missing ? "is-missing" : ""}`} role="row">
          <span role="cell" className="hm-name">
            <FileBadge format={e.format} size={20} />
            {e.missing ? (
              <span className="hm-missing-name" title={e.path}>
                <Icon name="warning" size={15} /> <s>{e.name}</s>
              </span>
            ) : (
              <button type="button" className="hm-link" onClick={() => onOpenPath(e.path)} title={e.path}>
                {e.name}
              </button>
            )}
          </span>
          <span role="cell">
            <FormatTag format={e.format} />
          </span>
          <span role="cell" className={`hm-path ${e.missing ? "hm-danger" : ""}`} title={e.path}>
            {e.missing ? t("home.missing") : dirOf(e.path)}
          </span>
          <span role="cell" className="hm-num">
            {e.size !== undefined ? formatBytes(e.size) : "—"}
          </span>
          <span role="cell">{formatWhen(e.mtimeMs)}</span>
          <span role="cell" className="hm-actions">
            {e.missing && (
              <button type="button" className="tk-btn hm-locate" onClick={() => actions.locate(e)}>
                <Icon name="pin" size={14} />
                <span>Định vị lại</span>
              </button>
            )}
            <button type="button" className={`tk-tool ${e.pinned ? "is-pinned" : ""}`} aria-label={e.pinned ? t("home.unpin") : t("home.pin")} title={e.pinned ? t("home.unpin") : t("home.pin")} onClick={() => actions.pin(e)}>
              <Icon name="pin" size={16} />
            </button>
            <span className="hm-menu-wrap">
              <button type="button" className="tk-tool" aria-label="Thao tác khác" aria-expanded={menu === e.path} onClick={() => setMenu(menu === e.path ? null : e.path)}>
                <Icon name="more" size={18} />
              </button>
              {menu === e.path && (
                <div className="hm-menu" role="menu" onMouseLeave={() => setMenu(null)}>
                  {!e.missing && (
                    <button role="menuitem" type="button" onClick={() => (setMenu(null), onOpenPath(e.path))}>
                      Mở
                    </button>
                  )}
                  {!e.missing && (
                    <button role="menuitem" type="button" onClick={() => (setMenu(null), void taki.shell.showInFolder(e.path))}>
                      {t("home.openFolder")}
                    </button>
                  )}
                  <button role="menuitem" type="button" onClick={() => (setMenu(null), actions.pin(e))}>
                    {e.pinned ? t("home.unpin") : t("home.pin")}
                  </button>
                  <button role="menuitem" type="button" title={t("home.removeHint")} onClick={() => (setMenu(null), actions.remove(e))}>
                    {t("home.remove")}
                  </button>
                </div>
              )}
            </span>
          </span>
        </div>
      ))}
    </div>
  );
}

function TemplatesPage({ templates, onTemplate, onReload }: { templates: TemplateRecord[]; onTemplate: (id: string) => void; onReload: () => void }) {
  const [filter, setFilter] = useState<DocFormat | "all">("all");
  // TPL-01: thẻ “Có sẵn” (mẫu trong bản cài + mẫu đã cài trực tuyến) / “Trực tuyến” (danh mục có chữ ký).
  const [tab, setTab] = useState<"local" | "online">("local");
  const list = templates.filter((x) => filter === "all" || x.format === filter);
  return (
    <div className="hm-page">
      <h1>Kho mẫu</h1>
      <p className="hm-sub">Mẫu tài liệu sẵn dùng, giúp bạn tạo nhanh và đồng nhất. {t("templates.note")}</p>
      <div className="ot-tabs" role="tablist" aria-label="Nguồn mẫu">
        <button type="button" role="tab" aria-selected={tab === "local"} className={`ot-tab ${tab === "local" ? "is-active" : ""}`} onClick={() => setTab("local")}>
          Có sẵn
        </button>
        <button type="button" role="tab" aria-selected={tab === "online"} className={`ot-tab ${tab === "online" ? "is-active" : ""}`} onClick={() => setTab("online")}>
          Trực tuyến
        </button>
      </div>
      {tab === "online" ? <OnlineTemplates onChanged={onReload} onUse={onTemplate} /> : <LocalTemplates list={list} filter={filter} setFilter={setFilter} onTemplate={onTemplate} onReload={onReload} />}
    </div>
  );
}

export function LocalTemplates({ list, filter, setFilter, onTemplate, onReload }: { list: TemplateRecord[]; filter: DocFormat | "all"; setFilter: (f: DocFormat | "all") => void; onTemplate: (id: string) => void; onReload: () => void }) {
  // Mẫu tải từ kho trực tuyến gỡ được ngay tại đây — kể cả khi danh mục đã bị bỏ, chưa tin cậy, mất mạng hay tổ chức tắt kho trực tuyến.
  const uninstall = async (tpl: TemplateRecord) => {
    const r = await taki.catalog.uninstall(tpl.id);
    if (!r.ok) toast(`Không gỡ được: ${catalogErrorText(r.error)}`, "error");
    else toast(`Đã gỡ “${tpl.title}”`, "info");
    onReload();
  };
  return (
    <>
      <div className="hm-filters">
        <span className="hm-filter-label">Định dạng:</span>
        <div className="hm-chips" role="group" aria-label="Lọc mẫu theo định dạng">
          {FILTERS.map((f) => (
            <button key={f} type="button" className={`hm-chip ${filter === f ? "is-active" : ""}`} aria-pressed={filter === f} onClick={() => setFilter(f)}>
              {f !== "all" && <FileBadge format={f} size={16} />}
              {f === "all" ? "Tất cả" : f.toUpperCase()}
            </button>
          ))}
        </div>
      </div>
      {!list.length && <div className="hm-empty">Chưa có mẫu cho định dạng này trong bản hiện tại.</div>}
      <div className="hm-templates">
        {list.map((tpl) => (
          <article key={tpl.id} className="hm-tpl">
            <div className="hm-tpl-preview" aria-hidden="true">
              {tpl.previewHtml ? <iframe title="" sandbox="" srcDoc={tpl.previewHtml} tabIndex={-1} /> : tpl.previewImage ? <img className="ot-img" src={tpl.previewImage} alt="" /> : <FileBadge format={tpl.format} size={64} />}
            </div>
            <div className="hm-tpl-foot">
              <FileBadge format={tpl.format} size={30} />
              <div className="hm-tpl-text">
                <strong>{tpl.title}</strong>
                <span>{tpl.format.toUpperCase()} · {tpl.category}{tpl.source === "online" ? ` · ${tpl.catalogName ?? "Trực tuyến"}` : ""}</span>
              </div>
              <button type="button" className="tk-btn tk-btn-primary" onClick={() => onTemplate(tpl.id)} aria-label={`Sử dụng mẫu ${tpl.title}`}>
                Sử dụng
              </button>
              {tpl.source === "online" && (
                <button type="button" className="tk-btn tk-btn-ghost" onClick={() => void uninstall(tpl)} aria-label={`Gỡ mẫu ${tpl.title}`}>
                  Gỡ
                </button>
              )}
            </div>
          </article>
        ))}
      </div>
    </>
  );
}

/** Tính năng P1 nằm trong trình biên tập (không phải tab công cụ): trạng thái đọc từ registry năng lực. */
const IN_EDITORS: { id: string; icon: string; title: string; desc: string }[] = [
  { id: "PDF-05", icon: "pdf", title: "OCR và chuyển đổi PDF", desc: "Mở PDF → nút “OCR” hoặc “Chuyển đổi”: nhận dạng chữ tiếng Việt trên máy, lưu DOCX/MD/TXT." },
  { id: "PDF-06", icon: "pdf", title: "Biểu mẫu, chữ ký ảnh, che dữ liệu", desc: "Mở PDF → “Biểu mẫu” / “Chữ ký ảnh” / “Che dữ liệu” (luôn lưu bản sao)." },
  { id: "DOC-07", icon: "doc", title: "Nhận xét, theo dõi thay đổi, so sánh", desc: "Văn bản → thẻ “Xem lại”." },
  { id: "DOC-08", icon: "doc", title: "Mục lục và trộn thư", desc: "Văn bản → thẻ “Tham chiếu”." },
  { id: "VN-08", icon: "check", title: "Chính tả tiếng Việt", desc: "Văn bản → “Xem lại” → “Kiểm tra chính tả”; chấp nhận từng gợi ý." },
  { id: "XLS-07", icon: "sheet", title: "Biểu đồ và phân tích", desc: "Bảng tính → “Chèn → Biểu đồ” hoặc “Xem → Phân tích”." },
  { id: "AG-05", icon: "spark", title: "Trợ lý AI có duyệt", desc: "Bật trong Cài đặt → Trợ lý AI; dùng nút “Trợ lý AI” trong Văn bản, Markdown, HTML." },
];

function ToolsPage({ onTool }: { onTool: (id: string) => void }) {
  return (
    <div className="hm-page">
      <h1>Công cụ</h1>
      <p className="hm-sub">Công cụ chạy hoàn toàn trên máy, luôn làm việc trên bản sao — tệp gốc không bị thay đổi.</p>
      <div className="hm-tools">
        {TOOL_ENTRIES.map((x) => (
          <button key={x.id} type="button" className={`hm-tool ${toolOffReason(x) ? "" : "is-live"}`} disabled={!!toolOffReason(x)} title={toolOffReason(x)} onClick={() => onTool(x.id)}>
            <span className="hm-tool-icon">
              <Icon name={x.icon} size={22} />
            </span>
            <div>
              <strong>{x.title}</strong>
              <p>{x.description}</p>
              <span className={`hm-badge ${toolOffReason(x) ? "" : "is-live"}`}>{x.capabilityIds.join(" · ")} · {toolOffReason(x) ?? "Mở công cụ"}</span>
            </div>
          </button>
        ))}
      </div>
      <h2 className="hm-h2">Trong trình biên tập</h2>
      <p className="hm-sub">Các tính năng nâng cao sau nằm ngay trong trình biên tập tương ứng.</p>
      <div className="hm-tools">
        {IN_EDITORS.map((x) => {
          const cap = getCapability(x.id);
          const on = !!cap && cap.state !== "unavailable" && cap.state !== "planned";
          return (
            <div key={x.id} className={`hm-tool ${on ? "is-info" : ""}`} aria-disabled={!on}>
              <span className="hm-tool-icon">
                <Icon name={x.icon} size={22} />
              </span>
              <div>
                <strong>{x.title}</strong>
                <p>{x.desc}</p>
                <span className={`hm-badge ${on ? "is-live" : ""}`}>
                  {x.id} · {t(`capability.states.${cap?.state ?? "unavailable"}`)}
                </span>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

export { EDITOR_FOR_FORMAT };
