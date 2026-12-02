import { useEffect, useState } from "react";
import { CAPABILITIES, type UserSettings } from "@taki/core";
import { t } from "@taki/i18n";
import { Button, Icon } from "@taki/ui";
import type { AppInfo, IntegrationStatus, McpLaunch } from "../shared/api";
import { taki } from "./bridge";
import { toast } from "./toasts";

type Section = "appearance" | "files" | "shortcuts" | "agents" | "capabilities" | "about";

const SECTIONS: { id: Section; icon: string; label: string }[] = [
  { id: "appearance", icon: "palette", label: "Giao diện và ngôn ngữ" },
  { id: "files", icon: "save", label: "Lưu và khôi phục" },
  { id: "shortcuts", icon: "keyboard", label: "Phím tắt" },
  { id: "agents", icon: "code", label: "Claude Code / Codex" },
  { id: "capabilities", icon: "shield", label: "Năng lực bản build" },
  { id: "about", icon: "info", label: "Giới thiệu" },
];

/** UI-24 · Cài đặt, tích hợp và giới thiệu. */
export function SettingsPage({ settings, onChange, onReset, initial = "appearance" }: {
  settings: UserSettings;
  onChange: (patch: Partial<UserSettings>) => void;
  onReset: () => void;
  initial?: Section;
}) {
  const [sec, setSec] = useState<Section>(initial);
  return (
    <div className="st">
      <nav className="st-nav" aria-label="Mục cài đặt">
        <div className="st-title">
          <Icon name="settings" size={22} /> {t("settings.title")}
        </div>
        {SECTIONS.map((s) => (
          <button key={s.id} type="button" className={`st-item ${sec === s.id ? "is-active" : ""}`} aria-current={sec === s.id ? "page" : undefined} onClick={() => setSec(s.id)}>
            <Icon name={s.icon} size={18} /> {s.label}
          </button>
        ))}
      </nav>
      <div className="st-body">
        {sec === "appearance" && (
          <section>
            <h1>Giao diện và ngôn ngữ</h1>
            <div className="st-row">
              <div>
                <strong>{t("settings.theme")}</strong>
                <p>Mặc định theo hệ thống. Nội dung tài liệu (trang giấy, slide) luôn giữ màu gốc.</p>
              </div>
              <div className="st-seg" role="radiogroup" aria-label={t("settings.theme")}>
                {(["system", "light", "dark"] as const).map((v) => (
                  <button key={v} type="button" role="radio" aria-checked={settings.theme === v} className={settings.theme === v ? "is-active" : ""} onClick={() => onChange({ theme: v })}>
                    {t(`settings.theme${v[0].toUpperCase()}${v.slice(1)}`)}
                  </button>
                ))}
              </div>
            </div>
            <div className="st-row">
              <div>
                <strong>{t("settings.language")}</strong>
                <p>Giao diện mặc định tiếng Việt. Ngày dd/mm/yyyy, tiền ₫ theo vi-VN.</p>
              </div>
              <select className="tk-select" value={settings.locale} onChange={(e) => onChange({ locale: e.target.value as "vi" | "en" })} aria-label={t("settings.language")}>
                <option value="vi">Tiếng Việt</option>
                <option value="en">English (một phần)</option>
              </select>
            </div>
            <div className="st-row">
              <div>
                <strong>{t("settings.nativeMenu")}</strong>
                <p>Trên Windows/Linux có thể ẩn thanh menu; phím tắt vẫn hoạt động.</p>
              </div>
              <Toggle checked={settings.nativeMenu} onChange={(v) => onChange({ nativeMenu: v })} label={t("settings.nativeMenu")} />
            </div>
          </section>
        )}
        {sec === "files" && (
          <section>
            <h1>Lưu và khôi phục</h1>
            <div className="st-row">
              <div>
                <strong>{t("settings.restoreSession")}</strong>
                <p>Một tệp lỗi không chặn khôi phục các tab khác.</p>
              </div>
              <Toggle checked={settings.restoreSession} onChange={(v) => onChange({ restoreSession: v })} label={t("settings.restoreSession")} />
            </div>
            <div className="st-row">
              <div>
                <strong>Chu kỳ lưu bản nháp phục hồi</strong>
                <p>Bản nháp lưu riêng trong thư mục ứng dụng, không ghi vào tệp gốc. Chỉ xóa khi bạn lưu hoặc bỏ.</p>
              </div>
              <select className="tk-select" value={settings.autosaveRecoverySeconds} onChange={(e) => onChange({ autosaveRecoverySeconds: Number(e.target.value) })} aria-label="Chu kỳ lưu bản nháp">
                {[10, 15, 30, 60, 120].map((s) => (
                  <option key={s} value={s}>
                    {s} giây
                  </option>
                ))}
              </select>
            </div>
            <div className="st-row">
              <div>
                <strong>{t("settings.outputFolder")}</strong>
                <p>{settings.outputFolder ?? t("settings.outputFolderNone")}</p>
              </div>
              <div className="st-inline">
                <Button
                  onClick={async () => {
                    const f = await taki.settings.chooseOutputFolder();
                    if (f) onChange({ outputFolder: f });
                  }}
                >
                  {t("settings.choose")}
                </Button>
                {settings.outputFolder && <Button onClick={() => onChange({ outputFolder: null })}>Bỏ chọn</Button>}
              </div>
            </div>
            <div className="st-row">
              <div>
                <strong>{t("settings.reset")}</strong>
                <p>Tài liệu và danh sách gần đây không bị ảnh hưởng.</p>
              </div>
              <Button variant="danger" onClick={onReset}>
                {t("settings.reset")}
              </Button>
            </div>
          </section>
        )}
        {sec === "shortcuts" && <Shortcuts />}
        {sec === "agents" && <Agents />}
        {sec === "capabilities" && <Capabilities />}
        {sec === "about" && <About />}
      </div>
    </div>
  );
}

function Toggle({ checked, onChange, label }: { checked: boolean; onChange: (v: boolean) => void; label: string }) {
  return (
    <button type="button" role="switch" aria-checked={checked} aria-label={label} className={`st-toggle ${checked ? "is-on" : ""}`} onClick={() => onChange(!checked)}>
      <span />
    </button>
  );
}

const SHORTCUTS: [string, string][] = [
  ["Mở tệp", "Ctrl/⌘ + O"],
  ["Văn bản mới", "Ctrl/⌘ + N"],
  ["Lưu", "Ctrl/⌘ + S"],
  ["Lưu thành", "Ctrl/⌘ + Shift + S"],
  ["Xuất PDF", "Ctrl/⌘ + Shift + E"],
  ["In", "Ctrl/⌘ + P"],
  ["Đóng tab", "Ctrl/⌘ + W"],
  ["Tab tiếp / trước", "Ctrl + Tab / Ctrl + Shift + Tab"],
  ["Hoàn tác / Làm lại", "Ctrl/⌘ + Z / Ctrl + Y (⌘ + Shift + Z)"],
  ["Tìm / Thay", "Ctrl/⌘ + F / Ctrl/⌘ + H"],
  ["Phóng to / Thu nhỏ / 100%", "Ctrl/⌘ + = / − / 0"],
  ["Cài đặt", "Ctrl/⌘ + ,"],
];

function Shortcuts() {
  return (
    <section>
      <h1>Phím tắt</h1>
      <p className="st-p">Phím tắt không chạy khi đang gõ dấu bằng bộ gõ (Telex/VNI) để tránh mất ký tự.</p>
      <table className="st-table">
        <tbody>
          {SHORTCUTS.map(([a, k]) => (
            <tr key={a}>
              <td>{a}</td>
              <td>
                <kbd className="tk-kbd">{k}</kbd>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </section>
  );
}

function Agents() {
  const [status, setStatus] = useState<IntegrationStatus[] | null>(null);
  const [launch, setLaunch] = useState<McpLaunch | null>(null);
  const [busy, setBusy] = useState<string | null>(null);
  const refresh = () => void taki.integrations.status().then(setStatus);
  useEffect(() => {
    refresh();
    void taki.integrations.launch().then(setLaunch);
  }, []);
  const config = launch
    ? JSON.stringify({ mcpServers: { "taki-office": { command: launch.command, args: launch.args, ...(launch.env ? { env: launch.env } : {}) } } }, null, 2)
    : "";
  const meta = {
    claude: { name: "Claude Code", desc: "Trợ lý lập trình của Anthropic, chạy cục bộ.", color: "#d97757" },
    codex: { name: "Codex", desc: "Trợ lý lập trình của OpenAI, chạy cục bộ.", color: "#222" },
  };
  return (
    <section>
      <h1>Claude Code / Codex</h1>
      <p className="st-p">
        Máy chủ MCP stdio của TAKI Office Việt cho phép trợ lý đọc, chuyển đổi và tạo tài liệu trong thư mục được cấp (mặc định: Tài liệu). Thao tác ghi luôn tạo tệp mới (Lưu thành), không ghi đè tệp đang mở.
      </p>
      <div className="ag-cards">
        {(["claude", "codex"] as const).map((id) => {
          const s = status?.find((x) => x.id === id);
          return (
            <div key={id} className="ag-card">
              <div className="ag-head">
                <span className="ag-logo" style={{ background: meta[id].color }}>
                  <Icon name={id === "claude" ? "spark" : "terminal"} size={22} />
                </span>
                <div>
                  <strong>{meta[id].name}</strong>
                  <p>{meta[id].desc}</p>
                </div>
                <span className={`ag-pill ${s?.registered ? "ok" : s?.installed ? "warn" : "off"}`}>
                  {!s ? "Đang kiểm tra…" : s.registered ? "Đã đăng ký" : s.installed ? "Chưa đăng ký" : "Chưa cài"}
                </span>
              </div>
              <div className="ag-foot">
                <span>
                  Trạng thái: <b>{!s ? "—" : s.registered ? "Sẵn sàng sử dụng" : s.installed ? "Đã cài, chưa kết nối TAKI" : `Không tìm thấy lệnh “${id}” trong PATH`}</b>
                </span>
                <Button
                  variant={s?.registered ? "default" : "primary"}
                  disabled={!s?.installed || busy === id}
                  onClick={async () => {
                    setBusy(id);
                    const r = await taki.integrations.register(id);
                    setBusy(null);
                    if (r.ok) toast(`Đã đăng ký TAKI Office với ${meta[id].name}.`, "success");
                    else toast(`Không đăng ký được: ${r.error.detail ?? t(r.error.messageKey)}`, "error");
                    refresh();
                  }}
                >
                  {s?.registered ? "Đăng ký lại" : "Đăng ký"}
                </Button>
              </div>
            </div>
          );
        })}
      </div>
      <h2 className="st-h2">Cấu hình cục bộ</h2>
      <p className="st-p">Dùng cấu hình này nếu bạn muốn tự thêm vào trợ lý khác hỗ trợ MCP. Ứng dụng không tự sửa tệp cấu hình của trợ lý.</p>
      <div className="ag-code">
        <Button
          icon="copyDoc"
          className="ag-copy"
          onClick={() => {
            void navigator.clipboard.writeText(config).then(() => toast("Đã sao chép cấu hình.", "success"));
          }}
        >
          Sao chép
        </Button>
        <pre>
          {config.split("\n").map((l, i) => (
            <span key={i} className="ag-line">
              <span className="ag-ln">{i + 1}</span>
              {l}
              {"\n"}
            </span>
          ))}
        </pre>
      </div>
      <h2 className="st-h2">CLI</h2>
      <pre className="ag-cli">{`node taki/office.mjs cli info "Báo giá.docx"\nnode taki/office.mjs cli convert "Ghi chú.md" "Ghi chú.docx"\nnode taki/office.mjs cli --help`}</pre>
    </section>
  );
}

function Capabilities() {
  const groups = ["shell", "docs", "sheets", "slides", "pdf", "html", "markdown", "agent"] as const;
  const names: Record<string, string> = { shell: "Chung", docs: "Word", sheets: "Excel", slides: "PowerPoint", pdf: "PDF", html: "HTML", markdown: "Markdown", agent: "CLI · MCP · AI" };
  return (
    <section>
      <h1>{t("settings.capabilities")}</h1>
      <p className="st-p">Trạng thái thực của bản build theo đặc tả. Tính năng chưa khả dụng được tắt kèm lý do.</p>
      {groups.map((g) => (
        <div key={g} className="cap-group">
          <h2 className="st-h2">{names[g]}</h2>
          <table className="st-table">
            <tbody>
              {CAPABILITIES.filter((c) => c.editor === g).map((c) => (
                <tr key={c.id}>
                  <td className="cap-id">{c.id}</td>
                  <td>{c.label}</td>
                  <td>
                    <span className={`cap-state cap-${c.state}`}>{t(`capability.states.${c.state}`)}</span>
                  </td>
                  <td className="cap-reason">{c.reasonKey ? t(c.reasonKey) : ""}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      ))}
    </section>
  );
}

function About() {
  const [info, setInfo] = useState<AppInfo | null>(null);
  useEffect(() => void taki.info().then(setInfo), []);
  return (
    <section>
      <h1>{t("settings.about")}</h1>
      <div className="ab-hero">
        <span className="sh-logo sh-logo-lg">T</span>
        <div>
          <strong>TAKI Office Việt</strong>
          <p>{info ? t("settings.version", { version: info.version }) : "…"}</p>
        </div>
      </div>
      <table className="st-table">
        <tbody>
          <tr>
            <td>Hệ điều hành</td>
            <td>{info ? `${info.platform} · ${info.arch}` : "…"}</td>
          </tr>
          <tr>
            <td>Electron</td>
            <td>{info?.electron ?? "…"}</td>
          </tr>
          <tr>
            <td>Dữ liệu ứng dụng</td>
            <td className="cap-reason">{info?.userData ?? "…"}</td>
          </tr>
          <tr>
            <td>Giấy phép</td>
            <td>{t("settings.license")}</td>
          </tr>
          <tr>
            <td>Quyền riêng tư</td>
            <td>Không telemetry, không đăng nhập. Tài liệu chỉ nằm trên máy bạn.</td>
          </tr>
          <tr>
            <td>AI</td>
            <td>{t("settings.aiOff")}</td>
          </tr>
        </tbody>
      </table>
    </section>
  );
}
