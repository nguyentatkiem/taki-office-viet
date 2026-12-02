import { useEffect, useState } from "react";
import { aiDisabledByOrg, listCapabilities, lockedSettingKeys, mcpRegisterAllowed, type UserSettings } from "@taki/core";
import { t } from "@taki/i18n";
import { Button, Icon, OrgLock, useOrgPolicy } from "@taki/ui";
import type { AiStatusInfo, AppInfo, IntegrationStatus, McpLaunch } from "../shared/api";
import type { AiConfig, AiProviderId } from "@taki/core";
import { taki } from "./bridge";
import { DisplayNameRow } from "./CollabSettings";
import { AiOrgNote, OrgSettings } from "./OrgSettings";
import { SyncSettings } from "./SyncSettings";
import { toast } from "./toasts";

type Section = "appearance" | "files" | "shortcuts" | "ai" | "agents" | "capabilities" | "org" | "sync" | "about";

const SECTIONS: { id: Section; icon: string; label: string }[] = [
  { id: "appearance", icon: "palette", label: "Giao diện và ngôn ngữ" },
  { id: "files", icon: "save", label: "Lưu và khôi phục" },
  { id: "shortcuts", icon: "keyboard", label: "Phím tắt" },
  { id: "ai", icon: "spark", label: "Trợ lý AI" },
  { id: "agents", icon: "code", label: "Claude Code / Codex" },
  { id: "capabilities", icon: "shield", label: "Năng lực bản build" },
  { id: "sync", icon: "rotate", label: "Đồng bộ" },
  { id: "org", icon: "lock", label: "Tổ chức" },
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
  // Cài đặt do chính sách tổ chức ép (ORG-01): hiển thị khóa; Main cũng bỏ qua khi ghi.
  const locked = new Set<string>(lockedSettingKeys(useOrgPolicy()));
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
              <div className="st-inline">
                {locked.has("locale") && <OrgLock />}
                <select className="tk-select" value={settings.locale} disabled={locked.has("locale")} onChange={(e) => onChange({ locale: e.target.value as "vi" | "en" })} aria-label={t("settings.language")}>
                  <option value="vi">Tiếng Việt</option>
                  <option value="en">English (một phần)</option>
                </select>
              </div>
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
              <div className="st-inline">
                {locked.has("autosaveRecoverySeconds") && <OrgLock />}
                <select className="tk-select" value={settings.autosaveRecoverySeconds} disabled={locked.has("autosaveRecoverySeconds")} onChange={(e) => onChange({ autosaveRecoverySeconds: Number(e.target.value) })} aria-label="Chu kỳ lưu bản nháp">
                  {[...new Set([10, 15, 30, 60, 120, settings.autosaveRecoverySeconds])]
                    .sort((a, b) => a - b)
                    .map((s) => (
                      <option key={s} value={s}>
                        {s} giây
                      </option>
                    ))}
                </select>
              </div>
            </div>
            <div className="st-row">
              <div>
                <strong>{t("settings.outputFolder")}</strong>
                <p>{settings.outputFolder ?? t("settings.outputFolderNone")}</p>
              </div>
              {locked.has("outputFolder") ? (
                <OrgLock />
              ) : (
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
              )}
            </div>
            <DisplayNameRow value={settings.displayName} onCommit={(displayName) => onChange({ displayName })} />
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
        {sec === "ai" && <AiSettings config={settings.aiConfig} onChange={(aiConfig) => onChange({ aiConfig })} />}
        {sec === "agents" && <Agents />}
        {sec === "capabilities" && <Capabilities />}
        {sec === "sync" && <SyncSettings />}
        {sec === "org" && <OrgSettings />}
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
  const mcpBlocked = !mcpRegisterAllowed(useOrgPolicy());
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
                  disabled={!s?.installed || busy === id || mcpBlocked}
                  title={mcpBlocked ? "Tổ chức của bạn không cho phép đăng ký MCP" : undefined}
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
              {listCapabilities({ editor: g }).map((c) => (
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
            <td>Tùy chọn, mặc định tắt. Chỉ gửi đúng phần bạn chọn, luôn hiển thị phạm vi trước khi gửi và chỉ áp dụng khi bạn duyệt. Cấu hình trong mục Trợ lý AI.</td>
          </tr>
        </tbody>
      </table>
    </section>
  );
}

const PROVIDERS: { id: AiProviderId; label: string; hint: string; defUrl: string }[] = [
  { id: "ollama", label: "Ollama (trên máy)", hint: "Chạy mô hình ngay trên máy bạn — không gửi dữ liệu ra ngoài. Cài tại ollama.com rồi tải một mô hình (ví dụ qwen2.5).", defUrl: "http://127.0.0.1:11434" },
  { id: "openai-compatible", label: "Tương thích OpenAI (LM Studio, llama.cpp…)", hint: "Máy chủ có API /v1/chat/completions. Địa chỉ localhost được coi là chạy trên máy.", defUrl: "http://127.0.0.1:1234/v1" },
  { id: "anthropic", label: "Anthropic Claude (đám mây)", hint: "Cần khóa API của bạn. Phần nội dung được chọn sẽ gửi tới api.anthropic.com.", defUrl: "https://api.anthropic.com" },
];

/** Cài đặt Trợ lý AI (AG-04): khóa lưu bằng kho bảo mật của hệ điều hành, không bao giờ hiển thị lại. */
/** Thông điệp tiếng Việt cho lỗi AI liên quan địa chỉ/khóa (mã chi tiết từ Main). */
const AI_ERR: Record<string, string> = {
  aiInsecureHttp: "máy chủ không phải trên máy phải dùng https:// (http chỉ cho localhost/127.0.0.1)",
  aiUrlUserinfo: "địa chỉ không được chứa tên người dùng/mật khẩu (dạng user@host)",
  aiBadUrl: "địa chỉ máy chủ không hợp lệ",
  aiNoSecureStore: "hệ điều hành không có kho bảo mật",
  aiNoKey: "chưa lưu khóa API cho máy chủ này",
  aiTimeout: "hết thời gian chờ phản hồi",
};
const aiErr = (e: { detail?: string; messageKey: string }) => (e.detail && AI_ERR[e.detail]) || e.detail || t(e.messageKey);

function AiSettings({ config, onChange }: { config: AiConfig; onChange: (c: AiConfig) => void }) {
  const [st, setSt] = useState<AiStatusInfo | null>(null);
  const [models, setModels] = useState<string[]>([]);
  const [key, setKey] = useState("");
  const [busy, setBusy] = useState<string | null>(null);
  const refresh = () => void taki.ai.status().then(setSt);
  useEffect(refresh, [config]);
  const p = PROVIDERS.find((x) => x.id === config.provider) ?? PROVIDERS[0];
  const set = (patch: Partial<AiConfig>) => onChange({ ...config, ...patch });
  const org = useOrgPolicy();
  const orgAiOff = aiDisabledByOrg(org);
  const orgAi = org.policy.ai;
  const host = st?.host || (() => {
    try {
      return new URL(config.baseUrl || p.defUrl).host;
    } catch {
      return "";
    }
  })();
  return (
    <section>
      <h1>Trợ lý AI</h1>
      <AiOrgNote />
      <p className="st-p">
        Tùy chọn, mặc định tắt. Trợ lý chỉ gửi <b>đúng phần bạn chọn</b> trong tài liệu, luôn cho xem phạm vi trước khi gửi, và chỉ thay đổi tài liệu khi bạn bấm <b>Áp dụng thay đổi</b> (hoàn tác được). Mất mạng hay tắt AI không ảnh hưởng việc soạn thảo.
      </p>
      <div className="st-row">
        <div>
          <strong>Bật Trợ lý AI</strong>
          <p>{st ? (st.enabled ? `Sẵn sàng · ${st.provider} · ${st.model}` : st.reason) : "Đang kiểm tra…"}</p>
        </div>
        {orgAiOff ? <OrgLock /> : <Toggle checked={config.enabled} onChange={(v) => set({ enabled: v })} label="Bật Trợ lý AI" />}
      </div>
      <div className="st-row">
        <div>
          <strong>Nhà cung cấp</strong>
          <p>{p.hint}</p>
        </div>
        <select
          className="tk-select"
          value={config.provider}
          aria-label="Nhà cung cấp"
          onChange={(e) => {
            const np = PROVIDERS.find((x) => x.id === e.target.value)!;
            setModels([]);
            set({ provider: np.id, baseUrl: np.defUrl, model: np.id === "anthropic" ? "claude-sonnet-5-5" : "", cloudConsent: false });
          }}
        >
          {PROVIDERS.map((x) => (
            <option key={x.id} value={x.id} disabled={!!orgAi?.allowedProviders && !orgAi.allowedProviders.includes(x.id)}>
              {x.label}
            </option>
          ))}
        </select>
      </div>
      <div className="st-row">
        <div>
          <strong>Địa chỉ máy chủ</strong>
          <p>
            {st?.local ? "Chạy trên máy — không gửi dữ liệu ra ngoài." : `Dữ liệu được chọn sẽ gửi tới ${host || "máy chủ này"}.`} Máy chủ ngoài máy bắt buộc https://. Đổi địa chỉ sẽ hủy đồng ý gửi; khóa API chỉ dùng cho đúng máy chủ đã lưu cùng nó.
          </p>
        </div>
        <input className="tk-input st-wide" value={config.baseUrl ?? ""} placeholder={p.defUrl} aria-label="Địa chỉ máy chủ" onChange={(e) => set({ baseUrl: e.target.value.trim(), cloudConsent: false })} />
      </div>
      <div className="st-row">
        <div>
          <strong>Mô hình</strong>
          <p>{config.provider === "anthropic" ? "Ví dụ claude-sonnet-5-5." : "Tên mô hình đã tải trên máy chủ."}</p>
        </div>
        <div className="st-inline">
          {models.length ? (
            <select className="tk-select" value={config.model ?? ""} aria-label="Mô hình" onChange={(e) => set({ model: e.target.value })}>
              <option value="">— Chọn mô hình —</option>
              {models.map((m) => (
                <option key={m} value={m}>
                  {m}
                </option>
              ))}
            </select>
          ) : (
            <input className="tk-input" value={config.model ?? ""} aria-label="Mô hình" placeholder="tên mô hình" onChange={(e) => set({ model: e.target.value.trim() })} />
          )}
          {config.provider !== "anthropic" && (
            <Button
              disabled={busy === "models"}
              onClick={async () => {
                setBusy("models");
                const r = await taki.ai.listModels({ provider: config.provider, baseUrl: config.baseUrl || undefined });
                setBusy(null);
                if (r.ok) {
                  setModels(r.value);
                  if (!r.value.length) toast("Máy chủ chưa có mô hình nào. Với Ollama: chạy “ollama pull qwen2.5”.", "info");
                } else toast(`Không tải được danh sách mô hình: ${aiErr(r.error)}`, "error");
              }}
            >
              Tải danh sách mô hình
            </Button>
          )}
        </div>
      </div>
      {config.provider !== "ollama" && (
        <div className="st-row">
          <div>
            <strong>Khóa API</strong>
            <p>
              {st?.secureStore === false
                ? "Hệ điều hành không có kho bảo mật — không thể lưu khóa an toàn."
                : st?.hasKey
                  ? `Đã lưu khóa cho ${host} (mã hóa bằng kho bảo mật của hệ điều hành; không hiển thị lại).`
                  : `Chưa có khóa cho ${host || "máy chủ này"}. Khóa được mã hóa bằng kho bảo mật của hệ điều hành, tách khỏi tệp cài đặt, và chỉ gửi tới đúng máy chủ này.`}
            </p>
          </div>
          <div className="st-inline">
            <input className="tk-input" type="password" autoComplete="off" value={key} onChange={(e) => setKey(e.target.value)} placeholder={st?.hasKey ? "••••••••" : "Dán khóa API"} aria-label="Khóa API" />
            <Button
              variant="primary"
              disabled={!key.trim() || st?.secureStore === false}
              onClick={async () => {
                const r = await taki.ai.setKey(config.provider, key.trim(), config.baseUrl || undefined);
                setKey("");
                if (r.ok) toast(`Đã lưu khóa API cho ${host}.`, "success");
                else toast(`Không lưu được khóa: ${aiErr(r.error)}`, "error");
                refresh();
              }}
            >
              Lưu khóa
            </Button>
            {st?.hasKey && (
              <Button
                variant="danger"
                onClick={async () => {
                  await taki.ai.setKey(config.provider, null, config.baseUrl || undefined);
                  refresh();
                }}
              >
                Xóa khóa
              </Button>
            )}
          </div>
        </div>
      )}
      {st && !st.local && (
        <div className="st-row st-consent">
          <label className="ex-check">
            <input type="checkbox" checked={config.cloudConsent && !st.needsConsent} onChange={(e) => set({ cloudConsent: e.target.checked })} />
            <span>
              Khi dùng nhà cung cấp đám mây, phần nội dung bạn chọn sẽ được gửi tới <b>{host}</b>. Bản lõi vẫn chạy offline. Tôi đồng ý gửi phần nội dung được chọn khi tôi bấm Gửi.
            </span>
          </label>
        </div>
      )}
      <div className="st-row">
        <div>
          <strong>Kiểm tra kết nối</strong>
          <p>Không gửi nội dung tài liệu{config.provider === "anthropic" ? " (gửi một câu thử rất ngắn)" : " (chỉ đọc danh sách mô hình)"}.</p>
        </div>
        <Button
          disabled={busy === "test"}
          onClick={async () => {
            setBusy("test");
            const r = await taki.ai.test({ provider: config.provider, baseUrl: config.baseUrl || undefined, model: config.model || undefined });
            setBusy(null);
            if (r.ok) toast(`Kết nối được${r.value.model ? ` · mô hình ${r.value.model}` : ""}.`, "success");
            else toast(`Không kết nối được: ${aiErr(r.error)}`, "error");
          }}
        >
          {busy === "test" ? "Đang kiểm tra…" : "Kiểm tra kết nối"}
        </Button>
      </div>
      <div className="st-row">
        <div>
          <strong>Thời gian chờ phản hồi</strong>
          <p>Giây (30–600). Để trống: 180 giây khi chạy trên máy (mô hình cục bộ có thể chậm), 90 giây với đám mây.</p>
        </div>
        <input
          className="tk-input"
          type="number"
          min={30}
          max={600}
          step={10}
          aria-label="Thời gian chờ phản hồi (giây)"
          key={config.timeoutSec ?? "auto"}
          defaultValue={config.timeoutSec ?? ""}
          placeholder={st?.local === false ? "90" : "180"}
          onBlur={(e) => {
            // Ghi khi rời ô (không kẹp giá trị giữa lúc đang gõ).
            const v = e.target.value.trim();
            if (!v) return set({ timeoutSec: undefined });
            const n = Math.round(Number(v));
            if (Number.isFinite(n)) set({ timeoutSec: Math.min(600, Math.max(30, n)) });
          }}
        />
      </div>
    </section>
  );
}
