import { aiDisabledByOrg, getCapability, type PolicyState } from "@taki/core";
import { Banner, Icon, OrgLock, useOrgPolicy } from "@taki/ui";

const PROVIDER_NAMES: Record<string, string> = { ollama: "Ollama (trên máy)", "openai-compatible": "OpenAI-compatible", anthropic: "Anthropic" };

/** Tóm tắt các hạn chế đang hiệu lực, mỗi dòng một câu tiếng Việt (thuần — có unit test). */
export function describePolicy(state: PolicyState): string[] {
  const p = state.policy;
  const out: string[] = [];
  if (aiDisabledByOrg(state)) out.push("Trợ lý AI bị tắt.");
  else if (p.ai) {
    if (p.ai.allowedProviders) out.push(`Trợ lý AI chỉ dùng: ${p.ai.allowedProviders.map((x) => PROVIDER_NAMES[x] ?? x).join(", ")}.`);
    if (p.ai.allowCloud === false) out.push("Trợ lý AI chỉ dùng máy chủ trên máy này (không gửi ra ngoài).");
    if (p.ai.allowedOrigins) out.push(`Trợ lý AI chỉ gửi tới: ${p.ai.allowedOrigins.join(", ")}.`);
  }
  if (p.templates?.allowOnline === false) out.push("Kho mẫu trực tuyến bị tắt.");
  else {
    if (p.templates?.catalogs) out.push(`Danh mục mẫu do tổ chức chỉ định: ${p.templates.catalogs.map((c) => c.name).join(", ")}.`);
    if (p.templates?.allowUserCatalogs === false) out.push("Không được tự thêm danh mục mẫu.");
  }
  if (p.sync?.enabled === false) out.push("Đồng bộ bị tắt.");
  else if (p.sync?.folder) out.push(`Thư mục đồng bộ: ${p.sync.folder}${p.sync.allowUserFolder === false ? " (không đổi được)" : ""}.`);
  if (p.collab?.enabled === false) out.push("Khóa sửa trên thư mục dùng chung bị tắt.");
  else if (p.collab?.enforceLocks) out.push("Tệp đang được người khác sửa chỉ mở được ở chế độ chỉ đọc hoặc bản sao.");
  if (p.collab?.staleLockMinutes) out.push(`Khóa sửa coi là bỏ rơi sau ${p.collab.staleLockMinutes} phút.`);
  if (p.profile?.profiles?.length) out.push(`${p.profile.profiles.length} hồ sơ doanh nghiệp do tổ chức cấp (chỉ đọc).`);
  if (p.profile?.locked) out.push("Không được tạo hoặc sửa hồ sơ doanh nghiệp riêng.");
  if (p.settings?.autosaveRecoverySeconds !== undefined) out.push(`Chu kỳ lưu bản nháp phục hồi: ${p.settings.autosaveRecoverySeconds} giây.`);
  if (p.settings?.outputFolder) out.push(`Thư mục xuất mặc định: ${p.settings.outputFolder}.`);
  if (p.settings?.locale) out.push(`Ngôn ngữ giao diện: ${p.settings.locale === "vi" ? "Tiếng Việt" : "English"}.`);
  if (p.integrations?.allowMcpRegister === false) out.push("Không được đăng ký máy chủ MCP với Claude Code/Codex.");
  for (const id of p.features?.disabled ?? []) out.push(`Tắt ${id}${getCapability(id) ? ` — ${getCapability(id)!.label}` : " (ID không có trong bản này)"}.`);
  return out;
}

/** Cài đặt → Tổ chức (ORG-01). */
export function OrgSettings() {
  const state = useOrgPolicy();
  const p = state.policy;
  if (!state.present)
    return (
      <section>
        <h1>Tổ chức</h1>
        <p className="st-p">Máy này không có chính sách tổ chức. Mọi cài đặt do bạn quyết định.</p>
        <p className="st-p">
          Bộ phận IT có thể cài một tệp chính sách <code>policy.json</code> để quản lý Trợ lý AI, kho mẫu, đồng bộ, hồ sơ doanh nghiệp và tắt chức năng cho cả tổ chức. Tệp nằm ở thư mục chỉ quản trị viên ghi được:
        </p>
        <table className="st-table">
          <tbody>
            <tr>
              <td>Windows</td>
              <td className="cap-reason">%ProgramData%\TAKI Office\policy.json</td>
            </tr>
            <tr>
              <td>macOS</td>
              <td className="cap-reason">/Library/Application Support/TAKI Office/policy.json</td>
            </tr>
            <tr>
              <td>Linux</td>
              <td className="cap-reason">/etc/taki-office/policy.json</td>
            </tr>
          </tbody>
        </table>
        <p className="st-p">Hướng dẫn cho IT: tài liệu “Quản trị tổ chức” (docs/QUAN_TRI_TO_CHUC.md). Kiểm tra tệp bằng lệnh <code>taki-office policy check policy.json</code>.</p>
      </section>
    );
  const lines = describePolicy(state);
  return (
    <section>
      <h1>Tổ chức</h1>
      <div className="org-head">
        <Icon name="shield" size={22} />
        <div>
          <strong>{p.organization?.name ?? "Tổ chức (chưa đặt tên)"}</strong>
          <p>{p.organization?.supportContact ? `Hỗ trợ: ${p.organization.supportContact}` : "Liên hệ bộ phận IT để thay đổi chính sách."}</p>
        </div>
        <OrgLock />
      </div>
      {state.errors.length > 0 && (
        <Banner kind="error">
          <strong>Tệp chính sách có lỗi — các mục lỗi được áp ở mức hạn chế nhất</strong>
          <ul className="org-list">
            {state.errors.map((e, i) => (
              <li key={i}>{e}</li>
            ))}
          </ul>
        </Banner>
      )}
      {state.warnings.length > 0 && (
        <Banner kind="warning">
          <strong>Cảnh báo</strong>
          <ul className="org-list">
            {state.warnings.map((e, i) => (
              <li key={i}>{e}</li>
            ))}
          </ul>
        </Banner>
      )}
      <h2 className="st-h2">Hạn chế đang áp dụng</h2>
      {lines.length ? (
        <ul className="org-list">
          {lines.map((l, i) => (
            <li key={i}>{l}</li>
          ))}
        </ul>
      ) : (
        <p className="st-p">Chính sách không đặt hạn chế nào.</p>
      )}
      <table className="st-table">
        <tbody>
          <tr>
            <td>Tệp chính sách</td>
            <td className="cap-reason">{state.source ?? "—"}</td>
          </tr>
          <tr>
            <td>Áp dụng</td>
            <td>Đọc lúc khởi động — khởi động lại ứng dụng sau khi IT đổi chính sách.</td>
          </tr>
        </tbody>
      </table>
    </section>
  );
}

/** Ghi chú đầu mục Trợ lý AI khi chính sách giới hạn AI. */
export function AiOrgNote() {
  const state = useOrgPolicy();
  if (!state.present) return null;
  if (aiDisabledByOrg(state))
    return (
      <Banner kind="info">
        <strong>Tổ chức của bạn đã tắt Trợ lý AI.</strong> Liên hệ bộ phận IT nếu cần dùng. <OrgLock />
      </Banner>
    );
  const lines = describePolicy({ ...state, policy: { schemaVersion: state.policy.schemaVersion, ai: state.policy.ai } });
  if (!lines.length) return null;
  return (
    <Banner kind="info">
      <OrgLock /> {lines.join(" ")}
    </Banner>
  );
}
