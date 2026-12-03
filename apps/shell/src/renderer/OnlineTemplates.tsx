import { useCallback, useEffect, useMemo, useState } from "react";
import { t } from "@taki/i18n";
import { Banner, Button, Field, Icon, Modal } from "@taki/ui";
import type { ErrorPayload } from "@taki/core";
import type { CatalogProbe, CatalogState, CatalogTemplateView, CatalogView } from "../main/catalog";
import { taki } from "./bridge";
import { toast } from "./toasts";
import { netErrorText } from "../shared/neterrors";

/** Thông báo tiếng Việt cho mã lỗi kho mẫu trực tuyến (detail của TakiError từ Main). */
const CATALOG_ERR: Record<string, string> = {
  orgPolicy: "Tổ chức của bạn đã tắt kho mẫu trực tuyến.",
  catalogBadUrl: "Địa chỉ danh mục không hợp lệ.",
  catalogUrlUserinfo: "Địa chỉ không được chứa tên người dùng hoặc mật khẩu.",
  catalogInsecureHttp: "Danh mục phải dùng https:// (http chỉ dùng được trên máy này).",
  catalogRedirectInsecure: "Máy chủ chuyển hướng sang địa chỉ không an toàn — đã dừng.",
  catalogRedirects: "Máy chủ chuyển hướng quá nhiều lần.",
  catalogRedirectPrivate: "Máy chủ chuyển hướng vào mạng nội bộ — đã dừng.",
  catalogRefInsecure: "Danh mục https trỏ tới tệp qua http — không tải.",
  catalogRefPrivate: "Danh mục trỏ tới địa chỉ trong mạng nội bộ — không tải.",
  catalogNetwork: "Không kết nối được tới máy chủ danh mục.",
  catalogTimeout: "Hết thời gian chờ máy chủ danh mục.",
  catalogTooLarge: "Danh mục vượt quá 1 MB.",
  catalogJson: "Tệp danh mục không phải JSON hợp lệ.",
  catalogSignature: "Chữ ký danh mục không hợp lệ — danh mục có thể đã bị sửa. Không dùng.",
  catalogUntrusted: "Chưa có khóa tin cậy cho danh mục này.",
  catalogNoKey: "Danh mục không công bố khóa ký và tổ chức chưa cấp khóa — không thể xác thực.",
  catalogKeyChanged: "Khóa ký đã thay đổi so với lúc bạn kiểm tra — hãy kiểm tra lại.",
  catalogUnknown: "Danh mục chưa được thêm.",
  catalogTooMany: "Đã đạt tối đa 50 danh mục.",
  templateNotInCatalog: "Mẫu không còn trong danh mục.",
  templateSize: "Kích thước tệp mẫu không khớp danh mục — không cài.",
  templateHash: "Tệp mẫu không khớp mã băm SHA-256 trong danh mục — không cài.",
  templateInvalid: "Tệp mẫu hỏng hoặc không an toàn (zip bất thường) — không cài.",
  templateMacro: "Mẫu chứa macro — ứng dụng không cài mẫu có macro.",
  templateWrongKind: "Tệp mẫu không đúng loại khai báo trong danh mục.",
  previewTooLarge: "Ảnh xem trước quá lớn.",
};

export function catalogErrorText(e: ErrorPayload): string {
  const d = e.detail ?? "";
  if (CATALOG_ERR[d]) return CATALOG_ERR[d];
  const net = netErrorText(d);
  if (net) return net;
  if (d.startsWith("catalogHttp:")) return `Máy chủ danh mục trả lỗi HTTP ${d.slice(12)}.`;
  if (d.startsWith("catalogSchema:")) return `Danh mục sai cấu trúc (${d.slice(14)}).`;
  if (d.startsWith("catalogDuplicate:")) return `Danh mục có hai mẫu trùng mã “${d.slice(17)}”.`;
  return t(e.messageKey);
}

const fmtTime = (ms: number) => new Date(ms).toLocaleString("vi-VN", { hour: "2-digit", minute: "2-digit", day: "2-digit", month: "2-digit", year: "numeric" });
const fmtSize = (n: number) => (n >= 1024 * 1024 ? `${(n / 1024 / 1024).toFixed(1).replace(".", ",")} MB` : `${Math.max(1, Math.round(n / 1024))} KB`);

/** TPL-01 · Thẻ “Trực tuyến” trong Kho mẫu. */
export function OnlineTemplates({ onChanged, onUse }: { onChanged: () => void; onUse: (id: string) => void }) {
  const [state, setState] = useState<CatalogState | null>(null);
  const [url, setUrl] = useState<string>("");
  const [view, setView] = useState<CatalogView | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [cat, setCat] = useState<string>("all");
  const [busy, setBusy] = useState<string | null>(null);
  const [previews, setPreviews] = useState<Record<string, string>>({});
  /** Hộp thoại thêm/xác nhận danh mục: chuỗi rỗng = thêm mới; URL = xác nhận khóa cho danh mục đã có (đến từ đồng bộ). */
  const [adding, setAdding] = useState<string | null>(null);

  const refreshState = useCallback(async () => {
    const s = await taki.catalog.state();
    setState(s);
    // Mặc định chọn danh mục đã tin đầu tiên — không tự mở danh mục chưa tin (có thể do người khác cài qua đồng bộ).
    setUrl((cur) => (s.catalogs.some((c) => c.url === cur) ? cur : ((s.catalogs.find((c) => c.trusted) ?? s.catalogs[0])?.url ?? "")));
    return s;
  }, []);

  useEffect(() => {
    void refreshState();
  }, [refreshState]);

  const load = useCallback(async (u: string, trusted = true) => {
    if (!u || !trusted) {
      setView(null);
      return;
    }
    setLoading(true);
    setError(null);
    const r = await taki.catalog.fetch(u);
    setLoading(false);
    if (!r.ok) {
      setView(null);
      setError(catalogErrorText(r.error));
      return;
    }
    setView(r.value);
    setCat("all");
  }, []);

  const currentTrusted = state?.catalogs.find((c) => c.url === url)?.trusted ?? false;
  useEffect(() => {
    void load(url, currentTrusted);
  }, [url, currentTrusted, load]);

  // Ảnh xem trước: tải tuần tự sau khi có danh mục (Main giới hạn 2 MB/ảnh, lưu đệm).
  useEffect(() => {
    if (!view) return;
    let stop = false;
    setPreviews({});
    void (async () => {
      for (const tpl of view.templates.filter((x) => x.hasPreview).slice(0, 60)) {
        if (stop) return;
        const r = await taki.catalog.preview(view.url, tpl.id);
        if (!stop && r.ok && r.value) setPreviews((p) => ({ ...p, [tpl.id]: r.value! }));
      }
    })();
    return () => {
      stop = true;
    };
  }, [view]);

  const categories = useMemo(() => [...new Set(view?.templates.map((x) => x.category) ?? [])], [view]);
  const list = view?.templates.filter((x) => cat === "all" || x.category === cat) ?? [];
  const current = state?.catalogs.find((c) => c.url === url);

  const install = async (tpl: CatalogTemplateView) => {
    if (!view) return;
    setBusy(tpl.id);
    const r = await taki.catalog.install(view.url, tpl.id);
    setBusy(null);
    if (!r.ok) {
      toast(`Không cài được “${tpl.name}”: ${catalogErrorText(r.error)}`, "error");
      return;
    }
    toast(tpl.installedId ? `Đã cập nhật “${tpl.name}” lên ${tpl.version}` : `Đã cài “${tpl.name}” vào Kho mẫu`, "success", [{ label: "Sử dụng", run: () => onUse(r.value.id) }]);
    onChanged();
    await load(view.url);
  };

  const uninstall = async (tpl: CatalogTemplateView) => {
    if (!view || !tpl.installedId) return;
    setBusy(tpl.id);
    const r = await taki.catalog.uninstall(tpl.installedId);
    setBusy(null);
    if (!r.ok) {
      toast(`Không gỡ được: ${catalogErrorText(r.error)}`, "error");
      return;
    }
    toast(`Đã gỡ “${tpl.name}”`, "info");
    onChanged();
    await load(view.url);
  };

  const removeCatalog = async () => {
    if (!current || current.source !== "user") return;
    const r = await taki.catalog.remove(current.url);
    if (!r.ok) toast(catalogErrorText(r.error), "error");
    else {
      toast(`Đã bỏ danh mục “${current.name}”. Mẫu đã cài vẫn giữ trong Kho mẫu.`, "info");
      await refreshState();
    }
  };

  if (!state) return <div className="hm-empty">Đang tải…</div>;
  if (!state.allowed)
    return (
      <Banner kind="info">
        Tổ chức của bạn đã tắt kho mẫu trực tuyến{state.organization ? ` (${state.organization})` : ""}. Mẫu có sẵn và mẫu đã cài vẫn dùng được.
      </Banner>
    );

  return (
    <div className="ot">
      <div className="hm-filters">
        <span className="hm-filter-label">Danh mục:</span>
        {state.catalogs.length ? (
          <select className="ot-select" value={url} onChange={(e) => setUrl(e.target.value)} aria-label="Chọn danh mục mẫu trực tuyến">
            {state.catalogs.map((c) => (
              <option key={c.url} value={c.url}>
                {c.name}
                {c.source === "org" ? " (tổ chức)" : ""}
                {c.trusted ? "" : " — chưa tin cậy"}
              </option>
            ))}
          </select>
        ) : (
          <span className="ot-muted">Chưa có danh mục nào.</span>
        )}
        {state.allowUserCatalogs && (
          <Button icon="plus" onClick={() => setAdding("")}>
            Thêm danh mục
          </Button>
        )}
        {current?.source === "user" && (
          <Button variant="ghost" icon="trash" onClick={() => void removeCatalog()} aria-label={`Bỏ danh mục ${current.name}`}>
            Bỏ danh mục
          </Button>
        )}
        {view && (
          <Button variant="ghost" icon="redo" onClick={() => void load(view.url)} disabled={loading}>
            Tải lại
          </Button>
        )}
      </div>

      {!state.catalogs.length && (
        <div className="hm-empty">
          {state.allowUserCatalogs
            ? "Thêm địa chỉ danh mục (catalog.json) do đơn vị của bạn hoặc nhà phát hành tin cậy cung cấp. Ứng dụng chỉ cài mẫu có chữ ký hợp lệ."
            : "Tổ chức chưa cấu hình danh mục mẫu nào."}
        </div>
      )}
      {current && !current.trusted && (
        <Banner kind="warning">
          Danh mục “{current.name}” chưa tin cậy trên máy này (có thể được thêm từ máy khác qua đồng bộ). Hãy xác nhận dấu vân tay khóa ký trước khi xem hoặc cài mẫu.{" "}
          {state.allowUserCatalogs && (
            <Button variant="primary" onClick={() => setAdding(current.url)}>
              Xác nhận dấu vân tay
            </Button>
          )}
        </Banner>
      )}
      {loading && <div className="hm-empty">Đang tải danh mục…</div>}
      {error && <Banner kind="error">{error}</Banner>}
      {view?.fromCache && (
        <Banner kind="warning">
          Không tải được bản mới ({view.offlineReason ? catalogErrorText({ code: "PROCESS_FAILED", messageKey: "errors.PROCESS_FAILED", retryable: true, detail: view.offlineReason }) : "lỗi mạng"}). Đang dùng danh mục lưu lúc {fmtTime(view.fetchedAt)}.
        </Banner>
      )}
      {view && !loading && (
        <>
          <p className="ot-meta">
            <Icon name="shield" size={14} /> {view.name}
            {view.publisher ? ` · ${view.publisher}` : ""} · chữ ký hợp lệ · khóa <code>{view.fingerprint}</code>
            {view.updated ? ` · cập nhật ${view.updated}` : ""}
          </p>
          {categories.length > 1 && (
            <div className="hm-chips" role="group" aria-label="Lọc mẫu trực tuyến theo nhóm">
              {["all", ...categories].map((c) => (
                <button key={c} type="button" className={`hm-chip ${cat === c ? "is-active" : ""}`} aria-pressed={cat === c} onClick={() => setCat(c)}>
                  {c === "all" ? "Tất cả" : c}
                </button>
              ))}
            </div>
          )}
          {view.skipped.length > 0 && (
            <Banner kind="warning">
              Bỏ qua {view.skipped.length} mẫu sai cấu trúc trong danh mục: {view.skipped.slice(0, 5).map((x) => x.id ?? "(không mã)").join(", ")}
              {view.skipped.length > 5 ? "…" : ""}
            </Banner>
          )}
          {!list.length && <div className="hm-empty">Danh mục chưa có mẫu.</div>}
          <div className="hm-templates">
            {list.map((tpl) => (
              <article key={tpl.id} className="hm-tpl" data-entry={tpl.id}>
                <div className="hm-tpl-preview" aria-hidden="true">
                  {previews[tpl.id] ? <img className="ot-img" src={previews[tpl.id]} alt="" /> : <Icon name={tpl.kind === "docx" ? "doc" : tpl.kind === "xlsx" ? "sheet" : "slide"} size={64} />}
                </div>
                <div className="hm-tpl-foot ot-foot">
                  <div className="hm-tpl-text">
                    <strong>{tpl.name}</strong>
                    <span>
                      {tpl.kind.toUpperCase()} · {tpl.category} · v{tpl.version} · {fmtSize(tpl.size)}
                      {tpl.installedId && !tpl.updateAvailable ? " · đã cài" : ""}
                      {tpl.updateAvailable ? ` · đang có v${tpl.installedVersion}` : ""}
                    </span>
                    {tpl.description && <span className="ot-desc">{tpl.description}</span>}
                  </div>
                  <div className="ot-actions">
                    {!tpl.installedId && (
                      <Button variant="primary" disabled={busy !== null} onClick={() => void install(tpl)} aria-label={`Cài mẫu ${tpl.name}`}>
                        {busy === tpl.id ? "Đang cài…" : "Cài"}
                      </Button>
                    )}
                    {tpl.updateAvailable && (
                      <Button variant="primary" disabled={busy !== null} onClick={() => void install(tpl)} aria-label={`Cập nhật mẫu ${tpl.name}`}>
                        {busy === tpl.id ? "Đang cập nhật…" : "Cập nhật"}
                      </Button>
                    )}
                    {tpl.installedId && !tpl.updateAvailable && (
                      <Button onClick={() => onUse(tpl.installedId!)} aria-label={`Sử dụng mẫu ${tpl.name}`}>
                        Sử dụng
                      </Button>
                    )}
                    {tpl.installedId && (
                      <Button variant="ghost" disabled={busy !== null} onClick={() => void uninstall(tpl)} aria-label={`Gỡ mẫu ${tpl.name}`}>
                        Gỡ
                      </Button>
                    )}
                  </div>
                </div>
              </article>
            ))}
          </div>
        </>
      )}
      {adding !== null && (
        <AddCatalogDialog
          initialUrl={adding}
          onClose={() => setAdding(null)}
          onAdded={async (u) => {
            setAdding(null);
            await refreshState();
            setUrl(u);
          }}
        />
      )}
    </div>
  );
}

/** Thêm danh mục: kiểm tra → hiện dấu vân tay khóa → người dùng xác nhận tin (TOFU). */
function AddCatalogDialog({ initialUrl, onClose, onAdded }: { initialUrl: string; onClose: () => void; onAdded: (url: string) => void }) {
  const [input, setInput] = useState(initialUrl || "https://");
  const [probe, setProbe] = useState<CatalogProbe | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  /** Khóa đã đổi so với khóa đã ghim → phải tích xác nhận rõ ràng. */
  const [ackChange, setAckChange] = useState(false);

  const check = async () => {
    setBusy(true);
    setError(null);
    setProbe(null);
    setAckChange(false);
    const r = await taki.catalog.probe(input.trim());
    setBusy(false);
    if (r.ok) setProbe(r.value);
    else setError(catalogErrorText(r.error));
  };
  const trust = async () => {
    if (!probe) return;
    setBusy(true);
    const r = await taki.catalog.add(probe.url, probe.key);
    setBusy(false);
    if (!r.ok) {
      setError(catalogErrorText(r.error));
      return;
    }
    toast(initialUrl ? `Đã tin danh mục “${probe.name}” trên máy này` : `Đã thêm danh mục “${probe.name}”`, "success");
    onAdded(probe.url);
  };

  return (
    <Modal
      title={initialUrl ? "Xác nhận khóa ký của danh mục" : "Thêm danh mục mẫu"}
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          {probe ? (
            <Button variant="primary" disabled={busy || (!!probe.previousFingerprint && !ackChange)} onClick={() => void trust()}>
              {probe.previousFingerprint ? "Tin khóa mới" : "Tin khóa này và thêm"}
            </Button>
          ) : (
            <Button variant="primary" disabled={busy || input.trim().length < 9} onClick={() => void check()}>
              {busy ? "Đang kiểm tra…" : "Kiểm tra"}
            </Button>
          )}
        </>
      }
    >
      <Field label="Địa chỉ catalog.json" hint="Ví dụ: https://ten-don-vi.github.io/mau/catalog.json — tệp chữ ký catalog.json.sig phải nằm cùng chỗ.">
        <input
          className="tk-input"
          type="url"
          value={input}
          onChange={(e) => {
            setInput(e.target.value);
            setProbe(null);
          }}
          onKeyDown={(e) => {
            if (e.key === "Enter" && !e.nativeEvent.isComposing && !probe) void check();
          }}
          aria-label="Địa chỉ danh mục"
        />
      </Field>
      {error && <Banner kind="error">{error}</Banner>}
      {probe && (
        <div className="ot-probe">
          <p>
            <strong>{probe.name}</strong>
            {probe.publisher ? ` · ${probe.publisher}` : ""} · {probe.templates} mẫu
          </p>
          <p>
            Dấu vân tay khóa ký: <code className="ot-fp">{probe.fingerprint}</code>
          </p>
          {probe.previousFingerprint && (
            <Banner kind="error">
              <strong>Khóa ký đã thay đổi.</strong> Máy này đang tin khóa <code className="ot-fp">{probe.previousFingerprint}</code> cho danh mục này. Khóa đổi có thể do nhà phát hành thay khóa — hoặc danh mục đã bị kẻ khác thay thế. Chỉ tin khóa mới khi nhà phát hành xác nhận qua kênh khác.
              <label className="ot-ack">
                <input type="checkbox" checked={ackChange} onChange={(e) => setAckChange(e.target.checked)} /> Tôi đã xác nhận với nhà phát hành rằng khóa đã thay đổi
              </label>
            </Banner>
          )}
          {probe.trustedByPolicy ? (
            <Banner kind="info">Khóa này do tổ chức của bạn cấp — đã được tin.</Banner>
          ) : (
            <Banner kind="warning">Hãy đối chiếu dấu vân tay với nhà phát hành (qua kênh khác, ví dụ email nội bộ) trước khi tin. Sau khi thêm, mọi bản cập nhật danh mục phải được ký bằng đúng khóa này.</Banner>
          )}
        </div>
      )}
    </Modal>
  );
}
