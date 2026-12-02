import { useMemo, useRef, useState } from "react";
import { Icon, ToolButton } from "@taki/ui";
import { bundleHtml, checkLinks, fixDataUriMime, type LinkRef, type LinkStatus } from "@taki/markup";

/** HTML-04: danh sách tài nguyên + kiểm tra liên kết + đóng gói một tệp. Không truy cập mạng, không đọc thư mục. */

const STATUS: Record<LinkStatus, { label: string; cls: string }> = {
  ok: { label: "Hợp lệ", cls: "is-ok" },
  missing: { label: "Hỏng", cls: "is-bad" },
  unchecked: { label: "Chưa kiểm tra", cls: "is-unk" },
  blocked: { label: "Bị chặn", cls: "is-warn" },
};

const KIND: Record<LinkRef["kind"], string> = {
  anchor: "Neo trong trang",
  relative: "Đường dẫn tương đối",
  remote: "Mạng",
  data: "Nhúng sẵn (data:)",
  mailto: "Thư/điện thoại",
  other: "Khác",
};

function readDataUri(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(fixDataUriMime(String(r.result), file.name));
    r.onerror = () => reject(r.error);
    r.readAsDataURL(file);
  });
}

export function ResourcesPanel({ html, onClose, onSave, notify }: { html: string; onClose: () => void; onSave: (bundled: string) => Promise<boolean>; notify: (msg: string, kind?: "info" | "success" | "error" | "warning") => void }) {
  const links = useMemo(() => checkLinks(html), [html]);
  const [tab, setTab] = useState<"assets" | "links">("assets");
  const [provided, setProvided] = useState<Record<string, { name: string; uri: string }>>({});
  const [busy, setBusy] = useState(false);
  const pickFor = useRef<string | null>(null);
  const fileInput = useRef<HTMLInputElement>(null);

  const assets = useMemo(() => {
    const seen = new Set<string>();
    return links.filter((l) => l.asset && !seen.has(l.url) && seen.add(l.url));
  }, [links]);
  const navLinks = links.filter((l) => !l.asset);
  const broken = links.filter((l) => l.status === "missing").length;
  const bundlable = assets.filter((a) => a.kind === "relative" && !/^script|^iframe|^embed|^object/.test(a.where));

  const onFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0];
    const url = pickFor.current;
    e.target.value = "";
    if (!f || !url) return;
    if (f.size > 20 * 1024 * 1024) return notify(`Tệp "${f.name}" quá lớn để nhúng (tối đa 20 MB).`, "warning");
    try {
      const uri = await readDataUri(f);
      setProvided((p) => ({ ...p, [url]: { name: f.name, uri } }));
    } catch {
      notify(`Không đọc được tệp "${f.name}".`, "error");
    }
  };

  const doBundle = async () => {
    const map: Record<string, string> = {};
    for (const [k, v] of Object.entries(provided)) map[k] = v.uri;
    setBusy(true);
    try {
      const r = bundleHtml(html, map);
      const ok = await onSave(r.html);
      if (ok) notify(r.remaining.length ? `Đã lưu bản đóng gói (nhúng ${r.inlined.length} tài nguyên). Còn ${r.remaining.length} tài nguyên giữ nguyên đường dẫn.` : `Đã lưu bản đóng gói một tệp (nhúng ${r.inlined.length} tài nguyên).`, r.remaining.length ? "warning" : "success");
    } finally {
      setBusy(false);
    }
  };

  const row = (l: LinkRef, i: number, withPick: boolean) => {
    const st = STATUS[l.status];
    const prov = provided[l.url];
    return (
      <li key={`${l.where}-${l.url}-${i}`} className="hx-res-row">
        <div className="hx-res-main">
          <code className="hx-res-url" title={l.url}>{l.url.length > 80 ? `${l.url.slice(0, 77)}…` : l.url}</code>
          <span className="hx-res-meta">{l.where} · {KIND[l.kind]}</span>
          {l.reason && <span className="hx-res-reason">{l.reason}</span>}
          {prov && <span className="hx-res-prov"><Icon name="check" size={12} /> Sẽ nhúng: {prov.name}</span>}
        </div>
        <span className={`hx-res-status ${prov ? "is-ok" : st.cls}`}>{prov ? "Đã chọn tệp" : st.label}</span>
        {withPick && (
          <span className="hx-res-actions">
            <button type="button" className="tk-btn tk-btn-sm" onClick={() => { pickFor.current = l.url; fileInput.current?.click(); }}>
              {prov ? "Đổi tệp…" : "Chọn tệp…"}
            </button>
            {prov && (
              <button type="button" className="tk-btn tk-btn-sm" onClick={() => setProvided((p) => { const n = { ...p }; delete n[l.url]; return n; })}>Bỏ</button>
            )}
          </span>
        )}
      </li>
    );
  };

  return (
    <aside className="tk-sidepanel hx-res" aria-label="Tài nguyên và liên kết">
      <header className="hx-res-head">
        <strong>Tài nguyên &amp; liên kết</strong>
        <ToolButton icon="close" label="Đóng" onClick={onClose} />
      </header>
      <div className="hx-res-tabs" role="tablist">
        <button type="button" role="tab" aria-selected={tab === "assets"} className={tab === "assets" ? "is-active" : ""} onClick={() => setTab("assets")}>Tài nguyên ({assets.length})</button>
        <button type="button" role="tab" aria-selected={tab === "links"} className={tab === "links" ? "is-active" : ""} onClick={() => setTab("links")}>Liên kết ({navLinks.length}){broken ? ` · ${broken} hỏng` : ""}</button>
      </div>
      <p className="hx-res-note">
        Ứng dụng không truy cập mạng và không đọc thư mục chứa tệp: đường dẫn tương đối hiển thị là “chưa kiểm tra (cần quyền thư mục)”; neo <code>#id</code> được kiểm tra trong trang.
      </p>
      <input ref={fileInput} type="file" hidden onChange={onFile} />
      {tab === "assets" ? (
        <>
          {assets.length === 0 ? <p className="hx-res-empty">Trang không dùng tài nguyên ngoài.</p> : <ul className="hx-res-list">{assets.map((a, i) => row(a, i, bundlable.includes(a)))}</ul>}
          <footer className="hx-res-foot">
            <span>Chọn tệp cho tài nguyên tương đối để nhúng vào một tệp HTML duy nhất. Script không được nhúng.</span>
            <button type="button" className="tk-btn tk-btn-primary" disabled={busy} onClick={doBundle}>
              <Icon name="export" size={14} /> Đóng gói một tệp…
            </button>
          </footer>
        </>
      ) : navLinks.length === 0 ? (
        <p className="hx-res-empty">Trang không có liên kết.</p>
      ) : (
        <ul className="hx-res-list">{navLinks.map((l, i) => row(l, i, false))}</ul>
      )}
    </aside>
  );
}
