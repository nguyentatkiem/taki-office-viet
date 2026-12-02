import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { Banner, Button, Icon, Modal, useOrgPolicy, type ToolProps } from "@taki/ui";
import { profilesLocked } from "@taki/core";
import { isOrgProfile, orgCompanyProfiles } from "./org";
import { fillDocx, fillPptx, fillXlsx, isBlank, previewHtml, resolveDefault, validate, type FieldDef, type FillImages } from "@taki/template-fill";
import {
  EMPTY_STORE,
  formatBytes,
  KV_NS,
  logoForFill,
  MAX_LOGO,
  newProfile,
  PROFILE_KEYS,
  profileValues,
  templatesBridge,
  type CompanyProfile,
  type ProfileStore,
  type TemplateWithFields,
} from "./model";

const STEPS = ["Chọn mẫu", "Điền thông tin", "Xem trước và tạo"];

/** Trường hồ sơ dùng trong trình quản lý (độc lập với mẫu). */
const PROFILE_FIELDS: FieldDef[] = [
  { key: "company.name", label: "Tên doanh nghiệp", type: "text", required: true, source: "profile" },
  { key: "company.taxCode", label: "Mã số thuế", type: "taxCode", required: true, source: "profile" },
  { key: "company.address", label: "Địa chỉ", type: "text", required: true, source: "profile" },
  { key: "company.phone", label: "Điện thoại", type: "text", required: false, source: "profile" },
  { key: "company.email", label: "Email", type: "email", required: false, source: "profile" },
  { key: "company.signer", label: "Người ký", type: "text", required: false, source: "profile" },
  { key: "company.signerTitle", label: "Chức vụ người ký", type: "text", required: false, source: "profile" },
];

/** VN-04 · Hồ sơ doanh nghiệp và điền mẫu (UI-18, FLOW-03). */
export function ProfileTool({ host, active, args }: ToolProps) {
  const [store, setStore] = useState<ProfileStore>(EMPTY_STORE);
  const [loaded, setLoaded] = useState(false);
  const [templates, setTemplates] = useState<TemplateWithFields[]>([]);
  const [step, setStep] = useState(0);
  const [tplId, setTplId] = useState<string | null>(null);
  const [profileId, setProfileId] = useState<string | null>(null);
  /** Lựa chọn hồ sơ ở bước chọn mẫu: undefined = chưa chọn (dùng hồ sơ mặc định), null = "Nhập tay". */
  const [pick, setPick] = useState<string | null | undefined>(undefined);
  const [values, setValues] = useState<Record<string, string>>({});
  const [useLogo, setUseLogo] = useState(true);
  const [showErrors, setShowErrors] = useState(false);
  const [manager, setManager] = useState(false);
  const [busy, setBusy] = useState(false);
  // Hồ sơ do tổ chức cấp (ORG-01): chỉ đọc, đứng đầu danh sách; `locked` → không tạo/sửa hồ sơ riêng.
  const org = useOrgPolicy();
  const orgList = useMemo(() => orgCompanyProfiles(org), [org]);
  const locked = profilesLocked(org);
  const all = useMemo(() => [...orgList, ...store.profiles], [orgList, store.profiles]);
  // defaultId có thể trỏ tới hồ sơ chưa đồng bộ về (SYNC-01) → rơi về hồ sơ đầu tiên hiện có.
  const defaultId = (store.defaultId && all.some((p) => p.id === store.defaultId) ? store.defaultId : null) ?? orgList[0]?.id ?? null;

  // SYNC-01: hồ sơ vừa nhận từ máy khác → nạp lại (tránh lần lưu sau ghi đè bằng danh sách cũ).
  useEffect(
    () =>
      host.onKvChanged?.((ns) => {
        if (!ns.includes(KV_NS)) return;
        void host.kv.get<ProfileStore>(KV_NS).then((s) => {
          if (s && Array.isArray(s.profiles)) setStore({ version: 1, profiles: s.profiles, defaultId: s.defaultId ?? null });
        });
      }),
    [host],
  );

  useEffect(() => {
    void (async () => {
      const s = await host.kv.get<ProfileStore>(KV_NS);
      if (s && Array.isArray(s.profiles)) setStore({ version: 1, profiles: s.profiles, defaultId: s.defaultId ?? null });
      setLoaded(true);
      const list = (await templatesBridge()?.list()) ?? [];
      setTemplates(list.filter((t) => Array.isArray(t.fields) && t.fields.length));
    })();
  }, [host]);

  const persist = useCallback(
    async (next: ProfileStore) => {
      setStore(next);
      try {
        await host.kv.set(KV_NS, next);
      } catch {
        host.notify("Không lưu được hồ sơ vào máy.", "error");
      }
    },
    [host],
  );

  const tpl = templates.find((t) => t.id === tplId) ?? null;
  const profile = all.find((p) => p.id === profileId) ?? null;
  const fields = tpl?.fields ?? [];
  const hasLogoField = fields.some((f) => f.type === "image");
  const logo = useLogo ? profile?.logo ?? null : null;

  /** Bắt đầu tài liệu với mẫu + hồ sơ: giá trị hồ sơ chỉ là bản chép cho tài liệu này. */
  const start = (t: TemplateWithFields, pid: string | null) => {
    const p = all.find((x) => x.id === pid) ?? null;
    const v: Record<string, string> = { ...profileValues(p) };
    for (const f of t.fields ?? []) {
      if (f.source === "document") {
        const d = resolveDefault(f);
        if (d !== undefined) v[f.key] = d;
      }
    }
    setTplId(t.id);
    setProfileId(pid);
    setValues(v);
    setUseLogo(true);
    setShowErrors(false);
    setStep(1);
  };

  // Mở từ Kho mẫu: chọn sẵn mẫu với hồ sơ mặc định.
  const handledNonce = useRef<string | undefined>(undefined);
  useEffect(() => {
    if (!loaded || !templates.length || !args?.templateId || handledNonce.current === args.nonce) return;
    const t = templates.find((x) => x.id === args.templateId);
    if (!t) return;
    handledNonce.current = args.nonce;
    start(t, defaultId ?? all[0]?.id ?? null);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [loaded, templates, args?.templateId, args?.nonce]);

  const switchProfile = (pid: string) => {
    const p = all.find((x) => x.id === pid) ?? null;
    setProfileId(pid);
    setValues((v) => ({ ...v, ...profileValues(p) }));
  };

  const check = useMemo(() => validate(values, fields, logo ? { "company.logo": { bytes: new Uint8Array(1), mime: "image/png" } } : {}), [values, fields, logo]);
  const errorOf = (key: string) => {
    const inv = check.invalid.find((x) => x.key === key);
    if (inv && !isBlank(values[key])) return inv.reason;
    if (showErrors && check.missingRequired.includes(key)) return "Trường bắt buộc.";
    return null;
  };

  // Bước 3 hiển thị đúng như tệp sẽ tạo: trường tùy chọn bỏ trống không còn ô đỏ.
  const preview = useMemo(
    () => (tpl ? previewHtml(tpl, values, logo ? { "company.logo": { dataUri: logo.dataUri } } : {}, { markOptional: step !== 2 }) : ""),
    [tpl, values, logo, step],
  );

  useEffect(() => {
    if (!active) return;
    if (tpl) host.setStatus(`Mẫu: ${tpl.title} (${tpl.format.toUpperCase()}) · Hồ sơ: ${profile?.name || "nhập tay"}${check.ok ? "" : ` · Còn ${check.missingRequired.length + check.invalid.length} mục cần sửa`}`);
    else host.setStatus(`${all.length} hồ sơ · ${templates.length} mẫu có trường điền`);
  }, [active, tpl, profile, check, all.length, templates.length, host]);

  const next = () => {
    if (step === 1 && !check.ok) {
      setShowErrors(true);
      host.notify("Còn trường bắt buộc chưa điền hoặc sai định dạng.", "warning");
      return;
    }
    setStep((s) => Math.min(2, s + 1));
  };

  const saveToProfile = async () => {
    if (!profile || isOrgProfile(profile.id) || locked) return;
    const updated: CompanyProfile = { ...profile, version: profile.version + 1, updatedAt: Date.now() };
    for (const [k, key] of Object.entries(PROFILE_KEYS)) (updated as unknown as Record<string, string>)[k] = values[key] ?? "";
    await persist({ ...store, profiles: store.profiles.map((p) => (p.id === profile.id ? updated : p)) });
    host.notify(`Đã cập nhật hồ sơ “${updated.name}”. Tài liệu đã tạo trước đó không thay đổi.`, "success");
  };

  /** Điền mẫu trên bản sao — mẫu gốc không đổi. */
  const generate = async (): Promise<Uint8Array | null> => {
    if (!tpl) return null;
    const bridge = templatesBridge();
    const r = await bridge?.read(tpl.id);
    if (!r || !r.ok) {
      host.notify("Không đọc được tệp mẫu.", "error");
      return null;
    }
    const images: FillImages = {};
    const img = await logoForFill(logo).catch(() => null);
    if (img) images["company.logo"] = img;
    const opts = { fields, missing: "empty" as const };
    if (tpl.format === "docx") return fillDocx(r.value.bytes, values, images, opts);
    if (tpl.format === "xlsx") return fillXlsx(r.value.bytes, values, opts);
    if (tpl.format === "pptx") return fillPptx(r.value.bytes, values, images, opts);
    return null;
  };
  const outName = () => `${tpl?.title ?? "Tài liệu"} - ${values["customer.name"] || values["company.name"] || "mới"}`.replace(/[<>:"/\\|?*]+/g, "-").slice(0, 120);

  const create = async (mode: "open" | "save") => {
    if (!tpl || !check.ok) return;
    setBusy(true);
    try {
      const bytes = await generate();
      if (!bytes) return;
      if (mode === "open") {
        await host.openDocument(tpl.format, bytes, outName());
        host.notify("Đã tạo bản sao từ mẫu. Hãy Lưu để đặt tên tệp.", "success");
      } else {
        await host.saveOutput(tpl.format, bytes, `${outName()}.${tpl.format}`);
      }
    } catch (e) {
      console.error(e);
      host.notify("Không tạo được tài liệu từ mẫu.", "error");
    } finally {
      setBusy(false);
    }
  };

  const optionalMissing = fields.filter((f) => !f.required && (f.type === "image" ? !logo : isBlank(values[f.key])));

  return (
    <div className="pr">
      <header className="pr-head">
        <Icon name="template" size={26} />
        <h1>
          Hồ sơ và điền mẫu
          {tpl && (
            <>
              <Icon name="chevronRight" size={20} />
              <span>{tpl.title}</span>
            </>
          )}
        </h1>
        <span className="pr-spacer" />
        <Button icon="settings" disabled={locked} title={locked ? "Hồ sơ doanh nghiệp do tổ chức quản lý" : undefined} onClick={() => setManager(true)}>
          Quản lý hồ sơ ({store.profiles.length})
        </Button>
      </header>

      <ol className="pr-stepper" aria-label="Các bước">
        {STEPS.map((s, i) => (
          <li key={s} className={i === step ? "is-active" : i < step ? "is-done" : ""} aria-current={i === step ? "step" : undefined}>
            <span className="pr-stepnum">{i < step ? <Icon name="check" size={16} /> : i + 1}</span>
            <span>{s}</span>
          </li>
        ))}
      </ol>

      {step === 0 && (
        <section className="pr-body">
          {loaded && !all.length && !locked && (
            <Banner kind="info">
              Chưa có hồ sơ doanh nghiệp. <button type="button" className="pr-link" onClick={() => setManager(true)}>Tạo hồ sơ đầu tiên</button> để điền nhanh tên, mã số thuế, địa chỉ và logo — hoặc chọn mẫu và nhập tay.
            </Banner>
          )}
          <div className="pr-profile-pick">
            <label>
              Hồ sơ dùng để điền:
              <select className="tk-select" value={(pick === undefined ? defaultId : pick) ?? ""} onChange={(e) => setPick(e.target.value || null)}>
                <option value="">— Nhập tay —</option>
                {all.map((p) => (
                  <option key={p.id} value={p.id}>
                    {p.name || "(chưa đặt tên)"}
                    {isOrgProfile(p.id) ? " · của tổ chức" : ""}
                    {defaultId === p.id ? " · mặc định" : ""}
                  </option>
                ))}
              </select>
            </label>
          </div>
          {!templates.length && <div className="pr-empty">Không tìm thấy mẫu có trường điền. Hãy chạy lại bước sinh mẫu (npm run build:templates).</div>}
          <div className="pr-cards">
            {templates.map((t) => (
              <article key={t.id} className="pr-card">
                <div className="pr-card-preview" aria-hidden="true">
                  {t.previewHtml && <iframe title="" sandbox="" srcDoc={t.previewHtml} tabIndex={-1} />}
                </div>
                <div className="pr-card-foot">
                  <div>
                    <strong>{t.title}</strong>
                    <span>
                      {t.format.toUpperCase()} · {t.fields?.length ?? 0} trường
                    </span>
                  </div>
                  <Button variant="primary" onClick={() => start(t, pick === undefined ? defaultId : pick)}>
                    Chọn mẫu
                  </Button>
                </div>
              </article>
            ))}
          </div>
        </section>
      )}

      {step >= 1 && tpl && (
        <section className={`pr-work ${step === 2 ? "is-final" : ""}`}>
          {step === 1 && (
            <div className="pr-form">
              <div className="pr-formcard">
                <div className="pr-formhead">
                  <div>
                    <h2>Thông tin doanh nghiệp</h2>
                    <p>Thông tin này sẽ được tự động điền vào mẫu {tpl.title}. Sửa ở đây chỉ áp dụng cho tài liệu này.</p>
                  </div>
                </div>
                <label className="pr-field">
                  <span>Hồ sơ</span>
                  <select className="tk-select" value={profileId ?? ""} onChange={(e) => (e.target.value ? switchProfile(e.target.value) : setProfileId(null))}>
                    <option value="">— Nhập tay —</option>
                    {all.map((p) => (
                      <option key={p.id} value={p.id}>
                        {p.name || "(chưa đặt tên)"}
                        {isOrgProfile(p.id) ? " · của tổ chức" : ""}
                      </option>
                    ))}
                  </select>
                </label>
                {fields
                  .filter((f) => f.source === "profile" && f.type !== "image")
                  .map((f) => (
                    <FieldInput key={f.key} f={f} value={values[f.key] ?? ""} error={errorOf(f.key)} onChange={(v) => setValues((s) => ({ ...s, [f.key]: v }))} />
                  ))}
                {hasLogoField && (
                  <div className="pr-field">
                    <span>Logo</span>
                    {profile?.logo ? (
                      <div className={`pr-logocard ${useLogo ? "" : "is-off"}`}>
                        <img src={profile.logo.dataUri} alt="Logo" />
                        <div>
                          <strong>{profile.logo.name}</strong>
                          <small>{formatBytes(profile.logo.size)}</small>
                        </div>
                        <label className="pr-check">
                          <input type="checkbox" checked={useLogo} onChange={(e) => setUseLogo(e.target.checked)} /> Dùng logo
                        </label>
                      </div>
                    ) : (
                      <div className="pr-hint">Hồ sơ chưa có logo — vị trí logo trong mẫu sẽ được bỏ trống. Thêm logo trong “Quản lý hồ sơ”.</div>
                    )}
                  </div>
                )}
                {profile && !isOrgProfile(profile.id) && !locked && (
                  <Button icon="save" onClick={() => void saveToProfile()}>
                    Lưu vào hồ sơ “{profile.name || "chưa đặt tên"}”
                  </Button>
                )}
              </div>
              <div className="pr-formcard">
                <h2>Thông tin tài liệu</h2>
                {fields
                  .filter((f) => f.source === "document")
                  .map((f) => (
                    <FieldInput key={f.key} f={f} value={values[f.key] ?? ""} error={errorOf(f.key)} onChange={(v) => setValues((s) => ({ ...s, [f.key]: v }))} />
                  ))}
              </div>
            </div>
          )}
          <div className="pr-preview">
            <div className="pr-preview-head">
              <h2>Xem trước mẫu: {tpl.title}</h2>
              {step === 2 && (
                <>
                  <Button variant="primary" icon="copyDoc" disabled={busy || !check.ok} onClick={() => void create("open")}>
                    Tạo bản sao
                  </Button>
                  <Button icon="save" disabled={busy || !check.ok} onClick={() => void create("save")}>
                    Lưu thành tệp…
                  </Button>
                </>
              )}
            </div>
            {step === 2 && (
              <div className="pr-summary">
                {check.ok ? (
                  <Banner kind="info">
                    Đủ thông tin bắt buộc. Tài liệu được tạo là bản sao mới, mẫu gốc không đổi; sửa hồ sơ sau này không làm đổi tài liệu đã tạo.
                    {optionalMissing.length > 0 && <> Bỏ trống: {optionalMissing.map((f) => f.label).join(", ")}.</>}
                  </Banner>
                ) : (
                  <Banner kind="warning">Còn mục cần sửa — quay lại bước 2.</Banner>
                )}
              </div>
            )}
            <div className="pr-paper">
              <iframe title={`Xem trước ${tpl.title}`} sandbox="" srcDoc={preview} />
            </div>
          </div>
        </section>
      )}

      <footer className="pr-foot">
        <Button icon="chevronLeft" disabled={step === 0} onClick={() => setStep((s) => Math.max(0, s - 1))}>
          Quay lại
        </Button>
        <span className="pr-spacer" />
        {step === 1 && (
          <Button variant="primary" onClick={next}>
            Tiếp theo <Icon name="chevronRight" size={16} />
          </Button>
        )}
      </footer>

      {manager && <ProfileManager store={store} onSave={persist} onClose={() => setManager(false)} host={host} />}
    </div>
  );
}

function FieldInput({ f, value, error, onChange }: { f: FieldDef; value: string; error: string | null; onChange: (v: string) => void }) {
  const id = `pr-${f.key.replace(/\W/g, "-")}`;
  const multiline = f.key === "company.address";
  const placeholder = f.type === "date" ? "dd/mm/yyyy" : f.type === "taxCode" ? "0100123456" : f.type === "number" ? "1.000.000" : "";
  return (
    <div className={`pr-field ${error ? "has-error" : ""}`}>
      <label htmlFor={id}>
        {f.label}
        {f.required && <span className="pr-req" aria-label="bắt buộc"> *</span>}
      </label>
      {multiline ? (
        <textarea id={id} className="tk-input pr-input" rows={2} value={value} onChange={(e) => onChange(e.target.value)} aria-invalid={!!error} />
      ) : (
        <input
          id={id}
          className="tk-input pr-input"
          value={value}
          placeholder={placeholder}
          inputMode={f.type === "taxCode" || f.type === "number" ? "numeric" : undefined}
          onChange={(e) => onChange(e.target.value)}
          aria-invalid={!!error}
        />
      )}
      {error && <small className="pr-error">{error}</small>}
    </div>
  );
}

function ProfileManager({ store, onSave, onClose, host }: { store: ProfileStore; onSave: (s: ProfileStore) => Promise<void>; onClose: () => void; host: ToolProps["host"] }) {
  const [list, setList] = useState<CompanyProfile[]>(store.profiles);
  const [defaultId, setDefaultId] = useState<string | null>(store.defaultId);
  const [sel, setSel] = useState<string | null>(store.profiles[0]?.id ?? null);
  const fileRef = useRef<HTMLInputElement>(null);
  const cur = list.find((p) => p.id === sel) ?? null;
  const update = (patch: Partial<CompanyProfile>) => setList((l) => l.map((p) => (p.id === sel ? { ...p, ...patch } : p)));
  const check = cur ? validate(profileValues(cur), PROFILE_FIELDS) : null;

  const add = () => {
    const p = newProfile();
    setList((l) => [...l, p]);
    setSel(p.id);
    if (!defaultId) setDefaultId(p.id);
  };
  const duplicate = () => {
    if (!cur) return;
    const p = { ...structuredClone(cur), id: newProfile().id, name: `${cur.name} (bản sao)`, version: 1 };
    setList((l) => [...l, p]);
    setSel(p.id);
  };
  const remove = async () => {
    if (!cur) return;
    if (!(await host.confirm(`Xóa hồ sơ “${cur.name || "chưa đặt tên"}”? Tài liệu đã tạo từ hồ sơ này không bị ảnh hưởng.`, { title: "Xóa hồ sơ", okLabel: "Xóa", danger: true }))) return;
    const next = list.filter((p) => p.id !== cur.id);
    setList(next);
    setSel(next[0]?.id ?? null);
    if (defaultId === cur.id) setDefaultId(next[0]?.id ?? null);
  };
  const onLogo = async (file: File | undefined) => {
    if (!file || !cur) return;
    if (!/^image\/(png|jpeg|svg\+xml)$/.test(file.type)) return host.notify("Logo phải là ảnh PNG, JPG hoặc SVG.", "warning");
    if (file.size > MAX_LOGO) return host.notify("Logo tối đa 2 MB.", "warning");
    const dataUri: string = await new Promise((res, rej) => {
      const r = new FileReader();
      r.onload = () => res(String(r.result));
      r.onerror = () => rej(r.error);
      r.readAsDataURL(file);
    });
    update({ logo: { name: file.name, mime: file.type, dataUri, size: file.size } });
  };
  const save = async () => {
    const bad = list.find((p) => !validate(profileValues(p), PROFILE_FIELDS).ok);
    if (bad) {
      setSel(bad.id);
      host.notify(`Hồ sơ “${bad.name || "chưa đặt tên"}” còn trường bắt buộc chưa điền hoặc sai định dạng.`, "warning");
      return;
    }
    const now = Date.now();
    const old = new Map(store.profiles.map((p) => [p.id, p]));
    const next = list.map((p) => {
      const o = old.get(p.id);
      return o && JSON.stringify(o) !== JSON.stringify(p) ? { ...p, version: o.version + 1, updatedAt: now } : p;
    });
    await onSave({ version: 1, profiles: next, defaultId: defaultId && next.some((p) => p.id === defaultId) ? defaultId : next[0]?.id ?? null });
    host.notify("Đã lưu hồ sơ doanh nghiệp trên máy này.", "success");
    onClose();
  };

  return (
    <Modal
      title="Quản lý hồ sơ doanh nghiệp"
      wide
      onClose={onClose}
      footer={
        <>
          <Button onClick={onClose}>Hủy</Button>
          <Button variant="primary" onClick={() => void save()}>
            Lưu hồ sơ
          </Button>
        </>
      }
    >
      <div className="pr-mgr">
        <div className="pr-mgr-list">
          {list.map((p) => (
            <button key={p.id} type="button" className={`pr-mgr-item ${p.id === sel ? "is-active" : ""}`} onClick={() => setSel(p.id)}>
              <strong>{p.name || "(chưa đặt tên)"}</strong>
              <small>{p.taxCode ? `MST ${p.taxCode}` : "Chưa có MST"}{defaultId === p.id ? " · mặc định" : ""}</small>
            </button>
          ))}
          {!list.length && <div className="pr-empty">Chưa có hồ sơ.</div>}
          <div className="pr-mgr-actions">
            <Button icon="plus" onClick={add}>
              Thêm
            </Button>
            <Button icon="copy" disabled={!cur} onClick={duplicate}>
              Nhân bản
            </Button>
            <Button icon="trash" variant="danger" disabled={!cur} onClick={() => void remove()}>
              Xóa
            </Button>
          </div>
        </div>
        {cur ? (
          <div className="pr-mgr-form">
            {PROFILE_FIELDS.map((f) => {
              const k = Object.entries(PROFILE_KEYS).find(([, key]) => key === f.key)![0] as keyof CompanyProfile;
              const err = check?.invalid.find((x) => x.key === f.key)?.reason ?? (check?.missingRequired.includes(f.key) ? "Trường bắt buộc." : null);
              return <FieldInput key={f.key} f={f} value={String(cur[k] ?? "")} error={err} onChange={(v) => update({ [k]: v } as Partial<CompanyProfile>)} />;
            })}
            <div className="pr-field">
              <span>Logo</span>
              <div className="pr-logocard">
                {cur.logo ? <img src={cur.logo.dataUri} alt="Logo" /> : <span className="pr-logo-empty">Chưa có logo</span>}
                <div>
                  <strong>{cur.logo?.name ?? "PNG, JPG hoặc SVG · tối đa 2 MB"}</strong>
                  {cur.logo && <small>{formatBytes(cur.logo.size)}</small>}
                </div>
                <Button onClick={() => fileRef.current?.click()}>{cur.logo ? "Đổi" : "Chọn ảnh…"}</Button>
                {cur.logo && (
                  <button type="button" className="tk-tool" aria-label="Bỏ logo" onClick={() => update({ logo: null })}>
                    <Icon name="close" size={16} />
                  </button>
                )}
                <input ref={fileRef} type="file" accept="image/png,image/jpeg,image/svg+xml" hidden onChange={(e) => void onLogo(e.target.files?.[0])} />
              </div>
            </div>
            <label className="pr-check">
              <input type="checkbox" checked={defaultId === cur.id} onChange={(e) => setDefaultId(e.target.checked ? cur.id : null)} /> Dùng làm hồ sơ mặc định
            </label>
            <p className="pr-hint">Hồ sơ chỉ lưu trên máy này (thư mục dữ liệu ứng dụng). Mã số thuế luôn được giữ dạng chuỗi, không mất số 0 ở đầu.</p>
          </div>
        ) : (
          <div className="pr-empty">Bấm “Thêm” để tạo hồ sơ.</div>
        )}
      </div>
    </Modal>
  );
}
