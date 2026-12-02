import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { Banner, Button, Icon, type ToolProps } from "@taki/ui";
import {
  classifyFont,
  convertDocxText,
  convertLegacy,
  convertPlain,
  convertXlsxText,
  decodePlain,
  detectEncoding,
  fontsUsed,
  previewDocx,
  previewPlain,
  previewXlsx,
  suspiciousWords,
  type Detection,
  type FontInfo,
  type LegacyEncoding,
  type PreviewRow,
} from "@taki/vn-encoding";

type Source = "auto" | LegacyEncoding;
type FileKind = "docx" | "xlsx" | "txt" | "csv" | "md" | "html";
interface LoadedFile {
  name: string;
  kind: FileKind;
  bytes: Uint8Array;
}

const ENC_LABEL: Record<LegacyEncoding | "unicode", string> = {
  tcvn3: "TCVN3 (ABC)",
  vni: "VNI",
  viqr: "VIQR",
  nfd: "Unicode tổ hợp",
  unicode: "Unicode",
};
const MAX_ROWS = 3000;

function kindOf(name: string): FileKind | null {
  const ext = name.toLowerCase().split(".").pop() ?? "";
  if (ext === "htm") return "html";
  if (ext === "markdown") return "md";
  return (["docx", "xlsx", "txt", "csv", "md", "html"] as const).find((k) => k === ext) ?? null;
}

function stem(name: string) {
  const i = name.lastIndexOf(".");
  return i > 0 ? name.slice(0, i) : name;
}

/** Tô các từ nghi vấn trong chuỗi sau chuyển đổi. */
function Marked({ text }: { text: string }) {
  const bad = suspiciousWords(text);
  if (!bad.length) return <>{text}</>;
  const parts: ReactNode[] = [];
  let last = 0;
  bad.forEach((b, i) => {
    parts.push(text.slice(last, b.index));
    parts.push(
      <mark key={i} className="vt-bad" title={b.reason === "garbage" ? "Còn ký tự lạ" : "Âm tiết không hợp lệ"}>
        {b.word}
      </mark>,
    );
    last = b.index + b.word.length;
  });
  parts.push(text.slice(last));
  return <>{parts}</>;
}

export function VnTextTool({ host, active }: ToolProps) {
  const [tab, setTab] = useState<"encoding" | "fonts">("encoding");
  return (
    <div className="vt">
      <nav className="vt-nav" aria-label="Công cụ">
        <div className="vt-nav-title">Công cụ</div>
        <button type="button" className={`vt-nav-item ${tab === "encoding" ? "is-active" : ""}`} aria-current={tab === "encoding" ? "page" : undefined} onClick={() => setTab("encoding")}>
          <Icon name="text" size={18} /> Sửa lỗi bảng mã
        </button>
        <button type="button" className={`vt-nav-item ${tab === "fonts" ? "is-active" : ""}`} aria-current={tab === "fonts" ? "page" : undefined} onClick={() => setTab("fonts")}>
          <Icon name="doc" size={18} /> Kiểm tra phông
        </button>
        <p className="vt-nav-note">Mọi chuyển đổi thực hiện trên bản sao. Tệp gốc không bị thay đổi.</p>
      </nav>
      <section className="vt-main">
        <h1>Công cụ tiếng Việt</h1>
        <div className="vt-tabs" role="tablist" aria-label="Chức năng">
          <button type="button" role="tab" aria-selected={tab === "fonts"} className={tab === "fonts" ? "is-active" : ""} onClick={() => setTab("fonts")}>
            Kiểm tra phông
          </button>
          <button type="button" role="tab" aria-selected={tab === "encoding"} className={tab === "encoding" ? "is-active" : ""} onClick={() => setTab("encoding")}>
            Sửa lỗi bảng mã
          </button>
        </div>
        <div hidden={tab !== "encoding"}>
          <EncodingPanel host={host} active={active && tab === "encoding"} />
        </div>
        <div hidden={tab !== "fonts"}>
          <FontsPanel host={host} active={active && tab === "fonts"} />
        </div>
      </section>
    </div>
  );
}

function EncodingPanel({ host, active }: ToolProps) {
  const [source, setSource] = useState<Source>("auto");
  const [text, setText] = useState("");
  const [file, setFile] = useState<LoadedFile | null>(null);
  const [detection, setDetection] = useState<Detection | null>(null);
  const [enc, setEnc] = useState<LegacyEncoding | null>(null);
  const [rows, setRows] = useState<PreviewRow[]>([]);
  const [checked, setChecked] = useState<Set<number>>(new Set());
  const [onlyChanged, setOnlyChanged] = useState(true);
  const [busy, setBusy] = useState(false);
  const fileInput = useRef<HTMLInputElement>(null);

  /** Văn bản mẫu để nhận diện bảng mã. */
  const sampleText = useCallback(async (): Promise<string> => {
    if (!file) return text;
    if (file.kind === "docx") return (await previewDocx(file.bytes, "nfd", { scope: "all" })).map((r) => r.before).join("\n");
    if (file.kind === "xlsx") return (await previewXlsx(file.bytes, "nfd")).map((r) => r.before).join("\n");
    return decodePlain(file.bytes, "tcvn3");
  }, [file, text]);

  const analyze = useCallback(async () => {
    if (!file && !text.trim()) {
      setRows([]);
      setDetection(null);
      setEnc(null);
      return;
    }
    setBusy(true);
    try {
      const sample = await sampleText();
      const det = detectEncoding(sample.slice(0, 200_000));
      setDetection(det);
      const chosen: LegacyEncoding | null = source !== "auto" ? source : det.encoding === "unicode" ? null : det.encoding;
      setEnc(chosen);
      if (!chosen) {
        setRows([]);
        setChecked(new Set());
        return;
      }
      let r: PreviewRow[];
      if (!file) r = previewPlain(text, chosen);
      else if (file.kind === "docx") r = await previewDocx(file.bytes, chosen);
      else if (file.kind === "xlsx") r = await previewXlsx(file.bytes, chosen);
      else r = previewPlain(decodePlain(file.bytes, chosen), chosen);
      setRows(r);
      setChecked(new Set(r.filter((x) => x.changed).map((x) => x.index)));
    } catch (e) {
      host.notify(`Không phân tích được: ${(e as Error).message}`, "error");
    } finally {
      setBusy(false);
    }
  }, [file, host, sampleText, source, text]);

  useEffect(() => {
    const t = setTimeout(() => void analyze(), file ? 0 : 300);
    return () => clearTimeout(t);
  }, [analyze, file]);

  const shown = useMemo(() => (onlyChanged ? rows.filter((r) => r.changed) : rows).slice(0, MAX_ROWS), [rows, onlyChanged]);
  const suspiciousCount = rows.filter((r) => r.changed && r.suspicious.length).length;
  const changedCount = rows.filter((r) => r.changed).length;

  useEffect(() => {
    if (!active) return;
    if (!enc) host.setStatus(detection ? `${ENC_LABEL[detection.encoding]} · không cần chuyển` : "Sẵn sàng");
    else host.setStatus(`${ENC_LABEL[enc]} → Unicode · ${changedCount} dòng · ${suspiciousCount} dòng cần kiểm tra lại`);
  }, [active, changedCount, detection, enc, host, suspiciousCount]);

  const pick = async (f: File) => {
    const kind = kindOf(f.name);
    if (!kind) {
      host.notify("Chỉ hỗ trợ .txt, .docx, .xlsx, .csv, .md, .html", "warning");
      return;
    }
    if (f.size > 100 * 1024 * 1024) {
      host.notify("Tệp quá lớn (giới hạn 100 MB).", "warning");
      return;
    }
    setFile({ name: f.name, kind, bytes: new Uint8Array(await f.arrayBuffer()) });
  };

  const build = async (): Promise<{ bytes: Uint8Array; format: "docx" | "xlsx" | "md" | "html" | "csv" | "txt" | null; name: string; text?: string }> => {
    if (!enc) throw new Error("no encoding");
    const include = (i: number) => checked.has(i);
    if (!file) {
      const out = text
        .split(/\r?\n/)
        .map((line, i) => (include(i) ? convertLegacy(line, enc) : line))
        .join("\n");
      return { bytes: new TextEncoder().encode(out), format: "md", name: "van-ban-unicode.md", text: out };
    }
    const name = `${stem(file.name)}-unicode.${file.kind}`;
    if (file.kind === "docx") return { bytes: await convertDocxText(file.bytes, enc, { include }), format: "docx", name };
    if (file.kind === "xlsx") return { bytes: await convertXlsxText(file.bytes, enc, { include }), format: "xlsx", name };
    const bytes = convertPlain(file.bytes, enc, { include, bom: file.kind === "csv", html: file.kind === "html" });
    return { bytes, format: file.kind, name, text: new TextDecoder().decode(bytes) };
  };

  const saveCopy = async () => {
    try {
      const out = await build();
      if (!out.format) {
        if (out.text !== undefined) {
          await navigator.clipboard.writeText(out.text.replace(/^﻿/, ""));
          host.notify("Tệp .txt chưa lưu trực tiếp được trong bản này — đã sao chép kết quả vào bộ nhớ tạm.", "info");
        }
        return;
      }
      await host.saveOutput(out.format, out.bytes, out.name);
    } catch (e) {
      host.notify(`Không tạo được bản sao: ${(e as Error).message}`, "error");
    }
  };

  const openInEditor = async () => {
    const out = await build();
    // CSV mở trong Bảng tính (qua trình nhập CSV); .txt mở như ghi chú Markdown.
    const fmt = out.format === "docx" || out.format === "xlsx" || out.format === "html" || out.format === "csv" ? out.format : "md";
    await host.openDocument(fmt, out.bytes, out.name.replace(/\.txt$/, ".md"));
  };

  const copyResult = async () => {
    const out = await build();
    const t = out.text ?? rows.filter((r) => checked.has(r.index)).map((r) => r.after).join("\n");
    await navigator.clipboard.writeText(t.replace(/^﻿/, ""));
    host.notify("Đã sao chép kết quả.", "success");
  };

  const toggleAll = (on: boolean) => setChecked(on ? new Set(rows.filter((r) => r.changed).map((r) => r.index)) : new Set());
  const reset = () => {
    setFile(null);
    setText("");
    setRows([]);
    setDetection(null);
    setEnc(null);
  };

  return (
    <div className="vt-panel">
      <p className="vt-lead">Chuyển đổi và sửa lỗi văn bản tiếng Việt từ các bảng mã cũ (TCVN3, VNI, VIQR) sang Unicode.</p>
      <div className="vt-controls">
        <label className="vt-field">
          <span>Bảng mã nguồn:</span>
          <select className="tk-select" value={source} onChange={(e) => setSource(e.target.value as Source)}>
            <option value="auto">Tự nhận diện</option>
            <option value="tcvn3">TCVN3 (ABC)</option>
            <option value="vni">VNI</option>
            <option value="viqr">VIQR</option>
            <option value="nfd">Unicode tổ hợp</option>
          </select>
        </label>
        <Button icon="doc" onClick={() => fileInput.current?.click()}>
          Chọn tệp…
        </Button>
        <input
          ref={fileInput}
          type="file"
          hidden
          accept=".txt,.docx,.xlsx,.csv,.md,.markdown,.html,.htm"
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) void pick(f);
            e.target.value = "";
          }}
        />
        {file && (
          <span className="vt-file">
            {file.name} ({Math.max(1, Math.round(file.bytes.byteLength / 1024))} KB)
            <button type="button" className="tk-tool" aria-label="Bỏ tệp" onClick={() => setFile(null)}>
              <Icon name="close" size={14} />
            </button>
          </span>
        )}
        <span className="vt-spacer" />
        <Button icon="rotate" onClick={() => void analyze()} disabled={busy}>
          Phân tích lại
        </Button>
      </div>
      {!file && (
        <textarea
          className="vt-input"
          aria-label="Dán văn bản cần chuyển"
          placeholder="Dán văn bản bị lỗi phông vào đây (ví dụ: “C«ng ty Cæ phÇn” hoặc “Vieät Nam”)… hoặc bấm Chọn tệp."
          value={text}
          onChange={(e) => setText(e.target.value)}
          spellCheck={false}
        />
      )}
      {detection && (
        <div className="vt-detect" role="status">
          <Icon name="info" size={16} />
          <span>
            Nhận diện: <b>{ENC_LABEL[detection.encoding]}</b> · độ tin cậy {Math.round(detection.confidence * 100)}% — {detection.evidence}
            {source !== "auto" && detection.encoding !== source && detection.encoding !== "unicode" && <> Bạn đang chọn thủ công {ENC_LABEL[source]}.</>}
          </span>
        </div>
      )}
      {detection && !enc && (
        <Banner kind="info">Văn bản đã ở dạng Unicode hoặc không có dấu — không cần chuyển. Nếu vẫn thấy lỗi, hãy chọn bảng mã nguồn thủ công.</Banner>
      )}
      {enc && (
        <>
          <div className="vt-tablebar">
            <label className="vt-check">
              <input type="checkbox" checked={onlyChanged} onChange={(e) => setOnlyChanged(e.target.checked)} /> Chỉ hiện dòng có thay đổi
            </label>
            {rows.length > MAX_ROWS && <span className="vt-muted">Hiển thị {MAX_ROWS} dòng đầu; mọi dòng được chọn vẫn được chuyển.</span>}
          </div>
          <div className="vt-table" role="table" aria-label="Xem trước trước/sau">
            <div className="vt-tr vt-th" role="row">
              <span role="columnheader">
                <input type="checkbox" aria-label="Chọn tất cả" checked={changedCount > 0 && checked.size >= changedCount} onChange={(e) => toggleAll(e.target.checked)} />
              </span>
              <span role="columnheader">#</span>
              <span role="columnheader">Trước (bảng mã gốc: {ENC_LABEL[enc]})</span>
              <span role="columnheader">Sau (Unicode)</span>
            </div>
            {!shown.length && <div className="vt-empty">Không có dòng nào thay đổi.</div>}
            {shown.map((r, i) => {
              const warn = r.changed && r.suspicious.length > 0;
              return (
                <div key={r.index} className={`vt-tr ${warn ? "is-warn" : ""}`} role="row">
                  <span role="cell">
                    <input
                      type="checkbox"
                      aria-label={`Chọn dòng ${i + 1}`}
                      checked={checked.has(r.index)}
                      disabled={!r.changed}
                      onChange={(e) =>
                        setChecked((s) => {
                          const n = new Set(s);
                          if (e.target.checked) n.add(r.index);
                          else n.delete(r.index);
                          return n;
                        })
                      }
                    />
                  </span>
                  <span role="cell" className="vt-num">
                    {i + 1}
                  </span>
                  <span role="cell" className="vt-before">
                    {r.before}
                  </span>
                  <span role="cell" className="vt-after">
                    {warn && <Icon name="warning" size={15} />}
                    <span>
                      <Marked text={r.after} />
                      {warn && <em className="vt-warn-note"> (Cần kiểm tra lại)</em>}
                    </span>
                  </span>
                </div>
              );
            })}
          </div>
          <div className="vt-foot">
            <span>
              Đã chọn: {checked.size}/{changedCount} dòng <span className="vt-sep">|</span> {suspiciousCount ? `Có ${suspiciousCount} dòng cần kiểm tra lại.` : "Không có dòng nào cần kiểm tra lại."}
            </span>
            <span className="vt-spacer" />
            <Button onClick={reset}>Hủy</Button>
            <Button icon="copyDoc" onClick={() => void copyResult()} disabled={!checked.size}>
              Sao chép kết quả
            </Button>
            {(!file || file.kind !== "csv") && (
              <Button icon="export" onClick={() => void openInEditor()} disabled={!checked.size}>
                Mở trong trình biên tập
              </Button>
            )}
            <Button variant="primary" icon="save" onClick={() => void saveCopy()} disabled={!checked.size}>
              Lưu bản sao
            </Button>
          </div>
        </>
      )}
    </div>
  );
}

/** Phông có trên máy? Đo độ rộng so với phông dự phòng (queryLocalFonts không khả dụng trong trang sandbox). */
function fontAvailable(name: string): boolean | null {
  try {
    const c = document.createElement("canvas").getContext("2d");
    if (!c) return null;
    const sample = "mmmmmmmmmmlliWW@#ỳẫ";
    const widths = (fallback: string) => {
      c.font = `72px ${fallback}`;
      const base = c.measureText(sample).width;
      c.font = `72px "${name.replace(/"/g, "")}", ${fallback}`;
      return [base, c.measureText(sample).width];
    };
    const [m0, m1] = widths("monospace");
    const [s0, s1] = widths("serif");
    return m0 !== m1 || s0 !== s1;
  } catch {
    return null;
  }
}

const KIND_LABEL: Record<FontInfo["kind"], string> = {
  unicode: "Unicode",
  tcvn3: "Bảng mã cũ · TCVN3",
  vni: "Bảng mã cũ · VNI",
  "legacy-other": "Bảng mã cũ khác",
  symbol: "Ký hiệu",
};

function FontsPanel({ host, active }: ToolProps) {
  const [file, setFile] = useState<{ name: string; bytes: Uint8Array } | null>(null);
  const [fonts, setFonts] = useState<(FontInfo & { available: boolean | null })[]>([]);
  const [busy, setBusy] = useState(false);
  const input = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!file) return;
    let alive = true;
    void fontsUsed(file.bytes).then(
      (list) => alive && setFonts(list.map((f) => ({ ...f, available: fontAvailable(f.name) }))),
      () => host.notify("Không đọc được tệp DOCX.", "error"),
    );
    return () => {
      alive = false;
    };
  }, [file, host]);

  const legacy = fonts.filter((f) => f.kind === "tcvn3" || f.kind === "vni");
  const missing = fonts.filter((f) => f.available === false && f.count > 0);
  useEffect(() => {
    if (active) host.setStatus(file ? `${fonts.length} phông · ${legacy.length} phông bảng mã cũ · ${missing.length} phông thiếu trên máy` : "Chọn tệp DOCX để kiểm tra phông");
  }, [active, file, fonts.length, host, legacy.length, missing.length]);

  const convertAll = async () => {
    if (!file) return;
    setBusy(true);
    try {
      let bytes = file.bytes;
      if (legacy.some((f) => f.kind === "tcvn3")) bytes = await convertDocxText(bytes, "tcvn3", { scope: "auto" });
      if (legacy.some((f) => f.kind === "vni")) bytes = await convertDocxText(bytes, "vni", { scope: "auto" });
      await host.saveOutput("docx", bytes, `${stem(file.name)}-unicode.docx`);
    } catch (e) {
      host.notify(`Không chuyển được: ${(e as Error).message}`, "error");
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="vt-panel">
      <p className="vt-lead">Kiểm tra tài liệu Word dùng phông nào, phông nào thuộc bảng mã cũ và phông nào chưa có trên máy.</p>
      <div className="vt-controls">
        <Button icon="doc" onClick={() => input.current?.click()}>
          Chọn tệp DOCX…
        </Button>
        <input
          ref={input}
          type="file"
          hidden
          accept=".docx"
          onChange={async (e) => {
            const f = e.target.files?.[0];
            e.target.value = "";
            if (f) setFile({ name: f.name, bytes: new Uint8Array(await f.arrayBuffer()) });
          }}
        />
        {file && <span className="vt-file">{file.name}</span>}
      </div>
      {file && (
        <>
          {legacy.length > 0 && (
            <Banner kind="warning">
              Tài liệu dùng {legacy.length} phông bảng mã cũ. Chữ trong các phông này sẽ hiển thị sai trên máy không cài phông đó. Hãy chuyển sang Unicode — ứng dụng đổi chữ và phông cho đúng từng đoạn, trên bản sao.
            </Banner>
          )}
          <div className="vt-table vt-fonts" role="table" aria-label="Phông trong tài liệu">
            <div className="vt-tr vt-th" role="row">
              <span role="columnheader">Phông</span>
              <span role="columnheader">Loại</span>
              <span role="columnheader">Trên máy</span>
              <span role="columnheader">Đề xuất</span>
              <span role="columnheader">Số lần dùng</span>
            </div>
            {!fonts.length && <div className="vt-empty">Không tìm thấy khai báo phông.</div>}
            {fonts.map((f) => (
              <div key={f.name} className={`vt-tr ${f.kind === "tcvn3" || f.kind === "vni" || f.kind === "legacy-other" ? "is-warn" : ""}`} role="row">
                <span role="cell" style={{ fontFamily: `"${f.name}", serif` }}>
                  {f.name}
                  {classifyFont(f.name).uppercase && <em className="vt-muted"> (họ H — chữ HOA)</em>}
                </span>
                <span role="cell">{KIND_LABEL[f.kind]}</span>
                <span role="cell">{f.available === null ? "Không rõ" : f.available ? "Có" : <b className="vt-missing">Thiếu</b>}</span>
                <span role="cell">{f.suggestion ?? "—"}</span>
                <span role="cell" className="vt-num">
                  {f.count}
                </span>
              </div>
            ))}
          </div>
          <div className="vt-foot">
            <span>{legacy.length ? `${legacy.length} phông cần chuyển.` : "Không có phông bảng mã cũ."}</span>
            <span className="vt-spacer" />
            <Button variant="primary" icon="save" disabled={!legacy.length || busy} onClick={() => void convertAll()}>
              Chuyển chữ, thay phông và lưu bản sao
            </Button>
          </div>
        </>
      )}
    </div>
  );
}
