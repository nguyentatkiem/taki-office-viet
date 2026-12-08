#!/usr/bin/env node
// E2E PPT · Hoạt ảnh đối tượng trên ứng dụng thật: mở tệp hư cấu có sẵn đường chuyển động (không hỗ trợ → chỉ xem)
// → thêm Mờ dần / Bay vào (sau hiệu ứng trước, từ trái) / Quét thoát → ngăn hoạt ảnh → trình chiếu chạy từng bước,
// chế độ người thuyết trình → lưu → đọc lại XML, python-pptx và LibreOffice (ODP có anim:par) → mở lại giữ nguyên.
// Chạy: npm run build:all && xvfb-run -a node tests/e2e/ppt-anim.mjs
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

process.env.TAKI_E2E_GRANT_ALL ??= "1";

const require = createRequire(import.meta.url);
const { _electron: electron } = require("playwright");
const JSZip = require("jszip");
const PptxGenJS = require("pptxgenjs");
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const shots = path.join(root, "tests/e2e/.tmp/ppt-anim");
mkdirSync(shots, { recursive: true });
const work = mkdtempSync(path.join(os.tmpdir(), "taki-ppt-anim-"));
let failed = 0;
const check = (name, cond, extra = "") => {
  console.log(`${cond ? "PASS" : "FAIL"}  ${name}${extra ? " — " + extra : ""}`);
  if (!cond) failed++;
};
const has = (cmd, args) => {
  try {
    execFileSync(cmd, args, { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
};
const SOFFICE = has("soffice", ["--version"]);
const PYPPTX = has("python3", ["-c", "import pptx"]);

// ---- tệp mẫu hư cấu: 3 khung chữ; "Ghi chú" có đường chuyển động (PowerPoint) ----
const file = path.join(work, "Giới thiệu sản phẩm.pptx");
{
  const Ctor = PptxGenJS.default ?? PptxGenJS;
  const p = new Ctor();
  p.layout = "LAYOUT_WIDE";
  const s = p.addSlide();
  s.addText("Tiêu đề hoạt ảnh", { x: 1, y: 0.6, w: 8, h: 1, fontSize: 32, fill: { color: "DDEBF7" } });
  s.addText("Nội dung chính", { x: 1, y: 2.2, w: 5, h: 1.2, fontSize: 20, fill: { color: "FCE4D6" } });
  s.addText("Ghi chú cuối", { x: 1, y: 4.2, w: 4, h: 0.8, fontSize: 16, fill: { color: "E2EFDA" } });
  p.addSlide().addText("Slide hai", { x: 1, y: 1, w: 6, h: 1, fontSize: 28 });
  const zip = await JSZip.loadAsync(await p.write({ outputType: "nodebuffer" }));
  const sp = "ppt/slides/slide1.xml";
  let xml = await zip.file(sp).async("string");
  const ids = [...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => m[1]);
  const note = ids[ids.length - 1];
  const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="0" presetClass="path" presetSubtype="0" accel="50000" decel="50000" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:animMotion origin="layout" path="M 0 0 L 0.2 0 E" pathEditMode="relative" ptsTypes=""><p:cBhvr><p:cTn id="6" dur="2000" fill="hold"/><p:tgtEl><p:spTgt spid="${note}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion></p:childTnLst><p:subTnLst><p:audio><p:cMediaNode vol="80000"><p:cTn id="7" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn><p:tgtEl><p:sndTgt r:embed="rIdTakiSnd" name="chuong"/></p:tgtEl></p:cMediaNode></p:audio></p:subTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
  xml = xml.replace(/(<\/p:clrMapOvr>|<\/p:cSld>)(?![\s\S]*(<\/p:clrMapOvr>|<\/p:cSld>))/, `$1${timing}`);
  zip.file(sp, xml);
  // Âm thanh nhúng của đường chuyển động (WAV hư cấu: 0,1 s im lặng) — phát khi trình chiếu và khi xem trước.
  const rate = 8000, n = 800;
  const wav = Buffer.alloc(44 + n);
  wav.write("RIFF", 0); wav.writeUInt32LE(36 + n, 4); wav.write("WAVEfmt ", 8); wav.writeUInt32LE(16, 16); wav.writeUInt16LE(1, 20); wav.writeUInt16LE(1, 22);
  wav.writeUInt32LE(rate, 24); wav.writeUInt32LE(rate, 28); wav.writeUInt16LE(1, 32); wav.writeUInt16LE(8, 34); wav.write("data", 36); wav.writeUInt32LE(n, 40); wav.fill(128, 44);
  zip.file("ppt/media/chuong.wav", wav);
  const relsPath = "ppt/slides/_rels/slide1.xml.rels";
  zip.file(relsPath, (await zip.file(relsPath).async("string")).replace("</Relationships>", '<Relationship Id="rIdTakiSnd" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio" Target="../media/chuong.wav"/></Relationships>'));
  const ct = await zip.file("[Content_Types].xml").async("string");
  if (!/Extension="wav"/.test(ct)) zip.file("[Content_Types].xml", ct.replace("<Default ", '<Default Extension="wav" ContentType="audio/wav"/><Default '));
  writeFileSync(file, await zip.generateAsync({ type: "nodebuffer" }));
}

const env = { ...process.env, TAKI_USER_DATA: path.join(work, "ud"), TAKI_MULTI_INSTANCE: "1", TAKI_E2E_SAVE_DIR: path.join(work, "out") };
const app = await electron.launch({ executablePath: require("electron"), args: [root, "--no-sandbox", "--use-mock-keychain"], env });
const page = await app.firstWindow();
const errors = [];
page.on("pageerror", (e) => errors.push(e.message));
page.on("console", (m) => m.type() === "error" && errors.push(m.text()));
await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setContentSize(1440, 900));
const send = (ev) => app.evaluate(({ BrowserWindow }, e) => BrowserWindow.getAllWindows()[0].webContents.send("taki:event", e), ev);
const menu = (c) => send({ type: "menu", command: c });
const view = () => page.locator("section.sh-view:not([hidden])");
const dirty = async () => (await page.locator(".sh-tab.is-active .sh-dirty").count()) === 1;
const shape = (text) => view().locator(".ps-stage .ps-shape", { hasText: text }).first();
const pane = () => view().locator('aside[aria-label="Ngăn hoạt ảnh"]');
const presentShape = (text) => page.locator(".ps-present .ps-single [data-shape]", { hasText: text }).first();
const visible = async (text) => (await presentShape(text).evaluate((el) => getComputedStyle(el).visibility)) !== "hidden";
const step = async (name, fn) => {
  try {
    await fn();
  } catch (e) {
    check(name, false, String(e.message).split("\n")[0]);
    await page.screenshot({ path: path.join(shots, `loi-${name.replace(/\W+/g, "_")}.png`) }).catch(() => undefined);
  }
};
const save = async () => {
  await menu("save");
  await page.waitForTimeout(400);
  const goOn = page.locator(".tk-modal button", { hasText: "Vẫn lưu" });
  if (await goOn.count()) await goOn.click();
  await page.waitForTimeout(1500);
};

await page.waitForSelector(".hm-cards", { timeout: 30000 });
await send({ type: "open-paths", paths: [file] });
await view().locator(".ps-stage .ps-slide").first().waitFor({ timeout: 30000 });

await step("Mở tệp: hiệu ứng có sẵn hiện trong ngăn hoạt ảnh (chỉ xem)", async () => {
  check("Mở tệp không đánh dấu thay đổi", !(await dirty()));
  await view().locator(".ps-tab", { hasText: "Hoạt ảnh" }).click();
  await view().locator(".ps-ribbon button", { hasText: "Ngăn hoạt ảnh" }).click();
  await pane().waitFor({ timeout: 5000 });
  const items = pane().locator(".ps-anim-item");
  check("Ngăn có 1 hiệu ứng", (await items.count()) === 1);
  check("Đường chuyển động: chỉ xem", (await items.first().getAttribute("class")).includes("is-raw") && (await items.first().innerText()).includes("Đường chuyển động"));
});

await step("Thêm hiệu ứng: Mờ dần, Bay vào (sau, từ trái, 1 giây), Quét thoát", async () => {
  await shape("Tiêu đề hoạt ảnh").click({ force: true });
  await view().getByRole("button", { name: "Vào: Mờ dần" }).click();
  await shape("Nội dung chính").click({ force: true });
  await view().getByRole("button", { name: "Vào: Bay vào" }).click();
  const ed = pane().getByRole("group", { name: "Tùy chọn hiệu ứng" });
  await ed.getByLabel("Bắt đầu hiệu ứng").selectOption("after");
  await ed.getByLabel("Hướng hiệu ứng").selectOption("l");
  await ed.getByLabel("Thời lượng hiệu ứng (giây)").fill("1");
  await shape("Tiêu đề hoạt ảnh").click({ force: true });
  await view().getByRole("button", { name: "Thoát: Quét" }).click();
  await ed.getByLabel("Hướng hiệu ứng").selectOption("t");
  const items = pane().locator(".ps-anim-item");
  check("Ngăn có 4 hiệu ứng theo thứ tự", (await items.count()) === 4);
  const texts = await items.allInnerTexts();
  check("Thứ tự và nhãn đúng", texts[1].includes("Vào: Mờ dần") && texts[2].includes("Vào: Bay vào (từ trái)") && texts[2].includes("Sau") && texts[3].includes("Thoát: Quét (từ trên)"), JSON.stringify(texts));
  check("Có thay đổi", await dirty());
  await page.screenshot({ path: path.join(shots, "ngan-hoat-anh.png") });
  // Hoàn tác/làm lại một bước.
  await menu("undo");
  await page.waitForTimeout(150);
  check("Hoàn tác bỏ đổi hướng Quét", (await items.last().innerText()).includes("(từ dưới)"));
  await menu("redo");
  await page.waitForTimeout(150);
});

await step("Trình chiếu: chạy hiệu ứng từng bước bấm", async () => {
  await view().locator(".ps-tab", { hasText: "Trình chiếu" }).click();
  await view().locator(".ps-ribbon button", { hasText: "Từ đầu" }).click();
  await page.locator(".ps-present").waitFor({ timeout: 5000 });
  await page.waitForTimeout(800);
  check("Ban đầu: tiêu đề và nội dung ẩn, ghi chú hiện", !(await visible("Tiêu đề hoạt ảnh")) && !(await visible("Nội dung chính")) && (await visible("Ghi chú cuối")));
  await page.keyboard.press("ArrowRight"); // bước 1: đường chuyển động (giữ nguyên, không chạy)
  await page.waitForTimeout(200);
  check("Bước 1: tiêu đề vẫn ẩn", !(await visible("Tiêu đề hoạt ảnh")));
  await page.keyboard.press("ArrowRight"); // bước 2: mờ dần + bay vào sau đó
  await page.waitForTimeout(100);
  const running = await presentShape("Tiêu đề hoạt ảnh").evaluate((el) => el.getAnimations().length);
  check("Bước 2: tiêu đề hiện và đang chạy hiệu ứng", (await visible("Tiêu đề hoạt ảnh")) && running > 0, `animations=${running}`);
  const flyDelay = await presentShape("Nội dung chính").evaluate((el) => el.getAnimations()[0]?.effect?.getTiming().delay ?? -1);
  check("Bay vào bắt đầu sau Mờ dần (trễ 500 ms)", flyDelay === 500, String(flyDelay));
  await page.screenshot({ path: path.join(shots, "trinh-chieu-buoc-2.png") });
  await page.waitForTimeout(1800);
  await page.keyboard.press("ArrowRight"); // bước 3: quét thoát
  await page.waitForTimeout(900);
  const clip = await presentShape("Tiêu đề hoạt ảnh").evaluate((el) => getComputedStyle(el).clipPath);
  check("Bước 3: tiêu đề quét thoát (bị cắt hết)", clip.includes("100%"), clip);
  await page.keyboard.press("ArrowRight"); // sang slide 2
  await page.waitForTimeout(400);
  check("Hết hiệu ứng → sang slide 2", (await page.locator(".ps-present-pill").innerText()).includes("2 / 2"));
  await page.keyboard.press("ArrowLeft"); // về slide 1, trạng thái cuối
  await page.waitForTimeout(400);
  check("Lùi về slide 1 ở trạng thái cuối (tiêu đề đã thoát, nội dung hiện)", !(await visible("Tiêu đề hoạt ảnh")) && (await visible("Nội dung chính")));
  await page.keyboard.press("ArrowLeft"); // bỏ bước 3
  await page.waitForTimeout(200);
  check("Lùi một bước: tiêu đề hiện lại", await visible("Tiêu đề hoạt ảnh"));
  await page.keyboard.press("p");
  await page.waitForTimeout(300);
  const labels = await page.locator(".ps-presenter-label").allTextContents();
  check("Người thuyết trình: hiện bước hoạt ảnh và xem trước bước kế", labels.some((l) => l.includes("hoạt ảnh 2/3")) && labels.some((l) => l.includes("Bước hoạt ảnh kế tiếp (3/3)")), JSON.stringify(labels));
  await page.screenshot({ path: path.join(shots, "nguoi-thuyet-trinh.png") });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(400);
});

await step("Lưu → XML, python-pptx, LibreOffice", async () => {
  await save();
  check("Lưu xong", !(await dirty()));
  const xml = await (await JSZip.loadAsync(readFileSync(file))).file("ppt/slides/slide1.xml").async("string");
  check("Giữ nguyên đường chuyển động", xml.includes('path="M 0 0 L 0.2 0 E"'));
  check("Mờ dần (presetID 10, vào, khi bấm)", /presetID="10" presetClass="entr"[^>]*nodeType="clickEffect"/.test(xml));
  check("Bay vào từ trái (presetID 2, subtype 8, sau hiệu ứng trước, 1000 ms)", /presetID="2" presetClass="entr" presetSubtype="8"[^>]*nodeType="afterEffect"/.test(xml) && xml.includes('dur="1000"'));
  check("Quét thoát từ trên (presetID 22, subtype 1)", /presetID="22" presetClass="exit" presetSubtype="1"/.test(xml) && xml.includes('filter="wipe(down)"'));
  const ids = [...xml.matchAll(/<p:cTn id="(\d+)"/g)].map((m) => m[1]);
  check("id cTn duy nhất", new Set(ids).size === ids.length);
  if (PYPPTX) check("python-pptx mở được", execFileSync("python3", ["-c", "import sys; from pptx import Presentation; print(len(Presentation(sys.argv[1]).slides))", file]).toString().trim() === "2");
  if (SOFFICE) {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-anim-lo-"));
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/p`, "--convert-to", "odp", "--outdir", dir, file], { stdio: "ignore", timeout: 120000 });
    const content = await (await JSZip.loadAsync(readFileSync(path.join(dir, "Giới thiệu sản phẩm.odp")))).file("content.xml").async("string");
    check("LibreOffice: Mờ dần, Bay vào từ trái, Quét thoát", content.includes('preset-id="ooo-entrance-fade-in"') && /preset-id="ooo-entrance-fly-in" presentation:preset-sub-type="from-left"/.test(content) && content.includes('preset-id="ooo-exit-wipe"'));
    check("LibreOffice: Bay vào chạy sau hiệu ứng trước", content.includes('presentation:node-type="after-previous"'));
  }
});

await step("Mở lại: hiệu ứng giữ nguyên, sửa được", async () => {
  await menu("close-tab");
  await page.waitForTimeout(800);
  await send({ type: "open-paths", paths: [file] });
  await view().locator(".ps-stage .ps-slide").first().waitFor({ timeout: 30000 });
  await view().locator(".ps-tab", { hasText: "Hoạt ảnh" }).click();
  if (!(await pane().count())) await view().locator(".ps-ribbon button", { hasText: "Ngăn hoạt ảnh" }).click();
  const texts = await pane().locator(".ps-anim-item").allInnerTexts();
  check("Mở lại: 4 hiệu ứng, đúng nhãn", texts.length === 4 && texts[2].includes("Bay vào (từ trái)") && texts[3].includes("Thoát: Quét (từ trên)"), JSON.stringify(texts));
  check("Mở lại không đánh dấu thay đổi", !(await dirty()));
  await pane().locator(".ps-anim-item").nth(1).click();
  await pane().getByLabel("Độ trễ hiệu ứng (giây)").fill("0.5");
  await page.waitForTimeout(150);
  check("Sửa độ trễ đánh dấu thay đổi", await dirty());
});

await step("Xem trước trên vùng soạn; kích hoạt khi bấm vào hình; đường chuyển động/xoay khi trình chiếu", async () => {
  // Xem trước: chạy hiệu ứng ngay trên vùng soạn rồi trả lại trạng thái soạn.
  await view().locator(".ps-ribbon button", { hasText: "Xem trước" }).click();
  await page.waitForTimeout(400);
  const during = await view().locator(".ps-stage").evaluate((el) => [el.hasAttribute("data-anim-scope"), document.getAnimations().length]);
  check("Xem trước: vùng soạn chạy hiệu ứng", during[0] === true && during[1] > 0, JSON.stringify(during));
  await page.waitForFunction(() => !document.querySelector("section.sh-view:not([hidden]) .ps-stage[data-anim-scope]"), null, { timeout: 20000 });
  check("Xem trước xong: trả lại trạng thái soạn", await shape("Tiêu đề hoạt ảnh").isVisible());
  // Thêm Xoay tròn cho "Ghi chú cuối", kích hoạt khi bấm vào chính nó (hình duy nhất hiện lúc đầu — hình đang ẩn không bấm được, như PowerPoint).
  await shape("Ghi chú cuối").click({ force: true });
  await view().getByRole("button", { name: "Nhấn mạnh: Xoay tròn" }).click();
  const ed = pane().getByRole("group", { name: "Tùy chọn hiệu ứng" });
  await ed.getByLabel("Bắt đầu hiệu ứng").selectOption("shape");
  const opts = await ed.getByLabel("Hình kích hoạt").locator("option").evaluateAll((os) => os.map((o) => [o.value, o.textContent]));
  // Tên hình do PowerPoint/PptxGenJS đặt: chọn theo mã hình.
  const target = await shape("Ghi chú cuối").locator("[data-shape]").first().getAttribute("data-shape");
  if (target) await ed.getByLabel("Hình kích hoạt").selectOption(target);
  const last = await pane().locator(".ps-anim-item").last().innerText();
  check("Ngăn hoạt ảnh: hiệu ứng kích hoạt khi bấm vào hình", last.includes("Khi bấm vào") && last.includes("Xoay tròn"), last + " " + JSON.stringify(opts));
  // Trình chiếu từ đầu: bấm vào hình kích hoạt → xoay, không sang bước/slide khác.
  await view().locator(".ps-tab", { hasText: "Trình chiếu" }).click();
  await view().locator(".ps-ribbon button", { hasText: "Từ đầu" }).click();
  await page.locator(".ps-present").waitFor({ timeout: 5000 });
  await page.waitForTimeout(300);
  // Bước 1 (đường chuyển động của "Ghi chú cuối"): có hiệu ứng dời (translate).
  await page.keyboard.press("ArrowRight");
  await page.waitForTimeout(200);
  const motion = await presentShape("Ghi chú cuối").evaluate((el) => el.getAnimations().map((a) => JSON.stringify(a.effect.getKeyframes().at(-1))));
  check("Trình chiếu: đường chuyển động chạy (translate)", motion.some((k) => k.includes("translate")), JSON.stringify(motion));
  await page.waitForTimeout(2300);
  const held = await presentShape("Ghi chú cuối").evaluate((el) => getComputedStyle(el).translate);
  check("Đường chuyển động: giữ vị trí cuối", held !== "none" && held !== "0px", held);
  const pill = await page.locator(".ps-present-pill").innerText();
  await presentShape("Ghi chú cuối").click({ force: true });
  await page.waitForTimeout(150);
  const spin = await presentShape("Ghi chú cuối").evaluate((el) => el.getAnimations().map((a) => JSON.stringify(a.effect.getKeyframes().at(-1))));
  const dbg = await page.evaluate(() => document.getAnimations().map((a) => (a.effect.target?.getAttribute?.("data-shape") ?? a.effect.target?.className) + ":" + a.playState + ":" + JSON.stringify(a.effect.getKeyframes().at(-1))));
  check("Bấm vào hình kích hoạt: Xoay tròn chạy", spin.some((k) => k.includes("360deg")), JSON.stringify(spin) + " " + JSON.stringify(dbg));
  check("Bấm vào hình kích hoạt không sang bước/slide khác", (await page.locator(".ps-present-pill").innerText()) === pill);
  await page.keyboard.press("Escape");
  await page.waitForTimeout(400);
  await save();
  const xml = await (await JSZip.loadAsync(readFileSync(file))).file("ppt/slides/slide1.xml").async("string");
  check("Lưu: chuỗi tương tác onClick hình + p:animRot", /nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="\d+"\/>/.test(xml) && xml.includes('<p:animRot by="21600000">'));
  if (PYPPTX) check("python-pptx mở được (sau chuỗi tương tác)", execFileSync("python3", ["-c", "import sys; from pptx import Presentation; print(len(Presentation(sys.argv[1]).slides))", file]).toString().trim() === "2");
  if (SOFFICE) {
    const dir = mkdtempSync(path.join(os.tmpdir(), "taki-anim-lo-"));
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "odp", "--outdir", dir, file], { stdio: "ignore", timeout: 120000 });
    const content = await (await JSZip.loadAsync(readFileSync(path.join(dir, path.basename(file).replace(/pptx$/, "odp"))))).file("content.xml").async("string");
    check("LibreOffice: đọc được chuỗi tương tác (kích hoạt khi bấm hình) và xoay", /smil:begin="[^"]*\.click/.test(content) && content.includes("ooo-emphasis-spin"), (content.match(/smil:begin="[^"]*"/g) ?? []).join(" "));
  }
});

await step("Chạy chữ theo từ: ngăn hoạt ảnh, xem trước (kèm âm thanh nhúng), trình chiếu, lưu → python-pptx, mở lại", async () => {
  await view().locator(".ps-tab", { hasText: "Hoạt ảnh" }).click();
  if (!(await pane().count())) await view().locator(".ps-ribbon button", { hasText: "Ngăn hoạt ảnh" }).click();
  const items = pane().locator(".ps-anim-item");
  const idx = (await items.allInnerTexts()).findIndex((t) => t.includes("Bay vào"));
  await items.nth(idx).click();
  const ed = pane().getByRole("group", { name: "Tùy chọn hiệu ứng" });
  check("Ngăn hoạt ảnh: có lựa chọn Theo đoạn / Theo từ / Theo chữ cái", JSON.stringify(await ed.getByLabel("Chạy chữ").locator("option").allTextContents()) === JSON.stringify(["Theo đoạn", "Theo từ", "Theo chữ cái"]));
  await ed.getByLabel("Chạy chữ").selectOption("wd");
  await ed.getByLabel("Trễ giữa các phần tử (%)").fill("20");
  await ed.getByLabel("Thời lượng hiệu ứng (giây)").fill("1");
  await page.waitForTimeout(150);
  check("Nhãn hiệu ứng ghi “theo từ”", (await items.nth(idx).innerText()).includes("theo từ"));
  check("Đổi chạy chữ đánh dấu thay đổi", await dirty());
  check("Vùng soạn không tách chữ khi không xem trước", (await view().locator(".ps-stage [data-anim-u]").count()) === 0);
  // Xem trước: ghi lại lời gọi phát/dừng âm thanh (không cần thiết bị âm thanh dưới xvfb).
  await page.evaluate(() => {
    const P = HTMLMediaElement.prototype;
    window.__snd = { play: 0, pause: 0, blob: 0 };
    P.play = function () {
      window.__snd.play++;
      if (String(this.src).startsWith("blob:")) window.__snd.blob++;
      return Promise.resolve();
    };
    P.pause = function () {
      window.__snd.pause++;
    };
  });
  await view().locator(".ps-ribbon button", { hasText: "Xem trước" }).click();
  await page.waitForFunction(() => document.querySelectorAll("section.sh-view:not([hidden]) .ps-stage [data-anim-u]").length > 0, null, { timeout: 5000 });
  const units = await view().locator(".ps-stage [data-anim-u]").allTextContents();
  check("Xem trước: chữ của “Nội dung chính” tách theo từ", JSON.stringify(units) === JSON.stringify(["Nội", "dung", "chính"]), JSON.stringify(units));
  await page.waitForFunction(() => !document.querySelector("section.sh-view:not([hidden]) .ps-stage[data-anim-scope]"), null, { timeout: 20000 });
  const snd = await page.evaluate(() => window.__snd);
  check("Xem trước phát âm thanh nhúng của hiệu ứng (blob từ gói)", snd.play >= 1 && snd.blob >= 1, JSON.stringify(snd));
  check("Xem trước xong: dừng âm thanh", snd.pause >= 1, JSON.stringify(snd));
  check("Xem trước xong: bỏ tách chữ (mô hình không đổi)", (await view().locator(".ps-stage [data-anim-u]").count()) === 0);
  // Xem trước rồi đổi slide giữa chừng: dừng xem trước và âm thanh.
  await page.evaluate(() => (window.__snd = { play: 0, pause: 0, blob: 0 }));
  await view().locator(".ps-ribbon button", { hasText: "Xem trước" }).click();
  await page.waitForFunction(() => window.__snd.play > 0, null, { timeout: 5000 }).catch(() => undefined);
  await view().locator(".ps-thumbs li").nth(1).click();
  await page.waitForTimeout(300);
  const snd2 = await page.evaluate(() => window.__snd);
  check("Đổi slide khi đang xem trước: dừng âm thanh", snd2.play >= 1 && snd2.pause >= 1 && !(await view().locator(".ps-stage[data-anim-scope]").count()), JSON.stringify(snd2));
  await view().locator(".ps-thumbs li").first().click();
  // Trình chiếu: bước 2 = Mờ dần tiêu đề (500 ms), sau đó Bay vào theo từ (độ trễ 0,5 s đặt ở bước trước; 1 s, trễ 20 % = 200 ms giữa các từ).
  await view().locator(".ps-tab", { hasText: "Trình chiếu" }).click();
  await view().locator(".ps-ribbon button", { hasText: "Từ đầu" }).click();
  await page.locator(".ps-present").waitFor({ timeout: 5000 });
  await page.waitForTimeout(300);
  await page.keyboard.press("ArrowRight");
  await page.waitForTimeout(200);
  await page.keyboard.press("ArrowRight");
  await page.waitForTimeout(100);
  const timing = await page.locator(".ps-present .ps-single [data-anim-u]").evaluateAll((els) => els.map((e) => [e.textContent, e.getAnimations()[0]?.effect?.getTiming().delay ?? -1]));
  check("Trình chiếu: Bay vào chạy từng từ, lệch nhau 200 ms, sau Mờ dần + độ trễ (1000 ms)", JSON.stringify(timing) === JSON.stringify([["Nội", 1000], ["dung", 1200], ["chính", 1400]]), JSON.stringify(timing));
  await page.screenshot({ path: path.join(shots, "chay-chu-theo-tu.png") });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(400);
  await save();
  const xml = await (await JSZip.loadAsync(readFileSync(file))).file("ppt/slides/slide1.xml").async("string");
  check("Lưu: p:iterate type=wd, tmPct 20000 đúng chỗ", /presetID="2" presetClass="entr"[^>]*><p:stCondLst><p:cond delay="\d+"\/><\/p:stCondLst><p:iterate type="wd"><p:tmPct val="20000"\/><\/p:iterate><p:childTnLst>/.test(xml));
  check("Lưu: giữ âm thanh nhúng của đường chuyển động", xml.includes('r:embed="rIdTakiSnd"'));
  if (PYPPTX) {
    const py = `
import sys, json
from pptx import Presentation
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
s = Presentation(sys.argv[1]).slides[0]
print(json.dumps([[i.get("type"), [c.get("val") for c in i]] for i in s._element.iter(P + "iterate")]))
`;
    const its = execFileSync("python3", ["-I", "-c", py, file]).toString().trim();
    check("python-pptx (-I): đọc được p:iterate theo từ 20 %", JSON.stringify(JSON.parse(its)) === JSON.stringify([["wd", ["20000"]]]), its);
  }
  await menu("close-tab");
  await page.waitForTimeout(800);
  await send({ type: "open-paths", paths: [file] });
  await view().locator(".ps-stage .ps-slide").first().waitFor({ timeout: 30000 });
  await view().locator(".ps-tab", { hasText: "Hoạt ảnh" }).click();
  if (!(await pane().count())) await view().locator(".ps-ribbon button", { hasText: "Ngăn hoạt ảnh" }).click();
  const again = await pane().locator(".ps-anim-item").allInnerTexts();
  check("Mở lại: hiệu ứng vẫn chạy theo từ", again.some((t) => t.includes("Bay vào") && t.includes("theo từ")), JSON.stringify(again));
  check("Mở lại không đánh dấu thay đổi", !(await dirty()));
});

// CSP của giao diện (apps/shell/src/renderer/index.html) chưa có media-src → Chromium chặn nạp âm thanh blob: của gói.
// Báo thành một kiểm tra riêng (nêu đúng nguyên nhân) thay vì lẫn vào lỗi JavaScript chung.
const cspMedia = errors.filter((e) => /Refused to load media from 'blob:/.test(e));
check("Âm thanh hiệu ứng nạp được (CSP cho phép media blob:)", cspMedia.length === 0, cspMedia.length ? `${cspMedia.length} lần bị CSP chặn — cần media-src 'self' blob: trong apps/shell/src/renderer/index.html` : "");
const otherErrors = errors.filter((e) => !cspMedia.includes(e));
check("Không có lỗi JavaScript", otherErrors.length === 0, otherErrors.join(" | "));
await Promise.race([app.close(), new Promise((r) => setTimeout(r, 5000))]);
try {
  app.process().kill("SIGKILL");
} catch {
  /* đã thoát */
}
console.log(failed ? `\n${failed} kiểm tra THẤT BẠI` : "\nE2E hoạt ảnh PowerPoint đạt");
process.exit(failed ? 1 : 0);
