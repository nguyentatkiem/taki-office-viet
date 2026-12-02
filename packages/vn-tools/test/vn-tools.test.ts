import { describe, expect, it } from "vitest";
import { applySchema, decodeText, detectDelimiter, parseCsv, suggestSchema, toCsv } from "../src/csv";
import { formatVND, isAmbiguousDate, isAmbiguousNumber, parseDate, parseNumber } from "../src/numbers";
import { foldForSearch, safeFileName, vnFindAll, vnIncludes } from "../src/text";

describe("tìm kiếm tiếng Việt", () => {
  it("không dấu khớp có dấu", () => {
    expect(vnIncludes("Báo giá Phương Nam.docx", "bao gia")).toBe(true);
    expect(vnIncludes("Đề nghị thanh toán", "de nghi")).toBe(true);
  });
  it("có dấu chỉ khớp đúng dấu", () => {
    expect(vnIncludes("Bảo hiểm", "báo")).toBe(false);
    expect(vnIncludes("Báo cáo", "báo")).toBe(true);
  });
  it("chuẩn hóa NFD về NFC", () => {
    expect(vnIncludes("Hà Nội", "Hà Nội")).toBe(true);
    expect(foldForSearch("Đà Nẵng")).toBe("da nang");
  });
  it("vnFindAll trả vị trí", () => {
    expect(vnFindAll("Tiền và tien và TIỀN", "tien")).toEqual([0, 8, 16]);
  });
  it("tên tệp an toàn", () => {
    expect(safeFileName('Báo giá: "A/B"?')).toBe("Báo giá- -A-B--");
    expect(safeFileName("CON")).toBe("_CON");
  });
});

describe("số và ngày vi-VN", () => {
  it("parse tiền VN", () => {
    expect(parseNumber("1.250.000")).toEqual({ ok: true, value: 1250000 });
    expect(parseNumber("1.250.000 ₫")).toEqual({ ok: true, value: 1250000 });
    expect(parseNumber("-50.000đ")).toEqual({ ok: true, value: -50000 });
    expect(parseNumber("12,5%")).toEqual({ ok: true, value: 0.125 });
    expect(parseNumber("1.2.3").ok).toBe(false);
  });
  it("ngày không hợp lệ bị từ chối", () => {
    expect(parseDate("31/02/2026").ok).toBe(false);
    const d = parseDate("04/05/2026");
    expect(d.ok && d.value.toISOString().slice(0, 10)).toBe("2026-05-04");
  });
  it("phát hiện mơ hồ", () => {
    expect(isAmbiguousDate("03/04/26")).toBe(true);
    expect(isAmbiguousDate("31/04/26")).toBe(false);
    expect(isAmbiguousNumber("1.234")).toBe(true);
  });
  it("định dạng VND", () => {
    expect(formatVND(1250000).replace(/\s/g, " ")).toBe("1.250.000 ₫");
  });
});

describe("CSV FLOW-02", () => {
  const src = "﻿Mã đơn;Ngày;Số tiền;Trạng thái\r\n00027;04/05/2026;1.250.000;Đã thanh toán\r\n00028;31/02/2026;1.2.3;Lỗi\r\n00029;05/05/2026;=1+1;\"Có ; dấu\"\r\n";
  const bytes = new TextEncoder().encode(src);
  it("đọc BOM, delimiter, schema", () => {
    const dec = decodeText(bytes);
    expect(dec.bom).toBe(true);
    expect(dec.encoding).toBe("utf-8");
    const delim = detectDelimiter(dec.text);
    expect(delim).toBe(";");
    const table = parseCsv(dec.text, delim);
    expect(table[3][3]).toBe("Có ; dấu");
    const sug = suggestSchema(table[0], table.slice(1));
    expect(sug[0].type).toBe("text");
    expect(sug[0].leadingZeros).toBe(true);
  });
  it("áp schema giữ mã, số nguyên, báo lỗi đúng cột", () => {
    const table = parseCsv(decodeText(bytes).text, ";");
    const res = applySchema(table, {
      hasHeader: true,
      schema: [
        { name: "Mã đơn", type: "text" },
        { name: "Ngày", type: "date", datePolicy: "dmy" },
        { name: "Số tiền", type: "integerVND", numberPolicy: "vi" },
        { name: "Trạng thái", type: "text" },
      ],
    });
    expect(res.importedCount).toBe(1);
    expect(res.rows[0][0]).toBe("00027");
    expect(res.rows[0][2]).toBe(1250000);
    expect((res.rows[0][1] as Date).toISOString().slice(0, 10)).toBe("2026-05-04");
    expect(res.errors.map((e) => `${e.line}:${e.column}`)).toEqual(["3:Ngày", "3:Số tiền", "4:Số tiền"]);
    expect(res.rejectedRows.map((r) => r.line)).toEqual([3, 4]);
  });
  it("toCsv thoát ký tự", () => {
    expect(toCsv([["a;b", 'c"d', 1]], ";")).toBe('"a;b";"c""d";1\r\n');
  });
  it("windows-1258 fallback", () => {
    const bytes = new Uint8Array([0x54, 0xea, 0x6e]); // "Tên" in cp1258
    expect(decodeText(bytes).text).toBe("Tên");
  });
});

describe("gợi ý schema chịu lỗi thiểu số", () => {
  it("cột tiền có 1/5 giá trị sai vẫn là số, dòng sai bị báo", () => {
    const table = [["Mã đơn", "Ngày", "Số tiền"], ["001", "01/05/2026", "1.000"], ["002", "02/05/2026", "2.000"], ["003", "03/05/2026", "3.000"], ["004", "04/05/2026", "4.000"], ["005", "31/02/2026", "1.2.3"]];
    const sug = suggestSchema(table[0], table.slice(1));
    expect(sug.map((s) => s.type)).toEqual(["text", "date", "integerVND"]);
    const res = applySchema(table, { hasHeader: true, schema: sug });
    expect(res.importedCount).toBe(4);
    expect(res.rejectedRows.map((r) => r.line)).toEqual([6]);
  });
});
