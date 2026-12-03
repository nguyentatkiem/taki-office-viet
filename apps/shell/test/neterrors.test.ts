import { describe, expect, it } from "vitest";
import { vi as viDict } from "@taki/i18n";
import { NET_ERROR_KEYS, isUserFacingNetDetail, netErrorText } from "../src/shared/neterrors";

describe("neterrors → khóa i18n net.*", () => {
  it("mọi mã lỗi trỏ tới khóa có trong từ điển tiếng Việt (không trả lại tên khóa)", () => {
    for (const [code, key] of Object.entries(NET_ERROR_KEYS)) {
      expect(key.startsWith("net.")).toBe(true);
      const sub = key.slice(4) as keyof typeof viDict.net;
      expect(typeof viDict.net[sub]).toBe("string");
      expect(netErrorText(code)).toBe(viDict.net[sub]);
    }
  });
  it("câu tiếng Việt giữ nguyên nội dung cũ", () => {
    expect(netErrorText("netTlsUntrusted")).toMatch(/không được tin cậy/);
    expect(netErrorText("netProxyAuthUnsupported")).toMatch(/NTLM/);
    expect(netErrorText("netProxyCredsTooLong")).toMatch(/255 byte/);
  });
  it("mã có tham số được thay vào chuỗi", () => {
    expect(netErrorText("netSocks:91")).toBe("Proxy SOCKS từ chối kết nối (mã 91).");
    expect(netErrorText("netProxy:403")).toMatch(/HTTP 403\).*chính sách/);
  });
  it("mã lạ/không có → undefined; không nhận khóa kế thừa từ Object.prototype", () => {
    expect(netErrorText(undefined)).toBeUndefined();
    expect(netErrorText("ECONNRESET")).toBeUndefined();
    expect(isUserFacingNetDetail("toString")).toBe(false);
    expect(netErrorText("constructor")).toBeUndefined();
  });
});
