import { t } from "@taki/i18n";

/**
 * Câu báo lỗi cho mã lỗi tầng tải mạng (netfetch.ts → kho mẫu trực tuyến, Trợ lý AI). Dùng được ở renderer (không Node).
 * Chuỗi nằm ở `packages/i18n` (nhóm `net.*`); mật khẩu proxy không bao giờ có trong mã lỗi.
 */
export const NET_ERROR_KEYS: Readonly<Record<string, string>> = Object.freeze({
  netTlsUntrusted: "net.tlsUntrusted",
  netTlsExpired: "net.tlsExpired",
  netTlsName: "net.tlsName",
  netTls: "net.tls",
  netProxyAuth: "net.proxyAuth",
  netProxyAuthCanceled: "net.proxyAuthCanceled",
  netProxyCredsTooLong: "net.proxyCredsTooLong",
  netProxyAuthUnsupported: "net.proxyAuthUnsupported",
  netProxyUnsupported: "net.proxyUnsupported",
  netSocks4Ipv6: "net.socks4Ipv6",
  netProxyConnect: "net.proxyConnect",
  netProxyTimeout: "net.proxyTimeout",
});

/** Mã lỗi mạng được chuyển nguyên cho giao diện (lỗi khác gộp thành "không kết nối được"). */
export const isUserFacingNetDetail = (d: string | undefined): boolean => !!d && Object.prototype.hasOwnProperty.call(NET_ERROR_KEYS, d);

export function netErrorText(d: string | undefined): string | undefined {
  if (!d) return undefined;
  if (isUserFacingNetDetail(d)) return t(NET_ERROR_KEYS[d]);
  if (d.startsWith("netSocks:")) return t("net.socksRejected", { code: d.slice(9) });
  if (d.startsWith("netProxy:")) return t("net.proxyRejected", { status: d.slice(9) });
  return undefined;
}
