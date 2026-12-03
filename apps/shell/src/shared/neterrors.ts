/**
 * Câu tiếng Việt cho mã lỗi tầng tải mạng (netfetch.ts → kho mẫu trực tuyến, Trợ lý AI). Dùng được ở renderer (không Node).
 * Mật khẩu proxy không bao giờ có trong mã lỗi.
 */
export const NET_ERROR_TEXT: Record<string, string> = {
  netTlsUntrusted: "Chứng chỉ máy chủ không được tin cậy (CA lạ). Nếu công ty dùng proxy giải mã TLS, nhờ IT cài chứng chỉ gốc của công ty vào kho chứng chỉ của hệ điều hành.",
  netTlsExpired: "Chứng chỉ máy chủ đã hết hạn hoặc chưa có hiệu lực (kiểm tra đồng hồ máy tính).",
  netTlsName: "Chứng chỉ máy chủ không khớp tên miền — có thể bị giả mạo, không kết nối.",
  netTls: "Lỗi chứng chỉ/TLS khi kết nối máy chủ.",
  netProxyAuth: "Proxy từ chối tên đăng nhập hoặc mật khẩu.",
  netProxyAuthCanceled: "Đã hủy đăng nhập proxy.",
  netProxyCredsTooLong: "Tên đăng nhập hoặc mật khẩu proxy quá dài (tối đa 255 byte).",
  netProxyAuthUnsupported: "Proxy yêu cầu đăng nhập kiểu NTLM/Kerberos — chưa hỗ trợ. Nhờ IT bật Basic cho ứng dụng hoặc cho phép đi thẳng.",
  netProxyUnsupported: "Cấu hình proxy chưa được hỗ trợ (ví dụ proxy https://).",
  netSocks4Ipv6: "Proxy SOCKS4 không hỗ trợ địa chỉ IPv6.",
  netProxyConnect: "Không kết nối được tới proxy.",
  netProxyTimeout: "Hết thời gian chờ proxy.",
};

/** Mã lỗi mạng được chuyển nguyên cho giao diện (lỗi khác gộp thành "không kết nối được"). */
export const isUserFacingNetDetail = (d: string | undefined): boolean => !!d && Object.prototype.hasOwnProperty.call(NET_ERROR_TEXT, d);

export function netErrorText(d: string | undefined): string | undefined {
  if (!d) return undefined;
  if (isUserFacingNetDetail(d)) return NET_ERROR_TEXT[d];
  if (d.startsWith("netSocks:")) return `Proxy SOCKS từ chối kết nối (mã ${d.slice(9)}).`;
  if (d.startsWith("netProxy:")) return `Proxy từ chối kết nối (HTTP ${d.slice(9)}) — có thể do chính sách mạng của tổ chức.`;
  return undefined;
}
