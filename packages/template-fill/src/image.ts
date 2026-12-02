/** Kích thước ảnh PNG/JPEG (đọc header, không giải mã). */
export function imageSize(b: Uint8Array): { w: number; h: number } | null {
  if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) {
    const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
    return { w: dv.getUint32(16), h: dv.getUint32(20) };
  }
  if (b[0] === 0xff && b[1] === 0xd8) {
    let i = 2;
    while (i + 9 < b.length) {
      if (b[i] !== 0xff) {
        i++;
        continue;
      }
      const marker = b[i + 1];
      const len = (b[i + 2] << 8) | b[i + 3];
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
        return { h: (b[i + 5] << 8) | b[i + 6], w: (b[i + 7] << 8) | b[i + 8] };
      }
      i += 2 + len;
    }
  }
  return null;
}

export function sniffImageMime(b: Uint8Array): "image/png" | "image/jpeg" | null {
  if (b[0] === 0x89 && b[1] === 0x50) return "image/png";
  if (b[0] === 0xff && b[1] === 0xd8) return "image/jpeg";
  return null;
}

/** Vừa khít ảnh vào khung (giữ tỉ lệ), trả về kích thước mới và độ lệch để căn giữa. */
export function fitBox(boxW: number, boxH: number, img: { w: number; h: number } | null) {
  if (!img || !img.w || !img.h || !boxW || !boxH) return { w: boxW, h: boxH, dx: 0, dy: 0 };
  const ar = img.w / img.h;
  let w = boxW;
  let h = Math.round(boxW / ar);
  if (h > boxH) {
    h = boxH;
    w = Math.round(boxH * ar);
  }
  return { w, h, dx: Math.round((boxW - w) / 2), dy: Math.round((boxH - h) / 2) };
}

export function bytesToBase64(b: Uint8Array): string {
  let s = "";
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000));
  return btoa(s);
}

export function dataUriToImage(uri: string): { bytes: Uint8Array; mime: string } | null {
  const m = /^data:([\w/+.-]+);base64,(.*)$/.exec(uri);
  if (!m) return null;
  const bin = atob(m[2]);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return { bytes: out, mime: m[1] };
}
