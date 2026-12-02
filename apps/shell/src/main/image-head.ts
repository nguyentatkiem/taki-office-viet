import { promises as fsp } from "node:fs";
import { sniffImage } from "@taki/pdf-ops";

/**
 * Đọc phần đầu ảnh để phân loại mà không đọc cả tệp. JPEG: đi qua từng đoạn (bỏ qua APP lớn như XMP/ICC)
 * tới SOF, chỉ giữ JFIF/EXIF và SOF — tệp có đoạn siêu dữ liệu lớn vẫn phân loại đúng.
 */
export async function readImageHead(p: string, size: number): Promise<Uint8Array> {
  const fh = await fsp.open(p, "r");
  try {
    const read = async (pos: number, n: number) => {
      const buf = Buffer.alloc(Math.max(0, Math.min(n, size - pos)));
      if (!buf.length) return new Uint8Array(0);
      const { bytesRead } = await fh.read(buf, 0, buf.length, pos);
      return new Uint8Array(buf.subarray(0, bytesRead));
    };
    const head = await read(0, 256 * 1024);
    if (sniffImage(head) !== "jpeg") return head;
    const parts: Uint8Array[] = [new Uint8Array([0xff, 0xd8])];
    let kept = 0;
    let pos = 2;
    for (let guard = 0; guard < 4096 && pos + 4 <= size; guard++) {
      const h = await read(pos, 4);
      if (h.length < 4 || h[0] !== 0xff) break;
      const m = h[1];
      if (m === 0xd8 || (m >= 0xd0 && m <= 0xd7) || m === 0x01 || m === 0xff) {
        pos += m === 0xff ? 1 : 2;
        continue;
      }
      if (m === 0xd9 || m === 0xda) break;
      const len = (h[2] << 8) | h[3];
      if (len < 2) break;
      const isSof = (m >= 0xc0 && m <= 0xc3) || (m >= 0xc5 && m <= 0xc7) || (m >= 0xc9 && m <= 0xcb) || (m >= 0xcd && m <= 0xcf);
      let keep = isSof;
      if (!keep && (m === 0xe0 || m === 0xe1) && kept + len + 2 <= 256 * 1024) {
        const id = await read(pos + 4, 6);
        const tag = String.fromCharCode(...id);
        keep = tag.startsWith("JFIF") || tag === "Exif\0\0";
      }
      if (keep) {
        const seg = await read(pos, len + 2);
        parts.push(seg);
        kept += seg.length;
      }
      if (isSof) break;
      pos += 2 + len;
    }
    return new Uint8Array(Buffer.concat(parts));
  } finally {
    await fh.close();
  }
}
