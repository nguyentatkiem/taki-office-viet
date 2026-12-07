"""Vẽ ảnh cho trình cài Windows (NSIS): thanh bên trang Chào mừng/Hoàn tất và ảnh góc đầu trang.

Dùng: python scripts/installer-art.py   (cần Pillow; phông Segoe UI trên Windows, DejaVu trên Linux)
Ghi:  apps/shell/build/installerSidebar.bmp (164×314) và installerHeader.bmp (150×57) — kích thước MUI2 chuẩn,
      cùng installerSidebar-4x.bmp (656×1256) để trang Chào mừng/Hoàn tất thu nhỏ đúng cỡ màn hình, không phóng to bị mờ.
Số phiên bản lấy từ package.json: chạy lại sau mỗi lần đổi phiên bản.
"""
import json
import os
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
BUILD = ROOT / "apps" / "shell" / "build"
VERSION = json.loads((ROOT / "package.json").read_text(encoding="utf-8"))["version"]
S = 4  # vẽ ở 4× rồi thu nhỏ để chữ mịn


def font(bold: bool, size: float) -> ImageFont.FreeTypeFont:
    names = (["segoeuib.ttf", "DejaVuSans-Bold.ttf"] if bold else ["segoeui.ttf", "DejaVuSans.ttf"])
    dirs = [Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts", Path("/usr/share/fonts/truetype/dejavu")]
    for d in dirs:
        for n in names:
            if (d / n).exists():
                return ImageFont.truetype(str(d / n), int(size * S))
    raise SystemExit("Không tìm thấy phông Segoe UI/DejaVu")


def center(d: ImageDraw.ImageDraw, y: float, text: str, f, fill, w: int):
    tw = d.textlength(text, font=f)
    d.text(((w * S - tw) / 2, y * S), text, font=f, fill=fill)


def rounded(d, box, r, fill, outline=None, width=1):
    d.rounded_rectangle([v * S for v in box], radius=r * S, fill=fill, outline=outline, width=width * S)


def sidebar():
    W, H = 164, 314
    img = Image.new("RGB", (W * S, H * S))
    top, bot = (16, 42, 92), (8, 20, 48)
    px = img.load()
    for y in range(H * S):
        t = y / (H * S - 1)
        c = tuple(round(top[i] + (bot[i] - top[i]) * t) for i in range(3))
        for x in range(W * S):
            px[x, y] = c
    d = ImageDraw.Draw(img)
    # Quầng sáng sau biểu tượng
    glow = Image.new("RGBA", img.size, (0, 0, 0, 0))
    gd = ImageDraw.Draw(glow)
    for r, a in ((52, 18), (44, 26), (36, 34)):
        gd.ellipse([(82 - r) * S, (62 - r) * S, (82 + r) * S, (62 + r) * S], fill=(31, 111, 235, a))
    img = Image.alpha_composite(img.convert("RGBA"), glow)
    icon = Image.open(BUILD / "icon.png").convert("RGBA").resize((76 * S, 76 * S), Image.LANCZOS)
    img.alpha_composite(icon, (44 * S, 24 * S))
    d = ImageDraw.Draw(img)
    center(d, 108, "TAKI Office", font(True, 19), (255, 255, 255), W)
    center(d, 131, "Việt", font(True, 19), (255, 255, 255), W)
    center(d, 162, "Bộ văn phòng miễn phí", font(True, 10.5), (255, 196, 61), W)
    sub = font(False, 8.4)
    center(d, 179, "Văn bản · Bảng tính · Trình chiếu", sub, (214, 226, 245), W)
    center(d, 191, "PDF · HTML · Markdown", sub, (214, 226, 245), W)
    center(d, 203, "Chạy trên máy, không cần tài khoản", sub, (214, 226, 245), W)
    # Ba ô định dạng: hình vẽ trung tính (dòng chữ, lưới ô, nút phát) — không dùng chữ cái gợi biểu tượng hãng khác.
    tiles = [("doc", (43, 87, 214), "Văn bản"), ("grid", (22, 135, 78), "Bảng tính"), ("play", (210, 80, 40), "Trình chiếu")]
    white = (255, 255, 255)
    for i, (kind, col, label) in enumerate(tiles):
        x = 14 + i * 48
        rounded(d, (x + 6, 222, x + 36, 252), 7, col)
        cx, cy = x + 21, 237
        if kind == "doc":
            for k, ln in enumerate((14, 14, 10)):
                rounded(d, (cx - 7, cy - 6 + k * 5, cx - 7 + ln, cy - 4 + k * 5), 1, white)
        elif kind == "grid":
            for gx in range(2):
                for gy in range(2):
                    rounded(d, (cx - 7 + gx * 8, cy - 7 + gy * 8, cx - 1 + gx * 8, cy - 1 + gy * 8), 1, white)
        else:
            d.polygon([((cx - 4) * S, (cy - 7) * S), ((cx - 4) * S, (cy + 7) * S), ((cx + 7) * S, cy * S)], fill=white)
        lf = font(False, 7.6)
        lw = d.textlength(label, font=lf)
        d.text(((x + 21) * S - lw / 2, 256 * S), label, font=lf, fill=(232, 238, 250))
    # Nhãn phiên bản
    pf = font(True, 8.6)
    label = f"Phiên bản {VERSION}"
    pw = d.textlength(label, font=pf) / S + 26
    x0 = (W - pw) / 2
    rounded(d, (x0, 280, x0 + pw, 298), 9, (24, 38, 70), outline=(92, 112, 150), width=1)
    d.ellipse([(x0 + 9) * S, 286 * S, (x0 + 15) * S, 292 * S], fill=(255, 196, 61))
    d.text(((x0 + 19) * S, 281.5 * S), label, font=pf, fill=(255, 255, 255))
    img = img.convert("RGB")
    img.resize((W, H), Image.LANCZOS).save(BUILD / "installerSidebar.bmp")
    # Bản 4× nguyên cỡ vẽ: trình cài thu nhỏ đúng bằng ô ảnh lúc chạy (HALFTONE) thay vì phóng to bản 164×314 → hết mờ.
    img.save(BUILD / "installerSidebar-4x.bmp")


def header():
    W, H = 150, 57
    img = Image.new("RGBA", (W * S, H * S), (255, 255, 255, 255))
    icon = Image.open(BUILD / "icon.png").convert("RGBA").resize((46 * S, 46 * S), Image.LANCZOS)
    img.alpha_composite(icon, ((W - 52) * S, 5 * S))
    img.convert("RGB").resize((W, H), Image.LANCZOS).save(BUILD / "installerHeader.bmp")


if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding="utf-8")  # bảng mã cp1252 của PowerShell không in được chữ Việt
    sidebar()
    header()
    print("Đã ghi installerSidebar.bmp, installerHeader.bmp — phiên bản", VERSION)
