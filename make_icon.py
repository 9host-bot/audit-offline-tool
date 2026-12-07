"""重新生成 icon.ico：小尺寸用 BMP(DIB) 条目，大尺寸用 PNG 条目。

PIL 的 ICO 保存器把所有尺寸都写成 PNG，部分 Windows 读取路径（资源管理器
的大图标视图、某些外壳扩展）只认第一个条目，结果回退成通用 exe 图标。
标准做法是 16~64 用 DIB、128/256 用 PNG，这里手工组装。
"""
from __future__ import annotations

import io
import struct
from pathlib import Path

from PIL import Image, ImageDraw

TEAL = (0, 124, 176)
WHITE = (255, 255, 255)


def draw_icon(size: int) -> Image.Image:
    s = size * 8
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([0, 0, s - 1, s - 1], radius=int(s * 0.22), fill=TEAL)

    lw = int(s * 0.105)
    p1 = (int(s * 0.26), int(s * 0.53))
    p2 = (int(s * 0.44), int(s * 0.71))
    p3 = (int(s * 0.75), int(s * 0.31))
    d.line([p1, p2], fill=WHITE, width=lw, joint="curve")
    d.line([p2, p3], fill=WHITE, width=lw, joint="curve")
    for p in (p1, p2, p3):
        r = lw // 2
        d.ellipse([p[0] - r, p[1] - r, p[0] + r, p[1] + r], fill=WHITE)

    bar_w, bar_h = int(s * 0.34), int(s * 0.07)
    x0 = (s - bar_w) // 2
    y0 = int(s * 0.82)
    d.rounded_rectangle([x0, y0, x0 + bar_w, y0 + bar_h], radius=bar_h // 2, fill=WHITE)
    return img.resize((size, size), Image.LANCZOS)


def dib(im: Image.Image) -> bytes:
    """32bpp 图 → ICO 内嵌的 DIB（BITMAPINFOHEADER + BGRA 倒序 + AND 掩码）。"""
    w, h = im.size
    header = struct.pack("<IiiHHIIiiII", 40, w, h * 2, 1, 32, 0, 0, 0, 0, 0, 0)
    pixels = im.transpose(Image.FLIP_TOP_BOTTOM).tobytes("raw", "BGRA")
    stride = ((w + 31) // 32) * 4
    return header + pixels + b"\x00" * (stride * h)


def png(im: Image.Image) -> bytes:
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


def build(sizes: list[int], out: Path) -> None:
    blobs: list[tuple[int, bytes]] = []
    for size in sizes:
        im = draw_icon(size)
        blobs.append((size, png(im) if size >= 128 else dib(im)))

    header = struct.pack("<HHH", 0, 1, len(blobs))
    offset = 6 + 16 * len(blobs)
    directory, body = b"", b""
    for size, data in blobs:
        edge = 0 if size >= 256 else size
        directory += struct.pack("<BBBBHHII", edge, edge, 0, 0, 1, 32, len(data), offset)
        body += data
        offset += len(data)
        print(f"  {size}x{size} {'PNG' if data[:4] == b'\x89PNG' else 'DIB'} {len(data)} bytes")
    out.write_bytes(header + directory + body)
    print(f"写出 {out} · {out.stat().st_size} 字节")


if __name__ == "__main__":
    build([16, 24, 32, 48, 64, 128, 256], Path("assets/icon.ico"))
    draw_icon(256).save("assets/icon.png")
