#!/usr/bin/env python3
"""Генерирует простую PNG-иконку 256x256 для wopi-client (без внешних зависимостей).

Рисунок: синий «документ» с белыми строками и значком W.
"""
import struct
import zlib
from pathlib import Path

W = H = 256

def make_icon(path: Path) -> None:
    px = bytearray(W * H * 4)  # RGBA

    def setpx(x, y, r, g, b, a=255):
        if 0 <= x < W and 0 <= y < H:
            i = (y * W + x) * 4
            px[i:i+4] = bytes((r, g, b, a))

    def rect(x0, y0, x1, y1, color):
        for y in range(y0, y1):
            for x in range(x0, x1):
                setpx(x, y, *color)

    def round_rect(x0, y0, x1, y1, rad, color):
        for y in range(y0, y1):
            for x in range(x0, x1):
                dx = min(x - x0, x1 - 1 - x)
                dy = min(y - y0, y1 - 1 - y)
                if dx >= rad or dy >= rad or (rad - dx) ** 2 + (rad - dy) ** 2 <= rad * rad:
                    setpx(x, y, *color)

    # фон-скруглённый квадрат (фирменный синий Microsoft Office)
    round_rect(8, 8, 248, 248, 48, (0, 105, 178, 255))
    # документ
    round_rect(64, 40, 192, 216, 12, (255, 255, 255, 255))
    # загнутый угол
    tri = [(192, 40), (192, 88), (144, 40)]
    for y in range(40, 88):
        xs = 192 - (y - 40)
        for x in range(xs, 192):
            setpx(x, y, 220, 228, 235, 255)
    # строки текста
    for k in range(5):
        rect(80, 104 + k * 20, 176, 112 + k * 20, (120, 140, 160, 255))
    # буква W внизу
    wy = 190
    for t in range(0, 30):
        for col, base in ((0, 84), (1, 96), (2, 108), (3, 120), (4, 132), (5, 144), (6, 156)):
            pass
    # упрощённый W из штрихов
    for i in range(28):
        for wdt in range(-3, 4):
            setpx(88 + i + wdt, 178 + int(i * 12 / 28) if i < 14 else 190 - int((i - 14) * 12 / 14), 255, 255, 255, 0)
    # перечёркнем — рисуем W полилиниями явно
    def stroke(p0, p1, width=6, color=(255, 255, 255, 255)):
        steps = max(abs(p1[0] - p0[0]), abs(p1[1] - p0[1])) or 1
        for s in range(steps + 1):
            x = p0[0] + (p1[0] - p0[0]) * s / steps
            y = p0[1] + (p1[1] - p0[1]) * s / steps
            for dy in range(-width // 2, width // 2 + 1):
                for dx in range(-width // 2, width // 2 + 1):
                    setpx(int(x) + dx, int(y) + dy, *color)
    top, bot = 172, 204
    pts = [(96, top), (112, bot), (128, top + 14), (144, bot), (160, top)]
    for a, b in zip(pts, pts[1:]):
        stroke(a, b, 7, (255, 255, 255, 255))

    raw = b"".join(b"\x00" + bytes(px[y * W * 4:(y + 1) * W * 4]) for y in range(H))

    def chunk(tag, data):
        c = tag + data
        return struct.pack(">I", len(data)) + c + struct.pack(">I", zlib.crc32(c) & 0xFFFFFFFF)

    png = (b"\x89PNG\r\n\x1a\n"
           + chunk(b"IHDR", struct.pack(">IIBBBBB", W, H, 8, 6, 0, 0, 0))
           + chunk(b"IDAT", zlib.compress(raw, 9))
           + chunk(b"IEND", b""))
    path.write_bytes(png)
    print(f"Иконка записана: {path} ({len(png)} байт)")


if __name__ == "__main__":
    out = Path(__file__).resolve().parent.parent / "packaging" / "icons" / "wopi-client.png"
    out.parent.mkdir(parents=True, exist_ok=True)
    make_icon(out)
