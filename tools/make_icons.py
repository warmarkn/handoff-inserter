"""Write docs/icon-180.png and docs/icon-512.png (teal square, brain seen from above with a
sword down the midline). Stdlib only; each pixel is supersampled for smooth edges."""
import math
import os
import struct
import zlib

TEAL = (15, 110, 102)
BRAIN = (247, 188, 198)
BRAIN_EDGE = (150, 62, 84)
GROOVE = (206, 118, 138)
BLADE = (228, 233, 238)
FULLER = (160, 170, 182)
GOLD = (236, 182, 52)
GRIP = (92, 56, 30)
SWORD_EDGE = (22, 32, 42)
OUT = os.path.join(os.path.dirname(__file__), "..", "docs")

# The whole brain is one lobed oval; each hemisphere is its half on one side of a thin
# fissure at the midline. Only the left half is described; the right is its mirror image.
CX, CY, RX, RY = 0.5, 0.560, 0.255, 0.270
FISSURE = 0.492                                       # left hemisphere ends here
BUMP_R = 0.050
BUMPS = [(CX + 0.93 * RX * math.cos(t), CY + 0.93 * RY * math.sin(t))
         for t in (math.radians(a) for a in range(100, 261, 20))]


def hemisphere(u, v, grow):
    """True if (u, v) is in the left hemisphere, dilated by grow."""
    if u > FISSURE + grow:
        return False
    if ((u - CX) / (RX + grow)) ** 2 + ((v - CY) / (RY + grow)) ** 2 <= 1:
        return True
    r2 = (BUMP_R + grow) ** 2
    return any((u - bx) ** 2 + (v - by) ** 2 <= r2 for bx, by in BUMPS)


def groove(u, v):
    """Wavy gyri lines inside the hemisphere."""
    if u > 0.46:
        return False
    if ((u - CX) / (RX * 0.92)) ** 2 + ((v - CY) / (RY * 0.86)) ** 2 > 1:
        return False
    for base, phase in ((0.38, 0.0), (0.475, 1.7), (0.57, 3.1), (0.665, 0.9), (0.76, 2.4)):
        if abs(v - (base + 0.016 * math.sin(u * 58 + phase))) < 0.0075:
            return True
    return False


def sword(u, v, grow):
    """Colour of the sword at (u, v), dilated by grow, or None."""
    du = abs(u - 0.5)
    if (u - 0.5) ** 2 + (v - 0.135) ** 2 <= (0.030 + grow) ** 2:
        return GOLD                                   # pommel
    if du <= 0.150 + grow and abs(v - 0.272) <= 0.020 + grow:
        return GOLD                                   # crossguard
    if du <= 0.017 + grow and 0.150 - grow <= v <= 0.255:
        return GRIP                                   # grip
    if 0.290 - grow <= v <= 0.800 and du <= 0.032 + grow:
        return FULLER if du <= 0.006 and v <= 0.74 and grow == 0 else BLADE
    if 0.800 <= v <= 0.890 + grow and du <= 0.032 * (0.890 - v) / 0.090 + grow:
        return BLADE                                  # point
    return None


def color_at(u, v):
    hu = u if u <= 0.5 else 1 - u                     # mirror into the left hemisphere
    c = sword(u, v, 0)
    if c is not None:
        return c
    if sword(u, v, 0.011) is not None:
        return SWORD_EDGE
    if hemisphere(hu, v, 0):
        return GROOVE if groove(hu, v) else BRAIN
    if hemisphere(hu, v, 0.010):
        return BRAIN_EDGE
    return TEAL


def draw(size, ss=4):
    px = []
    for y in range(size):
        row = []
        for x in range(size):
            acc = [0, 0, 0]
            for sy in range(ss):
                for sx in range(ss):
                    c = color_at((x + (sx + 0.5) / ss) / size, (y + (sy + 0.5) / ss) / size)
                    acc[0] += c[0]; acc[1] += c[1]; acc[2] += c[2]
            n = ss * ss
            row.append((round(acc[0] / n), round(acc[1] / n), round(acc[2] / n)))
        px.append(row)
    return px


def png(px):
    h, w = len(px), len(px[0])
    raw = b"".join(b"\x00" + bytes(c for p in row for c in p) for row in px)

    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


for size in (180, 512):
    with open(os.path.join(OUT, f"icon-{size}.png"), "wb") as f:
        f.write(png(draw(size)))
print("icons written")
