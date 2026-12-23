import math, random, io
import cairocffi as cairo
from PIL import Image

W, H, S = 640, 260, 2              # output size, supersample
N, FPS = 32, 14
random.seed(7)
flakes = [dict(x=random.uniform(0, W), y=random.uniform(0, H), r=random.choice([1.2, 1.6, 2.0, 2.6]),
               k=random.choice([1, 1, 2]), m=random.choice([1, 2]), ph=random.uniform(0, 6.28),
               amp=random.uniform(4, 12)) for _ in range(75)]
tlogo = cairo.ImageSurface.create_from_png("T.png")
TS = 104                            # Temple T drawn size (px, output scale)
TX, TY = 468, H - 26 - TS           # top-left of the T tile, sits on the snow

def rr(c, x, y, w, h, r):
    c.new_sub_path()
    c.arc(x + w - r, y + r, r, -math.pi / 2, 0); c.arc(x + w - r, y + h - r, r, 0, math.pi / 2)
    c.arc(x + r, y + h - r, r, math.pi / 2, math.pi); c.arc(x + r, y + r, r, math.pi, 1.5 * math.pi); c.close_path()

def bear(c, bx, by, air, squash):
    """Polar bear facing right; (bx,by) = point under the body where feet touch. air in 0..1."""
    c.save(); c.translate(bx, by); c.scale(1.0 * (1 + 0.10 * squash), 1.0 * (1 - 0.16 * squash)); c.rotate(-0.10 * air)
    out = (0.55, 0.68, 0.82)
    def blob(cx, cy, rx, ry, col=(1, 1, 1)):
        c.save(); c.translate(cx, cy); c.scale(rx, ry); c.arc(0, 0, 1, 0, 2 * math.pi); c.restore()
        c.set_source_rgb(*col); c.fill_preserve(); c.set_source_rgb(*out); c.set_line_width(1.1); c.stroke()
    leg = 8 * air                                   # legs tuck up in the air
    for lx, side in ((-24, 0), (-10, 1), (16, 1), (30, 0)):
        col = (0.93, 0.96, 1.0) if side == 0 else (1, 1, 1)
        blob(lx + (4 * air if lx < 0 else -3 * air), -9 - leg - (4 * air if lx > 0 else 0), 7, 10 - 3 * air, col)
    blob(0, -32, 38, 21)                            # body
    blob(-37, -36, 5.5, 5)                          # tail
    blob(32, -50, 17, 16)                           # head
    blob(25, -64, 5, 5); blob(40, -63, 5, 5)        # ears
    c.set_source_rgb(0.95, 0.75, 0.78); c.arc(25, -64, 2.2, 0, 7); c.fill(); c.arc(40, -63, 2.2, 0, 7); c.fill()
    blob(46, -46, 9.5, 7, (0.97, 0.98, 1.0))        # snout
    c.set_source_rgb(0.08, 0.1, 0.15); c.save(); c.translate(52, -49); c.scale(3.6, 2.6); c.arc(0, 0, 1, 0, 7); c.restore(); c.fill()
    c.arc(37, -54, 2.2, 0, 7); c.fill()             # eye
    c.set_source_rgb(0.08, 0.1, 0.15); c.set_line_width(1.2)      # smile
    c.arc(47, -43.5, 3.2, 0.2, 2.1); c.stroke()
    c.set_source_rgba(1, 0.5, 0.55, 0.45); c.arc(38, -45, 3.2, 0, 7); c.fill()   # cheek
    # Santa hat
    c.save(); c.translate(30, -64); c.rotate(0.28)
    c.set_source_rgb(0.80, 0.12, 0.17)
    c.move_to(-13, 0); c.curve_to(-11, -17, 0, -27, 10, -24); c.curve_to(7, -12, 9, -4, 13, 0); c.close_path(); c.fill()
    c.set_source_rgb(1, 1, 1); rr(c, -15, -3, 30, 7, 3.5); c.fill()
    c.arc(11, -25, 4.3, 0, 7); c.fill()
    c.restore(); c.restore()

def frame(i):
    t = i / N
    s = cairo.ImageSurface(cairo.FORMAT_RGB24, W * S, H * S); c = cairo.Context(s); c.scale(S, S)
    g = cairo.LinearGradient(0, 0, 0, H); g.add_color_stop_rgb(0, 0.05, 0.10, 0.22); g.add_color_stop_rgb(1, 0.12, 0.25, 0.42)
    c.set_source(g); c.paint()
    # stars (twinkle)
    rs = random.Random(3)
    for _ in range(26):
        x, y, ph = rs.uniform(0, W), rs.uniform(0, H * .6), rs.uniform(0, 6.28)
        c.set_source_rgba(1, 1, 0.9, 0.35 + 0.35 * math.sin(2 * math.pi * t * 2 + ph)); c.arc(x, y, 1.1, 0, 7); c.fill()
    # snow ground
    c.set_source_rgb(0.93, 0.96, 1.0)
    c.move_to(0, H); c.line_to(0, H - 22)
    for x in range(0, W + 1, 20):
        c.line_to(x, H - 24 + 5 * math.sin(x / 55.0))
    c.line_to(W, H); c.close_path(); c.fill()
    # text
    c.select_font_face("DejaVu Sans", cairo.FONT_SLANT_NORMAL, cairo.FONT_WEIGHT_BOLD)
    c.set_font_size(34); c.set_source_rgb(1, 1, 1); c.move_to(28, 88); c.show_text("Happy Holidays")
    c.set_font_size(25); c.set_source_rgb(1.0, 0.78, 0.80); c.move_to(28, 126); c.show_text("and Happy New Year!")
    c.select_font_face("DejaVu Sans", cairo.FONT_SLANT_NORMAL, cairo.FONT_WEIGHT_NORMAL)
    c.set_font_size(13.5); c.set_source_rgb(0.86, 0.92, 1.0)
    c.move_to(28, 162); c.show_text("Thanks for all your contributions")
    c.move_to(28, 182); c.show_text("to a great semester.")
    # Temple T (shadow + tile)
    c.set_source_rgba(0, 0, 0, 0.18); c.new_path(); c.save(); c.translate(TX + TS / 2, TY + TS + 1); c.scale(TS * .62, 5); c.arc(0, 0, 1, 0, 7); c.restore(); c.fill()
    c.save(); c.translate(TX, TY); c.scale(TS / 200.0, TS / 200.0); c.set_source_surface(tlogo, 0, 0); c.paint(); c.restore()
    # bear: two hops per loop, lands on the top edge of the T
    p = (2 * t) % 1.0
    h = 4 * p * (1 - p) * 30
    air = min(1, h / 20)
    squash = max(0, 1 - p / 0.14) if p < 0.14 else (max(0, (p - 0.86) / 0.14) if p > 0.86 else 0)
    bear(c, TX + TS / 2 - 6, TY + 2 - h, air, squash)
    # falling snow (in front)
    for f in flakes:
        y = (f["y"] + f["k"] * H * t) % H
        x = f["x"] + f["amp"] * math.sin(2 * math.pi * f["m"] * t + f["ph"])
        c.set_source_rgba(1, 1, 1, 0.55 + 0.1 * f["r"] / 2.6); c.arc(x % W, y, f["r"], 0, 7); c.fill()
    buf = io.BytesIO(); s.write_to_png(buf); buf.seek(0)
    return Image.open(buf).convert("RGB").resize((W, H), Image.LANCZOS)

frames = [frame(i) for i in range(N)]
pal = frames[0].quantize(colors=96, method=Image.MEDIANCUT)
q = [f.quantize(palette=pal, dither=Image.Dither.NONE) for f in frames]
q[0].save("holiday.gif", save_all=True, append_images=q[1:], duration=int(1000 / FPS), loop=0, optimize=True, disposal=1)
frames[0].save("f0.png"); frames[N // 4].save("f1.png"); frames[N // 2 + 3].save("f2.png")
import os; print(os.path.getsize("holiday.gif") // 1024, "KB")
