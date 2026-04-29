# generate_icons.py
# Generates 12 flat 32x32 PNG icons for CurtainWallTool Ribbon
# Usage: python generate_icons.py

import os
import math
from PIL import Image, ImageDraw, ImageFont

OUTPUT_DIR = r"C:\Users\ac018\CurtainWallTool\icons"
SIZE = 32
MDL2_FONT = r"C:\Windows\Fonts\segmdl2.ttf"

os.makedirs(OUTPUT_DIR, exist_ok=True)

def hex_rgba(h, a=255):
    h = h.lstrip('#')
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4)) + (a,)

def make_base(color_hex):
    img = Image.new('RGBA', (SIZE, SIZE), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle([1, 1, SIZE-2, SIZE-2], radius=5,
                            fill=hex_rgba(color_hex))
    return img, draw

def add_glyph(img, draw, codepoint, font_size=18,
              fg=(255, 255, 255, 240)):
    try:
        font = ImageFont.truetype(MDL2_FONT, font_size)
        char = chr(codepoint)
        bbox = draw.textbbox((0, 0), char, font=font)
        w = bbox[2] - bbox[0]
        h = bbox[3] - bbox[1]
        x = (SIZE - w) // 2 - bbox[0]
        y = (SIZE - h) // 2 - bbox[1]
        draw.text((x, y), char, font=font, fill=fg)
    except Exception as e:
        print(f"  [glyph fallback] {e}")

def save(img, name):
    path = os.path.join(OUTPUT_DIR, f"{name}.png")
    img.save(path, format='PNG')
    print(f"  Saved: {name}.png")

# ── ic_glass: Light blue, window pane grid ──────────────────────
def ic_glass():
    img, draw = make_base('#87CEEB')
    W = (255, 255, 255, 230)
    draw.rectangle([6, 6, 25, 25], outline=W, width=2)
    draw.line([(15, 6), (15, 25)], fill=(255,255,255,180), width=1)
    draw.line([(6, 15), (25, 15)], fill=(255,255,255,180), width=1)
    save(img, 'ic_glass')

# ── ic_alum: Silver, hatched frame ──────────────────────────────
def ic_alum():
    img, draw = make_base('#A0A0A0')
    W = (255, 255, 255, 220)
    draw.rectangle([6, 6, 25, 25], outline=W, width=2)
    for off in range(-18, 22, 6):
        x1, y1 = max(6, 6+off), max(6, 6-off)
        x2, y2 = min(25, 25+off), min(25, 25-off)
        if x1 < x2:
            draw.line([(x1, y1), (x2, y2)], fill=(255,255,255,130), width=1)
    save(img, 'ic_alum')

# ── ic_spg: Green, 3×3 dot grid (spandrel) ──────────────────────
def ic_spg():
    img, draw = make_base('#90EE90')
    for row in range(3):
        for col in range(3):
            cx = 9 + col * 7
            cy = 9 + row * 7
            draw.ellipse([cx-2, cy-2, cx+2, cy+2],
                          fill=(255,255,255,230))
    save(img, 'ic_spg')

# ── ic_open: Pink, hollow rectangle (void/opening) ──────────────
def ic_open():
    img, draw = make_base('#FFB6C1')
    W = (255, 255, 255, 230)
    draw.rectangle([6, 6, 25, 25], outline=W, width=2)
    for y in range(12, 22, 4):
        draw.line([(11, y), (20, y)], fill=(255,255,255,140), width=1)
    save(img, 'ic_open')

# ── ic_louver: Burlywood, 5 horizontal slats ────────────────────
def ic_louver():
    img, draw = make_base('#DEB887')
    for y in [7, 11, 15, 19, 23]:
        draw.rectangle([6, y, 25, y+2],
                        fill=(255,255,255,220))
    save(img, 'ic_louver')

# ── ic_exclude: Red, MDL2 Cancel glyph ──────────────────────────
def ic_exclude():
    img, draw = make_base('#FF6B6B')
    add_glyph(img, draw, 0xE711, font_size=18)
    save(img, 'ic_exclude')

# ── ic_generate: Orange, 3×3 square grid ────────────────────────
def ic_generate():
    img, draw = make_base('#F39C12')
    for row in range(3):
        for col in range(3):
            x = 6 + col * 7
            y = 6 + row * 7
            draw.rectangle([x, y, x+5, y+5],
                            fill=(255,255,255,210))
    save(img, 'ic_generate')

# ── ic_preview: Teal, MDL2 View/Eye glyph ───────────────────────
def ic_preview():
    img, draw = make_base('#16A085')
    add_glyph(img, draw, 0xE8FF, font_size=18)
    save(img, 'ic_preview')

# ── ic_config: Gray, geometric gear ─────────────────────────────
def ic_config():
    img, draw = make_base('#7F8C8D')
    cx, cy = SIZE // 2, SIZE // 2
    outer_r, inner_r, hub_r = 11, 8, 4
    n_teeth = 8
    pts = []
    for i in range(n_teeth * 2):
        angle = math.pi * 2 * i / (n_teeth * 2) - math.pi / 2
        r = outer_r if i % 2 == 0 else inner_r
        pts.append((cx + r * math.cos(angle),
                    cy + r * math.sin(angle)))
    draw.polygon(pts, fill=(255, 255, 255, 215))
    draw.ellipse([cx-hub_r, cy-hub_r, cx+hub_r, cy+hub_r],
                  fill=hex_rgba('#7F8C8D'))
    save(img, 'ic_config')

# ── ic_smartline: Steel blue, diagonal arrow ────────────────────
def ic_smartline():
    img, draw = make_base('#5D8AA8')
    W = (255, 255, 255, 240)
    draw.line([(7, 24), (24, 8)], fill=W, width=3)
    draw.polygon([(24,8),(17,11),(21,15)], fill=W)
    save(img, 'ic_smartline')

# ── ic_clear: Cool gray, MDL2 Delete glyph ──────────────────────
def ic_clear():
    img, draw = make_base('#95A5A6')
    add_glyph(img, draw, 0xE74D, font_size=18)
    save(img, 'ic_clear')

# ── ic_toggle: Blue, MDL2 Eye/View glyph ────────────────────────
def ic_toggle():
    img, draw = make_base('#3498DB')
    add_glyph(img, draw, 0xE7B3, font_size=18)
    save(img, 'ic_toggle')

# ── ic_hline: Steel blue, horizontal arrow (← →) ────────────────
def ic_hline():
    img, draw = make_base('#5D8AA8')
    W = (255, 255, 255, 240)
    cy = SIZE // 2
    draw.line([(5, cy), (26, cy)], fill=W, width=3)
    # left arrowhead
    draw.polygon([(5, cy), (10, cy-3), (10, cy+3)], fill=W)
    # right arrowhead
    draw.polygon([(26, cy), (21, cy-3), (21, cy+3)], fill=W)
    save(img, 'ic_hline')

# ── ic_vline: Purple, vertical arrow (↑ ↓) ──────────────────────
def ic_vline():
    img, draw = make_base('#8A5D8A')
    W = (255, 255, 255, 240)
    cx = SIZE // 2
    draw.line([(cx, 5), (cx, 26)], fill=W, width=3)
    # top arrowhead
    draw.polygon([(cx, 5), (cx-3, 10), (cx+3, 10)], fill=W)
    # bottom arrowhead
    draw.polygon([(cx, 26), (cx-3, 21), (cx+3, 21)], fill=W)
    save(img, 'ic_vline')

# ── ic_hide: Gray, eye with diagonal strike-through ─────────────
def ic_hide():
    img, draw = make_base('#7F8C8D')
    W = (255, 255, 255, 220)
    # simplified eye outline (ellipse)
    draw.ellipse([7, 11, 24, 20], outline=W, width=2)
    draw.ellipse([13, 13, 18, 18], fill=W)
    # strike-through diagonal
    draw.line([(6, 6), (25, 25)], fill=(255, 80, 80, 220), width=2)
    save(img, 'ic_hide')

# ── ic_lock: Orange, MDL2 Lock glyph ────────────────────────────
def ic_lock():
    img, draw = make_base('#E67E22')
    add_glyph(img, draw, 0xE72E, font_size=18)
    save(img, 'ic_lock')

# ── ic_unlock: Green, MDL2 Unlock glyph ─────────────────────────
def ic_unlock():
    img, draw = make_base('#27AE60')
    add_glyph(img, draw, 0xE785, font_size=18)
    save(img, 'ic_unlock')

# ── ic_delete_src: Dark red, MDL2 Delete/Trash glyph ────────────
def ic_delete_src():
    img, draw = make_base('#C0392B')
    add_glyph(img, draw, 0xE74D, font_size=18)  # same glyph as ic_clear but darker red
    save(img, 'ic_delete_src')

# ── Main ─────────────────────────────────────────────────────────
if __name__ == '__main__':
    print(f"Generating icons to: {OUTPUT_DIR}\n")
    ic_glass()
    ic_alum()
    ic_spg()
    ic_open()
    ic_louver()
    ic_exclude()
    ic_generate()
    ic_preview()
    ic_config()
    ic_smartline()
    ic_clear()
    ic_toggle()
    ic_hline()
    ic_vline()
    ic_hide()
    ic_lock()
    ic_unlock()
    ic_delete_src()
    print(f"\nDone. 18 icons generated.")
