import math
from pathlib import Path
from PIL import Image, ImageDraw

REPO_ROOT = Path(__file__).resolve().parent.parent
ORN_DIR = REPO_ROOT / "assets" / "editorial-ornaments"
GIF_DIR = REPO_ROOT / "assets" / "animated-motion"
GIF_DIR.mkdir(parents=True, exist_ok=True)


def save_transparent_gif(frames_rgba, out_path, duration_ms=50):
    """Convert RGBA frames into a crisp transparent looping GIF with disposal=2 (no trails)."""
    pal_frames = []
    for im in frames_rgba:
        # Quantize RGB to 255 colors, reserve index 255 for full transparency
        alpha = im.getchannel("A")
        rgb = im.convert("RGB")
        p_im = rgb.quantize(colors=255, method=Image.Quantize.FASTOCTREE, dither=Image.Dither.NONE)
        mask = Image.eval(alpha, lambda a: 255 if a < 90 else 0)
        p_im.paste(255, mask)
        pal_frames.append(p_im)

    pal_frames[0].save(
        out_path,
        save_all=True,
        append_images=pal_frames[1:],
        duration=duration_ms,
        loop=0,
        transparency=255,
        disposal=2,
        optimize=False,
    )
    print(f"Saved {out_path.name}: {len(pal_frames)} frames, {out_path.stat().st_size // 1024} KB")


# 1. Continuously Spinning Dong Son Bronze Drum (36 frames, 10 deg/frame -> 360 deg seamless loop!)
def make_spinning_drum():
    src = Image.open(ORN_DIR / "dong_son_watermark.png").convert("RGBA").resize((260, 260), Image.Resampling.LANCZOS)
    frames = []
    for i in range(36):
        ang = -i * 10.0
        rot = src.rotate(ang, resample=Image.Resampling.BICUBIC, expand=False)
        frames.append(rot)
    save_transparent_gif(frames, GIF_DIR / "animated_dong_son.gif", duration_ms=65)


# 2. Continuously Waving Red-Gold Vietnam Flag (24 frames, sinusoidal cloth ripple!)
def make_waving_flag():
    W, H = 220, 170
    frames = []
    for f in range(24):
        phase = (f / 24.0) * 2 * math.pi
        im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        # Golden flagpole
        d.line([(26, 20), (26, 155)], fill=(250, 204, 21, 255), width=5)
        d.ellipse([(20, 12), (32, 24)], fill=(254, 240, 138, 255))

        # Waving cloth columns
        flag_x0, flag_w, flag_h = 30, 162, 102
        top_pts = []
        bot_pts = []
        for dx in range(0, flag_w + 1, 3):
            amp = (dx / flag_w) * 11.0
            dy = math.sin((dx / flag_w) * 2.4 * math.pi - phase) * amp
            top_pts.append((flag_x0 + dx, 28 + dy))
            bot_pts.append((flag_x0 + dx, 28 + flag_h + dy))
        poly = top_pts + list(reversed(bot_pts))
        d.polygon(poly, fill=(215, 28, 32, 255), outline=(250, 204, 21, 255))

        # Subtle cloth fold highlight bands
        for dx in range(12, flag_w - 6, 6):
            slope = math.cos((dx / flag_w) * 2.4 * math.pi - phase)
            if slope > 0.35:
                amp = (dx / flag_w) * 11.0
                dy = math.sin((dx / flag_w) * 2.4 * math.pi - phase) * amp
                d.line([(flag_x0 + dx, 31 + dy), (flag_x0 + dx, 25 + flag_h + dy)], fill=(248, 80, 70, 110), width=3)

        # Golden 5-pointed star riding the wave!
        scx = flag_x0 + flag_w * 0.48
        s_amp = 0.48 * 11.0
        scy = 28 + flag_h * 0.50 + math.sin(0.48 * 2.4 * math.pi - phase) * s_amp
        star_pts = []
        for k in range(10):
            a = math.radians(-90 + k * 36)
            r = 25 if k % 2 == 0 else 10
            star_pts.append((scx + r * math.cos(a), scy + r * math.sin(a)))
        d.polygon(star_pts, fill=(250, 204, 21, 255))
        frames.append(im)
    save_transparent_gif(frames, GIF_DIR / "animated_flag_wave.gif", duration_ms=55)


# 3. Flying Golden Peace Dove (24 frames, wing flap + gentle soaring bob!)
def make_flying_dove():
    W, H = 200, 160
    frames = []
    for f in range(24):
        t = (f / 24.0) * 2 * math.pi
        flap = math.sin(t)          # -1 .. +1 wing beat
        bob = math.cos(t) * 8.0     # vertical soaring motion
        im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)

        cy = 86 + bob
        # Back wing
        bw_tip_y = cy - 42 * flap - 14
        d.polygon([(78, cy - 6), (52, bw_tip_y), (108, cy - 12)], fill=(234, 179, 8, 255), outline=(152, 24, 28, 255))
        # Body & tail
        body = [
            (32, cy + 16), (62, cy + 4), (104, cy - 6), (146, cy - 18),
            (164, cy - 22), (148, cy - 6), (118, cy + 12), (76, cy + 20)
        ]
        d.polygon(body, fill=(250, 204, 21, 255), outline=(152, 24, 28, 255))
        # Front wing (larger dramatic flap)
        fw_tip_y = cy - 52 * flap - 8
        fw_tip_x = 68 - 10 * flap
        d.polygon([(86, cy + 2), (fw_tip_x, fw_tip_y), (118, cy - 6)], fill=(254, 240, 138, 255), outline=(152, 24, 28, 255))
        # Beak & eye
        d.polygon([(162, cy - 20), (176, cy - 23), (164, cy - 14)], fill=(254, 240, 138, 255))
        d.ellipse([(146, cy - 20), (151, cy - 15)], fill=(152, 24, 28, 255))
        frames.append(im)
    save_transparent_gif(frames, GIF_DIR / "animated_dove_fly.gif", duration_ms=50)


# 4. Pulsing & Rotating Radiant Star Crest (24 frames)
def make_pulsing_star():
    src = Image.open(ORN_DIR / "gold_star_crest.png").convert("RGBA")
    W, H = 200, 200
    frames = []
    for f in range(24):
        t = (f / 24.0) * 2 * math.pi
        scale = 0.88 + 0.10 * math.sin(t)
        sz = int(W * scale)
        ang = f * 15.0  # smooth 360 rotation
        im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        # Outer rotating sunburst ring
        for k in range(16):
            a = math.radians(k * 22.5 + ang * 0.5)
            r1 = 58
            r2 = 82 + 12 * math.sin(t + k)
            d.line([(100 + r1 * math.cos(a), 100 + r1 * math.sin(a)),
                    (100 + r2 * math.cos(a), 100 + r2 * math.sin(a))], fill=(250, 204, 21, 210), width=3)
        scaled = src.resize((sz, sz), Image.Resampling.LANCZOS)
        off = (W - sz) // 2
        im.alpha_composite(scaled, (off, off))
        frames.append(im)
    save_transparent_gif(frames, GIF_DIR / "animated_star_pulse.gif", duration_ms=60)


# 5. Continuously Rising Delicate Golden Cinema Sparks (30 frames, high-res 640x520, tiny pinpoint sparks!)
def make_rising_embers():
    W, H = 640, 520
    seeds = [((i * 113 + 37) % W, (i * 89 + 29) % H, 1.8 + (i % 3) * 0.9, 1 + (i % 2)) for i in range(28)]
    frames = []
    for f in range(30):
        frac = f / 30.0
        im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        for idx, (x0, y0, r, spd) in enumerate(seeds):
            y = (y0 - frac * H * spd) % H
            x = (x0 + math.sin(frac * 2 * math.pi + idx) * 18 + frac * 65) % W
            col = (254, 240, 138, 230) if idx % 2 == 0 else (250, 204, 21, 210)
            d.ellipse([(x - r, y - r), (x + r, y + r)], fill=col)
            if idx % 3 == 0:
                # Tiny crisp 4-point twinkle cross
                d.line([(x - r * 2.2, y), (x + r * 2.2, y)], fill=(254, 249, 195, 200), width=1)
                d.line([(x, y - r * 2.2), (x, y + r * 2.2)], fill=(254, 249, 195, 200), width=1)
        frames.append(im)
    save_transparent_gif(frames, GIF_DIR / "animated_embers_float.gif", duration_ms=55)


if __name__ == "__main__":
    make_spinning_drum()
    make_waving_flag()
    make_flying_dove()
    make_pulsing_star()
    make_rising_embers()
    print("ALL 5 ANIMATED TRANSPARENT GIFS READY!")
