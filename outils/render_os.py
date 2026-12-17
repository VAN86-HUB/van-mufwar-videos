#!/usr/bin/env python3
"""Rendu d'une vidéo TikTok « Astuce Windows » (1080x1920, 30 s) : scène de bureau Windows
(Bloc-notes + formulaire + panneau du presse-papiers Win+V), avec les thèmes, la musique
et l'écran d'abonnement de render.py.
Usage : python3 outils/render_os.py specs/X.json videos/X.mp4
Champs : theme, music, cta_style, badge, hook, question, steps [{at, text, keys|path}],
result_caption, explain [[texte, couleur]], cta, comment_cta, next,
doc_title, doc_lines (3 lignes copiées dans l'ordre), form_title, form_fields, paste_field,
paste_item (index dans doc_lines de l'élément collé).
"""
import json, math, os, re, subprocess, sys, wave
import numpy as np
from PIL import Image, ImageDraw, ImageFilter
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import render as R

W, H, FPS = R.W, R.H, R.FPS
ease, rgba = R.ease, R.rgba

# thème « fluent » : bleu Windows 11, propre à cette série
FLUENT = dict(
    bg=("dgrad", (0, 103, 192), (12, 18, 58)), pattern="dots", pattern_color=(255, 255, 255, 22),
    badge_bg=(255, 255, 255), badge_fg=(0, 84, 166), badge_text="ASTUCE WINDOWS", font="inter",
    cap_fg=(255, 255, 255), accent=(255, 210, 80), accent2=(130, 210, 255), accent3=(150, 245, 190),
    cap_style="pill", cap_box=(0, 30, 80, 200), cap_anim="slide",
    key_bg=(255, 255, 255), key_fg=(0, 60, 130), key_shadow=(0, 50, 110), path_bg=(255, 210, 80), path_fg=(20, 30, 60),
    cta_style="bar", music="electro", cta_bg=(8, 16, 52), cta_btn=(0, 120, 215), sig_fg=(255, 255, 255, 220))

SX0, SY0, SX1, SY1 = 50, 660, 1030, 1640   # écran
TASK = 64                                  # barre des tâches
ACC = (0, 120, 215)

def ui(sz, bold=False): return R.font(sz, bold, family="inter")

def wallpaper():
    w, h = SX1 - SX0, SY1 - SY0
    yy, xx = np.mgrid[0:h, 0:w]
    k = np.clip((xx / w * 0.5 + yy / h) / 1.5, 0, 1)
    c1, c2 = np.array((30, 110, 200), float), np.array((8, 24, 70), float)
    arr = (c1 * (1 - k[..., None]) + c2 * k[..., None]).astype(np.uint8)
    im = Image.fromarray(arr).convert("RGBA")
    ov = Image.new("RGBA", (w, h), (0, 0, 0, 0)); d = ImageDraw.Draw(ov)
    for i, (cx, cy, r, c) in enumerate([(w * .7, h * .45, 330, (120, 200, 255, 90)), (w * .55, h * .55, 230, (60, 150, 255, 110)),
                                        (w * .82, h * .6, 180, (180, 230, 255, 70))]):
        d.ellipse([cx - r, cy - r * .7, cx + r, cy + r * .7], fill=c)
    im = Image.alpha_composite(im, ov.filter(ImageFilter.GaussianBlur(40)))
    return im

def cursor(d, x, y, a=1.0):
    pts = [(x, y), (x, y + 44), (x + 11, y + 33), (x + 20, y + 52), (x + 28, y + 48), (x + 19, y + 30), (x + 33, y + 30)]
    d.polygon(pts, fill=(255, 255, 255, int(255 * a)), outline=(0, 0, 0, int(255 * a)))

def lerp(a, b, k): return a + (b - a) * k
def split_lv(txt):  # « Libellé : valeur » (espace normale ou insécable avant les deux-points)
    p = re.split(r"\s:\s", txt, maxsplit=1); return (p + [""])[:2]
def mix(c, base, a): return tuple(int(b + (x - b) * a) for x, b in zip(c[:3], base[:3]))

def main(spec_path, out_path):
    s = json.load(open(spec_path, encoding="utf-8"))
    TH = R.get_theme(None); TH.update(FLUENT); TH.update(s.get("theme_over", {}))
    R.TH = TH; R.DISPLAY = TH["font"]
    T = s.get("duration", 30)
    t_q, t_res, t_exp, t_cta = 3.5, s.get("t_res", 15.6), 18.6, 25.5
    steps = s["steps"]; lines = s["doc_lines"]; n = len(lines)
    tl = s["times"]  # instants de l'animation
    bg = R.build_background(TH); wp = wallpaper()
    cap_y = 200
    _tmp = ImageDraw.Draw(Image.new("RGB", (10, 10)))
    exp_size = 46
    while exp_size > 30:
        hh = sum(len(R.wrap(_tmp, R.safe(x), R.dfont(exp_size), W - 150)) * int(exp_size * 1.28) + 8 for x, _ in s["explain"])
        if cap_y + hh <= SY0 - 40: break
        exp_size -= 2
    cols = {"yellow": TH["accent"], "blue": TH["accent2"], "green": TH["accent3"], "white": TH["cap_fg"]}

    # géométrie
    NX0, NY0, NX1, NY1 = SX0 + 40, SY0 + 40, SX1 - 40, SY0 + 360         # Bloc-notes
    FX0, FY0, FX1, FY1 = SX0 + 40, SY0 + 400, SX1 - 260, SY1 - TASK - 40  # formulaire
    PX0, PY0, PX1, PY1 = SX1 - 470, SY0 + 230, SX1 - 30, SY1 - TASK - 20  # panneau Win+V
    item_h, item_gap = 118, 14
    def item_box(i):  # i = position dans le panneau (0 = plus récent)
        y0 = PY0 + 120 + i * (item_h + item_gap)
        return PX0 + 22, y0, PX1 - 22, y0 + item_h
    hist = list(reversed(range(n)))  # ordre affiché : plus récent en haut
    pick_pos = hist.index(s["paste_item"])
    btn = (PX0 + 120, PY0 + 330, PX1 - 120, PY0 + 400)

    def screen(t):
        L = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        L.paste(wp, (SX0, SY0))
        d = ImageDraw.Draw(L)
        # cadre du moniteur
        d.rounded_rectangle([SX0 - 18, SY0 - 18, SX1 + 18, SY1 + 18], 26, outline=(22, 22, 28), width=18)
        # barre des tâches
        d.rectangle([SX0, SY1 - TASK, SX1, SY1], fill=(32, 32, 40, 235))
        cx = (SX0 + SX1) / 2 - 150
        for k in range(6):
            x = cx + k * 58
            if k == 0:  # bouton Démarrer (4 carreaux)
                for a in range(2):
                    for b in range(2): d.rectangle([x + 6 + a * 17, SY1 - 48 + b * 17, x + 21 + a * 17, SY1 - 33 + b * 17], fill=(80, 170, 255))
            else:
                d.rounded_rectangle([x + 4, SY1 - 50, x + 40, SY1 - 14], 8, fill=[(255, 200, 60), (70, 140, 230), (40, 170, 90), (230, 90, 60), (150, 110, 230)][k - 1])
        d.text((SX1 - 110, SY1 - 46), "06:00", font=ui(24), fill=(240, 240, 240))
        # Bloc-notes
        d.rounded_rectangle([NX0, NY0, NX1, NY1], 14, fill=(250, 250, 250), outline=(200, 200, 205))
        d.rounded_rectangle([NX0, NY0, NX1, NY0 + 52], 14, fill=(236, 238, 242)); d.rectangle([NX0, NY0 + 30, NX1, NY0 + 52], fill=(236, 238, 242))
        d.text((NX0 + 22, NY0 + 13), s["doc_title"], font=ui(24), fill=(40, 40, 40))
        for k, sym in enumerate(("—", "☐", "✕")):
            d.text((NX1 - 150 + k * 50, NY0 + 10), sym, font=R.font(24), fill=(60, 60, 60))
        fl = ui(31)
        for i, ln in enumerate(lines):
            y = NY0 + 85 + i * 82
            ts = tl["copy"][i]
            if ts <= t < ts + 1.0:  # sélection puis Ctrl+C
                k = ease((t - ts) / 0.45); wsel = d.textlength(ln, font=fl) * k
                d.rectangle([NX0 + 26, y - 6, NX0 + 34 + wsel, y + 44], fill=(0, 120, 215))
                d.text((NX0 + 30, y), ln, font=fl, fill=(255, 255, 255) if k > 0.5 else (30, 30, 30))
            else:
                d.text((NX0 + 30, y), ln, font=fl, fill=(30, 30, 30))
            if ts + 0.5 <= t < ts + 1.3:  # bulle « Copié »
                a = min(1, (t - ts - 0.5) / 0.15) * min(1, (ts + 1.3 - t) / 0.2)
                bx = NX1 - 210; d.rounded_rectangle([bx, y - 4, bx + 170, y + 44], 22, fill=rgba((16, 124, 16), a))
                d.text((bx + 22, y + 4), "Copié !", font=ui(28, True), fill=(255, 255, 255, int(255 * a)))
        # formulaire
        d.rounded_rectangle([FX0, FY0, FX1, FY1], 14, fill=(255, 255, 255), outline=(200, 200, 205))
        d.rounded_rectangle([FX0, FY0, FX1, FY0 + 52], 14, fill=(0, 103, 192)); d.rectangle([FX0, FY0 + 30, FX1, FY0 + 52], fill=(0, 103, 192))
        d.text((FX0 + 22, FY0 + 12), s["form_title"], font=ui(25, True), fill=(255, 255, 255))
        for i, lab in enumerate(s["form_fields"]):
            y = FY0 + 82 + i * 128
            d.text((FX0 + 26, y), lab, font=ui(24, True), fill=(60, 60, 70))
            bx0, by0, bx1, by1 = FX0 + 26, y + 36, FX1 - 26, y + 96
            active = (i == s["paste_field"] and tl["focus"] <= t)
            d.rounded_rectangle([bx0, by0, bx1, by1], 8, fill=(250, 250, 252), outline=ACC if active else (190, 190, 200), width=3 if active else 2)
            val = ""
            if i == s["paste_field"] and t >= tl["paste"]:
                val = split_lv(lines[s["paste_item"]])[1]
                k = ease((t - tl["paste"]) / 0.3)
                d.rounded_rectangle([bx0 + 4, by0 + 4, bx0 + 4 + (bx1 - bx0 - 8) * k, by1 - 4], 6, fill=(255, 243, 176)) if t < tl["paste"] + 1.6 else None
            vf = ui(27)
            while d.textlength(val, font=vf) > bx1 - bx0 - 30 and vf.size > 16: vf = ui(vf.size - 1)
            d.text((bx0 + 14, by0 + 14), val, font=vf, fill=(20, 20, 30))
            if active and int(t * 2.5) % 2 == 0:
                cx_ = bx0 + 16 + d.textlength(val, font=vf); d.line([cx_, by0 + 12, cx_, by1 - 12], fill=(20, 20, 30), width=2)
        # panneau Win+V
        if tl["panel"] <= t < tl["close"] + 0.3:
            k = ease((t - tl["panel"]) / 0.35) if t < tl["close"] else 1 - ease((t - tl["close"]) / 0.3)
            P = Image.new("RGBA", (W, H), (0, 0, 0, 0)); pd = ImageDraw.Draw(P)
            pd.rounded_rectangle([PX0 + 6, PY0 + 14, PX1 + 6, PY1 + 14], 18, fill=(0, 0, 0, 90))
            pd.rounded_rectangle([PX0, PY0, PX1, PY1], 18, fill=(40, 40, 46, 250), outline=(80, 80, 90))
            for j, ic in enumerate(("☺", "GIF", "Ω", "▤")):
                xx = PX0 + 30 + j * 80; on = (j == 3)
                if on: pd.rounded_rectangle([xx - 12, PY0 + 18, xx + 58, PY0 + 60], 8, fill=(70, 70, 80))
                pd.text((xx, PY0 + 24), ic, font=R.font(24, True), fill=(120, 190, 255) if on else (200, 200, 205))
            pd.text((PX0 + 24, PY0 + 76), "Presse-papiers", font=ui(27, True), fill=(245, 245, 245))
            if t < tl["enable"] + 0.3:  # historique désactivé
                pd.text((PX0 + 30, PY0 + 160), "Historique désactivé", font=ui(28, True), fill=(240, 240, 240))
                for j, ln in enumerate(("Active-le pour voir tout", "ce que tu as copié.")):
                    pd.text((PX0 + 30, PY0 + 210 + j * 38), ln, font=ui(25), fill=(190, 190, 200))
                pressed = tl["enable"] <= t
                pd.rounded_rectangle(btn, 10, fill=(0, 90, 170) if pressed else ACC)
                bf = ui(28, True); bw = pd.textlength("Activer", font=bf)
                pd.text(((btn[0] + btn[2] - bw) / 2, btn[1] + 18), "Activer", font=bf, fill=(255, 255, 255))
            else:
                pd.text((PX1 - 150, PY0 + 80), "Tout effacer", font=ui(22), fill=(120, 190, 255))
                for pos, idx in enumerate(hist):
                    at = tl["enable"] + 0.35 + pos * 0.15
                    if t < at: continue
                    a = ease((t - at) / 0.3); x0, y0, x1, y1 = item_box(pos)
                    picked = pos == pick_pos and t >= tl["pick"]
                    hover = pos == pick_pos and t >= tl["pick"] - 0.6
                    fill = (0, 95, 184) if picked else ((70, 70, 82) if hover else (56, 56, 64))
                    PB = (40, 40, 46); y0 += (1 - a) * 30; y1 += (1 - a) * 30
                    pd.rounded_rectangle([x0, y0, x1, y1], 10, fill=mix(fill, PB, a))
                    lab, val = split_lv(lines[idx])
                    pd.text((x0 + 20, y0 + 14), lab, font=ui(24), fill=mix((180, 200, 230) if not picked else (220, 235, 255), PB, a))
                    vf = ui(32, True)
                    while pd.textlength(val, font=vf) > x1 - x0 - 70 and vf.size > 18: vf = ui(vf.size - 1)
                    pd.text((x0 + 20, y0 + 56), val, font=vf, fill=mix((255, 255, 255), PB, a))
                    pd.text((x1 - 50, y0 + 8), "···", font=ui(28, True), fill=mix((200, 200, 210), PB, a))
                    if pos == 0: pd.text((x0 + 20, y0 + 92), "", font=ui(18))
            if k < 1:
                P.putalpha(P.getchannel("A").point(lambda v: int(v * k)))
                tmp = Image.new("RGBA", (W, H), (0, 0, 0, 0)); tmp.paste(P, (0, int((1 - k) * 60)), P); P = tmp
            L = Image.alpha_composite(L, P); d = ImageDraw.Draw(L)
        # curseur de souris
        path = tl["mouse"]  # [[t, x, y], ...]
        if path and path[0][0] <= t < tl["close"] + 0.6:
            for (ta, xa, ya), (tb, xb, yb) in zip(path, path[1:] + [path[-1]]):
                if ta <= t < tb or tb == ta:
                    k = ease((t - ta) / max(0.01, tb - ta)) if tb > ta else 1
                    mx, my = lerp(xa, xb, k), lerp(ya, yb, k); break
            else: mx, my = path[-1][1], path[-1][2]
            for tc in (tl["enable"], tl["pick"]):
                if tc <= t < tc + 0.35:
                    r = 10 + 40 * (t - tc) / 0.35; d.ellipse([mx - r, my - r, mx + r, my + r], outline=(255, 255, 255, int(200 * (1 - (t - tc) / 0.35))), width=4)
            cursor(d, mx, my)
        return L

    proc = subprocess.Popen(["ffmpeg", "-y", "-loglevel", "error", "-f", "rawvideo", "-pix_fmt", "rgb24",
                             "-s", f"{W}x{H}", "-r", str(FPS), "-i", "-", "-c:v", "libx264", "-preset", "veryfast",
                             "-pix_fmt", "yuv420p", "-crf", "20", "silent.mp4"], stdin=subprocess.PIPE)
    def cur_step(t):
        c = None
        for st in steps:
            if t >= st["at"]: c = st
        return c
    for fi in range(int(T * FPS)):
        t = fi / FPS
        im = bg.copy()
        scr = screen(t); k = ease(t / 0.9)
        if k < 1:  # entrée : zoom depuis le centre
            sc = 0.7 + 0.3 * k; cx, cy = W / 2, (SY0 + SY1) / 2
            ws = scr.resize((int(W * sc), int(H * sc)), Image.BILINEAR)
            tmp = Image.new("RGBA", (W, H), (0, 0, 0, 0)); tmp.paste(ws, (int(cx - cx * sc), int(cy - cy * sc)))
            tmp.putalpha(tmp.getchannel("A").point(lambda v: int(v * k))); scr = tmp
        im = Image.alpha_composite(im, scr)
        ov = Image.new("RGBA", (W, H), (0, 0, 0, 0)); d = ImageDraw.Draw(ov)
        bt = s.get("badge", TH["badge_text"]); bf = R.dfont(38); tw = d.textlength(bt, font=bf)
        d.rounded_rectangle([W / 2 - tw / 2 - 40, 80, W / 2 + tw / 2 + 40, 146], 33, fill=TH["badge_bg"])
        d.text(((W - tw) / 2, 88), bt, font=bf, fill=TH["badge_fg"])
        if t < t_q:
            R.caption(d, s["hook"], cap_y, 68, TH["accent"], ease(t / 0.4), prog=t / 1.0)
        elif t < steps[0]["at"]:
            R.caption(d, s["question"], cap_y, 60, TH["cap_fg"], ease((t - t_q) / 0.4), prog=(t - t_q) / 1.0)
        elif t < t_res:
            st = cur_step(t); a = ease((t - st["at"]) / 0.4)
            yy = R.caption(d, st["text"], cap_y, 54, TH["cap_fg"], a, prog=(t - st["at"]) / 0.8)
            if st.get("keys"): R.chips(d, st["keys"], yy + 24, "keys", a)
            elif st.get("path"): R.chips(d, st["path"], yy + 20, "path", a)
        elif t < t_exp:
            R.caption(d, s["result_caption"], cap_y, 64, TH["accent"], ease((t - t_res) / 0.4), prog=(t - t_res) / 1.0)
        elif t < t_cta:
            yy = cap_y
            for i, (txt, col) in enumerate(s["explain"]):
                a = ease((t - t_exp - i * 1.4) / 0.5)
                yy = R.caption(d, txt, yy, exp_size, cols.get(col, TH["cap_fg"]), a, prog=(t - t_exp - i * 1.4) / 0.8) + 8 if a > 0 else yy + 70
        else:
            a = ease((t - t_cta) / 0.5)
            im = Image.alpha_composite(im, ov)
            ov = Image.new("RGBA", (W, H), rgba(TH["cta_bg"], 0.94 * a)); d = ImageDraw.Draw(ov)
            R.draw_cta(d, s, s.get("cta_style", TH["cta_style"]), t - t_cta, a)
        sig = "Ingénieur Van MUFWAR"; fs = R.dfont(34)
        d.text(((W - d.textlength(sig, font=fs)) / 2, H - 200), sig, font=fs, fill=TH["sig_fg"])
        im = Image.alpha_composite(im, ov).convert("RGB")
        proc.stdin.write(im.tobytes())
    proc.stdin.close(); proc.wait()

    rng = np.random.default_rng(3); SR = R.SR
    audio = R.MUSIC.get(s.get("music", TH["music"]), R.MUSIC["lofi"])(T, rng)
    n_ = int(T * SR); audio = np.resize(audio, n_) if len(audio) != n_ else audio
    fade = np.ones(n_); fl = int(1.5 * SR); fade[:fl] = np.linspace(0, 1, fl); fade[-fl:] = np.linspace(1, 0, fl)
    audio = audio * fade; audio = audio / (np.max(np.abs(audio)) + 1e-9) * 0.5
    for tc in [*tl["copy"], tl["panel"], tl["enable"], tl["pick"]]:  # petits « clics » synthétisés
        i0 = int((tc + 0.05) * SR); m = int(0.03 * SR)
        if i0 + m < n_: audio[i0:i0 + m] += 0.25 * np.sin(np.arange(m) * 2 * np.pi * 2400 / SR) * np.linspace(1, 0, m)
    audio = np.clip(audio, -0.98, 0.98)
    with wave.open("music.wav", "wb") as wf:
        wf.setnchannels(1); wf.setsampwidth(2); wf.setframerate(SR); wf.writeframes((audio * 32767).astype(np.int16).tobytes())
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-i", "silent.mp4", "-i", "music.wav", "-c:v", "copy",
                    "-c:a", "aac", "-b:a", "160k", "-shortest", "-movflags", "+faststart", out_path], check=True)
    for f in ("silent.mp4", "music.wav"):
        try: os.remove(f)
        except OSError: pass

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
