import sqlite3, io, os, re, math, textwrap, urllib.request, json, bisect
import datetime as dt
from functools import lru_cache
from urllib.parse import quote
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from PIL import Image, ImageDraw, ImageFont, ImageColor, ImageChops

try:
    import gspread
    HAS_GSPREAD = True
except ImportError:
    HAS_GSPREAD = False

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = "riwayat_cuaca.db"

DAFTAR_FORECASTER = [
    "Arimi Pratiwi", "Frankie Rizky Stevent", "Hani Setyaning Rahayu",
    "Naufal Pramudya Irawan", "Nike Noermasari", "Rinaldi", "Riri Febriani",
    "Roni Ridwan", "Sayid Mahadir", "Supandi Nikolas", "Virginia Rumimpunu",
    "Wisnu Wijaksana", "Arinta",
]

HARI_INDO = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"]
BULAN_INDO = ["Januari", "Februari", "Maret", "April", "Mei", "Juni",
              "Juli", "Agustus", "September", "Oktober", "November", "Desember"]

try:
    from .common import tgl_indo, fetch_cuaca_bmkg, BANDARA_ADM4_MAP
except Exception:
    BANDARA_ADM4_MAP = {
        "Bandara Djalaluddin, Gorontalo (GTO/WAMG)": "75.01.03.2001",
        "Bandara Panua, Pohuwato (WAFZ)": "75.04.04.2001",
    }

    def tgl_indo(tgl, format_tipe="d B Y"):
        return f"{tgl.day} {BULAN_INDO[tgl.month - 1]} {tgl.year}"

    def fetch_cuaca_bmkg(adm4):
        try:
            req = urllib.request.Request(f"https://api.bmkg.go.id/publik/prakiraan-cuaca?adm4={adm4}", headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=10) as r:
                return json.loads(r.read().decode("utf-8")), None
        except Exception as e:
            return None, str(e)


def _format_hari_tgl_indo(dtime: dt.datetime) -> str:
    hari = HARI_INDO[dtime.isoweekday() % 7]
    bulan = BULAN_INDO[dtime.month - 1]
    return f"{hari}, {dtime.day:02d} {bulan} {dtime.year}"


# ==============================================================================
# 1. HELPER WAKTU ICAO, FONT & GRAFIS FLYER
# ==============================================================================
def format_valid_icao(tgl: dt.date, j_awal: dt.time, j_akhir: dt.time) -> tuple[str, dt.datetime]:
    s, e = dt.datetime.combine(tgl, j_awal), dt.datetime.combine(tgl, j_akhir)
    if e <= s:
        e += dt.timedelta(days=1)
    return f"{s:%d%H%M}/{e:%d%H%M}", e


def _font(size: int, bold: bool = False, mono: bool = False):
    cands = ([r"C:\Windows\Fonts\consolab.ttf" if bold else r"C:\Windows\Fonts\consola.ttf",
              "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf"]
             if mono else
             [r"C:\Windows\Fonts\arialbd.ttf" if bold else r"C:\Windows\Fonts\arial.ttf",
              "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"])
    for p in cands:
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, int(size))
            except Exception:
                pass
    return ImageFont.load_default()


def _center(draw, cx, cy, txt, font, fill="#102542"):
    b = draw.textbbox((0, 0), str(txt), font=font)
    draw.text((int(cx - (b[2] - b[0]) / 2), int(cy - (b[3] - b[1]) / 2)), str(txt), font=font, fill=fill)


def _fit_font(draw, txt, max_w, start=28, minimum=13, bold=True):
    for sz in range(int(start), int(minimum) - 1, -1):
        f = _font(sz, bold)
        if draw.textbbox((0, 0), str(txt), font=f)[2] <= max_w:
            return f
    return _font(minimum, bold)


def _card_header(draw, x1, y1, x2, h, title, fill, motif=True):
    draw.rounded_rectangle((x1, y1, x2, y1 + h), radius=14, fill=fill)
    draw.rectangle((x1, y1 + h - 12, x2, y1 + h), fill=fill)
    pad = 16
    if motif:
        cell = max(2, (h - 14) // len(KARAWO_GRID))
        m = cell * len(KARAWO_GRID)
        for mx in (x1 + 10, x2 - 10 - m):
            _draw_karawo(draw, mx, y1 + (h - m) // 2, cell, PAL_KRW_GELAP)
        pad = 2 * (10 + m + 8)
    _center(draw, (x1 + x2) // 2, y1 + h // 2, title, _fit_font(draw, title, (x2 - x1) - pad, 18, 12, True), "#FFFFFF")


def _fill_box_text(draw, box, text, max_f=34, min_f=18, mono=True, fill="#102542"):
    x1, y1, x2, y2 = box
    aw, ah = max(50, x2 - x1), max(40, y2 - y1)

    def wrap_px(raw, fnt):
        out = []
        for para in str(raw).splitlines():
            words = para.split(" ")
            cur = words[0] if words else ""
            for w in words[1:]:
                if draw.textbbox((0, 0), f"{cur} {w}", font=fnt)[2] <= aw:
                    cur = f"{cur} {w}"
                else:
                    out.append(cur)
                    cur = w
            out.append(cur)
        return out

    f_best, l_best, lh_best = _font(min_f, True, mono), [str(text)], min_f + 8
    for sz in range(max_f, min_f - 1, -1):
        fnt = _font(sz, True, mono)
        lines, lh = wrap_px(text, fnt), int(sz * 1.32)
        if len(lines) * lh <= ah:
            f_best, l_best, lh_best = fnt, lines, lh
            break

    yc = y1
    for ln in l_best:
        if yc + lh_best > y2 + 6:
            break
        draw.text((x1, yc), ln, font=f_best, fill=fill)
        yc += lh_best


def _draw_bmkg_logo(base, draw, x, y, width=82):
    lp = os.path.join(BASE_DIR, "logo_bmkg.png")
    if os.path.exists(lp):
        try:
            lg = Image.open(lp).convert("RGBA")
            lg = lg.resize((width, int(width * lg.height / max(1, lg.width))), Image.Resampling.LANCZOS)
            base.paste(lg, (x, y), lg)
            return
        except Exception:
            pass
    r, cx = int(width * 0.44), x + width // 2
    cy = y + r + 2
    draw.ellipse((cx - r - 2, cy - r - 2, cx + r + 2, cy + r + 2), fill="#FFFFFF")
    d = r * 6
    emb = Image.new("RGBA", (d, d), (255, 255, 255, 0))
    ed = ImageDraw.Draw(emb)
    ed.rectangle((0, 0, d, int(d * 0.56)), fill="#0072BC")
    ed.line((d // 2, 0, d // 2, int(d * 0.56)), fill="#FFFFFF", width=3)
    for f1, f2 in [(0.22, 0.78), (0.06, 0.94)]:
        ed.ellipse((int(d * f1), 0, int(d * f2), d), outline="#FFFFFF", width=3)
    for wy in (0.14, 0.30):
        ed.arc((-int(d * 0.2), int(d * wy), int(d * 1.2), int(d * (wy + 0.28))), 0, 180, fill="#FFFFFF", width=3)
    ed.rectangle((0, int(d * 0.54), d, d), fill="#FFFFFF")
    for wy in (0.56, 0.70, 0.84):
        yt, yb = int(d * wy), int(d * (wy + 0.08))
        pts = [(px, yt + int(math.sin(px / d * 2 * math.pi) * 18)) for px in range(0, d + 8, 8)] + \
              [(px, yb + int(math.sin(px / d * 2 * math.pi) * 18)) for px in range(d, -8, -8)]
        ed.polygon(pts, fill="#009A44")
    msk = Image.new("L", (d, d), 0)
    ImageDraw.Draw(msk).ellipse((0, 0, d - 1, d - 1), fill=255)
    emb.putalpha(msk)
    emb_s = emb.resize((r * 2, r * 2), Image.Resampling.LANCZOS)
    base.paste(emb_s, (cx - r, cy - r), emb_s)
    draw.ellipse((cx - r, cy - r, cx + r, cy + r), outline="#005A9C", width=2)
    _center(draw, cx, cy + r + int(width * 0.15), "BMKG", _font(int(width * 0.22), True), "#FFFFFF")


def _draw_footer_bar(draw, W, y_top):
    draw.rounded_rectangle((52, y_top, W - 52, y_top + 62), radius=30, fill="#0B3D6E", outline="#2DB37A", width=3)
    for i, (ico, col, lbl) in enumerate([("▶", "#E53935", "BMKG Gorontalo"), ("◎", "#D81B60", "@infocuaca_gorontalo"), ("f", "#1E88E5", "BMKG Provinsi Gorontalo")]):
        sxb = 88 + i * 325
        draw.ellipse((sxb, y_top + 13, sxb + 36, y_top + 49), fill=col)
        _center(draw, sxb + 18, y_top + 31, ico, _font(18, True), "#FFFFFF")
        draw.text((sxb + 46, y_top + 20), lbl, font=_fit_font(draw, lbl, 218 if i == 2 else 262, 18, 13, True), fill="#FFFFFF")


# ==============================================================================
# 2. MOTIF KARAWO (GORONTALO) • PALET BIRU–PUTIH–HIJAU
# ==============================================================================
KRW_BIRU_TUA, KRW_BIRU, KRW_TOSKA = "#0B3D6E", "#1565C0", "#0E8A7E"
KRW_HIJAU, KRW_MINT, KRW_PUTIH = "#1B8A4C", "#9EE2BF", "#FFFFFF"

KARAWO_GRID = (
    ".....a.....",
    "....aba....",
    "...a.c.a...",
    "..a.ccc.a..",
    ".a.c.d.c.a.",
    "abccdddccba",
    ".a.c.d.c.a.",
    "..a.ccc.a..",
    "...a.c.a...",
    "....aba....",
    ".....a.....",
)
KARAWO_MINI = ("..a..", ".aba.", "abcba", ".aba.", "..a..")
PAL_KRW_TERANG = {"a": KRW_BIRU, "b": KRW_HIJAU, "c": KRW_TOSKA, "d": KRW_BIRU_TUA}
PAL_KRW_GELAP = {"a": "#FFFFFF", "b": "#A7F3D0", "c": "#BAE6FD", "d": "#FFFFFF"}


def _rgba(col, alpha=255):
    return ImageColor.getrgb(col)[:3] + (int(alpha),)


def _svg_url(svg: str) -> str:
    return 'url("data:image/svg+xml,' + quote(svg, safe="") + '")'


def _karawo_rects(grid, cell, ox, oy, pal) -> str:
    return "".join(f"<rect x='{ox + c * cell}' y='{oy + r * cell}' width='{cell - 0.4:.1f}' height='{cell - 0.4:.1f}' fill='{pal[ch]}'/>"
                   for r, row in enumerate(grid) for c, ch in enumerate(row) if ch in pal)


def _karawo_svg(grid=KARAWO_GRID, cell=3, gap=8, pal=PAL_KRW_TERANG, opacity=1.0, stitch=True, corner=True) -> str:
    size = len(grid) * cell + gap * 2
    m = size / 2
    extra = ""
    if stitch:
        extra += (f"<path d='M0 {m} H{gap - 2} M{size - gap + 2} {m} H{size} M{m} 0 V{gap - 2} M{m} {size - gap + 2} V{size}' "
                  f"stroke='{pal['b']}' stroke-width='1' stroke-dasharray='2 2' fill='none'/>")
    if corner:
        for cx, cy in ((0, 0), (size, 0), (0, size), (size, size)):
            extra += f"<rect x='{cx - cell}' y='{cy - cell}' width='{cell * 2}' height='{cell * 2}' transform='rotate(45 {cx} {cy})' fill='{pal['c']}'/>"
    return (f"<svg xmlns='http://www.w3.org/2000/svg' width='{size}' height='{size}' viewBox='0 0 {size} {size}'>"
            f"<g opacity='{opacity}'>{_karawo_rects(grid, cell, gap, gap, pal)}{extra}</g></svg>")


def _karawo_row_svg(count=3, cell=2, pal=PAL_KRW_TERANG, opacity=1.0) -> str:
    n = len(KARAWO_GRID) * cell
    sp = cell * 4
    w = count * n + (count - 1) * sp
    body = ""
    for i in range(count):
        ox = i * (n + sp)
        body += _karawo_rects(KARAWO_GRID, cell, ox, 0, pal)
        if i < count - 1:
            body += f"<path d='M{ox + n + 1} {n / 2} H{ox + n + sp - 1}' stroke='{pal['b']}' stroke-width='1.2' stroke-dasharray='2 1.5'/>"
    return f"<svg xmlns='http://www.w3.org/2000/svg' width='{w}' height='{n}' viewBox='0 0 {w} {n}'><g opacity='{opacity}'>{body}</g></svg>"


def _gradient(w, h, stops, horizontal=False) -> Image.Image:
    n = w if horizontal else h
    pos = [p for p, _ in stops]
    cols = [ImageColor.getrgb(c)[:3] for _, c in stops]
    strip = Image.new("RGB", (n, 1) if horizontal else (1, n))
    px = strip.load()
    for i in range(n):
        t = i / max(1, n - 1)
        j = min(max(bisect.bisect_right(pos, t) - 1, 0), len(pos) - 2)
        f = 0 if pos[j + 1] == pos[j] else min(1, max(0, (t - pos[j]) / (pos[j + 1] - pos[j])))
        c = tuple(int(cols[j][q] + (cols[j + 1][q] - cols[j][q]) * f) for q in range(3))
        px[(i, 0) if horizontal else (0, i)] = c
    return strip.resize((w, h), Image.Resampling.BILINEAR)


def _draw_simple_cloud(draw, x, y, s, fill):
    for ex1, ey1, ex2, ey2 in [(0, 40, 120, 110), (40, 0, 150, 100), (100, 20, 200, 105), (20, 60, 210, 120)]:
        draw.ellipse((x + ex1 * s, y + ey1 * s, x + ex2 * s, y + ey2 * s), fill=fill)


def _draw_karawo(draw, x, y, cell, pal, grid=KARAWO_GRID):
    for r, row in enumerate(grid):
        for c, ch in enumerate(row):
            if ch in pal:
                draw.rectangle((x + c * cell, y + r * cell, x + (c + 1) * cell - 1, y + (r + 1) * cell - 1), fill=pal[ch])


def _draw_karawo_watermark(img, x0, y0, x1, y1, cell, pal, step):
    od = ImageDraw.Draw(img)
    for row, y in enumerate(range(int(y0), int(y1), int(step))):
        for x in range(int(x0) - (0 if row % 2 == 0 else step // 2), int(x1), int(step)):
            _draw_karawo(od, x, y, cell, pal)


def _draw_karawo_band(draw, x1, y1, x2, cell=2, pal=PAL_KRW_TERANG, bg="#FFFFFF", line=KRW_HIJAU) -> int:
    m = len(KARAWO_GRID) * cell
    pad = max(2, cell)
    h = m + pad * 2
    draw.rectangle((x1, y1, x2, y1 + h), fill=bg)
    draw.line((x1, y1, x2, y1), fill=line, width=1)
    draw.line((x1, y1 + h, x2, y1 + h), fill=line, width=1)
    step = m + cell * 10
    count = max(1, (x2 - x1) // step)
    start = x1 + ((x2 - x1) - count * step) // 2 + cell * 5
    ym = y1 + h // 2
    for i in range(count):
        mx = start + i * step
        _draw_karawo(draw, mx, y1 + pad, cell, pal)
        gx1, gx2 = mx + m + cell, mx + step - cell
        for xs in range(gx1, gx2, cell * 3):
            draw.line((xs, ym, min(xs + cell * 2, gx2), ym), fill=pal["b"], width=max(1, cell // 2 + 1))
        gm = (mx + m + mx + step) // 2
        draw.polygon([(gm, ym - cell * 2), (gm + cell * 2, ym), (gm, ym + cell * 2), (gm - cell * 2, ym)], fill=pal["c"])
    return h


FLYER_BG_STOPS = [(0, "#E6F1FC"), (0.5, "#FFFFFF"), (1, "#E3F5EB")]


@lru_cache(maxsize=1)
def _backdrop_warning() -> Image.Image:
    S, W, H = 2, 1080 * 2, 1350 * 2
    base = _gradient(W, H, FLYER_BG_STOPS).convert("RGBA")

    hh = 160 * S
    mask = Image.new("L", (W, hh), 0)
    ImageDraw.Draw(mask).polygon([(0, 0), (620 * S, 0), (540 * S, 128 * S), (0, 148 * S)], fill=255)
    base.paste(_gradient(W, hh, [(0, KRW_BIRU_TUA), (0.32, KRW_BIRU), (0.58, KRW_TOSKA), (1, KRW_HIJAU)], horizontal=True), (0, 0), mask)
    kr = Image.new("RGBA", (W, hh), (0, 0, 0, 0))
    _draw_karawo_watermark(kr, 0, 6 * S, W, hh, 2 * S, {k: _rgba(v, 40) for k, v in PAL_KRW_GELAP.items()}, 54 * S)
    kr.putalpha(ImageChops.multiply(kr.getchannel("A"), mask))
    base.alpha_composite(kr)
    draw = ImageDraw.Draw(base)
    draw.polygon([(0, 148 * S), (540 * S, 128 * S), (535 * S, 135 * S), (0, 155 * S)], fill=KRW_PUTIH)
    draw.polygon([(0, 155 * S), (535 * S, 135 * S), (531 * S, 141 * S), (0, 161 * S)], fill="#2DB37A")

    _draw_simple_cloud(draw, 680 * S, 10 * S, 1.6 * S, KRW_BIRU_TUA)
    _draw_simple_cloud(draw, 860 * S, 70 * S, 1.05 * S, KRW_BIRU)
    bolt = [(975, 170), (1010, 170), (988, 220), (1026, 220), (968, 330), (985, 248), (952, 248)]
    draw.polygon([(x * S, y * S) for x, y in bolt], fill="#FFFFFF", outline=KRW_BIRU, width=2 * S)
    draw.rectangle((740 * S, 458 * S, 1080 * S, 488 * S), fill="#1E2F42")
    draw.line((965 * S, 376 * S, 965 * S, 462 * S), fill="#162433", width=5 * S)
    for i, col in enumerate([KRW_BIRU, "#FFFFFF", KRW_HIJAU, "#FFFFFF"]):
        xw = 967 + i * 16
        draw.polygon([(xw * S, (380 + i) * S), ((xw + 16) * S, (382 + i) * S), ((xw + 16) * S, (398 - i) * S), (xw * S, (400 - i) * S)], fill=col)

    out = base.resize((1080, 1350), Image.Resampling.LANCZOS)
    _draw_karawo_band(ImageDraw.Draw(out), 0, 1322, 1080, 2)
    return out


@lru_cache(maxsize=1)
def _backdrop_bandara() -> Image.Image:
    S, W, H = 2, 1080 * 2, 1350 * 2
    base = _gradient(W, H, FLYER_BG_STOPS).convert("RGBA")

    hh = 240 * S
    hdr = _gradient(W, hh, [(0, KRW_BIRU_TUA), (0.42, KRW_BIRU), (0.74, KRW_TOSKA), (1, KRW_HIJAU)], horizontal=True).convert("RGBA")
    ov = Image.new("RGBA", (W, hh), (0, 0, 0, 0))
    _draw_karawo_watermark(ov, 0, 8 * S, W, hh, 2 * S, {k: _rgba(v, 38) for k, v in PAL_KRW_GELAP.items()}, 60 * S)
    hdr.alpha_composite(ov)
    base.paste(hdr, (0, 0))

    out = base.resize((1080, 1350), Image.Resampling.LANCZOS)
    d = ImageDraw.Draw(out)
    _draw_karawo_band(d, 0, 240, 1080, 2)
    _draw_karawo_band(d, 0, 1322, 1080, 2)
    return out


@lru_cache(maxsize=1)
def _karawo_theme_css() -> str:
    rep = {
        "__KRW_ROW__": _svg_url(_karawo_row_svg(3, 2, PAL_KRW_TERANG, 0.9)),
    }
    css = """<style>
[data-testid="stHeader"] { background: transparent; }
.block-container { max-width: 1480px !important; padding-top: 2.0rem !important; padding-bottom: 2.5rem !important; }
.avi-section { margin: 18px 0 10px 0; padding: 9px 110px 9px 18px; border-radius: 0 12px 12px 0; color: #0B3D6E; font-weight: 800; font-size: 1rem; background: linear-gradient(180deg, #1565C0, #0E8A7E 55%, #1B8A4C) left top / 6px 100% no-repeat, __KRW_ROW__ right 12px center / auto 22px no-repeat, linear-gradient(90deg, #E3F0FB 0%, #E5F6EC 55%, rgba(255,255,255,0) 100%); }
div.stButton > button, div.stDownloadButton > button, div.stFormSubmitButton > button { border-radius: 10px !important; min-height: 42px !important; font-weight: 700 !important; color: #fff !important; border: 1px solid rgba(158,226,191,.55) !important; background: linear-gradient(135deg, #1565C0 0%, #0E8A7E 60%, #1B8A4C 100%) !important; }
div.stButton > button[kind="primary"], div.stDownloadButton > button[kind="primary"], div.stFormSubmitButton > button[kind="primary"] { background: linear-gradient(135deg, #0B3D6E 0%, #1565C0 50%, #1B8A4C 100%) !important; }
div.stButton > button:hover, div.stDownloadButton > button:hover, div.stFormSubmitButton > button:hover { filter: brightness(1.08); box-shadow: 0 4px 14px rgba(14,138,126,.30); }
[data-testid="stExpander"] details { border: 1px solid #BFE3D0 !important; border-radius: 12px !important; background: #FFFFFF; }
[data-testid="stWidgetLabel"] p { color: #0B3D6E; font-weight: 600; }
div[data-baseweb="input"], div[data-baseweb="select"] > div, div[data-baseweb="textarea"] { background-color: #FFFFFF !important; border: 1.5px solid #8FB8DE !important; border-radius: 8px !important; }
div[data-baseweb="input"] input, div[data-baseweb="base-input"], div[data-baseweb="textarea"] textarea { background-color: #FFFFFF !important; color: #102542 !important; }
div[data-baseweb="input"]:focus-within, div[data-baseweb="select"] > div:focus-within, div[data-baseweb="textarea"]:focus-within { border-color: #1B8A4C !important; box-shadow: 0 0 0 3px rgba(27,138,76,.18) !important; }
[data-testid="stDataFrame"], [data-testid="stDataEditor"] { border: 1.5px solid #8FB8DE; border-radius: 8px; }
</style>"""
    for k, v in rep.items():
        css = css.replace(k, v)
    return css


# ==============================================================================
# 3. DATABASE HYBRID (SQLITE LOKAL + AUTO-SYNC GOOGLE SHEETS PERMANEN)
# ==============================================================================
def _get_gsheet_client():
    if not HAS_GSPREAD:
        return None
    try:
        if "gcp_service_account" in st.secrets and "GSHEET_URL" in st.secrets:
            gc = gspread.service_account_from_dict(dict(st.secrets["gcp_service_account"]))
            return gc.open_by_url(st.secrets["GSHEET_URL"])
    except Exception:
        pass
    return None


def _sync_table_to_gsheet(table_name: str):
    sh = _get_gsheet_client()
    if not sh:
        return
    try:
        with sqlite3.connect(DB_PATH) as conn:
            df = pd.read_sql_query(f"SELECT * FROM {table_name} ORDER BY id ASC", conn)
        try:
            ws = sh.worksheet(table_name)
        except Exception:
            ws = sh.add_worksheet(title=table_name, rows=1000, cols=20)
        ws.clear()
        rows_data = [df.columns.tolist()] + df.fillna("").astype(str).values.tolist()
        ws.update(rows_data)
    except Exception:
        pass


def _pull_gsheet_to_sqlite():
    if st.session_state.get("gsheet_hydrated"):
        return
    sh = _get_gsheet_client()
    if not sh:
        st.session_state["gsheet_hydrated"] = True
        return
    try:
        with sqlite3.connect(DB_PATH) as conn:
            for tbl in ("ad_warning_history", "windshear_warning_history"):
                try:
                    ws = sh.worksheet(tbl)
                    records = ws.get_all_records()
                    if records:
                        df_cloud = pd.DataFrame(records)
                        conn.execute(f"DELETE FROM {tbl}")
                        df_cloud.to_sql(tbl, conn, if_exists="append", index=False)
                except Exception:
                    pass
    except Exception:
        pass
    st.session_state["gsheet_hydrated"] = True


def init_db():
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""CREATE TABLE IF NOT EXISTS ad_warning_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT, tanggal TEXT, jam_utc TEXT, stasiun TEXT,
            warning_no INTEGER, sandi_warning TEXT, narasi_indo TEXT, forecaster TEXT,
            tgl_simpan TEXT, valid_until_iso TEXT, status_warning TEXT)""")
        conn.execute("""CREATE TABLE IF NOT EXISTS windshear_warning_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT, tanggal TEXT, jam_utc TEXT, stasiun TEXT,
            warning_no INTEGER, sandi_warning TEXT, narasi_indo TEXT, forecaster TEXT, tgl_simpan TEXT,
            status_warning TEXT, valid_start TEXT, valid_end TEXT, jenis_pirep TEXT,
            tipe_pesawat TEXT, jam_pilot TEXT, lokasi_ws TEXT, valid_until_iso TEXT)""")
        for tbl, col in [("ad_warning_history", "valid_until_iso"), ("ad_warning_history", "status_warning"), ("windshear_warning_history", "valid_until_iso")]:
            try:
                conn.execute(f"ALTER TABLE {tbl} ADD COLUMN {col} TEXT")
            except sqlite3.OperationalError:
                pass
    _pull_gsheet_to_sqlite()


def get_next_warning_no(table: str, tgl: str, stn: str) -> int:
    try:
        with sqlite3.connect(DB_PATH) as conn:
            val = conn.execute(f"SELECT COALESCE(MAX(warning_no), 0) FROM {table} WHERE tanggal=? AND stasiun=?", (tgl, stn)).fetchone()[0]
            return int(val or 0) + 1
    except Exception:
        return 1


def get_active_warnings() -> list[str]:
    now_utc = dt.datetime.now(dt.timezone.utc).replace(tzinfo=None)
    active = []
    with sqlite3.connect(DB_PATH) as conn:
        for tbl, lbl in [("ad_warning_history", "AD WARNING"), ("windshear_warning_history", "WS WARNING")]:
            try:
                for stn, no, viso in conn.execute(f"SELECT stasiun, warning_no, valid_until_iso FROM {tbl} WHERE status_warning='ACTIVE' AND valid_until_iso IS NOT NULL"):
                    if viso and dt.datetime.fromisoformat(viso) > now_utc:
                        active.append(f"{stn} {lbl} #{no} (s/d {dt.datetime.fromisoformat(viso):%H:%M} UTC)")
            except Exception:
                pass
    return active


def save_warning_record(table_name: str, sql_ins: str, params_ins: tuple, is_tx: bool, msg_ok: str, sql_cnl: str = None, params_cnl: tuple = None):
    with sqlite3.connect(DB_PATH) as conn:
        if sql_cnl:
            conn.execute(sql_cnl, params_cnl)
        conn.execute(sql_ins, params_ins)
    _sync_table_to_gsheet(table_name)
    st.success(f"✅ {msg_ok} berhasil {'ditransmisikan' if is_tx else 'disimpan'} & disinkronkan.")
    if is_tx:
        st.balloons()


def render_archive_section(table: str, title: str, rename_map: dict, prefix: str, key_pfx: str):
    st.markdown(f'---<div class="avi-section">📚 {title}</div>', unsafe_allow_html=True)
    with sqlite3.connect(DB_PATH) as conn:
        try:
            df = pd.read_sql_query(f"SELECT * FROM {table} ORDER BY id DESC LIMIT 50", conn)
            if df.empty:
                st.info(f"Belum ada data tersimpan pada {title.lower()}.")
                return
            df_disp = df[[c for c in rename_map if c in df.columns]].rename(columns=rename_map)
            st.dataframe(df_disp, use_container_width=True, hide_index=True)

            c_dl, c_id, c_del = st.columns([2, 1, 1])
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as w:
                df_disp.to_excel(w, index=False, sheet_name="Arsip")
            c_dl.download_button(f"📊 DOWNLOAD EXCEL ({title})", buf.getvalue(), f"{prefix}_{dt.date.today():%Y%m%d}.xlsx",
                                 "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key=f"{key_pfx}_dl")
            del_id = c_id.selectbox("ID:", df["id"].tolist(), label_visibility="collapsed", key=f"{key_pfx}_id")
            if c_del.button("🗑️ Hapus ID Terpilih", use_container_width=True, key=f"{key_pfx}_del"):
                conn.execute(f"DELETE FROM {table} WHERE id=?", (int(del_id),))
                _sync_table_to_gsheet(table)
                st.success(f"Data ID #{del_id} dihapus.")
                st.rerun()
        except Exception as exc:
            st.warning(f"Arsip belum dapat ditampilkan: {exc}")


# ==============================================================================
# 4. GENERATOR FLYER AERODROME WARNING & WINDSHEAR WARNING (1080x1350)
# ==============================================================================
def buat_flyer_warning(judul: str, sub_judul: str, tgl_utc: dt.date, jam_utc: dt.time, no_warn: str, is_cnl: bool, sandi: str, terjemahan: str, bandara: str) -> bytes:
    W, H = 1080, 1350
    bg_p = os.path.join(BASE_DIR, "bg_warning.png")
    if os.path.exists(bg_p):
        base = Image.open(bg_p).convert("RGBA").resize((W, H), Image.Resampling.LANCZOS)
        draw = ImageDraw.Draw(base)
    else:
        base = _backdrop_warning().copy()
        draw = ImageDraw.Draw(base)

    _draw_bmkg_logo(base, draw, 48, 24, 82)
    for dx, dy, col in [(2, 2, "#09182D"), (0, 0, "#FFFFFF")]:
        draw.text((146 + dx, 32 + dy), "Stasiun Meteorologi Kelas I", font=_font(27, True), fill=col)
        draw.text((146 + dx, 66 + dy), bandara, font=_font(31, True), fill=col)

    draw.polygon([(504, 174), (576, 156), (552, 172), (562, 190), (540, 178), (522, 188)], fill="#0F294A")
    draw.line((340, 173, 482, 173), fill="#0F294A", width=3)
    draw.line((598, 173, 740, 173), fill="#0F294A", width=3)
    draw.polygon([(82, 230), (136, 252), (112, 258), (102, 276), (98, 256), (80, 260)], fill="#0F294A")
    for deg in range(110, 250, 16):
        rad = math.radians(deg)
        dx, dy = int(93 + 42 * math.cos(rad)), int(318 + 48 * math.sin(rad))
        draw.ellipse((dx - 3, dy - 3, dx + 3, dy + 3), fill="#1E4E8C")

    _center(draw, W // 2 + 3, 239, judul, _font(62, True), "#FFFFFF")
    _center(draw, W // 2, 236, judul, _font(62, True), "#0F294A")
    draw.polygon([(220, 286), (860, 286), (836, 332), (244, 332)], fill="#0F294A")
    draw.line((244, 332, 836, 332), fill="#2DB37A", width=4)
    _center(draw, W // 2, 308, sub_judul, _font(23, True), "#FFFFFF")

    dt_u = dt.datetime.combine(tgl_utc, jam_utc)
    dt_w = dt_u + dt.timedelta(hours=8)
    cx_list, cw, ch, cy = [52, 300, 548, 796], 232, 118, 358

    for x in (cx_list[0], cx_list[1], cx_list[3]):
        draw.rounded_rectangle((x, cy, x + cw, cy + ch), radius=16, fill="#FFFFFF", outline="#C5D8EB", width=2)
    draw.rounded_rectangle((cx_list[0] + 14, cy + 22, cx_list[0] + 68, cy + 96), radius=12, fill="#114B9B")
    _center(draw, cx_list[0] + 41, cy + 59, "UTC", _font(18, True), "#FFFFFF")
    draw.text((cx_list[0] + 80, cy + 18), "WAKTU UTC", font=_font(15, True), fill="#102542")
    draw.text((cx_list[0] + 80, cy + 48), dt_u.strftime("%Y-%m-%d"), font=_font(18, True), fill="#102542")
    draw.text((cx_list[0] + 80, cy + 74), dt_u.strftime("%H:%M UTC"), font=_font(18, True), fill="#114B9B")

    draw.rounded_rectangle((cx_list[1] + 14, cy + 22, cx_list[1] + 68, cy + 96), radius=12, fill="#1B6B38")
    draw.ellipse((cx_list[1] + 24, cy + 42, cx_list[1] + 58, cy + 76), outline="#FFFFFF", width=3)
    draw.line((cx_list[1] + 41, cy + 59, cx_list[1] + 41, cy + 48), fill="#FFFFFF", width=3)
    draw.line((cx_list[1] + 41, cy + 59, cx_list[1] + 50, cy + 59), fill="#FFFFFF", width=3)
    draw.text((cx_list[1] + 80, cy + 18), "WAKTU WITA", font=_font(15, True), fill="#102542")
    draw.text((cx_list[1] + 80, cy + 48), dt_w.strftime("%Y-%m-%d"), font=_font(18, True), fill="#102542")
    draw.text((cx_list[1] + 80, cy + 74), dt_w.strftime("%H:%M WITA"), font=_font(18, True), fill="#1B6B38")

    draw.rounded_rectangle((cx_list[2], cy, cx_list[2] + cw, cy + ch), radius=16, fill="#FDB813", outline="#E09E00", width=2)
    _center(draw, cx_list[2] + cw // 2, cy + 25, "NOMOR WARNING", _font(16, True), "#102542")
    _center(draw, cx_list[2] + cw // 2, cy + 75, str(no_warn), _font(54, True), "#102542")

    st_col = "#C62828" if is_cnl else "#1B6B38"
    draw.ellipse((cx_list[3] + 20, cy + 34, cx_list[3] + 68, cy + 82), fill="#C62828" if is_cnl else "#1565C0")
    _center(draw, cx_list[3] + 44, cy + 58, "X" if is_cnl else "!", _font(26, True), "#FFFFFF")
    draw.text((cx_list[3] + 82, cy + 18), "STATUS", font=_font(15, True), fill="#102542")
    draw.text((cx_list[3] + 82, cy + 46), "CANCELLED" if is_cnl else "ACTIVE", font=_font(20, True), fill=st_col)
    draw.text((cx_list[3] + 82, cy + 74), "(CNL)" if is_cnl else "(VALID)", font=_font(19, True), fill=st_col)

    bx1, bx2 = 52, W - 52
    for yt, yb, h_col, b_col, lbl, txt_body, max_f in [
        (505, 760, "#102B52", "#FFFFFF", "ICAO MESSAGE", sandi, 34),
        (785, 1225, "#115E35", "#FDB813", "TERJEMAHAN", str(terjemahan).upper(), 32),
    ]:
        draw.rounded_rectangle((bx1, yt, bx2, yt + 54), radius=14, fill=h_col)
        _draw_karawo(draw, bx1 + 16, yt + 10, 3, PAL_KRW_GELAP)
        draw.text((bx1 + 66, yt + 13), lbl, font=_font(25, True), fill="#FFFFFF")
        for s_i in range(3):
            _draw_karawo(draw, bx2 - 140 + s_i * 42, yt + 10, 3, PAL_KRW_GELAP)
        draw.rounded_rectangle((bx1, yt + 48, bx2, yb), radius=14, fill=b_col, outline=h_col, width=4)
        _fill_box_text(draw, (bx1 + 26, yt + 68, bx2 - 26, yb - 15), txt_body, max_f, 20, True, "#102542")

    _draw_footer_bar(draw, W, 1250)
    out = io.BytesIO()
    base.convert("RGB").save(out, format="PNG", optimize=True)
    return out.getvalue()


# ==============================================================================
# 5. UI GLOBAL & HEADER KARAWO DENGAN JAM DIGITAL OTOMATIS (UTC & WITA)
# ==============================================================================
def inject_karawo_ui():
    active = get_active_warnings()
    cloud_active = _get_gsheet_client() is not None
    st.markdown(_karawo_theme_css(), unsafe_allow_html=True)

    now_utc = dt.datetime.now(dt.timezone.utc)
    now_wita = now_utc + dt.timedelta(hours=8)

    sync_badge = (
        '<span class="karawo-chip" style="background:rgba(34,197,94,.24);border-color:#86efac;color:#bbf7d0;">☁️ CLOUD SYNC AKTIF</span>'
        if cloud_active else
        '<span class="karawo-chip" style="background:rgba(255,255,255,.14);border-color:rgba(255,255,255,.38);color:#f1f5f9;">💾 PENYIMPANAN LOKAL</span>'
    )
    alert_html = (
        f'<span class="karawo-chip" style="background:rgba(217,83,79,.92);border-color:#ffd2d2;color:#fff;font-weight:800;">⚠️ ACTIVE: {" | ".join(active)}</span>'
        if active else ""
    )

    krw_hero_bg = _svg_url(_karawo_svg(cell=2, gap=9, pal=PAL_KRW_GELAP, opacity=0.2))
    krw_strip_bg = _svg_url(_karawo_svg(KARAWO_MINI, cell=2, gap=2, pal=PAL_KRW_GELAP, opacity=0.95, corner=False))

    header_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <meta charset="utf-8">
    <style>
      * {{ box-sizing: border-box; margin: 0; padding: 0; font-family: "Segoe UI", Roboto, Helvetica, Arial, sans-serif; }}
      body {{ background: transparent; overflow: hidden; }}
      .karawo-hero {{
        position: relative; overflow: hidden; color: #ffffff;
        border: 1px solid rgba(158,226,191,.6); border-radius: 18px;
        background-color: #0B3D6E;
        background-image: {krw_hero_bg}, linear-gradient(120deg, #0B3D6E 0%, #1565C0 40%, #0E8A7E 72%, #1B8A4C 100%);
        background-repeat: repeat, no-repeat; background-size: auto, 100% 100%;
        padding: 20px 26px; display: flex; justify-content: space-between; align-items: center; gap: 18px; flex-wrap: wrap;
        box-shadow: 0 10px 24px rgba(11,61,110,.16);
      }}
      .karawo-hero::after {{
        content: ""; position: absolute; left: 0; right: 0; bottom: 0; height: 4px;
        background: linear-gradient(90deg, #FFFFFF, #9EE2BF 25%, #1565C0 50%, #9EE2BF 75%, #FFFFFF);
      }}
      .karawo-kicker {{ font-size: 12px; font-weight: 800; letter-spacing: .14em; color: #CFF5E1; }}
      .karawo-title {{ margin: 4px 0; font-size: 29px; font-weight: 850; line-height: 1.2; }}
      .karawo-sub {{ font-size: 14px; color: #E6F4FB; margin-bottom: 10px; }}
      .chip-row {{ display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }}
      .karawo-chip {{
        display: inline-block; padding: 5px 12px; border-radius: 999px;
        background: rgba(255,255,255,.14); border: 1px solid rgba(167,243,208,.6);
        color: #E6FFF3; font-size: 12px; font-weight: 700;
      }}
      .clock-group {{ display: flex; gap: 12px; flex-wrap: wrap; }}
      .clock-box {{
        min-width: 235px; padding: 11px 16px; border-radius: 14px;
        background: rgba(7, 29, 54, 0.50); backdrop-filter: blur(6px);
        border: 1px solid rgba(167, 243, 208, 0.48);
        box-shadow: inset 0 1px 0 rgba(255,255,255,0.15);
      }}
      .clock-label {{
        font-size: 11px; font-weight: 800; letter-spacing: .1em;
        color: #A7F3D0; text-transform: uppercase; margin-bottom: 3px;
      }}
      .clock-date {{
        font-size: 13px; font-weight: 600; color: #E6F4FB; margin-bottom: 3px;
      }}
      .clock-time {{
        font-size: 24px; font-weight: 850; letter-spacing: .04em;
        color: #FFFFFF; font-variant-numeric: tabular-nums;
      }}
      .clock-tz {{ font-size: 13px; font-weight: 800; color: #FDE68A; margin-left: 5px; }}
      .karawo-border-strip {{
        height: 14px; margin: 0 14px; border-radius: 0 0 10px 10px;
        background: {krw_strip_bg} repeat-x center / auto 14px, linear-gradient(90deg, #0B3D6E, #1565C0 35%, #0E8A7E 65%, #1B8A4C);
      }}
    </style>
    </head>
    <body>
      <div class="karawo-hero" id="hero-wrap">
        <div>
          <div class="karawo-kicker">BMKG GORONTALO • AVIATION METEOROLOGY WORKSPACE</div>
          <div class="karawo-title">✈️ AeroDesk GTO</div>
          <div class="karawo-sub">Meja Kerja Digital Cuaca Bandara Djalaluddin (WAMG) &amp; Pohuwato (WAFZ) • Standar ICAO Annex 3</div>
          <div class="chip-row">
            <span class="karawo-chip">✦ EDISI KARAWO</span>
            {sync_badge}
            {alert_html}
          </div>
        </div>

        <div class="clock-group">
          <div class="clock-box">
            <div class="clock-label">🌐 WAKTU UTC (ZULU)</div>
            <div class="clock-date" id="date-utc">{_format_hari_tgl_indo(now_utc)}</div>
            <div class="clock-time"><span id="time-utc">{now_utc:%H:%M:%S}</span><span class="clock-tz">UTC</span></div>
          </div>
          <div class="clock-box">
            <div class="clock-label">🕒 WAKTU WITA (LOKAL)</div>
            <div class="clock-date" id="date-wita">{_format_hari_tgl_indo(now_wita)}</div>
            <div class="clock-time"><span id="time-wita">{now_wita:%H:%M:%S}</span><span class="clock-tz">WITA</span></div>
          </div>
        </div>
      </div>
      <div class="karawo-border-strip"></div>

      <script>
        const HARI = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
        const BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni",
                       "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
        const pad = (n) => String(n).padStart(2, "0");

        function updateClocks() {{
          const now = new Date();
          const wita = new Date(now.getTime() + 8 * 3600 * 1000);

          document.getElementById("date-utc").textContent =
            HARI[now.getUTCDay()] + ", " + pad(now.getUTCDate()) + " " + BULAN[now.getUTCMonth()] + " " + now.getUTCFullYear();
          document.getElementById("time-utc").textContent =
            pad(now.getUTCHours()) + ":" + pad(now.getUTCMinutes()) + ":" + pad(now.getUTCSeconds());

          document.getElementById("date-wita").textContent =
            HARI[wita.getUTCDay()] + ", " + pad(wita.getUTCDate()) + " " + BULAN[wita.getUTCMonth()] + " " + wita.getUTCFullYear();
          document.getElementById("time-wita").textContent =
            pad(wita.getUTCHours()) + ":" + pad(wita.getUTCHMinutes()) + ":" + pad(wita.getUTCSeconds());
        }}

        updateClocks();
        setInterval(updateClocks, 1000);

        if (window.frameElement) {{
          const syncH = () => {{ window.frameElement.style.height = document.body.scrollHeight + "px"; }};
          syncH();
          new ResizeObserver(syncH).observe(document.body);
        }}
      </script>
    </body>
    </html>
    """
    components.html(header_html, height=174)

    with st.expander("🖼️ Pengaturan Logo BMKG & Background Flyer Asli (1080×1350 px)", expanded=False):
        for col, (fname, lbl) in zip(st.columns(3), [("logo_bmkg.png", "Logo BMKG (`logo_bmkg.png`)"), ("bg_warning.png", "Background Warning (`1080×1350`)"), ("bg_bandara.png", "Background Bandara (`1080×1350`)")]):
            up = col.file_uploader(f"Upload {lbl}", type=["png", "jpg", "jpeg"], key=f"up_{fname}")
            if up:
                with open(os.path.join(BASE_DIR, fname), "wb") as f:
                    f.write(up.getbuffer())
                st.success(f"✅ `{fname}` berhasil disimpan!")


# ==============================================================================
# 6. MENU 1: AERODROME WARNING
# ==============================================================================
def render_aerodrome_warning():
    with st.expander("ℹ️ Panduan Penulisan Aerodrome Warning (ICAO Annex 3 Table A6-2)", expanded=False):
        st.markdown("- **Normal:** `WOID41 [ICAO] [DDHHMM]` / `[ICAO] AD WARNING [NO] VALID [DDHHMM/DDHHMM] [FENOMENA] [OBS/FCST AT DDHHMMZ] [INTSF/WKN/NC]=`\n"
                    "- **Pembatalan:** `[ICAO] AD WARNING [NO_BARU] VALID [PERIODE_BARU] CNL AD WARNING [NO_LAMA] [PERIODE_LAMA]=`")

    st.markdown('<div class="avi-section">📌 HEADING &amp; PETUGAS ON DUTY</div>', unsafe_allow_html=True)
    c1, c2, c3, c4 = st.columns([1, 1, 1.3, 1.2])
    now_u = dt.datetime.now(dt.timezone.utc)
    tgl_aw = c1.date_input("Tanggal Issue (UTC):", now_u.date(), key="aw_tgl")
    jam_issue = c2.time_input("Waktu Issue (UTC):", now_u.time().replace(second=0, microsecond=0), step=60, key="aw_jam")
    stasiun = c3.selectbox("Bandara Target:", ["WAMG (Djalaluddin Gorontalo)", "WAFZ (Pohuwato)"], key="aw_stn")
    fc_aw = c4.selectbox("Forecaster On Duty:", DAFTAR_FORECASTER, key="aw_fc")

    code_stn = stasiun.split()[0]
    nama_bdr = "Djalaluddin Gorontalo" if code_stn == "WAMG" else "Panua Pohuwato"

    st.markdown('<div class="avi-section">⚠️ PARAMETER AERODROME WARNING</div>', unsafe_allow_html=True)
    c5, c6, c7, c8 = st.columns([1.4, 0.8, 0.9, 0.9])
    stat_tipe = c5.selectbox("Status Warning:", ["NORMAL (Penerbitan Warning)", "CNL (Pembatalan / Cancel)"], key="aw_stat")
    warn_no = c6.number_input("Warning ke-:", 1, 50, get_next_warning_no("ad_warning_history", str(tgl_aw), code_stn), key="aw_no")
    val_start = c7.time_input("Valid Awal (UTC):", jam_issue, step=60, key="aw_vs")
    val_end = c8.time_input("Valid Akhir (UTC):", (dt.datetime.combine(tgl_aw, jam_issue) + dt.timedelta(hours=2)).time(), step=60, key="aw_ve")

    if "CNL" in stat_tipe:
        cc1, cc2, cc3 = st.columns(3)
        cnl_no = cc1.number_input("No. Warning Lama Dibatalkan:", 1, 50, max(1, warn_no - 1), key="aw_cnl_no")
        cnl_vs = cc2.time_input("Valid Awal Lama (UTC):", dt.time(5, 30), step=60, key="aw_cnl_vs")
        cnl_ve = cc3.time_input("Valid Akhir Lama (UTC):", dt.time(7, 30), step=60, key="aw_cnl_ve")

    f1, f2, f3, f4 = st.columns([2, 0.8, 0.8, 0.8])
    fenomena = f1.selectbox("Fenomena Resmi ICAO:", [
        "TS (Badai Petir / Thunderstorm)", "HVY TS (Badai Petir Lebat)", "SFC WIND (Angin Kencang Permukaan)",
        "SQ (Squall Line)", "FG (Kabut / Fog Vis < 1000m)", "GR (Hujan Es / Hail)",
        "VA (Volcanic Ash / Abu Vulkanik)", "TSUNAMI (Peringatan Tsunami)"
    ], key="aw_fen")
    ang_dir = f2.number_input("Arah Angin (°):", 0, 360, 270, 10, key="aw_dir")
    ang_avg = f3.number_input("Angin AVG (KT):", 0, 100, 20, key="aw_avg")
    ang_max = f4.number_input("MAX Gust (KT):", 0, 120, 32, key="aw_max")

    o1, o2, o3 = st.columns(3)
    stat_obs = o1.selectbox("Sumber Data:", ["OBS (Observed / Diamati)", "FCST (Forecasted / Diprakirakan)"], key="aw_obs")
    jam_obs = o2.time_input("Jam Kejadian/Obs (UTC):", jam_issue, step=60, key="aw_jobs")
    trend = o3.selectbox("Trend ICAO:", ["INTSF (Menguat)", "WKN (Melemah)", "NC (Tidak Berubah)"], key="aw_tr")

    hdr = f"WOID41 {code_stn} {tgl_aw:%d}{jam_issue:%H%M}"
    v_str, dt_vend = format_valid_icao(tgl_aw, val_start, val_end)
    fkey = "HVY TS" if fenomena.startswith("HVY TS") else ("SFC WIND" if fenomena.startswith("SFC WIND") else fenomena.split()[0])
    okey, tkey = stat_obs.split()[0], trend.split()[0]

    map_fen = {"TS": "badai petir", "HVY TS": "badai petir lebat", "SQ": "squall line (angin kencang mendadak)",
               "FG": "kabut tebal (jarak pandang < 1000m)", "GR": "hujan es", "VA": "abu vulkanik", "TSUNAMI": "tsunami",
               "SFC WIND": f"angin kencang permukaan dari arah {ang_dir:03d}° berkecepatan {ang_avg} knot" + (f" (gust {ang_max} knot)" if ang_max > 0 else "")}
    map_tr = {"INTSF": "menguat", "WKN": "melemah", "NC": "tidak mengalami perubahan signifikan"}
    map_obs = {"OBS": "hasil pengamatan", "FCST": "hasil prakiraan"}

    if "CNL" in stat_tipe:
        cnl_v, _ = format_valid_icao(tgl_aw, cnl_vs, cnl_ve)
        sandi = f"{hdr}\n{code_stn} AD WARNING {warn_no} VALID {v_str} CNL AD WARNING {cnl_no} {cnl_v}="
        narasi = f"Peringatan dini cuaca wilayah Bandara {nama_bdr}. Aerodrome Warning No. {cnl_no} tanggal {tgl_indo(tgl_aw)} pukul {cnl_vs:%H.%M}–{cnl_ve:%H.%M} UTC dibatalkan pada pukul {jam_issue:%H.%M} UTC."
    else:
        ftxt = f"SFC WIND {ang_dir:03d}/{ang_avg:02d}KT" + (f" MAX {ang_max}KT" if ang_max > 0 else "") if fkey == "SFC WIND" else fkey
        w_s, w_e = (dt.datetime.combine(tgl_aw, val_start) + dt.timedelta(hours=8)).strftime("%H.%M"), (dt_vend + dt.timedelta(hours=8)).strftime("%H.%M")
        sandi = f"{hdr}\n{code_stn} AD WARNING {warn_no} VALID {v_str} {ftxt} {okey} AT {jam_obs:%H%M}Z {tkey}="
        narasi = f"Peringatan dini cuaca wilayah Bandara {nama_bdr}. Berlaku tanggal {tgl_indo(tgl_aw)} antara pukul {val_start:%H.%M} UTC ({w_s} WITA) sampai {val_end:%H.%M} UTC ({w_e} WITA). Berdasarkan {map_obs[okey]}, berpotensi terjadi {map_fen[fkey]} dengan intensitas diprakirakan {map_tr[tkey]}."

    if st.session_state.get("aw_sig") != (sandi, narasi):
        st.session_state["aw_out"], st.session_state["aw_nar"], st.session_state["aw_sig"] = sandi, narasi, (sandi, narasi)

    b1, b2, b3, b4 = st.columns(4)
    if b1.button("⚙️ GENERATE SANDI", use_container_width=True, key="aw_gen"):
        st.session_state["aw_out"], st.session_state["aw_nar"] = sandi, narasi
        st.success("✅ Sandi & narasi diperbarui.")
    btn_sav = b2.button("💾 SIMPAN & ARSIP", use_container_width=True, type="primary", key="aw_sav")
    if b3.button("🔄 RESET", use_container_width=True, key="aw_rst"):
        st.session_state.pop("aw_sig", None)
        st.rerun()
    btn_tx = b4.button("🚀 TRANSMIT GTS", use_container_width=True, key="aw_tx")

    co1, co2 = st.columns(2)
    co1.text_area("📡 Output Sandi ICAO (Editable):", key="aw_out", height=130)
    co2.text_area("💬 Terjemahan / Narasi Bahasa Indonesia (Editable):", key="aw_nar", height=130)

    st.markdown('<div class="avi-section">🖼️ FLYER INFOGRAFIS AERODROME WARNING (1080×1350)</div>', unsafe_allow_html=True)
    flyer_aw = buat_flyer_warning("AERODROME WARNING", "PERINGATAN DINI CUACA BANDARA", tgl_aw, jam_issue, str(warn_no),
                                  "CNL" in stat_tipe, st.session_state["aw_out"], st.session_state["aw_nar"], nama_bdr)
    fc1, fc2 = st.columns([1.4, 1])
    fc1.image(flyer_aw, use_container_width=True)
    fc2.info("Flyer otomatis menyesuaikan isi kotak **ICAO MESSAGE** dan **TERJEMAHAN** di atas.")
    fc2.download_button("⬇️ DOWNLOAD FLYER AERODROME WARNING (PNG)", flyer_aw, f"Flyer_AD_Warning_{code_stn}_No{warn_no}_{tgl_aw:%Y%m%d}.png", "image/png", use_container_width=True, type="primary", key="aw_dl_flyer")

    if btn_sav or btn_tx:
        save_warning_record(
            "ad_warning_history",
            "INSERT INTO ad_warning_history (tanggal,jam_utc,stasiun,warning_no,sandi_warning,narasi_indo,forecaster,tgl_simpan,valid_until_iso,status_warning) VALUES (?,?,?,?,?,?,?,?,?,?)",
            (str(tgl_aw), f"{jam_issue:%H:%M}", code_stn, int(warn_no), st.session_state["aw_out"].strip(), st.session_state["aw_nar"].strip(),
             fc_aw, dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), dt_vend.isoformat(), "CANCELLED" if "CNL" in stat_tipe else "ACTIVE"),
            btn_tx, f"Aerodrome Warning {code_stn}",
            "UPDATE ad_warning_history SET status_warning='CANCELLED' WHERE tanggal=? AND stasiun=? AND warning_no=?" if "CNL" in stat_tipe else None,
            (str(tgl_aw), code_stn, int(cnl_no)) if "CNL" in stat_tipe else None
        )

    render_archive_section("ad_warning_history", "ARSIP AERODROME WARNING",
                           {"id": "ID", "tanggal": "Tanggal", "jam_utc": "Issue UTC", "stasiun": "Stasiun", "warning_no": "No",
                            "status_warning": "Status", "sandi_warning": "Sandi", "narasi_indo": "Narasi", "forecaster": "Forecaster"},
                           "Arsip_Aerodrome_Warning", "aw_arch")


# ==============================================================================
# 7. MENU 2: WINDSHEAR WARNING
# ==============================================================================
def render_windshear_warning():
    st.info("ℹ️ Menggunakan laporan pilot (REP AT / PIREP) sebagai sumber informasi windshear sesuai standar ICAO Annex 3 Table A6-3.")
    st.markdown('<div class="avi-section">📌 HEADING &amp; AREA WINDSHEAR</div>', unsafe_allow_html=True)

    now_u = dt.datetime.now(dt.timezone.utc)
    c1, c2, c3, c4 = st.columns([1, 1, 1.3, 1.2])
    tgl_ws = c1.date_input("Tanggal Issue (UTC):", now_u.date(), key="ws_tgl")
    jam_ws = c2.time_input("Waktu Issue (UTC):", now_u.time().replace(second=0, microsecond=0), step=60, key="ws_jam")
    stn_ws = c3.selectbox("Target Bandara:", ["WAMG (Djalaluddin)", "WAFZ (Pohuwato)"], key="ws_stn")
    fc_ws = c4.selectbox("Forecaster On Duty:", DAFTAR_FORECASTER, key="ws_fc")
    code_stn = stn_ws.split()[0]
    nama_bdr = "Djalaluddin Gorontalo" if code_stn == "WAMG" else "Panua Pohuwato"

    w1, w2, w3, w4, w5 = st.columns([1.3, 0.8, 0.9, 0.9, 0.9])
    ws_stat = w1.selectbox("Status:", ["NORMAL / ISSUE WARNING", "CNL / CANCEL WARNING"], key="ws_stat")
    ws_no = w2.number_input("No. Warning:", 1, 50, get_next_warning_no("windshear_warning_history", str(tgl_ws), code_stn), key="ws_no")
    ws_rwy = w3.selectbox("Runway:", ["ALL RWY", "RWY07", "RWY25", "RWY09", "RWY27", "RWY13", "RWY31"], key="ws_rwy")
    ws_vs = w4.time_input("Valid From (UTC):", jam_ws, step=60, key="ws_vs")
    ws_ve = w5.time_input("Valid Until (UTC):", (dt.datetime.combine(tgl_ws, jam_ws) + dt.timedelta(hours=2)).time(), step=60, key="ws_ve")

    lokasi_ws = st.selectbox("Lokasi / Fase Operasi:", [
        "WS ALL RWY", "WS APCH RWY07", "WS APCH RWY25", "WS APCH RWY09", "WS APCH RWY27",
        "WS IN CLIMB-OUT RWY07", "WS IN CLIMB-OUT RWY25", "WS IN CLIMB-OUT RWY09", "WS IN CLIMB-OUT RWY27"
    ], key="ws_lok")

    st.markdown('<div class="avi-section">✈️ INFORMASI PILOT REPORT (REP AT)</div>', unsafe_allow_html=True)
    p1, p2, p3 = st.columns([1, 1, 1.5])
    jam_pilot = p1.time_input("Waktu REP AT (UTC):", jam_ws, step=60, key="ws_jp")
    pesawat = p2.text_input("Tipe Pesawat:", "A320", key="ws_ac").strip().upper() or "UNKNOWN"
    jenis_pirep = p3.radio("Jenis Detail PIREP:", ["SFC WIND + WIND LAYER", "LOSS / GAIN FNA RWY"], horizontal=True, key="ws_jpirep")

    if jenis_pirep == "SFC WIND + WIND LAYER":
        s1, s2, s3, s4, s5 = st.columns(5)
        sd, sk = s1.number_input("SFC Arah (°):", 0, 360, 340, 10, key="ws_sd"), s2.number_input("SFC Kec (KT):", 0, 100, 10, key="ws_sk")
        lh, ld, lk = s3.number_input("Tinggi Layer (FT):", 10, 5000, 200, 10, key="ws_lh"), s4.number_input("Layer Arah (°):", 0, 360, 360, 10, key="ws_ld"), s5.number_input("Layer Kec (KT):", 0, 100, 25, key="ws_lk")
        pirep_lines = [f"REP AT {jam_pilot:%H%M} {pesawat}", f"SFC WIND: {sd:03d}/{sk:02d}KT", f"{lh}FT-WIND: {ld:03d}/{lk:02d}KT="]
        narasi = f"Peringatan dini windshear wilayah Bandara {nama_bdr}. Berdasarkan laporan pilot pesawat {pesawat} pukul {jam_pilot:%H.%M} UTC, dilaporkan windshear pada {lokasi_ws.replace('WS ', '')}. Angin permukaan {sd:03d}°/{sk:02d} KT dan angin ketinggian {lh} FT sebesar {ld:03d}°/{lk:02d} KT."
    else:
        l1, l2, l3 = st.columns(3)
        lgt, lgk, fna = l1.selectbox("Perubahan:", ["LOSS", "GAIN"], key="ws_lgt"), l2.number_input("Besaran (KT):", 1, 100, 30, key="ws_lgk"), l3.number_input("Jarak FNA (KM):", 1, 100, 4, key="ws_fna")
        pirep_lines = [f"REP AT {jam_pilot:%H%M} {pesawat} {lgk:02d}KT {lgt} {fna}KM FNA {ws_rwy}="]
        narasi = f"Peringatan dini windshear wilayah Bandara {nama_bdr}. Berdasarkan laporan pilot pesawat {pesawat} pukul {jam_pilot:%H.%M} UTC, dilaporkan {'kehilangan' if lgt == 'LOSS' else 'penambahan'} angin {lgk} KT pada jarak {fna} KM sebelum {ws_rwy}."

    hdr = f"WOID41 {code_stn} {tgl_ws:%d}{jam_ws:%H%M}"
    v_str, dt_vend = format_valid_icao(tgl_ws, ws_vs, ws_ve)
    v_s, v_e = v_str.split("/")

    if "CNL" in ws_stat:
        cn1, cn2, cn3 = st.columns(3)
        cnl_no = cn1.number_input("No. Warning Dibatalkan:", 1, 50, max(1, int(ws_no) - 1), key="ws_cno")
        cnl_v, _ = format_valid_icao(tgl_ws, cn2.time_input("Valid From Lama:", ws_vs, step=60, key="ws_cs"), cn3.time_input("Valid Until Lama:", ws_ve, step=60, key="ws_ce"))
        sandi = f"{hdr}\n{code_stn} WS WRNG {int(ws_no):02d} VALID {v_str} CNL WS WRNG {int(cnl_no):02d} {cnl_v}="
        narasi = f"Windshear Warning No. {int(cnl_no):02d} untuk Bandara {nama_bdr} dibatalkan pada pukul {jam_ws:%H.%M} UTC."
    else:
        sandi = "\n".join([hdr, f"{code_stn} WS WRNG {int(ws_no):02d} VALID {v_str}", lokasi_ws] + pirep_lines)

    if st.session_state.get("ws_sig") != (sandi, narasi):
        st.session_state["ws_out"], st.session_state["ws_nar"], st.session_state["ws_sig"] = sandi, narasi, (sandi, narasi)

    b1, b2, b3, b4 = st.columns(4)
    if b1.button("⚙️ GENERATE SANDI", use_container_width=True, key="ws_gen"):
        st.session_state["ws_out"], st.session_state["ws_nar"] = sandi, narasi
        st.success("✅ Windshear Warning diperbarui.")
    btn_sav = b2.button("💾 SIMPAN & ARSIP", use_container_width=True, type="primary", key="ws_sav")
    if b3.button("🔄 RESET", use_container_width=True, key="ws_rst"):
        st.session_state.pop("ws_sig", None)
        st.rerun()
    btn_tx = b4.button("🚀 TRANSMIT GTS", use_container_width=True, key="ws_tx")

    co1, co2 = st.columns(2)
    co1.text_area("📡 Output Sandi Windshear (Editable):", key="ws_out", height=140)
    co2.text_area("💬 Terjemahan / Narasi Bahasa Indonesia (Editable):", key="ws_nar", height=140)

    st.markdown('<div class="avi-section">🖼️ FLYER INFOGRAFIS WINDSHEAR WARNING (1080×1350)</div>', unsafe_allow_html=True)
    flyer_ws = buat_flyer_warning("WINDSHEAR WARNING", "PERINGATAN DINI WINDSHEAR BANDARA", tgl_ws, jam_ws, f"{int(ws_no):02d}",
                                  "CNL" in ws_stat, st.session_state["ws_out"], st.session_state["ws_nar"], nama_bdr)
    fc1, fc2 = st.columns([1.4, 1])
    fc1.image(flyer_ws, use_container_width=True)
    fc2.info("Flyer otomatis diperbarui sesuai isi kotak **ICAO MESSAGE** dan **TERJEMAHAN** di atas.")
    fc2.download_button("⬇️ DOWNLOAD FLYER WINDSHEAR WARNING (PNG)", flyer_ws, f"Flyer_WS_Warning_{code_stn}_No{int(ws_no):02d}_{tgl_ws:%Y%m%d}.png", "image/png", use_container_width=True, type="primary", key="ws_dl_flyer")

    if btn_sav or btn_tx:
        save_warning_record(
            "windshear_warning_history",
            "INSERT INTO windshear_warning_history (tanggal,jam_utc,stasiun,warning_no,sandi_warning,narasi_indo,forecaster,tgl_simpan,status_warning,valid_start,valid_end,jenis_pirep,tipe_pesawat,jam_pilot,lokasi_ws,valid_until_iso) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (str(tgl_ws), f"{jam_ws:%H:%M}", code_stn, int(ws_no), st.session_state["ws_out"].strip(), st.session_state["ws_nar"].strip(),
             fc_ws, dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "CANCELLED" if "CNL" in ws_stat else "ACTIVE", v_s, v_e,
             jenis_pirep, pesawat, f"{jam_pilot:%H:%M}", lokasi_ws, dt_vend.isoformat()),
            btn_tx, f"Windshear Warning {code_stn}",
            "UPDATE windshear_warning_history SET status_warning='CANCELLED' WHERE tanggal=? AND stasiun=? AND warning_no=?" if "CNL" in ws_stat else None,
            (str(tgl_ws), code_stn, int(cnl_no)) if "CNL" in ws_stat else None
        )

    render_archive_section("windshear_warning_history", "ARSIP WINDSHEAR WARNING",
                           {"id": "ID", "tanggal": "Tanggal", "jam_utc": "Issue UTC", "stasiun": "Stasiun", "warning_no": "No",
                            "status_warning": "Status", "lokasi_ws": "Lokasi", "tipe_pesawat": "Pesawat", "sandi_warning": "Sandi", "forecaster": "Forecaster"},
                           "Arsip_Windshear_Warning", "ws_arch")


# ==============================================================================
# 8. MENU 3: TREND FORECAST
# ==============================================================================
def _build_trend_block(idx: int, base_t: dt.time):
    st.markdown(f"**Blok Perubahan #{idx}**")
    t1, t2, t3, t4 = st.columns([1.2, 1.3, 1, 1])
    chg = t1.selectbox("Indikator:", ["BECMG (Perubahan Bertahap/Tetap)", "TEMPO (Fluktuasi Sementara <1 Jam)"], key=f"tr_type_{idx}").split()[0]
    topts = ["Tanpa Waktu (2 Jam)", "FM (Mulai Pukul)", "TL (Sampai Pukul)", "FM + TL (Rentang Waktu)"] + (["AT (Tepat Pukul - Khusus BECMG)"] if chg == "BECMG" else [])
    tmode = t2.selectbox("Waktu:", topts, key=f"tr_tmode_{idx}")
    tfm = t3.time_input("Jam FM / AT (UTC):", base_t, step=60, key=f"tr_tfm_{idx}")
    ttl = t4.time_input("Jam TL (UTC):", (dt.datetime.combine(dt.date.today(), base_t) + dt.timedelta(hours=1)).time(), step=60, key=f"tr_ttl_{idx}")

    ttok = [f"FM{tfm:%H%M}", f"TL{ttl:%H%M}"] if tmode.startswith("FM + TL") else ([f"{tmode[:2]}{tfm if tmode[:2] in ('FM','AT') else ttl:%H%M}"] if tmode[:2] in ("FM", "TL", "AT") else [])
    mp, lp, np = [chg] + ttok, [chg] + ttok, []
    cw, cv, cwx, ccld = st.columns(4)

    with cw:
        if st.checkbox("💨 Ubah Angin", value=(idx == 1), key=f"tr_uw_{idx}"):
            wd = st.selectbox("Arah:", ["000 (Calm)", "VRB"] + [f"{d:03d}" for d in range(10, 370, 10)], index=27, key=f"tr_wd_{idx}").split()[0]
            ws, wg = st.number_input("Kec (KT):", 0, 99, 15, key=f"tr_ws_{idx}"), st.number_input("Gust (KT):", 0, 120, 0, key=f"tr_wg_{idx}")
            mp.append(f"{wd}{ws:02d}{f'G{wg:02d}' if wg > ws else ''}KT")
            lp.append(f"WIND {wd}/{ws:02d}KT" + (f" MAX {wg:02d}KT" if wg > ws else ""))
            np.append(f"angin {wd}°/{ws} kt" + (f" (gust {wg} kt)" if wg > ws else ""))
    with cv:
        if st.checkbox("👁️ Ubah Visibilitas", value=(idx == 1), key=f"tr_uv_{idx}"):
            if st.checkbox("CAVOK (≥10km)", False, key=f"tr_cav_{idx}"):
                mp.append("CAVOK"); lp.append("CAVOK"); np.append("CAVOK (vis ≥ 10 km)")
            else:
                vm = st.selectbox("Visibilitas (m):", [50, 100, 150, 300, 500, 600, 800, 1000, 1500, 2000, 3000, 4000, 5000, 7000, 9999], index=10, key=f"tr_vm_{idx}")
                mp.append(f"{vm:04d}")
                lp.append(f"VIS {vm}M" if vm < 5000 else (f"VIS {vm // 1000}KM" if vm < 9999 else "VIS 10KM"))
                np.append(f"visibilitas {vm} m")
    with cwx:
        if st.checkbox("⛈️ Ubah Cuaca", value=(idx == 1), key=f"tr_uwx_{idx}"):
            wxo = st.selectbox("Fenomena:", ["TSRA (Hujan Petir)", "+TSRA (Hujan Petir Lebat)", "TS (Badai Petir)", "-RA (Hujan Ringan)", "RA (Hujan Sedang)", "+RA (Hujan Lebat)", "FG (Kabut)", "BR (Mist)", "HZ (Haze)", "SQ (Squall)", "NSW (Cuaca Signifikan Berhenti)"], key=f"tr_wx_{idx}")
            wxc = wxo.split()[0]
            mp.append(wxc); lp.append(wxc); np.append("cuaca signifikan berakhir (NSW)" if wxc == "NSW" else wxo)
    with ccld:
        if st.checkbox("☁️ Ubah Awan", value=(idx == 1), key=f"tr_uc_{idx}"):
            ca = st.selectbox("Jumlah:", ["FEW", "SCT", "BKN", "OVC", "NSC (No Significant Cloud)"], key=f"tr_ca_{idx}")
            if ca.startswith("NSC"):
                mp.append("NSC"); lp.append("NSC"); np.append("tidak ada awan signifikan (NSC)")
            else:
                cf = st.selectbox("Tinggi (FT):", [100, 200, 300, 500, 800, 1000, 1200, 1500, 1800, 2000, 2500, 3000], index=6, key=f"tr_cf_{idx}")
                cb = st.selectbox("Konvektif:", ["Tidak ada", "CB (Cumulonimbus)", "TCU (Towering Cumulus)"], index=1, key=f"tr_cb_{idx}")
                cbc = "" if cb == "Tidak ada" else cb.split()[0]
                mp.append(f"{ca}{cf // 100:03d}{cbc}")
                lp.append(f"CLD {ca} {cf}FT" + (f" {cbc}" if cbc else ""))
                np.append(f"awan {ca} {cf} ft {cbc}".strip())

    return " ".join(mp), " ".join(lp), f"{chg} ({' '.join(ttok) or '2 jam'}): {', '.join(np) or '-'}"


def render_trend_forecast():
    st.markdown('<div class="avi-section">📈 GENERATOR TREND FORECAST (METAR/SPECI &amp; MET REPORT/SPECIAL)</div>', unsafe_allow_html=True)
    with st.expander("ℹ️ Panduan Aturan TREND (ICAO Annex 3 Appendix 5)", expanded=False):
        st.markdown("- Berlaku **2 jam** sejak jam observasi. `NOSIG` = tidak ada perubahan signifikan (`NO SIGNIFICANT CHANGE` di MET REPORT).\n"
                    "- `BECMG` boleh memakai `FM`, `TL`, `FM...TL...`, atau `AT`. `TEMPO` (<1 jam) **dilarang memakai `AT`**.")

    c1, c2, c3 = st.columns([1.2, 1, 1.3])
    jobs = c1.time_input("Jam Observasi (UTC):", dt.datetime.now(dt.timezone.utc).time().replace(second=0, microsecond=0), step=60, key="tr_jobs")
    mode = c2.radio("Kondisi 2 Jam Ke Depan:", ["NOSIG (Tidak Ada Perubahan)", "Ada Perubahan (BECMG / TEMPO)"], key="tr_mode")
    nblk = c3.selectbox("Jumlah Grup:", [1, 2], disabled=mode.startswith("NOSIG"), key="tr_nblk")

    if mode.startswith("NOSIG"):
        s_m, s_l, nar = "NOSIG", "NO SIGNIFICANT CHANGE", f"Prakiraan cuaca 2 jam ke depan sejak pukul {jobs:%H.%M} UTC tidak mengalami perubahan signifikan (NOSIG)."
    else:
        st.markdown("---")
        m1, l1, n1 = _build_trend_block(1, jobs)
        if nblk == 2:
            st.markdown("---")
            m2, l2, n2 = _build_trend_block(2, jobs)
            s_m, s_l, nar = f"{m1} {m2}", f"{l1} {l2}", f"Prakiraan TREND 2 jam ke depan: (1) {n1}; (2) {n2}."
        else:
            s_m, s_l, nar = m1, l1, f"Prakiraan TREND 2 jam ke depan: {n1}."

    st.markdown('---<div class="avi-section">📡 HASIL SANDI TREND SIAP PAKAI</div>', unsafe_allow_html=True)
    o1, o2 = st.columns(2)
    o1.caption("**1. Untuk METAR / SPECI** *(sebelum tanda `=`)*"); o1.code(s_m, language="text")
    o2.caption("**2. Untuk MET REPORT / SPECIAL** *(diseminasi lokal)*"); o2.code(s_l, language="text")
    st.text_area("💬 Terjemahan Bahasa Indonesia:", value=nar, height=85, key="tr_nar_out")


# ==============================================================================
# 9. MENU 4: KOREKSI TAFOR SESUAI ICAO (ANNEX 3) + PREVIEW
# ==============================================================================
def _analyze_and_fix_taf(raw_text: str, mode_label: str, seq_letter: str, tgl_amd: dt.date, jam_amd: dt.time) -> tuple[str, list[tuple[str, str]], dict]:
    """Memeriksa sandi TAF/TAFOR mentah sesuai aturan ICAO Annex 3 dan menyusun sandi terkoreksi."""
    checks: list[tuple[str, str]] = []
    meta = {
        "jenis": mode_label.split()[0],
        "icao": "-",
        "issue": "-",
        "valid": "-",
        "wind": "-",
        "vis": "-",
        "wx": "-",
        "clouds": "-",
        "changes": [],
    }

    cleaned = re.sub(r"\s+", " ", str(raw_text or "").strip().upper())
    if not cleaned:
        return "", [("warn", "Sandi TAFOR masih kosong. Silakan tempel sandi TAF/TAFOR pada kotak input.")], meta

    had_end_sign = cleaned.endswith("=")
    body = cleaned.rstrip("=").strip()
    tokens = body.split(" ")

    # Deteksi awalan TAF / TAF AMD / TAF COR
    idx = 0
    if tokens and tokens[0] in ("TAF", "TAFOR"):
        if tokens[0] == "TAFOR":
            checks.append(("warn", "Awalan `TAFOR` diganti menjadi **`TAF`** sesuai standar kode ICAO Annex 3."))
        idx += 1
        if idx < len(tokens) and tokens[idx] in ("AMD", "COR", "RTD"):
            if tokens[idx] == "RTD":
                checks.append(("warn", "Indikator `RTD` tidak digunakan pada baris teks ICAO; disesuaikan dengan mode koreksi yang dipilih."))
            idx += 1
    else:
        checks.append(("warn", "Awalan `TAF` tidak ditemukan di awal sandi, otomatis ditambahkan."))

    # Deteksi kode ICAO bandara (4 karakter)
    icao_code = "WAMG"
    if idx < len(tokens) and re.fullmatch(r"[A-Z0-9]{4}", tokens[idx]):
        icao_code = tokens[idx]
        idx += 1
        checks.append(("ok", f"Kode stasiun ICAO terdeteksi: **`{icao_code}`**."))
    else:
        checks.append(("warn", "Kode stasiun ICAO 4 huruf tidak terbaca jelas, menggunakan default **`WAMG`**."))

    # Deteksi waktu terbit DDHHMMZ
    orig_issue = f"{tgl_amd:%d}{jam_amd:%H%M}Z"
    if idx < len(tokens) and re.fullmatch(r"\d{6}Z?", tokens[idx]):
        tok_iss = tokens[idx]
        if not tok_iss.endswith("Z"):
            tok_iss += "Z"
            checks.append(("warn", f"Huruf **`Z`** ditambahkan pada waktu terbit (`{tok_iss}`)."))
        else:
            checks.append(("ok", f"Format waktu terbit valid: **`{tok_iss}`**."))
        orig_issue = tok_iss
        idx += 1
    else:
        checks.append(("warn", f"Grup waktu terbit (`DDHHMMZ`) tidak ditemukan, diisi otomatis **`{orig_issue}`**."))

    # Deteksi periode validitas DDHH/DDHH
    orig_valid = f"{tgl_amd:%d}00/{tgl_amd:%d}24"
    if idx < len(tokens) and re.fullmatch(r"\d{4}/\d{4}", tokens[idx]):
        orig_valid = tokens[idx]
        checks.append(("ok", f"Periode validitas TAF asli: **`{orig_valid}`**."))
        idx += 1
    elif idx < len(tokens) and re.fullmatch(r"\d{6}", tokens[idx]):
        # Format lama 6 digit DDHHHH -> konversi ke DDHH/DDHH
        raw_v = tokens[idx]
        orig_valid = f"{raw_v[:4]}/{raw_v[:2]}{raw_v[4:]}"
        checks.append(("warn", f"Format validitas lama (`{raw_v}`) dikonversi ke format 24/30 jam ICAO **`{orig_valid}`**."))
        idx += 1
    else:
        checks.append(("warn", f"Periode validitas (`DDHH/DDHH`) tidak ditemukan, diisi **`{orig_valid}`**."))

    rest_tokens = tokens[idx:]

    # Perapihan token meteorologi pada sisa sandi
    fixed_rest = []
    for tok in rest_tokens:
        # Perbaiki penulisan angin tanpa KT atau gust keliru
        m_wind = re.fullmatch(r"(\d{3}|VRB)(\d{2,3})(?:G(\d{2,3}))?(?:KT|MPS)?", tok)
        if m_wind and not tok.endswith("KT") and not tok.endswith("MPS"):
            tok_new = f"{m_wind.group(1)}{m_wind.group(2)}{('G' + m_wind.group(3)) if m_wind.group(3) else ''}KT"
            checks.append(("warn", f"Satuan **`KT`** ditambahkan pada grup angin (`{tok}` → `{tok_new}`)."))
            tok = tok_new
        fixed_rest.append(tok)

    # Susun prefix & waktu sesuai jenis koreksi ICAO
    new_issue = f"{tgl_amd:%d}{jam_amd:%H%M}Z"
    wmo_hdr = f"FTID31 {icao_code} {tgl_amd:%d}{jam_amd:%H%M}"

    if mode_label.startswith("TAF COR"):
        prefix_icao = f"TAF COR {icao_code} {orig_issue} {orig_valid}"
        wmo_hdr += f" CC{seq_letter}"
        final_valid = orig_valid
        final_issue = orig_issue
        checks.append(("ok", f"**`TAF COR`**: Mempertahankan waktu terbit (`{orig_issue}`) & masa berlaku asli (`{orig_valid}`), dengan indikator WMO **`CC{seq_letter}`**."))
    elif mode_label.startswith("TAF AMD") and "CNL" not in mode_label:
        # Masa berlaku AMD dimulai dari jam terbit AMD sampai akhir validitas TAF asli
        end_valid_part = orig_valid.split("/")[-1]
        amd_valid = f"{tgl_amd:%d}{jam_amd:%H}/{end_valid_part}"
        prefix_icao = f"TAF AMD {icao_code} {new_issue} {amd_valid}"
        wmo_hdr += f" AA{seq_letter}"
        final_valid = amd_valid
        final_issue = new_issue
        checks.append(("ok", f"**`TAF AMD`**: Waktu terbit diperbarui ke **`{new_issue}`** dan masa berlaku disesuaikan menjadi **`{amd_valid}`** (hingga akhir TAF asli), indikator WMO **`AA{seq_letter}`**."))
    elif "CNL" in mode_label:
        end_valid_part = orig_valid.split("/")[-1]
        cnl_valid = f"{tgl_amd:%d}{jam_amd:%H}/{end_valid_part}"
        prefix_icao = f"TAF AMD {icao_code} {new_issue} {cnl_valid} CNL"
        wmo_hdr += f" AA{seq_letter}"
        fixed_rest = []
        final_valid = cnl_valid
        final_issue = new_issue
        checks.append(("ok", f"**Pembatalan TAF (ICAO Template A5-1)**: Menggunakan format **`TAF AMD ... {cnl_valid} CNL=`** (bukan `TAF CNL`)."))
    else:
        prefix_icao = f"TAF {icao_code} {orig_issue} {orig_valid}"
        final_valid = orig_valid
        final_issue = orig_issue

    if not had_end_sign:
        checks.append(("warn", "Tanda akhir berita **`=`** belum ada di akhir sandi, otomatis ditambahkan."))
    else:
        checks.append(("ok", "Tanda penutup berita **`=`** sudah sesuai."))

    # Ekstrak ringkasan parameter untuk preview terjemahan
    main_weather_tokens = []
    chg_groups = []
    cur_chg = []
    in_change = False
    for tok in fixed_rest:
        if tok in ("BECMG", "TEMPO", "PROB30", "PROB40") or re.fullmatch(r"FM\d{6}", tok):
            if cur_chg:
                chg_groups.append(" ".join(cur_chg))
            cur_chg = [tok]
            in_change = True
        elif in_change:
            cur_chg.append(tok)
        else:
            main_weather_tokens.append(tok)
    if cur_chg:
        chg_groups.append(" ".join(cur_chg))

    clouds_found = []
    wx_found = []
    for tok in main_weather_tokens:
        if re.fullmatch(r"(\d{3}|VRB)\d{2,3}(G\d{2,3})?(KT|MPS)", tok):
            meta["wind"] = tok
        elif tok == "CAVOK" or re.fullmatch(r"\d{4}", tok):
            meta["vis"] = "CAVOK (≥ 10 km, tanpa awan/cuaca signifikan)" if tok == "CAVOK" else f"{int(tok)} meter"
        elif re.fullmatch(r"(FEW|SCT|BKN|OVC)\d{3}(CB|TCU)?", tok) or tok == "NSC":
            clouds_found.append(tok)
        elif not tok.startswith(("TX", "TN")):
            wx_found.append(tok)

    meta["icao"] = icao_code
    meta["issue"] = final_issue
    meta["valid"] = final_valid
    meta["wx"] = ", ".join(wx_found) if wx_found else ("DIBATALKAN (CNL)" if "CNL" in mode_label else "Tidak ada cuaca signifikan")
    meta["clouds"] = ", ".join(clouds_found) if clouds_found else "-"
    meta["changes"] = chg_groups

    body_final = f"{prefix_icao} {' '.join(fixed_rest)}".strip() + "="
    full_message = f"{wmo_hdr}\n{body_final}"
    return full_message, checks, meta



# Validator tambahan: tidak menggantikan fungsi koreksi otomatis yang sudah ada.
def _validate_taf_message(raw_text: str) -> tuple[list[dict], dict]:
    """Validasi konservatif struktur dan kelompok TAF. Tidak mengubah sandi asli."""
    findings: list[dict] = []
    meta = {"icao": "-", "issue": "-", "valid": "-", "wind": [], "visibility": [],
            "weather": [], "clouds": [], "changes": [], "raw_taf": "", "wmo": "",
            "jenis": "ROUTINE", "bbb": "-", "bbb_type": "Tanpa BBB"}

    def add(level: str, group: str, token: str, message: str, suggestion: str = ""):
        findings.append({"level": level, "group": group, "token": token or "-",
                         "message": message, "suggestion": suggestion})

    text = str(raw_text or "").strip().upper()
    if not text:
        add("ERROR", "Input", "-", "Sandi TAF masih kosong.")
        return findings, meta

    lines = [re.sub(r"\s+", " ", x.strip()) for x in text.splitlines() if x.strip()]
    taf_idx = next((i for i, line in enumerate(lines) if re.match(r"^TAF(?:\s|$)", line)), None)
    if taf_idx is None:
        # TAFOR bukan indikator resmi dalam baris prakiraan TAF ICAO.
        add("ERROR", "Identitas berita", lines[0], "Awalan TAF tidak ditemukan. Pastikan baris berita diawali TAF.",
            "Periksa apakah teks yang ditempel benar-benar berita TAF.")
        return findings, meta

    meta["wmo"] = " ".join(lines[:taf_idx])
    meta["raw_taf"] = " ".join(lines[taf_idx:])
    if taf_idx > 0:
        wmo = lines[taf_idx - 1].split()
        if len(wmo) >= 3 and re.fullmatch(r"[A-Z]{4}", wmo[1]) and re.fullmatch(r"\d{6}", wmo[2]):
            bbb = wmo[3] if len(wmo) >= 4 else "-"
            meta["bbb"] = bbb
            if bbb == "-":
                meta["bbb_type"] = "Tanpa BBB"
            elif re.fullmatch(r"AA[A-Z]", bbb):
                meta["bbb_type"] = "Amendemen"
            elif re.fullmatch(r"CC[A-Z]", bbb):
                meta["bbb_type"] = "Koreksi"
            elif re.fullmatch(r"RR[A-Z]", bbb):
                meta["bbb_type"] = "Terlambat/delayed"
            else:
                meta["bbb_type"] = "Kode BBB lain/perlu verifikasi"
            add("OK", "WMO heading", " ".join(wmo[:4]), "Pola dasar WMO heading terdeteksi." if bbb == "-" else f"WMO heading terdeteksi dengan BBB {bbb} ({meta['bbb_type']}).")
            if len(wmo) > 4:
                add("WARNING", "WMO heading", " ".join(wmo[4:]), "Ada token tambahan setelah BBB yang belum diperiksa oleh validator.")
        else:
            add("WARNING", "WMO heading", meta["wmo"], "WMO heading ada, tetapi pola dasarnya tidak dapat dipastikan oleh pemeriksaan ini.",
                "Periksa TTAAii, CCCC, DDHHMM, dan BBB sesuai prosedur distribusi yang digunakan.")

    raw = meta["raw_taf"]
    has_end = raw.endswith("=")
    if raw.count("=") > 1 or ("=" in raw and not has_end):
        add("ERROR", "Penutup berita", raw, "Tanda '=' harus hanya muncul satu kali dan berada di akhir berita.")
    elif has_end:
        add("OK", "Penutup berita", "=", "Tanda penutup berita berada di akhir.")
    else:
        add("ERROR", "Penutup berita", "-", "Tanda penutup '=' tidak ditemukan.", "Tambahkan '=' setelah memastikan seluruh kelompok berita sudah lengkap.")

    body = raw[:-1].strip() if has_end else raw.strip()
    tok = body.split()
    i = 0
    if not tok or tok[0] != "TAF":
        add("ERROR", "Identitas berita", tok[0] if tok else "-", "Indikator berita harus TAF.")
        return findings, meta
    i += 1
    if i < len(tok) and tok[i] in ("AMD", "COR"):
        meta["jenis"] = tok[i]
        i += 1
    else:
        meta["jenis"] = "ROUTINE"

    # BBB adalah bagian dari WMO abbreviated heading, bukan bagian dari baris TAF.
    bbb = meta.get("bbb", "-")
    if meta["jenis"] == "AMD":
        if bbb.startswith("CC"):
            add("ERROR", "Kesesuaian AMD/BBB", bbb, "TAF AMD tidak konsisten dengan BBB kelompok koreksi (CCx).", "Periksa apakah berita merupakan amendemen (AAx) atau koreksi (CCx).")
        elif bbb.startswith("AA"):
            add("OK", "Kesesuaian AMD/BBB", bbb, "Indikator TAF AMD konsisten dengan BBB amendemen (AAx).")
        elif bbb != "-":
            add("WARNING", "Kesesuaian AMD/BBB", bbb, "BBB tidak dikenali sebagai kelompok amendemen AAx.")
        else:
            add("WARNING", "Kesesuaian AMD/BBB", "-", "TAF AMD tidak disertai BBB. BBB dapat bersifat opsional sesuai prosedur distribusi yang berlaku; verifikasi aturan lokal.")
    elif meta["jenis"] == "COR":
        if bbb.startswith("AA"):
            add("ERROR", "Kesesuaian COR/BBB", bbb, "TAF COR tidak konsisten dengan BBB kelompok amendemen (AAx).", "Periksa apakah berita merupakan koreksi (CCx) atau amendemen (AAx).")
        elif bbb.startswith("CC"):
            add("OK", "Kesesuaian COR/BBB", bbb, "Indikator TAF COR konsisten dengan BBB koreksi (CCx).")
        elif bbb != "-":
            add("WARNING", "Kesesuaian COR/BBB", bbb, "BBB tidak dikenali sebagai kelompok koreksi CCx.")
        else:
            add("WARNING", "Kesesuaian COR/BBB", "-", "TAF COR tidak disertai BBB. Verifikasi ketentuan distribusi yang berlaku.")
    elif bbb.startswith(("AA", "CC")):
        add("WARNING", "Kesesuaian jenis berita/BBB", bbb, "WMO BBB menunjukkan amendemen/koreksi, tetapi baris TAF tidak mencantumkan AMD/COR.", "Pastikan indikator berita dan BBB merujuk pada tindakan yang sama.")

    if i >= len(tok) or not re.fullmatch(r"[A-Z]{4}", tok[i]):
        add("ERROR", "Kode lokasi", tok[i] if i < len(tok) else "-", "Kode lokasi ICAO harus terdiri dari empat huruf.")
        return findings, meta
    meta["icao"] = tok[i]
    add("OK", "Kode lokasi", tok[i], "Format kode lokasi empat huruf terdeteksi.")
    i += 1

    if i >= len(tok) or not re.fullmatch(r"\d{6}Z", tok[i]):
        add("ERROR", "Waktu penerbitan", tok[i] if i < len(tok) else "-", "Format waktu penerbitan harus DDHHMMZ.")
        issue_ok = False
    else:
        issue = tok[i]
        dd, hh, mm = int(issue[:2]), int(issue[2:4]), int(issue[4:6])
        issue_ok = 1 <= dd <= 31 and 0 <= hh <= 23 and 0 <= mm <= 59
        meta["issue"] = issue
        add("OK" if issue_ok else "ERROR", "Waktu penerbitan", issue,
            "Tanggal dan jam penerbitan berada dalam rentang format." if issue_ok else "Nilai tanggal/jam/menit pada waktu penerbitan tidak valid.")
    i += 1

    if i >= len(tok) or not re.fullmatch(r"\d{4}/\d{4}", tok[i]):
        add("ERROR", "Periode validitas", tok[i] if i < len(tok) else "-", "Format periode validitas harus DDHH/DDHH.")
    else:
        valid = tok[i]
        a, b = valid.split("/")
        vals_ok = (1 <= int(a[:2]) <= 31 and 1 <= int(b[:2]) <= 31 and
                   0 <= int(a[2:]) <= 23 and 0 <= int(b[2:]) <= 23)
        meta["valid"] = valid
        add("OK" if vals_ok else "ERROR", "Periode validitas", valid,
            "Format DDHH/DDHH terdeteksi." if vals_ok else "Tanggal atau jam periode validitas berada di luar rentang yang diperiksa.")
    i += 1

    # Simpan periode dasar dan periksa rentang waktu, bukan hanya pola DDHH/DDHH.
    base_period = None
    if meta.get("valid") and re.fullmatch(r"\d{4}/\d{4}", meta["valid"]):
        base_period = meta["valid"]

    groups = tok[i:]
    # TAF cancellation adalah bentuk berita tersendiri; tidak memerlukan grup cuaca.
    if "CNL" in groups:
        if groups == ["CNL"]:
            add("OK", "Pembatalan TAF (CNL)", "CNL", "Format pembatalan dikenali. Kelompok meteorologi tidak diwajibkan pada berita pembatalan.")
            if meta["jenis"] == "COR":
                add("WARNING", "Jenis berita CNL", "TAF COR ... CNL", "Pembatalan dengan indikator COR perlu dikonfirmasi terhadap prosedur penerbitan nasional/lokal.")
            return findings, meta
        else:
            add("ERROR", "Pembatalan TAF (CNL)", " ".join(groups), "CNL harus menjadi satu-satunya kelompok setelah periode validitas; ditemukan token tambahan atau kelompok prakiraan setelah CNL.", "Periksa format pembatalan. Contoh: TAF WAMG 300800Z 3006/0106 CNL=")
            return findings, meta
    if not groups:
        add("ERROR", "Kelompok meteorologi", "-", "Kelompok meteorologi setelah periode validitas tidak ditemukan. Jika bermaksud membatalkan TAF, gunakan CNL sesuai format.")
        return findings, meta

    wind_re = re.compile(r"^(\d{3}|VRB)(\d{2,3})(G(\d{2,3}))?(KT|MPS)$")
    cloud_re = re.compile(r"^(FEW|SCT|BKN|OVC)(///|\d{3})(CB|TCU)?$")
    wx_codes = {"DZ", "RA", "SN", "SG", "IC", "PL", "GR", "GS", "UP", "BR", "FG", "FU", "VA", "DU", "SA", "HZ", "PY", "PO", "SQ", "FC", "SS", "DS", "TS", "SH", "FZ", "MI", "PR", "BC", "DR", "BL", "VC"}
    change_markers = {"TEMPO", "BECMG", "PROB30", "PROB40"}
    recognized = set()
    change_periods = []
    fm_times = []
    for n, token in enumerate(groups):
        if token in change_markers:
            meta["changes"].append(token)
            recognized.add(n)
            if n + 1 >= len(groups):
                add("ERROR", "Kelompok perubahan", token, "Indikator perubahan tidak diikuti periode waktu/kelompok yang sesuai.")
            elif token in ("PROB30", "PROB40") and groups[n+1] == "TEMPO":
                # Bentuk PROBxx TEMPO DDHH/DDHH: periode melekat pada TEMPO.
                recognized.add(n+1)
            elif not re.fullmatch(r"\d{4}/\d{4}", groups[n+1]):
                add("ERROR", "Periode kelompok perubahan", groups[n+1], f"{token} harus diikuti periode DDHH/DDHH.")
            else:
                recognized.add(n+1)
                a, b = groups[n+1].split("/")
                if not (1 <= int(a[:2]) <= 31 and 1 <= int(b[:2]) <= 31 and 0 <= int(a[2:]) <= 23 and 0 <= int(b[2:]) <= 23):
                    add("ERROR", "Periode kelompok perubahan", groups[n+1], "Nilai tanggal/jam pada periode kelompok perubahan tidak valid.")
                else:
                    change_periods.append((token, groups[n+1]))
                    add("OK", "Periode kelompok perubahan", groups[n+1], "Format periode kelompok perubahan terdeteksi; konsistensi waktunya diperiksa terpisah.")
        elif re.fullmatch(r"FM\d{6}", token):
            recognized.add(n)
            dd, hh, mm = int(token[2:4]), int(token[4:6]), int(token[6:8])
            good = 1 <= dd <= 31 and 0 <= hh <= 23 and 0 <= mm <= 59
            fm_times.append((token, f"{dd:02d}{hh:02d}", mm))
            meta["changes"].append("FM")
            add("OK" if good else "ERROR", "Kelompok FM", token,
                "Format FMDDHHMM terdeteksi." if good else "Tanggal/jam pada kelompok FM tidak valid.")
        elif token in ("CAVOK", "NSC", "NCD", "SKC", "CLR", "VV///"):
            recognized.add(n)
            if token == "CAVOK": meta["visibility"].append(token)
            else: meta["clouds"].append(token)
            add("OK", "Visibilitas/awan", token, "Kode khusus dikenali.")
        elif wind_re.fullmatch(token):
            recognized.add(n)
            m = wind_re.fullmatch(token)
            direction, speed, gust, unit = m.group(1), int(m.group(2)), int(m.group(4) or 0), m.group(5)
            good = (direction == "VRB" or 0 <= int(direction) <= 360) and speed <= 199 and (not gust or gust >= speed)
            meta["wind"].append(token)
            add("OK" if good else "ERROR", "Angin", token,
                "Format kelompok angin dikenali." if good else "Arah/kecepatan/gust angin perlu diperiksa (gust tidak boleh lebih rendah dari kecepatan rata-rata).")
        elif re.fullmatch(r"\d{4}", token):
            recognized.add(n); meta["visibility"].append(token)
            add("OK", "Visibilitas", token, "Kelompok visibilitas empat digit dikenali.")
        elif cloud_re.fullmatch(token):
            recognized.add(n); meta["clouds"].append(token)
            base = token[:3]
            height = token[3:6]
            good = height == "///" or int(height) <= 100
            add("OK" if good else "ERROR", "Awan", token,
                "Format kelompok awan dikenali." if good else "Nilai tinggi dasar awan perlu diperiksa.")
        elif re.fullmatch(r"(TX|TN)(M?\d{2})/\d{4}Z", token):
            recognized.add(n)
            add("OK", "Suhu ekstrem", token, "Kelompok suhu maksimum/minimum dikenali.")
        elif token == "NSW":
            recognized.add(n); add("OK", "Cuaca", token, "Penanda berakhirnya cuaca signifikan dikenali.")
        elif token in ("PROB30", "PROB40"):
            recognized.add(n)
        elif re.fullmatch(r"[+-]?(VC)?(MI|PR|BC|DR|BL|SH|TS|FZ)?(DZ|RA|SN|SG|IC|PL|GR|GS|UP|BR|FG|FU|VA|DU|SA|HZ|PY|PO|SQ|FC|SS|DS){1,2}", token):
            recognized.add(n); meta["weather"].append(token)
            add("OK", "Cuaca", token, "Kode cuaca signifikan dikenali.")
        elif re.fullmatch(r"WS\w+", token):
            recognized.add(n); add("OK", "Windshear", token, "Kelompok wind shear dikenali; detail format perlu pemeriksaan sesuai prosedur lokal.")

    # Pemeriksaan kronologi periode validitas TAF dan kelompok perubahan.
    # Karena sandi hanya memuat DDHH (tanpa bulan/tahun), untuk pergantian bulan
    # diuji kemungkinan panjang bulan 28, 29, 30, dan 31 hari.
    def _ddhh_parts(value: str):
        day, hour = int(value[:2]), int(value[2:])
        return day, hour

    def _duration_hours(start: str, end: str) -> int:
        sd, sh = _ddhh_parts(start)
        ed, eh = _ddhh_parts(end)
        delta = (ed - sd) * 24 + (eh - sh)
        if delta < 0:
            candidates = [delta + days * 24 for days in (28, 29, 30, 31)]
            positive = [value for value in candidates if value > 0]
            return min(positive) if positive else delta
        return delta

    def _offset_from_base(start: str, point: str) -> int:
        sd, sh = _ddhh_parts(start)
        pd, ph = _ddhh_parts(point)
        delta = (pd - sd) * 24 + (ph - sh)
        if delta < 0:
            delta += 28 * 24
        return delta

    if base_period:
        base_start, base_end = base_period.split("/")
        base_duration = _duration_hours(base_start, base_end)
        if base_duration <= 0:
            add("ERROR", "Kronologi periode validitas", base_period,
                "Waktu akhir periode validitas tidak berada setelah waktu awal.",
                "Periksa DDHH awal/akhir dan kemungkinan salah ketik tanggal.")
        elif base_duration > 30:
            add("ERROR", "Durasi periode validitas", base_period,
                f"Periode validitas terhitung sekitar {base_duration} jam; melebihi batas maksimum 30 jam yang digunakan validator.",
                "Periksa kembali DDHH awal/akhir. Pastikan tanggal awal dan akhir sesuai waktu penerbitan TAF.")
        else:
            add("OK", "Durasi periode validitas", base_period,
                f"Durasi periode validitas sekitar {base_duration} jam dan tidak melebihi 30 jam.")

        for change_type, period in change_periods:
            ch_start, ch_end = period.split("/")
            ch_duration = _duration_hours(ch_start, ch_end)
            start_offset = _offset_from_base(base_start, ch_start)
            end_offset = start_offset + ch_duration
            if ch_duration <= 0:
                add("ERROR", "Kronologi kelompok perubahan", period,
                    f"Periode {change_type} memiliki waktu akhir yang tidak setelah waktu awal.",
                    "Periksa kembali tanggal dan jam pada kelompok perubahan.")
            elif ch_duration > 30:
                add("ERROR", "Durasi kelompok perubahan", period,
                    f"Durasi {change_type} sekitar {ch_duration} jam; periksa kembali rentang waktunya.")
            elif start_offset > base_duration or end_offset > base_duration:
                add("ERROR", "Kesesuaian periode perubahan", period,
                    f"Periode {change_type} berada di luar periode validitas TAF utama ({base_period}).",
                    "Sesuaikan periode TEMPO/BECMG/PROB agar seluruhnya berada di dalam periode validitas TAF.")
            else:
                add("OK", "Kesesuaian periode perubahan", period,
                    f"Periode {change_type} berada dalam rentang validitas TAF utama.")
            if change_type == "BECMG" and ch_duration > 4:
                add("ERROR", "Durasi BECMG", period, f"Periode BECMG berlangsung {ch_duration} jam; melebihi batas 4 jam yang digunakan pemeriksaan ini.", "Periksa kembali periode perubahan bertahap dan ketentuan nasional yang berlaku.")
            elif change_type == "BECMG" and ch_duration > 2:
                add("WARNING", "Durasi BECMG", period, f"Periode BECMG berlangsung {ch_duration} jam; durasi lebih dari 2 jam perlu verifikasi terhadap kondisi dan ketentuan yang berlaku.")
            if change_type == "TEMPO":
                add("WARNING", "Makna TEMPO", period, "Validator memeriksa rentang waktunya, tetapi tidak dapat memastikan dari sandi saja bahwa setiap fluktuasi berlangsung kurang dari 1 jam dan total periode fluktuasi kurang dari setengah interval tersebut.", "Pastikan karakter fluktuasi sementara sesuai definisi TEMPO.")

        # FM harus jatuh di dalam validitas TAF dan tersusun kronologis.
        fm_offsets = []
        for fm_token, fm_ddhh, fm_mm in fm_times:
            fm_offset = _offset_from_base(base_start, fm_ddhh)
            fm_offsets.append((fm_token, fm_offset))
            if fm_mm != 0:
                add("WARNING", "Waktu kelompok FM", fm_token, "FM menggunakan menit selain 00. Verifikasi ketentuan format dan penerbitan yang berlaku.")
            if fm_offset < 0 or fm_offset >= base_duration:
                add("ERROR", "Kesesuaian waktu FM", fm_token, f"Waktu FM berada di luar periode validitas TAF ({base_period}).")
            else:
                add("OK", "Kesesuaian waktu FM", fm_token, "Waktu mulai FM berada di dalam periode validitas TAF.")
        if len(fm_offsets) > 1:
            ordered = [x[1] for x in fm_offsets]
            if ordered != sorted(ordered) or len(set(ordered)) != len(ordered):
                add("ERROR", "Urutan kelompok FM", ", ".join(x[0] for x in fm_offsets), "Kelompok FM tidak tersusun kronologis atau terdapat waktu FM duplikat.")
            else:
                add("OK", "Urutan kelompok FM", ", ".join(x[0] for x in fm_offsets), "Kelompok FM tersusun kronologis.")

    # PROB tidak digunakan untuk menyatakan perubahan bertahap BECMG.
    for n, token in enumerate(groups):
        if token in ("PROB30", "PROB40"):
            next_token = groups[n + 1] if n + 1 < len(groups) else ""
            if next_token == "BECMG":
                add("ERROR", "Kombinasi PROB/BECMG", token + " BECMG", "PROB tidak boleh dikombinasikan dengan BECMG.")
            elif next_token not in ("TEMPO",) and not re.fullmatch(r"\d{4}/\d{4}", next_token):
                add("ERROR", "Kelompok PROB", token, "PROB30/PROB40 harus diikuti periode waktu atau TEMPO beserta periode waktunya.")

    # Pemeriksaan urutan dasar: angin dan visibilitas biasanya mendahului cuaca/awan.
    if not meta["wind"]:
        add("WARNING", "Angin", "-", "Kelompok angin tidak terdeteksi. Pastikan memang tidak ada kelompok angin yang dimaksudkan.")
    if not meta["visibility"]:
        add("WARNING", "Visibilitas", "-", "Kelompok visibilitas tidak terdeteksi.")

    # Token yang belum dikenali ditampilkan satu per satu, bukan diubah otomatis.
    for n, token in enumerate(groups):
        if n not in recognized:
            add("WARNING", "Token belum dikenali", token,
                "Validator belum mengenali token ini. Jangan langsung menghapus/mengubahnya; periksa tabel kode ICAO dan konteks kelompoknya.")

    if meta["changes"]:
        add("OK", "Kelompok perubahan", ", ".join(meta["changes"]), "Indikator kelompok perubahan ditemukan; periksa kembali kesesuaian waktu dan makna meteorologisnya.")
    else:
        add("OK", "Kelompok perubahan", "-", "Tidak ditemukan kelompok perubahan TEMPO/BECMG/PROB/FM.")


    return findings, meta


def render_taf_correction():
    st.markdown('<div class="avi-section">🛠️ KOREKSI &amp; VALIDASI BERITA TAFOR / TAF SESUAI ICAO ANNEX 3</div>', unsafe_allow_html=True)

    with st.expander("ℹ️ Aturan Koreksi TAFOR / TAF Menurut ICAO Annex 3 (Bab 6 & Appendix 5)", expanded=False):
        st.markdown("""
        * **`TAF COR` (Corrected):** Digunakan **hanya untuk memperbaiki kesalahan ketik (*typo*), salah sandi, atau salah format** tanpa mengubah makna prakiraan cuaca. Waktu terbit & masa berlaku (`DDHH/DDHH`) tetap mengikuti TAF asli; header WMO menggunakan **`CCA` / `CCB`**.
        * **`TAF AMD` (Amended):** Digunakan apabila prakiraan cuaca yang berlaku **tidak lagi mewakili kondisi cuaca yang diprakirakan** (melewati *amendment criteria* ICAO). Waktu terbit (`DDHHMMZ`) dan jam awal masa berlaku diubah ke waktu terbit AMD; header WMO menggunakan **`AAA` / `AAB`**.
        * **`TAF AMD ... CNL` (Cancelled):** Pembatalan TAF (misal bandara tutup operasional) ditulis sebagai **`TAF AMD [ICAO] [DDHHMMZ] [DDHH/DDHH] CNL=`** (tidak memakai `TAF CNL`).
        """)

    default_sample = "TAF WAMG 300500Z 3006/0106 12010KT 9999 FEW020 SCT025 TEMPO 3008/3012 3000 TSRA BKN015CB="

    c1, c2, c3, c4 = st.columns([1.6, 0.8, 1, 1])
    now_u = dt.datetime.now(dt.timezone.utc)
    mode_cor = c1.selectbox(
        "Jenis Tindakan ICAO:",
        [
            "TAF COR (Koreksi Kesalahan Ketik / Format)",
            "TAF AMD (Amendemen Perubahan Cuaca Signifikan)",
            "TAF AMD ... CNL (Pembatalan TAFOR / Cancel)",
            "Validasi Format Saja (TAF Rutin)",
        ],
        key="taf_cor_mode",
    )
    seq_let = c2.selectbox("Urutan ke-:", ["A", "B", "C", "D"], help="A = koreksi/amendemen ke-1 (CCA/AAA), B = ke-2 (CCB/AAB), dst.", key="taf_cor_seq")
    tgl_cor = c3.date_input("Tanggal Koreksi/AMD (UTC):", now_u.date(), key="taf_cor_tgl")
    jam_cor = c4.time_input("Jam Koreksi/AMD (UTC):", now_u.time().replace(second=0, microsecond=0), step=60, key="taf_cor_jam")

    col_in, col_out = st.columns(2, gap="large")
    with col_in:
        st.markdown("#### 📥 1. Sandi TAFOR / TAF Awal (Input)")
        raw_taf = st.text_area(
            "Tempelkan sandi TAF/TAFOR yang akan dikoreksi:",
            value=default_sample,
            height=175,
            key="taf_raw_input",
            help="Anda dapat menempelkan sandi TAF 1 baris atau 2 baris (dengan WMO header).",
        )
        # Jika input berisi 2 baris (ada WMO header di baris pertama), ambil baris TAF-nya untuk diproses
        raw_lines = [ln.strip() for ln in raw_taf.splitlines() if ln.strip()]
        taf_line_to_parse = next((ln for ln in raw_lines if ln.upper().startswith(("TAF", "TAFOR"))), raw_lines[-1] if raw_lines else "")

        fixed_msg, check_list, meta = _analyze_and_fix_taf(taf_line_to_parse, mode_cor, seq_let, tgl_cor, jam_cor)

        st.markdown("#### 🔍 Hasil Pemeriksaan Aturan ICAO")
        for level, msg in check_list:
            if level == "ok":
                st.success(f"✅ {msg}")
            else:
                st.warning(f"⚠️ {msg}")

        st.markdown("#### 🧪 Quality Control TAF (AMD/COR/CNL, BBB, dan grup perubahan)")
        qc_findings, qc_meta = _validate_taf_message(raw_taf)
        qc_errors = sum(x["level"] == "ERROR" for x in qc_findings)
        qc_warnings = sum(x["level"] == "WARNING" for x in qc_findings)
        q1, q2 = st.columns(2)
        q1.metric("ERROR", qc_errors)
        q2.metric("WARNING", qc_warnings)
        for item in qc_findings:
            label = f"{item['group']} · {item['token']} — {item['message']}"
            if item["level"] == "ERROR":
                st.error(label)
            elif item["level"] == "WARNING":
                st.warning(label)
            else:
                st.success(label)
            if item.get("suggestion"):
                st.caption("Saran: " + item["suggestion"])

    with col_out:
        st.markdown("#### 📤 2. Sandi Hasil Koreksi (Editable & Siap Kirim)")
        sig_taf = (fixed_msg,)
        if st.session_state.get("taf_cor_sig") != sig_taf:
            st.session_state["taf_cor_edited"] = fixed_msg
            st.session_state["taf_cor_sig"] = sig_taf

        edited_final = st.text_area(
            "Edit detail cuaca/sandi hasil koreksi bila diperlukan:",
            key="taf_cor_edited",
            height=175,
        )

        st.markdown("#### 👁️ Preview Perbandingan & Ringkasan Sandi")
        st.markdown(
            f"""
            <div style="border:1.5px solid #8FB8DE; border-radius:14px; background:#FFFFFF; padding:16px 18px; box-shadow:0 4px 14px rgba(11,61,110,.08);">
                <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px; border-bottom:1px solid #E2E8F0; padding-bottom:8px;">
                    <span style="font-weight:800; color:#0B3D6E; font-size:0.95rem;">PREVIEW BERITA ICAO • {meta['icao']}</span>
                    <span style="padding:3px 10px; border-radius:999px; background:#E3F0FB; color:#1565C0; font-weight:800; font-size:0.78rem;">{meta['jenis']}</span>
                </div>
                <div style="font-size:0.78rem; font-weight:700; color:#64748B; margin-bottom:4px;">SANDI SEBELUM KOREKSI:</div>
                <pre style="background:#F8FAFC; border:1px solid #E2E8F0; border-radius:8px; padding:9px 11px; font-size:0.82rem; color:#475569; white-space:pre-wrap; margin-bottom:12px;">{raw_taf.strip() or '-'}</pre>
                <div style="font-size:0.78rem; font-weight:700; color:#1B8A4C; margin-bottom:4px;">SANDI TERKOREKSI (SIAP TRANSMISI GTS / BMKG SATU):</div>
                <pre style="background:#F0FDF4; border:1.5px solid #86EFAC; border-radius:8px; padding:10px 12px; font-size:0.86rem; font-weight:700; color:#0B3D6E; white-space:pre-wrap; margin-bottom:12px;">{edited_final.strip() or '-'}</pre>
                <div style="font-size:0.82rem; color:#1E293B; line-height:1.55;">
                    <b>• Stasiun / Issue / Valid:</b> {meta['icao']} &bull; {meta['issue']} &bull; Valid <code>{meta['valid']}</code><br>
                    <b>• Angin &amp; Visibilitas Utama:</b> {meta['wind']} &bull; {meta['vis']}<br>
                    <b>• Cuaca &amp; Awan Utama:</b> {meta['wx']} &bull; {meta['clouds']}<br>
                    <b>• Grup Perubahan:</b> {(' | '.join(meta['changes'])) if meta['changes'] else 'Tidak ada grup perubahan'}
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.write("")
        st.download_button(
            "⬇️ Download Sandi TAFOR Terkoreksi (.txt)",
            data=edited_final.strip(),
            file_name=f"TAF_{meta['icao']}_{tgl_cor:%Y%m%d}_{jam_cor:%H%M}Z.txt",
            mime="text/plain",
            use_container_width=True,
            type="primary",
            key="taf_cor_dl",
        )


# ==============================================================================
# 10. MENU 5: FLYER PRAKIRAAN CUACA BANDARA (1080×1350 PX)
# ==============================================================================
PERIODS = ["PAGI", "SIANG", "MALAM", "DINI HARI"]
WEATHER_OPTIONS = ["Cerah", "Cerah Berawan", "Berawan", "Berawan Tebal", "Udara Kabur", "Kabut", "Hujan Ringan", "Hujan Sedang", "Hujan Lebat", "Hujan Petir"]
WIND_DIRECTIONS = ["Utara (N)", "Timur Laut (NE)", "Timur (E)", "Tenggara (SE)", "Selatan (S)", "Barat Daya (SW)", "Barat (W)", "Barat Laut (NW)", "Variabel (VRB)"]


def _num(v):
    m = re.search(r"-?\d+(?:[.,]\d+)?", str(v or ""))
    return float(m.group(0).replace(",", ".")) if m else None


def _wcode(v):
    s = str(v or "").upper()
    m = re.search(r"\b(VRB|N|NE|E|SE|S|SW|W|NW)\b", s)
    if m:
        return m.group(1)
    for k, c in [("UTARA", "N"), ("TIMUR LAUT", "NE"), ("TIMUR", "E"), ("TENGGARA", "SE"), ("SELATAN", "S"), ("BARAT DAYA", "SW"), ("BARAT", "W"), ("BARAT LAUT", "NW")]:
        if k in s:
            return c
    return "VRB"


CARD_OPACITY = 0.80


def _card_bg(base, box, radius, fill, outline=None, width=2, opacity=CARD_OPACITY):
    x1, y1, x2, y2 = [int(v) for v in box]
    lay = Image.new("RGBA", (x2 - x1 + 1, y2 - y1 + 1), (0, 0, 0, 0))
    ld = ImageDraw.Draw(lay)
    ld.rounded_rectangle((0, 0, x2 - x1, y2 - y1), radius=radius, fill=_rgba(fill, 255 * opacity))
    if outline:
        ld.rounded_rectangle((0, 0, x2 - x1, y2 - y1), radius=radius, outline=_rgba(outline), width=width)
    base.alpha_composite(lay, (x1, y1))


WX_ICON_W, WX_ICON_H, WX_SS = 170, 146, 3


def _wx_kind(cond: str) -> str:
    s = str(cond).upper()
    if "PETIR" in s or "BADAI" in s:
        return "petir"
    if "HUJAN" in s:
        return "hujan_lebat" if "LEBAT" in s else ("hujan_ringan" if "RINGAN" in s else "hujan")
    if "KABUT" in s:
        return "kabut"
    if "KABUR" in s or "ASAP" in s or "HAZE" in s:
        return "kabur"
    if "TEBAL" in s or "MENDUNG" in s:
        return "tebal"
    if "CERAH" in s and "BERAWAN" in s:
        return "cerah_berawan"
    if "BERAWAN" in s:
        return "berawan"
    if "CERAH" in s:
        return "cerah"
    return "berawan"


def _grad_masked(mask, top, bottom, horizontal=False):
    out = Image.new("RGBA", mask.size, (0, 0, 0, 0))
    bb = mask.getbbox()
    if bb:
        g = _gradient(bb[2] - bb[0], bb[3] - bb[1], [(0, top), (1, bottom)], horizontal).convert("RGBA")
        out.paste(g, bb[:2])
    out.putalpha(mask)
    return out


def _soft_shadow(cv, mask, dx, dy, blur, alpha, col="#0B2545"):
    from PIL import ImageFilter
    sh = Image.new("RGBA", cv.size, _rgba(col, 0))
    sh.putalpha(ImageChops.offset(mask, int(dx), int(dy)).point(lambda v: v * alpha // 255).filter(ImageFilter.GaussianBlur(blur)))
    cv.alpha_composite(sh)


def _sphere(d, light, mid, dark):
    import numpy as np
    yy, xx = np.mgrid[0:d, 0:d].astype(np.float32)
    c, r = (d - 1) / 2, d / 2
    alpha = np.clip(r - np.hypot(xx - c, yy - c) + 0.5, 0, 1)
    t = np.clip(np.hypot(xx - d * 0.36, yy - d * 0.32) / (d * 0.82), 0, 1)[..., None]
    cl, cm, cd = [np.array(ImageColor.getrgb(x)[:3], np.float32) for x in (light, mid, dark)]
    rgb = np.where(t < 0.5, cl + (cm - cl) * (t / 0.5), cm + (cd - cm) * ((t - 0.5) / 0.5))
    return Image.fromarray(np.dstack([rgb.astype(np.uint8), (alpha * 255).astype(np.uint8)]), "RGBA")


def _draw_sun_3d(cv, cx, cy, r, k, rays=True):
    from PIL import ImageFilter
    glow = Image.new("RGBA", cv.size, _rgba("#FDE68A", 0))
    gm = Image.new("L", cv.size, 0)
    ImageDraw.Draw(gm).ellipse(((cx - r * 1.55) * k, (cy - r * 1.55) * k, (cx + r * 1.55) * k, (cy + r * 1.55) * k), fill=120)
    glow.putalpha(gm.filter(ImageFilter.GaussianBlur(r * 0.45 * k)))
    cv.alpha_composite(glow)
    if rays:
        rm = Image.new("L", cv.size, 0)
        rd = ImageDraw.Draw(rm)
        for deg in range(0, 360, 30):
            a0, a1, am = math.radians(deg - 7), math.radians(deg + 7), math.radians(deg)
            r1, r2 = r * 1.18, r * 1.62
            rd.polygon([((cx + r1 * math.cos(a0)) * k, (cy + r1 * math.sin(a0)) * k),
                        ((cx + r2 * math.cos(am)) * k, (cy + r2 * math.sin(am)) * k),
                        ((cx + r1 * math.cos(a1)) * k, (cy + r1 * math.sin(a1)) * k)], fill=255)
        cv.alpha_composite(_grad_masked(rm, "#FCD34D", "#F59E0B"))
    d = int(r * 2 * k)
    sp = _sphere(d, "#FFF7C2", "#FBBF24", "#EA7A0C")
    m = sp.getchannel("A")
    full = Image.new("L", cv.size, 0)
    full.paste(m, (int((cx - r) * k), int((cy - r) * k)))
    _soft_shadow(cv, full, 2 * k, 4 * k, 4 * k, 80, "#B45309")
    cv.alpha_composite(sp, (int((cx - r) * k), int((cy - r) * k)))


CLOUD_TONES = {
    "putih": ("#FFFFFF", "#C7D7E6", "#8FA9C2"),
    "abu":   ("#E4ECF3", "#9FB3C6", "#5E7790"),
    "gelap": ("#B9C7D6", "#6E869E", "#3B5068"),
}


def _draw_cloud_3d(cv, ox, oy, s, k, tone="putih"):
    from PIL import ImageFilter
    top, bottom, rim = CLOUD_TONES[tone]
    mask = Image.new("L", cv.size, 0)
    md = ImageDraw.Draw(mask)
    for ccx, ccy, r in ((30, 38, 20), (53, 27, 26), (76, 39, 19)):
        md.ellipse(((ox + (ccx - r) * s) * k, (oy + (ccy - r) * s) * k, (ox + (ccx + r) * s) * k, (oy + (ccy + r) * s) * k), fill=255)
    md.rounded_rectangle(((ox + 10 * s) * k, (oy + 34 * s) * k, (ox + 95 * s) * k, (oy + 58 * s) * k), radius=12 * s * k, fill=255)
    _soft_shadow(cv, mask, 3 * k, 6 * k, 5 * k, 95)
    cv.alpha_composite(_grad_masked(mask, top, bottom))
    inner = ImageChops.subtract(mask, ImageChops.offset(mask, 0, int(-5 * s * k)))
    shade = Image.new("RGBA", cv.size, _rgba(rim, 0))
    shade.putalpha(inner.filter(ImageFilter.GaussianBlur(3 * k)).point(lambda v: v * 150 // 255))
    shade.putalpha(ImageChops.multiply(shade.getchannel("A"), mask))
    cv.alpha_composite(shade)
    hm = Image.new("L", cv.size, 0)
    hd = ImageDraw.Draw(hm)
    for hx, hy, hr in ((46, 16, 11), (24, 32, 7)):
        hd.ellipse(((ox + (hx - hr) * s) * k, (oy + (hy - hr * 0.7) * s) * k, (ox + (hx + hr) * s) * k, (oy + (hy + hr * 0.7) * s) * k), fill=170)
    hm = ImageChops.multiply(hm.filter(ImageFilter.GaussianBlur(4 * k)), mask)
    hl = Image.new("RGBA", cv.size, (255, 255, 255, 0))
    hl.putalpha(hm)
    cv.alpha_composite(hl)


def _draw_drop_3d(cv, x, y, L, k):
    m = Image.new("L", cv.size, 0)
    md = ImageDraw.Draw(m)
    r = L * 0.32
    md.ellipse(((x - r) * k, (y + L - 2 * r) * k, (x + r) * k, (y + L) * k), fill=255)
    md.polygon([(x * k, y * k), ((x - r * 0.97) * k, (y + L - r * 1.15) * k), ((x + r * 0.97) * k, (y + L - r * 1.15) * k)], fill=255)
    m = m.rotate(-14, center=(x * k, (y + L / 2) * k), resample=Image.Resampling.BICUBIC)
    _soft_shadow(cv, m, 2 * k, 3 * k, 2 * k, 70)
    cv.alpha_composite(_grad_masked(m, "#7DD3FC", "#0369A1"))
    ImageDraw.Draw(cv).ellipse(((x - r * 0.55) * k, (y + L - r * 1.5) * k, (x - r * 0.05) * k, (y + L - r * 0.9) * k), fill=(255, 255, 255, 170))


def _draw_bolt_3d(cv, ox, oy, s, k):
    pts = [(10, 0), (30, 0), (20, 20), (34, 20), (6, 58), (14, 30), (0, 30)]
    P = [((ox + x * s) * k, (oy + y * s) * k) for x, y in pts]
    m = Image.new("L", cv.size, 0)
    ImageDraw.Draw(m).polygon(P, fill=255)
    _soft_shadow(cv, m, 3 * k, 4 * k, 3 * k, 110, "#7C2D12")
    cv.alpha_composite(_grad_masked(m, "#FEF08A", "#F59E0B"))
    ImageDraw.Draw(cv).line(P + [P[0]], fill=(180, 83, 9, 255), width=int(1.4 * k), joint="curve")


def _draw_fog_3d(cv, y0, k, n=3, cx=85):
    for i in range(n):
        w = 104 - i * 14 if i % 2 == 0 else 86
        x0 = cx - w / 2 + (8 if i % 2 else -4)
        m = Image.new("L", cv.size, 0)
        ImageDraw.Draw(m).rounded_rectangle((x0 * k, (y0 + i * 13) * k, (x0 + w) * k, (y0 + i * 13 + 8) * k), radius=4 * k, fill=255)
        _soft_shadow(cv, m, 1 * k, 2 * k, 2 * k, 60)
        cv.alpha_composite(_grad_masked(m, "#F1F5F9", "#94A3B8"))


@lru_cache(maxsize=16)
def _wx_icon_3d(kind: str) -> Image.Image:
    k = WX_SS
    cv = Image.new("RGBA", (WX_ICON_W * k, WX_ICON_H * k), (0, 0, 0, 0))
    if kind == "cerah":
        _draw_sun_3d(cv, 85, 68, 33, k)
    elif kind == "cerah_berawan":
        _draw_sun_3d(cv, 66, 50, 26, k)
        _draw_cloud_3d(cv, 38, 58, 1.08, k, "putih")
    elif kind in ("berawan", "tebal"):
        _draw_cloud_3d(cv, 58, 24, 0.82, k, "abu" if kind == "berawan" else "gelap")
        _draw_cloud_3d(cv, 22, 50, 1.18, k, "putih" if kind == "berawan" else "abu")
    elif kind.startswith("hujan"):
        _draw_cloud_3d(cv, 26, 14, 1.15, k, "abu" if kind == "hujan_ringan" else "gelap")
        xs = {"hujan_ringan": (66, 100), "hujan": (52, 84, 116), "hujan_lebat": (44, 68, 92, 116)}[kind]
        for i, x in enumerate(xs):
            _draw_drop_3d(cv, x, 92 + (i % 2) * 12, 26, k)
    elif kind == "petir":
        _draw_cloud_3d(cv, 26, 10, 1.15, k, "gelap")
        _draw_drop_3d(cv, 52, 96, 22, k)
        _draw_drop_3d(cv, 118, 100, 22, k)
        _draw_bolt_3d(cv, 70, 72, 1.15, k)
    elif kind == "kabut":
        _draw_cloud_3d(cv, 30, 16, 1.0, k, "abu")
        _draw_fog_3d(cv, 84, k, 4)
    elif kind == "kabur":
        _draw_sun_3d(cv, 85, 52, 28, k, rays=False)
        _draw_fog_3d(cv, 74, k, 4)
    return cv.resize((WX_ICON_W, WX_ICON_H), Image.Resampling.LANCZOS)


def _draw_wx_icon(base, cond, cx, cy):
    ic = _wx_icon_3d(_wx_kind(cond))
    base.alpha_composite(ic, (int(cx - WX_ICON_W / 2), int(cy - WX_ICON_H / 2)))


def _draw_compass(draw, cx, cy, rad, wc):
    draw.ellipse((cx - rad, cy - rad, cx + rad, cy + rad), fill="#FFFFFF", outline="#1E7E54", width=3)
    draw.ellipse((cx - rad + 6, cy - rad + 6, cx + rad - 6, cy + rad - 6), outline="#CBE5D8", width=1)
    for deg in range(0, 360, 45):
        r = math.radians(deg)
        draw.line((cx + (rad - 5) * math.cos(r), cy + (rad - 5) * math.sin(r), cx + rad * math.cos(r), cy + rad * math.sin(r)), fill="#1E7E54", width=2)
    for lbl, px, py, col in [("N", cx, cy - rad + 13, "#B91C1C"), ("E", cx + rad - 12, cy, "#1E3A5F"), ("S", cx, cy + rad - 13, "#1E3A5F"), ("W", cx - rad + 12, cy, "#1E3A5F")]:
        _center(draw, px, py, lbl, _font(12, True), col)
    ang = {"N": -90, "NE": -45, "E": 0, "SE": 45, "S": 90, "SW": 135, "W": 180, "NW": -135}
    if wc in ang:
        r, bk, al = math.radians(ang[wc]), math.radians(ang[wc]) + math.pi, rad - 18
        sx, sy, ex, ey = cx + al * 0.5 * math.cos(bk), cy + al * 0.5 * math.sin(bk), cx + al * math.cos(r), cy + al * math.sin(r)
        draw.line((sx, sy, ex, ey), fill="#0284C7", width=5)
        draw.ellipse((sx - 3, sy - 3, sx + 3, sy + 3), fill="#0F294A")
        draw.polygon([(ex, ey), (ex + 14 * math.cos(bk + 0.45), ey + 14 * math.sin(bk + 0.45)), (ex + 14 * math.cos(bk - 0.45), ey + 14 * math.sin(bk - 0.45))], fill="#0369A1")
    else:
        _center(draw, cx, cy, "VRB", _font(14, True), "#0369A1")


def buat_flyer_bandara(tgl_s, rows, sr, ss, fc, note, nama_ap="BANDARA DJALALUDDIN GORONTALO"):
    W, H = 1080, 1350
    bgp = os.path.join(BASE_DIR, "bg_bandara.png")
    pmap = {str(r.get("Periode", "")).upper(): r for r in rows}

    if os.path.exists(bgp):
        base = Image.open(bgp).convert("RGBA").resize((W, H), Image.Resampling.LANCZOS)
        draw = ImageDraw.Draw(base)
    else:
        base = _backdrop_bandara().copy()
        draw = ImageDraw.Draw(base)
        _draw_bmkg_logo(base, draw, 48, 34, 86)
        draw.text((152, 40), "BADAN METEOROLOGI, KLIMATOLOGI, DAN GEOFISIKA", font=_font(18, True), fill="#CFF5E1")
        draw.text((152, 68), "PRAKIRAAN CUACA BANDARA", font=_font(42, True), fill="#FFFFFF")
        draw.text((152, 122), nama_ap.upper(), font=_fit_font(draw, nama_ap.upper(), 870, 24, 16, True), fill="#E3F2FD")

    _card_bg(base, (210, 276, 870, 330), 16, "#FFFFFF", "#7FD3A0")
    _center(draw, 540, 303, f"BERLAKU TANGGAL :  {tgl_s}", _fit_font(draw, f"BERLAKU TANGGAL :  {tgl_s}", 620, 22, 15, True), "#102A4C")

    col_x = [(48, 279), (299, 530), (550, 781), (801, 1032)]
    hh = 42

    y1_r1, y2_r1 = 348, 655
    for p, (x1, x2) in zip(PERIODS, col_x):
        cx = (x1 + x2) // 2
        _card_bg(base, (x1, y1_r1, x2, y2_r1), 18, "#FFFFFF", "#BFD7ED")
        _card_header(draw, x1, y1_r1, x2, hh, p, "#133B6B")
        cond = str(pmap.get(p, {}).get("Cuaca", "-"))
        _draw_wx_icon(base, cond, cx, 484)
        lines = textwrap.wrap(cond, 15)[:2]
        for i, ln in enumerate(lines):
            _center(draw, cx, (588 if len(lines) == 1 else 576) + i * 26, ln, _fit_font(draw, ln, 210, 21, 14, True), "#102A4C")

    y1_r2, y2_r2 = 678, 1005
    temps = [_num(r.get("Suhu")) for r in rows if _num(r.get("Suhu")) is not None]
    rhs = [_num(r.get("RH")) for r in rows if _num(r.get("RH")) is not None]
    wind = pmap.get("PAGI", {})
    wc, wspd = _wcode(wind.get("Arah Angin", "-")), wind.get("Kecepatan Angin", "-")
    w_indo = {"N": "Utara", "NE": "Timur Laut", "E": "Timur", "SE": "Tenggara", "S": "Selatan", "SW": "Barat Daya", "W": "Barat", "NW": "Barat Laut", "VRB": "Variabel"}.get(wc, wc)

    meta = [("SUHU UDARA", "#FFF7F8", "#FECACA", "#B91C1C"),
            ("KELEMBAPAN", "#F2F9FF", "#BFDBFE", "#1D4ED8"),
            ("ANGIN", "#F1FCF6", "#BBF7D0", "#15803D"),
            ("MATAHARI", "#FFFAEA", "#FDE68A", "#D97706")]
    for (x1, x2), (lbl, bgc, outc, hdc) in zip(col_x, meta):
        _card_bg(base, (x1, y1_r2, x2, y2_r2), 18, bgc, outc)
        _card_header(draw, x1, y1_r2, x2, hh, lbl, hdc)

    _center(draw, sum(col_x[0]) // 2, 845, f"{min(temps):.0f}–{max(temps):.0f} °C" if temps else "- °C", _font(36, True), "#B91C1C")
    _center(draw, sum(col_x[0]) // 2, 895, "Min – Maks", _font(16, False), "#7F1D1D")
    _center(draw, sum(col_x[1]) // 2, 845, f"{min(rhs):.0f}–{max(rhs):.0f} %" if rhs else "- %", _font(36, True), "#1D4ED8")
    _center(draw, sum(col_x[1]) // 2, 895, "Relatif (RH)", _font(16, False), "#1E3A8A")

    wcx = sum(col_x[2]) // 2
    _draw_compass(draw, wcx, 815, 54, wc)
    _center(draw, wcx, 905, str(wspd), _fit_font(draw, str(wspd), 205, 23, 15, True), "#102A4C")
    _center(draw, wcx, 942, f"Dari {w_indo}", _font(18, True), "#15803D")

    mcx = sum(col_x[3]) // 2
    draw.pieslice((mcx - 20, 745, mcx + 20, 785), 180, 360, fill="#F59E0B")
    draw.line((mcx - 28, 765, mcx + 28, 765), fill="#D97706", width=3)
    _center(draw, mcx, 788, "TERBIT", _font(15, True), "#92400E")
    _center(draw, mcx, 816, str(sr), _font(22, True), "#102A4C")
    draw.line((col_x[3][0] + 24, 846, col_x[3][1] - 24, 846), fill="#FCD34D", width=2)
    draw.pieslice((mcx - 20, 868, mcx + 20, 908), 0, 180, fill="#EA580C")
    draw.line((mcx - 28, 888, mcx + 28, 888), fill="#EA580C", width=3)
    _center(draw, mcx, 924, "TENGGELAM", _font(14, True), "#92400E")
    _center(draw, mcx, 952, str(ss), _font(22, True), "#102A4C")

    _card_bg(base, (48, 1028, 1032, 1225), 18, "#FFFFFF", "#BFD7ED")
    _card_header(draw, 48, 1028, 1032, 40, "INFORMASI TAMBAHAN & PRAKIRAWAN ON DUTY", "#133B6B")
    draw.text((74, 1084), f"Prakirawan On Duty :  {fc}", font=_font(22, True), fill="#102A4C")
    for idx, ln in enumerate(textwrap.wrap(str(note or ""), 78)[:3]):
        draw.text((74, 1122 + idx * 28), ln, font=_font(19, False), fill="#334E68")

    _draw_footer_bar(draw, W, 1250)

    out = io.BytesIO()
    base.convert("RGB").save(out, format="PNG", optimize=True)
    return out.getvalue()


def render_prakiraan_cuaca_bandara():
    st.markdown('<div class="avi-section">🌤️ GENERATOR INFOGRAFIS PRAKIRAAN CUACA BANDARA (1080×1350 • 4:5)</div>', unsafe_allow_html=True)
    st.session_state.setdefault("pca_rows", [
        {"Periode": "PAGI", "Cuaca": "Cerah Berawan", "Suhu": 25, "RH": 80, "Arah Angin": "Tenggara (SE)", "Kecepatan Angin": "10 km/jam"},
        {"Periode": "SIANG", "Cuaca": "Hujan Petir", "Suhu": 31, "RH": 65, "Arah Angin": "Tenggara (SE)", "Kecepatan Angin": "12 km/jam"},
        {"Periode": "MALAM", "Cuaca": "Cerah Berawan", "Suhu": 28, "RH": 75, "Arah Angin": "Tenggara (SE)", "Kecepatan Angin": "8 km/jam"},
        {"Periode": "DINI HARI", "Cuaca": "Berawan", "Suhu": 25, "RH": 85, "Arah Angin": "Timur (E)", "Kecepatan Angin": "5 km/jam"},
    ])

    c1, c2, c3, c4 = st.columns([1.4, 1, 1.2, 1])
    airport = c1.selectbox("Lokasi Bandara:", list(BANDARA_ADM4_MAP.keys()), key="pca_ap")
    tgl = c2.date_input("Tanggal Berlaku:", dt.date.today(), key="pca_dt")
    fc = c3.selectbox("Prakirawan On Duty:", DAFTAR_FORECASTER, key="pca_fc")
    c4.write("")
    if c4.button("⬇️ Ambil API BMKG", use_container_width=True, type="primary", key="pca_fetch"):
        data, err = fetch_cuaca_bmkg(BANDARA_ADM4_MAP[airport])
        if err or not data:
            st.error(f"Gagal mengambil API BMKG: {err}")
        else:
            flat = [it for grp in data.get("data", [{}])[0].get("cuaca", []) for it in (grp if isinstance(grp, list) else [grp])]
            new_rows = []
            for p, th in {"PAGI": 8, "SIANG": 13, "MALAM": 20, "DINI HARI": 2}.items():
                best = min(flat, key=lambda x: abs(int(str(x.get("local_datetime", "00:00"))[11:13] or 0) - th)) if flat else {}
                new_rows.append({"Periode": p, "Cuaca": best.get("weather_desc", "Berawan"), "Suhu": best.get("t", 28),
                                 "RH": best.get("hu", 75), "Arah Angin": best.get("wd", "SE"), "Kecepatan Angin": f"{best.get('ws', 10)} km/jam"})
            st.session_state["pca_rows"] = new_rows
            st.success("✅ Data BMKG berhasil dimuat!")

    edited = st.data_editor(
        st.session_state["pca_rows"], num_rows="fixed", use_container_width=True, hide_index=True, key="pca_ed",
        column_config={
            "Periode": st.column_config.SelectboxColumn("Periode", options=PERIODS, required=True),
            "Cuaca": st.column_config.SelectboxColumn("Kondisi Cuaca", options=WEATHER_OPTIONS, required=True),
            "Suhu": st.column_config.NumberColumn("Suhu (°C)", min_value=-5, max_value=55),
            "RH": st.column_config.NumberColumn("RH (%)", min_value=0, max_value=100),
            "Arah Angin": st.column_config.SelectboxColumn("Arah Angin", options=WIND_DIRECTIONS),
            "Kecepatan Angin": st.column_config.TextColumn("Kec. Angin"),
        }
    )
    records = edited.to_dict("records") if hasattr(edited, "to_dict") else list(edited)
    st.session_state["pca_rows"] = records

    s1, s2, s3 = st.columns([1, 1, 2])
    sr = s1.time_input("Matahari Terbit (WITA):", dt.time(5, 35), step=60, key="pca_sr")
    ss = s2.time_input("Matahari Terbenam (WITA):", dt.time(17, 40), step=60, key="pca_ss")
    note = s3.text_input("Catatan Tambahan:", "Prakiraan cuaca untuk mendukung keselamatan penerbangan.", key="pca_nt")

    flyer = buat_flyer_bandara(tgl.strftime("%d-%m-%Y"), records, sr.strftime("%H:%M WITA"), ss.strftime("%H:%M WITA"), fc, note, airport.split("(")[0].strip().upper())
    ci, cd = st.columns([1.4, 1])
    ci.image(flyer, use_container_width=True)
    cd.info("Ukuran flyer: **1080 × 1350 px (Rasio 4:5 Portrait)**, siap dipublikasikan langsung ke Instagram / WhatsApp / media sosial.")
    cd.download_button("⬇️ Download Flyer PNG (4:5)", flyer, f"Prakiraan_Bandara_{tgl:%Y%m%d}.png", "image/png", use_container_width=True, type="primary")


# ==============================================================================
# 11. MENU 6: INTEGRASI FLIGHT DOCUMENT CADANGAN (MODUL PYTHON KE-2)
# ==============================================================================
def _load_flight_doc_module():
    try:
        import flight_document_cadangan as fdc_mod
        fdc_mod.FALLBACK_FORECASTERS = DAFTAR_FORECASTER
        return fdc_mod.render_flight_document_cadangan
    except Exception:
        try:
            from . import flight_document_cadangan as fdc_mod
            fdc_mod.FALLBACK_FORECASTERS = DAFTAR_FORECASTER
            return fdc_mod.render_flight_document_cadangan
        except Exception as exc:
            def _fallback_view():
                st.warning(
                    "File modul kedua **`flight_document_cadangan.py`** belum ditemukan di folder yang sama dengan `app_meteorologi_penerbangan.py`.\n\n"
                    f"Detail: `{exc}`"
                )
            return _fallback_view


# ==============================================================================
# 12. MAIN ROUTER
# ==============================================================================
def main():
    st.set_page_config(page_title="AeroDesk GTO • BMKG Gorontalo", page_icon="✈️", layout="wide")
    init_db()
    inject_karawo_ui()

    render_fdc = _load_flight_doc_module()
    routes = {
        "⚠️ Aerodrome Warning": render_aerodrome_warning,
        "💨 Windshear Warning (PIREP)": render_windshear_warning,
        "📈 Trend Forecast (METAR / MET REPORT)": render_trend_forecast,
        "🛠️ Koreksi TAFOR (ICAO)": render_taf_correction,
        "🌤️ Flyer Prakiraan Bandara": render_prakiraan_cuaca_bandara,
        "📑 Flight Document Cadangan": render_fdc,
    }
    menu = st.radio("Menu:", list(routes.keys()), horizontal=True, label_visibility="collapsed", key="main_aviation_menu")
    st.markdown("---")
    routes[menu]()


if __name__ == "__main__":
    main()
