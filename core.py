"""Logique du service : découpage en tuiles et annotation des plans PDF."""
import base64, io, json, os, re, subprocess, tempfile
from collections import Counter

import cv2
import numpy as np
from PIL import Image
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas

Image.MAX_IMAGE_PIXELS = None

DPI = 150
TILE = 1600
OVERLAP = 200
STREET_RGB = (225, 237, 236)      # remplissage bleu-gris des chaussées
STREET_TOL = 6
MIN_STREET_RATIO = 0.004          # une tuile est lue si >= 0,4 % de chaussée
# Zone du plan (fraction de la page): exclut le cartouche à droite et la bande de symboles en bas
ZONE_X1 = 2985 / 3456
ZONE_Y1 = 2290 / 2592
DEDUPE_PX = 90                    # même id à moins de 90 px (150 dpi) = même service
CONF_MIN = 0.80

COLORS = {
    "bleu clair": (0.35, 0.70, 1.0), "rose": (1.0, 0.45, 0.75), "vert clair": (0.45, 0.90, 0.35),
    "jaune": (1.0, 0.88, 0.0), "bleu foncé": (0.0, 0.15, 0.70), "rouge": (0.90, 0.0, 0.0),
    "vert foncé": (0.0, 0.45, 0.15), "orange": (1.0, 0.55, 0.0), "violet": (0.55, 0.15, 0.80),
    "marron": (0.45, 0.25, 0.10),
}
KNOWN = {
    "P_AJ": "bleu clair", "R_AJ": "rose", "CV_AJ": "rose", "BV_AJ": "vert clair",
    "BG_BCG": "jaune", "P_CGR": "bleu foncé", "R_CTR": "rouge", "CV_CTR": "rouge",
    "BV_BCR": "vert foncé",
}
DIVERS = {"SCR", "SPR", "SPA", "CRG", "AR", "RAU", "REP", "NS"}

LEGEND = [
    ("P_AJ", "bleu clair", "Puisard à ajuster"),
    ("R_AJ / CV_AJ", "rose", "Regard à ajuster"),
    ("BV_AJ", "vert clair", "Bouche à clé de vanne à ajuster"),
    ("BG_BCG", "jaune", "Bouche à clé de gaz à ajuster"),
    ("P_CGR", "bleu foncé", "Puisard à remplacer"),
    ("R_CTR / CV_CTR", "rouge", "Regard à remplacer"),
    ("BV_BCR", "vert foncé", "Bouche à clé de vanne à remplacer"),
    ("X_CONT", "orange", "Service à contourner"),
    ("Autre", "violet", "Nomenclature inconnue"),
    ("Divers", "marron", "SCR, SPR, SPA, CRG, AR, RAU, +REP., NS"),
]


# ---------- rasterisation et tuiles ----------
def _b64_jpeg(img, quality=88):
    buf = io.BytesIO()
    img.convert("RGB").save(buf, "JPEG", quality=quality)
    return base64.b64encode(buf.getvalue()).decode()


def render(src, td, dpi, crop=None):
    """Rasterise la page 1 (ou seulement une région `crop` = x, y, largeur, hauteur en px) en image RGB.
    Les régions sont rasterisées séparément pour limiter la mémoire (instances gratuites de 512 Mo)."""
    out = os.path.join(td, f"r_{dpi}_{abs(hash(crop))}")
    cmd = ["pdftoppm", "-r", str(dpi), "-png", "-singlefile"]
    if crop:
        x, y, w, h = crop
        cmd += ["-x", str(x), "-y", str(y), "-W", str(w), "-H", str(h)]
    subprocess.run(cmd + [src, out], check=True, timeout=300)
    img = Image.open(out + ".png")
    img.load()
    os.remove(out + ".png")
    return img.convert("RGB")


TILE_W, TILE_H = 2400, 1600       # taille max d'une tuile (px à 150 dpi)
BAND_PAD = 120                    # marge ajoutée autour de chaque zone de rue
DET_DPI = 25                      # résolution (faible) utilisée pour repérer les zones de rue
MIN_BAND_AREA = 96000             # surface minimale d'une zone de rue (px² à 150 dpi)


def _spans(a0, a1, size):
    starts = [a0]
    while starts[-1] + size < a1:
        starts.append(starts[-1] + size - OVERLAP)
    return [(s, min(s + size, a1)) for s in starts]


def make_tiles(pdf_bytes):
    """Détecte les zones de rue (remplissage bleu-gris) et les découpe en tuiles qui se chevauchent."""
    reader = PdfReader(io.BytesIO(pdf_bytes))
    box = reader.pages[0].mediabox
    w_pt, h_pt = float(box.width), float(box.height)
    W, H = round(w_pt * DPI / 72), round(h_pt * DPI / 72)
    x_lim, y_lim = int(W * ZONE_X1), int(H * ZONE_Y1)
    sc = DPI / DET_DPI

    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "in.pdf")
        with open(src, "wb") as f:
            f.write(pdf_bytes)

        # 1) repérage des zones de rue sur une image basse résolution
        det = render(src, td, DET_DPI)
        xl, yl = int(det.width * ZONE_X1), int(det.height * ZONE_Y1)
        ref = np.array(STREET_RGB, dtype=np.int16)
        arr = np.asarray(det.crop((0, 0, xl, yl)), dtype=np.int16)
        mask = ((np.abs(arr - ref) <= STREET_TOL).all(axis=2)).astype(np.uint8)
        mask = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, np.ones((7, 7), np.uint8))
        n, _, stats, _ = cv2.connectedComponentsWithStats(mask, connectivity=8)
        bands = []
        for i in range(1, n):
            x, y, w, h, area = (int(v) for v in stats[i])
            if area * sc * sc < MIN_BAND_AREA:
                continue
            bands.append((max(0, int(x * sc) - BAND_PAD), max(0, int(y * sc) - BAND_PAD),
                          min(x_lim, int((x + w) * sc) + BAND_PAD), min(y_lim, int((y + h) * sc) + BAND_PAD)))
        bands.sort(key=lambda b: (b[1], b[0]))

        # 2) chaque zone est rasterisée à 150 dpi puis découpée en tuiles qui se chevauchent
        tiles = []
        for bi, (bx0, by0, bx1, by1) in enumerate(bands):
            strip = render(src, td, DPI, (bx0, by0, bx1 - bx0, by1 - by0))
            k = 0
            for ya, yb in _spans(by0, by1, TILE_H):
                for xa, xb in _spans(bx0, bx1, TILE_W):
                    t = strip.crop((xa - bx0, ya - by0, xb - bx0, yb - by0))
                    tiles.append({"name": f"t_b{bi}_{k}", "x0": xa, "y0": ya, "w": t.width, "h": t.height,
                                  "mime": "image/jpeg", "image_b64": _b64_jpeg(t)})
                    k += 1
            del strip

        cx, cy = int(W * 0.86), int(H * 0.82)
        cart = render(src, td, DPI, (cx, cy, W - cx, int(H * 0.955) - cy))
    return {"page": {"w_pt": w_pt, "h_pt": h_pt, "dpi": DPI, "w_px": W, "h_px": H},
            "bands": len(bands), "tiles": tiles,
            "cartouche": {"mime": "image/jpeg", "image_b64": _b64_jpeg(cart)}}


# ---------- classification ----------
def norm_id(s):
    return re.sub(r"[^A-Z0-9]", "", str(s or "").upper())


def norm_code(s):
    c = re.sub(r"[^A-Z+]", "", str(s or "").upper())
    return c.replace("+", "")


def prefix_of(i):
    m = re.match(r"([A-Z]+)", i)
    return m.group(1) if m else ""


def classify(ident, code):
    p, c = prefix_of(ident), norm_code(code)
    if not p or not c:
        return "INCONNU", "violet"
    if c in DIVERS:
        return f"{p}_{c}", "marron"
    if c == "CONT":
        return f"{p}_CONT", "orange"
    if c == "PR":
        c = "CGR"
    if c == "BCG" and p == "BG":
        return "BG_BCG", "jaune"
    t = f"{p}_{c}"
    return t, KNOWN.get(t, "violet")


def dedupe(dets, dpi=DPI):
    thr = DEDUPE_PX * dpi / 150
    groups = []
    for d in dets:
        d = dict(d)
        d["id"], d["code"] = norm_id(d.get("id")), norm_code(d.get("code"))
        d["conf"] = float(d.get("conf", 0.9))
        d["notes"] = [d["note"]] if d.get("note") else []
        for g in groups:
            if g["id"] == d["id"] and d["id"] and ((g["x_px"] - d["x_px"]) ** 2 + (g["y_px"] - d["y_px"]) ** 2) ** 0.5 < thr:
                n = g["_n"]
                g["x_px"] = (g["x_px"] * n + d["x_px"]) / (n + 1)
                g["y_px"] = (g["y_px"] * n + d["y_px"]) / (n + 1)
                g["_n"] = n + 1
                if g["code"] != d["code"]:
                    g["conf"] = min(g["conf"], d["conf"], 0.5)
                    g["notes"].append(f"codes divergents entre tuiles: {g['code']} / {d['code']}")
                else:
                    g["conf"] = max(g["conf"], d["conf"])
                g["notes"] += d["notes"]
                break
        else:
            d["_n"] = 1
            groups.append(d)
    ids = Counter(g["id"] for g in groups if g["id"])
    for g in groups:
        if g["id"] and ids[g["id"]] > 1:
            g["conf"] = min(g["conf"], 0.6)
            g["notes"].append("identifiant présent à plusieurs endroits")
    return groups


# ---------- annotation ----------
def annotate(pdf_bytes, detections, dpi=DPI, diameter=28.0):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    page = reader.pages[0]
    llx, lly = float(page.mediabox.left), float(page.mediabox.bottom)
    PW, PH = float(page.mediabox.width), float(page.mediabox.height)
    s = PW / 3456.0
    D = diameter * s
    k = 72.0 / dpi

    rows = []
    for g in dedupe(detections, dpi):
        t, col = classify(g["id"], g["code"])
        reasons = list(g["notes"])
        if g["conf"] < CONF_MIN:
            reasons.insert(0, f"confiance {int(g['conf'] * 100)} %")
        if col == "violet":
            reasons.append("nomenclature inconnue ou incomplète")
        rows.append({"id": g["id"], "code": g["code"], "type": t, "couleur": col,
                     "x_px": round(g["x_px"]), "y_px": round(g["y_px"]),
                     "conf": round(g["conf"], 2), "raisons": "; ".join(reasons)})

    buf = io.BytesIO()
    cv = canvas.Canvas(buf, pagesize=(PW + llx, PH + lly))
    cv.translate(llx, lly)
    for r in rows:
        cv.saveState()
        cv.setFillColorRGB(*COLORS[r["couleur"]])
        cv.setFillAlpha(0.5)
        cv.circle(r["x_px"] * k, PH - r["y_px"] * k, D / 2, stroke=0, fill=1)
        cv.restoreState()

    # légende horizontale dans la marge haute de la feuille
    x0, step = 120 * s, 330 * s
    cv.setFillColorRGB(0, 0, 0)
    cv.setFont("Helvetica-Bold", 22 * s)
    cv.drawString(x0, PH - 38 * s, "LÉGENDE DES ANNOTATIONS (cercles à 50 % de transparence)")
    for i, (lab, col, desc) in enumerate(LEGEND):
        x, y = x0 + i * step, PH - 92 * s
        cv.saveState()
        cv.setFillColorRGB(*COLORS[col])
        cv.setFillAlpha(0.5)
        cv.circle(x + D / 2, y, D / 2, stroke=0, fill=1)
        cv.restoreState()
        cv.setFillColorRGB(0, 0, 0)
        cv.setFont("Helvetica-Bold", 17 * s)
        cv.drawString(x + D + 8 * s, y + 2 * s, lab)
        cv.setFont("Helvetica", 12 * s)
        l1, l2 = "", ""
        for wd in desc.split():
            if len(l1) + len(wd) < 26:
                l1 += wd + " "
            else:
                l2 += wd + " "
        cv.drawString(x + D + 8 * s, y - 14 * s, l1.strip())
        if l2:
            cv.drawString(x + D + 8 * s, y - 27 * s, l2.strip())
    cv.save()
    buf.seek(0)

    out = io.BytesIO()
    w = PdfWriter()
    wpage = w.add_page(page)  # la page doit appartenir à un writer (pypdf >= 7)
    wpage.merge_page(PdfReader(buf).pages[0])
    w.write(out)

    counts = Counter(r["type"] for r in rows)
    return {"pdf_b64": base64.b64encode(out.getvalue()).decode(),
            "counts": dict(counts), "rows": rows,
            "verify": [r for r in rows if r["raisons"]]}
