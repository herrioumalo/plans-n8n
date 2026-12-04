"""Logique du service : découpage en tuiles et annotation des plans PDF."""
import base64, io, json, os, re, subprocess, tempfile
from collections import Counter

import cv2
import fitz  # PyMuPDF: texte et géométrie vectorielle du PDF
import numpy as np
from PIL import Image
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas

Image.MAX_IMAGE_PIXELS = None

DPI = 150
TILE = 1600
OVERLAP = 200
STREET_COLORS = (
    (225, 237, 236),  # ancien remplissage bleu-gris
    (219, 219, 219),  # remplissage gris clair du plan Foucher
)
STREET_TOL = 6
MIN_STREET_RATIO = 0.004          # une tuile est lue si >= 0,4 % de chaussée
# Zone du plan (fraction de la page): exclut le cartouche à droite et la bande de symboles en bas
ZONE_X1 = 0.88
ZONE_Y1 = 0.95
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


def _street_mask(rgb, tolerance=STREET_TOL):
    """Masque les chaussées, qu'elles soient bleu-gris ou gris clair."""
    pixels = np.asarray(rgb, dtype=np.int16)
    mask = np.zeros(pixels.shape[:2], dtype=bool)
    for color in STREET_COLORS:
        ref = np.asarray(color, dtype=np.int16)
        mask |= np.all(np.abs(pixels - ref) <= tolerance, axis=2)
    return mask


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
NEUTRAL_MIN, NEUTRAL_MAX = 195, 247 # gris clair admis pour les plans N&B


def _spans(a0, a1, size):
    starts = [a0]
    while starts[-1] + size < a1:
        starts.append(starts[-1] + size - OVERLAP)
    return [(s, min(s + size, a1)) for s in starts]


def make_tiles(pdf_bytes):
    """Détecte les chaussées colorées ou grises et crée des tuiles à mémoire bornée."""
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

        det = render(src, td, DET_DPI)
        xl, yl = int(det.width * ZONE_X1), int(det.height * ZONE_Y1)
        arr = np.asarray(det.crop((0, 0, xl, yl)))
        mask_color = _street_mask(arr).astype(np.uint8)
        spread = arr.max(axis=2).astype(np.int16) - arr.min(axis=2).astype(np.int16)
        level = arr.mean(axis=2)
        mask_neutral = ((spread <= 8) & (level >= NEUTRAL_MIN) &
                        (level <= NEUTRAL_MAX)).astype(np.uint8)
        mask_neutral = cv2.morphologyEx(mask_neutral, cv2.MORPH_OPEN,
                                        np.ones((3, 3), np.uint8))
        mask = cv2.bitwise_or(mask_color, mask_neutral)
        mask = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, np.ones((7, 7), np.uint8))
        n, _, stats, _ = cv2.connectedComponentsWithStats(mask, connectivity=8)
        bands = []
        for i in range(1, n):
            x, y, w, h, area = (int(v) for v in stats[i])
            if area * sc * sc < MIN_BAND_AREA:
                continue
            bands.append((max(0, int(x * sc) - BAND_PAD),
                          max(0, int(y * sc) - BAND_PAD),
                          min(x_lim, int((x + w) * sc) + BAND_PAD),
                          min(y_lim, int((y + h) * sc) + BAND_PAD)))
        bands.sort(key=lambda b: (b[1], b[0]))
        detected_bands = len(bands)
        if not bands:
            bands = [(0, 0, x_lim, y_lim)]

        tiles = []
        for bi, (bx0, by0, bx1, by1) in enumerate(bands):
            k = 0
            for ya, yb in _spans(by0, by1, TILE_H):
                for xa, xb in _spans(bx0, bx1, TILE_W):
                    # Rasterisation directe de chaque tuile: évite une grande bande RGB.
                    t = render(src, td, DPI, (xa, ya, xb - xa, yb - ya))
                    if detected_bands == 0:
                        keep = True
                    else:
                        tile_arr = np.asarray(t)
                        known = _street_mask(tile_arr, tolerance=STREET_TOL + 5)
                        tile_spread = tile_arr.max(axis=2) - tile_arr.min(axis=2)
                        tile_level = tile_arr.mean(axis=2)
                        neutral = ((tile_spread <= 10) & (tile_level >= NEUTRAL_MIN) &
                                   (tile_level <= NEUTRAL_MAX))
                        keep = float((known | neutral).mean()) >= MIN_STREET_RATIO
                    if keep:
                        tiles.append({"name": f"t_b{bi}_{k}", "x0": xa, "y0": ya,
                                      "w": t.width, "h": t.height, "mime": "image/jpeg",
                                      "image_b64": _b64_jpeg(t)})
                    del t
                    k += 1

        cx, cy = int(W * 0.86), int(H * 0.82)
        cart = render(src, td, DPI, (cx, cy, W - cx, int(H * 0.955) - cy))
    return {"page": {"w_pt": w_pt, "h_pt": h_pt, "dpi": DPI, "w_px": W, "h_px": H},
            "bands": detected_bands, "fallback_full_zone": detected_bands == 0,
            "tiles": tiles,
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
    if c == "CONT":                      # « / CONT » sans préfixe lisible : service à contourner quand même
        return (f"{p}_CONT" if p else "CONT"), "orange"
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
            if g["id"] == d["id"] and (d["id"] or (d["code"] == "CONT" and g["code"] == "CONT")) and ((g["x_px"] - d["x_px"]) ** 2 + (g["y_px"] - d["y_px"]) ** 2) ** 0.5 < thr:
                n = g["_n"]
                g["x_px"] = (g["x_px"] * n + d["x_px"]) / (n + 1)
                g["y_px"] = (g["y_px"] * n + d["y_px"]) / (n + 1)
                if g.get("lx") is not None and d.get("lx") is not None:
                    g["lx"] = (g["lx"] * n + d["lx"]) / (n + 1)
                    g["ly"] = (g["ly"] * n + d["ly"]) / (n + 1)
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



# ---------- ajustement des cercles sur les vrais symboles ----------
SNAP_R = 110          # rayon de recherche autour de la position lue (px à 150 dpi)
SNAP_MAX = 55        # décalage maximal accepté entre la position lue et le symbole
SNAP_FLAG = 40       # au-delà, la ligne est signalée dans VÉRIFIER


def _bold(g, x, y, w, h):
    """Vrai si la zone est surtout faite de traits épais et noirs (texte), faux pour un symbole à trait fin."""
    reg = g[max(y - 2, 0):y + h + 2, max(x - 2, 0):x + w + 2]
    a = int((reg < 200).sum())
    return a > 0 and (int((reg < 80).sum()) / a) > 0.6


def _candidates_in_region(g, street, x0, y0, centers):
    """Repère les symboles dans une région (g = niveaux de gris, street = masque de chaussée, origine x0, y0).
    Les contours sont analysés une seule fois pour toute la région; les cercles (Hough) autour de chaque point."""

    def on_street(x, y, w, h):
        """Un symbole de service est posé sur la chaussée (fond bleu-gris), pas sur un texte hors rue."""
        reg = street[max(y - 6, 0):y + h + 6, max(x - 6, 0):x + w + 6]
        return reg.size > 0 and float(reg.mean()) >= 0.25

    mask = cv2.dilate((g < 200).astype(np.uint8), np.ones((3, 3), np.uint8))   # traits fins des symboles
    cnts, hier = cv2.findContours(mask, cv2.RETR_CCOMP, cv2.CHAIN_APPROX_SIMPLE)
    out = []
    for i, c in enumerate(cnts if hier is not None else []):
        if hier[0][i][3] != -1 or hier[0][i][2] == -1:      # contour extérieur avec au moins un trou
            continue
        x, y, w, h = cv2.boundingRect(c)
        if not (17 <= w <= 44 and 17 <= h <= 44) or not (0.8 <= w / h <= 1.25):
            continue
        if _bold(g, x, y, w, h):          # texte (ex. chaînage « 01+20 »), pas un symbole
            continue
        if not on_street(x, y, w, h):
            continue
        out.append((x0 + x + w / 2.0, y0 + y + h / 2.0, max(w, h)))

    for (cx, cy) in centers:
        # fenêtre de 130 px de rayon autour du point: la détection de cercles y est plus fiable
        wx0, wy0 = max(0, int(cx - x0) - 130), max(0, int(cy - y0) - 130)
        sub = g[wy0:wy0 + 260, wx0:wx0 + 260]
        if sub.shape[0] < 30 or sub.shape[1] < 30:
            continue
        gb = cv2.GaussianBlur(sub, (3, 3), 0)
        yy, xx = np.ogrid[:sub.shape[0], :sub.shape[1]]
        # puisards (disques hachurés collés au trait de bordure): cercles de ~28 px
        hc = cv2.HoughCircles(gb, cv2.HOUGH_GRADIENT, dp=1, minDist=14, param1=100, param2=14,
                              minRadius=11, maxRadius=17)
        if hc is not None:
            for a, b, rr in hc[0]:
                ax, ay = x0 + wx0 + float(a), y0 + wy0 + float(b)
                ink = int((sub[((xx - a) ** 2 + (yy - b) ** 2) <= max(rr - 3.0, 2.0) ** 2] < 200).sum())
                if ink < 20:          # un chiffre ou une lettre (« 0 ») n'a rien à l'intérieur
                    continue
                if _bold(g, int(wx0 + a - rr), int(wy0 + b - rr), int(2 * rr), int(2 * rr)):
                    continue
                if not on_street(int(wx0 + a - rr), int(wy0 + b - rr), int(2 * rr), int(2 * rr)):
                    continue
                if all((ax - e[0]) ** 2 + (ay - e[1]) ** 2 > 12 ** 2 for e in out):
                    out.append((ax, ay, 28.0))
        # bouches à clé collées à un texte ou à un trait (contour fusionné): petits cercles de ~19 px
        hs = cv2.HoughCircles(gb, cv2.HOUGH_GRADIENT, dp=1, minDist=10, param1=100, param2=11,
                              minRadius=7, maxRadius=11)
        if hs is not None:
            for a, b, rr in hs[0]:
                ax, ay = x0 + wx0 + float(a), y0 + wy0 + float(b)
                inner = ((xx - a) ** 2 + (yy - b) ** 2) <= max(rr - 3.0, 2.0) ** 2
                ink = int((sub[inner] < 200).sum())
                if not (22 <= ink <= 42):      # corde ou croix à l'intérieur, mais pas de lettre pleine
                    continue
                ring = 0                       # le contour doit être un anneau presque complet
                for k in range(24):
                    ang = 2 * np.pi * k / 24
                    px, py = int(round(a + rr * np.cos(ang))), int(round(b + rr * np.sin(ang)))
                    win = sub[max(py - 1, 0):py + 2, max(px - 1, 0):px + 2]
                    if win.size and win.min() < 200:
                        ring += 1
                if ring < 16:
                    continue
                if not on_street(int(wx0 + a - rr), int(wy0 + b - rr), int(2 * rr), int(2 * rr)):
                    continue
                if all((ax - e[0]) ** 2 + (ay - e[1]) ** 2 > 18 ** 2 for e in out):
                    out.append((ax, ay, 19.0))
    return out


def _symbol_candidates(src, td, cx, cy, dpi):
    """Symboles autour d'un point (une seule région)."""
    x0, y0 = max(0, int(cx - SNAP_R)), max(0, int(cy - SNAP_R))
    img = render(src, td, dpi, (x0, y0, 2 * SNAP_R, 2 * SNAP_R))
    g = np.array(img.convert("L"))
    street = _street_mask(np.asarray(img), tolerance=STREET_TOL + 4)
    return _candidates_in_region(g, street, x0, y0, [(cx, cy)])


REGION_MAX_AREA = 800_000    # surface maximale (px) d'une région rasterisée d'un coup


def _regions(points):
    """Regroupe les points voisins en régions rectangulaires (rayon SNAP_R de marge, surface bornée)."""
    clusters = []
    for p in sorted(points):
        placed = False
        for c in clusters:
            nx0, nx1 = min(c["x0"], p[0] - SNAP_R), max(c["x1"], p[0] + SNAP_R)
            ny0, ny1 = min(c["y0"], p[1] - SNAP_R), max(c["y1"], p[1] + SNAP_R)
            if (nx1 - nx0) * (ny1 - ny0) <= REGION_MAX_AREA:
                c.update(x0=nx0, x1=nx1, y0=ny0, y1=ny1)
                c["pts"].append(p)
                placed = True
                break
        if not placed:
            clusters.append({"x0": p[0] - SNAP_R, "x1": p[0] + SNAP_R, "y0": p[1] - SNAP_R,
                             "y1": p[1] + SNAP_R, "pts": [p]})
    return clusters


def _hungarian(cost):
    """Affectation optimale (rows <= cols), coût total minimal. Renvoie, pour chaque ligne, l'indice de colonne."""
    n, m = len(cost), len(cost[0])
    INF = float("inf")
    u, v, p, way = [0.0] * (n + 1), [0.0] * (m + 1), [0] * (m + 1), [0] * (m + 1)
    for i in range(1, n + 1):
        p[0] = i
        j0 = 0
        minv = [INF] * (m + 1)
        used = [False] * (m + 1)
        while True:
            used[j0] = True
            i0, delta, j1 = p[j0], INF, 0
            for j in range(1, m + 1):
                if not used[j]:
                    cur = cost[i0 - 1][j - 1] - u[i0] - v[j]
                    if cur < minv[j]:
                        minv[j], way[j] = cur, j0
                    if minv[j] < delta:
                        delta, j1 = minv[j], j
            for j in range(m + 1):
                if used[j]:
                    u[p[j]] += delta
                    v[j] -= delta
                else:
                    minv[j] -= delta
            j0 = j1
            if p[j0] == 0:
                break
        while True:
            j1 = way[j0]
            p[j0] = p[j1]
            j0 = j1
            if j0 == 0:
                break
    res = [-1] * n
    for j in range(1, m + 1):
        if p[j]:
            res[p[j] - 1] = j - 1
    return res


def _fits(r, c):
    # les bouches à clé sont petites (~19 px), regards et puisards plus grands (~28 px)
    if r["type"].startswith(("BV", "BG")):
        return c[2] <= 23
    if r["type"].endswith("_CONT"):
        return True
    return c[2] >= 24


LABEL_MAX = 75       # distance maximale étiquette -> symbole
BIG = 1e6


def assign_symbols(rows, cands):
    """Associe chaque ligne à un symbole (un pour un, coût global minimal).
    Coût = distance étiquette-symbole (si l'étiquette est connue) + 0,25 x distance position lue-symbole."""
    n, m = len(rows), len(cands)
    if n == 0 or m == 0:
        return {}
    size = max(n, m)
    cost = [[BIG] * size for _ in range(size)]
    for i, r in enumerate(rows):
        for j, c in enumerate(cands):
            dp = ((c[0] - r["x_px"]) ** 2 + (c[1] - r["y_px"]) ** 2) ** 0.5
            if not _fits(r, c):
                continue
            # Toujours imposer une proximité avec la position cible fournie.
            # L'ancienne condition pouvait déplacer une annotation de plus de 100 px
            # vers un symbole voisin lorsque la coordonnée de l'étiquette était ambiguë.
            if dp > SNAP_MAX:
                continue
            if r.get("lx") is not None and r.get("ly") is not None:
                dl = ((c[0] - r["lx"]) ** 2 + (c[1] - r["ly"]) ** 2) ** 0.5
                cost[i][j] = dp + 0.15 * min(dl, LABEL_MAX)
            else:
                cost[i][j] = dp
    res = _hungarian(cost)
    out = {}
    for i in range(n):
        j = res[i]
        if 0 <= j < m and cost[i][j] < BIG:
            out[i] = j
    return out


def _pt_dist(a, b):
    return ((a[0] - b[0]) ** 2 + (a[1] - b[1]) ** 2) ** 0.5


def _vector_geometry(page):
    """Retourne les segments et centres de formes circulaires en points PDF (origine haut-gauche)."""
    segments, circles = [], []
    for path in page.get_drawings():
        rect = path.get("rect")
        if rect and 2.0 <= rect.width <= 30.0 and 2.0 <= rect.height <= 30.0:
            ratio = rect.width / max(rect.height, 1e-6)
            if 0.65 <= ratio <= 1.55:
                circles.append((rect.x0 + rect.width / 2, rect.y0 + rect.height / 2,
                                max(rect.width, rect.height) / 2))
        for item in path.get("items", []):
            if item[0] == "l":
                p1, p2 = item[1], item[2]
                if _pt_dist((p1.x, p1.y), (p2.x, p2.y)) >= 1.0:
                    segments.append(((p1.x, p1.y), (p2.x, p2.y)))
    return segments, circles


def _label_boxes(page, ident):
    """Repère l'identifiant exact ou ses fragments dans la couche texte vectorielle."""
    target = norm_id(ident)
    out = []
    for x0, y0, x1, y1, text, *_ in page.get_text("words"):
        token = norm_id(text)
        if token and (token == target or (len(token) >= 2 and token in target)):
            out.append((fitz.Rect(x0, y0, x1, y1), 1.0 if token == target else 0.65))
    return out


def _follow_leader(label_rect, segments, max_gap=3.0, max_length=110.0):
    """Suit un graphe de segments depuis une étiquette jusqu'à l'extrémité du trait de rappel."""
    seed = (label_rect.x0 + label_rect.width / 2, label_rect.y0 + label_rect.height / 2)
    near = []
    for i, (a, b) in enumerate(segments):
        d = min(_pt_dist(seed, a), _pt_dist(seed, b))
        # Accepte aussi un segment qui part du bord de la boîte texte.
        edge_d = min(abs(a[0]-label_rect.x0), abs(a[0]-label_rect.x1),
                     abs(a[1]-label_rect.y0), abs(a[1]-label_rect.y1))
        if d <= 35.0 or (edge_d <= 4.0 and label_rect.contains(fitz.Point(a[0], a[1]))):
            near.append((d, i, a, b))
    if not near:
        return None
    _, idx, a, b = min(near, key=lambda z: z[0])
    used, chain = {idx}, [a, b]
    current = b if _pt_dist(seed, a) < _pt_dist(seed, b) else a
    travelled = _pt_dist(a, b)
    while travelled < max_length:
        nxt = None
        for j, (u, v) in enumerate(segments):
            if j in used:
                continue
            du, dv = _pt_dist(current, u), _pt_dist(current, v)
            if min(du, dv) <= max_gap:
                other = v if du <= dv else u
                score = min(du, dv)
                if nxt is None or score < nxt[0]:
                    nxt = (score, j, other)
        if nxt is None:
            break
        gap, j, other = nxt
        used.add(j)
        travelled += gap + _pt_dist(current, other)
        current = other
        chain.append(current)
    return max(chain, key=lambda p: _pt_dist(seed, p))


def _local_center(page, center_pt, expected_type, dpi=600, radius_pt=22.0):
    """Contrôle OpenCV à 600 dpi et renvoie le centre du contour le plus plausible."""
    clip = fitz.Rect(center_pt[0]-radius_pt, center_pt[1]-radius_pt,
                     center_pt[0]+radius_pt, center_pt[1]+radius_pt) & page.rect
    scale = dpi / 72.0
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), clip=clip,
                          colorspace=fitz.csGRAY, alpha=False)
    g = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width)
    bw = cv2.threshold(g, 185, 255, cv2.THRESH_BINARY_INV)[1]
    bw = cv2.morphologyEx(bw, cv2.MORPH_OPEN, np.ones((2, 2), np.uint8))
    contours, _ = cv2.findContours(bw, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
    expected_small = str(expected_type).startswith(("BV", "BG"))
    best = None
    cx0, cy0 = pix.width/2, pix.height/2
    for cnt in contours:
        area = cv2.contourArea(cnt)
        per = cv2.arcLength(cnt, True)
        if area < 18 or per <= 0:
            continue
        x, y, w, h = cv2.boundingRect(cnt)
        if not (4 <= w <= 150 and 4 <= h <= 150):
            continue
        ratio = w / max(h, 1)
        circularity = 4*np.pi*area/(per*per)
        if not (0.45 <= ratio <= 2.1 and circularity >= 0.18):
            continue
        m = cv2.moments(cnt)
        if not m["m00"]:
            continue
        cx, cy = m["m10"]/m["m00"], m["m01"]/m["m00"]
        dist = ((cx-cx0)**2 + (cy-cy0)**2)**0.5
        size_penalty = abs(max(w,h) - (16 if expected_small else 28) * dpi / 150.0) * 0.12
        score = dist + size_penalty - 8*circularity
        if best is None or score < best[0]:
            best = (score, cx, cy, circularity)
    if best is None:
        return None
    _, cx, cy, circ = best
    return (clip.x0 + cx/scale, clip.y0 + cy/scale, circ)


def snap_rows(pdf_bytes, rows, dpi=DPI):
    """Vecteurs + trait de rappel + contrôle local OpenCV à 600 dpi.

    Les coordonnées finales restent en pixels à ``dpi`` pour compatibilité avec annotate().
    Aucun déplacement n'est appliqué si la géométrie reste ambiguë.
    """
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    page = doc[0]
    segments, vector_symbols = _vector_geometry(page)
    px_to_pt = 72.0 / dpi
    used = set()

    for r in rows:
        approx = (float(r["x_px"]) * px_to_pt, float(r["y_px"]) * px_to_pt)
        proposals = []
        for box, text_conf in _label_boxes(page, r.get("id", "")):
            endpoint = _follow_leader(box, segments)
            if endpoint:
                proposals.append((endpoint, 0.94 * text_conf, "vecteur+trait"))
            proposals.append(((box.x0+box.width/2, box.y0+box.height/2),
                              0.55 * text_conf, "texte"))

        # Centre vectoriel proche de l'extrémité du rappel, sinon proche de l'estimation.
        anchor = max(proposals, key=lambda z: z[1])[0] if proposals else approx
        near = [(i, s, _pt_dist(anchor, s[:2])) for i, s in enumerate(vector_symbols)
                if i not in used and _pt_dist(anchor, s[:2]) <= 35.0]
        if near:
            i, sym, d = min(near, key=lambda z: z[2])
            proposals.append((sym[:2], 0.98 if d <= 8 else 0.90, "symbole vectoriel"))

        candidate, conf, method = max(proposals, key=lambda z: z[1]) if proposals else (approx, 0.35, "approximation")
        refined = _local_center(page, candidate, r.get("type", ""), dpi=600)
        if refined and _pt_dist(candidate, refined[:2]) <= 10.0:
            candidate = refined[:2]
            conf = min(0.995, conf + 0.015)
            method += "+contrôle local 600 dpi"

        # Garde-fou: ne pas sauter vers un autre service éloigné.
        displacement = _pt_dist(approx, candidate)
        if displacement > 40.0 or conf < 0.82:
            r["raisons"] = (r.get("raisons", "") + "; " if r.get("raisons") else "") + \
                            "position vectorielle ambiguë, estimation conservée"
            r["position_method"] = "approximation conservée"
            r["position_confidence"] = round(conf, 3)
            continue

        r["x_px"] = round(candidate[0] / px_to_pt, 2)
        r["y_px"] = round(candidate[1] / px_to_pt, 2)
        r["position_method"] = method
        r["position_confidence"] = round(conf, 3)
        if near:
            used.add(min(near, key=lambda z: z[2])[0])
    doc.close()
    return rows


# ---------- annotation ----------
def annotate(pdf_bytes, detections, dpi=DPI, diameter=28.0):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    page = reader.pages[0]
    llx, lly = float(page.mediabox.left), float(page.mediabox.bottom)
    PW, PH = float(page.mediabox.width), float(page.mediabox.height)
    # Dimensions réelles du raster. On évite 72/dpi comme transformée unique,
    # car pdftoppm arrondit les dimensions et certains PDF ont une CropBox décalée.
    raster_w = max(1, round(PW * dpi / 72.0))
    raster_h = max(1, round(PH * dpi / 72.0))
    sx, sy = PW / raster_w, PH / raster_h
    D = diameter  # diamètre en points PDF, stable quel que soit le format de feuille
    s = max(0.65, min(1.35, PW / 3456.0))

    rows = []
    for g in dedupe(detections, dpi):
        if str(g["id"]).upper().startswith("REHAB"):      # repères de réhabilitation, pas des services
            continue
        t, col = classify(g["id"], g["code"])
        reasons = list(g["notes"])
        if g["conf"] < CONF_MIN:
            reasons.insert(0, f"confiance {int(g['conf'] * 100)} %")
        if col == "violet":
            reasons.append("nomenclature inconnue ou incomplète")
        rows.append({"id": g["id"], "code": g["code"], "type": t, "couleur": col,
                     "x_px": round(g["x_px"]), "y_px": round(g["y_px"]),
                     "conf": round(g["conf"], 2), "raisons": "; ".join(reasons),
                     "lx": g.get("lx"), "ly": g.get("ly")})

    try:
        rows = snap_rows(pdf_bytes, rows, dpi)
    except Exception as e:   # l'ajustement ne doit jamais empêcher l'annotation
        for r in rows:
            r["raisons"] = (r["raisons"] + "; " if r["raisons"] else "") + "ajustement impossible"
    buf = io.BytesIO()
    cv = canvas.Canvas(buf, pagesize=(PW + llx, PH + lly))
    cv.translate(llx, lly)
    for r in rows:
        cv.saveState()
        cv.setFillColorRGB(*COLORS[r["couleur"]])
        cv.setFillAlpha(0.5)
        # Coordonnées image: origine en haut à gauche. Coordonnées PDF locales:
        # origine en bas à gauche. sx/sy corrigent les arrondis du raster.
        x_pdf = min(PW, max(0.0, float(r["x_px"]) * sx))
        y_pdf = min(PH, max(0.0, PH - float(r["y_px"]) * sy))
        cv.circle(x_pdf, y_pdf, D / 2, stroke=0, fill=1)
        cv.restoreState()

    # légende horizontale dans la marge haute de la feuille
    x0, step = 120 * s, 330 * s
    cv.setFillColorRGB(0, 0, 0)
    cv.setFont("Helvetica-Bold", 22 * s)
    cv.drawString(x0, PH - 38 * s, "LÉGENDE DES ANNOTATIONS (cercles à 50 % de transparence)")
    def _n_for(lab):
        if lab == "Autre":
            return sum(1 for r in rows if r["couleur"] == "violet")
        if lab == "Divers":
            return sum(1 for r in rows if r["couleur"] == "marron")
        if lab == "X_CONT":
            return sum(1 for r in rows if r["type"] == "CONT" or r["type"].endswith("_CONT"))
        wanted = [t.strip() for t in lab.split("/")]
        return sum(1 for r in rows if r["type"] in wanted)

    for i, (lab, col, desc) in enumerate(LEGEND):
        x, y = x0 + i * step, PH - 92 * s
        lab = f"{lab} : {_n_for(lab)}"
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
    writer = PdfWriter()
    wpage = writer.add_page(page)  # la page doit appartenir à un writer (pypdf >= 7)
    wpage.merge_page(PdfReader(buf).pages[0])
    writer.write(out)

    counts = Counter(r["type"] for r in rows)
    return {"pdf_b64": base64.b64encode(out.getvalue()).decode(),
            "counts": dict(counts), "rows": rows,
            "verify": [r for r in rows if r["raisons"]]}
