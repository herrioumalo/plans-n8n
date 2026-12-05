"""Cœur du service « plans » : lecture des plans PDF, annotation des services et lecture du DTSI-V.

Vue d'ensemble du traitement d'un plan (un appel n8n par plan) :

  1. /tiles  -> make_tiles()
     a. Mesure du plan sur ses traits (rendu à 50 dpi) : zone de dessin (à gauche du cartouche, au-dessus de la
        bande de légende) et encadré « Technique(s) ».
     b. Plans au format récent (le PDF contient du vrai texte) : les étiquettes des services (« R04 » + « CTR »)
        et le contenu de l'encadré TECHNIQUE sont lus directement dans le texte (_read_text, _parse_technique).
        Aucun appel à l'IA n'est nécessaire.
     c. Plans sans texte (ancien format, dessin vectorisé) : les zones de rue sont repérées par leur couleur
        de remplissage, puis découpées en tuiles d'image (150 dpi) que Gemini lit dans n8n.
     d. Image de l'encadré TECHNIQUE (lue par Gemini seulement si le texte n'a pas suffi) et, si le numéro de plan
        est introuvable dans le texte, image du cartouche.

  2. /annotate -> annotate()
     a. Classement de chaque étiquette (classify) : type « R_CTR », « P_AJ »... et couleur de la légende.
     b. Fusion des doublons (dedupe) : même identifiant lu deux fois (tuiles qui se chevauchent).
     c. Accrochage des cercles sur les symboles (snap_rows) : d'abord sur les symboles vectoriels du PDF
        (cercles, grilles de puisard) reliés à leur étiquette (_vector_snap), sinon par analyse d'image (_raster_snap).
     d. Dessin des cercles semi-transparents et de la légende avec décompte, par-dessus la page d'origine.

  3. /dtsi -> dtsi_rows() : lecture déterministe (sans IA) des annexes « Liste des rues » du devis DTSI-V.

Unités : les positions échangées avec n8n sont en pixels d'un rendu à 150 dpi (DPI) de la page telle qu'elle
s'affiche (rotation /Rotate appliquée) ; pdfplumber donne des points (1 pt = 1/72 po) ; facteur = DPI / 72.

Contrainte d'hébergement : le service tourne sur une instance Render gratuite (512 Mo de mémoire) ; les rendus
d'image se font donc par morceaux (une région à la fois) et sont libérés dès que possible.
"""
import base64, io, json, os, re, subprocess, tempfile
from collections import Counter

import cv2                        # OpenCV : morphologie, composantes connexes, cercles (analyse d'image)
import numpy as np
from PIL import Image             # images issues de pdftoppm
from pypdf import PdfReader, PdfWriter         # lecture / fusion des pages PDF
from reportlab.pdfgen import canvas            # dessin de la couche d'annotation (cercles, légende)

Image.MAX_IMAGE_PIXELS = None     # les plans A0 à 150 dpi dépassent la limite de sécurité par défaut de Pillow

# ---------- paramètres généraux ----------
DPI = 150                         # résolution de travail : tuiles envoyées à Gemini et coordonnées échangées avec n8n
TILE = 1600                       # (ancien découpage en grille, conservé pour compatibilité)
OVERLAP = 200                     # chevauchement entre tuiles voisines (px) : une étiquette coupée sur l'une est entière sur l'autre
STREET_COLORS = [(225, 237, 236), (219, 219, 219)]   # remplissage des chaussées connu (bleu-gris 532904, gris 532804)
STREET_TOL = 6                    # tolérance par canal RGB pour reconnaître la couleur de chaussée
MIN_STREET_RATIO = 0.004          # une tuile est lue si >= 0,4 % de chaussée
# Zone du plan (fraction de la page) utilisée seulement si elle ne peut pas être mesurée sur les traits :
# exclut le cartouche à droite et la bande de symboles en bas (valeurs du gabarit 532904, 3456 x 2592 pt)
ZONE_X1 = 2985 / 3456
ZONE_Y1 = 2290 / 2592
DEDUPE_PX = 90                    # même id à moins de 90 px (150 dpi) = même service
CONF_MIN = 0.80                   # sous ce niveau de confiance, la ligne est envoyée dans l'onglet VÉRIFIER

# Couleurs RGB (0 à 1) des cercles d'annotation, désignées par leur nom (le nom est repris dans le classeur)
COLORS = {
    "bleu clair": (0.35, 0.70, 1.0), "rose": (1.0, 0.45, 0.75), "vert clair": (0.45, 0.90, 0.35),
    "jaune": (1.0, 0.88, 0.0), "bleu foncé": (0.0, 0.15, 0.70), "rouge": (0.90, 0.0, 0.0),
    "vert foncé": (0.0, 0.45, 0.15), "orange": (1.0, 0.55, 0.0), "violet": (0.55, 0.15, 0.80),
    "marron": (0.45, 0.25, 0.10),
}
# Nomenclature : type = préfixe de l'identifiant (P = puisard, R = regard, CV = chambre de vanne,
# BV = bouche à clé de vanne, BG = bouche à clé de gaz) + « _ » + code d'action
# (AJ = ajuster, CTR = cadre et tampon à remplacer, CGR = cadre et grille à remplacer, BCR / BCG = bouche à clé
# à remplacer / de gaz, CONT = contourner). Chaque type connu a sa couleur de cercle.
KNOWN = {
    "P_AJ": "bleu clair", "R_AJ": "rose", "CV_AJ": "rose", "BV_AJ": "vert clair",
    "BG_BCG": "jaune", "P_CGR": "bleu foncé", "R_CTR": "rouge", "CV_CTR": "rouge",
    "BV_BCR": "vert foncé",
}
# Codes d'action « divers » (marron) : ils existent dans la nomenclature mais n'ont pas de couleur propre
DIVERS = {"SCR", "SPR", "SPA", "CRG", "AR", "RAU", "REP", "NS"}

# Légende dessinée sur le plan annoté : (types, couleur, libellé) ; le décompte est ajouté à chaque ligne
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
    """Encode une image en JPEG puis en base64 (format attendu par l'API Gemini et transportable en JSON)."""
    buf = io.BytesIO()
    img.convert("RGB").save(buf, "JPEG", quality=quality)
    return base64.b64encode(buf.getvalue()).decode()


def render(src, td, dpi, crop=None):
    """Rasterise la page 1 (ou seulement une région `crop` = x, y, largeur, hauteur en px) en image RGB.
    Les régions sont rasterisées séparément pour limiter la mémoire (instances gratuites de 512 Mo)."""
    out = os.path.join(td, f"r_{dpi}_{abs(hash(crop))}")
    # pdftoppm (poppler, installé par le Dockerfile) applique la rotation /Rotate : l'image est la page telle qu'affichée
    cmd = ["pdftoppm", "-r", str(dpi), "-png", "-singlefile"]
    if crop:
        x, y, w, h = crop
        cmd += ["-x", str(x), "-y", str(y), "-W", str(w), "-H", str(h)]
    subprocess.run(cmd + [src, out], check=True, timeout=300)
    img = Image.open(out + ".png")
    img.load()
    os.remove(out + ".png")
    return img.convert("RGB")


# encadré « Technique(s) » : cadre fixe (fractions de la page) du gabarit 532904, dernier recours seulement
# (le cadre est normalement mesuré sur chaque plan, voir _tech_box_from et _text_info)
TECH_X0, TECH_X1, TECH_Y0, TECH_Y1 = 0.60, 0.865, 0.68, 0.895
TILE_W, TILE_H = 2400, 1600       # taille max d'une tuile (px à 150 dpi)
BAND_PAD = 120                    # marge ajoutée autour de chaque zone de rue
DET_DPI = 25                      # résolution (faible) utilisée pour repérer les zones de rue
MIN_BAND_AREA = 96000             # surface minimale d'une zone de rue (px² à 150 dpi)


def _spans(a0, a1, size):
    """Découpe l'intervalle [a0, a1] en morceaux de longueur `size` qui se chevauchent de OVERLAP px.
    Ex. : _spans(0, 5000, 2400) -> [(0, 2400), (2200, 4600), (4400, 5000)]."""
    starts = [a0]
    while starts[-1] + size < a1:
        starts.append(starts[-1] + size - OVERLAP)
    return [(s, min(s + size, a1)) for s in starts]


def make_tiles(pdf_bytes):
    """Prépare la lecture d'un plan.
    - Zone de dessin et encadré TECHNIQUE mesurés sur les traits du plan.
    - Plans avec texte (gabarit récent) : étiquettes des services et encadré TECHNIQUE lus dans le texte du PDF
      (aucune tuile à faire lire par Gemini).
    - Plans sans texte : zones de rue repérées par leur couleur de remplissage (détectée automatiquement),
      découpées en tuiles qui se chevauchent pour Gemini."""
    # Dimensions de la page en points, puis en pixels à 150 dpi (repère commun avec n8n et /annotate)
    reader = PdfReader(io.BytesIO(pdf_bytes))
    box = reader.pages[0].mediabox
    w_pt, h_pt = float(box.width), float(box.height)
    if int(reader.pages[0].rotation or 0) % 180 == 90:     # page pivotée (/Rotate 90 ou 270) : le rendu est dans l'autre sens
        w_pt, h_pt = h_pt, w_pt
    W, H = round(w_pt * DPI / 72), round(h_pt * DPI / 72)
    sc = DPI / DET_DPI            # facteur pour passer du rendu de repérage (25 dpi) aux pixels à 150 dpi

    # Dossier temporaire : pdftoppm lit le PDF sur disque et y écrit ses images ; tout est effacé en sortie
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "in.pdf")
        with open(src, "wb") as f:
            f.write(pdf_bytes)

        # 1) traits du plan : zone de dessin (à gauche du cartouche, au-dessus de la bande de légende) et encadré TECHNIQUE
        lines = _page_lines(src, td)
        zx1, zy1, zone_src = ZONE_X1, ZONE_Y1, "fixe"
        z = _drawing_zone(lines) if lines else None
        if z:
            zx1, zy1, zone_src = z[0], z[1], "traits"
        x_lim, y_lim = int(W * zx1), int(H * zy1)

        # Cadre de l'encadré TECHNIQUE, par ordre de préférence :
        #   « cadre » = mesuré sur les traits ; « texte » = déduit du texte du PDF ; « fixe » = position du gabarit 532904.
        # La source est renvoyée à n8n, qui signale dans VÉRIFIER toute lecture faite avec un cadre de secours.
        fx0, fy0, fx1, fy1, plan_no, tech_src = _text_info(pdf_bytes)
        found = _tech_box_from(lines) if lines else None
        if found:
            fx0, fy0, fx1, fy1 = found
            tech_src = "cadre"
        del lines                 # libère les masques d'image (mémoire limitée)

        # 2) texte du PDF : étiquettes des services et contenu de l'encadré TECHNIQUE
        text_dets, tech_parsed = [], None
        try:
            text_dets, tech_parsed = _read_text(pdf_bytes, (zx1, zy1), (fx0, fy0, fx1, fy1))
        except Exception:
            # un PDF au texte illisible ne doit pas bloquer le plan : on retombe sur la lecture par Gemini
            text_dets, tech_parsed = [], None

        # 3) plans sans étiquettes lisibles dans le texte : tuiles pour Gemini
        tiles, bands, street = [], [], None
        if not text_dets:
            # Repérage des zones de rue sur un rendu basse résolution (25 dpi) de la zone de dessin
            det = render(src, td, DET_DPI)
            xl, yl = int(det.width * zx1), int(det.height * zy1)
            arr = np.asarray(det.crop((0, 0, xl, yl)), dtype=np.int16)
            del det
            for rgb in _street_colors(arr):
                # masque des pixels de la couleur de chaussée ; la fermeture morphologique rebouche les trous
                # laissés par le texte et les symboles dessinés sur la chaussée
                ref = np.array(rgb, dtype=np.int16)
                mask = ((np.abs(arr - ref) <= STREET_TOL).all(axis=2)).astype(np.uint8)
                mask = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, np.ones((7, 7), np.uint8))
                # chaque morceau de chaussée assez grand devient une « bande » (rectangle englobant + marge)
                n, _, stats, _ = cv2.connectedComponentsWithStats(mask, connectivity=8)
                for i in range(1, n):
                    x, y, w, h, area = (int(v) for v in stats[i])
                    if area * sc * sc < MIN_BAND_AREA:
                        continue
                    bands.append((max(0, int(x * sc) - BAND_PAD), max(0, int(y * sc) - BAND_PAD),
                                  min(x_lim, int((x + w) * sc) + BAND_PAD), min(y_lim, int((y + h) * sc) + BAND_PAD)))
                if bands:              # première couleur qui donne des zones de rue : on s'arrête là
                    street = [int(v) for v in rgb]
                    break
            bands.sort(key=lambda b: (b[1], b[0]))       # ordre de lecture : de haut en bas, puis de gauche à droite
            for bi, (bx0, by0, bx1, by1) in enumerate(bands):
                # une bande est rendue à 150 dpi puis découpée en tuiles de 2400 x 1600 px qui se chevauchent ;
                # x0/y0 permettent à n8n de reconvertir les positions lues par Gemini en coordonnées de page
                strip = render(src, td, DPI, (bx0, by0, bx1 - bx0, by1 - by0))
                k = 0
                for ya, yb in _spans(by0, by1, TILE_H):
                    for xa, xb in _spans(bx0, bx1, TILE_W):
                        t = strip.crop((xa - bx0, ya - by0, xb - bx0, yb - by0))
                        tiles.append({"name": f"t_b{bi}_{k}", "x0": xa, "y0": ya, "w": t.width, "h": t.height,
                                      "mime": "image/jpeg", "image_b64": _b64_jpeg(t)})
                        k += 1
                del strip

        # 4) cartouche : seulement si le numéro de plan n'est pas dans le texte du PDF
        cart = None
        if not plan_no:
            # coin inférieur droit de la page (cartouche des deux gabarits connus), lu par Gemini dans n8n
            cx, cy = int(W * 0.86), int(H * 0.82)
            cart = render(src, td, DPI, (cx, cy, W - cx, int(H * 0.995) - cy))

        # 5) image de l'encadré TECHNIQUE (secours Gemini si le texte n'a pas suffi)
        tx0, ty0 = int(W * fx0), int(H * fy0)
        tech = render(src, td, DPI, (tx0, ty0, int(W * fx1) - tx0, int(H * fy1) - ty0))
    # Réponse JSON de /tiles (consommée par les nœuds « Prepare Gemini requests », « Parse detections »,
    # « Prepare technique request » et « Parse technique » du sous-workflow n8n)
    return {"page": {"w_pt": w_pt, "h_pt": h_pt, "dpi": DPI, "w_px": W, "h_px": H},
            "zone": {"x1": round(zx1, 4), "y1": round(zy1, 4), "source": zone_src},
            "bands": len(bands), "street_color": street, "tiles": tiles, "plan_no": plan_no,
            "text_detections": text_dets,
            "cartouche": {"mime": "image/jpeg", "image_b64": _b64_jpeg(cart)} if cart is not None else None,
            "technique": {"mime": "image/jpeg", "image_b64": _b64_jpeg(tech, 85), "source": tech_src,
                          "parsed": tech_parsed}}


def _street_colors(arr):
    """Couleurs de chaussée à essayer : d'abord la couleur de remplissage claire et peu saturée la plus fréquente
    dans la zone de dessin (détectée sur le plan), puis les couleurs connues des gabarits."""
    out = []
    try:
        # pixels clairs (pas blancs) et presque gris : c'est l'aspect des remplissages de chaussée
        mn, mx = arr.min(axis=2), arr.max(axis=2)
        sel = (mn >= 185) & (mx <= 245) & ((mx - mn) <= 25)
        if sel.sum() > 400:
            px = arr[sel]
            # histogramme des couleurs regroupées par pas de 4 ; on garde la plus fréquente (moyenne exacte du groupe)
            q = (px // 4)
            keys = q[:, 0] * 4096 + q[:, 1] * 64 + q[:, 2]
            vals, counts = np.unique(keys, return_counts=True)
            best = vals[int(np.argmax(counts))]
            out.append(tuple(int(v) for v in px[keys == best].mean(axis=0).round()))
    except Exception:
        pass
    # couleurs connues en secours, sauf si elles sont déjà couvertes par la couleur détectée
    for c in STREET_COLORS:
        if all(max(abs(c[i] - o[i]) for i in range(3)) > STREET_TOL for o in out):
            out.append(c)
    return out


def _page_lines(src, td):
    """Traits longs du plan (horizontaux, verticaux) sur un rendu à TECH_DPI.
    Renvoie {"ink": encre, "hk": traits horizontaux, "vk": traits verticaux, "W", "H"} (masques 0/1), ou None.
    Une « ouverture » morphologique avec un élément très allongé (4 % de la page) efface tout ce qui n'est pas
    un trait continu au moins aussi long : texte, symboles et hachures disparaissent, les cadres restent."""
    try:
        g = np.asarray(render(src, td, TECH_DPI).convert("L"))
        H, W = g.shape
        ink = (g < 160).astype(np.uint8)          # 1 = pixel foncé (encre)
        hk = cv2.morphologyEx(ink, cv2.MORPH_OPEN, np.ones((1, max(5, int(W * 0.04))), np.uint8))
        vk = cv2.morphologyEx(ink, cv2.MORPH_OPEN, np.ones((max(5, int(H * 0.04)), 1), np.uint8))
        return {"ink": ink, "hk": hk, "vk": vk, "W": W, "H": H}
    except Exception:
        return None


def _drawing_zone(L):
    """Zone de dessin : à gauche du trait vertical qui borde le cartouche (presque toute la hauteur, dans le tiers droit)
    et au-dessus du trait horizontal qui borde la bande de légende (presque toute la largeur, dans le quart bas).
    Renvoie (x1, y1) en fractions de page, ou None."""
    W, H = L["W"], L["H"]
    # bord gauche du cartouche : trait vertical d'au moins 85 % de la hauteur, dans les 30 % de droite
    n, _, st, _ = cv2.connectedComponentsWithStats(L["vk"], connectivity=8)
    xs = [int(st[i][0]) for i in range(1, n) if st[i][3] >= 0.85 * H and st[i][0] > 0.7 * W]
    n, _, st, _ = cv2.connectedComponentsWithStats(L["hk"], connectivity=8)
    if not xs:
        return None
    xc = min(xs)
    # trait du haut de la bande de légende : part du bord gauche du cadre et va jusqu'au cartouche
    # (les bordures de rue, même longues, ne remplissent pas ces deux conditions)
    ys = [int(st[i][1]) for i in range(1, n) if st[i][1] > 0.75 * H and st[i][0] < 0.05 * W
          and st[i][0] + st[i][2] >= xc - 0.03 * W]
    x1 = xc / W
    y1 = (min(ys) / H) if ys else ZONE_Y1
    if not (0.7 <= x1 <= 0.95 and 0.75 <= y1 <= 0.98):     # valeur aberrante : on garde la zone fixe
        return None
    return (x1, y1)


TECH_DPI = 50   # résolution de repérage des cadres


def _tech_box_from(L):
    """Repère l'encadré « Technique(s) » d'après les traits du plan (fonctionne avec ou sans texte dans le PDF).
    Les traits longs (horizontaux et verticaux) délimitent des cases ; l'encadré est la case de droite d'une paire
    « colonne étroite (titre vertical Technique(s)) + grande case de texte » de même hauteur, dans le quart inférieur droit.
    Renvoie (x0, y0, x1, y1) en fractions de la page affichée, ou None."""
    try:
        H, W = L["H"], L["W"]
        ink = L["ink"]
        # Les traits épaissis découpent la page en « cases » : chaque composante connexe du fond est une case
        lines = cv2.dilate(L["hk"] | L["vk"], np.ones((3, 3), np.uint8))
        n, _, st, _ = cv2.connectedComponentsWithStats(1 - lines, connectivity=4)
        cells = []
        for i in range(1, n):
            x, y, w, h, a = (int(v) for v in st[i])
            # seulement le quart inférieur droit, et des cases à peu près rectangulaires (surface >= 60 % du cadre)
            if x < 0.4 * W or y < 0.4 * H or a < 0.6 * w * h:
                continue
            cells.append((x, y, x + w, y + h))
        # cases de la taille d'un encadré de texte (10 à 45 % de la largeur, 5 à 30 % de la hauteur)
        big = [c for c in cells if 0.10 * W < c[2] - c[0] < 0.45 * W and 0.05 * H < c[3] - c[1] < 0.30 * H]
        tol = max(4, int(0.006 * H))

        def has_label(c):
            """Vrai si une case étroite (titre vertical « Technique(s) ») touche la case c à gauche, même hauteur."""
            return any(0 < c[0] - d[2] < 12 and (d[2] - d[0]) < 0.05 * W and abs(d[1] - c[1]) <= tol
                       and abs(d[3] - c[3]) <= tol for d in cells)

        cand = [c for c in big if has_label(c)]
        if not cand:
            # pas de colonne titre : grande case hors cartouche et hors bande de légende
            cand = [c for c in big if c[2] < 0.9 * W and c[3] < 0.93 * H]
        if not cand:
            return None
        x0, y0, x1, y1 = max(cand, key=lambda c: (c[2] - c[0]) * (c[3] - c[1]))
        # texte qui déborde du cadre (ex. « D'UN » écrit par-dessus le trait de droite) : on élargit jusqu'à
        # la première colonne vide, sans dépasser 3 % de la largeur de la page
        text = ink & (1 - lines)
        lim = min(W - 1, x1 + int(0.03 * W))
        xe = x1 + 6                     # juste après l'épaisseur du trait de droite
        while xe < lim and text[y0:y1, xe:xe + 3].any():
            xe += 3
        if xe > x1 + 6:
            x1 = xe
        m = 4  # petite marge : on garde les traits du cadre
        return (max(0, x0 - m) / W, max(0, y0 - m) / H, min(W, x1 + m) / W, min(H, y1 + m) / H)
    except Exception:
        return None


def _text_info(pdf_bytes):
    """Cadre de l'encadré TECHNIQUE (fractions de page) et numéro de plan, lus dans le texte du PDF.
    Sert de secours quand le cadre n'est pas repéré sur les traits. Les plans sans texte gardent le cadre fixe.
    Renvoie (x0, y0, x1, y1, numéro de plan, source) avec source = « texte » ou « fixe »."""
    box = (TECH_X0, TECH_Y0, TECH_X1, TECH_Y1)
    plan_no = ""
    source = "fixe"
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            p = pdf.pages[0]
            W, H = float(p.width), float(p.height)
            words = p.extract_words()
            # numéro du plan : celui du cartouche (case « No de plan », en bas à droite) ; les autres mentions
            # (« 530805-PL-VO-217 » sur les lignes d'appariement) désignent souvent les plans voisins
            exact = [w for w in words if re.fullmatch(r"PL-[A-Z]{2}-\d+", w["text"])]
            cart = [w for w in exact if w["x0"] > 0.75 * W and w["top"] > 0.85 * H]
            if cart:
                plan_no = cart[0]["text"]
            elif exact:
                plan_no = Counter(w["text"] for w in exact).most_common(1)[0][0]
            else:
                m = [re.search(r"PL-[A-Z]{2}-\d+", w["text"]) for w in words]
                m = [x.group(0) for x in m if x]
                if m:
                    plan_no = Counter(m).most_common(1)[0][0]
            # titre « TECHNIQUE DE RÉHABILITATION... » dans la moitié basse droite de la page
            t = [w for w in words if w["text"].upper().startswith("TECHNIQUE") and w["top"] > 0.5 * H and w["x0"] > 0.4 * W]
            if t:
                t = t[0]
                cy = (t["top"] + t["bottom"]) / 2
                # traits verticaux du PDF qui traversent la ligne du titre : bords gauche et droit de l'encadré
                vs = [e for e in p.vertical_edges if e["top"] <= cy <= e["bottom"] and e["height"] > 0.03 * H]
                left = [e for e in vs if e["x0"] < t["x0"] and e["x0"] > t["x0"] - 0.1 * W]
                right = [e for e in vs if e["x0"] > t["x1"] + 0.05 * W]
                if left and right:
                    le = max(left, key=lambda e: e["x0"])
                    x0 = min(e["x0"] for e in left)
                    x1 = min(e["x0"] for e in right)
                    y0, y1 = le["top"], le["bottom"]
                    # aucun mot de l'encadré ne doit être coupé : le bord droit couvre au moins tout le texte
                    # (on suit chaque ligne de texte de gauche à droite tant que les mots se suivent,
                    #  pour ne pas englober le texte du cartouche voisin)
                    inside = sorted((w for w in words if w["top"] >= y0 and w["bottom"] <= y1 and t["x0"] - 5 <= w["x0"] < x1),
                                    key=lambda w: (round(w["top"]), w["x0"]))
                    others = [w for w in words if w["top"] >= y0 and w["bottom"] <= y1 and w["x0"] >= x1]
                    ends = []
                    for w in inside:
                        end = w["x1"]
                        for o in sorted((o for o in others if abs(o["top"] - w["top"]) < 2), key=lambda o: o["x0"]):
                            if o["x0"] - end < 12:
                                end = max(end, o["x1"])
                        ends.append(end)
                    if ends:
                        x1 = max(x1, max(ends) + 8)
                    if (x1 - x0) > 0.05 * W and (y1 - y0) > 0.03 * H:
                        box = ((x0 - 5) / W, (y0 - 5) / H, min(1.0, (x1 + 5) / W), min(1.0, (y1 + 5) / H))
                        source = "texte"
    except Exception:
        pass
    return box + (plan_no, source)


# ---------- lecture directe du texte du PDF (plans au format récent) ----------
# Identifiant de service : P01, R04, CV03, BV07, BG01, PR02... éventuellement suivi de « /CTR » collé
LBL_ID = re.compile(r"^((?:P|R|CV|BV|BG|PR)\d{1,3})(?:/([A-Z]{2,4})\.?)?/?$")
LBL_CODE = re.compile(r"^/?([A-Z]{2,4})((?:\+[A-Z]{2,4})*)\.?$")   # « AJ », « CTR », « AJ+REP », « CONT+REP »
CONT_ID = re.compile(r"^[A-Z]{1,6}\.?$")            # ouvrage écrit après « CONT. » sur la même ligne (ex. « CONT. HQ »)
OBJ_ID = re.compile(r"^[A-Z]{1,4}\d{1,3}$")          # ouvrage nommé au-dessus d'un « CONT » (ex. HQ02)


def _words(chars):
    """Regroupe les caractères en mots : même ligne (même haut à 1,5 pt près, le texte peut être très légèrement
    incliné), caractères qui se suivent. (extract_words de pdfplumber coupe parfois des étiquettes comme « R01 »
    quand des lignes voisines s'entremêlent.)"""
    def straight(c):            # texte horizontal (les chaînages « 04+60 » sont écrits à la verticale)
        m = c.get("matrix") or (1, 0, 0, 1)
        return c.get("upright", True) and abs(m[1]) <= abs(m[0]) * 0.2

    # 1) regroupement en lignes : caractères triés de haut en bas
    cs = sorted((c for c in chars if straight(c) and c["text"].strip()), key=lambda c: c["top"])
    lines = []
    for c in cs:
        # nouvelle ligne quand le haut des caractères saute (les lignes de texte sont espacées de plusieurs pt)
        if lines and c["top"] - lines[-1][0] < 0.8:
            lines[-1][1].append(c)
            lines[-1][0] = c["top"]
        else:
            lines.append([c["top"], [c]])
    # 2) dans chaque ligne, de gauche à droite : un caractère prolonge le mot courant s'il le suit de près
    #    (écart < 1/4 de la taille de police), à la même hauteur et dans la même taille de police
    words = []
    for _, lc in lines:
        cur = None
        for c in sorted(lc, key=lambda c: c["x0"]):
            if (cur and -1.5 <= c["x0"] - cur["x1"] < 0.25 * max(c.get("size", 8), 4)
                    and abs(c["top"] - cur["top"]) < 1.5 and abs(c.get("size", 8) - cur["size"]) < 0.6):
                cur["text"] += c["text"]
                cur["x1"] = max(cur["x1"], c["x1"])
                cur["bottom"] = max(cur["bottom"], c["bottom"])
            else:
                if cur:
                    words.append(cur)
                cur = {"text": c["text"], "x0": c["x0"], "x1": c["x1"], "top": c["top"], "bottom": c["bottom"],
                       "size": c.get("size", 8)}
        if cur:
            words.append(cur)
    return words


def _read_text(pdf_bytes, zone, tbox, dpi=DPI):
    """Lit dans le texte du PDF : les étiquettes des services (« R04 » avec « CTR » à côté ou dessous, « CONT. HQ »)
    situées dans la zone de dessin, et le contenu de l'encadré TECHNIQUE.
    Renvoie (détections au format Gemini, encadré TECHNIQUE décodé ou None). Plans sans texte : ([], None)."""
    import pdfplumber
    k = dpi / 72.0                # points -> pixels à 150 dpi
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        p = pdf.pages[0]          # pdfplumber donne les coordonnées de la page affichée (rotation appliquée)
        if len(p.chars) < 200:    # plan vectorisé (ancien format) : pas de texte exploitable
            return [], None
        Wp, Hp = float(p.width), float(p.height)
        words = _words(p.chars)
    x_lim, y_lim = zone[0] * Wp, zone[1] * Hp
    tx0, ty0, tx1, ty1 = tbox[0] * Wp, tbox[1] * Hp, tbox[2] * Wp, tbox[3] * Hp

    def inside_zone(w):
        """Mot dans la zone de dessin et hors de l'encadré TECHNIQUE (la légende du cartouche est ainsi ignorée)."""
        cx, cy = (w["x0"] + w["x1"]) / 2, (w["top"] + w["bottom"]) / 2
        in_tech = tx0 <= cx <= tx1 and ty0 <= cy <= ty1
        return cx < x_lim and cy < y_lim and not in_tech

    zw = [w for w in words if inside_zone(w)]
    used = set()                  # indices des mots déjà rattachés à une étiquette (un mot ne sert qu'une fois)

    def code_near(i, w):
        """Cherche le code d'action de l'identifiant zw[i] ; renvoie (indice du mot, code) ou (None, "")."""
        cx = (w["x0"] + w["x1"]) / 2
        # même ligne, à droite : « R04 / CTR »
        right = sorted((j for j, o in enumerate(zw) if j not in used and j != i and abs(o["top"] - w["top"]) < 3
                        and 0 <= o["x0"] - w["x1"] < 25), key=lambda j: zw[j]["x0"])
        for j in right:
            if zw[j]["text"] == "/":
                continue
            m = LBL_CODE.match(zw[j]["text"])
            if m:
                return j, m.group(1) + m.group(2)
            break
        # dessous : code centré ou aligné sous l'identifiant
        below = [j for j, o in enumerate(zw) if j not in used and j != i and 3 < o["top"] - w["top"] < 18
                 and (abs((o["x0"] + o["x1"]) / 2 - cx) < 20 or abs(o["x0"] - w["x0"]) < 8)]
        below.sort(key=lambda j: (zw[j]["top"] - w["top"]) + abs((zw[j]["x0"] + zw[j]["x1"]) / 2 - cx))
        for j in below:
            m = LBL_CODE.match(zw[j]["text"])
            if m:
                return j, m.group(1) + m.group(2)
        return None, ""

    dets = []

    def add(ident, code, ws):
        """Ajoute une détection au format attendu par n8n et /annotate.
        La position (x_px, y_px) est le centre de l'étiquette ; lx/ly aussi : /annotate accroche ensuite
        le cercle sur le symbole voisin. La confiance est 1 si le code a été trouvé, 0,5 sinon (-> VÉRIFIER)."""
        extra = ""
        if "+" in code:                     # « AJ+REP » : action principale AJ, complément noté
            code, extra = code.split("+", 1)[0], code.split("+", 1)[1]
        x0 = min(w["x0"] for w in ws)
        x1 = max(w["x1"] for w in ws)
        y0 = min(w["top"] for w in ws)
        y1 = max(w["bottom"] for w in ws)
        lx, ly = (x0 + x1) / 2 * k, (y0 + y1) / 2 * k
        dets.append({"id": ident, "code": code, "x_px": round(lx), "y_px": round(ly), "lx": round(lx, 1),
                     "ly": round(ly, 1), "conf": 1.0 if code else 0.5,
                     "note": "" if code else "code d'action non trouvé à côté de l'identifiant",
                     "extra": extra, "src": "texte"})

    # Étiquettes de services : chaque identifiant reconnu, avec le code collé, à droite ou dessous
    for i, w in enumerate(zw):
        m = LBL_ID.match(w["text"])
        if not m or i in used:
            continue
        used.add(i)
        code, ws = m.group(2) or "", [w]
        if not code:
            j, code = code_near(i, w)
            if j is not None:
                used.add(j)
                ws.append(zw[j])
        add(m.group(1), code, ws)
    # contournements restés seuls : « CONT. HQ » (le mot qui suit CONT. désigne l'ouvrage)
    # ou « HQ02 » écrit au-dessus de « CONT » (gabarit 530805)
    for i, w in enumerate(zw):
        if i in used or not re.fullmatch(r"CONT\.?(?:\+[A-Z]{2,4})*", w["text"]):
            continue
        used.add(i)
        cx = (w["x0"] + w["x1"]) / 2
        above = [j for j, o in enumerate(zw) if j not in used and 3 < w["top"] - o["top"] < 18
                 and (abs((o["x0"] + o["x1"]) / 2 - cx) < 20 or abs(o["x0"] - w["x0"]) < 8) and OBJ_ID.match(o["text"])]
        nxt = sorted((j for j, o in enumerate(zw) if j not in used and abs(o["top"] - w["top"]) < 3
                      and 0 <= o["x0"] - w["x1"] < 25 and CONT_ID.match(o["text"])), key=lambda j: zw[j]["x0"])
        ws = [w]
        ident = f"CONT{sum(1 for d in dets if d['code'] == 'CONT') + 1}"   # pas d'ouvrage nommé : identifiant unique
        if above:
            j = min(above, key=lambda j: w["top"] - zw[j]["top"])
            used.add(j)
            ws.append(zw[j])
            ident = zw[j]["text"]
        elif nxt:
            used.add(nxt[0])
            ws.append(zw[nxt[0]])
            ident = zw[nxt[0]]["text"].rstrip(".")
        add(ident, "CONT", ws)

    # encadré TECHNIQUE : tous les mots (de toute la page) dont le centre est dans le cadre
    tw = [w for w in words if tx0 <= (w["x0"] + w["x1"]) / 2 <= tx1 and ty0 <= (w["top"] + w["bottom"]) / 2 <= ty1]
    tech = _parse_technique(tw)
    return dets, tech


def _parse_technique(tw):
    """Décode l'encadré TECHNIQUE à partir de ses mots : planage (ou préparation des sols), couches d'enrobé, GBR.
    Renvoie le même format que la lecture Gemini, ou None si le texte ne suffit pas."""
    if not tw:
        return None
    # 1) reconstitution des lignes de texte, puis des « items » : chaque item commence par un tiret
    #    (« - PLANAGE ... ») et se poursuit sur les lignes suivantes jusqu'au prochain tiret
    lines = []
    for w in sorted(tw, key=lambda w: (round(w["top"]), w["x0"])):
        if lines and abs(lines[-1][0] - w["top"]) < 3:
            lines[-1][1].append(w["text"])
        else:
            lines.append([w["top"], [w["text"]]])
    items = []
    for _, ws in lines:
        txt = " ".join(ws)
        if txt.startswith("-") or not items:
            items.append(txt.lstrip("- ").strip())
        else:
            items[-1] += " " + txt
    up = [re.sub(r"\s+", " ", it.upper()) for it in items]
    # 2) recherche des informations dans chaque item (le libellé exact varie d'un devis à l'autre) :
    #    « PLANAGE ... SUR UNE ÉPAISSEUR DE 70 mm », « PRÉPARATION DES SOLS » (PCPR+), « PIERRE CONCASSÉE ... 100 mm »,
    #    « MISE EN PLACE D'UNE COUCHE DE SURFACE ... 50 mm ... TYPE ESG-10, 3B, 2, PG 64H-28 ... 20 % DE GBR »
    planage_mm, prep, pierre, layers, gbr = None, False, None, [], None
    for it in up:
        if re.search(r"PR[ÉE]PARATION DES SOLS", it):
            prep = True
        m = re.search(r"PLANAGE.*?[ÉE]PAISSEUR (?:MOYENNE )?DE (\d+) ?MM", it)
        if m and planage_mm is None:
            planage_mm = int(m.group(1))
        m = re.search(r"PIERRE CONCASS[ÉE]E.*?(\d+) ?MM", it)
        if m and pierre is None:
            pierre = int(m.group(1))
        role = None
        if re.search(r"COUCHE DE CORRECTION", it):
            role = "correction"
        elif re.search(r"COUCHE DE BASE", it):
            role = "base"
        elif re.search(r"COUCHE (?:DE SURFACE|UNIQUE)", it):
            role = "surface"
        if role and re.search(r"MISE EN PLACE", it):
            mm = re.search(r"(\d+) ?MM", it)
            typ = re.search(r"\b((?:ESG|EC|GB|EB)-\d+)", it)
            pg = re.search(r"PG ?(\d+) ?([A-Z]) ?-? ?(\d+) ?([A-Z]?)\b", it)
            g = re.search(r"(\d+) ?% DE GBR", it)
            if mm and typ:
                # format du classeur : « ESG-10 PG64H-28 » (type d'enrobé + grade de bitume, sans la classe granulaire)
                mix = typ.group(1) + (f" PG{pg.group(1)}{pg.group(2)}-{pg.group(3)}{pg.group(4)}" if pg else "")
                layers.append({"role": role, "mix": mix, "mm": int(mm.group(1))})
                if g:
                    gbr = max(gbr or 0, int(g.group(1)) / 100)
    # 3) résultat : il faut au moins une couche et une épaisseur de planage (ou de démolition), sinon Gemini prend le relais
    if not layers:
        return None
    planage = []
    if prep:
        # PCPR+ : pas de planage mais une démolition = pierre + toutes les couches d'enrobé
        tot = (pierre or 0) + sum(l["mm"] for l in layers)
        if not pierre:
            return None          # épaisseur de pierre introuvable : on laisse Gemini lire l'image
        planage = [{"mm": tot, "demolition": True}]
    elif planage_mm:
        planage = [{"mm": planage_mm}]
    else:
        return None
    return {"planage": planage, "layers": layers, "gbr": gbr, "tech_note": ""}


# ---------- classification ----------
def norm_id(s):
    """Identifiant normalisé : majuscules, lettres et chiffres seulement (« r-04 » -> « R04 »)."""
    return re.sub(r"[^A-Z0-9]", "", str(s or "").upper())


def norm_code(s):
    """Code d'action normalisé : majuscules, sans ponctuation (« CONT. » -> « CONT », « +REP. » -> « REP »)."""
    c = re.sub(r"[^A-Z+]", "", str(s or "").upper())
    return c.replace("+", "")


def prefix_of(i):
    """Préfixe alphabétique de l'identifiant (« BV07 » -> « BV ») = famille de service."""
    m = re.match(r"([A-Z]+)", i)
    return m.group(1) if m else ""


def classify(ident, code):
    """Type et couleur d'une étiquette, selon la nomenclature (KNOWN, DIVERS, LEGEND).
    Exemples : (« R04 », « CTR ») -> (« R_CTR », rouge) ; (« HQ02 », « CONT ») -> (« HQ_CONT », orange) ;
    (« P01 », « BET ») -> (« P_BET », violet = nomenclature inconnue, la ligne part dans VÉRIFIER)."""
    p, c = prefix_of(ident), norm_code(code)
    if c == "CONT":                      # « / CONT » sans préfixe lisible : service à contourner quand même
        return (f"{p}_CONT" if p else "CONT"), "orange"
    if not p or not c:
        return "INCONNU", "violet"
    if c in DIVERS:
        return f"{p}_{c}", "marron"
    if c == "CONT":
        return f"{p}_CONT", "orange"
    if c == "PR":                        # « PR » (puisard à remplacer) est un synonyme de CGR
        c = "CGR"
    if c == "BCG" and p == "BG":
        return "BG_BCG", "jaune"
    t = f"{p}_{c}"
    return t, KNOWN.get(t, "violet")


def dedupe(dets, dpi=DPI):
    """Fusionne les détections d'un même service lues plusieurs fois (tuiles Gemini qui se chevauchent).
    Deux détections sont fusionnées si elles ont le même identifiant et sont à moins de DEDUPE_PX px :
    la position devient la moyenne ; si les codes diffèrent, la confiance tombe à 0,5 (-> VÉRIFIER).
    Un identifiant encore présent à deux endroits éloignés après fusion est signalé (confiance 0,6)."""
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
# Gemini ou le texte donnent la position de l'étiquette ; le cercle doit être dessiné sur le symbole du service
# (cercle du regard, grille du puisard...), souvent à quelques millimètres de l'étiquette.
# Deux méthodes : vectorielle (_vector_snap, symboles dessinés dans le PDF) puis, à défaut, analyse d'image
# (_raster_snap : contours et cercles détectés sur un rendu à 150 dpi autour du point).
SNAP_R = 190          # rayon de recherche autour de la position lue (px à 150 dpi)
SNAP_MAX = 120        # décalage maximal accepté entre la position lue et le symbole
SNAP_FLAG = 120       # au-delà, la ligne est signalée dans VÉRIFIER


def _bold(g, x, y, w, h):
    """Vrai si la zone est surtout faite de traits épais et noirs (texte), faux pour un symbole à trait fin."""
    reg = g[max(y - 2, 0):y + h + 2, max(x - 2, 0):x + w + 2]
    a = int((reg < 200).sum())
    return a > 0 and (int((reg < 80).sum()) / a) > 0.6


def _glyph_like(sub, a, b, rr):
    """Vrai si le petit cercle trouvé est en fait un caractère ovale (« 0 », « O ») : composante d'encre isolée,
    nettement plus haute que large."""
    ink = (sub < 200).astype(np.uint8)
    n, lab, st, _ = cv2.connectedComponentsWithStats(ink, connectivity=8)
    seen = set()
    for k in range(24):
        ang = 2 * np.pi * k / 24
        px, py = int(round(a + rr * np.cos(ang))), int(round(b + rr * np.sin(ang)))
        for dy in (-1, 0, 1):
            for dx in (-1, 0, 1):
                yy, xx = py + dy, px + dx
                if 0 <= yy < lab.shape[0] and 0 <= xx < lab.shape[1] and lab[yy, xx]:
                    seen.add(int(lab[yy, xx]))
    for c in seen:
        x, y, w, h, area = (int(v) for v in st[c])
        if max(w, h) <= 3 * rr and h > 0 and (w / h) < 0.8:
            return True
    return False


def _candidates_in_region(g, street, x0, y0, centers):
    """Repère les symboles dans une région (g = niveaux de gris, street = masque de chaussée, origine x0, y0).
    Les contours sont analysés une seule fois pour toute la région; les cercles (Hough) autour de chaque point."""

    def on_street(x, y, w, h):
        """Un symbole de service est posé sur la chaussée (fond bleu-gris), pas sur un texte hors rue."""
        reg = street[max(y - 6, 0):y + h + 6, max(x - 6, 0):x + w + 6]
        return reg.size > 0 and float(reg.mean()) >= 0.25

    # 1) symboles fermés : contours extérieurs qui contiennent au moins un trou (anneau du regard, etc.),
    #    de 17 à 44 px, presque carrés, à trait fin, posés sur la chaussée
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

    # 2) cercles détectés par la transformée de Hough, autour de chaque position lue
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
                if _glyph_like(sub, a, b, rr):     # le « 0 » d'une étiquette (ovale isolé), pas un symbole
                    continue
                if not on_street(int(wx0 + a - rr), int(wy0 + b - rr), int(2 * rr), int(2 * rr)):
                    continue
                if all((ax - e[0]) ** 2 + (ay - e[1]) ** 2 > 18 ** 2 for e in out):
                    out.append((ax, ay, 19.0))
    return out


def _street_mask(img):
    """Masque des pixels de chaussée (toutes les couleurs de remplissage connues, tolérance un peu plus large)."""
    a = np.array(img).astype(np.int16)
    m = np.zeros(a.shape[:2], dtype=bool)
    for rgb in STREET_COLORS:
        m |= np.all(np.abs(a - np.array(rgb)) <= STREET_TOL + 4, axis=2)
    return m


def _symbol_candidates(src, td, cx, cy, dpi):
    """Symboles autour d'un point (une seule région)."""
    x0, y0 = max(0, int(cx - SNAP_R)), max(0, int(cy - SNAP_R))
    img = render(src, td, dpi, (x0, y0, 2 * SNAP_R, 2 * SNAP_R))
    g = np.array(img.convert("L"))
    street = _street_mask(img)
    return _candidates_in_region(g, street, x0, y0, [(cx, cy)])


REGION_MAX_AREA = 800_000    # surface maximale (px) d'une région rasterisée d'un coup


def _regions(points):
    """Regroupe les points voisins en régions rectangulaires (rayon SNAP_R de marge, surface bornée).
    Rendre une région par groupe de points évite de rendre la page entière à 150 dpi (mémoire limitée)
    tout en évitant de rendre la même zone plusieurs fois."""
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
    """Affectation optimale (rows <= cols), coût total minimal. Renvoie, pour chaque ligne, l'indice de colonne.
    Algorithme hongrois (Kuhn-Munkres) en O(n²·m) : chaque étiquette reçoit un symbole différent, de sorte
    que la somme des distances étiquette-symbole soit la plus petite possible. Cela évite que deux étiquettes
    voisines se disputent le même symbole quand chacune prend simplement le plus proche."""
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
    """Vrai si le symbole candidat c (cx, cy, taille en px) a une taille compatible avec le type de la ligne r."""
    # les bouches à clé sont petites (~19 px), regards et puisards plus grands (~28 px)
    if r["type"].startswith(("BV", "BG")):
        return c[2] <= 23
    if r["type"].endswith("_CONT"):
        return True
    return c[2] >= 24


LABEL_MAX = 110       # distance maximale étiquette -> symbole
BIG = 1e6


def assign_symbols(rows, cands):
    """Associe chaque ligne à un symbole (un pour un, coût global minimal).
    Coût = distance étiquette-symbole (si l'étiquette est connue) + 0,25 x distance position lue-symbole."""
    n, m = len(rows), len(cands)
    if n == 0 or m == 0:
        return {}
    # matrice carrée (lignes fictives à coût BIG) ; BIG = association interdite (trop loin ou mauvaise taille)
    size = max(n, m)
    cost = [[BIG] * size for _ in range(size)]
    for i, r in enumerate(rows):
        for j, c in enumerate(cands):
            dp = ((c[0] - r["x_px"]) ** 2 + (c[1] - r["y_px"]) ** 2) ** 0.5
            if not _fits(r, c):
                continue
            if r.get("lx") is not None:
                dl = ((c[0] - r["lx"]) ** 2 + (c[1] - r["ly"]) ** 2) ** 0.5
                if dl > LABEL_MAX and dp > SNAP_MAX:
                    continue
                cost[i][j] = dl + 0.25 * dp
            else:
                if dp > SNAP_MAX:
                    continue
                cost[i][j] = dp
    res = _hungarian(cost)
    out = {}
    for i in range(n):
        j = res[i]
        if 0 <= j < m and cost[i][j] < BIG:
            out[i] = j
    return out


VEC_LABEL_MAX = 90    # distance maximale (px à 150 dpi) entre l'étiquette imprimée et son symbole vectoriel
ID_RE = re.compile(r"^(P|R|CV|BV|BG|PR)\d{1,3}$")   # identifiants de services cherchés dans le texte du PDF


def _grilles(lines):
    """Petits symboles faits de traits courts serrés (grille de puisard hachurée) : (cx, cy, taille) en pt."""
    # traits courts (<= 9 pt) : barreaux et contour de la grille ; les traits longs (bordures, cotes) sont ignorés
    segs = [l for l in lines if max(l["x1"] - l["x0"], l["bottom"] - l["top"]) <= 9]
    n = len(segs)
    if n == 0 or n > 20000:       # garde-fou : plan saturé de petits traits (hachures de terrain)
        return []
    # union-find : deux traits dont les rectangles englobants se touchent (à 1,5 pt près) font partie du même symbole
    parent = list(range(n))

    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    # balayage de gauche à droite : on ne compare que les traits qui peuvent encore se toucher horizontalement
    order = sorted(range(n), key=lambda i: segs[i]["x0"])
    for ai, a in enumerate(order):
        A = segs[a]
        for b in order[ai + 1:]:
            B = segs[b]
            if B["x0"] > A["x1"] + 1.5:
                break
            if B["top"] <= A["bottom"] + 1.5 and B["bottom"] >= A["top"] - 1.5:
                ra, rb = find(a), find(b)
                if ra != rb:
                    parent[ra] = rb
    groups = {}
    for i in range(n):
        groups.setdefault(find(i), []).append(segs[i])
    # un symbole = au moins 4 traits, de 3 à 16 pt de côté (la grille du gabarit 530805 fait environ 8 x 4 pt)
    out = []
    for g in groups.values():
        if len(g) < 4:
            continue
        x0, x1 = min(l["x0"] for l in g), max(l["x1"] for l in g)
        y0, y1 = min(l["top"] for l in g), max(l["bottom"] for l in g)
        w, h = x1 - x0, y1 - y0
        if 3 <= max(w, h) <= 16 and min(w, h) >= 1.5:
            out.append(((x0 + x1) / 2, (y0 + y1) / 2, max(w, h)))
    return out


def _vector_snap(pdf_bytes, rows, dpi=DPI):
    """Plans avec texte réel (gabarits récents) : l'étiquette est lue dans le texte du PDF et le symbole est le petit
    cercle vectoriel le plus proche (ou la grille de puisard pour une étiquette « P »).
    Modifie x_px / y_px des lignes placées et renvoie l'ensemble de leurs indices."""
    import pdfplumber
    k = dpi / 72.0
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        p = pdf.pages[0]
        if len(p.chars) < 200:
            return set()
        words = [w for w in _words(p.chars) if ID_RE.match(w["text"])]   # étiquettes imprimées
        # symboles candidats : petites courbes presque rondes (cercles des regards, vannes, puisards)
        circles = []
        filled = [((c["x0"] + c["x1"]) / 2, (c["top"] + c["bottom"]) / 2) for c in p.curves
                  if c.get("fill") and c["width"] < 6]
        for c in p.curves:
            w, h = c["width"], c["height"]
            if 2 <= w <= 16 and abs(w - h) <= 0.15 * w:     # dès 2 pt : petites vannes du gabarit 530805
                ccx, ccy = (c["x0"] + c["x1"]) / 2, (c["top"] + c["bottom"]) / 2
                # repère géodésique (cercle aux quartiers noircis) : ce n'est pas un service
                if w > 6 and sum(1 for fx, fy in filled if (fx - ccx) ** 2 + (fy - ccy) ** 2 < (w / 2) ** 2) >= 4:
                    continue
                cx, cy = ccx * k, ccy * k
                if all((cx - e[0]) ** 2 + (cy - e[1]) ** 2 > 4 for e in circles):
                    circles.append((cx, cy, w))
        n_circ = len(circles)
        # grilles de puisard dessinées en petits traits (rectangle hachuré, gabarit 530805) : symboles des « P »
        for g in _grilles(p.lines):
            cx, cy = g[0] * k, g[1] * k
            if all((cx - e[0]) ** 2 + (cy - e[1]) ** 2 > (4 * k) ** 2 for e in circles):
                circles.append((cx, cy, g[2]))
    if not words or not circles:
        return set()
    # position de référence d'une étiquette : milieu de son bas (le symbole est en général juste à côté)
    labels = [(w["text"], (w["x0"] + w["x1"]) / 2 * k, w["bottom"] * k) for w in words]

    # 1) chaque ligne lue par Gemini -> étiquette imprimée de même identifiant la plus proche
    used_lab, row_lab = set(), {}
    order = sorted(range(len(rows)), key=lambda i: rows[i].get("conf", 0), reverse=True)
    for i in order:
        r = rows[i]
        rid = norm_id(r["id"])
        ref = (r["lx"], r["ly"]) if r.get("lx") is not None else (r["x_px"], r["y_px"])
        best, bd = None, 400.0
        for j, (t, lx, ly) in enumerate(labels):
            if j in used_lab or norm_id(t) != rid:
                continue
            d = ((lx - ref[0]) ** 2 + (ly - ref[1]) ** 2) ** 0.5
            if d < bd:
                best, bd = j, d
        if best is not None:
            used_lab.add(best)
            row_lab[i] = labels[best]

    # 2) étiquettes -> cercles (affectation un pour un, coût = distance, pénalité si la taille ne convient pas)
    idx = list(row_lab)
    if not idx:
        return set()
    size = max(len(idx), len(circles))
    cost = [[BIG] * size for _ in range(size)]
    for a, i in enumerate(idx):
        t, lx, ly = row_lab[i]
        small = rows[i]["type"].startswith(("BV", "BG"))
        is_p = norm_id(rows[i]["id"]).startswith("P")
        for b, (cx, cy, w) in enumerate(circles):
            if b >= n_circ and not is_p:         # une grille de puisard ne peut porter qu'une étiquette « P »
                continue
            d = ((cx - lx) ** 2 + (cy - ly) ** 2) ** 0.5
            if d > VEC_LABEL_MAX:
                continue
            if b >= n_circ:
                pen = 0
            else:
                pen = 40 if (small and w > 8.0) or (not small and w < 7.0) else 0
            cost[a][b] = d + pen
    res = _hungarian(cost)
    placed = set()
    for a, i in enumerate(idx):
        b = res[a]
        if 0 <= b < len(circles) and cost[a][b] < BIG:
            rows[i]["x_px"], rows[i]["y_px"] = round(circles[b][0]), round(circles[b][1])
            placed.add(i)
    return placed


def snap_rows(pdf_bytes, rows, dpi=DPI):
    """Accroche chaque position lue au symbole correspondant sur le plan.
    Méthode vectorielle d'abord (exacte quand le PDF contient le texte et les symboles), puis analyse d'image
    pour les lignes restantes ou pour les plans sans texte."""
    try:
        done = _vector_snap(pdf_bytes, rows, dpi)
    except Exception:
        done = set()
    if done:
        rest = [i for i in range(len(rows)) if i not in done]
        if not rest:
            return rows
        sub = _raster_snap(pdf_bytes, [rows[i] for i in rest], dpi)
        for i, r in zip(rest, sub):
            rows[i] = r
        return rows
    return _raster_snap(pdf_bytes, rows, dpi)


def _raster_snap(pdf_bytes, rows, dpi=DPI):
    """Accroche par analyse d'image (plans sans texte : symboles repérés sur le rendu)."""
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "plan.pdf")
        with open(src, "wb") as f:
            f.write(pdf_bytes)
        # symboles candidats autour de toutes les positions lues, région par région
        cands = []
        for reg in _regions([(r["x_px"], r["y_px"]) for r in rows]):
            x0, y0 = max(0, int(reg["x0"])), max(0, int(reg["y0"]))
            w, h = int(reg["x1"] - x0), int(reg["y1"] - y0)
            img = render(src, td, dpi, (x0, y0, w, h))
            g = np.array(img.convert("L"))
            street = _street_mask(img)
            del img
            for c in _candidates_in_region(g, street, x0, y0, reg["pts"]):
                if all((c[0] - e[0]) ** 2 + (c[1] - e[1]) ** 2 > 12 ** 2 for e in cands):
                    cands.append(c)
    # affectation un pour un ; une ligne sans symbole garde sa position et part dans VÉRIFIER
    match = assign_symbols(rows, cands)
    for i, r in enumerate(rows):
        if i in match:
            c = cands[match[i]]
            d = ((c[0] - r["x_px"]) ** 2 + (c[1] - r["y_px"]) ** 2) ** 0.5
            r["x_px"], r["y_px"] = round(c[0]), round(c[1])
            if d > SNAP_FLAG and r.get("lx") is None:
                r["raisons"] = (r["raisons"] + "; " if r["raisons"] else "") + f"position corrigée de {int(d)} px"
        else:
            r["raisons"] = (r["raisons"] + "; " if r["raisons"] else "") + "symbole non retrouvé, position approximative"
    return rows


# ---------- annotation ----------
def annotate(pdf_bytes, detections, dpi=DPI, diameter=28.0):
    """Annote le plan : un cercle semi-transparent (50 %) de la couleur du type sur chaque service, et une légende
    avec le décompte par type en haut de la feuille.
    detections : [{id, code, x_px, y_px, conf, note, lx, ly}] (positions en px à `dpi`, voir make_tiles).
    Renvoie {"pdf_b64": PDF annoté en base64, "counts": {type: nombre}, "rows": toutes les lignes,
    "verify": lignes à vérifier (raison non vide)}."""
    reader = PdfReader(io.BytesIO(pdf_bytes))
    page = reader.pages[0]
    if int(page.rotation or 0) % 360:      # page pivotée : on applique la rotation au contenu pour que les cercles s'alignent
        page.transfer_rotation_to_content()
    llx, lly = float(page.mediabox.left), float(page.mediabox.bottom)
    PW, PH = float(page.mediabox.width), float(page.mediabox.height)
    s = PW / 3456.0               # échelle relative au gabarit de référence (3456 pt de large) : cercles et légende
    D = diameter * s              # diamètre des cercles en points
    k = 72.0 / dpi                # pixels -> points

    # 1) une ligne par service : type, couleur, raisons de douter (confiance, nomenclature inconnue, doublons)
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

    # 2) cercles accrochés sur les symboles
    try:
        rows = snap_rows(pdf_bytes, rows, dpi)
    except Exception as e:   # l'ajustement ne doit jamais empêcher l'annotation
        for r in rows:
            r["raisons"] = (r["raisons"] + "; " if r["raisons"] else "") + "ajustement impossible"
    # 3) couche d'annotation dessinée avec reportlab, à la taille exacte de la page ; elle sera superposée
    #    à la page d'origine (origine y en bas pour le PDF, en haut pour les pixels : d'où PH - y)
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
    def _n_for(lab):
        """Nombre de cercles dessinés pour une ligne de la légende (affiché à côté du libellé)."""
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
        # description sur deux lignes au plus (coupure vers 26 caractères)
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

    # 4) superposition de la couche d'annotation sur la page d'origine (le dessin du plan n'est pas modifié)
    out = io.BytesIO()
    w = PdfWriter()
    wpage = w.add_page(page)  # la page doit appartenir à un writer (pypdf >= 7)
    wpage.merge_page(PdfReader(buf).pages[0])
    w.write(out)

    counts = Counter(r["type"] for r in rows)
    return {"pdf_b64": base64.b64encode(out.getvalue()).decode(),
            "counts": dict(counts), "rows": rows,
            "verify": [r for r in rows if r["raisons"]]}


# ---------- annexes du DTSI-V ----------
def dtsi_pages(pdf_bytes, dpi=110, max_pages=8):
    """Repère les pages des tableaux d'annexes et les rend en images.
    Ancienne méthode (lecture des images par Gemini), remplacée par dtsi_rows ; conservée pour dépannage."""
    out = []
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "dtsi.pdf")
        with open(src, "wb") as f:
            f.write(pdf_bytes)
        txt = subprocess.run(["pdftotext", src, "-"], capture_output=True, timeout=240).stdout.decode("utf-8", "ignore")
        pages_txt = txt.split("\f")
        progs = programmes(txt)
        street_annexes = set(progs["annexes"]) or {"V1", "V2"}
        current, found = None, []
        for i, t in enumerate(pages_txt):
            m = re.search(r"Annexe\s+V\s*(\d)", t)
            if m:
                current = "V" + m.group(1)
            if current in street_annexes and re.search(r"PL-VO-\d+", t):
                found.append((i + 1, current))
        found = found[:max_pages]
        for pno, annex in found:
            base = os.path.join(td, f"p{pno}")
            subprocess.run(["pdftoppm", "-r", str(dpi), "-png", "-singlefile", "-f", str(pno), "-l", str(pno),
                            src, base], check=True, timeout=120)
            img = Image.open(base + ".png")
            img.load()
            out.append({"page": pno, "annex": annex, "mime": "image/jpeg", "image_b64": _b64_jpeg(img)})
    return {"pages": out, "n_pages": len(pages_txt) - 1}


# ---------------------------------------------------------------------------
# Lecture déterministe des tableaux d'annexes V1/V2 du DTSI-V (texte + traits du tableau)
# ---------------------------------------------------------------------------
def _dedupe(vals, tol=1.5):
    """Valeurs triées sans quasi-doublons (deux traits à moins de `tol` pt sont le même trait)."""
    out = []
    for v in sorted(vals):
        if not out or v - out[-1] > tol:
            out.append(v)
    return out


def parse_annex_page(page):
    """Extrait les lignes d'un tableau d'annexe (une par numéro de plan) à partir des mots et des traits du tableau.

    Principe :
      1. chaque numéro « PL-VO-nnn » marque une ligne du tableau ;
      2. l'en-tête (au-dessus de la première ligne) donne la position des colonnes : « ARR. », « Rue », « De », « À »,
         « VTM », « Limite » (ou « GBR ») et « Type » (type d'intervention) ;
      3. la bande verticale de chaque ligne est délimitée par les traits horizontaux du tableau, ou à défaut
         à mi-chemin entre deux numéros de plan ;
      4. chaque mot de la bande est rangé dans sa colonne (traits verticaux du tableau, sinon en-tête le plus proche).
    Renvoie [{plan, arr, rue, de, a, vtm, limite_gbr, type}]."""
    from bisect import bisect_right
    words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
    for w in words:
        w["cx"] = (w["x0"] + w["x1"]) / 2
        w["cy"] = (w["top"] + w["bottom"]) / 2
    # 1) numéros de plan, de haut en bas ; abscisse médiane = colonne « Plan »
    plans = sorted((w for w in words if re.fullmatch(r"PL-VO-\d+", w["text"])), key=lambda w: w["cy"])
    if not plans:
        return []
    plan_x = sorted(w["cx"] for w in plans)[len(plans) // 2]
    first_top = plans[0]["top"]
    arr_words = [w for w in words if w["text"] == "ARR." and w["top"] < first_top]
    if not arr_words:
        return []
    arr_top = min(w["top"] for w in arr_words)
    # 2) bas de l'en-tête : dernier trait horizontal « pleine largeur de la colonne Plan » au-dessus de la 1re ligne
    hedges = page.horizontal_edges
    vedges = page.vertical_edges
    from collections import Counter
    cand0 = [e for e in hedges if e["x0"] - 1 <= plan_x <= e["x1"] + 1 and (e["x1"] - e["x0"]) > 5 and e["top"] > arr_top + 3]
    if not cand0:
        return []
    mode0 = Counter((round(e["x0"]), round(e["x1"])) for e in cand0).most_common(1)[0][0]
    full0 = _dedupe([e["top"] for e in cand0 if e["x0"] <= mode0[0] + 1.5 and e["x1"] >= mode0[1] - 1.5])
    below = [e for e in full0 if e <= plans[0]["cy"]]
    if below:
        head_bottom = max(below)
    else:
        any_edges = [e["top"] for e in cand0 if e["top"] <= plans[0]["cy"] - 2]
        head_bottom = max(any_edges) if any_edges else arr_top + 12
    head = [w for w in words if w["cy"] < head_bottom]

    def hc(txt):
        """Abscisse du mot d'en-tête `txt` (centre de la colonne), ou None."""
        c = [w for w in head if w["text"] == txt]
        return c[0]["cx"] if c else None

    cols = {"arr": hc("ARR."), "rue": hc("Rue"), "de": hc("De"), "a": hc("\u00c0"), "plan": plan_x}
    if any(v is None for v in cols.values()):
        return []
    right_heads = [w for w in head if w["cx"] > plan_x + 20]
    gbr_x = hc("Limite")
    if gbr_x is None:
        gbr_x = hc("GBR")
    type_x = hc("Type")  # colonne « Type d'intervention »

    def row_edges(x):
        """Ordonnées des traits horizontaux qui traversent la colonne d'abscisse x (séparations des lignes)."""
        from collections import Counter
        cand = [e for e in hedges if e["x0"] - 1 <= x <= e["x1"] + 1 and (e["x1"] - e["x0"]) > 5 and e["top"] > head_bottom - 1]
        if not cand:
            return []
        mode = Counter((round(e["x0"]), round(e["x1"])) for e in cand).most_common(1)[0][0]
        full = [e for e in cand if e["x0"] <= mode[0] + 1.5 and e["x1"] >= mode[1] - 1.5]
        return _dedupe([e["top"] for e in full])

    plan_edges = row_edges(plan_x)
    arr_edges = row_edges(cols["arr"])

    def interval(edges, y, default_lo, default_hi):
        """Traits juste au-dessus et juste au-dessous de y (bornes de la cellule qui contient y)."""
        lo = max([e for e in edges if e <= y], default=None)
        hi = min([e for e in edges if e > y], default=None)
        return (default_lo if lo is None else lo), (default_hi if hi is None else hi)

    # bandes des lignes : à mi-chemin entre deux numéros de plan consécutifs (le texte des cellules est centré sur
    # la ligne du numéro). Les traits horizontaux ne suffisent pas : certains devis dessinent chaque cellule et
    # chaque ligne de texte avec des rectangles, ce qui coupe les cellules de plusieurs lignes.
    cys = [p["cy"] for p in plans]
    mids = [(a + b) / 2 for a, b in zip(cys, cys[1:])]
    rows = []
    for pi, p in enumerate(plans):
        lo_e, hi_e = interval(plan_edges, p["cy"], head_bottom + 1, p["bottom"] + 3)
        lo_m = mids[pi - 1] if pi > 0 else min(lo_e, head_bottom + 1)
        hi_m = mids[pi] if pi < len(mids) else max(hi_e, p["cy"] + (p["cy"] - lo_m))
        # les traits délimitent la ligne s'ils l'encadrent vraiment ; s'ils ne laissent qu'une bande étroite autour
        # du numéro (rectangles par ligne de texte), on prend la bande à mi-chemin
        if (hi_e - lo_e) >= 0.6 * (hi_m - lo_m):
            lo, hi = lo_e, hi_e
        else:
            lo, hi = lo_m, hi_m
        # 4) colonnes de la ligne : traits verticaux qui la traversent entièrement ; sinon en-tête le plus proche
        xs = _dedupe([e["x0"] for e in vedges if e["top"] <= lo + 2 and e["bottom"] >= hi - 2], tol=8)
        if len(xs) >= 3:
            def col_of(x):
                return bisect_right(xs, x)
        else:
            def col_of(x):
                return min(cols, key=lambda k: abs(cols[k] - x))
        idx = {k: col_of(v) for k, v in cols.items()}
        band = [w for w in words if lo - 0.5 <= w["cy"] <= hi + 0.5 and w["bottom"] >= head_bottom]
        txt = {"rue": [], "de": [], "a": []}
        vtm = False
        gbr = None
        typ = None
        # mots de la ligne, dans l'ordre de lecture : chaque mot est soit le type d'intervention (chiffre),
        # soit un VTM requis, soit la limite de GBR (nombre), soit du texte de la rue / De / À
        for w in sorted(band, key=lambda w: (round(w["top"]), w["x0"])):
            t = w["text"]
            if type_x is not None and re.fullmatch(r"\d", t):
                same = (col_of(w["cx"]) == col_of(type_x)) if len(xs) >= 3 else abs(w["cx"] - type_x) < 20
                if same:
                    typ = int(t)
                    continue
            if t in ("OUI", "Requis", "REQUIS"):     # VTM : « OUI » (532804, 532904) ou « Requis » (530805)
                if right_heads:
                    nearest = min(right_heads, key=lambda h: abs(h["cx"] - w["cx"]))
                    if nearest["text"] == "VTM":
                        vtm = True
                continue
            if gbr_x is not None and abs(w["cx"] - gbr_x) < 30:
                m = re.fullmatch(r"(\d+(?:[.,]\d+)?)\s*%?", t)
                if m:
                    gbr = float(m.group(1).replace(",", "."))
                    continue
            c = col_of(w["cx"]) if len(xs) >= 3 else min(cols, key=lambda k: abs(cols[k] - w["cx"]))
            for k in txt:
                if (idx[k] == c) if len(xs) >= 3 else (k == c):
                    txt[k].append(t)
        # arrondissement : cellule souvent fusionnée sur plusieurs lignes, d'où des bornes propres à sa colonne
        alo, ahi = interval(arr_edges, p["cy"], lo, hi)
        arr = " ".join(w["text"] for w in sorted(words, key=lambda w: (round(w["top"]), w["x0"]))
                       if alo - 0.5 <= w["cy"] <= ahi + 0.5 and w["bottom"] >= head_bottom and col_of(w["cx"]) == idx["arr"]
                       if len(xs) >= 3) if len(xs) >= 3 else ""
        def _j(parts):
            """Recolle les mots coupés en fin de ligne de cellule (« Jeanne- Mance » -> « Jeanne-Mance »)."""
            return re.sub(r"-\s+(?=\S)", "-", " ".join(parts))

        rows.append({"plan": p["text"], "arr": arr, "rue": _j(txt["rue"]), "de": _j(txt["de"]),
                     "a": _j(txt["a"]), "vtm": vtm, "limite_gbr": gbr, "type": typ})
    # arrondissement écrit une seule fois dans une cellule fusionnée qui couvre toute la page : si aucune ligne
    # n'en a reçu, chacune prend l'arrondissement écrit le plus près d'elle dans la colonne ARR.
    if rows and all(not r["arr"] for r in rows):
        aw = [w for w in words if w["bottom"] >= head_bottom and abs(w["cx"] - cols["arr"]) < 25
              and re.fullmatch(r"[A-ZÉÈ]{2,5}", w["text"])]
        if aw:
            for r, p in zip(rows, plans):
                if not r["arr"]:
                    r["arr"] = min(aw, key=lambda w: abs(w["cy"] - p["cy"]))["text"]
    # cellules fusionnées : une ligne sans arrondissement prend celui de la ligne précédente, puis de la suivante
    last = ""
    for r in rows:
        if r["arr"]:
            last = r["arr"]
        elif last:
            r["arr"] = last
    nxt = ""
    for r in reversed(rows):
        if r["arr"]:
            nxt = r["arr"]
        elif nxt:
            r["arr"] = nxt
    return rows


def dtsi_rows(pdf_bytes):
    """Lit les annexes « Liste des rues » du DTSI-V sans IA : une ligne par numéro de plan, avec l'annexe d'origine
    et le programme de travaux (PCPR, PCPR+...).
    Renvoie {"rows": [...], "n_pages", "programmes": programmes du devis, "types": {type d'intervention: programme}}."""
    import pdfplumber
    out = []
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "dtsi.pdf")
        with open(src, "wb") as f:
            f.write(pdf_bytes)
        # texte brut de tout le devis (pdftotext est rapide et peu gourmand, même sur 100+ pages) ;
        # le caractère \f sépare les pages
        txt = subprocess.run(["pdftotext", src, "-"], capture_output=True, timeout=240).stdout.decode("utf-8", "ignore")
        pages_txt = txt.split("\f")
        progs = programmes(txt)
        # annexes à lire : celles dont le titre annonce une liste de rues (« V1 – Liste des rues (PCPR) »)
        street_annexes = set(progs["annexes"]) or {"V1", "V2"}
        # pages de ces annexes qui contiennent des numéros de plan (l'en-tête « Annexe Vn » change l'annexe courante)
        current, found = None, []
        for i, t in enumerate(pages_txt):
            m = re.search(r"Annexe\s+V\s*(\d)", t)
            if m:
                current = "V" + m.group(1)
            if current in street_annexes and re.search(r"PL-VO-\d+", t):
                found.append((i + 1, current))
        # lecture fine (mots + traits) de ces pages seulement, avec pdfplumber
        with pdfplumber.open(src) as pdf:
            for pno, annex in found[:12]:
                for r in parse_annex_page(pdf.pages[pno - 1]):
                    r["annex"] = annex
                    r["page"] = pno
                    # programme : d'après le type d'intervention de la ligne, sinon d'après le titre de l'annexe
                    r["programme"] = (progs["types"].get(r.get("type")) or progs["annexes"].get(annex) or "PCPR")
                    out.append(r)
    names = []
    for p in list(progs["types"].values()) + list(progs["annexes"].values()):
        if p not in names:
            names.append(p)
    return {"rows": out, "n_pages": len(pages_txt) - 1, "programmes": names, "types": progs["types"]}


def _prog_name(base, plus):
    """« PCPR » + « + » éventuel -> « PCPR+ »."""
    return base.upper() + ("+" if plus else "")


def programmes(txt):
    """Programmes de travaux du DTSI-V : par type d'intervention (art. 7.1 « Intervention de type N PCPR+ »)
    et par annexe (« V1 – Liste des rues (PCPR) », « V2 – Tableau PCPR + »)."""
    types, annexes = {}, {}
    for m in re.finditer(r"Intervention\s+de\s+type\s+(\d+)\s*[:\-–]?\s*(PRCPR|PCPR)\s*(\+)?", txt, re.I):
        types.setdefault(int(m.group(1)), _prog_name(m.group(2), m.group(3)))
    for m in re.finditer(r"\bV\s*(\d)\s*[–\-]\s*(?:Tableau|Liste\s+des\s+rues)\s*\(?\s*(PRCPR|PCPR)\s*(\+)?", txt, re.I):
        annexes.setdefault("V" + m.group(1), _prog_name(m.group(2), m.group(3)))
    return {"types": types, "annexes": annexes}
