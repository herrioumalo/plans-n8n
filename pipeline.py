"""Traitement complet d'un lot de plans, sans n8n.

Ce module reprend, en Python, ce que faisaient les deux workflows n8n :
  - pour chaque plan PDF : lecture (texte du PDF, sinon Gemini), annotation, décompte ;
  - lecture des annexes du DTSI-V ;
  - préparation des données du classeur (correspondance plan / annexe, fusion des feuillets F1, F2...) ;
  - construction du classeur BILAN et d'une archive .zip (plans annotés + classeur).

Il est utilisé par l'interface web (web.py) : chaque dépôt de fichiers devient un « travail » exécuté
en arrière-plan, un seul à la fois (la mémoire de l'instance Render gratuite est limitée à 512 Mo).

Gemini n'est appelé que pour les plans sans texte (ancien format) et quand le texte de l'encadré TECHNIQUE
ne suffit pas. La clé est lue dans la variable d'environnement GEMINI_API_KEY (réglée dans Render).
"""
import base64
import datetime as dt
import gc
import json
import os
import queue
import re
import shutil
import threading
import time
import traceback
import urllib.error
import urllib.request
import uuid
import zipfile

import core
import xlsx_build

# ---------------------------------------------------------------- réglages
GEMINI_KEY = os.environ.get("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.5-flash-lite").strip()
GEMINI_URL = "https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
GEMINI_MIN_INTERVAL = 60.0 / 14 + 0.3   # plafond garanti : jamais plus de 14 requêtes par minute
GEMINI_WAITS = [5, 5, 30, 60]           # attentes avant chaque nouvel essai (erreur 429 / 5xx / réseau)
MAX_DTSI_BYTES = 80 * 1024 * 1024       # au-delà, un fichier DTSI-V n'est pas lu (parties « fiches de carottes »)
JOBS_DIR = os.environ.get("JOBS_DIR", "/tmp/plans-jobs")
JOB_TTL_S = 6 * 3600                    # les travaux (et leurs fichiers) sont effacés après 6 heures

# ---------------------------------------------------------------- consignes données à Gemini (reprises de n8n)
TILE_PROMPT = (
    "Tu lis une portion d'un plan de construction municipal (Québec, en français). "
    "Sur ce plan, des étiquettes désignent les services municipaux à ajuster, remplacer ou contourner. "
    "Chaque étiquette est composée d'un identifiant d'élément (lettres + numéro : P01, R04, CV03, BV07, BG01...) suivi d'un code d'action, "
    "par exemple « R04 / CTR », « P01 / CGR », « BV03 / AJ », « BV09 / BCR », « BG01 / BCG ». "
    "Une étiquette « CONT. HQ » (ou « CONT. » suivi d'un type d'ouvrage) indique un ouvrage à contourner. "
    "Codes d'action possibles : AJ, CTR, CGR, BCR, BCG, CONT, PR, SCR, SPR, SPA, CRG, AR, RAU, REP, NS, ou tout autre code lu tel quel. "
    "Consigne : repère TOUTES les étiquettes de ce type visibles en entier dans l'image. Pour chacune renvoie : "
    "id = identifiant tel qu'imprimé (ex : R04 ; pour « CONT. HQ » mets id=HQ) ; "
    "code = code d'action seul, en majuscules, sans point (ex : CTR ; pour un contournement : CONT) ; "
    "label_box_2d = [ymin, xmin, ymax, xmax] normalisé de 0 à 1000 autour du TEXTE de l'étiquette (l'identifiant et le code, ex : « R04 / CTR »), le plus précis possible ; "
    "box_2d = [ymin, xmin, ymax, xmax] normalisé de 0 à 1000 autour du SYMBOLE du service sur le plan (cercle, carré ou pictogramme du regard, puisard ou vanne auquel l'étiquette se rattache), PAS autour du texte ; si le symbole est introuvable, encadre l'étiquette ; "
    "confidence = nombre de 0 à 1, honnête : mets moins de 0.8 si le texte est flou, si le code est ambigu ou si l'étiquette pourrait désigner un autre symbole voisin ; "
    "note = courte raison du doute, sinon chaîne vide. "
    "Ignore la légende, le cartouche, les tableaux, les cotes, les noms de rues et les étiquettes coupées par le bord de l'image. "
    "S'il n'y a aucune étiquette, renvoie []. Réponds uniquement en JSON.")
CART_PROMPT = (
    "Voici le cartouche (bloc-titre) d'un plan de construction municipal. Renvoie en JSON : plan_number = numéro du plan "
    "tel qu'imprimé (ex : PL-VO-026), street = nom de la rue principale concernée par les travaux, sans le mot rue "
    "(ex : Briand), title = titre des travaux, project_number = numéro de projet ou d'appel d'offres.")
TECH_PROMPT = (
    "Voici l'encadré « Technique(s) » d'un plan de construction municipal (Québec, en français). Il décrit les travaux de chaussée. Extrais : "
    "planage_mm = épaisseur du planage de l'enrobé existant en mm (ex : « PLANAGE DE L'ENROBÉ EXISTANT SUR UNE ÉPAISSEUR DE 80 mm » → 80), null s'il n'y a pas de planage ; "
    "preparation_sols = true si l'encadré parle de « PRÉPARATION DES SOLS » (enlèvement de l'enrobé existant et d'une partie de la fondation granulaire) au lieu d'un planage, sinon false ; "
    "pierre_mm = épaisseur de la nouvelle pierre concassée en mm (ex : « NOUVELLE PIERRE CONCASSÉE DE TYPE MG-20 DE 100 mm D'ÉPAISSEUR » → 100), null sinon ; "
    "layers = chaque couche d'enrobé mise en place, une entrée par couche : role = correction (« couche de correction »), base (« couche de base ») ou surface (« couche de surface » ou « couche unique ») ; "
    "mix = type d'enrobé suivi du grade de bitume, sans la classe granulaire et sans espace dans le grade, au format « ESG-10 PG64U-28T » ou « EC-10 PG64H-28 » "
    "(ex : « ESG-10, 3B, 2, PG 64H -28 » → ESG-10 PG64H-28 ; « EC-10, 2B, 2, PG 64U -28T » → EC-10 PG64U-28T) ; "
    "mm = épaisseur de la couche en mm ; gbr_pct = pourcentage de GBR indiqué pour cette couche (ex : 20), null si non mentionné. "
    "note = brève remarque si quelque chose est ambigu ou illisible, sinon chaîne vide. "
    "Ignore les autres lignes (balayage, nettoyage, émulsion, produit antiadhésif, réparation de défauts, travaux corrélatifs, notes importantes). "
    "Réponds uniquement en JSON.")
TILE_SCHEMA = {"type": "ARRAY", "items": {"type": "OBJECT", "properties": {
    "id": {"type": "STRING"}, "code": {"type": "STRING"},
    "label_box_2d": {"type": "ARRAY", "items": {"type": "INTEGER"}},
    "box_2d": {"type": "ARRAY", "items": {"type": "INTEGER"}},
    "confidence": {"type": "NUMBER"}, "note": {"type": "STRING"}},
    "required": ["id", "code", "box_2d", "confidence"]}}
CART_SCHEMA = {"type": "OBJECT", "properties": {
    "plan_number": {"type": "STRING"}, "street": {"type": "STRING"},
    "title": {"type": "STRING"}, "project_number": {"type": "STRING"}}, "required": ["plan_number", "street"]}
TECH_SCHEMA = {"type": "OBJECT", "properties": {
    "planage_mm": {"type": "INTEGER", "nullable": True}, "preparation_sols": {"type": "BOOLEAN"},
    "pierre_mm": {"type": "INTEGER", "nullable": True},
    "layers": {"type": "ARRAY", "items": {"type": "OBJECT", "properties": {
        "role": {"type": "STRING"}, "mix": {"type": "STRING"}, "mm": {"type": "INTEGER"},
        "gbr_pct": {"type": "NUMBER", "nullable": True}}, "required": ["role", "mix", "mm"]}},
    "note": {"type": "STRING"}}, "required": ["preparation_sols", "layers"]}


class Cancelled(Exception):
    """Traitement annulé depuis la page."""


# ---------------------------------------------------------------- Gemini
class Gemini:
    """Appels à l'API Gemini, espacés pour ne jamais dépasser 14 requêtes par minute (tous travaux confondus)."""

    def __init__(self, key=GEMINI_KEY, model=GEMINI_MODEL):
        self.key, self.model = key, model
        self._lock = threading.Lock()
        self._last = 0.0

    @property
    def available(self):
        return bool(self.key)

    def _post(self, body):
        req = urllib.request.Request(GEMINI_URL.format(model=self.model), data=json.dumps(body).encode("utf-8"),
                                     headers={"Content-Type": "application/json", "x-goog-api-key": self.key},
                                     method="POST")
        with urllib.request.urlopen(req, timeout=180) as r:
            return json.loads(r.read().decode("utf-8"))

    def ask(self, prompt, image_b64, mime, schema, stop=None):
        """Envoie une image et une consigne ; renvoie le texte JSON de la réponse. Lève une exception si tout échoue.
        stop : fonction appelée pendant les attentes ; elle lève une exception pour interrompre (annulation)."""
        def pause(seconds):
            end = time.time() + seconds
            while time.time() < end:
                if stop:
                    stop()
                time.sleep(min(1.0, max(0.0, end - time.time())))

        body = {"contents": [{"role": "user", "parts": [{"text": prompt},
                                                         {"inline_data": {"mime_type": mime, "data": image_b64}}]}],
                "generationConfig": {"temperature": 0, "responseMimeType": "application/json",
                                     "responseSchema": schema}}
        err = None
        for attempt in range(len(GEMINI_WAITS) + 1):
            with self._lock:                                   # espacement global des requêtes
                wait = self._last + GEMINI_MIN_INTERVAL - time.time()
                if wait > 0:
                    pause(wait)
                self._last = time.time()
            try:
                r = self._post(body)
                parts = (((r.get("candidates") or [{}])[0].get("content") or {}).get("parts")) or []
                txt = "".join(p.get("text", "") for p in parts)
                if not txt:
                    raise RuntimeError("réponse vide")
                return txt
            except urllib.error.HTTPError as e:
                err = f"HTTP {e.code}"
                if e.code not in (429, 500, 502, 503, 504):
                    break                                       # clé invalide, requête refusée : inutile d'insister
            except Exception as e:                              # réseau, délai dépassé, réponse illisible
                err = str(e)[:200]
            if attempt < len(GEMINI_WAITS):
                pause(GEMINI_WAITS[attempt])
        raise RuntimeError(f"Gemini : {err}")


def _json_part(txt, open_c, close_c):
    s, e = txt.find(open_c), txt.rfind(close_c)
    if s < 0 or e < s:
        raise ValueError("réponse sans JSON")
    return json.loads(txt[s:e + 1])


def _valid_box(b):
    return isinstance(b, list) and len(b) >= 4 and all(isinstance(v, (int, float)) for v in b[:4])


# ---------------------------------------------------------------- un plan
PLAN_RE = re.compile(r"PL-[A-Z]+-[0-9]+", re.I)
STREET_RE = re.compile(r"PL-[A-Z]+-\d+(?:-F\d+)?-\d{3}-(?:\d{8}-)?(.+)\.pdf$", re.I)


def _parse_technique_gemini(txt):
    """Réponse Gemini de l'encadré TECHNIQUE -> planage, couches, GBR, note (même règles que n8n)."""
    t = _json_part(txt, "{", "}")
    roles = ("correction", "base", "surface")
    layers, planage, gbr, note = [], [], None, ""
    for l in t.get("layers") or []:
        if l and isinstance(l.get("mm"), (int, float)) and l["mm"] > 0 and l.get("mix"):
            role = str(l.get("role", "")).lower()
            layers.append({"role": role if role in roles else "autre",
                           "mix": re.sub(r"\s+", " ", str(l["mix"]).upper()).strip(), "mm": round(l["mm"])})
            if isinstance(l.get("gbr_pct"), (int, float)):
                gbr = max(gbr or 0, l["gbr_pct"] / 100)
    if t.get("preparation_sols"):
        tot = (t.get("pierre_mm") or 0) + sum(l["mm"] for l in layers)
        if tot > 0:
            planage = [{"mm": tot, "demolition": True}]
        if not t.get("pierre_mm"):
            note += "préparation des sols : épaisseur de pierre non lue. "
    elif isinstance(t.get("planage_mm"), (int, float)) and t["planage_mm"] > 0:
        planage = [{"mm": round(t["planage_mm"])}]
    if t.get("note"):
        note += t["note"]
    return planage, layers, gbr, note


def process_plan(pdf_bytes, file_name, gemini, step=lambda msg: None, stop=None):
    """Lit et annote un plan. Renvoie (résumé du plan, octets du PDF annoté).
    Le résumé a la forme produite autrefois par le nœud n8n « Plan summary »."""
    step("lecture du plan")
    t = core.make_tiles(pdf_bytes)
    detections, problems = [], []
    plan, street = "", ""

    # 1) étiquettes lues dans le texte du PDF (plans au format récent)
    for d in t.get("text_detections") or []:
        detections.append({"id": d["id"], "code": d["code"], "x_px": d["x_px"], "y_px": d["y_px"],
                           "conf": d.get("conf", 1), "note": d.get("note", ""), "lx": d.get("lx"), "ly": d.get("ly")})
    source = "texte" if detections else ""

    # 2) plans sans texte : tuiles lues par Gemini
    tiles = t.get("tiles") or []
    if tiles and not gemini.available:
        problems.append({"tile": "-", "reason": "plan sans texte et clé Gemini absente : étiquettes non lues"})
    elif tiles:
        source = "gemini"
        for k, tile in enumerate(tiles, start=1):
            step(f"lecture Gemini {k}/{len(tiles)}")
            try:
                arr = _json_part(gemini.ask(TILE_PROMPT, tile["image_b64"], tile["mime"], TILE_SCHEMA, stop), "[", "]")
            except Cancelled:
                raise
            except Exception as e:
                problems.append({"tile": tile["name"], "reason": str(e)[:300]})
                continue
            for d in arr:
                b = d.get("box_2d")
                if not _valid_box(b):
                    problems.append({"tile": tile["name"], "reason": f"position illisible pour {d.get('id')}"})
                    continue
                if b[0] <= 5 or b[1] <= 5 or b[2] >= 995 or b[3] >= 995:    # étiquette coupée par le bord
                    continue
                det = {"id": d.get("id"), "code": d.get("code"),
                       "x_px": round(tile["x0"] + ((b[1] + b[3]) / 2000) * tile["w"]),
                       "y_px": round(tile["y0"] + ((b[0] + b[2]) / 2000) * tile["h"]),
                       "conf": d.get("confidence") if isinstance(d.get("confidence"), (int, float)) else 0.5,
                       "note": d.get("note") or ""}
                lb = d.get("label_box_2d")
                if _valid_box(lb):
                    det["lx"] = round(tile["x0"] + ((lb[1] + lb[3]) / 2000) * tile["w"])
                    det["ly"] = round(tile["y0"] + ((lb[0] + lb[2]) / 2000) * tile["h"])
                detections.append(det)
            tile["image_b64"] = ""                 # libère la mémoire au fur et à mesure
    cart = t.get("cartouche")
    if cart and gemini.available and not PLAN_RE.search(file_name):
        step("lecture du cartouche")
        try:
            c = _json_part(gemini.ask(CART_PROMPT, cart["image_b64"], cart["mime"], CART_SCHEMA, stop), "{", "}")
            plan, street = c.get("plan_number") or "", c.get("street") or ""
        except Cancelled:
            raise
        except Exception as e:
            problems.append({"tile": "cartouche", "reason": str(e)[:300]})
    if not tiles and not detections:
        problems.append({"tile": "-", "reason": "aucune zone de rue détectée et aucune étiquette lue dans le texte du plan"})

    # numéro de plan : nom du fichier, sinon cartouche lu dans le texte, sinon Gemini ; rue : nom du fichier
    fm = PLAN_RE.search(file_name)
    plan = (fm.group(0).upper() if fm else "") or str(t.get("plan_no") or "").upper() or plan or file_name
    if not street:
        sm = STREET_RE.search(file_name)
        street = sm.group(1).replace("_", " ").strip() if sm else ""

    # 3) encadré TECHNIQUE : texte du PDF, sinon Gemini sur l'image du cadre
    tech = t.get("technique") or {}
    parsed = tech.get("parsed") or {}
    if parsed.get("layers"):
        planage, layers, gbr, note = parsed.get("planage") or [], parsed["layers"], parsed.get("gbr"), ""
    else:
        planage, layers, gbr, note = [], [], None, ""
        if gemini.available and tech.get("image_b64"):
            step("lecture Gemini de l'encadré TECHNIQUE")
            try:
                planage, layers, gbr, note = _parse_technique_gemini(
                    gemini.ask(TECH_PROMPT, tech["image_b64"], tech.get("mime", "image/jpeg"), TECH_SCHEMA, stop))
            except Cancelled:
                raise
            except Exception as e:
                note = f"encadré TECHNIQUE non lu : {str(e)[:200]}"
        else:
            note = "encadré TECHNIQUE non lu dans le texte du plan et clé Gemini absente"
        src = tech.get("source", "cadre")
        if src != "cadre":
            note = (f"cadre TECHNIQUE non repéré sur les traits (secours : "
                    f"{'texte du PDF' if src == 'texte' else 'cadre fixe'}) : valeurs à contrôler. " + note)
    del t
    gc.collect()

    # 4) annotation
    step("annotation")
    a = core.annotate(pdf_bytes, detections, diameter=28)
    pdf_out = base64.b64decode(a["pdf_b64"])
    summary = {"fileName": file_name, "plan": plan, "street": street, "counts": a["counts"], "rows": a["rows"],
               "verify": a["verify"], "problems": problems, "planage": planage, "layers": layers, "gbr": gbr,
               "tech_note": note.strip(), "source": source}
    del a
    gc.collect()
    return summary, pdf_out


# ---------------------------------------------------------------- DTSI-V et classeur
def read_dtsi(paths, step=lambda msg: None):
    """Lit les annexes du DTSI-V. Plusieurs fichiers possibles (devis découpé en « 1 de 2 », « 2 de 2 ») :
    on essaie du plus léger au plus lourd et on garde le premier qui contient des lignes d'annexe.
    Renvoie (lignes normalisées, programmes, nom du fichier lu, remarques)."""
    notes = []
    for p in sorted(paths, key=os.path.getsize):
        name = os.path.basename(p)
        if os.path.getsize(p) > MAX_DTSI_BYTES:
            notes.append(f"{name} : fichier trop lourd, non lu (les annexes sont en général dans la partie la plus légère)")
            continue
        step(f"lecture de {name}")
        try:
            with open(p, "rb") as f:
                d = core.dtsi_rows(f.read())
        except Exception as e:
            notes.append(f"{name} : lecture impossible ({str(e)[:150]})")
            continue
        rows = []
        for r in d.get("rows") or []:
            m = re.search(r"(\d+)\s*$", str(r.get("plan") or ""))
            if not m:
                continue
            rows.append({"plan": int(m.group(1)), "annex": r.get("annex") or "",
                         "arr": str(r.get("arr") or "").upper().strip(),
                         "rue": re.sub(r"\s+", " ", str(r.get("rue") or "")).strip(),
                         "de": re.sub(r"\s+", " ", str(r.get("de") or "")).strip(),
                         "a": re.sub(r"\s+", " ", str(r.get("a") or "")).strip(),
                         "vtm": r.get("vtm") is True,
                         "limite_gbr": r.get("limite_gbr") if isinstance(r.get("limite_gbr"), (int, float)) else None,
                         "programme": str(r.get("programme") or "").strip()})
        if rows:
            return rows, d.get("programmes") or [], name, notes
        notes.append(f"{name} : aucune ligne d'annexe « Liste des rues » trouvée")
    return [], [], "", notes


def workbook_payload(results, failed, annex_rows, programmes, notes):
    """Données du classeur (reprise du nœud n8n « Build workbook data ») : une ligne par numéro de plan,
    complétée par l'annexe du DTSI-V ; les feuillets F1, F2... d'un même plan sont fusionnés."""
    by_plan = {}
    for r in annex_rows:
        by_plan.setdefault(r["plan"], r)
    rows = []
    for r in results:
        m = re.search(r"PL-[A-Z]+-(\d+)", r.get("fileName") or "", re.I) or re.search(r"(\d+)\s*$", str(r.get("plan") or ""))
        n = int(m.group(1)) if m else 0
        a = by_plan.get(n)
        gbr = r.get("gbr")
        if gbr is None and a and a.get("limite_gbr") is not None:
            gbr = a["limite_gbr"] / 100
        rows.append({"arr": a["arr"] if a else "", "plan": n, "street": a["rue"] if a else r.get("street"),
                     "from": a["de"] if a else "", "to": a["a"] if a else "", "annex": a["annex"] if a else "",
                     "programme": (a.get("programme") or "") if a else "", "vtm": a["vtm"] if a else False,
                     "gbr": gbr, "planage": list(r.get("planage") or []), "layers": list(r.get("layers") or []),
                     "tech_note": r.get("tech_note") or "", "counts": dict(r.get("counts") or {}),
                     "verify": list(r.get("verify") or []), "problems": list(r.get("problems") or []),
                     "fileName": r.get("fileName"), "annex_missing": bool(annex_rows) and not a})
    merged, order = {}, []
    for p in rows:
        key = p["plan"] or p["fileName"]
        if key not in merged:
            merged[key] = p
            order.append(key)
            continue
        t = merged[key]
        for k, v in p["counts"].items():
            t["counts"][k] = t["counts"].get(k, 0) + v
        t["verify"] += p["verify"]
        t["problems"] += p["problems"]
        for x in p["planage"]:
            if not any(y["mm"] == x["mm"] and bool(y.get("demolition")) == bool(x.get("demolition")) for y in t["planage"]):
                t["planage"].append(x)
        for x in p["layers"]:
            if not any(y["role"] == x["role"] and y["mix"] == x["mix"] and y["mm"] == x["mm"] for y in t["layers"]):
                t["layers"].append(x)
        if p["gbr"] is not None and (t["gbr"] is None or p["gbr"] > t["gbr"]):
            t["gbr"] = p["gbr"]
        if p["tech_note"] and p["tech_note"] not in t["tech_note"]:
            t["tech_note"] = (t["tech_note"] + " | " if t["tech_note"] else "") + p["tech_note"]
        t["fileName"] = f"{t['fileName']} + {p['fileName']}"
    return {"plans": [merged[k] for k in order], "programmes": programmes, "failed": failed, "notes": notes}


# ---------------------------------------------------------------- travaux (file d'attente)
def _safe_name(name):
    name = os.path.basename(name.replace("\\", "/")).strip() or "fichier.pdf"
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)


class Job:
    """Un dépôt de fichiers et son traitement. Tout l'état utile à la page est dans to_dict()."""

    def __init__(self, project):
        self.id = uuid.uuid4().hex[:12]
        self.project = (project or "").strip() or "Projet"
        self.created = time.time()
        self.dir = os.path.join(JOBS_DIR, self.id)
        self.in_dir = os.path.join(self.dir, "in")
        self.dtsi_dir = os.path.join(self.dir, "dtsi")
        os.makedirs(self.in_dir, exist_ok=True)
        os.makedirs(self.dtsi_dir, exist_ok=True)
        self.status = "en attente"          # en attente, en cours, terminé, erreur, annulé
        self.cancel_requested = False
        self.stage = ""
        self.plans = []                     # [{name, status, step, services, verify, source, message}]
        self.dtsi = {"files": [], "status": "", "read": "", "rows": 0, "programmes": []}
        self.notes = []
        self.zip_name = ""
        self.error = ""
        self.started = self.finished = None

    def add_plan(self, name, fileobj):
        name = _safe_name(name)
        base, ext = os.path.splitext(name)
        k = 2
        while any(p["name"] == name for p in self.plans):        # deux fichiers du même nom
            name = f"{base} ({k}){ext}"
            k += 1
        with open(os.path.join(self.in_dir, name), "wb") as f:
            shutil.copyfileobj(fileobj, f, 1024 * 1024)
        self.plans.append({"name": name, "status": "en attente", "step": "", "services": None,
                           "verify": None, "source": "", "message": ""})

    def add_dtsi(self, name, fileobj):
        name = _safe_name(name)
        with open(os.path.join(self.dtsi_dir, name), "wb") as f:
            shutil.copyfileobj(fileobj, f, 1024 * 1024)
        self.dtsi["files"].append(name)

    def to_dict(self):
        done = sum(1 for p in self.plans if p["status"] in ("terminé", "erreur"))
        return {"id": self.id, "project": self.project, "status": self.status, "stage": self.stage,
                "plans": self.plans, "dtsi": self.dtsi, "notes": self.notes, "error": self.error,
                "done": done, "total": len(self.plans), "zip": self.zip_name,
                "position": _queue_position(self.id),
                "elapsed": round((self.finished or time.time()) - self.started) if self.started else 0}

    def cancel(self):
        """Demande l'arrêt : effectif tout de suite si le travail attend, sinon à la prochaine étape du plan en cours
        (au plus quelques secondes, le temps de finir la lecture ou l'annotation commencée)."""
        self.cancel_requested = True
        if self.id in _pending:
            _pending.remove(self.id)
        if self.status == "en attente":
            self.status, self.stage, self.finished = "annulé", "Annulé", time.time()
            shutil.rmtree(self.dir, ignore_errors=True)

    def _check(self):
        if self.cancel_requested:
            raise Cancelled()

    # -- traitement
    def run(self, gemini):
        if self.status == "annulé":
            return
        self.status, self.started = "en cours", time.time()
        out_dir = os.path.join(self.dir, "out")
        os.makedirs(out_dir, exist_ok=True)
        results, failed = [], []
        try:
            for p in self.plans:
                self.stage = f"Plan {self.plans.index(p) + 1} sur {len(self.plans)}"
                p["status"] = "en cours"

                def step(msg, p=p):
                    self._check()
                    p["step"] = msg
                try:
                    with open(os.path.join(self.in_dir, p["name"]), "rb") as f:
                        data = f.read()
                    summary, pdf_out = process_plan(data, p["name"], gemini, step, self._check)
                    del data
                    base = re.sub(r"\.pdf$", "", p["name"], flags=re.I)
                    with open(os.path.join(out_dir, f"{base} - annoté.pdf"), "wb") as f:
                        f.write(pdf_out)
                    del pdf_out
                    results.append(summary)
                    p.update(status="terminé", step="", services=sum(summary["counts"].values()),
                             verify=len(summary["verify"]) + len(summary["problems"]) + (1 if summary["tech_note"] else 0),
                             source=summary["source"],
                             message="; ".join([x["reason"] for x in summary["problems"]]
                                               + ([summary["tech_note"]] if summary["tech_note"] else []))[:400])
                except Cancelled:
                    raise
                except Exception as e:
                    failed.append(p["name"])
                    p.update(status="erreur", step="", message=str(e)[:300])
                    traceback.print_exc()
                gc.collect()
                self._check()

            # DTSI-V
            self._check()
            annex_rows, programmes, notes = [], [], []
            if self.dtsi["files"]:
                self.stage = "Lecture du DTSI-V"
                self.dtsi["status"] = "en cours"
                paths = [os.path.join(self.dtsi_dir, n) for n in self.dtsi["files"]]
                annex_rows, programmes, read, dnotes = read_dtsi(paths)
                self.dtsi.update(status="terminé" if annex_rows else "erreur", read=read, rows=len(annex_rows),
                                 programmes=programmes)
                self.notes += dnotes
                if not annex_rows:
                    notes.append("Annexes DTSI-V : aucune ligne lue : arrondissement, De, À et VTM à compléter.")
            else:
                notes.append("DTSI-V non fourni : arrondissement, De, À et VTM à compléter.")
            self.notes += notes

            # classeur et archive
            self._check()
            self.stage = "Création du classeur"
            payload = workbook_payload(results, failed, annex_rows, programmes, notes)
            safe_project = re.sub(r'[<>:"/\\|?*]', "_", self.project)
            title = f"BILAN services - {safe_project} - {dt.date.today().isoformat()}.xlsx"
            with open(os.path.join(out_dir, title), "wb") as f:
                f.write(xlsx_build.build_xlsx(payload))
            self.stage = "Préparation du téléchargement"
            self.zip_name = f"RÉSULTATS - {safe_project}.zip"
            with zipfile.ZipFile(os.path.join(self.dir, "result.zip"), "w", zipfile.ZIP_DEFLATED) as z:
                for n in sorted(os.listdir(out_dir)):
                    z.write(os.path.join(out_dir, n), n)
            shutil.rmtree(self.in_dir, ignore_errors=True)          # place disque : les originaux ne servent plus
            self.status, self.stage = "terminé", "Terminé"
        except Cancelled:
            self.status, self.stage = "annulé", "Annulé"
            for p in self.plans:
                if p["status"] in ("en attente", "en cours"):
                    p.update(status="annulé", step="")
            shutil.rmtree(self.dir, ignore_errors=True)
        except Exception as e:
            traceback.print_exc()
            self.status, self.error = "erreur", str(e)[:500]
        finally:
            self.finished = time.time()

    def result_path(self):
        p = os.path.join(self.dir, "result.zip")
        return p if os.path.exists(p) else None


JOBS = {}
_queue = queue.Queue()
_pending = []                  # identifiants en attente, dans l'ordre
_worker = None
_worker_lock = threading.Lock()
GEMINI = Gemini()


def _queue_position(job_id):
    try:
        return _pending.index(job_id) + 1
    except ValueError:
        return 0


def _cleanup():
    now = time.time()
    for jid, j in list(JOBS.items()):
        if j.finished and now - j.finished > JOB_TTL_S:
            shutil.rmtree(j.dir, ignore_errors=True)
            JOBS.pop(jid, None)


def _work():
    while True:
        job = _queue.get()
        try:
            if job.id in _pending:
                _pending.remove(job.id)
            job.run(GEMINI)
        finally:
            _cleanup()
            _queue.task_done()


def submit(job):
    """Met le travail en file ; un seul travail est traité à la fois."""
    global _worker
    JOBS[job.id] = job
    _pending.append(job.id)
    with _worker_lock:
        if _worker is None or not _worker.is_alive():
            _worker = threading.Thread(target=_work, daemon=True, name="plans-worker")
            _worker.start()
    _queue.put(job)
    return job
