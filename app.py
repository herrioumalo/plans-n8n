"""Service web « plans » : lecture et annotation des plans de construction municipaux, DTSI-V, classeur BILAN.

Rôle : tout le traitement des plans PDF (lecture, annotation, DTSI-V, classeur Excel) est fait ici, en Python.
Depuis décembre 2026, le service se suffit à lui-même : la page web (web.py) reçoit les plans et le DTSI-V,
pipeline.py enchaîne les étapes (autrefois orchestrées par n8n) et la page propose le téléchargement des résultats.
Les routes ci-dessous, protégées par clé, restent disponibles pour un usage externe (ancien workflow n8n, scripts).

Routes (toutes en POST, sauf /health) :
- GET  /health   : réveil et vérification du service (sans clé). Render endort le service gratuit
                   après 15 min d'inactivité ; n8n appelle /health avant chaque étape pour le réveiller.
- POST /tiles    : reçoit un plan PDF ; renvoie tout ce qu'il faut pour le lire (voir core.make_tiles) :
                   étiquettes lues dans le texte du PDF, ou tuiles d'image à faire lire par Gemini,
                   image et contenu de l'encadré TECHNIQUE, numéro de plan, etc.
- POST /annotate : reçoit le plan PDF + la liste des services détectés ; renvoie le PDF annoté
                   (cercles de couleur + légende) et le décompte par type (voir core.annotate).
- POST /dtsi     : reçoit le devis DTSI-V ; renvoie les lignes des annexes « Liste des rues »
                   (arrondissement, rue, de, à, VTM, GBR, programme de travaux) (voir core.dtsi_rows).
- POST /xlsx     : reçoit les données de tous les plans d'un dossier ; renvoie le classeur Excel
                   « BILAN services » construit sur le modèle (voir xlsx_build.build_xlsx).

Sécurité : chaque route POST exige l'en-tête « X-API-Key », égal à la variable d'environnement
API_KEY définie dans Render. Dans n8n, cette clé est stockée dans l'identifiant « Header Auth account ».
"""
import json, os
from fastapi import FastAPI, File, Form, Header, HTTPException, UploadFile
from fastapi.responses import Response
import core          # lecture des plans, annotation, lecture du DTSI-V
import xlsx_build    # construction du classeur Excel
import web           # interface web de dépôt (page + suivi des traitements), voir web.py

app = FastAPI(title="Service plans")
web.install(app)     # GET / (page), /api/... (dépôt, suivi, téléchargement) : sans mot de passe
# Clé partagée avec n8n. Si elle est absente de l'environnement, toutes les routes protégées refusent l'accès.
API_KEY = os.environ.get("API_KEY", "")


def check(key):
    """Refuse la requête (HTTP 401) si l'en-tête X-API-Key ne correspond pas à la clé du service."""
    if not API_KEY or key != API_KEY:
        raise HTTPException(status_code=401, detail="clé API invalide")


@app.get("/health")
def health():
    """Réveil du service (Render gratuit) et vérification qu'il répond. Pas de clé exigée."""
    return {"ok": True}


@app.post("/tiles")
def tiles(file: UploadFile = File(...), x_api_key: str = Header(None)):
    """Prépare la lecture d'un plan PDF (étiquettes du texte ou tuiles pour Gemini, encadré TECHNIQUE...)."""
    check(x_api_key)
    return core.make_tiles(file.file.read())


@app.post("/annotate")
def annotate(file: UploadFile = File(...), detections: str = Form(...),
             diameter: float = Form(28), x_api_key: str = Header(None)):
    """Dessine les cercles d'annotation (diamètre en pt, 28 par défaut) et la légende sur le plan.
    « detections » est une liste JSON : [{id, code, x_px, y_px, conf, note, lx, ly}, ...]."""
    check(x_api_key)
    return core.annotate(file.file.read(), json.loads(detections), diameter=diameter)


@app.post("/dtsi")
def dtsi(file: UploadFile = File(...), x_api_key: str = Header(None)):
    """Lit les annexes « Liste des rues » du devis DTSI-V et renvoie une ligne par plan."""
    check(x_api_key)
    return core.dtsi_rows(file.file.read())


@app.post("/xlsx")
def xlsx(data: str = Form(...), x_api_key: str = Header(None)):
    """Construit le classeur « BILAN services » à partir des données JSON de tous les plans du dossier."""
    check(x_api_key)
    content = xlsx_build.build_xlsx(json.loads(data))
    return Response(content=content,
                    media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
