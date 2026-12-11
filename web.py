"""Interface web : page de dépôt des plans et du DTSI-V, suivi du traitement, téléchargement des résultats.

Routes (sans mot de passe) :
  GET  /                           page web (static/index.html)
  GET  /api/info                   état du service : clé Gemini présente, travaux en attente
  POST /api/jobs                   dépôt : champ « project », fichiers « plans » (plusieurs), fichiers « dtsi » (plusieurs)
  GET  /api/jobs/{id}              avancement du travail (interrogé toutes les 2 s par la page)
  GET  /api/jobs/{id}/download     archive .zip : plans annotés + classeur BILAN
  POST /api/jobs/{id}/cancel       annulation (immédiate si en attente, sinon à la prochaine étape)

Les routes /tiles, /annotate, /dtsi et /xlsx (app.py), protégées par clé, restent disponibles.
"""
import os

from starlette.concurrency import run_in_threadpool
from starlette.responses import FileResponse, HTMLResponse, JSONResponse

import pipeline

STATIC = os.path.join(os.path.dirname(os.path.abspath(__file__)), "static")


async def index(request):
    with open(os.path.join(STATIC, "index.html"), encoding="utf-8") as f:
        return HTMLResponse(f.read(), headers={"Cache-Control": "no-store"})


async def info(request):
    return JSONResponse({"gemini": pipeline.GEMINI.available, "model": pipeline.GEMINI.model,
                         "queue": len(pipeline._pending),
                         "max_dtsi_mb": pipeline.MAX_DTSI_BYTES // (1024 * 1024)})


async def create_job(request):
    async with request.form(max_files=2000, max_fields=50) as form:
        plans = [f for f in form.getlist("plans") if getattr(f, "filename", None)]
        dtsi = [f for f in form.getlist("dtsi") if getattr(f, "filename", None)]
        if not plans:
            return JSONResponse({"error": "Aucun plan PDF reçu."}, status_code=400)
        job = pipeline.Job(str(form.get("project") or ""))
        try:
            for f in plans:
                await run_in_threadpool(job.add_plan, f.filename, f.file)
            for f in dtsi:
                await run_in_threadpool(job.add_dtsi, f.filename, f.file)
        except OSError as e:
            return JSONResponse({"error": f"Enregistrement des fichiers impossible : {e}"}, status_code=500)
    pipeline.submit(job)
    return JSONResponse(job.to_dict())


def _job(request):
    return pipeline.JOBS.get(request.path_params["job_id"])


async def job_status(request):
    job = _job(request)
    if job is None:
        return JSONResponse({"error": "Traitement introuvable : le service a peut-être redémarré "
                                      "(mise en veille ou mise à jour). Déposez de nouveau les fichiers."},
                            status_code=404)
    return JSONResponse(job.to_dict(), headers={"Cache-Control": "no-store"})


async def job_cancel(request):
    job = _job(request)
    if job is None:
        return JSONResponse({"error": "Traitement introuvable."}, status_code=404)
    if job.status in ("en attente", "en cours"):
        job.cancel()
    return JSONResponse(job.to_dict())


async def job_download(request):
    job = _job(request)
    path = job.result_path() if job else None
    if not path:
        return JSONResponse({"error": "Résultats non disponibles."}, status_code=404)
    return FileResponse(path, media_type="application/zip", filename=job.zip_name)


ROUTES = [
    ("/", index, ["GET"]),
    ("/api/info", info, ["GET"]),
    ("/api/jobs", create_job, ["POST"]),
    ("/api/jobs/{job_id}", job_status, ["GET"]),
    ("/api/jobs/{job_id}/download", job_download, ["GET"]),
    ("/api/jobs/{job_id}/cancel", job_cancel, ["POST"]),
]


def install(app):
    """Ajoute les routes de l'interface à l'application (FastAPI ou Starlette)."""
    for path, endpoint, methods in ROUTES:
        app.add_route(path, endpoint, methods=methods, include_in_schema=False)
