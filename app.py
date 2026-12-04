import json, os
from fastapi import FastAPI, File, Form, Header, HTTPException, UploadFile
from fastapi.responses import Response
import core
import xlsx_build

app = FastAPI(title="Service plans")
API_KEY = os.environ.get("API_KEY", "")


def check(key):
    if not API_KEY or key != API_KEY:
        raise HTTPException(status_code=401, detail="clé API invalide")


@app.get("/health")
def health():
    return {"ok": True}


@app.post("/tiles")
def tiles(file: UploadFile = File(...), x_api_key: str = Header(None)):
    check(x_api_key)
    return core.make_tiles(file.file.read())


@app.post("/annotate")
def annotate(file: UploadFile = File(...), detections: str = Form(...),
             diameter: float = Form(28), x_api_key: str = Header(None)):
    check(x_api_key)
    return core.annotate(file.file.read(), json.loads(detections), diameter=diameter)


@app.post("/dtsi")
def dtsi(file: UploadFile = File(...), x_api_key: str = Header(None)):
    check(x_api_key)
    return core.dtsi_pages(file.file.read())


@app.post("/xlsx")
def xlsx(data: str = Form(...), x_api_key: str = Header(None)):
    check(x_api_key)
    content = xlsx_build.build_xlsx(json.loads(data))
    return Response(content=content,
                    media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
