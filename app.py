"""XERFI PPT Rebranding — FastAPI server."""
import io
import os
import traceback
from urllib.parse import quote

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles

from pptx import Presentation
from pptx.exc import PackageNotFoundError

from rebrand.rebrander import rebrand_presentation
from rebrand.masterdeck import generate_masterdeck

MAX_SIZE_BYTES = 50 * 1024 * 1024  # 50 MB

PPTX_MIME = (
    "application/vnd.openxmlformats-officedocument.presentationml.presentation"
)

app = FastAPI(title="XERFI Rebranding Tool", version="1.0.0")

# Static files (frontend)
app.mount("/static", StaticFiles(directory="frontend"), name="static")


@app.get("/", include_in_schema=False)
async def index():
    return FileResponse("frontend/index.html")


@app.post("/rebrand")
async def rebrand_endpoint(file: UploadFile = File(...)):
    """
    Accept a .pptx upload, rebrand it with XERFI visual identity,
    and return the rebranded file.
    """
    if not file.filename or not file.filename.lower().endswith(".pptx"):
        raise HTTPException(status_code=400, detail="Le fichier doit être au format .pptx")

    content = await file.read()

    if len(content) > MAX_SIZE_BYTES:
        raise HTTPException(status_code=413, detail="Fichier trop volumineux (max 50 Mo)")

    try:
        prs = Presentation(io.BytesIO(content))
    except Exception:
        raise HTTPException(status_code=422, detail="Impossible de lire le fichier .pptx")

    try:
        rebranded = rebrand_presentation(prs)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=f"Erreur lors du rebranding : {e}")

    output = io.BytesIO()
    rebranded.save(output)
    output.seek(0)

    base_name = os.path.splitext(file.filename)[0]
    out_filename = f"{base_name}_xerfi.pptx"

    return StreamingResponse(
        output,
        media_type=PPTX_MIME,
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(out_filename)}"},
    )


@app.get("/masterdeck")
async def masterdeck_endpoint():
    """Generate and return a blank XERFI masterdeck (9 slide templates)."""
    try:
        prs = generate_masterdeck()
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erreur lors de la génération : {e}")

    output = io.BytesIO()
    prs.save(output)
    output.seek(0)

    return StreamingResponse(
        output,
        media_type=PPTX_MIME,
        headers={"Content-Disposition": 'attachment; filename="XERFI_Masterdeck.pptx"'},
    )


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="127.0.0.1", port=8000, reload=True)
