from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from typing import Optional
import tempfile, os, uuid
from parser606 import parse_606
from excel_builder import build_excel

app = FastAPI(
    title="DGII 606 Parser API",
    description="Parsea archivos TXT del Formato 606 de la DGII (República Dominicana) y genera reportes Excel.",
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

EXPORT_DIR = tempfile.mkdtemp()


@app.get("/", tags=["Info"])
def root():
    return {
        "api": "DGII 606 Parser",
        "version": "1.0.0",
        "endpoints": {
            "POST /parse": "Parsea el TXT y devuelve JSON con todas las facturas",
            "POST /excel": "Parsea el TXT y devuelve un archivo .xlsx",
            "POST /excel?rnc_suplidor=XXXXXXX": "Igual pero filtrado por RNC de suplidor (resalta en amarillo)",
        },
    }


@app.post("/parse", tags=["Parseo"])
async def parse_file(
    file: UploadFile = File(..., description="Archivo TXT del Formato 606 descargado de la DGII"),
    rnc_suplidor: Optional[str] = Form(None, description="RNC del suplidor para filtrar (opcional)"),
):
    """
    Lee el archivo TXT de la DGII, detecta el tipo de formulario y devuelve las facturas en JSON.
    Si se pasa `rnc_suplidor`, devuelve solo las facturas de ese suplidor.
    """
    content = (await file.read()).decode("utf-8", errors="ignore")
    try:
        result = parse_606(content, rnc_suplidor=rnc_suplidor)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    return JSONResponse(content=result)


@app.post("/excel", tags=["Excel"])
async def excel_file(
    file: UploadFile = File(..., description="Archivo TXT del Formato 606 descargado de la DGII"),
    rnc_suplidor: Optional[str] = Form(None, description="RNC del suplidor para filtrar y resaltar (opcional)"),
):
    """
    Lee el archivo TXT de la DGII y devuelve un archivo Excel (.xlsx) listo para descargar.
    Si se pasa `rnc_suplidor`, las filas de ese suplidor quedan resaltadas en amarillo.
    """
    content = (await file.read()).decode("utf-8", errors="ignore")
    try:
        result = parse_606(content, rnc_suplidor=rnc_suplidor)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))

    filename = f"606_{result['periodo']}_{uuid.uuid4().hex[:8]}.xlsx"
    filepath = os.path.join(EXPORT_DIR, filename)
    build_excel(result, filepath, highlight_rnc=rnc_suplidor)

    return FileResponse(
        path=filepath,
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
