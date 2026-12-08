from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import StreamingResponse, JSONResponse
from io import BytesIO
from pathlib import Path
import tempfile, os, logging
from .processor import run_integration

app = FastAPI(title="Loco Health Integration")
MAX_FILE = 4 * 1024 * 1024

@app.get("/api/health")
def health():
    return {"ok": True, "service": "Loco Health Integration"}

@app.post("/api/integrate")
async def integrate(health_file: UploadFile = File(...), combined_file: UploadFile = File(...)):
    if not health_file.filename.lower().endswith('.xlsx') or not combined_file.filename.lower().endswith('.xlsx'):
        raise HTTPException(400, "Please upload two .xlsx files.")
    h = await health_file.read(); c = await combined_file.read()
    if not h or not c: raise HTTPException(400, "Both workbooks are required.")
    if len(h) > MAX_FILE or len(c) > MAX_FILE:
        raise HTTPException(413, "Each workbook must be smaller than 4 MB.")
    logs=[]
    try:
        with tempfile.TemporaryDirectory() as td:
            hp=Path(td)/'health.xlsx'; cp=Path(td)/'combined.xlsx'; op=Path(td)/'Loco_Health_Integrated.xlsx'
            hp.write_bytes(h); cp.write_bytes(c)
            run_integration(str(hp), str(cp), str(op), logs.append)
            out=op.read_bytes()
        headers={"Content-Disposition":"attachment; filename=\"Loco_Health_Integrated.xlsx\"", "X-Integration-Log": " | ".join(logs)[:7000]}
        return StreamingResponse(BytesIO(out), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers=headers)
    except Exception as e:
        logging.exception("Integration failed")
        return JSONResponse(status_code=500, content={"error":str(e),"log":logs})
