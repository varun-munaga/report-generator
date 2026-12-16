"""
Avani Engineering Consultancy Pvt. Ltd. — Complete Raw-Inputs-to-1-Reports Server
Run: python.exe -m uvicorn app:app --host 127.0.0.1 --port 8000
"""
import os
import re
import shutil
import tempfile
import threading
import uuid
from typing import Any, Dict, List

import uvicorn
from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, HTMLResponse
from starlette.datastructures import UploadFile

from pipeline import BASE_DIR, FILES_DIR, OUTPUTS_ROOT, run_pipeline

app = FastAPI(title="Avani Geotechnical Report Automation")
INDEX_HTML = os.path.join(BASE_DIR, "templates", "index.html")
JOBS: Dict[str, Dict[str, Any]] = {}
JOBS_LOCK = threading.Lock()

BH_SLOT_TAGS = {
    "rig_photos": "SP",
    "spt_photos": "SPT",
    "uds_photos": "UDS",
    "cbp_photo": "CBP",
    "log_sheets": "BL",
    "calc_photo": "CALC",
    "lab_photos": "LSP",
}

PROJECT_SLOT_TAGS = {
    "lab_xls_files": "LD",
    "coord_files": "COORD",
    "drawing_files": "PLAN",
    "geology_files": "GEO",
    "graph_files": "GRAPH",
    "other_files": "REF",
}


def _safe_filename(raw_name: str) -> str:
    base = os.path.basename(raw_name or "file")
    return re.sub(r'[<>:"/\\|?*]+', "_", base).strip() or "file"


def _unique_dest(directory: str, filename: str) -> str:
    dest = os.path.join(directory, filename)
    if not os.path.exists(dest):
        return dest
    stem, ext = os.path.splitext(filename)
    idx = 2
    while True:
        cand = os.path.join(directory, f"{stem}_{idx}{ext}")
        if not os.path.exists(cand):
            return cand
        idx += 1


def _tag_for_field(field_name: str) -> str:
    """Map form field names (`rig_photos_1`, `lab_xls_files`, etc.) to pipeline slot prefixes."""
    if field_name in PROJECT_SLOT_TAGS:
        return f"{PROJECT_SLOT_TAGS[field_name]}__"
    m = re.match(r"^([a-z_]+)_(\d+)$", field_name)
    if m:
        slot, bh_idx = m.group(1), m.group(2)
        if slot in BH_SLOT_TAGS:
            return f"BH-{bh_idx}__{BH_SLOT_TAGS[slot]}__"
    # Support older un-underscored names (`rig_photos1`, etc.)
    m2 = re.match(r"^([a-z_]+?)(\d+)$", field_name)
    if m2:
        slot, bh_idx = m2.group(1).rstrip("_"), m2.group(2)
        if slot in BH_SLOT_TAGS:
            return f"BH-{bh_idx}__{BH_SLOT_TAGS[slot]}__"
    return ""


@app.get("/", response_class=HTMLResponse)
def index():
    with open(INDEX_HTML, "r", encoding="utf-8") as f:
        return HTMLResponse(content=f.read())


@app.get("/api/raw-status")
def raw_status():
    """Check which raw input folders exist under files/."""
    folders = ["2-LD", "3-Client Data", "4-Site Data", "5-LSP", "6- Geology", "7-Location Plan"]
    counts = {}
    for folder in folders:
        p = os.path.join(FILES_DIR, folder)
        cnt = 0
        if os.path.isdir(p):
            for _, _, fns in os.walk(p):
                cnt += sum(1 for fn in fns if not fn.startswith("~$"))
        counts[folder] = cnt
    return {"folders": counts}


@app.post("/api/generate")
async def generate(request: Request):
    form = await request.form()

    def _txt(key: str, default: str = "") -> str:
        val = form.get(key, default)
        return val.strip() if isinstance(val, str) else default

    project_name = _txt("project_name")
    site_name = _txt("site_name")
    project_code = _txt("project_code") or "101-GI"
    client_name = _txt("client_name")
    client_address = _txt("client_address")
    site_location = _txt("site_location")
    report_month_year = _txt("report_month_year")
    structure_type = _txt("structure_type")
    geology_topo = _txt("geology_topo")
    geology_notes = _txt("geology_notes")
    use_workspace_raw_folders = _txt("use_workspace_raw_folders", "false").lower() in ("true", "1", "yes", "on")
    use_vision_ocr = _txt("use_vision_ocr", "false").lower() in ("true", "1", "yes", "on")

    try:
        num_boreholes = max(1, min(30, int(_txt("num_boreholes", "1") or "1")))
    except ValueError:
        num_boreholes = 1

    if not project_name:
        raise HTTPException(status_code=400, detail="Project Name is required.")

    upload_tmp = tempfile.mkdtemp(prefix="avani_uploads_")
    uploaded_paths: List[str] = []
    try:
        for field_name, value in form.multi_items():
            if not isinstance(value, UploadFile) or not value.filename:
                continue
            prefix = _tag_for_field(field_name)
            safe_name = _safe_filename(value.filename)
            dest = _unique_dest(upload_tmp, f"{prefix}{safe_name}")
            with open(dest, "wb") as out:
                shutil.copyfileobj(value.file, out)
            uploaded_paths.append(dest)
    except Exception as exc:
        shutil.rmtree(upload_tmp, ignore_errors=True)
        raise HTTPException(status_code=500, detail=f"Failed reading uploads: {exc}")

    if not use_workspace_raw_folders and not uploaded_paths:
        shutil.rmtree(upload_tmp, ignore_errors=True)
        raise HTTPException(
            status_code=400,
            detail="Please upload borehole / lab files, or tick 'Include workspace files/ folder' for sample testing.",
        )

    job_id = uuid.uuid4().hex[:12]
    with JOBS_LOCK:
        JOBS[job_id] = {
            "job_id": job_id,
            "status": "running",
            "stage": "init",
            "progress_pct": 1,
            "message": f"Queued {len(uploaded_paths)} upload(s) across {num_boreholes} borehole(s)...",
            "result": None,
            "error": None,
        }

    def _on_progress(stage: str, cur: int, _tot: int, msg: str) -> None:
        with JOBS_LOCK:
            if job_id in JOBS:
                JOBS[job_id]["stage"] = stage
                JOBS[job_id]["progress_pct"] = cur
                JOBS[job_id]["message"] = msg

    def _worker() -> None:
        try:
            res = run_pipeline(
                project_name=project_name,
                site_name=site_name,
                project_code=project_code,
                client_name=client_name,
                client_address=client_address,
                site_location=site_location,
                report_month_year=report_month_year,
                structure_type=structure_type,
                geology_topo_override=geology_topo,
                geology_notes_override=geology_notes,
                num_boreholes=num_boreholes,
                use_workspace_raw_folders=use_workspace_raw_folders,
                use_vision_ocr=use_vision_ocr,
                uploaded_paths=uploaded_paths,
                progress_cb=_on_progress,
            )
            with JOBS_LOCK:
                JOBS[job_id].update({
                    "status": "done",
                    "stage": "complete",
                    "progress_pct": 100,
                    "message": "All report deliverables generated successfully.",
                    "result": res,
                })
        except Exception as exc:
            with JOBS_LOCK:
                JOBS[job_id].update({
                    "status": "error",
                    "stage": "error",
                    "message": str(exc),
                    "error": str(exc),
                })
        finally:
            shutil.rmtree(upload_tmp, ignore_errors=True)

    threading.Thread(target=_worker, daemon=True).start()
    return {"status": "started", "job_id": job_id, "uploaded_count": len(uploaded_paths)}


@app.get("/api/jobs/{job_id}")
def job_status(job_id: str):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job:
            raise HTTPException(status_code=404, detail="Job not found.")
        return dict(job)


@app.get("/download/{slug}/{filename}")
def download_output(slug: str, filename: str):
    fpath = os.path.join(OUTPUTS_ROOT, os.path.basename(slug), os.path.basename(filename))
    if not os.path.isfile(fpath):
        raise HTTPException(status_code=404, detail="Output file not found.")
    return FileResponse(fpath, filename=os.path.basename(filename))


if __name__ == "__main__":
    uvicorn.run(app, host="127.0.0.1", port=8000, log_level="info")
