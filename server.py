"""
MASTER EXCEL TOOLS - Web & API Server
Serves static frontend and provides high-speed, zero-RAM Excel/GST Cleaning API endpoints.
Engineered for Render (512MB RAM Limit) with strict disk-streamed processing.
"""

import os
import sys
import re
import gc
import time
import uuid
import tempfile
import threading
from typing import Any, Optional, Dict, List
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, BackgroundTasks
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
import uvicorn

from cleaner_engine import clean_single_register_streaming
from sale_purchase_engine import build_sale_purchase_master_excel, get_financial_year

DIRECTORY = os.path.dirname(os.path.abspath(__file__))
PORT = int(os.environ.get("PORT", 8080))

app = FastAPI(
    title="MASTER EXCEL TOOLS",
    description="Enterprise Excel Merging & Zero-RAM GST Register Cleaning Engine",
    version="2.0.0"
)

# Enable CORS for cross-origin or local requests
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["*"]
)


@app.middleware("http")
async def add_no_cache_headers(request, call_next):
    """Prevent browsers from caching static HTML/JS/CSS assets to ensure zero stale versions."""
    response = await call_next(request)
    path = request.url.path
    if path == "/" or path.endswith((".html", ".js", ".css")):
        response.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
        response.headers["Pragma"] = "no-cache"
        response.headers["Expires"] = "0"
    return response


def safe_remove_file(filepath: str):
    """Background task to cleanup temporary files without crashing."""
    try:
        if filepath and os.path.exists(filepath):
            os.remove(filepath)
    except Exception as e:
        print(f"[CLEANUP WARNING] Could not remove {filepath}: {e}", file=sys.stderr)


@app.get("/api/health")
async def health_check():
    """Health check endpoint for Render / monitoring."""
    return {
        "status": "healthy",
        "service": "MASTER EXCEL TOOLS",
        "engine": "Zero-RAM Streaming Cleaner",
        "max_ram_limit": "512 MB Safe"
    }


@app.post("/api/clean-purge")
async def clean_purge_endpoint():
    """Immediately reclaims Python server memory via garbage collection."""
    import gc
    gc.collect()
    return {"status": "purged", "reclaimed": True}


def safe_header(val: Any, default: str = "") -> str:
    """Sanitize strings for HTTP headers (ASCII only, no newlines/returns)."""
    s = str(val if val is not None else default).strip().replace("\r", " ").replace("\n", " ")
    return s.encode("ascii", "replace").decode("ascii")


@app.post("/api/clean-register")
async def clean_register_endpoint(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    register_type: str = Form("sale_erp"),
    output_format: str = Form("csv"),
    clean_filename: Optional[str] = Form(None)
):
    """
    Zero-RAM Streaming Upload & Cleaning Endpoint:
    1. Streams chunked upload directly to disk (RAM < 1MB).
    2. Runs SAX + SQLite streaming cleaner (Peak RAM < 35MB).
    3. Returns cleaned file with clean human-readable name & full statistics.
    4. Auto-cleans temp files in background.
    """
    if not file.filename:
        raise HTTPException(status_code=400, detail="Missing filename in upload.")

    orig_ext = os.path.splitext(file.filename)[1].lower()
    if orig_ext not in (".xlsx", ".xlsm", ".csv"):
        raise HTTPException(status_code=400, detail=f"Unsupported format: {orig_ext}. Supported: .xlsx, .xlsm, .csv")

    temp_dir = tempfile.gettempdir()
    unique_id = uuid.uuid4().hex
    
    # Safe disk filename
    safe_input_name = re.sub(r'[^a-zA-Z0-9_.-]', '_', os.path.basename(file.filename or "input.xlsx"))
    input_path = os.path.join(temp_dir, f"in_{unique_id}_{safe_input_name}")

    target_ext = ".csv" if output_format.lower() == "csv" else ".xlsx"
    
    # Generate clean human-readable output filename
    if clean_filename and clean_filename.strip():
        base_clean = clean_filename.strip()
        if not base_clean.lower().endswith(target_ext):
            out_filename = f"{base_clean}{target_ext}"
        else:
            out_filename = base_clean
    else:
        clean_base = os.path.splitext(safe_input_name)[0]
        out_filename = f"Cleaned_{clean_base}{target_ext}"

    safe_out_name = re.sub(r'[^a-zA-Z0-9_.-]', '_', out_filename)
    output_path = os.path.join(temp_dir, f"out_{unique_id}_{safe_out_name}")

    try:
        # Step 1: High-Speed Chunked File Upload (1 MB chunks)
        with open(input_path, "wb") as f_out:
            while True:
                chunk = await file.read(1048576)
                if not chunk:
                    break
                f_out.write(chunk)

        # Step 2: Stream Clean File
        stats = clean_single_register_streaming(
            input_filepath=input_path,
            output_filepath=output_path,
            register_type=register_type,
            output_format=output_format
        )

        # Step 3: Schedule background file cleanup & Python memory reclamation
        background_tasks.add_task(safe_remove_file, input_path)
        background_tasks.add_task(safe_remove_file, output_path)
        import gc
        background_tasks.add_task(gc.collect)

        media_type = "text/csv" if target_ext == ".csv" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

        headers = {
            "Access-Control-Expose-Headers": "*",
            "X-Stats-Input-File": safe_header(file.filename, "input.xlsx"),
            "X-Stats-Output-File": safe_header(out_filename, "Cleaned_Register.xlsx"),
            "X-Stats-Column-Detected": safe_header(stats.get("column_detected"), "Auto Detected"),
            "X-Stats-Column-Index": safe_header(stats.get("column_index"), "0"),
            "X-Stats-Header-Row": safe_header(stats.get("header_row_index"), "0"),
            "X-Stats-Original-Rows": safe_header(stats.get("original_row_count"), "0"),
            "X-Stats-Retained-Rows": safe_header(stats.get("retained_row_count"), "0"),
            "X-Stats-Excluded-Rows": safe_header(stats.get("excluded_row_count"), "0"),
            "X-Stats-Peak-RAM-MB": safe_header(stats.get("memory_peak_mb"), "0.0"),
            "X-Stats-Duration-Sec": safe_header(stats.get("duration_seconds"), "0.0")
        }

        return FileResponse(
            path=output_path,
            filename=safe_header(out_filename, "Cleaned_Register.xlsx"),
            media_type=media_type,
            headers=headers
        )

    except Exception as e:
        safe_remove_file(input_path)
        safe_remove_file(output_path)
        print(f"[CLEANING ERROR] {e}", file=sys.stderr)
        raise HTTPException(status_code=500, detail=f"Cleaning failed: {str(e)}")


# ==============================================================================
# SALE & PURCHASE MASTER EXCEL BUILDER (ASYNC ZERO-RAM JOB API)
# ==============================================================================
SP_JOBS: Dict[str, Dict[str, Any]] = {}
SP_JOBS_LOCK = threading.Lock()
SP_JOB_TTL_SECONDS = 1200  # 20 minutes


def _cleanup_expired_sp_jobs():
    """Remove abandoned Sale & Purchase jobs and their temp files."""
    now = time.time()
    expired_ids = []
    with SP_JOBS_LOCK:
        for jid, info in list(SP_JOBS.items()):
            if now - info.get("created_at", now) > SP_JOB_TTL_SECONDS:
                expired_ids.append((jid, info.get("output_path"), info.get("input_paths", [])))
                del SP_JOBS[jid]

    for _, out_p, in_ps in expired_ids:
        safe_remove_file(out_p)
        for p in in_ps:
            safe_remove_file(p)


async def _stream_upload_to_disk(upload: UploadFile, dest_path: str):
    """Stream UploadFile to disk in 1 MB chunks (< 1 MB RAM)."""
    with open(dest_path, "wb") as f_out:
        while True:
            chunk = await upload.read(1048576)
            if not chunk:
                break
            f_out.write(chunk)


def _run_sp_job_worker(
    job_id: str,
    input_paths: Dict[str, str],
    output_path: str,
    output_format: str
):
    """Background worker executing the Zero-RAM Sale & Purchase builder pipeline."""
    def _progress_cb(pct: int, stage: str):
        with SP_JOBS_LOCK:
            if job_id in SP_JOBS:
                SP_JOBS[job_id]["progress"] = pct
                SP_JOBS[job_id]["stage"] = stage

    try:
        with SP_JOBS_LOCK:
            if job_id in SP_JOBS:
                SP_JOBS[job_id]["status"] = "processing"
                SP_JOBS[job_id]["progress"] = 5
                SP_JOBS[job_id]["stage"] = f"Starting Zero-RAM {output_format.upper()} Builder..."

        stats = build_sale_purchase_master_excel(
            sale_summary_path=input_paths["sale_summary"],
            sale_details_path=input_paths["sale_details"],
            purchase_details_path=input_paths["purchase_details"],
            purchase_summary_path=input_paths.get("purchase_summary"),
            output_filepath=output_path,
            output_format=output_format,
            progress_callback=_progress_cb
        )

        with SP_JOBS_LOCK:
            if job_id in SP_JOBS:
                SP_JOBS[job_id]["status"] = "completed"
                SP_JOBS[job_id]["progress"] = 100
                SP_JOBS[job_id]["stage"] = "File ready! Click Download to save."
                SP_JOBS[job_id]["stats"] = stats
    except Exception as exc:
        safe_remove_file(output_path)
        print(f"[SALE-PURCHASE JOB ERROR] {job_id}: {exc}", file=sys.stderr)
        with SP_JOBS_LOCK:
            if job_id in SP_JOBS:
                SP_JOBS[job_id]["status"] = "error"
                SP_JOBS[job_id]["error"] = str(exc)
                SP_JOBS[job_id]["stage"] = "Processing failed"
    finally:
        for p in input_paths.values():
            safe_remove_file(p)
        gc.collect()


@app.post("/api/sale-purchase/start")
async def start_sale_purchase_job(
    sale_summary: UploadFile = File(...),
    sale_details: UploadFile = File(...),
    purchase_summary: UploadFile = File(...),
    purchase_details: UploadFile = File(...),
    output_format: str = Form("json.gz"),
    output_filename: Optional[str] = Form(None)
):
    """
    Accept 4 uploaded Excel files (.xls/.xlsx), stream them to temp disk,
    and launch a background Zero-RAM build job for json.gz (default), csv, or xlsx.
    """
    _cleanup_expired_sp_jobs()

    fmt = (output_format or "json.gz").strip().lower()
    if fmt not in ("json.gz", "csv", "xlsx"):
        raise HTTPException(status_code=400, detail=f"Unsupported output_format: {fmt}. Supported: json.gz, csv, xlsx")

    uploads = {
        "sale_summary": sale_summary,
        "sale_details": sale_details,
        "purchase_summary": purchase_summary,
        "purchase_details": purchase_details,
    }

    for key, uf in uploads.items():
        if not uf or not uf.filename:
            raise HTTPException(status_code=400, detail=f"Missing required file: {key}")
        ext = os.path.splitext(uf.filename)[1].lower()
        if ext not in (".xlsx", ".xlsm", ".xls"):
            raise HTTPException(
                status_code=400,
                detail=f"Unsupported format for {key}: {ext}. Supported: .xlsx, .xlsm, .xls"
            )

    job_id = uuid.uuid4().hex
    temp_dir = tempfile.gettempdir()
    input_paths: Dict[str, str] = {}

    try:
        for key, uf in uploads.items():
            ext = os.path.splitext(uf.filename)[1].lower()
            dest = os.path.join(temp_dir, f"sp_in_{job_id}_{key}{ext}")
            await _stream_upload_to_disk(uf, dest)
            input_paths[key] = dest
    except Exception as exc:
        for p in input_paths.values():
            safe_remove_file(p)
        raise HTTPException(status_code=500, detail=f"Upload failed: {str(exc)}")

    fy = get_financial_year()
    target_ext = f".{fmt}"
    if output_filename and output_filename.strip():
        clean_name = re.sub(r"[^a-zA-Z0-9_.-]", "_", output_filename.strip())
        clean_name = re.sub(r"\.(json\.gz|csv|xlsx)$", "", clean_name, flags=re.IGNORECASE)
        clean_name = f"{clean_name}{target_ext}"
    else:
        clean_name = f"Sale_Purchase_Master_{fy}{target_ext}"

    output_path = os.path.join(temp_dir, f"sp_out_{job_id}_{clean_name}")

    with SP_JOBS_LOCK:
        SP_JOBS[job_id] = {
            "job_id": job_id,
            "status": "queued",
            "progress": 2,
            "stage": "Files uploaded. Initializing engine...",
            "stats": None,
            "error": None,
            "output_path": output_path,
            "output_filename": clean_name,
            "output_format": fmt,
            "input_paths": list(input_paths.values()),
            "created_at": time.time()
        }

    worker = threading.Thread(
        target=_run_sp_job_worker,
        args=(job_id, input_paths, output_path, fmt),
        daemon=True
    )
    worker.start()

    return {
        "job_id": job_id,
        "status": "queued",
        "output_filename": clean_name,
        "output_format": fmt
    }


@app.get("/api/sale-purchase/status/{job_id}")
async def get_sale_purchase_status(job_id: str):
    """Poll job progress without holding open long HTTP requests on Render."""
    with SP_JOBS_LOCK:
        info = SP_JOBS.get(job_id)
        if not info:
            raise HTTPException(status_code=404, detail="Job not found or expired.")
        return {
            "job_id": info["job_id"],
            "status": info["status"],
            "progress": info["progress"],
            "stage": info["stage"],
            "stats": info["stats"],
            "error": info["error"],
            "output_filename": info["output_filename"],
            "output_format": info.get("output_format", "json.gz")
        }


@app.get("/api/sale-purchase/download/{job_id}")
async def download_sale_purchase_output(job_id: str):
    """Download completed Sale & Purchase output file on explicit user button click."""
    with SP_JOBS_LOCK:
        info = SP_JOBS.get(job_id)
        if not info:
            raise HTTPException(status_code=404, detail="Job not found or expired.")
        if info["status"] != "completed":
            raise HTTPException(status_code=409, detail=f"Job is not completed (status: {info['status']}).")
        output_path = info["output_path"]
        out_filename = info["output_filename"]
        fmt = info.get("output_format", "json.gz")

    if not output_path or not os.path.exists(output_path):
        raise HTTPException(status_code=404, detail="Output file no longer exists on server.")

    if fmt == "json.gz":
        media_type = "application/gzip"
    elif fmt == "csv":
        media_type = "text/csv"
    else:
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    return FileResponse(
        path=output_path,
        filename=safe_header(out_filename, f"Sale_Purchase_Master.{fmt}"),
        media_type=media_type,
        headers={
            "Access-Control-Expose-Headers": "*",
            "X-Output-Filename": safe_header(out_filename, f"Sale_Purchase_Master.{fmt}")
        }
    )


@app.post("/api/sale-purchase/purge/{job_id}")
async def purge_sale_purchase_job(job_id: str):
    """Explicitly delete completed job output file from temp storage."""
    output_path = None
    with SP_JOBS_LOCK:
        info = SP_JOBS.pop(job_id, None)
        if info:
            output_path = info.get("output_path")
    safe_remove_file(output_path)
    gc.collect()
    return {"status": "purged", "job_id": job_id}


# Mount Static Frontend (index.html, styles.css, app.js)
app.mount("/", StaticFiles(directory=DIRECTORY, html=True), name="static")

if __name__ == "__main__":
    print(f"MASTER EXCEL TOOLS & CLEANING API running at http://localhost:{PORT}/", flush=True)
    uvicorn.run("server:app", host="0.0.0.0", port=PORT, reload=False, log_level="info")
