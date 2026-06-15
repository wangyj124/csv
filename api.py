from __future__ import annotations

import json
import logging
import re
import shutil
import traceback
import uuid
from datetime import datetime
from email.header import decode_header
from pathlib import Path
from typing import Any

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse

from process_csv_fit import (
    DEFAULT_EQUATION_DIGITS,
    DEFAULT_FIT_DEGREE,
    DEFAULT_IGV_MAX,
    DEFAULT_IGV_MIN,
    DEFAULT_IGV_STEP,
    DEFAULT_POWER_THRESHOLD,
    IGV_COLUMN,
    INLET_PRESSURE_COLUMN,
    INLET_TEMPERATURE_COLUMN,
    OUTLET_PRESSURE_COLUMN,
    POWER_COLUMN,
    Config,
    parse_custom_igv_ranges,
    run_fit,
)


BASE_DIR = Path(__file__).resolve().parent
RUNS_DIR = BASE_DIR / "runs"

app = FastAPI(
    title="CSV 拟合参数 API",
    description="上传 CSV 文件，按 IGV 自动分段或自定义开闭区间生成拟合参数 Excel 和曲线 PDF。",
    version="1.0.0",
)


def safe_filename(filename: str) -> str:
    name = decode_upload_filename(filename or "upload.csv")
    name = Path(name).name
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", name).strip(" .")
    return safe or "upload.csv"


def decode_upload_filename(filename: str) -> str:
    try:
        parts = decode_header(filename)
        decoded: list[str] = []
        for value, encoding in parts:
            if isinstance(value, bytes):
                decoded.append(value.decode(encoding or "utf-8", errors="replace"))
            else:
                decoded.append(value)
        return "".join(decoded)
    except Exception:
        return filename


def safe_stem(filename: str) -> str:
    stem = Path(filename).stem
    safe = re.sub(r"[^0-9A-Za-z._\-\u4e00-\u9fff]+", "_", stem).strip("._-")
    return safe or "upload"


def create_job(upload_filename: str) -> tuple[str, Path, Path, Path, Path, Path]:
    upload_name = safe_filename(upload_filename)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    job_id = f"{timestamp}_{safe_stem(upload_name)}_{uuid.uuid4().hex[:8]}"
    job_dir = RUNS_DIR / job_id
    input_dir = job_dir / "input"
    output_dir = job_dir / "output"
    logs_dir = job_dir / "logs"
    input_dir.mkdir(parents=True, exist_ok=False)
    output_dir.mkdir(parents=True, exist_ok=True)
    logs_dir.mkdir(parents=True, exist_ok=True)
    return job_id, job_dir, input_dir, output_dir, logs_dir, input_dir / upload_name


def build_job_logger(job_id: str, log_path: Path) -> logging.Logger:
    logger = logging.getLogger(f"csv_fit_api.{job_id}")
    logger.setLevel(logging.INFO)
    logger.propagate = False
    logger.handlers.clear()

    handler = logging.FileHandler(log_path, encoding="utf-8")
    handler.setFormatter(
        logging.Formatter("%(asctime)s %(levelname)s %(name)s - %(message)s")
    )
    logger.addHandler(handler)
    return logger


def write_metadata(job_dir: Path, metadata: dict[str, Any]) -> Path:
    metadata_path = job_dir / "metadata.json"
    metadata_path.write_text(
        json.dumps(metadata, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return metadata_path


def save_upload(upload: UploadFile, target_path: Path) -> None:
    upload.file.seek(0)
    with target_path.open("wb") as output:
        shutil.copyfileobj(upload.file, output)


def build_config(
    input_path: Path,
    output_path: Path,
    plot_output_path: Path,
    *,
    power_column: str,
    igv_column: str,
    outlet_pressure_column: str,
    inlet_temperature_column: str,
    inlet_pressure_column: str,
    power_threshold: float,
    igv_min: float,
    igv_max: float,
    igv_step: float,
    igv_ranges: str,
    fit_degree: int,
    equation_digits: int,
) -> Config:
    if igv_step <= 0:
        raise ValueError("igv_step 必须大于 0。")
    if igv_max <= igv_min and not igv_ranges:
        raise ValueError("igv_max 必须大于 igv_min。")
    if fit_degree < 1:
        raise ValueError("fit_degree 必须大于等于 1。")
    if equation_digits < 0:
        raise ValueError("equation_digits 必须大于等于 0。")

    return Config(
        input_path=input_path,
        output_path=output_path,
        plot_output_path=plot_output_path,
        power_column=power_column,
        igv_column=igv_column,
        outlet_pressure_column=outlet_pressure_column,
        inlet_temperature_column=inlet_temperature_column,
        inlet_pressure_column=inlet_pressure_column,
        power_threshold=power_threshold,
        igv_min=igv_min,
        igv_max=igv_max,
        igv_step=igv_step,
        igv_ranges=parse_custom_igv_ranges(igv_ranges),
        fit_degree=fit_degree,
        equation_digits=equation_digits,
    )


def job_urls(job_id: str) -> dict[str, str]:
    return {
        "excel_url": f"/api/v1/jobs/{job_id}/excel",
        "pdf_url": f"/api/v1/jobs/{job_id}/pdf",
        "metadata_url": f"/api/v1/jobs/{job_id}/metadata",
    }


def run_job(
    *,
    route_name: str,
    file: UploadFile,
    params: dict[str, Any],
    config: Config,
    job_id: str,
    job_dir: Path,
    log_path: Path,
    logger: logging.Logger,
) -> JSONResponse:
    metadata: dict[str, Any] = {
        "job_id": job_id,
        "route": route_name,
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "status": "running",
        "upload_filename": safe_filename(file.filename or "upload.csv"),
        "paths": {
            "job_dir": str(job_dir),
            "input": str(config.input_path),
            "excel": str(config.output_path),
            "pdf": str(config.plot_output_path),
            "log": str(log_path),
        },
        "parameters": params,
    }

    try:
        logger.info("job started")
        logger.info("parameters: %s", json.dumps(params, ensure_ascii=False))
        summary = run_fit(config)
        metadata.update(
            {
                "status": "success",
                "completed_at": datetime.now().isoformat(timespec="seconds"),
                "summary": {
                    "bin_count": summary.bin_count,
                    "ok_count": summary.ok_count,
                    "total_rows": summary.total_rows,
                },
            }
        )
        write_metadata(job_dir, metadata)
        logger.info(
            "job completed: bins=%s ok=%s total_rows=%s",
            summary.bin_count,
            summary.ok_count,
            summary.total_rows,
        )
        return JSONResponse(
            {
                "job_id": job_id,
                **job_urls(job_id),
                "bin_count": summary.bin_count,
                "ok_count": summary.ok_count,
                "total_rows": summary.total_rows,
            }
        )
    except Exception as exc:
        metadata.update(
            {
                "status": "failed",
                "failed_at": datetime.now().isoformat(timespec="seconds"),
                "error": str(exc),
            }
        )
        write_metadata(job_dir, metadata)
        logger.error("job failed: %s", exc)
        logger.error(traceback.format_exc())
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.post("/api/v1/fit/auto")
def fit_auto(
    file: UploadFile = File(..., description="输入 CSV 文件。"),
    power_threshold: float = Form(DEFAULT_POWER_THRESHOLD),
    igv_min: float = Form(DEFAULT_IGV_MIN),
    igv_max: float = Form(DEFAULT_IGV_MAX),
    igv_step: float = Form(DEFAULT_IGV_STEP),
    fit_degree: int = Form(DEFAULT_FIT_DEGREE),
    equation_digits: int = Form(DEFAULT_EQUATION_DIGITS),
    power_column: str = Form(POWER_COLUMN),
    igv_column: str = Form(IGV_COLUMN),
    outlet_pressure_column: str = Form(OUTLET_PRESSURE_COLUMN),
    inlet_temperature_column: str = Form(INLET_TEMPERATURE_COLUMN),
    inlet_pressure_column: str = Form(INLET_PRESSURE_COLUMN),
) -> JSONResponse:
    job_id, job_dir, _input_dir, output_dir, logs_dir, input_path = create_job(
        file.filename or "upload.csv"
    )
    log_path = logs_dir / "api.log"
    logger = build_job_logger(job_id, log_path)
    save_upload(file, input_path)

    params = {
        "power_threshold": power_threshold,
        "igv_min": igv_min,
        "igv_max": igv_max,
        "igv_step": igv_step,
        "fit_degree": fit_degree,
        "equation_digits": equation_digits,
        "power_column": power_column,
        "igv_column": igv_column,
        "outlet_pressure_column": outlet_pressure_column,
        "inlet_temperature_column": inlet_temperature_column,
        "inlet_pressure_column": inlet_pressure_column,
    }
    config = build_config(
        input_path,
        output_dir / "fit_parameters.xlsx",
        output_dir / "fit_curves.pdf",
        igv_ranges="",
        **params,
    )
    return run_job(
        route_name="/api/v1/fit/auto",
        file=file,
        params=params,
        config=config,
        job_id=job_id,
        job_dir=job_dir,
        log_path=log_path,
        logger=logger,
    )


@app.post("/api/v1/fit/custom-ranges")
def fit_custom_ranges(
    file: UploadFile = File(..., description="输入 CSV 文件。"),
    igv_ranges: str = Form(
        ...,
        description='自定义 IGV 区间，如 "[60,62],(62,64],[70,75)"。',
    ),
    power_threshold: float = Form(DEFAULT_POWER_THRESHOLD),
    fit_degree: int = Form(DEFAULT_FIT_DEGREE),
    equation_digits: int = Form(DEFAULT_EQUATION_DIGITS),
    power_column: str = Form(POWER_COLUMN),
    igv_column: str = Form(IGV_COLUMN),
    outlet_pressure_column: str = Form(OUTLET_PRESSURE_COLUMN),
    inlet_temperature_column: str = Form(INLET_TEMPERATURE_COLUMN),
    inlet_pressure_column: str = Form(INLET_PRESSURE_COLUMN),
) -> JSONResponse:
    job_id, job_dir, _input_dir, output_dir, logs_dir, input_path = create_job(
        file.filename or "upload.csv"
    )
    log_path = logs_dir / "api.log"
    logger = build_job_logger(job_id, log_path)
    save_upload(file, input_path)

    params = {
        "igv_ranges": igv_ranges,
        "power_threshold": power_threshold,
        "fit_degree": fit_degree,
        "equation_digits": equation_digits,
        "power_column": power_column,
        "igv_column": igv_column,
        "outlet_pressure_column": outlet_pressure_column,
        "inlet_temperature_column": inlet_temperature_column,
        "inlet_pressure_column": inlet_pressure_column,
    }
    config = build_config(
        input_path,
        output_dir / "fit_parameters.xlsx",
        output_dir / "fit_curves.pdf",
        igv_min=DEFAULT_IGV_MIN,
        igv_max=DEFAULT_IGV_MAX,
        igv_step=DEFAULT_IGV_STEP,
        **params,
    )
    return run_job(
        route_name="/api/v1/fit/custom-ranges",
        file=file,
        params=params,
        config=config,
        job_id=job_id,
        job_dir=job_dir,
        log_path=log_path,
        logger=logger,
    )


def job_path(job_id: str) -> Path:
    if not re.fullmatch(r"[0-9]{8}_[0-9]{6}_[0-9A-Za-z._\-\u4e00-\u9fff]+_[0-9a-f]{8}", job_id):
        raise HTTPException(status_code=404, detail="job_id 不存在。")
    path = RUNS_DIR / job_id
    if not path.exists() or not path.is_dir():
        raise HTTPException(status_code=404, detail="job_id 不存在。")
    return path


@app.get("/api/v1/jobs/{job_id}/excel")
def download_excel(job_id: str) -> FileResponse:
    path = job_path(job_id) / "output" / "fit_parameters.xlsx"
    if not path.exists():
        raise HTTPException(status_code=404, detail="Excel 文件不存在。")
    return FileResponse(
        path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="fit_parameters.xlsx",
    )


@app.get("/api/v1/jobs/{job_id}/pdf")
def download_pdf(job_id: str) -> FileResponse:
    path = job_path(job_id) / "output" / "fit_curves.pdf"
    if not path.exists():
        raise HTTPException(status_code=404, detail="PDF 文件不存在。")
    return FileResponse(path, media_type="application/pdf", filename="fit_curves.pdf")


@app.get("/api/v1/jobs/{job_id}/metadata")
def get_metadata(job_id: str) -> FileResponse:
    path = job_path(job_id) / "metadata.json"
    if not path.exists():
        raise HTTPException(status_code=404, detail="metadata 文件不存在。")
    return FileResponse(path, media_type="application/json", filename="metadata.json")
