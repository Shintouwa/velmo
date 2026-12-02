import asyncio
import base64
import gc
import io
import logging
import os
from pathlib import Path
from typing import List, Optional, Tuple
import weakref
import zipfile
import zlib

# Limit native BLAS/OpenMP CPU threads to prevent memory spikes on 512MB RAM
os.environ.setdefault("OMP_NUM_THREADS", "1")
os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("MKL_NUM_THREADS", "1")

from fastapi import FastAPI, File, Form, Request, UploadFile, HTTPException
from fastapi.concurrency import run_in_threadpool
from fastapi.exceptions import RequestValidationError
from fastapi.responses import FileResponse, Response, JSONResponse
from pydantic import BaseModel
from starlette.exceptions import HTTPException as StarletteHTTPException
from starlette.middleware.gzip import GZipMiddleware

import converters
import seo_catalog

logger = logging.getLogger("velmo")

MAX_UPLOAD_BYTES = 50 * 1024 * 1024  # 50 MB total per request for 512 MB RAM safety

app = FastAPI(title="Velmo - 11-Format Universal Any-to-Any Converter", version="5.0.0")
app.add_middleware(GZipMiddleware, minimum_size=1000)

_HEAVY_SEMAPHORES: "weakref.WeakKeyDictionary[asyncio.AbstractEventLoop, asyncio.Semaphore]" = weakref.WeakKeyDictionary()


def _get_heavy_semaphore() -> asyncio.Semaphore:
    """Serializes heavy CPU/RAM conversion work per event loop to protect 512 MB RAM while keeping /health responsive."""
    loop = asyncio.get_running_loop()
    sem = _HEAVY_SEMAPHORES.get(loop)
    if sem is None:
        sem = asyncio.Semaphore(1)
        _HEAVY_SEMAPHORES[loop] = sem
    return sem


@app.exception_handler(RequestValidationError)
async def validation_exception_handler(request: Request, exc: RequestValidationError):
    errs = exc.errors()
    parts = []
    for err in errs:
        loc = ".".join(str(x) for x in err.get("loc", []) if x != "body")
        msg = err.get("msg", "Invalid input")
        parts.append(f"{loc}: {msg}" if loc else msg)
    detail_msg = "; ".join(parts) if parts else "Invalid request parameters."
    logger.warning("Validation error on %s %s: %s", request.method, request.url.path, detail_msg)
    return JSONResponse(status_code=422, content={"detail": detail_msg})


@app.exception_handler(StarletteHTTPException)
async def http_exception_handler(request: Request, exc: StarletteHTTPException):
    detail = exc.detail if exc.detail else f"HTTP error {exc.status_code}"
    return JSONResponse(status_code=exc.status_code, content={"detail": detail})


@app.exception_handler(Exception)
async def global_exception_handler(request: Request, exc: Exception):
    logger.error(
        "Unhandled server exception on %s %s: %s",
        request.method,
        request.url.path,
        exc,
        exc_info=True,
    )
    return JSONResponse(
        status_code=500,
        content={"detail": "Internal server error during processing. Please try again."},
    )


async def _read_upload_list(
    files: List[UploadFile],
    single_file: Optional[UploadFile],
    empty_error_detail: str = "No files uploaded.",
) -> List[Tuple[str, bytes]]:
    """Reads uploaded files into memory with size bounding and guaranteed file handle closure."""
    upload_list = [f for f in (files or []) if f is not None]
    if single_file is not None and single_file.filename:
        upload_list.append(single_file)
    elif single_file is not None and not upload_list:
        try:
            await single_file.close()
        except Exception:
            pass

    if not upload_list:
        raise HTTPException(status_code=400, detail=empty_error_detail)

    input_files: List[Tuple[str, bytes]] = []
    total_bytes = 0
    try:
        for f in upload_list:
            fname = f.filename or "document"
            raw_bytes = await f.read()
            if not raw_bytes:
                raise HTTPException(status_code=400, detail=f"Uploaded file '{fname}' is empty.")
            total_bytes += len(raw_bytes)
            if total_bytes > MAX_UPLOAD_BYTES:
                raise HTTPException(
                    status_code=413,
                    detail="Total upload size exceeds the 50 MB limit. Please upload smaller files or split into batches.",
                )
            input_files.append((fname, raw_bytes))
    finally:
        for f in upload_list:
            try:
                await f.close()
            except Exception:
                pass

    return input_files

BASE_DIR = Path(__file__).resolve().parent
INDEX_HTML_PATH = BASE_DIR / "index.html"

SITE_URL = os.environ.get("SITE_URL", "https://velmo.onrender.com").rstrip("/")
GOOGLE_SITE_VERIFICATION = os.environ.get("GOOGLE_SITE_VERIFICATION", "9I4P7-ptGQYEPMJ_A-W0Io430Ih0krvOA3tDoAt5VBA")
BING_SITE_VERIFICATION = os.environ.get("BING_SITE_VERIFICATION", "")

SUPPORTED_FORMATS = {
    "pdf", "docx", "xlsx", "pptx", "csv", "txt", "md", "html", "png", "jpg", "jpeg", "webp"
}

CATEGORIES = {
    "Documents": ["pdf", "docx", "pptx"],
    "Data": ["xlsx", "csv"],
    "Images": ["png", "jpg", "webp"],
    "Text & Web": ["md", "txt", "html"],
}


@app.api_route("/", methods=["GET", "HEAD"])
async def get_index():
    if not INDEX_HTML_PATH.exists():
        raise HTTPException(status_code=404, detail="index.html not found")
    raw_html = INDEX_HTML_PATH.read_text(encoding="utf-8")
    rendered_html = seo_catalog.render_html_page(
        raw_html,
        route_slug=None,
        site_url=SITE_URL,
        google_verification=GOOGLE_SITE_VERIFICATION,
        bing_verification=BING_SITE_VERIFICATION,
    )
    return Response(
        content=rendered_html,
        media_type="text/html",
        headers={"Cache-Control": "no-cache, must-revalidate"},
    )


@app.api_route("/tools", methods=["GET", "HEAD"])
async def get_tools_directory():
    if not INDEX_HTML_PATH.exists():
        raise HTTPException(status_code=404, detail="index.html not found")
    raw_html = INDEX_HTML_PATH.read_text(encoding="utf-8")
    rendered_html = seo_catalog.render_html_page(
        raw_html,
        route_slug="tools",
        site_url=SITE_URL,
        google_verification=GOOGLE_SITE_VERIFICATION,
        bing_verification=BING_SITE_VERIFICATION,
    )
    return Response(
        content=rendered_html,
        media_type="text/html",
        headers={"Cache-Control": "no-cache, must-revalidate"},
    )


@app.get("/robots.txt")
async def get_robots():
    return Response(
        content=seo_catalog.get_robots_txt(SITE_URL),
        media_type="text/plain; charset=utf-8",
        headers={"Cache-Control": "public, max-age=86400"},
    )


@app.get("/sitemap.xml")
async def get_sitemap():
    return Response(
        content=seo_catalog.get_sitemap_xml(SITE_URL),
        media_type="application/xml; charset=utf-8",
        headers={"Cache-Control": "public, max-age=3600"},
    )


@app.get("/llms.txt")
async def get_llms():
    return Response(
        content=seo_catalog.get_llms_txt(SITE_URL),
        media_type="text/markdown; charset=utf-8",
        headers={"Cache-Control": "public, max-age=3600"},
    )


@app.get("/favicon.ico")
async def get_favicon():
    return Response(
        content=seo_catalog.FAVICON_SVG,
        media_type="image/svg+xml; charset=utf-8",
        headers={"Cache-Control": "public, max-age=604800"},
    )


@app.get("/og-image.png")
async def get_og_image():
    png_bytes = seo_catalog.generate_og_image()
    return Response(
        content=png_bytes,
        media_type="image/png",
        headers={"Cache-Control": "public, max-age=604800"},
    )


@app.get("/api/info")
async def get_info():
    return {
        "libreoffice_available": converters.LIBREOFFICE_PATH is not None,
        "libreoffice_path": converters.LIBREOFFICE_PATH,
        "supported_formats": sorted(list(SUPPORTED_FORMATS)),
        "categories": CATEGORIES,
    }


@app.api_route("/health", methods=["GET", "HEAD"])
async def health_check():
    return {
        "status": "ok",
        "libreoffice": converters.LIBREOFFICE_PATH is not None,
        "formats": 11,
    }


def _validate_conversion_params(
    target_format: Optional[str],
    target: Optional[str],
    dpi: Optional[int],
    image_quality: Optional[int],
) -> Tuple[str, str, int, int]:
    fmt = (target_format or target or "").strip().lower()
    if not fmt:
        raise HTTPException(status_code=400, detail="Missing target_format parameter.")

    fmt_normalized = fmt.replace("jpeg", "jpg")
    if fmt_normalized not in SUPPORTED_FORMATS and fmt not in SUPPORTED_FORMATS:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported target format '{fmt}'. Choose from: {', '.join(sorted(SUPPORTED_FORMATS))}",
        )

    effective_dpi = 300 if dpi is None else dpi
    if effective_dpi < 72 or effective_dpi > 600:
        raise HTTPException(status_code=400, detail="dpi must be between 72 and 600.")

    effective_quality = 95 if image_quality is None else image_quality
    if effective_quality < 60 or effective_quality > 100:
        raise HTTPException(status_code=400, detail="image_quality must be between 60 and 100.")

    return fmt, fmt_normalized, effective_dpi, effective_quality


def _inspect_zip_sync(raw: bytes, archive_filename: str) -> dict:
    if not raw or not zipfile.is_zipfile(io.BytesIO(raw)):
        raise ValueError("Uploaded file is not a valid ZIP archive.")

    entries = []
    max_preview_img_bytes = 8 * 1024 * 1024
    try:
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
            for info in zf.infolist():
                if info.is_dir() or info.filename.endswith("/") or info.filename.endswith("\\"):
                    continue
                name = converters.sanitize_filename(os.path.basename(info.filename))
                full_path = info.filename
                size = info.file_size
                ext = Path(name).suffix.lower().lstrip(".")

                entry_data = {
                    "name": name,
                    "path": full_path,
                    "size": size,
                    "ext": ext,
                }

                if ext in ("png", "jpg", "jpeg", "webp") and size <= max_preview_img_bytes:
                    img_bytes = zf.read(info.filename)
                    mime = f"image/{ext if ext != 'jpg' else 'jpeg'}"
                    b64 = base64.b64encode(img_bytes).decode("ascii")
                    entry_data["type"] = "image"
                    entry_data["preview"] = f"data:{mime};base64,{b64}"
                elif ext in ("txt", "csv", "md", "html"):
                    txt_bytes = zf.read(info.filename)[:12000]
                    try:
                        txt = txt_bytes.decode("utf-8")
                    except UnicodeDecodeError:
                        txt = txt_bytes.decode("latin-1", errors="replace")
                    entry_data["type"] = "text"
                    entry_data["preview"] = txt[:3000]
                else:
                    entry_data["type"] = "other"
                    entry_data["preview"] = None

                entries.append(entry_data)
    except (zipfile.BadZipFile, RuntimeError, zlib.error, EOFError) as zip_err:
        raise ValueError(f"Invalid or corrupted ZIP archive: {zip_err}")

    return {
        "filename": converters.sanitize_filename(archive_filename or "archive.zip"),
        "total_files": len(entries),
        "entries": entries,
    }


# --- Unified Any-to-Any Endpoint ---

@app.post("/convert")
async def universal_convert_endpoint(
    target_format: Optional[str] = Form(None),
    target: Optional[str] = None,
    dpi: Optional[int] = Form(300),
    image_quality: Optional[int] = Form(95),
    page_range: Optional[str] = Form(None),
    files: List[UploadFile] = File(default=[]),
    file: Optional[UploadFile] = File(default=None),
):
    fmt, fmt_normalized, effective_dpi, effective_quality = _validate_conversion_params(
        target_format, target, dpi, image_quality
    )
    input_files = await _read_upload_list(files, file, empty_error_detail="No files uploaded.")

    primary_filename = input_files[0][0]
    base_name = converters.sanitize_base_name(primary_filename)

    try:
        async with _get_heavy_semaphore():
            content, media_type, out_name, count = await run_in_threadpool(
                converters.universal_convert,
                input_files,
                fmt_normalized,
                base_name,
                dpi=effective_dpi,
                image_quality=effective_quality,
                page_range=page_range,
            )
        safe_out_name = converters.sanitize_filename(out_name)
        return Response(
            content=content,
            media_type=media_type,
            headers={
                "Content-Disposition": f'attachment; filename="{safe_out_name}"',
                "X-Count": str(count),
            },
        )
    except ValueError as val_err:
        raise HTTPException(status_code=400, detail=str(val_err))
    except Exception as e:
        logger.error(f"Conversion error to '{fmt}': {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Conversion error: {str(e)}")
    finally:
        del input_files
        gc.collect()


# --- Batch Conversion Endpoint ---

@app.post("/convert/batch")
async def batch_convert_endpoint(
    target_format: Optional[str] = Form(None),
    target: Optional[str] = None,
    dpi: Optional[int] = Form(300),
    image_quality: Optional[int] = Form(95),
    page_range: Optional[str] = Form(None),
    files: List[UploadFile] = File(default=[]),
    file: Optional[UploadFile] = File(default=None),
):
    fmt, fmt_normalized, effective_dpi, effective_quality = _validate_conversion_params(
        target_format, target, dpi, image_quality
    )
    input_files = await _read_upload_list(files, file, empty_error_detail="No files uploaded.")

    try:
        async with _get_heavy_semaphore():
            content, media_type, out_name, count = await run_in_threadpool(
                converters.batch_convert,
                input_files,
                fmt_normalized,
                dpi=effective_dpi,
                image_quality=effective_quality,
                page_range=page_range,
            )
        safe_out_name = converters.sanitize_filename(out_name)
        return Response(
            content=content,
            media_type=media_type,
            headers={
                "Content-Disposition": f'attachment; filename="{safe_out_name}"',
                "X-Batch-Count": str(count),
            },
        )
    except ValueError as val_err:
        raise HTTPException(status_code=400, detail=str(val_err))
    except Exception as e:
        logger.error(f"Batch conversion error to '{fmt}': {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Batch conversion error: {str(e)}")
    finally:
        del input_files
        gc.collect()


# --- In-Browser Editable Preview & Export Endpoints ---

class ExportEditedPayload(BaseModel):
    mode: str
    filename: Optional[str] = "edited_document"
    target_format: str
    content: Optional[str] = None
    sheets: Optional[List[dict]] = None
    dpi: Optional[int] = 300
    image_quality: Optional[int] = 95


@app.post("/preview-editable")
async def preview_editable_endpoint(
    files: List[UploadFile] = File(default=[]),
    file: Optional[UploadFile] = File(default=None),
    target_format: Optional[str] = Form(default=None),
    target: Optional[str] = Form(default=None),
    page_range: Optional[str] = Form(default=None),
):
    fmt = (target_format or target or "").strip()
    if not fmt:
        raise HTTPException(status_code=400, detail="Missing target_format parameter.")

    fmt_normalized = fmt.lower().replace("jpeg", "jpg")
    if fmt_normalized not in SUPPORTED_FORMATS:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported target format '{fmt}'. Choose from: {', '.join(sorted(SUPPORTED_FORMATS))}",
        )

    input_files = await _read_upload_list(files, file, empty_error_detail="No files uploaded.")

    try:
        async with _get_heavy_semaphore():
            preview_data = await run_in_threadpool(
                converters.preview_editable,
                input_files,
                fmt_normalized,
                page_range=page_range,
            )
        return JSONResponse(content=preview_data)
    except ValueError as val_err:
        raise HTTPException(status_code=400, detail=str(val_err))
    except Exception as e:
        logger.error(f"Preview extraction error for '{fmt}': {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Preview extraction error: {str(e)}")
    finally:
        del input_files
        gc.collect()


@app.post("/export-edited")
async def export_edited_endpoint(payload: ExportEditedPayload):
    fmt = payload.target_format
    _, fmt_normalized, effective_dpi, effective_quality = _validate_conversion_params(
        fmt, None, payload.dpi, payload.image_quality
    )

    try:
        async with _get_heavy_semaphore():
            content, media_type, out_name, count = await run_in_threadpool(
                converters.export_edited,
                mode=payload.mode,
                filename=payload.filename or "edited_document",
                target_format=fmt_normalized,
                content=payload.content,
                sheets=payload.sheets,
                dpi=effective_dpi,
                image_quality=effective_quality,
            )
        safe_out_name = converters.sanitize_filename(out_name)
        return Response(
            content=content,
            media_type=media_type,
            headers={
                "Content-Disposition": f'attachment; filename="{safe_out_name}"',
                "X-Count": str(count),
            },
        )
    except ValueError as val_err:
        raise HTTPException(status_code=400, detail=str(val_err))
    except Exception as e:
        logger.error(f"Export edited error for '{fmt}': {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Export edited error: {str(e)}")
    finally:
        gc.collect()


@app.post("/inspect-zip")
async def inspect_zip_endpoint(file: UploadFile = File(...)):
    """Inspects contents of a ZIP archive and extracts previews for images/texts."""
    try:
        raw = await file.read()
        if len(raw) > MAX_UPLOAD_BYTES:
            raise HTTPException(status_code=413, detail="ZIP archive exceeds the 50 MB size limit.")
    finally:
        try:
            await file.close()
        except Exception:
            pass

    if not raw:
        raise HTTPException(status_code=400, detail="Uploaded file is not a valid ZIP archive.")

    try:
        async with _get_heavy_semaphore():
            result = await run_in_threadpool(_inspect_zip_sync, raw, file.filename or "archive.zip")
        return JSONResponse(content=result)
    except ValueError as val_err:
        raise HTTPException(status_code=400, detail=str(val_err))
    except Exception as e:
        logger.error(f"ZIP inspection error: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"ZIP inspection error: {str(e)}")
    finally:
        del raw
        gc.collect()


@app.post("/preview-pdf-pages")
async def preview_pdf_pages_endpoint(
    files: List[UploadFile] = File(default=[]),
    file: Optional[UploadFile] = File(default=None),
):
    """
    Renders up to the first 15 pages of a PDF document at 130 DPI JPEG as base64 data URLs.
    """
    input_files = await _read_upload_list(files, file, empty_error_detail="No PDF file uploaded.")
    raw = input_files[0][1]

    try:
        async with _get_heavy_semaphore():
            preview_data = await run_in_threadpool(converters.preview_pdf_pages, raw)
        return JSONResponse(content=preview_data)
    except ValueError as val_err:
        raise HTTPException(status_code=400, detail=str(val_err))
    except Exception as e:
        logger.error(f"PDF page preview error: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"PDF page preview error: {str(e)}")
    finally:
        del input_files, raw
        gc.collect()


# --- Backward-Compatible Endpoints ---

@app.post("/convert/pdf-to-png")
async def convert_pdf_to_png_endpoint(file: UploadFile = File(...)):
    if not file.filename or not file.filename.lower().endswith(".pdf"):
        await file.close()
        raise HTTPException(status_code=400, detail="Uploaded file must be a PDF document.")
    input_files = await _read_upload_list([], file, empty_error_detail="Uploaded file is empty.")
    fname, data = input_files[0]
    try:
        base_name = converters.sanitize_base_name(fname)
        async with _get_heavy_semaphore():
            content, media_type, out_name, page_cnt = await run_in_threadpool(
                converters.pdf_to_png, data, base_name
            )
        safe_out_name = converters.sanitize_filename(out_name)
        return Response(
            content=content,
            media_type=media_type,
            headers={"Content-Disposition": f'attachment; filename="{safe_out_name}"', "X-Page-Count": str(page_cnt)},
        )
    except ValueError as val_err:
        raise HTTPException(status_code=400, detail=str(val_err))
    except Exception as e:
        logger.error(f"PDF to PNG error: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Conversion error: {str(e)}")
    finally:
        del input_files, data
        gc.collect()


@app.post("/convert/image-to-pdf")
async def convert_image_to_pdf_endpoint(
    files: List[UploadFile] = File(default=[]),
    file: Optional[UploadFile] = File(default=None),
):
    image_tuples = await _read_upload_list(files, file, empty_error_detail="No image file(s) provided.")
    allowed_exts = {".png", ".jpg", ".jpeg", ".webp"}
    for f_name, _ in image_tuples:
        if Path(f_name).suffix.lower() not in allowed_exts:
            raise HTTPException(status_code=400, detail=f"Unsupported format '{Path(f_name).suffix}' for '{f_name}'")

    try:
        base_name = converters.sanitize_base_name(image_tuples[0][0])
        async with _get_heavy_semaphore():
            content, media_type, out_name, cnt = await run_in_threadpool(
                converters.images_to_pdf, image_tuples, base_name
            )
        safe_out_name = converters.sanitize_filename(out_name)
        return Response(
            content=content,
            media_type=media_type,
            headers={"Content-Disposition": f'attachment; filename="{safe_out_name}"', "X-Page-Count": str(cnt)},
        )
    except ValueError as val_err:
        raise HTTPException(status_code=400, detail=str(val_err))
    except Exception as e:
        logger.error(f"Image to PDF error: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Conversion error: {str(e)}")
    finally:
        del image_tuples
        gc.collect()


@app.post("/convert/xlsx-to-docx")
async def convert_xlsx_to_docx_endpoint(file: UploadFile = File(...)):
    if not file.filename or not file.filename.lower().endswith(".xlsx"):
        await file.close()
        raise HTTPException(status_code=400, detail="Uploaded file must be an Excel (.xlsx) spreadsheet.")
    input_files = await _read_upload_list([], file, empty_error_detail="Uploaded file is empty.")
    fname, data = input_files[0]
    try:
        base_name = converters.sanitize_base_name(fname)
        async with _get_heavy_semaphore():
            content, media_type, out_name, cnt = await run_in_threadpool(
                converters.xlsx_to_docx, data, base_name
            )
        safe_out_name = converters.sanitize_filename(out_name)
        return Response(
            content=content,
            media_type=media_type,
            headers={"Content-Disposition": f'attachment; filename="{safe_out_name}"', "X-Sheet-Count": str(cnt)},
        )
    except ValueError as val_err:
        raise HTTPException(status_code=400, detail=str(val_err))
    except Exception as e:
        logger.error(f"XLSX to DOCX error: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Conversion error: {str(e)}")
    finally:
        del input_files, data
        gc.collect()


@app.post("/convert/docx-to-xlsx")
async def convert_docx_to_xlsx_endpoint(file: UploadFile = File(...)):
    if not file.filename or not file.filename.lower().endswith(".docx"):
        await file.close()
        raise HTTPException(status_code=400, detail="Uploaded file must be a Word (.docx) document.")
    input_files = await _read_upload_list([], file, empty_error_detail="Uploaded file is empty.")
    fname, data = input_files[0]
    try:
        base_name = converters.sanitize_base_name(fname)
        async with _get_heavy_semaphore():
            content, media_type, out_name, cnt = await run_in_threadpool(
                converters.docx_to_xlsx, data, base_name
            )
        safe_out_name = converters.sanitize_filename(out_name)
        return Response(
            content=content,
            media_type=media_type,
            headers={"Content-Disposition": f'attachment; filename="{safe_out_name}"', "X-Table-Count": str(cnt)},
        )
    except ValueError as val_err:
        raise HTTPException(status_code=400, detail=str(val_err))
    except Exception as e:
        logger.error(f"DOCX to XLSX error: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Conversion error: {str(e)}")
    finally:
        del input_files, data
        gc.collect()


# --- Programmatic SEO Landing Pages (Must be registered last to avoid shadowing) ---

@app.api_route("/{route_slug}", methods=["GET", "HEAD"])
async def get_seo_landing_page(route_slug: str):
    if route_slug not in seo_catalog.SEO_ROUTES:
        raise HTTPException(status_code=404, detail="Page not found")
    if not INDEX_HTML_PATH.exists():
        raise HTTPException(status_code=404, detail="index.html not found")
    raw_html = INDEX_HTML_PATH.read_text(encoding="utf-8")
    rendered_html = seo_catalog.render_html_page(
        raw_html,
        route_slug=route_slug,
        site_url=SITE_URL,
        google_verification=GOOGLE_SITE_VERIFICATION,
        bing_verification=BING_SITE_VERIFICATION,
    )
    return Response(
        content=rendered_html,
        media_type="text/html",
        headers={"Cache-Control": "no-cache, must-revalidate"},
    )


if __name__ == "__main__":
    import os
    import uvicorn
    port = int(os.environ.get("PORT", 8000))
    uvicorn.run("main:app", host="0.0.0.0", port=port, reload=True, workers=1, limit_concurrency=4)
