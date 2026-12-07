"""Điểm khởi chạy ứng dụng Desktop: FastAPI + Uvicorn + pywebview (Windows Portable)."""

from __future__ import annotations

import argparse
import os
import re
import socket
import subprocess
import sys
import threading
import time
import urllib.request
from datetime import datetime
from pathlib import Path
from typing import Any

# Tránh lỗi Uvicorn/logging khi đóng gói PyInstaller --noconsole (stdout/stderr là None)
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")

import uvicorn
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

# Hỗ trợ chạy cả dạng script trực tiếp lẫn module package
if __package__ is None or __package__ == "":
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app.database import LocalDatabase
from app.formatter_engine import FormatOptions, format_document


def resolve_app_dir() -> Path:
    """Thư mục gốc ghi dữ liệu (cạnh AutoFormat.exe khi đóng gói Portable)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def resolve_static_dir(app_dir: Path) -> Path:
    """Thư mục chứa tài nguyên giao diện HTML/CSS/JS đóng gói nội bộ."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        meipass_static = Path(sys._MEIPASS) / "static"  # type: ignore[attr-defined]
        if meipass_static.is_dir():
            return meipass_static
    return app_dir / "static"


APP_DIR = resolve_app_dir()
STATIC_DIR = resolve_static_dir(APP_DIR)
db = LocalDatabase(APP_DIR)

api = FastAPI(title="AutoFormat Văn Bản - BCHQS Phước Hải", version="1.0.0")
if STATIC_DIR.is_dir():
    api.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


# ----------------------------------------------------------------------
# Pydantic Schemas
# ----------------------------------------------------------------------
class AgencySettingsPayload(BaseModel):
    governing_agency: str = ""
    issuing_agency: str = Field(..., min_length=1)
    location_name: str = Field(..., min_length=1)
    default_font_size: int = 14
    default_recipients: str = ""


class SignerPayload(BaseModel):
    position_title: str = Field(..., min_length=1)
    full_name: str = Field(..., min_length=1)
    is_default: bool = False


# ----------------------------------------------------------------------
# Helper functions
# ----------------------------------------------------------------------
def _sanitize_filename_stem(name: str) -> str:
    stem = Path(name).stem.strip()
    stem = re.sub(r'[\\/:*?"<>|]+', "_", stem)
    stem = re.sub(r"\s+", "_", stem)
    return stem[:60] or "VanBan"


def _open_path_in_os(target: Path, select_file: bool = False) -> None:
    if not target.exists():
        raise HTTPException(status_code=404, detail="Không tìm thấy tệp hoặc thư mục.")
    if sys.platform.startswith("win"):
        if select_file and target.is_file():
            subprocess.Popen(f'explorer /select,"{target}"')
        else:
            os.startfile(str(target))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        if select_file and target.is_file():
            subprocess.Popen(["open", "-R", str(target)])
        else:
            subprocess.Popen(["open", str(target)])
    else:
        open_target = target.parent if (select_file and target.is_file()) else target
        subprocess.Popen(["xdg-open", str(open_target)])


# ----------------------------------------------------------------------
# Routes
# ----------------------------------------------------------------------
@api.get("/", response_class=HTMLResponse)
def index_page() -> HTMLResponse:
    index_file = STATIC_DIR / "index.html"
    if not index_file.is_file():
        raise HTTPException(status_code=500, detail="Không tìm thấy giao diện index.html.")
    return HTMLResponse(index_file.read_text(encoding="utf-8"))


@api.get("/api/health")
def health_check() -> dict[str, Any]:
    return {"status": "ok", "app_dir": str(APP_DIR), "db_path": str(db.db_path)}


@api.get("/api/settings")
def get_settings() -> dict[str, Any]:
    return db.get_agency_settings()


@api.put("/api/settings")
def update_settings(payload: AgencySettingsPayload) -> dict[str, Any]:
    return db.update_agency_settings(
        governing_agency=payload.governing_agency,
        issuing_agency=payload.issuing_agency,
        location_name=payload.location_name,
        default_font_size=payload.default_font_size,
        default_recipients=payload.default_recipients,
    )


@api.get("/api/signers")
def list_signers() -> list[dict[str, Any]]:
    return db.list_signers()


@api.post("/api/signers")
def create_signer(payload: SignerPayload) -> dict[str, Any]:
    return db.create_signer(
        position_title=payload.position_title,
        full_name=payload.full_name,
        is_default=payload.is_default,
    )


@api.put("/api/signers/{signer_id}")
def update_signer(signer_id: int, payload: SignerPayload) -> dict[str, Any]:
    updated = db.update_signer(
        signer_id=signer_id,
        position_title=payload.position_title,
        full_name=payload.full_name,
        is_default=payload.is_default,
    )
    if not updated:
        raise HTTPException(status_code=404, detail="Không tìm thấy người ký.")
    return updated


@api.delete("/api/signers/{signer_id}")
def delete_signer(signer_id: int) -> dict[str, bool]:
    deleted = db.delete_signer(signer_id)
    if not deleted:
        raise HTTPException(status_code=404, detail="Không tìm thấy người ký.")
    return {"deleted": True}


@api.post("/api/format")
async def format_endpoint(
    file: UploadFile | None = File(default=None),
    raw_text: str = Form(default=""),
    doc_type: str = Form(default="AUTO"),
    doc_number: str = Form(default=""),
    doc_date: str = Form(default=""),
    auto_today: bool = Form(default=True),
    signer_id: str = Form(default=""),
    signer_position: str = Form(default=""),
    signer_name: str = Form(default=""),
    recipients_text: str = Form(default=""),
    body_font_size: int = Form(default=0),
) -> dict[str, Any]:
    settings = db.get_agency_settings()

    source_bytes: bytes | None = None
    original_filename = "VanBanDanTrucTiep.txt"
    source_mode = "text"

    if file is not None and file.filename:
        filename_lower = file.filename.lower()
        if not filename_lower.endswith((".doc", ".docx", ".dotx")):
            raise HTTPException(
                status_code=400,
                detail="Chỉ hỗ trợ tệp Word (.doc, .docx, .dotx).",
            )
        source_bytes = await file.read()
        if not source_bytes:
            raise HTTPException(status_code=400, detail="Tệp Word tải lên bị rỗng.")
        original_filename = Path(file.filename).name
        source_mode = "docx"
    elif not raw_text.strip():
        raise HTTPException(
            status_code=400,
            detail="Vui lòng chọn tệp Word (.doc, .docx, .dotx) hoặc dán nội dung văn bản thô.",
        )

    # Xác định thông tin người ký
    pos = signer_position.strip()
    name = signer_name.strip()
    if signer_id.strip().isdigit():
        signer_row = db.get_signer(int(signer_id.strip()))
        if signer_row:
            pos = signer_row["position_title"]
            name = signer_row["full_name"]
    if not pos:
        signers = db.list_signers()
        if signers:
            pos = signers[0]["position_title"]
            name = name or signers[0]["full_name"]
        else:
            pos = "CHỈ HUY TRƯỞNG"

    font_size = (
        body_font_size
        if body_font_size in (13, 14)
        else int(settings.get("default_font_size", 14))
    )
    recipients = (
        recipients_text.strip()
        if recipients_text.strip()
        else str(settings.get("default_recipients", ""))
    )

    options = FormatOptions(
        governing_agency=str(settings.get("governing_agency", "")),
        issuing_agency=str(settings.get("issuing_agency", "")),
        location_name=str(settings.get("location_name", "Phước Hải")),
        body_font_size=font_size,
        doc_type_override=doc_type.strip() or "AUTO",
        doc_number_override=doc_number.strip(),
        doc_date_override=doc_date.strip(),
        auto_today_if_no_date=auto_today,
        signer_position=pos,
        signer_name=name,
        recipients_text=recipients,
    )

    try:
        result = format_document(
            source_bytes=source_bytes,
            raw_text=raw_text if source_mode == "text" else None,
            options=options,
            source_filename=original_filename if source_mode == "docx" else "",
        )
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Không thể xử lý văn bản: {exc}",
        ) from exc

    # Lưu file kết quả vào ./data/outputs/
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_stem = (
        _sanitize_filename_stem(original_filename)
        if source_mode == "docx"
        else _sanitize_filename_stem(result.doc_type)
    )
    output_filename = f"{base_stem}_ChuanND30_{timestamp}.docx"
    output_path = db.outputs_dir / output_filename
    output_path.write_bytes(result.output_bytes)
    rel_path = f"data/outputs/{output_filename}"

    history_item = db.add_history(
        original_filename=original_filename,
        output_filename=output_filename,
        output_rel_path=rel_path,
        doc_type=result.doc_type,
        doc_number=result.doc_number,
        summary=result.summary,
        fixes_applied=result.fixes_applied,
        source_mode=source_mode,
    )

    return {
        "history_id": history_item["id"],
        "output_filename": output_filename,
        "output_abs_path": str(output_path),
        "doc_type": result.doc_type,
        "doc_number": result.doc_number,
        "summary": result.summary,
        "formatted_date": result.formatted_date,
        "fixes_applied": result.fixes_applied,
    }


@api.get("/api/history")
def get_history() -> list[dict[str, Any]]:
    return db.list_history()


@api.get("/api/history/{history_id}/download")
def download_history_file(history_id: int) -> FileResponse:
    item = db.get_history_item(history_id)
    if not item:
        raise HTTPException(status_code=404, detail="Không tìm thấy bản ghi lịch sử.")
    file_path = Path(item["output_abs_path"])
    if not file_path.is_file():
        raise HTTPException(status_code=404, detail="Tệp Word lưu trữ không còn tồn tại.")
    return FileResponse(
        path=str(file_path),
        filename=item["output_filename"],
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@api.post("/api/history/{history_id}/open-file")
def open_history_file(history_id: int) -> dict[str, bool]:
    item = db.get_history_item(history_id)
    if not item:
        raise HTTPException(status_code=404, detail="Không tìm thấy bản ghi lịch sử.")
    _open_path_in_os(Path(item["output_abs_path"]), select_file=False)
    return {"opened": True}


@api.post("/api/history/{history_id}/open-folder")
def open_history_folder(history_id: int) -> dict[str, bool]:
    item = db.get_history_item(history_id)
    if not item:
        raise HTTPException(status_code=404, detail="Không tìm thấy bản ghi lịch sử.")
    _open_path_in_os(Path(item["output_abs_path"]), select_file=True)
    return {"opened": True}


@api.post("/api/open-outputs-folder")
def open_outputs_folder() -> dict[str, bool]:
    _open_path_in_os(db.outputs_dir, select_file=False)
    return {"opened": True}


@api.delete("/api/history/{history_id}")
def delete_history(history_id: int) -> dict[str, bool]:
    if not db.delete_history_item(history_id, delete_file=True):
        raise HTTPException(status_code=404, detail="Không tìm thấy bản ghi lịch sử.")
    return {"deleted": True}


@api.delete("/api/history")
def clear_all_history() -> dict[str, int]:
    count = db.clear_history(delete_files=True)
    return {"deleted_count": count}


# ----------------------------------------------------------------------
# Desktop Launcher (pywebview + Uvicorn)
# ----------------------------------------------------------------------
def _find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def _wait_for_server(url: str, timeout_sec: float = 10.0) -> None:
    deadline = time.monotonic() + timeout_sec
    while time.monotonic() < deadline:
        try:
            with urllib.request.urlopen(url, timeout=0.5) as resp:
                if resp.status == 200:
                    return
        except Exception:
            time.sleep(0.08)


def main() -> None:
    parser = argparse.ArgumentParser(description="AutoFormat Văn Bản - BCHQS Phước Hải")
    parser.add_argument("--headless", action="store_true", help="Chỉ chạy server web cục bộ")
    parser.add_argument("--port", type=int, default=0, help="Cổng lắng nghe (mặc định tự chọn)")
    args, _ = parser.parse_known_args()

    port = args.port or _find_free_port()
    config = uvicorn.Config(
        app=api,
        host="127.0.0.1",
        port=port,
        log_level="warning",
        log_config=None,
    )
    server = uvicorn.Server(config)

    if args.headless:
        print(f"Đang chạy server tại http://127.0.0.1:{port}")
        server.run()
        return

    server_thread = threading.Thread(target=server.run, daemon=True)
    server_thread.start()
    _wait_for_server(f"http://127.0.0.1:{port}/api/health")

    try:
        import webview  # type: ignore[import-untyped]
    except ImportError:
        print(f"Không tìm thấy pywebview. Mở trình duyệt hoặc truy cập http://127.0.0.1:{port}")
        server_thread.join()
        return

    window = webview.create_window(
        title="AutoFormat Văn Bản - BCHQS Xã Phước Hải (Chuẩn NĐ 30/2020/NĐ-CP)",
        url=f"http://127.0.0.1:{port}",
        width=1180,
        height=780,
        min_size=(960, 640),
        text_select=True,
    )

    def _on_closed() -> None:
        server.should_exit = True

    window.events.closed += _on_closed
    webview.start(debug=False)

    # Đảm bảo tắt server nền dứt điểm sau khi đóng cửa sổ
    server.should_exit = True
    server_thread.join(timeout=2.0)


if __name__ == "__main__":
    main()
