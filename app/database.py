"""Quản lý cơ sở dữ liệu SQLite cục bộ (./data/app_data.db) cho AutoFormat Văn Bản."""

from __future__ import annotations

import json
import sqlite3
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Any, Iterator


DEFAULT_SETTINGS: dict[str, Any] = {
    "governing_agency": "BỘ TƯ LỆNH TP. HỒ CHÍ MINH",
    "issuing_agency": "BAN CHỈ HUY QUÂN SỰ XÃ PHƯỚC HẢI",
    "location_name": "Phước Hải",
    "default_font_size": 14,
    "default_recipients": "- Đảng ủy, UBND xã Phước Hải;\n- Lưu: VT, BCH.",
}

DEFAULT_SIGNERS: list[dict[str, Any]] = [
    {
        "position_title": "CHỈ HUY TRƯỞNG",
        "full_name": "Nguyễn Văn A",
        "is_default": 1,
    },
    {
        "position_title": "KT. CHỈ HUY TRƯỞNG / PHÓ CHỈ HUY TRƯỞNG",
        "full_name": "Trần Văn B",
        "is_default": 0,
    },
    {
        "position_title": "CHÍNH TRỊ VIÊN",
        "full_name": "Lê Văn C",
        "is_default": 0,
    },
]


class LocalDatabase:
    """Quản lý kết nối và thao tác CRUD với SQLite tại ./data/app_data.db."""

    def __init__(self, app_dir: Path) -> None:
        self.app_dir = Path(app_dir).resolve()
        self.data_dir = self.app_dir / "data"
        self.outputs_dir = self.data_dir / "outputs"
        self.db_path = self.data_dir / "app_data.db"

        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.outputs_dir.mkdir(parents=True, exist_ok=True)
        self._init_schema()

    @contextmanager
    def _connect(self) -> Iterator[sqlite3.Connection]:
        conn = sqlite3.connect(str(self.db_path), check_same_thread=False)
        conn.row_factory = sqlite3.Row
        try:
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def _init_schema(self) -> None:
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS app_meta (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS agency_settings (
                    id INTEGER PRIMARY KEY CHECK (id = 1),
                    governing_agency TEXT NOT NULL DEFAULT '',
                    issuing_agency TEXT NOT NULL,
                    location_name TEXT NOT NULL,
                    default_font_size INTEGER NOT NULL DEFAULT 14,
                    default_recipients TEXT NOT NULL DEFAULT '',
                    updated_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS signers (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    position_title TEXT NOT NULL,
                    full_name TEXT NOT NULL,
                    is_default INTEGER NOT NULL DEFAULT 0,
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS format_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    original_filename TEXT NOT NULL,
                    output_filename TEXT NOT NULL,
                    output_rel_path TEXT NOT NULL,
                    doc_type TEXT NOT NULL DEFAULT '',
                    doc_number TEXT NOT NULL DEFAULT '',
                    summary TEXT NOT NULL DEFAULT '',
                    fixes_json TEXT NOT NULL DEFAULT '[]',
                    source_mode TEXT NOT NULL DEFAULT 'docx',
                    created_at TEXT NOT NULL
                );
                """
            )

            # Khởi tạo cấu hình cơ quan mặc định nếu chưa có
            existing_settings = conn.execute(
                "SELECT id FROM agency_settings WHERE id = 1"
            ).fetchone()
            if not existing_settings:
                conn.execute(
                    """
                    INSERT INTO agency_settings (
                        id, governing_agency, issuing_agency, location_name,
                        default_font_size, default_recipients, updated_at
                    ) VALUES (1, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        DEFAULT_SETTINGS["governing_agency"],
                        DEFAULT_SETTINGS["issuing_agency"],
                        DEFAULT_SETTINGS["location_name"],
                        DEFAULT_SETTINGS["default_font_size"],
                        DEFAULT_SETTINGS["default_recipients"],
                        now,
                    ),
                )

            # Khởi tạo danh sách cán bộ ký mẫu chỉ 1 lần duy nhất khi DB mới tạo
            seeded = conn.execute(
                "SELECT value FROM app_meta WHERE key = 'seeded_signers'"
            ).fetchone()
            if not seeded:
                signer_count = conn.execute("SELECT COUNT(*) FROM signers").fetchone()[0]
                if signer_count == 0:
                    for item in DEFAULT_SIGNERS:
                        conn.execute(
                            """
                            INSERT INTO signers (position_title, full_name, is_default, created_at)
                            VALUES (?, ?, ?, ?)
                            """,
                            (
                                item["position_title"],
                                item["full_name"],
                                item["is_default"],
                                now,
                            ),
                        )
                conn.execute(
                    "INSERT OR REPLACE INTO app_meta (key, value) VALUES ('seeded_signers', '1')"
                )
            conn.commit()

    # ------------------------------------------------------------------
    # Agency Settings
    # ------------------------------------------------------------------
    def get_agency_settings(self) -> dict[str, Any]:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM agency_settings WHERE id = 1"
            ).fetchone()
        return dict(row) if row else dict(DEFAULT_SETTINGS)

    def update_agency_settings(
        self,
        governing_agency: str,
        issuing_agency: str,
        location_name: str,
        default_font_size: int,
        default_recipients: str,
    ) -> dict[str, Any]:
        font_size = 13 if int(default_font_size) == 13 else 14
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE agency_settings
                SET governing_agency = ?,
                    issuing_agency = ?,
                    location_name = ?,
                    default_font_size = ?,
                    default_recipients = ?,
                    updated_at = ?
                WHERE id = 1
                """,
                (
                    governing_agency.strip(),
                    issuing_agency.strip() or DEFAULT_SETTINGS["issuing_agency"],
                    location_name.strip() or DEFAULT_SETTINGS["location_name"],
                    font_size,
                    default_recipients.strip(),
                    now,
                ),
            )
            conn.commit()
        return self.get_agency_settings()

    # ------------------------------------------------------------------
    # Signers
    # ------------------------------------------------------------------
    def list_signers(self) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT * FROM signers ORDER BY is_default DESC, id ASC"
            ).fetchall()
        return [dict(r) for r in rows]

    def get_signer(self, signer_id: int) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM signers WHERE id = ?", (signer_id,)
            ).fetchone()
        return dict(row) if row else None

    def create_signer(
        self, position_title: str, full_name: str, is_default: bool = False
    ) -> dict[str, Any]:
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._connect() as conn:
            if is_default:
                conn.execute("UPDATE signers SET is_default = 0")
            cur = conn.execute(
                """
                INSERT INTO signers (position_title, full_name, is_default, created_at)
                VALUES (?, ?, ?, ?)
                """,
                (
                    position_title.strip().upper(),
                    full_name.strip(),
                    1 if is_default else 0,
                    now,
                ),
            )
            new_id = cur.lastrowid
            conn.commit()
        return self.get_signer(int(new_id))  # type: ignore[return-value]

    def update_signer(
        self,
        signer_id: int,
        position_title: str,
        full_name: str,
        is_default: bool = False,
    ) -> dict[str, Any] | None:
        existing = self.get_signer(signer_id)
        if not existing:
            return None
        with self._connect() as conn:
            if is_default:
                conn.execute("UPDATE signers SET is_default = 0")
            conn.execute(
                """
                UPDATE signers
                SET position_title = ?,
                    full_name = ?,
                    is_default = ?
                WHERE id = ?
                """,
                (
                    position_title.strip().upper(),
                    full_name.strip(),
                    1 if is_default else 0,
                    signer_id,
                ),
            )
            conn.commit()
        return self.get_signer(signer_id)

    def delete_signer(self, signer_id: int) -> bool:
        with self._connect() as conn:
            cur = conn.execute("DELETE FROM signers WHERE id = ?", (signer_id,))
            conn.commit()
            return cur.rowcount > 0

    # ------------------------------------------------------------------
    # Format History
    # ------------------------------------------------------------------
    def add_history(
        self,
        original_filename: str,
        output_filename: str,
        output_rel_path: str,
        doc_type: str,
        doc_number: str,
        summary: str,
        fixes_applied: list[str],
        source_mode: str,
    ) -> dict[str, Any]:
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        fixes_json = json.dumps(fixes_applied, ensure_ascii=False)
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO format_history (
                    original_filename, output_filename, output_rel_path,
                    doc_type, doc_number, summary, fixes_json, source_mode, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    original_filename,
                    output_filename,
                    output_rel_path,
                    doc_type,
                    doc_number,
                    summary,
                    fixes_json,
                    source_mode,
                    now,
                ),
            )
            new_id = cur.lastrowid
            conn.commit()
        return self.get_history_item(int(new_id))  # type: ignore[return-value]

    def _hydrate_history_row(self, row: sqlite3.Row) -> dict[str, Any]:
        item = dict(row)
        try:
            item["fixes_applied"] = json.loads(item.get("fixes_json", "[]"))
        except json.JSONDecodeError:
            item["fixes_applied"] = []
        abs_path = (self.app_dir / item["output_rel_path"]).resolve()
        item["output_abs_path"] = str(abs_path)
        item["file_exists"] = abs_path.is_file()
        return item

    def list_history(self, limit: int = 200) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT * FROM format_history ORDER BY id DESC LIMIT ?", (limit,)
            ).fetchall()
        return [self._hydrate_history_row(r) for r in rows]

    def get_history_item(self, history_id: int) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM format_history WHERE id = ?", (history_id,)
            ).fetchone()
        return self._hydrate_history_row(row) if row else None

    def delete_history_item(self, history_id: int, delete_file: bool = True) -> bool:
        item = self.get_history_item(history_id)
        if not item:
            return False
        if delete_file:
            abs_path = (self.app_dir / item["output_rel_path"]).resolve()
            # Chỉ xóa nếu file nằm trong outputs_dir để an toàn tuyệt đối
            try:
                if abs_path.is_file() and self.outputs_dir.resolve() in abs_path.parents:
                    abs_path.unlink()
            except OSError:
                pass
        with self._connect() as conn:
            cur = conn.execute("DELETE FROM format_history WHERE id = ?", (history_id,))
            conn.commit()
            return cur.rowcount > 0

    def clear_history(self, delete_files: bool = True) -> int:
        items = self.list_history(limit=10000)
        if delete_files:
            for item in items:
                abs_path = (self.app_dir / item["output_rel_path"]).resolve()
                try:
                    if abs_path.is_file() and self.outputs_dir.resolve() in abs_path.parents:
                        abs_path.unlink()
                except OSError:
                    pass
        with self._connect() as conn:
            cur = conn.execute("DELETE FROM format_history")
            conn.commit()
            return cur.rowcount
