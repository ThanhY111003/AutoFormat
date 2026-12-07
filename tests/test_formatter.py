"""Kiểm thử tự động cho SQLite Database và Engine chuẩn hóa Nghị định 30/2020/NĐ-CP."""

from __future__ import annotations

import io
import tempfile
import unittest
from pathlib import Path

import unittest.mock
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt

from app.database import LocalDatabase
from app.formatter_engine import FormatOptions, convert_doc_to_docx, format_decree30_date, format_document


class TestDatabase(unittest.TestCase):
    def test_init_and_crud(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            db = LocalDatabase(Path(tmp))
            self.assertTrue((Path(tmp) / "data" / "app_data.db").is_file())
            self.assertTrue((Path(tmp) / "data" / "outputs").is_dir())

            settings = db.get_agency_settings()
            self.assertEqual(settings["issuing_agency"], "BAN CHỈ HUY QUÂN SỰ XÃ PHƯỚC HẢI")
            self.assertEqual(settings["location_name"], "Phước Hải")
            self.assertEqual(settings["default_font_size"], 14)

            updated = db.update_agency_settings(
                governing_agency="",
                issuing_agency="BAN CHỈ HUY QUÂN SỰ XÃ PHƯỚC HẢI",
                location_name="Phước Hải",
                default_font_size=13,
                default_recipients="- Lưu: VT.",
            )
            self.assertEqual(updated["default_font_size"], 13)
            self.assertEqual(updated["governing_agency"], "")

            signers = db.list_signers()
            self.assertGreaterEqual(len(signers), 3)

            created = db.create_signer("CHÍNH TRỊ VIÊN PHÓ", "Phạm Văn D", is_default=True)
            self.assertEqual(created["position_title"], "CHÍNH TRỊ VIÊN PHÓ")
            self.assertEqual(created["is_default"], 1)

            self.assertTrue(db.delete_signer(created["id"]))


class TestFormatterEngine(unittest.TestCase):
    def test_decree30_date_padding(self) -> None:
        self.assertEqual(
            format_decree30_date(5, 1, 2026, "Phước Hải"),
            "Phước Hải, ngày 05 tháng 01 năm 2026",
        )
        self.assertEqual(
            format_decree30_date(9, 2, 2026, "Phước Hải"),
            "Phước Hải, ngày 09 tháng 02 năm 2026",
        )
        self.assertEqual(
            format_decree30_date(7, 3, 2026, "Phước Hải"),
            "Phước Hải, ngày 07 tháng 3 năm 2026",
        )
        self.assertEqual(
            format_decree30_date(15, 12, 2026, "Phước Hải"),
            "Phước Hải, ngày 15 tháng 12 năm 2026",
        )

    def test_format_raw_text_document(self) -> None:
        raw = "\n".join(
            [
                "BÁO CÁO",
                "Kết quả công tác tháng 1 năm 2026",
                "",
                "",
                "Căn cứ Kế hoạch số 01/KH-BCH ngày 02/01/2026;",
                "I. KẾT QUẢ THỰC HIỆN",
                "1. Công tác trực sẵn sàng chiến đấu   được duy trì nghiêm túc – chặt chẽ.",
                "Đơn vị đã hoàn thành tốt nhiệm vụ được giao.",
            ]
        )
        opts = FormatOptions(
            doc_date_override="2026-02-05",
            signer_position="KT. CHỈ HUY TRƯỞNG / PHÓ CHỈ HUY TRƯỞNG",
            signer_name="Trần Văn B",
        )
        res = format_document(source_bytes=None, raw_text=raw, options=opts)

        self.assertEqual(res.doc_type, "BÁO CÁO")
        self.assertEqual(res.summary, "Kết quả công tác tháng 1 năm 2026")
        self.assertEqual(res.formatted_date, "Phước Hải, ngày 05 tháng 02 năm 2026")

        out_doc = Document(io.BytesIO(res.output_bytes))
        sec = out_doc.sections[0]
        self.assertAlmostEqual(sec.page_width.mm, 210, delta=0.5)
        self.assertAlmostEqual(sec.page_height.mm, 297, delta=0.5)
        self.assertAlmostEqual(sec.top_margin.mm, 20, delta=0.5)
        self.assertAlmostEqual(sec.bottom_margin.mm, 20, delta=0.5)
        self.assertAlmostEqual(sec.left_margin.mm, 30, delta=0.5)
        self.assertAlmostEqual(sec.right_margin.mm, 15, delta=0.5)
        self.assertTrue(sec.different_first_page_header_footer)

        # Kiểm tra bảng Quốc hiệu (đầu) & bảng Nơi nhận/Chữ ký (cuối)
        self.assertGreaterEqual(len(out_doc.tables), 2)
        hdr_tbl = out_doc.tables[0]
        self.assertIn("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", hdr_tbl.cell(0, 1).text)
        self.assertIn("BAN CHỈ HUY QUÂN SỰ XÃ PHƯỚC HẢI", hdr_tbl.cell(0, 0).text)

        sig_tbl = out_doc.tables[-1]
        self.assertIn("Nơi nhận:", sig_tbl.cell(0, 0).text)
        self.assertIn("KT. CHỈ HUY TRƯỞNG", sig_tbl.cell(0, 1).text)
        self.assertIn("PHÓ CHỈ HUY TRƯỞNG", sig_tbl.cell(0, 1).text)
        self.assertIn("Trần Văn B", sig_tbl.cell(0, 1).text)

        # Kiểm tra ký hiệu kết thúc ./. và chuẩn hóa khoảng trắng/in đậm/in nghiêng
        texts = [p.text for p in out_doc.paragraphs if p.text.strip()]
        self.assertTrue(any(t.endswith("./.") for t in texts))

        can_cu_para = next(p for p in out_doc.paragraphs if p.text.startswith("Căn cứ"))
        self.assertTrue(can_cu_para.runs[0].italic)
        self.assertEqual(can_cu_para.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)

        heading_para = next(p for p in out_doc.paragraphs if p.text.startswith("I. KẾT QUẢ"))
        self.assertTrue(heading_para.runs[0].bold)

    def test_preserve_content_table_from_docx(self) -> None:
        src = Document()
        src.add_paragraph("KẾ HOẠCH")
        src.add_paragraph("Tổ chức trực sẵn sàng chiến đấu")
        src.add_paragraph("1. Bảng phân công trực")
        tbl = src.add_table(rows=2, cols=2)
        tbl.cell(0, 0).text = "STT"
        tbl.cell(0, 1).text = "Họ và tên"
        tbl.cell(1, 0).text = "1"
        tbl.cell(1, 1).text = "Nguyễn Văn A"
        src.add_paragraph("Đề nghị các đồng chí thực hiện nghiêm túc.")

        buf = io.BytesIO()
        src.save(buf)

        res = format_document(source_bytes=buf.getvalue(), raw_text=None, options=FormatOptions())
        out_doc = Document(io.BytesIO(res.output_bytes))

        # 3 bảng: Header + Bảng nội dung được bảo toàn + Bảng chữ ký
        self.assertEqual(len(out_doc.tables), 3)
        preserved = out_doc.tables[1]
        self.assertEqual(preserved.cell(1, 1).text, "Nguyễn Văn A")
        self.assertEqual(preserved.cell(0, 0).paragraphs[0].runs[0].font.name, "Times New Roman")
        self.assertEqual(preserved.cell(0, 0).paragraphs[0].runs[0].font.size, Pt(13))

    def test_format_dotx_source_uses_docx_reader(self) -> None:
        src = Document()
        src.add_paragraph("BÁO CÁO")
        src.add_paragraph("Kết quả công tác")
        buf = io.BytesIO()
        src.save(buf)

        res = format_document(
            source_bytes=buf.getvalue(),
            raw_text=None,
            options=FormatOptions(),
            source_filename="mau.dotx",
        )

        self.assertEqual(res.doc_type, "BÁO CÁO")
        self.assertTrue(res.output_bytes.startswith(b"PK"))

    def test_convert_doc_to_docx_with_mocked_libreoffice(self) -> None:
        def fake_run(args, **kwargs):
            out_dir = Path(args[args.index("--outdir") + 1])
            (out_dir / "source.docx").write_bytes(b"converted-docx")
            return unittest.mock.Mock(returncode=0, stderr=b"")

        with unittest.mock.patch(
            "app.formatter_engine._find_soffice_executable",
            return_value="/fake/soffice",
        ), unittest.mock.patch(
            "app.formatter_engine.subprocess.run",
            side_effect=fake_run,
        ):
            converted = convert_doc_to_docx(b"legacy-doc", "source.doc")

        self.assertEqual(converted, b"converted-docx")

    def test_legacy_doc_signature_detected_when_extension_is_docx(self) -> None:
        from app.formatter_engine import _is_legacy_doc_bytes

        self.assertTrue(_is_legacy_doc_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"legacy"))
        self.assertFalse(_is_legacy_doc_bytes(b"PK\x03\x04" + b"docx"))


if __name__ == "__main__":
    unittest.main()
