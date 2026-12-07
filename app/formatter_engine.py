"""Core Engine chuẩn hóa văn bản hành chính theo Nghị định 30/2020/NĐ-CP."""

from __future__ import annotations

import copy
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Mm, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph


# Bản đồ tên loại văn bản -> ký hiệu viết tắt mặc định của BCHQS xã Phước Hải
DOC_TYPE_KEYWORDS: dict[str, str] = {
    "CÔNG VĂN": "CV-BCH",
    "BÁO CÁO": "BC-BCH",
    "TỜ TRÌNH": "TTr-BCH",
    "KẾ HOẠCH": "KH-BCH",
    "QUYẾT ĐỊNH": "QĐ-BCH",
    "THÔNG BÁO": "TB-BCH",
    "GIẤY MỜI": "GM-BCH",
    "BIÊN BẢN": "BB-BCH",
    "CHƯƠNG TRÌNH": "CTr-BCH",
    "HƯỚNG DẪN": "HD-BCH",
    "PHƯƠNG ÁN": "PA-BCH",
    "QUY CHẾ": "QC-BCH",
}

ROMAN_OR_NUM_HEADING_RE = re.compile(
    r"^(?:[IVXLCDM]{1,6}\.\s+\S|\d{1,2}(?:\.\d{1,2}){0,2}\.\s+\S|(?:Phần|Chương|Điều|Mục)\s+[IVXLCDM\d]+\b)",
    re.IGNORECASE,
)

DATE_FULL_RE = re.compile(
    r"(?:(?P<loc>[^,\n]{2,50}),\s*)?ngày\s+(?P<day>\d{1,2}|\.{2,}|\s+)\s*tháng\s+(?P<month>\d{1,2}|\.{2,}|\s+)\s*năm\s+(?P<year>\d{4}|\.{2,})",
    re.IGNORECASE,
)

DOC_NUMBER_RE = re.compile(
    r"^Số\s*:?\s*(?P<num>.+)$",
    re.IGNORECASE,
)


def _strip_accents_upper(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    no_accents = "".join(ch for ch in nfkd if not unicodedata.combining(ch))
    return no_accents.replace("Đ", "D").replace("đ", "d").upper().strip()


# Map không dấu -> có dấu chuẩn để nhận diện kể cả khi người dùng gõ thiếu dấu nhẹ hoặc viết hoa/thường
_NORMALIZED_DOC_TYPES: dict[str, str] = {
    _strip_accents_upper(k): k for k in DOC_TYPE_KEYWORDS
}


@dataclass
class FormatOptions:
    governing_agency: str = "BỘ TƯ LỆNH TP. HỒ CHÍ MINH"
    issuing_agency: str = "BAN CHỈ HUY QUÂN SỰ XÃ PHƯỚC HẢI"
    location_name: str = "Phước Hải"
    body_font_size: int = 14
    doc_type_override: str = "AUTO"
    doc_number_override: str = ""
    doc_date_override: str = ""  # YYYY-MM-DD hoặc dd/mm/yyyy hoặc rỗng
    auto_today_if_no_date: bool = True
    signer_position: str = "CHỈ HUY TRƯỞNG"
    signer_name: str = "Nguyễn Văn A"
    recipients_text: str = "- Đảng ủy, UBND xã Phước Hải;\n- Lưu: VT, BCH."


@dataclass
class FormatResult:
    output_bytes: bytes
    doc_type: str
    doc_number: str
    summary: str
    formatted_date: str
    fixes_applied: list[str] = field(default_factory=list)


@dataclass
class BodyItem:
    kind: str  # "paragraph" | "table"
    text: str = ""
    table_element: Any = None


def format_decree30_date(day: int, month: int, year: int, location: str) -> str:
    """Định dạng ngày theo NĐ 30/2020/NĐ-CP: thêm 0 trước ngày < 10 và tháng 1, 2."""
    day_str = f"{day:02d}" if day < 10 else str(day)
    month_str = f"{month:02d}" if month in (1, 2) else str(month)
    loc = location.strip() or "Phước Hải"
    return f"{loc}, ngày {day_str} tháng {month_str} năm {year}"


def _parse_user_date(date_input: str, location: str) -> str | None:
    raw = date_input.strip()
    if not raw:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            dt = datetime.strptime(raw, fmt)
            return format_decree30_date(dt.day, dt.month, dt.year, location)
        except ValueError:
            continue
    m = DATE_FULL_RE.search(raw)
    if m and m.group("day").isdigit() and m.group("month").isdigit() and m.group("year").isdigit():
        return format_decree30_date(
            int(m.group("day")), int(m.group("month")), int(m.group("year")), location
        )
    return None


def _clean_text_line(text: str, stats: dict[str, int]) -> str:
    cleaned = text.replace("\u00a0", " ").replace("\r", "")
    # Chuẩn hóa dấu gạch nối đặc biệt (en-dash, em-dash, --)
    new_cleaned = re.sub(r"\s*[–—]\s*", " - ", cleaned)
    new_cleaned = re.sub(r"(?<!\S)--+(?!\S)", "-", new_cleaned)
    if new_cleaned != cleaned:
        stats["dashes_normalized"] += 1
        cleaned = new_cleaned

    # Chuẩn hóa đầu dòng gạch đầu dòng "-Mục" -> "- Mục"
    cleaned = re.sub(r"^\s*[-•●▪]\s*", "- ", cleaned)

    # Xóa khoảng trắng kép và tab thừa
    collapsed = re.sub(r"[ \t]{2,}", " ", cleaned).strip()
    if collapsed != cleaned.strip():
        stats["double_spaces_removed"] += 1
    return collapsed


def _set_run_font(
    run: Any,
    size_pt: float,
    bold: bool | None = None,
    italic: bool | None = None,
    font_name: str = "Times New Roman",
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.color.rgb = RGBColor(0, 0, 0)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic

    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)


def _set_table_borderless(table: Table) -> None:
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is not None:
        tblPr.remove(borders)
    borders_xml = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders_xml)


def _set_cell_margins(cell: Any, top: int = 20, bottom: int = 20, left: int = 60, right: int = 60) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is not None:
        tcPr.remove(tcMar)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _add_short_horizontal_rule(
    container: Any,
    left_indent_mm: float,
    right_indent_mm: float,
    space_after_pt: float = 4,
) -> Paragraph:
    p = container.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.left_indent = Mm(left_indent_mm)
    pf.right_indent = Mm(right_indent_mm)
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(space_after_pt)
    pf.line_spacing = Pt(2)

    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        '<w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/>'
        "</w:pBdr>"
    )
    pPr.append(pBdr)
    run = p.add_run("")
    _set_run_font(run, 2)
    return p


def _add_page_number_field(paragraph: Paragraph, size_pt: float = 13) -> None:
    """Chèn trường PAGE của Word vào header để tự động đánh số trang 13pt."""
    def _make_run_with_rpr() -> OxmlElement:
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        rFonts = OxmlElement("w:rFonts")
        rFonts.set(qn("w:ascii"), "Times New Roman")
        rFonts.set(qn("w:hAnsi"), "Times New Roman")
        rFonts.set(qn("w:cs"), "Times New Roman")
        rFonts.set(qn("w:eastAsia"), "Times New Roman")
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(int(size_pt * 2)))
        szCs = OxmlElement("w:szCs")
        szCs.set(qn("w:val"), str(int(size_pt * 2)))
        rPr.append(rFonts)
        rPr.append(sz)
        rPr.append(szCs)
        r.append(rPr)
        return r

    r_begin = _make_run_with_rpr()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin.append(fld_begin)

    r_instr = _make_run_with_rpr()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    r_instr.append(instr)

    r_sep = _make_run_with_rpr()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep.append(fld_sep)

    r_val = _make_run_with_rpr()
    t = OxmlElement("w:t")
    t.text = "2"
    r_val.append(t)

    r_end = _make_run_with_rpr()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end.append(fld_end)

    for node in (r_begin, r_instr, r_sep, r_val, r_end):
        paragraph._p.append(node)


def _is_header_layout_table(table: Table) -> bool:
    text_all = " ".join(
        cell.text.strip() for row in table.rows for cell in row.cells
    )
    norm = _strip_accents_upper(text_all)
    return (
        "CONG HOA XA HOI CHU NGHIA VIET NAM" in norm
        or "DOC LAP - TU DO - HANH PHUC" in norm
        or ("BAN CHI HUY" in norm and "SO:" in norm)
    )


def _is_signature_layout_table(table: Table) -> bool:
    text_all = " ".join(
        cell.text.strip() for row in table.rows for cell in row.cells
    )
    norm = _strip_accents_upper(text_all)
    has_recipients = "NOI NHAN" in norm
    has_signer = any(
        kw in norm
        for kw in (
            "CHI HUY TRUONG",
            "CHINH TRI VIEN",
            "CHU TICH",
            "GIAM DOC",
            "TRUONG BAN",
            "KT.",
            "TM.",
        )
    )
    return len(table.columns) == 2 and (has_recipients or has_signer)


def _extract_metadata_from_header_table(table: Table) -> tuple[str, str]:
    """Trích xuất (doc_number, raw_date_str) từ bảng Quốc hiệu cũ nếu có."""
    doc_num = ""
    raw_date = ""
    for row in table.rows:
        for cell in row.cells:
            for line in cell.text.splitlines():
                s = line.strip()
                if not s:
                    continue
                m_num = DOC_NUMBER_RE.match(s)
                if m_num and not doc_num:
                    doc_num = m_num.group("num").strip()
                m_date = DATE_FULL_RE.search(s)
                if m_date and not raw_date:
                    raw_date = s
    return doc_num, raw_date


def _match_doc_type_line(line: str) -> tuple[str | None, str]:
    """Kiểm tra dòng có bắt đầu bằng tên loại văn bản không. Trả về (doc_type, phần dư)."""
    stripped = line.strip().rstrip(":")
    norm = _strip_accents_upper(stripped)
    for norm_kw, canonical_kw in _NORMALIZED_DOC_TYPES.items():
        if norm == norm_kw:
            return canonical_kw, ""
        if norm.startswith(norm_kw + " "):
            # Lấy phần dư theo độ dài gốc
            words_kw = len(canonical_kw.split())
            parts = stripped.split(None, words_kw)
            remainder = parts[words_kw].strip() if len(parts) > words_kw else ""
            return canonical_kw, remainder
    return None, ""


def _is_can_cu_line(text: str) -> bool:
    norm = _strip_accents_upper(text)
    return norm.startswith("CAN CU ")


def _is_heading_line(text: str) -> bool:
    # Tránh bắt nhầm số năm hoặc số thập phân ở đầu dòng
    if re.match(r"^\d{3,4}\.", text):
        return False
    return bool(ROMAN_OR_NUM_HEADING_RE.match(text))


def _is_noise_header_line(line: str, issuing_agency: str, governing_agency: str) -> bool:
    norm = _strip_accents_upper(line)
    if not norm:
        return True
    if "CONG HOA XA HOI CHU NGHIA VIET NAM" in norm:
        return True
    if "DOC LAP - TU DO - HANH PHUC" in norm or "DOC LAP – TU DO – HANH PHUC" in norm:
        return True
    if issuing_agency and _strip_accents_upper(issuing_agency) in norm:
        return True
    if governing_agency and _strip_accents_upper(governing_agency) in norm:
        return True
    if re.fullmatch(r"[-_=─━]{3,}", norm):
        return True
    return False


def _extract_body_items_from_docx(
    docx_bytes: bytes, stats: dict[str, int]
) -> tuple[list[BodyItem], str, str]:
    doc = Document(io.BytesIO(docx_bytes))
    items: list[BodyItem] = []
    detected_doc_num = ""
    detected_date_str = ""

    body = doc.element.body
    children = list(body)
    total_children = len(children)

    for idx, child in enumerate(children):
        tag = child.tag
        if tag.endswith("}p"):
            para = Paragraph(child, doc)
            cleaned = _clean_text_line(para.text, stats)
            if not cleaned:
                stats["empty_lines_removed"] += 1
                continue
            items.append(BodyItem(kind="paragraph", text=cleaned))
        elif tag.endswith("}tbl"):
            tbl = Table(child, doc)
            if idx < 4 and _is_header_layout_table(tbl):
                d_num, d_date = _extract_metadata_from_header_table(tbl)
                if d_num and not detected_doc_num:
                    detected_doc_num = d_num
                if d_date and not detected_date_str:
                    detected_date_str = d_date
                stats["replaced_old_header_table"] += 1
                continue
            if idx >= max(0, total_children - 4) and _is_signature_layout_table(tbl):
                stats["replaced_old_footer_table"] += 1
                continue
            items.append(BodyItem(kind="table", table_element=copy.deepcopy(tbl._tbl)))
            stats["preserved_tables"] += 1

    return items, detected_doc_num, detected_date_str


def _extract_body_items_from_text(raw_text: str, stats: dict[str, int]) -> list[BodyItem]:
    items: list[BodyItem] = []
    for raw_line in raw_text.splitlines():
        cleaned = _clean_text_line(raw_line, stats)
        if not cleaned:
            stats["empty_lines_removed"] += 1
            continue
        items.append(BodyItem(kind="paragraph", text=cleaned))
    return items


def _strip_leading_and_trailing_boilerplate(
    items: list[BodyItem],
    options: FormatOptions,
    detected_doc_num: str,
    detected_date_str: str,
) -> tuple[list[BodyItem], str, str, str, str]:
    """
    Tách phần đầu (Cơ quan, Quốc hiệu, Số, Ngày, Loại VB, Trích yếu) và phần cuối (Nơi nhận, Chữ ký)
    khỏi danh sách nội dung chính.
    """
    working = list(items)

    # 1. Quét phần đầu (tối đa 10 đoạn đầu tiên trước bảng biểu)
    scan_limit = min(10, len(working))
    keep_from = 0
    for i in range(scan_limit):
        item = working[i]
        if item.kind != "paragraph":
            break
        txt = item.text
        if _is_noise_header_line(txt, options.issuing_agency, options.governing_agency):
            keep_from = i + 1
            continue
        m_num = DOC_NUMBER_RE.match(txt)
        if m_num:
            if not detected_doc_num:
                detected_doc_num = m_num.group("num").strip()
            keep_from = i + 1
            continue
        m_date = DATE_FULL_RE.search(txt)
        if m_date and len(txt) < 85:
            if not detected_date_str:
                detected_date_str = txt
            keep_from = i + 1
            continue
        break

    working = working[keep_from:]

    # 2. Quét phần cuối để gỡ bỏ Nơi nhận / Chữ ký cũ nếu có trong đoạn văn bản thô
    noi_nhan_idx = -1
    start_tail = max(0, len(working) - 18)
    for i in range(start_tail, len(working)):
        if working[i].kind == "paragraph":
            norm = _strip_accents_upper(working[i].text)
            if norm.startswith("NOI NHAN:") or norm == "NOI NHAN":
                noi_nhan_idx = i
                break

    if noi_nhan_idx != -1:
        working = working[:noi_nhan_idx]
    else:
        # Nếu không có "Nơi nhận:" nhưng cuối văn bản là chức danh + tên người ký cũ
        while working and working[-1].kind == "paragraph":
            tail_norm = _strip_accents_upper(working[-1].text)
            if any(
                kw in tail_norm
                for kw in ("CHI HUY TRUONG", "CHINH TRI VIEN", "KT.", "TM.")
            ) and len(tail_norm) < 70:
                working.pop()
                continue
            break

    # 3. Nhận diện Tên loại văn bản & Trích yếu ở đầu phần nội dung
    doc_type = ""
    summary = ""

    if working and working[0].kind == "paragraph":
        matched_type, remainder = _match_doc_type_line(working[0].text)
        if matched_type:
            doc_type = matched_type
            working.pop(0)
            if remainder:
                summary = remainder
            elif working and working[0].kind == "paragraph":
                cand = working[0].text
                if not _is_can_cu_line(cand) and not _is_heading_line(cand) and len(cand) <= 220:
                    summary = working.pop(0).text
        else:
            # Nếu là Công văn dạng "V/v ..." ở đầu mà không ghi chữ CÔNG VĂN
            first_norm = _strip_accents_upper(working[0].text)
            if first_norm.startswith("V/V ") or first_norm.startswith("VE VIEC "):
                doc_type = "CÔNG VĂN"
                summary = working.pop(0).text

    # Áp dụng lựa chọn loại văn bản của người dùng nếu có
    if options.doc_type_override and options.doc_type_override != "AUTO":
        doc_type = options.doc_type_override.strip().upper()
        if not summary and working and working[0].kind == "paragraph":
            cand = working[0].text
            cand_norm = _strip_accents_upper(cand)
            is_salutation = cand_norm.startswith("KINH GUI")
            if (
                cand_norm.startswith("V/V ")
                or cand_norm.startswith("VE VIEC ")
                or (
                    not is_salutation
                    and len(cand) <= 160
                    and not _is_can_cu_line(cand)
                    and not _is_heading_line(cand)
                    and not cand.endswith(".")
                )
            ):
                summary = working.pop(0).text

    if not doc_type:
        doc_type = "CÔNG VĂN"

    return working, detected_doc_num, detected_date_str, doc_type, summary


def _resolve_doc_number(detected: str, override: str, doc_type: str) -> str:
    raw = (override or detected or "").strip()
    suffix = DOC_TYPE_KEYWORDS.get(doc_type, "CV-BCH")
    if raw:
        raw = re.sub(r"^Số\s*:?\s*", "", raw, flags=re.IGNORECASE).strip()
        raw = re.sub(r"\s*/\s*", "/", raw)
        return f"Số: {raw}" if raw else f"Số: .../{suffix}"
    return f"Số: .../{suffix}"


def _resolve_formatted_date(
    detected_date_str: str, options: FormatOptions
) -> str:
    loc = options.location_name.strip() or "Phước Hải"
    # Ưu tiên ngày người dùng nhập trên giao diện
    if options.doc_date_override.strip():
        parsed = _parse_user_date(options.doc_date_override, loc)
        if parsed:
            return parsed

    # Thứ hai: ngày bóc tách được từ văn bản gốc
    if detected_date_str:
        m = DATE_FULL_RE.search(detected_date_str)
        if m:
            d, mo, y = m.group("day"), m.group("month"), m.group("year")
            if d.isdigit() and mo.isdigit() and y.isdigit():
                return format_decree30_date(int(d), int(mo), int(y), loc)

    # Thứ ba: tự động lấy ngày hôm nay nếu bật tùy chọn
    if options.auto_today_if_no_date:
        now = datetime.now()
        return format_decree30_date(now.day, now.month, now.year, loc)

    return f"{loc}, ngày ... tháng ... năm ..."


def _format_preserved_table(tbl_element: Any, table_font_size: int, parent_doc: Document) -> None:
    """Chuẩn hóa font chữ trong bảng biểu có sẵn về Times New Roman cỡ 12-13pt."""
    table = Table(tbl_element, parent_doc)
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                for run in p.runs:
                    _set_run_font(
                        run,
                        table_font_size,
                        bold=run.bold,
                        italic=run.italic,
                    )


def _format_body_paragraph(
    doc: Document,
    text: str,
    body_size: int,
    stats: dict[str, int],
) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.first_line_indent = Cm(1.27)
    pf.line_spacing = 1.2
    pf.space_before = Pt(0)
    pf.space_after = Pt(6)

    if _is_can_cu_line(text):
        run = p.add_run(text)
        _set_run_font(run, body_size, bold=False, italic=True)
        stats["can_cu_italicized"] += 1
        return

    if _is_heading_line(text):
        # Nếu dòng có dạng "1. Tiêu đề ngắn: nội dung dài..." -> in đậm phần đề mục tới dấu ":"
        colon_idx = text.find(":")
        if 0 < colon_idx <= 80 and len(text) > 120:
            head_part = text[: colon_idx + 1]
            rest_part = text[colon_idx + 1 :]
            r1 = p.add_run(head_part)
            _set_run_font(r1, body_size, bold=True, italic=False)
            r2 = p.add_run(rest_part)
            _set_run_font(r2, body_size, bold=False, italic=False)
        else:
            run = p.add_run(text)
            _set_run_font(run, body_size, bold=True, italic=False)
        stats["headings_bolded"] += 1
        return

    run = p.add_run(text)
    _set_run_font(run, body_size, bold=False, italic=False)


def _append_ending_mark_if_needed(body_items: list[BodyItem], stats: dict[str, int]) -> None:
    """Tự động bổ sung ký hiệu kết thúc './.' ở cuối đoạn nội dung chính cuối cùng."""
    for item in reversed(body_items):
        if item.kind == "paragraph" and item.text.strip():
            txt = item.text.strip()
            if txt.endswith("./."):
                return
            if txt.endswith("."):
                item.text = txt[:-1] + "./."
            else:
                item.text = txt + "./."
            stats["ending_mark_added"] = 1
            return


_DOCX_PATCHED = False


def _patch_docx_frozen_templates() -> None:
    """Khắc phục lỗi python-docx tìm '..\\templates' khi đóng gói bằng PyInstaller."""
    global _DOCX_PATCHED
    if _DOCX_PATCHED or not getattr(sys, "frozen", False):
        return
    import docx

    templates_dir = Path(docx.__file__).resolve().parent / "templates"
    if not templates_dir.is_dir() and hasattr(sys, "_MEIPASS"):
        templates_dir = Path(sys._MEIPASS) / "docx" / "templates"  # type: ignore[attr-defined]

    def _read_tmpl(filename: str) -> bytes:
        return (templates_dir / filename).read_bytes()

    targets = [
        ("docx.parts.hdrftr", "HeaderPart", "_default_header_xml", "default-header.xml"),
        ("docx.parts.hdrftr", "FooterPart", "_default_footer_xml", "default-footer.xml"),
        ("docx.parts.styles", "StylesPart", "_default_styles_xml", "default-styles.xml"),
        ("docx.parts.settings", "SettingsPart", "_default_settings_xml", "default-settings.xml"),
        ("docx.parts.comments", "CommentsPart", "_default_comments_xml", "default-comments.xml"),
    ]
    for mod_name, cls_name, method_name, tmpl_file in targets:
        if not (templates_dir / tmpl_file).is_file():
            continue
        try:
            mod = __import__(mod_name, fromlist=[cls_name])
            cls = getattr(mod, cls_name, None)
            if cls is not None and hasattr(cls, method_name):
                setattr(
                    cls,
                    method_name,
                    classmethod(lambda _cls, f=tmpl_file: _read_tmpl(f)),
                )
        except ImportError:
            continue

    _DOCX_PATCHED = True


def _find_soffice_executable() -> str | None:
    """Tìm LibreOffice/Apache OpenOffice để chuyển .doc sang .docx."""
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found

    candidates: list[Path] = []
    if sys.platform.startswith("win"):
        program_files = (
            Path(os.environ.get("PROGRAMFILES", "C:/Program Files")),
            Path(os.environ.get("PROGRAMFILES(X86)", "C:/Program Files (x86)")),
        )
        for root in program_files:
            candidates.extend(
                (
                    root / "LibreOffice" / "program" / "soffice.exe",
                    root / "LibreOffice" / "program" / "python.exe",
                )
            )
    elif sys.platform == "darwin":
        candidates.extend(
            (
                Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
                Path("/Applications/Apache OpenOffice.app/Contents/MacOS/soffice"),
            )
        )
    else:
        candidates.extend(
            (
                Path("/usr/bin/soffice"),
                Path("/usr/bin/libreoffice"),
                Path("/usr/local/bin/soffice"),
            )
        )

    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    return None


def _is_legacy_doc_bytes(data: bytes) -> bool:
    """Nhận diện tệp DOC nhị phân ngay cả khi tên file bị đặt sai thành .docx."""
    return len(data) >= 8 and data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def _find_textutil_executable() -> str | None:
    candidate = shutil.which("textutil")
    if candidate:
        return candidate
    if sys.platform == "darwin" and Path("/usr/bin/textutil").is_file():
        return "/usr/bin/textutil"
    return None


def convert_doc_to_docx(doc_bytes: bytes, original_filename: str = "source.doc") -> bytes:
    """Chuyển tệp legacy .doc sang .docx bằng công cụ có sẵn trên máy."""
    with tempfile.TemporaryDirectory(prefix="autofmt_doc_") as tmp:
        tmp_dir = Path(tmp)
        source_path = tmp_dir / "source.doc"
        source_path.write_bytes(doc_bytes)

        soffice = _find_soffice_executable()
        if soffice:
            try:
                result = subprocess.run(
                    [soffice, "--headless", "--convert-to", "docx", "--outdir", str(tmp_dir), str(source_path)],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    timeout=90,
                    check=False,
                )
                converted = tmp_dir / "source.docx"
                if result.returncode == 0 and converted.is_file():
                    return converted.read_bytes()
            except (OSError, subprocess.TimeoutExpired):
                pass

        textutil = _find_textutil_executable()
        if textutil:
            converted = tmp_dir / "source.docx"
            try:
                result = subprocess.run(
                    [textutil, "-convert", "docx", "-output", str(converted), str(source_path)],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    timeout=90,
                    check=False,
                )
                if result.returncode == 0 and converted.is_file():
                    return converted.read_bytes()
            except (OSError, subprocess.TimeoutExpired):
                pass

        raise ValueError(
            "Không thể chuyển tệp Word legacy .doc sang .docx. "
            "Hãy mở file bằng Microsoft Word và Lưu As thành .docx, hoặc cài LibreOffice."
        )


def format_document(
    source_bytes: bytes | None,
    raw_text: str | None,
    options: FormatOptions,
    source_filename: str = "",
) -> FormatResult:
    """Thực thi chuẩn hóa văn bản thành file Word (.docx) chuẩn NĐ 30/2020/NĐ-CP."""
    _patch_docx_frozen_templates()

    if source_bytes is not None:
        filename_lower = source_filename.lower()
        if filename_lower.endswith(".doc") or _is_legacy_doc_bytes(source_bytes):
            source_bytes = convert_doc_to_docx(source_bytes, source_filename or "source.doc")

    stats: dict[str, int] = {
        "double_spaces_removed": 0,
        "empty_lines_removed": 0,
        "dashes_normalized": 0,
        "replaced_old_header_table": 0,
        "replaced_old_footer_table": 0,
        "preserved_tables": 0,
        "can_cu_italicized": 0,
        "headings_bolded": 0,
        "ending_mark_added": 0,
    }

    detected_doc_num = ""
    detected_date_str = ""

    if source_bytes is not None:
        raw_items, detected_doc_num, detected_date_str = _extract_body_items_from_docx(
            source_bytes, stats
        )
    elif raw_text is not None:
        raw_items = _extract_body_items_from_text(raw_text, stats)
    else:
        raise ValueError("Cần cung cấp file .docx hoặc văn bản thô để chuẩn hóa.")

    body_items, detected_doc_num, detected_date_str, doc_type, summary = (
        _strip_leading_and_trailing_boilerplate(
            raw_items, options, detected_doc_num, detected_date_str
        )
    )

    _append_ending_mark_if_needed(body_items, stats)

    body_size = 13 if int(options.body_font_size) == 13 else 14
    table_size = 12 if body_size == 13 else 13
    doc_number_line = _resolve_doc_number(
        detected_doc_num, options.doc_number_override, doc_type
    )
    formatted_date = _resolve_formatted_date(detected_date_str, options)

    # Khởi tạo Document mới chuẩn NĐ 30/2020/NĐ-CP
    doc = Document()
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(body_size)
    normal_rPr = normal_style.element.get_or_add_rPr()
    normal_rFonts = normal_rPr.find(qn("w:rFonts"))
    if normal_rFonts is None:
        normal_rFonts = OxmlElement("w:rFonts")
        normal_rPr.insert(0, normal_rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        normal_rFonts.set(qn(attr), "Times New Roman")

    # 1. Thiết lập khổ giấy A4 & Lề chuẩn NĐ 30
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(20)
    section.bottom_margin = Mm(20)
    section.left_margin = Mm(30)
    section.right_margin = Mm(15)
    section.header_distance = Mm(10)
    section.footer_distance = Mm(10)

    # Đánh số trang căn giữa lề trên 13pt, ẩn trang đầu
    section.different_first_page_header_footer = True
    header = section.header
    header_para = header.paragraphs[0]
    header_para.text = ""
    header_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    header_para.paragraph_format.space_before = Pt(0)
    header_para.paragraph_format.space_after = Pt(0)
    _add_page_number_field(header_para, size_pt=13)

    # 2. Dựng bảng Quốc hiệu - Tiêu ngữ (2 cột, không viền, tổng rộng 165mm)
    hdr_table = doc.add_table(rows=1, cols=2)
    hdr_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_table.autofit = False
    _set_table_borderless(hdr_table)

    col_left_w = Mm(70)
    col_right_w = Mm(95)
    hdr_table.columns[0].width = col_left_w
    hdr_table.columns[1].width = col_right_w

    cell_left = hdr_table.cell(0, 0)
    cell_right = hdr_table.cell(0, 1)
    cell_left.width = col_left_w
    cell_right.width = col_right_w
    _set_cell_margins(cell_left, top=0, bottom=0, left=20, right=40)
    _set_cell_margins(cell_right, top=0, bottom=0, left=40, right=20)

    # Cột trái: Cơ quan chủ quản + Cơ quan ban hành + gạch ngang + Số hiệu
    p_l1 = cell_left.paragraphs[0]
    p_l1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_l1.paragraph_format.space_before = Pt(0)
    p_l1.paragraph_format.space_after = Pt(2)
    p_l1.paragraph_format.line_spacing = 1.1

    governing = options.governing_agency.strip().upper()
    issuing = options.issuing_agency.strip().upper() or "BAN CHỈ HUY QUÂN SỰ XÃ PHƯỚC HẢI"

    if governing:
        r_gov = p_l1.add_run(governing)
        _set_run_font(r_gov, 12, bold=False, italic=False)
        p_iss = cell_left.add_paragraph()
        p_iss.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_iss.paragraph_format.space_before = Pt(0)
        p_iss.paragraph_format.space_after = Pt(2)
        p_iss.paragraph_format.line_spacing = 1.1
        r_iss = p_iss.add_run(issuing)
        _set_run_font(r_iss, 12, bold=True, italic=False)
    else:
        r_iss = p_l1.add_run(issuing)
        _set_run_font(r_iss, 12, bold=True, italic=False)

    _add_short_horizontal_rule(cell_left, left_indent_mm=18, right_indent_mm=18, space_after_pt=4)

    p_num = cell_left.add_paragraph()
    p_num.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_num.paragraph_format.space_before = Pt(2)
    p_num.paragraph_format.space_after = Pt(0)
    r_num = p_num.add_run(doc_number_line)
    _set_run_font(r_num, 13, bold=False, italic=False)

    # Cột phải: Quốc hiệu + Tiêu ngữ + gạch ngang + Ngày tháng năm
    p_r1 = cell_right.paragraphs[0]
    p_r1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_r1.paragraph_format.space_before = Pt(0)
    p_r1.paragraph_format.space_after = Pt(2)
    p_r1.paragraph_format.line_spacing = 1.1
    r_qh = p_r1.add_run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")
    _set_run_font(r_qh, 12, bold=True, italic=False)

    p_r2 = cell_right.add_paragraph()
    p_r2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_r2.paragraph_format.space_before = Pt(0)
    p_r2.paragraph_format.space_after = Pt(2)
    p_r2.paragraph_format.line_spacing = 1.1
    r_tn = p_r2.add_run("Độc lập - Tự do - Hạnh phúc")
    _set_run_font(r_tn, 13, bold=True, italic=False)

    _add_short_horizontal_rule(cell_right, left_indent_mm=21, right_indent_mm=21, space_after_pt=4)

    p_date = cell_right.add_paragraph()
    p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_date.paragraph_format.space_before = Pt(2)
    p_date.paragraph_format.space_after = Pt(0)
    r_date = p_date.add_run(formatted_date)
    _set_run_font(r_date, 13, bold=False, italic=True)

    # Khoảng cách sau bảng Quốc hiệu
    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_before = Pt(0)
    p_spacer.paragraph_format.space_after = Pt(6)
    p_spacer.paragraph_format.line_spacing = Pt(6)

    # 3. Tên loại văn bản & Trích yếu
    p_type = doc.add_paragraph()
    p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_type.paragraph_format.space_before = Pt(4)
    p_type.paragraph_format.space_after = Pt(2 if summary else 8)
    r_type = p_type.add_run(doc_type.upper())
    _set_run_font(r_type, 14, bold=True, italic=False)

    if summary:
        p_sum = doc.add_paragraph()
        p_sum.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sum.paragraph_format.space_before = Pt(0)
        p_sum.paragraph_format.space_after = Pt(2)
        p_sum.paragraph_format.line_spacing = 1.15
        r_sum = p_sum.add_run(summary)
        _set_run_font(r_sum, 14, bold=True, italic=False)
        _add_short_horizontal_rule(doc, left_indent_mm=55, right_indent_mm=55, space_after_pt=10)

    # 4. Nội dung chính & Bảo toàn bảng biểu
    body_xml = doc._body._body
    sectPr = body_xml.find(qn("w:sectPr"))

    for item in body_items:
        if item.kind == "paragraph":
            _format_body_paragraph(doc, item.text, body_size, stats)
        elif item.kind == "table" and item.table_element is not None:
            _format_preserved_table(item.table_element, table_size, doc)
            if sectPr is not None:
                sectPr.addprevious(item.table_element)
            else:
                body_xml.append(item.table_element)
            # Thêm đoạn trống nhỏ sau bảng biểu để không dính đoạn sau
            p_after_tbl = doc.add_paragraph()
            p_after_tbl.paragraph_format.space_before = Pt(0)
            p_after_tbl.paragraph_format.space_after = Pt(4)
            p_after_tbl.paragraph_format.line_spacing = Pt(4)

    # Khoảng đệm trước bảng Nơi nhận & Chữ ký
    p_pre_sig = doc.add_paragraph()
    p_pre_sig.paragraph_format.space_before = Pt(4)
    p_pre_sig.paragraph_format.space_after = Pt(4)
    p_pre_sig.paragraph_format.line_spacing = Pt(6)

    # 5. Bảng Nơi nhận & Chữ ký (2 cột, không viền)
    sig_table = doc.add_table(rows=1, cols=2)
    sig_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    sig_table.autofit = False
    _set_table_borderless(sig_table)

    sig_left_w = Mm(82)
    sig_right_w = Mm(83)
    sig_table.columns[0].width = sig_left_w
    sig_table.columns[1].width = sig_right_w

    sc_left = sig_table.cell(0, 0)
    sc_right = sig_table.cell(0, 1)
    sc_left.width = sig_left_w
    sc_right.width = sig_right_w
    _set_cell_margins(sc_left, top=20, bottom=20, left=20, right=40)
    _set_cell_margins(sc_right, top=20, bottom=20, left=40, right=20)

    # Cột trái: Nơi nhận
    p_nn_title = sc_left.paragraphs[0]
    p_nn_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_nn_title.paragraph_format.space_before = Pt(0)
    p_nn_title.paragraph_format.space_after = Pt(2)
    r_nn = p_nn_title.add_run("Nơi nhận:")
    _set_run_font(r_nn, 12, bold=True, italic=True)

    rec_lines = [ln.strip() for ln in options.recipients_text.splitlines() if ln.strip()]
    if not rec_lines:
        rec_lines = ["- Lưu: VT, BCH."]
    for rec in rec_lines:
        p_rec = sc_left.add_paragraph()
        p_rec.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_rec.paragraph_format.space_before = Pt(0)
        p_rec.paragraph_format.space_after = Pt(2)
        p_rec.paragraph_format.line_spacing = 1.1
        r_rec = p_rec.add_run(rec)
        _set_run_font(r_rec, 11, bold=False, italic=False)

    # Cột phải: Chức vụ + khoảng trống ký tên + Họ và tên
    signer_size = 14 if body_size == 14 else 13
    pos_lines = [
        part.strip().upper()
        for part in re.split(r"[/\n]+", options.signer_position or "CHỈ HUY TRƯỞNG")
        if part.strip()
    ]
    if not pos_lines:
        pos_lines = ["CHỈ HUY TRƯỞNG"]

    for idx, pos_line in enumerate(pos_lines):
        p_pos = sc_right.paragraphs[0] if idx == 0 else sc_right.add_paragraph()
        p_pos.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_pos.paragraph_format.space_before = Pt(0)
        p_pos.paragraph_format.space_after = Pt(2)
        p_pos.paragraph_format.line_spacing = 1.1
        r_pos = p_pos.add_run(pos_line)
        _set_run_font(r_pos, signer_size, bold=True, italic=False)

    # Chừa 4 dòng trống để ký tên & đóng dấu
    for _ in range(4):
        p_gap = sc_right.add_paragraph()
        p_gap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_gap.paragraph_format.space_before = Pt(0)
        p_gap.paragraph_format.space_after = Pt(0)
        p_gap.paragraph_format.line_spacing = 1.15
        r_gap = p_gap.add_run(" ")
        _set_run_font(r_gap, signer_size)

    p_name = sc_right.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_name.paragraph_format.space_before = Pt(2)
    p_name.paragraph_format.space_after = Pt(0)
    r_name = p_name.add_run((options.signer_name or "").strip())
    _set_run_font(r_name, signer_size, bold=True, italic=False)

    # Xuất ra bytes
    out_stream = io.BytesIO()
    doc.save(out_stream)

    # Tổng hợp danh sách các lỗi đã tự động chuẩn hóa
    fixes: list[str] = [
        "Thiết lập khổ giấy A4 (210x297mm) và lề chuẩn NĐ 30 (Trên 20mm, Dưới 20mm, Trái 30mm, Phải 15mm).",
        "Đánh số trang tự động 13pt căn giữa lề trên (Header), ẩn số trang ở trang đầu tiên.",
        f"Chuẩn hóa toàn bộ phông chữ về Times New Roman (Unicode), cỡ chữ nội dung {body_size}pt, căn đều 2 bên, thụt đầu dòng 1.27cm, giãn dòng 1.2, cách đoạn dưới 6pt.",
        f"Dựng bảng Quốc hiệu - Tiêu ngữ chuẩn và định dạng ngày tháng ({formatted_date}).",
        f"Nhận diện loại văn bản: {doc_type}" + (f" (Trích yếu: {summary})" if summary else "."),
    ]
    if stats["double_spaces_removed"] > 0:
        fixes.append(f"Đã xóa khoảng trắng kép liên tiếp ở {stats['double_spaces_removed']} đoạn.")
    if stats["empty_lines_removed"] > 0:
        fixes.append(f"Đã loại bỏ {stats['empty_lines_removed']} dòng trống (Enter thừa).")
    if stats["dashes_normalized"] > 0:
        fixes.append(f"Đã chuẩn hóa dấu gạch nối ở {stats['dashes_normalized']} đoạn.")
    if stats["replaced_old_header_table"] > 0:
        fixes.append("Đã thay thế bảng Quốc hiệu cũ bằng bảng chuẩn Nghị định 30.")
    if stats["replaced_old_footer_table"] > 0:
        fixes.append("Đã thay thế bảng Nơi nhận/Chữ ký cũ bằng bảng chuẩn mới.")
    if stats["can_cu_italicized"] > 0:
        fixes.append(f"Đã tự động in nghiêng {stats['can_cu_italicized']} đoạn 'Căn cứ...'.")
    if stats["headings_bolded"] > 0:
        fixes.append(f"Đã tự động in đậm {stats['headings_bolded']} đề mục (I., II., 1., 2....).")
    if stats["preserved_tables"] > 0:
        fixes.append(
            f"Đã bảo toàn cấu trúc {stats['preserved_tables']} bảng biểu gốc và chuẩn hóa font về Times New Roman {table_size}pt."
        )
    if stats["ending_mark_added"]:
        fixes.append("Đã tự động bổ sung ký hiệu kết thúc văn bản './.' ở cuối nội dung chính.")
    fixes.append("Đã dựng bảng Nơi nhận & Chữ ký cuối trang theo đúng quy cách.")

    return FormatResult(
        output_bytes=out_stream.getvalue(),
        doc_type=doc_type,
        doc_number=doc_number_line,
        summary=summary,
        formatted_date=formatted_date,
        fixes_applied=fixes,
    )
