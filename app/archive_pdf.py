import io
import json
import os
import re
from datetime import datetime, timedelta, timezone
from xml.sax.saxutils import escape as xml_escape

from PIL import Image as PILImage
from PIL import ImageOps
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas as pdf_canvas
from reportlab.platypus import (
    Image as RLImage,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

PASSING_SCORE = 90
SPECIAL_WORK_JOBS = ("电工", "电焊工", "塔吊司机", "吊车司机", "信号工", "电梯司机")

_PRIMARY_GREEN = colors.HexColor("#1f5c4e")
_LIGHT_BG = colors.HexColor("#edf4f1")
_LIGHT_ALT = colors.HexColor("#f8fafc")
_BORDER_GRAY = colors.HexColor("#cbd5e1")
_TEXT_DARK = colors.HexColor("#1e293b")
_TEXT_MUTED = colors.HexColor("#64748b")
_PASS_GREEN = colors.HexColor("#15803d")
_FAIL_RED = colors.HexColor("#dc2626")
_WARN_AMBER = colors.HexColor("#b45309")

_REGISTERED_FONT_NAME = None


def _beijing_now_str() -> str:
    return (datetime.now(timezone(timedelta(hours=8))).replace(tzinfo=None)).strftime("%Y-%m-%d %H:%M")


def _register_chinese_font() -> str:
    """Register a usable Chinese font once and map bold family to prevent missing-glyph boxes."""
    global _REGISTERED_FONT_NAME
    if _REGISTERED_FONT_NAME:
        return _REGISTERED_FONT_NAME

    candidates = [
        ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", 0),
        ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0),
        ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 0),
        ("/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc", 0),
        ("C:/Windows/Fonts/msyh.ttc", 0),
        ("C:/Windows/Fonts/simsun.ttc", 0),
        ("C:/Windows/Fonts/simhei.ttf", None),
    ]

    for font_path, subfont_idx in candidates:
        if not os.path.isfile(font_path):
            continue
        try:
            font_name = "ArchiveCN"
            if subfont_idx is not None:
                pdfmetrics.registerFont(TTFont(font_name, font_path, subfontIndex=subfont_idx))
            else:
                pdfmetrics.registerFont(TTFont(font_name, font_path))
            bold_name = font_name
            if font_path.endswith("msyh.ttc") and os.path.isfile("C:/Windows/Fonts/msyhbd.ttc"):
                try:
                    pdfmetrics.registerFont(TTFont("ArchiveCNBold", "C:/Windows/Fonts/msyhbd.ttc", subfontIndex=0))
                    bold_name = "ArchiveCNBold"
                except Exception:
                    bold_name = font_name
            elif font_path.endswith("simsun.ttc") and os.path.isfile("C:/Windows/Fonts/simhei.ttf"):
                try:
                    pdfmetrics.registerFont(TTFont("ArchiveCNBold", "C:/Windows/Fonts/simhei.ttf"))
                    bold_name = "ArchiveCNBold"
                except Exception:
                    bold_name = font_name
            pdfmetrics.registerFontFamily(
                font_name,
                normal=font_name,
                bold=bold_name,
                italic=font_name,
                boldItalic=bold_name,
            )
            _REGISTERED_FONT_NAME = font_name
            return font_name
        except Exception:
            continue

    fallback = "STSong-Light"
    pdfmetrics.registerFont(UnicodeCIDFont(fallback))
    pdfmetrics.registerFontFamily(
        fallback,
        normal=fallback,
        bold=fallback,
        italic=fallback,
        boldItalic=fallback,
    )
    _REGISTERED_FONT_NAME = fallback
    return fallback


def _existing_path(raw_path: str | None) -> str | None:
    if not raw_path:
        return None
    normalized = str(raw_path).replace("\\", "/").strip()
    if not normalized:
        return None
    return normalized if os.path.isfile(normalized) else None


def _parse_dt(raw: str | None) -> datetime | None:
    if not raw:
        return None
    text = str(raw).strip()[:19].replace("T", " ")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def _parse_duration_seconds(duration: str | None) -> int:
    if not duration:
        return 0
    text = str(duration)
    hours = re.search(r"(\d+)\s*(?:小时|时)", text)
    minutes = re.search(r"(\d+)\s*分", text)
    seconds = re.search(r"(\d+)\s*秒", text)
    total = 0
    if hours:
        total += int(hours.group(1)) * 3600
    if minutes:
        total += int(minutes.group(1)) * 60
    if seconds:
        total += int(seconds.group(1))
    return total


def _format_exam_time_range(exam_row: dict | None) -> str:
    if not exam_row:
        return "—"
    end_dt = _parse_dt(exam_row.get("created_at"))
    start_dt = _parse_dt(exam_row.get("started_at"))
    if start_dt and end_dt:
        return f"{start_dt.strftime('%H:%M')} — {end_dt.strftime('%H:%M')}"
    if end_dt:
        secs = _parse_duration_seconds(exam_row.get("duration"))
        start_dt = end_dt - timedelta(seconds=secs)
        return f"{start_dt.strftime('%H:%M')} — {end_dt.strftime('%H:%M')}"
    return str(exam_row.get("created_at") or "—")[:16]


def _resolve_special_work_text(record: dict) -> str:
    raw_ocr = record.get("special_work_ocr_data") or ""
    cert_path = _existing_path(record.get("special_work_cert_path"))
    cert_name = ""
    recognized = False
    if raw_ocr:
        try:
            parsed = json.loads(raw_ocr)
            if isinstance(parsed, dict):
                cert_name = str(parsed.get("certificate_name") or "").strip()
                recognized = bool(parsed.get("recognized"))
        except Exception:
            pass
    job = str(record.get("job") or "").strip()
    if cert_path or recognized or cert_name:
        return f"是（{cert_name}）" if cert_name else "是（已传证件）"
    if job in SPECIAL_WORK_JOBS:
        return "是（特种作业岗位）"
    return "否"


def _row_to_dict(row) -> dict:
    return dict(row) if row is not None else {}


def build_employee_archive_data(
    cursor, record_id: int, exam_record_id: int | None = None, upload_dir: str = "uploads"
) -> dict | None:
    """Assemble employee basic info, single-exam status, signature, attachments, and answers."""
    cursor.execute(
        """
        SELECT r.*, COALESCE(NULLIF(r.company, ''), u.company, '') AS training_company,
               u.real_name AS recorder_name
        FROM records r
        LEFT JOIN users u ON r.user_id = u.id
        WHERE r.id = ?
        """,
        (record_id,),
    )
    record_row = cursor.fetchone()
    if not record_row:
        return None
    record = _row_to_dict(record_row)

    id_card = str(record.get("id_card") or "").strip()
    id_last6 = id_card[-6:] if len(id_card) >= 6 else ""
    name = str(record.get("name") or "").strip()
    company = str(record.get("training_company") or "").strip()

    matched_exams = []
    if name:
        cursor.execute(
            """
            SELECT * FROM exam_records e
            WHERE e.name = ?
              AND (
                (NULLIF(TRIM(e.id_last6), '') IS NOT NULL AND NULLIF(TRIM(e.id_last6), '') = ?)
                OR (NULLIF(TRIM(e.id_last6), '') IS NULL AND e.company = ?)
              )
            ORDER BY e.created_at DESC, e.id DESC
            """,
            (name, id_last6, company),
        )
        matched_exams = [_row_to_dict(row) for row in cursor.fetchall()]

    selected_exam = None
    if exam_record_id is not None:
        for item in matched_exams:
            if int(item["id"]) == int(exam_record_id):
                selected_exam = item
                break
    if selected_exam is None and matched_exams:
        signed_passed = [
            e for e in matched_exams
            if int(e.get("score") or 0) >= PASSING_SCORE and str(e.get("signature_path") or "").strip()
        ]
        passed_only = [e for e in matched_exams if int(e.get("score") or 0) >= PASSING_SCORE]
        if signed_passed:
            selected_exam = signed_passed[0]
        elif passed_only:
            selected_exam = passed_only[0]
        else:
            selected_exam = matched_exams[0]

    details = []
    if selected_exam:
        cursor.execute(
            "SELECT question, user_answer, correct_answer, is_correct FROM exam_details WHERE exam_record_id = ? ORDER BY id ASC",
            (selected_exam["id"],),
        )
        details = [_row_to_dict(d) for d in cursor.fetchall()]

    cursor.execute(
        "SELECT id, file_path, file_name, file_size, mime_type, created_at FROM record_attachments WHERE record_id = ? ORDER BY id ASC",
        (record_id,),
    )
    att_rows = [_row_to_dict(a) for a in cursor.fetchall()]
    if not att_rows and record.get("remark_attachment_path"):
        att_rows = [
            {
                "id": 0,
                "file_path": record.get("remark_attachment_path"),
                "file_name": record.get("remark_attachment_name") or os.path.basename(str(record.get("remark_attachment_path"))),
                "file_size": 0,
                "mime_type": "",
                "created_at": record.get("created_at") or "",
            }
        ]

    image_exts = {".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp"}
    attachments = []
    for att in att_rows:
        ext = os.path.splitext(str(att.get("file_name") or ""))[1].lower()
        attachments.append(
            {
                "id": att["id"],
                "name": att["file_name"],
                "size": int(att.get("file_size") or 0),
                "mime_type": att.get("mime_type") or "",
                "is_image": ext in image_exts,
                "created_at": att.get("created_at") or "",
            }
        )

    photo_fs = _existing_path(record.get("photo_path"))
    idcard_fs = _existing_path(os.path.join(upload_dir, "idcards", f"{id_card}.png")) if id_card else None
    signature_fs = _existing_path(selected_exam.get("signature_path")) if selected_exam else None

    archive_no = f"PX-{int(record['id']):05d}"

    if not selected_exam:
        archive_status = "未完成"
        conclusion = "结论：尚未参加安全教育培训在线考核。"
        exam_info = None
    else:
        score = int(selected_exam.get("score") or 0)
        is_passed = score >= PASSING_SCORE
        is_signed = bool(str(selected_exam.get("signature_path") or "").strip()) and signature_fs is not None
        exam_status = "合格" if is_passed else "不合格"
        sign_status = "已签字" if is_signed else "未签字"
        if is_passed and is_signed:
            archive_status = "已完成"
            conclusion = "结论：本次安全教育培训考核已合格并经本人签字确认，已完成。"
        elif is_passed:
            archive_status = "待签字"
            conclusion = "结论：本次安全教育培训考核已合格，尚未完成本人签字确认。"
        else:
            archive_status = "未完成"
            conclusion = f"结论：最近一次安全教育培训考核未合格（及格线 {PASSING_SCORE} 分），尚未完成。"

        exam_info = {
            "id": selected_exam["id"],
            "exam_type": selected_exam.get("exam_type") or "—",
            "score": score,
            "answered_count": int(selected_exam.get("answered_count") or 0),
            "correct_count": int(selected_exam.get("correct_count") or 0),
            "total_count": len(details) if details else int(selected_exam.get("answered_count") or 0),
            "duration": selected_exam.get("duration") or "—",
            "started_at": selected_exam.get("started_at") or "",
            "created_at": selected_exam.get("created_at") or "",
            "time_range": _format_exam_time_range(selected_exam),
            "exam_status": exam_status,
            "is_passed": is_passed,
            "sign_status": sign_status,
            "is_signed": is_signed,
            "signed_at": selected_exam.get("signed_at") or "",
            "signature_url": f"/{str(selected_exam.get('signature_path')).replace(os.sep, '/')}" if is_signed else "",
            "archive_status": archive_status,
            "details": details,
        }

    exam_history = []
    for e in matched_exams:
        e_score = int(e.get("score") or 0)
        e_signed = bool(str(e.get("signature_path") or "").strip()) and _existing_path(e.get("signature_path")) is not None
        exam_history.append(
            {
                "id": e["id"],
                "exam_type": e.get("exam_type") or "",
                "score": e_score,
                "duration": e.get("duration") or "",
                "created_at": e.get("created_at") or "",
                "signed_at": e.get("signed_at") or "",
                "is_passed": e_score >= PASSING_SCORE,
                "is_signed": e_signed,
            }
        )

    return {
        "archive_no": archive_no,
        "record_id": int(record["id"]),
        "basic": {
            "name": name or "—",
            "gender": record.get("gender") or "—",
            "age": str(record.get("age")) if record.get("age") is not None else "—",
            "nation": record.get("nation") or "—",
            "id_card": id_card or "—",
            "company": company or "—",
            "education": record.get("education") or "—",
            "job": record.get("job") or "—",
            "region_auth": record.get("region_auth") or "—",
            "phone": record.get("phone") or "—",
            "address": record.get("address") or "—",
            "created_at": str(record.get("created_at") or "—")[:16],
            "special_work": _resolve_special_work_text(record),
            "recorder_name": record.get("recorder_name") or "系统管理员",
            "remark": (record.get("remark") or "").strip() or "—",
        },
        "media": {
            "photo_url": f"/{str(record.get('photo_path')).replace(os.sep, '/')}" if photo_fs else "",
            "idcard_url": f"/uploads/idcards/{id_card}.png" if idcard_fs else "",
            "photo_fs_path": photo_fs,
            "idcard_fs_path": idcard_fs,
            "signature_fs_path": signature_fs,
        },
        "attachments": attachments,
        "exam": exam_info,
        "exam_history": exam_history,
        "exam_attempt_count": len(matched_exams),
        "archive_status": archive_status,
        "conclusion": conclusion,
        "generated_at": _beijing_now_str(),
    }


def archive_to_public_dict(archive: dict) -> dict:
    """Return a JSON-safe copy of the archive dict without server filesystem paths."""
    result = dict(archive)
    media = dict(result.get("media") or {})
    media.pop("photo_fs_path", None)
    media.pop("idcard_fs_path", None)
    media.pop("signature_fs_path", None)
    result["media"] = media
    return result


class _NumberedCanvas(pdf_canvas.Canvas):
    """Canvas drawing consistent header (page 2+) and '第 X 页 / 共 Y 页' footer."""

    def __init__(self, *args, archive_no: str = "", font_name: str = "ArchiveCN", **kwargs):
        super().__init__(*args, **kwargs)
        self._saved_page_states = []
        self._archive_no = archive_no
        self._font_name = font_name

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self._draw_chrome(total_pages)
            super().showPage()
        super().save()

    def _draw_chrome(self, total_pages: int):
        page_num = self._pageNumber
        width, height = A4
        margin_x = 15 * mm

        self.saveState()
        self.setFont(self._font_name, 8.5)
        self.setFillColor(_TEXT_MUTED)
        self.setStrokeColor(_BORDER_GRAY)
        self.setLineWidth(0.5)

        if page_num > 1:
            header_y = height - 11.5 * mm
            self.drawString(margin_x, header_y + 1.5 * mm, "员工安全教育培训档案")
            self.drawRightString(width - margin_x, header_y + 1.5 * mm, self._archive_no)
            self.line(margin_x, header_y, width - margin_x, header_y)

        footer_y = 12 * mm
        self.line(margin_x, footer_y + 3.5 * mm, width - margin_x, footer_y + 3.5 * mm)
        self.drawString(margin_x, footer_y, "培训信息管理系统 · 员工安全教育培训档案")
        self.drawRightString(width - margin_x, footer_y, f"第 {page_num} 页 / 共 {total_pages} 页")
        self.restoreState()


def _load_rl_image(fs_path: str | None, max_w: float, max_h: float, flatten_white: bool = True):
    """Load and EXIF-orient an image safely into a proportional ReportLab Image flowable."""
    if not fs_path or not os.path.isfile(fs_path):
        return None
    try:
        with PILImage.open(fs_path) as im:
            im = ImageOps.exif_transpose(im)
            if flatten_white and im.mode in ("RGBA", "LA", "P"):
                rgba = im.convert("RGBA")
                bg = PILImage.new("RGB", rgba.size, (255, 255, 255))
                bg.paste(rgba, mask=rgba.split()[3])
                im = bg
            elif im.mode != "RGB":
                im = im.convert("RGB")
            orig_w, orig_h = im.size
            if orig_w <= 0 or orig_h <= 0:
                return None
            ratio = min(max_w / float(orig_w), max_h / float(orig_h))
            draw_w = max(1.0, orig_w * ratio)
            draw_h = max(1.0, orig_h * ratio)
            buf = io.BytesIO()
            im.save(buf, format="PNG")
            buf.seek(0)
        return RLImage(buf, width=draw_w, height=draw_h)
    except Exception:
        return None


def _p(text: str, style: ParagraphStyle) -> Paragraph:
    safe = xml_escape(str(text if text is not None else "—")).replace("\n", "<br/>")
    return Paragraph(safe, style)


def render_employee_archive_pdf(archive: dict) -> bytes:
    """Render an A4 Chinese PDF employee safety training archive (single-exam model)."""
    font_name = _register_chinese_font()
    buffer = io.BytesIO()

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=15 * mm,
        rightMargin=15 * mm,
        topMargin=16 * mm,
        bottomMargin=18 * mm,
        title=f"员工安全教育培训档案 - {archive['basic']['name']}",
        author="培训信息管理系统",
    )

    s_title = ParagraphStyle(
        "ArchiveTitle",
        fontName=font_name,
        fontSize=15.5,
        leading=20,
        alignment=TA_CENTER,
        textColor=_PRIMARY_GREEN,
    )
    s_meta = ParagraphStyle(
        "ArchiveMeta",
        fontName=font_name,
        fontSize=8.5,
        leading=12,
        textColor=_TEXT_MUTED,
    )
    s_meta_right = ParagraphStyle("ArchiveMetaR", parent=s_meta, alignment=TA_RIGHT)
    s_section = ParagraphStyle(
        "ArchiveSection",
        fontName=font_name,
        fontSize=10.5,
        leading=14,
        textColor=_PRIMARY_GREEN,
        spaceBefore=4,
        spaceAfter=4,
    )
    s_label = ParagraphStyle(
        "CellLabel",
        fontName=font_name,
        fontSize=8.5,
        leading=11.5,
        textColor=_PRIMARY_GREEN,
    )
    s_val = ParagraphStyle(
        "CellVal",
        fontName=font_name,
        fontSize=8.5,
        leading=11.5,
        textColor=_TEXT_DARK,
    )
    s_th = ParagraphStyle(
        "TableHead",
        fontName=font_name,
        fontSize=8.3,
        leading=11,
        alignment=TA_CENTER,
        textColor=_PRIMARY_GREEN,
    )
    s_td_c = ParagraphStyle(
        "TableCellCenter",
        fontName=font_name,
        fontSize=8.3,
        leading=11,
        alignment=TA_CENTER,
        textColor=_TEXT_DARK,
    )
    s_td_l = ParagraphStyle(
        "TableCellLeft",
        fontName=font_name,
        fontSize=8.3,
        leading=11.5,
        alignment=TA_LEFT,
        textColor=_TEXT_DARK,
    )
    s_opt = ParagraphStyle(
        "OptionSubline",
        fontName=font_name,
        fontSize=7.8,
        leading=10.5,
        alignment=TA_LEFT,
        textColor=_TEXT_MUTED,
    )
    s_caption = ParagraphStyle(
        "ImgCaption",
        fontName=font_name,
        fontSize=8,
        leading=11,
        alignment=TA_CENTER,
        textColor=_TEXT_MUTED,
    )
    s_note = ParagraphStyle(
        "FooterNote",
        fontName=font_name,
        fontSize=7.8,
        leading=11,
        textColor=_TEXT_MUTED,
    )

    basic = archive["basic"]
    exam = archive.get("exam")
    media = archive.get("media") or {}
    attachments = archive.get("attachments") or []
    content_w = 180 * mm

    story = []

    # 1. Header title + meta bar
    story.append(_p("员工安全教育培训档案", s_title))
    story.append(Spacer(1, 1.5 * mm))
    meta_tbl = Table(
        [[_p(f"所属单位：{basic['company']}", s_meta), _p(f"档案编号：{archive['archive_no']}", s_meta_right)]],
        colWidths=[125 * mm, 55 * mm],
    )
    meta_tbl.setStyle(
        TableStyle(
            [
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                ("LINEBELOW", (0, 0), (-1, -1), 0.75, _PRIMARY_GREEN),
            ]
        )
    )
    story.append(meta_tbl)
    story.append(Spacer(1, 2.5 * mm))

    # 2. Section I: Basic Info
    story.append(_p("一、基本信息", s_section))
    info_rows = [
        [_p("姓名", s_label), _p(basic["name"], s_val), _p("性别", s_label), _p(basic["gender"], s_val)],
        [_p("年龄", s_label), _p(basic["age"], s_val), _p("民族", s_label), _p(basic["nation"], s_val)],
        [_p("身份证号", s_label), _p(basic["id_card"], s_val), "", ""],
        [_p("所属单位", s_label), _p(basic["company"], s_val), _p("文化程度", s_label), _p(basic["education"], s_val)],
        [_p("岗位/工种", s_label), _p(basic["job"], s_val), _p("区域权限", s_label), _p(basic["region_auth"], s_val)],
        [_p("联系电话", s_label), _p(basic["phone"], s_val), _p("进场/录入", s_label), _p(basic["created_at"], s_val)],
        [_p("常住地址", s_label), _p(basic["address"], s_val), "", ""],
        [_p("特殊工种", s_label), _p(basic["special_work"], s_val), _p("录入人", s_label), _p(basic["recorder_name"], s_val)],
        [_p("备注", s_label), _p(basic["remark"], s_val), "", ""],
    ]
    if attachments:
        att_names = "、".join(a["name"] for a in attachments[:12])
        if len(attachments) > 12:
            att_names += f" 等共 {len(attachments)} 个附件"
        info_rows.append([_p(f"附件清单 ({len(attachments)})", s_label), _p(att_names, s_val), "", ""])

    info_tbl = Table(info_rows, colWidths=[28 * mm, 62 * mm, 28 * mm, 62 * mm])
    info_style = [
        ("GRID", (0, 0), (-1, -1), 0.5, _BORDER_GRAY),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 3.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
        ("BACKGROUND", (0, 0), (0, -1), _LIGHT_BG),
        ("BACKGROUND", (2, 0), (2, -1), _LIGHT_BG),
        ("SPAN", (1, 2), (3, 2)),
        ("SPAN", (1, 6), (3, 6)),
        ("SPAN", (1, 8), (3, 8)),
    ]
    if attachments:
        info_style.append(("SPAN", (1, 9), (3, 9)))
    info_tbl.setStyle(TableStyle(info_style))
    story.append(info_tbl)
    story.append(Spacer(1, 3 * mm))

    # 3. Media strip: Personal photo + ID card photo
    photo_img = _load_rl_image(media.get("photo_fs_path"), 34 * mm, 40 * mm)
    idcard_img = _load_rl_image(media.get("idcard_fs_path"), 64 * mm, 40 * mm)

    photo_cell = photo_img if photo_img else _p("暂无人员照片", s_caption)
    idcard_cell = idcard_img if idcard_img else _p("暂无身份证影像", s_caption)

    media_tbl = Table(
        [
            [photo_cell, idcard_cell, ""],
            [_p("人员照片", s_caption), _p("身份证影像", s_caption), ""],
        ],
        colWidths=[42 * mm, 72 * mm, 66 * mm],
        rowHeights=[41 * mm, 6 * mm],
    )
    media_tbl.setStyle(
        TableStyle(
            [
                ("ALIGN", (0, 0), (1, 1), "CENTER"),
                ("VALIGN", (0, 0), (1, 0), "MIDDLE"),
                ("BOX", (0, 0), (0, 0), 0.5, _BORDER_GRAY),
                ("BOX", (1, 0), (1, 0), 0.5, _BORDER_GRAY),
                ("BACKGROUND", (0, 0), (1, 0), _LIGHT_ALT),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                ("LEFTPADDING", (0, 0), (-1, -1), 2),
                ("RIGHTPADDING", (0, 0), (-1, -1), 2),
            ]
        )
    )
    story.append(media_tbl)
    story.append(Spacer(1, 2.5 * mm))

    # 4. Section II: Single-exam Assessment Completion
    story.append(_p("二、安全教育考核完成情况", s_section))
    exam_headers = [
        _p("考试科目", s_th),
        _p("考核完成时间", s_th),
        _p("考试成绩", s_th),
        _p("考核状态", s_th),
        _p("本人签字", s_th),
        _p("签字时间", s_th),
        _p("档案状态", s_th),
    ]
    if exam:
        score_color = _PASS_GREEN if exam["is_passed"] else _FAIL_RED
        s_status_p = ParagraphStyle("StatusVal", parent=s_td_c, textColor=score_color)
        sign_color = _PASS_GREEN if exam["is_signed"] else _WARN_AMBER
        s_sign_p = ParagraphStyle("SignVal", parent=s_td_c, textColor=sign_color)
        arch_color = _PASS_GREEN if archive["archive_status"] == "已完成" else _WARN_AMBER
        s_arch_p = ParagraphStyle("ArchVal", parent=s_td_c, textColor=arch_color)
        exam_row = [
            _p(f"{exam['exam_type']}安全考核", s_td_c),
            _p(str(exam["created_at"] or "—")[:16], s_td_c),
            _p(f"{exam['score']} 分", s_td_c),
            _p(exam["exam_status"], s_status_p),
            _p(exam["sign_status"], s_sign_p),
            _p(str(exam["signed_at"] or "—")[:16], s_td_c),
            _p(archive["archive_status"], s_arch_p),
        ]
    else:
        exam_row = [
            _p("在线安全考核", s_td_c),
            _p("—", s_td_c),
            _p("—", s_td_c),
            _p("未考核", s_td_c),
            _p("未签字", s_td_c),
            _p("—", s_td_c),
            _p("未完成", s_td_c),
        ]

    exam_summary_tbl = Table(
        [exam_headers, exam_row],
        colWidths=[28 * mm, 32 * mm, 20 * mm, 20 * mm, 20 * mm, 32 * mm, 28 * mm],
    )
    exam_summary_tbl.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.5, _BORDER_GRAY),
                ("BACKGROUND", (0, 0), (-1, 0), _LIGHT_BG),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
            ]
        )
    )
    story.append(exam_summary_tbl)
    story.append(Spacer(1, 2 * mm))

    bar_color = _PRIMARY_GREEN if archive["archive_status"] == "已完成" else _WARN_AMBER
    s_conclusion = ParagraphStyle("Conclusion", parent=s_val, textColor=bar_color)
    conclusion_tbl = Table([[_p(archive["conclusion"], s_conclusion)]], colWidths=[content_w])
    conclusion_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), _LIGHT_BG),
                ("LINEBEFORE", (0, 0), (0, -1), 3, bar_color),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                ("TOPPADDING", (0, 0), (-1, -1), 4.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
            ]
        )
    )
    story.append(conclusion_tbl)
    story.append(Spacer(1, 3 * mm))

    # 5. Section III: Personal Signature Confirmation
    story.append(_p("三、本人签字确认", s_section))
    sig_img = _load_rl_image(media.get("signature_fs_path"), 54 * mm, 20 * mm)
    if sig_img and exam and exam["is_signed"]:
        sig_label = f"{exam['exam_type']}安全考核"
        sig_time = f"签字时间：{str(exam['signed_at'] or '—')[:16]}"
        sig_content = sig_img
    else:
        sig_label = f"{exam['exam_type']}安全考核" if exam else "安全教育考核"
        sig_time = "签字状态：尚未签字"
        sig_content = _p("暂无手写签名", s_caption)

    sig_tbl = Table(
        [
            [sig_content],
            [_p(sig_label, s_caption)],
            [_p(sig_time, s_note)],
        ],
        colWidths=[76 * mm],
        rowHeights=[23 * mm, 5 * mm, 5 * mm],
        hAlign="LEFT",
    )
    sig_tbl.setStyle(
        TableStyle(
            [
                ("BOX", (0, 0), (-1, -1), 0.5, _BORDER_GRAY),
                ("BACKGROUND", (0, 0), (0, 0), colors.white),
                ("BACKGROUND", (0, 1), (0, 2), _LIGHT_ALT),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]
        )
    )
    story.append(sig_tbl)

    # 6. Page 2+: Section IV Assessment Answer Records
    story.append(PageBreak())
    story.append(_p("四、考核答题记录", s_section))

    details = exam.get("details", []) if exam else []
    if exam and details:
        detail_rows = [
            [
                _p("序号", s_th),
                _p("题型", s_th),
                _p("题目及选项", s_th),
                _p("作答", s_th),
                _p("正确答案", s_th),
                _p("结果", s_th),
            ],
            [
                _p(
                    f"{exam['exam_type']}安全考核   {len(details)} 题 ｜ 考试成绩 {exam['score']} 分（{exam['exam_status']}） ｜ 考核时间 {exam['time_range']}",
                    s_label,
                ),
                "",
                "",
                "",
                "",
                "",
            ],
        ]
        for idx, item in enumerate(details, start=1):
            q_text = str(item.get("question") or "").strip()
            u_ans = str(item.get("user_answer") or "").strip() or "未答"
            c_ans = str(item.get("correct_answer") or "").strip() or "—"
            is_corr = int(item.get("is_correct") or 0) == 1
            res_style = ParagraphStyle(
                f"Res_{idx}",
                parent=s_td_c,
                textColor=_PASS_GREEN if is_corr else _FAIL_RED,
            )
            q_cell = [
                _p(q_text, s_td_l),
                _p("A. 对     B. 错", s_opt),
            ]
            detail_rows.append(
                [
                    _p(str(idx), s_td_c),
                    _p("判断", s_td_c),
                    q_cell,
                    _p(u_ans, s_td_c),
                    _p(c_ans, s_td_c),
                    _p("正确" if is_corr else "错误", res_style),
                ]
            )

        detail_tbl = Table(
            detail_rows,
            colWidths=[10 * mm, 13 * mm, 113 * mm, 14 * mm, 16 * mm, 14 * mm],
            repeatRows=1,
        )
        detail_tbl.setStyle(
            TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 0.5, _BORDER_GRAY),
                    ("BACKGROUND", (0, 0), (-1, 0), _LIGHT_BG),
                    ("BACKGROUND", (0, 1), (-1, 1), _LIGHT_ALT),
                    ("SPAN", (0, 1), (5, 1)),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ("TOPPADDING", (0, 0), (-1, -1), 3.5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
                ]
            )
        )
        story.append(detail_tbl)
    elif exam:
        story.append(_p(f"该员工已完成 {exam['exam_type']} 安全考核（成绩 {exam['score']} 分），暂无逐题作答明细记录。", s_val))
    else:
        story.append(_p("该员工尚未参加在线安全考核，暂无答题记录。", s_val))

    story.append(Spacer(1, 3 * mm))
    extra_note = ""
    if archive["exam_attempt_count"] > 1:
        extra_note = f" 本档案展示所选单次考核记录（该员工累计参考 {archive['exam_attempt_count']} 次）。"
    story.append(_p(f"生成时间：{archive['generated_at']}。{extra_note}", s_note))

    doc.build(
        story,
        canvasmaker=lambda *args, **kwargs: _NumberedCanvas(
            *args, archive_no=archive["archive_no"], font_name=font_name, **kwargs
        ),
    )
    return buffer.getvalue()
