import io
import os
import re
import copy
import uuid
import mimetypes
import base64
import zipfile
import requests
from datetime import datetime, date
from pathlib import Path
from typing import Optional, Any
from fastapi import FastAPI, File, UploadFile, Form, HTTPException
from fastapi.responses import HTMLResponse, Response
from fastapi.middleware.cors import CORSMiddleware
from spire.doc import Document as SpireDocument, FileFormat as SpireFileFormat
from spire.xls import Workbook, FileFormat as XlsFileFormat
import openpyxl
import docx

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

GITHUB_REPO = "mannc1988/mail-merge-vercel"
GITHUB_TOKEN = os.getenv("GITHUB_TOKEN")

TEMP_PREVIEW_DIR = Path("/tmp/preview_files")
TEMP_PREVIEW_DIR.mkdir(parents=True, exist_ok=True)


# 📖 TỰ ĐỘNG TẠO VĂN BẢN HƯỚNG DẪN MẪU BẰNG SPIRE.DOC
def create_user_guide_docx_bytes() -> bytes:
    doc = SpireDocument()
    sec = doc.AddSection()
    
    p_title = sec.AddParagraph()
    p_title.AppendText("HƯỚNG DẪN SỬ DỤNG HỆ THỐNG MAIL MERGE")
    
    sec.AddParagraph().AppendText("1. Chuẩn bị file Word (.docx): Đặt các nhãn đơn trong dấu {{Key}} như {{HoTen}}, {{SoTien}}.")
    sec.AddParagraph().AppendText("   - Đối với bảng danh sách lặp dòng, đặt nhãn dạng {{ds.ten_cot}} (ví dụ: {{ds.stt}}, {{ds.ht}}, {{ds.macb}}).")
    sec.AddParagraph().AppendText("2. Chuẩn bị file Excel (.xlsx) 1 sheet: Dòng đầu chứa tên cột trùng với nhãn {{Key}}.")
    sec.AddParagraph().AppendText("3. Chuẩn bị file Excel (.xlsx) 2 sheet (Master & Detail):")
    sec.AddParagraph().AppendText("   - Sheet Master: chứa MaPhieu, BieuMau, TrangThai, DauPhanCachPhanNghin, TenFileXuat và các trường chung.")
    sec.AddParagraph().AppendText("   - Sheet Detail: chứa MaPhieu (khớp với Master) và các cột đổ vào bảng {{ds.xxx}}.")
    sec.AddParagraph().AppendText("4. Cột BieuMau: Nhập tên file Word mẫu áp dụng cho từng dòng.")
    sec.AddParagraph().AppendText("5. Cột TrangThai: Nhập 'Hiện' để trộn hoặc 'Ẩn' để bỏ qua.")
    sec.AddParagraph().AppendText("6. Cột DauPhanCachPhanNghin: Điền 'VN' (10.000,00) hoặc 'US' (10,000.00).")
    
    stream = io.BytesIO()
    doc.SaveToStream(stream, SpireFileFormat.Docx)
    doc.Close()
    stream.seek(0)
    return stream.getvalue()


def create_default_template_docx_bytes() -> bytes:
    doc = SpireDocument()
    section = doc.AddSection()
    
    p_title = section.AddParagraph()
    p_title.AppendText("GIẤY XÁC NHẬN / THÔNG BÁO")
    
    p1 = section.AddParagraph()
    p1.AppendText("Kính gửi ông/bà: {{HoTen}}")
    
    p2 = section.AddParagraph()
    p2.AppendText("Ngày sinh: {{NgaySinh}}\nChức vụ: {{ChucVu}}\nSố tiền thanh toán: {{SoTien}} VNĐ")
    
    p3 = section.AddParagraph()
    p3.AppendText("\nTrân trọng cảm ơn!")
    
    stream = io.BytesIO()
    doc.SaveToStream(stream, SpireFileFormat.Docx)
    doc.Close()
    stream.seek(0)
    return stream.getvalue()


def format_cell_value(val: Any, num_format_type: str = "VN") -> str:
    if val is None:
        return ""

    if isinstance(val, (datetime, date)):
        return val.strftime("%d/%m/%Y")

    is_num = False
    num_val = None

    if isinstance(val, (int, float)):
        is_num = True
        num_val = val
    elif isinstance(val, str):
        cleaned_str = val.strip()
        temp_str = cleaned_str.replace(',', '.')
        try:
            num_val = float(temp_str) if '.' in temp_str else int(temp_str)
            is_num = True
        except ValueError:
            is_num = False

    if is_num and num_val is not None:
        fmt_type = str(num_format_type).strip().upper()
        
        if isinstance(num_val, float):
            str_float = f"{num_val:.10f}".rstrip('0').rstrip('.')
            if '.' in str_float:
                int_part, dec_part = str_float.split('.')
                formatted_int = f"{int(int_part):,}"
                formatted = f"{formatted_int}.{dec_part}"
            else:
                formatted = f"{int(num_val):,}"
        else:
            formatted = f"{int(num_val):,}"

        if fmt_type in ["VN", ".", "VIETNAM", "VIỆT NAM"]:
            formatted = formatted.replace(",", "X").replace(".", ",").replace("X", ".")
            
        return formatted

    return str(val)


def sheet_to_dicts(ws) -> list[dict]:
    """Đọc dữ liệu từ 1 sheet Excel thành danh sách dictionary, bỏ qua dòng trống."""
    rows = list(ws.iter_rows(values_only=True))
    if not rows or len(rows) < 2:
        return []
    headers = [str(cell).strip() if cell is not None else f"Column_{i}" for i, cell in enumerate(rows[0])]
    result = []
    for row in rows[1:]:
        if all(v is None or str(v).strip() == "" for v in row):
            continue
        result.append({h: val for h, val in zip(headers, row)})
    return result


# 🛠️ THAY THẾ PLACEHOLDER CHUẨN PYTHON-DOCX (BẢO VỆ LOGO/ẢNH & GIỮ ĐỊNH DẠNG)
def replace_text_in_paragraph(paragraph, replacements: dict):
    full_text = paragraph.text
    has_replacement = False
    for key, val in replacements.items():
        placeholder = f"{{{{{key}}}}}"
        if placeholder in full_text:
            full_text = full_text.replace(placeholder, str(val))
            has_replacement = True
            
    if has_replacement:
        # Bỏ qua các run chứa hình ảnh/logo (<w:drawing> hoặc <w:pict>) để tránh làm mất logo
        text_runs = [
            r for r in paragraph.runs
            if not r._element.xpath(".//w:drawing | .//w:pict")
        ]
        if text_runs:
            text_runs[0].text = full_text
            for r in text_runs[1:]:
                r.text = ""


def has_ds_placeholder(doc: docx.Document, prefix: str = "ds") -> bool:
    """Kiểm tra tài liệu có chứa bảng dùng cú pháp lặp {{ds.xxx}} hay không."""
    token = f"{{{{{prefix}."
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if token in cell.text:
                    return True
    return False


def fill_ds_table(doc: docx.Document, rows_data: list[dict], prefix: str = "ds"):
    """Tìm dòng mẫu chứa {{ds.xxx}}, nhân bản cho từng dòng dữ liệu rồi điền giá trị."""
    pattern = re.compile(rf"\{{\{{{prefix}\.([a-zA-Z0-9_]+)\}}\}}")

    for table in doc.tables:
        template_row_idx = None
        for idx, row in enumerate(table.rows):
            if any(f"{{{{{prefix}." in cell.text for cell in row.cells):
                template_row_idx = idx
                break

        if template_row_idx is None:
            continue

        template_tr = table.rows[template_row_idx]._tr

        for item in rows_data:
            new_tr = copy.deepcopy(template_tr)
            template_tr.addprevious(new_tr)

            new_row = table.rows[template_row_idx]
            template_row_idx += 1

            for cell in new_row.cells:
                for p in cell.paragraphs:
                    full_text = p.text
                    matches = pattern.findall(full_text)
                    if matches:
                        for key in matches:
                            val = item.get(key, item.get(f"{prefix}.{key}", ""))
                            full_text = full_text.replace(f"{{{{{prefix}.{key}}}}}", str(val))
                        text_runs = [
                            r for r in p.runs
                            if not r._element.xpath(".//w:drawing | .//w:pict")
                        ]
                        if text_runs:
                            text_runs[0].text = full_text
                            for r in text_runs[1:]:
                                r.text = ""

        # Xóa dòng mẫu {{ds.xxx}} sau khi đã chèn hết dữ liệu
        table._tbl.remove(template_tr)


def replace_placeholders_docx(doc: docx.Document, replacements: dict):
    for p in doc.paragraphs:
        replace_text_in_paragraph(p, replacements)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_text_in_paragraph(p, replacements)


def merge_docs_keep_media(docs: list[docx.Document]) -> bytes:
    """Gộp nhiều file docx thành 1 file duy nhất mà KHÔNG làm mất logo/hình ảnh."""
    if not docs:
        raise ValueError("Danh sách tài liệu rỗng")

    if len(docs) == 1:
        output_stream = io.BytesIO()
        docs[0].save(output_stream)
        output_stream.seek(0)
        return output_stream.getvalue()

    from docxcompose.composer import Composer
    composer = Composer(docs[0])
    for doc_item in docs[1:]:
        doc_item.add_page_break()
        composer.append(doc_item)

    output_stream = io.BytesIO()
    composer.save(output_stream)
    output_stream.seek(0)
    return output_stream.getvalue()


def get_template_bytes(template_name: Optional[str] = None, custom_bytes: Optional[bytes] = None) -> bytes:
    if custom_bytes:
        return custom_bytes

    filename = str(template_name).strip() if template_name and str(template_name).strip() else "template.docx"

    possible_paths = [
        Path(__file__).resolve().parent.parent / "templates" / filename,
        Path(__file__).resolve().parent.parent / filename,
        Path(__file__).resolve().parent / filename,
        Path("templates") / filename,
        Path(filename)
    ]
    for path in possible_paths:
        if path.exists():
            with open(path, "rb") as f:
                return f.read()

    return create_default_template_docx_bytes()


@app.post("/api/preview-spire-local")
async def preview_spire_local(file: UploadFile = File(...)):
    try:
        ext = Path(file.filename).suffix.lower()
        file_bytes = await file.read()

        if ext in [".docx", ".doc"]:
            doc = SpireDocument()
            doc.LoadFromStream(io.BytesIO(file_bytes), SpireFileFormat.Docx)
            html_stream = io.BytesIO()
            doc.SaveToStream(html_stream, SpireFileFormat.Html)
            doc.Close()
            html_stream.seek(0)
            return HTMLResponse(content=html_stream.getvalue().decode('utf-8', errors='ignore'))

        elif ext in [".xlsx", ".xls"]:
            workbook = Workbook()
            workbook.LoadFromStream(io.BytesIO(file_bytes))
            html_stream = io.BytesIO()
            workbook.SaveToStream(html_stream, XlsFileFormat.HTML)
            workbook.Dispose()
            html_stream.seek(0)
            return HTMLResponse(content=html_stream.getvalue().decode('utf-8', errors='ignore'))

        mime_type = file.content_type or mimetypes.guess_type(file.filename)[0]
        return Response(content=file_bytes, media_type=mime_type or "application/octet-stream")
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Spire Serverless Error: {str(e)}")


@app.get("/")
def read_root():
    possible_paths = [
        Path(__file__).resolve().parent.parent / "index.html",
        Path("index.html")
    ]
    for path in possible_paths:
        if path.exists():
            with open(path, "r", encoding="utf-8") as f:
                return HTMLResponse(content=f.read())
    raise HTTPException(status_code=404, detail="Không tìm thấy tệp index.html")


@app.get("/api/list-templates")
def list_templates():
    templates = set()
    templates_dir = Path(__file__).resolve().parent.parent / "templates"
    if templates_dir.exists():
        for f in templates_dir.glob("*.*"):
            templates.add(f.name)
            
    root_dir = Path(__file__).resolve().parent.parent
    if root_dir.exists():
        for f in root_dir.glob("*.*"):
            if f.suffix.lower() in [".docx", ".pdf", ".xlsx", ".png", ".jpg", ".jpeg"]:
                templates.add(f.name)

    if not templates:
        templates.add("template.docx")

    return {"templates": sorted(list(templates))}


@app.get("/api/get-template-file")
def get_template_file(name: str):
    template_bytes = get_template_bytes(template_name=name)
    mime_type, _ = mimetypes.guess_type(name)
    return Response(
        content=template_bytes,
        media_type=mime_type or "application/octet-stream",
        headers={"Content-Disposition": f"attachment; filename={name}"}
    )


# 📖 API TẢI TỆP HƯỚNG DẪN SỬ DỤNG
@app.get("/api/download-guide-file")
def download_guide_file():
    guide_bytes = create_user_guide_docx_bytes()
    return Response(
        content=guide_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": "attachment; filename=Huong_Dan_Su_Dung_Mail_Merge.docx"}
    )


@app.get("/api/download-sample/template")
def download_sample_template():
    template_bytes = get_template_bytes()
    return Response(
        content=template_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": "attachment; filename=Mau_Word_Template.docx"}
    )


# 📊 API TẢI EXCEL MẪU 2 SHEET (MASTER & DETAIL)
@app.get("/api/download-sample/excel")
def download_sample_excel():
    wb = openpyxl.Workbook()

    # Sheet Master
    ws_master = wb.active
    ws_master.title = "Master"
    ws_master.append(["MaPhieu", "BieuMau", "TrangThai", "DauPhanCachPhanNghin", "TenFileXuat"])
    ws_master.append(["DT_001", "dntt_daotao_template.docx", "Hiện", "VN", "DeNghi_DaoTao_01"])
    ws_master.append(["DT_002", "dntt_daotao_template.docx", "Ẩn", "VN", "DeNghi_DaoTao_02"])

    # Sheet Detail
    ws_detail = wb.create_sheet(title="Detail")
    ws_detail.append([
        "MaPhieu", "stt", "macb", "ht", "gt", "ns", "cv", "email", "sdt",
        "iddt", "tendt", "idlop", "tenlop", "hinhthucdt", "timedt",
        "sovb", "ngayvb", "noidungvb"
    ])
    ws_detail.append([
        "DT_001", 1, "12345", "Nguyễn Văn A", "Nam", "15/05/1990", "Chuyên viên",
        "a@bidv.com.vn", "0909123456", "DT01", "Khóa đào tạo mẫu", "L01",
        "Lớp 1", "Trực tuyến", "01/2027", "123/TB-BIDV", "20/12/2026", "Triệu tập học viên"
    ])
    ws_detail.append([
        "DT_001", 2, "12346", "Trần Thị B", "Nữ", "20/10/1992", "Giao dịch viên",
        "b@bidv.com.vn", "0908123456", "DT01", "Khóa đào tạo mẫu", "L01",
        "Lớp 1", "Trực tuyến", "01/2027", "123/TB-BIDV", "20/12/2026", "Triệu tập học viên"
    ])

    output_stream = io.BytesIO()
    wb.save(output_stream)
    output_stream.seek(0)

    return Response(
        content=output_stream.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=Mau_Excel_Master_Detail.xlsx"}
    )


@app.post("/api/upload-template")
async def upload_template_to_github(template_file: UploadFile = File(...)):
    if not GITHUB_TOKEN:
        raise HTTPException(status_code=500, detail="Chưa cấu hình GITHUB_TOKEN!")

    filename = template_file.filename.strip()
    file_bytes = await template_file.read()
    content_b64 = base64.b64encode(file_bytes).decode("utf-8")

    github_file_path = f"templates/{filename}"
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{github_file_path}"

    headers = {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github.v3+json"
    }

    sha = None
    get_res = requests.get(url, headers=headers)
    if get_res.status_code == 200:
        sha = get_res.json().get("sha")

    payload = {
        "message": f"Upload new template {filename} via Web Interface",
        "content": content_b64,
        "branch": "main"
    }
    if sha:
        payload["sha"] = sha

    put_res = requests.put(url, json=payload, headers=headers)

    if put_res.status_code in [200, 201]:
        return {"message": f"Đã lưu thành công biểu mẫu '{filename}' lên GitHub!", "filename": filename}
    else:
        err_msg = put_res.json().get("message", "Lỗi không xác định")
        raise HTTPException(status_code=500, detail=f"Không thể lưu biểu mẫu lên GitHub: {err_msg}")


# 🚀 TRỘN DỮ LIỆU MAIL MERGE (GIỮ NGUYÊN LOGO, HỖ TRỢ 2 SHEET MASTER/DETAIL & 1 SHEET CŨ)
@app.post("/api/merge")
@app.post("/merge")
async def merge_files(
    data_file: UploadFile = File(...),
    template_file: Optional[UploadFile] = File(None),
    export_mode: str = Form("zip"),
    filename_column: Optional[str] = Form(None)
):
    if not data_file.filename.endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Tệp dữ liệu phải có định dạng .xlsx")

    custom_template_bytes = None
    if template_file and template_file.filename.endswith(".docx"):
        custom_template_bytes = await template_file.read()

    try:
        data_bytes = await data_file.read()
        wb = openpyxl.load_workbook(io.BytesIO(data_bytes), data_only=True)
        sheet_names_lower = {s.lower(): s for s in wb.sheetnames}

        # ==========================================================
        # TRƯỜNG HỢP 1: EXCEL 2 SHEET (MASTER & DETAIL)
        # ==========================================================
        if "master" in sheet_names_lower and "detail" in sheet_names_lower:
            master_rows = sheet_to_dicts(wb[sheet_names_lower["master"]])
            detail_rows = sheet_to_dicts(wb[sheet_names_lower["detail"]])

            # Gom nhóm Detail theo MaPhieu
            detail_map: dict[str, list[dict]] = {}
            for d in detail_rows:
                key = str(d.get("MaPhieu", "") or "").strip()
                if key:
                    detail_map.setdefault(key, []).append(d)

            valid_masters = []
            for m in master_rows:
                status_val = str(m.get("TrangThai", "") or "").strip().lower()
                if status_val in ["ẩn", "an", "bỏ qua", "bo qua", "ignore", "0", "false", "draft"]:
                    continue
                valid_masters.append(m)

            if not valid_masters:
                raise HTTPException(status_code=400, detail="Không có dòng Master hợp lệ để xử lý!")

            if export_mode == "single_doc":
                built_docs = []
                for m_row in valid_masters:
                    num_fmt = str(m_row.get("DauPhanCachPhanNghin", "VN") or "VN").strip().upper()
                    ma_phieu = str(m_row.get("MaPhieu", "") or "").strip()

                    m_replacements = {k: format_cell_value(v, num_fmt) for k, v in m_row.items()}
                    raw_details = detail_map.get(ma_phieu, [])
                    formatted_details = []
                    for d_idx, d_row in enumerate(raw_details, start=1):
                        d_item = {k: format_cell_value(v, num_fmt) for k, v in d_row.items()}
                        if not d_item.get("stt"):
                            d_item["stt"] = str(d_idx)
                        formatted_details.append(d_item)

                    template_name = str(m_row.get("BieuMau", "") or "").strip()
                    template_bytes = get_template_bytes(template_name, custom_template_bytes)

                    doc_temp = docx.Document(io.BytesIO(template_bytes))
                    replace_placeholders_docx(doc_temp, m_replacements)
                    if has_ds_placeholder(doc_temp):
                        fill_ds_table(doc_temp, formatted_details, prefix="ds")

                    built_docs.append(doc_temp)

                merged_bytes = merge_docs_keep_media(built_docs)
                return Response(
                    content=merged_bytes,
                    media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    headers={"Content-Disposition": "attachment; filename=Mail_Merge_MasterDetail.docx"}
                )
            else:
                zip_buffer = io.BytesIO()
                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                    for idx, m_row in enumerate(valid_masters, start=1):
                        num_fmt = str(m_row.get("DauPhanCachPhanNghin", "VN") or "VN").strip().upper()
                        ma_phieu = str(m_row.get("MaPhieu", "") or "").strip()

                        m_replacements = {k: format_cell_value(v, num_fmt) for k, v in m_row.items()}
                        raw_details = detail_map.get(ma_phieu, [])
                        formatted_details = []
                        for d_idx, d_row in enumerate(raw_details, start=1):
                            d_item = {k: format_cell_value(v, num_fmt) for k, v in d_row.items()}
                            if not d_item.get("stt"):
                                d_item["stt"] = str(d_idx)
                            formatted_details.append(d_item)

                        template_name = str(m_row.get("BieuMau", "") or "").strip()
                        template_bytes = get_template_bytes(template_name, custom_template_bytes)

                        doc = docx.Document(io.BytesIO(template_bytes))
                        replace_placeholders_docx(doc, m_replacements)
                        if has_ds_placeholder(doc):
                            fill_ds_table(doc, formatted_details, prefix="ds")

                        out_filename = f"{ma_phieu or f'Document_{idx}'}.docx"
                        name_col = filename_column or "TenFileXuat"
                        if name_col in m_replacements and m_replacements[name_col]:
                            safe_name = "".join(
                                c for c in str(m_replacements[name_col]) if c.isalnum() or c in (" ", "_", "-")
                            ).strip()
                            if safe_name:
                                out_filename = f"{safe_name}.docx"

                        output_doc_stream = io.BytesIO()
                        doc.save(output_doc_stream)
                        output_doc_stream.seek(0)
                        zip_file.writestr(out_filename, output_doc_stream.getvalue())

                zip_buffer.seek(0)
                return Response(
                    content=zip_buffer.getvalue(),
                    media_type="application/zip",
                    headers={"Content-Disposition": "attachment; filename=Mail_Merge_MasterDetail.zip"}
                )

        # ==========================================================
        # TRƯỜNG HỢP 2: EXCEL 1 SHEET CŨ (TƯƠNG THÍCH NGƯỢC)
        # ==========================================================
        sheet = wb.active
        data_dicts = sheet_to_dicts(sheet)
        if not data_dicts:
            raise HTTPException(status_code=400, detail="File Excel không có dữ liệu!")

        valid_rows = []
        for row_dict in data_dicts:
            status_val = str(row_dict.get("TrangThai", "") or "").strip().lower()
            if status_val in ["ẩn", "an", "bỏ qua", "bo qua", "ignore", "0", "false", "draft"]:
                continue
            valid_rows.append(row_dict)

        if not valid_rows:
            raise HTTPException(status_code=400, detail="Không có dòng dữ liệu hợp lệ để xử lý!")

        if export_mode == "single_doc":
            built_docs = []
            for row_dict in valid_rows:
                num_fmt = str(row_dict.get("DauPhanCachPhanNghin", "VN") or "VN").strip().upper()
                replacements = {k: format_cell_value(v, num_fmt) for k, v in row_dict.items()}

                template_name = str(row_dict.get("BieuMau", "") or "").strip()
                template_bytes = get_template_bytes(template_name, custom_template_bytes)

                doc_temp = docx.Document(io.BytesIO(template_bytes))
                replace_placeholders_docx(doc_temp, replacements)
                built_docs.append(doc_temp)

            merged_bytes = merge_docs_keep_media(built_docs)
            return Response(
                content=merged_bytes,
                media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                headers={"Content-Disposition": "attachment; filename=Mail_Merge_Merged.docx"}
            )

        else:
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                for idx, row_dict in enumerate(valid_rows, start=1):
                    num_fmt = str(row_dict.get("DauPhanCachPhanNghin", "VN") or "VN").strip().upper()
                    replacements = {k: format_cell_value(v, num_fmt) for k, v in row_dict.items()}

                    template_name = str(row_dict.get("BieuMau", "") or "").strip()
                    template_bytes = get_template_bytes(template_name, custom_template_bytes)

                    doc = docx.Document(io.BytesIO(template_bytes))
                    replace_placeholders_docx(doc, replacements)

                    out_filename = f"Document_{idx}.docx"
                    if filename_column and filename_column in replacements and replacements[filename_column]:
                        safe_name = "".join([c for c in str(replacements[filename_column]) if c.isalnum() or c in (" ", "_", "-")]).strip()
                        if safe_name:
                            out_filename = f"{safe_name}_{idx}.docx"

                    output_doc_stream = io.BytesIO()
                    doc.save(output_doc_stream)
                    output_doc_stream.seek(0)
                    
                    zip_file.writestr(out_filename, output_doc_stream.getvalue())

            zip_buffer.seek(0)
            return Response(
                content=zip_buffer.getvalue(),
                media_type="application/zip",
                headers={"Content-Disposition": "attachment; filename=Mail_Merge_Results.zip"}
            )

    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Lỗi xử lý Mail Merge: {str(e)}")
