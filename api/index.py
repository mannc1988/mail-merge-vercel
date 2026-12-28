import io
import os
import re
import copy
import mimetypes
import base64
import zipfile
import requests
from datetime import datetime, date
from pathlib import Path
from typing import Optional, Any
from fastapi import FastAPI, File, UploadFile, Form, HTTPException, Request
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


def clean_str(val: Any) -> str:
    """Làm sạch chuỗi, loại bỏ khoảng trắng thường và ký tự non-breaking space (\xa0)."""
    if val is None:
        return ""
    return str(val).replace("\xa0", " ").strip()


def create_user_guide_docx_bytes() -> bytes:
    doc = SpireDocument()
    sec = doc.AddSection()
    sec.AddParagraph().AppendText("HƯỚNG DẪN SỬ DỤNG HỆ THỐNG MAIL MERGE")
    sec.AddParagraph().AppendText("1. Sheet Master: Lưu các giá trị ĐƠN (không phải bảng), gồm MaPhieu, BieuMau, TrangThai, DauPhanCachPhanNghin, TenFileXuat và các nhãn {{Key}}.")
    sec.AddParagraph().AppendText("2. Sheet Detail: Lưu các giá trị BẢNG LẶP, gồm MaPhieu, TenBang (tên tiền tố trong Word, ví dụ: NOI_TINH_VNPT_PGD, ds, ds1, ds2) và các cột tương ứng.")
    stream = io.BytesIO()
    doc.SaveToStream(stream, SpireFileFormat.Docx)
    doc.Close()
    stream.seek(0)
    return stream.getvalue()


def create_default_template_docx_bytes() -> bytes:
    doc = SpireDocument()
    section = doc.AddSection()
    section.AddParagraph().AppendText("GIẤY XÁC NHẬN / THÔNG BÁO")
    section.AddParagraph().AppendText("Kính gửi ông/bà: {{HoTen}}")
    section.AddParagraph().AppendText("Ngày sinh: {{NgaySinh}}\nChức vụ: {{ChucVu}}\nSố tiền: {{SoTien}} VNĐ")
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
        cleaned_str = clean_str(val).replace(',', '.')
        try:
            num_val = float(cleaned_str) if '.' in cleaned_str else int(cleaned_str)
            is_num = True
        except ValueError:
            is_num = False

    if is_num and num_val is not None:
        fmt_type = clean_str(num_format_type).upper()
        if isinstance(num_val, float):
            str_float = f"{num_val:.10f}".rstrip('0').rstrip('.')
            if '.' in str_float:
                int_part, dec_part = str_float.split('.')
                formatted = f"{int(int_part):,}.{dec_part}"
            else:
                formatted = f"{int(num_val):,}"
        else:
            formatted = f"{int(num_val):,}"

        if fmt_type in ["VN", ".", "VIETNAM", "VIỆT NAM"]:
            formatted = formatted.replace(",", "X").replace(".", ",").replace("X", ".")
        return formatted

    return clean_str(val)


def sheet_to_dicts(ws) -> list[dict]:
    rows = list(ws.iter_rows(values_only=True))
    if not rows or len(rows) < 2:
        return []
    headers = [clean_str(cell) if cell is not None else f"Column_{i}" for i, cell in enumerate(rows[0])]
    result = []
    for row in rows[1:]:
        if all(v is None or clean_str(v) == "" for v in row):
            continue
        result.append({h: val for h, val in zip(headers, row)})
    return result


def is_image_run(run) -> bool:
    """Kiểm tra run có chứa hình ảnh/logo/drawing hay không."""
    return bool(run._element.xpath(".//w:drawing | .//w:pict"))


# 🛠️ THAY THẾ GIỮ NGUYÊN 100% ĐỊNH DẠNG GỐC TRÊN TỪNG RUN (BẢO VỆ LOGO & FONT/SIZE/BOLD/COLOR)
def replace_key_preserve_format(paragraph, old_text: str, new_text: str):
    if old_text not in paragraph.text:
        return

    # Ưu tiên 1: nếu placeholder nằm trọn trong 1 run -> thay trực tiếp trên run đó
    for run in paragraph.runs:
        if is_image_run(run):
            continue
        if old_text in run.text:
            run.text = run.text.replace(old_text, new_text)
            if old_text not in paragraph.text:
                return

    # Ưu tiên 2: nếu Word tự tách {{Key}} thành nhiều run rời rạc
    while old_text in paragraph.text:
        text_runs = [r for r in paragraph.runs if not is_image_run(r)]
        if not text_runs:
            break

        full = "".join(r.text for r in text_runs)
        start_idx = full.find(old_text)
        if start_idx == -1:
            break
        end_idx = start_idx + len(old_text)

        cur_pos = 0
        replaced = False
        for run in text_runs:
            r_len = len(run.text)
            r_start = cur_pos
            r_end = cur_pos + r_len
            cur_pos = r_end

            if r_end <= start_idx or r_start >= end_idx:
                continue

            prefix = run.text[:max(0, start_idx - r_start)]
            suffix = run.text[max(0, end_idx - r_start):] if r_end > end_idx else ""

            if not replaced:
                run.text = prefix + new_text + suffix
                replaced = True
            else:
                run.text = prefix + suffix


def replace_placeholders_docx(doc: docx.Document, replacements: dict):
    """Thay thế các nhãn ĐƠN (từ Master) trong body, bảng, header và footer."""
    def process_paragraphs(paragraphs):
        for p in paragraphs:
            p_text = p.text
            if "{{" not in p_text:
                continue
            for key, val in replacements.items():
                placeholder = f"{{{{{key}}}}}"
                if placeholder in p_text:
                    replace_key_preserve_format(p, placeholder, str(val))
                    p_text = p.text

    def process_tables(tables):
        for table in tables:
            for row in table.rows:
                for cell in row.cells:
                    process_paragraphs(cell.paragraphs)
                    if cell.tables:
                        process_tables(cell.tables)

    process_paragraphs(doc.paragraphs)
    process_tables(doc.tables)

    # Xử lý cả Header / Footer nếu biểu mẫu có đặt nhãn ở đó
    for section in doc.sections:
        process_paragraphs(section.header.paragraphs)
        process_tables(section.header.tables)
        process_paragraphs(section.footer.paragraphs)
        process_tables(section.footer.tables)


# Duyệt TRỰC TIẾP theo tên TenBang lấy từ sheet Detail (giữ nguyên định dạng dòng mẫu)
def fill_detail_tables(doc: docx.Document, detail_rows_by_table: dict[str, list[dict]]):
    if not detail_rows_by_table:
        return

    for ten_bang, rows_data in detail_rows_by_table.items():
        if not ten_bang or not rows_data:
            continue

        token_start = f"{{{{{ten_bang}."
        pattern = re.compile(rf"\{{\{{{re.escape(ten_bang)}\.([a-zA-Z0-9_]+)\}}\}}")

        for table in doc.tables:
            template_row_idx = None
            for idx, row in enumerate(table.rows):
                if any(token_start in cell.text for cell in row.cells):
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
                        p_text = p.text
                        if token_start not in p_text:
                            continue
                        matches = pattern.findall(p_text)
                        for key in matches:
                            val = item.get(key, item.get(f"{ten_bang}.{key}", ""))
                            replace_key_preserve_format(p, f"{{{{{ten_bang}.{key}}}}}", str(val))

            # Xóa dòng mẫu {{TenBang.TenCot}} sau khi đã chèn xong dữ liệu
            table._tbl.remove(template_tr)


def merge_docs_keep_media(docs: list[docx.Document]) -> bytes:
    """Gộp nhiều file Word mà vẫn giữ nguyên 100% logo, hình ảnh, lề, header/footer."""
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
    filename = clean_str(template_name) if clean_str(template_name) else "template.docx"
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
    for path in [Path(__file__).resolve().parent.parent / "index.html", Path("index.html")]:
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


@app.get("/api/download-guide-file")
def download_guide_file():
    return Response(
        content=create_user_guide_docx_bytes(),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": "attachment; filename=Huong_Dan_Su_Dung_Mail_Merge.docx"}
    )


@app.get("/api/download-sample/template")
def download_sample_template():
    return Response(
        content=get_template_bytes(),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": "attachment; filename=Mau_Word_Template.docx"}
    )


@app.get("/api/download-sample/excel")
def download_sample_excel():
    wb = openpyxl.Workbook()

    ws_master = wb.active
    ws_master.title = "Master"
    ws_master.append([
        "MaPhieu", "BieuMau", "TrangThai", "DauPhanCachPhanNghin", "TenFileXuat",
        "HinhThuc", "TongSoTien", "SoTienBangChu", "SoTaiKhoan", "ChuTaiKhoan", "NganHangMoTaiKhoan"
    ])
    ws_master.append([
        "TT_001", "dntt_noi_tinh_vnpt_pgd_template.docx", "Hiện", "VN", "DeNghi_TT_01",
        "Chuyển khoản", 3000000, "Ba triệu đồng chẵn", "1234567890", "Viễn thông Cần Thơ", "BIDV CN ĐBSCL"
    ])

    ws_detail = wb.create_sheet(title="Detail")
    ws_detail.append(["MaPhieu", "TenBang", "Stt", "NoiDung", "SoHD", "NgayHD", "SoTien"])
    ws_detail.append(["TT_001", "NOI_TINH_VNPT_PGD", 1, "Thanh toán chi phí", "1222", "27/12/2026", 3000000])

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
    filename = clean_str(template_file.filename)
    content_b64 = base64.b64encode(await template_file.read()).decode("utf-8")
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/templates/{filename}"
    headers = {"Authorization": f"Bearer {GITHUB_TOKEN}", "Accept": "application/vnd.github.v3+json"}
    sha = None
    get_res = requests.get(url, headers=headers)
    if get_res.status_code == 200:
        sha = get_res.json().get("sha")
    payload = {"message": f"Upload new template {filename}", "content": content_b64, "branch": "main"}
    if sha:
        payload["sha"] = sha
    put_res = requests.put(url, json=payload, headers=headers)
    if put_res.status_code in [200, 201]:
        return {"message": f"Đã lưu thành công biểu mẫu '{filename}' lên GitHub!", "filename": filename}
    raise HTTPException(status_code=500, detail=f"Không thể lưu biểu mẫu lên GitHub: {put_res.json().get('message', 'Lỗi')}")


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

    custom_template_bytes = await template_file.read() if (template_file and template_file.filename.endswith(".docx")) else None

    try:
        wb = openpyxl.load_workbook(io.BytesIO(await data_file.read()), data_only=True)
        sheet_names_lower = {s.lower(): s for s in wb.sheetnames}

        # ==========================================================
        # TRƯỜNG HỢP 1: EXCEL 2 SHEET (MASTER: giá trị đơn | DETAIL: tìm theo TenBang)
        # ==========================================================
        if "master" in sheet_names_lower and "detail" in sheet_names_lower:
            master_rows = sheet_to_dicts(wb[sheet_names_lower["master"]])
            detail_rows = sheet_to_dicts(wb[sheet_names_lower["detail"]])

            # Gom Detail theo MaPhieu -> TenBang
            detail_map: dict[str, dict[str, list[dict]]] = {}
            for d in detail_rows:
                ma_phieu_key = clean_str(d.get("MaPhieu", ""))
                ten_bang_key = clean_str(d.get("TenBang", ""))
                if ma_phieu_key and ten_bang_key:
                    detail_map.setdefault(ma_phieu_key, {}).setdefault(ten_bang_key, []).append(d)

            valid_masters = [
                m for m in master_rows
                if clean_str(m.get("TrangThai", "")).lower() not in ["ẩn", "an", "bỏ qua", "bo qua", "ignore", "0", "false", "draft"]
            ]
            if not valid_masters:
                raise HTTPException(status_code=400, detail="Không có dòng Master hợp lệ để xử lý!")

            def build_doc(m_row: dict):
                num_fmt = clean_str(m_row.get("DauPhanCachPhanNghin", "VN")).upper() or "VN"
                ma_phieu = clean_str(m_row.get("MaPhieu", ""))

                m_replacements = {
                    k: format_cell_value(v, num_fmt)
                    for k, v in m_row.items()
                    if "." not in str(k)
                }

                raw_tables = detail_map.get(ma_phieu, {})
                formatted_tables: dict[str, list[dict]] = {}
                for ten_bang, rows_list in raw_tables.items():
                    formatted_list = []
                    for d_idx, d_row in enumerate(rows_list, start=1):
                        d_item = {k: format_cell_value(v, num_fmt) for k, v in d_row.items()}
                        if not d_item.get("Stt") and not d_item.get("stt"):
                            d_item["Stt"] = str(d_idx)
                            d_item["stt"] = str(d_idx)
                        formatted_list.append(d_item)
                    formatted_tables[ten_bang] = formatted_list

                template_bytes = get_template_bytes(clean_str(m_row.get("BieuMau", "")), custom_template_bytes)
                doc_obj = docx.Document(io.BytesIO(template_bytes))
                replace_placeholders_docx(doc_obj, m_replacements)  # 1. Master (giữ nguyên định dạng)
                fill_detail_tables(doc_obj, formatted_tables)       # 2. Detail (duyệt theo TenBang)
                return doc_obj, m_replacements, ma_phieu

            if export_mode == "single_doc":
                built_docs = [build_doc(m)[0] for m in valid_masters]
                return Response(
                    content=merge_docs_keep_media(built_docs),
                    media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    headers={"Content-Disposition": "attachment; filename=Mail_Merge_MasterDetail.docx"}
                )
            else:
                zip_buffer = io.BytesIO()
                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                    for idx, m_row in enumerate(valid_masters, start=1):
                        doc_obj, m_replacements, ma_phieu = build_doc(m_row)
                        out_filename = f"{ma_phieu or f'Document_{idx}'}.docx"
                        name_col = filename_column or "TenFileXuat"
                        if name_col in m_replacements and m_replacements[name_col]:
                            safe_name = "".join(c for c in str(m_replacements[name_col]) if c.isalnum() or c in (" ", "_", "-")).strip()
                            if safe_name:
                                out_filename = f"{safe_name}.docx"
                        s = io.BytesIO()
                        doc_obj.save(s)
                        zf.writestr(out_filename, s.getvalue())
                zip_buffer.seek(0)
                return Response(
                    content=zip_buffer.getvalue(),
                    media_type="application/zip",
                    headers={"Content-Disposition": "attachment; filename=Mail_Merge_MasterDetail.zip"}
                )

        # ==========================================================
        # TRƯỜNG HỢP 2: EXCEL 1 SHEET CŨ (TƯƠNG THÍCH NGƯỢC)
        # ==========================================================
        data_dicts = sheet_to_dicts(wb.active)
        if not data_dicts:
            raise HTTPException(status_code=400, detail="File Excel không có dữ liệu!")

        valid_rows = [
            r for r in data_dicts
            if clean_str(r.get("TrangThai", "")).lower() not in ["ẩn", "an", "bỏ qua", "bo qua", "ignore", "0", "false", "draft"]
        ]
        if not valid_rows:
            raise HTTPException(status_code=400, detail="Không có dòng dữ liệu hợp lệ để xử lý!")

        if export_mode == "single_doc":
            built_docs = []
            for row_dict in valid_rows:
                num_fmt = clean_str(row_dict.get("DauPhanCachPhanNghin", "VN")).upper() or "VN"
                replacements = {k: format_cell_value(v, num_fmt) for k, v in row_dict.items()}
                doc_temp = docx.Document(io.BytesIO(get_template_bytes(clean_str(row_dict.get("BieuMau", "")), custom_template_bytes)))
                replace_placeholders_docx(doc_temp, replacements)
                built_docs.append(doc_temp)
            return Response(
                content=merge_docs_keep_media(built_docs),
                media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                headers={"Content-Disposition": "attachment; filename=Mail_Merge_Merged.docx"}
            )
        else:
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                for idx, row_dict in enumerate(valid_rows, start=1):
                    num_fmt = clean_str(row_dict.get("DauPhanCachPhanNghin", "VN")).upper() or "VN"
                    replacements = {k: format_cell_value(v, num_fmt) for k, v in row_dict.items()}
                    doc = docx.Document(io.BytesIO(get_template_bytes(clean_str(row_dict.get("BieuMau", "")), custom_template_bytes)))
                    replace_placeholders_docx(doc, replacements)
                    out_filename = f"Document_{idx}.docx"
                    if filename_column and filename_column in replacements and replacements[filename_column]:
                        safe_name = "".join(c for c in str(replacements[filename_column]) if c.isalnum() or c in (" ", "_", "-")).strip()
                        if safe_name:
                            out_filename = f"{safe_name}_{idx}.docx"
                    s = io.BytesIO()
                    doc.save(s)
                    zf.writestr(out_filename, s.getvalue())
            zip_buffer.seek(0)
            return Response(
                content=zip_buffer.getvalue(),
                media_type="application/zip",
                headers={"Content-Disposition": "attachment; filename=Mail_Merge_Results.zip"}
            )

    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Lỗi xử lý Mail Merge: {str(e)}")


# ==========================================================
# SERVER-SIDE DATATABLES PLUGIN (PHÂN TRANG, TÌM KIẾM, SẮP XẾP)
# ==========================================================
@app.post("/api/datatable/preview")
async def datatable_preview(
    request: Request,
    data_file: UploadFile = File(...),
    sheet_name: Optional[str] = Form(None)
):
    """
    Endpoint phục vụ jQuery DataTables (serverSide: true)
    Hỗ trợ: phân trang (start, length), tìm kiếm (search[value]), sắp xếp (order[0][column/dir])
    """
    if not data_file.filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Tệp dữ liệu phải có định dạng .xlsx")

    form = await request.form()

    def get_int(key: str, default: int) -> int:
        try:
            return int(form.get(key, default))
        except (TypeError, ValueError):
            return default

    draw = get_int("draw", 1)
    start = max(0, get_int("start", 0))
    length = get_int("length", 10)
    search_val = clean_str(form.get("search[value]", "")).lower()

    order_col_idx = get_int("order[0][column]", -1)
    order_dir = clean_str(form.get("order[0][dir]", "asc")).lower()
    order_col_name = clean_str(form.get(f"columns[{order_col_idx}][data]", "")) if order_col_idx >= 0 else ""

    try:
        file_bytes = await data_file.read()
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)

        # Chọn sheet: ưu tiên tham số truyền lên -> 'Master' -> sheet đầu tiên
        sheet_names_lower = {s.lower(): s for s in wb.sheetnames}
        if sheet_name and sheet_name.lower() in sheet_names_lower:
            ws = wb[sheet_names_lower[sheet_name.lower()]]
        elif "master" in sheet_names_lower:
            ws = wb[sheet_names_lower["master"]]
        else:
            ws = wb.active

        raw_rows = sheet_to_dicts(ws)
        records_total = len(raw_rows)

        # Định dạng dữ liệu hiển thị (giữ đúng chuẩn VN / ngày tháng)
        formatted_rows = []
        for row in raw_rows:
            num_fmt = clean_str(row.get("DauPhanCachPhanNghin", "VN")).upper() or "VN"
            formatted_rows.append({
                k: format_cell_value(v, num_fmt) for k, v in row.items()
            })

        # 1. Tìm kiếm (Search)
        if search_val:
            filtered_rows = [
                r for r in formatted_rows
                if any(search_val in str(v).lower() for v in r.values())
            ]
        else:
            filtered_rows = formatted_rows

        records_filtered = len(filtered_rows)

        # 2. Sắp xếp (Sort)
        if order_col_name and filtered_rows and order_col_name in filtered_rows[0]:
            def sort_key(r):
                val = clean_str(r.get(order_col_name, ""))
                num_candidate = val.replace(".", "").replace(",", ".")
                try:
                    return (0, float(num_candidate))
                except ValueError:
                    return (1, val.lower())

            filtered_rows.sort(key=sort_key, reverse=(order_dir == "desc"))

        # 3. Phân trang (Pagination)
        if length == -1:
            paged_data = filtered_rows
        else:
            paged_data = filtered_rows[start:start + length]

        columns = list(formatted_rows[0].keys()) if formatted_rows else []

        return {
            "draw": draw,
            "recordsTotal": records_total,
            "recordsFiltered": records_filtered,
            "columns": columns,
            "data": paged_data
        }

    except Exception as e:
        return {
            "draw": draw,
            "recordsTotal": 0,
            "recordsFiltered": 0,
            "data": [],
            "error": f"Lỗi đọc Excel cho DataTables: {str(e)}"
        }
