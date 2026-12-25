import streamlit as st
import requests
import io
import zipfile
import os
import subprocess
import tempfile
import hashlib
from docx import Document
from docx.shared import Inches
from PIL import Image, ImageDraw, ImageFont

st.set_page_config(page_title="维格表双文档批量生成", layout="wide")
st.title("维格表双文档批量生成器")

# ===== 固定配置 =====
api_token = "uskRMQcV8A039hEWYeaP4H1"
datasheet_id = "dstffZjP0pfzJyYY8B"
view_id = ""
max_records = 100

TEMPLATES = {
    "MANDAT": "MANDAT-.docx",
    "STATUTS": "statuts_FR-.docx",
}

FIELD_MAP = {
    "公司名字": "公司名字",
    "公司邮箱": "公司邮箱",
    "公司地址": "公司地址",
    "公司城市": "公司城市",
    "公司成立日期": "公司成立日期",
    "注册资本": "注册资本",
    "生效日期": "生效日期",
    "签字日期": "签字日期",
    "法人名字": "法人名字",
    "法人姓名": "法人名字",
    "身份证地址": "身份证地址",
    "身份证号码": "身份证号码",
}

SIGN_FONTS = [
    "signfont1.ttf",
    "signfont2.ttf",
    "signfont3.ttf",
    "signfont4.ttf",
    "signfont5.ttf",
    "signfont6.ttf",
    "signfont7.ttf",
    "signfont8.ttf",
]

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def pick_font(legal_name):
    available = []
    for f in SIGN_FONTS:
        full = os.path.join(BASE_DIR, f)
        if os.path.exists(full):
            available.append(full)
    if not available:
        return None
    idx = int(hashlib.md5(str(legal_name).encode()).hexdigest(), 16) % len(available)
    return available[idx]


def fetch_records(token, dst_id, view_id=None, page_size=100):
    url = f"https://api.vika.cn/fusion/v1/datasheets/{dst_id}/records"
    headers = {"Authorization": f"Bearer {token}"}
    params = {"pageSize": page_size}
    if view_id:
        params["viewId"] = view_id

    all_records = []
    while True:
        resp = requests.get(url, headers=headers, params=params)
        if resp.status_code != 200:
            st.error(f"请求失败: {resp.status_code} {resp.text}")
            return []
        data = resp.json()
        if not data.get("success", False):
            st.error(f"维格表返回错误: {data}")
            return []
        records = data.get("data", {}).get("records", [])
        all_records.extend(records)
        page = data.get("data", {}).get("pageNum", 1)
        total = data.get("data", {}).get("total", len(all_records))
        if len(all_records) >= total or len(all_records) >= max_records:
            break
        params["pageNum"] = page + 1
    return all_records[:max_records]


def replace_in_paragraph(p, mapping):
    text = p.text
    new_text = text
    for k, v in mapping.items():
        new_text = new_text.replace(f"{{{k}}}", str(v) if v is not None else "")
    if new_text != text:
        for run in p.runs:
            run.text = ""
        if p.runs:
            p.runs[0].text = new_text
        else:
            p.text = new_text


def make_signature_png(name, font_path, out_path):
    font_size = 60
    try:
        font = ImageFont.truetype(font_path, font_size)
    except Exception:
        font = ImageFont.load_default()
    img = Image.new("RGB", (500, 120), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.text((10, 20), name, font=font, fill=(0, 0, 0))
    img.save(out_path, "PNG")
    return out_path


def insert_signature(doc, signature_png):
    for p in doc.paragraphs:
        if "{签名}" in p.text:
            for run in p.runs:
                run.text = ""
            run = p.add_run()
            run.add_picture(signature_png, width=Inches(1.1))
            break
    return doc


def render_docx(template_bytes, mapping, signature_png=None, is_mandat=False):
    doc = Document(io.BytesIO(template_bytes))
    for p in doc.paragraphs:
        replace_in_paragraph(p, mapping)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_in_paragraph(p, mapping)
    if is_mandat and signature_png:
        doc = insert_signature(doc, signature_png)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def docx_to_pdf(docx_bytes, out_dir):
    tmp_docx = os.path.join(out_dir, "tmp.docx")
    with open(tmp_docx, "wb") as f:
        f.write(docx_bytes)
    subprocess.run(
        ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", out_dir, tmp_docx],
        capture_output=True,
        text=True,
    )
    pdf_path = os.path.join(out_dir, "tmp.pdf")
    pdf_bytes = None
    if os.path.exists(pdf_path):
        with open(pdf_path, "rb") as f:
            pdf_bytes = f.read()
        os.remove(pdf_path)
    if os.path.exists(tmp_docx):
        os.remove(tmp_docx)
    return pdf_bytes


def load_template(file_name):
    full_path = os.path.join(BASE_DIR, file_name)
    with open(full_path, "rb") as f:
        return f.read()


if st.button("一键生成 Word + PDF"):
    with st.spinner("正在拉取记录、生成文档、转换 PDF..."):
        records = fetch_records(api_token, datasheet_id, view_id or None)
        if not records:
            st.stop()

        templates_bytes = {}
        for k, path in TEMPLATES.items():
            try:
                templates_bytes[k] = load_template(path)
            except Exception as e:
                st.error(f"读取模板 {path} 失败：{e}")
                st.stop()

        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            count = 0
            for i, rec in enumerate(records):
                fields = rec.get("fields", {})
                if not any(fields.values()):
                    continue

                mapping = {}
                for tpl_key, vika_col in FIELD_MAP.items():
                    v = fields.get(vika_col, "")
                    if isinstance(v, list):
                        v = ",".join(str(x) for x in v)
                    mapping[tpl_key] = v or ""

                company = fields.get("公司名字", f"row{i+1}")
                if isinstance(company, list):
                    company = ",".join(str(x) for x in company)

                legal_name = fields.get("法人名字", "")
                if isinstance(legal_name, list):
                    legal_name = ",".join(str(x) for x in legal_name)

                for tpl_name, tpl_bytes in templates_bytes.items():
                    is_mandat = tpl_name == "MANDAT"
                    signature_png = None

                    if is_mandat and legal_name:
                        font_path = pick_font(legal_name)
                        if font_path:
                            signature_png = os.path.join(tempfile.gettempdir(), f"sig_{i}.png")
                            make_signature_png(str(legal_name), font_path, signature_png)

                    doc_buf = render_docx(tpl_bytes, mapping, signature_png, is_mandat)
                    docx_bytes = doc_buf.read()

                    if tpl_name == "MANDAT":
                        fname_base = f"mandat-{company}"
                    elif tpl_name == "STATUTS":
                        fname_base = f"status-{company}"
                    else:
                        fname_base = f"row{i+1}_{company}_{tpl_name}"

                    zf.writestr(f"{fname_base}.docx", docx_bytes)

                    pdf_bytes = docx_to_pdf(docx_bytes, tempfile.gettempdir())
                    if pdf_bytes:
                        zf.writestr(f"{fname_base}.pdf", pdf_bytes)

                    if signature_png and os.path.exists(signature_png):
                        os.remove(signature_png)

                    count += 1

        zip_buf.seek(0)
        st.session_state["zip_data"] = zip_buf.getvalue()
        st.session_state["gen_count"] = count

if "zip_data" in st.session_state:
    st.success(f"已生成 {st.session_state.get('gen_count', 0)} 套文档（Word + PDF）")
    st.download_button(
        "下载 ZIP",
        data=st.session_state["zip_data"],
        file_name="generated_docs.zip",
        mime="application/zip",
    )