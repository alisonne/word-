import streamlit as st
import requests
import io
import zipfile
from docx import Document

st.set_page_config(page_title="维格表双文档批量生成", layout="wide")
st.title("维格表双文档批量生成器")

# ===== 写死配置 =====
api_token = "uskRMQcV8A039hEWYeaP4H1"
datasheet_id = "dstffZjP0pfzJyYY8B"
view_id = ""  # 可留空
max_records = 100

# 模板文件（已上传到 GitHub 仓库根目录）
TEMPLATES = {
    "MANDAT": "MANDAT-.docx",
    "STATUTS": "statuts_FR-.docx",
}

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

def render_docx(template_bytes, mapping):
    doc = Document(io.BytesIO(template_bytes))
    for p in doc.paragraphs:
        replace_in_paragraph(p, mapping)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_in_paragraph(p, mapping)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

def load_template(file_path):
    # 从 GitHub 仓库当前目录读取模板文件
    with open(file_path, "rb") as f:
        return f.read()

if st.button("拉取维格表记录并生成"):
    with st.spinner("正在拉取..."):
        records = fetch_records(api_token, datasheet_id, view_id or None)
        st.session_state["records"] = records
    st.success(f"已拉取 {len(records)} 条记录")

records = st.session_state.get("records", [])

if records and st.button("批量生成两份文档并打包"):
    # 字段映射：模板占位符 -> 维格表列名
    # 注意：表里没有的字段先留空，需要的话在维格表补列并改这里
    FIELD_MAP = {
        "公司名字": "公司名字",
        "公司邮箱": "公司邮箱",
        "公司地址": "公司城市",       # 地址没有就用城市
        "公司城市": "公司城市",
        "公司成立日期": "公司成立日期",
        "注册资本": "注册资本",
        "生效日期": "生效日期",
        "签字日期": "签字日期",
        "法人名字": "",               # 表里没有，补列后改这里
        "法人姓名": "",               # 同上
        "身份证地址": "",             # 同上
        "身份证号码": "",             # 同上
    }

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
            # 跳过空行
            if not any(fields.values()):
                continue

            mapping = {}
            for tpl_key, vika_col in FIELD_MAP.items():
                if vika_col:
                    v = fields.get(vika_col, "")
                    if isinstance(v, list):
                        v = ",".join(str(x) for x in v)
                    mapping[tpl_key] = v
                else:
                    mapping[tpl_key] = ""

            company = fields.get("公司名字", f"row{i+1}")
            if isinstance(company, list):
                company = ",".join(str(x) for x in company)

            for tpl_name, tpl_bytes in templates_bytes.items():
                doc_buf = render_docx(tpl_bytes, mapping)
                fname = f"row{i+1}_{company}_{tpl_name}.docx"
                zf.writestr(fname, doc_buf.read())
                count += 1

    zip_buf.seek(0)
    st.success(f"已生成 {count} 份文档")
    st.download_button("下载 ZIP", data=zip_buf, file_name="generated_docs.zip", mime="application/zip")