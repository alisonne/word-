import streamlit as st
import requests
import io
import zipfile
from docx import Document

st.set_page_config(page_title="维格表 Word 批量生成", layout="wide")
st.title("维格表 Word 批量生成器")

# ===== 配置区 =====
st.sidebar.header("维格表配置")
api_token = st.secrets.get("spcdCArUzArlW", "")
datasheet_id = st.sidebar.text_input("Datasheet ID (dst...)")
view_id = st.sidebar.text_input("View ID (可选，viw...)")
attach_fields = st.sidebar.text_input("附件字段名（逗号分隔）", value="附件mandat,附件status")
max_records = st.sidebar.number_input("最多拉取记录数", min_value=1, max_value=1000, value=100)

# ===== 拉取记录 =====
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
            break
        data = resp.json()
        if not data.get("success", False):
            st.error(f"维格表返回错误: {data}")
            break
        records = data.get("data", {}).get("records", [])
        all_records.extend(records)
        page = data.get("data", {}).get("pageNum", 1)
        total = data.get("data", {}).get("total", len(all_records))
        if len(all_records) >= total or len(all_records) >= max_records:
            break
        params["pageNum"] = page + 1
        if len(all_records) > 5000:
            break
    return all_records[:max_records]

if st.button("拉取记录"):
    if not api_token or not datasheet_id:
        st.warning("请先填写 API Token 和 Datasheet ID")
    else:
        st.session_state["records"] = fetch_records(api_token, datasheet_id, view_id or None)
        st.success(f"已拉取 {len(st.session_state.get('records', []))} 条记录")

records = st.session_state.get("records", [])

# ===== 展示附件数量 =====
if records:
    field_list = [f.strip() for f in attach_fields.split(",") if f.strip()]
    st.subheader("记录与附件统计")
    summary = []
    for i, rec in enumerate(records):
        fields = rec.get("fields", {})
        row_info = {"行": i + 1}
        for f in field_list:
            atts = fields.get(f) or []
            row_info[f] = len(atts)
        summary.append(row_info)
    st.dataframe(summary)

    # ===== 下载附件并打包 zip =====
    if st.button("生成并打包全部附件"):
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            count = 0
            for i, rec in enumerate(records):
                fields = rec.get("fields", {})
                for f in field_list:
                    atts = fields.get(f) or []
                    for j, att in enumerate(atts):
                        name = att.get("name") or f"file_{i}_{j}.docx"
                        url = att.get("url")
                        if not url:
                            continue
                        r = requests.get(url)
                        if r.status_code == 200:
                            zf.writestr(f"row{i+1}_{f}_{j+1}_{name}", r.content)
                            count += 1
        zip_buf.seek(0)
        st.success(f"已打包 {count} 个附件")
        st.download_button(
            label="下载 ZIP",
            data=zip_buf,
            file_name="vika_attachments.zip",
            mime="application/zip"
        )