"""
Excel Formula Auditor — เว็บตรวจสอบความถูกต้องของการคำนวณในไฟล์ Excel
รันด้วย:  streamlit run app.py
"""

import io
from datetime import datetime

import pandas as pd
import streamlit as st

from xlaudit.engine import WorkbookAuditor

st.set_page_config(page_title="ตรวจสอบสูตร Excel", page_icon="🧮", layout="wide")

CATEGORY_INFO = {
    "FORMULA_MISMATCH": ("❌ คำนวณไม่ตรง", "คำนวณสูตรใหม่จาก input ในไฟล์แล้วได้ผลไม่ตรงกับค่าที่บันทึกไว้"),
    "ERROR_VALUE": ("🚨 ค่า Error", "เซลล์ที่แสดง #REF! #DIV/0! #VALUE! #N/A ฯลฯ"),
    "HARDCODED": ("✏️ พิมพ์ทับสูตร", "ตัวเลขคงที่ที่แทรกอยู่กลางช่วงที่ควรเป็นสูตร"),
    "INCONSISTENT": ("🔀 สูตรไม่สม่ำเสมอ", "สูตรที่ผิดแผกจากรูปแบบหลักในแถว/คอลัมน์เดียวกัน"),
    "BROKEN_LINK": ("🔗 ลิงก์เสีย", "อ้างอิงชีตที่ไม่มีอยู่ หรือลิงก์ไปไฟล์ภายนอก"),
    "SHEET_PAIR_DIFF": ("👯 ชีตคู่ไม่ตรงกัน", "ชีตฝาแฝด เช่น (OL) กับ (BG) มีสูตรต่างกัน"),
}
SEV_ICON = {"HIGH": "🔴 สูง", "MEDIUM": "🟠 กลาง", "LOW": "🟡 ต่ำ"}


# --------------------------------------------------------------------------
# Sidebar
# --------------------------------------------------------------------------
with st.sidebar:
    st.header("⚙️ ตั้งค่าการตรวจ")
    checks = st.multiselect(
        "หัวข้อที่ต้องการตรวจ",
        options=list(CATEGORY_INFO.keys()),
        default=list(CATEGORY_INFO.keys()),
        format_func=lambda k: CATEGORY_INFO[k][0],
    )
    abs_tol = st.number_input(
        "ค่าคลาดเคลื่อนที่ยอมรับได้ (บาท)", value=0.005, min_value=0.0,
        step=0.005, format="%.4f",
        help="ผลต่างที่น้อยกว่านี้ถือว่าเป็นการปัดเศษ ไม่นับว่าผิด",
    )
    min_group = st.slider(
        "ขนาดกลุ่มขั้นต่ำสำหรับตรวจความสม่ำเสมอ", 3, 15, 5,
        help="ต้องมีสูตรอย่างน้อยกี่เซลล์ในแถว/คอลัมน์ จึงจะเทียบรูปแบบกัน",
    )
    st.divider()
    st.caption("คำอธิบายหัวข้อตรวจ")
    for k, (label, desc) in CATEGORY_INFO.items():
        st.caption(f"**{label}** — {desc}")


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------
st.title("🧮 ตรวจสอบความถูกต้องของการคำนวณในไฟล์ Excel")
st.write(
    "อัปโหลดไฟล์ `.xlsx` / `.xlsm` ระบบจะ **คำนวณทุกสูตรใหม่** แล้วเทียบกับผลลัพธ์ที่เก็บอยู่ในไฟล์ "
    "พร้อมตรวจความสัมพันธ์และความสอดคล้องระหว่างชีต"
)

uploaded = st.file_uploader("เลือกไฟล์ Excel", type=["xlsx", "xlsm"])

if not uploaded:
    st.info("👆 อัปโหลดไฟล์เพื่อเริ่มตรวจสอบ — ไฟล์จะถูกประมวลผลในหน่วยความจำเท่านั้น ไม่มีการบันทึกลงเซิร์ฟเวอร์")
    st.stop()

with st.spinner("กำลังอ่านไฟล์และคำนวณสูตรใหม่ทั้งหมด..."):
    data = io.BytesIO(uploaded.getvalue())
    auditor = WorkbookAuditor(
        data, abs_tol=abs_tol, min_group=min_group, checks=set(checks)
    )
    result = auditor.run()

s = result.stats
df = pd.DataFrame([f.as_dict() for f in result.findings])

# ---- สรุปตัวเลข ----------------------------------------------------------
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("ชีตทั้งหมด", s["sheets"])
c2.metric("สูตรทั้งหมด", f"{s['total_formulas']:,}")
c3.metric("ตรวจสอบได้", f"{s['verify_coverage']}%",
          help="สัดส่วนสูตรที่ระบบคำนวณซ้ำได้จริง")
c4.metric("ความถูกต้อง",
          f"{s['accuracy']}%" if s["accuracy"] is not None else "—",
          help="สัดส่วนสูตรที่คำนวณใหม่แล้วตรงกับค่าในไฟล์")
c5.metric("ประเด็นที่พบ", f"{s['findings']:,}",
          delta=f"ร้ายแรง {s['high']}", delta_color="inverse")

if s["high"] == 0 and s.get("recalc_mismatch", 0) == 0:
    st.success(
        f"✅ ตรวจสูตร {s['total_formulas']:,} สูตร คำนวณใหม่ตรงกับค่าในไฟล์ทั้งหมด "
        "และไม่พบเซลล์ที่เป็นค่า error"
    )
else:
    st.error(
        f"❌ พบประเด็นร้ายแรง {s['high']} รายการ "
        f"(คำนวณไม่ตรง {s.get('recalc_mismatch', 0)} เซลล์) — ดูรายละเอียดในแท็บ “รายการปัญหา”"
    )

tab1, tab2, tab3, tab4 = st.tabs(
    ["📋 รายการปัญหา", "📑 สรุปรายชีต", "🔗 ความสัมพันธ์ระหว่างชีต", "📥 ดาวน์โหลดรายงาน"]
)

# ---- แท็บ 1: รายการปัญหา ------------------------------------------------
with tab1:
    if df.empty:
        st.success("ไม่พบประเด็นใด ๆ ตามเงื่อนไขที่เลือก 🎉")
    else:
        f1, f2, f3 = st.columns(3)
        sev_sel = f1.multiselect("ระดับความสำคัญ", ["HIGH", "MEDIUM", "LOW"],
                                 default=["HIGH", "MEDIUM", "LOW"],
                                 format_func=lambda x: SEV_ICON[x])
        cat_sel = f2.multiselect("ประเภท", sorted(df["category"].unique()),
                                 default=sorted(df["category"].unique()),
                                 format_func=lambda k: CATEGORY_INFO.get(k, (k, ""))[0])
        sheet_sel = f3.multiselect("ชีต", sorted(df["sheet"].unique()),
                                   default=sorted(df["sheet"].unique()))

        view = df[
            df["severity"].isin(sev_sel)
            & df["category"].isin(cat_sel)
            & df["sheet"].isin(sheet_sel)
        ].copy()

        st.caption(f"แสดง {len(view):,} จาก {len(df):,} รายการ")
        view.insert(0, "ระดับ", view["severity"].map(SEV_ICON))
        view["ประเภท"] = view["category"].map(lambda k: CATEGORY_INFO.get(k, (k, ""))[0])
        st.dataframe(
            view[["ระดับ", "ประเภท", "sheet", "cell", "formula",
                  "cached", "expected", "diff", "message"]].rename(columns={
                      "sheet": "ชีต", "cell": "เซลล์", "formula": "สูตร",
                      "cached": "ค่าที่อยู่ในไฟล์", "expected": "ค่าที่ควรจะเป็น",
                      "diff": "ผลต่าง", "message": "คำอธิบาย"}),
            use_container_width=True, hide_index=True, height=520,
        )

# ---- แท็บ 2: สรุปรายชีต --------------------------------------------------
with tab2:
    sdf = pd.DataFrame(result.sheet_summary).rename(columns={
        "sheet": "ชีต", "formulas": "จำนวนสูตร", "cells": "เซลล์ที่มีข้อมูล",
        "HIGH": "🔴 สูง", "MEDIUM": "🟠 กลาง", "LOW": "🟡 ต่ำ"})
    st.dataframe(sdf, use_container_width=True, hide_index=True)
    st.bar_chart(sdf.set_index("ชีต")[["🔴 สูง", "🟠 กลาง", "🟡 ต่ำ"]])

# ---- แท็บ 3: ความสัมพันธ์ ------------------------------------------------
with tab3:
    if result.dependency_edges:
        edf = pd.DataFrame(result.dependency_edges).rename(columns={
            "from_sheet": "ชีตต้นทาง (ที่มีสูตร)", "to_sheet": "ชีตปลายทาง (ที่ถูกอ้างอิง)",
            "refs": "จำนวนการอ้างอิง"})
        st.dataframe(edf, use_container_width=True, hide_index=True)
        st.graphviz_chart(
            "digraph G { rankdir=LR; node [shape=box, style=rounded]; "
            + " ".join(
                f'"{e["from_sheet"]}" -> "{e["to_sheet"]}" [label="{e["refs"]}"];'
                for e in result.dependency_edges
            )
            + " }"
        )
    else:
        st.warning(
            "ไม่พบสูตรที่อ้างอิงข้ามชีตเลย — แต่ละชีตคำนวณแยกอิสระจากกัน "
            "หากตั้งใจให้ยอดรวมของชีตหนึ่งไปผูกกับอีกชีต ต้องเพิ่มสูตรเชื่อมเอง "
            "เพราะตอนนี้แก้ตัวเลขชีตหนึ่งแล้วอีกชีตจะไม่เปลี่ยนตาม"
        )

# ---- แท็บ 4: ดาวน์โหลด ---------------------------------------------------
with tab4:
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    base = uploaded.name.rsplit(".", 1)[0]

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        pd.DataFrame([s]).T.rename(columns={0: "ค่า"}).to_excel(w, sheet_name="สรุป")
        (df if not df.empty else pd.DataFrame(columns=["category"])).to_excel(
            w, sheet_name="รายการปัญหา", index=False)
        pd.DataFrame(result.sheet_summary).to_excel(w, sheet_name="รายชีต", index=False)
        pd.DataFrame(result.dependency_edges).to_excel(
            w, sheet_name="ความสัมพันธ์", index=False)
    st.download_button("📊 ดาวน์โหลดรายงาน Excel", buf.getvalue(),
                       f"audit_{base}_{stamp}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    if not df.empty:
        st.download_button("📄 ดาวน์โหลด CSV", df.to_csv(index=False).encode("utf-8-sig"),
                           f"audit_{base}_{stamp}.csv", "text/csv")

st.caption("Excel Formula Auditor · ประมวลผลในหน่วยความจำ ไม่มีการเก็บไฟล์ไว้บนเซิร์ฟเวอร์")
