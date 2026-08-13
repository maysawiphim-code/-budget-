# 🧮 Excel Formula Auditor

เว็บแอปสำหรับ **ตรวจสอบความถูกต้องของการคำนวณในไฟล์ Excel** — อัปโหลดไฟล์ `.xlsx` / `.xlsm`
ระบบจะคำนวณทุกสูตรใหม่ด้วย engine ของตัวเอง แล้วเทียบกับผลลัพธ์ที่ Excel บันทึกไว้ในไฟล์
พร้อมตรวจความสอดคล้องของสูตรระหว่างแถว คอลัมน์ และระหว่างชีต

## สิ่งที่ตรวจ

| ประเภท | ระดับ | ความหมาย |
|---|---|---|
| `FORMULA_MISMATCH` | 🔴 สูง | คำนวณสูตรใหม่จาก input ในไฟล์แล้วได้ผลไม่ตรงกับค่าที่บันทึกไว้ (ไฟล์ยังไม่ refresh หรือมีคนพิมพ์ค่าทับ) |
| `ERROR_VALUE` | 🔴 สูง | เซลล์ที่เป็น `#REF!` `#DIV/0!` `#VALUE!` `#N/A` ฯลฯ |
| `BROKEN_LINK` | 🔴 สูง | อ้างอิงชีตที่ไม่มีอยู่ หรือลิงก์ไปไฟล์ Excel ภายนอก |
| `HARDCODED` | 🟠 กลาง | ตัวเลขคงที่ที่ถูกพิมพ์ทับกลางช่วงที่เซลล์รอบข้างเป็นสูตร |
| `INCONSISTENT` | 🟠 กลาง | สูตรที่ผิดแผกจากรูปแบบหลักในแถว/คอลัมน์เดียวกัน (เทียบแบบ R1C1) |
| `SHEET_PAIR_DIFF` | 🟠/🟡 | ชีตฝาแฝด เช่น `(OL)` กับ `(BG)` มีสูตรไม่ตรงกัน |

นอกจากนี้ยังสรุป **ผังความสัมพันธ์ระหว่างชีต** ว่าชีตใดดึงค่าจากชีตใดบ้าง กี่จุด

## วิธีทำงาน

`openpyxl` อ่านไฟล์ 2 รอบ — รอบแรกได้ *สูตร* รอบสองได้ *ค่าที่ Excel คำนวณค้างไว้*
เครื่องมือนี้นำสูตรมา parse เป็น AST แล้วคำนวณใหม่โดยดึง input จากค่าที่ค้างไว้
ถ้าผลลัพธ์ไม่ตรง แปลว่าตัวเลขในไฟล์เชื่อถือไม่ได้

รองรับ: `+ - * / ^ % &`, การเปรียบเทียบ, ช่วงเซลล์, การอ้างอิงข้ามชีต และฟังก์ชัน
`SUM AVERAGE MIN MAX COUNT COUNTA IF IFERROR AND OR NOT ROUND ROUNDUP ROUNDDOWN INT ABS
SUMPRODUCT PRODUCT SQRT TRUNC CEILING FLOOR MOD POWER`
สูตรที่ประเมินไม่ได้จะถูกข้ามและนับไว้ใน `recalc_skipped` (ไม่รายงานว่าผิด)

## ติดตั้งและรัน

```bash
git clone https://github.com/<your-username>/excel-formula-auditor.git
cd excel-formula-auditor
pip install -r requirements.txt
streamlit run app.py
```

เปิดเบราว์เซอร์ที่ http://localhost:8501

### ใช้จาก command line

```bash
python cli.py path/to/file.xlsx --csv report.csv --fail-on-high
```

`--fail-on-high` จะคืน exit code 1 เมื่อพบปัญหาระดับสูง เหมาะกับการเสียบใน CI

## Deploy ขึ้น Streamlit Community Cloud

1. push โค้ดทั้งหมดขึ้น GitHub repo (public หรือ private ก็ได้)
2. ไปที่ https://share.streamlit.io → **New app**
3. เลือก repo, branch `main`, main file path = `app.py`
4. กด **Deploy** — Streamlit จะติดตั้งจาก `requirements.txt` ให้เอง

ไฟล์ที่อัปโหลดถูกประมวลผลในหน่วยความจำเท่านั้น ไม่มีการเขียนลงดิสก์ของเซิร์ฟเวอร์

## โครงสร้างโปรเจกต์

```
├── app.py                 # หน้าเว็บ Streamlit
├── cli.py                 # ใช้งานผ่าน command line
├── xlaudit/
│   ├── __init__.py
│   └── engine.py          # tokenizer + parser + evaluator + ตัวตรวจทั้ง 6 แบบ
├── requirements.txt
└── .streamlit/config.toml
```

## ข้อจำกัด

- สูตรที่ใช้ `VLOOKUP` `INDEX/MATCH` `SUMIFS` `XLOOKUP` array formula และฟังก์ชันวันที่/ข้อความ
  จะถูก **ข้าม** ไม่ใช่ตัดสินว่าผิด — ดูตัวเลข "ตรวจสอบได้ (%)" เพื่อรู้ความครอบคลุม
- ไฟล์ที่ไม่เคยเปิดด้วย Excel มาก่อนจะไม่มีค่า cache ทำให้ตรวจ `FORMULA_MISMATCH` ไม่ได้
- `INCONSISTENT` เป็น heuristic — สูตรที่ตั้งใจให้ต่างจะถูกรายงานด้วย ให้ใช้ประกอบการพิจารณา

## License

MIT
