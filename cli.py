"""ใช้ตรวจไฟล์จาก command line:  python cli.py myfile.xlsx --csv out.csv"""
import argparse, json, sys
import pandas as pd
from xlaudit.engine import audit

ap = argparse.ArgumentParser(description="ตรวจสอบความถูกต้องของสูตรในไฟล์ Excel")
ap.add_argument("file")
ap.add_argument("--csv", help="บันทึกรายการปัญหาเป็น CSV")
ap.add_argument("--tol", type=float, default=0.005, help="ค่าคลาดเคลื่อนที่ยอมรับได้")
ap.add_argument("--fail-on-high", action="store_true", help="exit code 1 ถ้าพบปัญหาระดับสูง")
a = ap.parse_args()

r = audit(a.file, abs_tol=a.tol)
print(json.dumps(r.stats, ensure_ascii=False, indent=2))
df = pd.DataFrame([f.as_dict() for f in r.findings])
if a.csv and not df.empty:
    df.to_csv(a.csv, index=False, encoding="utf-8-sig")
    print(f"เขียนไฟล์ {a.csv} แล้ว ({len(df)} รายการ)")
sys.exit(1 if (a.fail_on_high and r.stats["high"]) else 0)
