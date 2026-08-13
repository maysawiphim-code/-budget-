
"""
excel_auditor.py — ตรวจสอบความถูกต้องของการคำนวณในไฟล์ Excel (ไฟล์เดียวจบ)
=========================================================================

รวม 2 โหมดไว้ในไฟล์เดียว
  1) โหมดทั่วไป   — ใช้ได้กับไฟล์ Excel ใด ๆ คำนวณทุกสูตรใหม่แล้วเทียบกับค่าที่เก็บในไฟล์
                     พร้อมตรวจค่า error / เลขพิมพ์ทับสูตร / สูตรไม่สม่ำเสมอ / ลิงก์เสีย /
                     ชีตคู่ (OL)-(BG) / อ้างอัตราผิดตัว / ช่วงรวมยอดไม่ครบ
  2) โหมดเชิงลึก  — รู้โครงสร้างจริงของ 4 ชีตค่าเดินทาง จึงตรวจถึงระดับตรรกะทางธุรกิจ
                     APP.Travel_Local(OL) · APP.Travel_Local(BG) ·
                     ค่าเดินทางทีมซื้อบิล · ค่าเดินทางทีมจับตัวเลข

ใช้งาน
------
    streamlit run excel_auditor.py                  # เปิดเป็นเว็บ (ทั้ง 2 โหมด)
    python excel_auditor.py ไฟล์.xlsx               # command line ทั้ง 2 โหมด
    python excel_auditor.py ไฟล์.xlsx --deep        # เฉพาะเชิงลึก
    python excel_auditor.py ไฟล์.xlsx --general     # เฉพาะทั่วไป
    python excel_auditor.py ไฟล์.xlsx --csv out.csv

ต้องการ: openpyxl (+ streamlit, pandas ถ้าจะรันเป็นเว็บ)
คืน exit code 1 เมื่อพบข้อผิดพลาดจริง — เสียบใน CI ได้
"""
from __future__ import annotations

import json
import math
import re
import sys
from dataclasses import dataclass, field, asdict
from typing import Any

import openpyxl
from openpyxl.utils import (
    column_index_from_string,
    get_column_letter,
    range_boundaries,
)

# ----------------------------------------------------------------------------
# ค่าคงที่
# ----------------------------------------------------------------------------

ERROR_LITERALS = {
    "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NULL!", "#NUM!", "#SPILL!", "#CALC!",
}

# ความคลาดเคลื่อนที่ยอมรับได้ (ปัดเศษทศนิยม floating point)
DEFAULT_ABS_TOL = 0.005
DEFAULT_REL_TOL = 1e-6

GENERIC_LABELS = {
    "รวม", "รวมทั้งสิ้น", "ผลรวม", "total", "sum", "grand total", "subtotal",
}

SEVERITY_ORDER = {"HIGH": 0, "MEDIUM": 1, "LOW": 2}


@dataclass
class Finding:
    """1 ประเด็นที่ตรวจพบ"""
    category: str
    severity: str
    sheet: str
    cell: str
    formula: str = ""
    cached: Any = None
    expected: Any = None
    diff: Any = None
    message: str = ""

    def as_dict(self) -> dict:
        return asdict(self)


# ----------------------------------------------------------------------------
# Tokenizer + Parser (recursive descent) สำหรับสูตร Excel ชุดที่พบบ่อย
# ----------------------------------------------------------------------------

TOKEN_RE = re.compile(
    r"""
      (?P<STR>"(?:[^"]|"")*")                       # "ข้อความ"
    | (?P<SHEETREF>(?:'[^']+'|[A-Za-z0-9_\u0E00-\u0E7F.]+)!\$?[A-Za-z]{1,3}\$?\d+
                    (?::\$?[A-Za-z]{1,3}\$?\d+)?)   # Sheet!A1 หรือ Sheet!A1:B9
    | (?P<RANGE>\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+)
    | (?P<REF>\$?[A-Za-z]{1,3}\$?\d+)
    | (?P<FUNC>[A-Za-z_][A-Za-z0-9_.]*(?=\s*\())
    | (?P<NUM>\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)
    | (?P<BOOL>\bTRUE\b|\bFALSE\b)
    | (?P<OP><=|>=|<>|[-+*/^&<>=%])
    | (?P<LP>\()
    | (?P<RP>\))
    | (?P<COMMA>[,;])
    | (?P<WS>\s+)
    """,
    re.VERBOSE,
)


class Unsupported(Exception):
    """สูตรมีอะไรที่ evaluator ยังไม่รองรับ -> ข้ามการตรวจเซลล์นี้"""


class Blank:
    """ตัวแทนเซลล์ว่าง (แยกจาก 0 เพื่อให้ COUNT/ค่าว่างทำงานถูก)"""
    _inst = None

    def __new__(cls):
        if cls._inst is None:
            cls._inst = super().__new__(cls)
        return cls._inst

    def __repr__(self):
        return "<blank>"


BLANK = Blank()


def tokenize(formula: str) -> list[tuple[str, str]]:
    pos, out, n = 0, [], len(formula)
    while pos < n:
        m = TOKEN_RE.match(formula, pos)
        if not m:
            raise Unsupported(f"อ่าน token ไม่ออกที่ตำแหน่ง {pos}: {formula[pos:pos+12]!r}")
        pos = m.end()
        kind = m.lastgroup
        if kind == "WS":
            continue
        out.append((kind, m.group()))
    return out


class Parser:
    """แปลง token เป็น AST"""

    def __init__(self, tokens: list[tuple[str, str]]):
        self.t = tokens
        self.i = 0

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else (None, None)

    def next(self):
        tok = self.peek()
        self.i += 1
        return tok

    def expect(self, kind):
        k, v = self.next()
        if k != kind:
            raise Unsupported(f"คาดหวัง {kind} แต่เจอ {v!r}")
        return v

    # ลำดับความสำคัญ: & และเปรียบเทียบ < +- < */ < ^ < unary < atom
    def parse(self):
        node = self.parse_compare()
        if self.i != len(self.t):
            raise Unsupported("มี token เหลือค้างหลัง parse")
        return node

    def parse_compare(self):
        left = self.parse_concat()
        while self.peek()[0] == "OP" and self.peek()[1] in ("=", "<", ">", "<=", ">=", "<>"):
            op = self.next()[1]
            left = ("binop", op, left, self.parse_concat())
        return left

    def parse_concat(self):
        left = self.parse_add()
        while self.peek()[0] == "OP" and self.peek()[1] == "&":
            self.next()
            left = ("binop", "&", left, self.parse_add())
        return left

    def parse_add(self):
        left = self.parse_mul()
        while self.peek()[0] == "OP" and self.peek()[1] in ("+", "-"):
            op = self.next()[1]
            left = ("binop", op, left, self.parse_mul())
        return left

    def parse_mul(self):
        left = self.parse_pow()
        while self.peek()[0] == "OP" and self.peek()[1] in ("*", "/"):
            op = self.next()[1]
            left = ("binop", op, left, self.parse_pow())
        return left

    def parse_pow(self):
        left = self.parse_unary()
        while self.peek()[0] == "OP" and self.peek()[1] == "^":
            self.next()
            left = ("binop", "^", left, self.parse_unary())
        return left

    def parse_unary(self):
        k, v = self.peek()
        if k == "OP" and v in ("-", "+"):
            self.next()
            return ("unary", v, self.parse_unary())
        node = self.parse_atom()
        # postfix %
        while self.peek()[0] == "OP" and self.peek()[1] == "%":
            self.next()
            node = ("percent", node)
        return node

    def parse_atom(self):
        k, v = self.next()
        if k == "NUM":
            return ("num", float(v))
        if k == "STR":
            return ("str", v[1:-1].replace('""', '"'))
        if k == "BOOL":
            return ("bool", v.upper() == "TRUE")
        if k == "FUNC":
            self.expect("LP")
            args = []
            if self.peek()[0] != "RP":
                args.append(self.parse_compare())
                while self.peek()[0] == "COMMA":
                    self.next()
                    args.append(self.parse_compare())
            self.expect("RP")
            return ("func", v.upper().replace("_XLFN.", ""), args)
        if k == "LP":
            node = self.parse_compare()
            self.expect("RP")
            return node
        if k in ("REF", "RANGE", "SHEETREF"):
            return ("ref", v)
        raise Unsupported(f"token ที่ยังไม่รองรับ: {v!r}")


# ----------------------------------------------------------------------------
# Evaluator
# ----------------------------------------------------------------------------

SUPPORTED_FUNCS = {
    "SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "ROUND", "ROUNDUP", "ROUNDDOWN",
    "INT", "ABS", "IF", "IFERROR", "AND", "OR", "NOT", "SUMPRODUCT", "PRODUCT", "SQRT",
    "TRUNC", "CEILING", "FLOOR", "MOD", "POWER",
}


class Evaluator:
    """คำนวณ AST โดยดึงค่า input จาก cached value ของเวิร์กบุ๊ก"""

    def __init__(self, values: dict[str, dict[tuple[int, int], Any]], cur_sheet: str):
        self.values = values          # {sheet: {(row, col): value}}
        self.cur = cur_sheet

    # -- การเข้าถึงเซลล์ --------------------------------------------------
    def cell(self, sheet: str, row: int, col: int):
        v = self.values.get(sheet, {}).get((row, col), None)
        if v is None:
            return BLANK
        if isinstance(v, str) and v.strip() in ERROR_LITERALS:
            raise Unsupported("input เป็นค่า error")
        return v

    def resolve(self, ref: str) -> list:
        sheet = self.cur
        if "!" in ref:
            sheet_part, ref = ref.split("!", 1)
            sheet = sheet_part.strip("'")
            if sheet.startswith("[") or sheet not in self.values:
                raise Unsupported(f"อ้างอิงชีต/ไฟล์ภายนอก: {sheet}")
        ref = ref.replace("$", "")
        if ":" in ref:
            c1, r1, c2, r2 = range_boundaries(ref)
            return [self.cell(sheet, r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        m = re.fullmatch(r"([A-Za-z]{1,3})(\d+)", ref)
        if not m:
            raise Unsupported(f"อ้างอิงไม่ถูกรูปแบบ: {ref}")
        return [self.cell(sheet, int(m.group(2)), column_index_from_string(m.group(1)))]

    # -- helper -----------------------------------------------------------
    @staticmethod
    def _num(v) -> float:
        if v is BLANK or v is None:
            return 0.0
        if isinstance(v, bool):
            return 1.0 if v else 0.0
        if isinstance(v, (int, float)):
            return float(v)
        if isinstance(v, str):
            s = v.strip().replace(",", "")
            if s == "":
                return 0.0
            try:
                return float(s)
            except ValueError:
                raise Unsupported(f"แปลงเป็นตัวเลขไม่ได้: {v!r}")
        raise Unsupported(f"ชนิดข้อมูลที่ไม่รองรับ: {type(v)}")

    @staticmethod
    def _nums(vals) -> list[float]:
        out = []
        for v in vals:
            if v is BLANK or v is None or isinstance(v, str):
                continue          # SUM ข้ามข้อความและเซลล์ว่าง เหมือน Excel
            out.append(float(v))
        return out

    def scalar(self, node) -> Any:
        v = self.eval(node)
        if isinstance(v, list):
            if len(v) != 1:
                raise Unsupported("ต้องการค่าเดี่ยวแต่ได้ช่วงข้อมูล")
            return v[0]
        return v

    # -- ตัวคำนวณหลัก ------------------------------------------------------
    def eval(self, node):
        kind = node[0]

        if kind == "num":
            return node[1]
        if kind == "str":
            return node[1]
        if kind == "bool":
            return node[1]
        if kind == "ref":
            vals = self.resolve(node[1])
            return vals if len(vals) > 1 else vals[0]
        if kind == "unary":
            v = self._num(self.scalar(node[2]))
            return -v if node[1] == "-" else v
        if kind == "percent":
            return self._num(self.scalar(node[1])) / 100.0
        if kind == "binop":
            return self._binop(node[1], node[2], node[3])
        if kind == "func":
            return self._func(node[1], node[2])
        raise Unsupported(f"node ที่ไม่รู้จัก: {kind}")

    def _binop(self, op, ln, rn):
        if op == "&":
            return f"{self._text(self.scalar(ln))}{self._text(self.scalar(rn))}"

        lv, rv = self.scalar(ln), self.scalar(rn)

        if op in ("=", "<>", "<", ">", "<=", ">="):
            l2, r2 = lv, rv
            if isinstance(l2, str) or isinstance(r2, str):
                if l2 is BLANK:
                    l2 = ""
                if r2 is BLANK:
                    r2 = ""
                l2 = str(l2).strip().upper() if not isinstance(l2, (int, float)) else l2
                r2 = str(r2).strip().upper() if not isinstance(r2, (int, float)) else r2
                if type(l2) is not type(r2):
                    return op == "<>"
            else:
                l2, r2 = self._num(l2), self._num(r2)
            return {
                "=": l2 == r2, "<>": l2 != r2, "<": l2 < r2,
                ">": l2 > r2, "<=": l2 <= r2, ">=": l2 >= r2,
            }[op]

        a, b = self._num(lv), self._num(rv)
        if op == "+":
            return a + b
        if op == "-":
            return a - b
        if op == "*":
            return a * b
        if op == "/":
            if b == 0:
                raise Unsupported("หารด้วยศูนย์")
            return a / b
        if op == "^":
            return a ** b
        raise Unsupported(f"operator ที่ไม่รองรับ: {op}")

    @staticmethod
    def _text(v):
        if v is BLANK or v is None:
            return ""
        if isinstance(v, bool):
            return "TRUE" if v else "FALSE"
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return str(v)

    def _flat(self, args) -> list:
        out = []
        for a in args:
            v = self.eval(a)
            out.extend(v if isinstance(v, list) else [v])
        return out

    def _func(self, name, args):
        if name not in SUPPORTED_FUNCS:
            raise Unsupported(f"ฟังก์ชันที่ยังไม่รองรับ: {name}")

        if name == "IF":
            cond = self.scalar(args[0])
            cond = bool(cond) if isinstance(cond, bool) else self._num(cond) != 0
            if cond:
                return self.scalar(args[1])
            return self.scalar(args[2]) if len(args) > 2 else False

        if name == "IFERROR":
            try:
                return self.scalar(args[0])
            except Unsupported:
                return self.scalar(args[1])

        if name in ("AND", "OR"):
            vals = [bool(v) if isinstance(v, bool) else self._num(v) != 0
                    for v in self._flat(args) if v is not BLANK]
            return all(vals) if name == "AND" else any(vals)
        if name == "NOT":
            v = self.scalar(args[0])
            return not (bool(v) if isinstance(v, bool) else self._num(v) != 0)

        if name == "SUM":
            return sum(self._nums(self._flat(args)))
        if name == "PRODUCT":
            p = 1.0
            for v in self._nums(self._flat(args)):
                p *= v
            return p
        if name == "AVERAGE":
            nums = self._nums(self._flat(args))
            if not nums:
                raise Unsupported("AVERAGE ของช่วงว่าง")
            return sum(nums) / len(nums)
        if name in ("MIN", "MAX"):
            nums = self._nums(self._flat(args))
            if not nums:
                return 0.0
            return min(nums) if name == "MIN" else max(nums)
        if name == "COUNT":
            return float(len(self._nums(self._flat(args))))
        if name == "COUNTA":
            return float(len([v for v in self._flat(args)
                              if v is not BLANK and v is not None and v != ""]))
        if name == "SUMPRODUCT":
            arrays = []
            for a in args:
                v = self.eval(a)
                arrays.append([self._num(x) for x in (v if isinstance(v, list) else [v])])
            if len({len(x) for x in arrays}) != 1:
                raise Unsupported("SUMPRODUCT ขนาดช่วงไม่เท่ากัน")
            return sum(math.prod(vals) for vals in zip(*arrays))

        # ฟังก์ชันตัวเลขทั่วไป
        v = self._num(self.scalar(args[0]))
        d = int(self._num(self.scalar(args[1]))) if len(args) > 1 else 0
        if name == "ROUND":
            f = 10 ** d
            return math.floor(abs(v) * f + 0.5) / f * (1 if v >= 0 else -1)
        if name == "ROUNDUP":
            f = 10 ** d
            return math.ceil(abs(v) * f) / f * (1 if v >= 0 else -1)
        if name in ("ROUNDDOWN", "TRUNC"):
            f = 10 ** d
            return math.floor(abs(v) * f) / f * (1 if v >= 0 else -1)
        if name == "INT":
            return float(math.floor(v))
        if name == "ABS":
            return abs(v)
        if name == "SQRT":
            return math.sqrt(v)
        if name == "POWER":
            return v ** d
        if name == "MOD":
            b = self._num(self.scalar(args[1]))
            if b == 0:
                raise Unsupported("MOD หารด้วยศูนย์")
            return math.fmod(v, b) if (v * b) > 0 else v - b * math.floor(v / b)
        if name in ("CEILING", "FLOOR"):
            step = self._num(self.scalar(args[1])) if len(args) > 1 else 1.0
            if step == 0:
                raise Unsupported("step = 0")
            return (math.ceil(v / step) if name == "CEILING" else math.floor(v / step)) * step
        raise Unsupported(name)


def evaluate_formula(formula: str, values: dict, sheet: str):
    """คำนวณสูตร 1 สูตร -> ค่าที่ควรจะเป็น (raise Unsupported ถ้าประเมินไม่ได้)"""
    body = formula.lstrip("=").lstrip("+").strip()
    if body.startswith("{"):
        raise Unsupported("array formula")
    ast = Parser(tokenize(body)).parse()
    return Evaluator(values, sheet).eval(ast)


# ----------------------------------------------------------------------------
# ตัวช่วยเปรียบเทียบ pattern ของสูตร (แปลงเป็น R1C1)
# ----------------------------------------------------------------------------

REF_IN_FORMULA = re.compile(
    r"(?:(?P<sheet>'[^']+'|[A-Za-z0-9_\u0E00-\u0E7F.]+)!)?"
    r"(?P<abscol>\$?)(?P<col>[A-Za-z]{1,3})(?P<absrow>\$?)(?P<row>\d+)\b"
)


def to_r1c1(formula: str, row: int, col: int) -> str:
    """แปลงสูตรเป็นรูปแบบ R1C1 เพื่อเทียบว่าสูตรในแถวเดียวกัน 'pattern เดียวกัน' หรือไม่"""
    def repl(m):
        sheet = f"{m.group('sheet')}!" if m.group("sheet") else ""
        c = column_index_from_string(m.group("col"))
        r = int(m.group("row"))
        rs = f"R{r}" if m.group("absrow") else f"R[{r - row}]"
        cs = f"C{c}" if m.group("abscol") else f"C[{c - col}]"
        return f"{sheet}{rs}{cs}"
    return REF_IN_FORMULA.sub(repl, formula)


def to_anchor_pattern(formula: str, row: int, col: int) -> str:
    """
    normalize สูตรแบบ 'เน้นจุดยึด': การอ้างอิงในแถวเดียวกันแปลงเป็นตำแหน่งสัมพัทธ์
    ส่วนการอ้างอิงไปแถวอื่น (= เซลล์อัตรา/ค่าคงที่ที่ถูกยึดไว้) คงชื่อเซลล์จริงไว้
    ทำให้ =M7*I20 กับ =M7*I24 ได้ pattern เดียวกัน แต่ =M8*I27 ต่างออกไป
    """
    def repl(m):
        sheet = f"{m.group('sheet')}!" if m.group("sheet") else ""
        c = column_index_from_string(m.group("col"))
        r = int(m.group("row"))
        if r == row:
            return f"{sheet}C[{c - col}]"
        return f"{sheet}{get_column_letter(c)}{r}"
    return REF_IN_FORMULA.sub(repl, formula)


def sheet_key(name: str) -> str:
    """ตัดตัวห้อย (OL)/(BG) ออก เพื่อจับคู่ชีตฝาแฝด"""
    return re.sub(r"[\s_]*\(?(OL|BG)\)?\s*$", "", name.strip(), flags=re.I).strip(" _-")


# ----------------------------------------------------------------------------
# Auditor
# ----------------------------------------------------------------------------

@dataclass
class AuditResult:
    findings: list[Finding] = field(default_factory=list)
    stats: dict = field(default_factory=dict)
    sheet_summary: list[dict] = field(default_factory=list)
    dependency_edges: list[dict] = field(default_factory=list)

    def add(self, f: Finding):
        self.findings.append(f)


class WorkbookAuditor:
    def __init__(
        self,
        path_or_buffer,
        abs_tol: float = DEFAULT_ABS_TOL,
        rel_tol: float = DEFAULT_REL_TOL,
        min_group: int = 3,
        checks: set[str] | None = None,
    ):
        self.abs_tol = abs_tol
        self.rel_tol = rel_tol
        self.min_group = min_group
        self.checks = checks or {
            "FORMULA_MISMATCH", "ERROR_VALUE", "HARDCODED",
            "INCONSISTENT", "BROKEN_LINK", "SHEET_PAIR_DIFF",
        }

        self.wb_f = openpyxl.load_workbook(path_or_buffer, data_only=False, read_only=False)
        try:
            path_or_buffer.seek(0)
        except AttributeError:
            pass
        self.wb_v = openpyxl.load_workbook(path_or_buffer, data_only=True, read_only=False)

        self.sheets = [ws.title for ws in self.wb_f.worksheets]
        self.formulas: dict[str, dict[tuple[int, int], str]] = {}
        self.values: dict[str, dict[tuple[int, int], Any]] = {}
        self._load()

    def _load(self):
        for ws in self.wb_f.worksheets:
            fmap = {}
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if isinstance(v, str) and v.startswith("="):
                        fmap[(c.row, c.column)] = v
            self.formulas[ws.title] = fmap
        for ws in self.wb_v.worksheets:
            vmap = {}
            for row in ws.iter_rows():
                for c in row:
                    if c.value is not None:
                        vmap[(c.row, c.column)] = c.value
            self.values[ws.title] = vmap

    # -- utils ------------------------------------------------------------
    @staticmethod
    def addr(row: int, col: int) -> str:
        return f"{get_column_letter(col)}{row}"

    def _close(self, a: float, b: float) -> bool:
        d = abs(a - b)
        return d <= self.abs_tol or d <= self.rel_tol * max(abs(a), abs(b), 1.0)

    # -- A + B: recalc & error ------------------------------------------
    def check_recalc(self, res: AuditResult):
        ok = mismatch = skipped = 0
        for sheet, fmap in self.formulas.items():
            for (r, c), formula in fmap.items():
                cached = self.values[sheet].get((r, c))

                if isinstance(cached, str) and cached.strip() in ERROR_LITERALS:
                    if "ERROR_VALUE" in self.checks:
                        res.add(Finding(
                            "ERROR_VALUE", "HIGH", sheet, self.addr(r, c), formula, cached,
                            message=f"สูตรให้ผลลัพธ์เป็นค่า error {cached.strip()}",
                        ))
                    continue

                if "FORMULA_MISMATCH" not in self.checks:
                    continue
                try:
                    expected = evaluate_formula(formula, self.values, sheet)
                except (Unsupported, Exception):
                    skipped += 1
                    continue
                if isinstance(expected, list):
                    skipped += 1
                    continue

                if cached is None:
                    # ไฟล์ไม่มีค่า cache (ยังไม่เคยเปิด/คำนวณด้วย Excel)
                    skipped += 1
                    continue

                if isinstance(expected, bool) or isinstance(cached, bool):
                    same = bool(expected) == bool(cached)
                    diff = None
                elif isinstance(expected, str) or isinstance(cached, str):
                    same = str(expected).strip() == str(cached).strip()
                    diff = None
                else:
                    try:
                        e, cv = float(expected), float(cached)
                    except (TypeError, ValueError):
                        skipped += 1
                        continue
                    same = self._close(e, cv)
                    diff = round(cv - e, 6)

                if same:
                    ok += 1
                else:
                    mismatch += 1
                    res.add(Finding(
                        "FORMULA_MISMATCH", "HIGH", sheet, self.addr(r, c), formula,
                        cached, expected, diff,
                        message="คำนวณใหม่จากค่า input ในไฟล์แล้วไม่ตรงกับผลลัพธ์ที่บันทึกไว้ "
                                "(ไฟล์อาจยังไม่ได้ refresh หรือถูกแก้ค่าทับ)",
                    ))
        res.stats.update(recalc_ok=ok, recalc_mismatch=mismatch, recalc_skipped=skipped)

    def check_error_cells(self, res: AuditResult):
        """ค่า error ในเซลล์ที่ไม่ได้เป็นสูตร (เช่นถูก paste-value มา)"""
        if "ERROR_VALUE" not in self.checks:
            return
        for sheet, vmap in self.values.items():
            fmap = self.formulas.get(sheet, {})
            for (r, c), v in vmap.items():
                if (r, c) in fmap:
                    continue
                if isinstance(v, str) and v.strip() in ERROR_LITERALS:
                    res.add(Finding(
                        "ERROR_VALUE", "HIGH", sheet, self.addr(r, c), "", v,
                        message=f"เซลล์ค่าคงที่เก็บค่า error {v.strip()} ไว้",
                    ))

    # -- C + D: ความสม่ำเสมอของสูตรในแถว/คอลัมน์ --------------------------
    def check_consistency(self, res: AuditResult):
        want_inc = "INCONSISTENT" in self.checks
        want_hard = "HARDCODED" in self.checks
        if not (want_inc or want_hard):
            return

        for sheet in self.sheets:
            fmap = self.formulas[sheet]
            vmap = self.values[sheet]
            for axis in ("col", "row"):
                groups: dict[int, list[tuple[int, int]]] = {}
                for (r, c) in fmap:
                    groups.setdefault(c if axis == "col" else r, []).append((r, c))

                for key, cells in groups.items():
                    if len(cells) < self.min_group:
                        continue
                    pats: dict[str, list[tuple[int, int]]] = {}
                    for (r, c) in cells:
                        pats.setdefault(to_r1c1(fmap[(r, c)], r, c), []).append((r, c))
                    if len(pats) < 2:
                        major_cells = cells
                    else:
                        major = max(pats.values(), key=len)
                        major_cells = major
                        if want_inc and len(major) >= max(5, self.min_group):
                            for pat, cs in pats.items():
                                if cs is major:
                                    continue
                                # แจ้งเฉพาะกรณีที่เป็น "ส่วนน้อยชัดเจน" (<=20% ของรูปแบบหลัก)
                                # เพื่อไม่ให้ตารางที่มีหลายบล็อกโดนแจ้งเกินจำเป็น
                                if len(cs) > max(2, 0.2 * len(major)):
                                    continue
                                for (r, c) in cs:
                                    res.add(Finding(
                                        "INCONSISTENT", "MEDIUM", sheet, self.addr(r, c),
                                        fmap[(r, c)], vmap.get((r, c)),
                                        message=f"สูตรต่างจากเซลล์อื่นใน{'คอลัมน์' if axis=='col' else 'แถว'}"
                                                f"เดียวกัน ({len(cs)} เซลล์ ต่างจากรูปแบบหลัก {len(major)} เซลล์)",
                                    ))
                    # HARDCODED: เซลล์ค่าคงที่แทรกในช่วงที่เป็นสูตร
                    if want_hard and len(major_cells) >= self.min_group:
                        rows = sorted({r for r, _ in major_cells})
                        cols = sorted({c for _, c in major_cells})
                        if axis == "col":
                            span, fixed = rows, cols[0]
                            gaps = [(r, fixed) for r in range(span[0], span[-1] + 1)]
                        else:
                            span, fixed = cols, rows[0]
                            gaps = [(fixed, c) for c in range(span[0], span[-1] + 1)]
                        occupied = set(major_cells)
                        for (r, c) in gaps:
                            if (r, c) in occupied or (r, c) in fmap:
                                continue
                            # ต้องถูกขนาบด้วยเซลล์สูตรทั้งสองด้าน จึงถือว่า "พิมพ์ทับสูตร"
                            nb = ((r - 1, c), (r + 1, c)) if axis == "col" else ((r, c - 1), (r, c + 1))
                            if not all(n in fmap for n in nb):
                                continue
                            v = vmap.get((r, c))
                            if isinstance(v, (int, float)) and not isinstance(v, bool) and v != 0:
                                res.add(Finding(
                                    "HARDCODED", "MEDIUM", sheet, self.addr(r, c), "", v,
                                    message="เป็นตัวเลขคงที่ แต่เซลล์รอบข้างในแนวเดียวกันเป็นสูตร "
                                            "(น่าจะพิมพ์ทับสูตรไป)",
                                ))

    # -- E: ลิงก์ข้ามชีต / ไฟล์ภายนอก -----------------------------------
    def check_links(self, res: AuditResult):
        edges: dict[tuple[str, str], int] = {}
        known = set(self.sheets)
        pat = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_\u0E00-\u0E7F.]+))!\$?[A-Za-z]{1,3}\$?\d+")
        for sheet, fmap in self.formulas.items():
            for (r, c), formula in fmap.items():
                for m in pat.finditer(formula):
                    target = (m.group(1) or m.group(2)).strip()
                    if target.startswith("[") or re.match(r"^\[\d+\]", target):
                        if "BROKEN_LINK" in self.checks:
                            res.add(Finding(
                                "BROKEN_LINK", "HIGH", sheet, self.addr(r, c), formula,
                                self.values[sheet].get((r, c)),
                                message="อ้างอิงไฟล์ Excel ภายนอก ค่าอาจไม่อัปเดตตามจริง",
                            ))
                        continue
                    if target not in known:
                        if "BROKEN_LINK" in self.checks:
                            res.add(Finding(
                                "BROKEN_LINK", "HIGH", sheet, self.addr(r, c), formula,
                                self.values[sheet].get((r, c)),
                                message=f"อ้างอิงชีต '{target}' ซึ่งไม่มีอยู่ในไฟล์นี้",
                            ))
                        continue
                    if target != sheet:
                        edges[(sheet, target)] = edges.get((sheet, target), 0) + 1
        res.dependency_edges = [
            {"from_sheet": a, "to_sheet": b, "refs": n}
            for (a, b), n in sorted(edges.items(), key=lambda x: -x[1])
        ]

    # -- F: เทียบชีตฝาแฝด (OL) vs (BG) ----------------------------------
    def check_sheet_pairs(self, res: AuditResult):
        if "SHEET_PAIR_DIFF" not in self.checks:
            return
        buckets: dict[str, list[str]] = {}
        for s in self.sheets:
            if re.search(r"\(?(OL|BG)\)?\s*$", s, re.I):
                buckets.setdefault(sheet_key(s), []).append(s)
        for base, pair in buckets.items():
            if len(pair) != 2:
                continue
            a, b = sorted(pair)
            fa, fb = self.formulas[a], self.formulas[b]
            only_a = set(fa) - set(fb)
            only_b = set(fb) - set(fa)
            for (r, c) in sorted(only_a)[:200]:
                res.add(Finding(
                    "SHEET_PAIR_DIFF", "LOW", a, self.addr(r, c), fa[(r, c)],
                    self.values[a].get((r, c)),
                    message=f"มีสูตรที่ตำแหน่งนี้ แต่ชีตคู่ '{b}' ไม่มีสูตร",
                ))
            for (r, c) in sorted(only_b)[:200]:
                res.add(Finding(
                    "SHEET_PAIR_DIFF", "LOW", b, self.addr(r, c), fb[(r, c)],
                    self.values[b].get((r, c)),
                    message=f"มีสูตรที่ตำแหน่งนี้ แต่ชีตคู่ '{a}' ไม่มีสูตร",
                ))
            for (r, c) in sorted(set(fa) & set(fb)):
                pa, pb = to_r1c1(fa[(r, c)], r, c), to_r1c1(fb[(r, c)], r, c)
                if pa != pb:
                    res.add(Finding(
                        "SHEET_PAIR_DIFF", "MEDIUM", a, self.addr(r, c), fa[(r, c)],
                        self.values[a].get((r, c)), fb[(r, c)],
                        message=f"สูตรไม่ตรงกับชีตคู่ '{b}' (ที่นั่นคือ {fb[(r, c)]})",
                    ))

    # -- run --------------------------------------------------------------
    def run(self) -> AuditResult:
        res = AuditResult()
        self.check_recalc(res)
        self.check_error_cells(res)
        self.check_consistency(res)
        self.check_links(res)
        self.check_sheet_pairs(res)

        # ตัดรายการซ้ำ (เซลล์เดียวกันอาจถูกตรวจพบทั้งแนวแถวและแนวคอลัมน์)
        seen, uniq = set(), []
        for f in res.findings:
            k = (f.category, f.sheet, f.cell)
            if k in seen:
                continue
            seen.add(k)
            uniq.append(f)
        res.findings = uniq

        res.findings.sort(key=lambda f: (SEVERITY_ORDER.get(f.severity, 9), f.sheet, f.cell))

        total_f = sum(len(v) for v in self.formulas.values())
        total_c = sum(len(v) for v in self.values.values())
        res.stats.update(
            sheets=len(self.sheets),
            total_cells=total_c,
            total_formulas=total_f,
            findings=len(res.findings),
            high=sum(1 for f in res.findings if f.severity == "HIGH"),
            medium=sum(1 for f in res.findings if f.severity == "MEDIUM"),
            low=sum(1 for f in res.findings if f.severity == "LOW"),
        )
        checked = res.stats.get("recalc_ok", 0) + res.stats.get("recalc_mismatch", 0)
        res.stats["verify_coverage"] = round(checked / total_f * 100, 1) if total_f else 0.0
        res.stats["accuracy"] = (
            round(res.stats.get("recalc_ok", 0) / checked * 100, 2) if checked else None
        )

        by_sheet = {}
        for s in self.sheets:
            by_sheet[s] = {
                "sheet": s,
                "formulas": len(self.formulas[s]),
                "cells": len(self.values[s]),
                "HIGH": 0, "MEDIUM": 0, "LOW": 0,
            }
        for f in res.findings:
            if f.sheet in by_sheet:
                by_sheet[f.sheet][f.severity] += 1
        res.sheet_summary = sorted(
            by_sheet.values(), key=lambda d: (-d["HIGH"], -d["MEDIUM"], -d["formulas"])
        )
        return res


def audit(path_or_buffer, **kw) -> AuditResult:
    return WorkbookAuditor(path_or_buffer, **kw).run()


# ----------------------------------------------------------------------------
# ตัวตรวจเพิ่มเติม (G, H) — จับ bug ที่ recalc ธรรมดาจับไม่ได้
# ----------------------------------------------------------------------------

CELL_REF_RE = re.compile(
    r"(?:(?P<sheet>'[^']+'|[A-Za-z0-9_\u0E00-\u0E7F.]+)!)?"
    r"\$?(?P<col>[A-Za-z]{1,3})\$?(?P<row>\d+)(?!\s*[:(])"
)
RANGE_REF_RE = re.compile(
    r"\$?([A-Za-z]{1,3})\$?(\d+):\$?([A-Za-z]{1,3})\$?(\d+)"
)


def _referenced_rows_in_column(formula: str) -> tuple[int, frozenset[int]] | None:
    """
    ถ้าสูตรเป็นการรวมเซลล์ที่อยู่ใน 'คอลัมน์เดียวกัน' ทั้งหมด
    (เช่น =J66+J67+J68+J69 หรือ =SUM(K66:K70))
    คืน (เลขคอลัมน์, เซตของแถวที่ถูกอ้างถึง) มิฉะนั้นคืน None
    """
    body = formula.lstrip("=").lstrip("+")
    if "!" in body:
        return None
    rows: set[int] = set()
    cols: set[int] = set()

    work = body
    for m in RANGE_REF_RE.finditer(body):
        c1, r1, c2, r2 = m.group(1), int(m.group(2)), m.group(3), int(m.group(4))
        if c1.upper() != c2.upper():
            return None
        cols.add(column_index_from_string(c1))
        rows.update(range(min(r1, r2), max(r1, r2) + 1))
    work = RANGE_REF_RE.sub(" ", work)

    for m in CELL_REF_RE.finditer(work):
        cols.add(column_index_from_string(m.group("col")))
        rows.add(int(m.group("row")))

    # ต้องเป็นการบวก/SUM ล้วน ๆ ไม่มีการคูณหารที่ทำให้ความหมายเปลี่ยน
    if re.search(r"[*/^-]", RANGE_REF_RE.sub(" ", body)):
        return None
    if len(cols) != 1 or len(rows) < 2:
        return None
    return next(iter(cols)), frozenset(rows)


def _row_offsets(rows: frozenset[int], base: int) -> frozenset[int]:
    return frozenset(r - base for r in rows)


class _ExtraChecks:
    """ผสมเข้ากับ WorkbookAuditor (ดู patch ด้านล่าง)"""

    # -- G: อ้างอิง "เซลล์อัตรา" ผิดตัว ----------------------------------
    def check_rate_anchor(self, res: "AuditResult"):
        """
        จับกรณีเช่น  L27 = M8*I27  ทั้งที่แถวนั้นเป็น 'ตจว.' ซึ่งต้องใช้ M7
        วิธี: จัดกลุ่มเซลล์สูตรในคอลัมน์เดียวกันตาม 'ป้ายชื่อแถว' (ข้อความในคอลัมน์ซ้ายมือ)
        แล้วเทียบรูปแบบสูตร (R1C1) ภายในกลุ่มป้ายเดียวกัน
        """
        if "RATE_ANCHOR" not in self.checks:
            return
        for sheet in self.sheets:
            fmap = self.formulas[sheet]
            vmap = self.values[sheet]
            if not fmap:
                continue

            # หา "คอลัมน์ป้ายชื่อ" = คอลัมน์ที่เนื้อหาเป็นข้อความเป็นหลัก
            label_cols = []
            for c in range(1, 9):
                vals = [v for (r, cc), v in vmap.items() if cc == c]
                if len(vals) >= 5 and sum(isinstance(v, str) for v in vals) / len(vals) > 0.8:
                    label_cols.append(c)
            if not label_cols:
                continue

            def label_of(row: int) -> str | None:
                for c in sorted(label_cols, reverse=True):
                    v = vmap.get((row, c))
                    if isinstance(v, str) and v.strip():
                        return v.strip()
                return None

            def shape(f: str) -> str:
                """โครงสร้างสูตร: แทนที่ทุกการอ้างอิงด้วย # เพื่อดูว่า 'รูปทรง' เดียวกันไหม"""
                return REF_IN_FORMULA.sub("#", f)

            by_col_label: dict[tuple[int, str, str], list[tuple[int, int]]] = {}
            for (r, c) in fmap:
                if c in label_cols:
                    continue
                lb = label_of(r)
                if lb and lb.strip().lower() not in GENERIC_LABELS:
                    by_col_label.setdefault((c, lb, shape(fmap[(r, c)])), []).append((r, c))

            for (c, lb, _shape), cells in by_col_label.items():
                if len(cells) < 4:
                    continue
                pats: dict[str, list[tuple[int, int]]] = {}
                for (r, cc) in cells:
                    pats.setdefault(to_anchor_pattern(fmap[(r, cc)], r, cc), []).append((r, cc))
                if len(pats) < 2:
                    continue
                major = max(pats.values(), key=len)
                if len(major) < 3:
                    continue
                mr, mc = major[0]
                for pat, cs in pats.items():
                    if cs is major or len(cs) > max(1, 0.34 * len(major)):
                        continue
                    for (r, cc) in cs:
                        res.add(Finding(
                            "RATE_ANCHOR", "HIGH", sheet, self.addr(r, cc),
                            fmap[(r, cc)], vmap.get((r, cc)),
                            expected=fmap[(mr, mc)],
                            message=f"แถวนี้มีป้ายชื่อ '{lb}' เหมือนอีก {len(major)} แถว "
                                    f"แต่สูตรอ้างอิงคนละเซลล์ (แถวอื่นใช้รูปแบบ "
                                    f"{fmap[(mr, mc)]} ที่ {self.addr(mr, mc)}) "
                                    "— มักเกิดจากลากสูตรแล้วอ้างอัตรา/ค่าคงที่ผิดตัว",
                        ))

    # -- H: ช่วงของสูตรรวมยอดไม่เท่ากันในแถวเดียวกัน ---------------------
    def check_total_span(self, res: "AuditResult"):
        """
        จับกรณีเช่น  J65 = J66+J67+J68+J69  แต่ K65/L65/M65 รวมถึงแถว 70
        (แถวรวมยอดที่ตกไป 1 บรรทัด — ตอนนี้ยังไม่ผิดเพราะเซลล์ว่าง แต่เป็นระเบิดเวลา)
        """
        if "TOTAL_SPAN" not in self.checks:
            return
        for sheet in self.sheets:
            fmap = self.formulas[sheet]
            byrow: dict[int, list[tuple[int, frozenset[int]]]] = {}
            for (r, c), formula in fmap.items():
                info = _referenced_rows_in_column(formula)
                if info:
                    byrow.setdefault(r, []).append((c, _row_offsets(info[1], r)))

            for r, items in byrow.items():
                if len(items) < 3:
                    continue
                groups: dict[frozenset[int], list[int]] = {}
                for c, offs in items:
                    groups.setdefault(offs, []).append(c)
                if len(groups) < 2:
                    continue
                major_offs, major_cols = max(groups.items(), key=lambda kv: len(kv[1]))
                if len(major_cols) < 2:
                    continue
                for offs, cols in groups.items():
                    if offs == major_offs or len(cols) >= len(major_cols):
                        continue
                    missing = sorted(major_offs - offs)
                    extra = sorted(offs - major_offs)
                    if not missing and not extra:
                        continue
                    # ต่างกันมาก = ตั้งใจให้ต่าง (เช่น สรุป 7 เดือน vs 12 เดือน) ไม่ใช่ bug
                    if len(missing) + len(extra) > 2:
                        continue
                    detail = []
                    if missing:
                        detail.append("ตกแถว " + ", ".join(str(r + o) for o in missing))
                    if extra:
                        detail.append("เกินแถว " + ", ".join(str(r + o) for o in extra))
                    for c in cols:
                        res.add(Finding(
                            "TOTAL_SPAN", "HIGH", sheet, self.addr(r, c), fmap[(r, c)],
                            self.values[sheet].get((r, c)),
                            expected=fmap[(r, major_cols[0])],
                            message="สูตรรวมยอดครอบคลุมช่วงไม่เท่ากับคอลัมน์ข้างเคียงในแถวเดียวกัน ("
                                    + " / ".join(detail)
                                    + f") — คอลัมน์ {get_column_letter(major_cols[0])} ใช้ "
                                      f"{fmap[(r, major_cols[0])]}",
                        ))


# ผสม 2 เมธอดข้างบนเข้า WorkbookAuditor และเรียกใช้ใน run()
WorkbookAuditor.check_rate_anchor = _ExtraChecks.check_rate_anchor
WorkbookAuditor.check_total_span = _ExtraChecks.check_total_span

_ALL_CHECKS = {
    "FORMULA_MISMATCH", "ERROR_VALUE", "HARDCODED", "INCONSISTENT",
    "BROKEN_LINK", "SHEET_PAIR_DIFF", "RATE_ANCHOR", "TOTAL_SPAN",
}

_orig_run = WorkbookAuditor.run
_orig_init = WorkbookAuditor.__init__


def _init(self, path_or_buffer, checks=None, **kw):
    _orig_init(self, path_or_buffer, checks=checks or set(_ALL_CHECKS), **kw)


def _run(self):
    res = AuditResult()
    self.check_recalc(res)
    self.check_error_cells(res)
    self.check_consistency(res)
    self.check_links(res)
    self.check_sheet_pairs(res)
    self.check_rate_anchor(res)
    self.check_total_span(res)

    seen, uniq = set(), []
    for f in res.findings:
        k = (f.category, f.sheet, f.cell)
        if k in seen:
            continue
        seen.add(k)
        uniq.append(f)
    # RATE_ANCHOR / TOTAL_SPAN สำคัญกว่า INCONSISTENT ที่ตำแหน่งเดียวกัน
    strong = {(f.sheet, f.cell) for f in uniq if f.category in ("RATE_ANCHOR", "TOTAL_SPAN")}
    uniq = [f for f in uniq
            if not (f.category == "INCONSISTENT" and (f.sheet, f.cell) in strong)]
    res.findings = sorted(uniq, key=lambda f: (SEVERITY_ORDER.get(f.severity, 9), f.sheet, f.cell))

    total_f = sum(len(v) for v in self.formulas.values())
    res.stats.update(
        sheets=len(self.sheets),
        total_cells=sum(len(v) for v in self.values.values()),
        total_formulas=total_f,
        findings=len(res.findings),
        high=sum(1 for f in res.findings if f.severity == "HIGH"),
        medium=sum(1 for f in res.findings if f.severity == "MEDIUM"),
        low=sum(1 for f in res.findings if f.severity == "LOW"),
    )
    checked = res.stats.get("recalc_ok", 0) + res.stats.get("recalc_mismatch", 0)
    res.stats["verify_coverage"] = round(checked / total_f * 100, 1) if total_f else 0.0
    res.stats["accuracy"] = round(res.stats.get("recalc_ok", 0) / checked * 100, 2) if checked else None

    by_sheet = {s: {"sheet": s, "formulas": len(self.formulas[s]),
                    "cells": len(self.values[s]), "HIGH": 0, "MEDIUM": 0, "LOW": 0}
                for s in self.sheets}
    for f in res.findings:
        if f.sheet in by_sheet:
            by_sheet[f.sheet][f.severity] += 1
    res.sheet_summary = sorted(by_sheet.values(),
                               key=lambda d: (-d["HIGH"], -d["MEDIUM"], -d["formulas"]))
    return res


WorkbookAuditor.__init__ = _init
WorkbookAuditor.run = _run


# =========================================================================
# โหมดเชิงลึก — เฉพาะ 4 ชีตค่าเดินทาง
# =========================================================================

SHEET_OL = "APP.Travel_Local(OL)"
SHEET_BG = "APP.Travel_Local(BG)"
SHEET_BILL = "ค่าเดินทางทีมซื้อบิล"
SHEET_COUNT = "ค่าเดินทางทีมจับตัวเลข"
TARGET_SHEETS = [SHEET_OL, SHEET_BG, SHEET_BILL, SHEET_COUNT]

TOL = 0.005  # ผลต่างที่ถือว่าเป็นการปัดเศษ


@dataclass
class Issue:
    sheet: str
    cell: str
    rule: str
    severity: str          # ผิด / เสี่ยง
    formula: str
    current: object
    should_be: object
    detail: str

    def as_dict(self):
        return asdict(self)


# ---------------------------------------------------------------------------
# ตัวช่วย
# ---------------------------------------------------------------------------

def A(row: int, col: int) -> str:
    return f"{get_column_letter(col)}{row}"


def num(v) -> float:
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


def close(a, b) -> bool:
    return abs(num(a) - num(b)) <= TOL


class Book:
    """เปิดไฟล์ 2 รอบ: รอบหนึ่งได้สูตร อีกรอบได้ค่าที่ Excel คำนวณไว้"""

    def __init__(self, src):
        self.wf = openpyxl.load_workbook(src, data_only=False)
        try:
            src.seek(0)
        except AttributeError:
            pass
        self.wv = openpyxl.load_workbook(src, data_only=True)

    def has(self, name: str) -> bool:
        return name in self.wf.sheetnames

    def f(self, sheet: str, row: int, col: int):
        """สูตร (str ขึ้นต้นด้วย =) หรือ None"""
        v = self.wf[sheet].cell(row, col).value
        return v if isinstance(v, str) and v.startswith("=") else None

    def v(self, sheet: str, row: int, col: int):
        return self.wv[sheet].cell(row, col).value

    def col_sum(self, sheet: str, col: int, r1: int, r2: int) -> float:
        return sum(num(self.v(sheet, r, col)) for r in range(r1, r2 + 1))


SUM_RANGE_RE = re.compile(r"=\s*SUM\(\$?([A-Za-z]{1,3})\$?(\d+):\$?([A-Za-z]{1,3})\$?(\d+)\)\s*$", re.I)


def parse_sum_range(formula: str):
    """'=SUM(L163:L169)' -> (คอลัมน์, แถวเริ่ม, แถวจบ) หรือ None"""
    m = SUM_RANGE_RE.match(formula.strip())
    if not m or m.group(1).upper() != m.group(3).upper():
        return None
    return column_index_from_string(m.group(1)), int(m.group(2)), int(m.group(4))


def cells_in_formula(formula: str) -> set[tuple[int, int]]:
    """คืนเซตของ (แถว, คอลัมน์) ที่สูตรอ้างถึง (รองรับทั้งช่วงและเซลล์เดี่ยว)"""
    out: set[tuple[int, int]] = set()
    body = formula.lstrip("=")
    for m in re.finditer(r"\$?([A-Za-z]{1,3})\$?(\d+):\$?([A-Za-z]{1,3})\$?(\d+)", body):
        c1, r1, c2, r2 = range_boundaries(f"{m.group(1)}{m.group(2)}:{m.group(3)}{m.group(4)}")
        out.update((r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1))
    rest = re.sub(r"\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+", " ", body)
    for m in re.finditer(r"\$?([A-Za-z]{1,3})\$?(\d+)(?!\s*\()", rest):
        out.add((int(m.group(2)), column_index_from_string(m.group(1))))
    return out


# ===========================================================================
# กฎที่ 1 — APP.Travel_Local(OL) / (BG)
# ===========================================================================
#
# โครงสร้าง: ตารางไล่ทีละเดือน แต่ละ "บล็อกเดือน" มีแถวรายการหลายแถว
# แถวแรกของบล็อกจะมีสูตรสรุปอยู่ในคอลัมน์ T..X (เบี้ยเลี้ยง/ที่พัก/เดินทาง/เช่ารถ/น้ำมัน)
# กฎคือ: ช่วงที่สูตรสรุปคลุม ต้องเท่ากับขอบเขตจริงของบล็อกนั้น (ถึงแถวก่อนบล็อกถัดไป)
#
COL_L, COL_M, COL_N = 12, 13, 14        # ค่าเดินทาง / ค่าเช่ารถ / ค่าน้ำมัน
COL_O, COL_Q = 15, 17                   # รวมต่อเดือน / รวมทั้งปี
SUMMARY_COLS = [20, 21, 22, 23, 24]     # T U V W X


# คอลัมน์ที่ถือว่าเป็น "ข้อมูลที่คนกรอก" (ไม่ใช่คอลัมน์สูตร)
DATA_COLS = [3, 4, 5, 6, 8, 9, 10, 11, 13, 14, 19]


def last_data_row(bk: Book, sheet: str, start: int, max_row: int, blank_run: int = 3) -> int:
    """
    หาแถวสุดท้ายของบล็อกสุดท้าย โดยดูจากแถวที่ยังมี "ข้อมูลกรอกจริง"
    (แถวเปล่าที่มีแต่สูตร =L+M+N ลากค้างไว้ ไม่นับเป็นส่วนของบล็อก)
    """
    end = start
    blanks = 0
    for r in range(start, max_row + 1):
        has = any(bk.v(sheet, r, c) is not None and bk.v(sheet, r, c) != ""
                  for c in DATA_COLS)
        if has:
            end = r
            blanks = 0
        else:
            blanks += 1
            if blanks >= blank_run:
                break
    return end


def check_travel_local(bk: Book, sheet: str, out: list[Issue]):
    ws = bk.wf[sheet]
    max_row = ws.max_row

    # 1) หาแถวเริ่มบล็อก = แถวที่มีสูตร SUM ช่วงในคอลัมน์สรุปตั้งแต่ 3 คอลัมน์ขึ้นไป
    starts: list[int] = []
    for r in range(3, max_row + 1):
        n = sum(1 for c in SUMMARY_COLS
                if (fx := bk.f(sheet, r, c)) and parse_sum_range(fx))
        if n >= 3:
            starts.append(r)
    if not starts:
        return

    # 2) ขอบเขตจริงของแต่ละบล็อก
    correct_block: dict[tuple[int, int], float] = {}   # (แถวหัวบล็อก, คอลัมน์) -> ค่าที่ถูก

    for i, s in enumerate(starts):
        if i + 1 < len(starts):
            end = starts[i + 1] - 1
        else:
            end = last_data_row(bk, sheet, s, max_row)

        for c in SUMMARY_COLS:
            fx = bk.f(sheet, s, c)
            if not fx:
                continue
            rng = parse_sum_range(fx)
            if not rng:
                continue
            src_col, r1, r2 = rng
            if src_col == 19:      # คอลัมน์ S = จำนวน site ใช้เกณฑ์อื่น ตรวจแยกด้านล่าง
                continue
            if r1 == s and r2 == end:
                correct_block[(s, c)] = bk.col_sum(sheet, src_col, s, end)
                continue           # ถูกต้อง
            correct = bk.col_sum(sheet, src_col, s, end)
            correct_block[(s, c)] = correct
            cur = bk.v(sheet, s, c)
            miss = [r for r in range(s, end + 1) if not (r1 <= r <= r2)]
            extra = [r for r in range(r1, r2 + 1) if not (s <= r <= end)]
            detail = f"บล็อกเดือนนี้คือแถว {s}–{end} แต่สูตรคลุม {r1}–{r2}"
            if miss:
                detail += " · ตกแถว " + ", ".join(map(str, miss))
            if extra:
                detail += " · เกินแถว " + ", ".join(map(str, extra))
            out.append(Issue(
                sheet, A(s, c), "ช่วงสรุปบล็อกเดือนไม่ครบ",
                "ผิด" if not close(cur, correct) else "เสี่ยง",
                fx, cur, correct,
                detail + (" (ตอนนี้ค่ายังตรงเพราะแถวที่ตกยังว่าง)"
                          if close(cur, correct) else ""),
            ))

    # 3) ยอดรวมทั้งปี ต้องเท่ากับผลรวมของบล็อกที่มันอ้างถึง (หลังแก้ช่วงให้ครบ)
    for r0 in (1, 2):
        for c in range(20, 32):
            fx = bk.f(sheet, r0, c)
            if not fx or "SUM(" not in fx.upper():
                continue
            refs = [rc for rc in cells_in_formula(fx) if rc in correct_block]
            if len(refs) < 3:
                continue
            correct = sum(correct_block[rc] for rc in refs)
            cur = bk.v(sheet, r0, c)
            if close(cur, correct):
                continue
            out.append(Issue(
                sheet, A(r0, c), "ยอดรวมทั้งปีต่ำ/สูงกว่าความเป็นจริง", "ผิด",
                fx, cur, correct,
                f"สูตรนี้รวมยอดจาก {len(refs)} บล็อก ซึ่งมีบล็อกที่สรุปไม่ครบอยู่ "
                f"ทำให้ต่างจากความเป็นจริง {correct - num(cur):,.0f} บาท",
            ))

    # 4) เซลล์สรุปที่ถูกพิมพ์ทับสูตร
    for c in SUMMARY_COLS:
        fcells = [r for r in range(3, max_row + 1) if bk.f(sheet, r, c)]
        if len(fcells) < 5:
            continue
        pat = {}
        for r in fcells:
            pat.setdefault(re.sub(r"\d+", "#", bk.f(sheet, r, c)), []).append(r)
        for r in range(min(fcells), max(fcells) + 1):
            if bk.f(sheet, r, c) or bk.v(sheet, r, c) is None:
                continue
            above = [x for x in fcells if 0 < r - x <= 12]
            below = [x for x in fcells if 0 < x - r <= 12]
            if above and below and isinstance(bk.v(sheet, r, c), (int, float)):
                out.append(Issue(
                    sheet, A(r, c), "ตัวเลขพิมพ์ทับสูตร", "เสี่ยง",
                    "", bk.v(sheet, r, c), "ควรเป็นสูตร",
                    "เซลล์รอบข้างในคอลัมน์เดียวกันเป็นสูตร แต่เซลล์นี้เป็นตัวเลขคงที่ "
                    "ค่าจะไม่อัปเดตเมื่อข้อมูลต้นทางเปลี่ยน",
                ))


# ===========================================================================
# กฎที่ 2 — ค่าเดินทางทีมซื้อบิล
# ===========================================================================
#
# 2.1 อัตราค่าแรง OS ต่อสาขา ต้องคงที่ตามประเภทพื้นที่ (กทม. 96 / ตจว. 135)
# 2.2 แถวรวมของแต่ละเดือน (คอลัมน์ D–H และ J–N) ต้องคลุมแถวย่อยชุดเดียวกัน
#
def check_bill_team(bk: Book, sheet: str, out: list[Issue]):
    ws = bk.wf[sheet]
    max_row = ws.max_row

    # --- 2.1 อัตราค่าแรง OS ---------------------------------------------
    # ตารางล่าง: B=ประเภทพื้นที่, C/E=จำนวนสาขา, D/F=ค่าแรง  -> D/C ต้องคงที่ต่อประเภท
    rates: dict[tuple[str, int], list[tuple[int, float]]] = {}
    for r in range(3, max_row + 1):
        label = bk.v(sheet, r, 2)
        if not isinstance(label, str) or not label.strip():
            continue
        lb = label.strip()
        if lb in ("รวม", "Total"):
            continue
        for qty_col, amt_col in ((3, 4), (5, 6)):
            q, a = bk.v(sheet, r, qty_col), bk.v(sheet, r, amt_col)
            if isinstance(q, (int, float)) and isinstance(a, (int, float)) and q:
                rates.setdefault((lb, amt_col), []).append((r, round(a / q, 4)))

    for (lb, amt_col), items in rates.items():
        if len(items) < 4:
            continue
        freq: dict[float, int] = {}
        for _, rate in items:
            freq[rate] = freq.get(rate, 0) + 1
        common = max(freq, key=lambda k: freq[k])
        if freq[common] < len(items) * 0.6:
            continue
        for r, rate in items:
            if abs(rate - common) > TOL:
                q = num(bk.v(sheet, r, amt_col - 1))
                out.append(Issue(
                    sheet, A(r, amt_col), "อัตราค่าแรงต่อสาขาไม่ตรงกับพวก", "ผิด",
                    bk.f(sheet, r, amt_col) or "", bk.v(sheet, r, amt_col), q * common,
                    f"แถว '{lb}' อื่น ๆ ({freq[common]} แถว) ใช้อัตรา {common:,.0f} บาท/สาขา "
                    f"แต่แถวนี้ออกมา {rate:,.2f}",
                ))

    # --- 2.2 แถวรวมรายเดือนต้องคลุมแถวย่อยชุดเดียวกัน ---------------------
    check_row_total_alignment(bk, sheet, out, min_peers=3)


def check_row_total_alignment(bk: Book, sheet: str, out: list[Issue], min_peers: int = 3):
    """
    ในแถวเดียวกัน สูตรรวมยอดของแต่ละคอลัมน์ควรคลุม 'ระยะแถว' เท่ากัน
    เช่น J65=J66+..+J69 ขณะที่ K65/L65/M65 รวมถึงแถว 70 -> J65 ตกไป 1 บรรทัด
    """
    ws = bk.wf[sheet]
    for r in range(1, ws.max_row + 1):
        shapes: dict[frozenset[int], list[int]] = {}
        for c in range(1, ws.max_column + 1):
            fx = bk.f(sheet, r, c)
            if not fx:
                continue
            refs = cells_in_formula(fx)
            if len(refs) < 2 or len({cc for _, cc in refs}) != 1:
                continue                      # ต้องรวมอยู่ในคอลัมน์เดียว
            if re.search(r"[*/^]", fx):
                continue                      # ต้องเป็นการบวกล้วน
            shapes.setdefault(frozenset(rr - r for rr, _ in refs), []).append(c)
        if len(shapes) < 2:
            continue
        major, major_cols = max(shapes.items(), key=lambda kv: len(kv[1]))
        if len(major_cols) < min_peers:
            continue
        for offs, cols in shapes.items():
            if offs == major or len(cols) >= len(major_cols):
                continue
            miss = sorted(major - offs)
            extra = sorted(offs - major)
            if len(miss) + len(extra) > 2:
                continue                      # ต่างกันมาก = ตั้งใจให้ต่าง
            for c in cols:
                src_col = next(cc for _, cc in cells_in_formula(bk.f(sheet, r, c)))
                correct = sum(num(bk.v(sheet, r + o, src_col)) for o in sorted(major))
                cur = bk.v(sheet, r, c)
                det = []
                if miss:
                    det.append("ตกแถว " + ", ".join(str(r + o) for o in miss))
                if extra:
                    det.append("เกินแถว " + ", ".join(str(r + o) for o in extra))
                out.append(Issue(
                    sheet, A(r, c), "แถวรวมยอดคลุมไม่เท่ากับคอลัมน์ข้างเคียง",
                    "ผิด" if not close(cur, correct) else "เสี่ยง",
                    bk.f(sheet, r, c), cur, correct,
                    " · ".join(det)
                    + f" (คอลัมน์ {get_column_letter(major_cols[0])} ใช้ {bk.f(sheet, r, major_cols[0])})"
                    + ("" if not close(cur, correct) else " — ตอนนี้ค่ายังตรงเพราะแถวที่ตกยังว่าง"),
                ))


# ===========================================================================
# กฎที่ 3 — ค่าเดินทางทีมจับตัวเลข
# ===========================================================================
#
# ชีตนี้ตั้ง "เซลล์อัตรา" ไว้ด้านข้าง (M7 = อัตรา ตจว. / M8 = อัตรา กทม.)
# แถวที่มีป้ายชื่อเดียวกัน (กทม. / ตจว.) ต้องอ้างอิงเซลล์อัตราตัวเดียวกัน
#
def anchor_pattern(formula: str, row: int, col: int) -> str:
    """อ้างอิงในแถวเดียวกัน -> ตำแหน่งสัมพัทธ์ · อ้างอิงข้ามแถว (เซลล์อัตรา) -> ชื่อจริง"""
    def repl(m):
        c = column_index_from_string(m.group(1))
        r = int(m.group(2))
        return f"C[{c - col}]" if r == row else f"{m.group(1).upper()}{r}"
    return re.sub(r"\$?([A-Za-z]{1,3})\$?(\d+)", repl, formula)


def check_count_team(bk: Book, sheet: str, out: list[Issue]):
    ws = bk.wf[sheet]
    max_row = ws.max_row

    # จัดกลุ่มสูตรตาม (คอลัมน์, ป้ายชื่อแถว, โครงสร้างสูตร)
    groups: dict[tuple[int, str, str], list[int]] = {}
    for r in range(1, max_row + 1):
        label = None
        for c in (2, 1):
            v = bk.v(sheet, r, c)
            if isinstance(v, str) and v.strip():
                label = v.strip()
                break
        if not label or label in ("รวม", "Total"):
            continue
        for c in range(3, ws.max_column + 1):
            fx = bk.f(sheet, r, c)
            if not fx:
                continue
            shape = re.sub(r"\$?[A-Za-z]{1,3}\$?\d+", "#", fx)
            groups.setdefault((c, label, shape), []).append(r)

    for (c, label, _shape), rows in groups.items():
        if len(rows) < 4:
            continue
        pats: dict[str, list[int]] = {}
        for r in rows:
            pats.setdefault(anchor_pattern(bk.f(sheet, r, c), r, c), []).append(r)
        if len(pats) < 2:
            continue
        major = max(pats.values(), key=len)
        if len(major) < 3:
            continue
        model_row = major[0]
        model_fx = bk.f(sheet, model_row, c)
        # เซลล์อัตราที่แถวส่วนใหญ่ใช้ (อ้างอิงข้ามแถว)
        anchors = {(rr, cc) for rr, cc in cells_in_formula(model_fx) if rr != model_row}
        for pat, rs in pats.items():
            if rs is major or len(rs) > max(1, 0.34 * len(major)):
                continue
            for r in rs:
                fx = bk.f(sheet, r, c)
                bad = {(rr, cc) for rr, cc in cells_in_formula(fx) if rr != r}
                fixed = fx
                for (ar, ac), (br, bc) in zip(sorted(anchors), sorted(bad)):
                    fixed = re.sub(rf"\$?{get_column_letter(bc)}\$?{br}\b",
                                   f"{get_column_letter(ac)}{ar}", fixed)
                out.append(Issue(
                    sheet, A(r, c), "อ้างอิงเซลล์อัตราผิดตัว", "ผิด",
                    fx, bk.v(sheet, r, c), fixed,
                    f"แถวนี้เป็น '{label}' เหมือนอีก {len(major)} แถวที่ใช้รูปแบบ "
                    f"{model_fx} (เช่นที่ {A(model_row, c)}) แต่แถวนี้ไปดึงเซลล์คนละตัว",
                ))

    check_row_total_alignment(bk, sheet, out, min_peers=3)


# ===========================================================================
# ตัวรัน
# ===========================================================================

def audit_travel(src) -> tuple[list[Issue], dict]:
    bk = Book(src)
    issues: list[Issue] = []
    stats = {"ชีตที่ตรวจ": [], "ชีตที่ไม่พบในไฟล์": []}

    for sheet in TARGET_SHEETS:
        if not bk.has(sheet):
            stats["ชีตที่ไม่พบในไฟล์"].append(sheet)
            continue
        stats["ชีตที่ตรวจ"].append(sheet)
        if sheet in (SHEET_OL, SHEET_BG):
            check_travel_local(bk, sheet, issues)
        elif sheet == SHEET_BILL:
            check_bill_team(bk, sheet, issues)
        elif sheet == SHEET_COUNT:
            check_count_team(bk, sheet, issues)

    # ตัดรายการซ้ำ + เรียงให้ "ผิด" ขึ้นก่อน
    seen, uniq = set(), []
    for it in issues:
        k = (it.sheet, it.cell, it.rule)
        if k not in seen:
            seen.add(k)
            uniq.append(it)
    uniq.sort(key=lambda i: (i.severity != "ผิด", i.sheet, i.cell))

    stats["ผิด"] = sum(1 for i in uniq if i.severity == "ผิด")
    stats["เสี่ยง"] = sum(1 for i in uniq if i.severity == "เสี่ยง")
    return uniq, stats



# ===========================================================================
# ส่วนหน้าเว็บ (Streamlit)
# ===========================================================================

CATEGORY_INFO = {
    "FORMULA_MISMATCH": ("❌ คำนวณไม่ตรง", "คำนวณสูตรใหม่จาก input ในไฟล์แล้วได้ผลไม่ตรงกับค่าที่บันทึกไว้"),
    "ERROR_VALUE": ("🚨 ค่า Error", "เซลล์ที่แสดง #REF! #DIV/0! #VALUE! #N/A ฯลฯ"),
    "HARDCODED": ("✏️ พิมพ์ทับสูตร", "ตัวเลขคงที่ที่แทรกอยู่กลางช่วงที่ควรเป็นสูตร"),
    "INCONSISTENT": ("🔀 สูตรไม่สม่ำเสมอ", "สูตรที่ผิดแผกจากรูปแบบหลักในแถว/คอลัมน์เดียวกัน"),
    "BROKEN_LINK": ("🔗 ลิงก์เสีย", "อ้างอิงชีตที่ไม่มีอยู่ หรือลิงก์ไปไฟล์ภายนอก"),
    "SHEET_PAIR_DIFF": ("👯 ชีตคู่ไม่ตรงกัน", "ชีตฝาแฝด เช่น (OL) กับ (BG) มีสูตรต่างกัน"),
    "RATE_ANCHOR": ("🎯 อ้างอัตราผิดตัว", "แถวที่มีป้ายชื่อเดียวกันแต่ไปดึงเซลล์อัตราคนละตัว"),
    "TOTAL_SPAN": ("📏 ช่วงรวมยอดไม่ครบ", "สูตรรวมยอดคลุมแถวไม่เท่ากับคอลัมน์ข้างเคียง"),
}
SEV_ICON = {"HIGH": "🔴 สูง", "MEDIUM": "🟠 กลาง", "LOW": "🟡 ต่ำ"}


def _render_deep(issues, stats):
    """โหมดเชิงลึก: 4 ชีตค่าเดินทาง"""
    import pandas as pd
    import streamlit as st

    c1, c2, c3 = st.columns(3)
    c1.metric("ชีตที่ตรวจได้", len(stats["ชีตที่ตรวจ"]))
    c2.metric("❌ ผิดจริง", stats["ผิด"])
    c3.metric("⚠️ เสี่ยง", stats["เสี่ยง"])

    if stats["ชีตที่ไม่พบในไฟล์"]:
        st.warning("ไม่พบชีต: " + ", ".join(stats["ชีตที่ไม่พบในไฟล์"]))
    if not issues:
        st.success("ไม่พบข้อผิดพลาดในทั้ง 4 ชีต 🎉")
        return
    if stats["ผิด"]:
        st.error(f"พบตัวเลขที่ผิด {stats['ผิด']} จุด — ต้องแก้ก่อนส่งงบ")
    else:
        st.success("ไม่มีตัวเลขที่ผิดตอนนี้ แต่มีจุดเปราะที่ควรแก้ไว้ก่อน")

    for it in issues:
        icon = "❌" if it.severity == "ผิด" else "⚠️"
        with st.expander(f"{icon} [{it.sheet}] {it.cell} — {it.rule}",
                         expanded=(it.severity == "ผิด")):
            if it.formula:
                st.code(it.formula, language="text")
            a, b = st.columns(2)
            fmt = lambda v: f"{v:,.0f}" if isinstance(v, (int, float)) else str(v)
            a.metric("ค่าตอนนี้", fmt(it.current))
            b.metric("ที่ควรเป็น", fmt(it.should_be))
            st.write(it.detail)

    df = pd.DataFrame([i.as_dict() for i in issues])
    st.download_button("📄 ดาวน์โหลดผลตรวจเชิงลึก (CSV)",
                       df.to_csv(index=False).encode("utf-8-sig"),
                       "travel_check.csv", "text/csv", key="dl_deep")


def _render_general(result, filename):
    """โหมดทั่วไป: ทุกชีตในไฟล์"""
    from datetime import datetime
    import io as _io
    import pandas as pd
    import streamlit as st

    s = result.stats
    df = pd.DataFrame([f.as_dict() for f in result.findings])

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("ชีตทั้งหมด", s["sheets"])
    c2.metric("สูตรทั้งหมด", f"{s['total_formulas']:,}")
    c3.metric("ตรวจสอบได้", f"{s['verify_coverage']}%",
              help="สัดส่วนสูตรที่ระบบคำนวณซ้ำได้จริง")
    c4.metric("ความถูกต้อง", f"{s['accuracy']}%" if s["accuracy"] is not None else "—",
              help="สัดส่วนสูตรที่คำนวณใหม่แล้วตรงกับค่าในไฟล์")
    c5.metric("ประเด็นที่พบ", f"{s['findings']:,}",
              delta=f"ร้ายแรง {s['high']}", delta_color="inverse")

    if s["high"] == 0 and s.get("recalc_mismatch", 0) == 0:
        st.success(f"✅ คำนวณสูตร {s['total_formulas']:,} สูตรใหม่แล้วตรงกับค่าในไฟล์ทั้งหมด")
    else:
        st.error(f"❌ พบประเด็นร้ายแรง {s['high']} รายการ "
                 f"(คำนวณไม่ตรง {s.get('recalc_mismatch', 0)} เซลล์)")

    t1, t2, t3, t4 = st.tabs(["📋 รายการปัญหา", "📑 สรุปรายชีต",
                              "🔗 ความสัมพันธ์ระหว่างชีต", "📥 ดาวน์โหลด"])

    with t1:
        if df.empty:
            st.success("ไม่พบประเด็นใด ๆ 🎉")
        else:
            f1, f2, f3 = st.columns(3)
            sev = f1.multiselect("ระดับ", ["HIGH", "MEDIUM", "LOW"],
                                 default=["HIGH", "MEDIUM", "LOW"],
                                 format_func=lambda x: SEV_ICON[x])
            cat = f2.multiselect("ประเภท", sorted(df["category"].unique()),
                                 default=sorted(df["category"].unique()),
                                 format_func=lambda k: CATEGORY_INFO.get(k, (k, ""))[0])
            sht = f3.multiselect("ชีต", sorted(df["sheet"].unique()),
                                 default=sorted(df["sheet"].unique()))
            view = df[df["severity"].isin(sev) & df["category"].isin(cat)
                      & df["sheet"].isin(sht)].copy()
            st.caption(f"แสดง {len(view):,} จาก {len(df):,} รายการ")
            view.insert(0, "ระดับ", view["severity"].map(SEV_ICON))
            view["ประเภท"] = view["category"].map(lambda k: CATEGORY_INFO.get(k, (k, ""))[0])
            st.dataframe(
                view[["ระดับ", "ประเภท", "sheet", "cell", "formula", "cached",
                      "expected", "diff", "message"]].rename(columns={
                          "sheet": "ชีต", "cell": "เซลล์", "formula": "สูตร",
                          "cached": "ค่าที่อยู่ในไฟล์", "expected": "ค่าที่ควรเป็น",
                          "diff": "ผลต่าง", "message": "คำอธิบาย"}),
                use_container_width=True, hide_index=True, height=520)

    with t2:
        sdf = pd.DataFrame(result.sheet_summary).rename(columns={
            "sheet": "ชีต", "formulas": "จำนวนสูตร", "cells": "เซลล์ที่มีข้อมูล",
            "HIGH": "🔴 สูง", "MEDIUM": "🟠 กลาง", "LOW": "🟡 ต่ำ"})
        st.dataframe(sdf, use_container_width=True, hide_index=True)
        st.bar_chart(sdf.set_index("ชีต")[["🔴 สูง", "🟠 กลาง", "🟡 ต่ำ"]])

    with t3:
        if result.dependency_edges:
            st.dataframe(pd.DataFrame(result.dependency_edges).rename(columns={
                "from_sheet": "ชีตต้นทาง", "to_sheet": "ชีตปลายทาง",
                "refs": "จำนวนการอ้างอิง"}), use_container_width=True, hide_index=True)
            st.graphviz_chart(
                "digraph G { rankdir=LR; node [shape=box, style=rounded]; "
                + " ".join(f'"{e["from_sheet"]}" -> "{e["to_sheet"]}" [label="{e["refs"]}"];'
                           for e in result.dependency_edges) + " }")
        else:
            st.warning("ไม่พบสูตรที่อ้างอิงข้ามชีตเลย — แต่ละชีตคำนวณแยกอิสระ "
                       "แก้ตัวเลขชีตหนึ่งแล้วอีกชีตจะไม่เปลี่ยนตาม")

    with t4:
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        base = filename.rsplit(".", 1)[0]
        buf = _io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as w:
            pd.DataFrame([s]).T.rename(columns={0: "ค่า"}).to_excel(w, sheet_name="สรุป")
            (df if not df.empty else pd.DataFrame(columns=["category"])).to_excel(
                w, sheet_name="รายการปัญหา", index=False)
            pd.DataFrame(result.sheet_summary).to_excel(w, sheet_name="รายชีต", index=False)
            pd.DataFrame(result.dependency_edges).to_excel(w, sheet_name="ความสัมพันธ์", index=False)
        st.download_button("📊 ดาวน์โหลดรายงาน Excel", buf.getvalue(),
                           f"audit_{base}_{stamp}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key="dl_xlsx")
        if not df.empty:
            st.download_button("📄 ดาวน์โหลด CSV",
                               df.to_csv(index=False).encode("utf-8-sig"),
                               f"audit_{base}_{stamp}.csv", "text/csv", key="dl_csv")


def run_streamlit():
    import io as _io
    import streamlit as st

    st.set_page_config(page_title="ตรวจสอบสูตร Excel", page_icon="🧮", layout="wide")

    with st.sidebar:
        st.header("⚙️ ตั้งค่า")
        mode = st.radio(
            "โหมดการตรวจ",
            ["ทั้งสองแบบ", "ทั่วไป (ทุกชีต)", "เชิงลึก (4 ชีตค่าเดินทาง)"],
            help="โหมดทั่วไปใช้ได้กับไฟล์ Excel ใด ๆ · โหมดเชิงลึกรู้โครงสร้างของ 4 ชีตค่าเดินทางโดยเฉพาะ",
        )
        st.divider()
        checks = st.multiselect("หัวข้อตรวจ (โหมดทั่วไป)", list(CATEGORY_INFO),
                                default=list(CATEGORY_INFO),
                                format_func=lambda k: CATEGORY_INFO[k][0])
        abs_tol = st.number_input("ค่าคลาดเคลื่อนที่ยอมรับได้ (บาท)", value=0.005,
                                  min_value=0.0, step=0.005, format="%.4f")
        min_group = st.slider("ขนาดกลุ่มขั้นต่ำสำหรับตรวจความสม่ำเสมอ", 3, 15, 5)
        st.divider()
        for k, (label, desc) in CATEGORY_INFO.items():
            st.caption(f"**{label}** — {desc}")

    st.title("🧮 ตรวจสอบความถูกต้องของการคำนวณในไฟล์ Excel")
    st.write("อัปโหลดไฟล์ `.xlsx` / `.xlsm` ระบบจะคำนวณทุกสูตรใหม่แล้วเทียบกับผลลัพธ์ที่เก็บอยู่ในไฟล์ "
             "พร้อมตรวจความสัมพันธ์และความสอดคล้องระหว่างชีต")
    st.caption("โหมดเชิงลึกครอบคลุม: " + " · ".join(TARGET_SHEETS))

    up = st.file_uploader("เลือกไฟล์ Excel", type=["xlsx", "xlsm"])
    if not up:
        st.info("👆 อัปโหลดไฟล์เพื่อเริ่มตรวจสอบ — ประมวลผลในหน่วยความจำ ไม่มีการบันทึกลงเซิร์ฟเวอร์")
        st.stop()

    data = up.getvalue()

    if mode in ("ทั้งสองแบบ", "เชิงลึก (4 ชีตค่าเดินทาง)"):
        with st.spinner("กำลังตรวจเชิงลึก 4 ชีตค่าเดินทาง..."):
            issues, tstats = audit_travel(_io.BytesIO(data))
        st.subheader("🚗 ผลตรวจเชิงลึก — 4 ชีตค่าเดินทาง")
        _render_deep(issues, tstats)

    if mode == "ทั้งสองแบบ":
        st.divider()

    if mode in ("ทั้งสองแบบ", "ทั่วไป (ทุกชีต)"):
        with st.spinner("กำลังคำนวณสูตรทั้งไฟล์ใหม่..."):
            result = WorkbookAuditor(_io.BytesIO(data), abs_tol=abs_tol,
                                     min_group=min_group, checks=set(checks)).run()
        st.subheader("📊 ผลตรวจทั่วไป — ทุกชีตในไฟล์")
        _render_general(result, up.name)

    st.caption("Excel Formula Auditor · ประมวลผลในหน่วยความจำ ไม่มีการเก็บไฟล์ไว้บนเซิร์ฟเวอร์")


def run_cli():
    import csv
    path = sys.argv[1]
    deep_only = "--deep" in sys.argv
    general_only = "--general" in sys.argv

    if not general_only:
        issues, stats = audit_travel(path)
        print(f"\n=== ตรวจเชิงลึก 4 ชีตค่าเดินทาง — ผิด {stats['ผิด']} · เสี่ยง {stats['เสี่ยง']} ===\n")
        for it in issues:
            print(f"{'❌' if it.severity == 'ผิด' else '⚠️ '} [{it.sheet}] {it.cell} — {it.rule}")
            print(f"    สูตร      : {it.formula}")
            print(f"    ค่าตอนนี้  : {it.current}")
            print(f"    ที่ควรเป็น : {it.should_be}")
            print(f"    เหตุผล    : {it.detail}\n")
        if "--csv" in sys.argv:
            out = sys.argv[sys.argv.index("--csv") + 1]
            with open(out, "w", newline="", encoding="utf-8-sig") as fh:
                w = csv.DictWriter(fh, fieldnames=list(Issue.__dataclass_fields__))
                w.writeheader()
                w.writerows(i.as_dict() for i in issues)
            print(f"เขียนไฟล์ {out} แล้ว")

    if not deep_only:
        res = audit(path)
        print(f"\n=== ตรวจทั่วไปทุกชีต ===")
        print(json.dumps(res.stats, ensure_ascii=False, indent=2))
        for f in res.findings:
            if f.severity == "HIGH":
                print(f"  🔴 [{f.sheet}] {f.cell} {f.category} — {f.formula[:60]}")

    sys.exit(1 if (not general_only and stats["ผิด"]) else 0)


if __name__ == "__main__":
    if len(sys.argv) > 1 and not sys.argv[1].startswith("-"):
        run_cli()
    else:
        run_streamlit()
