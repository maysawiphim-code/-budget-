"""
Excel Formula Auditor — เว็บตรวจสอบความถูกต้องของการคำนวณในไฟล์ Excel
รันด้วย:  streamlit run app.py
"""

import io
from datetime import datetime

import pandas as pd
import streamlit as st

# ===== engine (รวมมาไว้ในไฟล์เดียว ไม่ต้องมีโฟลเดอร์ xlaudit) =====
"""
xlaudit.engine
==============
เครื่องมือตรวจสอบความถูกต้องของการคำนวณในไฟล์ Excel (.xlsx / .xlsm)

หลักการทำงาน
------------
openpyxl อ่านไฟล์ได้ 2 แบบ
  1) data_only=False -> ได้ "สูตร" (string ขึ้นต้นด้วย =)
  2) data_only=True  -> ได้ "ค่าที่ Excel คำนวณไว้ล่าสุด" (cached value)

โมดูลนี้จะนำสูตรมาคำนวณใหม่ด้วย evaluator ของตัวเอง โดยดึงค่า input
จาก cached value แล้วเปรียบเทียบกับ cached value ของเซลล์สูตรนั้น
ถ้าไม่ตรง = การคำนวณในไฟล์ผิด / ไม่ได้ refresh / ถูกพิมพ์ทับ

ตรวจ 6 ด้าน
  A. FORMULA_MISMATCH   คำนวณใหม่แล้วไม่ตรงกับค่าที่เก็บไว้
  B. ERROR_VALUE        เซลล์ที่เป็น #REF! #DIV/0! #VALUE! ฯลฯ
  C. HARDCODED          เซลล์ค่าคงที่ที่แทรกอยู่กลางแถว/คอลัมน์ที่เป็นสูตร (พิมพ์ทับสูตร)
  D. INCONSISTENT       สูตรในแถว/คอลัมน์เดียวกันมี pattern ไม่เหมือนพวก
  E. BROKEN_LINK        อ้างอิงชีตที่ไม่มีอยู่จริง / ลิงก์ไฟล์ภายนอก
  F. SHEET_PAIR_DIFF    ชีตคู่ (เช่น (OL) กับ (BG)) มีโครงสร้างสูตรต่างกัน
"""

from __future__ import annotations

import math
import re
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

# ===== จบส่วน engine =====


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
