"""受限 Excel 公式的词法分析、语法解析、求值与回写。

允许的公式语法（与需求一致）：
- 数值（整数、小数、科学计数法）
- 同工作簿 A1 单格引用：``A1``、``$A$1``、``Sheet1!B2``、``'我的 表'!C3``
- 四则运算 ``+ - * /``、括号、一元负号

其余写法（函数、区域、字符串、^、%、外部簿 [1]、#REF! 等）一律判定为
不支持公式或断链，由上层定位到具体单元格后退回导出。
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Callable, List, Optional, Tuple

MAX_ROW = 1048576
MAX_COL = 16384  # XFD


class FormulaError(ValueError):
    """公式层面的基类错误。"""


class UnsupportedFormula(FormulaError):
    """出现受限语法之外的内容。"""


class BrokenLink(FormulaError):
    """外部簿引用或 #REF! 等无法定位的引用。"""


_TOKEN_RE = re.compile(
    r"""
      \s+
    | (?P<sheetq>'(?:[^']|'')+')!
    | (?P<sheetb>[^\s'!+\-*/(),:;%&<>=#\[\]{}"]+)!
    | (?P<num>\d+(?:\.\d+)?(?:[eE][+-]?\d+)?|\.\d+(?:[eE][+-]?\d+)?)
    | (?P<ref>\$?[A-Za-z]{1,3}\$?\d{1,7})
    | (?P<id>[A-Za-z_][\w]*)
    | (?P<op>[+\-*/()])
    | (?P<other>.)
    """,
    re.VERBOSE,
)

_SAFE_SHEET = re.compile(r"^[A-Za-z_一-鿿][\w.一-鿿]*$")
_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d{1,7})$")


@dataclass
class Token:
    kind: str
    text: str
    sheet: Optional[str] = None
    coord: Optional[str] = None
    number: Optional[float] = None


# ---- AST -----------------------------------------------------------------


@dataclass
class Num:
    value: float
    # 公式中十进制数的原始文本（如 "0.085"、"2.5e1"），供 Decimal 精确运算使用
    text: str = ""


@dataclass
class Ref:
    # sheet 为 None 表示同页引用；解析阶段保留 None，由 analysis 层补全
    sheet: Optional[str]
    coord: str


@dataclass
class BinOp:
    op: str
    left: object
    right: object


@dataclass
class Neg:
    operand: object


def tokenize(formula: str) -> List[Token]:
    text = formula.strip()
    if text.startswith("="):
        text = text[1:]
    if not text:
        raise UnsupportedFormula("公式为空")
    if "[" in text:
        raise BrokenLink("包含外部工作簿引用 [n]，本工具只允许同簿引用")
    if "#REF!" in text.upper():
        raise BrokenLink("包含 #REF! 断链引用")

    tokens: List[Token] = []
    pos = 0
    while pos < len(text):
        m = _TOKEN_RE.match(text, pos)
        if not m:  # pragma: no cover - 正则的 other 分支可吃掉任意字符
            raise UnsupportedFormula(f"无法识别的内容：{text[pos:]!r}")
        pos = m.end()
        kind = m.lastgroup
        raw = m.group()
        if kind == "sheetq":
            name = raw[:-1].strip("'").replace("''", "'")
            tokens.append(Token("sheetprefix", raw, sheet=name))
        elif kind == "sheetb":
            tokens.append(Token("sheetprefix", raw, sheet=raw[:-1]))
        elif kind == "num":
            tokens.append(Token("num", raw, number=float(raw)))
        elif kind == "ref":
            tokens.append(Token("ref", raw, coord=normalize_coord(raw)))
        elif kind == "id":
            raise UnsupportedFormula(
                f"不支持的名称或函数 {raw!r}（仅允许数值、A1 单格引用和四则运算）"
            )
        elif kind == "op":
            tokens.append(Token("op", raw))
        elif kind == "other":
            hint = {
                ",": "函数参数逗号",
                ":": "区域引用（如 A1:A2）",
                "%": "百分号",
                "^": "乘幂",
                '"': "字符串常量",
                "&": "文本连接符",
                "=": "比较运算符",
                "<": "比较运算符",
                ">": "比较运算符",
                ";": "函数参数分隔符",
                "{": "数组常量",
                "!": "缺少合法工作表名的跨页引用",
            }.get(raw, f"字符 {raw!r}")
            raise UnsupportedFormula(f"不支持的写法：{hint}")
    return tokens


def normalize_coord(raw: str) -> str:
    m = _CELL_RE.match(raw)
    if not m:
        raise UnsupportedFormula(f"非法单元格引用 {raw!r}")
    col = m.group(1).upper()
    row = int(m.group(2))
    if col_to_index(col) > MAX_COL or row > MAX_ROW:
        raise UnsupportedFormula(f"超出工作表范围的引用 {raw!r}")
    return f"{col}{row}"


def col_to_index(col: str) -> int:
    idx = 0
    for ch in col:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


class _Parser:
    def __init__(self, tokens: List[Token], default_sheet: Optional[str]):
        self.tokens = tokens
        self.i = 0
        self.default_sheet = default_sheet
        self.refs: List[Tuple[Optional[str], str]] = []

    def peek(self) -> Optional[Token]:
        return self.tokens[self.i] if self.i < len(self.tokens) else None

    def take(self) -> Token:
        tok = self.tokens[self.i]
        self.i += 1
        return tok

    def expect_op(self, ch: str) -> None:
        tok = self.peek()
        if tok is None or tok.kind != "op" or tok.text != ch:
            raise UnsupportedFormula(f"公式结构不完整，应为 {ch!r}")
        self.take()

    def parse_expr(self) -> object:
        node = self.parse_term()
        while True:
            tok = self.peek()
            if tok and tok.kind == "op" and tok.text in ("+", "-"):
                self.take()
                node = BinOp(tok.text, node, self.parse_term())
            else:
                return node

    def parse_term(self) -> object:
        node = self.parse_factor()
        while True:
            tok = self.peek()
            if tok and tok.kind == "op" and tok.text in ("*", "/"):
                self.take()
                node = BinOp(tok.text, node, self.parse_factor())
            else:
                return node

    def parse_factor(self) -> object:
        tok = self.peek()
        if tok is None:
            raise UnsupportedFormula("公式在意外位置结束")
        if tok.kind == "op" and tok.text == "-":
            self.take()
            return Neg(self.parse_factor())
        if tok.kind == "op" and tok.text == "+":
            self.take()
            return self.parse_factor()
        return self.parse_atom()

    def parse_atom(self) -> object:
        tok = self.peek()
        if tok is None:
            raise UnsupportedFormula("公式在意外位置结束")
        if tok.kind == "op" and tok.text == "(":
            self.take()
            node = self.parse_expr()
            self.expect_op(")")
            return node
        if tok.kind == "num":
            self.take()
            return Num(tok.number, tok.text)
        if tok.kind == "sheetprefix":
            self.take()
            next_tok = self.peek()
            if next_tok is None or next_tok.kind != "ref":
                raise UnsupportedFormula("工作表前缀后必须是 A1 单格引用")
            self.take()
            self.refs.append((tok.sheet, next_tok.coord))
            return Ref(tok.sheet, next_tok.coord)
        if tok.kind == "ref":
            self.take()
            self.refs.append((self.default_sheet, tok.coord))
            return Ref(self.default_sheet, tok.coord)
        raise UnsupportedFormula("公式中存在无法解析的片段")

    def parse(self) -> object:
        node = self.parse_expr()
        if self.i != len(self.tokens):
            raise UnsupportedFormula("公式存在多余的片段")
        return node


def parse_formula(formula: str, default_sheet: Optional[str] = None):
    """返回 (AST, 引用列表[(sheet|None, coord)])。"""
    tokens = tokenize(formula)
    parser = _Parser(tokens, default_sheet)
    ast = parser.parse()
    return ast, list(parser.refs)


def collect_refs(formula: str, default_sheet: Optional[str] = None):
    _, refs = parse_formula(formula, default_sheet)
    return refs


# ---- 求值 ----------------------------------------------------------------

Resolver = Callable[[str, str], float]


class EvalError(FormulaError):
    """求值失败（如文本参与算术、除零）。"""


def evaluate(node: object, resolver: Resolver) -> float:
    if isinstance(node, Num):
        return node.value
    if isinstance(node, Ref):
        if node.sheet is None:  # pragma: no cover - 上层总会补全
            raise EvalError("未补全工作表的引用")
        return resolver(node.sheet, node.coord)
    if isinstance(node, Neg):
        return -evaluate(node.operand, resolver)
    if isinstance(node, BinOp):
        left = evaluate(node.left, resolver)
        right = evaluate(node.right, resolver)
        if node.op == "+":
            return left + right
        if node.op == "-":
            return left - right
        if node.op == "*":
            return left * right
        if right == 0:
            raise EvalError("除数为零")
        return left / right
    raise EvalError("未知的公式节点")  # pragma: no cover


# ---- 回写渲染 -------------------------------------------------------------


def quote_sheet(name: str) -> str:
    if _SAFE_SHEET.match(name):
        return name
    return "'" + name.replace("'", "''") + "'"


def number_text(value: float) -> str:
    f = float(value)
    if f == int(f):
        return str(int(f))
    return repr(f)


# 运算符优先级（数字越大结合越紧）
_PRECEDENCE = {"+": 1, "-": 1, "*": 2, "/": 2}


def _prec(node: object) -> int:
    if isinstance(node, BinOp):
        return _PRECEDENCE[node.op]
    return 3  # Num / Ref / Neg 视作原子


def render(node: object, current_sheet: str) -> str:
    """把 AST 渲染成公式文本（不含开头的 =），按优先级自动补括号。"""
    if isinstance(node, Num):
        return number_text(node.value)
    if isinstance(node, Ref):
        if node.sheet is None or node.sheet == current_sheet:
            return node.coord
        return f"{quote_sheet(node.sheet)}!{node.coord}"
    if isinstance(node, Neg):
        # 一元负号作用于复合表达式时加括号，保证优先级
        inner = render(node.operand, current_sheet)
        if isinstance(node.operand, (BinOp, Neg)):
            inner = "(" + inner + ")"
        return "-" + inner
    if isinstance(node, BinOp):
        left = render(node.left, current_sheet)
        right = render(node.right, current_sheet)
        if _prec(node.left) < _prec(node):
            left = "(" + left + ")"
        if _prec(node.right) < _prec(node) or (
                node.op == "-" and isinstance(node.right, BinOp)
                and node.right.op in ("+", "-")):
            right = "(" + right + ")"
        return f"{left}{node.op}{right}"
    raise EvalError("未知公式节点")  # pragma: no cover
