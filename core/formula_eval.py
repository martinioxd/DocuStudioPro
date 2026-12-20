"""Evaluador seguro de fórmulas de hoja para vistas previas y gráficos.

No sustituye a Excel: openpyxl escribe las fórmulas tal cual en el .xlsx y
Excel/LibreOffice las calculan al abrir. Este módulo solo interpreta lo
necesario para mostrar resultados y alimentar gráficos PNG (Word, PDF y UI):

- Aritmética: + - * / ^ y paréntesis, porcentajes literales (15%)
- Funciones: SUM, AVERAGE/AVG, MIN, MAX, COUNT, IFERROR
- Referencias y rangos: A1, $B$2, D2:D7, B2:C10
"""

from __future__ import annotations

import ast
import re
from typing import Any

from core.models import SheetModel


class FormulaError(Exception):
    """Error al evaluar una fórmula (división por cero, referencia inválida...)."""


_CELL_REF_RE = re.compile(r"(?<![A-Za-z0-9_])\$?([A-Za-z]{1,3})\$?(\d{1,5})(?![A-Za-z0-9_])")
_FUNC_RE = re.compile(r"\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\s*\(([^()]*)\)", re.IGNORECASE)
_RANGE_ARG_RE = re.compile(r"^\s*\$?([A-Za-z]{1,3})\$?(\d{1,5})\s*:\s*\$?([A-Za-z]{1,3})\$?(\d{1,5})\s*$")
_IFERROR_RE = re.compile(r"\bIFERROR\s*\(", re.IGNORECASE)
_PERCENT_LITERAL_RE = re.compile(r"(?<![\w.])(\d+(?:[.,]\d+)?)\s*%")


def col_to_index(col: str) -> int:
    """'A' -> 0, 'B' -> 1, 'AA' -> 26."""
    result = 0
    for ch in col.upper():
        result = result * 26 + (ord(ch) - ord("A") + 1)
    return result - 1


def index_to_col(index: int) -> str:
    """0 -> 'A', 1 -> 'B', 26 -> 'AA'."""
    index = int(index)
    if index < 0:
        return "A"
    letters = ""
    index += 1
    while index > 0:
        index, rem = divmod(index - 1, 26)
        letters = chr(ord("A") + rem) + letters
    return letters


def parse_number(value: Any) -> float | None:
    """Interpreta números en formato español o internacional. None si es texto."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if not isinstance(value, str):
        return None
    raw = value.strip()
    if not raw:
        return None
    raw = raw.replace("\u00a0", " ").replace("€", "").replace("$", "").replace("£", "").strip()
    percent = False
    if raw.endswith("%"):
        percent = True
        raw = raw[:-1].strip()
    negative = False
    if raw.startswith("(") and raw.endswith(")"):
        negative = True
        raw = raw[1:-1].strip()
    raw = raw.replace(" ", "")
    if not raw or not re.fullmatch(r"[-+]?[\d.,]+", raw):
        return None
    sign = ""
    if raw[0] in "+-":
        sign, raw = raw[0], raw[1:]
    if not raw or not any(ch.isdigit() for ch in raw):
        return None
    try:
        if "." in raw and "," in raw:
            if raw.rfind(",") > raw.rfind("."):
                number = float(raw.replace(".", "").replace(",", "."))
            else:
                number = float(raw.replace(",", ""))
        elif "," in raw:
            if re.fullmatch(r"\d{1,3}(,\d{3})+", raw):
                number = float(raw.replace(",", ""))
            else:
                number = float(raw.replace(",", "."))
        elif "." in raw:
            if re.fullmatch(r"\d{1,3}(\.\d{3})+", raw):
                number = float(raw.replace(".", ""))
            else:
                number = float(raw)
        else:
            number = float(raw)
    except ValueError:
        return None
    if negative:
        number = -number
    if sign == "-":
        number = -abs(number)
    if percent:
        number /= 100.0
    return number


def _split_top_level(expr: str, separator: str = ",") -> list[str]:
    parts: list[str] = []
    depth = 0
    current: list[str] = []
    for ch in expr:
        if ch == "(":
            depth += 1
            current.append(ch)
        elif ch == ")":
            depth = max(0, depth - 1)
            current.append(ch)
        elif ch == separator and depth == 0:
            parts.append("".join(current))
            current = []
        else:
            current.append(ch)
    parts.append("".join(current))
    return parts


class _FormulaEngine:
    def __init__(self, sheet: SheetModel):
        self.sheet = sheet
        self.cols = len(sheet.headers)
        self.cells: dict[tuple[int, int], Any] = {}
        for r, row in enumerate(sheet.rows):
            for c in range(self.cols):
                self.cells[(r + 2, c)] = row[c] if c < len(row) else ""
        self._cache: dict[tuple[int, int], Any] = {}

    # -- API de celdas ------------------------------------------------------
    def value(self, row: int, col: int, stack: frozenset[tuple[int, int]] = frozenset()) -> Any:
        """Valor calculado de una celda: float, str o None (vacía)."""
        key = (row, col)
        if key in self._cache:
            return self._cache[key]
        raw = self.cells.get(key, "")
        if isinstance(raw, (int, float)) and not isinstance(raw, bool):
            result: Any = float(raw)
        else:
            text = "" if raw is None else str(raw).strip()
            if text == "":
                result = None
            elif text.startswith("="):
                if key in stack:
                    raise FormulaError("#¡CIRCULAR!")
                result = self._eval_expr(text[1:], row, col, stack | {key})
            else:
                parsed = parse_number(text)
                result = parsed if parsed is not None else text
        self._cache[key] = result
        return result

    def numeric(self, row: int, col: int, stack: frozenset[tuple[int, int]]) -> float:
        val = self.value(row, col, stack)
        if val is None:
            return 0.0
        if isinstance(val, (int, float)):
            return float(val)
        raise FormulaError(f"Texto en {index_to_col(col)}{row}")

    # -- Evaluación ---------------------------------------------------------
    def _eval_expr(self, expr: str, row: int, col: int, stack: frozenset[tuple[int, int]]) -> float:
        expr = (expr or "").strip()
        if not expr:
            raise FormulaError("Fórmula vacía")
        expr = _PERCENT_LITERAL_RE.sub(lambda m: f"({m.group(1).replace(',', '.')}/100)", expr)
        expr = self._expand_iferror(expr, row, col, stack)
        expr = self._expand_functions(expr, row, col, stack)
        expr = self._replace_refs(expr, row, col, stack)
        expr = expr.replace("^", "**").replace(";", ",")
        return self._ast_eval(expr)

    def _expand_iferror(self, expr: str, row: int, col: int, stack: frozenset[tuple[int, int]]) -> str:
        guard = 0
        while True:
            guard += 1
            if guard > 50:
                raise FormulaError("Demasiados IFERROR anidados")
            match = _IFERROR_RE.search(expr)
            if not match:
                return expr
            start = match.end()
            depth = 1
            i = start
            while i < len(expr) and depth > 0:
                if expr[i] == "(":
                    depth += 1
                elif expr[i] == ")":
                    depth -= 1
                i += 1
            if depth != 0:
                raise FormulaError("Paréntesis sin cerrar")
            inner = expr[start : i - 1]
            args = _split_top_level(inner)
            if len(args) != 2:
                raise FormulaError("IFERROR necesita 2 argumentos")
            try:
                result = self._eval_expr(args[0], row, col, stack)
            except FormulaError:
                result = self._eval_expr(args[1], row, col, stack)
            expr = expr[: match.start()] + repr(float(result)) + expr[i:]

    def _expand_functions(self, expr: str, row: int, col: int, stack: frozenset[tuple[int, int]]) -> str:
        guard = 0
        while True:
            guard += 1
            if guard > 200:
                raise FormulaError("Fórmula demasiado compleja")
            match = _FUNC_RE.search(expr)
            if not match:
                return expr
            name = match.group(1).upper()
            raw_args = match.group(2).replace(";", ",")
            args = [a.strip() for a in _split_top_level(raw_args) if a.strip()]
            numbers: list[float] = []
            for arg in args:
                range_match = _RANGE_ARG_RE.match(arg)
                if range_match:
                    c1 = col_to_index(range_match.group(1))
                    r1 = int(range_match.group(2))
                    c2 = col_to_index(range_match.group(3))
                    r2 = int(range_match.group(4))
                    for rr in range(min(r1, r2), max(r1, r2) + 1):
                        for cc in range(min(c1, c2), max(c1, c2) + 1):
                            val = self.value(rr, cc, stack)
                            if isinstance(val, (int, float)) and not isinstance(val, bool):
                                numbers.append(float(val))
                else:
                    numbers.append(self._eval_expr(arg, row, col, stack))
            if name == "SUM":
                result = float(sum(numbers))
            elif name in ("AVERAGE", "AVG"):
                if not numbers:
                    raise FormulaError("#¡DIV/0!")
                result = float(sum(numbers) / len(numbers))
            elif name == "MIN":
                result = float(min(numbers)) if numbers else 0.0
            elif name == "MAX":
                result = float(max(numbers)) if numbers else 0.0
            elif name == "COUNT":
                result = float(len(numbers))
            else:  # pragma: no cover
                raise FormulaError(f"Función no soportada: {name}")
            expr = expr[: match.start()] + repr(result) + expr[match.end():]

    def _replace_refs(self, expr: str, row: int, col: int, stack: frozenset[tuple[int, int]]) -> str:
        def repl(match: re.Match[str]) -> str:
            c = col_to_index(match.group(1))
            r = int(match.group(2))
            return repr(self.numeric(r, c, stack))

        return _CELL_REF_RE.sub(repl, expr)

    @staticmethod
    def _ast_eval(expr: str) -> float:
        try:
            tree = ast.parse(expr, mode="eval")
        except SyntaxError as exc:
            raise FormulaError(f"Fórmula no válida: {expr[:40]}") from exc

        def visit(node: ast.AST) -> float:
            if isinstance(node, ast.Expression):
                return visit(node.body)
            if isinstance(node, ast.Constant):
                if isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
                    return float(node.value)
                raise FormulaError("Constante no numérica")
            if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
                val = visit(node.operand)
                return val if isinstance(node.op, ast.UAdd) else -val
            if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div, ast.Pow)):
                left = visit(node.left)
                right = visit(node.right)
                if isinstance(node.op, ast.Add):
                    return left + right
                if isinstance(node.op, ast.Sub):
                    return left - right
                if isinstance(node.op, ast.Mult):
                    return left * right
                if isinstance(node.op, ast.Div):
                    if right == 0:
                        raise FormulaError("#¡DIV/0!")
                    return left / right
                try:
                    return float(left ** right)
                except (OverflowError, ZeroDivisionError) as exc:
                    raise FormulaError("#¡NÚM!") from exc
            raise FormulaError("Operación no permitida en la fórmula")

        try:
            return float(visit(tree))
        except ZeroDivisionError as exc:
            raise FormulaError("#¡DIV/0!") from exc


def evaluate_sheet(sheet: SheetModel) -> list[list[Any]]:
    """Rejilla de valores calculados (float, str o None) con el mismo tamaño que `sheet.rows`."""
    engine = _FormulaEngine(sheet)
    grid: list[list[Any]] = []
    for r in range(len(sheet.rows)):
        row_vals: list[Any] = []
        for c in range(len(sheet.headers)):
            try:
                row_vals.append(engine.value(r + 2, c))
            except FormulaError as exc:
                row_vals.append(str(exc) if str(exc).startswith("#") else "#¡ERROR!")
        grid.append(row_vals)
    return grid


def cell_display(value: Any, number_format: str = "text") -> str:
    """Formatea un valor calculado al estilo español para la interfaz."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "Sí" if value else "No"
    if isinstance(value, (int, float)):
        number = float(value)
        if number_format == "percent":
            return f"{number * 100:,.1f} %".replace(",", "X").replace(".", ",").replace("X", ".")
        if number_format == "currency":
            return f"{number:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")
        if number_format == "integer":
            return f"{number:,.0f}".replace(",", ".")
        if number_format == "number":
            return f"{number:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        if number.is_integer():
            return f"{int(number):,}".replace(",", ".")
        return f"{number:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return str(value)


def parse_cell_for_excel(value: Any, number_format: str) -> tuple[Any, bool]:
    """Convierte el texto de una celda en algo que openpyxl escribe bien.

    Devuelve (valor, es_formula). Las cadenas que empiezan por '=' se escriben
    como fórmulas nativas; los números se convierten a float/int.
    """
    if value is None:
        return None, False
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return value, False
    text = str(value).strip()
    if not text:
        return None, False
    if text.startswith("="):
        return text, True
    if number_format == "text":
        return text, False
    parsed = parse_number(text)
    if parsed is None:
        return text, False
    if number_format == "integer" and parsed.is_integer():
        return int(parsed), False
    return parsed, False
