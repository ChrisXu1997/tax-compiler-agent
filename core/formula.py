"""A bounded arithmetic language over decimal literals and named inputs."""

import ast
from dataclasses import dataclass
from decimal import Decimal, DecimalException
import operator
import re

MAX_FORMULA_LENGTH = 512
MAX_NODES = 64
MAX_DEPTH = 16
MAX_MAGNITUDE = Decimal("1e18")
NUMBER = re.compile(r"(?:0|[1-9][0-9]*)(?:\.[0-9]+)?")
OPERATORS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul,
             ast.Div: operator.truediv}


@dataclass(frozen=True)
class Formula:
    source: str
    expression: ast.expr
    inputs: tuple[str, ...]

    @classmethod
    def parse(cls, source: str, allowed_inputs: set[str], *, allow_zero: bool = False) -> "Formula":
        if len(source) > MAX_FORMULA_LENGTH or not source.isascii() or "#" in source:
            raise ValueError("公式过长或包含不支持的字符。")
        try:
            expression = ast.parse(source, mode="eval").body
        except (SyntaxError, RecursionError) as exc:
            raise ValueError("公式语法无效。") from exc
        if sum(1 for _ in ast.walk(expression)) > MAX_NODES:
            raise ValueError("公式节点过多。")
        inputs = set()

        def validate(node: ast.expr, depth: int) -> None:
            if depth > MAX_DEPTH:
                raise ValueError("公式嵌套过深。")
            if isinstance(node, ast.Name) and node.id in allowed_inputs:
                inputs.add(node.id)
            elif isinstance(node, ast.Constant) and type(node.value) in {float, int}:
                literal = ast.get_source_segment(source, node) or ""
                if not NUMBER.fullmatch(literal) or Decimal(literal) > MAX_MAGNITUDE:
                    raise ValueError("公式数值字面量无效。")
            elif isinstance(node, ast.BinOp) and type(node.op) in OPERATORS:
                validate(node.left, depth + 1)
                validate(node.right, depth + 1)
            elif isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
                validate(node.operand, depth + 1)
            else:
                raise ValueError("公式仅允许已知输入、十进制数值和加减乘除。")

        validate(expression, 0)
        if not inputs and not (allow_zero and source == "0"):
            raise ValueError("公式至少须引用一个输入。")
        return cls(source, expression, tuple(sorted(inputs)))

    def calculate(self, values: dict[str, Decimal]) -> Decimal:
        if missing := set(self.inputs) - values.keys():
            raise ValueError(f"无法计算，缺少输入 {'、'.join(sorted(missing))}。")

        def visit(node: ast.expr) -> Decimal:
            if isinstance(node, ast.Name):
                value = values[node.id]
            elif isinstance(node, ast.Constant):
                value = Decimal(ast.get_source_segment(self.source, node))
            elif isinstance(node, ast.UnaryOp):
                operand = visit(node.operand)
                value = -operand if isinstance(node.op, ast.USub) else operand
            else:
                value = OPERATORS[type(node.op)](visit(node.left), visit(node.right))
            if not value.is_finite() or abs(value) > MAX_MAGNITUDE:
                raise ValueError("公式中间结果超出允许范围。")
            return value

        try:
            return visit(self.expression)
        except DecimalException as exc:
            raise ValueError("公式运算失败，检查除数及数值范围。") from exc


def weighted_formula(weights: dict[str, Decimal]) -> str:
    """Canonical expression for AI-selected account movements. Never parse model code."""
    if not 1 <= len(weights) <= 8:
        raise ValueError('企业取数公式须包含 1 至 8 个来源。')
    parts = []
    for ref, weight in sorted(weights.items()):
        if (not weight.is_finite() or not 0 < abs(weight) <= 1
                or weight.normalize().as_tuple().exponent < -6):
            raise ValueError('分摊系数须非零，绝对值不超过 1，最多六位小数。')
        sign = (' - ' if weight < 0 else ' + ') if parts else ('-' if weight < 0 else '')
        parts.append(sign + rate_formula(ref, abs(weight)))
    expression = ''.join(parts)
    Formula.parse(expression, set(weights))
    return expression


def rate_formula(source: str, rate: Decimal) -> str:
    return source if rate == 1 else f"{source} * {format(rate.normalize(), 'f')}"
