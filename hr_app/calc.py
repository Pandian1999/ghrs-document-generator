"""Automatic leave / Articles 76-77 amounts from calc.json (safe arithmetic only)."""
import ast, json
from decimal import Decimal, ROUND_HALF_UP
from .config import CALC_PATH

_PATH = CALC_PATH

def _ev(node, v):
    if isinstance(node, ast.Expression): return _ev(node.body, v)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)): return Decimal(str(node.value))
    if isinstance(node, ast.Name) and node.id in v: return v[node.id]
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
        x = _ev(node.operand, v); return -x if isinstance(node.op, ast.USub) else x
    if isinstance(node, ast.BinOp):
        a, b = _ev(node.left, v), _ev(node.right, v)
        if isinstance(node.op, ast.Add): return a + b
        if isinstance(node.op, ast.Sub): return a - b
        if isinstance(node.op, ast.Mult): return a * b
        if isinstance(node.op, ast.Div): return a / b
    raise ValueError("Formula not allowed in calc.json")

def _fmt(r):
    return format(r.normalize(), "f") if r == r.to_integral() else str(r)

def compute(fmt, grade, basic, ot, fbasic=None, given=None):
    """Amounts to fill where the user left a box blank. `given` = amounts already typed (they are used, not replaced)."""
    cfg = json.load(open(_PATH, encoding="utf8"))
    rules = cfg["rules"].get(fmt, {}).get(grade, {})
    b, o = Decimal(str(basic)), Decimal(str(ot))
    fb = Decimal(str(fbasic)) if fbasic not in (None, "") else b
    v = {"basic": b, "ot": o, "total": b + o, "fbasic": fb, "leave_days": Decimal(str(cfg["leave_days"][grade]))}
    for k, x in (given or {}).items():
        if str(x).strip():
            try: v[k] = Decimal(str(x).replace(",", ""))
            except Exception: pass
    out = {}
    for k, expr in rules.items():
        if k in (given or {}) and str(given[k]).strip():
            continue                       # typed by the user: keep
        r = _ev(ast.parse(expr, mode="eval"), v).quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)
        v[k] = r; out[k] = _fmt(r)
    return out

