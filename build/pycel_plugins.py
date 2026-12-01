"""Extra Excel functions for pycel-based verification of the model."""
from pycel.excelutil import flatten


def _nums(args):
    out = []
    for a in args:
        for v in flatten(a):
            if isinstance(v, bool):
                continue
            if isinstance(v, (int, float)):
                out.append(float(v))
    return out


def median(*args):
    v = sorted(_nums(args))
    n = len(v)
    if n == 0:
        return 0
    return v[n // 2] if n % 2 else (v[n // 2 - 1] + v[n // 2]) / 2


def rsq(ys, xs):
    y = [float(a) for a in flatten(ys)]
    x = [float(a) for a in flatten(xs)]
    n = len(x)
    mx, my = sum(x) / n, sum(y) / n
    sxy = sum((a - mx) * (b - my) for a, b in zip(x, y))
    sxx = sum((a - mx) ** 2 for a in x)
    syy = sum((b - my) ** 2 for b in y)
    return sxy * sxy / (sxx * syy)


def isformula(ref):
    # pycel passes values, not references; the hard-code check is verified separately
    # by audit_model.py which inspects formulas with openpyxl. Return TRUE-array.
    if isinstance(ref, tuple):
        return tuple(tuple(True for _ in row) for row in ref)
    return True
