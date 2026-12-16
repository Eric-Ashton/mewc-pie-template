import math

def xround(x, n=0, mode="n"):
    if isinstance(x, bool) or not isinstance(x, (int, float, np.number)) or not math.isfinite(x):
        return x
    y = float(f"{abs(x) * 10 ** n:.15g}")
    if mode == "n":      # Nearest (Excel ROUND: halves away from zero)
        res = math.floor(y + 0.5)
    elif mode == "f":    # Floor (toward -infinity, matching Excel FLOOR.MATH)
        res = math.floor(y) if x >= 0 else math.ceil(y)
    elif mode == "c":    # Ceiling (toward +infinity, matching Excel CEILING.MATH)
        res = math.ceil(y) if x >= 0 else math.floor(y)
    else:
        raise ValueError(f"Invalid mode: {mode!r}")
    return math.copysign(res / 10 ** n, x)

"""def xround(x, n=0, mode="n"):"""
