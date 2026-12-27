import math

if int(pd.__version__.split(".")[0]) < 3:      # pandas 3 always works this way
    pd.options.mode.copy_on_write = True

def xround(x, n=0, mode="n"):
    if isinstance(x, (XAd, XRng)):      # an answer that is a cell: "B3", not its row and column
        return str(x)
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

"""def xround(x, n=0, mode="n"):   an XAd or XRng comes back as its text, "B3"
copy-on-write is on: a piece of a table is its own table. To write into a map, take xl(...).values.copy() or an XMap"""
