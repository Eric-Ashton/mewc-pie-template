def xhit(rule, value):
    """Does value meet rule? rule is a test, a text of single characters, or a list or set of values."""
    return rule(value) if callable(rule) else isinstance(value, str) and value in rule if isinstance(rule, str) else value in rule

class XMap:
    """A block of cells addressed the way Excel addresses it."""
    def __init__(self, data, origin=None):
        if isinstance(data, pd.DataFrame):
            if origin is None and isinstance(data.columns[0], str):
                origin = f"{data.columns[0]}{data.index[0]}"
            data = data.values
        self.a = np.array(data, dtype=object)
        self.a[pd.isna(self.a)] = None
        self.top, self.left = XAd(origin or "A1")
    rng = property(lambda self: XRng(self.top, self.left, self.top + self.a.shape[0] - 1, self.left + self.a.shape[1] - 1))
    df = property(lambda self: pd.DataFrame(self.a.tolist(), range(self.top, self.top + self.a.shape[0]), [xcol(self.left + i) for i in range(self.a.shape[1])]))
    def __getattr__(self, name):
        if name == "a" or name[:2] == "__":     # so copy.deepcopy gives an XMap
            raise AttributeError(name)
        return getattr(self.a, name)
    def __repr__(self):
        return "\n".join(" ".join("." if value is None else str(value) for value in line) for line in self.a)
    def __contains__(self, spot):
        return XAd(spot) in self.rng
    def box(self, key):
        """The part of a range that lies on the map, as (range, row slice, column slice)."""
        top, left, bottom, right = XRng(key)
        part = XRng(max(top, self.top), max(left, self.left), min(bottom, self.rng[2]), min(right, self.rng[3]))
        return part, slice(part[0] - self.top, part[2] - self.top + 1), slice(part[1] - self.left, part[3] - self.left + 1)
    def __getitem__(self, key):
        if isinstance(key, XRng) or isinstance(key, str) and ":" in key:
            part, rows, cols = self.box(key)
            return XMap(self.a[rows, cols], part[:2])
        row, col = XAd(key)
        return self.a[row - self.top, col - self.left] if (row, col) in self.rng else None
    def __setitem__(self, key, value):
        if isinstance(key, XRng) or isinstance(key, str) and ":" in key:
            part, rows, cols = self.box(key)
            self.a[rows, cols] = value.a if isinstance(value, XMap) else value
        elif key in self:
            row, col = XAd(key)
            self.a[row - self.top, col - self.left] = value
        else:
            raise IndexError(f"{XAd(key)} is outside {self.rng}")
    def copy(self):
        return XMap(self.a.copy(), (self.top, self.left))
    def num(self, fill=0):
        """The values as a float array, with fill wherever there is no number."""
        return np.array([[value if isinstance(value, (int, float)) and not isinstance(value, bool) else fill for value in line] for line in self.a], float)
    def cells(self):
        """(address, value) for every cell that is not blank, row by row."""
        return [(XAd(self.top + row, self.left + col), value) for (row, col), value in np.ndenumerate(self.a) if value is not None and value != ""]
    def table(self, blanks=False, **layers):
        """One row per cell that is not blank, as a DataFrame: ad (the address as text), row, col, value.
        A map passed by name gives one more column, lined up by address: tiles.table(colour=tiles_fill)."""
        maps = [layer if isinstance(layer, XMap) else XMap(layer, (self.top, self.left)) for layer in layers.values()]
        rows = [(str(spot), *spot, value, *[layer[spot] for layer in maps]) for spot in self.rng.cells()
                for value in [self[spot]] if blanks or value is not None and value != ""]
        return pd.DataFrame(rows, columns=["ad", "row", "col", "value", *layers])
    def counts(self):
        """Each distinct value with the number of cells that hold it, most common first: [("Grass", 581), ("Rock", 334)]."""
        return xcounts(self)
    def find(self, what):
        """Addresses whose value equals what, or passes what(value)."""
        test = what if callable(what) else lambda value: value == what
        return [spot for spot, value in self.cells() if test(value)]
    def near(self, spot, size=1, diag=1):
        return [there for there in XAd(spot).near(size, diag) if there in self]
    def go(self, spot, way, steps=1, wrap=False):
        """The address steps away, or None if that is off the map (wrap=True comes back round the other side)."""
        there = XAd(spot).go(way, steps)
        if wrap:
            high, wide = self.a.shape
            there = XAd((there[0] - self.top) % high + self.top, (there[1] - self.left) % wide + self.left)
        return there if there in self else None
    def ray(self, spot, way, stop=None, last=False):
        """Addresses from the next cell out to the edge; stops before the first value that is in stop or passes stop(value). last=True keeps that cell too."""
        test = stop if callable(stop) else lambda value: stop is not None and (value in stop if isinstance(value, str) or not isinstance(stop, str) else False)
        path, there = [], XAd(spot) + way
        while there in self and not test(self[there]):
            path.append(there)
            there = there + way
        return path + [there] if last and there in self else path
    def rot(self, turns=1):
        """Quarter turns clockwise (negative for anticlockwise). The top-left cell keeps its address."""
        return XMap(np.rot90(self.a, -turns), (self.top, self.left))
    def flip(self, mirror):
        """Mirror in a line drawn as | - \\ or / (↔ and ↕ also work)."""
        a = self.a
        return XMap({"|": a[:, ::-1], "↔": a[:, ::-1], "-": a[::-1], "↕": a[::-1], "\\": a.T, "/": a[::-1, ::-1].T}[mirror], (self.top, self.left))
    def shift(self, way, steps=1, fill=None, wrap=False):
        """Slide every value steps cells; cells pushed off the edge are lost unless wrap=True."""
        down, right = xdir(way)
        moved = np.roll(self.a, (down * steps, right * steps), (0, 1))
        if not wrap:
            rows, cols = np.indices(self.a.shape)
            high, wide = self.a.shape
            moved[(rows - down * steps < 0) | (rows - down * steps >= high) | (cols - right * steps < 0) | (cols - right * steps >= wide)] = fill
        return XMap(moved, (self.top, self.left))

"""class XMap:   XMap(xl("Sheet!C3:AO41"), "C3")
   m[ad], m["B4:C5"], .a, .df, .rng, .num(fill=0), .copy(), .cells(), .table(blanks=False, **layers), .counts(), .find(what)
   .near(spot, size=1, diag=1), .go(spot, way, steps=1, wrap=False), .ray(spot, way, stop=None, last=False)
   .rot(turns=1), .flip(mirror), .shift(way, steps=1, fill=None, wrap=False)"""
