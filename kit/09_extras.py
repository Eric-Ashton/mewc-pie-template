XKNIGHT = [(-2, -1), (-2, 1), (-1, 2), (1, 2), (2, 1), (2, -1), (1, -2), (-1, -2)]
XHEX = [(0, -2), (-1, -1), (-1, 1), (0, 2), (1, 1), (1, -1)]

def xblank(value):
    return value is None or value == "" or isinstance(value, float) and value != value

def xflat(*things):
    """Every value in any mix of tables, ranges, maps, lists and single values, as one flat list with the blanks left out."""
    flat = []
    for thing in things:
        if isinstance(thing, dict):
            thing = list(thing.values())
        if isinstance(thing, XMap):
            thing = thing.a
        if isinstance(thing, (pd.DataFrame, pd.Series, np.ndarray)):
            thing = np.asarray(thing, dtype=object).ravel().tolist()
        if isinstance(thing, (list, tuple, set)):
            for item in thing:
                flat += xflat(item) if isinstance(item, (list, tuple, set, dict, np.ndarray, pd.DataFrame, pd.Series, XMap)) else [] if xblank(item) else [item]
        elif not xblank(thing):
            flat.append(thing)
    return flat

def xcounts(*things):
    """Each distinct value in any mix of maps, tables and lists, or a dict of them, with how often it occurs, most common first."""
    return Counter(xflat(*things)).most_common()

def xmoves(route):
    """A route in any spelling as a flat list of single steps: "↑↑→", "U2 R3", "3 ↑ 2 →", "N,E,E", ["NE3", "S"]."""
    if not isinstance(route, str):
        return [step for part in route if isinstance(part, str) for step in xmoves(part)]
    text = route.replace(chr(65039), "").replace(chr(65038), "").strip()
    if text[:1].isdigit():
        pairs = [(way, count) for count, way in re.findall(r"(\d+)\s*([^\d\s,;]+)", text)]
    else:
        pairs = re.findall(r"([^\d\s,;]+)\s*(\d*)", text)
    steps = []
    for way, count in pairs:
        try:
            ways = [xdir(way)]
        except (KeyError, IndexError):
            ways = [xdir(char) for char in way]
        steps += ways * int(count or 1)
    return steps

def xgrid(text, rows=";", cols=","):
    """A map from one text: rows split by rows, cells by cols; with no row mark the cells fill a square. Numbers become numbers."""
    def read(cell):
        cell = cell.strip()
        try:
            return int(cell)
        except ValueError:
            try:
                return float(cell)
            except ValueError:
                return cell
    lines = [[read(cell) for cell in line.split(cols)] for line in str(text).strip().strip(rows).split(rows)]
    if len(lines) == 1:
        size = int(round(len(lines[0]) ** .5))
        lines = [lines[0][i * size:(i + 1) * size] for i in range(size)]
    return XMap(lines)

def xtour(stops, dist, start=None, end=None):
    """Shortest way to visit every stop, as (length, order). dist(a, b) gives a distance, or dist[a][b] does. start / end pin the first and last stops."""
    table, dist = dist, dist if callable(dist) else lambda here, there: table[here][there]
    best = None
    for order in itertools.permutations(stops):
        order = ([start] if start is not None else []) + list(order) + ([end] if end is not None else [])
        length = sum(dist(here, there) for here, there in zip(order, order[1:]))
        if best is None or length < best[0]:
            best = (length, order)
    return best

def _steps(self, moves):
    """Addresses visited following moves from here, starting with this one (no map, so nothing stops it)."""
    path = [self]
    for way in xmoves(moves):
        path.append(path[-1] + way)
    return path
XAd.walk = _steps

"""XKNIGHT, XHEX   move sets for .costs(ways=...)
def xflat(*things):
def xcounts(*things):   gives [(value, count), ...]
def xmoves(route):
def xgrid(text, rows=";", cols=","):
def xtour(stops, dist, start=None, end=None):   gives (length, order)
XAd:   .walk(moves)"""
