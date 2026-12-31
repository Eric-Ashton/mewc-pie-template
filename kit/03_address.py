def xcol(col):
    """Column letters to number or number to letters: xcol("AA") is 27, xcol(27) is "AA"."""
    if isinstance(col, str):
        num = 0
        for char in col.upper():
            num = num * 26 + ord(char) - 64
        return num
    text = ""
    while col > 0:
        col, rest = divmod(int(col) - 1, 26)
        text = chr(65 + rest) + text
    return text

class XAd(tuple):
    """A cell address that is both the tuple (row, col) and the text "AA54"."""
    def __new__(cls, *spot):
        spot = spot[0] if len(spot) == 1 else spot
        if isinstance(spot, XAd):
            return spot
        if isinstance(spot, str):
            found = re.fullmatch(r"\$?([A-Za-z]+)\$?(\d+)", spot.split("!")[-1].strip())
            spot = (found[2], xcol(found[1]))
        return super().__new__(cls, (int(spot[0]), int(spot[1])))
    row = property(lambda self: self[0])
    col = property(lambda self: self[1])
    def __str__(self):
        return xcol(self[1]) + str(self[0])
    __repr__ = __str__
    def __eq__(self, other):
        if isinstance(other, str):
            found = re.fullmatch(r"\$?([A-Za-z]+)\$?(\d+)", other.strip())
            return bool(found) and (int(found[2]), xcol(found[1])) == tuple(self)
        return tuple.__eq__(self, other)
    def __ne__(self, other):
        return not self == other
    __hash__ = tuple.__hash__
    def __add__(self, way):
        return self.go(way)
    def __sub__(self, other):
        other = XAd(other)
        return (self[0] - other[0], self[1] - other[1])
    def go(self, way, steps=1):
        down, right = xdir(way)
        return XAd(self[0] + down * steps, self[1] + right * steps)
    def near(self, size=1, diag=1):
        """Addresses within size steps (diag=1 a square, diag=0 a diamond), not counting this one."""
        reach = range(-size, size + 1)
        return [XAd(self[0] + down, self[1] + right) for down in reach for right in reach
                if (down or right) and (diag or abs(down) + abs(right) <= size) and self[0] + down > 0 and self[1] + right > 0]

def xdist(first, second, diag=1):
    """Distance between two addresses or two (x, y) points: diag=1 chessboard, 0 taxicab, -1 straight line."""
    first, second = [XAd(spot) if isinstance(spot, str) else spot for spot in (first, second)]
    down, right = second[0] - first[0], second[1] - first[1]
    return max(abs(down), abs(right)) if diag == 1 else abs(down) + abs(right) if diag == 0 else (down * down + right * right) ** .5

class XRng(tuple):
    """A range that is both the tuple (top, left, bottom, right) and the text "B4:C5"."""
    def __new__(cls, *box):
        box = box[0] if len(box) == 1 else box
        if isinstance(box, str):
            ends = [XAd(part) for part in box.split("!")[-1].split(":")]
            box = (*ends[0], *ends[-1])
        elif len(box) == 2:     # two corners, or one address as (row, col): a range of one cell
            box = (*XAd(box[0]), *XAd(box[1])) if isinstance(box[0], (str, tuple)) else (*box, *box)
        top, left, bottom, right = [int(part) for part in box]
        return super().__new__(cls, (min(top, bottom), min(left, right), max(top, bottom), max(left, right)))
    shape = property(lambda self: (self[2] - self[0] + 1, self[3] - self[1] + 1))
    def __str__(self):
        return f"{XAd(self[0], self[1])}:{XAd(self[2], self[3])}"
    __repr__ = __str__
    def __contains__(self, spot):
        row, col = XAd(spot)
        return self[0] <= row <= self[2] and self[1] <= col <= self[3]
    def go(self, way, steps=1):
        down, right = xdir(way)
        return XRng(self[0] + down * steps, self[1] + right * steps, self[2] + down * steps, self[3] + right * steps)
    def grow(self, down=0, right=0, up=0, left=0):
        return XRng(self[0] - up, self[1] - left, self[2] + down, self[3] + right)
    def cells(self):
        return [XAd(row, col) for row in range(self[0], self[2] + 1) for col in range(self[1], self[3] + 1)]

"""def xcol(col):
class XAd(tuple):   XAd("AA54"), .row, .col, + way, - other, .go(way, steps=1), .near(size=1, diag=1)
def xdist(first, second, diag=1):
class XRng(tuple):   XRng("B4:C5"), XRng(ad), .shape, .go(way, steps=1), .grow(down=0, right=0, up=0, left=0), .cells()"""
