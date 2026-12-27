def xchars(text):
    """A text as a list of the symbols a person sees: an emoji stays whole with its modifiers, joiners, flags and accents."""
    marks = "\\ufe0e\\ufe0f\\u20e3\\U0001F3FB-\\U0001F3FF\\u0300-\\u036f\\U000E0020-\\U000E007F"
    return re.findall(f"(?:[\\U0001F1E6-\\U0001F1FF]{{2}}|.[{marks}]*(?:\\u200d.[{marks}]*)*)", str(text), re.S)

def xnums(text):
    """Every number in a text, as ints or floats. A minus sign counts only when no letter or digit comes straight before it, so "3-1" gives [3, 1]."""
    return [float(found) if "." in found else int(found) for found in re.findall(r"(?:(?<![A-Za-z0-9])-)?\d+(?:\.\d+)?", str(text))]

def xroman(value):
    """ROMAN and ARABIC in one: a number gives numerals, numerals give the number."""
    pairs = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
    if isinstance(value, str):
        worth = dict((letter, number) for number, letter in pairs if len(letter) == 1)
        nums = [worth[char] for char in value.upper()]
        return sum(-num if num < later else num for num, later in zip(nums, nums[1:] + [0]))
    text = ""
    for number, letter in pairs:
        text += letter * (int(value) // number)
        value = int(value) % number
    return text

def xdie(face):
    """A die face and its number: "⚂" gives 3, and 3 gives "⚂"."""
    if isinstance(face, str):
        face = face.strip().rstrip("\ufe0e\ufe0f")      # a mark that says: draw as text, or as emoji
        if len(face) != 1 or not "⚀" <= face <= "⚅":
            raise ValueError(f"{face!r} is not a die face")
        return ord(face) - 9855
    if isinstance(face, bool) or face not in (1, 2, 3, 4, 5, 6):
        raise ValueError(f"{face!r} is not 1 to 6")
    return chr(int(face) + 9855)

def xapprox(value, keys, gives=None, mode=-1):
    """Approximate match, like XLOOKUP and XMATCH. mode -1: exact or next smaller; 1: exact or next larger; 0: exact only.
    Comes back with the item of gives at the match. keys alone may be a dict or Series (its values come back) or a list (the position comes back, counted from 0).
    The keys need no sorting. No match gives None."""
    if gives is None and isinstance(keys, (dict, pd.Series)):
        keys, gives = list(keys.keys()), list(keys.values()) if isinstance(keys, dict) else list(keys.values)
    keys = list(keys)
    fits = [i for i, key in enumerate(keys) if key is not None and (key <= value if mode < 0 else key >= value if mode > 0 else key == value)]
    if not fits:
        return None
    spot = max(fits, key=lambda i: keys[i]) if mode < 0 else min(fits, key=lambda i: keys[i])
    return spot if gives is None else list(gives)[spot]

"""def xchars(text):
def xnums(text):
def xroman(value):
def xdie(face):
def xapprox(value, keys, gives=None, mode=-1):"""
