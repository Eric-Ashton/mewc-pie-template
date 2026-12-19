import heapq, re, itertools, math
from collections import Counter

XARROWS = "↑↗→↘↓↙←↖"
X8 = [(-1, 0), (-1, 1), (0, 1), (1, 1), (1, 0), (1, -1), (0, -1), (-1, -1)]
X4 = X8[::2]
XWORDS = {"U": 0, "UP": 0, "N": 0, "NORTH": 0, "UR": 1, "NE": 1, "R": 2, "RIGHT": 2, "E": 2, "EAST": 2, "DR": 3, "SE": 3,
          "D": 4, "DOWN": 4, "S": 4, "SOUTH": 4, "DL": 5, "SW": 5, "L": 6, "LEFT": 6, "W": 6, "WEST": 6, "UL": 7, "NW": 7}
XALT = ["⬆⇧▲🔼⇑↟^👆☝🖢△▴⏶⭡⭫⭱⭻⮅⮉⮙˰˄⏫⌃⌤⍐⤊⟰⤒⤉▵￪↥↾↿⇈⇞⇡⇪⇫⇬⇭⇮⇯ꜛ🔺🖞🖠",
        "⬈➚⭧⭷⬀⇗➶➹",
        "➡⇨▶⏩⇒↠>👉🖝▷▸►⮕⭢⭬⭲⭼⮆⮊⮚˲˃⏭⏯⫸⍈⤠⟹⤘⤗⤖⤅⤀⥅⤔⟶⟼⟿⤑⥴⥱⥵⥲⟾▹￫↝↣↦⇀⇁⇉⇛⇝⇢⇥➔➙➛➜➝➞➟➠↛➢➣➤➥➨➩➪⇰➫➬⇏➭➮➯➱➲➳➵➸⇴➺➻➼➽➾☞⇶☛⇸⇻⇾⧐⭃⭄⭆⭇⭈⭌🖙🖛",
        "⬊➘⭨⭸⬂⇘➴➷⇲",
        "⬇⇩▼🔽⇓↡v👇🖣▽▾⏷⭣⭭⭳⭽⮇⮋⮛˯˅⏬⌄⍗⤋⟱⤈⤓▿￬↧⇂⇃⇊⇟⇣☟⧨⧩ꜜ🔻🖗🖟🖡",
        "⬋⭩⭹⬃⇙",
        "⬅⇦◀⏪⇐↞<👈🖜◁◂◄⭠⭪⭰⭺⮄⮈⮘⮜˱˂˿⏮⫷⨞⍇⤟⤌⥆⟵⟻⥳⥶⥷⤂◃￩↜↢↤↼⇇⇚⇜⇠⇤↚⇍⇷☚⇺☜⇽⧏⬳⬴⬵⬶⬷⬸⬹⬺⬻⬼⬽⬾⬿⭀⭁⭂⭅⭉⭊⭋🖘🖚↽",
        "⬉⭦⭶⬁↸⇖⇱"]      # other arrows for up, up right, right, down right, down, down left, left, up left

XSEEN = {}

def xdir(way, turn=0):
    """(rows, cols) step for an arrow, a code such as U, DL, NE or West, or a step. turn = eighths of a turn clockwise."""
    if isinstance(way, str):
        if way not in XSEEN:
            key = way.replace(chr(65039), "").replace(chr(65038), "").strip()
            spot = next((i for i in range(8) if key == XARROWS[i] or key in XALT[i]), None) if len(key) == 1 else None
            XSEEN[way] = X8[XWORDS[key.upper()] if spot is None else spot]
        way = XSEEN[way]
    step = (int(way[0]), int(way[1]))
    return X8[(X8.index((int(np.sign(step[0])), int(np.sign(step[1])))) + turn) % 8] if turn else step

def xarrow(way, turn=0):
    """Standard arrow for a direction (any form xdir accepts, or a row/column difference), after turn eighths clockwise."""
    step = xdir(way)
    return XARROWS[(X8.index((int(np.sign(step[0])), int(np.sign(step[1])))) + turn) % 8]

"""X4, X8, XARROWS
def xdir(way, turn=0):
def xarrow(way, turn=0):"""
