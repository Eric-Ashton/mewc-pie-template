def _costs(self, start, goal=None, block=None, only=None, cost=None, diag=0, avoid=(), ways=None):
    """Least cost from start to every cell you can reach, as {address: cost}. goal: an address you may enter whatever it holds.
    block / only: values you cannot / can enter (text of characters, a list or set, or a test). avoid: addresses you cannot enter.
    diag: 0 for 4 directions, 1 for 8, -1 for 8 with diagonal steps costing 1.414. ways: your own directions, as a text of arrows or a list of codes.
    cost: None for 1 a step, "in" for the number in the cell entered, or cost(a, b, way) giving a number, or None for no entry."""
    avoid, goal = {XAd(spot) for spot in avoid}, goal and XAd(goal)
    ways = [xdir(way) for way in (xchars(ways) if isinstance(ways, str) else ways)] if ways is not None else X8 if diag else X4
    def step(here):
        for way in ways:
            there = here + way
            if there == goal or there in self and there not in avoid and not (block is not None and xhit(block, self[there])) and (only is None or xhit(only, self[there])):
                if cost == "in":
                    yield there, self[there] if isinstance(self[there], (int, float)) else 0 if there == goal else None
                else:
                    yield there, (1 if diag >= 0 else (way[0] ** 2 + way[1] ** 2) ** .5) if cost is None else cost(here, there, way)
    return xpath([XAd(spot) for spot in start] if isinstance(start, (list, set)) else XAd(start), step)

def _fill(self, spot, diag=0):
    """Every address joined to spot through cells holding the same value."""
    value = self[spot]
    return sorted(self.costs(spot, only=lambda other: other == value, diag=diag))

def _walk(self, spot, moves, block=None, only=None, wrap=False, stop=False):
    """Addresses visited following moves from spot, starting with spot. A move off the map or into a blocked cell is skipped (stop=True ends the walk there)."""
    path = [XAd(spot)]
    for way in xmoves(moves):
        there = self.go(path[-1], way, wrap=wrap)
        if there is None or block is not None and xhit(block, self[there]) or only is not None and not xhit(only, self[there]):
            if stop:
                break
            continue
        path.append(there)
    return path

def _groups(self, what=None, diag=0, same=True):
    """Connected regions as lists of addresses, biggest first. what picks the cells that count (default: every cell that is not blank); same=True joins only equal values."""
    cells, found = {spot: value for spot, value in self.cells() if what is None or xhit(what, value)}, []
    while cells:
        spot, value = next(iter(cells.items()))
        del cells[spot]
        group, todo = [spot], [spot]
        while todo:
            for there in todo.pop().near(1, diag):
                if there in cells and (not same or cells[there] == value):
                    del cells[there]
                    group.append(there)
                    todo.append(there)
        found.append(sorted(group))
    return sorted(found, key=lambda group: (-len(group), group))

XMap.costs, XMap.fill, XMap.walk, XMap.groups = _costs, _fill, _walk, _groups

"""XMap:   .costs(start, goal=None, block=None, only=None, cost=None, diag=0, avoid=(), ways=None), .fill(spot, diag=0)
   .walk(spot, moves, block=None, only=None, wrap=False, stop=False), .groups(what=None, diag=0, same=True)"""
