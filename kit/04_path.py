class XCosts(dict):
    """Least cost to every state reached, looked up by address text or tuple; route(goal) lists the states on the way there."""
    def key(self, key):
        return XAd(key) if isinstance(key, str) and re.fullmatch(r"\$?[A-Za-z]{1,3}\$?\d+", key) else key
    def __getitem__(self, key):
        return dict.__getitem__(self, self.key(key))
    def __contains__(self, key):
        return dict.__contains__(self, self.key(key))
    def get(self, key, default=None):
        return dict.get(self, self.key(key), default)
    def nearest(self, goals):
        """The cheapest to reach of several states, or None if none can be reached."""
        return min((self.key(goal) for goal in goals if goal in self), key=lambda goal: dict.__getitem__(self, goal), default=None)
    def route(self, goal):
        path = [self.key(goal)]
        if path[0] not in self:
            raise KeyError(f"{goal} cannot be reached")
        while path[-1] in self.prev:
            path.append(self.prev[path[-1]])
        return path[::-1]

def xpath(start, step):
    """Least cost from start (one state or a list of them) to every state it can reach.
    step(state) gives (next state, cost) pairs; a cost of None means no move. Costs cannot be negative."""
    starts = start if isinstance(start, (list, set)) else [start]
    far, prev, heap, count = {state: 0 for state in starts}, {}, [(0, i, state) for i, state in enumerate(starts)], len(starts)
    while heap:
        cost, _, here = heapq.heappop(heap)
        if cost > far[here]:
            continue
        for there, extra in step(here):
            if extra is not None and cost + extra < far.get(there, float("inf")):
                far[there], prev[there], count = cost + extra, here, count + 1
                heapq.heappush(heap, (cost + extra, count, there))
    far = XCosts(far)
    far.prev = prev
    return far

"""def xpath(start, step):   gives an XCosts, as XMap.costs does: reach[state], reach.get(state, default), reach.route(goal), reach.nearest(goals)"""
