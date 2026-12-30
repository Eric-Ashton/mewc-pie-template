XPRINTS = 500

class XStop(Exception):
    """A debug copy has printed enough."""

def xdebug(space, whole=False):
    """For the cells that DebugPython writes: print = xdebug(globals()) at the top and print.restore() at the end.
    Until then the cell works on copies of your variables, so it can't change the answers of the cells below it.
    Its print shortens very long values, and it stops the cell after XPRINTS prints. A helper, which is any function
    not named l1, l2 ..., goes quiet after a fifth of that until the level function prints again. In the copy of a
    bonus (whole=True) the cell itself is the level and every function in it is a helper.
    print.t, print.v and print.f print a typed line, a line with its values and a for line, each behind its symbol."""
    import builtins, copy, sys, types
    if hasattr(space.get("print"), "restore"):      # left by a debug copy that Excel cut off
        space["print"].restore()
    cell, left, seen, kept = sys._getframe(1).f_code.co_filename, [XPRINTS, XPRINTS, 200 * XPRINTS], {}, dict(space)
    used = {}
    for name, value in kept.items():
        if name[0] != "_" and name not in ("In", "Out") and not isinstance(value, types.ModuleType):
            try:
                space[name] = copy.deepcopy(value, seen)
            except Exception:
                pass                                # an iterator, for one, has no copy
    def show(*given, up=1, **named):
        caller = sys._getframe(up).f_code
        if caller.co_filename == cell:
            name = caller.co_name
            helper = name[0] != "<" and (whole or not (name[0] == "l" and name[1:].isdigit()))
            left[2] -= 1
            left[0] -= not helper
            if left[0] < 0 or left[2] < 0:
                left[:] = [5, 5, 99]                # enough to print this error
                raise XStop(f"stopped after {XPRINTS} prints")
            if helper:
                used[name] = used.get(name, 0) + 1
                if left[1] <= 0 or used[name] > XPRINTS // 5:
                    if used[name] <= XPRINTS // 5 + 1:
                        builtins.print(f"... {name} prints more than fits here")
                    used[name] = XPRINTS
                    return
                left[1] -= 1
            else:
                used.clear()
        texts = [str(one) for one in given]
        builtins.print(*(text if len(text) < 2000 else text[:900] + " ... " + text[-900:] for text in texts), **named)
    def restore():
        for name in [name for name in space if name not in kept and name[0] != "_"]:
            del space[name]
        space.update(kept)
    show.restore = restore
    show.t = lambda text: show("\n\U0001F464: " + text, up=2)     # typed
    show.v = lambda text: show("\U0001F4BB: " + text, up=2)       # with values
    show.f = lambda text: show("\n\U0001F501: " + text, up=2)     # a turn of a for loop
    return show

"""def xdebug(space, whole=False):   used by the debug copies of Ctrl+Shift+Q; XPRINTS is how many prints they show"""
