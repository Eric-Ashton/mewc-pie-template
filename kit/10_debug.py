XPRINTS = 500

class XStop(Exception):
    """A debug copy has printed enough."""

def xdebug(space):
    """For the cells that DebugPython writes: print = xdebug(globals()) at the top and print.restore() at the end.
    Until then the cell works on copies of your variables, so it can't change the answers of the cells below it.
    Its print shortens very long values, and it stops the cell after XPRINTS prints."""
    import builtins, copy, sys, types
    if hasattr(space.get("print"), "restore"):      # left by a debug copy that Excel cut off
        space["print"].restore()
    cell, left, seen, kept = sys._getframe(1).f_code.co_filename, [XPRINTS], {}, dict(space)
    for name, value in kept.items():
        if name[0] != "_" and name not in ("In", "Out") and not isinstance(value, types.ModuleType):
            try:
                space[name] = copy.deepcopy(value, seen)
            except Exception:
                pass                                # an iterator, for one, has no copy
    def show(*given, **named):
        if sys._getframe(1).f_code.co_filename == cell:
            left[0] -= 1
            if left[0] < 0:
                left[0] = 5                         # enough to print this error
                raise XStop(f"stopped after {XPRINTS} prints")
        texts = [str(one) for one in given]
        builtins.print(*(text if len(text) < 2000 else text[:900] + " ... " + text[-900:] for text in texts), **named)
    def restore():
        for name in [name for name in space if name not in kept and name[0] != "_"]:
            del space[name]
        space.update(kept)
    show.restore = restore
    return show

"""def xdebug(space):   used by the debug copies of Ctrl+Shift+Q; XPRINTS is how many prints they show"""
