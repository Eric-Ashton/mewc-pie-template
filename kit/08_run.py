XBUDGET = 25
XBEGAN, XDEPTH = {}, [0]

def xrun(work):
    """Put @xrun on the line above a def. A game that fails or runs too long answers "ERR", and the other games still run.
    The first failure prints the lines that led to it, later ones print one line each. That line starts with a no-entry sign. Excel stops a cell after 30 seconds,
    so one game may use a quarter of what is left of the cell's XBUDGET seconds. Inside another @xrun function, errors pass up to it."""
    import functools, signal, sys, time, traceback   # in here, so a solve can name a variable time
    fails = []
    def bell(*_):
        raise TimeoutError("too slow")
    @functools.wraps(work)
    def safe(*given, **named):
        if XDEPTH[0]:
            return work(*given, **named)
        began = XBEGAN.setdefault(sys._getframe(1).f_code.co_filename, time.time())
        timed = hasattr(signal, "setitimer")
        XDEPTH[0] = 1
        try:
            if timed:
                signal.signal(signal.SIGALRM, bell)
                signal.setitimer(signal.ITIMER_REAL, max(.05, (XBUDGET - time.time() + began) / 4))
            return work(*given, **named)
        except XStop:           # a debug copy has printed enough
            raise
        except Exception as error:
            if timed:
                signal.setitimer(signal.ITIMER_REAL, 0)
            fails.append(error)
            shown = repr(given)
            shown = shown if len(shown) <= 80 else shown[:77] + "..."
            print(f"\u26D4 {work.__name__}{shown} failed: {type(error).__name__}: {str(error)[:300]}")
            if len(fails) == 1:
                print("\n".join(f"   {step.name}: {step.line}" for step in traceback.extract_tb(error.__traceback__) if step.name != "safe"))
            return "ERR"
        finally:
            if timed:
                signal.setitimer(signal.ITIMER_REAL, 0)
            XDEPTH[0] = 0
    return safe

"""def xrun(work):   @xrun above a def; a game that fails answers "ERR" and the rest still run"""
