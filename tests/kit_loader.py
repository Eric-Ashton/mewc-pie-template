"""Run the kit the way Excel does: every file in name order, in one shared namespace."""
from pathlib import Path

import numpy as np
import pandas as pd

KIT = Path(__file__).resolve().parent.parent / "kit"


def load_kit():
    space = {"np": np, "pd": pd}
    for path in sorted(KIT.glob("*.py")):
        exec(compile(path.read_text(encoding="utf-8"), str(path), "exec"), space)
    return space


def run_cell(space, code, name="cell"):
    """Run one cell's code; each name counts as its own Excel cell."""
    exec(compile(code, name, "exec"), space)
