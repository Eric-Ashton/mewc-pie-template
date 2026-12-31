import contextlib
import io
import re
import signal
import sys
import textwrap
import unittest
from pathlib import Path

sys.path[:0] = [str(Path(__file__).parent), str(Path(__file__).parent.parent / "tools")]
import kit_check
from kit_loader import KIT, load_kit, run_cell


class KitCase(unittest.TestCase):
    def setUp(self):
        self.k = load_kit()

    def cell(self, code, name="cell"):
        heard = io.StringIO()
        with contextlib.redirect_stdout(heard):
            run_cell(self.k, code, name)
        return heard.getvalue()


class Files(unittest.TestCase):
    def test_every_file_fits_in_a_cell(self):
        for path in KIT.glob("*.py"):
            self.assertEqual(kit_check.problems(path)[1], [], path.name)


class Round(KitCase):
    def test_halves_go_away_from_zero(self):
        for value, want in [(2.5, 3), (-2.5, -3), (0.5, 1), (2.4, 2), (7, 7)]:
            self.assertEqual(self.k["xround"](value), want)

    def test_float_noise_is_removed_first(self):
        self.assertEqual(self.k["xround"](0.49999999999999994), 1)
        self.assertEqual(self.k["xround"](1.005, 2), 1.01)
        self.assertEqual(self.k["xround"](1.1 * 1.1 * 100 - 120.5), 1)

    def test_floor_and_ceiling_survive_noise(self):
        self.assertEqual(self.k["xround"](0.29 * 100, 0, "f"), 29)
        self.assertEqual(self.k["xround"](1.1 * 3 * 10, 0, "c"), 33)

    def test_everything_else_passes_through(self):
        for value in ["A7", None, "", True, False, float("inf")]:
            self.assertIs(self.k["xround"](value), value)
        self.assertNotEqual(self.k["xround"](float("nan")), 0)

    def test_an_address_comes_back_as_its_text(self):
        for made, want in [(self.k["XAd"]("B3"), "B3"), (self.k["XAd"](4, 27), "AA4"), (self.k["XRng"]("B4:C5"), "B4:C5")]:
            self.assertIs(type(self.k["xround"](made)), str)
            self.assertEqual(self.k["xround"](made), want)
        self.assertEqual(self.k["xround"]((3, 2)), (3, 2))      # a plain tuple is not an address


class Run(KitCase):
    LEVEL = "@xrun\ndef l1(laps):\n    return 100 / laps\n"

    def test_one_failing_game_keeps_the_rest(self):
        said = self.cell(self.LEVEL + "ans1 = [xround(l1(x)) for x in [4, 0, 5, 'a', 10]]")
        self.assertEqual(self.k["ans1"], [25, "ERR", 20, "ERR", 10])
        self.assertIn("\u26D4 l1(0,) failed: ZeroDivisionError", said)
        self.assertIn("\u26D4 l1('a',) failed: TypeError", said)

    def test_a_long_argument_is_cut_and_the_error_stays_whole(self):
        said = self.cell('@xrun\ndef l4(notes):\n    return mean(notes)\nans4 = [l4(x) for x in ["0123456789" * 75]]')
        self.assertEqual(self.k["ans4"], ["ERR"])
        line = said.split("\n")[0]
        self.assertTrue(line.startswith("\u26D4 l4('01234567890123"))
        self.assertTrue(line.endswith("... failed: NameError: name 'mean' is not defined"))
        self.assertEqual(len(line), len("\u26D4 l4") + 80 + len(" failed: NameError: name 'mean' is not defined"))

    def test_a_long_error_message_is_cut_at_300(self):
        said = self.cell('@xrun\ndef l5(n):\n    raise ValueError("x" * 1000)\nans5 = [l5(1)]')
        self.assertEqual(said.split("\n")[0], "\u26D4 l5(1,) failed: ValueError: " + "x" * 300)

    def test_an_inner_level_passes_its_error_up(self):
        said = self.cell(self.LEVEL + "@xrun\ndef l2(laps):\n    return l1(laps) + 1\nans2 = [l2(x) for x in [4, 0, 5]]")
        self.assertEqual(self.k["ans2"], [26, "ERR", 21])
        self.assertEqual(said.count("failed"), 1)

    def test_a_level_works_again_after_a_failure(self):
        self.cell(self.LEVEL + "l1(0)")
        self.cell("answer = l1(4)", "bonus")
        self.assertEqual(self.k["answer"], 25)

    def test_a_solve_may_reuse_module_names(self):
        self.cell("time = signal = sys = traceback = functools = 5\n" + self.LEVEL + "ans1 = [l1(x) for x in [4, 0]]")
        self.assertEqual(self.k["ans1"], [25, "ERR"])

    @unittest.skipUnless(hasattr(signal, "setitimer"), "Windows has no interval timer; Excel's Linux has")
    def test_endless_games_are_cut_off_and_the_rest_still_run(self):
        self.k["XBUDGET"] = 1
        self.cell("@xrun\ndef l3(x):\n    while x < 3: pass\n    return x\nans3 = [l3(x) for x in [1, 5, 2, 6, 0, 7]]")
        self.assertEqual(self.k["ans3"], ["ERR", 5, "ERR", 6, "ERR", 7])


class Directions(KitCase):
    def test_every_other_arrow_gives_its_direction(self):
        k = self.k
        for spot, symbols in enumerate(k["XALT"]):
            for symbol in symbols:
                self.assertEqual(k["xdir"](symbol), k["X8"][spot], symbol)
                self.assertEqual(k["xarrow"](symbol), k["XARROWS"][spot], symbol)
        every = "".join(k["XALT"]) + k["XARROWS"]
        self.assertEqual(len(every), len(set(every)))

    def test_arrows_with_names_that_give_the_direction_agree(self):
        import unicodedata
        words = {"UPWARDS": 0, "UP-POINTING": 0, "RIGHTWARDS": 2, "RIGHT-POINTING": 2, "DOWNWARDS": 4, "DOWN-POINTING": 4,
                 "LEFTWARDS": 6, "LEFT-POINTING": 6, "NORTH EAST": 1, "SOUTH EAST": 3, "SOUTH WEST": 5, "NORTH WEST": 7}
        checked = 0
        for spot, symbols in enumerate(self.k["XALT"]):
            for symbol in symbols:
                found = sorted((unicodedata.name(symbol).find(word), way) for word, way in words.items() if word in unicodedata.name(symbol))
                if found and symbol != "\u27a5":       # that one curves down, then points right
                    self.assertEqual(found[0][1], spot, unicodedata.name(symbol))
                    checked += 1
        self.assertGreater(checked, 200)

    def test_arrows_with_no_single_direction_are_not_arrows(self):
        for symbol in "\u2194\u2195\u21bb\u21ba\u2921\u2922\u21c4\u21c5\u27c0":
            with self.assertRaises(KeyError):
                self.k["xdir"](symbol)

    def test_an_emoji_in_its_text_form_still_counts(self):
        self.assertEqual(self.k["xdir"]("\u261d\ufe0e"), (-1, 0))
        self.assertEqual(self.k["xdir"]("\u261d\ufe0f"), (-1, 0))
        self.assertEqual(self.k["xmoves"]("\u261d\ufe0e\u21bd"), [(-1, 0), (0, -1)])


class Tables(KitCase):
    def test_a_piece_of_a_table_is_its_own_table(self):
        pd = self.k["pd"]
        table = pd.DataFrame({"a": [1, 2, 3], "b": [4, 5, 6]})
        piece = table.iloc[1:]
        piece.iloc[0, 1] = 0
        column = table["a"]
        column[0] = 99
        self.assertEqual(table.values.tolist(), [[1, 4], [2, 5], [3, 6]])

    def test_a_map_can_still_be_written_to(self):
        pd = self.k["pd"]
        table = pd.DataFrame([["a", "b"], ["c", "d"]])
        board = self.k["XMap"](table)
        board["A1"] = "#"
        grid = table.values.copy()
        grid[0, 0] = "#"
        self.assertEqual(table.iat[0, 0], "a")


class Addresses(KitCase):
    def test_address_is_text_and_tuple(self):
        ad = self.k["XAd"]("AA54")
        self.assertEqual((ad, ad.row, ad.col, str(ad)), ("AA54", 54, 27, "AA54"))
        self.assertEqual(str(ad.go("↗", 2)), "AC52")
        self.assertEqual(self.k["xcol"](27), "AA")

    def test_distance(self):
        for diag, want in [(1, 4), (0, 7), (-1, 5)]:
            self.assertEqual(self.k["xdist"]("A1", "D5", diag), want)

    def test_range(self):
        rng = self.k["XRng"]("C5:B4")
        self.assertEqual((str(rng), rng.shape, "B5" in rng, "D5" in rng), ("B4:C5", (2, 2), True, False))

    def test_one_address_is_a_range_of_one_cell(self):
        XRng, XAd = self.k["XRng"], self.k["XAd"]
        for one in ("C3", XAd("C3"), (3, 3), [3, 3]):
            self.assertEqual((str(XRng(one)), XRng(one).cells()), ("C3:C3", ["C3"]))
        for corners in (("B4", "C5"), ((4, 2), (5, 3)), (XAd("C5"), XAd("B4")), (4, 2, 5, 3)):
            self.assertEqual(str(XRng(*corners)), "B4:C5")      # two corners and four numbers are as before


class Maps(KitCase):
    def setUp(self):
        super().setUp()
        self.m = self.k["XMap"]([["S", None, "#"], ["#", None, "#"], [None, None, "E"]], "C3")

    def test_lookup_uses_sheet_addresses(self):
        self.assertEqual((self.m["C3"], self.m["E5"], self.m["A1"], str(self.m.rng)), ("S", "E", None, "C3:E5"))
        self.assertEqual(self.m.find("E"), ["E5"])

    def test_counts_lists_the_values_most_common_first(self):
        self.assertEqual(self.m.counts(), [("#", 3), ("S", 1), ("E", 1)])
        mixed = self.k["XMap"]([[1, "1", None], [1, "", 2.5]], "A1")
        self.assertEqual(mixed.counts(), [(1, 2), ("1", 1), (2.5, 1)])      # the number 1 and the text "1" stay apart
        self.assertEqual(self.k["xcounts"]({"one": self.m, "two": self.m})[0], ("#", 6))
        self.assertEqual(self.k["xcounts"](["a", "b"], ["a"], "a"), [("a", 3), ("b", 1)])
        self.assertEqual(self.k["xflat"]({"k": [1, None]}, {"m": mixed["A1:A1"]}), [1, 1])

    def test_table_has_one_row_per_cell(self):
        fills = self.k["XMap"]([["red", None, None], [None, None, None], [None, "blue", "red"]], "C3")
        table = self.m.table(colour=fills)
        self.assertEqual(list(table.columns), ["ad", "row", "col", "value", "colour"])
        self.assertEqual(table["ad"].tolist(), ["C3", "E3", "C4", "E4", "E5"])
        self.assertEqual(table[["row", "col"]].values.tolist(), [[3, 3], [3, 5], [4, 3], [4, 5], [5, 5]])
        self.assertEqual(table["value"].tolist(), ["S", "#", "#", "#", "E"])
        self.assertEqual(table["colour"].fillna("-").tolist(), ["red", "-", "-", "-", "red"])
        self.assertTrue(table.equals(self.m.table(colour=fills.a)))      # a layer may be plain values of the same size

    def test_table_keeps_blanks_only_when_asked(self):
        numbers = self.k["XMap"]([[1, None, 3], ["", 5, 6]], "B2")
        self.assertEqual(numbers.table()["value"].tolist(), [1, 3, 5, 6])
        self.assertEqual(numbers.table()["value"].dtype.kind, "i")      # whole numbers stay whole
        self.assertEqual(numbers.table(blanks=True)["ad"].tolist(), ["B2", "C2", "D2", "B3", "C3", "D3"])
        self.assertEqual(self.m.cells(), [(self.k["XAd"](ad), value) for ad, value in zip(self.m.table()["ad"], self.m.table()["value"])])

    def test_route_goes_round_walls(self):
        costs = self.m.costs("C3", block="#")
        self.assertEqual(costs["E5"], 4)
        self.assertEqual([str(ad) for ad in costs.route("E5")], ["C3", "D3", "D4", "D5", "E5"])

    def test_fill_walk_and_groups(self):
        grid = self.k["xgrid"]("a,a,b;b,a,b;b,b,b")
        self.assertEqual(grid.fill("A1"), ["A1", "B1", "B2"])
        self.assertEqual([len(group) for group in grid.groups()], [6, 3])
        self.assertEqual([str(ad) for ad in grid.walk("A1", "→2 ↓")], ["A1", "B1", "C1", "C2"])

    def test_turn_and_mirror(self):
        grid = self.k["xgrid"]("1,2;3,4")
        self.assertEqual(grid.rot().a.tolist(), [[3, 1], [4, 2]])
        self.assertEqual(grid.flip("|").a.tolist(), [[2, 1], [4, 3]])


class Text(KitCase):
    def test_numbers_numerals_and_emoji(self):
        self.assertEqual(self.k["xnums"]("25.5km in -3 to 3-1"), [25.5, -3, 3, 1])
        self.assertEqual((self.k["xroman"](1994), self.k["xroman"]("MCMXCIV")), ("MCMXCIV", 1994))
        self.assertEqual(self.k["xchars"]("a👍🏽b"), ["a", "👍🏽", "b"])

    def test_die_faces(self):
        self.assertEqual([self.k["xdie"](face) for face in "⚀⚁⚂⚃⚄⚅"], [1, 2, 3, 4, 5, 6])
        self.assertEqual("".join(self.k["xdie"](number) for number in range(1, 7)), "⚀⚁⚂⚃⚄⚅")
        self.assertEqual(self.k["xdie"](" ⚃"), 4)
        self.assertEqual(self.k["xdie"]("⚃\ufe0f"), 4)
        for wrong in ["A", "⚀⚁", "", 0, 7, 2.5, None, True]:
            with self.assertRaises(ValueError):
                self.k["xdie"](wrong)

    def test_approximate_match(self):
        self.assertEqual(self.k["xapprox"](25, {10: "low", 20: "mid", 30: "high"}), "mid")
        self.assertIsNone(self.k["xapprox"](5, [10, 20]))


class Debug(unittest.TestCase):
    def setUp(self):
        self.space = load_kit()

    def debug(self, body, whole=False):
        shown = io.StringIO()
        with contextlib.redirect_stdout(shown):
            run_cell(self.space, f"import traceback\nprint = xdebug(globals(){', True' * whole})\ntry:\n" + textwrap.indent(body, "    ")
                     + "\nexcept Exception:\n    print(traceback.format_exc())\nfinally:\n    print.restore()\n", "debug copy")
        return shown.getvalue()

    def test_every_variable_is_put_back(self):
        run_cell(self.space, "team = pd.DataFrame({'xp': [1, 2]})\nstock = {'a': [1]}\nland = XMap([[1, 2], [3, 4]], 'B2')")
        shown = self.debug("team['xp'] += 5\nstock['a'].append(2)\nland['B2'] = 9\nnew = 1\nprint(team['xp'].tolist(), stock, land['B2'])")
        self.assertEqual(shown.strip(), "[6, 7] {'a': [1, 2]} 9")
        self.assertEqual((self.space["team"]["xp"].tolist(), self.space["stock"], self.space["land"]["B2"]), ([1, 2], {"a": [1]}, 1))
        self.assertNotIn("new", self.space)
        self.assertNotIn("print", self.space)

    def test_a_busy_helper_goes_quiet_and_the_level_still_prints(self):
        helper = "def far(n):\n    print('in far', n)\n    return n\n"
        shown = self.debug(helper + "ready = [far(n) for n in range(3000)]\ndef l4(n):\n    print('in l4')\n    far(n)\n    print('last')\n    return n\nprint(l4(7))")
        lines = shown.strip().split("\n")
        self.assertEqual(lines[99:], ["in far 99", "... far prints more than fits here", "in l4", "in far 7", "last", "7"])

    def test_in_a_bonus_a_level_function_is_a_helper_too(self):
        body = ("seen = []\ndef l5(n):\n    print('in l5', n)\n    seen.append(n)\n    return n\n"
                "ans5 = [l5(n) for n in range(3000)]\nprint('games done')\nbonus_answer = len(seen)\nprint(f'Bonus 3 Answer: {bonus_answer}')")
        lines = self.debug(body, whole=True).strip().split("\n")
        self.assertEqual(lines[99:], ["in l5 99", "... l5 prints more than fits here", "games done", "Bonus 3 Answer: 3000"])
        self.assertIn("XStop", self.debug(body))                # as a level cell, l5 is the level and uses up the prints
        self.assertNotIn("bonus_answer", self.space)

    def test_the_three_helpers_put_a_symbol_in_front(self):
        shown = self.debug("def l1(n):\n    for i in range(1):\n        print.f('for i in range(1)')\n        print.v(f'for {i} in range(1)')\n"
                           "    n = n + 1\n    print.t('n = n + 1')\n    print.v(f'{n} = n + 1')\n    return n\nprint(l1(7))")
        self.assertEqual(shown, "\n\U0001F501: for i in range(1)\n\U0001F4BB: for 0 in range(1)\n\n\U0001F464: n = n + 1\n\U0001F4BB: 8 = n + 1\n8\n")

    def test_the_helpers_count_as_prints_of_the_function_they_stand_in(self):
        shown = self.debug("def l1(a):\n    while True:\n        print.v('x')\nprint(l1(7))")
        self.assertEqual(shown.count("\U0001F4BB: x\n"), 500)
        self.assertIn("stopped after 500 prints", shown)
        helper = "def far(n):\n    print.t('in far')\n    return n\n"
        lines = self.debug(helper + "ready = [far(n) for n in range(3000)]\nprint('done')").strip().split("\n")
        self.assertEqual(lines[-3:], ["\U0001F464: in far", "... far prints more than fits here", "done"])
        self.assertEqual(len([line for line in lines if line.endswith("in far")]), 100)

    def test_an_endless_helper_is_stopped(self):
        self.assertIn("XStop", self.debug("def far():\n    while True:\n        print('x')\nfar()"))

    def test_endless_prints_stop_also_inside_xrun(self):
        shown = self.debug("@xrun\ndef l1(a):\n    while True:\n        print(a)\nprint(l1(7))")
        self.assertEqual(shown.count("7\n"), 500)
        self.assertIn("stopped after 500 prints", shown)

    def test_a_copy_that_excel_cut_off_is_cleaned_up_by_the_next(self):
        run_cell(self.space, "stock = [1]\nprint = xdebug(globals())\nstock.append(2)", "cut off")
        self.assertEqual(self.debug("print(stock)").strip(), "[1]")
        self.assertEqual(self.space["stock"], [1])


class SetupNames(unittest.TestCase):
    def test_setup_never_names_an_argument_after_a_kit_name(self):
        vba = (KIT.parent / "vba" / "level_cells.bas").read_text(encoding="utf-8")
        block = vba.split("Private Const NOT_NAMES")[1].split("Private Const")[0]
        reserved = set("".join(re.findall(r'"([^"]*)"', block)).strip("|").split("|"))
        self.assertEqual({n.lower() for n in load_kit() if n[0] in "xX"} - reserved, set())


if __name__ == "__main__":
    unittest.main()
