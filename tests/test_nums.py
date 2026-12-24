"""The number words the _nums sheet is checked against."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tools"))
import nums_reference as nums  # noqa: E402


class Numbers(unittest.TestCase):
    def test_american(self):
        for n, words in {1: "one", 13: "thirteen", 20: "twenty", 21: "twenty-one", 40: "forty", 100: "one hundred",
                         101: "one hundred one", 115: "one hundred fifteen", 999: "nine hundred ninety-nine", 1000: "one thousand",
                         1001: "one thousand one", 1234: "one thousand two hundred thirty-four", 2020: "two thousand twenty",
                         9900: "nine thousand nine hundred", 10000: "ten thousand"}.items():
            self.assertEqual(nums.cardinal(n), words)

    def test_british(self):
        for n, words in {21: "twenty-one", 100: "one hundred", 101: "one hundred and one", 342: "three hundred and forty-two",
                         1000: "one thousand", 1001: "one thousand and one", 1100: "one thousand one hundred",
                         1234: "one thousand two hundred and thirty-four", 2020: "two thousand and twenty", 10000: "ten thousand"}.items():
            self.assertEqual(nums.cardinal(n, True), words)

    def test_ordinal(self):
        for n, words in {1: "first", 2: "second", 3: "third", 4: "fourth", 5: "fifth", 8: "eighth", 9: "ninth", 12: "twelfth",
                         20: "twentieth", 21: "twenty-first", 40: "fortieth", 100: "one hundredth", 101: "one hundred first",
                         112: "one hundred twelfth", 1000: "one thousandth", 2023: "two thousand twenty-third",
                         10000: "ten thousandth"}.items():
            self.assertEqual(nums.ordinal(n), words)

    def test_primes(self):
        marks = [nums.prime_mark(n) for n in range(1, 13)]
        self.assertEqual(marks, [None, "P", "P", "C", "P", "C", "P", "C", "C", "C", "P", "C"])
        self.assertEqual(sum(nums.prime_mark(n) == "P" for n in range(1, 10001)), 1229)
        self.assertEqual((nums.prime_mark(9973), nums.prime_mark(9999)), ("P", "C"))

    def test_the_sheet(self):
        rows = nums.rows()
        self.assertEqual(len(rows), 10001)
        self.assertEqual(rows[0], ("n", "american", "british", "ordinal", "prime"))
        self.assertEqual(rows[1], (1, "one", "one", "first", None))
        self.assertEqual(rows[101], (101, "one hundred one", "one hundred and one", "one hundred first", "P"))


if __name__ == "__main__":
    unittest.main()
