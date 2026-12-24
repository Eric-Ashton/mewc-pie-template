"""What the hidden _nums sheet must hold: number words and primes for 1 to 10,000.

This is written apart from vba/number_sheet.bas, which fills the sheet, so that
tools/check_template.py can compare the two.
"""
ONES = ("zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen "
        "seventeen eighteen nineteen").split()
TENS = "- - twenty thirty forty fifty sixty seventy eighty ninety".split()
ODD = {"one": "first", "two": "second", "three": "third", "five": "fifth", "eight": "eighth", "nine": "ninth", "twelve": "twelfth"}
HEADINGS = ("n", "american", "british", "ordinal", "prime")
COUNT = 10000


def cardinal(n, british=False):
    """1234 is "one thousand two hundred thirty-four", or British "one thousand two hundred and thirty-four"."""
    parts = []
    thousands, hundreds, rest = n // 1000, n // 100 % 10, n % 100
    if thousands:
        parts += [cardinal(thousands, british), "thousand"]
    if hundreds:
        parts += [ONES[hundreds], "hundred"]
    if rest:
        if british and parts:
            parts.append("and")
        parts.append(ONES[rest] if rest < 20 else TENS[rest // 10] + ("-" + ONES[rest % 10] if rest % 10 else ""))
    return " ".join(parts)


def ordinal(n):
    """21 is "twenty-first"."""
    words = cardinal(n)
    cut = max(words.rfind(" "), words.rfind("-")) + 1
    last = words[cut:]
    return words[:cut] + (ODD.get(last) or (last[:-1] + "ieth" if last.endswith("y") else last + "th"))


def prime_mark(n):
    if n < 2:
        return None
    return "P" if all(n % k for k in range(2, int(n ** .5) + 1)) else "C"


def rows():
    """Every row of the sheet, headings first."""
    return [HEADINGS] + [(n, cardinal(n), cardinal(n, True), ordinal(n), prime_mark(n)) for n in range(1, COUNT + 1)]
