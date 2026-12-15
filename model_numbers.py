"""Check numerical citations against the input to one model call."""

from decimal import Decimal, ROUND_HALF_UP
import re


# A hyphen between digits separates dates/ranges. Chinese units can touch either side.
NUMBER = re.compile(
    r"(?<!\d)(?:[+−－-][ \t]*)?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)"
    r"(?:[eE][+-]?\d{1,5})?[%％]?"
)
NORMALIZE = str.maketrans({"−": "-", "－": "-", ",": None, "%": None, "％": None, " ": None, "\t": None})


def validate_numbers(source, texts, identifiers=()):
    # Mask names on both sides so the suffix in e.g. gmv-trial-77 cannot justify “77 行”.
    keys = re.findall(r'"([^"\\]+)"\s*:', source)
    names = {name for name in (*identifiers, *keys) if isinstance(name, str) and re.search(r"\d", name)
             and re.search(r"[^\d.\s,%％+−－-]", name)}
    pattern = "|".join(map(re.escape, sorted(names, key=len, reverse=True)))
    mask = re.compile(pattern) if pattern else None

    def numbers(text):
        if mask:
            text = mask.sub(" ", text)
        text = re.sub(r"(?<![A-Za-z0-9_])[A-Za-z][A-Za-z0-9]*_[a-zA-Z0-9_]+", " ", text)
        for match in NUMBER.finditer(text):
            token = match.group()
            yield token, Decimal(token.translate(NORMALIZE))

    allowed = set()
    for _, value in numbers(source):
        allowed.add(value)
        allowed.add(value.to_integral_value(rounding=ROUND_HALF_UP))
    for text in texts:
        for token, value in numbers(text):
            if value not in allowed:
                raise ValueError(f"引用了输入中不存在的数值：{token}")
