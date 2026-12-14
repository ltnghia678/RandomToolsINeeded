"""Slide range parsing: '1-5, 8, 10', '7-' (7 to the end), '-3' (1..3), '' or 'all' = everything."""
import re


class RangeError(ValueError):
    pass


def parse_range(text: str, total: int) -> list[int]:
    """Return sorted unique 1-based slide numbers within 1..total."""
    t = (text or "").strip().lower()
    if t in ("", "all", "*"):
        return list(range(1, total + 1))
    out: set[int] = set()
    for part in re.split(r"[,;\s]+", t):
        if not part:
            continue
        m = re.fullmatch(r"(\d*)\s*[-–:]\s*(\d*)", part)
        if m and (m.group(1) or m.group(2)):
            a = int(m.group(1)) if m.group(1) else 1
            b = int(m.group(2)) if m.group(2) else total
            if a > b:
                raise RangeError(f"Bad range '{part}': start is after end")
            out.update(range(a, b + 1))
        elif part.isdigit():
            out.add(int(part))
        else:
            raise RangeError(f"Cannot read '{part}' in slide range '{text}'")
    res = sorted(n for n in out if 1 <= n <= total)
    if not res:
        raise RangeError(f"Slide range '{text}' selects no slides (deck has {total})")
    return res
