"""Join hard-wrapped Markdown so each paragraph / list item / blockquote item is one line.

Usage: python tools/unwrap_md.py [--dry] file.md [more.md ...]

Leaves alone: fenced code blocks (incl. mermaid), tables, headings, horizontal rules,
blank lines. A line is joined onto the previous one only when it is plain continuation
text (not a new list item, heading, table row, fence, or blank line).
"""
import re
import sys
from pathlib import Path

LIST_ITEM = re.compile(r"^\s*([-*+]|\d+[.)]|\d+[a-z][.)]?)\s+")  # "- x", "1. x", "18b. x"
BLOCK_START = re.compile(r"^\s*(#{1,6}\s|\||```|~~~|---\s*$|\*\*\*\s*$|<)")


def is_new_block(text: str) -> bool:
    """True if this (blockquote-stripped) line starts its own block."""
    return not text.strip() or bool(LIST_ITEM.match(text)) or bool(BLOCK_START.match(text))


def split_quote(line: str):
    """Split '> > text' into ('> > ', 'text'); non-quoted lines get prefix ''."""
    m = re.match(r"^((?:\s*>\s?)*)(.*)$", line)
    return m.group(1), m.group(2)


def unwrap(src: str) -> str:
    out: list[str] = []
    in_fence = False
    prev_joinable = False  # can the next continuation line be appended to out[-1]?
    prev_prefix = ""
    for line in src.split("\n"):
        prefix, text = split_quote(line)
        if text.lstrip().startswith(("```", "~~~")):
            in_fence = not in_fence
            out.append(line)
            prev_joinable = False
            continue
        if in_fence:
            out.append(line)
            continue
        if prev_joinable and prefix.strip() == prev_prefix.strip() and not is_new_block(text):
            # Continuation: append to the previous line with a single space.
            out[-1] = out[-1].rstrip() + " " + text.strip()
            continue
        out.append(line)
        stripped = text.strip()
        # Headings, tables, rules and blank lines don't take continuations.
        prev_joinable = bool(stripped) and not BLOCK_START.match(text)
        prev_prefix = prefix
    return "\n".join(out)


def main():
    args = sys.argv[1:]
    dry = "--dry" in args
    files = [a for a in args if a != "--dry"]
    for f in files:
        p = Path(f)
        before = p.read_text(encoding="utf8")
        after = unwrap(before)
        n = before.count("\n") - after.count("\n")
        print(f"{n:5d} lines joined  {f}")
        if not dry and after != before:
            p.write_text(after, encoding="utf8", newline="")  # keep LF endings


if __name__ == "__main__":
    main()
