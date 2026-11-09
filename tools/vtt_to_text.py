"""
Condense a Teams .vtt transcript into speaker turns: "[HH:MM:SS] Speaker: text".
Consecutive cues from the same speaker are merged so the text reads like a conversation.

Usage: python tools/vtt_to_text.py <in.vtt> <out.md>
"""
import re
import sys
from pathlib import Path

CUE_TIME = re.compile(r"^(\d{2}:\d{2}:\d{2})\.\d{3} --> ")
VOICE = re.compile(r"<v ([^>]+)>(.*?)(?:</v>)?$", re.S)


def main(src: str, dst: str) -> None:
    blocks = Path(src).read_text(encoding="utf-8").split("\n\n")
    turns: list[list[str]] = []  # [time, speaker, text]
    for b in blocks:
        lines = [l for l in b.strip().splitlines() if l.strip()]
        # A cue is: optional id line, a timing line, then the payload
        for i, l in enumerate(lines):
            m = CUE_TIME.match(l)
            if m:
                payload = " ".join(lines[i + 1:])
                v = VOICE.search(payload)
                if not v:
                    break
                spk, text = v.group(1).strip(), v.group(2).replace("</v>", "").strip()
                if turns and turns[-1][1] == spk:
                    turns[-1][2] += " " + text  # merge with previous turn
                else:
                    turns.append([m.group(1), spk, text])
                break
    out = [f"[{t}] **{s}:** {x}" for t, s, x in turns]
    Path(dst).write_text("\n\n".join(out) + "\n", encoding="utf-8")
    print(f"{src}: {len(turns)} turns -> {dst}")


if __name__ == "__main__":
    main(*sys.argv[1:3])
