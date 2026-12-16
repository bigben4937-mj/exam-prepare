# -*- coding: utf-8 -*-
"""Extract text from legacy binary .ppt by scanning text atom records."""
import sys

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

data = open(sys.argv[1], "rb").read()
n = len(data)
out, i = [], 0
while i < n - 8:
    if data[i + 1] == 0 and data[i + 2] == 0xA0 and data[i + 3] == 0x0F:
        ln = int.from_bytes(data[i + 4:i + 8], "little")
        if 0 < ln <= n - i - 8 and ln % 2 == 0 and ln < 200000 and data[i] in (0, 0x20, 0x22):
            txt = data[i + 8:i + 8 + ln].decode("utf-16-le", errors="ignore")
            if txt.strip():
                out.append(txt)
            i += 8 + ln
            continue
    if data[i + 1] == 0 and data[i + 2] == 0xA8 and data[i + 3] == 0x0F:
        ln = int.from_bytes(data[i + 4:i + 8], "little")
        if 0 < ln <= n - i - 8 and ln < 200000 and data[i] == 0x24:
            txt = data[i + 8:i + 8 + ln].decode("cp936", errors="ignore")
            if txt.strip():
                out.append(txt)
            i += 8 + ln
            continue
    i += 1

for t in out:
    t = t.replace("\r", "\n").replace("\x0b", "\n")
    for line in t.split("\n"):
        line = line.strip()
        if line:
            print(line)
