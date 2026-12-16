# -*- coding: utf-8 -*-
"""Extract all text from a .pptx using only the standard library."""
import re, sys, zipfile
import xml.etree.ElementTree as ET

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}

def slide_num(name):
    m = re.search(r"slide(\d+)\.xml$", name)
    return int(m.group(1)) if m else 0

def texts_of(xml_bytes):
    root = ET.fromstring(xml_bytes)
    out = []
    for p in root.iter("{%s}p" % NS["a"]):
        runs = [t.text or "" for t in p.iter("{%s}t" % NS["a"])]
        line = "".join(runs).strip()
        if line:
            out.append(line)
    return out

def main(path):
    z = zipfile.ZipFile(path)
    names = z.namelist()
    slides = sorted([n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)], key=slide_num)
    notes = {slide_num(n): n for n in names if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n)}
    print("TOTAL_SLIDES=%d" % len(slides))
    for s in slides:
        i = slide_num(s)
        print("\n===== SLIDE %d =====" % i)
        for line in texts_of(z.read(s)):
            print(line)
        if i in notes:
            nt = texts_of(z.read(notes[i]))
            # notes usually echo slide number placeholder; keep meaningful lines
            nt = [t for t in nt if not re.fullmatch(r"\d+", t)]
            if nt:
                print("--- NOTES ---")
                for t in nt:
                    print(t)

if __name__ == "__main__":
    main(sys.argv[1])
