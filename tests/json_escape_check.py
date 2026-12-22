#!/usr/bin/env python3
"""RULES CHECKS (NOT VBA execution): ports of the rules used in DecideUDF.bas to Python.
 1. JSON escaping round-trips through json.loads.
 2. Blank-test rule (IsBlankStr).
 3. Number / Boolean / Date to text expectations (ToText).
Nothing here runs VBA; it only confirms the stated rules are self-consistent."""
import datetime
import json

def esc(t):
    out = []
    b = t.encode("utf-16-le")  # iterate UTF-16 code units, as VBA does
    units = [int.from_bytes(b[i:i+2], "little") for i in range(0, len(b), 2)]
    for c in units:
        if c == 92: out.append("\\\\")
        elif c == 34: out.append('\\"')
        elif c == 10: out.append("\\n")
        elif c == 13: out.append("\\r")
        elif c == 9: out.append("\\t")
        elif c == 8: out.append("\\b")
        elif c == 12: out.append("\\f")
        elif c < 32 or c > 126: out.append("\\u%04X" % c)
        else: out.append(chr(c))
    return "".join(out)

def is_blank(t):
    """IsBlankStr: every UTF-16 unit <=32, 160, U+2028/2029, U+200B, U+FEFF."""
    b = t.encode("utf-16-le")
    units = [int.from_bytes(b[i:i+2], "little") for i in range(0, len(b), 2)]
    return all(c <= 32 or c in (160, 0x2028, 0x2029, 0x200B, 0xFEFF) for c in units)

def num_text(x):
    """Model of Trim$(Str$(v)): period decimal, no leading space, VBA drops leading 0 of 0.x."""
    s = repr(float(x)) if not isinstance(x, int) else str(x)
    if s.startswith("0."): s = s[1:]
    elif s.startswith("-0."): s = "-" + s[2:]
    return s

def date_text(d):
    if d.time() == datetime.time(0, 0, 0): return d.strftime("%Y-%m-%d")
    return d.strftime("%Y-%m-%d %H:%M:%S")

ok = True
def report(good, *a):
    global ok
    ok &= good
    print("PASS" if good else "FAIL", *a)

print("-- rules check 1: JSON escaping (not VBA execution)")
samples = ['plain text', 'quote " and backslash \\ end', 'line1\nline2\r\n\ttab\b\f\x01\x1f',
           'café \U0001F600 中文 \x7f', "it's $(x) `y` ; rm"]
for s in samples:
    e = esc(s)
    assert all(ord(ch) < 127 for ch in e), "non-ASCII leaked"
    report(json.loads('"%s"' % e) == s, repr(s), "->", e)

print("-- rules check 2: blank test (not VBA execution)")
for s, want in [("", True), ("   ", True), ("\t\r\n", True), (" ", True), ("  ", True),
                ("​﻿  ", True), ("a", False), (" a ", False), (" x", False),
                ("‌", False), ("0", False), ("　", False)]:
    report(is_blank(s) == want, repr(s), "blank =", is_blank(s))

print("-- rules check 3: number/boolean/date text (not VBA execution)")
for x, want in [(1, "1"), (-2, "-2"), (1.5, "1.5"), (0.5, ".5"), (-0.25, "-.25"), (1e20, "1e+20")]:
    t = num_text(x)
    report(t == want and "," not in t and float(("0" + t) if t.startswith(".") else t.replace(".", "0.", 1) if t.startswith("-.") else t) == x,
           repr(x), "->", t)
report(("TRUE" if True else "FALSE") == "TRUE" and ("TRUE" if False else "FALSE") == "FALSE", "Boolean -> TRUE/FALSE")
report(date_text(datetime.datetime(2026, 12, 4)) == "2026-12-04", "date, zero time -> yyyy-mm-dd")
report(date_text(datetime.datetime(2026, 12, 4, 9, 5, 7)) == "2026-12-04 09:05:07", "date+time -> yyyy-mm-dd hh:nn:ss")
raise SystemExit(0 if ok else 1)
