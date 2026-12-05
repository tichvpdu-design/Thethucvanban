#!/usr/bin/env python3
"""Chuyen ma VBA (UTF-8, co tieng Viet) sang file .bas chi gom ky tu ASCII.
Moi chuoi co ky tu ngoai ASCII -> U("...") voi ma `XXXX; kiem tra cau truc khoi lenh."""
import re, sys, pathlib

SRC = pathlib.Path(__file__).parent / "vba"
OUT = pathlib.Path(sys.argv[1])


def esc(s):
    out = []
    for ch in s:
        o = ord(ch)
        if o < 128:
            assert ch != "`", "khong dung dau ` trong chuoi"
            out.append(ch)
        else:
            assert o < 0x8000, f"ky tu {ch!r} ngoai pham vi"
            out.append("`%04X" % o)
    return "".join(out)


def convert_line(line, fname, no):
    res, i, n = [], 0, len(line)
    while i < n:
        c = line[i]
        if c == '"':
            j = i + 1
            while True:
                if j >= n:
                    raise SystemExit(f"{fname}:{no}: chuoi khong dong")
                if line[j] == '"':
                    if j + 1 < n and line[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            lit = line[i + 1:j]
            if any(ord(ch) > 127 for ch in lit):
                res.append('U("' + esc(lit) + '")')
            else:
                res.append('"' + lit + '"')
            i = j + 1
        elif c == "'":
            rest = line[i:]
            if any(ord(ch) > 127 for ch in rest):
                raise SystemExit(f"{fname}:{no}: chu thich co dau tieng Viet")
            res.append(rest)
            break
        else:
            if ord(c) > 127:
                raise SystemExit(f"{fname}:{no}: ky tu ngoai ASCII ngoai chuoi: {c!r}")
            res.append(c)
            i += 1
    out = "".join(res)
    if 'U("' in out and re.match(r"\s*(Public |Private )?Const\b", out):
        raise SystemExit(f"{fname}:{no}: Const khong duoc chua tieng Viet")
    if 'U("' in out and "Optional" in out and "=" in out.split("Optional", 1)[1]:
        raise SystemExit(f"{fname}:{no}: gia tri mac dinh Optional khong duoc chua tieng Viet")
    return out


def strip_strings_comments(line):
    s = re.sub(r'"([^"]|"")*"', '""', line)
    k = s.find("'")
    return s[:k] if k >= 0 else s


def check_blocks(lines, fname):
    # ghep dong noi tiep " _"
    logical, buf, start = [], "", 0
    for no, raw in enumerate(lines, 1):
        code = strip_strings_comments(raw).rstrip()
        if not buf:
            start = no
        if code.endswith(" _"):
            buf += code[:-2] + " "
            continue
        buf += code
        logical.append((start, buf))
        buf = ""
    stack = []
    for no, l in logical:
        for stmt in [x.strip() for x in l.split(":") if x.strip()] if not re.search(r"\bThen\b", l) else [l.strip()]:
            s = stmt
            low = s.lower()
            # mo khoi
            if re.match(r"^(public |private )?(sub|function|property (get|let|set)) ", low):
                stack.append(("proc", no))
            elif re.match(r"^end (sub|function|property)\b", low):
                if not stack or stack[-1][0] != "proc":
                    raise SystemExit(f"{fname}:{no}: End Sub/Function sai, ngan xep {stack[-3:]}")
                stack.pop()
            elif re.match(r"^(if|elseif) .*\bthen$", low) or re.match(r"^if .*\bthen\s*$", low):
                if low.startswith("if"):
                    stack.append(("if", no))
            elif re.match(r"^if\b", low):
                pass  # if 1 dong
            elif low == "end if":
                if not stack or stack[-1][0] != "if":
                    raise SystemExit(f"{fname}:{no}: End If thua, ngan xep {stack[-3:]}")
                stack.pop()
            elif re.match(r"^for\b", low):
                stack.append(("for", no))
            elif re.match(r"^next\b", low):
                if not stack or stack[-1][0] != "for":
                    raise SystemExit(f"{fname}:{no}: Next thua, ngan xep {stack[-3:]}")
                stack.pop()
            elif re.match(r"^do\b", low):
                stack.append(("do", no))
            elif re.match(r"^loop\b", low):
                if not stack or stack[-1][0] != "do":
                    raise SystemExit(f"{fname}:{no}: Loop thua, ngan xep {stack[-3:]}")
                stack.pop()
            elif re.match(r"^with\b", low):
                stack.append(("with", no))
            elif low == "end with":
                if not stack or stack[-1][0] != "with":
                    raise SystemExit(f"{fname}:{no}: End With thua, ngan xep {stack[-3:]}")
                stack.pop()
            elif re.match(r"^select case\b", low):
                stack.append(("select", no))
            elif low == "end select":
                if not stack or stack[-1][0] != "select":
                    raise SystemExit(f"{fname}:{no}: End Select thua, ngan xep {stack[-3:]}")
                stack.pop()
    if stack:
        raise SystemExit(f"{fname}: khoi chua dong: {stack}")


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    procs = {}
    for f in sorted(SRC.glob("*.bas")):
        lines = f.read_text(encoding="utf-8").splitlines()
        check_blocks(lines, f.name)
        conv = [convert_line(l, f.name, i) for i, l in enumerate(lines, 1)]
        for i, l in enumerate(conv, 1):
            if len(l) > 1000:
                raise SystemExit(f"{f.name}:{i}: dong qua dai ({len(l)})")
        conts = 0
        for i, l in enumerate(conv, 1):
            conts = conts + 1 if l.rstrip().endswith(" _") else 0
            if conts > 20:
                raise SystemExit(f"{f.name}:{i}: qua nhieu dong noi tiep")
        for l in lines:
            m = re.match(r"\s*(Public |Private )?(Sub|Function) (\w+)", l)
            if m:
                name = m.group(3)
                if name in procs and not (m.group(1) or "").startswith("Private"):
                    raise SystemExit(f"Trung ten thu tuc {name}")
                procs.setdefault(name, f.name)
        data = "\r\n".join(conv) + "\r\n"
        data.encode("ascii")
        (OUT / f.name).write_bytes(data.encode("ascii"))
        print("OK", f.name, len(conv), "dong")


if __name__ == "__main__":
    main()
