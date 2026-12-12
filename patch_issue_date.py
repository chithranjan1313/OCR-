"""Patch the Passport Issue Date compact-date handler (definitive)."""
from pathlib import Path

path = Path("excel_driven_ocr.py")
content = path.read_text(encoding="utf-8")

handler_start = '    if field_name == "Passport Issue Date":'
handler_end_marker = '\n    if field_name == "Passport Expiry Date":'

idx_s = content.find(handler_start)
idx_e = content.find(handler_end_marker, idx_s)
assert idx_s != -1 and idx_e != -1

# Logic for "29/1012022":
#   rest = "1012022"
#   year "2022" is at rest[-4:]
#   digits before year: rest[:-4] = "101"
#   month = first 2 chars of that prefix = "10"  (the trailing "1" is the mangled "/" noise)
# Logic for clean "29/102022":
#   rest = "102022", year = "2022" at rest[-4:]
#   prefix = rest[:-4] = "10", month = "10"  OK
clean_block = (
    '    if field_name == "Passport Issue Date":\n'
    '        val = _multiline_label_value(lines,\n'
    '            ["date of issue", "date of lvsue", "date of vsue", "issue date"])\n'
    '        if val:\n'
    '            m = re.search(r"\\b(\\d{2}[/\\-]\\d{2}[/\\-]\\d{4})\\b", val)\n'
    '            if m:\n'
    '                return m.group(1)\n'
    '            # Handle OCR mangling the second date separator.\n'
    '            # E.g. "29/1012022": rest="1012022", year="2022" (last 4), month=first 2 of prefix.\n'
    '            m2 = re.search(r"(\\d{2})[/\\-](\\d{6,8})\\b", val)\n'
    '            if m2:\n'
    '                day, rest = m2.group(1), m2.group(2)\n'
    '                if len(rest) >= 6:\n'
    '                    yr = rest[-4:]\n'
    '                    prefix = rest[:-4]  # 2 or 3 chars: month[2] or month[2] + noise[1]\n'
    '                    mon = prefix[:2]    # always take first 2 as month\n'
    '                    if mon.isdigit() and yr.isdigit():\n'
    '                        return f"{day}/{mon}/{yr}"\n'
    '        return None\n'
)

content = content[:idx_s] + clean_block + content[idx_e:]
path.write_text(content, encoding="utf-8")
print("Patched. Lines:", content.count("\n"))

import re, sys, importlib

def test(val, expected):
    m = re.search(r'\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b', val)
    if m:
        got = m.group(1)
    else:
        m2 = re.search(r'(\d{2})[/\-](\d{6,8})\b', val)
        if m2:
            day, rest = m2.group(1), m2.group(2)
            if len(rest) >= 6:
                yr = rest[-4:]
                prefix = rest[:-4]
                mon = prefix[:2]
                got = f"{day}/{mon}/{yr}" if mon.isdigit() and yr.isdigit() else None
            else:
                got = None
        else:
            got = None
    ok = got == expected
    print(f"  {val!r} -> {got!r} [{'OK' if ok else 'FAIL expected ' + repr(expected)}]")
    return ok

results = [
    test('29/10/2022', '29/10/2022'),
    test('29/1012022', '29/10/2022'),
    test('29/102022',  '29/10/2022'),
    test('05/06/2019', '05/06/2019'),
]

sys.path.insert(0, ".")
import excel_driven_ocr
importlib.reload(excel_driven_ocr)
text = open("ocr_output/passport_ocr_text.txt", encoding="utf-8").read()
live = excel_driven_ocr.extract_field(text, "Passport Issue Date")
print("Live:", live)
ok_live = live == "29/10/2022"
print("Live OK:", ok_live)
sys.exit(0 if all(results) and ok_live else 1)
