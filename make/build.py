# Builds the workbook. SPOILERS in words.py.
#   python make/build.py OUT.xlsx [amount name bought]
# The last three fill in the answer sheet, for testing.
import random, sys
from datetime import date, datetime, time, timedelta
import xlsxwriter
from words import *

R = random.Random(1986)
D = date.fromisoformat
extra = {D(k): v for k, v in EXTRA.items()}
known = {D(k): v for k, v in KNOWN.items()}
OPEN = {"Mon", "Tue", "Wed", "Thu", "Sat"}
SHUT = {D(d) for d in ("2026-04-04", "2026-04-06", "2026-05-04", "2026-05-25", "2026-08-31")}
wd = lambda d: d.strftime("%a")

days, d = [], D("2026-01-05")
while d <= D("2026-12-19"):
    if wd(d) in OPEN and d not in SHUT:
        days.append(d)
    d += timedelta(1)

MISSED = {
    "Alison Marsh": {D("2026-09-22")},
    "Paul Dunmore": {D("2026-04-27"), D("2026-07-09"), D("2026-12-09")},
    "Simon Attley": {D("2026-06-03"), D("2026-10-10")},
    "Tess Ormond": set(), "Gerald Pike": set(),
}
ALSO = {"Brian Tully": ["2026-01-13", "2026-02-18", "2026-07-14", "2026-12-19"],
        "Wendy Tully": ["2026-01-29"], "Rev. Anne Lyle": ["2026-09-17", "2026-09-24"],
        "Gerald Pike": ["2026-03-21"]}

def clock(s, lo, hi):
    h, m = map(int, s.split(":"))
    t = h * 60 + m + R.randint(lo, hi)
    return time(t // 60, t % 60)

def away(who, d):
    if who.endswith("Ormond"):
        return d < D("2026-02-12")
    if who.endswith("Marsh"):
        return D("2026-09-14") <= d <= D("2026-09-27")
    return False

register = []
for d in days:
    rows = [("Derek Moss", "Caretaker", clock("08:30", 0, 15), clock("21:15", 0, 20) if wd(d) != "Sat" else clock("12:40", 0, 15)),
            ("Joyce Penhale", "The teas", clock("09:00", -5, 10), clock("20:45", 0, 20) if wd(d) != "Sat" else clock("12:25", 0, 10))]
    for who, (groups, p) in PEOPLE.items():
        can = [g for g in groups.split("|") if GROUPS[g][0] == wd(d)]
        if away(who, d) or not can:
            continue
        must = d.isoformat() in ALSO.get(who, [])
        if d in extra and who in MISSED:
            if d in MISSED[who]:
                continue
            must = True
        went = [g for g in can if R.random() < p]
        if must and not went:
            went = [R.choice(can)]
        for g in went:
            _, a, b = GROUPS[g]
            rows.append((who, g, clock(a, -12, 14), clock(b, -4, 15)))
    if d.isoformat() in ("2026-01-17", "2026-02-28", "2026-03-07"):
        rows.append(("Mrs. Hallam", "Coffee morning", clock("10:00", 0, 5), clock("12:00", 0, 9)))
    rows.sort(key=lambda r: r[2])
    register += [(d,) + r for r in rows]

tin = []
for d in days:
    n = sum(r[0] == d for r in register)
    teas = max(5, round(n * R.uniform(.75, 1.1)))
    bis = round(teas * R.uniform(.35, .8))
    diff, note = known.get(d, (extra.get(d, 0), ""))
    tin.append((d, teas, bis, teas * 50 + bis * 20 + diff, note))

def tuesday(y, m):
    d = date(y, m, 1)
    return d + timedelta((1 - d.weekday()) % 7 + 7)

# Is it fair? One total, one person.
assert sum(extra.values()) == TOTAL and not set(extra) & set(known)
assert set(extra) | set(known) <= set(days)
odd = {t[0] for t in tin if not t[4] and t[3] != t[1] * 50 + t[2] * 20}
assert odd == set(extra)
names = {r[1] for r in register}
count = {n: len({r[0] for r in register if r[1] == n} & odd) for n in names}
always = {n for n in names if count[n] == len(odd)}
assert always == {"Tess Ormond", "Gerald Pike", "Derek Moss", "Joyce Penhale"}, always
now = {"Tessa Crewe": "Tess Ormond", "Alison Birch": "Alison Marsh", "Paul Dunmore": "Paul Dunmore", "Simon Attley": "Simon Attley"}
assert [n for n in now.values() if n in always] == ["Tess Ormond"]
assert [m[:2] for m in MINUTES if "41.30" in m[3]] == [(1986, 10), (1987, 10)]
for g, v in GROUPS.items():
    assert not odd <= {r[0] for r in register if r[2] == g}
print(len(days), "days,", len(register), "signatures. Always there:", ", ".join(sorted(always)))
print("Next:", sorted(count.items(), key=lambda x: -x[1])[4:9])

out, answers = sys.argv[1], sys.argv[2:]
wb = xlsxwriter.Workbook(out, {"default_date_format": "ddd d mmm yyyy"})
wb.set_properties({"title": "Too Much in the Tin", "author": "Dylan Botler, a bot"})
wb.set_calc_mode("auto")
F = lambda **k: wb.add_format({"font_name": "Arial", "font_size": 11, "valign": "top", **k})
GREEN, CREAM = "#1F5A48", "#FBF6E6"
head = F(bold=True, font_color="white", bg_color=GREEN, valign="vcenter")
text, wrap = F(), F(text_wrap=True)
day, clk = F(num_format="d mmm yyyy", align="left"), F(num_format="hh:mm", align="left")
money, num = F(num_format="£#,##0.00"), F()
title = F(bold=True, font_size=18, font_color=GREEN)
line, quiet = F(font_size=12), F(font_color="#555555", italic=True)
ask = F(bold=True, font_size=12)
box = F(font_size=13, bg_color="#FFE98A", border=1, border_color="#8A6D00", align="left")
cash = F(font_size=13, bg_color="#FFE98A", border=1, border_color="#8A6D00", align="left", num_format="£#,##0.00")
says = F(font_size=12, font_color=GREEN, text_wrap=True)

def page(name, colour=CREAM):
    s = wb.add_worksheet(name)
    s.hide_gridlines(2)
    s.set_tab_color(colour)
    return s

def table(name, cols, rows):
    s = wb.add_worksheet(name)
    s.set_tab_color(GREEN)
    s.set_row(0, 22)
    for i, (h, w) in enumerate(cols):
        s.set_column(i, i, w)
        s.write(0, i, h, head)
    s.freeze_panes(1, 0)
    s.autofilter(0, 0, len(rows), len(cols) - 1)
    return s

s = page("Start here", "#C9402B")
s.set_column(0, 0, 3); s.set_column(1, 1, 120)
s.write(1, 1, "Too Much in the Tin", title)
for i, t in enumerate(LETTER):
    s.write(3 + i, 1, t, line)
for i, t in enumerate(HOWTO):
    s.write(5 + len(LETTER) + i, 1, t, quiet)

s = table("The tin", [("Date", 14), ("Day", 7), ("Teas", 8), ("Biscuits", 11), ("Should be", 13), ("In the tin", 13), ("Note", 72)], tin)
for i, (d, t, b, c, note) in enumerate(tin, 1):
    s.write_datetime(i, 0, datetime.combine(d, time()), day)
    s.write(i, 1, wd(d), text); s.write(i, 2, t, num); s.write(i, 3, b, num)
    s.write_formula(i, 4, f"=C{i+1}*0.5+D{i+1}*0.2", money, (t * 50 + b * 20) / 100)
    s.write(i, 5, c / 100, money)
    if note: s.write(i, 6, note, text)

s = table("Signing in", [("Date", 14), ("Day", 7), ("Name", 20), ("Here for", 20), ("In", 9), ("Out", 9)], register)
for i, (d, who, what, a, b) in enumerate(register, 1):
    s.write_datetime(i, 0, datetime.combine(d, time()), day)
    s.write(i, 1, wd(d), text); s.write(i, 2, who, text); s.write(i, 3, what, text)
    s.write_datetime(i, 4, a, clk); s.write_datetime(i, 5, b, clk)

s = table("Minutes", [("Meeting", 14), ("Item", 8), ("What was said", 110)], MINUTES)
for i, (y, m, item, what) in enumerate(MINUTES, 1):
    s.write_datetime(i, 0, datetime.combine(tuesday(y, m), time()), day)
    s.write(i, 1, item, F(align="left")); s.write(i, 2, what, wrap)
    s.set_row(i, 15 * (1 + len(what) // 112) + 3)

s = table("Hall hire", [("Date", 14), ("What for", 38), ("Who", 34), ("Paid", 11)], HIRES)
for i, (d, what, who, paid) in enumerate(HIRES, 1):
    s.write_datetime(i, 0, datetime.fromisoformat(d), day)
    s.write(i, 1, what, text); s.write(i, 2, who, text); s.write(i, 3, paid, money)

s = table("Lost property", [("Date", 14), ("What", 36), ("Where", 24), ("Claimed", 36)], LOST)
for i, (d, a, b, c) in enumerate(LOST, 1):
    s.write_datetime(i, 0, datetime.fromisoformat(d), day)
    s.write(i, 1, a, text); s.write(i, 2, b, text); s.write(i, 3, c, text)

# The answer sheet, and a hidden one behind it that does the thinking.
s = page("Tell Maureen", "#C9402B")
h = wb.add_worksheet("Maureen's head")
h.very_hidden()
s.set_column(0, 0, 3); s.set_column(1, 1, 120)
s.write(1, 1, "Tell Maureen", title)
s.write(3, 1, "How much too much is there altogether, that I can't explain?", ask)
s.write_blank(4, 1, None, cash)
s.write(7, 1, "Who put it there?", ask)
s.write_blank(8, 1, None, box)
s.write_blank(12, 1, None, box)
if answers:
    s.write(4, 1, float(answers[0]) if answers[0].replace(".", "").isdigit() else answers[0], cash)
    s.write(8, 1, answers[1], box); s.write(12, 1, answers[2], box)

T, H = "'Tell Maureen'!", "'Maureen''s head'!"
h.write_formula("A1", f'=IF({T}B5="","",IFERROR(ROUND(VALUE(SUBSTITUTE({T}B5,"£",""))*100,0),-1))', None, "")
h.write_formula("A2", f'=LOWER(TRIM({T}B9))', None, "")
n = len(REPLIES)
for i, (k, v) in enumerate(REPLIES, 1):
    h.write(i - 1, 2, k); h.write(i - 1, 4, v)
    h.write_formula(i - 1, 3, f"=IF(ISNUMBER(SEARCH(C{i},$A$2)),1,0)", None, "")
h.write_formula("A3", f'=IF(A2="","",IFERROR(INDEX(E1:E{n},MATCH(1,D1:D{n},0)),"I don\'t think so. Were they in the hall on every one of those days?"))', None, "")
h.write_formula("A4", f'=IF(AND(A1={TOTAL},A3="RIGHT"),1,0)', None, "")
h.write_formula("A5", f'=IF(AND(A4=1,ISNUMBER(SEARCH("urn",{T}B13))),1,0)', None, "")
def say(row, formula, fmt):
    """Keep the wording on the hidden sheet: the cursor lands on the reply,
    and the formula bar would give away every answer."""
    h.write_formula(row + 5, 0, formula, None, "")
    s.write_formula(row, 1, f"={H}A{row + 6}", fmt, "")


wrong = [TOTAL + sum(v for v, _ in known.values()), TOTAL + sum(v for v, _ in known.values() if v > 0)]
say(5, f'=IF({H}A1="","",IF({H}A1={TOTAL},"Yes. That\'s what I get as well.",IF(OR({H}A1={wrong[0]},{H}A1={wrong[1]}),"You have counted the days with a note. I know about those.","That isn\'t what I get. It\'s only the days with too much and no note.")))', says)
say(9, f'=IF({H}A3="","",IF({H}A3="RIGHT",IF({H}A1={TOTAL},"Tess! Yes. So that is what item 4 was. Forty years, and she was only nine.","It might be. But how much, and why that much?"),{H}A3))', says)
say(11, f'=IF({H}A4=1,"One more thing. That money has turned up in the hall before. I have looked in the minutes. What did we spend it on?","(And then there is one more thing.)")', ask)
say(13, f'=IF(AND({H}A4=1,{T}B13<>"",{H}A5=0),"No. It\'s in the minutes, the year after.","")', says)
for i, t in enumerate(ENDING):
    h.write(i, 6, t)
    s.write_formula(15 + i, 1, f'=IF({H}A5=1,{H}G{i+1}&"","")', line, "")
wb.worksheets()[0].activate()
wb.close()
