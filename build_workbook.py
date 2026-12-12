"""Builds conditional_formatting.xlsx: a stock monitor where every rule answers one business question.
Sample (synthetic) data, fixed seed. Expected counts are calculated separately in pandas."""
import datetime as dt
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, FormulaRule, IconSetRule, Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.worksheet.properties import PageSetupProperties

rng = np.random.default_rng(8)
FONT = "Arial"
BLUE_IN = Font(name=FONT, color="0000FF"); BASE = Font(name=FONT); BOLD = Font(name=FONT, bold=True)
HEAD_FILL = PatternFill("solid", fgColor="1E3A8A"); HEAD_FONT = Font(name=FONT, bold=True, color="FFFFFF")
INPUT_FILL = PatternFill("solid", fgColor="FFFF00"); KPI_FILL = PatternFill("solid", fgColor="EFF6FF")
thin = Side(style="thin", color="CBD5E1"); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
INR = '"₹"#,##0'
ASOF = dt.date(2026, 12, 12); WARN_DAYS = 14; CRIT = 0.5
HDR, FIRST = 7, 8

items = {
 "Dairy": ["Milk 1L", "Curd 500g", "Butter 100g", "Cheese slices", "Paneer 200g", "Organic Milk 1L", "Yogurt cup", "Cream 200ml", "Ghee 500g", "Cheese block"],
 "Bakery": ["Bread loaf", "Multigrain Bread", "Buns 6pk", "Cake slice", "Organic Wheat Bread", "Cookies box", "Rusk pack", "Pav 8pk"],
 "Produce": ["Tomato 1kg", "Onion 1kg", "Spinach bunch", "Organic Apples 1kg", "Bananas dozen", "Carrot 500g", "Potato 1kg", "Organic Tomatoes", "Cucumber 500g", "Capsicum 500g", "Lemon 6pk"],
 "Pantry": ["Rice 5kg", "Wheat flour 5kg", "Toor dal 1kg", "Sugar 1kg", "Salt 1kg", "Cooking oil 1L", "Organic Honey 500g", "Pasta 500g", "Tea 250g", "Coffee 200g", "Mustard oil 1L", "Poha 500g", "Oats 1kg"],
 "Beverages": ["Orange juice 1L", "Cola 2L", "Water 1L", "Energy drink", "Green tea box", "Organic Coconut Water", "Soda 750ml", "Lassi bottle"],
 "Household": ["Detergent 1kg", "Dish soap", "Toilet cleaner", "Tissue pack", "Garbage bags", "Floor cleaner", "Bulb LED", "Batteries AA", "Hand wash", "Sponge pack"],
}
supplier_of = {"Dairy": "DairyCo", "Bakery": "BakeHouse", "Produce": "FreshFarm", "Pantry": "GrainMart", "Beverages": "BevCorp", "Household": "HomeCare"}
cost_rng = {"Dairy": (30, 400), "Bakery": (25, 250), "Produce": (20, 180), "Pantry": (40, 900), "Beverages": (20, 200), "Household": (30, 500)}
rows = []
for cat, names in items.items():
    for n in names: rows.append([cat, n])
perm = rng.permutation(len(rows)); rows = [rows[i] for i in perm]
N = len(rows)
df = pd.DataFrame(rows, columns=["category", "item"])
df["sku"] = [f"SKU-{i+1:04d}" for i in range(N)]
df.loc[40, "sku"] = df.loc[11, "sku"]                       # data-entry error: duplicate SKU
df["supplier"] = df.category.map(supplier_of); df.loc[[7, 23, 52], "supplier"] = None
df["reorder"] = rng.integers(20, 120, N)
df["stock"] = (df.reorder * rng.uniform(0.2, 2.6, N)).round().astype(int)
df["weekly"] = rng.integers(3, 71, N); df.loc[[15, 44], "weekly"] = 0
df["cost"] = [int(rng.integers(*cost_rng[c])) for c in df.category]
per = df.category.isin(["Dairy", "Bakery", "Produce"])
offs = np.concatenate([[-3, -1], rng.integers(1, 14, 7), rng.integers(15, 46, per.sum() - 9)]); rng.shuffle(offs)
df["expiry"] = pd.NaT; df.loc[per, "expiry"] = [pd.Timestamp(ASOF) + pd.Timedelta(days=int(o)) for o in offs]
df["value"] = df.stock * df.cost
df["status"] = np.where(df.stock <= df.reorder * CRIT, "Critical", np.where(df.stock <= df.reorder, "Reorder", "OK"))
df["days"] = (df.expiry - pd.Timestamp(ASOF)).dt.days

wb = Workbook()
inv = wb.active; inv.title = "Inventory"
summ = wb.create_sheet("Summary"); rules = wb.create_sheet("Rules")

def header(ws, row, col, labels):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=t)
        c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# ---------------- Inventory ----------------
LAST = FIRST + N - 1
inv["A1"] = "Stock Monitor"; inv["A1"].font = Font(name=FONT, bold=True, size=18, color="1E3A8A")
for r, (lab, v, fmt) in enumerate([("As-of date", ASOF, "dd-mmm-yyyy"), ("Expiry warning (days)", WARN_DAYS, "0"),
                                   ("Critical level (share of reorder point)", CRIT, "0%")], start=3):
    inv[f"A{r}"] = lab; inv[f"A{r}"].font = BOLD
    c = inv[f"C{r}"]; c.value = v; c.font = BLUE_IN; c.fill = INPUT_FILL; c.border = BOX; c.number_format = fmt
inv["E3"] = "Change a yellow cell and watch the colours update. Rules are listed on the Rules sheet."
inv["E3"].font = Font(name=FONT, italic=True, size=10, color="64748B")
header(inv, HDR, 1, ["SKU", "Item", "Category", "Supplier", "Stock", "Reorder point", "Weekly sales", "Weeks of cover",
                     "Unit cost", "Stock value", "Expiry date", "Status", "Days to expiry"])
inv.row_dimensions[HDR].height = 32
for i, r in df.iterrows():
    x = FIRST + i
    vals = [r.sku, r["item"], r.category, r.supplier, int(r.stock), int(r.reorder), int(r.weekly)]
    for j, v in enumerate(vals): inv.cell(row=x, column=j + 1, value=v).font = BLUE_IN
    inv[f"H{x}"] = f'=IF(G{x}=0,"",E{x}/G{x})'; inv[f"H{x}"].number_format = "0.0"
    inv[f"I{x}"] = int(r.cost); inv[f"I{x}"].font = BLUE_IN; inv[f"I{x}"].number_format = INR
    inv[f"J{x}"] = f"=E{x}*I{x}"; inv[f"J{x}"].number_format = INR
    if pd.notna(r.expiry):
        inv[f"K{x}"] = r.expiry.date(); inv[f"K{x}"].font = BLUE_IN
    inv[f"K{x}"].number_format = "dd-mmm-yyyy"
    inv[f"L{x}"] = f'=IF(E{x}<=F{x}*$C$5,"Critical",IF(E{x}<=F{x},"Reorder","OK"))'
    inv[f"M{x}"] = f'=IF(K{x}="","",K{x}-$C$3)'
    for col in "HJLM": inv[f"{col}{x}"].font = BASE
    inv[f"L{x}"].alignment = Alignment(horizontal="center")
for col, w in zip("ABCDEFGHIJKLM", [11, 23, 14, 11, 8, 9, 9, 9, 10, 12, 13, 10, 10]): inv.column_dimensions[col].width = w
inv.freeze_panes = f"C{FIRST}"; inv.auto_filter.ref = f"A{HDR}:M{LAST}"

def rng_(c): return f"{c}{FIRST}:{c}{LAST}"
def dx(fill=None, font=None): return DifferentialStyle(fill=PatternFill("solid", bgColor=fill) if fill else None, font=font)
cf = inv.conditional_formatting
# 1 critical item names
cf.add(f"A{FIRST}:B{LAST}", FormulaRule(formula=[f'$L{FIRST}="Critical"'], font=Font(bold=True, color="B91C1C")))
# 2 status colours
cf.add(rng_("L"), FormulaRule(formula=[f'$L{FIRST}="Critical"'], fill=PatternFill("solid", bgColor="DC2626"), font=Font(bold=True, color="FFFFFF")))
cf.add(rng_("L"), FormulaRule(formula=[f'$L{FIRST}="Reorder"'], fill=PatternFill("solid", bgColor="FDE68A")))
cf.add(rng_("L"), FormulaRule(formula=[f'$L{FIRST}="OK"'], fill=PatternFill("solid", bgColor="BBF7D0")))
# 3 data bars on stock
cf.add(rng_("E"), DataBarRule(start_type="num", start_value=0, end_type="max", color="60A5FA"))
# 6 stock at or below reorder point -> red bold number (applied on F so E keeps its data bar clean)
cf.add(rng_("F"), FormulaRule(formula=[f"$E{FIRST}<=$F{FIRST}"], font=Font(bold=True, color="DC2626")))
# 4 weeks of cover colour scale (text/blank ignored)
cf.add(rng_("H"), ColorScaleRule(start_type="num", start_value=0, start_color="F87171", mid_type="num", mid_value=4, mid_color="FDE68A", end_type="num", end_value=12, end_color="86EFAC"))
# 5 icon set on weekly sales
cf.add(rng_("G"), IconSetRule("3Arrows", "percentile", [0, 33, 67], showValue=None))
# 7 expired (stop if true) then 8 expiring soon
cf.add(rng_("K"), FormulaRule(formula=[f'AND($K{FIRST}<>"",$K{FIRST}<$C$3)'], fill=PatternFill("solid", bgColor="DC2626"), font=Font(bold=True, color="FFFFFF"), stopIfTrue=True))
cf.add(rng_("K"), FormulaRule(formula=[f'AND($K{FIRST}<>"",$K{FIRST}-$C$3>=0,$K{FIRST}-$C$3<=$C$4)'], fill=PatternFill("solid", bgColor="FCD34D")))
# 9 duplicate SKU
cf.add(rng_("A"), FormulaRule(formula=[f"COUNTIF($A${FIRST}:$A${LAST},$A{FIRST})>1"], fill=PatternFill("solid", bgColor="FDBA74")))
# 10 top 5 stock value
cf.add(rng_("J"), Rule(type="top10", rank=5, dxf=DifferentialStyle(fill=PatternFill("solid", bgColor="A7F3D0"), font=Font(bold=True, color="065F46"))))
# 11 blank supplier
cf.add(rng_("D"), FormulaRule(formula=[f'$D{FIRST}=""'], fill=PatternFill("solid", bgColor="CBD5E1")))
# 12 text contains Organic
cf.add(rng_("B"), FormulaRule(formula=[f'NOT(ISERROR(SEARCH("Organic",$B{FIRST})))'], font=Font(italic=True, color="7C3AED")))
inv.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
inv.page_setup.orientation = "landscape"; inv.page_setup.fitToWidth = 1; inv.page_setup.fitToHeight = 0
inv.print_title_rows = f"{HDR}:{HDR}"

def I(c): return f"Inventory!${c}${FIRST}:${c}${LAST}"

# ---------------- Summary ----------------
summ.sheet_view.showGridLines = False
for col, w in zip("ABCDEFGH", [30, 13, 13, 13, 13, 16, 3, 3]): summ.column_dimensions[col].width = w
summ["A1"] = "Stock Summary"; summ["A1"].font = Font(name=FONT, bold=True, size=18, color="1E3A8A")
summ["A2"] = "Counts update from the Inventory sheet. A red cell means something needs action."; summ["A2"].font = Font(name=FONT, italic=True, color="64748B")
kp = [("Items", f"=COUNTA({I('A')})", "#,##0"), ("Critical stock", f'=COUNTIF({I("L")},"Critical")', "#,##0"),
      ("Reorder soon", f'=COUNTIF({I("L")},"Reorder")', "#,##0"),
      ("Expired", f'=COUNTIFS({I("M")},"<0")', "#,##0"),
      ("Expiring within warning", f'=COUNTIFS({I("M")},">=0",{I("M")},"<="&Inventory!$C$4)', "#,##0"),
      ("Rows with duplicate SKU", f"=SUMPRODUCT(--(COUNTIF({I('A')},{I('A')})>1))", "#,##0"),
      ("Total stock value", f"=SUM({I('J')})", INR)]
header(summ, 4, 1, ["Measure", "Value"])
for i, (lab, f, fmt) in enumerate(kp):
    r = 5 + i
    summ[f"A{r}"] = lab; summ[f"B{r}"] = f; summ[f"B{r}"].number_format = fmt
    for c in "AB": summ[f"{c}{r}"].border = BOX; summ[f"{c}{r}"].font = BASE
    summ[f"B{r}"].font = BOLD
for r in (6, 8, 9, 10):
    summ.conditional_formatting.add(f"B{r}", Rule(type="cellIs", operator="greaterThan", formula=["0"], dxf=DifferentialStyle(fill=PatternFill("solid", bgColor="FECACA"), font=Font(bold=True, color="991B1B"))))
summ.conditional_formatting.add("B7", Rule(type="cellIs", operator="greaterThan", formula=["0"], dxf=DifferentialStyle(fill=PatternFill("solid", bgColor="FDE68A"))))

summ["A14"] = "Items by category and status (COUNTIFS)"; summ["A14"].font = Font(name=FONT, bold=True, size=12, color="1E3A8A")
CATS = list(items); STAT = ["Critical", "Reorder", "OK"]
header(summ, 15, 1, ["Category"] + STAT + ["Total", "Stock value"])
for i, cat in enumerate(CATS):
    r = 16 + i; summ[f"A{r}"] = cat
    for j, s in enumerate(STAT):
        cl = "BCD"[j]; summ[f"{cl}{r}"] = f"=COUNTIFS({I('C')},$A{r},{I('L')},{cl}$15)"
    summ[f"E{r}"] = f"=SUM(B{r}:D{r})"
    summ[f"F{r}"] = f"=SUMIFS({I('J')},{I('C')},$A{r})"; summ[f"F{r}"].number_format = INR
r = 16 + len(CATS); summ[f"A{r}"] = "Total"
for cl in "BCDEF": summ[f"{cl}{r}"] = f"=SUM({cl}16:{cl}{r-1})"
summ[f"F{r}"].number_format = INR
for rr in range(16, r + 1):
    for cl in "ABCDEF":
        summ[f"{cl}{rr}"].border = BOX; summ[f"{cl}{rr}"].font = BOLD if (rr == r or cl == "A") else BASE
summ["A24"] = "Check: grid total equals number of items"; summ["A24"].font = Font(name=FONT, italic=True, color="64748B")
summ["E24"] = f'=IF(E{r}=B5,"OK","Mismatch")'; summ["E24"].font = BOLD
summ.conditional_formatting.add("B16:B21", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF", end_type="max", end_color="EF4444"))
summ.conditional_formatting.add("C16:C21", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF", end_type="max", end_color="F59E0B"))
summ.conditional_formatting.add("D16:D21", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF", end_type="max", end_color="22C55E"))
summ.conditional_formatting.add("F16:F21", DataBarRule(start_type="num", start_value=0, end_type="max", color="60A5FA"))
summ.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
summ.page_setup.orientation = "portrait"; summ.page_setup.fitToWidth = 1; summ.page_setup.fitToHeight = 1

# ---------------- Rules ----------------
rules["A1"] = "Conditional formatting rules used"; rules["A1"].font = Font(name=FONT, bold=True, size=18, color="1E3A8A")
rules["A2"] = "Each rule answers one question. 'Rows affected' is counted by a formula and checked against a separate calculation in Python."
rules["A2"].font = Font(name=FONT, italic=True, color="64748B")
header(rules, 4, 1, ["#", "Where", "Type", "Condition (custom formula or setting)", "Look", "Question it answers", "Rows affected", "Expected", "Check"])
n_exp = int(df.days.lt(0).sum()); n_soon = int(((df.days >= 0) & (df.days <= WARN_DAYS)).sum())
dup = int(df.sku.duplicated(keep=False).sum())
R = [
 ("Item name (A:B)", "Formula", '=$L8="Critical"', "Red bold text", "Which items must I order first?", f'=COUNTIF({I("L")},"Critical")', int((df.status == "Critical").sum()), "A"),
 ("Status (L)", "Formula x3", '=$L8="Critical" / "Reorder" / "OK"', "Red, amber, green fill", "What is the status at a glance?", f"=COUNTA({I('L')})", N, "L"),
 ("Stock (E)", "Data bar", "Bar length from 0 to the largest stock", "Blue bar in cell", "How much stock does each item have, relatively?", f"=COUNT({I('E')})", N, "E"),
 ("Weeks of cover (H)", "3-colour scale", "Red at 0, amber at 4, green at 12 weeks", "Red to green", "How long will stock last?", f"=COUNT({I('H')})", int((df.weekly > 0).sum()), "H"),
 ("Weekly sales (G)", "Icon set", "3 arrows by percentile (bottom third, middle, top third)", "Arrow icons", "Which items sell fast or slowly?", f"=COUNT({I('G')})", N, "G"),
 ("Reorder point (F)", "Formula", "=$E8<=$F8", "Red bold text", "Is stock at or below the reorder point?", f"=SUMPRODUCT(--({I('E')}<={I('F')}))", int((df.stock <= df.reorder).sum()), "F"),
 ("Expiry date (K)", "Formula, stop if true", '=AND($K8<>"",$K8<$C$3)', "Red fill, white bold text", "What has already expired?", f'=COUNTIFS({I("M")},"<0")', n_exp, "K"),
 ("Expiry date (K)", "Formula", '=AND($K8<>"",$K8-$C$3>=0,$K8-$C$3<=$C$4)', "Amber fill", "What expires within the warning days?", f'=COUNTIFS({I("M")},">=0",{I("M")},"<="&Inventory!$C$4)', n_soon, "K"),
 ("SKU (A)", "Formula", "=COUNTIF($A$8:$A$67,$A8)>1", "Orange fill", "Is any SKU entered twice by mistake?", f"=SUMPRODUCT(--(COUNTIF({I('A')},{I('A')})>1))", dup, "A"),
 ("Stock value (J)", "Top 10 rule, rank 5", "Top 5 values", "Green fill, bold", "Where is most money tied up?", f"=MIN(5,COUNT({I('J')}))", 5, "J"),
 ("Supplier (D)", "Formula", '=$D8=""', "Grey fill", "Which suppliers are missing?", f"=COUNTBLANK({I('D')})", int(df.supplier.isna().sum()), "D"),
 ("Item (B)", "Formula (text contains)", '=NOT(ISERROR(SEARCH("Organic",$B8)))', "Purple italic text", "Which items are organic?", f'=SUMPRODUCT(--ISNUMBER(SEARCH("Organic",{I("B")})))', int(df["item"].str.contains("Organic").sum()), "B"),
]
looks = {"A": Font(name=FONT, bold=True, color="B91C1C"), "L": None, "E": None, "H": None, "G": None, "F": Font(name=FONT, bold=True, color="DC2626"),
         "K": None, "J": None, "D": None, "B": Font(name=FONT, italic=True, color="7C3AED")}
fills = {"L": "DC2626", "E": "60A5FA", "H": "FDE68A", "G": None, "K": "FCD34D", "D": "CBD5E1", "J": "A7F3D0"}
for i, (where, typ, cond, look, why, f, exp, key) in enumerate(R):
    r = 5 + i
    rules[f"A{r}"] = i + 1; rules[f"B{r}"] = where; rules[f"C{r}"] = typ; rules[f"D{r}"] = cond.lstrip("=") if cond.startswith("=") else cond
    rules[f"D{r}"].font = Font(name="Courier New", size=9)
    rules[f"E{r}"] = look; rules[f"F{r}"] = why
    rules[f"G{r}"] = f; rules[f"H{r}"] = exp; rules[f"H{r}"].font = BLUE_IN
    rules[f"I{r}"] = f'=IF(G{r}=H{r},"PASS","FAIL")'
    for c in "ABCEFGI": rules[f"{c}{r}"].font = BASE
    rules[f"E{r}"].font = looks.get(key) or BASE
    if key in ("K",) and i == 6: rules[f"E{r}"].fill = PatternFill("solid", fgColor="DC2626"); rules[f"E{r}"].font = Font(name=FONT, bold=True, color="FFFFFF")
    elif fills.get(key): rules[f"E{r}"].fill = PatternFill("solid", fgColor=fills[key])
    if i == 1: rules[f"E{r}"].fill = PatternFill("solid", fgColor="BBF7D0")
    for c in "ABCDEFGHI":
        rules[f"{c}{r}"].border = BOX; rules[f"{c}{r}"].alignment = Alignment(wrap_text=True, vertical="top", horizontal="center" if c in "AGHI" else None)
rules.conditional_formatting.add("I5:I16", FormulaRule(formula=['$I5="PASS"'], fill=PatternFill("solid", bgColor="BBF7D0"), font=Font(bold=True, color="166534")))
rules.conditional_formatting.add("I5:I16", FormulaRule(formula=['$I5="FAIL"'], fill=PatternFill("solid", bgColor="FECACA"), font=Font(bold=True, color="991B1B")))
for col, w in zip("ABCDEFGHI", [4, 20, 20, 44, 27, 36, 10, 10, 8]): rules.column_dimensions[col].width = w
notes = [
 ("How to add a rule yourself", ""),
 ("Excel", "Select the cells, then Home > Conditional Formatting > New Rule > Use a formula. Write the formula for the FIRST cell in the selection, with $ on the column if the rule is about one column."),
 ("Google Sheets", "Select the cells, then Format > Conditional formatting. Choose Custom formula is, and write the same formula for the first cell."),
 ("Key idea", "The formula is written for the top-left cell and Excel or Sheets copies it down. $L8 locks the column and lets the row move, so each row checks its own Status."),
 ("Order matters", "Rules higher in the list win when they clash. 'Stop if true' (rule 7) stops lower rules from also colouring the cell, so an expired item is not also marked 'expiring soon'."),
 ("Blanks", "Rules 7, 8 and 11 check for blank cells first, so an empty expiry date is not treated as the date 0. Items with zero weekly sales show a blank weeks-of-cover cell and are skipped by the colour scale."),
 ("Google Sheets note", "Data bars and icon sets are Excel features. After uploading to Google Sheets they may not appear, while formula rules and colour scales normally carry over. Check after upload."),
 ("", ""),
 ("Try it yourself", ""),
 ("1", "Highlight items with Weeks of cover below 2 in bold red."),
 ("2", "Highlight the whole row of every Critical item (apply to A8:M67 with =$L8=\"Critical\")."),
 ("3", "Change the As-of date to 28-Dec-2026. How many items are expired now?"),
 ("4", "Add a rule that marks Household items with a light blue fill."),
 ("5", "Add a Bottom 3 rule on Stock value."),
 ("6", "Change the critical level to 75%. How many items are Critical now?"),
]
start = 19
for i, (a, b) in enumerate(notes):
    rr = start + i; rules[f"A{rr}"] = a; rules[f"D{rr}"] = b
    rules[f"A{rr}"].font = BOLD; rules[f"A{rr}"].alignment = Alignment(vertical="top"); rules[f"D{rr}"].font = BASE; rules[f"D{rr}"].alignment = Alignment(wrap_text=True, vertical="top")
    rules.merge_cells(f"D{rr}:F{rr}")
    if b and len(b) > 90: rules.row_dimensions[rr].height = 15 * (len(b) // 95 + 1)
for rr in (start, start + 8): rules[f"A{rr}"].font = Font(name=FONT, bold=True, size=12, color="1E3A8A")
rules.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
rules.page_setup.orientation = "landscape"; rules.page_setup.fitToWidth = 1; rules.page_setup.fitToHeight = 1

wb.save("conditional_formatting.xlsx"); print("saved", N, "items")
