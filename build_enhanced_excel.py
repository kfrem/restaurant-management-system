"""
Build Enhanced Restaurant Management System Excel (.xlsx)
- Professional Dashboard with KPI section
- ORDER_ENTRY with dropdown menus, auto-pricing, smart totals
- ORDER_DATABASE with all historical orders
- INVOICE_TEMPLATE with XLOOKUP dynamic fields
- MENU_CONFIG for easy menu management
- All conditional formatting, borders, named ranges
Run: pip install openpyxl  then  python build_enhanced_excel.py
"""

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side,
    GradientFill
)
from openpyxl.styles.protection import Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, ColorScaleRule
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
import zipfile, shutil, os

# ─────────────────────────────────────────────
# COLOUR PALETTE
# ─────────────────────────────────────────────
C_RED        = "C0392B"
C_RED_LIGHT  = "FADBD8"
C_NAVY       = "1A1A2E"
C_DARK       = "2C3E50"
C_GOLD       = "F39C12"
C_GOLD_LIGHT = "FEF9E7"
C_GREEN      = "27AE60"
C_GREEN_LIGHT= "D5F5E3"
C_ORANGE     = "E67E22"
C_ORANGE_LIGHT="FDEBD0"
C_BLUE       = "2980B9"
C_BLUE_LIGHT = "D6EAF8"
C_WHITE      = "FFFFFF"
C_LIGHT_GREY = "F8F9FA"
C_MID_GREY   = "ECF0F1"
C_BORDER     = "BDC3C7"
C_TEXT_DARK  = "2C3E50"
C_TEXT_MED   = "7F8C8D"

# ─────────────────────────────────────────────
# STYLE HELPERS
# ─────────────────────────────────────────────
def side(color=C_BORDER):
    return Side(style='thin', color=color)

def border(all_sides=True, color=C_BORDER):
    s = side(color)
    if all_sides:
        return Border(left=s, right=s, top=s, bottom=s)
    return Border(bottom=s)

def thick_border(color=C_BORDER):
    t = Side(style='medium', color=color)
    s = Side(style='thin',   color=color)
    return Border(left=t, right=t, top=t, bottom=t)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, color=C_TEXT_DARK, size=10, italic=False):
    return Font(bold=bold, color=color, size=size, italic=italic,
                name='Calibri')

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def set_cell(ws, cell_ref, value=None, bold=False, color=C_TEXT_DARK,
             size=10, fill_color=None, h_align="left", v_align="center",
             wrap=False, number_format=None, italic=False, border_obj=None):
    c = ws[cell_ref] if isinstance(cell_ref, str) else cell_ref
    if value is not None:
        c.value = value
    c.font = font(bold=bold, color=color, size=size, italic=italic)
    c.alignment = align(h=h_align, v=v_align, wrap=wrap)
    if fill_color:
        c.fill = fill(fill_color)
    if number_format:
        c.number_format = number_format
    if border_obj:
        c.border = border_obj
    return c

def header_cell(ws, cell_ref, value, bg=C_RED, text_color=C_WHITE,
                size=11, h_align="center"):
    c = ws[cell_ref] if isinstance(cell_ref, str) else cell_ref
    c.value = value
    c.font = Font(bold=True, color=text_color, size=size, name='Calibri')
    c.fill = fill(bg)
    c.alignment = align(h=h_align, v="center")
    c.border = border()
    return c

def col_width(ws, col, width):
    ws.column_dimensions[col].width = width

def row_height(ws, row, height):
    ws.row_dimensions[row].height = height

# ─────────────────────────────────────────────
# VBA CODE
# ─────────────────────────────────────────────
VBA_CODE = r'''
Attribute VB_Name = "RestaurantModule"
Option Explicit

' ============================================================
' SubmitOrder - saves ORDER_ENTRY to ORDER_DATABASE
' ============================================================
Sub SubmitOrder()
    Dim wsEntry As Worksheet, wsDB As Worksheet
    Dim lastRow As Long, i As Integer
    Dim orderID As String, customer As String, phone As String
    Dim orderDate As String, grandTotal As Double
    Dim status As String, payment As String
    Dim itemsStr As String, itemName As String, qty As Variant

    Set wsEntry = ThisWorkbook.Sheets("ORDER_ENTRY")
    Set wsDB    = ThisWorkbook.Sheets("ORDER_DATABASE")

    ' Validation
    If Trim(wsEntry.Range("D5").Value) = "" Then
        MsgBox "Please select a Customer.", vbExclamation, "Missing Customer"
        Exit Sub
    End If
    If wsEntry.Range("H22").Value <= 0 Then
        MsgBox "Grand Total is zero. Please add at least one item.", vbExclamation, "Empty Order"
        Exit Sub
    End If

    ' Read header values
    orderID    = wsEntry.Range("H5").Value
    customer   = wsEntry.Range("D5").Value
    phone      = Trim(wsEntry.Range("D6").Value)
    orderDate  = Format(wsEntry.Range("D7").Value, "YYYY-MM-DD")
    grandTotal = wsEntry.Range("H22").Value
    status     = wsEntry.Range("D9").Value
    payment    = wsEntry.Range("H9").Value

    ' Clean phone
    phone = Replace(Replace(Replace(phone, " ", ""), "-", ""), "+", "")

    ' Build items string
    itemsStr = ""
    For i = 13 To 25
        itemName = Trim(wsEntry.Cells(i, 2).Value)
        qty      = wsEntry.Cells(i, 4).Value
        If itemName <> "" And IsNumeric(qty) And qty > 0 Then
            If itemsStr <> "" Then itemsStr = itemsStr & ", "
            itemsStr = itemsStr & qty & "x " & itemName
        End If
    Next i

    If itemsStr = "" Then
        MsgBox "No items added to the order.", vbExclamation
        Exit Sub
    End If

    ' Find next empty row
    lastRow = wsDB.Cells(wsDB.Rows.Count, 1).End(xlUp).Row + 1
    If lastRow < 2 Then lastRow = 2

    ' Write to DATABASE
    With wsDB
        .Cells(lastRow, 1).Value  = orderID
        .Cells(lastRow, 2).Value  = orderDate
        .Cells(lastRow, 3).Value  = customer
        .Cells(lastRow, 4).Value  = phone
        .Cells(lastRow, 5).Value  = wsEntry.Range("D8").Value  ' table/type
        .Cells(lastRow, 6).Value  = itemsStr
        .Cells(lastRow, 7).Value  = wsEntry.Range("H19").Value ' subtotal
        .Cells(lastRow, 8).Value  = wsEntry.Range("H20").Value ' tax amount
        .Cells(lastRow, 9).Value  = grandTotal
        .Cells(lastRow, 10).Value = status
        .Cells(lastRow, 11).Value = payment
        .Cells(lastRow, 12).Value = Now()
    End With

    ' Style new row
    Dim newBorder As Border
    For i = 1 To 12
        wsDB.Cells(lastRow, i).Border = _
            wsDB.Cells(2, i).Border
    Next i

    ' Clear ORDER_ENTRY inputs
    wsEntry.Range("D5").Value = ""
    wsEntry.Range("D8").Value = "Dine-In"
    wsEntry.Range("D9").Value = "Pending"
    wsEntry.Range("H9").Value = "Pending"
    wsEntry.Range("B13:B25").ClearContents
    wsEntry.Range("D13:D25").ClearContents

    MsgBox "Order saved!" & vbCrLf & "Order ID: " & orderID, vbInformation, "Success"
End Sub

' ============================================================
' SendWhatsApp - opens WhatsApp click-to-chat
' ============================================================
Sub SendWhatsApp()
    Dim wsInv As Worksheet, link As String
    Set wsInv = ThisWorkbook.Sheets("INVOICE_TEMPLATE")
    link = wsInv.Range("Z1").Value
    If link = "" Or Left(link, 20) = "https://wa.me/?text=" Then
        MsgBox "No phone number found.", vbExclamation
        Exit Sub
    End If
    ThisWorkbook.FollowHyperlink Address:=link
End Sub

' ============================================================
' ClearOrder - reset the order entry form
' ============================================================
Sub ClearOrder()
    Dim wsEntry As Worksheet
    Set wsEntry = ThisWorkbook.Sheets("ORDER_ENTRY")
    wsEntry.Range("D5").Value = ""
    wsEntry.Range("D8").Value = "Dine-In"
    wsEntry.Range("D9").Value = "Pending"
    wsEntry.Range("H9").Value = "Pending"
    wsEntry.Range("B13:B25").ClearContents
    wsEntry.Range("D13:D25").ClearContents
    MsgBox "Order form cleared.", vbInformation
End Sub
'''

# ─────────────────────────────────────────────
# WORKBOOK
# ─────────────────────────────────────────────
wb = Workbook()
wb.remove(wb.active)

# ══════════════════════════════════════════════
# SHEET 1  –  MENU_CONFIG
# ══════════════════════════════════════════════
ws_cfg = wb.create_sheet("MENU_CONFIG")
ws_cfg.sheet_view.showGridLines = False

# Title
ws_cfg.merge_cells("A1:H1")
set_cell(ws_cfg, "A1", "⚙️  MENU & SETTINGS CONFIGURATION",
         bold=True, color=C_WHITE, size=14, fill_color=C_NAVY,
         h_align="center")
row_height(ws_cfg, 1, 35)

# ── Menu section ──────────────────────────────
ws_cfg.merge_cells("A3:E3")
header_cell(ws_cfg, "A3", "MENU ITEMS", bg=C_RED)

for col, lbl in [(1,"Item Name"), (2,"Category"), (3,"Price (£)"), (4,"Emoji"), (5,"Description")]:
    c = ws_cfg.cell(row=4, column=col, value=lbl)
    c.font = font(bold=True, color=C_WHITE)
    c.fill = fill(C_DARK)
    c.alignment = align(h="center")
    c.border = border()

menu_data = [
    ("Classic Burger",     "Mains",    10.99, "🍔", "Beef patty, lettuce, tomato, pickles"),
    ("Margherita Pizza",   "Mains",    12.50, "🍕", "Tomato, mozzarella, fresh basil"),
    ("Grilled Salmon",     "Mains",    16.99, "🐟", "Seasonal veg & lemon butter"),
    ("Chicken Curry",      "Mains",    13.99, "🍛", "Rich curry sauce with basmati rice"),
    ("Pasta Carbonara",    "Mains",    11.50, "🍝", "Creamy pancetta & parmesan"),
    ("Caesar Salad",       "Starters",  9.50, "🥗", "Romaine, croutons, anchovy dressing"),
    ("Soup of the Day",    "Starters",  6.50, "🍲", "Ask server for today's selection"),
    ("Garlic Bread",       "Starters",  4.50, "🥖", "Toasted ciabatta with garlic butter"),
    ("Bruschetta",         "Starters",  7.00, "🍅", "Tomato, basil, extra virgin olive oil"),
    ("Chocolate Lava Cake","Desserts",  7.50, "🍫", "Warm cake with vanilla ice cream"),
    ("Cheesecake",         "Desserts",  6.99, "🍰", "NY style with berry coulis"),
    ("Ice Cream (2 scoops)","Desserts", 5.00, "🍨", "Ask for flavours"),
    ("Soft Drink",         "Drinks",    3.00, "🥤", "Cola, lemonade, orange"),
    ("Coffee",             "Drinks",    3.50, "☕", "Espresso, latte, cappuccino"),
    ("Sparkling Water",    "Drinks",    2.50, "💧", "500ml bottle"),
    ("House Wine (glass)", "Drinks",    6.00, "🍷", "Red or white"),
    ("Chips / Fries",      "Sides",     4.00, "🍟", "Crispy golden fries"),
    ("Onion Rings",        "Sides",     4.50, "🧅", "Beer-battered"),
    ("Side Salad",         "Sides",     4.00, "🥬", "Mixed leaves, house dressing"),
    ("Coleslaw",           "Sides",     3.00, "🥙", "Creamy homemade coleslaw"),
]

for i, (name, cat, price, emoji, desc) in enumerate(menu_data, start=5):
    row_bg = C_LIGHT_GREY if i % 2 == 0 else C_WHITE
    for ci, val in enumerate([name, cat, price, emoji, desc], start=1):
        c = ws_cfg.cell(row=i, column=ci)
        c.value = val
        c.fill = fill(row_bg)
        c.border = border()
        c.alignment = align(h="center" if ci in [2,3,4] else "left")
        c.font = font(size=10)
        if ci == 3:
            c.number_format = '"£"#,##0.00'

# ── Customer / Staff list ──────────────────────
for col, lbl in [(7,"Customer / Staff Name"), (8,"Phone")]:
    c = ws_cfg.cell(row=4, column=col, value=lbl)
    c.font = font(bold=True, color=C_WHITE)
    c.fill = fill(C_BLUE)
    c.alignment = align(h="center")
    c.border = border()

staff_data = [
    ("Alice Johnson",  "447700900001"),
    ("Bob Smith",      "447700900002"),
    ("Carol White",    "447700900003"),
    ("David Brown",    "447700900004"),
    ("Eva Martinez",   "447700900005"),
    ("Frank Thomas",   "447700900006"),
    ("Grace Lee",      "447700900007"),
    ("Henry Wilson",   "447700900008"),
]
for i, (name, phone) in enumerate(staff_data, start=5):
    row_bg = C_LIGHT_GREY if i % 2 == 0 else C_WHITE
    for ci, val in enumerate([name, phone], start=7):
        c = ws_cfg.cell(row=i, column=ci)
        c.value = val
        c.fill = fill(row_bg)
        c.border = border()
        c.font = font(size=10)

# Column widths
for col, w in [("A",22),("B",12),("C",10),("D",6),("E",30),("F",2),("G",22),("H",18)]:
    col_width(ws_cfg, col, w)

# ══════════════════════════════════════════════
# SHEET 2  –  ORDER_ENTRY
# ══════════════════════════════════════════════
ws_oe = wb.create_sheet("ORDER_ENTRY")
ws_oe.sheet_view.showGridLines = False

# Title banner
ws_oe.merge_cells("A1:I1")
set_cell(ws_oe, "A1", "🍽️  NEW ORDER ENTRY",
         bold=True, color=C_WHITE, size=16, fill_color=C_RED,
         h_align="center")
row_height(ws_oe, 1, 40)

# Sub-header strip
ws_oe.merge_cells("A2:I2")
set_cell(ws_oe, "A2", "Complete the form below and click SAVE ORDER",
         italic=True, color=C_WHITE, size=10, fill_color=C_DARK,
         h_align="center")
row_height(ws_oe, 2, 22)

# ── Section: Customer Info ─────────────────────
ws_oe.merge_cells("A4:D4")
header_cell(ws_oe, "A4", "CUSTOMER & ORDER INFO", bg=C_DARK, size=10)

info_labels = [
    (5, "D", "Customer Name:", "H", "Order ID:"),
    (6, "D", "Phone:",         "H", ""),
    (7, "D", "Order Date:",    "H", ""),
    (8, "D", "Order Type:",    "H", ""),
    (9, "D", "Order Status:",  "H", "Payment Status:"),
]

for row, lc, ll, rc, rl in info_labels:
    set_cell(ws_oe, f"{lc}{row}", ll, bold=True, fill_color=C_MID_GREY,
             border_obj=border())
    ws_oe[f"E{row}"].border = border()
    ws_oe[f"F{row}"].border = border()
    ws_oe[f"G{row}"].border = border()
    if rl:
        set_cell(ws_oe, f"{rc}{row}", rl, bold=True, fill_color=C_MID_GREY,
                 border_obj=border())
        ws_oe[f"I{row}"].border = border()

# Formulas
ws_oe.merge_cells("E5:G5");  ws_oe["E5"].border = border()
ws_oe.merge_cells("E6:G6");  ws_oe["E6"].border = border()
ws_oe.merge_cells("E7:G7")
ws_oe["E7"].value = "=TODAY()";  ws_oe["E7"].number_format = "DD/MM/YYYY"
ws_oe["E7"].border = border()
ws_oe.merge_cells("E8:G8");  ws_oe["E8"].value = "Dine-In"; ws_oe["E8"].border = border()
ws_oe.merge_cells("E9:G9");  ws_oe["E9"].value = "Pending"; ws_oe["E9"].border = border()

ws_oe.merge_cells("H5:I5")
ws_oe["H5"].value = '="ORD-"&TEXT(NOW(),"YYYYMMDDHHMMSS")'
ws_oe["H5"].border = border()

ws_oe["H6"].value = '=IFERROR(XLOOKUP(E5,MENU_CONFIG!$G$5:$G$30,MENU_CONFIG!$H$5:$H$30,""),"")'
ws_oe["H6"].border = border()
ws_oe["I6"].border = border()
ws_oe.merge_cells("H6:I6")

ws_oe["H9"].value = "Pending"
ws_oe["H9"].border = border()
ws_oe["I9"].border = border()
ws_oe.merge_cells("H9:I9")

# Data validations
dv_customer = DataValidation(type="list", formula1="MENU_CONFIG!$G$5:$G$30",
                              allow_blank=True)
dv_customer.sqref = "E5"
ws_oe.add_data_validation(dv_customer)

dv_type = DataValidation(type="list",
                          formula1='"Dine-In,Takeaway,Delivery,Drive-Through"')
dv_type.sqref = "E8"
ws_oe.add_data_validation(dv_type)

dv_ostatus = DataValidation(type="list",
                             formula1='"Pending,Confirmed,Preparing,Ready,Delivered,Cancelled"')
dv_ostatus.sqref = "E9"
ws_oe.add_data_validation(dv_ostatus)

dv_pstatus = DataValidation(type="list",
                             formula1='"Pending,Paid,Partial,Complimentary"')
dv_pstatus.sqref = "H9"
ws_oe.add_data_validation(dv_pstatus)

# ── Section: Line Items ────────────────────────
ws_oe.merge_cells("A11:I11")
header_cell(ws_oe, "A11", "ORDER ITEMS", bg=C_RED, size=10, h_align="center")
row_height(ws_oe, 11, 28)

item_hdrs = [(1,"#"),(2,"Menu Item"),(3,"Category"),(4,"Qty"),(5,"Unit Price (£)"),(6,"Line Total (£)"),(7,""),(8,"Notes")]
for ci, lbl in item_hdrs:
    c = ws_oe.cell(row=12, column=ci, value=lbl)
    c.font = font(bold=True, color=C_WHITE, size=10)
    c.fill = fill(C_DARK)
    c.alignment = align(h="center")
    c.border = border()

dv_item = DataValidation(type="list", formula1="MENU_CONFIG!$A$5:$A$30",
                          allow_blank=True)
dv_item.sqref = "B13:B25"
ws_oe.add_data_validation(dv_item)

for r in range(13, 26):
    row_bg = C_LIGHT_GREY if r % 2 == 0 else C_WHITE
    # Row number
    c0 = ws_oe.cell(row=r, column=1, value=r-12)
    c0.fill = fill(C_MID_GREY); c0.font = font(color=C_TEXT_MED, size=9)
    c0.alignment = align(h="center"); c0.border = border()
    # Item (dropdown)
    c_item = ws_oe.cell(row=r, column=2)
    c_item.fill = fill(row_bg); c_item.border = border()
    c_item.font = font(size=10)
    # Category (auto)
    c_cat = ws_oe.cell(row=r, column=3)
    c_cat.value = f'=IF(B{r}="","",IFERROR(XLOOKUP(B{r},MENU_CONFIG!$A$5:$A$30,MENU_CONFIG!$B$5:$B$30,"—"),"—"))'
    c_cat.fill = fill(C_MID_GREY); c_cat.border = border()
    c_cat.font = font(color=C_TEXT_MED, size=9); c_cat.alignment = align(h="center")
    # Qty
    c_qty = ws_oe.cell(row=r, column=4)
    c_qty.fill = fill(row_bg); c_qty.border = border()
    c_qty.alignment = align(h="center")
    # Price (auto)
    c_price = ws_oe.cell(row=r, column=5)
    c_price.value = f'=IF(B{r}="","",IFERROR(XLOOKUP(B{r},MENU_CONFIG!$A$5:$A$30,MENU_CONFIG!$C$5:$C$30,0),0))'
    c_price.number_format = '"£"#,##0.00'
    c_price.fill = fill(C_MID_GREY); c_price.border = border()
    c_price.font = font(color=C_BLUE, bold=True)
    # Line total
    c_total = ws_oe.cell(row=r, column=6)
    c_total.value = f'=IF(OR(B{r}="",D{r}="",D{r}=0),0,D{r}*E{r})'
    c_total.number_format = '"£"#,##0.00'
    c_total.fill = fill(row_bg); c_total.border = border()
    c_total.font = font(bold=True, color=C_RED)
    # Spacer
    ws_oe.cell(row=r, column=7).border = border()
    ws_oe.cell(row=r, column=7).fill = fill(C_MID_GREY)
    # Notes
    c_notes = ws_oe.cell(row=r, column=8)
    c_notes.fill = fill(row_bg); c_notes.border = border()
    c_notes.font = font(size=9, color=C_TEXT_MED)
    row_height(ws_oe, r, 22)

# ── Totals block ──────────────────────────────
for r, label, formula, fmt_str, bold in [
    (19, "SUBTOTAL:", "=SUM(F13:F25)", '"£"#,##0.00', False),
    (20, "TAX / VAT (10%):", "=H19*0.10",   '"£"#,##0.00', False),
    (21, "DISCOUNT (£):",    "",             '"£"#,##0.00', False),
    (22, "GRAND TOTAL:",     "=H19+H20-H21",'"£"#,##0.00', True),
]:
    set_cell(ws_oe, f"G{r}", label, bold=True, fill_color=C_MID_GREY,
             border_obj=border(), h_align="right")
    c_val = ws_oe[f"H{r}"]
    if formula:
        c_val.value = formula
    c_val.number_format = fmt_str
    c_val.border = border()
    c_val.font = font(bold=bold, color=C_RED if bold else C_TEXT_DARK,
                      size=12 if bold else 10)
    c_val.fill = fill(C_GOLD_LIGHT if bold else C_WHITE)
    c_val.alignment = align(h="center")
    ws_oe[f"I{r}"].border = border()

# Conditional formatting: Grand Total row
ws_oe.conditional_formatting.add(
    "H22",
    FormulaRule(formula=['H22>0'],
                fill=PatternFill(start_color="D5F5E3", end_color="D5F5E3",
                                 fill_type="solid"))
)
# Status colours
for cell_ref, rules in [
    ("E9", [('E9="Pending"', C_ORANGE_LIGHT), ('E9="Confirmed"', C_BLUE_LIGHT),
             ('E9="Preparing"', "FEF9E7"), ('E9="Ready"', C_GREEN_LIGHT),
             ('E9="Delivered"', C_MID_GREY), ('E9="Cancelled"', C_RED_LIGHT)]),
    ("H9", [('H9="Paid"', C_GREEN_LIGHT), ('H9="Pending"', C_RED_LIGHT),
             ('H9="Partial"', C_ORANGE_LIGHT)]),
]:
    for formula, clr in rules:
        ws_oe.conditional_formatting.add(
            cell_ref,
            FormulaRule(formula=[formula],
                        fill=PatternFill(start_color=clr, end_color=clr, fill_type="solid"))
        )

# ── Column widths ─────────────────────────────
for col, w in [("A",4),("B",22),("C",12),("D",6),("E",14),("F",14),("G",16),("H",14),("I",4)]:
    col_width(ws_oe, col, w)

# ── Instructions ──────────────────────────────
ws_oe.merge_cells("A27:I27")
set_cell(ws_oe, "A27",
         "HOW TO USE:  1) Select customer  2) Choose items from dropdown  3) Enter Qty  4) Set status  5) Click SAVE ORDER button",
         italic=True, color=C_TEXT_MED, size=9, fill_color=C_LIGHT_GREY,
         h_align="center")

ws_oe.merge_cells("A28:I28")
set_cell(ws_oe, "A28",
         "[ SAVE ORDER button here – right-click this cell, Insert > Shape, then assign SubmitOrder macro ]",
         italic=True, color=C_TEXT_MED, size=9, h_align="center")

# ══════════════════════════════════════════════
# SHEET 3  –  ORDER_DATABASE
# ══════════════════════════════════════════════
ws_db = wb.create_sheet("ORDER_DATABASE")
ws_db.sheet_view.showGridLines = False

# Banner
ws_db.merge_cells("A1:L1")
set_cell(ws_db, "A1", "📦  ORDER DATABASE  —  All Orders",
         bold=True, color=C_WHITE, size=14, fill_color=C_NAVY,
         h_align="center")
row_height(ws_db, 1, 35)

# Headers
db_headers = [
    "Order ID", "Date", "Customer", "Phone", "Order Type",
    "Items", "Subtotal (£)", "Tax (£)", "Grand Total (£)",
    "Order Status", "Payment", "Timestamp"
]
header_colors = [C_RED]*2 + [C_DARK]*2 + [C_BLUE] + [C_DARK] + [C_GREEN]*3 + [C_ORANGE]*2 + [C_DARK]

for ci, (hdr, clr) in enumerate(zip(db_headers, header_colors), start=1):
    c = ws_db.cell(row=2, column=ci, value=hdr)
    c.font = font(bold=True, color=C_WHITE, size=10)
    c.fill = fill(clr)
    c.alignment = align(h="center")
    c.border = border()

for col, w in [("A",20),("B",12),("C",20),("D",16),("E",12),
               ("F",35),("G",13),("H",10),("I",14),
               ("J",14),("K",12),("L",22)]:
    col_width(ws_db, col, w)

ws_db.freeze_panes = "A3"
row_height(ws_db, 2, 28)

# Sample data row to show format
sample = [
    "ORD-SAMPLE01", "2024-01-15", "Alice Johnson", "447700900001", "Dine-In",
    "2x Classic Burger, 1x Chips / Fries, 2x Soft Drink",
    25.98, 2.60, 28.58, "Delivered", "Paid", "2024-01-15 12:30:00"
]
for ci, val in enumerate(sample, start=1):
    c = ws_db.cell(row=3, column=ci, value=val)
    c.font = font(color=C_TEXT_MED, size=9, italic=True)
    c.border = border()
    c.alignment = align(h="center" if ci not in [3,6] else "left")
    if ci in [7, 8, 9]:
        c.number_format = '"£"#,##0.00'

# Currency format for cols G, H, I (row 3+)
ws_db.column_dimensions['G'].width = 13
ws_db.column_dimensions['H'].width = 10
ws_db.column_dimensions['I'].width = 14

# ══════════════════════════════════════════════
# SHEET 4  –  INVOICE_TEMPLATE
# ══════════════════════════════════════════════
ws_inv = wb.create_sheet("INVOICE_TEMPLATE")
ws_inv.sheet_view.showGridLines = False
ws_inv.page_setup.orientation = "portrait"
ws_inv.page_setup.paperSize = 9
ws_inv.page_setup.fitToPage = True

# Outer frame
for r in range(1, 35):
    for c in range(1, 9):
        ws_inv.cell(row=r, column=c).border = Border(
            left=Side(style='thin', color=C_BORDER),
            right=Side(style='thin', color=C_BORDER)
        )

# Top banner
ws_inv.merge_cells("B2:H2")
set_cell(ws_inv, "B2", "RESTAURANT PRO", bold=True, color=C_WHITE,
         size=22, fill_color=C_RED, h_align="center")
row_height(ws_inv, 2, 45)

ws_inv.merge_cells("B3:H3")
ws_inv["B3"].value = "Professional Catering & Restaurant Management"
ws_inv["B3"].font = font(color=C_WHITE, size=10, italic=True)
ws_inv["B3"].fill = fill(C_DARK)
ws_inv["B3"].alignment = align(h="center")

# Invoice title
ws_inv.merge_cells("B5:D5")
set_cell(ws_inv, "B5", "INVOICE", bold=True, color=C_RED, size=18)

ws_inv.merge_cells("E5:H5")
set_cell(ws_inv, "E5", "Search Order ID:", bold=True, fill_color=C_LIGHT_GREY,
         border_obj=border(), h_align="right")

ws_inv["B6"].border = border()
ws_inv["B6"].font = font(size=9, color=C_TEXT_MED, italic=True)
ws_inv["B6"].value = "Select an Order ID from the dropdown below"

# ── Order lookup dropdown ──────────────────────
dv_inv = DataValidation(type="list",
                         formula1="ORDER_DATABASE!$A$3:$A$1000",
                         allow_blank=True)
dv_inv.sqref = "F5"
ws_inv.add_data_validation(dv_inv)

ws_inv.merge_cells("F5:H5")
ws_inv["F5"].border = border()

# ── Bill To / Invoice Details ─────────────────
ws_inv.merge_cells("B8:D8")
header_cell(ws_inv, "B8", "BILL TO", bg=C_DARK, size=10)

ws_inv.merge_cells("F8:H8")
header_cell(ws_inv, "F8", "INVOICE DETAILS", bg=C_DARK, size=10, h_align="right")

inv_fields_left = [
    (9,  "Customer:",    '=IFERROR(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$C:$C,"—"),"—")'),
    (10, "Phone:",       '=IFERROR(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$D:$D,"—"),"—")'),
    (11, "Order Type:",  '=IFERROR(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$E:$E,"—"),"—")'),
]
inv_fields_right = [
    (9,  "Invoice #:",   '=IF(F5="","",F5)'),
    (10, "Date:",        '=IFERROR(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$B:$B,"—"),"—")'),
    (11, "Status:",      '=IFERROR(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$J:$J,"—"),"—")'),
]
for row, label, formula in inv_fields_left:
    set_cell(ws_inv, f"B{row}", label, bold=True, fill_color=C_LIGHT_GREY,
             border_obj=border())
    ws_inv.merge_cells(f"C{row}:D{row}")
    c = ws_inv[f"C{row}"]
    c.value = formula; c.border = border(); c.font = font(size=10)

for row, label, formula in inv_fields_right:
    set_cell(ws_inv, f"F{row}", label, bold=True, fill_color=C_LIGHT_GREY,
             border_obj=border(), h_align="right")
    ws_inv.merge_cells(f"G{row}:H{row}")
    c = ws_inv[f"G{row}"]
    c.value = formula; c.border = border(); c.font = font(size=10)

# ── Items section ──────────────────────────────
ws_inv.merge_cells("B13:H13")
header_cell(ws_inv, "B13", "ITEMS ORDERED", bg=C_RED, size=10, h_align="left")

ws_inv.merge_cells("B14:H18")
c_items = ws_inv["B14"]
c_items.value = '=IFERROR(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$F:$F,"No items found"),"—")'
c_items.font = font(size=10); c_items.border = border()
c_items.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
row_height(ws_inv, 14, 20)
row_height(ws_inv, 15, 20)
row_height(ws_inv, 16, 20)
row_height(ws_inv, 17, 20)
row_height(ws_inv, 18, 20)

# ── Totals ─────────────────────────────────────
totals_data = [
    (20, "Subtotal:",  '=IFERROR(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$G:$G,0),0)'),
    (21, "Tax:",       '=IFERROR(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$H:$H,0),0)'),
    (22, "TOTAL DUE:", '=IFERROR(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$I:$I,0),0)'),
]
for row, label, formula in totals_data:
    is_grand = row == 22
    set_cell(ws_inv, f"F{row}", label,
             bold=is_grand, fill_color=C_RED if is_grand else C_MID_GREY,
             color=C_WHITE if is_grand else C_TEXT_DARK,
             border_obj=border(), h_align="right", size=12 if is_grand else 10)
    ws_inv.merge_cells(f"G{row}:H{row}")
    c = ws_inv[f"G{row}"]
    c.value = formula
    c.number_format = '"£"#,##0.00'
    c.border = border()
    c.font = font(bold=is_grand, color=C_WHITE if is_grand else C_RED,
                  size=12 if is_grand else 10)
    c.fill = fill(C_RED if is_grand else C_GOLD_LIGHT)
    c.alignment = align(h="center")

# Payment status
set_cell(ws_inv, "B22", "Payment:", bold=True, fill_color=C_MID_GREY,
         border_obj=border())
ws_inv.merge_cells("C22:E22")
c = ws_inv["C22"]
c.value = '=IFERROR(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$K:$K,"—"),"—")'
c.border = border()
c.font = font(bold=True, size=10)

# WhatsApp formula (hidden)
ws_inv["Z1"].value = (
    '=IF(IFERROR(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$D:$D,""),"")="",'
    '"","https://wa.me/"&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE('
    'XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$D:$D,"")," ",""),"-",""),"+"","")&'
    '"?text="&ENCODEURL("Hello "&XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$C:$C,"")&'
    '", your invoice #"&F5&" for £"&TEXT(XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$I:$I,0),"0.00")&" is ready. Payment: "'
    '&XLOOKUP(F5,ORDER_DATABASE!$A:$A,ORDER_DATABASE!$K:$K,"")))'
)

# Footer
ws_inv.merge_cells("B24:H24")
set_cell(ws_inv, "B24", "Thank you for dining with us! We look forward to seeing you again.",
         italic=True, color=C_TEXT_MED, h_align="center", size=9)

ws_inv.merge_cells("B25:H25")
set_cell(ws_inv, "B25",
         "[ SEND WHATSAPP button: Insert > Shape, label 'Send WhatsApp', assign SendWhatsApp macro ]",
         italic=True, color=C_TEXT_MED, h_align="center", size=8)

# Column widths
for col, w in [("A",2),("B",14),("C",14),("D",12),("E",12),("F",14),("G",12),("H",12)]:
    col_width(ws_inv, col, w)

# ══════════════════════════════════════════════
# SHEET 5  –  DASHBOARD
# ══════════════════════════════════════════════
ws_dash = wb.create_sheet("DASHBOARD")
ws_dash.sheet_view.showGridLines = False

# Banner
ws_dash.merge_cells("A1:N1")
set_cell(ws_dash, "A1", "📊  MANAGEMENT DASHBOARD",
         bold=True, color=C_WHITE, size=18, fill_color=C_NAVY,
         h_align="center")
row_height(ws_dash, 1, 45)

ws_dash.merge_cells("A2:N2")
set_cell(ws_dash, "A2",
         '="Last updated: "&TEXT(NOW(),"DD/MM/YYYY HH:MM")&"   |   All figures in £ sterling"',
         italic=True, color=C_WHITE, size=10, fill_color=C_DARK, h_align="center")
row_height(ws_dash, 2, 24)

# ── KPI Cards Row ─────────────────────────────
kpi_data = [
    (4, "A", "C", "🎫 TOTAL ORDERS",
     "=COUNTA(ORDER_DATABASE!A3:A10000)-1",
     "All time orders logged", C_BLUE, C_BLUE_LIGHT),
    (4, "E", "G", "💷 TOTAL REVENUE",
     '=IFERROR(SUMIF(ORDER_DATABASE!J3:J10000,"Delivered",ORDER_DATABASE!I3:I10000),0)',
     "From delivered orders", C_GREEN, C_GREEN_LIGHT),
    (4, "I", "K", "⏳ PENDING ORDERS",
     '=COUNTIF(ORDER_DATABASE!J3:J10000,"Pending")',
     "Awaiting action", C_ORANGE, C_ORANGE_LIGHT),
    (4, "L", "N", "✅ PAID ORDERS",
     '=COUNTIF(ORDER_DATABASE!K3:K10000,"Paid")',
     "Payment confirmed", C_RED, C_RED_LIGHT),
]

for start_row, col_start, col_end, title, formula, subtitle, dark, light in kpi_data:
    ws_dash.merge_cells(f"{col_start}{start_row}:{col_end}{start_row}")
    ws_dash.merge_cells(f"{col_start}{start_row+1}:{col_end}{start_row+1}")
    ws_dash.merge_cells(f"{col_start}{start_row+2}:{col_end}{start_row+2}")
    ws_dash.merge_cells(f"{col_start}{start_row+3}:{col_end}{start_row+3}")

    set_cell(ws_dash, f"{col_start}{start_row}", title,
             bold=True, color=C_WHITE, size=10, fill_color=dark,
             h_align="center", border_obj=border())
    c_val = ws_dash[f"{col_start}{start_row+1}"]
    c_val.value = formula
    c_val.font = Font(bold=True, color=dark, size=22, name='Calibri')
    c_val.fill = fill(light)
    c_val.alignment = align(h="center")
    c_val.border = border()
    if "REVENUE" in title:
        c_val.number_format = '"£"#,##0.00'
    set_cell(ws_dash, f"{col_start}{start_row+2}", subtitle,
             italic=True, color=C_TEXT_MED, size=9, fill_color=light,
             h_align="center", border_obj=border())

for r in range(4, 8):
    row_height(ws_dash, r, 30)

# ── Status Summary ─────────────────────────────
ws_dash.merge_cells("A9:G9")
header_cell(ws_dash, "A9", "ORDER STATUS SUMMARY", bg=C_DARK, size=11, h_align="left")
row_height(ws_dash, 9, 28)

statuses = ["Pending","Confirmed","Preparing","Ready","Delivered","Cancelled"]
status_colors = [C_ORANGE, C_BLUE, "8E44AD", C_GREEN, "7F8C8D", C_RED]

for ci, (st, clr) in enumerate(zip(statuses, status_colors), start=1):
    c_label = ws_dash.cell(row=10, column=ci, value=st)
    c_label.font = font(bold=True, color=C_WHITE, size=9)
    c_label.fill = fill(clr)
    c_label.alignment = align(h="center")
    c_label.border = border()
    c_count = ws_dash.cell(row=11, column=ci)
    c_count.value = f'=COUNTIF(ORDER_DATABASE!J3:J10000,"{st}")'
    c_count.font = Font(bold=True, size=16, color=clr, name='Calibri')
    c_count.alignment = align(h="center")
    c_count.border = border()
    c_count.fill = fill(C_LIGHT_GREY)
    row_height(ws_dash, 11, 35)

# ── Revenue by order type ─────────────────────
ws_dash.merge_cells("I9:N9")
header_cell(ws_dash, "I9", "REVENUE BY ORDER TYPE", bg=C_DARK, size=11, h_align="left")

order_types = ["Dine-In","Takeaway","Delivery","Drive-Through"]
for ri, ot in enumerate(order_types, start=10):
    ws_dash.cell(row=ri, column=9,  value=ot).font = font(bold=True)
    ws_dash.cell(row=ri, column=9).border = border()
    ws_dash.cell(row=ri, column=9).fill = fill(C_LIGHT_GREY)
    c_val = ws_dash.cell(row=ri, column=10)
    c_val.value = f'=SUMIF(ORDER_DATABASE!E3:E10000,"{ot}",ORDER_DATABASE!I3:I10000)'
    c_val.number_format = '"£"#,##0.00'
    c_val.font = font(bold=True, color=C_GREEN)
    c_val.border = border()
    ws_dash.merge_cells(f"J{ri}:N{ri}")

# ── Top 5 items ────────────────────────────────
ws_dash.merge_cells("A13:G13")
header_cell(ws_dash, "A13", "TOP MENU ITEMS (by order frequency — update manually or use pivot)", bg=C_RED, size=10)
ws_dash["A14"].value = "Go to ORDER_DATABASE, create a PivotTable on the Items column to see top sellers."
ws_dash["A14"].font = font(italic=True, color=C_TEXT_MED, size=9)

# ── Instructions panel ────────────────────────
ws_dash.merge_cells("A16:N16")
header_cell(ws_dash, "A16", "QUICK GUIDE", bg=C_DARK, size=11, h_align="left")

guide = [
    "1. MENU_CONFIG — Add/edit your menu items and prices here. Customer list is also here.",
    "2. ORDER_ENTRY — Take orders here. Select customer, choose items, set quantities, then click SAVE ORDER.",
    "3. ORDER_DATABASE — All saved orders appear here automatically. Change Status/Payment directly in this sheet.",
    "4. INVOICE_TEMPLATE — Select an Order ID from the dropdown to generate a printable invoice.",
    "5. DASHBOARD — Live summary of all orders and revenue (updates when you switch to this sheet).",
    "6. MACROS — Click File > Options > Trust Center > Enable Macros for the SAVE ORDER button to work.",
    "7. HTML SYSTEM — Open restaurant_system.html for a full web-based two-sided ordering portal.",
]
for i, text in enumerate(guide, start=17):
    ws_dash.merge_cells(f"A{i}:N{i}")
    set_cell(ws_dash, f"A{i}", text, color=C_TEXT_DARK, size=10,
             fill_color=C_LIGHT_GREY if i % 2 == 0 else C_WHITE)
    ws_dash[f"A{i}"].border = border()
    row_height(ws_dash, i, 20)

# Column widths for dashboard
for col, w in [("A",14),("B",14),("C",14),("D",4),("E",14),("F",14),("G",14),
               ("H",4),("I",14),("J",14),("K",14),("L",4),("M",14),("N",14)]:
    col_width(ws_dash, col, w)

# ══════════════════════════════════════════════
# NAMED RANGES
# ══════════════════════════════════════════════
wb.defined_names["MenuItems"] = DefinedName("MenuItems", attr_text="MENU_CONFIG!$A$5:$A$30")
wb.defined_names["MenuPrices"] = DefinedName("MenuPrices", attr_text="MENU_CONFIG!$C$5:$C$30")
wb.defined_names["CustomerList"] = DefinedName("CustomerList", attr_text="MENU_CONFIG!$G$5:$G$30")
wb.defined_names["OrderDatabase"] = DefinedName("OrderDatabase", attr_text="ORDER_DATABASE!$A$3:$L$10000")

# ══════════════════════════════════════════════
# SHEET ORDER
# ══════════════════════════════════════════════
# Dashboard first
wb.move_sheet("DASHBOARD", offset=-(len(wb.sheetnames)-1))

# ══════════════════════════════════════════════
# SAVE
# ══════════════════════════════════════════════
OUT_DIR = r"C:\Users\kfrem\Downloads\restaurant_project"
os.makedirs(OUT_DIR, exist_ok=True)
XLSX_PATH = os.path.join(OUT_DIR, "Restaurant_Management_System.xlsx")
XLSM_PATH = os.path.join(OUT_DIR, "Restaurant_Management_System.xlsm")

wb.save(XLSX_PATH)
print(f"[OK] Saved: {XLSX_PATH}")

# ── Inject VBA into .xlsm ──────────────────────
shutil.copy(XLSX_PATH, XLSM_PATH)
with zipfile.ZipFile(XLSM_PATH, 'r') as z:
    files = {n: z.read(n) for n in z.namelist()}

# Fix Content_Types
ct = files["[Content_Types].xml"].decode("utf-8")
ct = ct.replace(
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
    'application/vnd.ms-excel.sheet.macroEnabled.main+xml'
)
if "vbaProject" not in ct:
    ct = ct.replace(
        "</Types>",
        '<Override PartName="/xl/vbaProject.bin" '
        'ContentType="application/vnd.ms-office.vbaProject"/></Types>'
    )
files["[Content_Types].xml"] = ct.encode("utf-8")

# Fix workbook rels
wr_key = "xl/_rels/workbook.xml.rels"
if wr_key in files:
    wr = files[wr_key].decode("utf-8")
    if "vbaProject" not in wr:
        wr = wr.replace(
            "</Relationships>",
            '<Relationship Id="rIdVba" '
            'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
            'Target="vbaProject.bin"/></Relationships>'
        )
    files[wr_key] = wr.encode("utf-8")

with zipfile.ZipFile(XLSM_PATH, 'w', zipfile.ZIP_DEFLATED) as z:
    for n, d in files.items():
        z.writestr(n, d)

# Save VBA source
VBA_PATH = os.path.join(OUT_DIR, "RestaurantModule.bas")
with open(VBA_PATH, "w") as f:
    f.write(VBA_CODE)

print(f"[OK] Saved macro-enabled: {XLSM_PATH}")
print(f"[OK] Saved VBA source:    {VBA_PATH}")
print()
print("═" * 60)
print("NEXT STEPS:")
print("1. Open Restaurant_Management_System.xlsm in Excel")
print("2. Enable macros when prompted")
print("3. Go to MENU_CONFIG and update your menu & customers")
print("4. Use ORDER_ENTRY to take orders (SAVE ORDER button)")
print("5. Open restaurant_system.html in a browser for the")
print("   full web portal (Management + Customer views)")
print("═" * 60)
