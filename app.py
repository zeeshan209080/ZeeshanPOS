from flask import Flask, render_template, request, jsonify, session, redirect
from datetime import datetime
import sqlite3
import os
import json
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    EXCEL_OK = True
except:
    EXCEL_OK = False

app = Flask(__name__)
app.secret_key = "zeeshan123"
SETTINGS_FILE = "settings.json"

def load_settings():
    default = {
        "shop_name": "ZEESHAN ELECTRIC STORE",
        "shop_address": "Railway Road, Nankana Sahib",
        "shop_phone": "0300-0000000",
        "shop_email": "",
        "sale_dir": "C:/ZeeshanPOS/SaleBills",
        "return_dir": "C:/ZeeshanPOS/ReturnBills",
        "excel_dir": "C:/ZeeshanPOS/Reports",
        "color_theme": "amber"
    }
    if os.path.exists(SETTINGS_FILE):
        with open(SETTINGS_FILE, "r") as f:
            saved = json.load(f)
            default.update(saved)
    return default

def save_settings_file(data):
    with open(SETTINGS_FILE, "w") as f:
        json.dump(data, f, indent=2)

def ensure_dirs(settings):
    for key in ["sale_dir", "return_dir", "excel_dir"]:
        try:
            os.makedirs(settings[key], exist_ok=True)
        except:
            pass

def get_db():
    conn = sqlite3.connect("shop.db")
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    cur = conn.cursor()
    cur.execute("""CREATE TABLE IF NOT EXISTS users(username TEXT PRIMARY KEY, password TEXT)""")
    cur.execute("""CREATE TABLE IF NOT EXISTS stock(name TEXT PRIMARY KEY, price REAL, qty INTEGER)""")
    cur.execute("""CREATE TABLE IF NOT EXISTS bills(bill_no TEXT PRIMARY KEY, customer TEXT, phone TEXT, total REAL, discount REAL DEFAULT 0, date TEXT)""")
    cur.execute("""CREATE TABLE IF NOT EXISTS bill_items(id INTEGER PRIMARY KEY AUTOINCREMENT, bill_no TEXT, item_name TEXT, qty INTEGER, price REAL, total REAL)""")
    cur.execute("""CREATE TABLE IF NOT EXISTS guarantees(bill_no TEXT PRIMARY KEY, customer TEXT, phone TEXT, item TEXT, guarantee_period TEXT, purchase_date TEXT, expiry_date TEXT, date TEXT)""")
    cur.execute("""CREATE TABLE IF NOT EXISTS returns(return_no TEXT PRIMARY KEY, original_bill TEXT, customer TEXT, reason TEXT, total REAL, date TEXT)""")
    cur.execute("""CREATE TABLE IF NOT EXISTS return_items(id INTEGER PRIMARY KEY AUTOINCREMENT, return_no TEXT, item_name TEXT, qty INTEGER, price REAL, total REAL)""")
    cur.execute("""CREATE TABLE IF NOT EXISTS counters(name TEXT PRIMARY KEY, value INTEGER)""")
    cur.execute("INSERT OR IGNORE INTO counters VALUES('sale_counter', 0)")
    cur.execute("INSERT OR IGNORE INTO counters VALUES('return_counter', 0)")
    cur.execute("INSERT OR IGNORE INTO counters VALUES('guarantee_counter', 0)")
    conn.commit()
    conn.close()

init_db()

def get_next_no(counter_name, prefix):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("UPDATE counters SET value = value + 1 WHERE name=?", (counter_name,))
    conn.commit()
    cur.execute("SELECT value FROM counters WHERE name=?", (counter_name,))
    num = cur.fetchone()[0]
    conn.close()
    return f"{prefix}-{str(num).zfill(4)}"

def thin_border():
    thin = Side(style="thin", color="DDDDDD")
    return Border(left=thin, right=thin, top=thin, bottom=thin)

def update_excel_report(bill_no, customer, phone, items, subtotal, discount, total, date_str, settings, is_update=False, old_total=0):
    if not EXCEL_OK:
        return
    try:
        excel_dir = settings.get("excel_dir", "C:/ZeeshanPOS/Reports")
        os.makedirs(excel_dir, exist_ok=True)
        now = datetime.now()
        year = now.strftime("%Y")
        excel_path = os.path.join(excel_dir, f"Sales_Report_{year}.xlsx")

        if os.path.exists(excel_path):
            wb = openpyxl.load_workbook(excel_path)
        else:
            wb = openpyxl.Workbook()
            if "Sheet" in wb.sheetnames:
                del wb["Sheet"]

        shop_name = settings.get("shop_name", "MY SHOP")
        month_name = now.strftime("%B_%Y")
        daily_sheet = f"Daily_{now.strftime('%d_%m_%Y')}"

        for sheet_name in [daily_sheet, month_name]:
            if sheet_name not in wb.sheetnames:
                ws = wb.create_sheet(sheet_name)
                period = now.strftime("%d-%m-%Y") if "Daily" in sheet_name else now.strftime("%B %Y")
                title = "DAILY SALES REPORT" if "Daily" in sheet_name else "MONTHLY SALES REPORT"
                setup_sale_sheet(ws, shop_name, period, title)
            else:
                ws = wb[sheet_name]

            if is_update:
                update_existing_row(ws, bill_no, customer, phone, items, subtotal, discount, total, date_str)
            else:
                append_sale_row(ws, bill_no, customer, phone, items, subtotal, discount, total, date_str)
            update_summary_row(ws)

        yr_sheet = f"Yearly_{year}"
        if yr_sheet not in wb.sheetnames:
            wy = wb.create_sheet(yr_sheet)
            setup_yearly_sheet(wy, shop_name, year)
        else:
            wy = wb[yr_sheet]

        if is_update:
            update_yearly_sheet(wy, now.strftime("%B"), total - old_total)
        else:
            update_yearly_sheet(wy, now.strftime("%B"), total)

        wb.save(excel_path)
    except Exception as e:
        print(f"Excel update error: {e}")

def update_existing_row(ws, bill_no, customer, phone, items, subtotal, discount, total, date_str):
    for row in ws.iter_rows(min_row=4):
        if row[1].value == bill_no:
            item_str = ", ".join([f"{i['name']}(x{i['qty']})" for i in items])
            row[2].value = customer
            row[3].value = phone
            row[4].value = item_str
            row[5].value = subtotal
            row[6].value = discount
            row[7].value = total
            row[8].value = date_str + " (Updated)"
            return
    append_sale_row(ws, bill_no, customer, phone, items, subtotal, discount, total, date_str)

def setup_sale_sheet(ws, shop_name, period, title):
    title_fill = PatternFill("solid", fgColor="FF6F00")
    col_fill = PatternFill("solid", fgColor="FF8F00")
    white = Font(color="FFFFFF", bold=True)

    ws.merge_cells("A1:I1")
    ws["A1"] = shop_name
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    ws["A1"].fill = PatternFill("solid", fgColor="1A1A1A")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:I2")
    ws["A2"] = f"{title} — {period}"
    ws["A2"].font = Font(color="FFFFFF", bold=True, size=11)
    ws["A2"].fill = PatternFill("solid", fgColor="333333")
    ws["A2"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[2].height = 22

    headers = ["#", "Bill No", "Customer", "Phone", "Items", "Subtotal", "Discount", "Net Total", "Date/Time"]
    for i, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=i, value=h)
        cell.fill = col_fill
        cell.font = white
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border()

    widths = [5, 14, 18, 14, 35, 12, 10, 12, 20]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[3].height = 20
    ws.freeze_panes = "A4"

def append_sale_row(ws, bill_no, customer, phone, items, subtotal, discount, total, date_str):
    next_row = 4
    for row in ws.iter_rows(min_row=4):
        if row[0].value is not None and str(row[0].value) == "TOTAL SUMMARY":
            break
        if row[0].value is None and row[1].value is None:
            break
        next_row += 1

    item_str = ", ".join([f"{i['name']}(x{i['qty']})" for i in items])
    row_num = next_row - 3
    light_fill = PatternFill("solid", fgColor="FFF8E1") if row_num % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")

    values = [row_num, bill_no, customer, phone, item_str, subtotal, discount, total, date_str]
    for i, val in enumerate(values, 1):
        cell = ws.cell(row=next_row, column=i, value=val)
        cell.fill = light_fill
        cell.border = thin_border()
        cell.alignment = Alignment(horizontal="center" if i in [1,6,7,8] else "left")
        if i in [6, 7, 8]:
            cell.number_format = '#,##0.00'

def update_summary_row(ws):
    last_row = 3
    summary_row_idx = None
    for row in ws.iter_rows(min_row=4):
        if row[0].value is not None and str(row[0].value) == "TOTAL SUMMARY":
            summary_row_idx = row[0].row
            break
        if row[0].value is not None or row[1].value is not None:
            last_row = row[0].row

    if summary_row_idx:
        ws.delete_rows(summary_row_idx)

    summary_row = last_row + 2
    total_fill = PatternFill("solid", fgColor="1B5E20")
    white_bold = Font(color="FFFFFF", bold=True, size=11)

    ws.merge_cells(f"A{summary_row}:E{summary_row}")
    ws[f"A{summary_row}"] = "TOTAL SUMMARY"
    ws[f"A{summary_row}"].fill = total_fill
    ws[f"A{summary_row}"].font = white_bold
    ws[f"A{summary_row}"].alignment = Alignment(horizontal="center")

    for col_idx, formula_col in [(6, "F"), (7, "G"), (8, "H")]:
        cell = ws.cell(row=summary_row, column=col_idx)
        cell.value = f"=SUM({formula_col}4:{formula_col}{last_row})"
        cell.fill = total_fill
        cell.font = white_bold
        cell.alignment = Alignment(horizontal="center")
        cell.number_format = '#,##0.00'
    ws.cell(row=summary_row, column=9).fill = total_fill

def setup_yearly_sheet(ws, shop_name, year):
    ws.merge_cells("A1:C1")
    ws["A1"] = shop_name
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    ws["A1"].fill = PatternFill("solid", fgColor="1A1A1A")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:C2")
    ws["A2"] = f"YEARLY SALES SUMMARY — {year}"
    ws["A2"].font = Font(color="FFFFFF", bold=True, size=11)
    ws["A2"].fill = PatternFill("solid", fgColor="333333")
    ws["A2"].alignment = Alignment(horizontal="center")

    for i, h in enumerate(["Month", "Total Sales (Rs.)", "Last Updated"], 1):
        cell = ws.cell(row=3, column=i, value=h)
        cell.fill = PatternFill("solid", fgColor="FF6F00")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border()

    months = ["January","February","March","April","May","June","July","August","September","October","November","December"]
    for i, m in enumerate(months, 4):
        ws.cell(row=i, column=1, value=m).alignment = Alignment(horizontal="center")
        ws.cell(row=i, column=2, value=0).number_format = '#,##0.00'
        ws.cell(row=i, column=3, value="-")
        for col in range(1, 4):
            ws.cell(row=i, column=col).border = thin_border()

    ws.cell(row=16, column=1, value="GRAND TOTAL").font = Font(bold=True)
    ws.cell(row=16, column=2).value = "=SUM(B4:B15)"
    ws.cell(row=16, column=2).number_format = '#,##0.00'
    ws.cell(row=16, column=2).font = Font(bold=True, color="1B5E20")
    ws.column_dimensions["A"].width = 15
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 22
    ws.freeze_panes = "A4"

def update_yearly_sheet(ws, month_name, amount_change):
    months = ["January","February","March","April","May","June","July","August","September","October","November","December"]
    if month_name in months:
        row = months.index(month_name) + 4
        current = ws.cell(row=row, column=2).value or 0
        ws.cell(row=row, column=2, value=current + amount_change)
        ws.cell(row=row, column=3, value=datetime.now().strftime("%d-%m-%Y %H:%M"))

def update_return_excel(return_no, customer, phone, items, total, date_str, settings):
    if not EXCEL_OK:
        return
    try:
        excel_dir = settings.get("excel_dir", "C:/ZeeshanPOS/Reports")
        os.makedirs(excel_dir, exist_ok=True)
        now = datetime.now()
        year = now.strftime("%Y")
        excel_path = os.path.join(excel_dir, f"Returns_Report_{year}.xlsx")

        if os.path.exists(excel_path):
            wb = openpyxl.load_workbook(excel_path)
        else:
            wb = openpyxl.Workbook()
            if "Sheet" in wb.sheetnames:
                del wb["Sheet"]

        shop_name = settings.get("shop_name", "MY SHOP")
        month_name = now.strftime("%B_%Y")

        if month_name not in wb.sheetnames:
            ws = wb.create_sheet(month_name)
            setup_return_sheet(ws, shop_name, now.strftime("%B %Y"))
        else:
            ws = wb[month_name]

        append_return_row(ws, return_no, customer, phone, items, total, date_str)
        wb.save(excel_path)
    except Exception as e:
        print(f"Return Excel error: {e}")

def setup_return_sheet(ws, shop_name, period):
    ws.merge_cells("A1:H1")
    ws["A1"] = shop_name
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    ws["A1"].fill = PatternFill("solid", fgColor="B71C1C")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:H2")
    ws["A2"] = f"RETURNS REPORT — {period}"
    ws["A2"].font = Font(color="FFFFFF", bold=True, size=11)
    ws["A2"].fill = PatternFill("solid", fgColor="7B1FA2")
    ws["A2"].alignment = Alignment(horizontal="center")

    headers = ["#", "Return No", "Customer", "Phone", "Items Returned", "Refund Amount", "Original Bill", "Date/Time"]
    for i, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=i, value=h)
        cell.fill = PatternFill("solid", fgColor="E53935")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border()

    widths = [5, 14, 18, 14, 35, 14, 14, 20]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A4"

def append_return_row(ws, return_no, customer, phone, items, total, date_str):
    next_row = 4
    for row in ws.iter_rows(min_row=4):
        if row[0].value is None and row[1].value is None:
            break
        next_row += 1

    item_str = ", ".join([f"{i['name']}(x{i['qty']})" for i in items])
    row_num = next_row - 3
    light_fill = PatternFill("solid", fgColor="FCE4EC") if row_num % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")

    values = [row_num, return_no, customer, phone, item_str, total, "-", date_str]
    for i, val in enumerate(values, 1):
        cell = ws.cell(row=next_row, column=i, value=val)
        cell.fill = light_fill
        cell.border = thin_border()
        cell.alignment = Alignment(horizontal="center" if i in [1,6] else "left")
        if i == 6:
            cell.number_format = '#,##0.00'

def save_sale_file(bill_no, d, date, settings):
    try:
        lines = ["="*42, f"  {settings['shop_name']}", f"  {settings['shop_address']}", f"  Ph: {settings['shop_phone']}"]
        if settings.get("shop_email"):
            lines.append(f"  Email: {settings['shop_email']}")
        lines += ["="*42, f"Bill No : {bill_no}", f"Date    : {date}", f"Customer: {d['customer']}", f"Phone   : {d['phone']}", "-"*42, f"{'Item':<22}{'Qty':>4}{'Price':>8}{'Total':>8}", "-"*42]
        for item in d["items"]:
            lines.append(f"{item['name'][:22]:<22}{item['qty']:>4}{item['price']:>8}{item['total']:>8}")
        subtotal = sum(i["total"] for i in d["items"])
        disc = d.get("discount", 0)
        lines += ["-"*42, f"{'Subtotal':>38}: {subtotal}"]
        if disc > 0:
            lines.append(f"{'Discount':>38}: -{disc}")
        lines += [f"{'NET TOTAL':>38}: {d['total']}", "="*42, "  Shukriya!", "="*42]
        path = os.path.join(settings["sale_dir"], f"{bill_no}.txt")
        os.makedirs(settings["sale_dir"], exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
    except Exception as e:
        print(f"File save error: {e}")

def save_return_file(return_no, d, date, settings):
    try:
        lines = ["="*42, f"  {settings['shop_name']}", f"  {settings['shop_address']}", f"  Ph: {settings['shop_phone']}", "="*42, "       RETURN RECEIPT", "="*42, f"Return No: {return_no}", f"Date     : {date}", f"Customer : {d['customer']}", f"Orig Bill: {d.get('original_bill','-')}", f"Reason   : {d.get('reason','-')}", "-"*42, f"{'Item':<22}{'Qty':>4}{'Price':>8}{'Total':>8}", "-"*42]
        for item in d["items"]:
            lines.append(f"{item['name'][:22]:<22}{item['qty']:>4}{item['price']:>8}{item['total']:>8}")
        lines += ["-"*42, f"{'REFUND TOTAL':>38}: {d['total']}", "="*42]
        path = os.path.join(settings["return_dir"], f"{return_no}.txt")
        os.makedirs(settings["return_dir"], exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
    except Exception as e:
        print(f"Return file save error: {e}")

# ===== ROUTES =====
@app.route("/", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        data = request.json
        conn = get_db()
        cur = conn.cursor()
        cur.execute("SELECT * FROM users WHERE username=? AND password=?", (data["username"], data["password"]))
        user = cur.fetchone()
        conn.close()
        if user:
            session["user"] = data["username"]
            return jsonify({"success": True})
        return jsonify({"success": False})
    return render_template("login.html")

@app.route("/pos")
def pos():
    if "user" not in session:
        return redirect("/")
    return render_template("pos.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect("/")

@app.route("/api/settings", methods=["GET"])
def get_settings():
    return jsonify(load_settings())

@app.route("/api/settings", methods=["POST"])
def update_settings():
    data = request.json
    current = load_settings()
    current.update(data)
    save_settings_file(current)
    ensure_dirs(current)
    return jsonify({"success": True})

@app.route("/api/stock", methods=["GET"])
def get_stock():
    search = request.args.get("search", "")
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM stock WHERE name LIKE ?", (f"%{search}%",))
    items = [{"name": r[0], "price": r[1], "qty": r[2]} for r in cur.fetchall()]
    conn.close()
    return jsonify(items)

@app.route("/api/stock/add", methods=["POST"])
def add_stock():
    d = request.json
    conn = get_db()
    cur = conn.cursor()
    cur.execute("INSERT OR REPLACE INTO stock VALUES(?,?,?)", (d["name"], d["price"], d["qty"]))
    conn.commit()
    conn.close()
    return jsonify({"success": True})

@app.route("/api/stock/delete", methods=["POST"])
def delete_stock():
    d = request.json
    conn = get_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM stock WHERE name=?", (d["name"],))
    conn.commit()
    conn.close()
    return jsonify({"success": True})

@app.route("/api/bill/save", methods=["POST"])
def save_bill():
    d = request.json
    settings = load_settings()
    bill_no = get_next_no("sale_counter", "SALE")
    date = datetime.now().strftime("%d-%m-%Y %H:%M")
    conn = get_db()
    cur = conn.cursor()
    discount = d.get("discount", 0)
    cur.execute("INSERT INTO bills VALUES(?,?,?,?,?,?)", (bill_no, d["customer"], d["phone"], d["total"], discount, date))
    for item in d["items"]:
        cur.execute("INSERT INTO bill_items(bill_no,item_name,qty,price,total) VALUES(?,?,?,?,?)", (bill_no, item["name"], item["qty"], item["price"], item["total"]))
        cur.execute("UPDATE stock SET qty = qty - ? WHERE name=?", (item["qty"], item["name"]))
    conn.commit()
    conn.close()
    save_sale_file(bill_no, d, date, settings)
    subtotal = sum(i["total"] for i in d["items"])
    update_excel_report(bill_no, d["customer"], d["phone"], d["items"], subtotal, discount, d["total"], date, settings)
    return jsonify({"success": True, "bill_no": bill_no})

@app.route("/api/bill/search", methods=["GET"])
def search_bill():
    query = request.args.get("q", "")
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM bills WHERE bill_no LIKE ? OR customer LIKE ? OR phone LIKE ? ORDER BY rowid DESC LIMIT 20",
               (f"%{query}%", f"%{query}%", f"%{query}%"))
    bills = []
    for r in cur.fetchall():
        cur.execute("SELECT * FROM bill_items WHERE bill_no=?", (r[0],))
        items = [{"name": i[2], "qty": i[3], "price": i[4], "total": i[5]} for i in cur.fetchall()]
        bills.append({"bill_no": r[0], "customer": r[1], "phone": r[2], "total": r[3], "discount": r[4], "date": r[5], "items": items})
    conn.close()
    return jsonify(bills)

@app.route("/api/bill/get/<bill_no>", methods=["GET"])
def get_bill(bill_no):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM bills WHERE bill_no=?", (bill_no,))
    r = cur.fetchone()
    if not r:
        conn.close()
        return jsonify({"success": False, "msg": "Bill nahi mili!"})
    cur.execute("SELECT * FROM bill_items WHERE bill_no=?", (bill_no,))
    items = [{"id": i[0], "name": i[2], "qty": i[3], "price": i[4], "total": i[5]} for i in cur.fetchall()]
    conn.close()
    return jsonify({"success": True, "bill": {"bill_no": r[0], "customer": r[1], "phone": r[2], "total": r[3], "discount": r[4], "date": r[5], "items": items}})

@app.route("/api/bill/update", methods=["POST"])
def update_bill():
    d = request.json
    settings = load_settings()
    bill_no = d["bill_no"]
    conn = get_db()
    cur = conn.cursor()

    # Get old bill data for stock reversal
    cur.execute("SELECT * FROM bill_items WHERE bill_no=?", (bill_no,))
    old_items = [{"name": i[2], "qty": i[3], "price": i[4], "total": i[5]} for i in cur.fetchall()]
    cur.execute("SELECT total FROM bills WHERE bill_no=?", (bill_no,))
    old_bill = cur.fetchone()
    old_total = old_bill[0] if old_bill else 0

    # Restore old stock
    for item in old_items:
        cur.execute("UPDATE stock SET qty = qty + ? WHERE name=?", (item["qty"], item["name"]))

    # Delete old items
    cur.execute("DELETE FROM bill_items WHERE bill_no=?", (bill_no,))

    # Update bill header
    discount = d.get("discount", 0)
    date = datetime.now().strftime("%d-%m-%Y %H:%M")
    cur.execute("UPDATE bills SET customer=?, phone=?, total=?, discount=?, date=? WHERE bill_no=?",
               (d["customer"], d["phone"], d["total"], discount, date, bill_no))

    # Insert new items and deduct stock
    for item in d["items"]:
        cur.execute("INSERT INTO bill_items(bill_no,item_name,qty,price,total) VALUES(?,?,?,?,?)",
                   (bill_no, item["name"], item["qty"], item["price"], item["total"]))
        cur.execute("UPDATE stock SET qty = qty - ? WHERE name=?", (item["qty"], item["name"]))

    conn.commit()
    conn.close()

    # Update text file
    save_sale_file(bill_no, d, date, settings)

    # Update Excel
    subtotal = sum(i["total"] for i in d["items"])
    update_excel_report(bill_no, d["customer"], d["phone"], d["items"], subtotal, discount, d["total"], date, settings, is_update=True, old_total=old_total)

    return jsonify({"success": True, "bill_no": bill_no})

@app.route("/api/bills", methods=["GET"])
def get_bills():
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM bills ORDER BY rowid DESC")
    bills = [{"bill_no": r[0], "customer": r[1], "phone": r[2], "total": r[3], "discount": r[4], "date": r[5]} for r in cur.fetchall()]
    conn.close()
    return jsonify(bills)

@app.route("/api/return/save", methods=["POST"])
def save_return():
    d = request.json
    settings = load_settings()
    return_no = get_next_no("return_counter", "RET")
    date = datetime.now().strftime("%d-%m-%Y %H:%M")
    conn = get_db()
    cur = conn.cursor()
    cur.execute("INSERT INTO returns VALUES(?,?,?,?,?,?)", (return_no, d.get("original_bill","-"), d["customer"], d.get("reason","-"), d["total"], date))
    for item in d["items"]:
        cur.execute("INSERT INTO return_items(return_no,item_name,qty,price,total) VALUES(?,?,?,?,?)", (return_no, item["name"], item["qty"], item["price"], item["total"]))
        cur.execute("UPDATE stock SET qty = qty + ? WHERE name=?", (item["qty"], item["name"]))
    conn.commit()
    conn.close()
    save_return_file(return_no, d, date, settings)
    update_return_excel(return_no, d["customer"], d.get("phone","-"), d["items"], d["total"], date, settings)
    return jsonify({"success": True, "return_no": return_no})

@app.route("/api/return/search", methods=["GET"])
def search_return():
    query = request.args.get("q", "")
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM returns WHERE return_no LIKE ? OR customer LIKE ? OR original_bill LIKE ? ORDER BY rowid DESC LIMIT 20",
               (f"%{query}%", f"%{query}%", f"%{query}%"))
    returns = []
    for r in cur.fetchall():
        cur.execute("SELECT * FROM return_items WHERE return_no=?", (r[0],))
        items = [{"name": i[2], "qty": i[3], "price": i[4], "total": i[5]} for i in cur.fetchall()]
        returns.append({"return_no": r[0], "original_bill": r[1], "customer": r[2], "reason": r[3], "total": r[4], "date": r[5], "items": items})
    conn.close()
    return jsonify(returns)

@app.route("/api/guarantee/save", methods=["POST"])
def save_guarantee():
    d = request.json
    g_no = get_next_no("guarantee_counter", "G")
    date = datetime.now().strftime("%d-%m-%Y %H:%M")
    purchase_date = datetime.now().strftime("%d-%m-%Y")
    conn = get_db()
    cur = conn.cursor()
    cur.execute("INSERT INTO guarantees VALUES(?,?,?,?,?,?,?,?)", (g_no, d["customer"], d["phone"], d["item"], d["guarantee_period"], purchase_date, d.get("expiry_date",""), date))
    conn.commit()
    conn.close()
    return jsonify({"success": True, "g_no": g_no})

@app.route("/api/low-stock", methods=["GET"])
def low_stock():
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM stock WHERE qty <= 5")
    items = [{"name": r[0], "price": r[1], "qty": r[2]} for r in cur.fetchall()]
    conn.close()
    return jsonify(items)

@app.route("/api/reports/summary", methods=["GET"])
def reports_summary():
    conn = get_db()
    cur = conn.cursor()
    today = datetime.now().strftime("%d-%m-%Y")
    month = datetime.now().strftime("%m-%Y")
    year = datetime.now().strftime("%Y")
    cur.execute("SELECT COUNT(*), COALESCE(SUM(total),0) FROM bills WHERE date LIKE ?", (f"%{today}%",))
    day_data = cur.fetchone()
    cur.execute("SELECT COUNT(*), COALESCE(SUM(total),0) FROM bills WHERE date LIKE ?", (f"%-{month}%",))
    month_data = cur.fetchone()
    cur.execute("SELECT COUNT(*), COALESCE(SUM(total),0) FROM bills WHERE date LIKE ?", (f"%-{year}%",))
    year_data = cur.fetchone()
    cur.execute("SELECT COUNT(*), COALESCE(SUM(total),0) FROM returns WHERE date LIKE ?", (f"%{today}%",))
    ret_day = cur.fetchone()
    cur.execute("SELECT COUNT(*), COALESCE(SUM(total),0) FROM returns WHERE date LIKE ?", (f"%-{month}%",))
    ret_month = cur.fetchone()
    settings = load_settings()
    excel_dir = settings.get("excel_dir", "C:/ZeeshanPOS/Reports")
    excel_path = os.path.join(excel_dir, f"Sales_Report_{year}.xlsx")
    conn.close()
    return jsonify({
        "today_bills": day_data[0], "today_sales": round(day_data[1], 2),
        "month_bills": month_data[0], "month_sales": round(month_data[1], 2),
        "year_bills": year_data[0], "year_sales": round(year_data[1], 2),
        "today_returns": ret_day[0], "today_refunds": round(ret_day[1], 2),
        "month_returns": ret_month[0], "month_refunds": round(ret_month[1], 2),
        "excel_exists": os.path.exists(excel_path), "excel_path": excel_path
    })

@app.route("/api/user/update-password", methods=["POST"])
def update_password():
    d = request.json
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM users WHERE username=? AND password=?", (session.get("user"), d["old_password"]))
    if not cur.fetchone():
        conn.close()
        return jsonify({"success": False, "msg": "Purana password galat hai!"})
    cur.execute("UPDATE users SET password=? WHERE username=?", (d["new_password"], session.get("user")))
    conn.commit()
    conn.close()
    return jsonify({"success": True})

if __name__ == "__main__":
    app.run(debug=True)