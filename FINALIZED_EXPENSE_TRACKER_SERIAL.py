# =========================================================
# SMART EXPENSE TRACKER 2026
# ULTRA MODERN FINAL VERSION
# =========================================================

import tkinter as tk
from tkinter import ttk, messagebox
import sqlite3
import random
from datetime import datetime

import matplotlib
matplotlib.use("TkAgg")

import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

# =========================================================
# DATABASE
# =========================================================

conn = sqlite3.connect("expense_tracker_2026.db")
cursor = conn.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS users(
    username TEXT PRIMARY KEY,
    password TEXT
)
""")

cursor.execute("""
CREATE TABLE IF NOT EXISTS expenses(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT,
    date TEXT,
    category TEXT,
    amount REAL,
    payment TEXT,
    note TEXT
)
""")

conn.commit()

# =========================================================
# MAIN WINDOW
# =========================================================

root = tk.Tk()
root.title("Smart Expense Tracker 2026")
root.geometry("1600x900")
root.config(bg="#050B1E")

current_user = ""

# =========================================================
# COLORS
# =========================================================

bg = "#050B1E"
sidebar_bg = "#08142E"
panel = "#111C44"

# =========================================================
# LOGIN PAGE
# =========================================================

login_frame = tk.Frame(root, bg=bg)
login_frame.pack(fill="both", expand=True)

title = tk.Label(
    login_frame,
    text="SMART EXPENSE TRACKER 2026",
    bg=bg,
    fg="cyan",
    font=("Segoe UI", 30, "bold")
)
title.pack(pady=40)

subtitle = tk.Label(
    login_frame,
    text="Track Smart • Save More • Live Better",
    bg=bg,
    fg="white",
    font=("Segoe UI", 14)
)
subtitle.pack()

login_box = tk.Frame(
    login_frame,
    bg="#101935",
    padx=40,
    pady=40
)
login_box.pack(pady=50)

# =========================================================
# USERNAME
# =========================================================

tk.Label(
    login_box,
    text="Username",
    bg="#101935",
    fg="white",
    font=("Segoe UI", 12)
).pack(anchor="w")

username_entry = tk.Entry(
    login_box,
    width=35,
    font=("Segoe UI", 12)
)
username_entry.pack(pady=10)

# =========================================================
# PASSWORD
# =========================================================

tk.Label(
    login_box,
    text="Password",
    bg="#101935",
    fg="white",
    font=("Segoe UI", 12)
).pack(anchor="w")

password_entry = tk.Entry(
    login_box,
    width=35,
    show="*",
    font=("Segoe UI", 12)
)
password_entry.pack(pady=10)

# =========================================================
# AUTO PASSWORD FILL
# =========================================================

def autofill_password(event):

    username = username_entry.get().strip()

    cursor.execute("""
    SELECT password FROM users
    WHERE username=?
    """, (username,))

    data = cursor.fetchone()

    if data:
        password_entry.delete(0, tk.END)
        password_entry.insert(0, data[0])

username_entry.bind("<KeyRelease>", autofill_password)

# =========================================================
# SHOW PASSWORD
# =========================================================

show_var = tk.IntVar()

def show_password():

    if show_var.get() == 1:
        password_entry.config(show="")
    else:
        password_entry.config(show="*")

tk.Checkbutton(
    login_box,
    text="Show Password",
    variable=show_var,
    command=show_password,
    bg="#101935",
    fg="white",
    selectcolor="#101935"
).pack(anchor="w", pady=5)

# =========================================================
# DASHBOARD
# =========================================================

dashboard = tk.Frame(root, bg=bg)

# =========================================================
# SIDEBAR
# =========================================================

sidebar = tk.Frame(
    dashboard,
    bg=sidebar_bg,
    width=220
)

sidebar.pack(side="left", fill="y")

logo = tk.Label(
    sidebar,
    text="💰\nExpense\nTracker 2026",
    bg=sidebar_bg,
    fg="cyan",
    font=("Segoe UI", 22, "bold")
)

logo.pack(pady=30)

# =========================================================
# CONTENT
# =========================================================

content = tk.Frame(dashboard, bg=bg)
content.pack(side="right", fill="both", expand=True)

welcome = tk.Label(
    content,
    text="",
    bg=bg,
    fg="white",
    font=("Segoe UI", 28, "bold")
)

welcome.pack(anchor="w", padx=20, pady=20)

# =========================================================
# CARDS
# =========================================================

cards = tk.Frame(content, bg=bg)
cards.pack(fill="x")

budget_card = tk.Label(
    cards,
    text="💵\nMonthly Budget\n₹50,000",
    bg="#00C853",
    fg="white",
    width=22,
    height=6,
    font=("Segoe UI", 16, "bold")
)

budget_card.grid(row=0, column=0, padx=20)

expense_card = tk.Label(
    cards,
    text="📉\nTotal Expense\n₹0",
    bg="#FF1744",
    fg="white",
    width=22,
    height=6,
    font=("Segoe UI", 16, "bold")
)

expense_card.grid(row=0, column=1, padx=20)

balance_card = tk.Label(
    cards,
    text="💳\nBalance\n₹50,000",
    bg="#2979FF",
    fg="white",
    width=22,
    height=6,
    font=("Segoe UI", 16, "bold")
)

balance_card.grid(row=0, column=2, padx=20)

saving_card = tk.Label(
    cards,
    text="🐷\nSavings\n0%",
    bg="#AA00FF",
    fg="white",
    width=22,
    height=6,
    font=("Segoe UI", 16, "bold")
)

saving_card.grid(row=0, column=3, padx=20)

# =========================================================
# ADD EXPENSE PANEL
# =========================================================

panel_frame = tk.Frame(
    content,
    bg=panel,
    padx=20,
    pady=20
)

panel_frame.pack(fill="x", padx=20, pady=25)

tk.Label(
    panel_frame,
    text="Add New Expense",
    bg=panel,
    fg="white",
    font=("Segoe UI", 18, "bold")
).grid(row=0, column=0, pady=15)

categories = [
    "🍲Food",
    "🎬Entertainment",
    "⚡EB Bill",
    "🍎🥕Fruit&Vegetables",
    "🥛🥩Milk&Meat",
    "🛒🍚Groceries",
    "🛢️Gas",
    "🧳Travel",
    "🛍️Shopping",
    "📱🛜Recharge",
    "⛽Fuel",
    "🏥Medical",
    "👠👗Fashion",
    "🏋️Gym",
    "🎓📚Education"
]

payments = [
    "💵Cash",
    "💳Card",
    "🌐GPay",
    "📱PhonePe",
    "💰Paytm"
]

# CATEGORY

tk.Label(
    panel_frame,
    text="📋Category",
    bg=panel,
    fg="white"
).grid(row=1, column=0)

category_combo = ttk.Combobox(
    panel_frame,
    values=categories,
    width=18
)

category_combo.grid(row=2, column=0, padx=10)

# AMOUNT

tk.Label(
    panel_frame,
    text="💸Amount",
    bg=panel,
    fg="white"
).grid(row=1, column=1)

amount_entry = tk.Entry(
    panel_frame,
    width=20
)

amount_entry.grid(row=2, column=1, padx=10)

# PAYMENT

tk.Label(
    panel_frame,
    text="💳Payment",
    bg=panel,
    fg="white"
).grid(row=1, column=2)

payment_combo = ttk.Combobox(
    panel_frame,
    values=payments,
    width=18
)

payment_combo.grid(row=2, column=2, padx=10)

# NOTE

tk.Label(
    panel_frame,
    text="📝Note",
    bg=panel,
    fg="white"
).grid(row=1, column=3)

note_entry = tk.Entry(
    panel_frame,
    width=25
)

note_entry.grid(row=2, column=3, padx=10)

# =========================================================
# TABLE
# =========================================================

table_frame = tk.Frame(content, bg=bg)
table_frame.pack(fill="both", expand=True, padx=20)

style = ttk.Style()
style.theme_use("clam")

style.configure(
    "Treeview",
    background="#101935",
    foreground="white",
    fieldbackground="#101935",
    rowheight=35,
    font=("Segoe UI", 11)
)

style.configure(
    "Treeview.Heading",
    background="#2979FF",
    foreground="white",
    font=("Segoe UI", 11, "bold")
)

columns = (
    "S.No",
    "Date",
    "Category",
    "Amount",
    "Payment",
    "Note",
    "Edit",
    "Delete"
)

tree = ttk.Treeview(
    table_frame,
    columns=columns,
    show="headings",
    height=12,
    selectmode="browse"
)

for col in columns:
    tree.heading(col, text=col)
tree.column("S.No", width=70, anchor="center")
tree.column("Date", width=130)
tree.column("Category", width=180)
tree.column("Amount", width=130)
tree.column("Payment", width=140)
tree.column("Note", width=250)
tree.column("Edit", width=100, anchor="center")
tree.column("Delete", width=100, anchor="center")
tree.pack(fill="both", expand=True)

# ==========================================
# CLICK EDIT / DELETE INSIDE TABLE
# ==========================================

def table_click(event):

    region = tree.identify("region", event.x, event.y)

    if region != "cell":
        return

    row_id = tree.identify_row(event.y)

    column = tree.identify_column(event.x)

    if not row_id:
        return

    values = tree.item(row_id, "values")

    if not values:
        return

    expense_id = int(row_id)

    if column == "#7":

        edit_expense(expense_id)

    elif column == "#8":

        answer = messagebox.askyesno(
            "Delete",
            "Delete Selected Expense?"
        )

        if answer:

            cursor.execute(
                "DELETE FROM expenses WHERE id=?",
                (expense_id,)
            )

            conn.commit()

            refresh_data()

tree.bind("<Button-1>", table_click)
# =========================================================
# REFRESH DATA
# =========================================================
def refresh_data():

    for item in tree.get_children():
        tree.delete(item)

    cursor.execute("""
    SELECT id, date, category, amount, payment, note
    FROM expenses
    WHERE username=?
    """, (current_user,))

    data = cursor.fetchall()

    total = 0

    for sno, row in enumerate(data, start=1):

        tree.insert(
            "",
            "end",
            iid=str(row[0]),
            values=(
                sno,
                row[1],
                row[2],
                row[3],
                row[4],
                row[5],
                "EDIT",
                "DELETE"
            )
        )

        total += row[3]

    balance = 50000 - total

    expense_card.config(
        text=f"📉\nTotal Expense\n₹{total:.0f}"
    )

    balance_card.config(
        text=f"💳\nBalance\n₹{balance:.0f}"
    )

    savings = (balance / 50000) * 100

    saving_card.config(
        text=f"🐷\nSavings\n{savings:.1f}%"
    )

# =========================================================
# ADD EXPENSE
# =========================================================

def add_expense():

    category = category_combo.get()
    amount = amount_entry.get()
    payment = payment_combo.get()
    note = note_entry.get()

    if category == "" or amount == "":
        messagebox.showerror(
            "Error",
            "Please Fill All Fields"
        )
        return

    try:
        amount = float(amount)

    except:
        messagebox.showerror(
            "Error",
            "Enter Valid Amount"
        )
        return

    date = datetime.now().strftime("%d-%m-%Y")

    cursor.execute("""
    INSERT INTO expenses(
    username,
    date,
    category,
    amount,
    payment,
    note
    )
    VALUES(?,?,?,?,?,?)
    """, (
        current_user,
        date,
        category,
        amount,
        payment,
        note
    ))

    conn.commit()

    refresh_data()

    amount_entry.delete(0, tk.END)
    note_entry.delete(0, tk.END)

    messagebox.showinfo(
        "Success",
        "Expense Added Successfully"
    )

# =========================================================
# EDIT EXPENSE
# =========================================================

def edit_expense(expense_id):

    cursor.execute("""
    SELECT category, amount, payment, note
    FROM expenses
    WHERE id=?
    """, (expense_id,))

    data = cursor.fetchone()

    if not data:
        return

    edit_window = tk.Toplevel(root)
    edit_window.title("Edit Expense")
    edit_window.geometry("400x420")
    edit_window.config(bg="#101935")

    tk.Label(
        edit_window,
        text="Edit Expense",
        bg="#101935",
        fg="white",
        font=("Segoe UI", 18, "bold")
    ).pack(pady=20)

    cat_box = ttk.Combobox(
        edit_window,
        values=categories,
        width=25
    )

    cat_box.pack(pady=10)
    cat_box.set(data[0])

    amount_box = tk.Entry(edit_window, width=30)
    amount_box.pack(pady=10)
    amount_box.insert(0, data[1])

    pay_box = ttk.Combobox(
        edit_window,
        values=payments,
        width=25
    )

    pay_box.pack(pady=10)
    pay_box.set(data[2])

    note_box = tk.Entry(edit_window, width=30)
    note_box.pack(pady=10)
    note_box.insert(0, data[3])

    def update_expense():

        cursor.execute("""
        UPDATE expenses
        SET category=?,
            amount=?,
            payment=?,
            note=?
        WHERE id=?
        """, (
            cat_box.get(),
            float(amount_box.get()),
            pay_box.get(),
            note_box.get(),
            expense_id
        ))

        conn.commit()

        refresh_data()

        messagebox.showinfo(
            "Updated",
            "Expense Updated Successfully"
        )

        edit_window.destroy()

    tk.Button(
        edit_window,
        text="UPDATE",
        command=update_expense,
        bg="#00C853",
        fg="white",
        width=20,
        font=("Segoe UI", 11, "bold")
    ).pack(pady=20)

# =========================================================
# DELETE EXPENSE
# =========================================================

def delete_expense():

    selected = tree.selection()

    if not selected:
        selected = tree.focus()

    if not selected:

        messagebox.showerror(
            "Error",
            "Select Expense First"
        )
        return

    item = selected[0] if isinstance(selected, tuple) else selected

    values = tree.item(item, "values")

    if not values:
        return

    expense_id = int(values[0])

    answer = messagebox.askyesno(
        "Delete",
        "Delete Selected Expense?"
    )

    if answer:

        cursor.execute(
            "DELETE FROM expenses WHERE id=?",
            (expense_id,)
        )

        conn.commit()

        refresh_data()

        messagebox.showinfo(
            "Deleted",
            "Expense Deleted Successfully"
        )

# =========================================================
# EDIT SELECTED EXPENSE
# =========================================================

def edit_selected_expense():

    selected = tree.selection()

    if not selected:
        selected = tree.focus()

    if not selected:

        messagebox.showerror(
            "Error",
            "Select Expense First"
        )
        return

    item = selected[0] if isinstance(selected, tuple) else selected

    values = tree.item(item, "values")

    if not values:
        return

    expense_id = int(values[0])

    edit_expense(expense_id)
# =========================================================
# ANALYTICS
# =========================================================

def show_chart():

    cursor.execute("""
    SELECT category, SUM(amount)
    FROM expenses
    WHERE username=?
    GROUP BY category
    """, (current_user,))

    data = cursor.fetchall()

    if not data:
        messagebox.showerror(
            "Error",
            "No Expense Data Found"
        )
        return

    chart_window = tk.Toplevel(root)
    chart_window.title("Expense Analytics")
    chart_window.geometry("1350x850")
    chart_window.config(bg="#050B1E")

    tk.Label(
        chart_window,
        text="Expense Analytics Dashboard",
        bg="#050B1E",
        fg="cyan",
        font=("Segoe UI", 28, "bold")
    ).pack(pady=20)

    categories_data = [x[0] for x in data]
    amounts = [x[1] for x in data]

    total = sum(amounts)

    colors = [
        "#00C853",
        "#2979FF",
        "#FF1744",
        "#AA00FF",
        "#FFD600",
        "#00E5FF",
        "#FF9100",
        "#FF4081",
        "#7C4DFF"
    ]

    fig = plt.Figure(
        figsize=(14, 5),
        dpi=100,
        facecolor="#050B1E"
    )

    # PIE CHART

    ax1 = fig.add_subplot(121)

    wedges, texts, autotexts = ax1.pie(
        amounts,
        labels=categories_data,
        autopct='%1.1f%%',
        startangle=90,
        colors=colors[:len(categories_data)],
        radius=1.25,
        pctdistance=0.72,
        labeldistance=1.28,
        textprops={
            'color': 'white',
            'fontsize': 6,
            'weight': 'bold'
        }
    )

    for text in texts:
        text.set_fontsize(8)

    for autotext in autotexts:
        autotext.set_fontsize(8)

    ax1.set_title(
        "Expense Distribution",
        color="white",
        fontsize=14,
        weight="bold",
        pad=40
    )

    ax1.set_facecolor("#050B1E")

    # Move pie chart slightly upward
    pos = ax1.get_position()
    ax1.set_position([pos.x0, pos.y0 + 0.08, pos.width, pos.height])

    # BAR CHART

    ax2 = fig.add_subplot(122)

    bars = ax2.bar(
        categories_data,
        amounts,
        color=colors[:len(categories_data)]
    )

    ax2.set_title(
        "Category Expenses",
        color="white",
        fontsize=14,
        weight="bold"
    )

    ax2.tick_params(
        axis='x',
        colors='white',
        rotation=15,
        labelsize=8
    )

    ax2.tick_params(
        axis='y',
        colors='white',
        labelsize=8
    )

    ax2.set_facecolor("#101935")

    for bar, amount in zip(bars, amounts):

        percent = (amount / total) * 100

        ax2.text(
            bar.get_x() + bar.get_width()/2,
            bar.get_height() + 50,
            f"{percent:.1f}%",
            ha='center',
            color='white',
            fontsize=8,
            fontweight='bold'
        )

    fig.tight_layout(pad=3)

    canvas = FigureCanvasTkAgg(
        fig,
        master=chart_window
    )

    canvas.draw()

    canvas.get_tk_widget().pack(
        fill="both",
        expand=True,
        padx=20,
        pady=10
    )

    # =====================================================
    # LINE GRAPH
    # =====================================================

    line_frame = tk.Frame(
        chart_window,
        bg="#050B1E"
    )

    line_frame.pack(fill="x")

    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]

    sample = []

    base = total / 6

    for i in range(6):
        sample.append(base + random.randint(1000, 4000))

    fig2 = plt.Figure(
        figsize=(10, 3),
        dpi=100,
        facecolor="#050B1E"
    )

    ax3 = fig2.add_subplot(111)

    ax3.plot(
        months,
        sample,
        marker='o',
        linewidth=3,
        color="#AA00FF"
    )

    ax3.set_title(
        "Monthly Spending Trend",
        color="white",
        fontsize=10,
        weight="bold"
    )

    ax3.tick_params(axis='x', colors='white')
    ax3.tick_params(axis='y', colors='white')

    ax3.set_facecolor("#101935")

    fig2.tight_layout()

    canvas2 = FigureCanvasTkAgg(
        fig2,
        master=line_frame
    )

    canvas2.draw()

    canvas2.get_tk_widget().pack(
        fill="x",
        padx=20,
        pady=10
    )

    # =====================================================
    # CATEGORY CARDS
    # =====================================================

    bottom_frame = tk.Frame(
        chart_window,
        bg="#050B1E"
    )

    bottom_frame.pack(fill="x", pady=10)

    for i, (cat, amount) in enumerate(data):

        percent = (amount / total) * 100

        card = tk.Frame(
            bottom_frame,
            bg="#101935",
            padx=20,
            pady=15,
            highlightbackground=colors[i % len(colors)],
            highlightthickness=2
        )

        card.pack(side="left", padx=10)

        tk.Label(
            card,
            text=cat,
            bg="#101935",
            fg=colors[i % len(colors)],
            font=("Segoe UI", 11, "bold")
        ).pack()

        tk.Label(
            card,
            text=f"{percent:.1f}%",
            bg="#101935",
            fg="white",
            font=("Segoe UI", 10, "bold")
        ).pack()

# =========================================================
# EXPORT EXCEL
# =========================================================

def export_excel():

    cursor.execute("""
    SELECT date, category, amount, payment, note
    FROM expenses
    WHERE username=?
    """, (current_user,))

    data = cursor.fetchall()

    wb = Workbook()
    ws = wb.active

    headers = [
        "Date",
        "Category",
        "Amount",
        "Payment",
        "Note"
    ]

    ws.append(headers)

    for cell in ws[1]:

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            start_color="2979FF",
            end_color="2979FF",
            fill_type="solid"
        )

    for row in data:
        ws.append(row)

    filename = f"{current_user}_Expense_Report.xlsx"

    wb.save(filename)

    messagebox.showinfo(
        "Exported",
        f"Excel Report Saved\n{filename}"
    )

# =========================================================
# LOGOUT
# =========================================================

def logout():

    global current_user

    answer = messagebox.askyesno(
        "Logout",
        "Do you want to logout?"
    )

    if answer:

        dashboard.pack_forget()

        login_frame.pack(fill="both", expand=True)

        username_entry.delete(0, tk.END)
        password_entry.delete(0, tk.END)

        current_user = ""

        messagebox.showinfo(
            "Logout",
            "Logged Out Successfully"
        )

# =========================================================
# REGISTER
# =========================================================

def register():

    username = username_entry.get().strip()
    password = password_entry.get().strip()

    if username == "" or password == "":
        messagebox.showerror(
            "Error",
            "Please Fill All Fields"
        )
        return

    cursor.execute("""
    SELECT * FROM users
    WHERE username=?
    """, (username,))

    existing = cursor.fetchone()

    if existing:
        messagebox.showerror(
            "Error",
            "Username Already Exists"
        )
        return

    cursor.execute("""
    INSERT INTO users(username,password)
    VALUES(?,?)
    """, (
        username,
        password
    ))

    conn.commit()

    messagebox.showinfo(
        "Success",
        "Registration Successful"
    )

# =========================================================
# LOGIN
# =========================================================

def login():

    global current_user

    username = username_entry.get().strip()
    password = password_entry.get().strip()

    cursor.execute("""
    SELECT * FROM users
    WHERE username=? AND password=?
    """, (
        username,
        password
    ))

    result = cursor.fetchone()

    if result:

        current_user = username

        login_frame.pack_forget()

        dashboard.pack(fill="both", expand=True)

        welcome.config(
            text=f"Welcome back, {current_user}! 👋"
        )

        refresh_data()

        messagebox.showinfo(
            "Login Success",
            "Logged In Successfully"
        )

    else:

        messagebox.showerror(
            "Login Failed",
            "Invalid Username Or Password"
        )

# =========================================================
# FORGOT PASSWORD
# =========================================================

def forgot_password():

    username = username_entry.get()

    if username == "":
        messagebox.showerror(
            "Error",
            "Enter Username First"
        )
        return

    cursor.execute("""
    SELECT * FROM users
    WHERE username=?
    """, (username,))

    user = cursor.fetchone()

    if not user:
        messagebox.showerror(
            "Error",
            "User Not Found"
        )
        return

    otp = random.randint(1000, 9999)

    messagebox.showinfo(
        "OTP Verification",
        f"Your OTP is : {otp}"
    )

    otp_window = tk.Toplevel(root)
    otp_window.title("OTP Verification")
    otp_window.geometry("350x300")
    otp_window.config(bg="#101935")

    tk.Label(
        otp_window,
        text="Enter OTP",
        bg="#101935",
        fg="white",
        font=("Segoe UI", 12)
    ).pack(pady=10)

    otp_entry = tk.Entry(
        otp_window,
        font=("Segoe UI", 12)
    )

    otp_entry.pack(pady=10)

    tk.Label(
        otp_window,
        text="New Password",
        bg="#101935",
        fg="white",
        font=("Segoe UI", 12)
    ).pack(pady=10)

    new_pass = tk.Entry(
        otp_window,
        font=("Segoe UI", 12)
    )

    new_pass.pack(pady=10)

    def verify():

        if otp_entry.get() == str(otp):

            cursor.execute("""
            UPDATE users
            SET password=?
            WHERE username=?
            """, (
                new_pass.get(),
                username
            ))

            conn.commit()

            messagebox.showinfo(
                "Success",
                "Password Changed Successfully"
            )

            otp_window.destroy()

        else:

            messagebox.showerror(
                "Error",
                "Wrong OTP"
            )

    tk.Button(
        otp_window,
        text="VERIFY OTP",
        command=verify,
        bg="#00C853",
        fg="white",
        width=20,
        font=("Segoe UI", 11, "bold")
    ).pack(pady=20)

# =========================================================
# LOGIN BUTTONS
# =========================================================

tk.Button(
    login_box,
    text="LOGIN",
    command=login,
    bg="#2979FF",
    fg="white",
    width=25,
    pady=10,
    font=("Segoe UI", 11, "bold")
).pack(pady=10)

tk.Button(
    login_box,
    text="REGISTER",
    command=register,
    bg="#00C853",
    fg="white",
    width=25,
    pady=10,
    font=("Segoe UI", 11, "bold")
).pack(pady=10)

tk.Button(
    login_box,
    text="FORGOT PASSWORD",
    command=forgot_password,
    bg="#FF6D00",
    fg="white",
    width=25,
    pady=10,
    font=("Segoe UI", 11, "bold")
).pack(pady=10)

# =========================================================
# SIDEBAR BUTTONS
# =========================================================

tk.Button(
    sidebar,
    text="🏠 Dashboard",
    bg="#142850",
    fg="white",
    font=("Segoe UI", 12),
    width=20,
    pady=10
).pack(pady=10)

tk.Button(
    sidebar,
    text="📊 Analytics",
    command=show_chart,
    bg="#142850",
    fg="white",
    font=("Segoe UI", 12),
    width=20,
    pady=10
).pack(pady=10)

tk.Button(
    sidebar,
    text="📁 Reports",
    command=export_excel,
    bg="#142850",
    fg="white",
    font=("Segoe UI", 12),
    width=20,
    pady=10
).pack(pady=10)

tk.Button(
    sidebar,
    text="🚪 Logout",
    command=logout,
    bg="#142850",
    fg="white",
    font=("Segoe UI", 12),
    width=20,
    pady=10
).pack(side="bottom", pady=30)

# =========================================================
# ACTION BUTTONS
# =========================================================

action_frame = tk.Frame(content, bg=bg)
action_frame.pack(fill="x", padx=20, pady=10)

tk.Button(
    action_frame,
    text="EDIT EXPENSE",
    command=edit_selected_expense,
    bg="#00C853",
    fg="white",
    font=("Segoe UI", 11, "bold"),
    padx=20,
    pady=10
).pack(side="left", padx=10)

tk.Button(
    action_frame,
    text="DELETE EXPENSE",
    command=delete_expense,
    bg="#FF1744",
    fg="white",
    font=("Segoe UI", 11, "bold"),
    padx=20,
    pady=10
).pack(side="left", padx=10)

# =========================================================
# ADD EXPENSE BUTTON
# =========================================================

tk.Button(
    panel_frame,
    text="➕ ADD EXPENSE",
    command=add_expense,
    bg="#AA00FF",
    fg="white",
    font=("Segoe UI", 11, "bold"),
    padx=20,
    pady=10
).grid(row=2, column=4, padx=20)

# =========================================================
# RUN
# =========================================================

root.mainloop()