from flask import Flask, render_template, request, redirect, url_for, flash, send_file, session
import pandas as pd
from datetime import datetime, date
import os
from filelock import FileLock

app = Flask(__name__)
app.secret_key = "change_this_secret_in_prod"

EXCEL_FILE = "expenses.xlsx"
LOCK_FILE = EXCEL_FILE + ".lock"

# -------------------------
# Ensure Excel + Sheets
# -------------------------
def ensure_excel():
    if not os.path.exists(EXCEL_FILE):
        df_exp = pd.DataFrame(columns=["id", "date", "category", "item", "description", "amount"])
        df_cat = pd.DataFrame(columns=["category"])
        df_budget = pd.DataFrame(columns=["date", "daily_budget", "remaining_budget", "created_at"])
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
            df_exp.to_excel(writer, sheet_name="expenses", index=False)
            df_cat.to_excel(writer, sheet_name="categories", index=False)
            df_budget.to_excel(writer, sheet_name="daily_budget", index=False)

# -------------------------
# Read Sheet
# -------------------------
def read_sheet(sheet):
    ensure_excel()
    try:
        return pd.read_excel(EXCEL_FILE, sheet_name=sheet)
    except:
        if sheet == "expenses":
            return pd.DataFrame(columns=["id", "date", "category", "item", "description", "amount"])
        elif sheet == "categories":
            return pd.DataFrame(columns=["category"])
        elif sheet == "daily_budget":
            return pd.DataFrame(columns=["date", "daily_budget", "remaining_budget", "created_at"])
        return pd.DataFrame()

# -------------------------
# Write Sheet
# -------------------------
def write_sheet(df, sheet):
    ensure_excel()
    exp_df = read_sheet("expenses")
    cat_df = read_sheet("categories")
    bud_df = read_sheet("daily_budget")

    if sheet == "expenses":
        exp_df = df
    elif sheet == "categories":
        cat_df = df
    elif sheet == "daily_budget":
        bud_df = df

    with FileLock(LOCK_FILE):
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
            exp_df.to_excel(writer, sheet_name="expenses", index=False)
            cat_df.to_excel(writer, sheet_name="categories", index=False)
            bud_df.to_excel(writer, sheet_name="daily_budget", index=False)

# -------------------------
# Expenses
# -------------------------
def append_expense(row):
    df = read_sheet("expenses")
    row["id"] = 1 if df.empty else int(df["id"].max()) + 1
    df.loc[len(df)] = row
    write_sheet(df, "expenses")
    return row["id"]

def delete_expense(expense_id):
    df = read_sheet("expenses")
    row = df[df["id"] == expense_id]
    if row.empty:
        return False, 0
    amount = float(row.iloc[0]["amount"])
    df = df[df["id"] != expense_id]
    write_sheet(df, "expenses")
    return True, amount

# -------------------------
# Categories
# -------------------------
def add_category(cat):
    df = read_sheet("categories")
    if cat not in df["category"].astype(str).tolist():
        df.loc[len(df)] = {"category": cat}
        write_sheet(df, "categories")

def get_categories():
    df = read_sheet("categories")
    return [] if df.empty else df["category"].astype(str).tolist()

# -------------------------
# Daily Budget
# -------------------------
def set_daily_budget(amount):
    df = read_sheet("daily_budget")
    today = date.today().isoformat()
    now = datetime.now().isoformat()
    if today in df["date"].astype(str).tolist():
        idx = df.index[df["date"].astype(str) == today][0]
        df.at[idx, "daily_budget"] = float(amount)
        df.at[idx, "remaining_budget"] = float(amount)
        df.at[idx, "created_at"] = now
    else:
        df.loc[len(df)] = {"date": today, "daily_budget": float(amount),
                           "remaining_budget": float(amount), "created_at": now}
    write_sheet(df, "daily_budget")

def deduct_daily_budget(amount):
    df = read_sheet("daily_budget")
    today = date.today().isoformat()
    if today not in df["date"].astype(str).tolist():
        return False
    idx = df.index[df["date"].astype(str) == today][0]
    df.at[idx, "remaining_budget"] = max(0, float(df.at[idx, "remaining_budget"]) - float(amount))
    write_sheet(df, "daily_budget")
    return True

def refund_daily_budget(amount):
    df = read_sheet("daily_budget")
    today = date.today().isoformat()
    if today not in df["date"].astype(str).tolist():
        return False
    idx = df.index[df["date"].astype(str) == today][0]
    df.at[idx, "remaining_budget"] += float(amount)
    write_sheet(df, "daily_budget")
    return True

def get_today_budget():
    df = read_sheet("daily_budget")
    today = date.today().isoformat()
    row = df[df["date"].astype(str) == today]
    if row.empty:
        return None
    return {"daily_budget": float(row.iloc[0]["daily_budget"]),
            "remaining_budget": float(row.iloc[0]["remaining_budget"])}

def reset_daily_budget():
    df = read_sheet("daily_budget")
    today = date.today().isoformat()
    now = datetime.now().isoformat()
    if today in df["date"].astype(str).tolist():
        idx = df.index[df["date"].astype(str) == today][0]
        df.at[idx, "daily_budget"] = 0
        df.at[idx, "remaining_budget"] = 0
        df.at[idx, "created_at"] = now
    else:
        df.loc[len(df)] = {"date": today, "daily_budget": 0,
                           "remaining_budget": 0, "created_at": now}
    write_sheet(df, "daily_budget")
    return True

# -------------------------
# Dashboard
# -------------------------
@app.route("/")
def dashboard():
    today = date.today().isoformat()
    expenses = read_sheet("expenses")

    today_total = 0 if expenses.empty else expenses[
        expenses["date"].astype(str) == today]["amount"].astype(float).sum()

    show_budget = session.get("show_budget", True)
    todays_budget = get_today_budget() if show_budget else None
    categories = get_categories()

    recent = expenses.sort_values(by="id", ascending=False).head(10) if not expenses.empty else pd.DataFrame()
    recent_list = recent.to_dict(orient="records") if not recent.empty else []

    return render_template("dashboard.html",
                           today_total=today_total,
                           todays_budget=todays_budget,
                           categories=categories,
                           recent=recent_list,
                           show_budget=show_budget)


# -------------------------
# ⭐ FIX ADDED — Toggle Budget ON/OFF
# -------------------------
@app.route("/toggle_budget", methods=["POST"])
def toggle_budget():
    show = request.form.get("show_budget") == "on"
    session["show_budget"] = show
    return redirect(url_for("dashboard"))

# -------------------------
# 🔍 Search Expenses by Date
# -------------------------
@app.route("/search")
def search_expense():
    search_date = request.args.get("date")

    if not search_date:
        flash("Please select a date")
        return redirect(url_for("dashboard"))

    df = read_sheet("expenses")

    df["date"] = pd.to_datetime(df["date"]).dt.date
    date_obj = datetime.strptime(search_date, "%Y-%m-%d").date()

    filtered = df[df["date"] == date_obj]

    return render_template(
        "dashboard.html",
        today_total=0,
        todays_budget=None,
        categories=get_categories(),
        recent=filtered.to_dict(orient="records"),
        show_budget=session.get("show_budget", True)
    )

# -------------------------
# Add Expense
# -------------------------
@app.route("/add_expense", methods=["GET", "POST"])
def add_expense_route():
    if request.method == "POST":
        dt = request.form.get("date") or date.today().isoformat()
        category = request.form.get("category") or "Uncategorized"
        item = request.form.get("item") or ""
        description = request.form.get("description") or ""
        amount = float(request.form.get("amount") or 0)
        row = {"date": dt, "category": category, "item": item,
               "description": description, "amount": amount}
        append_expense(row)
        deduct_daily_budget(amount)
        flash(f"Expense added successfully and {amount} deducted from today's budget.")
        return redirect(url_for("dashboard"))
    return render_template("add_expense.html")

# -------------------------
# Delete Expense
# -------------------------
@app.route("/delete_expense/<int:expense_id>")
def delete_expense_route(expense_id):
    success, amount = delete_expense(expense_id)
    if success:
        refund_daily_budget(amount)
        flash(f"Expense deleted successfully and {amount} refunded.")
    else:
        flash("Expense not found.")
    return redirect(url_for("dashboard"))

# -------------------------
# Add Category
# -------------------------
@app.route("/add_category", methods=["GET", "POST"])
def add_category_route():
    if request.method == "POST":
        cat = request.form.get("category")
        if cat:
            add_category(cat.strip())
            flash("Category added.")
        return redirect(url_for("add_category_route"))
    return render_template("add_category.html", categories=get_categories())

# -------------------------
# Add Budget
# -------------------------
@app.route("/add_budget", methods=["GET", "POST"])
def add_budget_route():
    if request.method == "POST":
        amount = float(request.form.get("amount") or 0)
        set_daily_budget(amount)
        flash(f"Today's budget set to {amount}.")
        return redirect(url_for("dashboard"))
    return render_template("add_budget.html")

# -------------------------
# Reset Budget
# -------------------------
@app.route("/reset_budget", methods=["POST"])
def reset_budget_route():
    reset_daily_budget()
    flash("Today's budget has been reset to zero.")
    return redirect(url_for("dashboard"))

# -------------------------
# Export Excel
# -------------------------
@app.route("/export")
def export_excel():
    ensure_excel()
    return send_file(EXCEL_FILE, as_attachment=True)

# -------------------------
# Start App
# -------------------------
if __name__ == "__main__":
    ensure_excel()
    app.run(debug=True)
