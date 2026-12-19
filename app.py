import io
import sqlite3
from datetime import datetime
from flask import Flask, jsonify, render_template, request, send_file
from openpyxl import Workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

app = Flask(__name__)
DB_PATH = "inventory.db"
VALID_STATUSES = {"In Stock", "Low Stock", "Out of Stock"}


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with get_db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                category TEXT NOT NULL,
                quantity INTEGER NOT NULL CHECK(quantity >= 0),
                status TEXT NOT NULL,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS transactions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                item_id INTEGER,
                item_name TEXT NOT NULL,
                action TEXT NOT NULL,
                quantity_change INTEGER NOT NULL,
                new_quantity INTEGER NOT NULL,
                note TEXT,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (item_id) REFERENCES items(id) ON DELETE SET NULL
            )
        """)
        conn.commit()


def auto_status(quantity):
    if quantity == 0:
        return "Out of Stock"
    if quantity <= 5:
        return "Low Stock"
    return "In Stock"


def validate_item(data):
    name = (data.get("name") or "").strip()
    category = (data.get("category") or "").strip()
    status = (data.get("status") or "").strip()
    raw_qty = data.get("quantity")

    if not name:
        return None, "Item name is required."
    if not category:
        return None, "Category is required."

    try:
        quantity = int(raw_qty)
    except (TypeError, ValueError):
        return None, "Quantity must be an integer."

    if quantity < 0:
        return None, "Quantity must be 0 or greater."

    if status not in VALID_STATUSES:
        return None, f"Status must be one of: {', '.join(sorted(VALID_STATUSES))}."

    if quantity == 0 and status != "Out of Stock":
        status = "Out of Stock"

    return {
        "name": name,
        "category": category,
        "quantity": quantity,
        "status": status,
    }, None


def log_transaction(conn, item_id, item_name, action, quantity_change, new_quantity, note=""):
    conn.execute(
        """
        INSERT INTO transactions (item_id, item_name, action, quantity_change, new_quantity, note)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (item_id, item_name, action, quantity_change, new_quantity, note.strip()),
    )


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/items", methods=["GET"])
def list_items():
    search = (request.args.get("search") or "").strip()
    status = (request.args.get("status") or "").strip()

    query = "SELECT * FROM items WHERE 1=1"
    params = []

    if search:
        query += " AND LOWER(name) LIKE ?"
        params.append(f"%{search.lower()}%")

    if status and status in VALID_STATUSES:
        query += " AND status = ?"
        params.append(status)

    query += " ORDER BY updated_at DESC, id DESC"

    with get_db() as conn:
        rows = conn.execute(query, params).fetchall()

    return jsonify([dict(row) for row in rows])


@app.route("/api/items", methods=["POST"])
def create_item():
    data = request.get_json(silent=True) or {}
    item, error = validate_item(data)
    if error:
        return jsonify({"error": error}), 400

    with get_db() as conn:
        cursor = conn.execute(
            "INSERT INTO items (name, category, quantity, status) VALUES (?, ?, ?, ?)",
            (item["name"], item["category"], item["quantity"], item["status"]),
        )
        item_id = cursor.lastrowid
        log_transaction(conn, item_id, item["name"], "CREATED", item["quantity"], item["quantity"], "Initial stock")
        conn.commit()
        new_row = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()

    return jsonify(dict(new_row)), 201


@app.route("/api/items/<int:item_id>", methods=["PUT"])
def update_item(item_id):
    data = request.get_json(silent=True) or {}
    item, error = validate_item(data)
    if error:
        return jsonify({"error": error}), 400

    with get_db() as conn:
        existing = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()
        if not existing:
            return jsonify({"error": "Item not found."}), 404

        diff = item["quantity"] - existing["quantity"]
        conn.execute(
            """
            UPDATE items
            SET name = ?, category = ?, quantity = ?, status = ?, updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (item["name"], item["category"], item["quantity"], item["status"], item_id),
        )
        log_transaction(conn, item_id, item["name"], "UPDATED", diff, item["quantity"], "Edited item details")
        conn.commit()
        updated = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()

    return jsonify(dict(updated))


@app.route("/api/items/<int:item_id>/stock", methods=["PATCH"])
def adjust_stock(item_id):
    """Handles releasing items, restocking, or setting an exact stock count."""
    data = request.get_json(silent=True) or {}
    action = (data.get("action") or "").upper().strip()
    note = (data.get("note") or "").strip()

    try:
        amount = int(data.get("amount"))
    except (TypeError, ValueError):
        return jsonify({"error": "Amount must be a valid integer."}), 400

    if action not in {"RELEASE", "RESTOCK", "SET"}:
        return jsonify({"error": "Action must be RELEASE, RESTOCK, or SET."}), 400

    if amount < 0:
        return jsonify({"error": "Amount must be 0 or greater."}), 400

    with get_db() as conn:
        row = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()
        if not row:
            return jsonify({"error": "Item not found."}), 404

        current_qty = row["quantity"]
        if action == "RELEASE":
            if amount == 0:
                return jsonify({"error": "Release amount must be greater than 0."}), 400
            if amount > current_qty:
                return jsonify({"error": f"Insufficient stock. Available: {current_qty}."}), 400
            new_qty = current_qty - amount
            delta = -amount
        elif action == "RESTOCK":
            if amount == 0:
                return jsonify({"error": "Restock amount must be greater than 0."}), 400
            new_qty = current_qty + amount
            delta = amount
        else:  # SET (stock count update)
            new_qty = amount
            delta = new_qty - current_qty

        new_status = auto_status(new_qty)
        conn.execute(
            "UPDATE items SET quantity = ?, status = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?",
            (new_qty, new_status, item_id),
        )
        log_transaction(conn, item_id, row["name"], action, delta, new_qty, note)
        conn.commit()
        updated = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()

    return jsonify(dict(updated))


@app.route("/api/items/<int:item_id>", methods=["DELETE"])
def delete_item(item_id):
    with get_db() as conn:
        existing = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()
        if not existing:
            return jsonify({"error": "Item not found."}), 404

        log_transaction(conn, None, existing["name"], "DELETED", -existing["quantity"], 0, "Item removed")
        conn.execute("DELETE FROM items WHERE id = ?", (item_id,))
        conn.commit()

    return jsonify({"message": "Item deleted."})


@app.route("/api/transactions", methods=["GET"])
def list_transactions():
    with get_db() as conn:
        rows = conn.execute(
            "SELECT * FROM transactions ORDER BY created_at DESC, id DESC LIMIT 50"
        ).fetchall()
    return jsonify([dict(row) for row in rows])


@app.route("/api/export/excel", methods=["GET"])
def export_excel():
    with get_db() as conn:
        items = conn.execute(
            "SELECT id, name, category, quantity, status, updated_at FROM items ORDER BY id"
        ).fetchall()
        txns = conn.execute(
            "SELECT id, item_name, action, quantity_change, new_quantity, note, created_at FROM transactions ORDER BY id DESC"
        ).fetchall()

    wb = Workbook()
    ws_items = wb.active
    ws_items.title = "Inventory"
    ws_items.append(["ID", "Name", "Category", "Quantity", "Status", "Last Updated"])
    for row in items:
        ws_items.append([row["id"], row["name"], row["category"], row["quantity"], row["status"], row["updated_at"]])

    ws_txns = wb.create_sheet(title="Stock Movements")
    ws_txns.append(["ID", "Item Name", "Action", "Qty Change", "New Qty", "Note", "Date"])
    for row in txns:
        ws_txns.append([
            row["id"], row["item_name"], row["action"], row["quantity_change"],
            row["new_quantity"], row["note"] or "", row["created_at"],
        ])

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name="inventory_report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/api/export/pdf", methods=["GET"])
def export_pdf():
    with get_db() as conn:
        items = conn.execute(
            "SELECT id, name, category, quantity, status, updated_at FROM items ORDER BY id"
        ).fetchall()

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter)
    styles = getSampleStyleSheet()
    elements = [
        Paragraph("Mini Inventory Tracker Report", styles["Title"]),
        Paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}", styles["Normal"]),
        Spacer(1, 16),
    ]

    data = [["ID", "Name", "Category", "Qty", "Status", "Last Updated"]]
    for row in items:
        data.append([
            str(row["id"]),
            row["name"],
            row["category"],
            str(row["quantity"]),
            row["status"],
            str(row["updated_at"]),
        ])

    if len(data) == 1:
        data.append(["-", "No items in inventory", "-", "-", "-", "-"])

    table = Table(data, repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2563EB")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F3F4F6")]),
        ("PADDING", (0, 0), (-1, -1), 6),
    ]))
    elements.append(table)

    doc.build(elements)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name="inventory_report.pdf",
        mimetype="application/pdf",
    )


if __name__ == "__main__":
    init_db()
    app.run(debug=True)
