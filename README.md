# Mini Inventory Tracker

A simple web application for managing inventory items, tracking stock releases/counts, and generating Excel & PDF reports. Built with **Python (Flask)**, **SQLite**, and vanilla **HTML/CSS/JavaScript**.

## Features
- **Create:** Add items with required name, category, non-negative integer quantity, and status (`In Stock`, `Low Stock`, or `Out of Stock`).
- **Read:** View all items, search by name, and filter by status.
- **Update:** Edit full item details or adjust stock (`Release`, `Restock`, or `Set Exact Count`).
- **Delete:** Remove items with confirmation.
- **Movement Log:** Automatically records every creation, edit, release, restock, stock count, and deletion.
- **Reports:** Export real **Excel (`.xlsx`)** (with separate *Inventory* and *Stock Movements* sheets) and **PDF (`.pdf`)** reports.

## How to Run Locally

1. Open a terminal inside the project folder.
2. (Optional) Create and activate a virtual environment:
   ```bash
   python -m venv venv
   venv\Scripts\activate      # Windows
   # source venv/bin/activate  # macOS/Linux
   ```
3. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
4. Start the server:
   ```bash
   python app.py
   ```
5. Open your browser at `http://127.0.0.1:5000`.

The SQLite database (`inventory.db`) is created automatically on first run.

## Trade-offs & Shortcuts
- **SQLite instead of PostgreSQL:** Zero-configuration local database while still using real SQL and parameterized queries.
- **No Authentication:** Skipped login/roles per the exam instructions to keep the focus on clean CRUD, validation, and error handling.
- **Auto-status rule on stock adjustments:** Automatically sets `0` to `Out of Stock`, `1-5` to `Low Stock`, and `>5` to `In Stock`.
- **Single-file backend:** Kept all routes in `app.py` for readability and easy walkthrough during a 15-minute review.
