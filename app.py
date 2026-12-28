
import os
import re
import sqlite3
import io
import uuid
from datetime import datetime
from functools import wraps

from werkzeug.security import generate_password_hash, check_password_hash

from flask import (
    Flask, render_template, request,
    redirect, url_for, flash, send_file, session
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


APP_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(APP_DIR, "messages.db")
UPLOAD_DIR = os.path.join(APP_DIR, "uploads")

os.makedirs(UPLOAD_DIR, exist_ok=True)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "replace-this-secret-before-deployment")
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("user_id"):
            flash("Please log in to continue.")
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapped



# MESSAGE CATEGORIES
RULES = {
    "Deadline / Submission": [
        "deadline", "submit", "submission",
        "last date", "due date", "upload before"
    ],
    "Exam / Academic": [
        "exam", "examination", "internal",
        "semester", "hall ticket", "result", "marks",
        "syllabus", "theory", "important topics",
        "notes", "question paper", "academic"
    ],
    "Assignment / Project": [
        "assignment", "project", "review",
        "record", "lab", "practical", "presentation"
    ],
    "Meeting / Event": [
        "meeting", "event", "workshop",
        "seminar", "webinar", "function", "discussion"
    ],
    "Announcement / Notice": [
        "notice", "announcement", "circular",
        "important", "official", "update", "instruction"
    ],
    "Fees / Administration": [
        "fee", "payment", "registration",
        "certificate", "document", "attendance",
        "staff allocation", "duty allocation"
    ],
    "Purchase / Inventory": [
        "purchase", "order", "products", "product",
        "stock", "inventory", "delivery", "deliver",
        "quantity", "sold", "sales", "materials"
    ],
    "Technical / Operations": [
        "transformer", "substation", "transmission",
        "power transmission", "220 kv", "400 kv",
        "scada", "relay", "circuit breaker",
        "isolator", "grid stability", "line losses",
        "energy efficiency", "preventive maintenance",
        "equipment maintenance", "fault detection",
        "high voltage", "load management",
        "renewable energy", "safety precautions",
        "emergency restoration", "permit-to-work",
        "overheating", "equipment failure",
        "protection system", "relay coordination"
    ]
}

HIGH_WORDS = [
    "urgent", "today", "tomorrow", "last date",
    "deadline", "immediately", "mandatory", "compulsory"
]

LOW_VALUE = [
    "good morning", "good night", "happy birthday",
    "thank you", "thanks", "welcome", "😂", "🤣", "👍"
]


# PRODUCT NAMES RECOGNIZED BY THE EXTRACTOR
PRODUCT_NAMES = [
    "samsung refrigerators",
    "lg washing machines",
    "philips mixers",
    "samsung led monitors",
    "logitech wireless mice",
    "wireless keyboards",
    "hp laptops",
    "dell monitors",
    "optical mice",
    "blue pens",
    "marker sets",
    "paper reams",
    "notebooks",
    "staplers",
    "rice",
    "sugar",
    "cooking oil",
    "wheat flour",
    "salt",
    "cement",
    "bricks",
    "iron rods",
    "paint buckets",
    "surgical masks",
    "sanitizer bottles",
    "first aid kits",
    "gloves",
    "soap boxes",
    "detergent packets",
    "oil cans",
    "oil packets",
    "pens",
    "markers",
    "laptops",
    "monitors",
    "keyboards",
    "mixers",
    "refrigerators",
    "washing machines",
    "mice"
]

UNIT_WORDS = (
    r"bags?|packets?|cans?|bottles?|boxes?|"
    r"sets?|pieces?|pcs|notebooks?|litres?|liters?|"
    r"kg|kgs|kilograms?|grams?|reams?|"
    r"buckets?|rods?|bricks?|kits?"
)


def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


# DATABASE INITIALIZATION
def init_db():
    with db() as con:
        con.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                full_name TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE COLLATE NOCASE,
                mobile TEXT NOT NULL,
                password_hash TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
        """)

        con.execute("""
            CREATE TABLE IF NOT EXISTS messages (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                group_name TEXT NOT NULL DEFAULT '',
                message_date TEXT,
                sender TEXT,
                message TEXT NOT NULL,
                category TEXT,
                priority TEXT,
                selected INTEGER DEFAULT 1,
                source TEXT
            )
        """)

        columns = [
            row["name"]
            for row in con.execute(
                "PRAGMA table_info(messages)"
            ).fetchall()
        ]

        if "batch_id" not in columns:
            con.execute(
                "ALTER TABLE messages ADD COLUMN batch_id TEXT"
            )
        if "user_id" not in columns:
            con.execute("ALTER TABLE messages ADD COLUMN user_id INTEGER")

        con.execute("""
            CREATE TABLE IF NOT EXISTS imports (
                batch_id TEXT PRIMARY KEY,
                import_at TEXT,
                report_generated_at TEXT,
                source TEXT,
                total_read INTEGER DEFAULT 0,
                important_count INTEGER DEFAULT 0
            )
        """)

        import_columns = [row["name"] for row in con.execute(
            "PRAGMA table_info(imports)"
        ).fetchall()]
        if "user_id" not in import_columns:
            con.execute("ALTER TABLE imports ADD COLUMN user_id INTEGER")

        old_batches = con.execute("""
            SELECT
                batch_id,
                COUNT(*) AS total
            FROM messages
            WHERE batch_id IS NOT NULL
            GROUP BY batch_id
        """).fetchall()

        for batch in old_batches:
            con.execute("""
                INSERT OR IGNORE INTO imports (
                    batch_id, import_at, source,
                    total_read, important_count
                )
                VALUES (?, ?, ?, ?, ?)
            """, (
                batch["batch_id"],
                datetime.now().strftime("%d-%m-%Y %I:%M:%S %p"),
                "Previous import",
                batch["total"],
                batch["total"]
            ))


# ACCOUNT PAGES
@app.route("/signup", methods=["GET", "POST"])
def signup():
    if session.get("user_id"):
        return redirect(url_for("index"))
    if request.method == "POST":
        full_name = request.form.get("full_name", "").strip()
        email = request.form.get("email", "").strip().lower()
        mobile = request.form.get("mobile", "").strip()
        password = request.form.get("password", "")
        confirm = request.form.get("confirm_password", "")
        if not all([full_name, email, mobile, password, confirm]):
            flash("Please fill in every field.")
        elif "@" not in email or "." not in email.split("@")[-1]:
            flash("Please enter a valid email address.")
        elif len(password) < 8:
            flash("Password must contain at least 8 characters.")
        elif password != confirm:
            flash("Passwords do not match.")
        else:
            try:
                with db() as con:
                    cur = con.execute("""
                        INSERT INTO users (full_name, email, mobile, password_hash, created_at)
                        VALUES (?, ?, ?, ?, ?)
                    """, (full_name, email, mobile,
                          generate_password_hash(password),
                          datetime.now().strftime("%d-%m-%Y %I:%M:%S %p")))
                    new_user_id = cur.lastrowid
                    # Preserve data created before accounts were added by assigning
                    # legacy unowned records to the first account only.
                    user_count = con.execute("SELECT COUNT(*) FROM users").fetchone()[0]
                    if user_count == 1:
                        con.execute("UPDATE messages SET user_id = ? WHERE user_id IS NULL", (new_user_id,))
                        con.execute("UPDATE imports SET user_id = ? WHERE user_id IS NULL", (new_user_id,))
                    session.clear()
                    session["user_id"] = new_user_id
                    session["user_name"] = full_name
                flash("Account created successfully. Welcome!")
                return redirect(url_for("index"))
            except sqlite3.IntegrityError:
                flash("An account with this email already exists. Please log in.")
    return render_template("index.html", auth_mode="signup", messages=[], batches=[], total=0, high=0, groups=[])


@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("user_id"):
        return redirect(url_for("index"))
    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        with db() as con:
            user = con.execute("SELECT * FROM users WHERE email = ?", (email,)).fetchone()
        if user and check_password_hash(user["password_hash"], password):
            session.clear()
            session["user_id"] = user["id"]
            session["user_name"] = user["full_name"]
            return redirect(url_for("index"))
        flash("Invalid email address or password.")
    return render_template("index.html", auth_mode="login", messages=[], batches=[], total=0, high=0, groups=[])


@app.route("/logout", methods=["POST"])
@login_required
def logout():
    session.clear()
    flash("You have been logged out.")
    return redirect(url_for("login"))


@app.route("/forgot-password", methods=["GET", "POST"])
def forgot_password():
    # A secure reset requires an email delivery service and verified one-time tokens.
    flash("Password reset by email is not configured yet. Please contact the app administrator.")
    return redirect(url_for("login"))


# CLASSIFY IMPORTANT MESSAGES
def classify(message):
    text = message.lower().strip()

    if len(text) < 12:
        return None, None

    if text in LOW_VALUE:
        return None, None

    hits = []

    for category, words in RULES.items():
        if any(word in text for word in words):
            hits.append(category)

    if (
        re.search(
            r"\b\d{1,2}[/-]\d{1,2}([/-]\d{2,4})?\b",
            text
        )
        and any(word in text for word in [
            "submit", "meeting", "exam",
            "register", "pay", "deadline"
        ])
    ):
        hits.append("Date / Schedule")

    if not hits:
        return None, None

    if any(word in text for word in HIGH_WORDS):
        priority = "High"
    elif len(hits) > 1:
        priority = "Medium"
    else:
        priority = "Normal"

    return ", ".join(dict.fromkeys(hits)), priority


# WHATSAPP DATE FORMAT
START_RE = re.compile(
    r"^\[?(?P<date>\d{1,4}[/-]\d{1,2}[/-]\d{2,4}),?\s+"
    r"(?P<time>\d{1,2}:\d{2}(?:\s?[ap]m)?)\]?\s+-\s+"
    r"(?P<body>.*)$",
    re.IGNORECASE
)


# EXTRACT SENDER
def extract_sender_and_message(body):
    body = body.strip()

    if ": " in body:
        possible_sender, message = body.split(": ", 1)

        if (
            len(possible_sender) <= 60
            and not re.search(r"https?://|www\.", possible_sender)
        ):
            return possible_sender.strip(), message.strip()

    return "", body


# PARSE CHAT
def parse_chat(raw):
    parsed = []
    current = None

    lines = raw.replace("\r\n", "\n").replace(
        "\r", "\n"
    ).split("\n")

    for line in lines:
        clean_line = line.strip()

        if not clean_line:
            continue

        match = START_RE.match(clean_line)

        if match:
            if current:
                parsed.append(current)

            sender, message = extract_sender_and_message(
                match.group("body")
            )

            current = {
                "date": match.group("date") + " " + match.group("time"),
                "sender": sender,
                "message": message
            }

        elif current:
            current["message"] += "\n" + clean_line

        else:
            sender, message = extract_sender_and_message(clean_line)

            parsed.append({
                "date": "",
                "sender": sender,
                "message": message
            })

    if current:
        parsed.append(current)

    return parsed


# PRODUCT EXTRACTION
def extract_products(message):
    text = message.lower()
    found = []

    def add_product(start, end, quantity, unit, name):
        # Avoid duplicate matches
        for item in found:
            if not (end <= item["_start"] or start >= item["_end"]):
                return

        segment = text[end:end + 100]

        price_match = re.search(
            r"\bat\s*(?:rs\.?|inr)\s*([\d,]+(?:\.\d+)?)\s*each",
            segment,
            re.IGNORECASE
        )

        unit_price = None
        total_price = None

        if price_match:
            unit_price = float(
                price_match.group(1).replace(",", "")
            )
            total_price = float(quantity) * unit_price

        found.append({
            "_start": start,
            "_end": end,
            "name": name.strip().title(),
            "quantity": quantity,
            "unit": unit,
            "unit_price": unit_price,
            "total_price": total_price
        })

    # Pattern 1: 25 bags of rice, 15 packets of sugar
    pattern_one = re.compile(
        rf"\b(?P<qty>\d+(?:\.\d+)?)\s+"
        rf"(?P<unit>{UNIT_WORDS})\s+of\s+"
        r"(?P<name>[a-z][a-z ]{1,35}?)"
        r"(?=\s*(?:\(|,|\.|;|\band\b|\bat\b|\bwith\b|$))",
        re.IGNORECASE
    )

    for match in pattern_one.finditer(text):
        add_product(
            match.start(),
            match.end(),
            float(match.group("qty")),
            match.group("unit"),
            match.group("name")
        )

    # Pattern 2: 50 kg wheat flour, 20 litres cooking oil
    pattern_two = re.compile(
        rf"\b(?P<qty>\d+(?:\.\d+)?)\s+"
        rf"(?P<unit>kg|kgs|kilograms?|grams?|litres?|liters?)\s+"
        r"(?P<name>[a-z][a-z ]{1,35}?)"
        r"(?=\s*(?:,|\.|;|\band\b|\bwith\b|$))",
        re.IGNORECASE
    )

    for match in pattern_two.finditer(text):
        add_product(
            match.start(),
            match.end(),
            float(match.group("qty")),
            match.group("unit"),
            match.group("name")
        )

    # Pattern 3: 10 HP laptops, 8 Samsung LED monitors
    sorted_names = sorted(PRODUCT_NAMES, key=len, reverse=True)

    names_pattern = "|".join(
        re.escape(name) for name in sorted_names
    )

    pattern_three = re.compile(
        rf"\b(?P<qty>\d+(?:\.\d+)?)\s+"
        rf"(?P<name>{names_pattern})\b",
        re.IGNORECASE
    )

    for match in pattern_three.finditer(text):
        add_product(
            match.start(),
            match.end(),
            float(match.group("qty")),
            "Pieces",
            match.group("name")
        )

    # Sort products in their original message order
    found.sort(key=lambda x: x["_start"])

    for item in found:
        item.pop("_start")
        item.pop("_end")

    return found


# DELIVERY DATE EXTRACTION
def extract_delivery_date(message, product_name):
    text = message.lower()
    name = product_name.lower()

    date_pattern = r"\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b"

    # Category-based delivery dates
    if any(word in name for word in [
        "rice", "sugar", "oil", "flour", "salt"
    ]):
        match = re.search(
            rf"grocery products by\s*({date_pattern})",
            text
        )
        if match:
            return match.group(1)

    if any(word in name for word in [
        "laptop", "monitor", "keyboard", "mouse",
        "refrigerator", "washing machine", "mixer"
    ]):
        match = re.search(
            rf"electronics by\s*({date_pattern})",
            text
        )
        if match:
            return match.group(1)

    if any(word in name for word in [
        "notebook", "pen", "marker"
    ]):
        match = re.search(
            rf"remaining products by\s*({date_pattern})",
            text
        )
        if match:
            return match.group(1)

    # General delivery date
    match = re.search(
        rf"(?:delivery required on|deliver by|delivery by)\s*"
        rf"({date_pattern})",
        text
    )

    if match:
        return match.group(1)

    return ""


# SAVE IMPORTANT MESSAGES
def save_messages(raw, source, batch_id, user_id):
    rows = parse_chat(raw)
    added = 0

    with db() as con:
        for item in rows:
            message = item["message"].strip()

            if not message:
                continue

            category, priority = classify(message)

            if not category:
                continue

            exists = con.execute("""
                SELECT 1
                FROM messages
                WHERE message = ? AND batch_id = ?
                LIMIT 1
            """, (message, batch_id)).fetchone()

            if exists:
                continue

            con.execute("""
                INSERT INTO messages (
                    group_name, message_date, sender,
                    message, category, priority,
                    selected, source, batch_id, user_id
                )
                VALUES ('', ?, ?, ?, ?, ?, 1, ?, ?, ?)
            """, (
                item["date"],
                item["sender"],
                message,
                category,
                priority,
                source,
                batch_id,
                user_id
            ))

            added += 1

        con.execute("""
            UPDATE imports
            SET total_read = ?, important_count = ?
            WHERE batch_id = ?
        """, (len(rows), added, batch_id))

    return len(rows), added


# HOME PAGE
@app.route("/", methods=["GET"])
@login_required
def index():
    user_id = session["user_id"]
    with db() as con:
        messages = con.execute("""
            SELECT * FROM messages
            WHERE user_id = ?
            ORDER BY id DESC LIMIT 100
        """, (user_id,)).fetchall()
        total = con.execute(
            "SELECT COUNT(*) FROM messages WHERE user_id = ?", (user_id,)
        ).fetchone()[0]
        high = con.execute(
            "SELECT COUNT(*) FROM messages WHERE user_id = ? AND priority = 'High'", (user_id,)
        ).fetchone()[0]
        batches = con.execute("""
            SELECT * FROM imports WHERE user_id = ? ORDER BY rowid DESC
        """, (user_id,)).fetchall()
    return render_template("index.html", auth_mode=None, groups=[], messages=messages,
                           total=total, high=high, batches=batches)


# IMPORT MESSAGES
@app.route("/import", methods=["POST"])
@login_required
def import_messages():
    pasted = request.form.get("pasted_text", "").strip()
    uploaded_file = request.files.get("chat_file")

    if uploaded_file and uploaded_file.filename:
        if not uploaded_file.filename.lower().endswith(".txt"):
            flash("Please upload a WhatsApp TXT file.")
            return redirect(url_for("index"))

        raw = uploaded_file.read().decode(
            "utf-8-sig", errors="replace"
        ).strip()

        source = "TXT upload"

    elif pasted:
        raw = pasted
        source = "Pasted text"

    else:
        flash("Please paste messages or upload a TXT file.")
        return redirect(url_for("index"))

    if not raw:
        flash("The message content is empty.")
        return redirect(url_for("index"))

    batch_id = uuid.uuid4().hex

    import_time = datetime.now().strftime(
        "%d-%m-%Y %I:%M:%S %p"
    )

    with db() as con:
        con.execute("""
            INSERT INTO imports (
                batch_id, import_at, report_generated_at,
                source, total_read, important_count, user_id
            )
            VALUES (?, ?, '', ?, 0, 0, ?)
        """, (batch_id, import_time, source, session["user_id"]))

    total, added = save_messages(raw, source, batch_id, session["user_id"])

    flash(
        f"Import completed! Read {total} messages. "
        f"Found {added} important messages."
    )

    return redirect(url_for("index"))


# SAVE REVIEW AND SELECTIONS
@app.route("/review", methods=["POST"])
@login_required
def review():
    selected_ids = set(request.form.getlist("selected"))

    with db() as con:
        rows = con.execute(
            "SELECT id FROM messages WHERE user_id = ?", (session["user_id"],)
        ).fetchall()

        for row in rows:
            con.execute(
                "UPDATE messages SET selected = ? WHERE id = ? AND user_id = ?",
                (
                    1 if str(row["id"]) in selected_ids else 0,
                    row["id"], session["user_id"]
                )
            )

        for key in request.form:
            if key.startswith("edit_"):
                msg_id = key[5:]

                con.execute(
                    "UPDATE messages SET message = ? WHERE id = ? AND user_id = ?",
                    (request.form[key].strip(), msg_id, session["user_id"])
                )

    flash("Your selections and edits have been saved.")
    return redirect(url_for("index"))


# DELETE MESSAGE
@app.route("/delete/<int:message_id>", methods=["POST"])
@login_required
def delete_message(message_id):
    with db() as con:
        con.execute(
            "DELETE FROM messages WHERE id = ? AND user_id = ?",
            (message_id, session["user_id"])
        )

    flash("Message removed.")
    return redirect(url_for("index"))


# EXPORT ONE IMPORT AS EXCEL
@app.route("/export", methods=["GET"])
@login_required
def export():
    batch_id = request.args.get("batch_id")

    with db() as con:
        if not batch_id:
            latest = con.execute("""
                SELECT batch_id
                FROM imports
                WHERE user_id = ?
                ORDER BY rowid DESC
                LIMIT 1
            """, (session["user_id"],)).fetchone()

            if not latest:
                flash("No imports available.")
                return redirect(url_for("index"))

            batch_id = latest["batch_id"]

        import_info = con.execute("""
            SELECT *
            FROM imports
            WHERE batch_id = ? AND user_id = ?
        """, (batch_id, session["user_id"])).fetchone()

        if not import_info:
            flash("Import report not found.")
            return redirect(url_for("index"))

        rows = con.execute("""
            SELECT
                id, message_date, sender,
                category, priority, message
            FROM messages
            WHERE selected = 1 AND batch_id = ? AND user_id = ?
            ORDER BY id
        """, (batch_id, session["user_id"])).fetchall()

        if not rows:
            flash("No selected important messages in this import.")
            return redirect(url_for("index"))

        generated_at = datetime.now().strftime(
            "%d-%m-%Y %I:%M:%S %p"
        )

        con.execute("""
            UPDATE imports
            SET report_generated_at = ?
            WHERE batch_id = ?
        """, (generated_at, batch_id))

        import_date = import_info["import_at"] or ""

    # CREATE WORKBOOK
    wb = Workbook()

    header_fill = PatternFill(
        "solid", fgColor="166534"
    )

    def style_sheet(ws, widths):
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

        for idx, width in enumerate(widths, 1):
            ws.column_dimensions[
                get_column_letter(idx)
            ].width = width

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.row_dimensions[1].height = 30

        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top"
                )

    # PRODUCT DETAILS SHEET
    product_ws = wb.active
    product_ws.title = "Product Details"

    product_ws.append([
        "S.No",
        "Message Date / Time",
        "Sender",
        "Product Name",
        "Quantity",
        "Unit",
        "Unit Price (Rs.)",
        "Total Price (Rs.)",
        "Delivery Date",
        "Category",
        "Priority"
    ])

    product_count = 0
    message_only = []

    for row in rows:
        products = extract_products(row["message"])

        if products:
            for product in products:
                product_count += 1

                product_ws.append([
                    product_count,
                    row["message_date"] or "",
                    row["sender"] or "",
                    product["name"],
                    product["quantity"],
                    product["unit"],
                    product["unit_price"] or "",
                    product["total_price"] or "",
                    extract_delivery_date(
                        row["message"],
                        product["name"]
                    ),
                    row["category"] or "",
                    row["priority"] or ""
                ])
        else:
            message_only.append(row)

    style_sheet(
        product_ws,
        [8, 22, 20, 30, 12, 15, 20, 20, 18, 30, 14]
    )

    # IMPORTANT MESSAGES SHEET
    # Product messages are not repeated here as long paragraphs.
    notice_ws = wb.create_sheet("Important Messages")

    notice_ws.append([
        "S.No",
        "Date / Time",
        "Sender",
        "Category",
        "Priority",
        "Important Matter"
    ])

    for i, row in enumerate(message_only, 1):
        notice_ws.append([
            i,
            row["message_date"] or "",
            row["sender"] or "",
            row["category"] or "",
            row["priority"] or "",
            row["message"]
        ])

    style_sheet(
        notice_ws,
        [8, 22, 24, 32, 14, 75]
    )

    # REPORT DETAILS SHEET
    details = wb.create_sheet("Report Details")

    details.append(["Report Information", "Details"])
    details.append(["Import Date & Time", import_date])
    details.append(["Report Generated Date & Time", generated_at])
    details.append(["Important Messages", len(rows)])
    details.append(["Products Extracted", product_count])

    for cell in details[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    details.column_dimensions["A"].width = 35
    details.column_dimensions["B"].width = 35

    # SAVE TO MEMORY AND DOWNLOAD
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    filename = (
        "Daily_Report_"
        + datetime.now().strftime("%Y%m%d_%H%M%S")
        + ".xlsx"
    )

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# START APPLICATION
if __name__ == "__main__":
    init_db()
    app.run(debug=True)
