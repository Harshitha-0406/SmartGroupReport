import os
import re
import io
import psycopg
from psycopg.rows import dict_row
import uuid
from datetime import datetime, timedelta
from functools import wraps
from collections import Counter

from flask import (
    Flask, render_template_string, request,
    redirect, url_for, flash, send_file, session
)

from werkzeug.security import generate_password_hash, check_password_hash

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ---------------- CONFIGURATION ----------------

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DATABASE_URL = os.environ.get("DATABASE_URL")
UPLOAD_DIR = os.path.join(APP_DIR, "uploads")
STATIC_DIR = os.path.join(APP_DIR, "static")

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(STATIC_DIR, exist_ok=True)

app = Flask(__name__)

app.secret_key = os.environ.get("SECRET_KEY")
if not app.secret_key:
    raise RuntimeError("SECRET_KEY environment variable is not set.")

app.config.update(
    SESSION_COOKIE_SECURE=True,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    PERMANENT_SESSION_LIFETIME=timedelta(days=30)
)

app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024


# ---------------- DATABASE ----------------

def get_db():
    database_url = os.environ.get("DATABASE_URL")
    if not database_url:
        raise RuntimeError("DATABASE_URL environment variable is not set.")

    # Some providers still supply the legacy postgres:// scheme.
    if database_url.startswith("postgres://"):
        database_url = "postgresql://" + database_url[len("postgres://"):]

    return psycopg.connect(database_url, row_factory=dict_row)


def init_db():
    conn = get_db()

    conn.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id BIGSERIAL PRIMARY KEY,
            name TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            created_at TEXT
        )
    """)

    conn.execute("""
        CREATE TABLE IF NOT EXISTS imports (
            id BIGSERIAL PRIMARY KEY,
            user_id INTEGER NOT NULL,
            batch_id TEXT NOT NULL,
            filename TEXT,
            total_messages INTEGER DEFAULT 0,
            created_at TEXT
        )
    """)

    conn.execute("""
        CREATE TABLE IF NOT EXISTS messages (
            id BIGSERIAL PRIMARY KEY,
            user_id INTEGER NOT NULL,
            batch_id TEXT NOT NULL,
            message_date TEXT,
            sender TEXT,
            message TEXT,
            category TEXT
        )
    """)

    conn.commit()
    conn.close()


init_db()


# ---------------- PWA ROUTES ----------------

@app.route("/manifest.json")
def manifest():
    response = app.send_static_file("manifest.json")
    response.headers["Content-Type"] = "application/manifest+json"
    return response


@app.route("/service-worker.js")
def service_worker():
    response = app.send_static_file("service-worker.js")
    response.headers["Service-Worker-Allowed"] = "/"
    response.headers["Content-Type"] = "application/javascript"
    return response


# ---------------- PWA HTML SETTINGS ----------------

PWA_HEAD = """
<link rel="manifest" href="/manifest.json">
<meta name="theme-color" content="#0f766e">
<meta name="mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="default">
<meta name="apple-mobile-web-app-title" content="SmartReport">
"""

PWA_SCRIPT = """
<script>
if ("serviceWorker" in navigator) {
    window.addEventListener("load", function () {
        navigator.serviceWorker.register("/service-worker.js")
            .then(function (registration) {
                console.log("PWA service worker registered.");
            })
            .catch(function (error) {
                console.log("Service worker registration failed:", error);
            });
    });
}
</script>
"""


# ---------------- LOGIN PROTECTION ----------------

def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("user_id"):
            flash("Please log in to continue.")
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapped


# ---------------- MESSAGE PROCESSING ----------------

def classify_message(message):
    text = message.lower()

    if any(word in text for word in [
        "order", "product", "price", "cost", "available",
        "stock", "quantity", "buy", "selling"
    ]):
        return "Product"

    if any(word in text for word in [
        "payment", "paid", "upi", "cash", "received",
        "amount", "transaction"
    ]):
        return "Payment"

    if any(word in text for word in [
        "delivery", "delivered", "dispatch", "shipment"
    ]):
        return "Delivery"

    if any(word in text for word in [
        "thank", "hello", "hi", "good morning", "welcome"
    ]):
        return "General"

    return "Other"


def parse_chat(content):
    messages = []

    lines = content.splitlines()

    current_date = ""
    current_sender = ""
    current_message = ""

    patterns = [
        r"^\[?(\d{1,2}[/-]\d{1,2}[/-]\d{2,4}),?\s+"
        r"(\d{1,2}:\d{2}(?:\s?[APMapm]{2})?)\]?\s+-\s+"
        r"([^:]+):\s*(.*)$",

        r"^(\d{1,2}[/-]\d{1,2}[/-]\d{2,4}),?\s+"
        r"(\d{1,2}:\d{2}(?:\s?[APMapm]{2})?)\s+-\s+"
        r"([^:]+):\s*(.*)$"
    ]

    for line in lines:
        matched = None

        for pattern in patterns:
            matched = re.match(pattern, line)

            if matched:
                break

        if matched:
            if current_message:
                messages.append({
                    "date": current_date,
                    "sender": current_sender,
                    "message": current_message.strip()
                })

            current_date = matched.group(1) + " " + matched.group(2)
            current_sender = matched.group(3).strip()
            current_message = matched.group(4).strip()

        elif current_message:
            current_message += "\n" + line

    if current_message:
        messages.append({
            "date": current_date,
            "sender": current_sender,
            "message": current_message.strip()
        })

    return messages


def extract_products(message):
    products = []

    price_matches = re.findall(
        r"(?:₹|Rs\.?|INR)\s*([\d,]+(?:\.\d{1,2})?)",
        message,
        re.IGNORECASE
    )

    if price_matches:
        for price in price_matches:
            products.append({
                "product": message[:100],
                "price": price.replace(",", "")
            })

    return products


# ---------------- HTML DESIGN ----------------

BASE_STYLE = """
<style>
* {
    box-sizing: border-box;
}

body {
    margin: 0;
    font-family: Arial, sans-serif;
    background: #f1f5f9;
    color: #1e293b;
}

.navbar {
    background: #0f766e;
    color: white;
    padding: 17px 25px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 12px;
}

.navbar a {
    color: white;
    text-decoration: none;
    margin-left: 15px;
}

.container {
    max-width: 1100px;
    margin: 30px auto;
    padding: 20px;
}

.card {
    background: white;
    border-radius: 12px;
    padding: 22px;
    margin-bottom: 20px;
    box-shadow: 0 2px 10px rgba(0,0,0,0.06);
}

input, textarea {
    width: 100%;
    padding: 12px;
    margin: 9px 0 15px;
    border: 1px solid #cbd5e1;
    border-radius: 7px;
    font-size: 15px;
}

textarea {
    min-height: 180px;
    resize: vertical;
}

button, .btn {
    background: #0f766e;
    color: white;
    border: none;
    padding: 12px 18px;
    border-radius: 7px;
    cursor: pointer;
    text-decoration: none;
    display: inline-block;
    font-size: 14px;
}

button:hover, .btn:hover {
    background: #115e59;
}

.danger {
    background: #dc2626;
}

.stats {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
    gap: 15px;
}

.stat {
    background: #e0f2fe;
    border-radius: 10px;
    padding: 20px;
}

.stat h2 {
    margin: 5px 0;
    color: #0f766e;
}

table {
    width: 100%;
    border-collapse: collapse;
}

th, td {
    text-align: left;
    padding: 12px;
    border-bottom: 1px solid #e2e8f0;
}

th {
    background: #f8fafc;
}

.message {
    padding: 12px;
    margin-bottom: 10px;
    border-radius: 7px;
    background: #dcfce7;
}

.auth {
    max-width: 430px;
    margin: 65px auto;
}

.small {
    color: #64748b;
    font-size: 13px;
}

@media(max-width:600px) {
    .container {
        margin: 10px auto;
        padding: 12px;
    }

    th, td {
        padding: 8px;
        font-size: 12px;
    }
}
</style>
"""


# ---------------- LOGIN PAGE ----------------

LOGIN_HTML = """
<!DOCTYPE html>
<html>
<head>
<title>Login - Smart Group Report</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
""" + PWA_HEAD + BASE_STYLE + """
</head>
<body>

<div class="auth card">

    <h1>Smart Group Report</h1>
    <h3>Login to your account</h3>

    {% with messages = get_flashed_messages() %}
        {% for message in messages %}
            <div class="message">{{ message }}</div>
        {% endfor %}
    {% endwith %}

    <form method="POST">

        <label>Email</label>
        <input type="email" name="email" required>

        <label>Password</label>
        <input type="password" name="password" required>

        <button type="submit">Login</button>

    </form>

    <p>Don't have an account?
    <a href="{{ url_for('signup') }}">Create Account</a></p>

</div>

""" + PWA_SCRIPT + """
</body>
</html>
"""


# ---------------- SIGNUP PAGE ----------------

SIGNUP_HTML = """
<!DOCTYPE html>
<html>
<head>
<title>Signup - Smart Group Report</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
""" + PWA_HEAD + BASE_STYLE + """
</head>
<body>

<div class="auth card">

    <h1>Smart Group Report</h1>
    <h3>Create your account</h3>

    {% with messages = get_flashed_messages() %}
        {% for message in messages %}
            <div class="message">{{ message }}</div>
        {% endfor %}
    {% endwith %}

    <form method="POST">

        <label>Full Name</label>
        <input type="text" name="name" required>

        <label>Email</label>
        <input type="email" name="email" required>

        <label>Password</label>
        <input type="password" name="password" minlength="6" required>

        <button type="submit">Sign Up</button>

    </form>

    <p>Already have an account?
    <a href="{{ url_for('login') }}">Login</a></p>

</div>

""" + PWA_SCRIPT + """
</body>
</html>
"""


# ---------------- DASHBOARD PAGE ----------------

DASHBOARD_HTML = """
<!DOCTYPE html>
<html>
<head>
<title>Smart Group Report</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
""" + PWA_HEAD + BASE_STYLE + """
</head>
<body>

<div class="navbar">

    <strong>Smart Group Report</strong>

    <div>
        Welcome, {{ name }}

        <a href="{{ url_for('logout') }}">Logout</a>
    </div>

</div>

<div class="container">

    {% with messages = get_flashed_messages() %}
        {% for message in messages %}
            <div class="message">{{ message }}</div>
        {% endfor %}
    {% endwith %}

    <h2>Dashboard</h2>

    <div class="stats">

        <div class="stat">
            <p>Total Messages</p>
            <h2>{{ total_messages }}</h2>
        </div>

        <div class="stat">
            <p>Total Imports</p>
            <h2>{{ total_imports }}</h2>
        </div>

        <div class="stat">
            <p>Product Messages</p>
            <h2>{{ product_count }}</h2>
        </div>

        <div class="stat">
            <p>Payment Messages</p>
            <h2>{{ payment_count }}</h2>
        </div>

    </div>

    <div class="card">

        <h2>Import WhatsApp Chat</h2>

        <p>Upload a WhatsApp exported TXT file or paste your chat below.</p>

        <form action="{{ url_for('import_chat') }}"
              method="POST"
              enctype="multipart/form-data">

            <label>Upload TXT file</label>
            <input type="file" name="chat_file" accept=".txt">

            <label>Or paste chat messages</label>

            <textarea name="chat_text"
                      placeholder="Paste your WhatsApp chat here..."></textarea>

            <button type="submit">Import Messages</button>

        </form>

    </div>

    <div class="card">

        <h2>Import History</h2>

        {% if imports %}

        <table>

            <tr>
                <th>Filename</th>
                <th>Messages</th>
                <th>Date</th>
                <th>Actions</th>
            </tr>

            {% for item in imports %}

            <tr>

                <td>{{ item.filename }}</td>
                <td>{{ item.total_messages }}</td>
                <td>{{ item.created_at }}</td>

                <td>

                    <form action="{{ url_for('delete_import', batch_id=item.batch_id) }}"
                          method="POST"
                          onsubmit="return confirm('Delete this import?')">

                        <button class="danger" type="submit">
                            Delete
                        </button>

                    </form>

                </td>

            </tr>

            {% endfor %}

        </table>

        {% else %}

        <p>No imports yet. Import your first chat above.</p>

        {% endif %}

    </div>

    <div class="card">

        <h2>Download Report</h2>

        <p>Download your messages and summary in Excel format.</p>

        <a class="btn" href="{{ url_for('export_excel') }}">
            Download Excel
        </a>

    </div>

    <div class="card">

        <h2>Recent Messages</h2>

        {% if recent_messages %}

        <table>

            <tr>
                <th>Date</th>
                <th>Sender</th>
                <th>Message</th>
                <th>Category</th>
            </tr>

            {% for item in recent_messages %}

            <tr>
                <td>{{ item.message_date }}</td>
                <td>{{ item.sender }}</td>
                <td>{{ item.message }}</td>
                <td>{{ item.category }}</td>
            </tr>

            {% endfor %}

        </table>

        {% else %}

        <p>No messages available.</p>

        {% endif %}

    </div>

</div>

""" + PWA_SCRIPT + """
</body>
</html>
"""


# ---------------- SIGNUP ROUTE ----------------

@app.route("/signup", methods=["GET", "POST"])
def signup():

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if not name or not email or not password:
            flash("Please fill in all fields.")
            return redirect(url_for("signup"))

        if len(password) < 6:
            flash("Password must contain at least 6 characters.")
            return redirect(url_for("signup"))

        conn = get_db()

        try:

            conn.execute("""
                INSERT INTO users (name, email, password, created_at)
                VALUES (%s, %s, %s, %s)
            """, (
                name,
                email,
                generate_password_hash(password),
                datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            ))

            conn.commit()

            user = conn.execute(
                "SELECT * FROM users WHERE email = %s",
                (email,)
            ).fetchone()

            session["user_id"] = user["id"]
            session["user_name"] = user["name"]
            session.permanent = True

            flash("Account created successfully!")

            return redirect(url_for("index"))

        except psycopg.IntegrityError:

            flash("This email is already registered.")
            return redirect(url_for("signup"))

        finally:
            conn.close()

    return render_template_string(SIGNUP_HTML)


# ---------------- LOGIN ROUTE ----------------

@app.route("/login", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        conn = get_db()

        user = conn.execute(
            "SELECT * FROM users WHERE email = %s",
            (email,)
        ).fetchone()

        conn.close()

        if user and check_password_hash(user["password"], password):

            session["user_id"] = user["id"]
            session["user_name"] = user["name"]
            session.permanent = True

            return redirect(url_for("index"))

        flash("Invalid email or password.")

    return render_template_string(LOGIN_HTML)


# ---------------- LOGOUT ROUTE ----------------

@app.route("/logout", methods=["GET", "POST"])
def logout():

    session.clear()

    flash("You have been logged out.")

    return redirect(url_for("login"))


# ---------------- HOMEPAGE ----------------

@app.route("/")
@login_required
def index():

    user_id = session["user_id"]

    conn = get_db()

    total_messages = conn.execute("""
        SELECT COUNT(*) AS count
        FROM messages
        WHERE user_id = %s
    """, (user_id,)).fetchone()["count"]

    total_imports = conn.execute("""
        SELECT COUNT(*) AS count
        FROM imports
        WHERE user_id = %s
    """, (user_id,)).fetchone()["count"]

    product_count = conn.execute("""
        SELECT COUNT(*) AS count
        FROM messages
        WHERE user_id = %s AND category = 'Product'
    """, (user_id,)).fetchone()["count"]

    payment_count = conn.execute("""
        SELECT COUNT(*) AS count
        FROM messages
        WHERE user_id = %s AND category = 'Payment'
    """, (user_id,)).fetchone()["count"]

    imports = conn.execute("""
        SELECT *
        FROM imports
        WHERE user_id = %s
        ORDER BY id DESC
    """, (user_id,)).fetchall()

    recent_messages = conn.execute("""
        SELECT *
        FROM messages
        WHERE user_id = %s
        ORDER BY id DESC
        LIMIT 30
    """, (user_id,)).fetchall()

    conn.close()

    return render_template_string(
        DASHBOARD_HTML,
        name=session.get("user_name", "User"),
        total_messages=total_messages,
        total_imports=total_imports,
        product_count=product_count,
        payment_count=payment_count,
        imports=imports,
        recent_messages=recent_messages
    )


# ---------------- IMPORT CHAT ----------------

@app.route("/import", methods=["POST"])
@login_required
def import_chat():

    chat_text = request.form.get("chat_text", "").strip()
    uploaded_file = request.files.get("chat_file")

    filename = "Pasted Chat"

    if uploaded_file and uploaded_file.filename:

        filename = os.path.basename(uploaded_file.filename)

        if not filename.lower().endswith(".txt"):
            flash("Please upload a TXT file.")
            return redirect(url_for("index"))

        try:

            chat_text = uploaded_file.read().decode(
                "utf-8-sig",
                errors="replace"
            )

        except Exception:

            flash("Unable to read the uploaded file.")
            return redirect(url_for("index"))

    if not chat_text:

        flash("Please paste messages or upload a TXT file.")
        return redirect(url_for("index"))

    messages = parse_chat(chat_text)

    if not messages:

        flash(
            "No WhatsApp messages were detected. "
            "Please check the exported chat format."
        )

        return redirect(url_for("index"))

    user_id = session["user_id"]
    batch_id = str(uuid.uuid4())

    conn = get_db()

    try:

        conn.execute("""
            INSERT INTO imports (
                user_id, batch_id, filename,
                total_messages, created_at
            )
            VALUES (%s, %s, %s, %s, %s)
        """, (
            user_id,
            batch_id,
            filename,
            len(messages),
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ))

        for item in messages:

            category = classify_message(item["message"])

            conn.execute("""
                INSERT INTO messages (
                    user_id, batch_id, message_date,
                    sender, message, category
                )
                VALUES (%s, %s, %s, %s, %s, %s)
            """, (
                user_id,
                batch_id,
                item["date"],
                item["sender"],
                item["message"],
                category
            ))

        conn.commit()

        flash(
            str(len(messages)) +
            " messages imported successfully!"
        )

    except Exception:

        conn.rollback()
        flash("Import failed. Please try again.")

    finally:
        conn.close()

    return redirect(url_for("index"))


# ---------------- DELETE IMPORT ----------------

@app.route("/delete/<batch_id>", methods=["POST"])
@login_required
def delete_import(batch_id):

    user_id = session["user_id"]

    conn = get_db()

    conn.execute("""
        DELETE FROM messages
        WHERE user_id = %s AND batch_id = %s
    """, (user_id, batch_id))

    conn.execute("""
        DELETE FROM imports
        WHERE user_id = %s AND batch_id = %s
    """, (user_id, batch_id))

    conn.commit()
    conn.close()

    flash("Import deleted successfully.")

    return redirect(url_for("index"))


# ---------------- EXCEL EXPORT ----------------

@app.route("/export")
@login_required
def export_excel():

    user_id = session["user_id"]

    conn = get_db()

    messages = conn.execute("""
        SELECT message_date, sender, message, category
        FROM messages
        WHERE user_id = %s
        ORDER BY id ASC
    """, (user_id,)).fetchall()

    imports = conn.execute("""
        SELECT filename, total_messages, created_at
        FROM imports
        WHERE user_id = %s
        ORDER BY id ASC
    """, (user_id,)).fetchall()

    conn.close()

    workbook = Workbook()

    # Messages sheet
    ws = workbook.active
    ws.title = "Messages"

    ws.append([
        "Date",
        "Sender",
        "Message",
        "Category"
    ])

    for item in messages:

        ws.append([
            item["message_date"],
            item["sender"],
            item["message"],
            item["category"]
        ])

    # Summary sheet
    summary = workbook.create_sheet("Summary")

    category_counts = Counter(
        item["category"] for item in messages
    )

    summary.append(["Smart Group Report Summary", "Value"])
    summary.append(["Total Messages", len(messages)])
    summary.append(["Total Imports", len(imports)])
    summary.append(["Category", "Message Count"])

    for category, count in category_counts.items():
        summary.append([category, count])

    # Import history sheet
    history = workbook.create_sheet("Import History")

    history.append([
        "Filename",
        "Total Messages",
        "Import Date"
    ])

    for item in imports:

        history.append([
            item["filename"],
            item["total_messages"],
            item["created_at"]
        ])

    # Format worksheets
    for sheet in workbook.worksheets:

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        for cell in sheet[1]:

            cell.font = Font(
                bold=True,
                color="FFFFFF"
            )

            cell.fill = PatternFill(
                fill_type="solid",
                fgColor="0F766E"
            )

            cell.alignment = Alignment(
                horizontal="center"
            )

        for column in sheet.columns:

            max_length = 0

            column_letter = get_column_letter(
                column[0].column
            )

            for cell in column:

                if cell.value is not None:

                    max_length = max(
                        max_length,
                        len(str(cell.value))
                    )

            sheet.column_dimensions[
                column_letter
            ].width = min(max_length + 3, 60)

    output = io.BytesIO()

    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="SmartGroupReport.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# ---------------- HEALTH CHECK ----------------

@app.route("/health")
def health():
    return {"status": "ok"}


# ---------------- START APPLICATION ----------------

if __name__ == "__main__":
    app.run(debug=False)
