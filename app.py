import json
import os
import re
import sqlite3
from datetime import datetime
from pathlib import Path

from flask import (
    Flask,
    render_template,
    request,
    redirect,
    url_for,
    session,
    flash,
    send_file,
)
from dotenv import load_dotenv
from openpyxl import Workbook

BASE_DIR = Path(__file__).resolve().parent
INSTANCE_DIR = BASE_DIR / "instance"
DATA_DIR = BASE_DIR / "data"
EXPORTS_DIR = BASE_DIR / "exports"

INSTANCE_DIR.mkdir(exist_ok=True)
EXPORTS_DIR.mkdir(exist_ok=True)

load_dotenv()

app = Flask(__name__, instance_path=str(INSTANCE_DIR), instance_relative_config=True)
app.config["SECRET_KEY"] = os.getenv("SECRET_KEY", "dev-secret-change-this")
app.config["DATABASE_PATH"] = str(INSTANCE_DIR / "app.db")
app.config["STARTING_CREDIT"] = 500.0
app.config["ADMIN_EXPORT_PASSWORD"] = os.getenv("ADMIN_EXPORT_PASSWORD", "admin12345")


def get_db_connection():
    conn = sqlite3.connect(app.config["DATABASE_PATH"])
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_db_connection()
    cur = conn.cursor()

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS participants (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            participant_code TEXT UNIQUE,
            full_name TEXT NOT NULL,
            age INTEGER NOT NULL,
            email TEXT NOT NULL,
            phone TEXT,
            gender TEXT,
            ethnicity TEXT,
            consent INTEGER NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS context_inputs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            participant_id INTEGER NOT NULL,
            temperature REAL,
            wind_speed REAL,
            humidity REAL,
            weather_condition TEXT NOT NULL,
            mood TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY (participant_id) REFERENCES participants(id)
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            source_id INTEGER UNIQUE,
            name TEXT NOT NULL,
            category TEXT,
            target_gender TEXT,
            price REAL NOT NULL,
            image_path TEXT,
            is_active INTEGER NOT NULL DEFAULT 1
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            participant_id INTEGER NOT NULL,
            total_spent REAL NOT NULL DEFAULT 0,
            remaining_credit REAL NOT NULL DEFAULT 500,
            created_at TEXT NOT NULL,
            FOREIGN KEY (participant_id) REFERENCES participants(id)
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS order_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            order_id INTEGER NOT NULL,
            product_id INTEGER NOT NULL,
            quantity INTEGER NOT NULL DEFAULT 1,
            unit_price REAL NOT NULL,
            created_at TEXT NOT NULL,
            FOREIGN KEY (order_id) REFERENCES orders(id),
            FOREIGN KEY (product_id) REFERENCES products(id)
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS feedback (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            participant_id INTEGER NOT NULL,
            liking_score INTEGER,
            relevance_score INTEGER,
            ease_of_use_score INTEGER,
            comments TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY (participant_id) REFERENCES participants(id)
        )
        """
    )

    conn.commit()
    conn.close()


def seed_products_from_json():
    products_file = DATA_DIR / "products.json"
    if not products_file.exists():
        return

    try:
        with open(products_file, "r", encoding="utf-8") as f:
            products = json.load(f)
    except Exception:
        return

    conn = get_db_connection()
    cur = conn.cursor()

    for p in products:
        try:
            source_id = int(p.get("id"))
            name = str(p.get("name", "")).strip()
            category = str(p.get("category", "")).strip()
            target_gender = str(p.get("target_gender", "")).strip()
            price = float(p.get("price", 0))
            image_path = str(p.get("image", "")).strip()
        except Exception:
            continue

        if not name or price <= 0:
            continue

        cur.execute(
            """
            INSERT INTO products (source_id, name, category, target_gender, price, image_path, is_active)
            VALUES (?, ?, ?, ?, ?, ?, 1)
            ON CONFLICT(source_id) DO UPDATE SET
                name=excluded.name,
                category=excluded.category,
                target_gender=excluded.target_gender,
                price=excluded.price,
                image_path=excluded.image_path,
                is_active=1
            """,
            (source_id, name, category, target_gender, price, image_path),
        )

    conn.commit()
    conn.close()


@app.before_request
def ensure_db_ready():
    init_db()
    seed_products_from_json()


def generate_participant_code() -> str:
    return "P" + datetime.utcnow().strftime("%Y%m%d-%H%M%S-%f")[:-3]


def to_int(value, default=None):
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def to_float(value, default=None):
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def is_valid_email(email: str) -> bool:
    return bool(re.match(r"^[^\s@]+@[^\s@]+\.[^\s@]+$", email or ""))


def clean_text(value: str, max_len: int = 255) -> str:
    return (value or "").strip()[:max_len]


def get_all_active_products():
    conn = get_db_connection()
    rows = conn.execute(
        """
        SELECT id, source_id, name, category, target_gender, price, image_path
        FROM products
        WHERE is_active = 1
        ORDER BY source_id ASC
        """
    ).fetchall()
    conn.close()
    return rows


def get_product_by_db_id(product_db_id: int):
    conn = get_db_connection()
    row = conn.execute(
        """
        SELECT id, source_id, name, category, target_gender, price, image_path
        FROM products
        WHERE id = ? AND is_active = 1
        """,
        (product_db_id,),
    ).fetchone()
    conn.close()
    return row


def build_cart_details():
    cart = session.get("cart", {})
    details = []
    total = 0.0

    for pid_str, qty in cart.items():
        pid = to_int(pid_str)
        quantity = to_int(qty, 0)

        if not pid or quantity <= 0:
            continue

        product = get_product_by_db_id(pid)
        if not product:
            continue

        price = float(product["price"])
        subtotal = round(price * quantity, 2)
        total += subtotal

        details.append(
            {
                "product_id": product["id"],
                "name": product["name"],
                "category": product["category"],
                "target_gender": product["target_gender"],
                "price": price,
                "quantity": quantity,
                "subtotal": subtotal,
            }
        )

    total = round(total, 2)
    remaining = round(app.config["STARTING_CREDIT"] - total, 2)
    return details, total, remaining


def require_admin():
    return session.get("is_admin", False) is True


def export_all_tables_to_excel() -> Path:
    conn = get_db_connection()
    cur = conn.cursor()

    tables = ["participants", "context_inputs", "products", "orders", "order_items", "feedback"]

    wb = Workbook()
    first_sheet = True

    for table in tables:
        cur.execute(f"SELECT * FROM {table}")
        rows = cur.fetchall()
        headers = [d[0] for d in cur.description]

        ws = wb.active if first_sheet else wb.create_sheet(title=table)
        ws.title = table
        first_sheet = False

        ws.append(headers)
        for row in rows:
            ws.append([row[h] for h in headers])

    conn.close()

    filename = f"research_export_{datetime.utcnow().strftime('%Y%m%d_%H%M%S')}.xlsx"
    out_path = EXPORTS_DIR / filename
    wb.save(out_path)
    return out_path


def export_master_to_excel() -> Path:
    conn = get_db_connection()
    cur = conn.cursor()

    query = """
    SELECT
        p.id AS participant_id,
        p.participant_code,
        p.full_name,
        p.age,
        p.email,
        p.phone,
        p.gender,
        p.ethnicity,
        p.consent,
        p.created_at AS participant_created_at,
        c.temperature,
        c.wind_speed,
        c.humidity,
        c.weather_condition,
        c.mood,
        c.created_at AS context_created_at,
        o.total_spent,
        o.remaining_credit,
        o.created_at AS order_created_at,
        COALESCE(oi_summary.total_items, 0) AS total_items_in_cart,
        COALESCE(oi_summary.total_quantity, 0) AS total_quantity_selected,
        f.liking_score,
        f.relevance_score,
        f.ease_of_use_score,
        f.comments,
        f.created_at AS feedback_created_at
    FROM participants p
    LEFT JOIN context_inputs c ON c.participant_id = p.id
    LEFT JOIN orders o ON o.participant_id = p.id
    LEFT JOIN (
        SELECT
            o2.participant_id AS participant_id,
            COUNT(oi.id) AS total_items,
            COALESCE(SUM(oi.quantity), 0) AS total_quantity
        FROM orders o2
        LEFT JOIN order_items oi ON oi.order_id = o2.id
        GROUP BY o2.participant_id
    ) oi_summary ON oi_summary.participant_id = p.id
    LEFT JOIN feedback f ON f.participant_id = p.id
    ORDER BY p.id ASC
    """
    cur.execute(query)
    rows = cur.fetchall()
    headers = [d[0] for d in cur.description]
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "research_master"
    ws.append(headers)
    for row in rows:
        ws.append([row[h] for h in headers])

    filename = f"research_master_{datetime.utcnow().strftime('%Y%m%d_%H%M%S')}.xlsx"
    out_path = EXPORTS_DIR / filename
    wb.save(out_path)
    return out_path


@app.route("/")
def home():
    return redirect(url_for("page1_participant"))


@app.route("/new")
def start_new_response():
    session.clear()
    return redirect(url_for("page1_participant"))


@app.route("/page1", methods=["GET", "POST"])
def page1_participant():
    if request.method == "POST":
        if session.get("is_completed"):
            session.clear()

        full_name = clean_text(request.form.get("full_name"), 120)
        age = to_int(request.form.get("age"))
        email = clean_text(request.form.get("email"), 120)
        phone = clean_text(request.form.get("phone"), 40)
        gender = clean_text(request.form.get("gender"), 40)
        ethnicity = clean_text(request.form.get("ethnicity"), 80)
        consent = 1 if request.form.get("consent") == "on" else 0

        if not full_name or age is None or not email:
            flash("Please fill in name, age, and email.", "error")
            return render_template("page1_participant.html")
        if age < 10 or age > 100:
            flash("Please provide a valid age between 10 and 100.", "error")
            return render_template("page1_participant.html")
        if not is_valid_email(email):
            flash("Please provide a valid email address.", "error")
            return render_template("page1_participant.html")
        if consent != 1:
            flash("Consent is required to continue.", "error")
            return render_template("page1_participant.html")

        participant_code = generate_participant_code()
        created_at = datetime.utcnow().isoformat()

        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO participants
            (participant_code, full_name, age, email, phone, gender, ethnicity, consent, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (participant_code, full_name, age, email, phone, gender, ethnicity, consent, created_at),
        )
        participant_id = cur.lastrowid
        conn.commit()
        conn.close()

        session["participant_id"] = participant_id
        session["participant_code"] = participant_code
        session["is_completed"] = False
        session["checked_out"] = False
        session["cart"] = {}

        return redirect(url_for("page2_context"))

    return render_template("page1_participant.html")


@app.route("/page2", methods=["GET", "POST"])
def page2_context():
    if "participant_id" not in session:
        flash("Please start from Page 1.", "error")
        return redirect(url_for("page1_participant"))

    if request.method == "POST":
        temperature = to_float(request.form.get("temperature"))
        wind_speed = to_float(request.form.get("wind_speed"))
        humidity = to_float(request.form.get("humidity"))
        weather_condition = clean_text(request.form.get("weather_condition"), 20).lower()
        mood = clean_text(request.form.get("mood"), 120)

        allowed_weather = {"normal", "sunny", "cold", "snow", "windy", "raining"}
        if weather_condition not in allowed_weather:
            flash("Please select a valid weather condition.", "error")
            return render_template("page2_context.html")

        created_at = datetime.utcnow().isoformat()

        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("SELECT id FROM context_inputs WHERE participant_id = ?", (session["participant_id"],))
        existing = cur.fetchone()

        if existing:
            cur.execute(
                """
                UPDATE context_inputs
                SET temperature=?, wind_speed=?, humidity=?, weather_condition=?, mood=?, created_at=?
                WHERE participant_id=?
                """,
                (temperature, wind_speed, humidity, weather_condition, mood, created_at, session["participant_id"]),
            )
        else:
            cur.execute(
                """
                INSERT INTO context_inputs
                (participant_id, temperature, wind_speed, humidity, weather_condition, mood, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (session["participant_id"], temperature, wind_speed, humidity, weather_condition, mood, created_at),
            )

        conn.commit()
        conn.close()

        session["weather_condition"] = weather_condition
        return redirect(url_for("page3_shop"))

    return render_template("page2_context.html")


@app.route("/page3", methods=["GET"])
def page3_shop():
    if "participant_id" not in session:
        flash("Please start from Page 1.", "error")
        return redirect(url_for("page1_participant"))

    products = get_all_active_products()
    cart_items, total, remaining = build_cart_details()

    return render_template(
        "page3_shop.html",
        products=products,
        cart_items=cart_items,
        total=total,
        remaining=remaining,
        credit=app.config["STARTING_CREDIT"],
        weather=session.get("weather_condition", "normal"),
    )


@app.route("/page3/add/<int:product_id>", methods=["POST"])
def add_to_cart(product_id):
    if "participant_id" not in session:
        flash("Please start from Page 1.", "error")
        return redirect(url_for("page1_participant"))

    quantity = to_int(request.form.get("quantity"), 1)
    quantity = max(1, min(10, quantity if quantity is not None else 1))

    product = get_product_by_db_id(product_id)
    if not product:
        flash("Product not found.", "error")
        return redirect(url_for("page3_shop"))

    cart = session.get("cart", {})
    key = str(product_id)
    cart[key] = cart.get(key, 0) + quantity
    session["cart"] = cart

    _, total, _ = build_cart_details()
    if total > app.config["STARTING_CREDIT"]:
        cart[key] = cart.get(key, 0) - quantity
        if cart[key] <= 0:
            cart.pop(key, None)
        session["cart"] = cart
        flash("Cannot add item: exceeds $500 credit limit.", "error")
    else:
        flash("Item added to cart.", "success")

    return redirect(url_for("page3_shop"))


@app.route("/page3/remove/<int:product_id>", methods=["POST"])
def remove_from_cart(product_id):
    if "participant_id" not in session:
        flash("Please start from Page 1.", "error")
        return redirect(url_for("page1_participant"))

    cart = session.get("cart", {})
    cart.pop(str(product_id), None)
    session["cart"] = cart
    flash("Item removed from cart.", "success")
    return redirect(url_for("page3_shop"))


@app.route("/page3/checkout", methods=["POST"])
def checkout():
    if "participant_id" not in session:
        flash("Please start from Page 1.", "error")
        return redirect(url_for("page1_participant"))

    cart_items, total, remaining = build_cart_details()
    if not cart_items:
        flash("Your cart is empty.", "error")
        return redirect(url_for("page3_shop"))
    if total > app.config["STARTING_CREDIT"]:
        flash("Total exceeds credit limit.", "error")
        return redirect(url_for("page3_shop"))

    created_at = datetime.utcnow().isoformat()
    conn = get_db_connection()
    cur = conn.cursor()

    cur.execute("SELECT id FROM orders WHERE participant_id = ?", (session["participant_id"],))
    existing_order = cur.fetchone()

    if existing_order:
        order_id = existing_order["id"]
        cur.execute(
            "UPDATE orders SET total_spent=?, remaining_credit=?, created_at=? WHERE id=?",
            (total, remaining, created_at, order_id),
        )
        cur.execute("DELETE FROM order_items WHERE order_id = ?", (order_id,))
    else:
        cur.execute(
            "INSERT INTO orders (participant_id, total_spent, remaining_credit, created_at) VALUES (?, ?, ?, ?)",
            (session["participant_id"], total, remaining, created_at),
        )
        order_id = cur.lastrowid

    for item in cart_items:
        cur.execute(
            "INSERT INTO order_items (order_id, product_id, quantity, unit_price, created_at) VALUES (?, ?, ?, ?, ?)",
            (order_id, item["product_id"], item["quantity"], item["price"], created_at),
        )

    conn.commit()
    conn.close()

    session["checked_out"] = True
    return redirect(url_for("page4_feedback"))


@app.route("/page4", methods=["GET", "POST"])
def page4_feedback():
    if "participant_id" not in session:
        flash("Please start from Page 1.", "error")
        return redirect(url_for("page1_participant"))
    if not session.get("checked_out"):
        flash("Please complete checkout on Page 3 before feedback.", "error")
        return redirect(url_for("page3_shop"))

    if request.method == "POST":
        liking_score = to_int(request.form.get("liking_score"))
        relevance_score = to_int(request.form.get("relevance_score"))
        ease_of_use_score = to_int(request.form.get("ease_of_use_score"))
        comments = clean_text(request.form.get("comments"), 2000)
        created_at = datetime.utcnow().isoformat()

        if any(v is None for v in [liking_score, relevance_score, ease_of_use_score]):
            flash("Please answer all required rating questions.", "error")
            return render_template("page4_feedback.html")

        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("SELECT id FROM feedback WHERE participant_id = ?", (session["participant_id"],))
        existing = cur.fetchone()

        if existing:
            cur.execute(
                """
                UPDATE feedback
                SET liking_score=?, relevance_score=?, ease_of_use_score=?, comments=?, created_at=?
                WHERE participant_id=?
                """,
                (liking_score, relevance_score, ease_of_use_score, comments, created_at, session["participant_id"]),
            )
        else:
            cur.execute(
                """
                INSERT INTO feedback (participant_id, liking_score, relevance_score, ease_of_use_score, comments, created_at)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (session["participant_id"], liking_score, relevance_score, ease_of_use_score, comments, created_at),
            )

        conn.commit()
        conn.close()
        session["is_completed"] = True
        return redirect(url_for("thank_you"))

    return render_template("page4_feedback.html")


@app.route("/thank-you")
def thank_you():
    return render_template("thank_you.html")


@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        if request.form.get("password", "") == app.config["ADMIN_EXPORT_PASSWORD"]:
            session["is_admin"] = True
            flash("Admin login successful.", "success")
            return redirect(url_for("admin_export_excel"))
        flash("Invalid password.", "error")
    return render_template("admin_login.html")


@app.route("/admin/export/excel")
def admin_export_excel():
    if not require_admin():
        flash("Admin login required.", "error")
        return redirect(url_for("admin_login"))
    p = export_all_tables_to_excel()
    return send_file(
        p, as_attachment=True, download_name=p.name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/admin/export/master")
def admin_export_master():
    if not require_admin():
        flash("Admin login required.", "error")
        return redirect(url_for("admin_login"))
    p = export_master_to_excel()
    return send_file(
        p, as_attachment=True, download_name=p.name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/health")
def health():
    return {"status": "ok"}, 200


if __name__ == "__main__":
    app.run(debug=True)
