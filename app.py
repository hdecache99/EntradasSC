from flask import Flask, render_template, request, jsonify, send_from_directory, send_file, session, redirect, url_for
import openpyxl
import os
import json
import uuid
import secrets
import unicodedata
import urllib.request
from datetime import datetime
from functools import wraps
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024  # 10 MB max
app.secret_key = os.environ.get("SECRET_KEY", secrets.token_hex(32))

ADMIN_PASSWORD    = os.environ.get("ADMIN_PASSWORD", "sagrado2026")
PORTERIA_PASSWORD = os.environ.get("PORTERIA_PASSWORD", "porteria2026")

BASE     = os.path.dirname(__file__)
DATA_DIR = os.environ.get("DATA_DIR", BASE)

EXCEL_PATH    = os.path.join(BASE, "Pagos Zumba 9 may.xlsx")
CHECKINS_PATH  = os.path.join(DATA_DIR, "checkins.json")
PAYMENTS_PATH  = os.path.join(DATA_DIR, "payments.json")
ACCOUNTS_PATH  = os.path.join(DATA_DIR, "accounts.json")
UPLOADS_DIR    = os.path.join(DATA_DIR, "uploads")
os.makedirs(UPLOADS_DIR, exist_ok=True)
EVENT_NAME = "Comedy show"
PRECIO = 3500

SHEET_LABELS = {
    "secion 11-1":  "11-1",
    "seccion 11-2": "11-2",
    "sección 11-3": "11-3",
    "seccion 11-4": "11-4",
}
ALLOWED = {"jpg", "jpeg", "png", "webp", "heic", "pdf"}


# ── helpers ──────────────────────────────────────────────────────────────────

def _load(path):
    if not os.path.exists(path):
        return {}
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)

def _save(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def allowed(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED


# ── data layer ────────────────────────────────────────────────────────────────

def load_data():
    wb       = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    checkins = _load(CHECKINS_PATH)
    payments = _load(PAYMENTS_PATH)
    students = []

    for sheet_name in wb.sheetnames:
        ws   = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        sec  = SHEET_LABELS.get(sheet_name, sheet_name)

        for i, row in enumerate(rows, start=1):
            if i < 4 or not isinstance(row[0], int):
                continue
            sid            = f"{sheet_name}||{i}"
            cantidad_excel = row[3] if isinstance(row[3], int) else 0
            ci             = checkins.get(sid, {})
            pm       = payments.get(sid, {})
            ver      = pm.get("status", "")          # "" | "por_verificar" | "confirmado" | "rechazado"
            pagado   = row[5] == "pago" or ver == "confirmado"
            cantidad = pm.get("cantidad") or cantidad_excel

            students.append({
                "id":           sid,
                "sheet":        sheet_name,
                "section":      sec,
                "row":          i,
                "numero":       row[0],
                "cedula":       str(row[1]) if row[1] else "",
                "nombre":       row[2] or "",
                "cantidad":     cantidad,
                "monto":        cantidad * PRECIO,
                "pagado":       pagado,
                "verificacion": ver,
                "imagen":       pm.get("imagen", ""),
                "ingresaron":   ci.get("ingresaron", 0),
                "hora_ingreso": ci.get("hora", ""),
                "tokens":           pm.get("tokens", []),
                "encargado_cedula": pm.get("encargado_cedula", ""),
                "encargado_nombre": pm.get("encargado_nombre", ""),
            })

    return students


def save_payment_excel(sheet_name, row_num, cantidad, pagado):
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb[sheet_name]
    ws.cell(row=row_num, column=4).value = cantidad if cantidad > 0 else None
    ws.cell(row=row_num, column=5).value = f"=D{row_num}*{PRECIO}" if cantidad > 0 else None
    ws.cell(row=row_num, column=6).value = "pago" if pagado else None
    wb.save(EXCEL_PATH)


# ── auth ──────────────────────────────────────────────────────────────────────

def login_required(role):
    def decorator(f):
        @wraps(f)
        def wrapper(*args, **kwargs):
            if session.get("role") != role:
                return redirect(url_for("login", next=request.path, role=role))
            return f(*args, **kwargs)
        return wrapper
    return decorator

@app.route("/login", methods=["GET", "POST"])
def login():
    role  = request.args.get("role", "admin")
    next_ = request.args.get("next", "/" + role if role != "admin" else "/admin")
    error = ""
    if request.method == "POST":
        role     = request.form.get("role", "admin")
        password = request.form.get("password", "")
        next_    = request.form.get("next", "/admin")
        expected = ADMIN_PASSWORD if role == "admin" else PORTERIA_PASSWORD
        if password == expected:
            session["role"] = role
            return redirect(next_)
        error = "Contraseña incorrecta."
    return render_template("login.html", role=role, next=next_, error=error)

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("menu"))

# ── routes ────────────────────────────────────────────────────────────────────

@app.route("/")
def menu():
    return render_template("menu.html")

@app.route("/admin")
@login_required("admin")
def index():
    return render_template("index.html")

@app.route("/porteria")
@login_required("porteria")
def porteria():
    return render_template("porteria.html")

@app.route("/registro")
def registro():
    return render_template("registro.html")

def _norm(text):
    return ''.join(
        c for c in unicodedata.normalize('NFD', text.lower())
        if unicodedata.category(c) != 'Mn'
    )

@app.route("/api/buscar")
def api_buscar():
    nombre = request.args.get("nombre", "").strip()
    if len(nombre) < 2:
        return jsonify([])
    words    = _norm(nombre).split()
    students = load_data()
    hits     = [s for s in students if all(w in _norm(s["nombre"]) for w in words)]
    return jsonify(hits)

@app.route("/uploads/<filename>")
def uploaded_file(filename):
    return send_from_directory(UPLOADS_DIR, filename)

@app.route("/api/students")
def api_students():
    return jsonify(load_data())


@app.route("/api/pay", methods=["POST"])
def api_pay():
    data     = request.json
    sid      = data["id"]
    sheet, row = sid.split("||")
    row      = int(row)
    cantidad = int(data.get("cantidad", 1))
    pagado   = bool(data.get("pagado", True))
    save_payment_excel(sheet, row, cantidad if pagado else 0, pagado)
    payments = _load(PAYMENTS_PATH)
    if pagado:
        entry    = payments.get(sid, {})
        entry["cantidad"]  = cantidad
        entry["status"]    = "confirmado"
        entry["timestamp"] = datetime.now().strftime("%d/%m/%Y %H:%M")
        existing = entry.get("tokens", [])
        while len(existing) < cantidad:
            existing.append({"token": secrets.token_urlsafe(20),
                             "ticket": len(existing) + 1,
                             "used": False, "hora": ""})
        entry["tokens"] = existing
        payments[sid] = entry
    else:
        if sid in payments:
            img_path = os.path.join(UPLOADS_DIR, payments[sid].get("imagen", ""))
            if os.path.exists(img_path):
                os.remove(img_path)
            del payments[sid]
    _save(PAYMENTS_PATH, payments)
    return jsonify({"ok": True})


@app.route("/api/upload", methods=["POST"])
def api_upload():
    sid              = request.form.get("id")
    file             = request.files.get("imagen")
    cantidad         = request.form.get("cantidad")
    encargado_cedula = request.form.get("encargado_cedula", "")
    if not sid or not file or not allowed(file.filename):
        return jsonify({"ok": False, "error": "Archivo inválido"}), 400

    ext      = file.filename.rsplit(".", 1)[1].lower()
    filename = f"{uuid.uuid4().hex}.{ext}"
    file.save(os.path.join(UPLOADS_DIR, filename))

    payments = _load(PAYMENTS_PATH)
    prev     = payments.get(sid, {})
    if prev.get("imagen"):
        old = os.path.join(UPLOADS_DIR, prev["imagen"])
        if os.path.exists(old):
            os.remove(old)

    entry = {
        "imagen":    filename,
        "status":    "por_verificar",
        "timestamp": datetime.now().strftime("%d/%m/%Y %H:%M"),
    }
    if cantidad and cantidad.isdigit():
        entry["cantidad"] = int(cantidad)
    if encargado_cedula:
        entry["encargado_cedula"] = encargado_cedula
        encargado_nombre = request.form.get("encargado_nombre", "")
        if encargado_nombre:
            entry["encargado_nombre"] = encargado_nombre
    payments[sid] = entry
    _save(PAYMENTS_PATH, payments)
    return jsonify({"ok": True, "imagen": filename})


@app.route("/api/verify", methods=["POST"])
def api_verify():
    data   = request.json
    sid    = data["id"]
    action = data["action"]   # "confirmar" | "rechazar" | "quitar"

    payments = _load(PAYMENTS_PATH)
    if action == "quitar":
        if sid in payments:
            img_path = os.path.join(UPLOADS_DIR, payments[sid].get("imagen", ""))
            if os.path.exists(img_path):
                os.remove(img_path)
            del payments[sid]
        sheet, row = sid.split("||")
        save_payment_excel(sheet, int(row), 0, False)
    else:
        entry = payments.get(sid, {})
        entry["status"]    = "confirmado" if action == "confirmar" else "rechazado"
        entry["timestamp"] = datetime.now().strftime("%d/%m/%Y %H:%M")
        payments[sid]      = entry
        # mirror to excel when confirming
        if action == "confirmar":
            qty_tokens = entry.get("cantidad") or 2
            existing   = entry.get("tokens", [])
            while len(existing) < qty_tokens:
                existing.append({"token": secrets.token_urlsafe(20),
                                 "ticket": len(existing) + 1,
                                 "used": False, "hora": ""})
            entry["tokens"] = existing
            sheet, row = sid.split("||")
            wb  = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
            ws  = wb[sheet]
            qty = payments[sid].get("cantidad") or ws.cell(row=int(row), column=4).value or 1
            save_payment_excel(sheet, int(row), qty, True)

    _save(PAYMENTS_PATH, payments)
    return jsonify({"ok": True})


@app.route("/api/checkin", methods=["POST"])
def api_checkin():
    data       = request.json
    sid        = data["id"]
    ingresaron = int(data.get("ingresaron", 1))
    checkins   = _load(CHECKINS_PATH)
    if ingresaron == 0:
        checkins.pop(sid, None)
    else:
        checkins[sid] = {
            "ingresaron": ingresaron,
            "hora":       datetime.now().strftime("%H:%M"),
        }
    _save(CHECKINS_PATH, checkins)
    return jsonify({"ok": True})


@app.route("/api/generar-tokens", methods=["POST"])
def api_generar_tokens():
    """Genera tokens para pagos confirmados que no los tienen todavía."""
    payments = _load(PAYMENTS_PATH)
    generados = 0
    for sid, pm in payments.items():
        if pm.get("status") == "confirmado":
            qty      = pm.get("cantidad") or 2
            existing = pm.get("tokens", [])
            if len(existing) < qty:
                while len(existing) < qty:
                    existing.append({"token": secrets.token_urlsafe(20),
                                     "ticket": len(existing) + 1,
                                     "used": False, "hora": ""})
                pm["tokens"] = existing
                generados += 1
    _save(PAYMENTS_PATH, payments)
    return jsonify({"ok": True, "generados": generados})


@app.route("/api/nombre-cedula")
def api_nombre_cedula():
    cedula = request.args.get("cedula", "").strip()
    if not cedula:
        return jsonify({"ok": False, "nombre": ""})
    try:
        url = f"https://api.hacienda.go.cr/fe/ae?identification={cedula}"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=4) as r:
            data = json.loads(r.read().decode())
        nombre = data.get("nombre", "")
        return jsonify({"ok": bool(nombre), "nombre": nombre})
    except Exception:
        return jsonify({"ok": False, "nombre": ""})


@app.route("/api/scan", methods=["POST"])
def api_scan():
    token    = request.json.get("token", "").strip()
    payments = _load(PAYMENTS_PATH)

    for sid, pm in payments.items():
        for t in pm.get("tokens", []):
            if t["token"] != token:
                continue
            students = load_data()
            s        = next((x for x in students if x["id"] == sid), {})
            nombre   = s.get("nombre", "Desconocido")
            if t["used"]:
                return jsonify({"ok": False, "reason": "ya_usado",
                                "nombre": nombre, "ticket": t["ticket"], "hora": t["hora"]})
            hora       = datetime.now().strftime("%H:%M")
            t["used"]  = True
            t["hora"]  = hora
            _save(PAYMENTS_PATH, payments)
            checkins        = _load(CHECKINS_PATH)
            ci              = checkins.get(sid, {"ingresaron": 0})
            ci["ingresaron"] = ci.get("ingresaron", 0) + 1
            ci["hora"]      = hora
            checkins[sid]   = ci
            _save(CHECKINS_PATH, checkins)
            return jsonify({"ok": True, "nombre": nombre, "ticket": t["ticket"], "hora": hora})

    return jsonify({"ok": False, "reason": "invalido"})


@app.route("/api/descargar-excel")
def api_descargar_excel():
    return send_file(EXCEL_PATH, as_attachment=True,
                     download_name="pagos_comedy_show.xlsx")


@app.route("/api/registrar", methods=["POST"])
def api_registrar():
    data     = request.json
    cedula   = data.get("cedula", "").strip()
    nombre   = data.get("nombre", "").strip()
    password = data.get("password", "")
    if not cedula or not nombre or not password:
        return jsonify({"ok": False, "error": "Campos incompletos"}), 400
    accounts = _load(ACCOUNTS_PATH)
    if cedula in accounts:
        return jsonify({"ok": False, "error": "Ya existe una cuenta con esa cédula"}), 400
    accounts[cedula] = {
        "nombre":   nombre,
        "password": generate_password_hash(password),
    }
    _save(ACCOUNTS_PATH, accounts)
    return jsonify({"ok": True, "nombre": nombre})


@app.route("/api/login", methods=["POST"])
def api_login():
    data     = request.json
    cedula   = data.get("cedula", "").strip()
    password = data.get("password", "")
    accounts = _load(ACCOUNTS_PATH)
    account  = accounts.get(cedula)
    if not account:
        return jsonify({"ok": False, "error": "Cédula no registrada"}), 401
    if not check_password_hash(account["password"], password):
        return jsonify({"ok": False, "error": "Contraseña incorrecta"}), 401
    return jsonify({"ok": True, "nombre": account["nombre"]})


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    is_local = port == 5000
    if is_local:
        import webbrowser
        webbrowser.open("http://localhost:5000")
    app.run(host="0.0.0.0", port=port, debug=False, threaded=True)
