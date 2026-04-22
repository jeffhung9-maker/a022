from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file, abort, jsonify
import os, json, hashlib, datetime, mimetypes, time
from openpyxl import load_workbook

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")

# Render can use a persistent disk mounted at /opt/render/project/src/storage
# You can override this path with RENDER_STORAGE_PATH
DEFAULT_STORAGE = os.path.join(BASE_DIR, "storage")
STORAGE_DIR = os.environ.get("RENDER_STORAGE_PATH", DEFAULT_STORAGE)

DATA_DIR = os.path.join(STORAGE_DIR, "data")
UPLOAD_DIR = os.path.join(STORAGE_DIR, "uploads")
USERS_FILE = os.path.join(DATA_DIR, "users.json")
SYSTEMS_FILE = os.path.join(DATA_DIR, "systems.json")
FILE_META_FILE = os.path.join(DATA_DIR, "file_meta.json")
TEXT_FILE = os.path.join(DATA_DIR, "site_text.json")
LOCK_FILE = os.path.join(DATA_DIR, "lock_state.json")

os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(UPLOAD_DIR, exist_ok=True)

def hash_pw(p):
    return hashlib.sha256(p.encode("utf-8")).hexdigest()

DEFAULT_USERS = {
    "admin": {"pw": hash_pw("Admin@123456"), "role": "admin"},
    "viewer": {"pw": hash_pw("Viewer@123456"), "role": "viewer"}
}
DEFAULT_SYSTEMS = [
    {"code":"SAP","label":"SAP"},{"code":"AD","label":"AD"},{"code":"Email","label":"Email"},
    {"code":"VPN","label":"VPN"},{"code":"CRM","label":"CRM"},{"code":"HR","label":"HR"},
    {"code":"ERP","label":"ERP"},{"code":"NAS","label":"NAS"},{"code":"BO","label":"BO"},
    {"code":"MES","label":"MES"},{"code":"OA","label":"OA"},{"code":"Portal","label":"Portal"},
    {"code":"BI","label":"BI"},{"code":"Payroll","label":"Payroll"},{"code":"EIP","label":"EIP"},
    {"code":"DMS","label":"DMS"},{"code":"WMS","label":"WMS"},{"code":"POS","label":"POS"},
    {"code":"Helpdesk","label":"Helpdesk"},{"code":"Others","label":"Others"}
]
DEFAULT_TEXT = {
    "home_title":"系統列表",
    "home_intro":"登入後可查看系統資料；管理者可修改網站文字與系統名稱。",
    "footer_text":"Powered by Internal Admin System"
}
DEFAULT_LOCK = {}

for path, default in [
    (USERS_FILE, DEFAULT_USERS),
    (SYSTEMS_FILE, DEFAULT_SYSTEMS),
    (FILE_META_FILE, {}),
    (TEXT_FILE, DEFAULT_TEXT),
    (LOCK_FILE, DEFAULT_LOCK),
]:
    if not os.path.exists(path):
        with open(path, "w", encoding="utf-8") as f:
            json.dump(default, f, ensure_ascii=False, indent=2)

def load_json(path, default):
    if not os.path.exists(path):
        with open(path, "w", encoding="utf-8") as f:
            json.dump(default, f, ensure_ascii=False, indent=2)
        return default
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)

def save_json(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def load_users(): return load_json(USERS_FILE, DEFAULT_USERS)
def load_systems(): return load_json(SYSTEMS_FILE, DEFAULT_SYSTEMS)
def load_meta(): return load_json(FILE_META_FILE, {})
def save_meta(data): save_json(FILE_META_FILE, data)
def load_text(): return load_json(TEXT_FILE, DEFAULT_TEXT)
def save_text(data): save_json(TEXT_FILE, data)
def load_lock(): return load_json(LOCK_FILE, DEFAULT_LOCK)
def save_lock(data): save_json(LOCK_FILE, data)

def ensure_system_dirs():
    for s in load_systems():
        os.makedirs(os.path.join(UPLOAD_DIR, s["code"]), exist_ok=True)
ensure_system_dirs()

ALLOWED_EXTENSIONS = {"xlsx","xlsm","pdf","doc","docx","ppt","pptx","txt","png","jpg","jpeg","gif","webp"}

app = Flask(__name__, template_folder=TEMPLATES_DIR)
app.secret_key = os.environ.get("SECRET_KEY", "change-me-in-render")

def allowed(filename):
    return "." in filename and filename.rsplit(".",1)[1].lower() in ALLOWED_EXTENSIONS

def is_admin():
    return session.get("role") == "admin"

def split_name(original_name):
    if "." in original_name:
        base, ext = original_name.rsplit(".", 1)
        return base, "." + ext.lower()
    return original_name, ""

def versioned_filename(folder, original_name):
    base, ext = split_name(original_name)
    candidate = original_name
    path = os.path.join(folder, candidate)
    if not os.path.exists(path):
        return candidate
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"{base}_{stamp}{ext}"

def canonical_base(filename):
    name = filename.rsplit(".", 1)[0]
    parts = name.rsplit("_", 2)
    if len(parts) == 3 and len(parts[1]) == 8 and parts[1].isdigit() and len(parts[2]) == 6 and parts[2].isdigit():
        return parts[0]
    return name

def get_system_map():
    return {s["code"]: s["label"] for s in load_systems()}

@app.route("/")
def index():
    if "user" not in session:
        return redirect(url_for("login"))
    ensure_system_dirs()
    systems = load_systems()
    meta = load_meta()
    text = load_text()
    q = request.args.get("q", "").strip().lower()
    rows = []
    for s in systems:
        path = os.path.join(UPLOAD_DIR, s["code"])
        files = [f for f in os.listdir(path) if f != "KEEP.txt"]
        if q:
            filtered = []
            for f in files:
                info = meta.get(f"{s['code']}::{f}", {})
                display = info.get("name", f) if isinstance(info, dict) else f
                if q in display.lower() or q in f.lower():
                    filtered.append(f)
            files = filtered
        files = sorted(files, reverse=True)
        latest = files[0] if files else "-"
        latest_display = "-"
        latest_time = "-"
        count = len(files)
        if latest != "-":
            info = meta.get(f"{s['code']}::{latest}", {})
            if isinstance(info, dict):
                latest_display = info.get("name", latest)
                latest_time = info.get("time", "-")
            else:
                latest_display = latest
        if q and count == 0:
            continue
        rows.append({
            "code": s["code"],
            "label": s["label"],
            "count": count,
            "latest_display": latest_display,
            "latest_time": latest_time
        })
    return render_template("index.html", rows=rows, text=text, user=session.get("user"), role=session.get("role"), search=request.args.get("q",""))

@app.route("/search")
def search_page():
    if "user" not in session:
        return redirect(url_for("login"))
    q = request.args.get("q", "").strip()
    results = []
    meta = load_meta()
    system_map = get_system_map()
    if q:
        q_lower = q.lower()
        for code, label in system_map.items():
            path = os.path.join(UPLOAD_DIR, code)
            files = [f for f in os.listdir(path) if f != "KEEP.txt"]
            for f in files:
                info = meta.get(f"{code}::{f}", {})
                display = info.get("name", f) if isinstance(info, dict) else f
                upload_time = info.get("time", "-") if isinstance(info, dict) else "-"
                if q_lower in display.lower() or q_lower in f.lower():
                    results.append({
                        "code": code,
                        "system_label": label,
                        "saved": f,
                        "display": display,
                        "time": upload_time
                    })
        results = sorted(results, key=lambda x: x["time"], reverse=True)
    return render_template("search_results.html", q=q, results=results, user=session.get("user"), role=session.get("role"))

@app.route("/login", methods=["GET","POST"])
def login():
    lock_data = load_lock()
    if request.method == "POST":
        u = request.form.get("u","").strip()
        p = request.form.get("p","")
        now = time.time()
        state = lock_data.get(u, {"fail_count": 0, "locked_until": 0})

        if state.get("locked_until", 0) > now:
            remain = int(state["locked_until"] - now)
            flash(f"此帳號已鎖定，請 {remain} 秒後再試")
            return render_template("login.html")

        users = load_users()
        if u in users and users[u]["pw"] == hash_pw(p):
            lock_data[u] = {"fail_count": 0, "locked_until": 0}
            save_lock(lock_data)
            session["user"] = u
            session["role"] = users[u]["role"]
            flash("登入成功")
            return redirect(url_for("index"))

        fail_count = state.get("fail_count", 0) + 1
        if fail_count >= 3:
            lock_data[u] = {"fail_count": 0, "locked_until": now + 30}
            save_lock(lock_data)
            flash("密碼錯誤 3 次，帳號已鎖定 30 秒")
        else:
            lock_data[u] = {"fail_count": fail_count, "locked_until": 0}
            save_lock(lock_data)
            flash(f"登入失敗，已錯誤 {fail_count} 次")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    flash("已登出")
    return redirect(url_for("login"))

@app.route("/change-password", methods=["GET","POST"])
def change_password():
    if "user" not in session:
        return redirect(url_for("login"))
    if request.method == "POST":
        old_pw = request.form.get("old_pw", "")
        new_pw = request.form.get("new_pw", "")
        confirm_pw = request.form.get("confirm_pw", "")
        users = load_users()
        current_user = session["user"]

        if users[current_user]["pw"] != hash_pw(old_pw):
            flash("舊密碼錯誤")
            return redirect(url_for("change_password"))
        if len(new_pw) < 8:
            flash("新密碼至少 8 碼")
            return redirect(url_for("change_password"))
        if new_pw != confirm_pw:
            flash("新密碼不一致")
            return redirect(url_for("change_password"))

        users[current_user]["pw"] = hash_pw(new_pw)
        save_json(USERS_FILE, users)
        flash("密碼修改成功")
        return redirect(url_for("index"))
    return render_template("change_password.html")

@app.route("/text-admin", methods=["GET","POST"])
def text_admin():
    if "user" not in session or not is_admin():
        return redirect(url_for("index"))
    text = load_text()
    if request.method == "POST":
        text["home_title"] = request.form.get("home_title","")
        text["home_intro"] = request.form.get("home_intro","")
        text["footer_text"] = request.form.get("footer_text","")
        save_text(text)
        flash("文字已儲存")
        return redirect(url_for("text_admin"))
    return render_template("text_admin.html", text=text)

@app.route("/systems-admin", methods=["GET","POST"])
def systems_admin():
    if "user" not in session or not is_admin():
        return redirect(url_for("index"))
    systems = load_systems()
    if request.method == "POST":
        new_systems = []
        for s in systems:
            new_systems.append({"code": s["code"], "label": request.form.get(f"label_{s['code']}", s["label"]) or s["code"]})
        save_json(SYSTEMS_FILE, new_systems)
        flash("系統名稱已儲存")
        return redirect(url_for("systems_admin"))
    return render_template("systems_admin.html", systems=systems)

@app.route("/system/<code>")
def system_page(code):
    if "user" not in session:
        return redirect(url_for("login"))
    systems = load_systems()
    system_map = {s["code"]: s["label"] for s in systems}
    if code not in system_map:
        return "System not found", 404

    ensure_system_dirs()
    path = os.path.join(UPLOAD_DIR, code)
    files = [f for f in os.listdir(path) if f != "KEEP.txt"]
    files = sorted(files, reverse=True)

    search = request.args.get("q", "").strip().lower()
    meta = load_meta()

    version_groups = {}
    for f in files:
        info = meta.get(f"{code}::{f}", {})
        display = info.get("name", f) if isinstance(info, dict) else f
        upload_time = info.get("time", "-") if isinstance(info, dict) else "-"
        group_key = canonical_base(display)
        row = {"saved": f, "display": display, "time": upload_time}
        version_groups.setdefault(group_key, []).append(row)

    for k in version_groups:
        version_groups[k] = sorted(version_groups[k], key=lambda x: x["time"], reverse=True)

    grouped_rows = []
    for key, items in version_groups.items():
        if search:
            combined = " ".join([key] + [it["display"] for it in items]).lower()
            if search not in combined:
                continue
        grouped_rows.append({
            "group_name": key,
            "latest": items[0],
            "versions": items,
            "version_count": len(items)
        })

    grouped_rows = sorted(grouped_rows, key=lambda g: g["latest"]["time"], reverse=True)

    return render_template(
        "system.html",
        code=code,
        label=system_map[code],
        groups=grouped_rows,
        user=session.get("user"),
        role=session.get("role"),
        search=request.args.get("q","")
    )

def handle_uploaded_files(code, files):
    folder = os.path.join(UPLOAD_DIR, code)
    meta = load_meta()
    saved = []
    skipped = []
    for f in files:
        if not f or not getattr(f, "filename", ""):
            continue
        if not allowed(f.filename):
            skipped.append(f.filename)
            continue
        original_name = os.path.basename(f.filename)
        save_name = versioned_filename(folder, original_name)
        save_path = os.path.join(folder, save_name)
        f.save(save_path)
        meta[f"{code}::{save_name}"] = {
            "name": save_name,
            "time": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        saved.append(save_name)
    save_meta(meta)
    return saved, skipped

@app.route("/upload/<code>", methods=["POST"])
def upload(code):
    if "user" not in session:
        return redirect(url_for("login"))
    systems = load_systems()
    codes = {s["code"] for s in systems}
    if code not in codes:
        return "System not found", 404
    ensure_system_dirs()

    files = request.files.getlist("files")
    if not files or all((not f or not f.filename) for f in files):
        flash("請先選擇檔案")
        return redirect(url_for("system_page", code=code))

    saved, skipped = handle_uploaded_files(code, files)
    msg = f"成功上傳 {len(saved)} 個檔案"
    if skipped:
        msg += f"，略過 {len(skipped)} 個不支援格式"
    flash(msg)
    return redirect(url_for("system_page", code=code))

@app.route("/upload-api/<code>", methods=["POST"])
def upload_api(code):
    if "user" not in session:
        return jsonify({"ok": False, "message": "未登入"}), 401
    systems = load_systems()
    codes = {s["code"] for s in systems}
    if code not in codes:
        return jsonify({"ok": False, "message": "System not found"}), 404

    files = request.files.getlist("files")
    if not files or all((not f or not f.filename) for f in files):
        return jsonify({"ok": False, "message": "請先選擇檔案"}), 400

    saved, skipped = handle_uploaded_files(code, files)
    return jsonify({
        "ok": True,
        "saved_count": len(saved),
        "skipped_count": len(skipped),
        "saved": saved,
        "skipped": skipped
    })

@app.route("/download/<code>/<name>")
def download(code, name):
    if "user" not in session:
        return redirect(url_for("login"))
    return send_file(os.path.join(UPLOAD_DIR, code, name), as_attachment=True)

@app.route("/delete/<code>/<name>", methods=["POST"])
def delete(code, name):
    if "user" not in session:
        return redirect(url_for("login"))
    if not is_admin():
        flash("只有管理者可以刪除")
        return redirect(url_for("system_page", code=code))
    path = os.path.join(UPLOAD_DIR, code, name)
    if os.path.exists(path):
        os.remove(path)
    meta = load_meta()
    meta.pop(f"{code}::{name}", None)
    save_meta(meta)
    flash("已刪除")
    return redirect(url_for("system_page", code=code))

@app.route("/view/<code>/<name>")
def view_file(code, name):
    if "user" not in session:
        return redirect(url_for("login"))
    file_path = os.path.join(UPLOAD_DIR, code, name)
    if not os.path.exists(file_path):
        abort(404)
    ext = name.rsplit(".", 1)[-1].lower()

    if ext in ["pdf", "png", "jpg", "jpeg", "gif", "webp", "txt"]:
        mime_type, _ = mimetypes.guess_type(file_path)
        return send_file(file_path, mimetype=mime_type, as_attachment=False)

    if ext in ["xlsx", "xlsm"]:
        return redirect(url_for("view_excel", code=code, name=name))

    return redirect(url_for("download", code=code, name=name))

@app.route("/view-excel/<code>/<name>")
def view_excel(code, name):
    if "user" not in session:
        return redirect(url_for("login"))
    file_path = os.path.join(UPLOAD_DIR, code, name)
    if not os.path.exists(file_path):
        abort(404)

    wb = load_workbook(file_path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    preview_rows = rows[:20]
    return render_template("view_excel.html", name=name, rows=preview_rows, code=code)
