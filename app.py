import os
import re
import uuid
import tempfile
import subprocess
from pathlib import Path
from functools import wraps
from datetime import datetime

from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file, abort, jsonify
from flask_sqlalchemy import SQLAlchemy
from werkzeug.utils import secure_filename
from werkzeug.security import check_password_hash
from dotenv import load_dotenv
from pptx import Presentation

load_dotenv()
BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = Path(os.getenv("LOCAL_UPLOAD_DIR", BASE_DIR / "instance" / "uploads"))
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)

app = Flask(__name__)
app.config["SECRET_KEY"] = os.getenv("SECRET_KEY", "change-this-secret-before-deploy")
database_url = os.getenv("DATABASE_URL", f"sqlite:///{BASE_DIR / 'instance' / 'thanhca.db'}")
if database_url.startswith("postgres://"):
    database_url = database_url.replace("postgres://", "postgresql://", 1)
app.config["SQLALCHEMY_DATABASE_URI"] = database_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["MAX_CONTENT_LENGTH"] = int(os.getenv("MAX_UPLOAD_MB", "100")) * 1024 * 1024
db = SQLAlchemy(app)

CATEGORIES = [
    ("nhap-le", "Nhập lễ"),
    ("dap-ca", "Đáp ca"),
    ("dang-le", "Dâng lễ"),
    ("hiep-le", "Hiệp lễ"),
    ("ket-le", "Kết lễ"),
]
CATEGORY_LABELS = dict(CATEGORIES)
ALLOWED_PPT = {".pptx"}
ALLOWED_AUDIO = {".mp3", ".wav", ".ogg", ".m4a"}
BUCKET = os.getenv("SUPABASE_BUCKET", "thanh-ca")

_supabase = None
def storage_client():
    global _supabase
    if not os.getenv("SUPABASE_URL") or not os.getenv("SUPABASE_SERVICE_ROLE_KEY"):
        return None
    if _supabase is None:
        from supabase import create_client
        _supabase = create_client(os.environ["SUPABASE_URL"], os.environ["SUPABASE_SERVICE_ROLE_KEY"])
    return _supabase

class Song(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(250), nullable=False)
    category = db.Column(db.String(30), nullable=False)
    original_name = db.Column(db.String(255), nullable=False)
    storage_path = db.Column(db.String(500), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

class AudioTrack(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(250), nullable=False)
    original_name = db.Column(db.String(255), nullable=False)
    storage_path = db.Column(db.String(500), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

class MassSet(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    celebration_date = db.Column(db.String(30), default="")
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

class MassSetItem(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    set_id = db.Column(db.Integer, db.ForeignKey("mass_set.id", ondelete="CASCADE"), nullable=False)
    category = db.Column(db.String(30), nullable=False)
    song_id = db.Column(db.Integer, db.ForeignKey("song.id"), nullable=True)
    mass_set = db.relationship("MassSet", backref=db.backref("items", cascade="all, delete-orphan"))
    song = db.relationship("Song")

with app.app_context():
    db.create_all()

def admin_required(fn):
    @wraps(fn)
    def wrapped(*args, **kwargs):
        if not session.get("admin"):
            return redirect(url_for("login", next=request.path))
        return fn(*args, **kwargs)
    return wrapped

def clean_title(filename):
    name = Path(filename).stem
    name = re.sub(r"[_\-]+", " ", name)
    name = re.sub(r"\s+", " ", name).strip()
    return name[:250] or "Bài hát chưa đặt tên"

def classify(filename, extracted_text=""):
    text = (filename + " " + extracted_text).lower()
    rules = {
        "nhap-le": ["nhap le", "nhập lễ", "nhap_le", "entrance"],
        "dap-ca": ["dap ca", "đáp ca", "dap_ca", "psalm"],
        "dang-le": ["dang le", "dâng lễ", "dang_le", "offertory"],
        "hiep-le": ["hiep le", "hiệp lễ", "hiep_le", "communion"],
        "ket-le": ["ket le", "kết lễ", "ket_le", "recessional"],
    }
    normalized = text.replace("_", " ").replace("-", " ")
    for category, words in rules.items():
        if any(word in text or word in normalized for word in words):
            return category
    return "nhap-le"

def extract_pptx_text(path):
    try:
        prs = Presentation(str(path))
        bits = []
        for slide in prs.slides[:3]:
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False):
                    bits.append(shape.text)
        return " ".join(bits)[:4000]
    except Exception:
        return ""

def store_upload(file_storage, folder, allowed):
    filename = secure_filename(file_storage.filename or "")
    ext = Path(filename).suffix.lower()
    if ext not in allowed:
        raise ValueError(f"Định dạng không được hỗ trợ: {ext or 'không rõ'}")
    key = f"{folder}/{uuid.uuid4().hex}_{filename}"
    data = file_storage.read()
    if not data:
        raise ValueError("File tải lên đang trống.")
    client = storage_client()
    if client:
        client.storage.from_(BUCKET).upload(
            path=key, file=data,
            file_options={"content-type": file_storage.mimetype or "application/octet-stream", "upsert": "false"}
        )
    else:
        local_path = UPLOAD_DIR / key
        local_path.parent.mkdir(parents=True, exist_ok=True)
        local_path.write_bytes(data)
    return key

def read_storage(key):
    client = storage_client()
    if client:
        return client.storage.from_(BUCKET).download(key)
    path = UPLOAD_DIR / key
    if not path.exists():
        abort(404)
    return path.read_bytes()

def delete_storage(key):
    client = storage_client()
    if client:
        client.storage.from_(BUCKET).remove([key])
    else:
        path = UPLOAD_DIR / key
        if path.exists():
            path.unlink()

@app.context_processor
def inject_globals():
    return {"categories": CATEGORIES, "category_labels": CATEGORY_LABELS, "admin_logged_in": bool(session.get("admin"))}

@app.route("/")
def index():
    songs_by_category = {key: Song.query.filter_by(category=key).order_by(Song.title.asc()).all() for key, _ in CATEGORIES}
    tracks = AudioTrack.query.order_by(AudioTrack.title.asc()).all()
    sets = MassSet.query.order_by(MassSet.created_at.desc()).limit(6).all()
    return render_template("index.html", songs_by_category=songs_by_category, tracks=tracks, sets=sets)

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        configured = os.getenv("ADMIN_PASSWORD", "")
        supplied = request.form.get("password", "")
        if configured and supplied == configured:
            session["admin"] = True
            flash("Đăng nhập quản trị thành công.", "success")
            return redirect(request.args.get("next") or url_for("index"))
        flash("Mật khẩu chưa chính xác hoặc ADMIN_PASSWORD chưa được cấu hình.", "error")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("index"))

@app.route("/admin")
@admin_required
def admin():
    return render_template("admin.html",
        songs=Song.query.order_by(Song.created_at.desc()).all(),
        tracks=AudioTrack.query.order_by(AudioTrack.created_at.desc()).all(),
        sets=MassSet.query.order_by(MassSet.created_at.desc()).all())

@app.route("/admin/upload-songs", methods=["POST"])
@admin_required
def upload_songs():
    uploads = request.files.getlist("files")
    count, errors = 0, []
    for item in uploads:
        if not item or not item.filename:
            continue
        temp_path = None
        try:
            filename = secure_filename(item.filename)
            if Path(filename).suffix.lower() not in ALLOWED_PPT:
                raise ValueError(f"{filename}: chỉ nhận file .pptx")
            # Read once for extraction and storage.
            raw = item.read()
            if not raw:
                raise ValueError(f"{filename}: file rỗng")
            with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as tmp:
                tmp.write(raw); temp_path = tmp.name
            extracted = extract_pptx_text(temp_path)
            category = request.form.get("category") or classify(filename, extracted)
            if category not in CATEGORY_LABELS:
                category = classify(filename, extracted)
            key = f"songs/{uuid.uuid4().hex}_{filename}"
            client = storage_client()
            if client:
                client.storage.from_(BUCKET).upload(key, raw, file_options={"content-type":"application/vnd.openxmlformats-officedocument.presentationml.presentation"})
            else:
                local = UPLOAD_DIR / key
                local.parent.mkdir(parents=True, exist_ok=True); local.write_bytes(raw)
            title = clean_title(filename)
            # Prefer a meaningful first-slide heading only if filename is generic.
            if title.lower() in ("presentation", "powerpoint presentation", "slide"):
                title = clean_title(extracted[:120]) if extracted else title
            db.session.add(Song(title=title, category=category, original_name=filename, storage_path=key))
            count += 1
        except Exception as exc:
            errors.append(str(exc))
        finally:
            if temp_path and os.path.exists(temp_path):
                os.unlink(temp_path)
    db.session.commit()
    if count: flash(f"Đã tải lên {count} bài PowerPoint.", "success")
    for err in errors: flash(err, "error")
    return redirect(url_for("admin"))

@app.route("/admin/upload-audio", methods=["POST"])
@admin_required
def upload_audio():
    count = 0
    for item in request.files.getlist("files"):
        if not item or not item.filename: continue
        try:
            filename = secure_filename(item.filename)
            key = store_upload(item, "audio", ALLOWED_AUDIO)
            db.session.add(AudioTrack(title=clean_title(filename), original_name=filename, storage_path=key))
            count += 1
        except Exception as exc:
            flash(str(exc), "error")
    db.session.commit()
    if count: flash(f"Đã tải lên {count} file nhạc.", "success")
    return redirect(url_for("admin"))

@app.route("/admin/song/<int:song_id>/update", methods=["POST"])
@admin_required
def update_song(song_id):
    song = Song.query.get_or_404(song_id)
    title = request.form.get("title", "").strip()
    category = request.form.get("category", "")
    if title: song.title = title[:250]
    if category in CATEGORY_LABELS: song.category = category
    db.session.commit()
    flash("Đã cập nhật bài hát.", "success")
    return redirect(url_for("admin"))

@app.route("/admin/song/<int:song_id>/delete", methods=["POST"])
@admin_required
def delete_song(song_id):
    song = Song.query.get_or_404(song_id)
    delete_storage(song.storage_path)
    MassSetItem.query.filter_by(song_id=song.id).update({"song_id": None})
    db.session.delete(song); db.session.commit()
    flash("Đã xóa bài hát.", "success")
    return redirect(url_for("admin"))

@app.route("/admin/audio/<int:track_id>/delete", methods=["POST"])
@admin_required
def delete_audio(track_id):
    track = AudioTrack.query.get_or_404(track_id)
    delete_storage(track.storage_path)
    db.session.delete(track); db.session.commit()
    flash("Đã xóa file nhạc.", "success")
    return redirect(url_for("admin"))

@app.route("/admin/sets/create", methods=["POST"])
@admin_required
def create_set():
    name = request.form.get("name", "").strip()
    if not name:
        flash("Vui lòng nhập tên bộ Thánh lễ.", "error")
        return redirect(url_for("admin"))
    mass_set = MassSet(name=name[:200], celebration_date=request.form.get("date", "")[:30])
    db.session.add(mass_set); db.session.flush()
    for category, _ in CATEGORIES:
        value = request.form.get(f"song_{category}")
        db.session.add(MassSetItem(set_id=mass_set.id, category=category, song_id=int(value) if value and value.isdigit() else None))
    db.session.commit()
    flash("Đã tạo bộ bài hát cho Thánh lễ.", "success")
    return redirect(url_for("admin"))

@app.route("/sets/<int:set_id>")
def view_set(set_id):
    mass_set = MassSet.query.get_or_404(set_id)
    return render_template("set_detail.html", mass_set=mass_set)

@app.route("/files/song/<int:song_id>")
def download_song(song_id):
    song = Song.query.get_or_404(song_id)
    data = read_storage(song.storage_path)
    return send_file(__import__("io").BytesIO(data), as_attachment=True, download_name=song.original_name,
                     mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation")

@app.route("/files/audio/<int:track_id>")
def stream_audio(track_id):
    track = AudioTrack.query.get_or_404(track_id)
    data = read_storage(track.storage_path)
    ext = Path(track.original_name).suffix.lower()
    mime = {".mp3":"audio/mpeg", ".wav":"audio/wav", ".ogg":"audio/ogg", ".m4a":"audio/mp4"}.get(ext, "application/octet-stream")
    return send_file(__import__("io").BytesIO(data), mimetype=mime, download_name=track.original_name)

@app.route("/present/<int:song_id>")
def present(song_id):
    song = Song.query.get_or_404(song_id)
    return render_template("present.html", song=song)

@app.route("/files/song/<int:song_id>/preview.pdf")
def preview_pdf(song_id):
    song = Song.query.get_or_404(song_id)
    if not shutil_which("libreoffice"):
        abort(503, description="Máy chủ chưa có LibreOffice để chuyển PPTX sang PDF.")
    raw = read_storage(song.storage_path)
    with tempfile.TemporaryDirectory() as tmpdir:
        source = Path(tmpdir) / "source.pptx"
        source.write_bytes(raw)
        result = subprocess.run(["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", tmpdir, str(source)],
                                capture_output=True, timeout=90)
        pdf = Path(tmpdir) / "source.pdf"
        if result.returncode != 0 or not pdf.exists():
            abort(500, description="Không thể chuyển PowerPoint thành PDF. Hãy kiểm tra file PPTX.")
        return send_file(str(pdf), mimetype="application/pdf", download_name=f"{song.title}.pdf")

def shutil_which(command):
    from shutil import which
    return which(command)

@app.errorhandler(413)
def too_large(_):
    flash("File vượt quá giới hạn upload của website.", "error")
    return redirect(url_for("admin"))

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.getenv("PORT", 5000)), debug=os.getenv("FLASK_DEBUG") == "1")
