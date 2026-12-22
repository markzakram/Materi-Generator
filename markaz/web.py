"""Situs materi versi lokal + fitur Upload ke Markaz.

Tampilannya sama dengan situs di Vercel (situs/index.html, tanpa sandi), ditambah menu
"Upload ke Markaz" di kiri. Upload butuh berkas PDF di komputer ini, jadi fitur ini hanya
ada saat dijalankan lokal:  python markaz/web.py   lalu buka http://127.0.0.1:5070

Setiap pengguna login dengan akun Markaz miliknya sendiri. Password hanya dipakai sekali untuk
login dan tidak pernah disimpan. Yang disimpan (di data/markaz/, tidak ikut git) hanya cookie sesi
Markaz, supaya tidak perlu login lagi setelah server atau komputer dinyalakan ulang. Tombol
"Keluar dari Markaz" menghapusnya. Kalau sesi Markaz sudah habis, halaman meminta login lagi.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import secrets
import sys
import threading
import time
import traceback

from flask import Flask, Response, jsonify, request, send_from_directory, session

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from markaz import cocok as CK  # noqa: E402
from markaz.klien import TIPE_ITEM, GagalMarkaz, KlienMarkaz, SesiHabis, pesan_galat  # noqa: E402

DIR = os.path.dirname(os.path.abspath(__file__))
SITUS = os.path.join(os.path.dirname(DIR), "situs")
PLATFORM = [("jadiasn", "JadiASN"), ("jadiojk", "JadiOJK"), ("cerebrum", "Cerebrum")]
UMUR_SESI = 30 * 24 * 3600   # sesi lokal diingat 30 hari sejak terakhir dipakai
SIMPANAN = os.path.join(os.path.dirname(DIR), "data", "markaz")
BERKAS_SESI = os.path.join(SIMPANAN, "sesi.json")
BERKAS_KUNCI = os.path.join(SIMPANAN, "kunci")


def _kunci_rahasia() -> str:
    """Kunci cookie halaman tetap sama antar-restart, supaya browser tetap dikenali."""
    os.makedirs(SIMPANAN, exist_ok=True)
    if not os.path.exists(BERKAS_KUNCI):
        with open(BERKAS_KUNCI, "w") as f:
            f.write(secrets.token_hex(32))
    with open(BERKAS_KUNCI) as f:
        return f.read().strip()


app = Flask(__name__)
app.secret_key = _kunci_rahasia()
app.config.update(PERMANENT_SESSION_LIFETIME=UMUR_SESI, SESSION_COOKIE_NAME="materi_lokal",
                  SESSION_COOKIE_SAMESITE="Lax")
app.json.sort_keys = False

_sesi: dict[str, dict] = {}     # sid -> {"klien", "email", "waktu"}
_kerja: dict[str, dict] = {}    # job id -> status
_kunci = threading.Lock()
_gagal: dict[str, list[float]] = {}
_kunci_berkas = threading.Lock()


def _baca_simpanan() -> dict:
    try:
        with open(BERKAS_SESI, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _tulis_simpanan(data: dict) -> None:
    os.makedirs(SIMPANAN, exist_ok=True)
    tmp = BERKAS_SESI + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f)
    os.replace(tmp, BERKAS_SESI)


def _simpan_sesi(sid: str) -> None:
    s = _sesi.get(sid)
    with _kunci_berkas:
        data = _baca_simpanan()
        if s:
            data[sid] = {"email": s["email"], "waktu": s["waktu"], "cookie": s["klien"].ekspor_cookie()}
        else:
            data.pop(sid, None)
        now = time.time()
        _tulis_simpanan({k: v for k, v in data.items() if now - v.get("waktu", 0) < UMUR_SESI})


def _sid_terakhir() -> str:
    """Sesi tersimpan terbaru yang masih berlaku, untuk browser yang belum punya cookie materi_lokal.

    Server hanya mendengarkan 127.0.0.1, jadi browser mana pun di komputer ini (termasuk pane yang dibuka ulang
    atau browser lain) memakai login Markaz yang sama tanpa login ulang. "Keluar dari Markaz" menghapus semuanya.
    """
    now = time.time()
    hidup = {**{k: v["waktu"] for k, v in _baca_simpanan().items()}, **{k: v["waktu"] for k, v in _sesi.items()}}
    hidup = {k: w for k, w in hidup.items() if now - w < UMUR_SESI}
    return max(hidup, key=hidup.get) if hidup else ""


def _klien() -> KlienMarkaz | None:
    sid = session.get("sid", "")
    if not (sid in _sesi or sid in _baca_simpanan()):
        sid = _sid_terakhir()
        if sid:
            session.permanent = True
            session["sid"] = sid
    s = _sesi.get(sid)
    if not s and sid:   # server baru dinyalakan: pulihkan dari cookie yang tersimpan
        d = _baca_simpanan().get(sid)
        if d:
            s = _sesi[sid] = {"klien": KlienMarkaz.dari_cookie(d["email"], d["cookie"]),
                              "email": d["email"], "waktu": d["waktu"]}
    if not s or time.time() - s["waktu"] > UMUR_SESI:
        return None
    if time.time() - s["waktu"] > 600:
        s["waktu"] = time.time()
        _simpan_sesi(sid)
    return s["klien"]


def _habis():
    """Sesi Markaz sudah tidak berlaku: lupakan supaya halaman meminta login lagi."""
    sid = session.get("sid", "")
    _sesi.pop(sid, None)
    _simpan_sesi(sid)


def _butuh_login():
    return jsonify(error="Silakan login ke Markaz dulu"), 401


@app.get("/")
def halaman():
    """Halaman situs yang sama dengan di Vercel, ditambah fitur Upload ke Markaz."""
    with open(os.path.join(SITUS, "index.html"), encoding="utf-8") as f:
        html = f.read()
    versi = int(os.path.getmtime(os.path.join(DIR, "sisipan.js")))
    html = html.replace("</body>", f'<script src="/markaz/sisipan.js?v={versi}" defer></script>\n</body>', 1)
    return Response(html, mimetype="text/html", headers={"Cache-Control": "no-store"})


@app.get("/markaz/sisipan.js")
def sisipan():
    r = send_from_directory(DIR, "sisipan.js")
    r.headers["Cache-Control"] = "no-store"
    return r


@app.get("/<path:berkas>")
def berkas_situs(berkas):
    return send_from_directory(SITUS, berkas)


@app.post("/api/login")
def login():
    b = request.get_json(force=True)
    email, pw = (b.get("email") or "").strip(), b.get("password") or ""
    if not email or not pw:
        return jsonify(error="Isi email dan password Markaz"), 400
    now = time.time()
    gagal = [t for t in _gagal.get(email, []) if now - t < 600]
    if len(gagal) >= 5:
        return jsonify(error="Terlalu banyak percobaan gagal. Coba lagi 10 menit lagi."), 429
    k = KlienMarkaz(email, pw)
    try:
        k.login()
    except Exception as e:  # noqa: BLE001
        _gagal[email] = gagal + [now]
        return jsonify(error=pesan_galat(e)), 401
    sid = secrets.token_urlsafe(24)
    _sesi[sid] = {"klien": k, "email": email, "waktu": now}
    session.permanent = True
    session["sid"] = sid
    _simpan_sesi(sid)
    return jsonify(email=email)


@app.post("/api/logout")
def logout():
    # Semua sesi tersimpan dihapus: kalau tidak, browser berikutnya langsung memakai sesi lain (lihat _sid_terakhir).
    session.pop("sid", "")
    _sesi.clear()
    with _kunci_berkas:
        _tulis_simpanan({})
    return jsonify(ok=True)


@app.get("/api/saya")
def saya():
    k = _klien()
    if k and request.args.get("cek"):
        try:
            if not k.masih_login():
                _habis()
                k = None
        except Exception:  # noqa: BLE001  (Markaz tidak terjangkau: biarkan, dicek lagi saat dipakai)
            pass
    return jsonify(email=k.email if k else None, platform=[{"id": a, "nama": b} for a, b in PLATFORM])


@app.get("/api/course")
def course():
    k = _klien()
    if not k:
        return _butuh_login()
    try:
        return jsonify(course=k.daftar_course(request.args.get("platform", "jadiasn")))
    except SesiHabis:
        _habis()
        return _butuh_login()
    except Exception as e:  # noqa: BLE001
        return jsonify(error=pesan_galat(e)), 502


def _mulai(fungsi, *arg) -> str:
    jid = secrets.token_hex(6)
    st = {"id": jid, "selesai": False, "galat": None, "log": [], "maju": 0, "total": 0, "hasil": None,
          "sid": session.get("sid")}
    _kerja[jid] = st

    def jalan():
        try:
            st["hasil"] = fungsi(st, *arg)
        except SesiHabis:
            st["galat"] = "Sesi Markaz habis. Silakan login ulang."
            _sesi.pop(st["sid"], None)
            _simpan_sesi(st["sid"])
        except Exception as e:  # noqa: BLE001
            traceback.print_exc()
            st["galat"] = pesan_galat(e)
        st["selesai"] = True
    threading.Thread(target=jalan, daemon=True).start()
    return jid


_md5: dict[tuple, str] = {}


def _md5_lokal(path: str) -> str | None:
    if not os.path.exists(path):
        return None
    kunci = (path, os.path.getmtime(path), os.path.getsize(path))
    if kunci not in _md5:
        h = hashlib.md5()
        with open(path, "rb") as f:
            for blok in iter(lambda: f.read(1 << 20), b""):
                h.update(blok)
        _md5[kunci] = h.hexdigest()
    return _md5[kunci]


def _info_markaz(k: KlienMarkaz, comp, it, deck) -> dict:
    """Keterangan PDF yang sudah ada di item: alamat, ukuran, tanggal, dan sama/tidak dengan PDF generator."""
    if not it.pdf:
        return {"pdf_url": None, "pdf_ukuran": None, "pdf_tanggal": None, "sama": None}
    url = f"{comp.storage}/{it.pdf}" if comp.storage and not it.pdf.startswith("http") else it.pdf
    try:
        info = k.info_berkas(url)
    except Exception:  # noqa: BLE001
        info = {}
    sama = None
    if deck and info.get("md5"):
        sama = info["md5"] == _md5_lokal(deck["pdf"])
    return {"pdf_url": url, "pdf_ukuran": info.get("ukuran"), "pdf_tanggal": info.get("tanggal"), "sama": sama}


def _url_lokal(path: str) -> str:
    rel = os.path.relpath(path, SITUS).replace(os.sep, "/")
    return "/" + rel + f"?v={int(os.path.getmtime(path))}" if os.path.exists(path) else ""


def _baris(it, c, info) -> dict:
    d = c.get("deck")
    return {"id": it.id, "nomor": it.nomor, "nama": it.nama, "chapter": it.chapter,
            "tipe": TIPE_ITEM.get(it.tipe, "?"), "summary": it.tipe == 3, "pdf_markaz": it.pdf, **info,
            "dibuat": it.dibuat, "diubah": it.diubah,
            "status": c["status"], "catatan": c["catatan"],
            "deck": d and {"id": d["id"], "nama": d["nama"], "berkas": os.path.basename(d["pdf"]),
                           "ukuran": d["ukuran"], "ada": os.path.exists(d["pdf"]), "url": _url_lokal(d["pdf"]),
                           "sembunyi": d["sembunyi"], "tanpa_pembahasan": d["tanpa_pembahasan"]}}


def _periksa(st, k: KlienMarkaz, platform: str, course_id: int):
    st["log"].append("Membuka Composer…")
    comp = k.buka_composer(platform, course_id, cek_item=False)
    st["total"] = len(comp.items)
    for it in comp.items:
        k.muat_item(comp, it)
        st["maju"] += 1
    deck = CK.muat_deck(platform)
    peta = CK.cocokkan(comp.items, deck)
    return {"judul": comp.judul, "platform": platform, "course": course_id,
            "baris": [_baris(it, peta[it.id], _info_markaz(k, comp, it, peta[it.id]["deck"])) for it in comp.items],
            # Deck situs di kelompok course ini yang belum punya item bernama sama (item lupa dibuat, atau namanya beda)
            "belum_ada_item": [{"id": d["id"], "bab": d["bab"], "judul": d["judul"], "kelompok": d["kelompok"],
                                "jenis": d["jenis"], "berkas": os.path.basename(d["pdf"]), "ukuran": d["ukuran"],
                                "url": _url_lokal(d["pdf"]), "tanpa_pembahasan": d["tanpa_pembahasan"],
                                "di_mapping": d["di_mapping"]}
                               for d in CK.belum_ada_item(peta, deck)]}


def _unggah(st, k: KlienMarkaz, platform: str, course_id: int, ids: list[int], timpa: bool):
    comp = k.buka_composer(platform, course_id, cek_item=False)
    peta = CK.cocokkan(comp.items, CK.muat_deck(platform))
    pilih = [it for it in comp.items if it.id in set(ids)]
    st["total"] = len(pilih)
    hasil = []
    for it in pilih:
        c = peta[it.id]
        baris = {"id": it.id, "nama": f"{it.chapter} › {it.nomor}. {it.nama}"}
        try:
            if c["status"] not in ("cocok", "mirip"):
                raise GagalMarkaz(c["catatan"])
            k.muat_item(comp, it)
            if it.tipe != 3:
                raise GagalMarkaz(f"Item bertipe {TIPE_ITEM.get(it.tipe, it.tipe)}, bukan Summary")
            if it.pdf and not timpa:
                baris.update(status="lewat", pesan="Sudah ada PDF; dilewati")
            else:
                pdf = k.unggah_pdf(comp, it, c["deck"]["pdf"])
                baris.update(status="ok", pesan=os.path.basename(c["deck"]["pdf"]), pdf_markaz=pdf,
                             **_info_markaz(k, comp, it, c["deck"]))
        except SesiHabis:
            raise
        except Exception as e:  # noqa: BLE001
            baris.update(status="gagal", pesan=pesan_galat(e))
        hasil.append(baris)
        st["log"].append(f"{baris['status'].upper()}: {baris['nama']} — {baris['pesan']}")
        st["maju"] += 1
    return {"hasil": hasil}


@app.post("/api/periksa")
def periksa():
    k = _klien()
    if not k:
        return _butuh_login()
    b = request.get_json(force=True)
    return jsonify(job=_mulai(_periksa, k, b["platform"], int(b["course"])))


@app.post("/api/unggah")
def unggah():
    k = _klien()
    if not k:
        return _butuh_login()
    b = request.get_json(force=True)
    ids = [int(i) for i in b.get("items", [])]
    if not ids:
        return jsonify(error="Pilih minimal satu item"), 400
    with _kunci:
        if any(not j["selesai"] and j["sid"] == session.get("sid") for j in _kerja.values()):
            return jsonify(error="Masih ada proses yang berjalan"), 409
        return jsonify(job=_mulai(_unggah, k, b["platform"], int(b["course"]), ids, bool(b.get("timpa"))))


@app.get("/api/job/<jid>")
def job(jid):
    st = _kerja.get(jid)
    if not st or st["sid"] != session.get("sid"):
        return jsonify(error="Proses tidak ditemukan"), 404
    return jsonify({k: v for k, v in st.items() if k != "sid"})


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=5070)
    a = ap.parse_args()
    app.run(host="127.0.0.1", port=a.port, debug=False, threaded=True)
