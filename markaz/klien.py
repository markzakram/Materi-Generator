"""Klien Markaz (markaz.cerehub.id) untuk mengunggah PDF materi ke Composer Course v2.

Alurnya sama dengan yang dilakukan browser di halaman Composer:
  1. login lewat form /login (akun Markaz milik pengguna sendiri);
  2. buka /course/v2/composer/<course>?p=<platform> lalu ambil state komponen Livewire v2
     "course.v2.composer-main" beserta daftar chapter dan item;
  3. per item: selectItem(<id>) -> startUpload("pdfFile") -> kirim berkas ke URL bertanda tangan
     -> finishUpload("pdfFile") -> saveItemEditor.

Klien ini membaca HTML Markaz, jadi bisa rusak bila tampilan Composer diubah.
"""
from __future__ import annotations

import json
import os
import re
import threading
import time
from dataclasses import dataclass, field

import requests
from lxml import html as LH
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_URL = "https://markaz.cerehub.id"
KOMPONEN = "course.v2.composer-main"
TIPE_ITEM = {1: "Video", 2: "Quiz", 3: "Summary", 4: "Task", 5: "Flashcard"}
BATAS_PDF = 5 * 1024 * 1024     # tertulis di Composer: "max 5 MB"
LEBAR_MAKS_INCI = 16.0          # tertulis di Composer: "lebar halaman maks 16 inch"


class SesiHabis(Exception):
    pass


class GagalMarkaz(RuntimeError):
    pass


def pesan_galat(e: Exception) -> str:
    """Pesan yang bisa dipahami untuk galat jaringan."""
    if isinstance(e, requests.exceptions.ConnectionError):
        t = str(e)
        if "Failed to resolve" in t or "getaddrinfo" in t or "NameResolution" in t:
            return ("Komputer ini tidak bisa menemukan alamat markaz.cerehub.id (DNS gagal). "
                    "Periksa koneksi internet atau VPN, lalu coba lagi.")
        return "Tidak bisa tersambung ke Markaz. Periksa koneksi internet atau VPN, lalu coba lagi."
    if isinstance(e, requests.exceptions.Timeout):
        return "Markaz terlalu lama menjawab. Coba lagi sebentar lagi."
    return str(e)


@dataclass
class Item:
    id: int
    nomor: str
    nama: str
    chapter_id: int
    chapter: str
    tipe: int | None = None
    pdf: str | None = None      # file_content dari Markaz (None = belum ada PDF)


@dataclass
class Composer:
    platform: str
    course_id: int
    judul: str
    komponen: dict
    csrf: str
    items: list[Item] = field(default_factory=list)


def _teks(el) -> str:
    return re.sub(r"\s+", " ", el.text_content()).strip() if el is not None else ""


def ambil_komponen(html: str, nama: str = KOMPONEN) -> dict | None:
    doc = LH.fromstring(html)
    for el in doc.xpath("//*[@*[name()='wire:initial-data']]"):
        data = json.loads(el.get("wire:initial-data"))
        if data.get("fingerprint", {}).get("name") == nama:
            return data
    return None


def ambil_csrf(html: str) -> str | None:
    m = re.search(r'<meta name="csrf-token" content="([^"]+)"', html)
    return m.group(1) if m else None


def baca_pohon(html: str) -> tuple[str, list[Item]]:
    """Judul course dan daftar item (urut sesuai Composer) dari HTML halaman Composer."""
    doc = LH.fromstring(html)
    judul = ""
    h = doc.xpath("//h4|//h1")
    for el in h:
        t = _teks(el)
        if t.startswith("Composer"):
            judul = t.split("·", 1)[-1].strip()
            break
    items = []
    for ch in doc.xpath("//*[starts-with(@*[name()='wire:key'], 'chap-')]"):
        cid = int(ch.get("wire:key")[5:])
        tombol = ch.xpath(".//*[starts-with(@*[name()='wire:click'], 'selectChapter')]")
        nama_ch = _teks(tombol[0]) if tombol else ""
        nama_ch = re.sub(r"\s+\d+\s*$", "", nama_ch).strip()   # buang jumlah item di ujung
        for it in ch.xpath(".//*[starts-with(@*[name()='wire:key'], 'item-')]"):
            m = re.match(r"(\d+)\.\s*(.*)", _teks(it))
            nomor, nama = (m.group(1), m.group(2)) if m else ("", _teks(it))
            items.append(Item(int(it.get("wire:key")[5:]), nomor, nama, cid, nama_ch))
    return judul, items


def baca_daftar_course(html: str) -> list[dict]:
    doc = LH.fromstring(html)
    out = {}
    for a in doc.xpath("//a[contains(@href, '/course/v2/composer/')]"):
        m = re.search(r"/composer/(\d+)", a.get("href"))
        tr = a.xpath("ancestor::tr[1]")
        if not m or not tr:
            continue
        nama = tr[0].xpath(".//*[contains(concat(' ', @class, ' '), ' fw-semibold ')]")
        kat = tr[0].xpath(".//span[contains(@class, 'badge')]")
        out[int(m.group(1))] = {"id": int(m.group(1)), "nama": _teks(nama[0]) if nama else f"Course {m.group(1)}",
                                "kategori": _teks(kat[0]) if kat else ""}
    return list(out.values())


class KlienMarkaz:
    def __init__(self, email: str, password: str, base_url: str = BASE_URL, jeda: float = 0.3):
        self.base = base_url.rstrip("/")
        self.email, self._password = email, password
        self.jeda = jeda
        self.s = requests.Session()
        self.s.headers["User-Agent"] = "materi-generator-unggah/1.0"
        # Gangguan DNS/jaringan sesaat (mis. "Failed to resolve") dicoba lagi sampai 4 kali.
        # Hanya kegagalan sambungan yang diulang, bukan request yang sudah sampai ke Markaz.
        self.s.mount("https://", HTTPAdapter(max_retries=Retry(total=4, connect=4, read=0, status=0,
                                                               backoff_factor=1.5, allowed_methods=None)))
        self._kunci = threading.Lock()

    # -- login ---------------------------------------------------------- #
    def login(self) -> None:
        r = self.s.get(f"{self.base}/login", timeout=60)
        m = re.search(r'name="_token" value="([^"]+)"', r.text)
        if not m:
            raise GagalMarkaz("Token CSRF login tidak ditemukan")
        r = self.s.post(f"{self.base}/login", timeout=60,
                        data={"_token": m.group(1), "email": self.email, "password": self._password, "remember": "on"})
        if "/login" in r.url or 'id="formAuthentication"' in r.text:
            raise GagalMarkaz("Login gagal: periksa email dan password Markaz")
        self._password = None   # tidak dibutuhkan lagi: sesi berikutnya memakai cookie

    # -- sesi tersimpan (cookie saja, tanpa password) ---------------------------- #
    def ekspor_cookie(self) -> list[dict]:
        return [{"name": c.name, "value": c.value, "domain": c.domain, "path": c.path, "expires": c.expires,
                 "secure": c.secure} for c in self.s.cookies]

    @classmethod
    def dari_cookie(cls, email: str, cookies: list[dict], base_url: str = BASE_URL) -> "KlienMarkaz":
        k = cls(email, None, base_url)
        for c in cookies:
            k.s.cookies.set(c["name"], c["value"], domain=c.get("domain"), path=c.get("path") or "/",
                            expires=c.get("expires"), secure=c.get("secure", False))
        return k

    def masih_login(self) -> bool:
        r = self.s.get(f"{self.base}/course/v2/category", timeout=60, allow_redirects=True)
        return "/login" not in r.url and r.status_code < 400

    def get(self, path: str, **params) -> str:
        time.sleep(self.jeda)
        r = self.s.get(f"{self.base}{path}", params=params, timeout=90)
        if "/login" in r.url:
            raise SesiHabis()
        r.raise_for_status()
        return r.text

    # -- Livewire v2 ------------------------------------------------------ #
    def livewire(self, c: Composer, updates: list[dict]) -> dict:
        time.sleep(self.jeda)
        k = c.komponen
        r = self.s.post(f"{self.base}/livewire/message/{k['fingerprint']['name']}", params={"p": c.platform},
                        json={"fingerprint": k["fingerprint"], "serverMemo": k["serverMemo"], "updates": updates},
                        headers={"X-Livewire": "true", "X-CSRF-TOKEN": c.csrf,
                                 "Accept": "text/html, application/xhtml+xml"}, timeout=120)
        if r.status_code in (401, 419):
            raise SesiHabis()
        if r.status_code >= 400:
            raise GagalMarkaz(f"Livewire {r.status_code}: {r.text[:300]}")
        body = r.json()
        memo = dict(k["serverMemo"])
        baru = body.get("serverMemo", {})
        memo["data"] = {**memo.get("data", {}), **baru.get("data", {})}
        for kk, v in baru.items():
            if kk != "data":
                memo[kk] = v
        c.komponen = {"fingerprint": k["fingerprint"], "serverMemo": memo}
        return body.get("effects", {})

    @staticmethod
    def panggil(metode: str, *param) -> dict:
        return {"type": "callMethod", "payload": {"id": os.urandom(3).hex(), "method": metode, "params": list(param)}}

    # -- Composer --------------------------------------------------------- #
    def daftar_course(self, platform: str) -> list[dict]:
        hasil, lihat = [], set()
        for hal in range(1, 30):
            html = self.get("/course/v2/courses", p=platform, page=hal)
            baru = [c for c in baca_daftar_course(html) if c["id"] not in lihat]
            if not baru:
                break
            lihat.update(c["id"] for c in baru)
            hasil += baru
        return hasil

    def buka_composer(self, platform: str, course_id: int, cek_item: bool = True) -> Composer:
        html = self.get(f"/course/v2/composer/{course_id}", p=platform)
        komp, csrf = ambil_komponen(html), ambil_csrf(html)
        if not komp or not csrf:
            raise GagalMarkaz("Halaman Composer tidak dikenali (komponen Livewire tidak ditemukan)")
        judul, items = baca_pohon(html)
        c = Composer(platform, course_id, judul, komp, csrf, items)
        if cek_item:
            for it in items:
                self.muat_item(c, it)
        return c

    def muat_item(self, c: Composer, it: Item) -> dict:
        self.livewire(c, [self.panggil("selectItem", it.id)])
        ed = c.komponen["serverMemo"]["data"].get("itemEditor") or {}
        if ed.get("id") != it.id:
            raise GagalMarkaz(f"Item {it.id} gagal dibuka")
        it.tipe, it.pdf = ed.get("type"), ed.get("file_content")
        return ed

    def unggah_pdf(self, c: Composer, it: Item, path: str) -> str:
        """Unggah satu PDF ke item Summary lalu simpan. Mengembalikan file_content baru."""
        ukuran = os.path.getsize(path)
        if ukuran > BATAS_PDF:
            raise GagalMarkaz(f"PDF lebih dari 5 MB ({ukuran / 1e6:.1f} MB)")
        self.muat_item(c, it)
        if it.tipe != 3:
            raise GagalMarkaz(f"Item bukan Summary (tipe {TIPE_ITEM.get(it.tipe, it.tipe)})")
        info = [{"name": os.path.basename(path), "size": ukuran, "type": "application/pdf"}]
        eff = self.livewire(c, [self.panggil("startUpload", "pdfFile", info, False)])
        url = s3 = None
        for e in eff.get("emits", []) + eff.get("dispatches", []):
            ev, par = e.get("event"), e.get("params") or []
            if ev == "upload:generatedSignedUrl" and len(par) > 1:
                url = par[1]
            elif ev == "upload:generatedSignedUrlForS3" and len(par) > 1:
                s3 = par[1]
        nama = os.path.basename(path)
        with open(path, "rb") as f:
            if url:
                r = self.s.post(url, files={"files[]": (nama, f, "application/pdf")},
                                headers={"X-CSRF-TOKEN": c.csrf, "Accept": "application/json"}, timeout=300)
                if r.status_code >= 400:
                    raise GagalMarkaz(f"Upload ditolak ({r.status_code}): {r.text[:200]}")
                paths = r.json().get("paths") or []
            elif s3:
                hdr = {k: (v[0] if isinstance(v, list) else v) for k, v in (s3.get("headers") or {}).items()}
                hdr.pop("Host", None)
                r = requests.put(s3["url"], data=f, headers=hdr, timeout=300)
                if r.status_code >= 400:
                    raise GagalMarkaz(f"Upload S3 ditolak ({r.status_code})")
                paths = [s3["path"]]
            else:
                raise GagalMarkaz("Markaz tidak memberi alamat upload")
        if not paths:
            raise GagalMarkaz("Upload tidak mengembalikan berkas")
        eff = self.livewire(c, [self.panggil("finishUpload", "pdfFile", paths, False)])
        galat = self._galat(eff)
        if galat:
            raise GagalMarkaz(galat)
        eff = self.livewire(c, [self.panggil("saveItemEditor")])
        galat = self._galat(eff)
        if galat:
            raise GagalMarkaz(galat)
        ed = self.muat_item(c, it)
        if not ed.get("file_content"):
            raise GagalMarkaz("Sudah disimpan, tetapi PDF belum tercatat di item")
        return ed["file_content"]

    @staticmethod
    def _galat(eff: dict) -> str | None:
        """Pesan error validasi Livewire (bila ada) dari effects."""
        bag = eff.get("errors") or {}
        if bag:
            return "; ".join(sum((v if isinstance(v, list) else [str(v)] for v in bag.values()), []))
        for e in eff.get("dispatches", []) + eff.get("emits", []):
            d = e.get("data") or (e.get("params") or [{}])[0]
            if isinstance(d, dict) and str(d.get("type", "")).lower() in ("error", "danger"):
                return d.get("message") or d.get("text") or "Markaz menolak penyimpanan"
        return None
