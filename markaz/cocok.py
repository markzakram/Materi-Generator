"""Mencocokkan item Composer Markaz dengan PDF hasil Materi Generator (situs/<aplikasi>/data.json)."""
from __future__ import annotations

import functools
import glob
import json
import os
import re
import sys
from collections import defaultdict

AKAR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SITUS = os.path.join(AKAR, "situs")
# slug platform Markaz -> id aplikasi di situs/
APLIKASI = {"jadiasn": "tiu", "jadiojk": "ojk", "cerebrum": "utbk"}

sys.path.insert(0, os.path.join(AKAR, "generator"))
import periksa_soal as PS  # noqa: E402


@functools.lru_cache(maxsize=None)
def _katalog(app: str) -> dict[str, dict]:
    """{id deck: {"naskah": path, "di_mapping": bool}} dari katalog aplikasi itu (konten/**/katalog.json).

    di_mapping False: deck contoh soal yang tidak punya baris sendiri di sheet mapping (baris_sheet-nya sama dengan
    deck materinya, mis. Contoh Soal Rasio). Deck itu tetap dibuat (contoh soal selalu deck sendiri), tetapi course
    tidak wajib punya itemnya.
    """
    for p in glob.glob(os.path.join(AKAR, "konten", "**", "katalog.json"), recursive=True):
        with open(p, encoding="utf-8") as f:
            k = json.load(f)
        if (k.get("aplikasi") or {}).get("id") != app:
            continue
        baris_materi = {m.get("baris_sheet") for m in k["materi"] if m.get("bagian") != "soal" and m.get("baris_sheet")}
        return {m["id"]: {"naskah": os.path.join(os.path.dirname(p), m["naskah"]),
                          "di_mapping": not (m.get("bagian") == "soal" and m.get("baris_sheet") in baris_materi)}
                for m in k["materi"] if m.get("naskah")}
    return {}


def _tanpa_pembahasan(app: str, deck_id: str) -> list[str]:
    path = (_katalog(app).get(deck_id) or {}).get("naskah")
    if not path or not os.path.exists(path):
        return []
    with open(path, encoding="utf-8") as f:
        return PS.tanpa_pembahasan(json.load(f))


def norm(s: str) -> str:
    s = (s or "").lower().replace("&", " dan ")
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def _tanpa_awalan(bab: str) -> str:
    """'TWK Nasionalisme - Konsep ...' -> 'Konsep ...'; 'TKP - Contoh Soal X' -> 'Contoh Soal X'."""
    return re.sub(r"^(TWK|TKP|TIU)\b[^-]*-\s*", "", bab or "").strip()


def muat_deck(platform: str) -> list[dict]:
    app = APLIKASI.get(platform)
    if not app:
        return []
    path = os.path.join(SITUS, app, "data.json")
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    out = []
    for m in data.get("materi", []):
        g = (m.get("tema") or {}).get("general") or next(iter((m.get("tema") or {}).values()), {})
        if not g.get("pdf"):
            continue
        out.append({
            "id": m["id"], "kelompok": m.get("kelompok", ""), "bab": m.get("bab", ""),
            "judul": m.get("judul", ""), "nama": g.get("nama", ""),
            "pdf": os.path.join(SITUS, app, g["pdf"]), "ukuran": g.get("ukuran_pdf"),
            "sembunyi": bool(m.get("sembunyi")), "jenis": m.get("jenis", ""),
            "tanpa_pembahasan": _tanpa_pembahasan(app, m["id"]),
            "di_mapping": (_katalog(app).get(m["id"]) or {}).get("di_mapping", True),
        })
    return out


# Kata yang tidak membedakan materi: nama subtes/kelompok yang sering ditulis sebagai awalan item atau deck.
_UMUM = {"contoh", "soal", "tiu", "twk", "tkp", "verbal", "numerik", "figural", "data", "dan", "penalaran",
         "induktif", "analitis", "silogisme", "analogi"}


def _kata(s: str) -> set[str]:
    return set(norm(s).split()) - _UMUM


def _soal(s: str) -> bool:
    return "contoh soal" in norm(s)


def _cocok_mirip(items, deck, hasil):
    """Langkah kedua untuk item Summary yang belum cocok: nama mirip (beda awalan atau sedikit kata).

    'Contoh Soal - Numerik - Matriks Deret' -> deck 'Contoh Soal Matriks Deret'; 'Figural - Penalaran Matriks' ->
    'Figural Matriks'. Hanya deck yang belum dipakai item lain, sama-sama contoh soal atau sama-sama materi, dengan
    kemiripan kata >= 0,6 dan jelas lebih mirip dari calon kedua. Statusnya "mirip": bisa dipilih untuk diunggah,
    tetapi tidak dicentang otomatis.
    """
    dipakai = {h["deck"]["id"] for h in hasil.values() if h.get("deck")}
    for it in items:
        if hasil[it.id]["status"] != "tidak-ada" or it.tipe not in (None, 3):
            continue
        ki = _kata(it.nama)
        if not ki:
            continue
        skor = []
        for d in deck:
            if d["id"] in dipakai or _soal(d["bab"] or d["judul"]) != _soal(it.nama):
                continue
            nilai = [len(ki & kd) / len(ki | kd) for kd in (_kata(d["judul"]), _kata(_tanpa_awalan(d["bab"]))) if kd]
            if nilai:
                skor.append((max(nilai), d))
        skor.sort(key=lambda x: -x[0])
        if skor and skor[0][0] >= 0.6 and (len(skor) == 1 or skor[0][0] - skor[1][0] >= 0.2):
            d = skor[0][1]
            hasil[it.id] = {"deck": d, "status": "mirip", "catatan": f"Nama berbeda, paling mirip: {d['bab']}"}
            dipakai.add(d["id"])


def cocokkan(items, deck: list[dict]) -> dict[int, dict]:
    """item.id -> {"deck": deck|None, "status": "cocok"|"mirip"|"tidak-ada"|"ragu", "catatan": str}."""
    idx = defaultdict(list)
    for d in deck:
        for nama in {d["bab"], _tanpa_awalan(d["bab"]), d["judul"], _tanpa_awalan(d["nama"])}:
            if nama:
                idx[norm(nama)].append(d)
    hasil = {}
    for it in items:
        calon = list({d["id"]: d for d in idx.get(norm(it.nama), [])}.values())
        if len(calon) > 1:
            sama_bab = [d for d in calon if norm(d["kelompok"]) == norm(it.chapter)]
            calon = sama_bab or calon
        if len(calon) == 1:
            hasil[it.id] = {"deck": calon[0], "status": "cocok", "catatan": ""}
        elif not calon:
            hasil[it.id] = {"deck": None, "status": "tidak-ada", "catatan": "Tidak ada PDF bernama sama"}
        else:
            hasil[it.id] = {"deck": None, "status": "ragu", "calon": [d["id"] for d in calon],
                            "catatan": "Lebih dari satu PDF cocok: " + ", ".join(d["id"] for d in calon)}
    _cocok_mirip(items, deck, hasil)
    # Dua item Summary bernama sama di satu course: jangan ditebak
    per_nama = defaultdict(list)
    for it in items:
        if it.tipe in (None, 3):
            per_nama[norm(it.nama)].append(it.id)
    for ids in per_nama.values():
        if len(ids) > 1:
            for i in ids:
                if hasil[i]["status"] == "cocok":
                    hasil[i]["catatan"] = "Ada item lain bernama sama di course ini"
    return hasil


def belum_ada_item(hasil: dict[int, dict], deck: list[dict]) -> list[dict]:
    """Deck situs yang belum punya item di course ini.

    Hanya kelompok yang sudah diisi course ini yang dihitung (course TIU tidak ditagih deck TWK), dan deck yang
    disembunyikan di situs tidak ikut. Contoh: course TIU punya item Figural Analogi tetapi tidak punya item
    untuk deck "Contoh Soal Figural Analogi".
    """
    dipakai = {h["deck"]["id"] for h in hasil.values() if h.get("deck")}
    dipakai |= {i for h in hasil.values() for i in h.get("calon", [])}
    kelompok = {d["kelompok"] for d in deck if d["id"] in dipakai}
    return [d for d in deck if d["kelompok"] in kelompok and d["id"] not in dipakai and not d["sembunyi"]]
