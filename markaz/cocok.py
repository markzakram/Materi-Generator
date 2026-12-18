"""Mencocokkan item Composer Markaz dengan PDF hasil Materi Generator (situs/<aplikasi>/data.json)."""
from __future__ import annotations

import json
import os
import re
from collections import defaultdict

AKAR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SITUS = os.path.join(AKAR, "situs")
# slug platform Markaz -> id aplikasi di situs/
APLIKASI = {"jadiasn": "tiu", "jadiojk": "ojk", "cerebrum": "utbk"}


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
            "sembunyi": bool(m.get("sembunyi")),
        })
    return out


def cocokkan(items, deck: list[dict]) -> dict[int, dict]:
    """item.id -> {"deck": deck|None, "status": "cocok"|"tidak-ada"|"ragu", "catatan": str}."""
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
            hasil[it.id] = {"deck": None, "status": "ragu",
                            "catatan": "Lebih dari satu PDF cocok: " + ", ".join(d["id"] for d in calon)}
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
