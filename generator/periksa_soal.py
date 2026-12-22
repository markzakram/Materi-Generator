"""Pemeriksaan isi contoh soal di naskah: soal yang pembahasannya hanya kunci jawaban.

Dipakai impor_katalog.py (peringatan saat impor), app.py (dasbor: "Perlu dilengkapi") dan markaz/web.py
(Upload ke Markaz). Soal tanpa kunci yang
pembahasannya kosong juga dilaporkan; soal uraian tanpa kunci tetapi berpembahasan tidak.
"""
from __future__ import annotations

import re

# Blok pembahasan yang bukan penjelasan: kunci jawaban, atau paragraf yang isinya hanya "Jawaban: D".
_HANYA_KUNCI = re.compile(r"^\W*(kunci\s+)?jawaban\W*[a-e]?\W*$", re.I)


def _penjelasan(blok: dict) -> bool:
    if blok.get("jenis") == "kunci":
        return False
    teks = re.sub(r"\*\*|</?[a-z]+>", "", str(blok.get("teks") or "")).strip()
    if blok.get("jenis") in ("paragraf", "sorot", "subjudul") and (not teks or _HANYA_KUNCI.match(teks)):
        return False
    return True


def tanpa_pembahasan(naskah: dict) -> list[str]:
    """Judul contoh soal (pilihan ganda, termasuk soal gambar) yang pembahasannya kosong atau hanya kunci."""
    hasil = []
    for sub in naskah.get("materi") or []:
        for s in sub.get("slide") or []:
            if s.get("tipe") != "contoh_soal":
                continue
            if not any(_penjelasan(b) for b in s.get("pembahasan") or []):
                hasil.append(s.get("judul") or "(tanpa judul)")
    return hasil
