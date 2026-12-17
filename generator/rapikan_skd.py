"""Rapikan dokumen TWK dan TKP (SKD) sebelum/ sesudah disusun ekstrak_gdoc.py.

Tiga kerangka materi dan satu kerangka soal:

- "1. Pendahuluan … 5. Penutup dan Rangkuman" (Nasionalisme, Integritas, Bela Negara, semua TKP): dipakai apa adanya,
  hanya Rujukan yang dibuang.
- Empat Konsensus Kebangsaan: "2. Isi Uraian Materi" hanya wadah; subbagian "A. …", "2.2 …", "2.3 …" menjadi subbab.
- Bahasa Indonesia: "BAB 1. …" menjadi subbab; tujuan diambil dari dalam Pendahuluan.
- Contoh soal: baris data bank soal (Category, Lesson, Chapter, Bentuk Soal) dibuang, tingkat kesulitan menjadi label
  di samping judul soal. Soal TKP: "Opsi A (4 poin): …" menjadi tabel Opsi/Poin/Pembahasan (poin_tkp).
"""
from __future__ import annotations

import re

import ekstrak_gdoc as E

DATA_BANK_SOAL = re.compile(r"^(category|lesson|chapter|bentuk soal)\s*:", re.I)
KESULITAN = re.compile(r"^tingkat kesulitan\s*:\s*(.+?)\.?$", re.I)
PISAH_BARIS = re.compile(r"\s+(?=(?:\*\*)?Kata kunci:|(?:\*\*)?Opsi [A-E] \(\d poin\))")
RUJUKAN = re.compile(r"^(?:\d+\.\s*)?(rujukan|referensi|daftar pustaka|daftar rujukan)\b", re.I)


def _judul(el, jenis, teks=None):
    if teks is None:
        return dict(el, jenis=jenis)
    sorot = teks if str(el.get("sorot") or "").strip() else ""
    return dict(el, jenis=jenis, teks=teks, polos=teks, sorot=sorot)


def _tanpa_rujukan(elemen):
    hasil, buang = [], 0
    for el in elemen:
        t = E.TINGKAT.get(el["jenis"])
        if t and el.get("polos"):
            if buang and t <= buang:
                buang = 0
            if not buang and RUJUKAN.match(el["polos"]):
                buang = t
        if not buang:
            if t and re.match(r"^[A-H]\.\d+\s", el.get("polos", "")):  # 'C.1 Mohammad Hatta'
                el = _judul(el, el["jenis"], re.sub(r"^[A-H]\.(\d+)\s+(?=[A-H]\.\s)|^[A-H]\.\d+\s+",  # 'C.8 H. Agus Salim': nomornya dibuang _bersih
                                                        lambda m: f"{m.group(1)}. " if m.group(1) else "", el["polos"]))
            hasil.append(el)
    return hasil


def _isi_judul_bertanda(elemen):
    """Judul tebal yang disorot tetapi isinya tidak ('Kaidah 1 – Perincian'): isinya ikut sebagai tambahan."""
    def ya(e):
        return bool(str(e.get("sorot") or "").strip()) or any(e.get("sorot_baris", []))

    if not any(map(ya, elemen)):
        return elemen
    for k, e in enumerate(elemen):
        if e["jenis"] != "paragraf" or not e.get("tebal") or not 0 < len(e["polos"]) <= 90 or not ya(e) or e["polos"].endswith("."):
            continue
        isi = []
        for x in elemen[k + 1:]:
            if x["jenis"] in E.TINGKAT or x.get("tebal"):
                break
            isi.append(x)
        if isi and not any(map(ya, isi)):
            for x in isi:
                x.update(paksa=True, tambahan="isi di bawah judul bertanda")
    return elemen


def _konsensus(elemen):
    hasil, butir = [], False
    for el in elemen:
        j, polos = el["jenis"], el.get("polos", "")
        if j == "h2" and re.match(r"^\d\.\s*Isi Uraian Materi", polos) or j == "h3" and re.match(r"^2\.1\s", polos):
            continue
        if j == "h3" and re.match(r"^([A-H]\.|2\.[2-9])\s", polos):
            el = _judul(el, "h2")
        if j != "paragraf" or el.get("tebal"):
            if j == "paragraf" and re.match(r"^Sila \d\. ", polos):
                el = dict(el, judul_pasti=True)
            butir = bool(re.search(r"·\s*\d+\s*butir$", polos))  # 'Sila 1 · 7 butir': daftar butir pengamalan
        elif butir and polos:
            el = dict(el, daftar=True)
        hasil.append(el)
    return hasil


def _bahasa(elemen):
    hasil, lewati = [], False
    bab = {m.group(1): E._bersih(m.group(2)) for e in elemen if e["jenis"] == "h1"
           and (m := re.match(r"^BAB\s+(\d+)\.\s*(.+)$", e["polos"]))}
    # 'dibahas lebih rinci pada Bab 8' -> 'pada bagian “Gabungan Kata”': nomor Bab tidak tampil di slide
    rapi = lambda t: re.sub(r"\bpada Bab (\d+)\b(?!\.\d)", lambda m: f"pada bagian “{E._rapikan_kapital(bab[m.group(1)])}”"  # noqa: E731
                            if m.group(1) in bab else m.group(0), t)
    elemen = [e if e["jenis"] != "paragraf" else dict(e, **{k: rapi(e[k]) for k in ("teks", "polos", "sorot")
              if isinstance(e.get(k), str)}) for e in elemen]
    for el in elemen:
        j, polos = el["jenis"], el.get("polos", "")
        if j in ("h1", "h2"):
            lewati = False
        if j == "h1":
            el = _judul(el, "h1", re.sub(r"^(BAB\s+\d+|LAMPIRAN)\.\s*", "", polos))
            if el["polos"].lower() == "rangkuman":
                el = _judul(el, "h1", "Penutup")
        elif j == "h2" and re.match(r"^capaian pembelajaran$", polos, re.I):
            lewati = True
        elif j == "h2" and re.match(r"^(tujuan pembelajaran|peta konsep|landasan (awal|dasar))\b", polos, re.I):
            el = _judul(el, "h1")
        if lewati:
            if j == "paragraf" and str(el.get("sorot") or "").strip():  # capaian yang di-highlight wajib masuk deck
                isi = f"**Capaian pembelajaran:** {el['teks']}"
                hasil.append(dict(el, teks=isi, polos=E._polos(isi), sorot=isi))
            continue
        if hasil and hasil[-1]["jenis"] == "h1" and hasil[-1]["polos"].lower() == "tujuan pembelajaran" and ";" in polos:
            for x in polos.rstrip(".").split(";"):  # 'Peserta dapat membedakan …; menganalisis …; dan menyunting …'
                x = re.sub(r"^(serta|dan)\s+", "", re.sub(rf"^{E.PEMBUKA_TUJUAN}", "", x.strip()))
                x = x[:1].upper() + x[1:] + "."
                hasil.append(dict(el, teks=x, polos=x, sorot=x if str(el.get("sorot") or "").strip() else ""))
            continue
        hasil.append(el)
    return hasil


def _nomor_pernyataan(elemen):
    """Pernyataan soal kombinasi yang dinomori otomatis oleh Word (nomornya tidak ada di teks): '1) …', '2) …', sebab
    opsinya menyebut 'nomor 1, 3, dan 5'. Tanpa ini pernyataan tampil sebagai bulatan dan soalnya tidak bisa dijawab."""
    hasil, urut = [], 0
    for e in elemen:
        if e["jenis"] == "paragraf" and e.get("daftar") and e.get("fmt") == "decimal" and e["polos"].strip():
            urut += 1
            e = dict(e, daftar=False, fmt="", **{k: f"{urut}) {e[k]}" for k in ("teks", "polos", "sorot") if str(e.get(k) or "").strip()})
        else:
            urut = 0
        hasil.append(e)
    return hasil


def _soal(elemen):
    elemen = _nomor_pernyataan(elemen)
    h1 = next((k for k, e in enumerate(elemen) if e["jenis"] == "h1"), 0)
    awal = next((k for k in range(h1) if elemen[k]["jenis"] == "paragraf" and elemen[k]["polos"].strip()), None)
    if awal is not None and not elemen[h1]["polos"].lower().startswith("contoh soal dan"):
        # 'Latihan ini memuat delapan soal …' di bawah judul dokumen: slide Pendahuluan
        elemen = [*elemen[:awal], _judul(elemen[h1], "h1", "Pendahuluan"), *elemen[awal:]]
    hasil, kepala, dibahas = [], None, True
    for el in elemen:
        j, polos = el["jenis"], el.get("polos", "").strip()
        if j == "h1" and re.search(r"soal dan pembahasan", polos, re.I):
            el = _judul(el, "h1", "Contoh Soal dan Pembahasan")
        if j in ("h2", "h3") and re.match(r"^soal\s*\d+", polos, re.I):
            kepala = el = dict(el)
            dibahas = False
        if j == "paragraf" and DATA_BANK_SOAL.match(polos):
            continue
        m = KESULITAN.match(polos) if j == "paragraf" else None
        if m:
            if kepala is not None:
                kepala["label"] = m.group(1).strip().capitalize()
            continue
        if j == "paragraf" and re.match(r"^pembahasan opsi lain\s*:?$", polos, re.I):
            continue  # opsi lain sudah berawalan 'Opsi X'; kata 'Pembahasan' di awal baris jangan dibaca sebagai judul
        if j == "paragraf" and re.match(r"^pembahasan per poin\s*:?$", polos, re.I):
            el = dict(el, **{k: re.sub(r"Pembahasan(?= per poin)", "Penilaian", str(el.get(k) or ""), flags=re.I)
                             for k in ("teks", "polos", "sorot")})
        if re.match(r"^(pembahasan|(kunci )?jawaban)\b", polos, re.I):
            dibahas = True
        elif j == "paragraf" and not dibahas and re.match(r"^konsep\s*:", polos, re.I):
            # soal kombinasi pernyataan langsung ke 'Konsep:' tanpa 'Jawaban'/'Pembahasan': tanpa penanda ini
            # pembahasannya terbaca sebagai bagian pertanyaan
            dibahas = True
            hasil.append(dict(el, teks="**Pembahasan**", polos="Pembahasan", tebal=True, daftar=False,
                              sorot="Pembahasan" if str(el.get("sorot") or "").strip() else ""))
        # beberapa baris dalam satu paragraf: 'Konsep: … Kata kunci: …', 'Opsi A (2 poin) Opsi B (5 poin) …'
        bagian = [x.strip() for x in PISAH_BARIS.split(el["teks"]) if x.strip()] if j == "paragraf" else []
        if len(bagian) > 1:
            ada = bool(str(el.get("sorot") or "").strip())
            hasil += [dict(el, teks=x, polos=E._polos(x), sorot=x if ada else "", tebal=False) for x in bagian]
            continue
        hasil.append(el)
    return hasil


def _rujukan_subbab(elemen):
    """'tingkat sikap pada 3.2.1' -> 'pada bagian “Menyikapi Perubahan Sistem”': nomor subbab tidak tampil di slide.
    'Bab 4 akan menerapkan … contoh soal' -> 'Bagian contoh soal akan menerapkan …'."""
    nama = {}
    for e in elemen:
        m = re.match(r"^(\d+(?:\.\d+)+)\s+(.+)$", e["polos"]) if e["jenis"] in E.TINGKAT else None
        if m:
            nama[m.group(1)] = E._bersih(m.group(2))

    def ganti(m):
        judul = [nama.get(n) for n in re.findall(r"\d+(?:\.\d+)+", m.group(2))]
        return f"{m.group(1)} bagian " + " dan ".join(f"“{j}”" for j in judul) if all(judul) else m.group(0)

    def rapi(t):
        t = re.sub(r"\b(pada)(?: bagian)? (\d+(?:\.\d+)+(?: dan \d+(?:\.\d+)+)?)(?![\d%])", ganti, t)
        return re.sub(r"\bBab [2468] (?=(?:akan )?(?:memperdalam|menerapkan|melatih)\b[^.]*contoh soal)", "Bagian contoh soal ", t)

    for e in elemen:
        if e["jenis"] in E.TINGKAT:
            continue
        for k in ("teks", "polos", "sorot"):
            if isinstance(e.get(k), str):
                e[k] = rapi(e[k])
    return elemen


def _pisah_ganti_baris(elemen):
    """Ganti baris khusus (U+2028, tab vertikal) di tengah paragraf: tiap baris menjadi paragraf sendiri."""
    hasil = []
    for e in elemen:
        baris = [x.strip() for x in re.split("[\u2028\u2029\x0b]", e["teks"]) if x.strip()] if e["jenis"] == "paragraf" else []
        if len(baris) < 2:
            hasil.append(e)
            continue
        ada = bool(str(e.get("sorot") or "").strip())
        hasil += [dict(e, teks=x, polos=E._polos(x), sorot=x if ada else "", daftar=False,
                       tebal=bool(re.fullmatch(r"\*\*[^*]+\*\*", x))) for x in baris]
    return hasil


def bagian_bank(elemen, nama):
    """Bank soal beberapa kelompok dalam satu dokumen ('NASIONALISME' > 'Soal 1' …): ambil satu kelompok saja,
    sampai judul kelompok berikutnya atau 'Daftar Kunci Jawaban'."""
    judul = [k for k, e in enumerate(elemen) if e["jenis"] == "paragraf" and e.get("tebal")
             and (e["polos"].isupper() or e["polos"].startswith("Daftar Kunci"))]
    awal = next(k for k in judul if elemen[k]["polos"] == nama)
    akhir = next((k for k in judul if k > awal), len(elemen))
    hasil = [_judul(elemen[awal], "h1", "Contoh Soal dan Pembahasan")]
    for e in elemen[awal + 1:akhir]:
        hasil.append(_judul(e, "h2") if e.get("tebal") and re.match(r"^Soal \d+$", e["polos"]) else e)
    return hasil


def rapikan(elemen, kerangka, soal=False):
    elemen = _rujukan_subbab(_tanpa_rujukan(_pisah_ganti_baris(elemen)))
    if soal:
        return _soal(elemen)
    # judul tebal yang panjang ('Undang-Undang Nomor 28 Tahun 1999 tentang …') tetap judul, bukan kalimat tebal
    elemen = [dict(e, judul_pasti=True) if e["jenis"] == "paragraf" and e.get("tebal") and 90 < len(e["polos"]) <= 140
              and not re.search(r"[.?!:;,]$", e["polos"].strip()) else e for e in elemen]
    elemen = _isi_judul_bertanda(elemen)
    return {"konsensus": _konsensus, "bahasa": _bahasa}.get(kerangka, lambda x: x)(elemen)


OPSI_POIN = re.compile(r"^\s*(?:\*\*)?\s*Opsi\s+([A-E])\s*\((\d)\s*poin\)\s*(?:\*\*)?\s*:?\s*(?:\*\*)?\s*(.*)$", re.S | re.I)


def buang_slide_judul(naskah):
    """Slide yang isinya hanya mengulang judulnya (paragraf 'Sejarah Nasionalisme Indonesia') dibuang."""
    def kunci(t):
        return re.sub(r"\W+", "", str(t)).lower()

    for sub in list(naskah["materi"]):
        sub["slide"] = [s for s in sub["slide"] if not (s["tipe"] == "blok" and s["blok"] and all(
            b["jenis"] in ("paragraf", "subjudul") and kunci(b["teks"]) == kunci(s["judul"]) for b in s["blok"]))]
        if not sub["slide"]:
            naskah["materi"].remove(sub)
            naskah["penutup"]["ringkasan"] = [r for r in naskah["penutup"]["ringkasan"] if kunci(r["judul"]) != kunci(sub["subbab"])]


def lengkapi_penutup(naskah):
    """Daftar di slide penutup memuat semua subbab (bawaannya hanya 10 pertama)."""
    if len(naskah["penutup"]["ringkasan"]) == 10:
        naskah["penutup"]["ringkasan"] = [{"judul": s["subbab"], "teks": ""} for s in naskah["materi"]
                                          if s["subbab"] not in ("Contoh Soal", "Rangkuman")]


def lengkapi_soal(naskah, tkp=False):
    """Naskah dokumen yang seluruhnya contoh soal: deck soal. TKP: poin tiap opsi menjadi tabel. -> daftar masalah"""
    masalah = []
    naskah["meta"]["bagian"] = "soal"
    naskah["penutup"] = {"judul": "Yang Perlu Diingat", "ringkasan": [], "pesan": ""}
    naskah["tujuan"]["butir"] = []
    naskah["tujuan"].pop("tambahan", None)
    naskah["meta"]["lewati_kosong"] = True
    for sub in naskah["materi"]:
        for sl in sub["slide"]:
            if sl["tipe"] != "contoh_soal":
                continue
            teks = " ".join(str(b.get("teks", "")) for b in sl["soal"])
            if re.search(r"Konsep:|Kata kunci:|Penilaian per poin|Eliminasi", teks):
                masalah.append(f"{sl['judul']}: pembahasan ikut di pertanyaan")
            if len(sl["opsi"]) != 5 or not sl["kunci"]:
                masalah.append(f"{sl['judul']}: opsi {''.join(sl['opsi'])}, kunci {sl['kunci'] or '-'}")
            if tkp:
                masalah += [f"{sl['judul']}: {x}" for x in poin_tkp(sl)]
    return masalah


def poin_tkp(sl):
    """Ubah 'Opsi X (n poin): …' di pembahasan menjadi satu tabel urut poin tertinggi; daftar 'Nilai per opsi' dibuang
    setelah dicocokkan."""
    for b in sl["soal"]:  # penanda bab bank soal di ujung pertanyaan: '… tetap setara? (Sosial Budaya)'
        if b["jenis"] == "paragraf":
            b["teks"] = re.sub(r"(?<=[?.])\s*\([A-Z][\w\- ,]+\)\s*$", "", b["teks"])
    uraian, nilai, sisa, letak, masalah = {}, {}, [], None, []
    for b in sl["pembahasan"]:
        m = OPSI_POIN.match(b["teks"]) if isinstance(b.get("teks"), str) else None
        if m:
            o, p, t = m.group(1).upper(), int(m.group(2)), m.group(3).replace("**", "").strip()
            if nilai.setdefault(o, p) != p:
                masalah.append(f"poin opsi {o} berbeda ({nilai[o]} dan {p})")
            if t:
                uraian[o] = t
                letak = len(sisa) if letak is None else letak
            continue
        if re.match(r"^(pembahasan opsi lain|nilai per opsi)\s*:?$", re.sub(r"\*\*", "", str(b.get("teks", ""))).strip(), re.I):
            continue
        sisa.append(b)
    if not nilai:
        return ["tidak ada poin per opsi"]
    if sorted(nilai.values()) != [1, 2, 3, 4, 5]:
        masalah.append(f"poin {nilai}")
    if nilai.get(sl["kunci"]) != 5:
        masalah.append(f"kunci {sl['kunci']} bukan 5 poin ({nilai})")
    if set(uraian) != set(sl["opsi"]):
        masalah.append(f"uraian opsi hanya {''.join(sorted(uraian))}")
    urut = sorted(nilai, key=lambda o: -nilai[o])
    sisa.insert(letak if letak is not None else len(sisa), {
        "jenis": "tabel", "kolom": ["Opsi", "Poin", "Pembahasan"],
        "baris": [[f"**{o}**", f"**{nilai[o]}**", uraian.get(o, "")] for o in urut], "lebar": [1.0, 1.0, 12.0]})
    sl["pembahasan"], sl["nilai"] = sisa, nilai
    return masalah
