"""Bangun situs unduhan statis: semua materi General (sampul foto), PPTX + PDF.

Satu situs (folder situs/) untuk semua aplikasi: setiap katalog menjadi satu tab (aplikasi.json) dengan
data dan berkasnya di situs/<aplikasi>/. Tidak butuh server atau generator. Butuh Windows + Microsoft
PowerPoint untuk PDF dan gambar sampul. Slide dan halaman diwarnai dengan palet di katalog.

    python generator/buat_situs.py --template-general "path/Template Materi General.pptx"
    python generator/buat_situs.py --katalog konten/ojk/katalog.json --template-general "path/..."

Tambahkan --tema general opsi-b --template-opsi-b "path/Template Referensi Opsi B -
Ceria & Membulat.pptx" untuk menyediakan Opsi B juga.
"""
from __future__ import annotations

import argparse
import datetime
import io
import json
import os
import re
import shutil
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import buat_materi as BM  # noqa: E402
import desain as D  # noqa: E402

AKAR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KONTEN = os.path.join(AKAR, "konten")
# Pilihan tampilan di situs: id (= tema generator) -> (nama di halaman, akhiran nama berkas unduhan)
VARIAN = {
    "general": ("General", ""),
    "opsi-b": ("Opsi B · Ceria & Membulat", " (Opsi B)"),
}
TAMBAHAN = [  # naskah di luar katalog sheet yang ikut ditampilkan
    {"id": "penalaran-logis", "kelompok": "Lainnya", "bab": "Penalaran Logis", "naskah": "tiu_penalaran_logis.json"},
]


def _slug(nama):
    return re.sub(r"[^a-z0-9]+", "-", os.path.splitext(nama)[0].lower()).strip("-")


def _nama_aman(nama):
    return re.sub(r'[\\/:*?"<>|]+', "-", nama).strip(" .-") or "materi"


def _rampingkan_pdf(path):
    """Gabungkan gambar kembar di PDF hasil PowerPoint (lossless).

    PowerPoint menyimpan ulang gambar latar yang sama di setiap halaman, sehingga PDF General
    bisa 15 MB; setelah objek kembar digabung ukurannya sekitar 2 MB dan tampilannya identik.
    """
    try:
        import pymupdf
    except ImportError:
        print("   (PyMuPDF tidak terpasang; PDF tidak dirampingkan)")
        return
    from PIL import Image, ImageChops

    sementara = path + ".tmp"
    with pymupdf.open(path) as doc:
        # PowerPoint menyimpan semua gambar sebagai RGB; hiasan abu-abu (garis gelombang, sekitar
        # 0,7 MB per PDF) cukup satu kanal. Alfa ada di SMask terpisah dan tidak berubah.
        for xref in range(1, doc.xref_length()):
            if (doc.xref_get_key(xref, "Subtype")[1] != "/Image"
                    or doc.xref_get_key(xref, "ColorSpace")[1] != "/DeviceRGB"
                    or doc.xref_get_key(xref, "Filter")[1] != "/FlateDecode"
                    or doc.xref_get_key(xref, "DecodeParms")[1] != "null"
                    or len(doc.xref_stream_raw(xref) or b"") < 100_000):
                continue
            w, h = int(doc.xref_get_key(xref, "Width")[1]), int(doc.xref_get_key(xref, "Height")[1])
            mentah = doc.xref_stream(xref)  # piksel RGB gambar dasar, tanpa SMask
            if len(mentah) != w * h * 3:
                continue
            im = Image.frombytes("RGB", (w, h), mentah)
            r, g, b = im.split()
            beda = ImageChops.lighter(ImageChops.difference(r, g), ImageChops.difference(g, b))
            smask = doc.xref_get_key(xref, "SMask")
            if smask[0] == "xref":  # piksel yang tak terlihat (alfa 0) boleh berwarna apa saja
                alfa = doc.xref_stream(int(smask[1].split()[0]))
                if len(alfa) == w * h:
                    terlihat = Image.frombytes("L", (w, h), alfa).point(lambda a: 255 if a else 0)
                    beda = ImageChops.multiply(beda, terlihat)
            if beda.getextrema()[1] > 8:
                continue
            doc.update_stream(xref, im.convert("L").tobytes())
            doc.xref_set_key(xref, "ColorSpace", "/DeviceGray")
            doc.xref_set_key(xref, "BitsPerComponent", "8")
            doc.xref_set_key(xref, "DecodeParms", "null")
        doc.save(sementara, garbage=4, deflate=True, clean=True)
    os.replace(sementara, path)


def _pdf_dan_sampul(daftar):
    """Ekspor PDF dan gambar slide pertama lewat satu instance PowerPoint."""
    import pythoncom
    import win32com.client
    from PIL import Image

    pythoncom.CoInitialize()
    app = win32com.client.Dispatch("PowerPoint.Application")

    def ekspor(pptx, pdf, png):
        pres = app.Presentations.Open(os.path.abspath(pptx), True, False, False)
        pres.SaveAs(os.path.abspath(pdf), 32)  # 32 = ppSaveAsPDF
        pres.Slides(1).Export(os.path.abspath(png), "PNG", 960, 675)
        pres.Close()

    try:
        for pptx, pdf, sampul in daftar:
            png = sampul[:-4] + ".png"
            for sisa in (3, 2, 1, 0):  # PowerPoint kadang mati di tengah ekspor: sambungkan lagi lalu ulangi berkas ini
                try:
                    ekspor(pptx, pdf, png)
                    break
                except pythoncom.com_error as e:
                    if not sisa:
                        raise
                    print(f"   PowerPoint terputus ({e.hresult}), diulang:", os.path.basename(pptx))
                    time.sleep(15)
                    app = win32com.client.Dispatch("PowerPoint.Application")
            _rampingkan_pdf(pdf)
            with Image.open(png) as im:
                im.convert("RGB").save(sampul, "JPEG", quality=82, optimize=True, progressive=True)
            os.remove(png)
            print(f"   PDF ({os.path.getsize(pdf) / 1e6:.1f} MB) + sampul:", os.path.basename(pdf))
    finally:
        if app.Presentations.Count == 0:
            app.Quit()


def _template_berwarna(path):
    """Template hasil susun ulang dari deck JadiASN: gambarnya sudah berwarna dan sudah kecil, jangan diproses lagi."""
    import zipfile

    import palet as PL
    import tema_general as TG

    with zipfile.ZipFile(path) as z:
        sudah = {z.read(n) for n in z.namelist() if "/media/" in n}
    warnai, kecil = PL._warnai_png, TG._perkecil
    PL._warnai_png = lambda blob, rona: None if blob in sudah else warnai(blob, rona)
    TG._perkecil = lambda blob, jenis: blob if blob in sudah else kecil(blob, jenis)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--template-opsi-b", default=BM.TEMPLATE_TEMA["opsi-b"])
    ap.add_argument("--template-general", default=BM.TEMPLATE_TEMA["general"])
    ap.add_argument("--template-berwarna", action="store_true",
                    help="Template General sudah berwarna palet JadiASN (susunan ulang); hanya untuk palet jadiasn")
    ap.add_argument("--katalog", default=os.path.join(KONTEN, "katalog.json"),
                    help="Katalog materi (bawaan TIU; OJK: konten/ojk/katalog.json). Naskah dibaca dari foldernya.")
    ap.add_argument("--keluar", default=os.path.join(AKAR, "situs"),
                    help="Folder situs; materi aplikasi ditulis ke <keluar>/<aplikasi.id katalog>/")
    ap.add_argument("--tanpa-pdf", action="store_true", help="Lewati PDF dan sampul (tanpa PowerPoint)")
    ap.add_argument("--tema", nargs="+", choices=list(VARIAN), default=["general"],
                    help="Pilihan tampilan di situs (bawaan: General saja, jadi tidak ada pilihan di halaman)")
    ap.add_argument("--palet", default=None,
                    help="Palet platform untuk warna slide (lihat generator/palet.py; bawaan: 'palet' di katalog, "
                         "lalu jadiasn); 'tanpa' = warna template")
    ap.add_argument("--id", nargs="+", default=None,
                    help="Hanya bangun ulang materi ini (mis. sjk-01); materi lain di data.json tetap dipakai")
    ap.add_argument("--hanya-data", action="store_true",
                    help="Perbarui data.json saja (kelompok, tautan dokumen, jenis) tanpa membangun deck")
    a = ap.parse_args(argv)
    if a.hanya_data:
        a.id = []
    sebagian = a.id is not None
    semua = {"opsi-b": a.template_opsi_b, "general": a.template_general}
    template = {v: semua[v] for v in VARIAN if v in a.tema}

    konten = os.path.dirname(os.path.abspath(a.katalog))
    with open(a.katalog, encoding="utf-8") as f:
        katalog = json.load(f)
    utama = os.path.samefile(konten, KONTEN)
    palet = a.palet or katalog.get("palet", "jadiasn")
    palet = None if palet == "tanpa" else palet
    if a.template_berwarna:
        if palet != "jadiasn":
            sys.exit("--template-berwarna hanya untuk palet jadiasn.")
        _template_berwarna(a.template_general)
    app = katalog.get("aplikasi") or {"id": "tiu" if utama else os.path.basename(konten),
                                      "nama": katalog.get("judul", "Materi"), "urutan": 99}
    entri = [dict(m, url=m.get("url") or (f"https://docs.google.com/document/d/{m['doc_id']}/edit" if m.get("doc_id") else None))
             for m in katalog["materi"]]
    entri += [dict(m, url=None) for m in (TAMBAHAN if utama else [])]
    entri = [m for m in entri if os.path.exists(os.path.join(konten, m["naskah"]))
             or print(f"Lewati {m['id']}: naskah {m['naskah']} belum ada")]

    # Satu situs untuk semua aplikasi: index.html memuat aplikasi.json (daftar tab) dan
    # <aplikasi>/data.json; berkas unduhan di <keluar>/<aplikasi>/unduh dan /sampul.
    folder_app = os.path.join(a.keluar, app["id"])
    lama, tanggal_lama = {}, None
    # Tanggal tiap deck untuk tanda "Baru/Diperbarui hari ini" di situs (index.html), memakai tanggal WIB.
    hari_ini = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=7))).date().isoformat()
    path_lama, pernah = os.path.join(folder_app, "data.json"), None
    if os.path.exists(path_lama):
        with open(path_lama, encoding="utf-8") as f:
            pernah = {x["id"]: x for x in json.load(f)["materi"]}
    if sebagian:  # bangun sebagian: materi lain diambil dari data.json yang ada
        path_data = os.path.join(folder_app, "data.json")
        if not os.path.exists(path_data):
            sys.exit(f"--id butuh {path_data} dari build sebelumnya; jalankan dulu tanpa --id.")
        with open(path_data, encoding="utf-8") as f:
            data_lama = json.load(f)
        lama = {x["id"]: x for x in data_lama["materi"]}
        if a.hanya_data:  # tidak ada deck baru: tanggal dan versi berkas tetap
            tanggal_lama = data_lama["dibuat"]
        tidak_ada = set(a.id) - {m["id"] for m in entri}
        if tidak_ada:
            sys.exit(f"Tidak ada di katalog (atau naskahnya belum ada): {', '.join(sorted(tidak_ada))}")
    else:
        for sub in ("unduh", "sampul"):
            shutil.rmtree(os.path.join(folder_app, sub), ignore_errors=True)
    for tema in template:
        os.makedirs(os.path.join(folder_app, "unduh", tema), exist_ok=True)
        os.makedirs(os.path.join(folder_app, "sampul", tema), exist_ok=True)
    os.makedirs(os.path.join(a.keluar, "font"), exist_ok=True)
    shutil.copy(os.path.join(D.ASET, "fonts", "PlusJakartaSans.woff2"), os.path.join(a.keluar, "font"))

    data, ekspor = [], []
    for m in entri:
        with open(os.path.join(konten, m["naskah"]), encoding="utf-8") as f:
            naskah = json.load(f)
        if sebagian and m["id"] not in a.id:
            if m["id"] in lama and set(template) <= set(lama[m["id"]]["tema"]):
                lama[m["id"]].pop("sembunyi", None)
                lama[m["id"]]["tema"] = {t: lama[m["id"]]["tema"][t] for t in template}
                data.append(dict(lama[m["id"]], bab=m["bab"], dokumen=m["url"], jenis=BM.jenis_deck(naskah),
                                 **susunan(m, katalog)))
            else:
                print(f"Lewati {m['id']}: belum pernah dibangun (jalankan tanpa --id)")
            continue
        slug = _slug(m["naskah"])
        item = {"id": m["id"], "bab": m["bab"], "judul": naskah["meta"]["judul"], "dokumen": m["url"],
                "jenis": BM.jenis_deck(naskah), **susunan(m, katalog), "diperbarui": hari_ini, "tema": {}}
        if pernah is not None and m["id"] not in pernah:
            item["dibuat"] = hari_ini
        elif (pernah or {}).get(m["id"], {}).get("dibuat"):
            item["dibuat"] = pernah[m["id"]]["dibuat"]
        for tema, path in template.items():
            prs, b = BM.buat_deck(naskah, path, konten, tema, palet=palet)
            nama = _nama_aman(BM.nama_file(naskah)) + VARIAN[tema][1]
            pptx = os.path.join(folder_app, "unduh", tema, slug + ".pptx")
            pdf = os.path.join(folder_app, "unduh", tema, slug + ".pdf")
            sampul = os.path.join(folder_app, "sampul", tema, slug + ".jpg")
            prs.save(pptx)
            ekspor.append((pptx, pdf, sampul))
            item["tema"][tema] = {"slide": len(b.slides), "nama": nama,
                                  "pptx": f"unduh/{tema}/{slug}.pptx", "pdf": f"unduh/{tema}/{slug}.pdf",
                                  "sampul": f"sampul/{tema}/{slug}.jpg"}
            print(f"{m['id']:16s} {tema:12s} {len(b.slides):3d} slide" +
                  (f"  PERINGATAN: {b.peringatan}" if b.peringatan else ""))
        data.append(item)

    if ekspor and not a.tanpa_pdf:
        _pdf_dan_sampul(ekspor)
    for item in data:  # ukuran berkas untuk ditampilkan di halaman
        for t in item["tema"].values():
            for jenis in ("pptx", "pdf"):
                path = os.path.join(folder_app, t[jenis])
                t[f"ukuran_{jenis}"] = os.path.getsize(path) if os.path.exists(path) else None

    manifest = {"judul": katalog.get("judul", "Materi"), "merek": katalog.get("merek", "Cerebrum · Materi"),
                "sumber_sheet": katalog.get("sumber_sheet"),
                "dibuat": tanggal_lama or hari_ini, "palet": palet,
                "tema": [{"id": t, "nama": VARIAN[t][0]} for t in template], "materi": data}
    simpan_aplikasi(a.keluar, app, manifest)
    ukuran = lambda d: sum(os.path.getsize(os.path.join(r, n)) for r, _, fs in os.walk(d) for n in fs)  # noqa: E731
    dibangun = f"{len(a.id)} dibangun ulang, " if a.id else ""
    print(f"{len(data)} materi ({dibangun}{len(template)} tampilan) -> {folder_app} ({ukuran(folder_app) / 1e6:.1f} MB; "
          f"seluruh situs {ukuran(a.keluar) / 1e6:.1f} MB)")


def susunan(m, katalog):
    """Letak deck di menu situs, dan tanda "sembunyi" (dokumennya belum final: deck disimpan tetapi tidak didaftar)."""
    return dict(_letak(m, katalog), **({"sembunyi": True} if m.get("sembunyi") else {}))


def _letak(m, katalog):
    """Letak deck di menu situs: rumpun (judul menu, mis. TWK) > kelompok (isi menu) > topik (subjudul daftar)."""
    nama = katalog.get("nama_subtes") or {}
    if m.get("subtes") in nama:  # UTBK: satu menu per subtes, topik dari kolom Materi di sheet
        return {"rumpun": "", "kelompok": nama[m["subtes"]], "topik": m.get("materi", "")}
    rumpun, pisah, kelompok = m["kelompok"].partition(" · ")
    if pisah:
        return {"rumpun": rumpun, "kelompok": kelompok, "topik": ""}
    return {"rumpun": katalog.get("rumpun", ""), "kelompok": m["kelompok"], "topik": ""}


def simpan_aplikasi(situs, app, manifest):
    """Tulis <situs>/<id>/data.json (dengan warna halaman dari palet) dan perbarui daftar tab aplikasi.json."""
    import palet as PL

    warna = PL.warna_situs(manifest.get("palet") or "jadiasn")
    folder = os.path.join(situs, app["id"])
    os.makedirs(folder, exist_ok=True)
    with open(os.path.join(folder, "data.json"), "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=1)
        f.write("\n")
    path = os.path.join(situs, "aplikasi.json")
    daftar = []
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            daftar = json.load(f)
    daftar = [x for x in daftar if x["id"] != app["id"]]
    daftar.append({"id": app["id"], "nama": app["nama"], "tanda": app.get("tanda") or app["id"].upper(),
                   "judul": manifest["judul"], "jumlah": sum(not m.get("sembunyi") for m in manifest["materi"]), "warna": warna,
                   "urutan": app.get("urutan", 99)})
    daftar.sort(key=lambda x: (x["urutan"], x["id"]))
    with open(path, "w", encoding="utf-8") as f:
        json.dump(daftar, f, ensure_ascii=False, indent=1)
        f.write("\n")


if __name__ == "__main__":
    main()
