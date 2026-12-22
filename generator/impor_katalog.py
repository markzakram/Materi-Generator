"""Buat ulang naskah materi dari dokumen Google Docs yang terdaftar di konten/katalog.json.

Unduh setiap dokumen sebagai .docx (Google Docs: File > Download > Microsoft Word) ke satu
folder dengan nama <doc_id>.docx, lalu jalankan:

    python generator/impor_katalog.py --docx folder_docx [--id vs-01 vn-03]
    python generator/impor_katalog.py --katalog konten/ojk/katalog.json --docx folder_docx_ojk

Hanya entri dengan "otomatis": true yang ditimpa. Gambar disimpan di konten/media/<naskah>/.
Entri dengan "miring": true mempertahankan cetak miring dokumen (materi Bahasa Inggris); entri dengan
"penanda": "merah" memakai teks merah sebagai penanda wajib PPT, seperti highlight kuning (Badges), dan "hijau"
memakai latar hijau muda (UTBK Literasi); "coret": true mempertahankan coretan merah; "pelengkap": "minimal" membatasi
tambahan di luar sorotan. Katalog dengan "kerangka": "utbk" dirapikan dulu oleh rapikan_utbk.py.
Dokumen di katalog["sumber"] mencakup beberapa Bab: dibaca sekali, lalu dibagi pisah_bab.py ke entri materi yang
"sumber"-nya sama (satu deck materi dan satu deck contoh soal per Bab). --id menerima ID dokumen atau ID Bab.
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ekstrak_gdoc as E  # noqa: E402
import periksa_soal as PS  # noqa: E402
import pisah_bab as PB  # noqa: E402
import rapikan_skd as RS  # noqa: E402
import rapikan_utbk as R  # noqa: E402

AKAR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KONTEN = os.path.join(AKAR, "konten")
KELOMPOK = {"Verbal Analogi": 0, "Verbal Silogisme": 1, "Verbal Analitis": 2, "Numerik": 3, "Data & Deret": 4, "Figural": 5}


def url_dokumen(doc_id):
    return f"https://docs.google.com/document/d/{doc_id}/edit"


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--docx", required=True, help="Folder berisi <doc_id>.docx")
    ap.add_argument("--katalog", default=os.path.join(KONTEN, "katalog.json"))
    ap.add_argument("--id", nargs="*", help="Hanya entri ini (mis. vs-01)")
    a = ap.parse_args(argv)
    with open(a.katalog, encoding="utf-8") as f:
        katalog = json.load(f)
    # Pengaturan per katalog (bawaan: TIU). Naskah disimpan di folder katalog, gambar di media/.
    folder = os.path.dirname(os.path.abspath(a.katalog))
    subtes = katalog.get("subtes", E.SUBTES_TIU)
    peta = katalog.get("peta")
    indeks_peta = katalog.get("indeks_peta", KELOMPOK)
    awalan = katalog.get("awalan_nama", "TIU")
    hilang = []
    # pelengkap.json: tambahan di luar sorotan yang dipilih per dokumen (lihat pelengkap() di ekstrak_gdoc.py)
    path_pilihan = os.path.join(folder, "pelengkap.json")
    pilihan = {}
    if os.path.exists(path_pilihan):
        with open(path_pilihan, encoding="utf-8") as f:
            pilihan = json.load(f)["dokumen"]
    # koreksi.json: koreksi tim QC yang belum ada di dokumen sumber (lihat koreksi() di ekstrak_gdoc.py)
    path_koreksi = os.path.join(folder, "koreksi.json")
    perbaikan = {}
    if os.path.exists(path_koreksi):
        with open(path_koreksi, encoding="utf-8") as f:
            perbaikan = json.load(f)["dokumen"]
    # Entri "bagian": "soal" = baris 'Contoh Soal' di sheet yang soalnya ditulis di dokumen materi (doc_id sama).
    # Entri dengan "sumber" adalah satu Bab dari dokumen di katalog["sumber"] yang mencakup beberapa Bab (pisah_bab.py).
    pasangan = {m["doc_id"]: m for m in katalog["materi"] if m.get("bagian") == "soal" and m.get("doc_id") and not m.get("sumber")}
    per_bab = {}
    for m in katalog["materi"]:
        if m.get("sumber"):
            per_bab.setdefault(m["sumber"], []).append(m)
    tugas = [(m, pasangan.get(m.get("doc_id")), None) for m in katalog["materi"] if not m.get("sumber")]
    tugas += [(s, None, per_bab.get(s["id"], [])) for s in katalog.get("sumber", [])]
    for m, soal, bab in tugas:
        # "kerangka" di entri: dokumen TWK/TKP (rapikan_skd.py); dokumen soalnya terpisah dari materi
        skd, lain = m.get("kerangka"), katalog.get("subtes_lain", {}).get(m.get("subtes"), {})
        if not m.get("otomatis") or not skd and (m is soal or m.get("bagian") == "soal"):
            continue
        if a.id and m["id"] not in a.id and not (soal and soal["id"] in a.id) and not any(x["id"] in a.id for x in bab or []):
            continue
        path = os.path.join(a.docx, m["doc_id"] + ".docx")
        if not os.path.exists(path):
            hilang.append(m["dokumen"])
            continue
        slug = m.get("media") or os.path.splitext(m["naskah"])[0]
        aktif = lain.get("indeks_peta", indeks_peta).get(m["kelompok"] if lain else m.get("subtes"), indeks_peta.get(m["kelompok"], 0))
        elemen = E.baca_docx(path, miring=bool(m.get("miring")), penanda=m.get("penanda", ""), coret=bool(m.get("coret")),
                             rumus_gambar=m.get("rumus_gambar"), ganti_baris=katalog.get("kerangka") == "utbk" or bool(skd))
        if m.get("tanpa_tanda"):  # sorotan hanya ada di satu-dua baris: anggap dokumen tanpa tanda (masuk utuh)
            elemen = [dict(e, sorot="", **({"sorot_baris": []} if e["jenis"] == "tabel" else {})) for e in elemen]
        elemen = E.koreksi(elemen, perbaikan.get(m["id"], []))
        if katalog.get("kerangka") == "utbk" and m.get("rapikan", True):  # false: dokumen berkerangka TIU (Silogisme)
            elemen = R.rapikan(elemen)
        if m.get("bagian_bank"):  # bank soal beberapa kelompok: satu deck per kelompok
            elemen = RS.bagian_bank(elemen, m["bagian_bank"])
        if skd:
            elemen = RS.rapikan(elemen, skd, m.get("bagian") == "soal")
        naskah = E.susun(elemen, folder, slug, url_dokumen(m["doc_id"]), aktif,
                         f"{m.get('awalan', awalan)} - {m['bab']}".replace("/", "-"),
                         subtes=lain.get("nama") or katalog.get("nama_subtes", {}).get(m.get("subtes"), subtes),
                         peta=lain.get("peta", peta),
                         judul=m.get("judul") or (m["bab"] if "peta" in katalog else None),
                         pilihan=pilihan.get(m["id"], []), minimal=m.get("pelengkap") == "minimal",
                         isi_kosong=katalog.get("kerangka") == "utbk" or bool(skd))
        if skd:
            RS.buang_slide_judul(naskah)
            RS.lengkapi_penutup(naskah)
        if skd and m.get("bagian") == "soal":
            for x in RS.lengkapi_soal(naskah, m.get("subtes") == "TKP"):
                print(f"  PERIKSA {m['id']} {x}")
        keluaran = [(m, naskah)]
        if bab is not None:
            print(f"{m['id']} ({m['bab']}) dibagi per Bab:")
            materi, contoh = E.pisah_soal(naskah, "")
            keluaran = PB.bagi(materi, contoh, bab, m.get("awalan", awalan), m.get("pengantar") == "pertama")
        elif soal and not skd:
            materi, contoh = E.pisah_soal(naskah, f"{m.get('awalan', awalan)} - {soal['bab']}".replace("/", "-"))
            keluaran = [(m, materi), (soal, contoh)]
        for entri, isi in keluaran:
            isi["meta"]["id_katalog"] = entri["id"]
            with open(os.path.join(folder, entri["naskah"]), "w", encoding="utf-8") as f:
                json.dump(isi, f, ensure_ascii=False, indent=2)
                f.write("\n")
            slide = [x for s in isi["materi"] for x in s["slide"]]
            tanpa_kunci = [x["judul"] for x in slide if x["tipe"] == "contoh_soal" and x["opsi"] and not x["kunci"]]
            print(f"{entri['id']}: {isi['meta']['judul']} — {len(slide)} slide isi, "
                  f"{sum(x['tipe'] == 'contoh_soal' for x in slide)} contoh soal"
                  + (f"  TANPA KUNCI: {', '.join(tanpa_kunci)}" if tanpa_kunci else "")
                  + (f"  TANPA PEMBAHASAN: {', '.join(PS.tanpa_pembahasan(isi))}" if PS.tanpa_pembahasan(isi) else ""))
    if hilang:
        print("Belum diunduh:", "; ".join(hilang))


if __name__ == "__main__":
    main()
