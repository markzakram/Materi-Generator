// Fitur "Upload ke Markaz" yang disisipkan ke halaman situs (situs/index.html) saat dijalankan lokal
// lewat markaz/web.py. Di Vercel berkas ini tidak dimuat, jadi situs online tidak berubah.
(() => {
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const mb = (b) => b ? (b / 1e6).toFixed(1).replace(".", ",") + " MB" : "";
  const PLATFORM = { tiu: ["jadiasn", "JadiASN"], ojk: ["jadiojk", "JadiOJK"], utbk: ["cerebrum", "Cerebrum"] };
  let aktif = false, email = null, DATA = null, sibuk = false;

  document.head.append(Object.assign(document.createElement("style"), { textContent: `
    body.mode-markaz #menu-bagian button[aria-current="true"] { background: none; color: var(--tinta-2); font-weight: 500; }
    body.mode-markaz #menu-bagian button[aria-current="true"] span { color: var(--redup); }
    .mz-menu button[aria-current="true"] { background: var(--merek-tint) !important; }
    .mz-menu button { font-weight: 700 !important; color: var(--merek) !important; }
    .mz-menu svg { width: 16px; height: 16px; flex: none; align-self: center; }
    body.mode-markaz main > :not(#mz), body.mode-markaz #panel-isi > :not(#mz-panel) { display: none !important; }
    #mz, #mz-panel { display: none; }
    body.mode-markaz #mz, body.mode-markaz #mz-panel { display: flex; flex-direction: column; gap: 16px; }
    .mz-form { display: grid; gap: 12px; max-width: 420px; margin-top: 20px; }
    .mz-form label, .mz-alat label { display: grid; gap: 5px; font-size: 12.5px; font-weight: 700; color: var(--tinta-2); }
    .mz-form input, .mz-alat select { height: 42px; border: 1px solid var(--garis-2); border-radius: 10px; padding: 0 12px; background: var(--latar); width: 100%; }
    .mz-alat { display: grid; grid-template-columns: minmax(0, 1fr) auto; gap: 12px; align-items: end; margin-top: 20px; }
    .mz-tombol { height: 42px; border-radius: 10px; border: 1px solid var(--merek); background: var(--merek); color: #fff; font-weight: 700; padding: 0 18px; }
    .mz-tombol.dua { background: var(--latar); color: var(--merek); border-color: var(--garis-2); }
    .mz-tombol:disabled { opacity: .45; cursor: not-allowed; }
    .mz-pesan { padding: 10px 14px; border-radius: 10px; font-size: 13.5px; background: var(--merek-tint); color: var(--merek); }
    .mz-pesan.galat { background: #FDECEC; color: #A3262A; } .mz-pesan.ok { background: #E3F4E8; color: #1F7A3A; }
    .mz-pesan.amber { background: #FFF1D0; color: #8A5A00; }
    .mz-tabel .kepala-bagian, .mz-tabel .topik { grid-template-columns: 36px minmax(0, 1fr) 110px 200px; }
    .mz-tabel .kepala-bagian { padding-left: 0; } .mz-tabel .kepala-bagian h2 { grid-column: 2; }
    .mz-tabel .topik { min-height: 48px; font-size: 13.5px; }
    .mz-tabel .topik > * { padding: 8px 6px; } .mz-tabel .topik input { margin: 0 auto; display: block; width: 16px; height: 16px; }
    .mz-tabel .topik.mati { color: var(--redup); }
    .mz-tabel .nama b { font-weight: 600; } .mz-tabel small { display: block; color: var(--redup); font-size: 12px; overflow-wrap: anywhere; }
    .mz-chip { display: inline-block; padding: 2px 9px; border-radius: 999px; font-size: 12px; font-weight: 700; background: var(--latar-2); color: var(--redup); border: 1px solid var(--garis); }
    .mz-chip.merah { background: #FDE5E3; color: #A3261B; border-color: transparent; text-decoration: none; }
    .mz-peringatan { display: block; margin-top: 4px; color: #A3261B; font-weight: 600; }
    .mz-belum { background: #FFF8F7; border-radius: 12px; padding: 0 12px 6px; margin-bottom: 14px; }
    .mz-belum > p { margin: 6px 0 4px; }
    .mz-tambahan { margin-bottom: 14px; } .mz-tambahan summary { cursor: pointer; font-weight: 700; color: var(--redup); padding: 6px 0; }
    .mz-mirip { color: #8A5A00 !important; }
    .mz-chip.ok { background: #E3F4E8; color: #1F7A3A; border-color: transparent; } .mz-chip.amber { background: #FFF1D0; color: #8A5A00; border-color: transparent; }
    .mz-ringkas { display: flex; flex-wrap: wrap; gap: 6px; }
    .mz-aksi { position: sticky; top: 0; z-index: 3; background: var(--latar); display: grid; gap: 10px; }
    .mz-aksi:not(:empty) { padding: 10px 0; border-bottom: 1px solid var(--garis); }
    .mz-baris-aksi { display: flex; gap: 14px; align-items: center; justify-content: flex-end; flex-wrap: wrap; }
    .mz-tabel .kepala-bagian { position: static; }
    .mz-bar { height: 8px; border-radius: 99px; background: var(--garis); overflow: hidden; } .mz-bar i { display: block; height: 100%; width: 0; background: var(--aksen); transition: width .3s; }
    .mz-log { font-size: 12px; max-height: 260px; overflow: auto; white-space: pre-wrap; background: var(--latar); border: 1px solid var(--garis); border-radius: 10px; padding: 10px; }
    .mz-kecil { font-size: 12.5px; color: var(--redup); }
    dialog.mz-tanya { width: min(480px, 92vw); height: auto; max-height: 86vh; padding: 22px; display: none; overflow: auto; }
    dialog.mz-tanya[open] { display: flex; flex-direction: column; gap: 12px; }
    dialog.mz-tanya h2 { font-size: 19px; font-weight: 800; } dialog.mz-tanya ul { list-style: disc; padding-left: 20px; font-size: 13.5px; }
    .mz-pilih-course { margin-top: 20px; display: grid; gap: 8px; }
    .mz-course-daftar { max-height: 320px; overflow-y: auto; border: 1px solid var(--garis); border-radius: 10px; padding: 4px; scrollbar-width: thin; }
    .mz-course-daftar .mz-kat { font-size: 11.5px; font-weight: 800; color: var(--redup); text-transform: uppercase; letter-spacing: .3px; padding: 10px 10px 4px; }
    .mz-course-daftar button { display: flex; align-items: baseline; gap: 10px; width: 100%; text-align: left; border: 0; background: none; border-radius: 8px; padding: 8px 10px; }
    .mz-course-daftar button:hover, .mz-course-daftar button:focus-visible { background: var(--merek-tint); color: var(--merek); }
    .mz-course-daftar button b { font-weight: 600; } .mz-course-daftar button span { margin-left: auto; font-size: 12px; color: var(--redup); white-space: nowrap; }
    .mz-label { font-style: normal; font-size: 10.5px; font-weight: 800; border-radius: 999px; padding: 1px 7px; background: var(--latar-2); color: var(--redup); border: 1px solid var(--garis); align-self: center; }
    .mz-label.baru { background: #E3F4E8; color: #1F7A3A; border-color: transparent; } .mz-label.aktif { color: #1F7A3A; }
    .mz-course-daftar button.terakhir b { color: var(--merek); font-weight: 700; }
    .mz-terpilih { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; border: 1px solid var(--merek-garis); background: var(--merek-tint); border-radius: 10px; padding: 10px 12px; }
    .mz-terpilih > div { flex: 1; min-width: 200px; display: grid; } .mz-terpilih b { color: var(--merek); }
    .mz-terpilih .mz-tombol { height: 36px; }
    .mz-pil { border: 1px solid var(--garis-2); background: var(--latar); border-radius: 999px; padding: 5px 12px; font-size: 12.5px; font-weight: 700; color: var(--tinta-2); }
    .mz-pil:hover { border-color: var(--merek); color: var(--merek); } .mz-pil:disabled { opacity: .4; cursor: not-allowed; }
    .mz-ada { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
    .mz-lihat { border: 1px solid var(--merek-garis); background: var(--latar); color: var(--merek); border-radius: 7px; padding: 2px 10px; font-size: 12.5px; font-weight: 700; }
    .mz-lihat:hover { background: var(--merek); color: #fff; }
    .mz-centang { display: grid; justify-items: center; gap: 2px; cursor: pointer; } .mz-centang em { font-style: normal; font-size: 10.5px; font-weight: 700; color: var(--redup); }
    .mz-tabel .topik.timpa { background: #FFF8E6; } .mz-tabel .topik.timpa .mz-centang em { color: #8A5A00; }
    .mz-hari { display: inline-block; border-radius: 999px; padding: 1px 9px; margin-left: 6px; background: #E3F4E8; color: #1F7A3A; font-size: 11.5px; font-weight: 700; white-space: nowrap; }
    .mz-tabel .kepala-bagian, .mz-tabel .topik { grid-template-columns: 44px minmax(0, 1fr) 210px 210px !important; }
    @media (max-width: 860px) { .mz-tabel .kepala-bagian, .mz-tabel .topik { grid-template-columns: 40px minmax(0, 1fr) !important; } .mz-tabel .topik > :nth-child(n+3) { grid-column: 2; padding-top: 0; } }
  ` }));

  // menu kiri: satu bagian "Markaz" di bawah kelompok materi
  const menu = document.createElement("div");
  menu.className = "rumpun mz-menu";
  menu.innerHTML = `<h2>Markaz</h2><ul class="bagian"><li><button type="button" id="mz-buka">
    <svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><path d="M10 13V3m0 0L6 7m4-4 4 4M3 13v3h14v-3"/></svg>
    Upload ke Markaz</button></li></ul>`;
  $("menu-bagian").before(menu);

  const main = document.querySelector("main");
  main.append(Object.assign(document.createElement("section"), { id: "mz" }));
  const panel = Object.assign(document.createElement("div"), { id: "mz-panel" });
  $("panel-isi").append(panel);
  new MutationObserver(() => { if (!panel.isConnected) $("panel-isi").append(panel); }).observe($("panel-isi"), { childList: true });

  const aplikasi = () => { try { return localStorage.getItem("situs.aplikasi") || "tiu"; } catch { return "tiu"; } };
  const platform = () => (PLATFORM[aplikasi()] || PLATFORM.tiu);

  function masuk() {
    aktif = true; document.body.classList.add("mode-markaz");
    $("mz-buka").setAttribute("aria-current", "true");
    document.querySelectorAll("#menu-bagian button").forEach((b) => b.setAttribute("aria-current", "false"));
    document.title = "Upload ke Markaz"; scrollTo({ top: 0 }); gambar();
  }
  function keluar() {
    if (!aktif) return;
    aktif = false; document.body.classList.remove("mode-markaz"); $("mz-buka").setAttribute("aria-current", "false");
    document.title = $("judul").textContent;
  }
  $("mz-buka").addEventListener("click", masuk);
  // memilih program atau kelompok lain menutup tampilan Markaz
  document.querySelector(".menu").addEventListener("click", (e) => {
    const b = e.target.closest("button");
    if (!b || b.id === "mz-buka") return;
    keluar();
    if (b.closest("#program") && DATA) { DATA = null; }
  }, true);
  addEventListener("hashchange", keluar);

  async function api(url, body) {
    const r = await fetch(url, body === undefined ? {} : { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
    const j = await r.json().catch(() => ({ error: "Respons server tidak terbaca" }));
    if (r.status === 401 && url !== "/api/login") { email = null; gambar(); throw new Error(j.error); }
    if (!r.ok) throw new Error(j.error || r.statusText);
    return j;
  }
  const pesan = (jenis, teks) => { const p = $("mz-pesan"); if (p) p.innerHTML = teks ? `<div class="mz-pesan ${jenis}">${esc(teks)}</div>` : ""; };

  function gambar() {
    const [pf, nama] = platform();
    if (!email) {
      $("mz").innerHTML = `<div class="kepala"><h1>Upload ke Markaz</h1><p>Login dengan akun Markaz Anda sendiri. Password tidak disimpan; komputer ini hanya mengingat sesi login supaya Anda tidak perlu login lagi.</p></div>
        <div class="mz-form"><label>E-mail<input type="email" id="mz-email" autocomplete="username"></label>
        <label>Password<input type="password" id="mz-pw" autocomplete="current-password"></label>
        <button class="mz-tombol" id="mz-masuk">Masuk ke Markaz</button><div id="mz-pesan"></div></div>`;
      panel.innerHTML = `<h2>Cara kerja</h2><p class="mz-kecil">1. Login Markaz. 2. Pilih course. 3. Periksa: setiap item Summary di Composer dicocokkan dengan PDF dari program ini berdasarkan nama. 4. Centang lalu unggah. PDF yang sudah ada di Markaz tidak ditimpa, kecuali Anda memintanya.</p>`;
      $("mz-masuk").onclick = async () => {
        $("mz-masuk").disabled = true; pesan("", "Masuk ke Markaz…");
        try { const j = await api("/api/login", { email: $("mz-email").value, password: $("mz-pw").value }); email = j.email; gambar(); }
        catch (e) { pesan("galat", e.message); $("mz-masuk").disabled = false; }
      };
      $("mz-pw").onkeydown = (e) => { if (e.key === "Enter") $("mz-masuk").click(); };
      return;
    }
    $("mz").innerHTML = `<div class="kepala"><h1>Upload ke Markaz</h1><p>PDF program ini dikirim ke item Summary di Composer Course v2 platform ${esc(nama)}.</p></div>
      <div class="mz-pilih-course">
        <div class="mz-terpilih" id="mz-terpilih" hidden></div>
        <div id="mz-cari-wadah"><div class="cari"><svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><circle cx="9" cy="9" r="6"/><path d="m14 14 4 4"/></svg>
          <input type="search" id="mz-cari" placeholder="Cari course tujuan, misalnya: materi twk" aria-label="Cari course tujuan di ${esc(nama)}" autocomplete="off"></div>
          <div class="mz-course-daftar" id="mz-course-daftar" role="listbox" aria-label="Course di ${esc(nama)}"><p class="mz-kecil">Memuat daftar course…</p></div></div>
      </div>
      <div id="mz-pesan"></div><div id="mz-aksi" class="mz-aksi"></div>
      <div id="mz-proses" hidden><div class="mz-bar"><i id="mz-bar"></i></div><p class="mz-kecil" id="mz-proses-teks"></p><div class="mz-log" id="mz-log" hidden></div></div>
      <div id="mz-daftar" class="mz-tabel"></div>`;
    $("mz-cari").oninput = gambarCourse;
    $("mz-cari").onkeydown = (e) => { if (e.key === "Enter") { const b = $("mz-course-daftar").querySelector("button"); if (b) b.click(); } };
    gambarPanel();
    muatCourse(pf);
    if (DATA && DATA.platform === pf) { tampilTerpilih(); gambarDaftar(); }
  }

  // ---- pilih course: kotak cari + daftar yang tersaring -------------------------------------------
  let COURSE = [];
  async function muatCourse(pf) {
    try {
      const { course } = await api("/api/course?platform=" + pf);
      if (pf !== platform()[0]) return;
      COURSE = course; gambarCourse();
    } catch (e) { pesan("galat", e.message); }
  }
  function gambarCourse() {
    const w = $("mz-course-daftar"); if (!w) return;
    const kata = ($("mz-cari").value || "").toLowerCase().split(/\s+/).filter(Boolean);
    const simpan = localStorage.getItem("markaz.course." + platform()[0]);
    const cocok = COURSE.filter((c) => { const t = `${c.kategori} ${c.nama} #${c.id} ${c.id} ${c.baru ? "new baru" : ""} ${c.status}`.toLowerCase(); return kata.every((k) => t.includes(k)); });
    if (!cocok.length) { w.innerHTML = `<p class="mz-kecil">${COURSE.length ? "Tidak ada course yang cocok." : "Tidak ada course."}</p>`; return; }
    let kat = null, html = "";
    for (const c of cocok) {
      if (c.kategori !== kat) { kat = c.kategori; html += `<div class="mz-kat">${esc(kat || "Tanpa kategori")}</div>`; }
      html += `<button type="button" role="option" data-id="${c.id}" class="${String(c.id) === simpan ? "terakhir" : ""}"><b>${esc(c.nama)}</b>${c.baru ? `<i class="mz-label baru">NEW</i>` : ""}${c.status ? `<i class="mz-label ${c.status === "Aktif" ? "aktif" : ""}">${esc(c.status)}</i>` : ""}<span>#${c.id}${String(c.id) === simpan ? " · terakhir dipakai" : ""}</span></button>`;
    }
    w.innerHTML = html;
    w.querySelectorAll("button").forEach((b) => b.onclick = () => periksa(+b.dataset.id));
  }
  function tampilTerpilih() {
    const c = COURSE.find((x) => x.id === DATA?.course) || { nama: DATA?.judul, kategori: "", id: DATA?.course };
    $("mz-terpilih").hidden = false; $("mz-cari-wadah").hidden = true;
    $("mz-terpilih").innerHTML = `<div><span class="mz-kecil">Course tujuan</span><b>${esc(c.kategori ? c.kategori + " › " : "")}${esc(c.nama)} <span class="mz-kecil">#${c.id}${c.baru ? " · NEW" : ""}${c.status ? " · " + esc(c.status) : ""}</span></b></div>
      <button type="button" class="mz-tombol dua" id="mz-ulang">Periksa ulang</button><button type="button" class="mz-tombol dua" id="mz-ganti">Ganti course</button>`;
    $("mz-ganti").onclick = () => { $("mz-terpilih").hidden = true; $("mz-cari-wadah").hidden = false; $("mz-cari").focus(); gambarCourse(); };
    $("mz-ulang").onclick = () => periksa(DATA.course);
  }

  // ---- ringkasan + tombol unggah (kolom tengah) dan akun (panel kanan) ------------------------------
  const bisa = (r) => r.summary && (r.status === "cocok" || r.status === "mirip") && r.deck && r.deck.ada;
  const terpilih = () => [...document.querySelectorAll("#mz-daftar input:checked")].map((i) => DATA.baris.find((r) => r.id === +i.dataset.id));

  function gambarPanel() {
    if (!$("mz-aksi")) return;
    const b = DATA ? DATA.baris : [], pilih = DATA ? terpilih() : [];
    const ada = b.filter((r) => r.pdf_markaz), sama = ada.filter((r) => r.sama === true), beda = ada.filter((r) => r.sama === false && bisa(r));
    const nTimpa = pilih.filter((r) => r.pdf_markaz).length;
    $("mz-aksi").innerHTML = DATA ? `<div class="mz-ringkas"><span class="mz-chip">${b.length} item</span>
        <span class="mz-chip">${b.filter((r) => r.summary).length} Summary</span>
        <span class="mz-chip ${ada.length ? "ok" : ""}">${ada.length} sudah ada PDF</span>
        ${ada.length ? `<span class="mz-chip">${sama.length} sama dengan generator</span><span class="mz-chip ${beda.length ? "amber" : ""}">${beda.length} berbeda</span>` : ""}
        ${b.filter((r) => tandaHari(r).length).length ? `<span class="mz-chip ok">${b.filter((r) => tandaHari(r).length).length} update hari ini</span>` : ""}
        <span class="mz-chip">${b.filter((r) => r.summary && !r.pdf_markaz && bisa(r)).length} belum ada PDF</span>
        ${b.filter((r) => r.summary && !bisa(r)).length ? `<span class="mz-chip amber">${b.filter((r) => r.summary && !bisa(r)).length} tanpa PDF cocok</span>` : ""}
        ${wajib().length ? `<a class="mz-chip merah" href="#mz-belum-item">${wajib().length} deck di mapping belum punya item</a>` : ""}
        ${b.filter((r) => r.status === "mirip").length ? `<span class="mz-chip amber">${b.filter((r) => r.status === "mirip").length} item bernama beda (dipasangkan)</span>` : ""}
        ${nPembahasan() ? `<span class="mz-chip merah">${nPembahasan()} PDF berisi soal tanpa pembahasan</span>` : ""}</div>
      <div class="mz-baris-aksi">
        <span class="mz-kecil">Pilih cepat:</span>
        <button type="button" class="mz-pil" data-pil="belum">Yang belum ada PDF</button>
        <button type="button" class="mz-pil" data-pil="beda" ${beda.length ? "" : "disabled"}>+ Timpa yang berbeda</button>
        <button type="button" class="mz-pil" data-pil="kosong">Kosongkan</button>
        <button class="mz-tombol" id="mz-unggah" ${pilih.length && !sibuk ? "" : "disabled"}>Unggah ${pilih.length} item${nTimpa ? ` (${nTimpa} menimpa)` : ""}</button></div>` : "";
    $("mz-aksi").querySelectorAll(".mz-pil").forEach((t) => t.onclick = () => pilihCepat(t.dataset.pil));
    if ($("mz-unggah")) $("mz-unggah").onclick = unggah;
    panel.innerHTML = `<div><h2>Akun Markaz</h2><p class="letak">${esc(email)}</p></div>
      <p class="mz-kecil">Setelah course dipilih, setiap item Summary diperiksa: sudah ada PDF atau belum, dan apakah PDF itu sama persis dengan PDF generator. Item yang sudah punya PDF tidak dicentang otomatis; centang sendiri kalau mau menimpanya.</p>
      <button class="tombol" id="mz-keluar">Keluar dari Markaz</button>`;
    $("mz-keluar").onclick = async () => { await api("/api/logout", {}); email = null; DATA = null; gambar(); };
  }

  const wajib = () => (DATA.belum_ada_item || []).filter((d) => d.di_mapping);
  // Deck (di tabel atau di daftar "belum punya item") yang punya contoh soal tanpa pembahasan.
  function nPembahasan() {
    const id = new Set();
    for (const r of DATA.baris) if (r.summary && r.deck && r.deck.tanpa_pembahasan?.length) id.add(r.deck.id);
    for (const d of DATA.belum_ada_item || []) if (d.tanpa_pembahasan?.length) id.add(d.id);
    return id.size;
  }
  const peringatanSoal = (daftar) => daftar?.length
    ? `<small class="mz-peringatan">Soal tanpa pembahasan (hanya kunci): ${daftar.map(esc).join("; ")}</small>` : "";

  function pilihCepat(jenis) {
    document.querySelectorAll("#mz-daftar input:not(:disabled)").forEach((i) => {
      const r = DATA.baris.find((x) => x.id === +i.dataset.id);
      if (jenis === "kosong") i.checked = false;
      else if (jenis === "belum") i.checked = !r.pdf_markaz && !r.deck.sembunyi && r.status === "cocok";
      else if (jenis === "beda" && r.pdf_markaz && r.sama === false) i.checked = true;
      tandaiBaris(i);
    });
    gambarPanel();
  }
  function tandaiBaris(i) { i.closest(".topik").classList.toggle("timpa", i.checked && i.dataset.ada === "1"); }

  // ---- tabel isi course --------------------------------------------------------------------------
  function lihatPdf(judul, url) {
    const d = $("lihat");
    $("lihat-judul").textContent = judul;
    d.querySelector("iframe")?.remove();
    d.append(Object.assign(document.createElement("iframe"), { src: url + "#toolbar=0&navpanes=0&view=FitH", title: judul }));
    d.showModal();
  }
  const tgl = (s) => s ? new Date(s).toLocaleDateString("id-ID", { day: "numeric", month: "short", year: "numeric" }) : "";

  // Tanda "hari ini" (tanggal WIB), hilang sendiri saat ganti hari: item baru dibuat, atau PDF-nya baru diunggah.
  const wib = (t) => new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Jakarta", year: "numeric", month: "2-digit", day: "2-digit" }).format(t);
  function tandaHari(r) {
    const kini = wib(new Date()), pdf = r.pdf_markaz && r.pdf_tanggal && wib(new Date(r.pdf_tanggal)) === kini;
    return [r.dibuat === kini && "Item baru hari ini", pdf && "PDF diunggah hari ini", !pdf && r.dibuat !== kini && r.diubah === kini && "Diubah hari ini"].filter(Boolean);
  }

  function gambarDaftar() {
    let bab = null, html = "";
    for (const r of DATA.baris) {
      if (r.chapter !== bab) {
        if (bab !== null) html += "</section>";
        bab = r.chapter;
        html += `<section><div class="kepala-bagian"><h2>${esc(bab)}</h2><span>Sudah ada di Markaz</span><span>PDF generator</span></div>`;
      }
      const ok = bisa(r), centang = ok && !r.pdf_markaz && !r.deck.sembunyi && r.status === "cocok";
      let markaz;
      if (r.pdf_markaz) {
        const status = r.sama === true ? `<span class="mz-chip ok">Sama dengan generator</span>` : r.sama === false ? `<span class="mz-chip amber">Berbeda dari generator</span>` : "";
        markaz = `<div class="mz-ada"><button type="button" class="mz-lihat" data-url="${esc(r.pdf_url)}" data-judul="Markaz: ${esc(r.nama)}">Lihat PDF</button>${status}</div>
          <small>${[mb(r.pdf_ukuran), tgl(r.pdf_tanggal)].filter(Boolean).join(" · ")}</small>`;
      } else markaz = r.summary ? `<span class="mz-chip">Belum ada PDF</span>` : `<span class="mz-kecil">${esc(r.tipe)}, dilewati</span>`;
      const gen = r.deck && r.summary ? `<div class="mz-ada"><button type="button" class="mz-lihat" data-url="${esc(r.deck.url)}" data-judul="Generator: ${esc(r.nama)}">Lihat PDF</button></div>
          <small>${esc(r.deck.berkas)} · ${mb(r.deck.ukuran)}${r.deck.ada ? "" : " · berkas tidak ada"}${r.deck.sembunyi ? " · disembunyikan di situs" : ""}</small>${peringatanSoal(r.deck.tanpa_pembahasan)}`
        : r.summary ? `<span class="mz-chip amber">${esc(r.catatan)}</span>` : "";
      html += `<div class="topik ${ok ? "" : "mati"}"><label class="mz-centang">${ok ? `<input type="checkbox" data-id="${r.id}" data-ada="${r.pdf_markaz ? 1 : 0}" ${centang ? "checked" : ""} aria-label="Pilih ${esc(r.nama)}">` : ""}${ok && r.pdf_markaz ? "<em>Timpa</em>" : ""}</label>
        <div class="nama"><b>${esc(r.nomor)}. ${esc(r.nama)}${tandaHari(r).map((t) => `<span class="mz-hari">${t}</span>`).join("")}</b>${r.deck && r.catatan ? `<small class="${r.status === "mirip" ? "mz-mirip" : ""}">${esc(r.catatan)}</small>` : ""}</div><div>${markaz}</div><div>${gen}</div></div>`;
    }
    const belum = DATA.belum_ada_item || [], tambahan = belum.filter((d) => !d.di_mapping);
    const barisDeck = (d) => `<div class="topik"><span></span><div class="nama"><b>${esc(d.judul || d.bab)}</b><small>${esc(d.kelompok)} · ${d.jenis === "soal" ? "contoh soal" : "materi"}</small></div><div></div>
        <div><div class="mz-ada"><button type="button" class="mz-lihat" data-url="${esc(d.url)}" data-judul="Generator: ${esc(d.judul || d.bab)}">Lihat PDF</button></div><small>${esc(d.berkas)} · ${mb(d.ukuran)}</small>${peringatanSoal(d.tanpa_pembahasan)}</div></div>`;
    const atas = (wajib().length ? `<section id="mz-belum-item" class="mz-belum"><div class="kepala-bagian"><h2>Ada di mapping, belum punya item</h2><span></span><span>PDF generator</span></div>
      <p class="mz-kecil">Deck ini punya baris di mapping dan sekelompok dengan materi di course ini, tetapi tidak ada item Summary yang cocok, walau dengan nama yang berbeda sekalipun. Buat item Summary di Composer dengan nama di bawah, lalu tekan Periksa ulang.</p>
      ${wajib().map(barisDeck).join("")}</section>` : "")
      + (tambahan.length ? `<details class="mz-tambahan"><summary>${tambahan.length} contoh soal tambahan tanpa baris di mapping (tidak wajib punya item)</summary>
      <p class="mz-kecil">Contoh soal ini ditulis di dokumen materi, jadi generator membuatnya sebagai deck sendiri, tetapi mapping tidak punya barisnya (mis. kolom F "Contoh soal tidak perlu"). Buat item hanya kalau tim memutuskan contoh soal ini ikut ditampilkan.</p>
      ${tambahan.map(barisDeck).join("")}</details>` : "");
    $("mz-daftar").innerHTML = atas + html + "</section>";
    $("mz-daftar").onchange = (e) => { if (e.target.matches("input")) tandaiBaris(e.target); gambarPanel(); };
    $("mz-daftar").onclick = (e) => { const b = e.target.closest(".mz-lihat"); if (b) lihatPdf(b.dataset.judul, b.dataset.url); };
    gambarPanel();
  }

  async function tunggu(job, tampilLog) {
    $("mz-proses").hidden = false; $("mz-log").hidden = !tampilLog;
    for (;;) {
      const j = await api("/api/job/" + job);
      if ($("mz-bar")) {
        $("mz-bar").style.width = (j.total ? 100 * j.maju / j.total : 4) + "%";
        $("mz-proses-teks").textContent = j.total ? `${j.maju} dari ${j.total} item` : "Menyiapkan…";
        if (tampilLog) $("mz-log").textContent = j.log.join("\n");
      }
      if (j.selesai) { if (j.galat) throw new Error(j.galat); return j.hasil; }
      await new Promise((r) => setTimeout(r, 800));
    }
  }

  async function periksa(id) {
    const pf = platform()[0];
    localStorage.setItem("markaz.course." + pf, id);
    const c = COURSE.find((x) => x.id === id);
    sibuk = true; $("mz-daftar").innerHTML = ""; DATA = null; gambarPanel();
    $("mz-cari-wadah").hidden = true; $("mz-terpilih").hidden = false;
    $("mz-terpilih").innerHTML = `<div><span class="mz-kecil">Course tujuan</span><b>${esc(c ? (c.kategori ? c.kategori + " › " : "") + c.nama : "#" + id)}</b></div>`;
    pesan("", "Membuka setiap item di Composer untuk melihat isinya…");
    try {
      const { job } = await api("/api/periksa", { platform: pf, course: id });
      DATA = await tunggu(job, false); pesan(); sibuk = false; $("mz-proses").hidden = true; tampilTerpilih(); gambarDaftar();
    } catch (e) { pesan("galat", e.message); sibuk = false; $("mz-proses").hidden = true; $("mz-terpilih").hidden = true; $("mz-cari-wadah").hidden = false; gambarPanel(); }
  }

  // Konfirmasi di dalam halaman (confirm() bawaan browser tidak bisa dijawab di beberapa browser tertanam).
  const dlg = document.createElement("dialog");
  dlg.className = "mz-tanya";
  document.body.append(dlg);
  function tanya(judul, isi, peringatan, daftar) {
    dlg.innerHTML = `<h2>${esc(judul)}</h2><p>${esc(isi)}</p>${peringatan ? `<p class="mz-pesan amber">${esc(peringatan)}</p><ul>${daftar.slice(0, 15).map((n) => `<li>${esc(n)}</li>`).join("")}${daftar.length > 15 ? `<li>dan ${daftar.length - 15} lainnya</li>` : ""}</ul>` : ""}
      <div class="mz-baris-aksi"><button type="button" class="mz-tombol dua" value="tidak">Batal</button><button type="button" class="mz-tombol" value="ya">Ya, unggah</button></div>`;
    return new Promise((selesai) => {
      dlg.querySelectorAll("button").forEach((b) => b.onclick = () => { dlg.close(); selesai(b.value === "ya"); });
      dlg.oncancel = () => selesai(false);
      dlg.showModal(); dlg.querySelector('[value="ya"]').focus();
    });
  }

  async function unggah() {
    const pilih = terpilih(), nTimpa = pilih.filter((r) => r.pdf_markaz).length;
    const timpaNama = pilih.filter((r) => r.pdf_markaz).map((r) => r.nama);
    if (!await tanya(`Unggah PDF ke ${pilih.length} item?`, `Course tujuan: ${DATA.judul} (#${DATA.course}).`,
      timpaNama.length ? `${timpaNama.length} item sudah punya PDF dan akan ditimpa:` : "", timpaNama)) return;
    sibuk = true; $("mz-unggah").disabled = true; $("mz-ulang") && ($("mz-ulang").disabled = true); pesan();
    try {
      const { job } = await api("/api/unggah", { platform: DATA.platform, course: DATA.course, items: pilih.map((r) => r.id), timpa: nTimpa > 0 });
      const h = await tunggu(job, true), n = (s) => h.hasil.filter((x) => x.status === s).length;
      for (const x of h.hasil) { const r = DATA.baris.find((b) => b.id === x.id); if (r && x.pdf_markaz) Object.assign(r, { pdf_markaz: x.pdf_markaz, pdf_url: x.pdf_url, pdf_ukuran: x.pdf_ukuran, pdf_tanggal: x.pdf_tanggal, sama: x.sama }); }
      const log = $("mz-log").textContent;
      sibuk = false; gambarDaftar(); $("mz-log").textContent = log;
      pesan(n("gagal") ? "amber" : "ok", `Selesai: ${n("ok")} terunggah, ${n("lewat")} dilewati, ${n("gagal")} gagal.`);
    } catch (e) { sibuk = false; pesan("galat", e.message); gambarPanel(); }
    if ($("mz-ulang")) $("mz-ulang").disabled = false;
  }

  api("/api/saya?cek=1").then((j) => { email = j.email; if (new URLSearchParams(location.search).has("markaz")) masuk(); }).catch(() => {});
})();
