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
    .mz-chip.ok { background: #E3F4E8; color: #1F7A3A; border-color: transparent; } .mz-chip.amber { background: #FFF1D0; color: #8A5A00; border-color: transparent; }
    .mz-ringkas { display: flex; flex-wrap: wrap; gap: 6px; }
    .mz-aksi { position: sticky; top: 0; z-index: 3; background: var(--latar); display: grid; gap: 10px; }
    .mz-aksi:not(:empty) { padding: 10px 0; border-bottom: 1px solid var(--garis); }
    .mz-baris-aksi { display: flex; gap: 14px; align-items: center; justify-content: flex-end; flex-wrap: wrap; }
    .mz-tabel .kepala-bagian { position: static; }
    .mz-bar { height: 8px; border-radius: 99px; background: var(--garis); overflow: hidden; } .mz-bar i { display: block; height: 100%; width: 0; background: var(--aksen); transition: width .3s; }
    .mz-log { font-size: 12px; max-height: 260px; overflow: auto; white-space: pre-wrap; background: var(--latar); border: 1px solid var(--garis); border-radius: 10px; padding: 10px; }
    .mz-kecil { font-size: 12.5px; color: var(--redup); }
    @media (max-width: 860px) { .mz-tabel .kepala-bagian, .mz-tabel .topik { grid-template-columns: 32px minmax(0, 1fr); } .mz-tabel .topik > :nth-child(n+3) { grid-column: 2; padding-top: 0; } }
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
      <div class="mz-alat"><label>Course di ${esc(nama)}<select id="mz-course"><option>Memuat…</option></select></label>
      <button class="mz-tombol" id="mz-periksa">Periksa</button></div><div id="mz-pesan"></div><div id="mz-aksi" class="mz-aksi"></div>
      <div id="mz-proses" hidden><div class="mz-bar"><i id="mz-bar"></i></div><p class="mz-kecil" id="mz-proses-teks"></p><div class="mz-log" id="mz-log" hidden></div></div>
      <div id="mz-daftar" class="mz-tabel"></div>`;
    $("mz-periksa").onclick = periksa;
    gambarPanel();
    muatCourse(pf);
    if (DATA && DATA.platform === pf) gambarDaftar();
  }

  async function muatCourse(pf) {
    try {
      const { course } = await api("/api/course?platform=" + pf);
      const s = $("mz-course"); if (!s) return;
      s.innerHTML = course.map((c) => `<option value="${c.id}">${esc(c.kategori ? c.kategori + " › " : "")}${esc(c.nama)} (#${c.id})</option>`).join("") || "<option value=''>Tidak ada course</option>";
      const simpan = localStorage.getItem("markaz.course." + pf);
      if (DATA && DATA.platform === pf) s.value = DATA.course; else if (simpan && course.some((c) => String(c.id) === simpan)) s.value = simpan;
    } catch (e) { pesan("galat", e.message); }
  }

  // ringkasan, tombol unggah, dan kemajuan ada di kolom tengah supaya tetap terlihat di layar sempit;
  // panel kanan hanya berisi akun.
  function gambarPanel() {
    const b = DATA ? DATA.baris : [];
    const n = dipilih().length, timpa = dipilih(true).length;
    const timpaLama = $("mz-timpa")?.checked;
    $("mz-aksi").innerHTML = DATA ? `<div class="mz-ringkas"><span class="mz-chip">${b.length} item</span>
        <span class="mz-chip ok">${b.filter(bisa).length} Summary punya PDF generator</span>
        <span class="mz-chip">${b.filter((r) => r.pdf_markaz).length} sudah ada PDF di Markaz</span>
        <span class="mz-chip amber">${b.filter((r) => r.summary && !bisa(r)).length} Summary tanpa PDF cocok</span></div>
      <div class="mz-baris-aksi"><label class="mz-kecil"><input type="checkbox" id="mz-timpa" ${timpaLama ? "checked" : ""}> Timpa PDF yang sudah ada</label>
        <button class="mz-tombol" id="mz-unggah" ${n && !sibuk ? "" : "disabled"}>Unggah ${n} item${timpa ? ` (${timpa} menimpa)` : ""}</button></div>` : "";
    panel.innerHTML = `<div><h2>Akun Markaz</h2><p class="letak">${esc(email)}</p></div>
      <p class="mz-kecil">Periksa mencocokkan setiap item Summary di Composer dengan PDF program ini berdasarkan nama. PDF yang sudah ada di Markaz tidak ditimpa, kecuali Anda memintanya.</p>
      <button class="tombol" id="mz-keluar">Keluar dari Markaz</button>`;
    $("mz-keluar").onclick = async () => { await api("/api/logout", {}); email = null; DATA = null; gambar(); };
    if ($("mz-unggah")) $("mz-unggah").onclick = unggah;
    if ($("mz-timpa")) $("mz-timpa").onchange = gambarPanel;
  }

  const bisa = (r) => r.summary && r.status === "cocok" && r.deck && r.deck.ada;
  const dipilih = (hanyaAda) => [...document.querySelectorAll("#mz-daftar input:checked")].filter((i) => !hanyaAda || i.dataset.ada === "1").map((i) => +i.dataset.id);

  function gambarDaftar() {
    let bab = null, html = "";
    for (const r of DATA.baris) {
      if (r.chapter !== bab) {
        if (bab !== null) html += "</section>";
        bab = r.chapter;
        html += `<section><div class="kepala-bagian"><h2>${esc(bab)}</h2><span>Di Markaz</span><span>PDF generator</span></div>`;
      }
      const ok = bisa(r), centang = ok && !r.pdf_markaz && !r.deck.sembunyi;
      const markaz = r.pdf_markaz ? `<span class="mz-chip ok">Ada</span>` : r.summary ? `<span class="mz-chip">Belum</span>` : `<span class="mz-kecil">${esc(r.tipe)}</span>`;
      const gen = r.deck ? `${esc(r.deck.berkas)}<small>${mb(r.deck.ukuran)}${r.deck.ada ? "" : " · berkas tidak ada"}${r.deck.sembunyi ? " · disembunyikan di situs" : ""}</small>`
        : r.summary ? `<span class="mz-chip amber">${esc(r.catatan)}</span>` : `<span class="mz-kecil">bukan Summary</span>`;
      html += `<div class="topik ${ok ? "" : "mati"}"><div><input type="checkbox" data-id="${r.id}" data-ada="${r.pdf_markaz ? 1 : 0}" ${ok ? "" : "disabled"} ${centang ? "checked" : ""} aria-label="Pilih ${esc(r.nama)}"></div>
        <div class="nama"><b>${esc(r.nomor)}. ${esc(r.nama)}</b>${r.deck && r.catatan ? `<small>${esc(r.catatan)}</small>` : ""}</div><div>${markaz}</div><div>${gen}</div></div>`;
    }
    $("mz-daftar").innerHTML = html + "</section>";
    $("mz-daftar").onchange = () => gambarPanel();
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

  async function periksa() {
    const pf = platform()[0], c = $("mz-course").value; if (!c) return;
    localStorage.setItem("markaz.course." + pf, c);
    sibuk = true; $("mz-periksa").disabled = true; $("mz-daftar").innerHTML = ""; DATA = null; gambarPanel(); pesan("", "Memeriksa item di Composer…");
    try { const { job } = await api("/api/periksa", { platform: pf, course: c, aplikasi: aplikasi() }); DATA = await tunggu(job, false); pesan(); sibuk = false; $("mz-proses").hidden = true; gambarDaftar(); }
    catch (e) { pesan("galat", e.message); sibuk = false; gambarPanel(); }
    if ($("mz-periksa")) $("mz-periksa").disabled = false;
  }

  async function unggah() {
    const ids = dipilih(), timpa = $("mz-timpa").checked, nTimpa = dipilih(true).length;
    if (nTimpa && !timpa) { pesan("amber", `${nTimpa} item terpilih sudah punya PDF di Markaz. Centang "Timpa PDF yang sudah ada" atau hapus centangnya.`); return; }
    if (!confirm(`Unggah PDF ke ${ids.length} item di "${DATA.judul}"?` + (nTimpa ? `\n${nTimpa} PDF lama akan diganti.` : ""))) return;
    sibuk = true; $("mz-periksa").disabled = true; $("mz-unggah").disabled = true; pesan();
    try {
      const { job } = await api("/api/unggah", { platform: DATA.platform, course: DATA.course, items: ids, timpa, aplikasi: aplikasi() });
      const h = await tunggu(job, true), n = (s) => h.hasil.filter((x) => x.status === s).length;
      for (const x of h.hasil) { const r = DATA.baris.find((b) => b.id === x.id); if (r && x.pdf_markaz) r.pdf_markaz = x.pdf_markaz; }
      const log = $("mz-log").textContent;
      sibuk = false; gambarDaftar(); $("mz-log").textContent = log;
      pesan(n("gagal") ? "amber" : "ok", `Selesai: ${n("ok")} terunggah, ${n("lewat")} dilewati, ${n("gagal")} gagal.`);
    } catch (e) { sibuk = false; pesan("galat", e.message); gambarPanel(); }
    $("mz-periksa").disabled = false;
  }

  api("/api/saya?cek=1").then((j) => { email = j.email; if (new URLSearchParams(location.search).has("markaz")) masuk(); }).catch(() => {});
})();
