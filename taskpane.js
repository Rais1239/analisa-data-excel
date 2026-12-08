/* global Office, Excel */

Office.onReady(() => {
  document.getElementById("btnAnalisa").onclick = () => run(analisa);
  document.getElementById("btnRingkasan").onclick = () => run(ringkasanSheet);
  document.getElementById("btnTrim").onclick = () => run(rapikan);
  document.getElementById("btnSortAsc").onclick = () => run(() => urutkan(true));
  document.getElementById("btnSortDesc").onclick = () => run(() => urutkan(false));
});

function setStatus(msg, isErr) {
  const el = document.getElementById("status");
  el.textContent = msg;
  el.className = isErr ? "err" : "";
}

async function run(fn) {
  try {
    setStatus("Memproses...");
    await fn();
    setStatus("Selesai.");
  } catch (e) {
    setStatus("Gagal: " + e.message, true);
  }
}

async function ambilPilihan(context) {
  const r = context.workbook.getSelectedRange();
  r.load(["values", "rowCount", "columnCount"]);
  await context.sync();
  if (r.rowCount < 2) throw new Error("Blok minimal 2 baris (judul + data).");
  return r;
}

function hitungStatistik(values) {
  const judul = values[0];
  const isi = values.slice(1);
  return judul.map((nama, c) => {
    const kolom = isi.map((row) => row[c]);
    const terisi = kolom.filter((v) => v !== "" && v !== null);
    const angka = terisi.filter((v) => typeof v === "number");
    const jumlah = angka.reduce((a, b) => a + b, 0);
    const min = angka.reduce((a, b) => (b < a ? b : a), Infinity);
    const max = angka.reduce((a, b) => (b > a ? b : a), -Infinity);
    return {
      kolom: String(nama || "(tanpa judul)"),
      terisi: terisi.length,
      kosong: kolom.length - terisi.length,
      angka: angka.length,
      jumlah: angka.length ? jumlah : "-",
      rata: angka.length ? jumlah / angka.length : "-",
      min: angka.length ? min : "-",
      max: angka.length ? max : "-",
      unik: new Set(terisi.map(String)).size,
    };
  });
}

function formatAngka(v) {
  if (typeof v !== "number") return v;
  return Number.isInteger(v) ? v.toLocaleString("id-ID") : v.toLocaleString("id-ID", { maximumFractionDigits: 2 });
}

async function analisa() {
  await Excel.run(async (context) => {
    const r = await ambilPilihan(context);
    const stat = hitungStatistik(r.values);
    const kepala = ["Kolom", "Terisi", "Kosong", "Angka", "Jumlah", "Rata-rata", "Min", "Maks", "Unik"];
    const baris = stat
      .map(
        (s) =>
          `<tr><td>${escapeHtml(s.kolom)}</td><td>${s.terisi}</td><td>${s.kosong}</td><td>${s.angka}</td>` +
          `<td>${formatAngka(s.jumlah)}</td><td>${formatAngka(s.rata)}</td><td>${formatAngka(s.min)}</td>` +
          `<td>${formatAngka(s.max)}</td><td>${s.unik}</td></tr>`
      )
      .join("");
    document.getElementById("hasil").innerHTML =
      `<table><tr>${kepala.map((k) => `<th>${k}</th>`).join("")}</tr>${baris}</table>`;
  });
}

async function ringkasanSheet() {
  await Excel.run(async (context) => {
    const r = await ambilPilihan(context);
    const stat = hitungStatistik(r.values);
    const nama = "Ringkasan " + new Date().toLocaleTimeString("id-ID").replace(/[:.]/g, "-");
    const sheet = context.workbook.worksheets.add(nama);
    const kepala = [["Kolom", "Terisi", "Kosong", "Angka", "Jumlah", "Rata-rata", "Min", "Maks", "Unik"]];
    const isi = stat.map((s) => [s.kolom, s.terisi, s.kosong, s.angka, s.jumlah, s.rata, s.min, s.max, s.unik]);
    const semua = kepala.concat(isi);
    const area = sheet.getRangeByIndexes(0, 0, semua.length, 9);
    area.values = semua;
    sheet.getRangeByIndexes(0, 0, 1, 9).format.font.bold = true;
    sheet.getRangeByIndexes(0, 0, 1, 9).format.fill.color = "#E8F3EC";
    area.format.autofitColumns();
    sheet.activate();
    await context.sync();
  });
}

async function rapikan() {
  await Excel.run(async (context) => {
    const r = await ambilPilihan(context);
    const body = r.getOffsetRange(1, 0).getResizedRange(-1, 0);
    body.load(["values", "rowCount", "columnCount"]);
    await context.sync();

    // Rapikan spasi berlebih pada teks
    const bersih = body.values.map((row) => row.map((v) => (typeof v === "string" ? v.trim().replace(/\s+/g, " ") : v)));
    body.values = bersih;

    // Tandai baris duplikat (tidak menghapus apa pun)
    const lihat = new Set();
    const hitung = body.rowCount;
    for (let i = 0; i < hitung; i++) {
      const kunci = JSON.stringify(bersih[i]);
      const baris = body.getRow(i);
      if (lihat.has(kunci)) {
        baris.format.fill.color = "#FFF2CC";
      } else {
        lihat.add(kunci);
      }
    }
    await context.sync();
  });
}

async function urutkan(naik) {
  await Excel.run(async (context) => {
    const r = await ambilPilihan(context);
    const kolom = parseInt(document.getElementById("kolomSort").value, 10);
    if (!kolom || kolom < 1 || kolom > r.columnCount) {
      throw new Error("Nomor kolom harus antara 1 dan " + r.columnCount + ".");
    }
    r.sort.apply([{ key: kolom - 1, ascending: naik }], false, true);
    await context.sync();
  });
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
