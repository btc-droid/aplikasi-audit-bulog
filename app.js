"use strict";
/* Aplikasi Audit Bulog — berjalan penuh di browser.
   File Excel dibaca lokal, data disimpan di IndexedDB browser ini,
   tidak ada data yang dikirim ke server mana pun. */

/* ---------- Pembaca .xlsx tanpa pustaka luar ---------- */
function decodeEntities(s) {
  return s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'").replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&amp;/g, "&");
}
async function unzipEntries(buffer) {
  const bytes = new Uint8Array(buffer);
  const dv = new DataView(buffer);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= 0 && i > bytes.length - 70000; i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error("File bukan .xlsx yang valid.");
  const count = dv.getUint16(eocd + 10, true);
  let off = dv.getUint32(eocd + 16, true);
  const entries = {};
  for (let n = 0; n < count; n++) {
    if (dv.getUint32(off, true) !== 0x02014b50) break;
    const method = dv.getUint16(off + 10, true);
    const compSize = dv.getUint32(off + 20, true);
    const nameLen = dv.getUint16(off + 28, true);
    const extraLen = dv.getUint16(off + 30, true);
    const commentLen = dv.getUint16(off + 32, true);
    const localOff = dv.getUint32(off + 42, true);
    const name = new TextDecoder().decode(bytes.subarray(off + 46, off + 46 + nameLen));
    const lNameLen = dv.getUint16(localOff + 26, true);
    const lExtraLen = dv.getUint16(localOff + 28, true);
    const dataStart = localOff + 30 + lNameLen + lExtraLen;
    entries[name] = { method, data: bytes.subarray(dataStart, dataStart + compSize) };
    off += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}
async function entryText(entry) {
  if (!entry) return "";
  let raw;
  if (entry.method === 0) raw = entry.data;
  else if (entry.method === 8) {
    if (typeof DecompressionStream === "undefined" || !Blob.prototype.stream) {
      throw new Error("Browser ini belum mendukung pembaca Excel. Di iPhone, perbarui iOS ke 16.4 atau lebih baru, atau impor dari komputer.");
    }
    const stream = new Blob([entry.data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    raw = new Uint8Array(await new Response(stream).arrayBuffer());
  } else throw new Error("Metode kompresi Excel tidak didukung.");
  return new TextDecoder().decode(raw);
}
function parseSharedStrings(xml) {
  const out = [];
  if (!xml) return out;
  const siRe = /<si>([\s\S]*?)<\/si>/g;
  let m;
  while ((m = siRe.exec(xml))) {
    const parts = [];
    const tRe = /<t[^>]*>([\s\S]*?)<\/t>/g;
    let t;
    while ((t = tRe.exec(m[1]))) parts.push(decodeEntities(t[1]));
    out.push(parts.join(""));
  }
  return out;
}
function colIndex(ref) {
  const letters = ref.replace(/[0-9]/g, "");
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}
function parseSheet(xml, shared) {
  const rows = [];
  const rowRe = /<row[^>]*>([\s\S]*?)<\/row>/g;
  let rm;
  while ((rm = rowRe.exec(xml))) {
    const cells = [];
    const cellRe = /<c\s+([^>]*)\/>|<c\s+([^>]*)>([\s\S]*?)<\/c>/g;
    let cm;
    while ((cm = cellRe.exec(rm[1]))) {
      const attrs = cm[1] || cm[2] || "";
      const inner = cm[3] || "";
      const ref = (attrs.match(/r="([A-Z]+\d+)"/) || [])[1];
      if (!ref) continue;
      const idx = colIndex(ref);
      const type = (attrs.match(/t="([^"]+)"/) || [])[1] || "n";
      let value = null;
      if (type === "inlineStr") {
        const parts = [];
        const tRe = /<t[^>]*>([\s\S]*?)<\/t>/g;
        let t;
        while ((t = tRe.exec(inner))) parts.push(decodeEntities(t[1]));
        value = parts.join("");
      } else {
        const vm = inner.match(/<v>([\s\S]*?)<\/v>/);
        if (vm) {
          if (type === "s") value = shared[parseInt(vm[1], 10)] ?? null;
          else if (type === "str" || type === "e") value = decodeEntities(vm[1]);
          else if (type === "b") value = vm[1] === "1";
          else { const num = Number(vm[1]); value = Number.isFinite(num) ? num : vm[1]; }
        }
      }
      cells[idx] = value;
    }
    rows.push(cells);
  }
  return rows;
}
async function readXlsx(buffer) {
  const entries = await unzipEntries(buffer);
  const shared = parseSharedStrings(await entryText(entries["xl/sharedStrings.xml"]));
  const sheetName = Object.keys(entries).find(k => /^xl\/worksheets\/sheet\d+\.xml$/.test(k));
  if (!sheetName) throw new Error("Sheet data tidak ditemukan di file Excel.");
  return parseSheet(await entryText(entries[sheetName]), shared);
}

/* ---------- Normalisasi baris ---------- */
const DATE_COLS = /tanggal|date/i;
function excelSerialToISO(v) {
  const ms = Math.round((v - 25569) * 86400 * 1000);
  const d = new Date(ms);
  if (isNaN(d)) return null;
  return d.toISOString().slice(0, 19).replace("T", " ");
}
function rowsToObjects(rows) {
  if (!rows.length) return { headers: [], records: [] };
  const headers = rows[0].map(h => (h == null ? "" : String(h).trim()));
  const records = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const first = r[0] == null ? "" : String(r[0]).trim();
    if (!first || first === "Total" || first.startsWith("Filter diterapkan")) continue;
    const obj = {};
    headers.forEach((h, j) => {
      let v = r[j] === undefined ? null : r[j];
      if (typeof v === "string") { v = v.trim(); if (v === "") v = null; }
      if (typeof v === "number" && DATE_COLS.test(h) && v > 20000 && v < 80000) v = excelSerialToISO(v);
      obj[h] = v;
    });
    records.push(obj);
  }
  return { headers, records };
}
function detectType(headers) {
  const h = headers.join("|").toLowerCase();
  if (h.includes("kuantum kirim") && h.includes("no so")) return "penjualan";
  if (h.includes("nomor po") && h.includes("kuantum po")) return "pengadaan";
  return null;
}
function rowKey(type, r) {
  const s = type + "|" + Object.values(r).map(v => v == null ? "" : String(v)).join("|");
  let hash = 5381;
  for (let i = 0; i < s.length; i++) hash = ((hash << 5) + hash + s.charCodeAt(i)) >>> 0;
  return type + "-" + hash.toString(36) + "-" + s.length;
}

/* ---------- Penanda anomali ---------- */
const FLAG_LABELS = {
  negatif: "Kuantum negatif / retur",
  harga: "Harga menyimpang",
  tanggal: "Tanggal tidak urut",
  stokLama: "Stok tahun lama",
  ganda: "Dokumen ganda",
  kosong: "Dokumen kosong",
  poKurang: "Penerimaan kurang dari PO",
  nominal: "Nominal ≠ kuantum × harga",
};
function modeInfo(records, groupFn, valueFn) {
  const groups = new Map();
  for (const r of records) {
    const g = groupFn(r);
    if (!groups.has(g)) groups.set(g, new Map());
    const m = groups.get(g);
    const v = valueFn(r);
    m.set(v, (m.get(v) || 0) + 1);
  }
  const info = new Map();
  for (const [g, m] of groups) {
    let mode = null, best = 0, total = 0;
    for (const [v, c] of m) { total += c; if (c > best) { best = c; mode = v; } }
    info.set(g, { mode, share: total ? best / total : 0 });
  }
  return info;
}
function flagSales(records) {
  const price = modeInfo(records, r => (r["Jenis Penjualan"] || "") + "|" + (r["Produk"] || ""), r => r["Harga per Koli (Rp)"]);
  const dup = new Map();
  for (const r of records) {
    if (!r["Nomor IN / OUT"]) continue;
    const k = r["Nomor IN / OUT"] + "|" + (r["Produk"] || "");
    dup.set(k, (dup.get(k) || 0) + 1);
  }
  return records.map(r => {
    const flags = [];
    if ((r["Kuantum Kirim"] || 0) < 0) flags.push("negatif");
    const p = price.get((r["Jenis Penjualan"] || "") + "|" + (r["Produk"] || ""));
    if (p && p.share >= 0.9 && r["Harga per Koli (Rp)"] !== p.mode) flags.push("harga");
    if (r["Tanggal Pengiriman"] && r["Tanggal Konfirmasi"] && r["Tanggal Pengiriman"] < r["Tanggal Konfirmasi"]) flags.push("tanggal");
    const stockYear = parseInt(r["Tahun Stock"], 10);
    const shipYear = r["Tanggal Pengiriman"] ? parseInt(String(r["Tanggal Pengiriman"]).slice(0, 4), 10) : NaN;
    if (stockYear && shipYear && stockYear < shipYear - 1) flags.push("stokLama");
    if (r["Nomor IN / OUT"] && dup.get(r["Nomor IN / OUT"] + "|" + (r["Produk"] || "")) > 1) flags.push("ganda");
    if (!r["No SO"] || !r["Nomor IN / OUT"]) flags.push("kosong");
    return { ...r, _flags: flags, _jurnalKosong: !r["No Jurnal"], _key: rowKey("penjualan", r) };
  });
}
function flagProcurement(records) {
  const price = modeInfo(records, r => (r["Komoditi"] || "") + "|" + (r["Spesifikasi"] || ""), r => r["Harga Include ppn"]);
  const dup = new Map();
  const poRows = new Map();
  for (const r of records) {
    if (r["Nomor IN / OUT"]) {
      const k = r["Nomor IN / OUT"] + "|" + (r["Produk"] || "");
      dup.set(k, (dup.get(k) || 0) + 1);
    }
    if (r["Nomor PO"]) {
      if (!poRows.has(r["Nomor PO"])) poRows.set(r["Nomor PO"], []);
      poRows.get(r["Nomor PO"]).push(r);
    }
  }
  const poKurang = new Set();
  for (const rows of poRows.values()) {
    const total = rows.reduce((a, r) => a + (r["IN/Out"] || 0), 0);
    const target = Math.max(...rows.map(r => r["Kuantum PO (Kg)"] || 0));
    if (total < target - 0.01) rows.forEach(r => poKurang.add(r));
  }
  return records.map(r => {
    const flags = [];
    if ((r["IN/Out"] || 0) < 0) flags.push("negatif");
    const p = price.get((r["Komoditi"] || "") + "|" + (r["Spesifikasi"] || ""));
    if (p && p.share >= 0.9 && r["Harga Include ppn"] !== p.mode) flags.push("harga");
    if (r["Tanggal Penerimaan"] && r["Tanggal PO"] && r["Tanggal Penerimaan"] < r["Tanggal PO"]) flags.push("tanggal");
    if (r["Nomor IN / OUT"] && dup.get(r["Nomor IN / OUT"] + "|" + (r["Produk"] || "")) > 1) flags.push("ganda");
    if (!r["Nomor PO"] || !r["Nomor IN / OUT"]) flags.push("kosong");
    if (poKurang.has(r)) flags.push("poKurang");
    const expected = (r["IN/Out"] || 0) * (r["Harga Include ppn"] || 0);
    if (Math.abs((r["Nominal Realisasi Incl ppn"] || 0) - expected) > 1) flags.push("nominal");
    return { ...r, _flags: flags, _jurnalKosong: !r["No Jurnal"], _key: rowKey("pengadaan", r) };
  });
}

/* ---------- Penyimpanan lokal (IndexedDB) ---------- */
const DB_NAME = "audit-bulog";
let dbPromise = null;
let dbUnavailable = false;
function openDB() {
  if (dbUnavailable) return Promise.reject(new Error("IndexedDB tidak tersedia"));
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve, reject) => {
    let settled = false;
    const fail = err => {
      if (settled) return;
      settled = true;
      dbUnavailable = true;
      dbPromise = null;
      reject(err || new Error("IndexedDB tidak tersedia"));
    };
    const timer = setTimeout(() => fail(new Error("IndexedDB terlalu lama merespons")), 2500);
    let req;
    try { req = indexedDB.open(DB_NAME, 1); } catch (err) { clearTimeout(timer); fail(err); return; }
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains("kv")) db.createObjectStore("kv");
    };
    req.onsuccess = () => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      resolve(req.result);
    };
    req.onerror = () => { clearTimeout(timer); fail(req.error); };
    req.onblocked = () => { clearTimeout(timer); fail(new Error("IndexedDB terblokir")); };
  });
  return dbPromise;
}
function localGet(key) {
  try {
    const raw = localStorage.getItem(DB_NAME + ":" + key);
    return raw == null ? undefined : JSON.parse(raw);
  } catch (e) { return undefined; }
}
function localSet(key, value) {
  localStorage.setItem(DB_NAME + ":" + key, JSON.stringify(value));
}
async function kvGet(key) {
  try {
    const db = await openDB();
    return await new Promise((resolve, reject) => {
      const req = db.transaction("kv").objectStore("kv").get(key);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  } catch (e) {
    return localGet(key);
  }
}
async function kvSet(key, value) {
  try {
    const db = await openDB();
    await new Promise((resolve, reject) => {
      const tx = db.transaction("kv", "readwrite");
      tx.objectStore("kv").put(value, key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error || new Error("Penyimpanan dibatalkan"));
    });
    return true;
  } catch (e) {
    localSet(key, value);
    return false;
  }
}
async function kvClear() {
  try {
    const db = await openDB();
    await new Promise((resolve, reject) => {
      const tx = db.transaction("kv", "readwrite");
      tx.objectStore("kv").clear();
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error || new Error("Penyimpanan dibatalkan"));
    });
  } catch (e) { /* lanjut bersihkan cadangan lokal */ }
  try {
    ["penjualan", "pengadaan", "reviews", "kertas"].forEach(key => localStorage.removeItem(DB_NAME + ":" + key));
  } catch (e) { /* abaikan */ }
}

/* ---------- Util tampilan ---------- */
const fmtNum = v => v == null || v === "" ? "—" : Number(v).toLocaleString("id-ID", { maximumFractionDigits: 2 });
const fmtRp = v => v == null || v === "" ? "—" : "Rp" + Number(v).toLocaleString("id-ID", { maximumFractionDigits: 0 });
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const fmtDate = v => v ? String(v).slice(0, 16) : "—";
const monthOf = v => v ? String(v).slice(0, 7) : "";
const MONTH_NAMES = ["Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"];
const monthLabel = m => { const [y, mo] = m.split("-"); return MONTH_NAMES[parseInt(mo, 10) - 1] + " " + y; };

if (typeof module !== "undefined" && module.exports) {
  module.exports = { readXlsx, rowsToObjects, detectType, flagSales, flagProcurement, FLAG_LABELS };
}
if (typeof document !== "undefined") initApp();

function initApp() {
const state = {
  penjualan: [], pengadaan: [], reviews: {}, kertas: [],
  filters: {
    penjualan: { q: "", gudang: "", jenis: "", bulan: "", status: "", flag: "", page: 1 },
    pengadaan: { q: "", lokasi: "", komoditi: "", bulan: "", status: "", flag: "", page: 1 },
  },
  detail: null,
};
const PAGE_SIZE = 50;
const $ = id => document.getElementById(id);

function notice(msg, isError) {
  const el = $("notice");
  el.textContent = msg;
  el.className = "notice" + (isError ? " error" : "");
  el.hidden = false;
  clearTimeout(notice._t);
  notice._t = setTimeout(() => { el.hidden = true; }, 8000);
}

/* ---------- Tab ---------- */
document.querySelectorAll(".tab").forEach(btn => {
  btn.addEventListener("click", () => switchTab(btn.dataset.tab));
});
function switchTab(name) {
  document.querySelectorAll(".tab").forEach(b => b.classList.toggle("active", b.dataset.tab === name));
  document.querySelectorAll(".panel").forEach(p => p.classList.toggle("active", p.id === "tab-" + name));
}

/* ---------- Impor ---------- */
document.querySelectorAll(".fileInput").forEach(input => {
  input.addEventListener("change", async e => {
    const files = [...e.target.files];
    e.target.value = "";
    for (const file of files) {
      try {
        const rows = await readXlsx(await file.arrayBuffer());
        const { headers, records } = rowsToObjects(rows);
        const type = detectType(headers);
        if (!type) { notice(`File ${file.name} tidak dikenali. Pastikan file ekspor penjualan atau pengadaan dari sistem.`, true); continue; }
        if (type === "penjualan") state.penjualan = flagSales(records);
        else state.pengadaan = flagProcurement(records);
        renderAll();
        const data = type === "penjualan" ? state.penjualan : state.pengadaan;
        const flagged = data.filter(r => r._flags.length).length;
        notice(`${file.name} terimpor: ${fmtNum(data.length)} baris ${type}, ${fmtNum(flagged)} baris berpenanda.`);
        kvSet(type, data).catch(() => notice("Data tampil, tetapi browser tidak mengizinkan penyimpanan lokal. Jangan tutup halaman sebelum selesai.", true));
      } catch (err) {
        notice(`Gagal membaca ${file.name}: ${err.message}`, true);
      }
    }
    renderAll();
  });
});
$("clearBtn").addEventListener("click", async () => {
  if (!confirm("Hapus semua data impor, review, dan kertas kerja dari browser ini?")) return;
  state.penjualan = []; state.pengadaan = []; state.reviews = {}; state.kertas = [];
  renderAll();
  await kvClear();
  notice("Semua data lokal sudah dihapus.");
});

/* ---------- Ringkasan ---------- */
function flagCounts(data) {
  const counts = {};
  for (const r of data) for (const f of r._flags) counts[f] = (counts[f] || 0) + 1;
  return counts;
}
function flagListHTML(type, data) {
  if (!data.length) return '<p class="hint">Belum ada data. Impor file ' + type + ' dulu.</p>';
  const counts = flagCounts(data);
  const jurnal = data.filter(r => r._jurnalKosong).length;
  let html = "";
  for (const [key, label] of Object.entries(FLAG_LABELS)) {
    const c = counts[key] || 0;
    html += `<button type="button" class="flagrow ${c ? "" : "zero"}" data-goto="${type}" data-flag="${key}" ${c ? "" : "disabled"}>
      <span>${label}</span><b>${fmtNum(c)}</b></button>`;
  }
  html += `<button type="button" class="flagrow ${jurnal ? "" : "zero"}" data-goto="${type}" data-flag="jurnal" ${jurnal ? "" : "disabled"}>
    <span>Nomor jurnal belum terisi (terpisah)</span><b>${fmtNum(jurnal)}</b></button>`;
  return html;
}
function groupSummary(data, keyFn, valFn, valLabel) {
  if (!data.length) return '<p class="hint">Belum ada data.</p>';
  const map = new Map();
  for (const r of data) {
    const k = keyFn(r) || "—";
    if (!map.has(k)) map.set(k, { n: 0, flagged: 0, total: 0 });
    const g = map.get(k);
    g.n++; if (r._flags.length) g.flagged++; g.total += valFn(r) || 0;
  }
  const rows = [...map.entries()].sort((a, b) => b[1].n - a[1].n)
    .map(([k, g]) => `<tr><td>${esc(k)}</td><td class="n">${fmtNum(g.n)}</td><td class="n">${fmtNum(g.flagged)}</td><td class="n">${fmtNum(g.total)}</td></tr>`).join("");
  return `<table class="mini"><thead><tr><th>Kelompok</th><th class="n">Baris</th><th class="n">Berpenanda</th><th class="n">${valLabel}</th></tr></thead><tbody>${rows}</tbody></table>`;
}
function renderSummary() {
  const has = state.penjualan.length || state.pengadaan.length;
  $("emptyState").hidden = !!has;
  $("summaryContent").hidden = !has;
  const sf = state.penjualan.filter(r => r._flags.length).length;
  const pf = state.pengadaan.filter(r => r._flags.length).length;
  $("badgePenjualan").textContent = sf || "";
  $("badgePengadaan").textContent = pf || "";
  const follow = Object.values(state.reviews).filter(r => r.status === "Perlu tindak lanjut").length;
  $("summaryCards").innerHTML = `
    <div class="card"><div class="num">${fmtNum(state.penjualan.length)}</div><div class="lbl">Baris penjualan</div></div>
    <div class="card ${sf ? "alert" : ""}"><div class="num">${fmtNum(sf)}</div><div class="lbl">Penjualan berpenanda</div></div>
    <div class="card"><div class="num">${fmtNum(state.pengadaan.length)}</div><div class="lbl">Baris pengadaan</div></div>
    <div class="card ${pf ? "alert" : ""}"><div class="num">${fmtNum(pf)}</div><div class="lbl">Pengadaan berpenanda</div></div>
    <div class="card"><div class="num">${fmtNum(follow)}</div><div class="lbl">Review perlu tindak lanjut</div></div>`;
  $("flagSales").innerHTML = flagListHTML("penjualan", state.penjualan);
  $("flagProc").innerHTML = flagListHTML("pengadaan", state.pengadaan);
  $("perGudang").innerHTML = groupSummary(state.penjualan, r => r["Gudang"], r => r["Kuantum Kirim"], "Kuantum kirim");
  $("perKomoditi").innerHTML = groupSummary(state.pengadaan, r => r["Komoditi"], r => r["Nominal Realisasi Incl ppn"], "Nominal realisasi (Rp)");
  document.querySelectorAll("[data-goto]").forEach(btn => {
    btn.addEventListener("click", () => {
      const type = btn.dataset.goto;
      state.filters[type].flag = btn.dataset.flag;
      state.filters[type].status = "";
      state.filters[type].page = 1;
      switchTab(type);
      renderTable(type);
    });
  });
}

/* ---------- Tabel penjualan & pengadaan ---------- */
const COLS = {
  penjualan: [
    ["Tanggal Kirim", r => fmtDate(r["Tanggal Pengiriman"])],
    ["Gudang", r => esc(r["Gudang"] || "—")],
    ["Pembeli", r => esc(r["Nama Pembeli"] || "—")],
    ["Jenis", r => esc(r["Jenis Penjualan"] || "—")],
    ["No SO", r => esc(r["No SO"] || "—")],
    ["Nomor OUT", r => esc(r["Nomor IN / OUT"] || "—")],
    ["Produk", r => esc(r["Produk"] || "—")],
    ["Harga/Koli", r => fmtRp(r["Harga per Koli (Rp)"]), "num"],
    ["Kuantum", r => fmtNum(r["Kuantum Kirim"]), "num", r => (r["Kuantum Kirim"] || 0) < 0 ? "neg" : ""],
  ],
  pengadaan: [
    ["Tanggal Terima", r => fmtDate(r["Tanggal Penerimaan"])],
    ["Lokasi", r => esc(r["Lokasi Persediaan"] || "—")],
    ["Pemasok", r => esc((r["Nama Pemasok"] || "—").trim())],
    ["Komoditi", r => esc([r["Komoditi"], r["Spesifikasi"]].filter(Boolean).join(" ") || "—")],
    ["Nomor PO", r => esc(r["Nomor PO"] || "—")],
    ["Nomor IN", r => esc(r["Nomor IN / OUT"] || "—")],
    ["Kuantum PO", r => fmtNum(r["Kuantum PO (Kg)"]), "num"],
    ["Diterima", r => fmtNum(r["IN/Out"]), "num", r => (r["IN/Out"] || 0) < 0 ? "neg" : ""],
    ["Harga", r => fmtRp(r["Harga Include ppn"]), "num"],
    ["Nominal", r => fmtRp(r["Nominal Realisasi Incl ppn"]), "num"],
  ],
};
function uniqueSorted(data, fn) {
  return [...new Set(data.map(fn).filter(Boolean))].sort();
}
function filterDefs(type) {
  if (type === "penjualan") return [
    ["gudang", "Gudang", uniqueSorted(state.penjualan, r => r["Gudang"])],
    ["jenis", "Jenis Penjualan", uniqueSorted(state.penjualan, r => r["Jenis Penjualan"])],
    ["bulan", "Bulan Kirim", uniqueSorted(state.penjualan, r => monthOf(r["Tanggal Pengiriman"])), monthLabel],
  ];
  return [
    ["lokasi", "Lokasi Persediaan", uniqueSorted(state.pengadaan, r => r["Lokasi Persediaan"])],
    ["komoditi", "Komoditi", uniqueSorted(state.pengadaan, r => r["Komoditi"])],
    ["bulan", "Bulan Terima", uniqueSorted(state.pengadaan, r => monthOf(r["Tanggal Penerimaan"])), monthLabel],
  ];
}
function applyFilters(type) {
  const f = state.filters[type];
  let data = type === "penjualan" ? state.penjualan : state.pengadaan;
  if (type === "penjualan") {
    if (f.gudang) data = data.filter(r => r["Gudang"] === f.gudang);
    if (f.jenis) data = data.filter(r => r["Jenis Penjualan"] === f.jenis);
    if (f.bulan) data = data.filter(r => monthOf(r["Tanggal Pengiriman"]) === f.bulan);
  } else {
    if (f.lokasi) data = data.filter(r => r["Lokasi Persediaan"] === f.lokasi);
    if (f.komoditi) data = data.filter(r => r["Komoditi"] === f.komoditi);
    if (f.bulan) data = data.filter(r => monthOf(r["Tanggal Penerimaan"]) === f.bulan);
  }
  if (f.flag === "jurnal") data = data.filter(r => r._jurnalKosong);
  else if (f.flag) data = data.filter(r => r._flags.includes(f.flag));
  if (f.status === "berpenanda") data = data.filter(r => r._flags.length);
  else if (f.status === "bersih") data = data.filter(r => !r._flags.length);
  else if (f.status === "tindak") data = data.filter(r => state.reviews[r._key]?.status === "Perlu tindak lanjut");
  else if (f.status === "sesuai") data = data.filter(r => state.reviews[r._key]?.status === "Sesuai");
  else if (f.status === "belum") data = data.filter(r => !state.reviews[r._key]?.status);
  if (f.q) {
    const q = f.q.toLowerCase();
    data = data.filter(r => Object.values(r).some(v => v != null && String(v).toLowerCase().includes(q)));
  }
  return data;
}
function tagsHTML(r) {
  let html = r._flags.map(f => `<span class="tag flag">${FLAG_LABELS[f]}</span>`).join("");
  if (r._jurnalKosong) html += '<span class="tag jurnal">Jurnal kosong</span>';
  const rev = state.reviews[r._key];
  if (rev?.status === "Sesuai") html += '<span class="tag ok">Sesuai</span>';
  if (rev?.status === "Perlu tindak lanjut") html += '<span class="tag follow">Perlu tindak lanjut</span>';
  return html || '<span class="tag ok">Bersih</span>';
}
function renderTable(type) {
  const cap = type === "penjualan" ? "Penjualan" : "Pengadaan";
  const f = state.filters[type];
  const data = state[type];
  const filtered = applyFilters(type);
  const pages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  if (f.page > pages) f.page = pages;
  const pageRows = filtered.slice((f.page - 1) * PAGE_SIZE, f.page * PAGE_SIZE);

  let fh = `<label>Cari<input type="search" data-f="q" value="${esc(f.q)}" placeholder="Nama, nomor dokumen, produk…"></label>`;
  for (const [key, label, options, labelFn] of filterDefs(type)) {
    fh += `<label>${label}<select data-f="${key}"><option value="">Semua</option>` +
      options.map(o => `<option value="${esc(o)}" ${f[key] === o ? "selected" : ""}>${esc(labelFn ? labelFn(o) : o)}</option>`).join("") +
      `</select></label>`;
  }
  fh += `<label>Penanda<select data-f="flag"><option value="">Semua</option>` +
    Object.entries(FLAG_LABELS).map(([k, v]) => `<option value="${k}" ${f.flag === k ? "selected" : ""}>${v}</option>`).join("") +
    `<option value="jurnal" ${f.flag === "jurnal" ? "selected" : ""}>Nomor jurnal belum terisi</option></select></label>`;
  fh += `<label>Status<select data-f="status">
    <option value="">Semua</option>
    <option value="berpenanda" ${f.status === "berpenanda" ? "selected" : ""}>Berpenanda</option>
    <option value="bersih" ${f.status === "bersih" ? "selected" : ""}>Tidak berpenanda</option>
    <option value="belum" ${f.status === "belum" ? "selected" : ""}>Belum direview</option>
    <option value="sesuai" ${f.status === "sesuai" ? "selected" : ""}>Review: Sesuai</option>
    <option value="tindak" ${f.status === "tindak" ? "selected" : ""}>Review: Perlu tindak lanjut</option>
    </select></label>`;
  fh += `<span class="count">${fmtNum(filtered.length)} dari ${fmtNum(data.length)} baris</span>`;
  $("filters" + cap).innerHTML = fh;
  $("filters" + cap).querySelectorAll("[data-f]").forEach(el => {
    el.addEventListener(el.tagName === "INPUT" ? "input" : "change", () => {
      f[el.dataset.f] = el.value;
      f.page = 1;
      renderTable(type);
      const search = $("filters" + cap).querySelector('[data-f="q"]');
      if (el.dataset.f === "q" && search) { search.focus(); search.setSelectionRange(search.value.length, search.value.length); }
    });
  });

  const cols = COLS[type];
  let html = "<thead><tr>" + cols.map(c => `<th class="${c[2] || ""}">${c[0]}</th>`).join("") + "<th>Penanda &amp; Review</th></tr></thead><tbody>";
  if (!data.length) html += `<tr><td colspan="${cols.length + 1}" style="text-align:center;padding:32px;color:var(--muted)">Belum ada data ${type}. Impor file Excel dulu.</td></tr>`;
  else if (!pageRows.length) html += `<tr><td colspan="${cols.length + 1}" style="text-align:center;padding:32px;color:var(--muted)">Tidak ada baris yang cocok dengan saringan.</td></tr>`;
  for (const r of pageRows) {
    html += `<tr data-key="${r._key}">` + cols.map(c => `<td class="${c[2] || ""} ${c[3] ? c[3](r) : ""}">${c[1](r)}</td>`).join("") +
      `<td>${tagsHTML(r)}</td></tr>`;
  }
  html += "</tbody>";
  $("table" + cap).innerHTML = html;
  $("table" + cap).querySelectorAll("tbody tr[data-key]").forEach(tr => {
    tr.addEventListener("click", () => openDetail(type, tr.dataset.key));
  });

  $("pager" + cap).innerHTML = `
    <button class="btn" data-pg="prev" ${f.page <= 1 ? "disabled" : ""}>← Sebelumnya</button>
    <span>Halaman ${fmtNum(f.page)} dari ${fmtNum(pages)}</span>
    <button class="btn" data-pg="next" ${f.page >= pages ? "disabled" : ""}>Berikutnya →</button>`;
  $("pager" + cap).querySelectorAll("[data-pg]").forEach(btn => {
    btn.addEventListener("click", () => {
      f.page += btn.dataset.pg === "next" ? 1 : -1;
      renderTable(type);
    });
  });
}

/* ---------- Rincian & review ---------- */
function openDetail(type, key) {
  const r = state[type].find(x => x._key === key);
  if (!r) return;
  state.detail = { type, key };
  $("detailTitle").textContent = "Rincian " + (type === "penjualan" ? "Penjualan" : "Pengadaan");
  $("detailFlags").innerHTML = tagsHTML(r);
  $("detailFields").innerHTML = Object.entries(r)
    .filter(([k]) => !k.startsWith("_"))
    .map(([k, v]) => `<dt>${esc(k)}</dt><dd>${esc(v == null ? "—" : typeof v === "number" ? fmtNum(v) : v)}</dd>`).join("");
  const rev = state.reviews[key] || {};
  $("reviewStatus").value = rev.status || "";
  $("reviewNote").value = rev.note || "";
  $("reviewSaved").textContent = "";
  $("detailOverlay").hidden = false;
}
$("detailClose").addEventListener("click", () => { $("detailOverlay").hidden = true; });
$("detailOverlay").addEventListener("click", e => { if (e.target === $("detailOverlay")) $("detailOverlay").hidden = true; });
$("reviewSave").addEventListener("click", async () => {
  if (!state.detail) return;
  const { type, key } = state.detail;
  state.reviews[key] = { status: $("reviewStatus").value, note: $("reviewNote").value.trim(), type };
  $("reviewSaved").textContent = "Tersimpan di browser ini.";
  renderSummary();
  renderTable(type);
  kvSet("reviews", state.reviews).catch(() => { $("reviewSaved").textContent = "Review tampil, tetapi penyimpanan lokal diblokir browser."; });
});

/* ---------- Kertas kerja manual ---------- */
const KATEGORI = ["Persediaan", "Penyaluran", "Pengadaan", "Keuangan", "Aset", "Piutang"];
const SATUAN = ["ton", "kg", "sak", "Rp", "keluarga", "unit", "liter", "lembar"];
const CONTOH = [
  ["Persediaan beras medium gudang", "Persediaan", "ton", 500, 498.5, "Temuan", "Gudang Palopo", "", "Selisih stok perlu berita acara"],
  ["Persediaan beras premium gudang", "Persediaan", "ton", 120, 120, "Sesuai", "Gudang Palopo", "", ""],
  ["Persediaan gabah GKP", "Persediaan", "ton", 850, 847.2, "Perlu tindak lanjut", "Gudang Palopo", "", "Cek kadar air dan susut"],
  ["Penyaluran bantuan pangan", "Penyaluran", "keluarga", 1000, 985, "Perlu tindak lanjut", "", "", "15 tanda terima belum lengkap"],
  ["Penyaluran beras SPHP", "Penyaluran", "sak", 2000, 2000, "Sesuai", "", "", ""],
  ["Pengadaan gabah petani", "Pengadaan", "ton", 300, 297.5, "Temuan", "", "", "Potongan kadar air belum dihitung"],
  ["Kas kecil kantor", "Keuangan", "Rp", 25000000, 24700000, "Perlu tindak lanjut", "Kantor", "", "Biaya angkut belum ada kuitansi"],
  ["Biaya angkut operasional", "Keuangan", "Rp", 75000000, 76200000, "Temuan", "Kantor", "", "Ada biaya belum tercatat"],
  ["Timbangan dan peralatan gudang", "Aset", "unit", 12, 11, "Perlu tindak lanjut", "Gudang Palopo", "", "Satu timbangan rusak belum dilaporkan"],
  ["Piutang mitra", "Piutang", "Rp", 120000000, 118500000, "Perlu tindak lanjut", "", "", "Perlu konfirmasi ke mitra"],
];
function saveKertas() {
  kvSet("kertas", state.kertas).catch(() => {
    notice("Baris tampil, tetapi browser tidak mengizinkan penyimpanan lokal. Jangan tutup halaman sebelum selesai.", true);
  });
}
function parseInputNumber(v) {
  const clean = String(v || "").trim().replace(/\s/g, "");
  if (!clean) return 0;
  const normalized = clean.includes(",")
    ? clean.replace(/\./g, "").replace(",", ".")
    : clean;
  return Number(normalized) || 0;
}
function renderKertas() {
  const head = ["Item / Akun", "Kategori", "Satuan", "Menurut Catatan", "Hasil Pemeriksaan", "Selisih", "Status", "Lokasi / Gudang", "No. Dokumen", "Catatan", ""];
  let html = "<thead><tr>" + head.map(h => `<th>${h}</th>`).join("") + "</tr></thead><tbody>";
  if (!state.kertas.length) {
    html += `<tr><td colspan="${head.length}" style="text-align:center;padding:32px;color:var(--muted)">
      Kertas kerja kosong. Tambah baris atau muat contoh Bulog.</td></tr>`;
  }
  state.kertas.forEach((r, i) => {
    const selisih = (Number(r.hasil) || 0) - (Number(r.catatanNilai) || 0);
    const sel = (field, options) => `<select data-i="${i}" data-field="${field}" aria-label="${field}">` +
      options.map(o => `<option ${r[field] === o ? "selected" : ""}>${o}</option>`).join("") + "</select>";
    const text = (field, placeholder) =>
      `<input type="text" data-i="${i}" data-field="${field}" value="${esc(r[field] ?? "")}" placeholder="${placeholder}" autocomplete="off">`;
    const number = field =>
      `<input type="text" inputmode="decimal" data-i="${i}" data-field="${field}" value="${esc(r[field] ?? 0)}" autocomplete="off">`;
    html += `<tr>
      <td>${text("item", "Nama item")}</td>
      <td>${sel("kategori", KATEGORI)}</td>
      <td>${sel("satuan", SATUAN)}</td>
      <td class="num">${number("catatanNilai")}</td>
      <td class="num">${number("hasil")}</td>
      <td class="num ${selisih !== 0 ? "neg" : ""}" data-selisih="${i}">${fmtNum(selisih)}</td>
      <td>${sel("status", ["Sesuai", "Temuan", "Perlu tindak lanjut"])}</td>
      <td>${text("lokasi", "Lokasi")}</td>
      <td>${text("dokumen", "No. dokumen")}</td>
      <td>${text("catatan", "Catatan")}</td>
      <td><button class="del" data-del="${i}" title="Hapus baris" aria-label="Hapus baris" type="button">✕</button></td>
    </tr>`;
  });
  html += "</tbody>";
  $("tableKertas").innerHTML = html;
  const berselisih = state.kertas.filter(r => (Number(r.hasil) || 0) !== (Number(r.catatanNilai) || 0)).length;
  $("kertasSummary").textContent = state.kertas.length
    ? `${state.kertas.length} item, ${berselisih} berselisih` : "";
  $("tableKertas").querySelectorAll("input[data-field]").forEach(input => {
    const update = renderAfter => {
      const r = state.kertas[Number(input.dataset.i)];
      if (!r) return;
      const field = input.dataset.field;
      r[field] = field === "catatanNilai" || field === "hasil"
        ? parseInputNumber(input.value)
        : input.value;
      const selisih = (Number(r.hasil) || 0) - (Number(r.catatanNilai) || 0);
      const cell = $("tableKertas").querySelector(`[data-selisih="${input.dataset.i}"]`);
      if (cell) {
        cell.textContent = fmtNum(selisih);
        cell.classList.toggle("neg", selisih !== 0);
      }
      saveKertas();
      if (renderAfter) renderKertas();
    };
    input.addEventListener("input", () => update(false));
    input.addEventListener("change", () => update(true));
  });
  $("tableKertas").querySelectorAll("select").forEach(selEl => {
    selEl.addEventListener("change", () => {
      state.kertas[Number(selEl.dataset.i)][selEl.dataset.field] = selEl.value;
      saveKertas();
    });
  });
  $("tableKertas").querySelectorAll("[data-del]").forEach(btn => {
    btn.addEventListener("click", () => {
      state.kertas.splice(Number(btn.dataset.del), 1);
      renderKertas();
      saveKertas();
    });
  });
}
$("addRowBtn").addEventListener("click", () => {
  state.kertas.push({ item: "", kategori: "Persediaan", satuan: "ton", catatanNilai: 0, hasil: 0, status: "Sesuai", lokasi: "", dokumen: "", catatan: "" });
  renderKertas();
  const input = $("tableKertas").querySelector(`input[data-i="${state.kertas.length - 1}"][data-field="item"]`);
  if (input) {
    input.scrollIntoView({ block: "center", inline: "nearest" });
    input.focus();
  }
  saveKertas();
});
$("seedBtn").addEventListener("click", () => {
  if (state.kertas.length && !confirm("Ganti isi kertas kerja dengan contoh Bulog?")) return;
  state.kertas = CONTOH.map(([item, kategori, satuan, catatanNilai, hasil, status, lokasi, dokumen, catatan]) =>
    ({ item, kategori, satuan, catatanNilai, hasil, status, lokasi, dokumen, catatan }));
  renderKertas();
  saveKertas();
});

/* ---------- Unduh CSV ---------- */
let pendingExport = null;
function isIOSDevice() {
  return /iPad|iPhone|iPod/.test(navigator.userAgent) ||
    (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
}
function showExportPanel(filename, csv, blob) {
  if (pendingExport && pendingExport.url) URL.revokeObjectURL(pendingExport.url);
  const viewBlob = new Blob([csv], { type: "text/plain;charset=utf-8" });
  const url = URL.createObjectURL(viewBlob);
  const file = typeof File !== "undefined" ? new File([blob], filename, { type: "text/csv" }) : null;
  pendingExport = { filename, csv, blob, file, url };
  $("exportFilename").textContent = filename;
  $("exportPreview").value = csv.replace(/^\ufeff/, "");
  $("exportStatus").textContent = "";
  const link = $("exportOpenLink");
  link.href = url;
  link.download = filename;
  $("exportOverlay").hidden = false;
}
$("exportClose").addEventListener("click", () => { $("exportOverlay").hidden = true; });
$("exportOverlay").addEventListener("click", e => {
  if (e.target === $("exportOverlay")) $("exportOverlay").hidden = true;
});
$("exportShareBtn").addEventListener("click", async () => {
  if (!pendingExport) return;
  const status = $("exportStatus");
  const file = pendingExport.file;
  if (!file || !navigator.share || !navigator.canShare || !navigator.canShare({ files: [file] })) {
    status.textContent = "Menu simpan/bagikan file tidak tersedia di browser ini. Pakai Buka CSV, lalu tombol bagikan Safari dan Simpan ke File, atau Salin Isi CSV.";
    return;
  }
  try {
    await navigator.share({ files: [file] });
    status.textContent = "Menu simpan/bagikan sudah dibuka. Pilih Simpan ke File untuk menyimpan CSV.";
  } catch (err) {
    if (err && err.name === "AbortError") {
      status.textContent = "Penyimpanan dibatalkan. File masih bisa dibuka atau disalin dari panel ini.";
    } else {
      status.textContent = "Menu simpan/bagikan gagal dibuka. Pakai Buka CSV, lalu tombol bagikan Safari dan Simpan ke File, atau Salin Isi CSV.";
    }
  }
});
$("exportCopyBtn").addEventListener("click", async () => {
  if (!pendingExport) return;
  const status = $("exportStatus");
  const text = pendingExport.csv.replace(/^\ufeff/, "");
  try {
    await navigator.clipboard.writeText(text);
    status.textContent = "Isi CSV sudah disalin. Tempel ke aplikasi catatan, email, atau spreadsheet.";
  } catch (err) {
    const area = $("exportPreview");
    area.focus();
    area.select();
    const copied = document.execCommand && document.execCommand("copy");
    status.textContent = copied
      ? "Isi CSV sudah disalin. Tempel ke aplikasi catatan, email, atau spreadsheet."
      : "Isi CSV sudah dipilih. Tekan lama lalu pilih Salin.";
  }
});
function downloadCSV(filename, rows) {
  const csv = "\ufeff" + rows.map(r => r.map(v => {
    const s = v == null ? "" : String(v);
    return /[";\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }).join(";")).join("\r\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  if (isIOSDevice()) {
    showExportPanel(filename, csv, blob);
    return;
  }
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}
$("exportBtn").addEventListener("click", () => {
  const rows = [["Jenis", "Penanda", "Jurnal Kosong", "Status Review", "Catatan Auditor", "Dokumen", "Pihak", "Gudang/Lokasi", "Tanggal", "Produk/Komoditi", "Kuantum", "Harga", "Nominal"]];
  for (const r of state.penjualan.filter(x => x._flags.length)) {
    const rev = state.reviews[r._key] || {};
    rows.push(["Penjualan", r._flags.map(f => FLAG_LABELS[f]).join(", "), r._jurnalKosong ? "Ya" : "Tidak",
      rev.status || "", rev.note || "", [r["No SO"], r["Nomor IN / OUT"]].filter(Boolean).join(" / "),
      r["Nama Pembeli"] || "", r["Gudang"] || "", r["Tanggal Pengiriman"] || "", r["Produk"] || "",
      r["Kuantum Kirim"] ?? "", r["Harga per Koli (Rp)"] ?? "", ""]);
  }
  for (const r of state.pengadaan.filter(x => x._flags.length)) {
    const rev = state.reviews[r._key] || {};
    rows.push(["Pengadaan", r._flags.map(f => FLAG_LABELS[f]).join(", "), r._jurnalKosong ? "Ya" : "Tidak",
      rev.status || "", rev.note || "", [r["Nomor PO"], r["Nomor IN / OUT"]].filter(Boolean).join(" / "),
      (r["Nama Pemasok"] || "").trim(), r["Lokasi Persediaan"] || "", r["Tanggal Penerimaan"] || "",
      [r["Komoditi"], r["Spesifikasi"]].filter(Boolean).join(" "), r["IN/Out"] ?? "",
      r["Harga Include ppn"] ?? "", r["Nominal Realisasi Incl ppn"] ?? ""]);
  }
  if (rows.length === 1) { notice("Belum ada temuan berpenanda untuk diunduh. Impor file dulu.", true); return; }
  downloadCSV("kertas-kerja-temuan-audit-bulog.csv", rows);
  if (!isIOSDevice()) notice(`Kertas kerja temuan diunduh: ${rows.length - 1} baris berpenanda.`);
});
$("exportKertasBtn").addEventListener("click", () => {
  if (!state.kertas.length) { notice("Kertas kerja masih kosong.", true); return; }
  const rows = [["Item/Akun", "Kategori", "Satuan", "Menurut Catatan", "Hasil Pemeriksaan", "Selisih", "Status", "Lokasi/Gudang", "No Dokumen", "Catatan"]];
  for (const r of state.kertas) {
    rows.push([r.item, r.kategori, r.satuan, r.catatanNilai, r.hasil,
      (Number(r.hasil) || 0) - (Number(r.catatanNilai) || 0), r.status, r.lokasi, r.dokumen, r.catatan]);
  }
  downloadCSV("kertas-kerja-audit-bulog.csv", rows);
});

/* ---------- Mulai ---------- */
function renderAll() {
  renderSummary();
  renderTable("penjualan");
  renderTable("pengadaan");
  renderKertas();
}
(async () => {
  try {
    state.penjualan = (await kvGet("penjualan")) || [];
    state.pengadaan = (await kvGet("pengadaan")) || [];
    state.reviews = (await kvGet("reviews")) || {};
    state.kertas = (await kvGet("kertas")) || [];
  } catch (e) { /* penyimpanan lokal tidak tersedia, aplikasi tetap jalan tanpa simpan */ }
  renderAll();
})();
}
