const CATS = {
    o: [["🍜", "Makanan"], ["🚌", "Transportasi"], ["🛍️", "Belanja"], ["🏠", "Tagihan"], ["🎮", "Hiburan"], ["💊", "Kesehatan"], ["📚", "Pendidikan"], ["📦", "Lainnya"]],
    i: [["💼", "Gaji"], ["🎁", "Bonus"], ["📈", "Investasi"], ["💰", "Lainnya"]]
};
const COLORS = ["#6c5ce7", "#00b894", "#ff7675", "#fdcb6e", "#0984e3", "#e17055", "#a29bfe", "#55efc4"];
const $ = id => document.getElementById(id);
const rp = n => "Rp " + Math.round(n).toLocaleString("id-ID");
let type = "o", tx = [];
try { tx = JSON.parse(localStorage.getItem("dompetku") || "[]") } catch (e) { tx = [] }
const save = () => { try { localStorage.setItem("dompetku", JSON.stringify(tx)) } catch (e) { } };
const toast = m => { const t = $("toast"); t.textContent = m; t.classList.add("show"); setTimeout(() => t.classList.remove("show"), 2200) };
const icon = (t, c) => (CATS[t].find(x => x[1] === c) || ["💸"])[0];

function fillCats() { $("cat").innerHTML = CATS[type].map(c => `<option>${c[1]}</option>`).join("") }
document.querySelectorAll(".seg button").forEach(b => b.onclick = () => {
    type = b.dataset.t;
    document.querySelectorAll(".seg button").forEach(x => x.className = "");
    b.className = "on " + type; fillCats();
});
$("date").valueAsDate = new Date();
fillCats();

$("add").onclick = () => {
    const amount = parseFloat($("amount").value), desc = $("desc").value.trim();
    if (!desc || !(amount > 0) || !$("date").value) { toast("Lengkapi keterangan, jumlah & tanggal"); return }
    tx.unshift({ id: Date.now(), type, desc, amount, cat: $("cat").value, date: $("date").value });
    save(); $("desc").value = ""; $("amount").value = ""; render(); toast("Transaksi disimpan ✅");
};
function del(id) { tx = tx.filter(t => t.id !== id); save(); render() }

function filtered() {
    const q = $("q").value.toLowerCase(), ft = $("fType").value, fm = $("fMonth").value;
    return tx.filter(t => (!ft || t.type === ft) && (!fm || t.date.startsWith(fm)) && (!q || (t.desc + t.cat).toLowerCase().includes(q)))
        .sort((a, b) => b.date.localeCompare(a.date) || b.id - a.id);
}
function render() {
    const inc = tx.filter(t => t.type === "i").reduce((s, t) => s + t.amount, 0);
    const out = tx.filter(t => t.type === "o").reduce((s, t) => s + t.amount, 0);
    $("sBal").textContent = rp(inc - out); $("sIn").textContent = rp(inc); $("sOut").textContent = rp(out);
    const rate = inc > 0 ? Math.max(0, Math.round((inc - out) / inc * 100)) : 0;
    $("sRate").textContent = rate + "%"; $("rateBar").style.width = rate + "%";

    const by = {}; tx.filter(t => t.type === "o").forEach(t => by[t.cat] = (by[t.cat] || 0) + t.amount);
    const ent = Object.entries(by).sort((a, b) => b[1] - a[1]);
    if (ent.length) {
        let acc = 0; const stops = ent.map(([k, v], i) => { const s = acc / out * 100; acc += v; return `${COLORS[i % 8]} ${s}% ${acc / out * 100}%` });
        $("donut").style.background = `conic-gradient(${stops.join(",")})`;
        $("legend").innerHTML = ent.map(([k, v], i) => `<div><i style="background:${COLORS[i % 8]}"></i>${k}<em>${Math.round(v / out * 100)}%</em></div>`).join("");
    } else { $("donut").style.background = "var(--bg)"; $("legend").innerHTML = '<div class="sub">Belum ada pengeluaran</div>' }

    const f = filtered();
    $("list").innerHTML = f.length ? "" : '<div class="empty">Belum ada transaksi 🌱</div>';
    f.forEach(t => {
        const d = document.createElement("div"); d.className = "tx";
        d.innerHTML = `<div class="ic">${icon(t.type, t.cat)}</div><div class="t"><b></b><span></span></div><div class="amt ${t.type}"></div><button class="del" title="Hapus">✕</button>`;
        d.querySelector("b").textContent = t.desc;
        d.querySelector("span").textContent = t.cat + " • " + new Date(t.date).toLocaleDateString("id-ID", { day: "numeric", month: "short", year: "numeric" });
        d.querySelector(".amt").textContent = (t.type === "i" ? "+" : "-") + rp(t.amount);
        d.querySelector(".del").onclick = () => del(t.id);
        $("list").appendChild(d);
    });
}
["q", "fType", "fMonth"].forEach(i => $(i).oninput = render);

$("theme").onclick = () => {
    const r = document.documentElement, dark = r.dataset.theme === "dark" || (!r.dataset.theme && matchMedia("(prefers-color-scheme:dark)").matches);
    r.dataset.theme = dark ? "light" : "dark";
};

$("export").onclick = async () => {
    if (!tx.length) { toast("Belum ada data untuk diunduh"); return }
    if (typeof XLSX === "undefined") { toast("Library Excel gagal dimuat"); return }
    const rows = [...tx].sort((a, b) => a.date.localeCompare(b.date)).map(t => ({ Tanggal: t.date, Jenis: t.type === "i" ? "Pemasukan" : "Pengeluaran", Kategori: t.cat, Keterangan: t.desc, Jumlah: t.amount }));
    const inc = tx.filter(t => t.type === "i").reduce((s, t) => s + t.amount, 0), out = tx.filter(t => t.type === "o").reduce((s, t) => s + t.amount, 0);
    const sum = [["Ringkasan Keuangan"], [], ["Total Pemasukan", inc], ["Total Pengeluaran", out], ["Saldo", inc - out], [], ["Pengeluaran per Kategori", "Jumlah"]];
    const by = {}; tx.filter(t => t.type === "o").forEach(t => by[t.cat] = (by[t.cat] || 0) + t.amount);
    Object.entries(by).forEach(e => sum.push(e));
    const wb = XLSX.utils.book_new();
    const ws1 = XLSX.utils.json_to_sheet(rows); ws1["!cols"] = [{ wch: 12 }, { wch: 12 }, { wch: 14 }, { wch: 32 }, { wch: 14 }];
    const ws2 = XLSX.utils.aoa_to_sheet(sum); ws2["!cols"] = [{ wch: 28 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(wb, ws1, "Transaksi"); XLSX.utils.book_append_sheet(wb, ws2, "Ringkasan");
    const data = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const filename = "keuangan-" + new Date().toISOString().slice(0, 10) + ".xlsx";
    try {
        const dl = window.claude && await window.claude.use("downloads");
        if (dl) { await dl.save({ filename, data }); toast("File Excel siap ✅"); return }
    } catch (e) { if (e && e.code === "declined") return }
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([data], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    a.download = filename; a.click(); toast("File Excel diunduh ✅");
};
render();