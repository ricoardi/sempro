const $ = (id) => document.getElementById(id);
const container = $("pptxContainer");
const empty = $("emptyState");
const loading = $("loadingState");
const errorBox = $("errorState");

let viewer = null;

function setStatus(message, isError = false) {
  loading.hidden = true;
  empty.hidden = true;
  container.hidden = true;
  errorBox.hidden = false;
  errorBox.style.color = isError ? "#f0a49a" : "#8ed8d1";
  errorBox.textContent = message;
}

async function renderPptx(source, filename = "sempro.pptx") {
  try {
    if (!source) return;
    loading.hidden = false;
    empty.hidden = true;
    errorBox.hidden = true;
    container.hidden = false;
    container.innerHTML = "";
    $("fileName").textContent = filename.toUpperCase();

    // API resmi pptx-preview: init(element, options), lalu preview(ArrayBuffer).
    const { init } = await import("https://esm.sh/pptx-preview@1.0.7");
    viewer = init(container, { width: 960, height: 540 });
    const buffer = source instanceof ArrayBuffer ? source : await source.arrayBuffer();
    await viewer.preview(buffer);

    loading.hidden = true;
    container.hidden = false;
    // pptx-preview merender rangkaian slide ke dalam container.
    // Pengguna dapat menggulir untuk berpindah antar-slide.
    $("currentSlide").textContent = "—";
    $("totalSlides").textContent = "—";
    $("prevSlide").disabled = true;
    $("nextSlide").disabled = true;
    $("fullscreenBtn").disabled = false;
  } catch (err) {
    console.error("PPTX render error:", err);
    viewer = null;
    $("prevSlide").disabled = true;
    $("nextSlide").disabled = true;
    $("fullscreenBtn").disabled = true;
    setStatus(
      "Gagal merender PowerPoint. " +
      (err?.message || "Periksa koneksi internet, URL file, dan Console browser."),
      true
    );
  }
}

async function loadFromGitHubPages() {
  // Relatif terhadap alamat halaman, sehingga tetap benar pada URL GitHub Pages /nama-repo/.
  const pptxUrl = new URL("./sempro.pptx", document.baseURI);
  try {
    const response = await fetch(pptxUrl.href, { cache: "no-store" });
    if (!response.ok) {
      throw new Error(`File tidak ditemukan (${response.status}) di ${pptxUrl.pathname}`);
    }
    const type = response.headers.get("content-type") || "";
    if (type.includes("text/html")) {
      throw new Error("URL PPTX mengembalikan HTML, bukan file PowerPoint. Periksa lokasi sempro.pptx di repository.");
    }
    const buffer = await response.arrayBuffer();
    if (buffer.byteLength < 100 || new TextDecoder().decode(buffer.slice(0, 2)) !== "PK") {
      throw new Error("File yang diterima bukan file PPTX/ZIP yang valid. Periksa nama dan URL file.");
    }
    await renderPptx(buffer, "sempro.pptx");
  } catch (err) {
    console.warn("Automatic PPTX loading failed:", err);
    loading.hidden = true;
    container.hidden = true;
    errorBox.hidden = true;
    empty.hidden = false;
  }
}

$("pptxInput").addEventListener("change", (event) => {
  const file = event.target.files?.[0];
  if (file) renderPptx(file, file.name);
});
$("replaceInput").addEventListener("change", (event) => {
  const file = event.target.files?.[0];
  if (file) renderPptx(file, file.name);
});

$("fullscreenBtn").addEventListener("click", async () => {
  if (!document.fullscreenElement) await $("slideStage").requestFullscreen?.();
  else await document.exitFullscreen?.();
});

// Tombol slide disembunyikan karena pptx-preview merender seluruh slide sebagai satu dokumen scroll.
$("prevSlide").hidden = true;
$("nextSlide").hidden = true;
$("currentSlide").textContent = "SCROLL";
$("totalSlides").textContent = "SLIDES";

function updateClock() {
  $("clock").textContent = new Date().toLocaleTimeString("id-ID", {
    hour: "2-digit", minute: "2-digit", hour12: false
  });
}
updateClock();
setInterval(updateClock, 30000);

function openModal(title, content) {
  $("modalTitle").textContent = title;
  $("modalContent").textContent = content;
  $("chapterModal").hidden = false;
}
document.querySelectorAll(".chapter-open[data-title]").forEach((button) => {
  button.addEventListener("click", () => openModal(button.dataset.title, button.dataset.content));
});
$("modalClose").addEventListener("click", () => $("chapterModal").hidden = true);
$("modalOk").addEventListener("click", () => $("chapterModal").hidden = true);
$("chapterModal").addEventListener("click", (event) => {
  if (event.target === $("chapterModal")) $("chapterModal").hidden = true;
});
$("addChapterBtn").addEventListener("click", () => {
  const title = prompt("Nama chapter baru:");
  if (!title?.trim()) return;
  const content = prompt("Isi atau deskripsi chapter:", "Tambahkan materi chapter ini di sini.") || "";
  const card = document.createElement("article");
  card.className = "chapter-card";
  const number = String(document.querySelectorAll(".chapter-card:not(.add-card)").length + 1).padStart(2, "0");
  card.innerHTML = `<div class="card-topline"><span>CHAPTER ${number}</span><span class="card-symbol">✧</span></div><div class="chapter-icon">✧</div><h3></h3><p></p><button class="chapter-open">OPEN CHAPTER <span>↗</span></button>`;
  card.querySelector("h3").textContent = title;
  card.querySelector("p").textContent = content || "Materi tambahan untuk chapter ini.";
  card.querySelector("button").addEventListener("click", () => openModal(title, content));
  $("chapterGrid").insertBefore(card, $("addChapterCard"));
});
$("soundToggle").addEventListener("click", () => {
  const label = $("soundLabel");
  const isOff = label.textContent === "SOUND OFF";
  label.textContent = isOff ? "SOUND MUTED" : "SOUND OFF";
  $("soundToggle").classList.toggle("active", isOff);
});
const notes = $("fieldNotes");
notes.value = localStorage.getItem("sempro-field-notes") || "";
notes.addEventListener("input", () => localStorage.setItem("sempro-field-notes", notes.value));

loadFromGitHubPages();
