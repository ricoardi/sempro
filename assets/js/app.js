const $ = (id) => document.getElementById(id);
const container = $("pptxContainer");
const empty = $("emptyState");
const loading = $("loadingState");
const errorBox = $("errorState");

let presentation = null;

function showError(message) {
  loading.hidden = true;
  empty.hidden = true;
  container.hidden = true;
  errorBox.hidden = false;
  errorBox.style.color = "#f0a49a";
  errorBox.textContent = message;
}

async function renderPptx(source, filename = "sempro.pptx") {
  if (!source) return;

  loading.hidden = false;
  empty.hidden = true;
  errorBox.hidden = true;
  container.hidden = false;
  container.innerHTML = "";
  $("fileName").textContent = filename.toUpperCase();

  try {
    // API resmi paket pptx-preview:
    // renderAsync(data, bodyContainer, styleContainer?, options?)
    const { renderAsync } = await import("https://esm.sh/pptx-preview@1.0.7");

    if (typeof renderAsync !== "function") {
      throw new Error("Fungsi renderAsync tidak ditemukan pada library pptx-preview.");
    }

    const buffer = source instanceof ArrayBuffer ? source : await source.arrayBuffer();

    presentation = await renderAsync(
      buffer,
      container,
      undefined,
      {
        useBase64URL: true,
        debug: true,
        onSlideError: (slideIndex, err) => {
          console.error(`Gagal merender slide ${slideIndex + 1}:`, err);
        }
      }
    );

    // Library merender seluruh slide ke dalam container.
    const slideCount = presentation?.slides?.length ||
      container.querySelectorAll(".pptx-slide, [class*='pptx-slide']").length;

    if (!container.children.length) {
      throw new Error("Library selesai dijalankan tetapi tidak menghasilkan elemen slide.");
    }

    loading.hidden = true;
    container.hidden = false;

    $("currentSlide").textContent = "SCROLL";
    $("totalSlides").textContent = slideCount ? `${slideCount} SLIDES` : "SLIDES";
    $("prevSlide").hidden = true;
    $("nextSlide").hidden = true;
    $("fullscreenBtn").disabled = false;

    console.info("PPTX berhasil dirender. Jumlah slide:", slideCount);
  } catch (err) {
    console.error("PPTX rendering failed:", err);
    presentation = null;
    showError("Gagal merender PowerPoint: " + (err?.message || String(err)));
  }
}

async function loadFromGitHubPages() {
  const pptxUrl = new URL("./sempro.pptx", document.baseURI);

  try {
    const response = await fetch(pptxUrl.href, { cache: "no-store" });
    if (!response.ok) {
      throw new Error(`File PPTX tidak ditemukan (${response.status}): ${pptxUrl.href}`);
    }

    const contentType = response.headers.get("content-type") || "";
    if (contentType.includes("text/html")) {
      throw new Error("GitHub Pages mengembalikan HTML, bukan file PPTX. Periksa lokasi sempro.pptx.");
    }

    const buffer = await response.arrayBuffer();
    const signature = new TextDecoder().decode(buffer.slice(0, 2));

    if (buffer.byteLength < 100 || signature !== "PK") {
      throw new Error("Isi sempro.pptx bukan arsip PPTX yang valid.");
    }

    await renderPptx(buffer, "sempro.pptx");
  } catch (err) {
    console.error("Automatic PPTX loading failed:", err);
    loading.hidden = true;
    container.hidden = true;
    errorBox.hidden = false;
    errorBox.style.color = "#f0a49a";
    errorBox.textContent = "Tidak dapat memuat sempro.pptx: " + (err?.message || String(err));
    empty.hidden = true;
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
