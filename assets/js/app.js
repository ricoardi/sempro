const $ = (id) => document.getElementById(id);
const input = $("pptxInput"), replaceInput = $("replaceInput");
const container = $("pptxContainer"), empty = $("emptyState"), loading = $("loadingState"), error = $("errorState");
let deck = null, current = 1, total = 0, slideElements = [];

function updateClock(){ $("clock").textContent = new Date().toLocaleTimeString("id-ID",{hour:"2-digit",minute:"2-digit",hour12:false}); }
updateClock(); setInterval(updateClock,30000);

function showError(message){
  loading.hidden = true; container.hidden = true; empty.hidden = true;
  error.hidden = false; error.textContent = message;
}
function setControls(){
  $("currentSlide").textContent = total ? String(current).padStart(2,"0") : "—";
  $("totalSlides").textContent = total ? String(total).padStart(2,"0") : "—";
  $("prevSlide").disabled = !deck || current <= 1;
  $("nextSlide").disabled = !deck || current >= total;
  $("fullscreenBtn").disabled = !deck;
}
function detectSlides(){
  // pptx-preview creates one rendered slide block per slide. Keep a conservative selector fallback.
  const selectors = [".pptx-preview-slide", ".pptx-slide", "[class*='slide-container']", "[class*='slide-wrapper']"];
  for(const selector of selectors){
    const found = [...container.querySelectorAll(selector)];
    if(found.length > 0){ slideElements = found; break; }
  }
  if(!slideElements.length){
    // Fallback: use direct children if the renderer placed slides as siblings.
    slideElements = [...container.children].filter(el => el.getBoundingClientRect().height > 100);
  }
  total = slideElements.length || 1;
}
async function loadPptx(file){
  if(!file) return;
  if(!file.name.toLowerCase().endsWith(".pptx")) return showError("File tidak didukung. Silakan pilih file PowerPoint dengan ekstensi .pptx.");
  loading.hidden = false; empty.hidden = true; error.hidden = true; container.hidden = false;
  container.innerHTML = ""; $("fileName").textContent = file.name.toUpperCase();
  try{
    const { init } = await import("https://esm.sh/pptx-preview@1.0.7");
    deck = init(container, { width: 960, height: 540 });
    const arrayBuffer = await file.arrayBuffer();
    await deck.preview(arrayBuffer);
    detectSlides();
    current = 1;
    loading.hidden = true;
    setControls();
    if(slideElements[0]) slideElements[0].scrollIntoView({block:"nearest"});
  }catch(err){
    deck = null; total = 0; slideElements = []; setControls();
    showError("Presentasi belum dapat dirender. Pastikan koneksi internet aktif untuk memuat library PPTX, lalu coba lagi. Detail: " + (err?.message || "Unknown error"));
    console.error(err);
  }
}
function go(delta){
  if(!deck) return;
  const next = Math.min(total,Math.max(1,current+delta));
  if(next === current) return;
  current = next;
  const target = slideElements[current-1];
  if(target) target.scrollIntoView({behavior:"smooth",block:"start"});
  setControls();
}
input.addEventListener("change",e=>loadPptx(e.target.files[0]));
replaceInput.addEventListener("change",e=>loadPptx(e.target.files[0]));
$("prevSlide").addEventListener("click",()=>go(-1));
$("nextSlide").addEventListener("click",()=>go(1));
$("fullscreenBtn").addEventListener("click",async()=>{
  const target = $("slideStage");
  if(!document.fullscreenElement) await target.requestFullscreen?.();
  else await document.exitFullscreen?.();
});
container.addEventListener("scroll",()=>{
  if(!deck || !slideElements.length) return;
  const top = container.getBoundingClientRect().top;
  let nearest = 0, distance = Infinity;
  slideElements.forEach((el,i)=>{
    const d = Math.abs(el.getBoundingClientRect().top - top);
    if(d < distance){distance=d;nearest=i;}
  });
  current = nearest + 1; setControls();
}, {passive:true});
document.addEventListener("keydown",e=>{
  if(e.key==="ArrowRight" && !e.target.matches("textarea,input")) go(1);
  if(e.key==="ArrowLeft" && !e.target.matches("textarea,input")) go(-1);
  if(e.key==="Escape") $("chapterModal").hidden = true;
});

function openModal(title,content){
  $("modalTitle").textContent=title;
  $("modalContent").textContent=content;
  $("chapterModal").hidden=false;
}
document.querySelectorAll(".chapter-open[data-title]").forEach(btn=>{
  btn.addEventListener("click",()=>openModal(btn.dataset.title,btn.dataset.content));
});
$("modalClose").addEventListener("click",()=>$("chapterModal").hidden=true);
$("modalOk").addEventListener("click",()=>$("chapterModal").hidden=true);
$("chapterModal").addEventListener("click",e=>{if(e.target===$("chapterModal")) $("chapterModal").hidden=true;});
$("addChapterBtn").addEventListener("click",()=>{
  const title=prompt("Nama chapter baru:");
  if(!title?.trim()) return;
  const content=prompt("Isi atau deskripsi chapter:", "Tambahkan materi chapter ini di sini.") || "";
  const card=document.createElement("article");
  card.className="chapter-card";
  const number=String(document.querySelectorAll(".chapter-card:not(.add-card)").length+1).padStart(2,"0");
  card.innerHTML=`<div class="card-topline"><span>CHAPTER ${number}</span><span class="card-symbol">✧</span></div><div class="chapter-icon">✧</div><h3></h3><p></p><button class="chapter-open">OPEN CHAPTER <span>↗</span></button>`;
  card.querySelector("h3").textContent=title;
  card.querySelector("p").textContent=content || "Materi tambahan untuk chapter ini.";
  card.querySelector("button").addEventListener("click",()=>openModal(title,content));
  $("chapterGrid").insertBefore(card,$("addChapterCard"));
});
$("soundToggle").addEventListener("click",()=>{
  // Ambience intentionally stays off; this control is a visual UI toggle, no audio is bundled.
  const label=$("soundLabel");
  const on=label.textContent==="SOUND OFF";
  label.textContent=on?"SOUND MUTED":"SOUND OFF";
  $("soundToggle").classList.toggle("active",on);
});
const notes=$("fieldNotes");
notes.value=localStorage.getItem("sempro-field-notes") || "";
notes.addEventListener("input",()=>localStorage.setItem("sempro-field-notes",notes.value));

// Optional automatic loading: place sempro.pptx beside index.html and serve the folder over HTTP.
(async()=>{
  try{
    const response=await fetch("sempro.pptx");
    if(response.ok){
      const blob=await response.blob();
      await loadPptx(new File([blob],"sempro.pptx",{type:"application/vnd.openxmlformats-officedocument.presentationml.presentation"}));
    }
  }catch(_){/* No default file found or page opened via file://; user can select it manually. */}
})();
