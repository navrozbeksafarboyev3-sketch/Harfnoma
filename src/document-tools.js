import JSZip from "jszip";

const MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

function safeBaseName(name) {
  return name.replace(/\\.[^.]+$/, "").replace(/[\\/:*?"<>|]/g, "_").slice(0, 100) || "harfnoma";
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.rel = "noopener";
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

async function convertDocx(file, from, to) {
  if (file.size > 30 * 1024 * 1024) {
    throw new Error("Hujjat 30 MB dan katta. Hozircha 30 MB gacha bo‘lgan DOCX fayllar qo‘llanadi.");
  }
  const zip = await JSZip.loadAsync(file);
  if (!zip.file("word/document.xml")) {
    throw new Error("Bu fayl haqiqiy DOCX hujjati emas yoki u himoyalangan.");
  }

  const xmlParts = Object.keys(zip.files).filter(path =>
    /^word\\/(document|header\\d*|footer\\d*|footnotes|endnotes|comments)\\.xml$/i.test(path)
  );
  let changedNodes = 0;
  let warnings = [];

  for (const path of xmlParts) {
    const entry = zip.file(path);
    if (!entry) continue;
    const xml = await entry.async("text");
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    if (doc.getElementsByTagName("parsererror").length) {
      throw new Error("DOCX ichidagi XML tuzilmasini o‘qib bo‘lmadi. Asl fayl o‘zgartirilmadi.");
    }
    const textNodes = Array.from(doc.getElementsByTagNameNS(W_NS, "t"));
    for (const node of textNodes) {
      if (!node.textContent) continue;
      node.textContent = window.HarfnomaDocumentConverter.convert(node.textContent, from, to);
      changedNodes++;
    }
    zip.file(path, new XMLSerializer().serializeToString(doc));
  }

  if (!changedNodes) warnings.push("Hujjat ichida o‘zgartiriladigan matn topilmadi.");
  warnings.push("Word formatidagi jadvallar, rasmlar, sahifa o‘lchami va ko‘p formatlash elementlari saqlanadi. Harflar Word ichidagi alohida matn bo‘laklariga bo‘lingan bo‘lsa, ayrim ‘sh’ yoki ‘ch’ birikmalarini tekshiring.");
  const blob = await zip.generateAsync({ type: "blob", mimeType: MIME_DOCX, compression: "DEFLATE" });
  return { blob, warnings, changedNodes };
}

function showStatus(message, kind = "info") {
  const el = document.getElementById("docStatus");
  el.textContent = message;
  el.dataset.kind = kind;
}

function init() {
  const fileInput = document.getElementById("docFile");
  const format = document.getElementById("docFormat");
  const convertButton = document.getElementById("docConvert");
  const consentDialog = document.getElementById("docConsent");
  const consentCheck = document.getElementById("docConsentCheck");
  const consentContinue = document.getElementById("docConsentContinue");
  const consentCancel = document.getElementById("docConsentCancel");
  if (!fileInput || !format || !convertButton) return;

  let selectedFile = null;
  let pendingOnlineConversion = null;

  fileInput.addEventListener("change", () => {
    selectedFile = fileInput.files && fileInput.files[0] || null;
    if (!selectedFile) {
      showStatus("Hujjat tanlanmadi.");
      return;
    }
    const ext = selectedFile.name.toLowerCase().split(".").pop();
    if (!["docx", "pdf"].includes(ext)) {
      selectedFile = null;
      fileInput.value = "";
      showStatus("Faqat Word (.docx) va PDF (.pdf) fayllarini tanlang.", "error");
      return;
    }
    showStatus("Tanlandi: " + selectedFile.name + " · " + (selectedFile.size / 1024 / 1024).toFixed(2) + " MB");
  });

  convertButton.addEventListener("click", async () => {
    if (!selectedFile) {
      showStatus("Avval Word yoki PDF hujjatini tanlang.", "error");
      return;
    }
    const ext = selectedFile.name.toLowerCase().split(".").pop();
    const target = format.value;
    const needsOnline = (ext === "docx" && target === "pdf") || (ext === "pdf" && target === "docx");
    if (needsOnline) {
      pendingOnlineConversion = { ext, target };
      consentCheck.checked = false;
      consentDialog.showModal();
      return;
    }

    convertButton.disabled = true;
    convertButton.textContent = "Tayyorlanmoqda…";
    try {
      const base = safeBaseName(selectedFile.name);
      if (ext === "docx") {
        const from = document.getElementById("from").value;
        const to = document.getElementById("to").value;
        const result = await convertDocx(selectedFile, from, to);
        downloadBlob(result.blob, base + "_harfnoma.docx");
        showStatus("Tayyor: alohida DOCX nusxa yaratildi. " + result.changedNodes + " ta matn bo‘lagi ko‘rib chiqildi. " + result.warnings.join(" "), "success");
      } else {
        const copy = new Blob([await selectedFile.arrayBuffer()], { type: "application/pdf" });
        downloadBlob(copy, base + "_nusxa.pdf");
        showStatus("PDF faylning asl nusxasi o‘zgartirilmasdan alohida nusxa sifatida tayyorlandi.", "success");
      }
    } catch (error) {
      showStatus(error && error.message ? error.message : "Hujjatni qayta ishlashda xatolik yuz berdi.", "error");
    } finally {
      convertButton.disabled = false;
      convertButton.textContent = "Hujjatni tayyorlash";
    }
  });

  consentCancel.addEventListener("click", () => {
    pendingOnlineConversion = null;
    consentDialog.close();
  });
  consentContinue.addEventListener("click", () => {
    if (!consentCheck.checked) {
      showStatus("Davom etish uchun tashqi xizmatga yuborish roziligini belgilang.", "error");
      return;
    }
    consentDialog.close();
    pendingOnlineConversion = null;
    showStatus("Roziligingiz qayd etildi, ammo tashqi konvertatsiya xizmati hali ulanmagan. Maxfiyligingiz uchun hujjat hech qayerga yuborilmadi. Xizmat tanlanib, xavfsiz server sozlangach bu amal ishlaydi.", "warning");
  });
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", init, { once: true });
} else {
  init();
}
