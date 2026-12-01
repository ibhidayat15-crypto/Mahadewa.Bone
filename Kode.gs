/**
 * ============================================================================
 * BACKEND GOOGLE APPS SCRIPT (Kode.gs) - KATALOG PERBANDINGAN MAHADEWA.ID
 * ============================================================================
 * Fitur:
 * 1. Membaca data produk Ready Stock (stok > 0) dari Google Sheets.
 * 2. Inisialisasi otomatis struktur Sheet "Produk" beserta data contoh awal.
 * 3. Update stok produk secara real-time dari panel Admin.
 * 4. Endpoint Tanya AI (terintegrasi Gemini API) berbasis stok yang tersedia.
 * 5. Mendukung deployment sebagai Web App (doGet & doPost) maupun google.script.run.
 * ============================================================================
 */

const SHEET_NAME = "Produk";
const DEFAULT_WA = "6281234567890";

/**
 * Fungsi utama saat Web App diakses via browser atau Fetch API (GET)
 * Parameter opsional: ?action=getProducts atau ?action=init
 */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "html";

    // Jika dipanggil sebagai JSON API untuk mengambil data produk
    if (action === "getProducts") {
      const products = getReadyStockProducts();
      return createJsonResponse({ status: "success", data: products });
    }

    // Jika ingin memaksa inisialisasi sheet dari URL
    if (action === "init") {
      setupInitialSheet();
      return createJsonResponse({ status: "success", message: "Sheet Produk berhasil diinisialisasi." });
    }

    // Default: Sajikan file HTML jika di-hosting langsung di Apps Script (Index.html)
    return HtmlService.createHtmlOutputFromFile("Index")
      .setTitle("Katalog Ready Stock & Perbandingan Produk - mahadewa.id")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag("viewport", "width=device-width, initial-scale=1.0");

  } catch (err) {
    return createJsonResponse({ status: "error", message: err.message });
  }
}

/**
 * Fungsi utama untuk menerima request POST (Update Stok / Tanya AI)
 */
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;

    if (action === "updateStock") {
      const result = updateProductStock(payload.id, payload.stock, payload.adminPin);
      return createJsonResponse(result);
    }

    if (action === "askAI") {
      const result = askAIRecommendation(payload.prompt);
      return createJsonResponse(result);
    }

    if (action === "addProduct") {
      const result = addNewProduct(payload.product, payload.adminPin);
      return createJsonResponse(result);
    }

    return createJsonResponse({ status: "error", message: "Action tidak dikenali." });
  } catch (err) {
    return createJsonResponse({ status: "error", message: err.message });
  }
}

/**
 * Mengambil seluruh produk yang Ready Stock (stok > 0) dari Google Sheets
 * Dapat dipanggil langsung dari frontend via `google.script.run.getReadyStockProducts()`
 */
function getReadyStockProducts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  // Otomatis buat sheet dan isi data awal jika belum ada
  if (!sheet) {
    setupInitialSheet();
    sheet = ss.getSheetByName(SHEET_NAME);
  }

  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  const products = [];
  // Mulai dari baris indeks 1 (melewati header baris 0)
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const stock = Number(row[3]) || 0;

    // Hanya tampilkan produk dengan stok > 0 (Ready Stock)
    if (stock > 0 && row[0]) {
      products.push({
        id: String(row[0]).trim(),
        name: String(row[1]).trim(),
        category: String(row[2]).trim().toUpperCase(),
        stock: stock,
        waNumber: String(row[4] || DEFAULT_WA).trim(),
        shortDesc: String(row[5] || "").trim(),
        imageUrl: String(row[6] || "").trim(), // Bisa diisi URL gambar atau kode SVG ('powerstation', 'nvme', dll)
        specs: {
          layarDimensi: String(row[7] || "-").trim(),
          performaChipset: String(row[8] || "-").trim(),
          kameraKonektivitas: String(row[9] || "-").trim(),
          bateraiDaya: String(row[10] || "-").trim(),
          fiturUnggulan: String(row[11] || "-").trim(),
          kelebihanUtama: String(row[12] || "-").trim(),
          catatanKekurangan: String(row[13] || "-").trim()
        }
      });
    }
  }

  return products;
}

/**
 * Memperbarui jumlah stok produk berdasarkan ID
 * Set Script Property 'ADMIN_PIN' di Project Settings jika ingin mengaktifkan validasi PIN
 */
function updateProductStock(productId, newStock, adminPin) {
  const savedPin = PropertiesService.getScriptProperties().getProperty("ADMIN_PIN");
  if (savedPin && adminPin !== savedPin) {
    return { status: "error", message: "PIN Admin salah!" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) return { status: "error", message: "Sheet Produk tidak ditemukan." };

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(productId).trim()) {
      const updatedValue = Math.max(0, Number(newStock));
      sheet.getRange(i + 1, 4).setValue(updatedValue); // Kolom ke-4 adalah Stok
      return {
        status: "success",
        message: "Stok berhasil diperbarui",
        id: productId,
        stock: updatedValue
      };
    }
  }

  return { status: "error", message: "ID Produk tidak ditemukan." };
}

/**
 * Menambahkan produk baru ke Google Sheets dari Panel Admin
 */
function addNewProduct(product, adminPin) {
  const savedPin = PropertiesService.getScriptProperties().getProperty("ADMIN_PIN");
  if (savedPin && adminPin !== savedPin) {
    return { status: "error", message: "PIN Admin salah!" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || setupInitialSheet();

  const newRow = [
    product.id || "prod-" + new Date().getTime(),
    product.name || "Produk Baru",
    (product.category || "AKSESORIS").toUpperCase(),
    Number(product.stock) || 1,
    product.waNumber || DEFAULT_WA,
    product.shortDesc || "",
    product.imageUrl || "laptop",
    product.specs?.layarDimensi || "-",
    product.specs?.performaChipset || "-",
    product.specs?.kameraKonektivitas || "-",
    product.specs?.bateraiDaya || "-",
    product.specs?.fiturUnggulan || "-",
    product.specs?.kelebihanUtama || "-",
    product.specs?.catatanKekurangan || "-"
  ];

  sheet.appendRow(newRow);
  return { status: "success", message: "Produk baru berhasil ditambahkan!" };
}

/**
 * Asisten AI Rekomendasi Unit Ready Stock menggunakan Gemini API
 * Simpan API Key di: Project Settings -> Script Properties -> GEMINI_API_KEY
 */
function askAIRecommendation(userPrompt) {
  const readyProducts = getReadyStockProducts();
  if (readyProducts.length === 0) {
    return {
      status: "success",
      explanation: "Mohon maaf, saat ini belum ada unit yang berstatus Ready Stock di gudang kami.",
      recommendedIds: []
    };
  }

  const apiKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  
  // Jika GEMINI_API_KEY belum diatur di Script Properties, gunakan pencocokan kata kunci cerdas
  if (!apiKey) {
    return localFallbackRecommendation(userPrompt, readyProducts);
  }

  const catalogContext = readyProducts.map(p =>
    `ID: ${p.id} | Nama: ${p.name} | Kategori: ${p.category} | Stok: ${p.stock} | Deskripsi: ${p.shortDesc} | Kelebihan: ${p.specs.kelebihanUtama}`
  ).join("\n");

  const systemInstruction = `Kamu adalah asisten penjualan ahli di toko komputer & elektronik mahadewa.id.
Tugasmu adalah merekomendasikan maksimal 3 produk yang PALING SESUAI dengan kebutuhan pelanggan HANYA dari daftar Ready Stock berikut:
${catalogContext}

Balas HANYA dalam format JSON valid tanpa markdown backticks dengan struktur:
{
  "recommendedIds": ["id_produk_1", "id_produk_2"],
  "explanation": "Penjelasan singkat 2-3 kalimat dalam bahasa Indonesia yang ramah dan persuasif mengapa produk tersebut cocok."
}`;

  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${apiKey}`;
  const payload = {
    contents: [{
      parts: [{ text: `${systemInstruction}\n\nKebutuhan Pelanggan: ${userPrompt}` }]
    }],
    generationConfig: {
      temperature: 0.3,
      responseMimeType: "application/json"
    }
  };

  try {
    const response = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const json = JSON.parse(response.getContentText());
    const rawText = json?.candidates?.[0]?.content?.parts?.[0]?.text;

    if (rawText) {
      const parsed = JSON.parse(rawText);
      return {
        status: "success",
        recommendedIds: parsed.recommendedIds || [],
        explanation: parsed.explanation || "Berikut adalah rekomendasi unit Ready Stock terbaik untuk Anda."
      };
    }
  } catch (e) {
    // Jika terjadi gangguan API, fallback otomatis ke mesin lokal
  }

  return localFallbackRecommendation(userPrompt, readyProducts);
}

/**
 * Fallback rekomendasi lokal jika GEMINI_API_KEY belum diisi
 */
function localFallbackRecommendation(prompt, products) {
  const q = String(prompt).toLowerCase();
  const keywords = q.split(/\s+/).filter(w => w.length > 3);

  const scored = products.map(p => {
    const fullText = `${p.name} ${p.category} ${p.shortDesc} ${p.specs.fiturUnggulan} ${p.specs.kelebihanUtama}`.toLowerCase();
    let score = 0;
    keywords.forEach(kw => {
      if (fullText.includes(kw)) score += 1;
    });
    return { id: p.id, name: p.name, score: score };
  });

  scored.sort((a, b) => b.score - a.score);
  const topIds = scored.slice(0, 3).map(item => item.id);
  const topNames = scored.slice(0, 3).map(item => item.name).join(", ");

  return {
    status: "success",
    recommendedIds: topIds,
    explanation: `Berdasarkan ketersediaan stok saat ini di mahadewa.id, kami merekomendasikan: ${topNames} yang paling sesuai dengan kriteria kebutuhan Anda.`
  };
}

/**
 * Membuat struktur Header Google Sheets dan mengisi data awal otomatis
 */
function setupInitialSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  } else {
    sheet.clear();
  }

  const headers = [
    "ID",
    "Nama Produk",
    "Kategori",
    "Stok",
    "No WhatsApp",
    "Deskripsi Singkat",
    "Gambar / Kode SVG",
    "Layar & Dimensi",
    "Performa & Chipset",
    "Kamera & Konektivitas",
    "Baterai & Daya",
    "Fitur Unggulan",
    "Kelebihan Utama",
    "Catatan / Kekurangan"
  ];

  const initialRows = [
    [
      "jete-ps300",
      "Powerstation jete PS300",
      "AKSESORIS",
      1,
      "6281234567890",
      "Stasiun daya portabel JETE PS300 berkapasitas 296Wh dengan output AC 300W (600W Surge), baterai LiFePO4...",
      "powerstation",
      "Layar LCD Digital Cerdas (Persentase Baterai, Input/Output Watt, Estimasi Waktu)",
      "Pure Sine Wave Inverter + Smart BMS Protection • 300W Rated (600W Peak)",
      "Kipas Pendingin Pintar Otomatis + Lampu LED Darurat 3 Mode (Terang, Redup, SOS)",
      "296 Wh (92.500 mAh @3.2V) LiFePO4 Battery (>3000 Siklus Pengisian)",
      "Baterai Aman & Awet LiFePO4 (3000+ Siklus), Output AC Pure Sine Wave 300W, USB-C PD 60W + 2x USB-A QC 18W + DC Car Port, Pengisian Via Listrik PLN, Mobil & Panel Surya, Bobot Ringan 3,5 kg",
      "Menggunakan sel baterai LiFePO4 yang tahan lebih dari 3000 siklus, gelombang listrik Pure Sine Wave aman untuk laptop/kamera, serta bobot ringan 3,5 kg",
      "Daya output AC kontinu maksimal 300W sehingga tidak dapat menjalankan peralatan pemanas berdaya besar seperti penanak nasi atau ketel listrik"
    ],
    [
      "wd-sn550-250",
      "WD SSD 250Gb SN550 M2 NVMe",
      "HARDISK",
      1,
      "6281234567890",
      "SSD NVMe legendaris WD Blue SN550 250GB dengan kontroler in-house Western Digital berkecepatan baca...",
      "nvme",
      "-",
      "Western Digital In-House PCIe Gen3 ×4 Controller + 96-Layer 3D TLC NAND + HMB",
      "-",
      "Daya dari Slot M.2 Socket 3 PCIe (3.3V DC)",
      "Kapasitas 250GB, Form Factor M.2 2280 Single-Sided, Kecepatan Baca hingga 2.400 MB/s & Tulis hingga 950 MB/s, Suhu Operasi Sangat Dingin, Garansi 5 Tahun",
      "Kontroler in-house Western Digital menjaga suhu tetap sangat dingin sekaligus mempertahankan kecepatan stabil bahkan saat cache SLC penuh",
      "Merupakan generasi PCIe Gen3 yang telah diteruskan oleh seri SN570 dan SN580"
    ],
    [
      "wd-ssd-120",
      "WD SSD 120Gb",
      "HARDISK",
      2,
      "6281234567890",
      "SSD internal 2.5 inci SATA III 120GB WD Green yang ringan, tahan guncangan, dan hemat energi untuk upgrade PC...",
      "sata",
      "-",
      "SATA III 6Gb/s Controller + WD 3D NAND + SLC Caching",
      "-",
      "Daya dari Konektor SATA Power 5V DC (Active Power Sangat Rendah ~2.8W)",
      "Kapasitas 120GB, Form Factor 2.5 Inci (7mm), Kecepatan Baca hingga 545 MB/s, Pemantauan WD SSD Dashboard, Tahan Guncangan, Garansi Resmi 3 Tahun",
      "Instalasi plug-and-play mudah dengan dukungan perangkat lunak pemantau WD SSD Dashboard dan jaminan garansi resmi 3 tahun",
      "Tidak memiliki DRAM cache fisik sehingga kecepatan tulis turun setelah cache SLC kecilnya terisi penuh"
    ]
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight("bold")
    .setBackground("#bd1e1e")
    .setFontColor("#ffffff");

  sheet.getRange(2, 1, initialRows.length, headers.length).setValues(initialRows);
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);

  return sheet;
}

/**
 * Helper untuk mengembalikan response JSON standar
 */
function createJsonResponse(dataObj) {
  return ContentService
    .createTextOutput(JSON.stringify(dataObj))
    .setMimeType(ContentService.MimeType.JSON);
}