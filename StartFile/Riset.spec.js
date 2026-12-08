const { chromium } = require("playwright");
const fs = require("fs");
const readline = require("readline");
const xlsx = require("xlsx");

(async () => {
  const rl = readline.createInterface({
    input: process.stdin,
    output: process.stdout,
  });

  const askQuestion = (query) => {
    return new Promise((resolve) => {
      rl.question(query, (answer) => resolve(answer));
    });
  };

  const namaFile = "profileFacebook";
  const lokasiFile = "C:\\Users\\Arya.rino02\\Documents\\AUTOMASI\\CSV";
  const csvPath = `${lokasiFile}\\${namaFile}.xlsx`;

  const dariBaris1 = await askQuestion("Chrome dari Baris : ");
  const hinggaBaris1 = await askQuestion("Chrome hingga baris : ");
  rl.close();

  const workbook = xlsx.readFile(csvPath);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];

  const startIndex1 = parseInt(dariBaris1) + 1;
  const endingIndex1 = parseInt(hinggaBaris1) + 1;

  // Helper function untuk membaca sel Excel secara aman
  const getCellValue = (cellAddress) =>
    sheet[cellAddress] ? sheet[cellAddress].v : "";

  // ====================================== START LOOPING ============================================================================
  for (let theIndex = startIndex1; theIndex <= endingIndex1; theIndex++) {
    const row = theIndex.toString();

    // Data Chrome & Foto Meta
    const profileChrome = getCellValue(`A${row}`);
    const namaProduct = getCellValue(`C${row}`);
    const hargaProduct = getCellValue(`D${row}`);
    const kategoriProduct = getCellValue(`E${row}`);
    const deskripsiProduct = getCellValue(`F${row}`);
    const kondisiProduct = getCellValue(`I${row}`);
    const labelProduct = getCellValue(`M${row}`);
    const sheetLokasiFoto = getCellValue(`V${row}`);
    const formatFoto = getCellValue(`U${row}`);

    const lokasiPosting = getCellValue(`O${row}`);

    // Kumpulkan nama file gambar ke dalam Array
    const rawImageNames = [
      getCellValue(`Q${row}`),
      getCellValue(`R${row}`),
      getCellValue(`S${row}`),
      getCellValue(`T${row}`),
    ];

    // Buat daftar path foto yang valid (non-kosong)
    const daftarFoto = rawImageNames
      .filter((imgName) => imgName !== "" && imgName !== undefined)
      .map((imgName) => `${sheetLokasiFoto}\\${imgName}.${formatFoto}`);

    // Validasi & Buat Folder User Data Directory
    const chromePath =
      "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe";
    const userDataDir = `C:\\Users\\Arya.rino02\\Documents\\AUTOMASI\\Profiles\\${profileChrome}`;

    if (!fs.existsSync(userDataDir)) {
      console.error("Folder userDataDir tidak ditemukan:", userDataDir);
      try {
        fs.mkdirSync(userDataDir, { recursive: true });
        console.log("Folder userDataDir berhasil dibuat:", userDataDir);
      } catch (err) {
        console.error("Gagal membuat folder userDataDir:", err.message);
        continue;
      }
    }

    // ========================== LAUNCH CHROME ================================
    const context1 = await chromium.launchPersistentContext(userDataDir, {
      headless: false,
      userAgent:
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
      // "Mozilla/5.0 (Linux; Android 7.0; SM-G925F Build/NRD90M; wv) AppleWebKit/534.30 (KHTML, like Gecko) Version/4.2 Chrome/102.0.5005.125 Mobile Safari/534.30",
      executablePath: chromePath,
      viewport: { width: 480, height: 720 },
      ignoreDefaultArgs: ["--enable-automation"], // Menghilangkan bar pemberitahuan "Chrome sedang dikontrol oleh perangkat lunak otomatis"
      args: [
        "--disable-blink-features=AutomationControlled", // Mencegah terdeteksinya navigator.webdriver
        "--no-sandbox",
        "--disable-setuid-sandbox",
        "--disable-infobars",
        "--start-maximized", // Membuka browser langsung dalam keadaan maximize (layar penuh)
        "--lang=id-ID,id;q=0.9,en-US;q=0.8,en;q=0.7", // Mengatur bahasa agar natural (Bahasa Indonesia)
      ],
    });

    const page1 = await context1.newPage();
    await page1.addInitScript(() => {
      Object.defineProperty(navigator, "webdriver", { get: () => false });
    });

    console.log(`Browser opened untuk baris: ${theIndex}`);

    await page1.goto("https://www.facebook.com/", {
      waitUntil: "load",
    });
    console.log("Telah TerBuka halaman inbox Facebook");
  }
})();
