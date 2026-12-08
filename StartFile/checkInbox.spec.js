const { chromium } = require("playwright");
const fs = require("fs");
const readline = require("readline");
const xlsx = require("xlsx");
const { execSync } = require("child_process");

// Fungsi untuk memunculkan pop-up File Explorer (Windows)
function pilihFileExcel() {
  const psScript = `
    Add-Type -AssemblyName System.Windows.Forms
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = "Pilih File Excel Data Profile"
    $dialog.Filter = "Excel Files (*.xlsx;*.xls)|*.xlsx;*.xls|All Files (*.*)|*.*"
    $dialog.InitialDirectory = [Environment]::GetFolderPath("MyDocuments")
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
      Write-Output $dialog.FileName
    }
  `;
  const encodedCommand = Buffer.from(psScript, "utf16le").toString("base64");
  try {
    return execSync(`powershell -NoProfile -Sta -EncodedCommand ${encodedCommand}`, {
      encoding: "utf8",
    }).trim();
  } catch (err) {
    return "";
  }
}

(async () => {
  console.log("Membuka jendela File Explorer, silakan pilih file Excel...");
  const csvPath = pilihFileExcel();

  // Validasi jika user menutup/membatalkan pop-up File Explorer
  if (!csvPath) {
    console.log("Pemilihan file dibatalkan. Program dihentikan.");
    process.exit(0);
  }

  console.log(`File terpilih: ${csvPath}\n`);

  const rl = readline.createInterface({
    input: process.stdin,
    output: process.stdout,
  });

  const askQuestion = (query) => {
    return new Promise((resolve) => {
      rl.question(query, (answer) => resolve(answer));
    });
  };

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

    // Kolom B baru: Folder lokasi profile Chrome
    const folderLokasiProfile = getCellValue(`B${row}`);

    // Data Chrome & Foto Meta (semua bergeser naik 1 huruf dari B menjadi C, dst.)
    const profileChrome = getCellValue(`C${row}`);
    const namaProduct = getCellValue(`D${row}`);
    const hargaProduct = getCellValue(`E${row}`);
    const kategoriProduct = getCellValue(`F${row}`);
    const deskripsiProduct = getCellValue(`G${row}`);
    const kondisiProduct = getCellValue(`J${row}`);
    const labelProduct = getCellValue(`N${row}`);
    const sheetLokasiFoto = getCellValue(`W${row}`);
    const formatFoto = getCellValue(`V${row}`);

    const lokasiPosting = getCellValue(`P${row}`);

    // Kumpulkan nama file gambar ke dalam Array (Q-T menjadi R-U)
    const rawImageNames = [
      getCellValue(`R${row}`),
      getCellValue(`S${row}`),
      getCellValue(`T${row}`),
      getCellValue(`U${row}`),
    ];

    // Buat daftar path foto yang valid (non-kosong)
    const daftarFoto = rawImageNames
      .filter((imgName) => imgName !== "" && imgName !== undefined)
      .map((imgName) => `${sheetLokasiFoto}\\${imgName}.${formatFoto}`);

    // Validasi & Buat Folder User Data Directory menggunakan lokasi dari kolom B
    const chromePath =
      "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe";
    const userDataDir = `${folderLokasiProfile}\\${profileChrome}`;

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

    await page1.goto("https://www.facebook.com/messages", {
      waitUntil: "load",
    });
    console.log("Telah TerBuka halaman inbox Facebook");
  }
})();