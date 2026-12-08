const { chromium } = require("playwright");
const fs = require("fs");
const path = require("path");
const readline = require("readline");
const xlsx = require("xlsx");
const { execSync } = require("child_process");

// Fungsi untuk memunculkan pop-up File Explorer di Windows
function pilihFileExcel() {
  const psScript = `
    Add-Type -AssemblyName System.Windows.Forms
    $f = New-Object System.Windows.Forms.OpenFileDialog
    $f.InitialDirectory = [Environment]::GetFolderPath('MyDocuments')
    $f.Filter = "Excel Files (*.xlsx;*.xls)|*.xlsx;*.xls|All Files (*.*)|*.*"
    $f.Title = "Pilih File Excel Data Profile"
    if ($f.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
      Write-Output $f.FileName
    }
  `;

  try {
    // Encode script ke Base64 UTF-16LE agar aman dari konflik tanda kutip di CMD/Bash
    const encodedScript = Buffer.from(psScript, "utf16le").toString("base64");
    const result = execSync(
      `powershell -NoProfile -ExecutionPolicy Bypass -EncodedCommand ${encodedScript}`,
      { encoding: "utf-8" }
    ).trim();
    return result;
  } catch (err) {
    console.error("Error PowerShell:", err.message);
    return "";
  }
}

(async () => {
  console.log("Silakan pilih file Excel melalui jendela pop-up...");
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

  const getCellValue = (cellAddress) =>
    sheet[cellAddress] ? sheet[cellAddress].v : "";

  for (let theIndex = startIndex1; theIndex <= endingIndex1; theIndex++) {
    const row = theIndex.toString();

    const lokasiProfileChrome = getCellValue(`B${row}`);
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

    const rawImageNames = [
      getCellValue(`R${row}`),
      getCellValue(`S${row}`),
      getCellValue(`T${row}`),
      getCellValue(`U${row}`),
    ];

    const daftarFoto = rawImageNames
      .filter((imgName) => imgName !== "" && imgName !== undefined)
      .map((imgName) => `${sheetLokasiFoto}\\${imgName}.${formatFoto}`);

    const chromePath =
      "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe";
    const userDataDir = path.join(lokasiProfileChrome, profileChrome);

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

    const context1 = await chromium.launchPersistentContext(userDataDir, {
      headless: false,
      userAgent:
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
      executablePath: chromePath,
      viewport: { width: 480, height: 720 },
      ignoreDefaultArgs: ["--enable-automation"],
      args: [
        "--disable-blink-features=AutomationControlled",
        "--no-sandbox",
        "--disable-setuid-sandbox",
        "--disable-infobars",
        "--start-maximized",
        "--lang=id-ID,id;q=0.9,en-US;q=0.8,en;q=0.7",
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