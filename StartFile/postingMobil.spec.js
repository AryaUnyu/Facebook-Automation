const { chromium } = require("playwright");
const fs = require("fs");
const readline = require("readline");
const xlsx = require("xlsx");
const { execSync } = require("child_process");

// Fungsi untuk memunculkan pop-up File Explorer bawaan Windows
function pilihFileExcel() {
  const psScript = `
    Add-Type -AssemblyName System.Windows.Forms
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = "Pilih File Excel Data Kendaraan"
    $dialog.Filter = "File Excel (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|Semua File (*.*)|*.*"
    $dialog.InitialDirectory = [Environment]::GetFolderPath('MyDocuments')
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
      Write-Output $dialog.FileName
    }
  `;

  try {
    // Encode ke Base64 UTF-16LE agar PowerShell mengeksekusi script dengan aman tanpa bentrok tanda kutip
    const encodedCommand = Buffer.from(psScript, "utf16le").toString("base64");
    const result = execSync(
      `powershell -NoProfile -Sta -EncodedCommand ${encodedCommand}`,
      { encoding: "utf8" }
    );
    return result.trim();
  } catch (err) {
    return "";
  }
}

(async () => {
  console.log("Membuka jendela File Explorer... Silakan pilih file Excel Anda.");
  const csvPath = pilihFileExcel();

  // Hentikan program jika user menekan Cancel atau menutup jendela explorer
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

  // ====================================== START LOOPING ============================================================================
  for (let theIndex = startIndex1; theIndex <= endingIndex1; theIndex++) {
    const row = theIndex.toString();

    const lokasiProfileChrome = getCellValue(`B${row}`); // Kolom B: Lokasi folder profile Chrome
    const profileChrome = getCellValue(`C${row}`);       // Sebelumnya B
    const sheetLokasiFoto = getCellValue(`V${row}`);     // Sebelumnya U
    const formatFoto = getCellValue(`U${row}`);          // Sebelumnya T

    const namaKendaraan = getCellValue(`D${row}`);       // Sebelumnya C
    const hargaKendaraan = getCellValue(`E${row}`);      // Sebelumnya D
    const deskripsiKendaraan = getCellValue(`F${row}`);  // Sebelumnya E
    const tipeKendaraan = getCellValue(`G${row}`);       // Sebelumnya F
    const tahunKendaraan = getCellValue(`H${row}`);      // Sebelumnya G
    const merkKendaraan = getCellValue(`I${row}`);       // Sebelumnya H
    const modelKendaraan = getCellValue(`J${row}`);      // Sebelumnya I
    const bodyStyle = getCellValue(`K${row}`);           // Sebelumnya J
    const color = getCellValue(`L${row}`);               // Sebelumnya K
    const transmission = getCellValue(`M${row}`);        // Sebelumnya L
    const bahanBakar = getCellValue(`N${row}`);          // Sebelumnya M
    const kilometer = getCellValue(`O${row}`);           // Sebelumnya N
    const lokasiPosting = getCellValue(`P${row}`);       // Sebelumnya O

    const rawImageNames = [
      getCellValue(`Q${row}`),
      getCellValue(`R${row}`),
      getCellValue(`S${row}`),
      getCellValue(`T${row}`),
    ];

    const daftarFoto = rawImageNames
      .filter((imgName) => imgName !== "" && imgName !== undefined)
      .map((imgName) => `${sheetLokasiFoto}\\${imgName}.${formatFoto}`);

    const chromePath =
      "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe";
    const userDataDir = `${lokasiProfileChrome}\\${profileChrome}`;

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
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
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

    await page1.goto("https://www.facebook.com/marketplace/create/vehicle", {
      waitUntil: "load",
    });
    console.log("Telah TerBuka halaman jual marketplace Facebook");

    try {
      await page1.getByLabel("Jenis Kendaraan").click();
      console.log("Pilih jenis kendaraan");
      await page1.waitForTimeout(509);
      await page1.getByText("Mobil/Truk").click();
      console.log("Mobil/Truk berhasil dipilih");
      await page1.waitForTimeout(509);
      await page1.waitForTimeout(750);
    } catch (error) {
      console.log("Jenis Mobil/Truk tidak ditemukan atau gagal diklik");
    }

    await page1.waitForTimeout(509);
    console.log("Mencoba masukkan file foto...");
    for (let i = 0; i < daftarFoto.length; i++) {
      const pathFoto = daftarFoto[i];
      console.log("coba klik foto");
      try {
        await page1.setInputFiles('input[type="file"]', pathFoto);
        console.log(`Foto ${i + 1} berhasil dimasukkan`);
        await page1.waitForTimeout(329);
      } catch (error) {
        console.log(`Gagal mengunggah Foto ${i + 1}:`, error.message);
      }
    }

    await page1.waitForTimeout(509);
    console.log("mencoba memasukkan tahun Kendaraan");
    try {
      await page1.getByLabel("Tahun").click();
      console.log("Pilih Tahun Kendaraan");
      await page1.waitForTimeout(509);
      await page1.getByText(tahunKendaraan).click();
      console.log("Tahun Kendaraan berhasil dimasukkan");
      await page1.waitForTimeout(900);
    } catch (error) {
      console.log("Tahun Kendaraan tidak ditemukan atau gagal dimasukkan");
    }

    await page1.waitForTimeout(509);
    console.log("mencoba memasukkan merk kendaraan");
    try {
      await page1.getByLabel("Merek").click();
      console.log("Pilih Merk Kendaraan");
      await page1.waitForTimeout(509);
      await page1.getByText(merkKendaraan).click();
      console.log("Merk Kendaraan berhasil dimasukkan");
      await page1.waitForTimeout(509);
      await page1.waitForTimeout(750);
    } catch (error) {
      console.log("Merk Kendaraan tidak ditemukan atau gagal dimasukkan");
    }

    await page1.waitForTimeout(509);
    console.log("mencoba memasukkan tipe body kendaraan");
    try {
      await page1.getByLabel("Tipe Body").click();
      console.log("Pilih Tipe Body Kendaraan");
      await page1.waitForTimeout(509);
      await page1.getByText(bodyStyle).click();
      console.log("Tipe Body Kendaraan berhasil dimasukkan");
      await page1.waitForTimeout(750);
    } catch (error) {
      console.log("Tipe Body Kendaraan tidak ditemukan atau gagal dimasukkan");
    }

    await page1.waitForTimeout(509);
    await page1.waitForTimeout(509);
    console.log("mencoba memasukkan Model Kendaraan");
    try {
      await page1
        .getByRole("textbox", { name: "Model" })
        .fill(modelKendaraan.toString());
      await page1.waitForTimeout(509);
      console.log("Model Kendaraan berhasil dimasukkan");
      await page1.waitForTimeout(750);
    } catch (error) {
      console.log("Model Kendaraan tidak ditemukan atau gagal dimasukkan");
    }

    await page1.waitForTimeout(509);
    console.log("mencoba memasukkan jarak tempuh");
    try {
      await page1
        .getByRole("textbox", { name: "Jarak Tempuh" })
        .fill(kilometer.toString());
      await page1.waitForTimeout(509);
      console.log("Jarak Tempuh berhasil dimasukkan");
      await page1.waitForTimeout(750);
    } catch (error) {
      console.log("Jarak Tempuh tidak ditemukan atau gagal dimasukkan");
    }

    await page1.waitForTimeout(1600);
    console.log("mencoba memasukkan harga kendaraan");
    try {
      await page1.getByRole("textbox", { name: "Harga" }).click();
      await page1
        .getByRole("textbox", { name: "Harga" })
        .type(hargaKendaraan.toString());
      await page1.waitForTimeout(509);
      console.log("Harga Kendaraan berhasil dimasukkan");
      await page1.waitForTimeout(750);
    } catch (error) {
      console.log("Harga Kendaraan tidak ditemukan atau gagal dimasukkan");
    }

    await page1.waitForTimeout(509);
    console.log("mencoba memasukkan deskripsi kendaraan");
    try {
      await page1
        .getByRole("textbox", { name: "Keterangan" })
        .fill(deskripsiKendaraan.toString());
      await page1.waitForTimeout(509);
      console.log("Deskripsi Kendaraan berhasil dimasukkan");
      await page1.waitForTimeout(750);
    } catch (error) {
      console.log("Deskripsi Kendaraan tidak ditemukan atau gagal dimasukkan");
    }

    await page1.waitForTimeout(509);
    console.log("coba klik tombol berikutnya");
    try {
      await page1.getByRole("button", { name: "Berikutnya" }).click();
      console.log("berhasil klik tombol berikutnya");
    } catch (error) {
      console.log("tidak dapat klik tombol berikutnya");
    }

    console.log(
      "Mencoba checklist ke semua group dengan kata mobil didalamnya"
    );

    try {
      const elements = page1.getByText(/mobil/i, { exact: false });

      // Maksimal menunggu 2 detik untuk menemukan elemen
      const count = await elements.count();

      if (count === 0) {
        console.log("Tidak ada group dengan kata mobil");
      } else {
        for (let i = 0; i < count; i++) {
          await elements.nth(i).click({ timeout: 2000 });
        }

        console.log("Berhasil checklist semua group dengan kata mobil");
      }
    } catch (error) {
      console.log("Gagal checklist: error atau group tidak tersedia");
    }

    await page1.waitForTimeout(900);
    console.log("coba klik tombol Terbitkan");
    try {
      await page1.getByRole("button", { name: "Terbitkan" }).click();
      console.log("berhasil klik tombol Terbitkan");
    } catch (error) {
      console.log("tidak dapat klik tombol Terbitkan");
    }

    await page1.waitForTimeout(509);
    await page1.waitForTimeout(6000);
    await context1.close();
    console.log(`Browser closed untuk baris: ${theIndex}`);
  }
})();