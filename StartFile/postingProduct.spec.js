const { chromium } = require("playwright");
const fs = require("fs");
const readline = require("readline");
const xlsx = require("xlsx");
const { execSync } = require("child_process");

// Fungsi untuk memunculkan pop-up File Explorer Windows
const pilihFileExcel = () => {
  const psScript = `
    Add-Type -AssemblyName System.Windows.Forms;
    $f = New-Object System.Windows.Forms.OpenFileDialog;
    $f.Title = 'Pilih File Excel Produk';
    $f.Filter = 'Excel Files (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|All Files (*.*)|*.*';
    $f.InitialDirectory = [Environment]::GetFolderPath('MyDocuments');
    if ($f.ShowDialog() -eq 'OK') { Write-Output $f.FileName }
  `;

  try {
    // Mengubah script ke Base64 agar aman dari masalah karakter kutip/spasi di terminal
    const encodedCommand = Buffer.from(psScript, "utf16le").toString("base64");
    const result = execSync(
      `powershell -NoProfile -Sta -EncodedCommand ${encodedCommand}`,
      { encoding: "utf-8" }
    ).trim();

    return result;
  } catch (error) {
    return "";
  }
};

(async () => {
  console.log("Membuka jendela File Explorer, silakan pilih file Excel...");
  const csvPath = pilihFileExcel();

  // Validasi jika user menutup jendela tanpa memilih file (Cancel)
  if (!csvPath || !fs.existsSync(csvPath)) {
    console.log("Tidak ada file yang dipilih. Program dihentikan.");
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

  const processRow = async (theIndex) => {
    const row = theIndex.toString();

    const sheetLokasiProfile = getCellValue(`B${row}`);

    const profileChrome = getCellValue(`C${row}`);
    const namaProduct = getCellValue(`D${row}`);
    const hargaProduct = getCellValue(`E${row}`);
    const kategoriProduct = getCellValue(`F${row}`);
    const deskripsiProduct = getCellValue(`G${row}`);
    const kondisiProduct = getCellValue(`J${row}`);
    const labelProduct = getCellValue(`N${row}`);
    const lokasiPosting = getCellValue(`Q${row}`);
    const formatFoto = getCellValue(`V${row}`);
    const sheetLokasiFoto = getCellValue(`W${row}`);

    if (!profileChrome) {
      console.log(
        `Baris ${theIndex} tidak memiliki data profil Chrome, dilewati.`,
      );
      return;
    }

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

    const baseProfileDir =
      sheetLokasiProfile ||
      "C:\\Users\\Arya.rino02\\Documents\\AUTOMASI\\Profiles";
    const userDataDir = `${baseProfileDir}\\${profileChrome}`;

    if (!fs.existsSync(userDataDir)) {
      try {
        fs.mkdirSync(userDataDir, { recursive: true });
      } catch (err) {
        console.error("Gagal membuat folder userDataDir:", err.message);
        return;
      }
    }

    let context;
    try {
      context = await chromium.launchPersistentContext(userDataDir, {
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
    } catch (err) {
      console.error(
        `Gagal membuka browser untuk baris ${theIndex}:`,
        err.message,
      );
      return;
    }

    const page = await context.newPage();
    await page.addInitScript(() => {
      Object.defineProperty(navigator, "webdriver", { get: () => false });
    });

    console.log(`Browser opened untuk baris: ${theIndex}`);

    try {
      await page.goto("https://web.facebook.com/marketplace/create/item", {
        waitUntil: "load",
      });
      console.log(
        `Baris ${theIndex}: Telah TerBuka halaman jual marketplace Facebook`,
      );
      await page.waitForTimeout(750);
      await page.waitForTimeout(750);

      console.log(`Baris ${theIndex}: Coba Klik Kategori Product`);
      await page.waitForTimeout(750);
      try {
        await page.getByRole("combobox", { name: "Kategori" }).click();
        console.log(`Baris ${theIndex}: SUKSES klik kategori`);
      } catch {
        console.log(`Baris ${theIndex}: Gagal klik kategori`);
      }

      await page.waitForTimeout(509);
      try {
        await page.getByText(kategoriProduct, { exact: true }).click();
        console.log(kategoriProduct + " berhasil dipilih");
      } catch {
        console.log("gagal memilih kategori");
      }

      console.log("Klik Kondisi Product");
      await page.waitForTimeout(750);
      try {
        await page.getByLabel("Kondisi").click();
      } catch (error) {
        console.log("Kondisi Product gagal diklik");
      }
      await page.waitForTimeout(509);
      try {
        console.log(" coba Pilih Kondisi Product " + kondisiProduct);
        console.log("ketik Kondisi Product");
        await page.keyboard.type(kondisiProduct);
        await page.waitForTimeout(509);
        await page.keyboard.press("Enter");
        console.log("Kondisi berhasil dipilih");
      } catch (error) {
        console.log("gagal memilih Kondisi Product");
      }

      await page.waitForTimeout(509);
      console.log("Mencoba masukkan file foto...");
      for (let i = 0; i < daftarFoto.length; i++) {
        const pathFoto = daftarFoto[i];
        try {
          await page.setInputFiles('input[type="file"]', pathFoto);
          console.log(`Foto ${i + 1} berhasil dimasukkan`);
        } catch (error) {
          console.log(`Gagal mengunggah Foto ${i + 1}:`, error.message);
        }
        await page.waitForTimeout(229);
      }

      await page.waitForTimeout(509);
      try {
        await page
          .getByRole("textbox", { name: "Judul" })
          .fill(namaProduct.toString());
        console.log("Nama Product berhasil dimasukkan");
      } catch (error) {
        console.log("Nama Product gagal dimasukkan");
      }

      await page.waitForTimeout(309);
      try {
        await page.getByRole("textbox", { name: "Harga" }).click();
        await page
          .getByRole("textbox", { name: "Harga" })
          .type(hargaProduct.toString());
        console.log("Harga Product berhasil dimasukkan");
      } catch (error) {
        console.log("Harga Product tidak ditemukan atau gagal dimasukkan");
      }

      try {
        await page
          .getByRole("textbox", { name: "Keterangan" })
          .fill(deskripsiProduct.toString());
        console.log("Deskripsi Product berhasil dimasukkan");
      } catch (error) {
        console.log("Deskripsi Product tidak ditemukan atau gagal dimasukkan");
      }

      try {
        await page.getByRole("textbox", { name: "Label produk" }).click();
        await page
          .getByRole("textbox", { name: "Label produk" })
          .type(labelProduct.toString());
        await page.keyboard.press("Enter");
        console.log("Label Product berhasil dimasukkan");
        await page.waitForTimeout(750);
      } catch (error) {
        console.log("Label Product tidak ditemukan atau gagal dimasukkan");
      }

      try {
        await page.getByLabel("Lokasi").click();
        await page.getByLabel("Lokasi").fill(lokasiPosting);
        await page.waitForTimeout(500);
        await page
          .locator("li")
          .filter({ hasText: lokasiPosting })
          .first()
          .click();
      } catch (error) {
        console.log("Lokasi Posting tidak ditemukan atau gagal dimasukkan");
      }

      try {
        await page.getByRole("button", { name: "Berikutnya" }).click();
        console.log("berhasil klik tombol berikutnya");
      } catch (error) {
        console.log("tidak dapat klik tombol berikutnya");
      }

      await page.waitForTimeout(900);
      try {
        await page.getByRole("button", { name: "Terbitkan" }).click();
        console.log("berhasil klik tombol Terbitkan");
      } catch (error) {
        console.log("tidak dapat klik tombol Terbitkan");
      }

      await page.waitForTimeout(6500);
      await context.close();
      console.log(`Browser closed untuk baris: ${theIndex}`);
    } catch (err) {
      console.error(`Terjadi kesalahan pada baris ${theIndex}:`, err.message);
    }
  };

  for (let theIndex = startIndex1; theIndex <= endingIndex1; theIndex += 3) {
    const baris1 = theIndex;
    const baris2 = theIndex + 1;
    const baris3 = theIndex + 2;
    const tasks = [];

    if (baris1 <= endingIndex1) {
      console.log(`\n--- Memulai eksekusi simultan untuk Baris ${baris1} ---`);
      tasks.push(processRow(baris1));
    }

    if (baris2 <= endingIndex1) {
      console.log(`--- Memulai eksekusi simultan untuk Baris ${baris2} ---`);
      tasks.push(processRow(baris2));
    }

    if (baris3 <= endingIndex1) {
      console.log(`--- Memulai eksekusi simultan untuk Baris ${baris3} ---`);
      tasks.push(processRow(baris3));
    }

    await Promise.all(tasks);
  }
})();