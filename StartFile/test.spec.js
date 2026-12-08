const { chromium } = require("playwright");
const fs = require("fs");  
const path = require("path");
const readline = require("readline");
const xlsx = require("xlsx");
const { execFile } = require("child_process");

// Fungsi untuk memunculkan Pop-Up File Explorer Windows (Pilih File Excel)
function pilihFileExcel() {
  return new Promise((resolve, reject) => {
    const psScript = `
      Add-Type -AssemblyName System.Windows.Forms
      $dialog = New-Object System.Windows.Forms.OpenFileDialog
      $dialog.Title = "Pilih File Excel Data Product"
      $dialog.Filter = "Excel Files (*.xlsx;*.xls)|*.xlsx;*.xls|All Files (*.*)|*.*"
      $dialog.InitialDirectory = [Environment]::GetFolderPath("MyDocuments")
      if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        Write-Output $dialog.FileName
      }
    `;

    execFile(
      "powershell.exe",
      ["-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", psScript],
      (error, stdout) => {
        if (error) {
          reject(error);
          return;
        }
        resolve(stdout.trim());
      }
    );
  });
}

// (Opsional) Fungsi Pop-Up Pilih Folder Foto jika di Excel kolom V dikosongkan
function pilihFolderFoto() {
  return new Promise((resolve, reject) => {
    const psScript = `
      Add-Type -AssemblyName System.Windows.Forms
      $folder = New-Object System.Windows.Forms.FolderBrowserDialog
      $folder.Description = "Pilih Folder Tempat Menyimpan Foto Product"
      if ($folder.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        Write-Output $folder.SelectedPath
      }
    `;

    execFile(
      "powershell.exe",
      ["-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", psScript],
      (error, stdout) => {
        if (error) {
          reject(error);
          return;
        }
        resolve(stdout.trim());
      }
    );
  });
}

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

  console.log("Membuka File Explorer untuk memilih file Excel...");
  const csvPath = await pilihFileExcel();

  if (!csvPath || !fs.existsSync(csvPath)) {
    console.log("Tidak ada file Excel yang dipilih. Program dibatalkan.");
    rl.close();
    return;
  }

  console.log(`File Excel terpilih: ${csvPath}`);
  const excelDir = path.dirname(csvPath);

  // Tanya apakah ingin memilih folder foto default lewat pop-up (berguna jika di Excel kolom V kosong)
  const pilihFolderManual = await askQuestion(
    "Pilih folder foto via pop-up? (y = pilih folder / n = ikut kolom V di Excel): "
  );

  let defaultFolderFoto = "";
  if (pilihFolderManual.trim().toLowerCase() === "y") {
    defaultFolderFoto = await pilihFolderFoto();
    if (defaultFolderFoto) {
      console.log(`Folder foto terpilih: ${defaultFolderFoto}`);
    }
  }

  const dariBaris1 = await askQuestion("Chrome dari Baris : ");
  const hinggaBaris1 = await askQuestion("Chrome hingga baris : ");
  rl.close();

  const workbook = xlsx.readFile(csvPath);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];

  const startIndex1 = parseInt(dariBaris1) + 1;
  const endingIndex1 = parseInt(hinggaBaris1) + 1;

  const getCellValue = (cellAddress) =>
    sheet[cellAddress] ? sheet[cellAddress].v : "";

  // Deteksi lokasi Google Chrome secara dinamis di Windows
  const possibleChromePaths = [
    "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
    "C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe",
    path.join(
      process.env.LOCALAPPDATA || "",
      "Google\\Chrome\\Application\\chrome.exe"
    ),
  ];
  const chromePath =
    possibleChromePaths.find((p) => fs.existsSync(p)) ||
    "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe";

  // Folder Profiles otomatis dibuat di direktori kerja saat ini (sebelah script / .exe)
  const baseProfilesDir = path.join(process.cwd(), "Profiles");

  const processRow = async (theIndex) => {
    const row = theIndex.toString();

    const profileChrome = getCellValue(`B${row}`);
    const namaProduct = getCellValue(`C${row}`);
    const hargaProduct = getCellValue(`D${row}`);
    const kategoriProduct = getCellValue(`E${row}`);
    const deskripsiProduct = getCellValue(`F${row}`);
    const kondisiProduct = getCellValue(`I${row}`);
    const labelProduct = getCellValue(`M${row}`);
    const formatFoto = getCellValue(`U${row}`) || "jpg";
    const sheetLokasiFoto = getCellValue(`V${row}`);
    const lokasiPosting = getCellValue(`P${row}`);

    if (!profileChrome) {
      console.log(
        `Baris ${theIndex} tidak memiliki data profil Chrome, dilewati.`
      );
      return;
    }

    // Tentukan folder foto: prioritas pilihan pop-up -> kolom V Excel -> folder 'foto' di sebelah Excel
    let folderFotoAktif = defaultFolderFoto;
    if (!folderFotoAktif) {
      if (sheetLokasiFoto && fs.existsSync(sheetLokasiFoto)) {
        folderFotoAktif = sheetLokasiFoto;
      } else if (sheetLokasiFoto) {
        // Jika kolom V hanya berisi nama subfolder (misal: "foto"), gabungkan dengan folder Excel
        folderFotoAktif = path.join(excelDir, sheetLokasiFoto);
      } else {
        folderFotoAktif = path.join(excelDir, "foto");
      }
    }

    const rawImageNames = [
      getCellValue(`Q${row}`),
      getCellValue(`R${row}`),
      getCellValue(`S${row}`),
      getCellValue(`T${row}`),
    ];

    const daftarFoto = rawImageNames
      .filter((imgName) => imgName !== "" && imgName !== undefined)
      .map((imgName) => path.join(folderFotoAktif, `${imgName}.${formatFoto}`));

    const userDataDir = path.join(baseProfilesDir, profileChrome.toString());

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
        err.message
      );
      return;
    }

    const page = await context.newPage();
    await page.addInitScript(() => {
      Object.defineProperty(navigator, "webdriver", { get: () => false });
    });

    console.log(`Browser opened untuk baris: ${theIndex}`);

    try {
      await page.goto("https://www.facebook.com/marketplace/create/item", {
        waitUntil: "load",
      });
      console.log(
        `Baris ${theIndex}: Telah TerBuka halaman jual marketplace Facebook`
      );
      await page.waitForTimeout(1500);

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
        if (!fs.existsSync(pathFoto)) {
          console.log(`File foto tidak ditemukan: ${pathFoto}`);
          continue;
        }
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
    } catch (err) {
      console.error(`Terjadi kesalahan pada baris ${theIndex}:`, err.message);
    } finally {
      await context.close();
      console.log(`Browser closed untuk baris: ${theIndex}`);
    }
  };

  // Iterasi bertambah 3 (+3) setiap siklusnya untuk menjalankan 3 browser sekaligus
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

    // Menunggu 3 browser selesai sebelum berlanjut ke 3 baris berikutnya
    await Promise.all(tasks);
  }
})();