const { chromium } = require("playwright");
const fs = require("fs");
const path = require("path");
const readline = require("readline");
const { execSync } = require("child_process");
const xlsx = require("xlsx");

function pilihFolderPopup(
  deskripsi = "Pilih lokasi folder untuk menyimpan profile Chrome"
) {
  const psScript = `
    Add-Type -AssemblyName System.Windows.Forms;
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog;
    $dialog.Description = "${deskripsi.replace(/"/g, '""')}";
    $dialog.ShowNewFolderButton = $true;
    $result = $dialog.ShowDialog();
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
      Write-Output $dialog.SelectedPath;
    }
  `;

  const encodedCommand = Buffer.from(psScript, "utf16le").toString("base64");
  const selectedPath = execSync(
    `powershell -NoProfile -EncodedCommand ${encodedCommand}`,
    { encoding: "utf8" }
  ).trim();

  return selectedPath;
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

  const namaUser = await askQuestion("Nama User yang digunakan : ");
  const angkaTotalUser = await askQuestion("Total User yang digunakan : ");
  rl.close();

  console.log("Membuka jendela pop-up pemilihan lokasi folder...");
  const baseFolderProfile = pilihFolderPopup(
    "Pilih lokasi folder untuk menyimpan profile Chrome"
  );

  if (!baseFolderProfile) {
    console.log("Pemilihan folder dibatalkan. Program dihentikan.");
    process.exit(0);
  }

  console.log("Lokasi folder terpilih:", baseFolderProfile);

  const totalUser = parseInt(angkaTotalUser) + 1;

  const arrayProfile = [];
  for (let jumlahProfile = 1; jumlahProfile < totalUser; jumlahProfile++) {
    arrayProfile.push(namaUser + " " + jumlahProfile.toString());
  }


  for (
    let chromeProfile = 0;
    chromeProfile < arrayProfile.length;
    chromeProfile++
  ) {
    const profileChrome = arrayProfile[chromeProfile];
    const chromePath =
      "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe";
    const userDataDir = path.join(baseFolderProfile, profileChrome);

    if (!fs.existsSync(userDataDir)) {
      try {
        fs.mkdirSync(userDataDir, { recursive: true });
        console.log("Folder " + userDataDir + " BERHASIL DIBUAT");
      } catch (error) {
        console.log("Folder " + userDataDir + " GAGAL DIBUAT");
      }
    } else {
      console.log("Folder " + userDataDir + " Sudah Ada");
    }
  }

  process.exit(0);
})();
