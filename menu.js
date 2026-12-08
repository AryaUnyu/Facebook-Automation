const readline = require("readline");
const { spawn } = require("child_process");

const menus = {
  "1": { label: "Product", script: "product" },
  "2": { label: "Mobil",   script: "mobil" },
  "3": { label: "Login",   script: "login" },
  "4": { label: "Inbox",   script: "inbox" },
};

function tampilkanMenu() {
  console.log("\n==========================================");
  console.log("       PILIH MENU AUTOMASI YANG JALAN");
  console.log("==========================================");
  for (const [key, item] of Object.entries(menus)) {
    console.log(`  [${key}] ${item.label}`);
  }
  console.log("  [0] Keluar");
  console.log("==========================================");
}

const rl = readline.createInterface({
  input: process.stdin,
  output: process.stdout,
});

tampilkanMenu();

rl.question("Masukkan nomor pilihan (0-4): ", (jawaban) => {
  rl.close();
  const pilihan = jawaban.trim();

  if (pilihan === "0") {
    console.log("Keluar dari menu.");
    process.exit(0);
  }

  const selected = menus[pilihan];
  if (!selected) {
    console.log("Pilihan tidak valid! Silakan jalankan ulang perintah.");
    process.exit(1);
  }

  console.log(`\nMenjalankan menu: ${selected.label} (npm run ${selected.script})...\n`);

  // Jalankan npm run <script> dengan inherit stdio agar output & prompt script tetap terlihat
  const child = spawn("npm", ["run", selected.script], {
    stdio: "inherit",
    shell: true,
  });

  child.on("exit", (code) => {
    process.exit(code ?? 0);
  });
});