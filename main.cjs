const { app, BrowserWindow } = require("electron");
const { spawn } = require("child_process");
const http = require("http");

let server;

function createWindow() {
  const win = new BrowserWindow({
    width: 1400,
    height: 900,
    webPreferences: {
      sandbox: true,
    },
  });

  // Retry logic แทน fixed delay
  function loadURL(attempt = 0) {
    if (attempt > 60) {
      console.error("❌ ไม่สามารถเชื่อมต่อ server หลัง 60 ครั้ง");
      return;
    }

    const req = http.get("http://localhost:3000", (res) => {
      if (res.statusCode === 200) {
        console.log("✅ Server พร้อมแล้ว โหลด UI...");
        win.loadURL("http://localhost:3000");
      } else {
        setTimeout(() => loadURL(attempt + 1), 200);
      }
    });

    req.on("error", () => {
      // Server ยังไม่พร้อม ลองอีกครั้ง
      setTimeout(() => loadURL(attempt + 1), 200);
    });

    req.end();
  }

  loadURL();

  win.webContents.on("crashed", () => {
    console.error("❌ Window crashed");
  });
}

app.whenReady().then(() => {
  console.log("🚀 เริ่มต้น Node.js server...");

  server = spawn("node", ["dist/server.cjs"], {
    env: {
      ...process.env,
      NODE_ENV: "production",
    },
    stdio: "inherit",
  });

  server.on("error", (err) => {
    console.error("❌ Server ล้มเหลว:", err);
    app.quit();
  });

  server.on("exit", (code) => {
    if (code !== 0) {
      console.error(`❌ Server หยุดทำงาน รหัส: ${code}`);
    }
  });

  // รอ 1 วินาทีให้ server ตั้งตัว
  setTimeout(() => {
    createWindow();
  }, 1000);
});

app.on("window-all-closed", () => {
  if (server) {
    console.log("🛑 ปิด server...");
    server.kill();
  }
  app.quit();
});