import express from "express";
import path from "path";
import fs from "fs";
import { createServer as createViteServer } from "vite";
import multer from "multer";
import * as xlsxModule from "xlsx";
const xlsx: any = (xlsxModule as any).default || xlsxModule;
import mysql from "mysql2/promise";

const app = express();
const PORT = 3000;

app.use(express.json());

// Set up file uploads
const upload = multer({ dest: "uploads/" });

// Interfaces for our state
interface PartMaster {
  id: number;
  part_number: string;
  part_name: string;
  dia?: string;
  description?: string;
  type?: string; // "BOI" or "Non-BOI"
  density?: number; // Density M.ต่อKg.
  kg_per_meter: number;
  status: string;
  created_at: string;
}

interface SapStock {
  id: number;
  part_number: string;
  stock_sap: number;
  sloc: string;
  adjust_in_sap: number;
  import_date: string;
  sap_month?: string;
  sap_year?: string;
}

interface ScannedItem {
  id: number;
  part_number: string;
  box_type: string;
  meter_value: number;
  weight_value: number;
  department: string;
  scan_month: string;
  scan_year: string;
  scanned_at: string;
  source?: string;
  employee_id?: string;
}

interface DBStorage {
  part_master: PartMaster[];
  sap_stock: SapStock[];
  scanned_items: ScannedItem[];
  db_connection?: {
    host?: string;
    port?: number;
    user?: string;
    password?: string;
    database?: string;
  };
}

const dbFile = path.join(process.cwd(), "twisttubestock_db.json");
let dbData: DBStorage = {
  part_master: [],
  sap_stock: [],
  scanned_items: [],
  db_connection: {
    host: "127.0.0.1",
    port: 3306,
    user: "root",
    password: "",
    database: "twisttubestock"
  }
};

// Initial Seeds matching actual Excel screenshots
const seedParts: PartMaster[] = [];

const todayStr = new Date().toISOString().split("T")[0];
const seedSap: any[] = [];

const seedScans: any[] = [];

// Load Database from disk or initialize with seed
function loadDatabase() {
  try {
    if (fs.existsSync(dbFile)) {
      const fileContent = fs.readFileSync(dbFile, "utf-8");
      dbData = JSON.parse(fileContent);
      if (!dbData.part_master) {
        dbData.part_master = [];
      }
      if (!dbData.sap_stock) {
        dbData.sap_stock = [];
      }
      if (!dbData.scanned_items) {
        dbData.scanned_items = [];
      }
      if (!dbData.db_connection) {
        dbData.db_connection = {
          host: "127.0.0.1",
          port: 3306,
          user: "root",
          password: "",
          database: "twisttubestock"
        };
      }
      saveDatabase();
      console.log("Database file loaded and seeded successfully:", dbFile);
    } else {
      dbData = {
        part_master: seedParts,
        sap_stock: seedSap,
        scanned_items: seedScans,
        db_connection: {
          host: "127.0.0.1",
          port: 3306,
          user: "root",
          password: "",
          database: "twisttubestock"
        }
      };
      saveDatabase();
      console.log("Database initialized with seed data.");
    }
  } catch (err: any) {
    console.error("Failed to load / parse database file:", err.message);
    // fallback if content invalid
    dbData = {
      part_master: seedParts,
      sap_stock: seedSap,
      scanned_items: seedScans,
      db_connection: {
        host: "127.0.0.1",
        port: 3306,
        user: "root",
        password: "",
        database: "twisttubestock"
      }
    };
  }
}

function saveDatabase() {
  try {
    fs.writeFileSync(dbFile, JSON.stringify(dbData, null, 2), "utf-8");
  } catch (err: any) {
    console.error("Failed to save database state to disk:", err.message);
  }
}

// Initial DB Boot
loadDatabase();

/**
 * Endpoint to fetch live inventory counts summary.
 * Filters by month, year, and department if supplied.
 */
app.get("/api/summary", (req, res) => {
  const { month, year, department } = req.query as { month?: string; year?: string; department?: string };

  const results = dbData.part_master.map(pm => {
    // Filter scanned items matching specified parameters
    const matchingScans = dbData.scanned_items.filter(si => {
      const pmNorm = String(pm.part_number || "").trim().toLowerCase();
      const siNorm = String(si.part_number || "").trim().toLowerCase();
      if (siNorm !== pmNorm) return false;
      if (month && si.scan_month !== month) return false;
      if (year && si.scan_year !== year) return false;
      if (department && si.department !== department) return false;
      return true;
    });

    const full_box_count = matchingScans.filter(s => s.box_type === "FULL").length;
    const weight_box_count = matchingScans.filter(s => s.box_type === "WEIGHT").length;
    const total_box_count = matchingScans.length;

    let actual_count = 0;
    matchingScans.forEach(s => {
      if (s.box_type === "FULL") {
        actual_count += s.meter_value || 0;
      } else if (s.box_type === "WEIGHT") {
        const kg_per_m = pm.kg_per_meter || 1.0;
        actual_count += (s.weight_value || 0) * kg_per_m;
      }
    });

    // SLoc Mapping: Supports custom exact SLoc values (like 0127, 0124) or fallbacks
    const typeStr = String(pm.type || "").trim();
    let defaultSloc = "0127";
    if (typeStr) {
      if (typeStr.toLowerCase().includes("non") || typeStr.toLowerCase().includes("noi") || typeStr.includes("ไม่") || typeStr === "0124") {
        defaultSloc = "0124";
      } else if (typeStr === "0127") {
        defaultSloc = "0127";
      } else {
        defaultSloc = typeStr;
      }
    }

     // Find SAP stock that matches both part_number AND the requested month & year
     const exactRecord = dbData.sap_stock.find(s => 
       s.part_number === pm.part_number && 
       (!month || s.sap_month === month) && 
       (!year || s.sap_year === year)
     );
 
     // Fallback to locate SLoc from any period so they don't have to re-key it
     const anyPeriodRecord = dbData.sap_stock.find(s => s.part_number === pm.part_number);
 
     const ss = exactRecord || {
       stock_sap: 0,
       sloc: anyPeriodRecord ? anyPeriodRecord.sloc : defaultSloc,
       adjust_in_sap: 0
     };

    return {
      part_number: pm.part_number,
      part_name: pm.part_name,
      dia: pm.dia || "Φ5",
      type: pm.type || "BOI",
      density: pm.density || 0,
      kg_per_meter: pm.kg_per_meter,
      description: pm.description || "",
      full_box_count,
      weight_box_count,
      total_box_count,
      actual_count,
      stock_sap: ss.stock_sap || 0,
      sloc: ss.sloc || defaultSloc,
      adjust_in_sap: ss.adjust_in_sap || 0
    };
  });

  res.json({ success: true, data: results });
});

/**
 * Fetch dynamic filters (distinct departments, months, years) to populate dropdowns.
 */
app.get("/api/filters", (req, res) => {
  const depts = Array.from(new Set(dbData.scanned_items.map(s => s.department).filter(Boolean)));
  const months = Array.from(new Set(dbData.scanned_items.map(s => s.scan_month).filter(Boolean)));
  const years = Array.from(new Set(dbData.scanned_items.map(s => s.scan_year).filter(Boolean)));

  res.json({
    departments: depts.length > 0 ? depts : ["TT2420F"],
    months: months.length > 0 ? months : ["06"],
    years: years.length > 0 ? years : ["2026"]
  });
});

/**
 * Endpoint to import Conversion & Part No Table
 * Reads Sheet "Conversion table" or falls back to Sheet 0
 */
app.post("/api/import-conversion", upload.single("file"), (req, res) => {
  if (!req.file) {
    return res.status(400).json({ success: false, error: "กรุณาเลือกไฟล์ Excel" });
  }

  try {
    const filePath = req.file.path;
    const workbook = xlsx.readFile(filePath);
    
    // Search sheet called "conversion table" or similar case-insensitive. Fall back to sheet 0.
    const conversionSheetName = workbook.SheetNames.find(
      name => name.toLowerCase().replace(/\s/g, "") === "conversiontable" || name.toLowerCase().includes("conversion")
    ) || workbook.SheetNames[0];

    const sheet = workbook.Sheets[conversionSheetName];
    if (!sheet) {
      return res.status(400).json({ success: false, error: "ไม่พบ Sheet 'Conversion table' ในไฟล์" });
    }

    const rawData = xlsx.utils.sheet_to_json(sheet) as any[];
    if (rawData.length === 0) {
      return res.status(400).json({ success: false, error: "ไม่พบข้อมูลใน Sheet Conversion table" });
    }

    let successCount = 0;
    
    for (const row of rawData) {
      let partNum = "";
      let partName = "";
      let dia = "";
      let description = "";
      let type = "BOI";
      let density = 0;
      let kgPerMeter = 0;

      for (const key of Object.keys(row)) {
        const normKey = key.toLowerCase().replace(/[\s\.\_\/\(\)]/g, "");
        if (normKey === "codepartno" || normKey === "partno" || normKey === "partnumber" || normKey === "code" || normKey.includes("partno")) {
          partNum = String(row[key]).trim();
        } else if (normKey === "partname" || normKey === "name" || normKey === "partdesc" || normKey.includes("partname") || normKey.includes("name")) {
          partName = String(row[key]).trim();
        } else if (normKey === "dia" || normKey === "diameter" || normKey.includes("dia")) {
          dia = String(row[key]).trim();
        } else if (normKey === "description" || normKey === "desc" || normKey.includes("desc") || normKey === "model") {
          description = String(row[key]).trim();
        } else if (
          normKey === "type" || 
          normKey === "boi" || 
          normKey.includes("boi") || 
          normKey.includes("type") || 
          normKey.includes("sloc") || 
          normKey === "density" || 
          normKey.includes("density")
        ) {
          const rawVal = String(row[key]).trim();
          // If rawVal looks like an SLoc (e.g. 4 letters/numbers, "0127") or benefits label (BOI, Non-BOI)
          if (rawVal.toUpperCase().includes("BOI") || rawVal.toUpperCase().includes("NON") || isNaN(Number(rawVal)) || rawVal.length === 4) {
            type = rawVal;
          } else {
            density = parseFloat(rawVal) || 0;
          }
        } else if (normKey === "kgpermeter" || normKey === "kgm" || normKey === "kgperm" || normKey.includes("kgper") || normKey.includes("weight")) {
          kgPerMeter = parseFloat(row[key]) || 0;
        }
      }

      if (partNum) {
        if (density > 0 && kgPerMeter === 0) {
          kgPerMeter = 1 / density;
        } else if (kgPerMeter === 0) {
          kgPerMeter = 1.0;
        }

        if (!partName) {
          partName = description ? `${description} (${type})` : `Part ${partNum}`;
        }

        const existing = dbData.part_master.find(pm => pm.part_number === partNum);
        if (existing) {
          existing.part_name = partName || existing.part_name;
          existing.dia = dia || existing.dia;
          existing.description = description || existing.description;
          existing.type = type || existing.type;
          existing.density = density || existing.density;
          existing.kg_per_meter = kgPerMeter || existing.kg_per_meter;
        } else {
          const nextId = dbData.part_master.length > 0 ? Math.max(...dbData.part_master.map(pm => pm.id)) + 1 : 1;
          dbData.part_master.push({
            id: nextId,
            part_number: partNum,
            part_name: partName,
            dia,
            description,
            type,
            density,
            kg_per_meter: kgPerMeter,
            status: "ACTIVE",
            created_at: new Date().toISOString()
          });
        }
        successCount++;
      }
    }

    saveDatabase();

    // Clean up uploaded file
    try { fs.unlinkSync(filePath); } catch (e) {}

    res.json({ success: true, count: successCount });

  } catch (error: any) {
    return res.status(500).json({ success: false, error: "เกิดข้อผิดพลาด: " + error.message });
  }
});

/**
 * Endpoint to import SAP Stock Excel file.
 */
app.post("/api/import-sap", upload.single("file"), (req, res) => {
  if (!req.file) {
    return res.status(400).json({ success: false, error: "กรุณาเลือกไฟล์ Excel" });
  }

  try {
    const filePath = req.file.path;
    const workbook = xlsx.readFile(filePath);
    const sheet = workbook.Sheets[workbook.SheetNames[0]]; // first sheet
    
    if (!sheet) {
      return res.status(400).json({ success: false, error: "ไม่พบข้อมูลในไฟล์สำหรับ SAP" });
    }

    const rawData = xlsx.utils.sheet_to_json(sheet) as any[];
    let successCount = 0;
    const today = new Date().toISOString().split("T")[0];
    const month = req.body.month || "";
    const year = req.body.year || "";

    // Group and sum up the SAP stocks by part number first to handle duplicates
    const parsedItems: { [partNum: string]: { stockSap: number, sloc: string } } = {};

    for (const row of rawData) {
      let partNum = "";
      let stockSap = 0;
      let sloc = "";

      for (const key of Object.keys(row)) {
        const normKey = key.toLowerCase().replace(/[\s\.\_\/]/g, "");
        if (
          normKey === "codepartno" || 
          normKey === "partno" || 
          normKey === "partnumber" || 
          normKey === "material" || 
          normKey === "materialnumber" || 
          normKey.includes("partno") || 
          normKey.includes("materialnumber")
        ) {
          partNum = String(row[key]).trim();
        } else if (
          normKey === "stocksap" || 
          normKey === "stock" || 
          normKey === "unrestricted" || 
          normKey.includes("stock") || 
          normKey.includes("unrestricted")
        ) {
          const rawVal = String(row[key] || "0").replace(/,/g, "").trim();
          stockSap = parseFloat(rawVal) || 0;
        } else if (
          normKey === "sloc" || 
          normKey === "storagelocation" || 
          normKey.includes("sloc") || 
          normKey.includes("storageloc")
        ) {
          sloc = String(row[key]).trim();
        }
      }

      if (partNum) {
        if (!parsedItems[partNum]) {
          parsedItems[partNum] = { stockSap: 0, sloc: sloc || "0127" };
        }
        parsedItems[partNum].stockSap += stockSap;
        if (sloc && !parsedItems[partNum].sloc) {
          parsedItems[partNum].sloc = sloc;
        }
      }
    }

    for (const partNum of Object.keys(parsedItems)) {
      const { stockSap, sloc } = parsedItems[partNum];
      
      // Look for existing record matching part number and this specific month/year
      const existing = dbData.sap_stock.find(s => 
        s.part_number === partNum && 
        (!month || s.sap_month === month) && 
        (!year || s.sap_year === year)
      );

      if (existing) {
        existing.stock_sap = stockSap;
        existing.sloc = sloc || existing.sloc;
        existing.import_date = today;
        if (month) existing.sap_month = month;
        if (year) existing.sap_year = year;
      } else {
        const nextId = dbData.sap_stock.length > 0 ? Math.max(...dbData.sap_stock.map(s => s.id)) + 1 : 1;
        dbData.sap_stock.push({
          id: nextId,
          part_number: partNum,
          stock_sap: stockSap,
          sloc: sloc || "0127",
          adjust_in_sap: 0,
          import_date: today,
          sap_month: month || undefined,
          sap_year: year || undefined
        });
      }
      successCount++;
    }

    saveDatabase();

    try { fs.unlinkSync(filePath); } catch (e) {}
    res.json({ success: true, count: successCount });

  } catch (error: any) {
    return res.status(500).json({ success: false, error: "เกิดข้อผิดพลาด: " + error.message });
  }
});

/**
 * Route to delete whole SAP Stock records for a specific month and year
 */
app.delete("/api/sap-stock", (req, res) => {
  const { month, year } = req.query as { month?: string; year?: string };
  if (!month || !year) {
    return res.status(400).json({ success: false, error: "กรุณาระบุเดือนและปีที่ต้องการลบข้อมูล" });
  }

  try {
    const initialCount = dbData.sap_stock.length;
    // Filter out records matching both month and year
    dbData.sap_stock = dbData.sap_stock.filter(s => !(s.sap_month === month && s.sap_year === year));
    const deletedCount = initialCount - dbData.sap_stock.length;

    saveDatabase();
    res.json({ success: true, count: deletedCount });
  } catch (error: any) {
    res.status(500).json({ success: false, error: "เกิดข้อผิดพลาดในการลบข้อมูล SAP: " + error.message });
  }
});

/**
 * Route to clear database arrays completely so users can test with real clean database
 */
app.post("/api/admin/clear-data", (req, res) => {
  const { type } = req.body as { type?: string };
  if (!type) {
    return res.status(400).json({ success: false, error: "กรุณาระบุประเภทข้อมูลที่จะลบ" });
  }

  try {
    let msg = "";
    if (type === "scans" || type === "all") {
      dbData.scanned_items = [];
      msg += " ลบข้อมูลสแกนทั้งหมดสำเร็จ,";
    }
    if (type === "sap" || type === "all") {
      dbData.sap_stock = [];
      msg += " ลบข้อมูล SAP Stock ทั้งหมดสำเร็จ,";
    }
    if (type === "parts" || type === "all") {
      dbData.part_master = [];
      msg += " ลบพาร์ทมาสเตอร์ทั้งหมดสำเร็จ,";
    }

    saveDatabase();
    res.json({ success: true, message: msg.replace(/,$/, "") });
  } catch (error: any) {
    res.status(500).json({ success: false, error: "เกิดข้อผิดพลาดในการเคลียร์ข้อมูล: " + error.message });
  }
});

/**
 * Manage / CRUD Part Master
 */
app.get("/api/parts", (req, res) => {
  const sorted = [...dbData.part_master].sort((a,b) => a.part_number.localeCompare(b.part_number));
  res.json({ success: true, data: sorted });
});

app.post("/api/parts", (req, res) => {
  const { part_number, part_name, dia, description, type, density, kg_per_meter } = req.body;
  if (!part_number || kg_per_meter === undefined) {
    return res.status(400).json({ success: false, error: "กรุณาระบุ Part Number และ Kg Per Meter" });
  }

  const existing = dbData.part_master.find(p => p.part_number === part_number);
  let finalId;
  if (existing) {
    existing.part_name = part_name || existing.part_name;
    existing.dia = dia !== undefined ? dia : existing.dia;
    existing.description = description !== undefined ? description : existing.description;
    existing.type = type !== undefined ? type : existing.type;
    existing.density = density !== undefined ? parseFloat(density) : existing.density;
    existing.kg_per_meter = parseFloat(kg_per_meter);
    finalId = existing.id;
  } else {
    finalId = dbData.part_master.length > 0 ? Math.max(...dbData.part_master.map(pm => pm.id)) + 1 : 1;
    dbData.part_master.push({
      id: finalId,
      part_number,
      part_name: part_name || "",
      dia: dia || "",
      description: description || "",
      type: type || "0127",
      density: density !== undefined ? parseFloat(density) : 0,
      kg_per_meter: parseFloat(kg_per_meter),
      status: "ACTIVE",
      created_at: new Date().toISOString()
    });
  }

  saveDatabase();
  res.json({ success: true, id: finalId });
});

app.delete("/api/parts/:id", (req, res) => {
  const targetId = parseInt(req.params.id);
  dbData.part_master = dbData.part_master.filter(p => p.id !== targetId);
  saveDatabase();
  res.json({ success: true });
});

/**
 * Adjust Stock SAP and SLoc / Adjust in SAP directly
 */
app.post("/api/adjust", (req, res) => {
  const { part_number, adjust_in_sap, sloc, month, year } = req.body;
  if (!part_number) return res.status(400).json({ error: "Missing part number" });

  const existing = dbData.sap_stock.find(s => 
    s.part_number === part_number &&
    (!month || s.sap_month === month) &&
    (!year || s.sap_year === year)
  );

  if (existing) {
    existing.adjust_in_sap = parseFloat(adjust_in_sap) || 0;
    if (sloc) existing.sloc = sloc;
    existing.import_date = new Date().toISOString().split("T")[0];
    if (month) existing.sap_month = month;
    if (year) existing.sap_year = year;
  } else {
    const nextId = dbData.sap_stock.length > 0 ? Math.max(...dbData.sap_stock.map(s => s.id)) + 1 : 1;
    dbData.sap_stock.push({
      id: nextId,
      part_number,
      stock_sap: 0,
      sloc: sloc || "0127",
      adjust_in_sap: parseFloat(adjust_in_sap) || 0,
      import_date: new Date().toISOString().split("T")[0],
      sap_month: month || undefined,
      sap_year: year || undefined
    });
  }

  saveDatabase();
  res.json({ success: true });
});

/**
 * Manage / CRUD Scans (Scanned Items)
 */
app.get("/api/scans", (req, res) => {
  const sorted = [...dbData.scanned_items].sort((a,b) => b.scanned_at.localeCompare(a.scanned_at));
  res.json({ success: true, data: sorted });
});

// Create/add scan entry or trigger continuous barcode scanning
app.post("/api/scans", (req, res) => {
  const { part_number, box_type, meter_value, weight_value, department, month, year, employee_id } = req.body;
  if (!part_number || !box_type) {
    return res.status(400).json({ success: false, error: "กรุณาระบุ Part Number และประเภทกล่อง" });
  }

  // Find if Part Number exists in Master
  const part = dbData.part_master.find(pm => pm.part_number === part_number);
  if (!part) {
    return res.status(404).json({ 
      success: false, 
      notFound: true, 
      error: `ไม่พบ Part Number "${part_number}" ในระบบ กรุณาเพิ่มข้อมูลเข้าหรือแก้ไข conversion table ก่อน!` 
    });
  }

  const mVal = parseFloat(meter_value) || 0;
  const wVal = parseFloat(weight_value) || 0;
  
  const now = new Date();
  const scanMonth = month || String(now.getMonth() + 1).padStart(2, "0");
  const scanYear = year || String(now.getFullYear());
  const dept = department || "TT2420F";

  const nextId = dbData.scanned_items.length > 0 ? Math.max(...dbData.scanned_items.map(s => s.id)) + 1 : 1;
  const timeStr = now.toISOString().replace('T', ' ').slice(0, 19);

  dbData.scanned_items.push({
    id: nextId,
    part_number,
    box_type: box_type.toUpperCase(),
    meter_value: mVal,
    weight_value: wVal,
    department: dept,
    scan_month: scanMonth,
    scan_year: scanYear,
    scanned_at: timeStr,
    source: "manual",
    employee_id: employee_id ? String(employee_id).trim() : "Manual"
  });

  saveDatabase();
  res.json({ success: true, id: nextId, part });
});

app.delete("/api/scans/:id", (req, res) => {
  const targetId = parseInt(req.params.id);
  dbData.scanned_items = dbData.scanned_items.filter(s => s.id !== targetId);
  saveDatabase();
  res.json({ success: true });
});

// Helper function to format timestamp
function formatDate(dateInput: any): string {
  try {
    const d = new Date(dateInput);
    if (isNaN(d.getTime())) {
      return new Date().toISOString().replace('T', ' ').slice(0, 19);
    }
    // format as YYYY-MM-DD HH:MM:SS in local timezone or UTC
    const year = d.getFullYear();
    const month = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    const hours = String(d.getHours()).padStart(2, '0');
    const minutes = String(d.getMinutes()).padStart(2, '0');
    const seconds = String(d.getSeconds()).padStart(2, '0');
    return `${year}-${month}-${day} ${hours}:${minutes}:${seconds}`;
  } catch (e) {
    return new Date().toISOString().replace('T', ' ').slice(0, 19);
  }
}

// Get MySQL DB Connection Settings
app.get("/api/db-connection", (req, res) => {
  res.json({
    success: true,
    connection: dbData.db_connection || {
      host: "127.0.0.1",
      port: 3306,
      user: "root",
      password: "",
      database: "twisttubestock"
    }
  });
});

// Update MySQL DB Connection Settings
app.post("/api/db-connection", (req, res) => {
  const { host, port, user, password, database } = req.body;
  dbData.db_connection = {
    host: host || "127.0.0.1",
    port: parseInt(port) || 3306,
    user: user !== undefined ? user : "root",
    password: password !== undefined ? password : "",
    database: database || "twisttubestock"
  };
  saveDatabase();
  res.json({ success: true });
});

// Fetch Scanned Items from MySQL and Sync in-app
app.post("/api/sync-mysql", async (req, res) => {
  const config = dbData.db_connection || {
    host: "127.0.0.1",
    port: 3306,
    user: "root",
    password: "",
    database: "twisttubestock"
  };

  try {
    const connection = await mysql.createConnection({
      host: config.host,
      port: config.port,
      user: config.user,
      password: config.password,
      database: config.database,
      connectTimeout: 5000
    });

    console.log("Connected to MySQL successfully:", config.database);

    // Query columns matching user phpMyAdmin details:
    // id, employee_id, department, mode, part_number, meter_value, weight_value, scan_time, created_at
    const [rows]: any = await connection.execute("SELECT id, employee_id, department, mode, part_number, meter_value, weight_value, scan_time, created_at FROM scanned_items ORDER BY created_at DESC");
    
    await connection.end();

    if (!Array.isArray(rows)) {
      return res.status(400).json({ success: false, error: "ข้อมูลจาก Database ไม่อยู่ในรูปแบบที่สมบูรณ์" });
    }

    let importedCount = 0;
    let skippedCount = 0;

    for (const row of rows) {
      const partNumber = String(row.part_number || "").trim();
      if (!partNumber) continue;

      // Extract Year and Month from row (created_at or scan_time or now)
      const rawDate = row.created_at || row.scan_time;
      const dateObj = rawDate ? new Date(rawDate) : new Date();
      
      let year = "2026";
      let month = "06";

      if (dateObj && !isNaN(dateObj.getTime())) {
        year = String(dateObj.getFullYear());
        month = String(dateObj.getMonth() + 1).padStart(2, "0");
      }

      // We determine uniqueness based on source and id to guarantee each database record is imported exactly once
      const exists = dbData.scanned_items.some(k => 
        (k.source === "mysql" && k.id === row.id)
      );

      if (exists) {
        skippedCount++;
        continue;
      }

      const formattedScannedAt = formatDate(rawDate || new Date());

      dbData.scanned_items.push({
        id: row.id || (dbData.scanned_items.length > 0 ? Math.max(...dbData.scanned_items.map(s => s.id)) + 1 : 1),
        part_number: partNumber,
        box_type: String(row.mode || "FULL").toUpperCase(),
        meter_value: parseFloat(row.meter_value) || 0,
        weight_value: parseFloat(row.weight_value) || 0,
        department: String(row.department || "TT2420F").trim(),
        scan_month: month,
        scan_year: year,
        scanned_at: formattedScannedAt,
        source: "mysql",
        employee_id: row.employee_id ? String(row.employee_id).trim() : "-"
      });

      importedCount++;
    }

    if (importedCount > 0) {
      saveDatabase();
    }

    res.json({
      success: true,
      importedCount,
      skippedCount,
      totalRows: rows.length
    });

  } catch (err: any) {
    console.error("Sync MySQL Error Details:", err);
    res.status(500).json({
      success: false,
      error: `ไม่สามารถเชื่อมต่อฐานข้อมูลได้: ${err.message}. กรุณาตรวจสอบข้อมูลการเชื่อมต่อและเปิดสิทธิ์การเข้าถึงให้เรียบร้อย (Host: ${config.host}:${config.port}, DB: ${config.database})`
    });
  }
});


// Core Web Server + Vite routing
async function startServer() {
  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
    
    // Serve transformed index.html for all non-api SPA requests
    app.get("*", async (req, res, next) => {
      const url = req.originalUrl;
      try {
        const filePath = path.join(process.cwd(), "index.html");
        let template = fs.readFileSync(filePath, "utf-8");
        template = await vite.transformIndexHtml(url, template);
        res.status(200).set({ "Content-Type": "text/html" }).end(template);
      } catch (e) {
        next(e);
      }
    });
  } else {
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
  });
}

startServer();
