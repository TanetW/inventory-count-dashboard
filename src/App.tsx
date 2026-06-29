import React, { useState, useEffect, useRef, useMemo } from "react";
import { 
  FileUp, 
  FileDown, 
  Database, 
  ListChecks, 
  Wrench, 
  Plus, 
  Trash2, 
  Edit, 
  Check, 
  X, 
  Search, 
  RefreshCw,
  Scan, 
  AlertCircle,
  FileSpreadsheet,
  Zap
} from "lucide-react";
import * as xlsx from "xlsx";

// Interfaces for our state
interface InventoryItem {
  part_number: string;
  part_name: string;
  dia?: string;
  type?: string;
  density?: number;
  kg_per_meter: number;
  description?: string;
  full_box_count: number;
  weight_box_count: number;
  total_box_count: number;
  actual_count: number;
  stock_sap: number;
  sloc: string;
  adjust_in_sap: number;
}

interface PartMaster {
  id?: number;
  part_number: string;
  part_name: string;
  dia?: string;
  description?: string;
  type?: string;
  density?: number;
  kg_per_meter: number;
  status?: string;
  created_at?: string;
}

interface ScanLog {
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

export default function App() {
  // Current active Excel Sheet tab
  // Options: 'TT Adjust' (Main Dashboard), 'DataScan' (Scan Logs Cache), 'Conversion table' (Part Master DB)
  const [activeTab, setActiveTab] = useState<string>("TT Adjust");
  const [conversionSearchQuery, setConversionSearchQuery] = useState<string>("");

  // Summary and filter states
  const [inventory, setInventory] = useState<InventoryItem[]>([]);
  const [filterMonth, setFilterMonth] = useState<string>("06");
  const [filterYear, setFilterYear] = useState<string>("2026");
  const [filterDept, setFilterDept] = useState<string>("");

  // Options lists populated from the DB
  const [availableDepts, setAvailableDepts] = useState<string[]>(["TT2420F", "TT3300", "STORE-A"]);
  const [availableMonths, setAvailableMonths] = useState<string[]>(["01", "02", "03", "04", "05", "06", "07", "08", "09", "10", "11", "12"]);
  const [availableYears, setAvailableYears] = useState<string[]>(["2025", "2026", "2027"]);

  // Master Data records for managing
  const [parts, setParts] = useState<PartMaster[]>([]);
  const [scans, setScans] = useState<ScanLog[]>([]);

  // Modals & Panels toggle states
  const [isScanModalOpen, setIsScanModalOpen] = useState(false);
  const [isEditModalOpen, setIsEditModalOpen] = useState(false);

  // Scan form state
  const [scanPartNumber, setScanPartNumber] = useState("");
  const [scanBoxType, setScanBoxType] = useState<"FULL" | "WEIGHT">("FULL");
  const [scanMeterValue, setScanMeterValue] = useState("");
  const [scanWeightValue, setScanWeightValue] = useState("");
  const [scanDepartment, setScanDepartment] = useState("TT2420F");
  const [scanStatusMsg, setScanStatusMsg] = useState<{ type: "success" | "error"; text: string } | null>(null);

  // Editing dialog state (Part Master edit or create)
  const [editingPart, setEditingPart] = useState<Partial<PartMaster> | null>(null);
  const [isNewPart, setIsNewPart] = useState(false);

  // Editing specific fields directly on the TT Adjust dashboard
  const [editingAdjustPartNum, setEditingAdjustPartNum] = useState<string | null>(null);
  const [tempAdjustValue, setTempAdjustValue] = useState("");
  const [tempSLocValue, setTempSLocValue] = useState("");

  // Search logic states
  const [searchQuery, setSearchQuery] = useState("");
  const [isSyncing, setIsSyncing] = useState(false);
  const [lastSyncTime, setLastSyncTime] = useState<string>("");

  // MySQL Connection & Sync states
  const [dbHost, setDbHost] = useState("127.0.0.1");
  const [dbPort, setDbPort] = useState(3306);
  const [dbUser, setDbUser] = useState("root");
  const [dbPassword, setDbPassword] = useState("");
  const [dbDatabase, setDbDatabase] = useState("twisttubestock");
  const [isSyncingMysql, setIsSyncingMysql] = useState(false);
  const [mysqlSyncResult, setMysqlSyncResult] = useState<{ importedCount: number; skippedCount: number; totalRows: number } | null>(null);
  const [mysqlSyncError, setMysqlSyncError] = useState<string | null>(null);
  const [activeSyncTab, setActiveSyncTab] = useState<"mysql" | "manual">("mysql");

  const fetchDbConnection = async () => {
    try {
      const res = await fetch("/api/db-connection");
      const result = await res.json();
      if (result.success && result.connection) {
        setDbHost(result.connection.host || "127.0.0.1");
        setDbPort(result.connection.port || 3306);
        setDbUser(result.connection.user || "root");
        setDbPassword(result.connection.password || "");
        setDbDatabase(result.connection.database || "twisttubestock");
      }
    } catch (e) {
      console.error("Error fetching database connection settings:", e);
    }
  };

  const saveDbConnection = async () => {
    try {
      const res = await fetch("/api/db-connection", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          host: dbHost,
          port: dbPort,
          user: dbUser,
          password: dbPassword,
          database: dbDatabase
        })
      });
      const result = await res.json();
      return result.success;
    } catch (e) {
      console.error("Error saving database connection settings:", e);
      return false;
    }
  };

  const triggerMysqlSync = async () => {
    setIsSyncingMysql(true);
    setMysqlSyncError(null);
    setMysqlSyncResult(null);
    try {
      // First save current connection settings so backend connects using updated details
      const saved = await saveDbConnection();
      if (!saved) {
        setMysqlSyncError("ไม่สามารถบันทึกข้อมูลการเชื่อมต่อเพื่อทำการซิงค์ได้");
        setIsSyncingMysql(false);
        return;
      }

      const res = await fetch("/api/sync-mysql", {
        method: "POST"
      });
      const result = await res.json();
      if (result.success) {
        setMysqlSyncResult({
          importedCount: result.importedCount,
          skippedCount: result.skippedCount,
          totalRows: result.totalRows
        });
        // Reload all summaries automatically!
        fetchSummary();
        fetchScans();
        fetchFilters();
      } else {
        setMysqlSyncError(result.error || "เกิดข้อผิดพลาดไม่ทราบสาเหตุในการเชื่อมโยงข้อมูล");
      }
    } catch (e: any) {
      setMysqlSyncError("เกิดปัญหาการเดินทางเครือข่าย: " + e.message);
    } finally {
      setIsSyncingMysql(false);
    }
  };

  // Barcode quick scan state (with automated enter/autofocus trigger)
  const scanInputRef = useRef<HTMLInputElement>(null);

  // Fetch summary and filters
  const fetchSummary = async () => {
    setIsSyncing(true);
    try {
      const q = new URLSearchParams({
        month: filterMonth,
        year: filterYear,
        department: filterDept
      }).toString();
      
      const res = await fetch(`/api/summary?${q}`);
      const result = await res.json();
      if (result.success) {
        setInventory(result.data);
      }
    } catch (e) {
      console.error("Error fetching inventory summary:", e);
    } finally {
      setIsSyncing(false);
      const now = new Date();
      setLastSyncTime(now.toLocaleTimeString("th-TH"));
    }
  };

  const fetchFilters = async () => {
    try {
      const res = await fetch("/api/filters");
      const result = await res.json();
      if (result.departments && result.departments.length > 0) {
        setAvailableDepts(prev => Array.from(new Set([...prev, ...result.departments])));
      }
      if (result.months && result.months.length > 0) {
        setAvailableMonths(prev => Array.from(new Set([...prev, ...result.months])));
      }
      if (result.years && result.years.length > 0) {
        setAvailableYears(prev => Array.from(new Set([...prev, ...result.years])));
      }
    } catch (e) {
      console.error("Error loading filter listings:", e);
    }
  };

  const fetchParts = async () => {
    try {
      const res = await fetch("/api/parts");
      const result = await res.json();
      if (result.success) {
        setParts(result.data);
      }
    } catch (e) {
      console.error("Error fetching part masters:", e);
    }
  };

  const fetchScans = async () => {
    try {
      const res = await fetch("/api/scans");
      const result = await res.json();
      if (result.success) {
        setScans(result.data);
      }
    } catch (e) {
      console.error("Error fetching scans:", e);
    }
  };

  // Run initial loadings
  useEffect(() => {
    fetchSummary();
    fetchFilters();
    fetchParts();
    fetchScans();
    fetchDbConnection();
  }, [filterMonth, filterYear, filterDept]);

  // Set up auto-refresh removed as requested by the user

  // Dynamic calculations for Cards Summary
  const cardSummary = useMemo(() => {
    let totalParts = inventory.length;
    let fullBoxes = 0;
    let weightBoxes = 0;
    let totalBoxes = 0;
    let actualMeters = 0;
    let stockSapCombined = 0;
    let deltaCombined = 0;

    inventory.forEach(item => {
      fullBoxes += item.full_box_count || 0;
      weightBoxes += item.weight_box_count || 0;
      totalBoxes += item.total_box_count || 0;
      actualMeters += item.actual_count || 0;
      
      // Effective SAP stock consists of Stock SAP + Adjust in SAP as displayed
      const effectiveSap = (item.stock_sap || 0) + (item.adjust_in_sap || 0);
      stockSapCombined += item.stock_sap || 0;
      deltaCombined += (item.actual_count || 0) - effectiveSap;
    });

    return {
      totalParts,
      fullBoxes,
      weightBoxes,
      totalBoxes,
      actualMeters,
      stockSapCombined,
      deltaCombined
    };
  }, [inventory]);

  // Handle uploading files for Conversion Table & Product Masters
  const handleConversionUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    
    const formData = new FormData();
    formData.append("file", file);

    try {
      setIsSyncing(true);
      const res = await fetch("/api/import-conversion", {
        method: "POST",
        body: formData,
      });
      const result = await res.json();
      if (result.success) {
        alert(`นำเข้าไฟล์เรียบร้อย! อัพเดต/เพิ่มสำเร็จ ${result.count} รายการในฐานข้อมูล`);
        fetchSummary();
        fetchParts();
      } else {
        alert(`เกิดข้อผิดพลาดในการโหลดข้อมูล: ${result.error || "รูปแบบไฟล์ไม่ถูกต้อง"}`);
      }
    } catch (err: any) {
      alert("เกิดข้อผิดพลาด: " + err.message);
    } finally {
      setIsSyncing(false);
      e.target.value = ""; // reset file input
    }
  };

  // Handle uploading SAP stocks
  const handleSapUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files || e.target.files.length === 0) return;
    const file = e.target.files[0];
    
    const formData = new FormData();
    formData.append("file", file);
    formData.append("month", filterMonth);
    formData.append("year", filterYear);

    try {
      setIsSyncing(true);
      const res = await fetch("/api/import-sap", {
        method: "POST",
        body: formData,
      });
      const result = await res.json();
      if (result.success) {
        alert(`นำเข้าข้อมูลจาก SAP สำเร็จจำนวน ${result.count} รายการ`);
        fetchSummary();
      } else {
        alert(`เกิดข้อผิดพลาดในระบบ SAP: ${result.error}`);
      }
    } catch (err: any) {
      alert("เกิดข้อผิดพลาด: " + err.message);
    } finally {
      setIsSyncing(false);
      e.target.value = ""; // reset
    }
  };

  // Clear various database categories
  const handleClearDatabase = async (type: "scans" | "sap" | "parts" | "all") => {
    let confirmMsg = "";
    if (type === "all") {
      confirmMsg = "คุณต้องการลบข้อมูลตัวอย่างทั้งหมดในระบบ (ประวัติการสแกน, ยอดคลัง SAP และมาสเตอร์พาร์ท) ใช่หรือไม่?\n⚠️ ข้อมูลทั้งหมดจะหายไปอย่างถาวรเพื่อรับพาร์ทและข้อมูลจริง";
    } else if (type === "scans") {
      confirmMsg = "คุณต้องการลบประวัติและรายการสแกนทั้งหมดออกจากระบบใช่หรือไม่?";
    } else if (type === "sap") {
      confirmMsg = "คุณต้องการลบข้อมูลสต็อก SAP ทั้งหมดสี่กลุ่มออกจากระบบใช่หรือไม่?";
    } else if (type === "parts") {
      confirmMsg = "คุณต้องการลบมาสเตอร์จัดแจงพาร์ท (Conversion Table) ทั้งหมดออกจากระบบใช่หรือไม่?";
    }

    if (!confirm(confirmMsg)) return;

    try {
      setIsSyncing(true);
      const res = await fetch("/api/admin/clear-data", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ type })
      });
      const result = await res.json();
      if (result.success) {
        alert("ล้างข้อมูลสำเร็จ: " + result.message);
        setInventory([]);
        fetchSummary();
        fetchScans();
        fetchParts();
      } else {
        alert("เกิดข้อผิดพลาด: " + result.error);
      }
    } catch (e: any) {
      alert("เกิดข้อผิดพลาดในการล้างข้อมูล: " + e.message);
    } finally {
      setIsSyncing(false);
    }
  };

  // Delete all SAP stock records for a selected month and year
  const handleDeleteSapStock = async () => {
    if (!filterMonth || !filterYear) {
      alert("กรุณาเลือก เดือน และ ปี ที่ต้องการลบข้อมูล SAP ในตัวกรองก่อน");
      return;
    }
    
    const confirmMessage = `คุณต้องการลบข้อมูล SAP ทั้งหมดของเดือน ${filterMonth}/${filterYear} ใช่หรือไม่?\n(ข้อมูลสต็อกของวันนี้ในตาราง SAP ทั้งหมดจะถูกลบออกจากหลังบ้าน)`;
    if (!confirm(confirmMessage)) return;

    try {
      setIsSyncing(true);
      const res = await fetch(`/api/sap-stock?month=${filterMonth}&year=${filterYear}`, {
        method: "DELETE"
      });
      const result = await res.json();
      if (result.success) {
        alert(`ลบข้อมูล SAP ในเดือน ${filterMonth}/${filterYear} สำเร็จ! (ลบออกทั้งหมด ${result.count} รายการ)`);
        fetchSummary();
      } else {
        alert(`เกิดข้อผิดพลาด: ${result.error}`);
      }
    } catch (e: any) {
      alert("เกิดข้อผิดพลาดในการลบข้อมูล SAP: " + e.message);
    } finally {
      setIsSyncing(false);
    }
  };

  // Client-Side CSV/Excel Exporter for summary data
  const handleExportToExcel = () => {
    try {
      // Sort the items by Description/Group, then by part_number to keep it well-ordered
      const sortedInventory = [...inventory].sort((a, b) => {
        const grpA = String(a.description || "").trim();
        const grpB = String(b.description || "").trim();
        if (grpA !== grpB) {
          return grpA.localeCompare(grpB, "en", { numeric: true });
        }
        return a.part_number.localeCompare(b.part_number, "en", { numeric: true });
      });

      // Structure the data according to columns layout requested, mapping perfectly to TT Adjust columns
      const exportData = sortedInventory.map((item, index) => {
        const excelRowNo = (index + 1) * 3 + 2; // Mimic Excel row numbers 5, 8, 11 etc.
        const stockSap = item.stock_sap || 0;
        const diffVal = item.actual_count - stockSap;
        return {
          "Excel Row": excelRowNo,
          "Code Part no.": item.part_number,
          "Group/Description": item.description || "",
          "Part Name/Model": item.part_name || "",
          "จำนวนกล่อง (ชั่ง)": item.weight_box_count || 0,
          "จำนวนกล่อง (เต็ม)": item.full_box_count || 0,
          "จำนวนกล่อง (รวม)": item.total_box_count || 0,
          "1. Actual Count (m)": parseFloat(item.actual_count.toFixed(2)),
          "2. Stock SAP": parseFloat(stockSap.toFixed(2)),
          "SLoc": item.sloc || "0127",
          "ยอดต่างจาก SAP (สะสมเกิน/ติดลบ)": parseFloat(diffVal.toFixed(2))
        };
      });

      const worksheet = xlsx.utils.json_to_sheet(exportData);
      const workbook = xlsx.utils.book_new();
      xlsx.utils.book_append_sheet(workbook, worksheet, "TT Adjust");
      
      // Auto-set columns width for elegant look
      const maxColLength = [
        {wch: 10}, // Excel Row
        {wch: 24}, // Code Part no.
        {wch: 20}, // Group/Description
        {wch: 22}, // Part Name/Model
        {wch: 16}, // จำนวนกล่อง (ชั่ง)
        {wch: 16}, // จำนวนกล่อง (เต็ม)
        {wch: 16}, // จำนวนกล่อง (รวม)
        {wch: 20}, // 1. Actual Count (m)
        {wch: 16}, // 2. Stock SAP
        {wch: 10}, // SLoc
        {wch: 32}  // ยอดต่างจาก SAP
      ];
      worksheet["!cols"] = maxColLength;

      // Filename according to user's specification: InventoryCount_TT followed by month and year of when the data is exported
      const date = new Date();
      const currentMonth = (date.getMonth() + 1).toString().padStart(2, "0");
      const currentYear = date.getFullYear().toString();
      const filename = `InventoryCount_TT_${currentMonth}_${currentYear}.xlsx`;

      xlsx.writeFile(workbook, filename);
    } catch (e: any) {
      alert("เกิดข้อผิดพลาดในการส่งออก Excel: " + e.message);
    }
  };

  // Submit scan input (FULL metric box or WEIGHT conversion box)
  const handleAddScanSubmit = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    if (!scanPartNumber.trim()) {
      setScanStatusMsg({ type: "error", text: "กรุณากรอกหรือสแกนพาร์ทนัมเบอร์" });
      return;
    }

    try {
      const payload = {
        part_number: scanPartNumber.trim(),
        box_type: scanBoxType,
        meter_value: scanBoxType === "FULL" ? parseFloat(scanMeterValue) || 0 : 0,
        weight_value: scanBoxType === "WEIGHT" ? parseFloat(scanWeightValue) || 0 : 0,
        department: scanDepartment,
        month: filterMonth,
        year: filterYear
      };

      const res = await fetch("/api/scans", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload)
      });
      const result = await res.json();

      if (result.success) {
        setScanStatusMsg({ 
          type: "success", 
          text: `สแกนนับสำเร็จ! พาร์ท: ${result.part.part_number} (${result.part.part_name})` 
        });
        
        // Reset inputs while leaving part_number ready for next scan
        setScanMeterValue("");
        setScanWeightValue("");
        
        fetchSummary();
        fetchScans();
        
        // Autofocus back for scanning loop
        setTimeout(() => {
          if (scanInputRef.current) scanInputRef.current.focus();
        }, 100);
      } else {
        setScanStatusMsg({ 
          type: "error", 
          text: result.error || "เกิดข้อผิดพลาดในการบันทึกข้อมูลสแกน" 
        });
      }
    } catch (err: any) {
      setScanStatusMsg({ type: "error", text: "ขาดการเชื่อมต่อเครือข่ายเซิร์ฟเวอร์" });
    }
  };

  // Delete an existing scan log
  const handleDeleteScanLog = async (id: number) => {
    if (!confirm("คุณต้องการลบข้อมูลสแกนนับในกล่องรายการนี้ใช่หรือไม่? ดำเนินการแล้วไม่สามารถเรียกรองกลับได้")) return;
    try {
      const res = await fetch(`/api/scans/${id}`, { method: "DELETE" });
      if (res.ok) {
        fetchSummary();
        fetchScans();
      }
    } catch (e) {
      alert("ขาดการเชื่อมต่อเซิร์ฟเวอร์");
    }
  };

  // Part master Management CRUD functions
  const handleSavePartMaster = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingPart?.part_number || !editingPart?.kg_per_meter) {
      alert("กรุณากรอกรหัสพาร์ทและน้ำหนัก Kg Per Meter");
      return;
    }

    try {
      const res = await fetch("/api/parts", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(editingPart)
      });
      if (res.ok) {
        alert("บันทึกข้อมูล Conversion Part เรียบร้อย!");
        setEditingPart(null);
        fetchSummary();
        fetchParts();
      }
    } catch (e) {
      alert("เกิดข้อผิดพลาด");
    }
  };

  const handleDeletePartMaster = async (id: number, pNum: string) => {
    if (!confirm(`ยืนยันการลบ Part Number: ${pNum} ออกจากตาราง Conversion หรือไม่?\n(คำเตือน: ข้อมูลการสแกนนับและข้อมูล SAP สำหรับพาร์ทนี้อาจคำนวณไม่ถูกต้องหากลบออก)`)) return;
    try {
      const res = await fetch(`/api/parts/${id}`, { method: "DELETE" });
      if (res.ok) {
        fetchSummary();
        fetchParts();
      }
    } catch (e) {
      alert("เกิดข้อผิดพลาด");
    }
  };

  // Submit direct adjustment on TT Adjust Sheet
  const handleSaveAdjust = async (partNum: string) => {
    try {
      const res = await fetch("/api/adjust", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          part_number: partNum,
          adjust_in_sap: parseFloat(tempAdjustValue) || 0,
          sloc: tempSLocValue,
          month: filterMonth,
          year: filterYear
        })
      });
      if (res.ok) {
        setEditingAdjustPartNum(null);
        fetchSummary();
      }
    } catch (e) {
      alert("ไม่สามารถบันทึกค่าการปรับเปลี่ยนได้");
    }
  };

  // Render the error in SAP status with class
  const getErrorStatusBadge = (delta: number) => {
    if (delta !== 0) {
      return (
        <span className="bg-red-100 text-red-700 px-2.5 py-0.5 rounded font-bold text-xs border border-red-200">
          ERROR
        </span>
      );
    }
    return (
      <span className="bg-green-100 text-green-700 px-2.5 py-0.5 rounded font-bold text-xs border border-green-200">
        OK
      </span>
    );
  };

  return (
    <div className="min-h-screen bg-slate-100 text-slate-800 font-sans p-2 sm:p-5">
      {/* Simulation of Excel / Industrial Terminal styling */}
      <div className="max-w-[1920px] mx-auto bg-white border border-slate-300 rounded shadow-lg overflow-hidden">
        
        {/* UPPER TITLE BAR: Like Excel screenshot header */}
        <div className="bg-[#9ecff7] px-4 py-2 border-b border-blue-300 flex items-center justify-between">
          <div className="flex items-center space-x-2">
            <span className="text-xl font-bold tracking-tight text-slate-900 select-none">
              inventory count
            </span>
            <button 
              onClick={() => { fetchSummary(); fetchScans(); fetchParts(); }}
              className="text-xs bg-white text-blue-800 hover:bg-blue-50 px-2.5 py-1 rounded inline-flex items-center space-x-1 border border-blue-200 font-semibold transition cursor-pointer"
            >
              <RefreshCw className="w-3 h-3 hover:animate-spin" />
              <span>รีเฟรช (Manual Refresh)</span>
            </button>
          </div>
          <button 
            onClick={() => { if (confirm("ยืนยันการออกจากระบบคีย์/สแกนนับกล่องสต็อก?")) window.close(); }} 
            className="bg-red-500 hover:bg-red-600 text-white font-bold px-3 py-1 rounded text-sm transition"
          >
            X
          </button>
        </div>

        {/* HEADER MENU AND CONTROLS COLUMN (TOP BUTTONS + FILTERS) */}
        <div className="p-4 bg-slate-50 border-b border-slate-200 flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
          
          {/* Left Buttons Group */}
          <div className="flex flex-wrap items-center gap-3">
            
            {/* 1. Import Convert & Part No */}
            <label className="flex flex-col items-center justify-center bg-white border border-slate-300 hover:border-blue-400 hover:bg-blue-50 px-4 py-2 rounded shadow-sm text-center cursor-pointer transition select-none w-[170px] h-[90px]">
              <FileUp className="w-6 h-6 text-blue-600 mb-1" />
              <span className="text-xs font-bold text-slate-700">นำเข้า Convert & Part No</span>
              <span className="text-[10px] text-slate-400 mt-0.5">Sheet "Conversion table"</span>
              <input 
                type="file" 
                accept=".xlsx, .xls" 
                className="hidden" 
                onChange={handleConversionUpload} 
              />
            </label>

            {/* 2. Export to Excel */}
            <button 
              onClick={handleExportToExcel}
              className="flex flex-col items-center justify-center bg-white border border-slate-300 hover:border-green-400 hover:bg-green-50 px-4 py-2 rounded shadow-sm text-center transition select-none w-[170px] h-[90px]"
            >
              <FileSpreadsheet className="w-6 h-6 text-green-600 mb-1" />
              <span className="text-xs font-bold text-slate-700">Export To Excel</span>
              <span className="text-[10px] text-slate-400 mt-0.5">.xlsx formatted file</span>
            </button>

            {/* 3. Enter/Scan Counts Data */}
            <button 
              onClick={() => {
                setIsScanModalOpen(true);
                setScanStatusMsg(null);
                setTimeout(() => { if (scanInputRef.current) scanInputRef.current.focus(); }, 250);
              }}
              className="flex flex-col items-center justify-center bg-white border border-slate-300 hover:border-cyan-400 hover:bg-cyan-50 px-4 py-2 rounded shadow-sm text-center transition select-none w-[170px] h-[90px]"
            >
              <Database className="w-6 h-6 text-cyan-600 mb-1" />
              <span className="text-xs font-bold text-slate-700">นำข้อมูลนับเข้า (สแกน)</span>
              <span className="text-[10px] text-slate-400 mt-0.5">สแกนเนอร์ & คีย์บอร์ด</span>
            </button>

            {/* 4. Import SAP stock */}
            <label className="flex flex-col items-center justify-center bg-white border border-slate-300 hover:border-amber-400 hover:bg-amber-50 px-4 py-2 rounded shadow-sm text-center cursor-pointer transition select-none w-[170px] h-[90px]">
              <ListChecks className="w-6 h-6 text-amber-600 mb-1" />
              <span className="text-xs font-bold text-slate-700">นำเข้าข้อมูล SAP</span>
              <span className="text-[10px] text-slate-400 mt-0.5">อัพโหลดไฟล์จากคลัง SAP</span>
              <input 
                type="file" 
                accept=".xlsx, .xls" 
                className="hidden" 
                onChange={handleSapUpload} 
              />
            </label>

            {/* 5. Delete SAP stock */}
            <button 
              onClick={handleDeleteSapStock}
              className="flex flex-col items-center justify-center bg-white border border-slate-300 hover:border-red-400 hover:bg-red-50 px-4 py-2 rounded shadow-sm text-center transition cursor-pointer select-none w-[170px] h-[90px]"
              title="ลบข้อมูล SAP ทั้งหมดของเดือนและปีที่แสดงในตัวกรองปัจจุบัน"
            >
              <Trash2 className="w-6 h-6 text-red-600 mb-1" />
              <span className="text-xs font-bold text-slate-700">ลบข้อมูล SAP</span>
              <span className="text-[10px] text-red-500 font-bold mt-0.5">ลบทั้งหมด {filterMonth}/{filterYear}</span>
            </button>

            {/* 5. Database CRUD & edit options */}
            <button 
              onClick={() => {
                setActiveTab("Conversion table");
                fetchParts();
              }}
              className="flex flex-col items-center justify-center bg-white border border-slate-300 hover:border-indigo-400 hover:bg-indigo-50 px-4 py-2 rounded shadow-sm text-center transition select-none w-[170px] h-[90px]"
            >
              <Wrench className="w-6 h-6 text-indigo-600 mb-1" />
              <span className="text-xs font-bold text-slate-700">แก้ไขข้อมูล</span>
              <span className="text-[10px] text-slate-400 mt-0.5">จัดแจงมาสเตอร์ พาร์ท</span>
            </button>



          </div>

          {/* Right Bubble Filters Group: labeled "ดูข้อมูลการนับ" */}
          <div className="bg-[#eef5fc] border border-blue-200 rounded-xl p-3 shadow-inner flex flex-col items-center w-full md:w-[380px]">
            <h4 className="text-xs font-bold text-blue-800 mb-2 tracking-wide uppercase select-none">
              ดูข้อมูลการนับ (ตัวกรองข้อมูลแผนกและเวลา)
            </h4>
            <div className="grid grid-cols-3 gap-2 w-full">
              
              <div>
                <label className="block text-[11px] font-semibold text-slate-600 mb-1">เดือน</label>
                <select 
                  value={filterMonth} 
                  onChange={(e) => setFilterMonth(e.target.value)}
                  className="w-full bg-white border border-slate-300 rounded px-2 py-1 text-xs font-medium focus:ring-1 focus:ring-blue-400"
                >
                  <option value="">ทั้งหมด</option>
                  <option value="01">มกราคม (01)</option>
                  <option value="02">กุมภาพันธ์ (02)</option>
                  <option value="03">มีนาคม (03)</option>
                  <option value="04">เมษายน (04)</option>
                  <option value="05">พฤษภาคม (05)</option>
                  <option value="06">มิถุนายน (06)</option>
                  <option value="07">กรกฎาคม (07)</option>
                  <option value="08">สิงหาคม (08)</option>
                  <option value="09">กันยายน (09)</option>
                  <option value="10">ตุลาคม (10)</option>
                  <option value="11">พฤศจิกายน (11)</option>
                  <option value="12">ธันวาคม (12)</option>
                </select>
              </div>

              <div>
                <label className="block text-[11px] font-semibold text-slate-600 mb-1">ปี</label>
                <select 
                  value={filterYear} 
                  onChange={(e) => setFilterYear(e.target.value)}
                  className="w-full bg-white border border-slate-300 rounded px-2 py-1 text-xs font-medium focus:ring-1 focus:ring-blue-400"
                >
                  <option value="">ทั้งหมด</option>
                  {availableYears.map(yr => (
                    <option key={yr} value={yr}>ค.ศ. {yr}</option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-[11px] font-semibold text-slate-600 mb-1">แผนก</label>
                <select 
                  value={filterDept} 
                  onChange={(e) => setFilterDept(e.target.value)}
                  className="w-full bg-white border border-slate-300 rounded px-2 py-1 text-xs font-medium focus:ring-1 focus:ring-blue-400"
                >
                  <option value="">ทั้งหมด</option>
                  {availableDepts.map(dept => (
                    <option key={dept} value={dept}>{dept}</option>
                  ))}
                </select>
              </div>

            </div>
          </div>

        </div>

        {/* SUMMARY DASHBOARD CARDS DISPLAY */}
        <div className="bg-slate-100 p-4 grid grid-cols-2 lg:grid-cols-7 gap-3">
          
          <div className="bg-white p-3 rounded shadow-sm border-l-4 border-slate-400">
            <span className="block text-[11px] font-bold text-slate-500 uppercase">Part ทั้งหมด</span>
            <span className="block text-xl font-bold font-mono text-slate-800">{cardSummary.totalParts}</span>
            <span className="text-[10px] text-slate-400">รายการในระบบ</span>
          </div>

          <div className="bg-white p-3 rounded shadow-sm border-l-4 border-blue-500">
            <span className="block text-[11px] font-bold text-blue-600 uppercase">จำนวนกล่องเต็ม</span>
            <span className="block text-xl font-bold font-mono text-blue-700">{cardSummary.fullBoxes}</span>
            <span className="text-[10px] text-slate-400">จากการนับ FULL</span>
          </div>

          <div className="bg-white p-3 rounded shadow-sm border-l-4 border-amber-500">
            <span className="block text-[11px] font-bold text-amber-600 uppercase">จำนวนกล่องชั่งน้ำหนัก</span>
            <span className="block text-xl font-bold font-mono text-amber-700">{cardSummary.weightBoxes}</span>
            <span className="text-[10px] text-slate-400">จากการชั่ง WEIGHT</span>
          </div>

          <div className="bg-white p-3 rounded shadow-sm border-l-4 border-purple-500">
            <span className="block text-[11px] font-bold text-purple-600 uppercase">จำนวนกล่องรวม</span>
            <span className="block text-xl font-bold font-mono text-purple-700">{cardSummary.totalBoxes}</span>
            <span className="text-[10px] text-slate-400">กล่องรวมทั้งหมด</span>
          </div>

          <div className="bg-white p-3 rounded shadow-sm border-l-4 border-cyan-500">
            <span className="block text-[11px] font-bold text-cyan-600 uppercase">Actual Count รวม</span>
            <span className="block text-xl font-bold font-mono text-cyan-700">
              {cardSummary.actualMeters.toLocaleString("th-TH", { maximumFractionDigits: 2 })}
            </span>
            <span className="text-[10px] text-slate-400">เมตรทั้งหมด</span>
          </div>

          <div className="bg-white p-3 rounded shadow-sm border-l-4 border-emerald-500">
            <span className="block text-[11px] font-bold text-emerald-600 uppercase">Stock SAP รวม</span>
            <span className="block text-xl font-bold font-mono text-emerald-700">
              {cardSummary.stockSapCombined.toLocaleString("th-TH")}
            </span>
            <span className="text-[10px] text-slate-400">เมตรจากส่วนคลัง SAP</span>
          </div>

          <div className={`p-3 rounded shadow-sm border-l-4 ${cardSummary.deltaCombined >= 0 ? "bg-green-50 border-green-500 text-green-700" : "bg-red-50 border-red-500 text-red-700"}`}>
            <span className="block text-[11px] font-bold uppercase">Delta รวม</span>
            <span className="block text-xl font-bold font-mono">
              {cardSummary.deltaCombined.toLocaleString("th-TH", { maximumFractionDigits: 2 })}
            </span>
            <span className="text-[10px] opacity-75">ความเคลื่อนไหวดุลรวม</span>
          </div>

        </div>

        {/* TOP TAB NAVIGATION BLOCK */}
        <div className="bg-slate-150 border-b border-slate-200 px-4 pt-3 flex flex-wrap items-end justify-between select-none bg-slate-50">
          <div className="flex items-center space-x-1 overflow-x-auto">
            
            <button 
              onClick={() => setActiveTab("DataScan")}
              className={`px-5 py-2.5 text-xs font-bold rounded-t-lg border-t border-x transition-all cursor-pointer ${activeTab === "DataScan" ? "bg-white text-blue-600 shadow-sm border-t-2 border-t-blue-500 border-x-slate-300" : "bg-slate-100 text-slate-500 border-transparent hover:bg-slate-200"}`}
            >
              📊 DataScan (ประวัติข้อมูลสแกน)
            </button>

            <button 
              onClick={() => setActiveTab("TT Adjust")}
              className={`px-5 py-2.5 text-xs font-bold rounded-t-lg border-t border-x transition-all cursor-pointer ${activeTab === "TT Adjust" ? "bg-white text-green-700 shadow-sm border-t-2 border-t-green-600 border-x-slate-300" : "bg-slate-100 text-slate-500 border-transparent hover:bg-slate-200"}`}
            >
              📝 TT Adjust (ตารางคำนวณหลัก)
            </button>

            <button 
              onClick={() => setActiveTab("Conversion table")}
              className={`px-5 py-2.5 text-xs font-bold rounded-t-lg border-t border-x transition-all cursor-pointer ${activeTab === "Conversion table" ? "bg-white text-indigo-700 shadow-sm border-t-2 border-t-indigo-600 border-x-slate-300" : "bg-slate-100 text-slate-500 border-transparent hover:bg-slate-200"}`}
            >
              📋 Conversion table (มาสเตอร์พาร์ท)
            </button>
            
          </div>
          <div className="hidden md:block pb-2.5 text-[11px] font-sans text-slate-400 italic">
            * คลิกแท็บด้านบนเพื่อสลับหน้าในการทำงานระหว่างการนับสแกนและการจัดการข้อมูลมาสเตอร์
          </div>
        </div>

        {/* PRIMARY SHEET SCREEN LAYOUT */}
        <div className="p-4 overflow-x-auto min-h-[450px]">
          {isSyncing && (
            <div className="text-center py-2 text-xs text-blue-500 flex items-center justify-center space-x-1.5">
              <RefreshCw className="w-3.5 h-3.5 animate-spin" />
              <span>กำลังดึงข้อมูลเรียลไทม์... (อัปเดตล่าสุด {lastSyncTime || "N/A"})</span>
            </div>
          )}

          {/* TAB CONTENT 1: main TT Adjust Sheet Dashboard */}
          {activeTab === "TT Adjust" && (
            <div>
              <div className="flex justify-between items-center mb-3">
                <span className="text-sm font-bold text-slate-600 flex items-center space-x-2">
                  <span>แผ่นตารางสสรุป: <b>TT Adjust (นับและตรวจสอบกับ SAP)</b></span>
                  <span className="text-xs font-normal text-slate-400">
                    (คลิกคอลัมน์ SLoc / Adjust เพื่อแก้ไขได้โดยตรง)
                  </span>
                </span>
                <div className="flex items-center space-x-2">
                  <input 
                    type="text" 
                    placeholder="ค้นหา Part No..."
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    className="border border-slate-300 rounded px-3 py-1 text-xs focus:ring-1 focus:ring-blue-400"
                  />
                  {searchQuery && (
                    <button 
                      onClick={() => setSearchQuery("")}
                      className="text-xs text-slate-400 hover:text-slate-600"
                    >
                      ล้าง
                    </button>
                  )}
                </div>
              </div>

              <table className="w-full border-collapse border border-slate-200 text-sm">
                <thead>
                  {/* Outer column grouping mimicking exact sheet screenshot with requested simplifications */}
                  <tr className="bg-slate-50 text-slate-700 font-bold border-b border-slate-200">
                    <td rowSpan={2} className="border border-slate-300 p-2 text-center bg-slate-100 text-slate-500 font-bold text-xs select-none w-10">
                      Excel Row
                    </td>
                    <th rowSpan={2} className="border border-slate-300 p-2 text-left">Code Part no.</th>
                    <th colSpan={3} className="border border-slate-300 p-1 text-center bg-sky-50 text-sky-800 text-xs">จำนวนกล่อง</th>
                    <th rowSpan={2} className="border border-slate-300 p-2 text-center bg-yellow-50 text-yellow-950 text-xs font-bold font-mono">
                      1<br/>
                      <span className="text-[10px] font-normal text-slate-500 font-sans">Actual Count (m)</span>
                    </th>
                    <th rowSpan={2} className="border border-slate-300 p-2 text-center bg-slate-50 text-slate-800 text-xs font-bold font-mono">
                      2<br/>
                      <span className="text-[10px] font-normal text-slate-500 font-sans">Stock SAP</span>
                    </th>
                    <th rowSpan={2} className="border border-slate-300 p-2 text-center bg-orange-100 text-orange-950 text-xs font-bold font-mono">
                      SLoc<br/>
                      <span className="text-[10px] font-normal text-slate-500 font-sans">(แก้ไขได้)</span>
                    </th>
                    <th rowSpan={2} className="border border-slate-300 p-2 text-center text-xs bg-indigo-50 text-indigo-950 font-bold">
                      ยอดต่างจาก SAP<br/>
                      <span className="text-[10px] font-normal text-slate-400 font-sans">(สะสมเกิน/ติดลบ)</span>
                    </th>
                  </tr>
                  
                  <tr className="bg-slate-100 text-slate-600 text-[11px] font-bold">
                    <th className="border border-slate-300 p-1 text-center">เต็ม</th>
                    <th className="border border-slate-300 p-1 text-center">ชั่ง</th>
                    <th className="border border-slate-300 p-1 text-center">รวม</th>
                  </tr>
                </thead>
                <tbody>
                  {[...inventory]
                    .sort((a, b) => {
                      const grpA = String(a.description || "").trim();
                      const grpB = String(b.description || "").trim();
                      if (grpA !== grpB) {
                        return grpA.localeCompare(grpB, "en", { numeric: true });
                      }
                      return a.part_number.localeCompare(b.part_number, "en", { numeric: true });
                    })
                    .filter(item => 
                      item.part_number.toLowerCase().includes(searchQuery.toLowerCase()) || 
                      item.part_name.toLowerCase().includes(searchQuery.toLowerCase())
                    )
                    .map((item, index) => {
                      const excelRowNo = (index + 1) * 3 + 2; // Mimic Excel row numbers 5, 8, 11 etc.
                      const totalMeters = item.actual_count;
                      const stockSap = item.stock_sap || 0;
                      const diffVal = totalMeters - stockSap;
                      
                      // Background & text class for difference styling
                      let diffBgClass = "bg-yellow-50 text-yellow-800";
                      let diffText = "0.00";
                      if (diffVal > 0) {
                        diffBgClass = "bg-green-100 text-green-800 font-bold";
                        diffText = `+${diffVal.toLocaleString("th-TH", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
                      } else if (diffVal < 0) {
                        diffBgClass = "bg-red-100 text-red-800 font-bold";
                        diffText = diffVal.toLocaleString("th-TH", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
                      }

                      const isEditingThis = editingAdjustPartNum === item.part_number;

                      return (
                        <tr key={item.part_number} className="hover:bg-slate-50 transition border-b border-slate-200 font-mono text-xs">
                          {/* Simulated Row indices */}
                          <td className="border border-slate-200 bg-slate-50 text-center font-bold text-slate-400 select-none">
                            {excelRowNo}
                          </td>
                          
                          {/* 0. Part No */}
                          <td className="border border-slate-300 p-2 font-bold text-slate-700">
                            <div className="flex items-center space-x-1.5 flex-wrap">
                              <span>{item.part_number}</span>
                              {item.description && (
                                <span className="bg-blue-50 text-blue-700 text-[9px] font-bold px-1.5 py-0.5 rounded border border-blue-100 uppercase tracking-wide">
                                  {item.description}
                                </span>
                              )}
                            </div>
                            <div className="text-[10px] text-slate-400 font-sans tracking-wide">{item.part_name}</div>
                          </td>

                          {/* 1. Full boxes */}
                          <td className="border border-slate-300 p-2 text-center">
                            {item.full_box_count}
                          </td>

                          {/* 2. Weight boxes */}
                          <td className="border border-slate-300 p-2 text-center">
                            {item.weight_box_count}
                          </td>

                          {/* 3. Total boxes summary link */}
                          <td className="border border-slate-300 p-2 text-center font-bold bg-slate-50">
                            {item.total_box_count}
                          </td>

                          {/* 4. Actual counter meter (1) */}
                          <td className="border border-slate-300 p-2 text-right bg-slate-50/50 pr-4 font-bold">
                            {totalMeters.toFixed(2)}
                          </td>

                          {/* 5. Stock SAP (2) */}
                          <td className="border border-slate-300 p-2 text-right text-slate-700 bg-slate-50/50 pr-4 font-bold">
                            {stockSap.toLocaleString("th-TH", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>

                          {/* 6. Storage location SLoc (Editable inline) */}
                          <td className="border border-slate-300 p-2 text-center bg-orange-50/30">
                            {isEditingThis ? (
                              <div className="flex items-center justify-center space-x-1">
                                <input 
                                  type="text" 
                                  value={tempSLocValue} 
                                  onChange={(e) => setTempSLocValue(e.target.value)}
                                  className="w-16 border border-amber-400 text-center rounded text-xs py-0.5 bg-white font-bold"
                                  placeholder="0127"
                                  autoFocus
                                />
                                <button 
                                  onClick={() => handleSaveAdjust(item.part_number)}
                                  className="bg-green-500 text-white p-0.5 rounded hover:bg-green-600 cursor-pointer"
                                  title="บันทึก"
                                >
                                  <Check className="w-3.5 h-3.5" />
                                </button>
                                <button 
                                  onClick={() => setEditingAdjustPartNum(null)}
                                  className="bg-red-500 text-white p-0.5 rounded hover:bg-red-600 cursor-pointer"
                                  title="ยกเลิก"
                                >
                                  <X className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            ) : (
                              <button 
                                onClick={() => {
                                  setEditingAdjustPartNum(item.part_number);
                                  setTempAdjustValue("0"); // preserve fallback
                                  setTempSLocValue(item.sloc || "0127");
                                }}
                                className="hover:underline text-slate-700 font-bold block w-full text-center underline decoration-dotted cursor-pointer"
                                title="คลิกเพื่อแก้ไข SLoc"
                              >
                                {item.sloc || "0127"}
                              </button>
                            )}
                          </td>

                          {/* 7. SAP Variance (difference number format) */}
                          <td className={`border border-slate-300 p-2 text-right pr-4 font-bold ${diffBgClass}`}>
                            <div className="flex flex-col items-end">
                              <span className="text-sm font-semibold">{diffText} ม.</span>
                              <span className="text-[10px] font-normal leading-3 mt-0.5">
                                {diffVal > 0 ? (
                                  <span className="text-green-600 font-bold font-sans">ยอดเกิน</span>
                                ) : diffVal < 0 ? (
                                  <span className="text-red-600 font-bold font-sans">ติดลบ</span>
                                ) : (
                                  <span className="text-slate-550 font-sans">ตรงตาราง SAP</span>
                                )}
                              </span>
                            </div>
                          </td>
                        </tr>
                      );
                    })}

                  {inventory.length === 0 && (
                    <tr>
                      <td colSpan={9} className="border border-slate-300 p-8 text-center text-slate-400 font-sans">
                        ไม่มีข้อมูลสรุปสำหรับแผนกหรือเวลาในช่วงเวลานี้
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          )}

          {/* TAB CONTENT 2: DataScan Scanned Items log */}
          {activeTab === "DataScan" && (
            <div>
              <div className="flex justify-between items-center mb-3">
                <span className="text-sm font-bold text-slate-600">
                  แผ่นตารางสสรุป: <b>DataScan (ประวัติข้อมูลการสแกนนับทั้งหมดในระบบ)</b>
                </span>
                <div className="flex space-x-2">
                  <input 
                    type="text" 
                    placeholder="ค้นหาบาร์โค้ด / พาร์ท..."
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    className="border border-slate-300 rounded px-3 py-1 text-xs font-sans focus:ring-1 focus:ring-blue-400"
                  />
                  <button 
                    onClick={() => {
                      setIsScanModalOpen(true);
                      setScanStatusMsg(null);
                    }}
                    className="bg-blue-600 hover:bg-blue-700 text-white text-xs px-3 py-1 rounded flex items-center space-x-1 cursor-pointer transition select-none"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>เพิ่มรายการสแกนนับ</span>
                  </button>
                  <button 
                    onClick={() => handleClearDatabase("scans")}
                    className="bg-rose-600 hover:bg-rose-700 text-white text-xs px-3 py-1 rounded flex items-center space-x-1 cursor-pointer transition select-none shadow-sm font-bold"
                    title="ล้างข้อมูลรายการสแกนทั้งหมดออกจากระบบ"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    <span>ลบประวัติสแกนทั้งหมด</span>
                  </button>
                </div>
              </div>

              <table className="w-full border-collapse border border-slate-200 text-xs">
                <thead>
                  <tr className="bg-slate-100 text-slate-700 font-bold border-b border-slate-200 text-left">
                    <th className="border border-slate-300 p-2">รหัสลำดับ</th>
                    <th className="border border-slate-300 p-2 font-sans">พนักงาน (Employee ID)</th>
                    <th className="border border-slate-300 p-2">Part Number</th>
                    <th className="border border-slate-300 p-2">ประเภทกล่อง</th>
                    <th className="border border-slate-300 p-2">ค่าที่บันทึก</th>
                    <th className="border border-slate-300 p-2">แลกเปลี่ยน (เมตร)</th>
                    <th className="border border-slate-300 p-2">แผนกผู้สแกน</th>
                    <th className="border border-slate-300 p-2">แหล่งข้อมูล (Source)</th>
                    <th className="border border-slate-300 p-2">เวลาที่ทำการสแกน</th>
                    <th className="border border-slate-300 p-2 text-center">จัดการ</th>
                  </tr>
                </thead>
                <tbody>
                  {scans
                    .filter(s => s.part_number.toLowerCase().includes(searchQuery.toLowerCase()))
                    .map((s) => {
                      // Lookup Kg Per Meter
                      const pm = parts.find(p => p.part_number === s.part_number);
                      const kgM = pm ? pm.kg_per_meter : 1.0;
                      const valMeters = s.box_type === "FULL" ? s.meter_value : s.weight_value * kgM;

                      return (
                        <tr key={s.id} className="hover:bg-slate-50 transition border-b border-slate-200 font-mono">
                          <td className="border border-slate-300 p-1.5 text-slate-400">#{s.id}</td>
                          <td className="border border-slate-300 p-2 font-medium text-purple-700">{s.employee_id || "-"}</td>
                          <td className="border border-slate-300 p-2 font-bold text-slate-700">{s.part_number}</td>
                          <td className="border border-slate-300 p-2">
                            {s.box_type === "FULL" ? (
                              <span className="bg-blue-100 text-blue-800 px-2 py-0.5 rounded text-[10px] uppercase font-bold">
                                FULL (กล่องเต็ม)
                              </span>
                            ) : (
                              <span className="bg-amber-100 text-amber-800 px-2 py-0.5 rounded text-[10px] uppercase font-bold">
                                WEIGHT (กล่องชั่งน้ำหนัก)
                              </span>
                            )}
                          </td>
                          <td className="border border-slate-300 p-2">
                            {s.box_type === "FULL" ? `${s.meter_value} เมตร` : `${s.weight_value} กก. (Kg)`}
                          </td>
                          <td className="border border-slate-300 p-2 font-bold text-blue-600">
                            {valMeters.toFixed(2)} เมตร
                          </td>
                          <td className="border border-slate-300 p-2">{s.department}</td>
                          <td className="border border-slate-300 p-2 font-sans">
                            {s.source === "mysql" ? (
                              <span className="inline-flex items-center text-[10px] bg-green-50 border border-green-200 text-green-700 px-1.5 py-0.5 rounded font-semibold">
                                <Database className="w-2.5 h-2.5 mr-0.5 text-green-600" />
                                SQL Server
                              </span>
                            ) : (
                              <span className="inline-flex items-center text-[10px] bg-slate-50 border border-slate-200 text-slate-500 px-1.5 py-0.5 rounded">
                                ✍️ Manual Scan
                              </span>
                            )}
                          </td>
                          <td className="border border-slate-300 p-2 text-slate-500 font-sans">{s.scanned_at}</td>
                          <td className="border border-slate-300 p-2 text-center">
                            <button 
                              onClick={() => handleDeleteScanLog(s.id)}
                              className="text-red-500 hover:text-red-700 p-1"
                              title="ลบข้อมูลสแกนนับผิดพลาด"
                            >
                              <Trash2 className="w-4 h-4 mx-auto" />
                            </button>
                          </td>
                        </tr>
                      );
                    })}

                  {scans.length === 0 && (
                    <tr>
                      <td colSpan={10} className="border border-slate-300 p-8 text-center text-slate-400 font-sans">
                        ยังไม่มีประวัติการบันทึกหรือสแกนพาร์ทนับเข้ามา
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          )}

          {/* TAB CONTENT 3: Conversion Table (Product Part Master DB) */}
          {activeTab === "Conversion table" && (
            <div>
              <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center gap-2 mb-3">
                <span className="text-sm font-bold text-slate-600">
                  แผ่นตารางสสรุป: <b>Conversion table (ตารางน้ำหนักแลกเปลี่ยนสินค้าพาร์ท)</b>
                </span>
                
                <button 
                  onClick={() => {
                    setEditingPart({ part_number: "", part_name: "", dia: "Φ5", description: "", type: "BOI", density: 91, kg_per_meter: 0.01099 });
                    setIsNewPart(true);
                  }}
                  className="bg-indigo-600 hover:bg-indigo-700 text-white text-xs px-3 py-1.5 rounded flex items-center space-x-1 transition cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>เพิ่มประเภทพาร์ทใหม่</span>
                </button>
              </div>

              {/* Search Box */}
              <div className="bg-slate-50 p-3 rounded-md border border-slate-200 mb-4 flex flex-col md:flex-row justify-between items-start md:items-center gap-3">
                <div className="flex items-center space-x-2 w-full md:w-auto">
                  <span className="text-xs font-bold text-slate-600 flex items-center space-x-1">
                    <Search className="w-3.5 h-3.5 text-slate-400" />
                    <span>ค้นหาพาร์ท (Part No.):</span>
                  </span>
                  <input 
                    type="text"
                    value={conversionSearchQuery}
                    onChange={(e) => setConversionSearchQuery(e.target.value)}
                    placeholder="ป้อนเลขพาร์ท หรือชื่อโมเดล..."
                    className="border border-slate-300 rounded px-3 py-1.5 text-xs focus:ring-1 focus:ring-indigo-500 focus:outline-none w-full md:w-80 bg-white shadow-sm font-mono"
                  />
                  {conversionSearchQuery && (
                    <button 
                      onClick={() => setConversionSearchQuery("")}
                      className="text-xs text-red-500 hover:text-red-700 bg-red-50 hover:bg-red-100 rounded px-2.5 py-1.5 transition"
                    >
                      ล้างการค้นหา
                    </button>
                  )}
                </div>
                <div className="text-slate-500 text-[11px] font-sans">
                  พบข้อมูลทั้งสิ้น <b>{parts.filter(p => !conversionSearchQuery || p.part_number.toLowerCase().includes(conversionSearchQuery.toLowerCase()) || (p.part_name || "").toLowerCase().includes(conversionSearchQuery.toLowerCase())).length}</b> / {parts.length} รายการพาร์ทมาสเตอร์
                </div>
              </div>

              <table className="w-full border-collapse border border-slate-200 text-xs">
                <thead>
                  <tr className="bg-slate-100 text-slate-700 font-bold border-b border-slate-200 text-left">
                    <th className="border border-slate-300 p-2">เลขพาร์ท (Code Part no.)</th>
                    <th className="border border-slate-300 p-2">ขนาด (Dia)</th>
                    <th className="border border-slate-300 p-2">ลักษณะ (Description/Group)</th>
                    <th className="border border-slate-300 p-2">แหล่งเก็บ (SLoc)</th>
                    <th className="border border-slate-300 p-2">ความหนาแน่น (Density M.ต่อKg.)</th>
                    <th className="border border-slate-300 p-2">น้ำหนักพาร์ทแปรหน่วย (Kg/Meter)</th>
                    <th className="border border-slate-300 p-2">ชื่อโมเดลสรุป</th>
                    <th className="border border-slate-300 p-2 text-center">จัดการ</th>
                  </tr>
                </thead>
                <tbody>
                  {parts
                    .filter(p => !conversionSearchQuery || p.part_number.toLowerCase().includes(conversionSearchQuery.toLowerCase()) || (p.part_name || "").toLowerCase().includes(conversionSearchQuery.toLowerCase()))
                    .map((p) => (
                    <tr key={p.id} className="hover:bg-slate-50 transition border-b border-slate-200 font-mono">
                      <td className="border border-slate-300 p-2 font-bold text-slate-800">{p.part_number}</td>
                      <td className="border border-slate-300 p-2 font-bold text-blue-600">{p.dia || "Φ5"}</td>
                      <td className="border border-slate-300 p-2 text-slate-600 font-sans">{p.description || "-"}</td>
                      <td className="border border-slate-300 p-2">
                        <span className="text-[11.5px] px-2 py-0.5 rounded-md font-mono font-bold bg-slate-100 text-slate-700 border border-slate-200">
                          {p.type || "0127"}
                        </span>
                      </td>
                      <td className="border border-slate-300 p-2 font-bold">{p.density || 0}</td>
                      <td className="border border-slate-300 p-2 font-bold text-blue-600">{p.kg_per_meter} Kg/M</td>
                      <td className="border border-slate-300 p-2 font-sans text-slate-500 text-[11px]">{p.part_name || "-"}</td>
                      <td className="border border-slate-300 p-2 text-center space-x-2 font-sans">
                        <button 
                          onClick={() => {
                            setEditingPart(p);
                            setIsNewPart(false);
                          }}
                          className="text-amber-600 hover:text-amber-800 inline-block font-sans hover:underline"
                        >
                          <Edit className="w-3.5 h-3.5 inline mr-0.5" />
                          <span>แก้ไข</span>
                        </button>
                        <button 
                          onClick={() => p.id && handleDeletePartMaster(p.id, p.part_number)}
                          className="text-red-500 hover:text-red-700 inline-block font-sans hover:underline"
                        >
                          <Trash2 className="w-3.5 h-3.5 inline mr-0.5" />
                          <span>ลบ</span>
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

        </div>

        {/* BOTTOM STATUS BAR */}
        <div className="bg-slate-50 border-t border-slate-200 px-4 py-2.5 flex items-center justify-between select-none text-xs text-slate-500 font-sans">
          <div className="flex items-center space-x-2">
            <span className="inline-block w-2 h-2 rounded-full bg-emerald-500 animate-pulse"></span>
            <span className="font-semibold text-slate-600">ระบบคลังสินค้าสะสม Twist Tube Stock</span>
            <span className="text-slate-300">|</span>
            <span className="text-slate-400">เดือนนับสต็อกปัจจุบัน: {filterMonth}/{filterYear}</span>
          </div>
          <div className="font-sans text-slate-400">
            © 2026 Twist Tube Control Window
          </div>
        </div>

      </div>

      {/* MODAL 1: ADD COUNT DATA / BARCODE SCAN SYSTEM */}
      {isScanModalOpen && (
        <div className="fixed inset-0 bg-black/60 backdrop-blur-xs flex items-center justify-center p-4 z-50 animate-fade-in">
          <div className="bg-white rounded-lg shadow-2xl max-w-xl w-full overflow-hidden border border-slate-200">
            
            <div className="bg-blue-600 text-white p-4 flex items-center justify-between">
              <div className="flex items-center space-x-2">
                <Database className="w-5 h-5 animate-pulse text-cyan-200" />
                <h3 className="font-bold text-base">ระบบนำเข้า & เชื่อมโยงข้อมูล Server</h3>
              </div>
              <button 
                onClick={() => {
                  setIsScanModalOpen(false);
                  fetchSummary();
                }} 
                className="text-white hover:text-slate-200 bg-blue-700/50 hover:bg-blue-700 p-1.5 rounded animate-transition"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {/* Modal Tabs Selection */}
            <div className="flex border-b border-slate-200 bg-slate-50">
              <button
                type="button"
                onClick={() => {
                  setActiveSyncTab("mysql");
                  setMysqlSyncError(null);
                  setMysqlSyncResult(null);
                }}
                className={`flex-1 py-3 text-center text-xs font-bold border-b-2 transition ${activeSyncTab === "mysql" ? "border-blue-600 text-blue-600 bg-white" : "border-transparent text-slate-500 hover:text-slate-800"}`}
              >
                🔌 ดึงข้อมูลอัตโนมัติจาก MySQL Server
              </button>
              <button
                type="button"
                onClick={() => {
                  setActiveSyncTab("manual");
                  setTimeout(() => { if (scanInputRef.current) scanInputRef.current.focus(); }, 150);
                }}
                className={`flex-1 py-3 text-center text-xs font-bold border-b-2 transition ${activeSyncTab === "manual" ? "border-blue-600 text-blue-600 bg-white" : "border-transparent text-slate-500 hover:text-slate-800"}`}
              >
                ✍️ ป้อนรายงานสแกนด้วยตัวเอง (Manual)
              </button>
            </div>

            <div className="p-5 max-h-[75vh] overflow-y-auto">
              {activeSyncTab === "mysql" ? (
                <div className="space-y-4">
                  <div className="bg-blue-50 border border-blue-200 p-3.5 rounded-lg text-xs text-blue-800 leading-relaxed">
                    <p className="font-bold mb-1">💡 ข้อมูลจากฐานข้อมูล SQL Server เครื่องสแกน</p>
                    <p>ระบบจะทำการเชื่อมต่อไปที่ฐานข้อมูล <strong className="font-mono">MySQL/MariaDB</strong> เพื่อดึงข้อมูลการสแกนจากตาราง <strong className="font-mono">`scanned_items`</strong> ของท่านโดยอัตโนมัติ ไม่จำเป็นต้องทำสแกนซ้ำซ้อนในหน้านี้</p>
                  </div>

                  {/* Settings section */}
                  <div className="border border-slate-200 rounded-lg p-3 bg-slate-50/50 space-y-3">
                    <h4 className="text-[11px] font-bold text-slate-600 uppercase tracking-wide">
                      ⚙️ ตั้งค่าความเชื่อมโยงฐานข้อมูล MySQL
                    </h4>
                    
                    <div className="grid grid-cols-3 gap-2">
                      <div className="col-span-2">
                        <label className="block text-[10px] text-slate-500 font-bold mb-1">Host/IP Address Server</label>
                        <input
                          type="text"
                          value={dbHost}
                          onChange={(e) => setDbHost(e.target.value)}
                          className="w-full border border-slate-300 rounded px-2.5 py-1.5 text-xs font-mono"
                          placeholder="เช่น 127.0.0.1 หรือ 192.168.1.10"
                        />
                      </div>
                      <div>
                        <label className="block text-[10px] text-slate-500 font-bold mb-1">Port</label>
                        <input
                          type="number"
                          value={dbPort}
                          onChange={(e) => setDbPort(parseInt(e.target.value) || 3306)}
                          className="w-full border border-slate-300 rounded px-2.5 py-1.5 text-xs font-mono"
                        />
                      </div>
                    </div>

                    <div className="grid grid-cols-2 gap-2">
                      <div>
                        <label className="block text-[10px] text-slate-500 font-bold mb-1">ชื่อฐานข้อมูล Database Name</label>
                        <input
                          type="text"
                          value={dbDatabase}
                          onChange={(e) => setDbDatabase(e.target.value)}
                          className="w-full border border-slate-300 rounded px-2.5 py-1.5 text-xs font-mono"
                          placeholder="เช่น twisttubestock"
                        />
                      </div>
                      <div>
                        <label className="block text-[10px] text-slate-500 font-bold mb-1">Username (ของเซิร์ฟเวอร์)</label>
                        <input
                          type="text"
                          value={dbUser}
                          onChange={(e) => setDbUser(e.target.value)}
                          className="w-full border border-slate-300 rounded px-2.5 py-1.5 text-xs font-mono"
                        />
                      </div>
                    </div>

                    <div>
                      <label className="block text-[10px] text-slate-500 font-bold mb-1">รหัสผ่าน Password</label>
                      <input
                        type="password"
                        value={dbPassword}
                        onChange={(e) => setDbPassword(e.target.value)}
                        className="w-full border border-slate-300 rounded px-2.5 py-1.5 text-xs font-mono"
                        placeholder="ละเว้นว่างไว้ หากไม่มีรหัสผ่าน"
                      />
                    </div>
                  </div>

                  {/* Sync status messages */}
                  {mysqlSyncResult && (
                    <div className="bg-green-100 border border-green-200 p-4 rounded-lg text-xs text-green-900 space-y-1">
                      <p className="font-bold flex items-center">
                        <Check className="w-4 h-4 text-green-600 mr-1 shrink-0" />
                        ซิงค์สแกนสำเร็จจาก MySQL Server!
                      </p>
                      <ul className="list-disc list-inside mt-1 space-y-0.5 ml-1 font-sans text-[11px] text-green-800">
                        <li>พบข้อมูลสแกนทั้งหมดใน DB: <strong className="font-mono">{mysqlSyncResult.totalRows}</strong> รายการ</li>
                        <li>นำเข้าข้อมูลหน่วยนับนับใหม่: <strong className="font-bold text-green-700">+{mysqlSyncResult.importedCount}</strong> รายการสำเร็จ</li>
                        <li>ข้ามรายการที่เคยซิงค์แล้ว: <strong className="font-mono text-slate-500">{mysqlSyncResult.skippedCount}</strong> รายการ</li>
                      </ul>
                    </div>
                  )}

                  {mysqlSyncError && (
                    <div className="bg-red-50 border border-red-200 p-4 rounded-lg text-xs text-red-900 leading-relaxed flex items-start space-x-2">
                      <AlertCircle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
                      <div>
                        <p className="font-bold">❌ การเชื่อมต่อล้มเหลว</p>
                        <p className="text-[11px] text-red-700 mt-1">{mysqlSyncError}</p>
                        <p className="text-[10px] text-slate-400 mt-2">
                          * หมายเหตุ: หากใช้งานโปรแกรมบน Cloud เวอร์ชันทดสอบ ระบบอาจไม่สามารถข้ามเครือข่ายเข้าสู่ฐานข้อมูล Localhost ของท่านได้โดยตรง แต่หากท่านรันโปรแกรมนี้บนเซิร์ฟเวอร์ย่อยในองค์กรเดียวกัน จะทำงานเชื่อมต่อได้ทันที
                        </p>
                      </div>
                    </div>
                  )}

                  {/* Submit Sync Button */}
                  <div className="pt-2 flex justify-end space-x-2">
                    <button 
                      type="button"
                      onClick={() => {
                        setIsScanModalOpen(false);
                        fetchSummary();
                      }}
                      className="border border-slate-300 hover:bg-slate-50 text-slate-700 text-xs font-bold px-4 py-2.5 rounded"
                    >
                      ยกเลิก / ปิดหน้ารายการ
                    </button>
                    <button
                      type="button"
                      disabled={isSyncingMysql}
                      onClick={triggerMysqlSync}
                      className={`text-white text-xs font-bold px-6 py-2.5 rounded shadow flex items-center space-x-1.5 ${isSyncingMysql ? "bg-slate-400 cursor-not-allowed" : "bg-blue-600 hover:bg-blue-700"}`}
                    >
                      {isSyncingMysql ? (
                        <>
                          <RefreshCw className="w-4 h-4 animate-spin" />
                          <span>กำลังดึงข้อมูลจาก Server...</span>
                        </>
                      ) : (
                        <>
                          <Zap className="w-4 h-4 fill-cyan-300 text-cyan-300" />
                          <span>ดึงข้อมูลความคืบหน้านับ (ซิงค์ MySQL)</span>
                        </>
                      )}
                    </button>
                  </div>
                </div>
              ) : (
                <form onSubmit={handleAddScanSubmit} className="space-y-4">
                  
                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-1">
                      รหัส Part Number (รองรับสแกนเนอร์บาร์โค้ดไร้สาย / สแกนเนอร์ USB)
                    </label>
                    <div className="relative">
                      <input 
                        type="text" 
                        ref={scanInputRef}
                        required={activeSyncTab === "manual"}
                        placeholder="สแกนหรือพิมพ์เลขพาร์ทตรงนี้..."
                        value={scanPartNumber}
                        onChange={(e) => setScanPartNumber(e.target.value)}
                        className="w-full bg-slate-50 border-2 border-blue-300 font-mono rounded px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500 focus:bg-white"
                      />
                      <span className="absolute right-3 top-2.5 bg-blue-100 text-blue-700 text-[10px] px-2 py-0.5 rounded font-bold">
                        SCANNER READY
                      </span>
                    </div>
                    <p className="text-[10px] text-slate-400 mt-1">
                      * เมื่อตัวสแกนอ่านบาร์โค้ด จะทำการค้นหาน้ำหนัก Kg Per Meter ในมาสเตอร์มาประมวลผลทันที
                    </p>
                  </div>

                  <div className="grid grid-cols-2 gap-3">
                    <button 
                      type="button"
                      onClick={() => setScanBoxType("FULL")}
                      className={`p-3 rounded border text-center font-bold text-xs transition ${scanBoxType === "FULL" ? "bg-blue-600 border-blue-600 text-white" : "bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100"}`}
                    >
                      <span className="block text-md mb-0.5">📦 กล่องเต็ม</span>
                      <span>FULL (ใส่เมตรตรง)</span>
                    </button>

                    <button 
                      type="button"
                      onClick={() => setScanBoxType("WEIGHT")}
                      className={`p-3 rounded border text-center font-bold text-xs transition ${scanBoxType === "WEIGHT" ? "bg-amber-500 border-amber-500 text-white" : "bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100"}`}
                    >
                      <span className="block text-md mb-0.5">⚖️ กล่องชั่งน้ำหนัก</span>
                      <span>WEIGHT (ป้อน กก.)</span>
                    </button>
                  </div>

                  {scanBoxType === "FULL" ? (
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">
                        ค่าความยาวตามกล่องเต็ม (เมตรเมตรเมตร: meter_value)
                      </label>
                      <input 
                        type="number" 
                        step="any"
                        placeholder="เช่น 100, 500, 1000"
                        value={scanMeterValue}
                        onChange={(e) => setScanMeterValue(e.target.value)}
                        className="w-full border border-slate-300 font-mono rounded px-3 py-1.5 text-sm"
                      />
                    </div>
                  ) : (
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">
                        น้ำหนักที่ชั่งได้ทั้งหมดลบกล่องเปล่าแล้ว (กิโลกรัม: weight_value)
                      </label>
                      <input 
                        type="number" 
                        step="any"
                        placeholder="เช่น 27.70, 15.5"
                        value={scanWeightValue}
                        onChange={(e) => setScanWeightValue(e.target.value)}
                        className="w-full border border-slate-300 font-mono rounded px-3 py-1.5 text-sm"
                      />
                    </div>
                  )}

                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-1">แผนกผู้รับผิดชอบการนับ (Department)</label>
                    <select 
                      value={scanDepartment}
                      onChange={(e) => setScanDepartment(e.target.value)}
                      className="w-full border border-slate-300 rounded px-3 py-1.5 text-sm"
                    >
                      <option value="TT2420F">TT2420F (สายงานหลัก)</option>
                      <option value="TT3300">TT3300 (สายงานย่อย)</option>
                      <option value="STORE-A">STORE-A (โกดังคหลังสินค้า)</option>
                    </select>
                  </div>

                  {scanStatusMsg && (
                    <div className={`p-2.5 rounded text-xs leading-relaxed flex items-start space-x-1.5 ${scanStatusMsg.type === "success" ? "bg-green-100 border border-green-200 text-green-800" : "bg-red-100 border border-red-200 text-red-800"}`}>
                      <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                      <span>{scanStatusMsg.text}</span>
                    </div>
                  )}

                  <div className="pt-2 flex justify-end space-x-2">
                    <button 
                      type="button" 
                      onClick={() => {
                        setIsScanModalOpen(false);
                        fetchSummary();
                      }}
                      className="border border-slate-300 hover:bg-slate-50 text-slate-700 text-xs font-bold px-4 py-2 rounded"
                    >
                      เสร็จสิ้น / ปิดหน้าจอ
                    </button>
                    <button 
                      type="submit" 
                      className="bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold px-5 py-2 rounded shadow"
                    >
                      สแกนนับเข้า [ENTER]
                    </button>
                  </div>

                </form>
              )}
            </div>
          </div>
        </div>
      )}

      {/* MODAL 2: ADD OR EDIT CONVERSION PART MASTER */}
      {editingPart && (
        <div className="fixed inset-0 bg-black/50 flex items-center justify-center p-4 z-50 animate-fade-in">
          <div className="bg-white rounded-lg shadow-2xl max-w-sm w-full overflow-hidden border border-slate-200">
            
            <div className="bg-indigo-600 text-white p-4 flex items-center justify-between">
              <h3 className="font-bold text-sm">
                {isNewPart ? "เพิ่มพาร์ทลง Conversion Class" : `แก้ไขข้อมูล: ${editingPart.part_number}`}
              </h3>
              <button 
                onClick={() => setEditingPart(null)} 
                className="text-white hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <form onSubmit={handleSavePartMaster} className="p-4 space-y-3">
              
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">Part Number</label>
                <input 
                  type="text" 
                  disabled={!isNewPart}
                  required
                  placeholder="เช่น 960H82015042-032"
                  value={editingPart.part_number || ""}
                  onChange={(e) => setEditingPart({ ...editingPart, part_number: e.target.value })}
                  className="w-full border border-slate-300 disabled:bg-slate-100 font-mono rounded px-3 py-1.5 text-xs focus:ring-1 focus:ring-indigo-500"
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">ชื่อพาร์ท / รายละเอียดสินค้า (Part Name)</label>
                <input 
                  type="text" 
                  placeholder="รายละเอียดโมเดล"
                  value={editingPart.part_name || ""}
                  onChange={(e) => setEditingPart({ ...editingPart, part_name: e.target.value })}
                  className="w-full border border-slate-300 font-sans rounded px-3 py-1.5 text-xs focus:ring-1 focus:ring-indigo-500"
                />
              </div>

              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">ขนาด (Dia)</label>
                  <input 
                    type="text" 
                    placeholder="เช่น Φ5"
                    value={editingPart.dia || ""}
                    onChange={(e) => setEditingPart({ ...editingPart, dia: e.target.value })}
                    className="w-full border border-slate-300 font-mono rounded px-3 py-1.5 text-xs focus:ring-1 focus:ring-indigo-500"
                  />
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">ลักษณะ Description</label>
                  <input 
                    type="text" 
                    placeholder="เช่น TT2420F"
                    value={editingPart.description || ""}
                    onChange={(e) => setEditingPart({ ...editingPart, description: e.target.value })}
                    className="w-full border border-slate-300 font-mono rounded px-3 py-1.5 text-xs focus:ring-1 focus:ring-indigo-500"
                  />
                </div>
              </div>

              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">แหล่งเก็บ (SLoc)</label>
                  <input 
                    type="text" 
                    placeholder="เช่น 0127, 0124"
                    value={editingPart.type || "0127"}
                    onChange={(e) => setEditingPart({ ...editingPart, type: e.target.value })}
                    className="w-full border border-slate-300 font-mono rounded px-3 py-1.5 text-xs focus:ring-1 focus:ring-indigo-500"
                  />
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">ความหนาแน่น Density</label>
                  <input 
                    type="number" 
                    step="any"
                    placeholder="เมตรต่อ กก."
                    value={editingPart.density || ""}
                    onChange={(e) => {
                      const de = parseFloat(e.target.value) || 0;
                      const computedKgPerM = de > 0 ? (1 / de) : editingPart.kg_per_meter;
                      setEditingPart({ ...editingPart, density: de, kg_per_meter: Number(computedKgPerM.toFixed(5)) });
                    }}
                    className="w-full border border-slate-300 font-mono rounded px-3 py-1.5 text-xs focus:ring-1 focus:ring-indigo-500"
                  />
                </div>
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">น้ำหนักพาร์ทตัวแลกเปลี่ยน (Kg Per Meter)</label>
                <input 
                  type="number" 
                  step="any"
                  required
                  placeholder="เช่น 0.845"
                  value={editingPart.kg_per_meter || ""}
                  onChange={(e) => setEditingPart({ ...editingPart, kg_per_meter: parseFloat(e.target.value) || 0 })}
                  className="w-full border border-slate-300 font-mono rounded px-3 py-1.5 text-xs focus:ring-1 focus:ring-indigo-500"
                />
                <span className="text-[10px] text-slate-400 mt-1 block leading-tight">
                  * จะใช้หารค่าน้ำหนักชั่ง (WEIGHT) ให้เป็นเมตร (คำนวณอัตโนมัติจาก 1/Density)
                </span>
              </div>

              <div className="pt-2 flex justify-end space-x-2">
                <button 
                  type="button" 
                  onClick={() => setEditingPart(null)}
                  className="border border-slate-300 text-slate-700 text-xs px-3 py-1.5 rounded"
                >
                  ยกเลิก
                </button>
                <button 
                  type="submit" 
                  className="bg-indigo-600 hover:bg-indigo-700 text-white text-xs px-4 py-1.5 rounded font-bold"
                >
                  บันทึกข้อมูลหลัก
                </button>
              </div>

            </form>
          </div>
        </div>
      )}

    </div>
  );
}
