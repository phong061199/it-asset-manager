import { useState, useEffect, useMemo, useCallback } from "react";
import {
  Search, Plus, Pencil, Trash2, X, LayoutDashboard, Laptop2, Wrench,
  Download, Upload, AlertTriangle, CheckCircle2, ServerCog, WifiOff,
  Users, GraduationCap, Monitor, Tablet, Wifi, Projector, Tv, ShieldCheck,
  Sparkles, RotateCcw, Menu, Check, Filter, RefreshCw, Maximize2, Minimize2,
  GripVertical, ArrowLeftRight, ChevronLeft, ChevronRight, Database, Table,
  BarChart3, FileSpreadsheet, Eye, History, Clock, ArrowRight, User,
  ChevronDown, UserPlus, Shield, Lock, LogOut, KeyRound, EyeOff
} from "lucide-react";
import * as XLSX from "xlsx";
import { api } from "./api.js";
import seedAssets from "../backend/data/seed_assets.json";
import seedRepairs from "../backend/data/seed_repairs.json";

// 12 Danh mục Sheet tách riêng chuẩn file Excel ENL ASSET 26-27 (Auto-Watch Active)
export const DEFAULT_SHEET_SECTIONS = [
  {
    id: "New Laptop 03-2026",
    label: "New Laptop 03-2026",
    shortLabel: "New Laptop 03-2026",
    icon: Sparkles,
    tabBg: "#F1F5F9",
    tabFg: "#334155",
    tabBorder: "#CBD5E1",
    tagBg: "#EEF2FF",
    tagFg: "#4F46E5",
    columns: [
      { key: "contract", label: "Hợp đồng" },
      { key: "ccdc", label: "Mã CCDC" },
      { key: "serial", label: "S/N", mono: true },
      { key: "department", label: "Departments" },
      { key: "assignedTo", label: "Người dùng hiện tại", bold: true },
      { key: "model", label: "Dòng máy" },
      { key: "position", label: "Chức vụ" },
      { key: "status", label: "Tình trạng", isStatus: true },
    ],
  },
  {
    id: "LAPTOP",
    label: "LAPTOP (Updated 08/2026)",
    shortLabel: "LAPTOP",
    icon: Laptop2,
    tabBg: "#86EFAC", // Light green
    tabFg: "#14532D",
    tabBorder: "#4ADE80",
    hasUnderline: true,
    tagBg: "#DCFCE7",
    tagFg: "#15803D",
    columns: [
      { key: "contract", label: "Hợp đồng" },
      { key: "ccdc", label: "Mã CCDC" },
      { key: "serial", label: "S/N", mono: true },
      { key: "department", label: "Departments" },
      { key: "assignedTo", label: "Người dùng hiện tại", bold: true },
      { key: "model", label: "Dòng máy" },
      { key: "position", label: "Chức vụ" },
      { key: "status", label: "Tình trạng", isStatus: true },
      { key: "note", label: "Ghi chú" },
    ],
  },
  {
    id: "USER",
    label: "USER (GV & NV)",
    shortLabel: "USER",
    icon: Users,
    tabBg: "#86EFAC", // Light green
    tabFg: "#14532D",
    tabBorder: "#4ADE80",
    tagBg: "#DCFCE7",
    tagFg: "#15803D",
    columns: [
      { key: "contract", label: "Hợp đồng" },
      { key: "ccdc", label: "Mã CCDC" },
      { key: "serial", label: "S/N", mono: true },
      { key: "department", label: "Departments" },
      { key: "assignedTo", label: "Người dùng hiện tại", bold: true },
      { key: "model", label: "Dòng máy" },
      { key: "position", label: "Chức vụ" },
      { key: "status", label: "Tình trạng", isStatus: true },
      { key: "note", label: "Ghi chú" },
    ],
  },
  {
    id: "HS",
    label: "HS (Trolley Học sinh)",
    shortLabel: "HS",
    icon: GraduationCap,
    tabBg: "#86EFAC", // Light green
    tabFg: "#14532D",
    tabBorder: "#4ADE80",
    tagBg: "#DCFCE7",
    tagFg: "#15803D",
    columns: [
      { key: "contract", label: "Hợp đồng" },
      { key: "ccdc", label: "Mã CCDC" },
      { key: "serial", label: "S/N", mono: true },
      { key: "department", label: "Departments" },
      { key: "assignedTo", label: "Người dùng hiện tại", bold: true },
      { key: "model", label: "Dòng máy" },
      { key: "position", label: "Chức vụ" },
      { key: "status", label: "Tình trạng", isStatus: true },
      { key: "note", label: "Ghi chú (Máy cũ GV/NV)" },
      { key: "direct", label: "Direct" },
    ],
  },
  {
    id: "CPU + LCD",
    label: "CPU + LCD (08/2026)",
    shortLabel: "CPU + LCD",
    icon: Monitor,
    tabBg: "#C25E00", // Brown / copper
    tabFg: "#FFFFFF",
    tabBorder: "#9A4A00",
    tagBg: "#FFF7ED",
    tagFg: "#C2410C",
    columns: [
      { key: "assetType", label: "PL CCDC/TSCĐ" },
      { key: "ccdc", label: "Mã CCDC/TSCĐ" },
      { key: "model", label: "Tên CCDC/TSCĐ", bold: true },
      { key: "serial", label: "S/N", mono: true },
      { key: "unit", label: "ĐVT" },
      { key: "bookQty", label: "SL Sổ sách" },
      { key: "actualQty", label: "Thực tế" },
      { key: "diffQty", label: "Chênh lệch" },
      { key: "department", label: "KK_Vị trí" },
    ],
  },
  {
    id: "CPU + LCD 2026",
    label: "CPU + LCD 2026",
    shortLabel: "CPU + LCD 2026",
    icon: Monitor,
    tabBg: "#F1F5F9",
    tabFg: "#334155",
    tabBorder: "#CBD5E1",
    tagBg: "#ECFEFF",
    tagFg: "#0891B2",
    columns: [
      { key: "assetType", label: "PL CCDC/TSCĐ" },
      { key: "ccdc", label: "Mã CCDC/TSCĐ" },
      { key: "model", label: "Tên CCDC/TSCĐ", bold: true },
      { key: "serial", label: "S/N", mono: true },
      { key: "unit", label: "ĐVT" },
      { key: "department", label: "KK_Vị trí" },
      { key: "status", label: "Tình trạng", isStatus: true },
      { key: "note", label: "Note" },
    ],
  },
  {
    id: "IPADS 25-26",
    label: "IPADS 25-26",
    shortLabel: "IPADS 25-26",
    icon: Tablet,
    tabBg: "#E11D48", // Vivid Red
    tabFg: "#FFFFFF",
    tabBorder: "#BE123C",
    tagBg: "#FFE4E6",
    tagFg: "#BE123C",
    columns: [
      { key: "serial", label: "S/N", mono: true },
      { key: "assignedTo", label: "Username", bold: true },
      { key: "department", label: "Location" },
      { key: "ccdc", label: "CCDC" },
      { key: "purchasedYear", label: "Purchased year" },
      { key: "status", label: "Tình trạng", isStatus: true },
      { key: "note", label: "Note" },
    ],
  },
  {
    id: "AP CISCO 25-26",
    label: "AP CISCO 25-26",
    shortLabel: "AP CISCO 25-26",
    icon: Wifi,
    tabBg: "#FACC15", // Bright Yellow
    tabFg: "#000000",
    tabBorder: "#EAB308",
    tagBg: "#FEF08A",
    tagFg: "#854D0E",
    columns: [
      { key: "assignedTo", label: "AP Name", bold: true },
      { key: "department", label: "Location" },
      { key: "ipAddress", label: "IP Address", mono: true },
      { key: "model", label: "AP Model" },
      { key: "serial", label: "AP MAC", mono: true },
      { key: "status", label: "Admin Status", isStatus: true },
      { key: "poeStatus", label: "PoE Status" },
      { key: "speed", label: "Speed Eth0" },
      { key: "apMode", label: "AP Mode" },
    ],
  },
  {
    id: "PROJECTOR",
    label: "PROJECTOR",
    shortLabel: "PROJECTOR",
    icon: Projector,
    tabBg: "#0284C7", // Cyan / sky blue
    tabFg: "#FFFFFF",
    tabBorder: "#0369A1",
    tagBg: "#E0F2FE",
    tagFg: "#0369A1",
    columns: [
      { key: "brand", label: "BRAND" },
      { key: "model", label: "Model", bold: true },
      { key: "serial", label: "SỐ SERIAL NO", mono: true },
      { key: "quantity", label: "SL" },
      { key: "unit", label: "ĐVT" },
      { key: "department", label: "Location" },
      { key: "lampTime", label: "Lamp time (h)" },
      { key: "status", label: "NOTE / Tình trạng", isStatus: true },
      { key: "checkStatus", label: "TV / Check" },
    ],
  },
  {
    id: "TV SamSung",
    label: "TV SamSung",
    shortLabel: "TV SamSung",
    icon: Tv,
    tabBg: "#EA580C", // Amber / orange
    tabFg: "#FFFFFF",
    tabBorder: "#C2410C",
    tagBg: "#FFEDD5",
    tagFg: "#C2410C",
    columns: [
      { key: "brand", label: "BRAND" },
      { key: "model", label: "Model", bold: true },
      { key: "serial", label: "SỐ SERIAL NUMBER", mono: true },
      { key: "quantity", label: "SỐ LƯỢNG" },
      { key: "unit", label: "ĐƠN VỊ" },
      { key: "department", label: "Location" },
      { key: "status", label: "Tình trạng", isStatus: true },
    ],
  },
  {
    id: "CV",
    label: "CV (Danh bạ GV & NV)",
    shortLabel: "CV",
    icon: Users,
    tabBg: "#F1F5F9",
    tabFg: "#334155",
    tabBorder: "#CBD5E1",
    tagBg: "#F8FAFC",
    tagFg: "#475569",
    columns: [
      { key: "employeeId", label: "Mã NV (ID)", mono: true },
      { key: "assignedTo", label: "Họ và tên", bold: true },
      { key: "position", label: "Chức vụ (Pos2)" },
      { key: "department", label: "Phân loại / Bộ phận" },
      { key: "status", label: "Tình trạng", isStatus: true },
    ],
  },
  {
    id: "cv2",
    label: "cv2 (Phân loại chức vụ)",
    shortLabel: "cv2",
    icon: ShieldCheck,
    tabBg: "#F1F5F9",
    tabFg: "#334155",
    tabBorder: "#CBD5E1",
    tagBg: "#F8FAFC",
    tagFg: "#475569",
    columns: [
      { key: "position", label: "Chức vụ", bold: true },
      { key: "department", label: "Phân loại / Tên gọi" },
      { key: "status", label: "Trạng thái", isStatus: true },
    ],
  },
];

const DEFAULT_MAP = Object.fromEntries(DEFAULT_SHEET_SECTIONS.map((s) => [s.id, s]));

export const TROLLEY_OPTIONS = [
  "Trolley Laptop 01",
  "Trolley Laptop 02",
  "Trolley Laptop 03",
];

function uid(prefix) {
  return prefix + "_" + Math.random().toString(36).slice(2, 10);
}

function cleanCell(val) {
  if (val === null || val === undefined) return "";
  if (val instanceof Date) {
    return val.toISOString().slice(0, 10);
  }
  return String(val)
    .replace(/\u00a0/g, " ")
    .replace(/\u200b/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .normalize("NFC");
}

function normStatus(s) {
  const t = cleanCell(s).toLowerCase();
  if (!t) return "unknown";
  if (
    t.includes("hư") ||
    t.includes("hong") ||
    t.includes("hỏng") ||
    t.includes("lỗi") ||
    t.includes("bể") ||
    t.includes("cháy") ||
    t.includes("thất lạc") ||
    t.includes("mất nguồn") ||
    t.includes("không lên") ||
    t.includes("disabled")
  ) {
    return "broken";
  }
  if (t.includes("mờ") || t.includes("vàng") || t.includes("ám hồng") || t.includes("lệch màu") || t.includes("chưa trả")) {
    return "warning";
  }
  return "ok";
}

function StatusPill({ status }) {
  const kind = normStatus(status);
  const map = {
    ok: { bg: "#EAF7F1", fg: "#0F8A5F", label: status || "Hoạt động tốt", Icon: CheckCircle2 },
    warning: { bg: "#FFF8E6", fg: "#B5560B", label: status || "Cần kiểm tra", Icon: AlertTriangle },
    broken: { bg: "#FDECEC", fg: "#C0392B", label: status || "Hư hỏng / Lỗi", Icon: AlertTriangle },
    unknown: { bg: "#F1F2F4", fg: "#5B6270", label: status || "Bình thường", Icon: CheckCircle2 },
  };
  const c = map[kind];
  const Icon = c.Icon;
  return (
    <span
      style={{ background: c.bg, color: c.fg }}
      className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-xs font-medium max-w-[240px] truncate"
      title={status || "Đang sử dụng"}
    >
      <Icon size={12} strokeWidth={2.5} className="shrink-0" />
      <span className="truncate">{c.label}</span>
    </span>
  );
}



function Modal({ title, onClose, children }) {
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/60 backdrop-blur-xs" onClick={onClose}>
      <div className="bg-white rounded-2xl w-full max-w-xl max-h-[90vh] overflow-y-auto shadow-2xl border border-slate-100" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between px-6 py-4 border-b border-slate-100 sticky top-0 bg-white rounded-t-2xl z-10">
          <h3 className="font-semibold text-base text-slate-800">{title}</h3>
          <button onClick={onClose} className="p-1 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100 transition-colors">
            <X size={18} />
          </button>
        </div>
        <div className="p-6">{children}</div>
      </div>
    </div>
  );
}



function Field({ label, children, note }) {
  return (
    <label className="block mb-3">
      <div className="flex items-center justify-between mb-1">
        <span className="block text-xs font-semibold text-slate-700">{label}</span>
        {note && <span className="text-[11px] text-emerald-600 font-medium">{note}</span>}
      </div>
      {children}
    </label>
  );
}



const inputCls = "w-full border border-slate-300 rounded-lg px-3 py-2 text-xs text-slate-900 outline-none focus:ring-2 focus:ring-emerald-500 focus:border-transparent transition-all bg-white hover:border-slate-400";

// BẢNG THỐNG KÊ MA TRẬN Y NHƯ TRONG ẢNH UPLOAD (CẬP NHẬT 2025) VÀ PIVOT DYNAMIC THEO SHEET
function MatrixStatsView({ assets, onSelectSheet }) {
  // Sheet được chọn để show thống kê
  const [selectedSheet, setSelectedSheet] = useState("LAPTOP_MATRIX");
  const [dataSource, setDataSource] = useState("2025_IMAGE"); // "2025_IMAGE" | "LIVE_DB"

  // Dữ liệu ma trận chuẩn y hệt 100% trong hình ảnh user upload
  const snapshot2025 = {
    title: "Cập nhật 2025",
    lenovoRows: [
      { name: "Học sinh", c1: 33, c2: 0, c3: 0, c4: 30, c5: 6, c6: 5 },
      { name: "KG", c1: 2, c2: 0, c3: 0, c4: 3, c5: 2, c6: 0 },
      { name: "Tiểu học", c1: 11, c2: 1, c3: 0, c4: 17, c5: 5, c6: 0 },
      { name: "Trung học", c1: 5, c2: 0, c3: 0, c4: 17, c5: 11, c6: 0 },
      { name: "Hư hỏng", c1: 2, c2: 0, c3: 0, c4: 6, c5: 0, c6: 1 },
      { name: "IT", c1: 1, c2: 0, c3: 0, c4: 3, c5: 0, c6: 0 },
      { name: "Khaisangcorp", c1: 1, c2: 0, c3: 0, c4: 7, c5: 0, c6: 0 },
      { name: "Admin", c1: 5, c2: 0, c3: 0, c4: 8, c5: 2, c6: 0 },
      { name: "Whole School", c1: 5, c2: 0, c3: 0, c4: 6, c5: 5, c6: 0 },
      { name: "Tổng số laptop", c1: 65, c2: 1, c3: 0, c4: 97, c5: 31, c6: 6, isTotal: true },
    ],
    hpRows: [
      { name: "Học sinh", c1: 0, c2: 0, c3: 0, c4: 0, c5: 0, c6: 0 },
      { name: "KG", c1: 0, c2: 0, c3: 0, c4: 0, c5: 0, c6: 0 },
      { name: "Tiểu học", c1: 0, c2: 1, c3: 0, c4: 0, c5: 0, c6: 0 },
      { name: "Trung học", c1: 0, c2: 0, c3: 0, c4: 0, c5: 1, c6: 0 },
      { name: "Hư hỏng", c1: 0, c2: 0, c3: 0, c4: 0, c5: 0, c6: 0 },
      { name: "IT", c1: 0, c2: 1, c3: 0, c4: 0, c5: 0, c6: 0 },
      { name: "Khaisangcorp", c1: 0, c2: 0, c3: 0, c4: 0, c5: 0, c6: 0 },
      { name: "Admin", c1: 0, c3: 0, c2: 3, c4: 0, c5: 4, c6: 0 },
      { name: "Whole School", c1: 0, c2: 0, c3: 0, c4: 0, c5: 0, c6: 0 },
      { name: "Tổng số laptop", c1: 0, c2: 5, c3: 0, c4: 0, c5: 5, c6: 0, isTotal: true },
    ],
    dellRows: [
      { name: "Hư hỏng", c1: 2 },
      { name: "Tổng số laptop", c1: 2, isTotal: true },
    ],
    summaryRows: [
      { dept: "Học sinh", count: 74 },
      { dept: "KG", count: 7 },
      { dept: "Tiểu học", count: 35 },
      { dept: "Trung học", count: 34 },
      { dept: "Hư hỏng", count: 11 },
      { dept: "IT", count: 5 },
      { dept: "Khaisangcorp", count: 8 },
      { dept: "Admin", count: 22 },
      { dept: "Whole School", count: 16 },
      { dept: "Tổng cộng", count: 212, isGrandTotal: true },
    ],
  };

  // Dữ liệu tính toán LIVE từ Database SQLite (Chính xác 218 máy thuộc Sheet LAPTOP)
  const liveLaptopStats = useMemo(() => {
    const laptops = assets.filter((a) => a.category === "LAPTOP");
    const depts = [
      "Học sinh", "KG", "Tiểu học", "Trung học", "Hư hỏng", "IT", "Khaisangcorp", "Admin", "Whole School"
    ];

    const matchDept = (d) => {
      if (!d) return "Học sinh";
      const s = d.toLowerCase();
      if (s === "hs" || s.includes("học sinh")) return "Học sinh";
      if (s === "kg" || s.includes("ey") || s.includes("mầm non")) return "KG";
      if (s === "pri" || s === "ele" || s.includes("tiểu")) return "Tiểu học";
      if (s === "sec" || s.includes("trung")) return "Trung học";
      if (s === "hư" || s.includes("hỏng")) return "Hư hỏng";
      if (s === "it") return "IT";
      if (s.includes("khai sáng") || s.includes("khaisang")) return "Khaisangcorp";
      if (s.includes("admin") || s.includes("staff")) return "Admin";
      if (s.includes("whole")) return "Whole School";
      return "Admin";
    };

    const counts = {};
    depts.forEach((d) => (counts[d] = 0));

    const lenovoMatrix = {};
    const hpMatrix = {};
    const dellMatrix = {};
    depts.forEach((d) => {
      lenovoMatrix[d] = { c1: 0, c2: 0, c3: 0, c4: 0, c5: 0, c6: 0 };
      hpMatrix[d] = { c1: 0, c2: 0, c3: 0, c4: 0, c5: 0, c6: 0 };
      dellMatrix[d] = { c1: 0 };
    });

    laptops.forEach((l) => {
      const d = matchDept(l.department);
      counts[d] = (counts[d] || 0) + 1;

      const m = (l.model || "").toUpperCase();
      const c = (l.contract || "").toUpperCase();

      if (m.includes("E480") || m.includes("480")) {
        if (c.includes("VẠN PHÚC") || c.includes("18-19")) {
          lenovoMatrix[d].c1 += 1;
        } else {
          lenovoMatrix[d].c4 += 1;
        }
      } else if (m.includes("E490") || m.includes("490")) {
        if (c.includes("VẠN PHÚC") || c.includes("18-19")) {
          lenovoMatrix[d].c2 += 1;
        } else {
          lenovoMatrix[d].c5 += 1;
        }
      } else if (m.includes("L470") || m.includes("470")) {
        if (c.includes("VẠN PHÚC") || c.includes("18-19")) {
          lenovoMatrix[d].c3 += 1;
        } else {
          lenovoMatrix[d].c6 += 1;
        }
      } else if (m.includes("PROBOOK") || m.includes("HP")) {
        if (m.includes("G7")) {
          hpMatrix[d].c5 += 1;
        } else {
          hpMatrix[d].c2 += 1;
        }
      } else if (m.includes("DELL") || m.includes("3540")) {
        dellMatrix[d].c1 += 1;
      }
    });

    const lenovoRows = depts.map((d) => ({
      name: d,
      ...lenovoMatrix[d],
    }));
    lenovoRows.push({
      name: "Tổng số laptop",
      c1: lenovoRows.reduce((s, r) => s + r.c1, 0),
      c2: lenovoRows.reduce((s, r) => s + r.c2, 0),
      c3: lenovoRows.reduce((s, r) => s + r.c3, 0),
      c4: lenovoRows.reduce((s, r) => s + r.c4, 0),
      c5: lenovoRows.reduce((s, r) => s + r.c5, 0),
      c6: lenovoRows.reduce((s, r) => s + r.c6, 0),
      isTotal: true,
    });

    const hpRows = depts.map((d) => ({
      name: d,
      ...hpMatrix[d],
    }));
    hpRows.push({
      name: "Tổng số laptop",
      c1: hpRows.reduce((s, r) => s + r.c1, 0),
      c2: hpRows.reduce((s, r) => s + r.c2, 0),
      c3: hpRows.reduce((s, r) => s + r.c3, 0),
      c4: hpRows.reduce((s, r) => s + r.c4, 0),
      c5: hpRows.reduce((s, r) => s + r.c5, 0),
      c6: hpRows.reduce((s, r) => s + r.c6, 0),
      isTotal: true,
    });

    const dellRows = [
      { name: "Hư hỏng", c1: dellMatrix["Hư hỏng"]?.c1 || 0 },
      { name: "Tổng số laptop", c1: Object.values(dellMatrix).reduce((s, r) => s + r.c1, 0), isTotal: true },
    ];

    const total = laptops.length;
    const summary = depts.map((d) => ({ dept: d, count: counts[d] || 0 }));
    summary.push({ dept: "Tổng cộng", count: total, isGrandTotal: true });

    return { summary, total, lenovoRows, hpRows, dellRows };
  }, [assets]);

  // Pivot thống kê tổng quát cho bất kỳ Sheet nào khác
  const dynamicSheetPivot = useMemo(() => {
    if (selectedSheet === "LAPTOP_MATRIX") return null;

    const sheetItems = assets.filter((a) => a.category === selectedSheet);
    const byDept = {};
    const byModel = {};
    const matrix = {};

    sheetItems.forEach((item) => {
      const d = item.department || "Khác";
      const m = item.model || item.brand || item.position || "Tiêu chuẩn";

      byDept[d] = (byDept[d] || 0) + 1;
      byModel[m] = (byModel[m] || 0) + 1;

      if (!matrix[d]) matrix[d] = {};
      matrix[d][m] = (matrix[d][m] || 0) + 1;
    });

    const deptList = Object.keys(byDept).sort();
    const modelList = Object.keys(byModel).sort();

    return {
      sheetName: selectedSheet,
      total: sheetItems.length,
      deptList,
      modelList,
      matrix,
      byDept,
      byModel,
    };
  }, [assets, selectedSheet]);

  // Xuất bảng thống kê này ra file Excel
  const exportStatsExcel = () => {
    const wb = XLSX.utils.book_new();

    if (selectedSheet === "LAPTOP_MATRIX") {
      const rows = [
        ["CẬP NHẬT 2026 - THỐNG KÊ THIẾT BỊ LAPTOP"],
        [],
        ["Lenovo 18-19", "", "", "Lenovo 19-20", "", "", "", "Tổng cộng phòng ban"],
        ["Phòng ban", "E480", "E490", "L470", "E480", "E490", "L470", "Phòng ban", "SL"],
      ];

      snapshot2025.lenovoRows.forEach((r, idx) => {
        const sumRow = snapshot2025.summaryRows[idx] || {};
        rows.push([
          r.name, r.c1, r.c2, r.c3, r.c4, r.c5, r.c6,
          sumRow.dept || "", sumRow.count || ""
        ]);
      });

      const ws = XLSX.utils.aoa_to_sheet(rows);
      XLSX.utils.book_append_sheet(wb, ws, "Thống kê 2025");
      XLSX.writeFile(wb, "Thong-Ke-Ma-Tran-2025.xlsx");
    } else if (dynamicSheetPivot) {
      const rows = [
        [`THỐNG KÊ CHI TIẾT SHEET: ${dynamicSheetPivot.sheetName} (Tổng ${dynamicSheetPivot.total} thiết bị)`],
        [],
        ["Vị trí / Phòng ban", ...dynamicSheetPivot.modelList, "Tổng cộng"],
      ];

      dynamicSheetPivot.deptList.forEach((d) => {
        const row = [d];
        let subtotal = 0;
        dynamicSheetPivot.modelList.forEach((m) => {
          const val = dynamicSheetPivot.matrix[d]?.[m] || 0;
          row.push(val);
          subtotal += val;
        });
        row.push(subtotal);
        rows.push(row);
      });

      const ws = XLSX.utils.aoa_to_sheet(rows);
      XLSX.utils.book_append_sheet(wb, ws, "ThongKe_" + dynamicSheetPivot.sheetName.slice(0, 20));
      XLSX.writeFile(wb, `ThongKe-${dynamicSheetPivot.sheetName}.xlsx`);
    }
  };

  return (
    <div className="flex-1 flex flex-col bg-white rounded-xl shadow-xs border border-slate-200 overflow-hidden">
      {/* 1. THANH CHỌN SHEET ĐỂ SHOW BẢNG THỐNG KÊ */}
      <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 shrink-0">
        <div className="flex items-center gap-2">
          <BarChart3 size={16} className="text-emerald-600 shrink-0" />
          <span className="text-xs font-bold text-slate-800 uppercase tracking-wide">
            Chọn Sheet để xem thống kê:
          </span>

          <select
            value={selectedSheet}
            onChange={(e) => setSelectedSheet(e.target.value)}
            className="text-xs border border-slate-300 rounded-lg px-3 py-1.5 font-semibold bg-white text-slate-800 outline-none focus:ring-2 focus:ring-emerald-500 shadow-2xs"
          >
            <option value="LAPTOP_MATRIX">🌟 Cập nhật (Lenovo, HP, Dell )</option>
            <option disabled>────────── TỪNG SHEET THIẾT BỊ ──────────</option>
            {DEFAULT_SHEET_SECTIONS.map((sec) => (
              <option key={sec.id} value={sec.id}>
                {sec.label} ({assets.filter((a) => a.category === sec.id).length} thiết bị)
              </option>
            ))}
          </select>
        </div>

        <div className="flex items-center gap-2">
          {selectedSheet === "LAPTOP_MATRIX" && (
            <div className="flex items-center gap-1 bg-slate-200/80 p-0.5 rounded-lg text-xs font-semibold">
              <button
                onClick={() => setDataSource("2025_IMAGE")}
                className={
                  "px-2.5 py-1 rounded-md transition-all " +
                  (dataSource === "2025_IMAGE" ? "bg-white text-slate-900 shadow-2xs" : "text-slate-600 hover:text-slate-900")
                }
              >
                Mẫu ảnh 2025 (212 máy)
              </button>
              <button
                onClick={() => setDataSource("LIVE_DB")}
                className={
                  "px-2.5 py-1 rounded-md transition-all " +
                  (dataSource === "LIVE_DB" ? "bg-white text-emerald-800 shadow-2xs" : "text-slate-600 hover:text-slate-900")
                }
              >
                Live Database 2026 ({liveLaptopStats.total} máy)
              </button>
            </div>
          )}

          <button
            onClick={exportStatsExcel}
            className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-emerald-600 hover:bg-emerald-700 text-white transition-colors shadow-2xs"
          >
            <FileSpreadsheet size={13} /> Xuất Excel bảng này
          </button>
        </div>
      </div>

      {/* 2. KHUNG NỘI DUNG THỐNG KÊ (SCROLLABLE) */}
      <div className="flex-1 overflow-auto p-4 bg-slate-100/50">
        {/* NẾU LÀ MA TRẬN LAPTOP 2025 (CHUẨN 100% NHƯ TRONG ẢNH UPLOAD) */}
        {selectedSheet === "LAPTOP_MATRIX" && (
          <div className="max-w-[1550px] mx-auto space-y-4">
            {/* Banner Vàng Tiêu Đề */}
            <div className="bg-[#FEF08A] border border-amber-300 py-1.5 text-center font-bold text-sm text-slate-900 uppercase tracking-widest shadow-2xs rounded-t-lg">
              {dataSource === "LIVE_DB" ? "CẬP NHẬT 2026 — SỐ LIỆU LIVE TỪ SQLITE DATABASE" : "CẬP NHẬT 2025 — (MẪU ẢNH GỐC ĐỐI CHIẾU)"}
            </div>

            <div className="flex flex-col lg:flex-row items-start gap-4">
              {/* CỘT TRÁI: BẢNG LENOVO + BẢNG HP + BẢNG DELL */}
              <div className="flex-1 w-full space-y-3.5">
                {/* 1. BẢNG LENOVO (MÀU XANH LÁ NHẸ) */}
                <div className="border border-slate-300 rounded-lg overflow-hidden shadow-xs bg-white">
                  <table className="w-full text-xs text-center border-collapse">
                    <thead>
                      <tr className="bg-[#C8E6C9] text-slate-900 font-bold border-b border-slate-300">
                        <th className="py-2 px-3 text-left w-32 border-r border-slate-300 bg-slate-100">Phòng ban</th>
                        <th colSpan={3} className="py-1.5 border-r border-slate-300 bg-[#C8E6C9]">Lenovo 18-19</th>
                        <th colSpan={3} className="py-1.5 bg-[#A5D6A7]">Lenovo 19-20</th>
                      </tr>
                      <tr className="bg-[#E8F5E9] text-slate-700 font-semibold border-b border-slate-300 text-[11px]">
                        <th className="py-1.5 px-3 border-r border-slate-300 text-left bg-slate-50">Dòng máy</th>
                        <th className="py-1.5 border-r border-slate-300 w-24">ThinkPad E480</th>
                        <th className="py-1.5 border-r border-slate-300 w-24">ThinkPad E490</th>
                        <th className="py-1.5 border-r border-slate-300 w-24">ThinkPad L470</th>
                        <th className="py-1.5 border-r border-slate-300 w-24">ThinkPad E480</th>
                        <th className="py-1.5 border-r border-slate-300 w-24">ThinkPad E490</th>
                        <th className="py-1.5 w-24">ThinkPad L470</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {(dataSource === "LIVE_DB" ? liveLaptopStats.lenovoRows : snapshot2025.lenovoRows).map((r, i) => (
                        <tr
                          key={r.name}
                          className={
                            r.isTotal
                              ? "bg-[#C8E6C9] font-bold text-slate-900 border-t-2 border-slate-400"
                              : i % 2 === 1
                              ? "bg-slate-50/70 hover:bg-emerald-50/50"
                              : "bg-white hover:bg-emerald-50/50"
                          }
                        >
                          <td className={"py-1.5 px-3 text-left border-r border-slate-300 font-medium " + (r.isTotal ? "font-bold" : "text-slate-800")}>
                            {r.name}
                          </td>
                          <td className="py-1.5 border-r border-slate-200 font-mono">{r.c1}</td>
                          <td className="py-1.5 border-r border-slate-200 font-mono">{r.c2}</td>
                          <td className="py-1.5 border-r border-slate-300 font-mono">{r.c3}</td>
                          <td className="py-1.5 border-r border-slate-200 font-mono">{r.c4}</td>
                          <td className="py-1.5 border-r border-slate-200 font-mono">{r.c5}</td>
                          <td className="py-1.5 font-mono">{r.c6}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                {/* 2. BẢNG HP (MÀU XANH DƯƠNG NHẸ / LAVENDER) */}
                <div className="border border-slate-300 rounded-lg overflow-hidden shadow-xs bg-white">
                  <table className="w-full text-xs text-center border-collapse">
                    <thead>
                      <tr className="bg-[#C5D9F1] text-slate-900 font-bold border-b border-slate-300">
                        <th className="py-2 px-3 text-left w-32 border-r border-slate-300 bg-slate-100">Phòng ban</th>
                        <th colSpan={2} className="py-1.5 border-r border-slate-300 bg-[#C5D9F1]">HP 18-19</th>
                        <th colSpan={2} className="py-1.5 border-r border-slate-300 bg-[#B0CBEB]">HP 19-20</th>
                        <th colSpan={2} className="py-1.5 bg-[#9CBFE5]">HP 20-21</th>
                      </tr>
                      <tr className="bg-[#EBF2FA] text-slate-700 font-semibold border-b border-slate-300 text-[11px]">
                        <th className="py-1.5 px-3 border-r border-slate-300 text-left bg-slate-50">Dòng máy</th>
                        <th className="py-1.5 border-r border-slate-300 w-24">ProBook 440 G7</th>
                        <th className="py-1.5 border-r border-slate-300 w-24">ProBook 440 G5</th>
                        <th className="py-1.5 border-r border-slate-300 w-24">ProBook 440 G7</th>
                        <th className="py-1.5 border-r border-slate-300 w-24">ProBook 440 G5</th>
                        <th className="py-1.5 border-r border-slate-300 w-24">ProBook 440 G7</th>
                        <th className="py-1.5 w-24">ProBook 440 G5</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {(dataSource === "LIVE_DB" ? liveLaptopStats.hpRows : snapshot2025.hpRows).map((r, i) => (
                        <tr
                          key={r.name}
                          className={
                            r.isTotal
                              ? "bg-[#C5D9F1] font-bold border-t-2 border-slate-400 text-rose-700"
                              : i % 2 === 1
                              ? "bg-slate-50/70 hover:bg-blue-50/50"
                              : "bg-white hover:bg-blue-50/50"
                          }
                        >
                          <td className={"py-1.5 px-3 text-left border-r border-slate-300 font-medium " + (r.isTotal ? "font-bold text-slate-900" : "text-slate-800")}>
                            {r.name}
                          </td>
                          <td className="py-1.5 border-r border-slate-200 font-mono">{r.c1}</td>
                          <td className={"py-1.5 border-r border-slate-300 font-mono " + (r.isTotal ? "text-rose-700 font-bold" : "")}>{r.c2}</td>
                          <td className="py-1.5 border-r border-slate-200 font-mono">{r.c3 || 0}</td>
                          <td className="py-1.5 border-r border-slate-300 font-mono">{r.c4 || 0}</td>
                          <td className={"py-1.5 border-r border-slate-200 font-mono " + (r.isTotal ? "text-rose-700 font-bold" : "")}>{r.c5 || 0}</td>
                          <td className="py-1.5 font-mono">{r.c6 || 0}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                {/* 3. BẢNG DELL (MÀU HẠT DẺ / PEACH) */}
                <div className="w-64 border border-slate-300 rounded-lg overflow-hidden shadow-xs bg-white">
                  <table className="w-full text-xs text-center border-collapse">
                    <thead>
                      <tr className="bg-[#FDE68A] text-slate-900 font-bold border-b border-slate-300">
                        <th className="py-1.5 px-3 text-left border-r border-slate-300 bg-slate-100">Dell 18-19</th>
                        <th className="py-1.5 bg-[#FDE68A]">Dell Latitude 3540</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {(dataSource === "LIVE_DB" ? liveLaptopStats.dellRows : snapshot2025.dellRows).map((r) => (
                        <tr key={r.name} className={r.isTotal ? "bg-amber-100 font-bold" : "bg-white"}>
                          <td className="py-1 px-3 text-left border-r border-slate-300 font-medium text-slate-800">{r.name}</td>
                          <td className="py-1 font-mono font-bold">{r.c1}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* CỘT PHẢI: BẢNG TỔNG CỘNG PHÒNG BAN (MÀU BẠC / XÁM NHƯ HÌNH) */}
              <div className="w-full lg:w-72 shrink-0 border-2 border-slate-400 rounded-lg overflow-hidden shadow-sm bg-white">
                <table className="w-full text-xs border-collapse">
                  <thead>
                    <tr className="bg-[#E5E7EB] text-slate-900 border-b-2 border-slate-400">
                      <th colSpan={2} className="py-2.5 text-center font-bold text-sm">
                        Tổng cộng
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-300">
                    {(dataSource === "LIVE_DB" ? liveLaptopStats.summary : snapshot2025.summaryRows).map((r) => (
                      <tr
                        key={r.dept}
                        className={
                          r.isGrandTotal
                            ? "bg-rose-50 border-t-2 border-slate-500 font-bold text-sm"
                            : "hover:bg-slate-50 transition-colors"
                        }
                      >
                        <td className={"py-2 px-4 border-r border-slate-300 " + (r.isGrandTotal ? "text-rose-700 font-extrabold" : "text-slate-800 font-medium")}>
                          {r.dept}
                        </td>
                        <td className={"py-2 px-4 text-right font-mono " + (r.isGrandTotal ? "text-rose-700 font-extrabold text-base" : "text-slate-900 font-bold")}>
                          {r.count}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {/* NẾU LÀ TỪNG SHEET THIẾT BỊ RIÊNG BIỆT (PIVOT THEO VỊ TRÍ X DÒNG MÁY) */}
        {selectedSheet !== "LAPTOP_MATRIX" && dynamicSheetPivot && (
          <div className="max-w-6xl mx-auto space-y-4">
            <div className="flex items-center justify-between bg-white p-3.5 rounded-xl border border-slate-200 shadow-xs">
              <div>
                <h3 className="text-sm font-bold text-slate-800">
                  Phân bổ thiết bị: {dynamicSheetPivot.sheetName}
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Phân tích chéo giữa Vị trí / Phòng ban với Dòng thiết bị
                </p>
              </div>
              <div className="flex items-center gap-2">
                <span className="text-xs font-bold px-3 py-1 rounded-full bg-emerald-100 text-emerald-800">
                  Tổng: {dynamicSheetPivot.total} thiết bị
                </span>
                <button
                  onClick={() => onSelectSheet(selectedSheet)}
                  className="flex items-center gap-1 text-xs text-blue-600 hover:underline font-semibold"
                >
                  <Eye size={13} /> Mở bảng dữ liệu Sheet này
                </button>
              </div>
            </div>

            <div className="border border-slate-300 rounded-xl overflow-hidden shadow-xs bg-white">
              <div className="overflow-x-auto max-h-[60vh]">
                <table className="w-full text-xs text-center border-collapse">
                  <thead className="sticky top-0 bg-slate-100 z-10 border-b border-slate-300">
                    <tr className="text-slate-800 font-bold">
                      <th className="py-2.5 px-3 text-left border-r border-slate-300 bg-slate-200 min-w-[160px]">
                        Vị trí / Phòng ban
                      </th>
                      {dynamicSheetPivot.modelList.map((m) => (
                        <th key={m} className="py-2 px-2.5 border-r border-slate-200 whitespace-nowrap min-w-[90px]">
                          {m}
                        </th>
                      ))}
                      <th className="py-2 px-3 bg-slate-200 font-extrabold w-24">Tổng cộng</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {dynamicSheetPivot.deptList.map((d, idx) => {
                      let subtotal = 0;
                      return (
                        <tr key={d} className={idx % 2 === 1 ? "bg-slate-50/50 hover:bg-emerald-50/40" : "bg-white hover:bg-emerald-50/40"}>
                          <td className="py-1.5 px-3 text-left font-semibold text-slate-800 border-r border-slate-300">
                            {d}
                          </td>
                          {dynamicSheetPivot.modelList.map((m) => {
                            const val = dynamicSheetPivot.matrix[d]?.[m] || 0;
                            subtotal += val;
                            return (
                              <td
                                key={m}
                                className={
                                  "py-1.5 border-r border-slate-100 font-mono " +
                                  (val > 0 ? "font-bold text-emerald-800 bg-emerald-50/30" : "text-slate-300")
                                }
                              >
                                {val > 0 ? val : "-"}
                              </td>
                            );
                          })}
                          <td className="py-1.5 px-3 font-mono font-bold text-slate-900 bg-slate-50">
                            {subtotal}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                  <tfoot className="sticky bottom-0 bg-slate-100 font-bold border-t-2 border-slate-300">
                    <tr>
                      <td className="py-2 px-3 text-left bg-slate-200 border-r border-slate-300">
                        Tổng số thiết bị
                      </td>
                      {dynamicSheetPivot.modelList.map((m) => (
                        <td key={m} className="py-2 border-r border-slate-200 font-mono text-emerald-800 font-bold">
                          {dynamicSheetPivot.byModel[m] || 0}
                        </td>
                      ))}
                      <td className="py-2 px-3 font-mono font-extrabold text-rose-700 bg-rose-50 text-sm">
                        {dynamicSheetPivot.total}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

// BẢNG QUẢN LÝ LỊCH SỬ CHỈNH SỬA (AUDIT LOG / REVISION HISTORY)
function EditHistoryView({
  historyList,
  onRefresh,
  onClearHistory,
  initialFilter,
  onNavigateToAsset,
}) {
  const [search, setSearch] = useState(initialFilter || "");
  const [actionFilter, setActionFilter] = useState("Tất cả");
  const [categoryFilter, setCategoryFilter] = useState("Tất cả");

  useEffect(() => {
    if (initialFilter !== undefined && initialFilter !== null) setSearch(initialFilter);
  }, [initialFilter]);

  const actionTypes = [
    "Tất cả",
    "CHUYỂN HS <-> USER",
    "CẬP NHẬT THÔNG TIN",
    "SỬA TRỰC TIẾP Ô",
    "THÊM MỚI",
    "XÓA THIẾT BỊ",
    "XÓA HÀNG LOẠT",
    "ĐỒNG BỘ",
    "HỆ THỐNG",
  ];

  const filteredHistory = useMemo(() => {
    return historyList.filter((item) => {
      if (actionFilter !== "Tất cả" && item.action !== actionFilter) return false;
      if (categoryFilter !== "Tất cả" && item.category !== categoryFilter) return false;
      if (search) {
        const q = search.toLowerCase();
        const str = `${item.title || ""} ${item.serial || ""} ${item.category || ""} ${item.operator || ""} ${JSON.stringify(item.details || "")}`.toLowerCase();
        if (!str.includes(q)) return false;
      }
      return true;
    });
  }, [historyList, search, actionFilter, categoryFilter]);

  // Thống kê nhanh
  const stats = useMemo(() => {
    let switchCount = 0;
    let editCount = 0;
    let createCount = 0;
    let deleteCount = 0;

    historyList.forEach((h) => {
      if (h.action === "CHUYỂN HS <-> USER") switchCount++;
      else if (h.action === "CẬP NHẬT THÔNG TIN" || h.action === "SỬA TRỰC TIẾP Ô") editCount++;
      else if (h.action === "THÊM MỚI") createCount++;
      else if (h.action === "XÓA THIẾT BỊ" || h.action === "XÓA HÀNG LOẠT") deleteCount++;
    });

    return { total: historyList.length, switchCount, editCount, createCount, deleteCount };
  }, [historyList]);

  const exportHistoryExcel = () => {
    const wb = XLSX.utils.book_new();
    const rows = [
      ["STT", "Thời gian", "Thao tác", "Sheet", "S/N", "Tiêu đề", "Chi tiết thay đổi", "Người thực hiện"],
    ];

    filteredHistory.forEach((h, idx) => {
      let detailText = "";
      if (Array.isArray(h.details)) {
        detailText = h.details
          .map((d) => `${d.field}: ${d.oldVal ? d.oldVal + " ➔ " : ""}${d.newVal || ""}`)
          .join(" | ");
      } else if (typeof h.details === "string") {
        detailText = h.details;
      }

      rows.push([
        idx + 1,
        h.timestamp || h.createdAt,
        h.action,
        h.category || "-",
        h.serial || "-",
        h.title || "-",
        detailText || "-",
        h.operator || "Admin",
      ]);
    });

    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, "Lịch sử chỉnh sửa");
    XLSX.writeFile(wb, `Lich-Su-Chinh-Sua-${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const getActionBadge = (action) => {
    switch (action) {
      case "CHUYỂN HS <-> USER":
        return "bg-purple-100 text-purple-800 border-purple-300";
      case "CẬP NHẬT THÔNG TIN":
        return "bg-blue-100 text-blue-800 border-blue-300";
      case "SỬA TRỰC TIẾP Ô":
        return "bg-amber-100 text-amber-800 border-amber-300";
      case "THÊM MỚI":
        return "bg-emerald-100 text-emerald-800 border-emerald-300";
      case "XÓA THIẾT BỊ":
      case "XÓA HÀNG LOẠT":
        return "bg-rose-100 text-rose-800 border-rose-300";
      case "ĐỒNG BỘ":
      case "HỆ THỐNG":
      default:
        return "bg-slate-100 text-slate-800 border-slate-300";
    }
  };

  return (
    <div className="flex-1 flex flex-col bg-white rounded-xl shadow-xs border border-slate-200 overflow-hidden">
      {/* 1. TOP TOOLBAR CỦA LỊCH SỬ */}
      <div className="p-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 shrink-0">
        <div className="flex items-center gap-2">
          <History size={18} className="text-indigo-600" />
          <h2 className="text-sm font-bold text-slate-800">
            Lịch sử chỉnh sửa & Hoạt động thiết bị
          </h2>
          <span className="text-xs px-2.5 py-0.5 rounded-full bg-indigo-100 text-indigo-700 font-bold">
            {filteredHistory.length} bản ghi
          </span>
        </div>

        <div className="flex items-center gap-2">
          <button
            onClick={exportHistoryExcel}
            className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-emerald-600 hover:bg-emerald-700 text-white transition-colors shadow-2xs"
          >
            <Download size={13} /> Xuất Excel lịch sử
          </button>
          <button
            onClick={onRefresh}
            className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-slate-100 hover:bg-slate-200 text-slate-700 transition-colors"
            title="Tải lại lịch sử mới nhất"
          >
            <RefreshCw size={13} /> Làm mới
          </button>
          <button
            onClick={() => {
              if (window.confirm("Bạn có chắc chắn muốn xóa toàn bộ lịch sử chỉnh sửa? Thao tác này không thể hoàn tác.")) {
                onClearHistory();
              }
            }}
            className="flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-medium text-rose-600 hover:bg-rose-50 transition-colors border border-rose-200"
            title="Xóa nhật ký lịch sử"
          >
            <Trash2 size={13} /> Xóa nhật ký
          </button>
        </div>
      </div>

      {/* 2. STATS CARDS & FILTERS */}
      <div className="p-3 bg-white border-b border-slate-200 space-y-3 shrink-0">
        <div className="grid grid-cols-2 md:grid-cols-4 gap-2.5">
          <div className="bg-slate-50 border border-slate-200 rounded-lg p-2.5 flex items-center justify-between">
            <div>
              <div className="text-[11px] text-slate-500 font-medium">Tổng lượt chỉnh sửa</div>
              <div className="text-base font-extrabold text-slate-800">{stats.total}</div>
            </div>
            <Clock size={20} className="text-slate-400" />
          </div>

          <div className="bg-purple-50/70 border border-purple-200 rounded-lg p-2.5 flex items-center justify-between">
            <div>
              <div className="text-[11px] text-purple-700 font-medium">Chuyển HS ↔ USER</div>
              <div className="text-base font-extrabold text-purple-900">{stats.switchCount}</div>
            </div>
            <ArrowLeftRight size={20} className="text-purple-500" />
          </div>

          <div className="bg-blue-50/70 border border-blue-200 rounded-lg p-2.5 flex items-center justify-between">
            <div>
              <div className="text-[11px] text-blue-700 font-medium">Sửa thông tin & ô</div>
              <div className="text-base font-extrabold text-blue-900">{stats.editCount}</div>
            </div>
            <Pencil size={20} className="text-blue-500" />
          </div>

          <div className="bg-emerald-50/70 border border-emerald-200 rounded-lg p-2.5 flex items-center justify-between">
            <div>
              <div className="text-[11px] text-emerald-700 font-medium">Thêm mới / Xóa</div>
              <div className="text-base font-extrabold text-emerald-900">
                +{stats.createCount} / -{stats.deleteCount}
              </div>
            </div>
            <Plus size={20} className="text-emerald-500" />
          </div>
        </div>

        {/* Thanh tìm kiếm & Bộ lọc */}
        <div className="flex flex-wrap items-center gap-2 pt-1">
          <div className="relative flex-1 min-w-[220px]">
            <Search size={14} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Tìm theo Serial, Người dùng, Thao tác, Chi tiết..."
              className="w-full pl-8 pr-7 py-1.5 text-xs bg-slate-50 border border-slate-300 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 focus:bg-white"
            />
            {search && (
              <button
                onClick={() => setSearch("")}
                className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
              >
                <X size={13} />
              </button>
            )}
          </div>

          <select
            value={actionFilter}
            onChange={(e) => setActionFilter(e.target.value)}
            className="text-xs border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white text-slate-700 font-medium outline-none focus:ring-2 focus:ring-indigo-500"
          >
            {actionTypes.map((act) => (
              <option key={act} value={act}>Thao tác: {act}</option>
            ))}
          </select>

          <select
            value={categoryFilter}
            onChange={(e) => setCategoryFilter(e.target.value)}
            className="text-xs border border-slate-300 rounded-lg px-2.5 py-1.5 bg-white text-slate-700 font-medium outline-none focus:ring-2 focus:ring-indigo-500"
          >
            <option value="Tất cả">Tất cả Sheet</option>
            {DEFAULT_SHEET_SECTIONS.map((sec) => (
              <option key={sec.id} value={sec.id}>{sec.shortLabel}</option>
            ))}
          </select>

          {(search || actionFilter !== "Tất cả" || categoryFilter !== "Tất cả") && (
            <button
              onClick={() => {
                setSearch("");
                setActionFilter("Tất cả");
                setCategoryFilter("Tất cả");
              }}
              className="text-xs text-rose-600 hover:underline font-medium px-2 py-1"
            >
              Đặt lại bộ lọc
            </button>
          )}
        </div>
      </div>

      {/* 3. BẢNG DANH SÁCH LỊCH SỬ CHỈNH SỬA */}
      <div className="flex-1 overflow-auto bg-slate-50/50 p-3">
        {filteredHistory.length === 0 ? (
          <div className="h-64 flex flex-col items-center justify-center text-slate-400 text-xs">
            <Clock size={36} className="text-slate-300 mb-2" />
            <p>Không có bản ghi lịch sử nào phù hợp với bộ lọc.</p>
          </div>
        ) : (
          <div className="border border-slate-200 rounded-xl overflow-hidden bg-white shadow-2xs">
            <table className="w-full text-xs border-collapse">
              <thead className="bg-slate-100 text-slate-700 font-semibold border-b border-slate-200 sticky top-0 z-10">
                <tr>
                  <th className="py-2.5 px-3 text-center w-12 border-r border-slate-200">STT</th>
                  <th className="py-2.5 px-3 text-left w-36 border-r border-slate-200">Thời gian</th>
                  <th className="py-2.5 px-3 text-left w-44 border-r border-slate-200">Thao tác</th>
                  <th className="py-2.5 px-3 text-left w-32 border-r border-slate-200">Sheet / Thiết bị</th>
                  <th className="py-2.5 px-3 text-left border-r border-slate-200">Nội dung & Thay đổi chi tiết</th>
                  <th className="py-2.5 px-3 text-center w-24 border-r border-slate-200">Người sửa</th>
                  <th className="py-2.5 px-3 text-center w-28">Hành động</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredHistory.map((item, idx) => {
                  const details = Array.isArray(item.details) ? item.details : [];
                  return (
                    <tr key={item.id || idx} className="hover:bg-indigo-50/30 transition-colors">
                      <td className="py-2.5 px-3 text-center font-mono text-slate-400 border-r border-slate-100">
                        {idx + 1}
                      </td>
                      <td className="py-2.5 px-3 text-left border-r border-slate-100 whitespace-nowrap">
                        <div className="font-medium text-slate-800">{item.timestamp}</div>
                      </td>
                      <td className="py-2.5 px-3 text-left border-r border-slate-100">
                        <span
                          className={
                            "inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[10px] font-bold border " +
                            getActionBadge(item.action)
                          }
                        >
                          {item.action}
                        </span>
                      </td>
                      <td className="py-2.5 px-3 text-left border-r border-slate-100">
                        {item.category && item.category !== "-" && (
                          <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-slate-100 text-slate-700 mr-1.5">
                            {item.category}
                          </span>
                        )}
                        {item.serial && item.serial !== "-" && (
                          <span className="font-mono text-xs font-semibold text-slate-900">
                            {item.serial}
                          </span>
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-left border-r border-slate-100">
                        <div className="font-semibold text-slate-900 mb-1">{item.title}</div>
                        {details.length > 0 && (
                          <div className="flex flex-wrap gap-1.5">
                            {details.map((d, dIdx) => (
                              <div
                                key={dIdx}
                                className="inline-flex items-center gap-1 bg-slate-100 border border-slate-200 px-2 py-0.5 rounded text-[11px]"
                              >
                                <span className="font-medium text-slate-600">{d.field}:</span>
                                {d.oldVal && d.oldVal !== "(trống)" && (
                                  <>
                                    <span className="line-through text-rose-600 bg-rose-50 px-1 rounded text-[10px]">
                                      {d.oldVal}
                                    </span>
                                    <span className="text-slate-400 font-bold">➔</span>
                                  </>
                                )}
                                <span className="font-bold text-emerald-700 bg-emerald-50 px-1 rounded text-[10px]">
                                  {d.newVal || "(trống)"}
                                </span>
                              </div>
                            ))}
                          </div>
                        )}
                      </td>
                      <td className="py-2.5 px-3 text-center border-r border-slate-100">
                        <span className="text-xs font-medium text-slate-700 flex items-center justify-center gap-1">
                          <User size={12} className="text-slate-400" /> {item.operator || "Admin"}
                        </span>
                      </td>
                      <td className="py-2.5 px-3 text-center">
                        {item.serial && item.serial !== "-" && item.category && (
                          <button
                            onClick={() => onNavigateToAsset(item.category, item.serial)}
                            className="inline-flex items-center gap-1 text-[11px] font-semibold text-indigo-600 hover:text-indigo-800 hover:underline"
                            title="Chuyển đến thiết bị này trên Sheet"
                          >
                            <Eye size={12} /> Xem máy
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}

// BẢNG MÀU ĐẠI DIỆN CHO NGƯỜI DÙNG & CON TRỎ EXCEL
const USER_COLORS = [
  { name: "Xanh dương (Blue)", code: "#2563EB" },
  { name: "Tím (Purple)", code: "#7C3AED" },
  { name: "Xanh ngọc (Emerald)", code: "#059669" },
  { name: "Cam đậm (Orange)", code: "#EA580C" },
  { name: "Hồng cánh sen (Pink)", code: "#DB2777" },
  { name: "Đỏ hồng (Rose)", code: "#E11D48" },
  { name: "Xanh mòng két (Teal)", code: "#0D9488" },
];

function UserManagementModal({ users, currentUser, onUpdateUser, onCreateUser, onDeleteUser, onClose }) {
  const [tab, setTab] = useState("list"); // "list" | "create"
  const [editingUser, setEditingUser] = useState(null);

  // Form state
  const [username, setUsername] = useState("");
  const [password, setPassword] = useState("");
  const [fullName, setFullName] = useState("");
  const [role, setRole] = useState("helpdesk");
  const [color, setColor] = useState("#2563EB");
  const [error, setError] = useState("");

  const startEdit = (u) => {
    setEditingUser(u);
    setUsername(u.username);
    setPassword("");
    setFullName(u.fullName);
    setRole(u.role);
    setColor(u.color || "#2563EB");
    setError("");
  };

  const handleSaveEdit = async (e) => {
    e.preventDefault();
    if (!username.trim() || !fullName.trim()) {
      setError("Vui lòng điền đầy đủ Tên đăng nhập và Họ tên");
      return;
    }
    setError("");
    try {
      const payload = {
        id: editingUser.id,
        username: username.trim(),
        fullName: fullName.trim(),
        role,
        color,
      };
      if (password.trim()) {
        payload.password = password.trim();
      }
      await onUpdateUser(payload);
      setEditingUser(null);
    } catch (err) {
      setError(err.message || "Lỗi cập nhật người dùng");
    }
  };

  const handleCreate = async (e) => {
    e.preventDefault();
    if (!username.trim()) {
      setError("Vui lòng nhập tên đăng nhập");
      return;
    }
    if (!password.trim()) {
      setError("Vui lòng nhập mật khẩu");
      return;
    }
    setError("");
    try {
      await onCreateUser({
        username: username.trim(),
        password: password.trim(),
        fullName: fullName.trim() || username.trim(),
        role,
        color,
      });
      setUsername("");
      setPassword("");
      setFullName("");
      setTab("list");
    } catch (err) {
      setError(err.message || "Lỗi tạo tài khoản");
    }
  };

  return (
    <Modal title="Quản lý Tài Khoản & Người Dùng" onClose={onClose}>
      <div className="space-y-4">
        {/* Tab switch */}
        <div className="flex border-b border-slate-200">
          <button
            type="button"
            onClick={() => { setTab("list"); setEditingUser(null); }}
            className={`pb-2 px-3 text-xs font-bold transition-colors ${
              tab === "list" && !editingUser ? "border-b-2 border-indigo-600 text-indigo-700" : "text-slate-500 hover:text-slate-800"
            }`}
          >
            Danh sách tài khoản ({users.length})
          </button>
          <button
            type="button"
            onClick={() => { setTab("create"); setEditingUser(null); }}
            className={`pb-2 px-3 text-xs font-bold transition-colors ${
              tab === "create" ? "border-b-2 border-indigo-600 text-indigo-700" : "text-slate-500 hover:text-slate-800"
            }`}
          >
            + Tạo tài khoản mới
          </button>
        </div>

        {/* 1. EDIT USER FORM */}
        {editingUser ? (
          <form onSubmit={handleSaveEdit} className="space-y-3 bg-slate-50 p-3.5 rounded-xl border border-indigo-200">
            <div className="flex items-center justify-between pb-1 border-b border-slate-200">
              <span className="text-xs font-bold text-indigo-900">
                Chỉnh sửa tài khoản: {editingUser.fullName}
              </span>
              <button
                type="button"
                onClick={() => setEditingUser(null)}
                className="text-xs text-slate-500 hover:text-slate-800 underline"
              >
                Hủy sửa
              </button>
            </div>

            {error && (
              <div className="p-2 rounded-lg bg-rose-50 border border-rose-200 text-xs text-rose-700">
                {error}
              </div>
            )}

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Họ và tên *</label>
              <input
                type="text"
                value={fullName}
                onChange={(e) => setFullName(e.target.value)}
                className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 bg-white"
                required
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Tên đăng nhập (Username) *</label>
              <input
                type="text"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 bg-white"
                required
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Mật khẩu mới (Để trống nếu giữ nguyên)
              </label>
              <input
                type="password"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="Nhập mật khẩu mới nếu muốn đổi..."
                className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 bg-white"
              />
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">Vai trò</label>
                <select
                  value={role}
                  onChange={(e) => setRole(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 bg-white"
                >
                  <option value="helpdesk">Helpdesk IT</option>
                  <option value="admin">Quản trị viên (Admin)</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">Màu con trỏ / tag</label>
                <div className="flex items-center gap-1.5 pt-1">
                  {USER_COLORS.map((c) => (
                    <button
                      key={c.code}
                      type="button"
                      onClick={() => setColor(c.code)}
                      className={`w-5 h-5 rounded-full transition-transform ${
                        color === c.code ? "ring-2 ring-offset-1 ring-slate-700 scale-110" : "hover:scale-105"
                      }`}
                      style={{ backgroundColor: c.code }}
                      title={c.name}
                    />
                  ))}
                </div>
              </div>
            </div>

            <div className="pt-2 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setEditingUser(null)}
                className="px-3 py-1.5 rounded-lg text-xs font-medium bg-slate-200 hover:bg-slate-300 text-slate-700"
              >
                Hủy
              </button>
              <button
                type="submit"
                className="px-4 py-1.5 rounded-lg text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-xs"
              >
                Lưu cập nhật
              </button>
            </div>
          </form>
        ) : tab === "list" ? (
          /* 2. USER LIST WITH EDIT & DELETE BUTTONS */
          <div className="space-y-2 max-h-[350px] overflow-y-auto pr-1">
            {users.map((u) => {
              const isCurrent = currentUser?.id === u.id;
              return (
                <div
                  key={u.id}
                  className={`p-2.5 rounded-xl border flex items-center justify-between transition-all ${
                    isCurrent ? "border-indigo-500 bg-indigo-50/60 shadow-xs" : "border-slate-200 bg-white hover:bg-slate-50"
                  }`}
                >
                  <div className="flex items-center gap-2.5">
                    <div
                      className="w-8 h-8 rounded-full flex items-center justify-center text-white text-xs font-bold shadow-xs shrink-0"
                      style={{ backgroundColor: u.color || "#2563EB" }}
                    >
                      {u.fullName.slice(0, 2).toUpperCase()}
                    </div>
                    <div>
                      <div className="flex items-center gap-1.5">
                        <span className="text-xs font-bold text-slate-800">{u.fullName}</span>
                        {isCurrent && (
                          <span className="text-[10px] font-bold px-1.5 py-0.2 rounded-full bg-indigo-600 text-white">
                            Bạn đang dùng
                          </span>
                        )}
                        <span className={`text-[10px] font-semibold px-1.5 py-0.2 rounded ${
                          u.role === "admin" ? "bg-emerald-100 text-emerald-800" : "bg-blue-100 text-blue-800"
                        }`}>
                          {u.role === "admin" ? "Quản trị viên" : "Helpdesk"}
                        </span>
                      </div>
                      <div className="text-[11px] text-slate-500 font-mono">
                        user: @{u.username}
                      </div>
                    </div>
                  </div>

                  <div className="flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() => startEdit(u)}
                      className="p-1.5 rounded-lg text-slate-500 hover:text-indigo-600 hover:bg-indigo-50 transition-colors"
                      title="Sửa thông tin tài khoản này"
                    >
                      <Pencil size={13} />
                    </button>
                    {!isCurrent && (
                      <button
                        type="button"
                        onClick={() => {
                          if (window.confirm(`Bạn có chắc chắn muốn xóa tài khoản [${u.fullName}] (@${u.username})?`)) {
                            onDeleteUser(u.id);
                          }
                        }}
                        className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition-colors"
                        title="Xóa tài khoản này"
                      >
                        <Trash2 size={13} />
                      </button>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        ) : (
          /* 3. CREATE NEW USER FORM */
          <form onSubmit={handleCreate} className="space-y-3">
            {error && (
              <div className="p-2 rounded-lg bg-rose-50 border border-rose-200 text-xs text-rose-700">
                {error}
              </div>
            )}

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Tên đăng nhập (Username) *
              </label>
              <input
                type="text"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                placeholder="Nhập tên đăng nhập..."
                className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                required
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Mật khẩu *
              </label>
              <input
                type="password"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="Nhập mật khẩu..."
                className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                required
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Họ và tên (Full Name) *
              </label>
              <input
                type="text"
                value={fullName}
                onChange={(e) => setFullName(e.target.value)}
                placeholder="Nhập họ và tên..."
                className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
                required
              />
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Vai trò (Role)
                </label>
                <select
                  value={role}
                  onChange={(e) => setRole(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500 bg-white"
                >
                  <option value="helpdesk">Helpdesk IT</option>
                  <option value="admin">Quản trị viên (Admin)</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700 mb-1">
                  Màu đại diện / Con trỏ
                </label>
                <div className="flex items-center gap-1.5 pt-1">
                  {USER_COLORS.map((c) => (
                    <button
                      key={c.code}
                      type="button"
                      onClick={() => setColor(c.code)}
                      className={`w-5 h-5 rounded-full transition-transform ${
                        color === c.code ? "ring-2 ring-offset-1 ring-slate-700 scale-110" : "hover:scale-105"
                      }`}
                      style={{ backgroundColor: c.code }}
                      title={c.name}
                    />
                  ))}
                </div>
              </div>
            </div>

            <div className="pt-2 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setTab("list")}
                className="px-3 py-1.5 rounded-lg text-xs font-medium bg-slate-100 hover:bg-slate-200 text-slate-700"
              >
                Quay lại
              </button>
              <button
                type="submit"
                className="px-4 py-1.5 rounded-lg text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 text-white shadow-xs"
              >
                + Tạo tài khoản
              </button>
            </div>
          </form>
        )}
      </div>
    </Modal>
  );
}

// MODAL ĐỔI TÀI KHOẢN (BẮT BUỘC ĐĂNG NHẬP MẬT KHẨU)
function SwitchAccountModal({ onSwitchSuccess, onClose }) {
  const [username, setUsername] = useState("");
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);

  const handleSubmit = async (e) => {
    e.preventDefault();
    if (!username.trim()) {
      setError("Vui lòng nhập tên đăng nhập");
      return;
    }
    setError("");
    setLoading(true);
    try {
      const res = await api.login({ username: username.trim(), password: password.trim() });
      if (res && res.user) {
        onSwitchSuccess(res.user);
        onClose();
      } else {
        setError("Tên đăng nhập hoặc mật khẩu không chính xác");
      }
    } catch (err) {
      setError(err.message || "Đăng nhập thất bại");
    } finally {
      setLoading(false);
    }
  };

  return (
    <Modal title="Đổi tài khoản đăng nhập" onClose={onClose}>
      <form onSubmit={handleSubmit} className="space-y-4">
        <p className="text-xs text-slate-500">
          Vui lòng nhập tài khoản và mật khẩu của người dùng bạn muốn chuyển sang.
        </p>

        {error && (
          <div className="p-2 rounded-lg bg-rose-50 border border-rose-200 text-xs text-rose-700">
            {error}
          </div>
        )}

        <div>
          <label className="block text-xs font-semibold text-slate-700 mb-1">Tên đăng nhập *</label>
          <input
            type="text"
            value={username}
            onChange={(e) => setUsername(e.target.value)}
            placeholder="Nhập tên đăng nhập..."
            className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
            required
            autoFocus
          />
        </div>

        <div>
          <label className="block text-xs font-semibold text-slate-700 mb-1">Mật khẩu *</label>
          <input
            type="password"
            value={password}
            onChange={(e) => setPassword(e.target.value)}
            placeholder="Nhập mật khẩu..."
            className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-lg outline-none focus:ring-2 focus:ring-indigo-500"
            required
          />
        </div>

        <div className="pt-2 flex justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="px-3 py-1.5 rounded-lg text-xs font-medium bg-slate-100 hover:bg-slate-200 text-slate-700"
          >
            Hủy
          </button>
          <button
            type="submit"
            disabled={loading}
            className="px-4 py-1.5 rounded-lg text-xs font-semibold bg-[#005d83] hover:bg-[#004d6c] text-white shadow-xs transition-colors"
          >
            {loading ? "Đang xác thực..." : "Xác nhận đổi tài khoản"}
          </button>
        </div>
      </form>
    </Modal>
  );
}

// MÀN HÌNH KHÓA MẶC ĐỊNH — TONE MÀU TRẮNG XANH NƯỚC BIỂN EMASI NAM LONG
function LoginScreen({ onLoginSuccess }) {
  const [username, setUsername] = useState("");
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  const [showPassword, setShowPassword] = useState(false);

  const handleSubmit = async (e) => {
    e.preventDefault();
    if (!username.trim()) {
      setError("Vui lòng nhập tên đăng nhập");
      return;
    }
    setError("");
    setLoading(true);
    try {
      const res = await api.login({ username: username.trim(), password: password.trim() });
      if (res && res.user) {
        onLoginSuccess(res.user);
      } else {
        setError("Tên đăng nhập hoặc mật khẩu không chính xác");
      }
    } catch (err) {
      setError(err.message || "Đăng nhập thất bại. Vui lòng kiểm tra lại tài khoản hoặc mật khẩu.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="h-screen w-screen flex flex-col items-center justify-center bg-gradient-to-br from-[#f0f9ff] via-[#e6f4fa] to-[#ffffff] p-4 font-sans select-none relative overflow-hidden">
      {/* Background ambient ocean glows */}
      <div className="absolute -top-32 -left-32 w-96 h-96 rounded-full bg-[#5bcbf5]/20 blur-3xl pointer-events-none" />
      <div className="absolute -bottom-32 -right-32 w-96 h-96 rounded-full bg-[#005d83]/15 blur-3xl pointer-events-none" />
      <div className="absolute top-1/2 left-1/2 -translate-x-1/2 -translate-y-1/2 w-[550px] h-[550px] rounded-full bg-sky-200/25 blur-[120px] pointer-events-none" />

      <div className="w-full max-w-md bg-white/95 backdrop-blur-md rounded-2xl shadow-2xl shadow-sky-950/10 border border-sky-100 p-6 md:p-8 space-y-6 z-10 animate-in fade-in zoom-in-95 duration-200">
        {/* Header Branding EMASI Nam Long */}
        <div className="text-center space-y-2">
          <div className="inline-flex items-center justify-center px-4 py-2 rounded-2xl bg-gradient-to-br from-[#00364d] via-[#004d6c] to-[#005d83] text-white font-extrabold text-base tracking-widest shadow-lg shadow-[#004d6c]/25 relative">
            <span>EMASI</span>
            <span className="w-2 h-2 rounded-full bg-[#bfd730] ml-1.5 inline-block shadow-xs" title="EMASI Brand Accent" />
          </div>
          <h1 className="text-lg font-bold text-[#00364d] tracking-tight leading-snug">
            ASSET MANAGER — EMASI NAM LONG
          </h1>
          <p className="text-xs text-[#005d83] font-medium">
            Hệ thống Quản lý Thiết bị IT
          </p>
          <div className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-sky-50 border border-sky-200 text-[11px] font-semibold text-[#005d83]">
            <Lock size={12} className="text-[#005d83]" />
            <span>Màn hình đang khóa — Vui lòng đăng nhập</span>
          </div>
        </div>

        {/* Error Alert */}
        {error && (
          <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 text-xs text-rose-700 flex items-center gap-2">
            <AlertTriangle size={15} className="shrink-0 text-rose-500" />
            <span>{error}</span>
          </div>
        )}

        {/* Form Login */}
        <form onSubmit={handleSubmit} className="space-y-4">
          <div>
            <label className="block text-xs font-semibold text-[#00364d] mb-1">
              Tên đăng nhập (Username)
            </label>
            <div className="relative">
              <User size={15} className="absolute left-3 top-1/2 -translate-y-1/2 text-[#005d83]" />
              <input
                type="text"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                placeholder="Nhập tên đăng nhập..."
                className="w-full pl-9 pr-3 py-2 text-xs border border-sky-200 rounded-xl outline-none focus:ring-2 focus:ring-[#005d83]/20 focus:border-[#005d83] bg-sky-50/30 focus:bg-white text-slate-800 transition-all placeholder:text-slate-400"
                autoFocus
                required
              />
            </div>
          </div>

          <div>
            <label className="block text-xs font-semibold text-[#00364d] mb-1">
              Mật khẩu
            </label>
            <div className="relative">
              <KeyRound size={15} className="absolute left-3 top-1/2 -translate-y-1/2 text-[#005d83]" />
              <input
                type={showPassword ? "text" : "password"}
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="Nhập mật khẩu..."
                className="w-full pl-9 pr-10 py-2 text-xs border border-sky-200 rounded-xl outline-none focus:ring-2 focus:ring-[#005d83]/20 focus:border-[#005d83] bg-sky-50/30 focus:bg-white text-slate-800 transition-all placeholder:text-slate-400"
                required
              />
              <button
                type="button"
                onClick={() => setShowPassword(!showPassword)}
                className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-400 hover:text-[#005d83] cursor-pointer"
              >
                {showPassword ? <EyeOff size={14} /> : <Eye size={14} />}
              </button>
            </div>
          </div>

          <button
            type="submit"
            disabled={loading}
            className="w-full py-2.5 px-4 rounded-xl text-xs font-bold text-white bg-gradient-to-r from-[#004d6c] to-[#005d83] hover:from-[#00364d] hover:to-[#004d6c] active:scale-[0.99] transition-all shadow-md shadow-[#005d83]/25 flex items-center justify-center gap-2 cursor-pointer disabled:opacity-50"
          >
            {loading ? (
              <span>Đang xác thực...</span>
            ) : (
              <>
                <Lock size={14} />
                <span>Mở khóa & Đăng nhập</span>
              </>
            )}
          </button>
        </form>
      </div>

      <div className="mt-4 text-center text-xs text-[#004d6c]/70 font-medium">
        © 2026 EMASI Nam Long • IT Department Asset Management System
      </div>
    </div>
  );
}

function DynamicAssetForm({ initial, activeSectionId, staffList, onSave, onCancel }) {
  const [form, setForm] = useState(() => ({
    category: activeSectionId || "LAPTOP",
    status: "Đang sử dụng",
    ...initial,
  }));

  const currentSec = DEFAULT_MAP[form.category] || DEFAULT_SHEET_SECTIONS[1];

  const handleSmartFieldChange = (key, value) => {
    let next = { ...form, [key]: value };

    if (key === "department") {
      if (value === "HS") {
        if (form.assignedTo && !form.assignedTo.startsWith("Trolley")) {
          next.note = next.note ? `${next.note} (Cũ: ${form.assignedTo})` : `Máy cũ: ${form.assignedTo}`;
        }
        if (!next.assignedTo || !next.assignedTo.startsWith("Trolley")) {
          next.assignedTo = "Trolley Laptop 01";
        }
        next.position = "Học sinh";
      } else if (form.department === "HS" && value !== "HS") {
        if (next.assignedTo?.startsWith("Trolley")) {
          const matchOld = (next.note || "").match(/(?:Cũ:|Máy cũ:)\s*([^,()]+)/i);
          if (matchOld && matchOld[1]) {
            next.assignedTo = matchOld[1].trim();
            const s = staffList.find((st) => st.assignedTo?.toLowerCase() === next.assignedTo.toLowerCase());
            if (s) {
              next.position = s.position;
              if (s.department) next.department = s.department;
            }
          } else {
            next.assignedTo = "";
            next.position = "Teacher of Elementary";
          }
        }
      }
    }

    if (key === "assignedTo") {
      if (value.startsWith("Trolley")) {
        next.department = "HS";
        next.position = "Học sinh";
      } else {
        const matchedStaff = staffList.find(
          (s) => s.assignedTo?.toLowerCase() === value.toLowerCase()
        );
        if (matchedStaff) {
          if (matchedStaff.position) next.position = matchedStaff.position;
          if (matchedStaff.department && matchedStaff.department !== "HS") {
            next.department = matchedStaff.department;
          }
        }
      }
    }

    if (key === "position") {
      if (value === "Học sinh") {
        next.department = "HS";
        if (!next.assignedTo?.startsWith("Trolley")) {
          next.assignedTo = "Trolley Laptop 01";
        }
      }
    }

    setForm(next);
  };

  const isLaptopOrUserOrHS = ["LAPTOP", "USER", "HS", "New Laptop 03-2026"].includes(form.category);

  return (
    <form
      onSubmit={(e) => {
        e.preventDefault();
        onSave(form);
      }}
    >
      <Field label="Mục / Sheet thiết bị">
        <select
          className={inputCls}
          value={form.category}
          onChange={(e) => setForm({ ...form, category: e.target.value })}
        >
          {DEFAULT_SHEET_SECTIONS.map((s) => (
            <option key={s.id} value={s.id}>{s.label}</option>
          ))}
        </select>
      </Field>

      {isLaptopOrUserOrHS && (
        <div className="mb-3 p-2 rounded-lg bg-emerald-50/80 border border-emerald-200 text-xs text-emerald-800 flex items-start gap-2">
          <ArrowLeftRight size={15} className="shrink-0 mt-0.5 text-emerald-600" />
          <span>
            {form.department === "HS" ? (
              <>
                <strong>Đang ở nhóm Học sinh (HS):</strong> Thiết bị này sẽ hiển thị ở sheet <code>HS</code> (Trolley). Tên giáo viên cũ được lưu vào ô <strong>Ghi chú</strong> để tìm kiếm vẫn thấy.
              </>
            ) : (
              <>
                <strong>Đang ở nhóm Giáo viên / Nhân viên (USER):</strong> Thiết bị này sẽ hiển thị ở sheet <code>USER</code>.
              </>
            )}
          </span>
        </div>
      )}

      <div className="grid grid-cols-1 sm:grid-cols-2 gap-x-3 gap-y-1">
        {currentSec.columns.map((col) => {
          if (col.key === "department" && isLaptopOrUserOrHS) {
            return (
              <Field key={col.key} label={col.label} note="Tự động đồng bộ">
                <select
                  className={inputCls}
                  value={form.department || "HS"}
                  onChange={(e) => handleSmartFieldChange("department", e.target.value)}
                >
                  <option value="HS">HS (Học sinh - Trolley)</option>
                  <option value="Sec">Sec (Trung học)</option>
                  <option value="Pri">Pri (Tiểu học)</option>
                  <option value="Ele">Ele (Elementary)</option>
                  <option value="Whole">Whole (Toàn trường)</option>
                  <option value="Staff">Staff (Nhân viên)</option>
                  <option value="Admin">Admin (Hành chính)</option>
                  <option value="EY">EY (Mầm non / Kindergarten)</option>
                  <option value="IT">IT (Phòng IT)</option>
                  <option value="Khai Sáng">Khai Sáng Corp</option>
                  <option value="Hư">Hư (Kho hỏng)</option>
                </select>
              </Field>
            );
          }

          if (col.key === "assignedTo" && isLaptopOrUserOrHS) {
            return (
              <Field key={col.key} label={col.label} note={form.department === "HS" ? "Trolley HS" : "Danh bạ GV/NV"}>
                <div className="relative">
                  <input
                    list="assignedTo_datalist"
                    className={inputCls}
                    value={form.assignedTo || ""}
                    onChange={(e) => handleSmartFieldChange("assignedTo", e.target.value)}
                    placeholder={form.department === "HS" ? "Chọn Trolley 01, 02, 03..." : "Nhập hoặc chọn tên giáo viên / nhân viên..."}
                    required
                  />
                  <datalist id="assignedTo_datalist">
                    {form.department === "HS" ? (
                      TROLLEY_OPTIONS.map((t) => <option key={t} value={t} />)
                    ) : (
                      staffList.map((s) => (
                        <option key={s.id} value={s.assignedTo}>
                          {s.position} - {s.department}
                        </option>
                      ))
                    )}
                  </datalist>
                </div>
              </Field>
            );
          }

          return (
            <Field key={col.key} label={col.label}>
              <input
                className={inputCls}
                value={form[col.key] || ""}
                onChange={(e) => setForm({ ...form, [col.key]: e.target.value })}
                placeholder={`Nhập ${col.label.toLowerCase()}...`}
              />
            </Field>
          );
        })}
      </div>

      <div className="flex justify-end gap-2 mt-4 pt-3 border-t border-slate-100">
        <button
          type="button"
          onClick={onCancel}
          className="px-4 py-1.5 text-xs rounded-lg text-slate-600 hover:bg-slate-100 font-medium transition-colors"
        >
          Hủy
        </button>
        <button
          type="submit"
          className="px-5 py-1.5 text-xs rounded-lg text-white font-medium transition-all shadow-xs bg-emerald-600 hover:bg-emerald-700"
        >
          Lưu thông tin
        </button>
      </div>
    </form>
  );
}



function RepairForm({ initial, onSave, onCancel }) {
  const [form, setForm] = useState(() => ({
    sheet: "Thông tin laptop đi sửa 2025",
    ...initial,
  }));
  const set = (k) => (e) => setForm({ ...form, [k]: e.target.value });
  return (
    <form
      onSubmit={(e) => {
        e.preventDefault();
        if (!form.serial?.trim()) return;
        onSave(form);
      }}
    >
      <Field label="Danh mục phiếu sửa chữa (Sheet)">
        <select className={inputCls} value={form.sheet || "Thông tin laptop đi sửa 2025"} onChange={set("sheet")}>
          <option value="Thông tin laptop đi sửa 2025">Thông tin laptop đi sửa 2025</option>
          <option value="Laptop đem sửa ngày 24.2.2025">Laptop đem sửa ngày 24.2.2025</option>
        </select>
      </Field>
      <div className="grid grid-cols-2 gap-3">
        <Field label="Số Serial (S/N)">
          <input className={inputCls} value={form.serial || ""} onChange={set("serial")} placeholder="VD: PF1NE096" required />
        </Field>
        <Field label="Dòng máy (Model)">
          <input className={inputCls} value={form.model || ""} onChange={set("model")} placeholder="VD: E480" />
        </Field>
      </div>
      <Field label="Người dùng / Đơn vị (USER)">
        <input className={inputCls} value={form.user || ""} onChange={set("user")} placeholder="VD: Laptop Trolley hoặc tên GV" />
      </Field>
      <div className="grid grid-cols-2 gap-3">
        <Field label="Ngày gửi sửa">
          <input className={inputCls} value={form.dateSent || ""} onChange={set("dateSent")} placeholder="dd/mm/yyyy" />
        </Field>
        <Field label="Ngày nhận lại">
          <input className={inputCls} value={form.dateReturned || ""} onChange={set("dateReturned")} placeholder="dd/mm/yyyy" />
        </Field>
      </div>
      <Field label="Tình trạng lỗi / Xử lý">
        <textarea className={inputCls} rows={2} value={form.issue || ""} onChange={set("issue")} />
      </Field>
      <Field label="Đã bàn giao lại cho GV chưa? / Kết quả">
        <input className={inputCls} value={form.handedOver || ""} onChange={set("handedOver")} placeholder="VD: Đã bỏ lại trolley / Đã fix" />
      </Field>
      <div className="flex justify-end gap-2.5 mt-5 pt-3 border-t border-slate-100">
        <button type="button" onClick={onCancel} className="px-4 py-2 text-xs rounded-lg text-slate-600 hover:bg-slate-100 font-medium transition-colors">
          Hủy
        </button>
        <button type="submit" className="px-5 py-2 text-xs rounded-lg text-white font-medium transition-all shadow-xs bg-emerald-600 hover:bg-emerald-700">
          Lưu phiếu sửa chữa
        </button>
      </div>
    </form>
  );
}



export default function AssetManager() {
  const [assets, setAssets] = useState(() => {
    const cached = localStorage.getItem("enl_assets_data");
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }
    return seedAssets;
  });

  const [repairs, setRepairs] = useState(() => {
    const cached = localStorage.getItem("enl_repairs_data");
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }
    return seedRepairs;
  });

  const [sheetOrder, setSheetOrder] = useState(() => {
    const cachedOrder = localStorage.getItem("enl_sheet_order");
    if (cachedOrder) {
      try {
        const parsed = JSON.parse(cachedOrder);
        const validIds = new Set(DEFAULT_SHEET_SECTIONS.map((s) => s.id));
        const filtered = parsed.filter((id) => validIds.has(id));
        DEFAULT_SHEET_SECTIONS.forEach((s) => {
          if (!filtered.includes(s.id)) filtered.push(s.id);
        });
        return filtered;
      } catch (e) {}
    }
    return DEFAULT_SHEET_SECTIONS.map((s) => s.id);
  });

  useEffect(() => {
    localStorage.setItem("enl_sheet_order", JSON.stringify(sheetOrder));
  }, [sheetOrder]);

  const orderedSections = useMemo(() => {
    return sheetOrder.map((id) => DEFAULT_MAP[id]).filter(Boolean);
  }, [sheetOrder]);

  const [activeSection, setActiveSection] = useState("LAPTOP");
  const [mainView, setMainView] = useState("sheet"); // "sheet" | "dashboard" | "repairs" | "history"
  const [isBackendOnline, setIsBackendOnline] = useState(false);
  const [isFullscreen, setIsFullscreen] = useState(false);

  // Quản lý tài khoản & Người dùng hiện tại (Mặc định KHÓA nếu chưa đăng nhập)
  const [currentUser, setCurrentUser] = useState(() => {
    const cached = localStorage.getItem("enl_auth_user");
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }
    return null; // Mặc định là KHÓA màn hình yêu cầu login!
  });

  const [userList, setUserList] = useState([]);
  const [showUserMenu, setShowUserMenu] = useState(false);
  const [showUserModal, setShowUserModal] = useState(false);
  const [showSwitchModal, setShowSwitchModal] = useState(false);

  useEffect(() => {
    if (currentUser) {
      localStorage.setItem("enl_auth_user", JSON.stringify(currentUser));
    } else {
      localStorage.removeItem("enl_auth_user");
    }
  }, [currentUser]);

  const handleLogout = () => {
    localStorage.removeItem("enl_auth_user");
    setCurrentUser(null);
    setShowUserMenu(false);
    notify("Đã khóa màn hình & đăng xuất!");
  };

  const handleUpdateUser = async (userData) => {
    const updated = await api.updateUser(userData);
    setUserList((prev) => prev.map((u) => (u.id === updated.id ? { ...u, ...updated } : u)));
    if (currentUser?.id === updated.id) {
      const nextUser = { ...currentUser, ...updated };
      setCurrentUser(nextUser);
      localStorage.setItem("enl_auth_user", JSON.stringify(nextUser));
    }
    notify(`Đã cập nhật tài khoản [${updated.fullName}]!`);
    return updated;
  };

  // Con trỏ ô theo phong cách Excel (Active Cell & Multi-user presence)
  const [activeCell, setActiveCell] = useState(null); // { rowId, colKey }
  const [remotePresences, setRemotePresences] = useState([]); // [{ userId, userName, userColor, sheet, rowId, colKey }]

  const [historyList, setHistoryList] = useState([]);
  const [historyFilter, setHistoryFilter] = useState("");

  const [query, setQuery] = useState("");
  const [deptFilter, setDeptFilter] = useState("Tất cả");
  const [statusFilter, setStatusFilter] = useState("Tất cả");

  const [selectedIds, setSelectedIds] = useState(new Set());
  const [editing, setEditing] = useState(null);
  const [creating, setCreating] = useState(false);
  const [inlineEdit, setInlineEdit] = useState(null);

  const [notification, setNotification] = useState(null);
  const notify = (msg) => {
    setNotification(msg);
    setTimeout(() => setNotification(null), 4500);
  };

  const [draggedSheetIndex, setDraggedSheetIndex] = useState(null);
  const [dragOverSheetIndex, setDragOverSheetIndex] = useState(null);

  const currentSec = useMemo(() => DEFAULT_MAP[activeSection] || DEFAULT_SHEET_SECTIONS[1], [activeSection]);

  const staffList = useMemo(() => {
    return assets.filter((a) => a.category === "CV");
  }, [assets]);

  const countsBySection = useMemo(() => {
    const m = {};
    DEFAULT_SHEET_SECTIONS.forEach((s) => (m[s.id] = 0));
    assets.forEach((a) => {
      m[a.category] = (m[a.category] || 0) + 1;
    });
    return m;
  }, [assets]);

  useEffect(() => {
    localStorage.setItem("enl_assets_data", JSON.stringify(assets));
  }, [assets]);

  useEffect(() => {
    localStorage.setItem("enl_repairs_data", JSON.stringify(repairs));
  }, [repairs]);

  // Lắng nghe sự kiện click ô từ các tab khác (BroadcastChannel) & polling qua mạng
  useEffect(() => {
    if (!currentUser) return;
    let chan = null;
    try {
      chan = new BroadcastChannel("enl_presence_channel");
      chan.onmessage = (e) => {
        if (e.data && e.data.type === "presence") {
          const item = e.data.data;
          if (item.userId !== currentUser.id) {
            setRemotePresences((prev) => {
              const next = prev.filter((p) => p.userId !== item.userId);
              return [...next, item];
            });
          }
        }
      };
    } catch (err) {}

    const presenceTimer = setInterval(async () => {
      try {
        const list = await api.getPresence(activeSection);
        if (Array.isArray(list)) {
          setRemotePresences(list.filter((p) => p.userId !== currentUser.id));
        }
      } catch (err) {}
    }, 2500);

    return () => {
      if (chan) chan.close();
      clearInterval(presenceTimer);
    };
  }, [currentUser, activeSection]);

  const handleCellClick = useCallback(
    (rowId, colKey) => {
      if (!currentUser) return;
      setActiveCell({ rowId, colKey });
      const pData = {
        userId: currentUser.id,
        userName: currentUser.fullName,
        userColor: currentUser.color,
        sheet: activeSection,
        rowId,
        colKey,
      };

      try {
        const chan = new BroadcastChannel("enl_presence_channel");
        chan.postMessage({ type: "presence", data: pData });
        chan.close();
      } catch (e) {}

      api.sendPresence(pData).then((list) => {
        if (Array.isArray(list)) {
          setRemotePresences(list.filter((p) => p.userId !== currentUser.id));
        }
      }).catch(() => {});
    },
    [currentUser, activeSection]
  );

  const handleCreateUser = async (userForm) => {
    const created = await api.createUser(userForm);
    setUserList((prev) => [...prev, created]);
    notify(`Đã tạo tài khoản [${created.fullName}] thành công!`);
    return created;
  };

  const handleDeleteUser = async (userId) => {
    await api.deleteUser(userId);
    setUserList((prev) => prev.filter((u) => u.id !== userId));
    notify("Đã xóa tài khoản!");
  };

  const loadHistory = useCallback(async () => {
    try {
      const list = await api.getHistory();
      if (Array.isArray(list)) setHistoryList(list);
    } catch (e) {
      console.warn("Lỗi tải lịch sử:", e.message);
    }
  }, []);

  const handleClearHistory = async () => {
    try {
      await api.clearHistory();
      setHistoryList([]);
      notify("Đã xóa toàn bộ nhật ký lịch sử chỉnh sửa!");
    } catch (e) {
      notify("Lỗi xóa lịch sử: " + e.message);
    }
  };

  const handleNavigateToAsset = (category, serial) => {
    if (category && category !== "Tất cả") {
      setActiveSection(category);
    }
    setQuery(serial || "");
    setMainView("sheet");
    notify(`Đang chuyển đến máy [${serial}] trên Sheet [${category}]`);
  };

  const loadAll = useCallback(async () => {
    try {
      const [remoteAssets, remoteRepairs, remoteHistory, remoteUsers] = await Promise.all([
        api.getAssets(),
        api.getRepairs(),
        api.getHistory(),
        api.getUsers(),
      ]);
      if (Array.isArray(remoteAssets) && remoteAssets.length > 0) {
        setAssets(remoteAssets);
        localStorage.setItem("enl_assets_data", JSON.stringify(remoteAssets));
      }
      if (Array.isArray(remoteRepairs) && remoteRepairs.length > 0) {
        setRepairs(remoteRepairs);
        localStorage.setItem("enl_repairs_data", JSON.stringify(remoteRepairs));
      }
      if (Array.isArray(remoteHistory)) {
        setHistoryList(remoteHistory);
      }
      if (Array.isArray(remoteUsers) && remoteUsers.length > 0) {
        setUserList(remoteUsers);
      }
      setIsBackendOnline(true);
    } catch (err) {
      setIsBackendOnline(false);
    }
  }, []);

  useEffect(() => {
    loadAll();
  }, [loadAll]);

  const toggleFullscreen = () => {
    if (!document.fullscreenElement) {
      document.documentElement.requestFullscreen().catch(() => {});
      setIsFullscreen(true);
    } else {
      if (document.exitFullscreen) document.exitFullscreen().catch(() => {});
      setIsFullscreen(false);
    }
  };

  useEffect(() => {
    const onFsChange = () => setIsFullscreen(!!document.fullscreenElement);
    document.addEventListener("fullscreenchange", onFsChange);
    return () => document.removeEventListener("fullscreenchange", onFsChange);
  }, []);

  const saveAsset = useCallback(
    async (form) => {
      const isEdit = !!form.id;
      const item = { ...form, id: form.id || uid("a") };

      let nextAssets = [...assets];
      let notificationText = "";

      if (["LAPTOP", "USER", "HS"].includes(item.category)) {
        const isHS = item.department === "HS";

        const oldRecord =
          assets.find((a) => a.id === item.id) ||
          assets.find((a) => a.serial && a.serial === item.serial);
        const prevUser =
          oldRecord?.assignedTo && !oldRecord.assignedTo.startsWith("Trolley")
            ? oldRecord.assignedTo
            : "";

        if (isHS) {
          let noteVal = item.note || "";
          if (prevUser && !noteVal.includes(prevUser)) {
            noteVal = noteVal ? `${noteVal} (Cũ: ${prevUser})` : `Máy cũ: ${prevUser}`;
          }

          const trolleyUser = item.assignedTo?.startsWith("Trolley")
            ? item.assignedTo
            : "Trolley Laptop 01";

          const updatedItem = {
            ...item,
            assignedTo: trolleyUser,
            position: "Học sinh",
            department: "HS",
            note: noteVal,
          };

          if (item.category === "USER") {
            nextAssets = nextAssets.filter((a) => a.id !== item.id);
          } else {
            nextAssets = nextAssets.map((a) => (a.id === item.id ? updatedItem : a));
          }

          if (item.serial) {
            nextAssets = nextAssets.filter(
              (a) => !(a.category === "USER" && a.serial === item.serial)
            );

            const hsIndex = nextAssets.findIndex(
              (a) => a.category === "HS" && a.serial === item.serial
            );
            if (hsIndex >= 0) {
              nextAssets[hsIndex] = {
                ...nextAssets[hsIndex],
                ...updatedItem,
                id: nextAssets[hsIndex].id,
                category: "HS",
              };
            } else {
              nextAssets.push({
                ...updatedItem,
                id: uid("hs"),
                category: "HS",
                status: updatedItem.status || "Ok",
                direct: "done",
              });
            }

            nextAssets = nextAssets.map((a) =>
              a.category === "LAPTOP" && a.serial === item.serial
                ? { ...a, ...updatedItem, id: a.id, category: "LAPTOP" }
                : a
            );
          }

          notificationText = `Đã chuyển máy [${item.serial || item.model}] sang Trolley HS! Ghi chú: "${noteVal || prevUser}"`;
        } else {
          const updatedItem = {
            ...item,
          };

          if (item.category === "HS") {
            nextAssets = nextAssets.filter((a) => a.id !== item.id);
          } else {
            nextAssets = nextAssets.map((a) => (a.id === item.id ? updatedItem : a));
          }

          if (item.serial) {
            nextAssets = nextAssets.filter(
              (a) => !(a.category === "HS" && a.serial === item.serial)
            );

            const userIndex = nextAssets.findIndex(
              (a) => a.category === "USER" && a.serial === item.serial
            );
            if (userIndex >= 0) {
              nextAssets[userIndex] = {
                ...nextAssets[userIndex],
                ...updatedItem,
                id: nextAssets[userIndex].id,
                category: "USER",
              };
            } else {
              nextAssets.push({
                ...updatedItem,
                id: uid("usr"),
                category: "USER",
              });
            }

            nextAssets = nextAssets.map((a) =>
              a.category === "LAPTOP" && a.serial === item.serial
                ? { ...a, ...updatedItem, id: a.id, category: "LAPTOP" }
                : a
            );
          }

          notificationText = `Đã chuyển máy [${item.serial || item.model}] cho GV/NV [${updatedItem.assignedTo}] (${updatedItem.department})!`;
        }
      } else {
        if (isEdit) {
          nextAssets = nextAssets.map((a) => (a.id === item.id ? item : a));
        } else {
          nextAssets = [item, ...nextAssets];
        }
        notificationText = `Đã lưu thiết bị thành công!`;
      }

      setAssets(nextAssets);
      setEditing(null);
      setCreating(false);
      if (notificationText) notify(notificationText);

      try {
        await api.syncAssets(nextAssets);
        setIsBackendOnline(true);
      } catch (e) {
        console.warn("Lưu backend:", e.message);
      }

      // Tự động lưu Lịch sử chỉnh sửa
      try {
        const oldRecord = isEdit ? assets.find((a) => a.id === item.id || (a.serial && a.serial === item.serial)) : null;
        if (!isEdit) {
          await api.addHistory({
            action: "THÊM MỚI",
            assetId: item.id,
            serial: item.serial || "-",
            category: item.category,
            operator: currentUser.fullName || currentUser.username,
            title: `Thêm thiết bị mới: ${item.serial || item.model || item.id} (${item.assignedTo || ""})`,
            details: [
              { field: "Người dùng", newVal: item.assignedTo || "(trống)" },
              { field: "Bộ phận", newVal: item.department || "(trống)" },
              { field: "Dòng máy", newVal: item.model || "(trống)" },
              { field: "Sheet", newVal: item.category || "LAPTOP" },
            ],
            newData: item,
          });
        } else {
          const diffs = [];
          const checkKeys = [
            { k: "department", l: "Bộ phận" },
            { k: "assignedTo", l: "Người dùng" },
            { k: "status", l: "Trạng thái" },
            { k: "category", l: "Sheet" },
            { k: "serial", l: "S/N" },
            { k: "model", l: "Dòng máy" },
            { k: "position", l: "Chức vụ" },
            { k: "note", l: "Ghi chú" },
            { k: "contract", l: "Hợp đồng" },
            { k: "ccdc", l: "Mã CCDC" },
          ];
          checkKeys.forEach(({ k, l }) => {
            const o = oldRecord ? String(oldRecord[k] || "").trim() : "";
            const n = String(item[k] || "").trim();
            if (o !== n) diffs.push({ field: l, oldVal: o || "(trống)", newVal: n || "(trống)" });
          });

          const isHSUserSwitch = diffs.some(
            (d) => d.field === "Bộ phận" && (d.newVal.includes("HS") || d.oldVal.includes("HS") || d.newVal.includes("Học sinh") || d.oldVal.includes("Học sinh"))
          );

          await api.addHistory({
            action: isHSUserSwitch ? "CHUYỂN HS <-> USER" : "CẬP NHẬT THÔNG TIN",
            assetId: item.id,
            serial: item.serial || oldRecord?.serial || "-",
            category: item.category,
            operator: currentUser.fullName || currentUser.username,
            title: isHSUserSwitch
              ? `Chuyển thiết bị ${item.serial || item.model} giữa HS & USER`
              : `Cập nhật thông tin ${item.serial || item.model || item.id}`,
            details: diffs.length > 0 ? diffs : [{ field: "Cập nhật", oldVal: "-", newVal: "Đã lưu thay đổi" }],
            oldData: oldRecord,
            newData: item,
          });
        }
        loadHistory();
      } catch (hErr) {
        console.warn("Lỗi lưu lịch sử:", hErr.message);
      }
    },
    [assets, loadHistory, currentUser]
  );

  const deleteAsset = useCallback(
    async (id) => {
      const target = assets.find((a) => a.id === id);
      const nextAssets = assets.filter((a) => a.id !== id);
      setAssets(nextAssets);
      setSelectedIds((prev) => {
        const next = new Set(prev);
        next.delete(id);
        return next;
      });
      notify("Đã xóa thiết bị khỏi hệ thống!");
      try {
        await api.syncAssets(nextAssets);
        setIsBackendOnline(true);
        if (target) {
          await api.addHistory({
            action: "XÓA THIẾT BỊ",
            assetId: id,
            serial: target.serial || "-",
            category: target.category,
            operator: currentUser.fullName || currentUser.username,
            title: `Xóa thiết bị: ${target.serial || id} (${target.assignedTo || ""})`,
            details: [
              { field: "Người dùng cũ", oldVal: target.assignedTo || "(trống)" },
              { field: "Bộ phận", oldVal: target.department || "(trống)" },
              { field: "Dòng máy", oldVal: target.model || "(trống)" },
              { field: "Sheet", oldVal: target.category || "" },
            ],
            oldData: target,
          });
          loadHistory();
        }
      } catch (e) {
        console.warn("Xóa backend:", e.message);
      }
    },
    [assets, loadHistory, currentUser]
  );

  const deleteSelectedAssets = async () => {
    if (selectedIds.size === 0) return;
    if (!window.confirm(`Bạn có chắc chắn muốn xóa ${selectedIds.size} thiết bị đã chọn?`)) return;

    const nextAssets = assets.filter((a) => !selectedIds.has(a.id));
    setAssets(nextAssets);
    setSelectedIds(new Set());
    notify(`Đã xóa thành công ${selectedIds.size} thiết bị!`);

    try {
      await api.syncAssets(nextAssets);
      setIsBackendOnline(true);
      await api.addHistory({
        action: "XÓA HÀNG LOẠT",
        assetId: "BATCH",
        serial: "-",
        category: activeSection,
        operator: currentUser.fullName || currentUser.username,
        title: `Xóa hàng loạt ${selectedIds.size} thiết bị trong ${currentSec.label}`,
        details: [{ field: "Số lượng xóa", oldVal: `${selectedIds.size} máy`, newVal: "0" }],
      });
      loadHistory();
    } catch (e) {
      console.warn("Xóa backend:", e.message);
    }
  };

  const handleSaveInlineEdit = async (id, key, newVal) => {
    const target = assets.find((a) => a.id === id);
    if (!target) return;
    const oldVal = target[key];
    const updated = { ...target, [key]: newVal };
    saveAsset(updated);
    setInlineEdit(null);
    try {
      await api.addHistory({
        action: "SỬA TRỰC TIẾP Ô",
        assetId: id,
        serial: target.serial || "-",
        category: target.category,
        operator: currentUser.fullName || currentUser.username,
        title: `Sửa ô [${key}] thiết bị ${target.serial || target.id}`,
        details: [{ field: key, oldVal: String(oldVal || "(trống)"), newVal: String(newVal || "(trống)") }],
        oldData: target,
        newData: updated,
      });
      loadHistory();
    } catch (e) {
      console.warn("Lỗi lưu lịch sử inline edit:", e.message);
    }
  };

  const handleDragStart = (e, index) => {
    setDraggedSheetIndex(index);
    e.dataTransfer.setData("text/plain", index);
    e.dataTransfer.effectAllowed = "move";
  };

  const handleDragOver = (e, index) => {
    e.preventDefault();
    e.dataTransfer.dropEffect = "move";
    if (dragOverSheetIndex !== index) {
      setDragOverSheetIndex(index);
    }
  };

  const handleDrop = (e, targetIndex) => {
    e.preventDefault();
    if (draggedSheetIndex === null || draggedSheetIndex === targetIndex) {
      setDraggedSheetIndex(null);
      setDragOverSheetIndex(null);
      return;
    }
    const newOrder = [...sheetOrder];
    const [moved] = newOrder.splice(draggedSheetIndex, 1);
    newOrder.splice(targetIndex, 0, moved);
    setSheetOrder(newOrder);
    setDraggedSheetIndex(null);
    setDragOverSheetIndex(null);
    notify(`Đã chuyển Sheet [${DEFAULT_MAP[moved]?.shortLabel}] sang vị trí mới!`);
  };

  const handleDragEnd = () => {
    setDraggedSheetIndex(null);
    setDragOverSheetIndex(null);
  };

  const moveSheetLeft = (e, idx) => {
    e.stopPropagation();
    if (idx <= 0) return;
    const newOrder = [...sheetOrder];
    const temp = newOrder[idx - 1];
    newOrder[idx - 1] = newOrder[idx];
    newOrder[idx] = temp;
    setSheetOrder(newOrder);
  };

  const moveSheetRight = (e, idx) => {
    e.stopPropagation();
    if (idx >= sheetOrder.length - 1) return;
    const newOrder = [...sheetOrder];
    const temp = newOrder[idx + 1];
    newOrder[idx + 1] = newOrder[idx];
    newOrder[idx] = temp;
    setSheetOrder(newOrder);
  };

  const sectionAssets = useMemo(() => {
    return assets.filter((a) => a.category === activeSection);
  }, [assets, activeSection]);

  const deptOptions = useMemo(() => {
    const s = new Set();
    sectionAssets.forEach((a) => {
      if (a.department) s.add(a.department);
    });
    return Array.from(s).sort();
  }, [sectionAssets]);

  const filteredAssets = useMemo(() => {
    return sectionAssets.filter((a) => {
      if (deptFilter !== "Tất cả" && a.department !== deptFilter) return false;
      if (statusFilter !== "Tất cả") {
        const k = normStatus(a.status);
        if (statusFilter === "ok" && k !== "ok") return false;
        if (statusFilter === "warning" && k !== "warning") return false;
        if (statusFilter === "broken" && k !== "broken") return false;
      }
      if (!query.trim()) return true;
      const q = query.toLowerCase();
      return Object.values(a).some((v) => typeof v === "string" && v.toLowerCase().includes(q));
    });
  }, [sectionAssets, deptFilter, statusFilter, query]);

  const isAllSelected = filteredAssets.length > 0 && filteredAssets.every((a) => selectedIds.has(a.id));

  const toggleSelectAll = () => {
    if (isAllSelected) {
      setSelectedIds(new Set());
    } else {
      const s = new Set(selectedIds);
      filteredAssets.forEach((a) => s.add(a.id));
      setSelectedIds(s);
    }
  };

  const toggleSelectRow = (id) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const handleResetSeed = async () => {
    if (!window.confirm("Khôi phục toàn bộ dữ liệu gốc từ file Excel (ENL ASSET 26-27) vào SQLite?")) return;
    try {
      await api.resetSeed();
      await loadAll();
      alert("Đã khôi phục dữ liệu gốc vào SQLite Database thành công!");
    } catch (e) {
      setAssets(seedAssets);
      setRepairs(seedRepairs);
      alert("Đã nạp lại dữ liệu gốc từ bộ nhớ seed!");
    }
  };

  const exportFullExcel = () => {
    const wb = XLSX.utils.book_new();

    orderedSections.forEach((sec) => {
      const items = assets.filter((a) => a.category === sec.id);
      const rows = items.map((item, idx) => {
        const obj = { STT: idx + 1 };
        sec.columns.forEach((c) => {
          obj[c.label] = item[c.key] || "";
        });
        return obj;
      });
      const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{}]);
      XLSX.utils.book_append_sheet(wb, ws, sec.id.slice(0, 31));
    });

    const r1 = repairs.filter((r) => r.sheet === "Thông tin laptop đi sửa 2025");
    if (r1.length) {
      const ws = XLSX.utils.json_to_sheet(
        r1.map((r, i) => ({
          STT: i + 1,
          "Ngày gửi sửa": r.dateSent,
          "Ngày nhận lại": r.dateReturned,
          "SERIAL NUMBER": r.serial,
          USER: r.user,
          "Tình trạng": r.issue,
          "Bàn giao": r.handedOver,
          "Dòng máy": r.model,
        }))
      );
      XLSX.utils.book_append_sheet(wb, ws, "TT laptop đi sửa 2025");
    }

    const r2 = repairs.filter((r) => r.sheet === "Laptop đem sửa ngày 24.2.2025");
    if (r2.length) {
      const ws = XLSX.utils.json_to_sheet(
        r2.map((r, i) => ({
          STT: i + 1,
          "S/N": r.serial,
          Model: r.model,
          "Tình trạng": r.issue,
          User: r.user,
          "Bàn giao": r.handedOver,
        }))
      );
      XLSX.utils.book_append_sheet(wb, ws, "Laptop đem sửa 24.2.2025");
    }

    XLSX.writeFile(wb, "ENL-ASSET-26-27-Full.xlsx");
  };

  // MÀN HÌNH KHÓA NẾU CHƯA ĐĂNG NHẬP
  if (!currentUser) {
    return (
      <LoginScreen
        onLoginSuccess={(user) => {
          setCurrentUser(user);
          localStorage.setItem("enl_auth_user", JSON.stringify(user));
          notify(`Chào mừng ${user.fullName} đã đăng nhập hệ thống!`);
        }}
      />
    );
  }

  return (
    <div className="h-screen w-screen flex flex-col bg-slate-100 overflow-hidden font-sans select-none relative">
      {notification && (
        <div className="absolute top-12 left-1/2 -translate-x-1/2 z-50 bg-slate-900 text-white text-xs px-4 py-2 rounded-xl shadow-xl border border-slate-700 flex items-center gap-2 animate-bounce">
          <CheckCircle2 size={15} className="text-emerald-400" />
          <span>{notification}</span>
        </div>
      )}

      {/* 1. TOP HEADER */}
      <header className="bg-white border-b border-slate-200 px-3 py-1.5 flex items-center justify-between shrink-0 z-30">
        <div className="flex items-center gap-2.5">
          <div className="w-7 h-7 rounded-lg bg-gradient-to-br from-[#00364d] via-[#004d6c] to-[#005d83] flex items-center justify-center text-white font-bold text-xs shadow-xs tracking-tight relative">
            <span>ENL</span>
            <span className="w-1.5 h-1.5 rounded-full bg-[#bfd730] absolute -top-0.5 -right-0.5 ring-1 ring-white" title="EMASI Brand Accent" />
          </div>
          <div>
            <div className="flex items-center gap-2">
              <h1 className="text-xs font-bold text-[#00364d] leading-tight">
                ASSET MANAGER — EMASI NAM LONG (26-27)
              </h1>
              <span className="text-[10px] font-semibold px-2 py-0.2 rounded-full bg-sky-100 text-[#005d83]">
                {assets.length} thiết bị
              </span>
              <span
                className={
                  "text-[10px] font-semibold px-2 py-0.2 rounded-full flex items-center gap-1 " +
                  (isBackendOnline ? "bg-emerald-50 text-emerald-700" : "bg-amber-50 text-amber-700")
                }
                title={isBackendOnline ? "SQLite 3 Engine (asset_manager.db) đang kết nối" : "Chế độ offline sẵn sàng"}
              >
                <Database size={11} className={isBackendOnline ? "text-emerald-600" : "text-amber-600"} />
                {isBackendOnline ? "SQLite 3 Database (Online)" : "Sẵn sàng (Offline)"}
              </span>
            </div>
          </div>
        </div>

        <div className="flex items-center gap-1.5">
          {/* NÚT TÀI KHOẢN NGƯỜI DÙNG & QUẢN TRỊ */}
          <div className="relative">
            <button
              onClick={() => setShowUserMenu(!showUserMenu)}
              className="flex items-center gap-1.5 px-2.5 py-1 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 transition-all text-xs font-semibold text-slate-800 shadow-2xs"
              title="Tài khoản & Quản trị"
            >
              <div
                className="w-4 h-4 rounded-full flex items-center justify-center text-white text-[9px] font-bold shrink-0 shadow-2xs"
                style={{ backgroundColor: currentUser.color }}
              >
                {currentUser.fullName.slice(0, 1).toUpperCase()}
              </div>
              <span className="max-w-[120px] truncate">{currentUser.fullName}</span>
              <ChevronDown size={11} className="text-slate-400" />
            </button>

            {showUserMenu && (
              <div className="absolute right-0 mt-1.5 w-64 bg-white border border-slate-200 rounded-xl shadow-xl z-50 p-2 animate-in fade-in space-y-1">
                <div className="px-2.5 py-2 border-b border-slate-100 bg-slate-50/70 rounded-lg">
                  <div className="text-[10px] text-slate-400 font-medium">Đang đăng nhập:</div>
                  <div className="text-xs font-bold text-slate-900 flex items-center gap-1.5 mt-0.5">
                    <span className="w-2.5 h-2.5 rounded-full shrink-0" style={{ backgroundColor: currentUser.color }} />
                    <span className="truncate">{currentUser.fullName}</span>
                  </div>
                  <div className="text-[10px] text-slate-500 font-mono mt-0.5">
                    @{currentUser.username} • {currentUser.role === "admin" ? "Quản trị viên" : "Helpdesk"}
                  </div>
                </div>

                <div className="py-1 space-y-0.5">
                  <button
                    onClick={() => {
                      setShowUserMenu(false);
                      setShowSwitchModal(true);
                    }}
                    className="w-full px-2.5 py-1.5 rounded-lg text-left text-xs font-medium text-slate-700 hover:bg-indigo-50 hover:text-indigo-700 flex items-center gap-2 transition-colors"
                  >
                    <KeyRound size={13} className="text-indigo-600" /> Đổi tài khoản (Đăng nhập)
                  </button>

                  <button
                    onClick={() => {
                      setShowUserMenu(false);
                      setShowUserModal(true);
                    }}
                    className="w-full px-2.5 py-1.5 rounded-lg text-left text-xs font-medium text-slate-700 hover:bg-indigo-50 hover:text-indigo-700 flex items-center gap-2 transition-colors"
                  >
                    <Users size={13} className="text-indigo-600" /> Quản lý người dùng (Sửa / Xóa)
                  </button>
                </div>

                <div className="pt-1 border-t border-slate-100">
                  <button
                    onClick={handleLogout}
                    className="w-full px-2.5 py-1.5 rounded-lg text-left text-xs font-semibold text-rose-600 hover:bg-rose-50 flex items-center gap-2 transition-colors"
                  >
                    <LogOut size={13} /> Khóa màn hình & Đăng xuất
                  </button>
                </div>
              </div>
            )}
          </div>

          <button
            onClick={() => setMainView("dashboard")}
            className={
              "flex items-center gap-1 px-2.5 py-1 rounded text-xs font-medium transition-colors " +
              (mainView === "dashboard" ? "bg-slate-800 text-white" : "bg-slate-100 text-slate-700 hover:bg-slate-200")
            }
          >
            <Table size={13} /> Trang Thống Kê
          </button>

          <button
            onClick={() => {
              setHistoryFilter("");
              setMainView(mainView === "history" ? "sheet" : "history");
            }}
            className={
              "flex items-center gap-1.5 px-2.5 py-1 rounded text-xs font-medium transition-colors " +
              (mainView === "history" ? "bg-indigo-700 text-white shadow-xs" : "bg-slate-100 text-slate-700 hover:bg-slate-200")
            }
          >
            <History size={13} className={mainView === "history" ? "text-white" : "text-indigo-600"} />
            <span>Lịch sử chỉnh sửa</span>
            {historyList.length > 0 && (
              <span
                className={
                  "text-[10px] font-bold px-1.5 py-0.2 rounded-full " +
                  (mainView === "history" ? "bg-indigo-900 text-white" : "bg-indigo-100 text-indigo-700")
                }
              >
                {historyList.length}
              </span>
            )}
          </button>

          <button
            onClick={() => setMainView("repairs")}
            className={
              "flex items-center gap-1 px-2.5 py-1 rounded text-xs font-medium transition-colors " +
              (mainView === "repairs" ? "bg-slate-800 text-white" : "bg-slate-100 text-slate-700 hover:bg-slate-200")
            }
          >
            <Wrench size={13} /> Sửa chữa ({repairs.length})
          </button>

          <button
            onClick={exportFullExcel}
            className="flex items-center gap-1 text-xs bg-emerald-600 hover:bg-emerald-700 text-white font-medium px-2.5 py-1 rounded transition-colors shadow-xs"
          >
            <Download size={13} /> Xuất Excel (12 Sheet)
          </button>

          <button
            onClick={toggleFullscreen}
            className="flex items-center gap-1 text-xs bg-slate-100 hover:bg-slate-200 text-slate-700 font-medium px-2.5 py-1 rounded transition-colors"
            title={isFullscreen ? "Thoát toàn màn hình" : "Chế độ toàn màn hình (Full Screen)"}
          >
            {isFullscreen ? <Minimize2 size={13} /> : <Maximize2 size={13} />}
            <span>{isFullscreen ? "Thu nhỏ" : "Full màn hình"}</span>
          </button>

          <button
            onClick={handleResetSeed}
            title="Khôi phục dữ liệu gốc vào SQLite"
            className="p-1 rounded text-slate-400 hover:text-slate-700 hover:bg-slate-100"
          >
            <RotateCcw size={14} />
          </button>
        </div>
      </header>

      {/* 2. THANH TAB SHEET CÓ THỂ KÉO THẢ (DRAG & DROP / MOVE SHEET NHƯ EXCEL) */}
      <div className="bg-slate-200/90 border-b border-slate-300 px-1.5 flex items-center gap-1 shrink-0 overflow-x-auto py-1 scrollbar-thin z-20">
        <button
          onClick={() => setMainView(mainView === "dashboard" ? "sheet" : "dashboard")}
          className="p-1 text-slate-700 hover:text-slate-900 hover:bg-slate-300 rounded transition-colors shrink-0"
          title="Xem danh mục tất cả Sheet"
        >
          <Menu size={15} />
        </button>

        {orderedSections.map((sec, idx) => {
          const isSelected = mainView === "sheet" && activeSection === sec.id;
          const count = countsBySection[sec.id] || 0;
          const isDragging = draggedSheetIndex === idx;
          const isDragOver = dragOverSheetIndex === idx;

          return (
            <div
              key={sec.id}
              draggable
              onDragStart={(e) => handleDragStart(e, idx)}
              onDragOver={(e) => handleDragOver(e, idx)}
              onDrop={(e) => handleDrop(e, idx)}
              onDragEnd={handleDragEnd}
              onClick={() => {
                setActiveSection(sec.id);
                setMainView("sheet");
                setDeptFilter("Tất cả");
                setStatusFilter("Tất cả");
                setSelectedIds(new Set());
                setQuery("");
              }}
              className={
                "group relative flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold whitespace-nowrap rounded-t-md transition-all cursor-grab active:cursor-grabbing shrink-0 " +
                (isSelected ? "shadow-sm z-10 " : "opacity-85 hover:opacity-100 ") +
                (isDragging ? "opacity-40 scale-95 " : "") +
                (isDragOver ? "ring-2 ring-blue-500 scale-105 " : "")
              }
              style={{
                background: sec.tabBg,
                color: sec.tabFg,
                borderBottom: isSelected ? "2.5px solid #047857" : "none",
              }}
              title="Kéo thả để di chuyển thứ tự Sheet như Excel"
            >
              <GripVertical size={11} className="opacity-40 group-hover:opacity-80 -ml-1 shrink-0 cursor-grab" />
              <span>{sec.shortLabel}</span>
              <span
                className="px-1.5 py-0.2 rounded-full text-[10px] font-bold tabular-nums"
                style={{ background: isSelected ? "rgba(0,0,0,0.18)" : "rgba(0,0,0,0.08)" }}
              >
                {count}
              </span>

              <div className="hidden group-hover:flex items-center gap-0.5 ml-1 text-slate-700 opacity-60 hover:opacity-100">
                {idx > 0 && (
                  <button
                    onClick={(e) => moveSheetLeft(e, idx)}
                    className="p-0.5 hover:bg-black/10 rounded"
                    title="Chuyển sang trái"
                  >
                    <ChevronLeft size={10} />
                  </button>
                )}
                {idx < orderedSections.length - 1 && (
                  <button
                    onClick={(e) => moveSheetRight(e, idx)}
                    className="p-0.5 hover:bg-black/10 rounded"
                    title="Chuyển sang phải"
                  >
                    <ChevronRight size={10} />
                  </button>
                )}
              </div>

              {isSelected && (
                <span className="absolute bottom-0 left-0 right-0 h-[3px] bg-emerald-700 rounded-full" />
              )}
            </div>
          );
        })}

        <button
          onClick={() => {
            setMainView("sheet");
            setCreating(true);
          }}
          className="p-1 text-slate-700 hover:text-slate-900 hover:bg-slate-300 rounded transition-colors shrink-0 ml-1"
          title={`Thêm thiết bị mới vào ${currentSec.shortLabel}`}
        >
          <Plus size={16} />
        </button>
      </div>

      {/* 3. NỘI DUNG CHÍNH (FULL MÀN HÌNH) */}
      <div className="flex-1 flex flex-col p-2.5 overflow-hidden">
        {/* TRANG THỐNG KÊ MA TRẬN Y NHƯ TRONG ẢNH UPLOAD */}
        {mainView === "dashboard" && (
          <MatrixStatsView
            assets={assets}
            onSelectSheet={(secId) => {
              setActiveSection(secId);
              setMainView("sheet");
            }}
          />
        )}

        {mainView === "repairs" && (
          <div className="flex-1 overflow-auto bg-white rounded-xl p-4 shadow-xs border border-slate-200">
            <div className="max-w-6xl mx-auto space-y-4">
              <div className="flex items-center justify-between">
                <h2 className="text-sm font-bold text-slate-800">Lịch sử sửa chữa thiết bị ({repairs.length} phiếu trong SQLite)</h2>
                <button
                  onClick={() => setCreating(true)}
                  className="px-3 py-1.5 rounded-lg text-xs bg-emerald-600 text-white font-medium hover:bg-emerald-700"
                >
                  + Thêm phiếu sửa chữa
                </button>
              </div>

              <div className="border border-slate-200 rounded-xl overflow-hidden">
                <table className="w-full text-xs">
                  <thead className="bg-slate-100 text-slate-700 font-semibold border-b border-slate-200">
                    <tr>
                      <th className="px-3 py-2 text-center w-12">STT</th>
                      <th className="px-3 py-2 text-left">Sheet</th>
                      <th className="px-3 py-2 text-left">S/N</th>
                      <th className="px-3 py-2 text-left">Dòng máy</th>
                      <th className="px-3 py-2 text-left">Người dùng</th>
                      <th className="px-3 py-2 text-left">Ngày gửi</th>
                      <th className="px-3 py-2 text-left">Ngày nhận</th>
                      <th className="px-3 py-2 text-left">Tình trạng lỗi</th>
                      <th className="px-3 py-2 text-left">Bàn giao</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {repairs.map((r, i) => (
                      <tr key={r.id} className="hover:bg-slate-50">
                        <td className="px-3 py-2 text-center text-slate-400 font-mono">{i + 1}</td>
                        <td className="px-3 py-2 text-slate-500 text-[11px]">{r.sheet}</td>
                        <td className="px-3 py-2 font-mono font-bold text-emerald-800">{r.serial}</td>
                        <td className="px-3 py-2">{r.model || "-"}</td>
                        <td className="px-3 py-2 font-medium text-slate-900">{r.user || "-"}</td>
                        <td className="px-3 py-2 text-slate-500">{r.dateSent || "-"}</td>
                        <td className="px-3 py-2 text-slate-500">{r.dateReturned || "-"}</td>
                        <td className="px-3 py-2 max-w-xs">{r.issue || "-"}</td>
                        <td className="px-3 py-2">
                          <span className="px-2 py-0.5 rounded text-[11px] bg-slate-100 font-medium">
                            {r.handedOver || "Đang sửa"}
                          </span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {mainView === "history" && (
          <EditHistoryView
            historyList={historyList}
            onRefresh={loadHistory}
            onClearHistory={handleClearHistory}
            initialFilter={historyFilter}
            onNavigateToAsset={handleNavigateToAsset}
          />
        )}

        {mainView === "sheet" && (
          <div className="flex-1 flex flex-col gap-2 overflow-hidden">
            <div className="bg-white px-3 py-2 rounded-xl shadow-xs border border-slate-200 flex flex-wrap items-center justify-between gap-2 shrink-0">
              <div className="flex flex-wrap items-center gap-2 flex-1">
                <div className="relative min-w-[220px] max-w-sm">
                  <Search size={14} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" />
                  <input
                    value={query}
                    onChange={(e) => setQuery(e.target.value)}
                    placeholder={`Tìm kiếm trong ${currentSec.shortLabel} (S/N, Tên GV, Trolley, Ghi chú cũ...)...`}
                    className="w-full pl-8 pr-6 py-1.5 text-xs border border-slate-200 rounded-lg outline-none bg-slate-50 focus:bg-white focus:ring-2 focus:ring-emerald-500"
                  />
                  {query && (
                    <button onClick={() => setQuery("")} className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400">
                      <X size={12} />
                    </button>
                  )}
                </div>

                {deptOptions.length > 0 && (
                  <select
                    value={deptFilter}
                    onChange={(e) => setDeptFilter(e.target.value)}
                    className="text-xs border border-slate-200 rounded-lg px-2 py-1.5 outline-none bg-slate-50 max-w-[180px]"
                  >
                    <option value="Tất cả">Tất cả Phòng ban / Vị trí ({deptOptions.length})</option>
                    {deptOptions.map((d) => (
                      <option key={d} value={d}>{d}</option>
                    ))}
                  </select>
                )}

                <select
                  value={statusFilter}
                  onChange={(e) => setStatusFilter(e.target.value)}
                  className="text-xs border border-slate-200 rounded-lg px-2 py-1.5 outline-none bg-slate-50"
                >
                  <option value="Tất cả">Tất cả tình trạng</option>
                  <option value="ok">Hoạt động tốt</option>
                  <option value="warning">Cần kiểm tra / Mờ</option>
                  <option value="broken">Hư hỏng / Lỗi</option>
                </select>

                {selectedIds.size > 0 && (
                  <div className="flex items-center gap-2 bg-rose-50 border border-rose-200 px-2.5 py-1 rounded-lg">
                    <span className="text-xs font-semibold text-rose-800">
                      Đã chọn {selectedIds.size} mục
                    </span>
                    <button
                      onClick={deleteSelectedAssets}
                      className="flex items-center gap-1 text-xs bg-rose-600 hover:bg-rose-700 text-white font-medium px-2 py-0.5 rounded transition-colors shadow-xs"
                    >
                      <Trash2 size={12} /> Xóa đã chọn
                    </button>
                  </div>
                )}
              </div>

              <div className="flex items-center gap-2">
                <span className="text-xs text-slate-500 font-medium">
                  Hiển thị <strong className="text-emerald-700">{filteredAssets.length}</strong> / {sectionAssets.length} dòng
                </span>

                <button
                  onClick={() => setCreating(true)}
                  className="flex items-center gap-1 text-xs rounded-lg px-3 py-1.5 text-white font-medium bg-emerald-600 hover:bg-emerald-700 transition-colors shadow-xs"
                >
                  <Plus size={14} /> Thêm thiết bị vào {currentSec.shortLabel}
                </button>
              </div>
            </div>

            <div className="flex-1 overflow-auto bg-white rounded-xl shadow-xs border border-slate-200">
              <table className="w-full text-xs text-left border-collapse">
                <thead className="sticky top-0 bg-slate-100 z-10 border-b border-slate-200 shadow-xs">
                  <tr className="text-slate-700 font-semibold text-[11px] uppercase tracking-wider">
                    <th className="px-2.5 py-2 w-8 text-center border-r border-slate-200">
                      <input
                        type="checkbox"
                        checked={isAllSelected}
                        onChange={toggleSelectAll}
                        className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                        title="Chọn tất cả"
                      />
                    </th>
                    <th className="px-2.5 py-2 w-10 text-center border-r border-slate-200 text-slate-400">STT</th>
                    {currentSec.columns.map((col) => (
                      <th key={col.key} className="px-3 py-2 whitespace-nowrap border-r border-slate-200">
                        {col.label}
                      </th>
                    ))}
                    <th className="px-3 py-2 w-24 text-center">Thao tác</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredAssets.map((a, i) => {
                    const isSelected = selectedIds.has(a.id);
                    return (
                      <tr
                        key={a.id}
                        className={
                          "transition-colors " +
                          (isSelected
                            ? "bg-emerald-50/70 "
                            : i % 2 === 1
                            ? "bg-slate-50/40 hover:bg-slate-100/70 "
                            : "bg-white hover:bg-slate-100/70 ")
                        }
                      >
                        <td className="px-2.5 py-1.5 text-center border-r border-slate-100">
                          <input
                            type="checkbox"
                            checked={isSelected}
                            onChange={() => toggleSelectRow(a.id)}
                            className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                          />
                        </td>
                        <td className="px-2.5 py-1.5 text-center text-slate-400 font-mono text-[11px] border-r border-slate-100">
                          {i + 1}
                        </td>

                        {currentSec.columns.map((col) => {
                          const val = a[col.key];
                          const isEditingThisCell = inlineEdit && inlineEdit.id === a.id && inlineEdit.key === col.key;
                          const isCurrentCell = activeCell?.rowId === a.id && activeCell?.colKey === col.key;
                          const remoteUser = remotePresences.find(
                            (p) => p.sheet === activeSection && p.rowId === a.id && p.colKey === col.key
                          );

                          if (col.isStatus) {
                            return (
                              <td
                                key={col.key}
                                onClick={() => handleCellClick(a.id, col.key)}
                                className={
                                  "px-3 py-1.5 whitespace-nowrap border-r border-slate-100 cursor-cell relative " +
                                  (isCurrentCell ? "z-20 bg-blue-50/20 " : "")
                                }
                                style={{
                                  outline: isCurrentCell
                                    ? `2px solid ${currentUser.color}`
                                    : remoteUser
                                    ? `2px solid ${remoteUser.userColor}`
                                    : "none",
                                  outlineOffset: "-2px",
                                }}
                                title="Click để chọn ô (Hiện tên bạn như Excel)"
                              >
                                {isCurrentCell && (
                                  <div
                                    style={{ backgroundColor: currentUser.color }}
                                    className="absolute -top-3.5 left-0 z-30 px-1.5 py-0.2 text-[9px] font-bold text-white rounded-t shadow-xs flex items-center gap-1 pointer-events-none whitespace-nowrap animate-in fade-in"
                                  >
                                    <span className="w-1.5 h-1.5 rounded-full bg-white"></span>
                                    <span>{currentUser.fullName}</span>
                                  </div>
                                )}
                                {remoteUser && !isCurrentCell && (
                                  <div
                                    style={{ backgroundColor: remoteUser.userColor }}
                                    className="absolute -top-3.5 right-0 z-30 px-1.5 py-0.2 text-[9px] font-bold text-white rounded-t shadow-xs flex items-center gap-1 pointer-events-none whitespace-nowrap animate-in fade-in"
                                  >
                                    <span className="w-1.5 h-1.5 rounded-full bg-white animate-pulse"></span>
                                    <span>{remoteUser.userName}</span>
                                  </div>
                                )}
                                <StatusPill status={val} />
                              </td>
                            );
                          }

                          if (isEditingThisCell) {
                            return (
                              <td key={col.key} className="p-1 border-r border-slate-100 bg-amber-50 relative z-30">
                                <div
                                  style={{ backgroundColor: currentUser.color }}
                                  className="absolute -top-3.5 left-0 z-30 px-1.5 py-0.2 text-[9px] font-bold text-white rounded-t shadow-xs flex items-center gap-1 pointer-events-none whitespace-nowrap"
                                >
                                  <span className="w-1.5 h-1.5 rounded-full bg-white animate-pulse"></span>
                                  <span>{currentUser.fullName} đang sửa...</span>
                                </div>
                                <div className="flex items-center gap-1">
                                  <input
                                    autoFocus
                                    className="w-full px-2 py-0.5 text-xs border border-emerald-500 rounded outline-none"
                                    value={inlineEdit.value}
                                    onChange={(e) => setInlineEdit({ ...inlineEdit, value: e.target.value })}
                                    onKeyDown={(e) => {
                                      if (e.key === "Enter") handleSaveInlineEdit(a.id, col.key, inlineEdit.value);
                                      if (e.key === "Escape") setInlineEdit(null);
                                    }}
                                  />
                                  <button
                                    onClick={() => handleSaveInlineEdit(a.id, col.key, inlineEdit.value)}
                                    className="p-1 text-emerald-600 hover:bg-emerald-100 rounded"
                                  >
                                    <Check size={12} />
                                  </button>
                                  <button onClick={() => setInlineEdit(null)} className="p-1 text-slate-400 hover:bg-slate-200 rounded">
                                    <X size={12} />
                                  </button>
                                </div>
                              </td>
                            );
                          }

                          return (
                            <td
                              key={col.key}
                              onClick={() => handleCellClick(a.id, col.key)}
                              onDoubleClick={() => setInlineEdit({ id: a.id, key: col.key, value: val || "" })}
                              className={
                                "px-3 py-1.5 whitespace-nowrap border-r border-slate-100 cursor-cell relative " +
                                (col.mono ? "font-mono font-bold text-emerald-800 " : "") +
                                (col.bold ? "font-semibold text-slate-900 " : "text-slate-700 ") +
                                (isCurrentCell ? "z-20 bg-blue-50/20 " : "")
                              }
                              style={{
                                outline: isCurrentCell
                                  ? `2px solid ${currentUser.color}`
                                  : remoteUser
                                  ? `2px solid ${remoteUser.userColor}`
                                  : "none",
                                outlineOffset: "-2px",
                              }}
                              title="Click để chọn ô (Hiện tên bạn như Excel) • Nhấp đúp để sửa"
                            >
                              {/* Tag tên người dùng hiện tại ở góc ô như Excel */}
                              {isCurrentCell && (
                                <div
                                  style={{ backgroundColor: currentUser.color }}
                                  className="absolute -top-3.5 left-0 z-30 px-1.5 py-0.2 text-[9px] font-bold text-white rounded-t shadow-xs flex items-center gap-1 pointer-events-none whitespace-nowrap animate-in fade-in"
                                >
                                  <span className="w-1.5 h-1.5 rounded-full bg-white"></span>
                                  <span>{currentUser.fullName}</span>
                                </div>
                              )}

                              {/* Tag tên người dùng khác đang click vào ô này (Real-time presence) */}
                              {remoteUser && !isCurrentCell && (
                                <div
                                  style={{ backgroundColor: remoteUser.userColor }}
                                  className="absolute -top-3.5 right-0 z-30 px-1.5 py-0.2 text-[9px] font-bold text-white rounded-t shadow-xs flex items-center gap-1 pointer-events-none whitespace-nowrap animate-in fade-in"
                                >
                                  <span className="w-1.5 h-1.5 rounded-full bg-white animate-pulse"></span>
                                  <span>{remoteUser.userName}</span>
                                </div>
                              )}

                              {/* Ô vuông handle kéo ở góc dưới ô như Excel */}
                              {isCurrentCell && (
                                <div
                                  style={{ backgroundColor: currentUser.color }}
                                  className="w-1.5 h-1.5 absolute -bottom-1 -right-1 z-30 pointer-events-none shadow-xs"
                                />
                              )}

                              {val || "-"}
                            </td>
                          );
                        })}

                        <td className="px-3 py-1.5 text-center">
                          <div className="flex items-center justify-center gap-1">
                            <button
                              onClick={() => {
                                setHistoryFilter(a.serial || a.assignedTo || a.id);
                                setMainView("history");
                              }}
                              className="p-1 text-slate-500 hover:text-indigo-600 hover:bg-indigo-50 rounded transition-colors"
                              title="Xem lịch sử chỉnh sửa thiết bị này"
                            >
                              <History size={13} />
                            </button>
                            <button
                              onClick={() => setEditing(a)}
                              className="p-1 text-slate-500 hover:text-emerald-700 hover:bg-emerald-50 rounded transition-colors"
                              title="Sửa thiết bị (Mở form đầy đủ)"
                            >
                              <Pencil size={13} />
                            </button>
                            <button
                              onClick={() => {
                                if (window.confirm(`Bạn có chắc chắn muốn xóa thiết bị (${a.serial || a.model || a.assignedTo})?`)) {
                                  deleteAsset(a.id);
                                }
                              }}
                              className="p-1 text-slate-500 hover:text-rose-600 hover:bg-rose-50 rounded transition-colors"
                              title="Xóa thiết bị"
                            >
                              <Trash2 size={13} />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                  {filteredAssets.length === 0 && (
                    <tr>
                      <td colSpan={currentSec.columns.length + 3} className="px-4 py-12 text-center text-slate-400 text-sm">
                        Không tìm thấy dòng nào trong Sheet <span className="font-semibold text-slate-600">{currentSec.label}</span>.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            <div className="bg-slate-200/80 px-3 py-1 rounded-lg flex items-center justify-between text-[11px] text-slate-600 shrink-0">
              <div className="flex items-center gap-3">
                <span>
                  Sheet: <strong className="text-slate-800">{currentSec.shortLabel}</strong>
                </span>
                <span>•</span>
                <span>
                  Tổng số: <strong>{sectionAssets.length}</strong>
                </span>
                {selectedIds.size > 0 && (
                  <>
                    <span>•</span>
                    <span className="text-emerald-700 font-semibold">Đã chọn: {selectedIds.size}</span>
                  </>
                )}
                <span>•</span>
                <span className="text-emerald-800 font-medium">SQLite: <code>asset_manager.db</code></span>
              </div>
              <div className="flex items-center gap-2 text-slate-500">
                <span>Nhấp đúp vào ô để sửa</span>
                <span>•</span>
                <span>Kéo thả tab Sheet để đổi vị trí</span>
              </div>
            </div>
          </div>
        )}
      </div>

      {(creating || editing) && (
        <Modal
          title={editing ? `Sửa thiết bị [${currentSec.shortLabel}]` : `Thêm mới vào [${currentSec.shortLabel}]`}
          onClose={() => { setCreating(false); setEditing(null); }}
        >
          {editing && (
            <button
              type="button"
              onClick={() => {
                const targetVal = editing.serial || editing.assignedTo || editing.id;
                setEditing(null);
                setCreating(false);
                setHistoryFilter(targetVal);
                setMainView("history");
              }}
              className="mb-3 w-full py-1.5 px-3 rounded-lg border border-indigo-200 bg-indigo-50/70 text-indigo-700 hover:bg-indigo-100 text-xs font-semibold flex items-center justify-center gap-1.5 transition-colors"
            >
              <History size={13} /> Xem lịch sử chỉnh sửa của máy này ({editing.serial || editing.model || editing.id})
            </button>
          )}
          <DynamicAssetForm
            initial={editing || {}}
            activeSectionId={activeSection}
            staffList={staffList}
            onSave={saveAsset}
            onCancel={() => { setCreating(false); setEditing(null); }}
          />
        </Modal>
      )}

      {showUserModal && (
        <UserManagementModal
          users={userList}
          currentUser={currentUser}
          onUpdateUser={handleUpdateUser}
          onCreateUser={handleCreateUser}
          onDeleteUser={handleDeleteUser}
          onClose={() => setShowUserModal(false)}
        />
      )}

      {showSwitchModal && (
        <SwitchAccountModal
          onSwitchSuccess={(user) => {
            setCurrentUser(user);
            setShowSwitchModal(false);
            notify(`Đăng nhập thành công với tài khoản: ${user.fullName}`);
          }}
          onClose={() => setShowSwitchModal(false)}
        />
      )}
    </div>
  );
}


