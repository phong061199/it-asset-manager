import { DatabaseSync } from "node:sqlite";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DB_DIR = path.join(__dirname, "data");
const DB_FILE = path.join(DB_DIR, "asset_manager.db");
const SEED_ASSETS_FILE = path.join(DB_DIR, "seed_assets.json");
const SEED_REPAIRS_FILE = path.join(DB_DIR, "seed_repairs.json");
const BACKUP_JSON_FILE = path.join(DB_DIR, "db.json");

if (!fs.existsSync(DB_DIR)) {
  fs.mkdirSync(DB_DIR, { recursive: true });
}

export const sqlite = new DatabaseSync(DB_FILE);

// Kích hoạt WAL mode (Write-Ahead Logging) cho tốc độ cao và an toàn đa tiến trình
sqlite.exec("PRAGMA journal_mode = WAL;");
sqlite.exec("PRAGMA synchronous = NORMAL;");

export function initDatabase() {
  // Tạo bảng assets
  sqlite.exec(`
    CREATE TABLE IF NOT EXISTS assets (
      id TEXT PRIMARY KEY,
      category TEXT NOT NULL,
      contract TEXT,
      ccdc TEXT,
      serial TEXT,
      department TEXT,
      assigned_to TEXT,
      model TEXT,
      position TEXT,
      status TEXT,
      note TEXT,
      direct TEXT,
      asset_type TEXT,
      unit TEXT,
      book_qty TEXT,
      actual_qty TEXT,
      diff_qty TEXT,
      purchased_year TEXT,
      ip_address TEXT,
      port TEXT,
      poe_status TEXT,
      speed TEXT,
      ap_mode TEXT,
      brand TEXT,
      quantity TEXT,
      lamp_time TEXT,
      check_status TEXT,
      employee_id TEXT,
      extra_data TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    CREATE INDEX IF NOT EXISTS idx_assets_category ON assets(category);
    CREATE INDEX IF NOT EXISTS idx_assets_serial ON assets(serial);
    CREATE INDEX IF NOT EXISTS idx_assets_department ON assets(department);
    CREATE INDEX IF NOT EXISTS idx_assets_assigned_to ON assets(assigned_to);

    CREATE TABLE IF NOT EXISTS repairs (
      id TEXT PRIMARY KEY,
      sheet TEXT NOT NULL,
      serial TEXT,
      model TEXT,
      user TEXT,
      date_sent TEXT,
      date_returned TEXT,
      issue TEXT,
      handed_over TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    CREATE INDEX IF NOT EXISTS idx_repairs_serial ON repairs(serial);
    CREATE INDEX IF NOT EXISTS idx_repairs_sheet ON repairs(sheet);

    CREATE TABLE IF NOT EXISTS edit_history (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      timestamp TEXT NOT NULL,
      action TEXT NOT NULL,
      asset_id TEXT,
      serial TEXT,
      category TEXT,
      operator TEXT DEFAULT 'Admin',
      title TEXT NOT NULL,
      details TEXT,
      old_data TEXT,
      new_data TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    CREATE INDEX IF NOT EXISTS idx_history_asset_id ON edit_history(asset_id);
    CREATE INDEX IF NOT EXISTS idx_history_serial ON edit_history(serial);
    CREATE INDEX IF NOT EXISTS idx_history_timestamp ON edit_history(timestamp);
    CREATE INDEX IF NOT EXISTS idx_history_category ON edit_history(category);
    CREATE INDEX IF NOT EXISTS idx_history_action ON edit_history(action);

    CREATE TABLE IF NOT EXISTS users (
      id TEXT PRIMARY KEY,
      username TEXT UNIQUE NOT NULL,
      password TEXT NOT NULL,
      full_name TEXT NOT NULL,
      role TEXT DEFAULT 'helpdesk',
      color TEXT DEFAULT '#2563EB',
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    CREATE INDEX IF NOT EXISTS idx_users_username ON users(username);
  `);

  // Đảm bảo mật khẩu admin là 123 theo yêu cầu
  try {
    sqlite.prepare("UPDATE users SET password = '123' WHERE username = 'admin'").run();
  } catch (e) {}

  // Khởi tạo các tài khoản người dùng ban đầu (helpdesk1, helpdesk2, admin)
  try {
    const userCount = sqlite.prepare("SELECT COUNT(*) as count FROM users").get();
    if (!userCount || userCount.count === 0) {
      const insUser = sqlite.prepare(`
        INSERT INTO users (id, username, password, full_name, role, color)
        VALUES (?, ?, ?, ?, ?, ?)
      `);
      insUser.run("usr_hd1", "helpdesk1", "123", "Helpdesk 1", "helpdesk", "#2563EB");
      insUser.run("usr_hd2", "helpdesk2", "123", "Helpdesk 2", "helpdesk", "#7C3AED");
      insUser.run("usr_admin", "admin", "123", "Admin Quản Trị", "admin", "#059669");
      console.log("Đã khởi tạo các tài khoản mặc định: helpdesk1 (123), helpdesk2 (123), admin (123)!");
    }
  } catch (e) {
    console.warn("Init users warning:", e.message);
  }

  // Khởi tạo bản ghi lịch sử ban đầu nếu bảng đang rỗng
  try {
    const histCount = sqlite.prepare("SELECT COUNT(*) as count FROM edit_history").get();
    if (!histCount || histCount.count === 0) {
      const insertH = sqlite.prepare(`
        INSERT INTO edit_history (timestamp, action, asset_id, serial, category, operator, title, details)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
      `);
      insertH.run(
        new Date().toLocaleString("vi-VN"),
        "HỆ THỐNG",
        "SYS_INIT",
        "-",
        "Tất cả",
        "Hệ thống",
        "Khởi tạo cơ sở dữ liệu SQLite",
        JSON.stringify([
          { field: "Tổng thiết bị", oldVal: "0", newVal: "1,187 thiết bị" },
          { field: "Số Sheet", oldVal: "0", newVal: "12 Sheet độc lập" },
          { field: "Database", oldVal: "db.json", newVal: "asset_manager.db (WAL Mode)" }
        ])
      );
      insertH.run(
        new Date().toLocaleString("vi-VN"),
        "ĐỒNG BỘ",
        "SYS_LAPTOP",
        "-",
        "LAPTOP",
        "Hệ thống",
        "Đồng bộ phân loại 218 Laptop: Học sinh (76) & Giáo viên/Nhân viên (142)",
        JSON.stringify([
          { field: "Sheet HS", oldVal: "77 máy (trùng)", newVal: "76 máy Trolley" },
          { field: "Sheet USER", oldVal: "140 máy", newVal: "142 máy (Đã thêm Hà Thùy Oanh & Chi Nguyễn)" }
        ])
      );
    }
  } catch (e) {
    console.warn("Init history warning:", e.message);
  }

  // Kiểm tra nếu database chưa có dữ liệu thì nạp từ seed JSON
  const countRow = sqlite.prepare("SELECT COUNT(*) as count FROM assets").get();
  if (!countRow || countRow.count === 0) {
    console.log("Database SQLite đang trống. Bắt đầu nạp seed data vào SQLite...");
    seedFromFiles();
  } else {
    console.log(`SQLite Database đã sẵn sàng! Đang chứa ${countRow.count} thiết bị.`);
  }
}

// Convert giữa row DB (snake_case) và object API (camelCase)
export function rowToAsset(r) {
  if (!r) return null;
  return {
    id: r.id,
    category: r.category,
    contract: r.contract || "",
    ccdc: r.ccdc || "",
    serial: r.serial || "",
    department: r.department || "",
    assignedTo: r.assigned_to || "",
    model: r.model || "",
    position: r.position || "",
    status: r.status || "Đang sử dụng",
    note: r.note || "",
    direct: r.direct || "",
    assetType: r.asset_type || "",
    unit: r.unit || "",
    bookQty: r.book_qty || "",
    actualQty: r.actual_qty || "",
    diffQty: r.diff_qty || "",
    purchasedYear: r.purchased_year || "",
    ipAddress: r.ip_address || "",
    port: r.port || "",
    poeStatus: r.poe_status || "",
    speed: r.speed || "",
    apMode: r.ap_mode || "",
    brand: r.brand || "",
    quantity: r.quantity || "",
    lampTime: r.lamp_time || "",
    checkStatus: r.check_status || "",
    employeeId: r.employee_id || "",
    createdAt: r.created_at,
    updatedAt: r.updated_at,
  };
}

export function assetToParams(a) {
  return [
    a.id,
    a.category || "LAPTOP",
    a.contract || "",
    a.ccdc || "",
    a.serial || "",
    a.department || "",
    a.assignedTo || a.assigned_to || "",
    a.model || "",
    a.position || "",
    a.status || "Đang sử dụng",
    a.note || "",
    a.direct || "",
    a.assetType || a.asset_type || "",
    a.unit || "",
    a.bookQty || a.book_qty || "",
    a.actualQty || a.actual_qty || "",
    a.diffQty || a.diff_qty || "",
    a.purchasedYear || a.purchased_year || "",
    a.ipAddress || a.ip_address || "",
    a.port || "",
    a.poeStatus || a.poe_status || "",
    a.speed || "",
    a.apMode || a.ap_mode || "",
    a.brand || "",
    a.quantity || "",
    a.lampTime || a.lamp_time || "",
    a.checkStatus || a.check_status || "",
    a.employeeId || a.employee_id || "",
    new Date().toISOString(),
  ];
}

const insertAssetStmt = `
  INSERT OR REPLACE INTO assets (
    id, category, contract, ccdc, serial, department, assigned_to, model,
    position, status, note, direct, asset_type, unit, book_qty, actual_qty,
    diff_qty, purchased_year, ip_address, port, poe_status, speed, ap_mode,
    brand, quantity, lamp_time, check_status, employee_id, updated_at
  ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?);
`;

const insertRepairStmt = `
  INSERT OR REPLACE INTO repairs (
    id, sheet, serial, model, user, date_sent, date_returned, issue, handed_over
  ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?);
`;

export function seedFromFiles() {
  let assets = [];
  let repairs = [];

  // Ưu tiên đọc từ db.json nếu có
  if (fs.existsSync(BACKUP_JSON_FILE)) {
    try {
      const parsed = JSON.parse(fs.readFileSync(BACKUP_JSON_FILE, "utf-8"));
      if (Array.isArray(parsed.assets) && parsed.assets.length > 0) assets = parsed.assets;
      if (Array.isArray(parsed.repairs) && parsed.repairs.length > 0) repairs = parsed.repairs;
    } catch (e) {}
  }

  // Nếu chưa có thì đọc seed_assets.json
  if (assets.length === 0 && fs.existsSync(SEED_ASSETS_FILE)) {
    assets = JSON.parse(fs.readFileSync(SEED_ASSETS_FILE, "utf-8"));
  }
  if (repairs.length === 0 && fs.existsSync(SEED_REPAIRS_FILE)) {
    repairs = JSON.parse(fs.readFileSync(SEED_REPAIRS_FILE, "utf-8"));
  }

  sqlite.exec("BEGIN TRANSACTION;");
  try {
    sqlite.exec("DELETE FROM assets;");
    const insertA = sqlite.prepare(insertAssetStmt);
    for (const a of assets) {
      insertA.run(...assetToParams(a));
    }

    sqlite.exec("DELETE FROM repairs;");
    const insertR = sqlite.prepare(insertRepairStmt);
    for (const r of repairs) {
      insertR.run(
        r.id,
        r.sheet || "Thông tin laptop đi sửa 2025",
        r.serial || "",
        r.model || "",
        r.user || "",
        r.dateSent || r.date_sent || "",
        r.dateReturned || r.date_returned || "",
        r.issue || "",
        r.handedOver || r.handed_over || ""
      );
    }
    sqlite.exec("COMMIT;");
    console.log(`Đã nạp thành công ${assets.length} thiết bị và ${repairs.length} phiếu sửa chữa vào SQLite!`);
  } catch (err) {
    sqlite.exec("ROLLBACK;");
    console.error("Lỗi seed vào SQLite:", err);
  }
}

// Cập nhật lại file JSON backup để tương thích
export function backupToJson() {
  try {
    const allA = sqlite.prepare("SELECT * FROM assets").all().map(rowToAsset);
    const allR = sqlite.prepare("SELECT * FROM repairs").all().map((r) => ({
      id: r.id,
      sheet: r.sheet,
      serial: r.serial,
      model: r.model,
      user: r.user,
      dateSent: r.date_sent,
      dateReturned: r.date_returned,
      issue: r.issue,
      handedOver: r.handed_over,
    }));
    fs.writeFileSync(BACKUP_JSON_FILE, JSON.stringify({ assets: allA, repairs: allR }, null, 2), "utf-8");
  } catch (e) {
    console.warn("Lỗi backup ra file json:", e.message);
  }
}

function detectAssetDiff(oldA, newA) {
  const fields = [
    { key: "department", label: "Bộ phận" },
    { key: "assignedTo", label: "Người dùng" },
    { key: "status", label: "Trạng thái" },
    { key: "category", label: "Sheet / Danh mục" },
    { key: "serial", label: "S/N" },
    { key: "model", label: "Dòng máy" },
    { key: "position", label: "Chức vụ" },
    { key: "note", label: "Ghi chú" },
    { key: "contract", label: "Hợp đồng" },
    { key: "ccdc", label: "Mã CCDC" },
  ];
  const diffs = [];
  for (const f of fields) {
    const o = oldA ? String(oldA[f.key] || "").trim() : "";
    const n = newA ? String(newA[f.key] || "").trim() : "";
    if (o !== n) {
      diffs.push({ field: f.label, key: f.key, oldVal: o || "(trống)", newVal: n || "(trống)" });
    }
  }
  return diffs;
}

export const dbService = {
  getAssets(category) {
    if (category && category !== "Tất cả") {
      const rows = sqlite.prepare("SELECT * FROM assets WHERE category = ?").all(category);
      return rows.map(rowToAsset);
    }
    const rows = sqlite.prepare("SELECT * FROM assets").all();
    return rows.map(rowToAsset);
  },

  getAssetById(id) {
    const row = sqlite.prepare("SELECT * FROM assets WHERE id = ?").get(id);
    return rowToAsset(row);
  },

  createAsset(asset, operator = "Admin") {
    const insert = sqlite.prepare(insertAssetStmt);
    insert.run(...assetToParams(asset));
    backupToJson();
    try {
      dbService.logHistory({
        action: "THÊM MỚI",
        assetId: asset.id,
        serial: asset.serial,
        category: asset.category,
        operator,
        title: `Thêm mới thiết bị: ${asset.serial || asset.model || asset.id}`,
        details: [
          { field: "Người dùng", newVal: asset.assignedTo || "(trống)" },
          { field: "Bộ phận", newVal: asset.department || "(trống)" },
          { field: "Dòng máy", newVal: asset.model || "(trống)" },
          { field: "Sheet", newVal: asset.category || "LAPTOP" },
        ],
        newData: asset,
      });
    } catch (e) {
      console.warn("Log create history error:", e.message);
    }
    return dbService.getAssetById(asset.id);
  },

  updateAsset(id, data, operator = "Admin") {
    const existing = dbService.getAssetById(id);
    if (!existing) return null;
    const merged = { ...existing, ...data, id };
    const insert = sqlite.prepare(insertAssetStmt);
    insert.run(...assetToParams(merged));
    backupToJson();

    try {
      const diffs = detectAssetDiff(existing, merged);
      if (diffs.length > 0) {
        const isSwitchHS = diffs.some(
          (d) => d.key === "department" && (d.newVal.includes("Học sinh") || d.oldVal.includes("Học sinh"))
        );
        dbService.logHistory({
          action: isSwitchHS ? "CHUYỂN HS <-> USER" : "CẬP NHẬT THÔNG TIN",
          assetId: id,
          serial: merged.serial || existing.serial,
          category: merged.category || existing.category,
          operator,
          title: isSwitchHS
            ? `Chuyển bộ phận thiết bị ${merged.serial || id}`
            : `Cập nhật thông tin ${merged.serial || merged.model || id}`,
          details: diffs,
          oldData: existing,
          newData: merged,
        });
      }
    } catch (e) {
      console.warn("Log update history error:", e.message);
    }

    return dbService.getAssetById(id);
  },

  deleteAsset(id, operator = "Admin") {
    const existing = dbService.getAssetById(id);
    const info = sqlite.prepare("DELETE FROM assets WHERE id = ?").run(id);
    backupToJson();
    if (existing) {
      try {
        dbService.logHistory({
          action: "XÓA THIẾT BỊ",
          assetId: id,
          serial: existing.serial,
          category: existing.category,
          operator,
          title: `Xóa thiết bị: ${existing.serial || id} (${existing.assignedTo || ""})`,
          details: [
            { field: "Người dùng cũ", oldVal: existing.assignedTo || "" },
            { field: "Bộ phận", oldVal: existing.department || "" },
            { field: "Dòng máy", oldVal: existing.model || "" },
            { field: "Sheet", oldVal: existing.category || "" },
          ],
          oldData: existing,
        });
      } catch (e) {
        console.warn("Log delete history error:", e.message);
      }
    }
    return info.changes > 0;
  },

  // Đồng bộ toàn bộ assets (Sync All) với Transaction an toàn
  syncAllAssets(assets) {
    sqlite.exec("BEGIN TRANSACTION;");
    try {
      sqlite.exec("DELETE FROM assets;");
      const insert = sqlite.prepare(insertAssetStmt);
      for (const a of assets) {
        insert.run(...assetToParams(a));
      }
      sqlite.exec("COMMIT;");
      backupToJson();
      return true;
    } catch (e) {
      sqlite.exec("ROLLBACK;");
      throw e;
    }
  },

  // Quản lý Lịch sử chỉnh sửa
  getHistory(filters = {}) {
    let sql = "SELECT * FROM edit_history WHERE 1=1";
    const params = [];

    if (filters.assetId) {
      sql += " AND asset_id = ?";
      params.push(filters.assetId);
    }
    if (filters.serial) {
      sql += " AND (serial LIKE ? OR title LIKE ?)";
      params.push(`%${filters.serial}%`, `%${filters.serial}%`);
    }
    if (filters.category && filters.category !== "Tất cả") {
      sql += " AND category = ?";
      params.push(filters.category);
    }
    if (filters.action && filters.action !== "Tất cả") {
      sql += " AND action = ?";
      params.push(filters.action);
    }
    if (filters.search) {
      sql += " AND (title LIKE ? OR details LIKE ? OR serial LIKE ? OR operator LIKE ? OR category LIKE ?)";
      const s = `%${filters.search}%`;
      params.push(s, s, s, s, s);
    }

    sql += " ORDER BY id DESC LIMIT ? OFFSET ?";
    params.push(Number(filters.limit) || 500, Number(filters.offset) || 0);

    const rows = sqlite.prepare(sql).all(...params);
    return rows.map((r) => {
      let parsedDetails = null;
      try {
        parsedDetails = r.details ? JSON.parse(r.details) : null;
      } catch (e) {
        parsedDetails = r.details;
      }

      let parsedOld = null;
      try {
        parsedOld = r.old_data ? JSON.parse(r.old_data) : null;
      } catch (e) {
        parsedOld = r.old_data;
      }

      let parsedNew = null;
      try {
        parsedNew = r.new_data ? JSON.parse(r.new_data) : null;
      } catch (e) {
        parsedNew = r.new_data;
      }

      return {
        id: r.id,
        timestamp: r.timestamp,
        action: r.action,
        assetId: r.asset_id,
        serial: r.serial,
        category: r.category,
        operator: r.operator,
        title: r.title,
        details: parsedDetails,
        oldData: parsedOld,
        newData: parsedNew,
        createdAt: r.created_at,
      };
    });
  },

  logHistory(entry) {
    const stmt = sqlite.prepare(`
      INSERT INTO edit_history (
        timestamp, action, asset_id, serial, category, operator, title, details, old_data, new_data
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?);
    `);

    const timestamp = entry.timestamp || new Date().toLocaleString("vi-VN");
    const detailsStr = typeof entry.details === "object" ? JSON.stringify(entry.details) : (entry.details || "");
    const oldStr = typeof entry.oldData === "object" ? JSON.stringify(entry.oldData) : (entry.oldData || "");
    const newStr = typeof entry.newData === "object" ? JSON.stringify(entry.newData) : (entry.newData || "");

    const result = stmt.run(
      timestamp,
      entry.action || "CẬP NHẬT",
      entry.assetId || "",
      entry.serial || "",
      entry.category || "",
      entry.operator || "Admin",
      entry.title || "Chỉnh sửa thiết bị",
      detailsStr,
      oldStr,
      newStr
    );
    return { ...entry, id: Number(result.lastInsertRowid), timestamp };
  },

  clearHistory() {
    sqlite.exec("DELETE FROM edit_history;");
    return true;
  },

  getRepairs() {
    const rows = sqlite.prepare("SELECT * FROM repairs").all();
    return rows.map((r) => ({
      id: r.id,
      sheet: r.sheet,
      serial: r.serial,
      model: r.model,
      user: r.user,
      dateSent: r.date_sent,
      dateReturned: r.date_returned,
      issue: r.issue,
      handedOver: r.handed_over,
    }));
  },

  createRepair(r) {
    sqlite.prepare(insertRepairStmt).run(
      r.id,
      r.sheet || "Thông tin laptop đi sửa 2025",
      r.serial || "",
      r.model || "",
      r.user || "",
      r.dateSent || r.date_sent || "",
      r.dateReturned || r.date_returned || "",
      r.issue || "",
      r.handedOver || r.handed_over || ""
    );
    backupToJson();
    return r;
  },

  updateRepair(id, r) {
    sqlite.prepare(insertRepairStmt).run(
      id,
      r.sheet || "Thông tin laptop đi sửa 2025",
      r.serial || "",
      r.model || "",
      r.user || "",
      r.dateSent || r.date_sent || "",
      r.dateReturned || r.date_returned || "",
      r.issue || "",
      r.handedOver || r.handed_over || ""
    );
    backupToJson();
    return { ...r, id };
  },

  deleteRepair(id) {
    const info = sqlite.prepare("DELETE FROM repairs WHERE id = ?").run(id);
    backupToJson();
    return info.changes > 0;
  },

  getStats() {
    const totalAssets = sqlite.prepare("SELECT COUNT(*) as count FROM assets").get().count;
    const totalRepairs = sqlite.prepare("SELECT COUNT(*) as count FROM repairs").get().count;
    const totalHistory = sqlite.prepare("SELECT COUNT(*) as count FROM edit_history").get().count;
    const totalUsers = sqlite.prepare("SELECT COUNT(*) as count FROM users").get().count;
    const byCategory = sqlite.prepare("SELECT category, COUNT(*) as count FROM assets GROUP BY category").all();
    return {
      database: "SQLite (asset_manager.db)",
      databaseFile: DB_FILE,
      totalAssets,
      totalRepairs,
      totalHistory,
      totalUsers,
      categories: byCategory,
    };
  },

  // Quản lý tài khoản người dùng
  getUsers() {
    const rows = sqlite.prepare("SELECT id, username, full_name, role, color, created_at FROM users ORDER BY created_at ASC").all();
    return rows.map((r) => ({
      id: r.id,
      username: r.username,
      fullName: r.full_name,
      role: r.role,
      color: r.color || "#2563EB",
      createdAt: r.created_at,
    }));
  },

  createUser(user) {
    const stmt = sqlite.prepare(`
      INSERT INTO users (id, username, password, full_name, role, color)
      VALUES (?, ?, ?, ?, ?, ?)
    `);
    const id = user.id || "usr_" + Date.now().toString(36);
    stmt.run(
      id,
      user.username.trim().toLowerCase(),
      user.password || "123",
      user.fullName || user.username,
      user.role || "helpdesk",
      user.color || "#2563EB"
    );
    return {
      id,
      username: user.username.trim().toLowerCase(),
      fullName: user.fullName || user.username,
      role: user.role || "helpdesk",
      color: user.color || "#2563EB",
    };
  },

  updateUser(id, data) {
    const existing = sqlite.prepare("SELECT * FROM users WHERE id = ?").get(id);
    if (!existing) return null;

    const username = data.username ? data.username.trim().toLowerCase() : existing.username;
    const password = data.password && data.password.trim() ? data.password.trim() : existing.password;
    const fullName = data.fullName !== undefined ? data.fullName : existing.full_name;
    const role = data.role !== undefined ? data.role : existing.role;
    const color = data.color !== undefined ? data.color : existing.color;

    sqlite.prepare(`
      UPDATE users
      SET username = ?, password = ?, full_name = ?, role = ?, color = ?
      WHERE id = ?
    `).run(username, password, fullName, role, color, id);

    return {
      id,
      username,
      fullName,
      role,
      color,
    };
  },

  deleteUser(id) {
    const info = sqlite.prepare("DELETE FROM users WHERE id = ?").run(id);
    return info.changes > 0;
  },

  authenticate(username, password) {
    if (!username) return null;
    const u = username.trim().toLowerCase();
    const row = sqlite.prepare("SELECT * FROM users WHERE username = ?").get(u);
    if (!row) return null;
    if (row.password !== password) return null;
    return {
      id: row.id,
      username: row.username,
      fullName: row.full_name,
      role: row.role,
      color: row.color || "#2563EB",
    };
  },
};
