import express from "express";
import cors from "cors";
import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { initDatabase, dbService, seedFromFiles } from "./db.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const distPath = path.resolve(__dirname, "../dist");

const PORT = process.env.PORT || 4000;

function cleanStr(val) {
  if (val === null || val === undefined) return "";
  return String(val)
    .replace(/\u00a0/g, " ")
    .replace(/\u200b/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .normalize("NFC");
}

function sanitizeRecord(obj) {
  const out = {};
  for (const [k, v] of Object.entries(obj || {})) {
    out[k] = typeof v === "string" ? cleanStr(v) : v;
  }
  return out;
}

function uid(prefix) {
  return prefix + "_" + crypto.randomBytes(6).toString("hex");
}

// Khởi tạo Database SQLite
initDatabase();

const app = express();
app.use(cors());
app.use(express.json({ limit: "50mb" }));

// Health check & Database Status
app.get("/api/health", (req, res) => {
  const stats = dbService.getStats();
  res.json({
    ok: true,
    engine: "SQLite 3",
    file: stats.databaseFile,
    assets: stats.totalAssets,
    repairs: stats.totalRepairs,
  });
});

// Thống kê SQL chi tiết
app.get("/api/database/stats", (req, res) => {
  res.json(dbService.getStats());
});

// Khôi phục dữ liệu gốc từ seed vào SQLite
app.post("/api/reset-seed", async (req, res) => {
  seedFromFiles();
  res.json({ ok: true, stats: dbService.getStats() });
});

// ----- Đồng bộ toàn bộ tài sản (Sync All) qua SQLite Transaction -----
app.post("/api/assets/sync", (req, res) => {
  const { assets } = req.body;
  if (!Array.isArray(assets)) {
    return res.status(400).json({ error: "Dữ liệu assets không hợp lệ" });
  }
  try {
    const sanitized = assets.map(sanitizeRecord);
    dbService.syncAllAssets(sanitized);
    res.json({ ok: true, count: sanitized.length });
  } catch (err) {
    console.error("Lỗi sync SQLite:", err);
    res.status(500).json({ error: err.message });
  }
});

// ----- Assets (SQLite) -----
app.get("/api/assets", (req, res) => {
  const { category } = req.query;
  const data = dbService.getAssets(category);
  res.json(data);
});

app.post("/api/assets", (req, res) => {
  const asset = { ...sanitizeRecord(req.body), id: req.body.id || uid("a") };
  const created = dbService.createAsset(asset);
  res.status(201).json(created);
});

app.post("/api/assets/bulk", (req, res) => {
  const body = req.body;
  const items = Array.isArray(body) ? body : Array.isArray(body.assets) ? body.assets : [];
  const mode = body && body.mode ? body.mode : "append";

  const sanitized = items.map((a) => ({ ...sanitizeRecord(a), id: a.id || uid("a") }));

  if (mode === "replace_all") {
    dbService.syncAllAssets(sanitized);
    if (Array.isArray(body.repairs)) {
      body.repairs.forEach((r) => dbService.createRepair({ ...sanitizeRecord(r), id: r.id || uid("r") }));
    }
  } else {
    sanitized.forEach((a) => dbService.createAsset(a));
  }

  const all = dbService.getAssets();
  res.status(201).json({ assets: all, added: sanitized.length });
});

app.put("/api/assets/:id", (req, res) => {
  const updated = dbService.updateAsset(req.params.id, sanitizeRecord(req.body));
  if (!updated) return res.status(404).json({ error: "Không tìm thấy thiết bị" });
  res.json(updated);
});

app.delete("/api/assets/:id", (req, res) => {
  const ok = dbService.deleteAsset(req.params.id);
  if (!ok) return res.status(404).json({ error: "Không tìm thấy thiết bị" });
  res.status(204).end();
});

// ----- Repairs (SQLite) -----
app.get("/api/repairs", (req, res) => {
  res.json(dbService.getRepairs());
});

app.post("/api/repairs", (req, res) => {
  const repair = { ...sanitizeRecord(req.body), id: req.body.id || uid("r") };
  const created = dbService.createRepair(repair);
  res.status(201).json(created);
});

app.put("/api/repairs/:id", (req, res) => {
  const updated = dbService.updateRepair(req.params.id, sanitizeRecord(req.body));
  res.json(updated);
});

app.delete("/api/repairs/:id", (req, res) => {
  const ok = dbService.deleteRepair(req.params.id);
  if (!ok) return res.status(404).json({ error: "Không tìm thấy phiếu sửa chữa" });
  res.status(204).end();
});

// ----- Lịch sử chỉnh sửa (Edit History / Audit Log) -----
app.get("/api/history", (req, res) => {
  try {
    const list = dbService.getHistory(req.query);
    res.json(list);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/history", (req, res) => {
  try {
    const entry = dbService.logHistory(req.body);
    res.status(201).json(entry);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.delete("/api/history", (req, res) => {
  try {
    dbService.clearHistory();
    res.json({ ok: true });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// In-memory Presence tracking for real-time Excel-like cursor sync
const activePresences = new Map();

// Dọn dẹp con trỏ quá 20s không hoạt động
setInterval(() => {
  const now = Date.now();
  for (const [key, p] of activePresences.entries()) {
    if (now - p.lastSeen > 20000) {
      activePresences.delete(key);
    }
  }
}, 3000);

// ----- Hiện diện con trỏ như Excel (Presence / Active Cursor) -----
app.post("/api/presence", (req, res) => {
  const { userId, userName, userColor, sheet, rowId, colKey } = req.body;
  if (userId) {
    activePresences.set(userId, {
      userId,
      userName: userName || "Người dùng",
      userColor: userColor || "#2563EB",
      sheet: sheet || "LAPTOP",
      rowId: rowId || null,
      colKey: colKey || null,
      lastSeen: Date.now(),
    });
  }
  const sheetFilter = req.query.sheet || sheet;
  const list = Array.from(activePresences.values()).filter((p) => !sheetFilter || p.sheet === sheetFilter);
  res.json(list);
});

app.get("/api/presence", (req, res) => {
  const { sheet } = req.query;
  const list = Array.from(activePresences.values()).filter((p) => !sheet || p.sheet === sheet);
  res.json(list);
});

// ----- Quản lý tài khoản (Users) & Đăng nhập (Auth) -----
app.get("/api/users", (req, res) => {
  try {
    const list = dbService.getUsers();
    res.json(list);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/users", (req, res) => {
  try {
    const { username, password, fullName, role, color } = req.body;
    if (!username) return res.status(400).json({ error: "Vui lòng nhập tên đăng nhập" });
    const user = dbService.createUser({ username, password, fullName, role, color });
    res.status(201).json(user);
  } catch (err) {
    if (err.message.includes("UNIQUE")) {
      return res.status(400).json({ error: "Tên đăng nhập này đã tồn tại" });
    }
    res.status(500).json({ error: err.message });
  }
});

app.put("/api/users/:id", (req, res) => {
  try {
    const updated = dbService.updateUser(req.params.id, req.body);
    if (!updated) return res.status(404).json({ error: "Không tìm thấy tài khoản" });
    res.json(updated);
  } catch (err) {
    if (err.message.includes("UNIQUE")) {
      return res.status(400).json({ error: "Tên đăng nhập này đã có người sử dụng" });
    }
    res.status(500).json({ error: err.message });
  }
});

app.delete("/api/users/:id", (req, res) => {
  try {
    const ok = dbService.deleteUser(req.params.id);
    if (!ok) return res.status(404).json({ error: "Không tìm thấy tài khoản" });
    res.json({ ok: true });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/login", (req, res) => {
  const { username, password } = req.body;
  const user = dbService.authenticate(username, password);
  if (!user) {
    return res.status(401).json({ error: "Tên đăng nhập hoặc mật khẩu không chính xác" });
  }
  res.json({ ok: true, user });
});

// Phục vụ frontend tĩnh nếu có thư mục dist (chạy trong Docker hoặc production)
if (fs.existsSync(distPath)) {
  app.use(express.static(distPath, {
    setHeaders: (res, filePath) => {
      if (filePath.endsWith("index.html")) {
        res.setHeader("Cache-Control", "no-store, no-cache, must-revalidate, proxy-revalidate");
      }
    }
  }));

  app.get("/api/version", (req, res) => {
    let mtime = Date.now();
    const indexPath = path.join(distPath, "index.html");
    if (fs.existsSync(indexPath)) {
      try {
        mtime = fs.statSync(indexPath).mtimeMs;
      } catch (e) {}
    }
    res.json({ v: mtime });
  });

  app.get("*", (req, res, next) => {
    if (req.path.startsWith("/api")) return next();
    res.setHeader("Cache-Control", "no-store, no-cache, must-revalidate, proxy-revalidate");
    res.sendFile(path.join(distPath, "index.html"), (err) => {
      if (err) next();
    });
  });
}

app.listen(PORT, () => {
  console.log(`Asset Manager API với SQLite đang chạy tại: http://localhost:${PORT}`);
  console.log(`Database file: ${dbService.getStats().databaseFile}`);
});
