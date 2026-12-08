// Cấu hình địa chỉ backend API (sử dụng đường dẫn tương đối /api để mọi máy trên mạng LAN/Cloudflare đều gọi đúng backend)
const API_URL = import.meta.env.VITE_API_URL || "/api";

async function request(path, options = {}) {
  const res = await fetch(API_URL + path, {
    headers: { "Content-Type": "application/json" },
    ...options,
  });
  if (!res.ok) {
    let msg = res.statusText;
    try {
      const body = await res.json();
      msg = body.error || msg;
    } catch (e) {
      /* ignore */
    }
    throw new Error(msg);
  }
  if (res.status === 204) return null;
  return res.json();
}

export const api = {
  checkHealth: () => request("/health"),
  getAssets: () => request("/assets"),
  syncAssets: (assets) => request("/assets/sync", { method: "POST", body: JSON.stringify({ assets }) }),
  createAsset: (asset) => request("/assets", { method: "POST", body: JSON.stringify(asset) }),
  bulkCreateAssets: (payload) => request("/assets/bulk", { method: "POST", body: JSON.stringify(payload) }),
  updateAsset: (asset) => request(`/assets/${asset.id}`, { method: "PUT", body: JSON.stringify(asset) }),
  deleteAsset: (id) => request(`/assets/${id}`, { method: "DELETE" }),
  resetSeed: () => request("/reset-seed", { method: "POST" }),

  getRepairs: () => request("/repairs"),
  createRepair: (repair) => request("/repairs", { method: "POST", body: JSON.stringify(repair) }),
  updateRepair: (repair) => request(`/repairs/${repair.id}`, { method: "PUT", body: JSON.stringify(repair) }),
  deleteRepair: (id) => request(`/repairs/${id}`, { method: "DELETE" }),

  // Lịch sử chỉnh sửa (Edit History / Audit Log)
  getHistory: (params = {}) => {
    const q = new URLSearchParams();
    Object.entries(params).forEach(([k, v]) => {
      if (v !== undefined && v !== null && v !== "") q.set(k, String(v));
    });
    const qs = q.toString();
    return request(qs ? `/history?${qs}` : "/history");
  },
  addHistory: (entry) => request("/history", { method: "POST", body: JSON.stringify(entry) }),
  clearHistory: () => request("/history", { method: "DELETE" }),

  // Quản lý người dùng & Đăng nhập
  getUsers: () => request("/users"),
  createUser: (user) => request("/users", { method: "POST", body: JSON.stringify(user) }),
  updateUser: (user) => request(`/users/${user.id}`, { method: "PUT", body: JSON.stringify(user) }),
  deleteUser: (id) => request(`/users/${id}`, { method: "DELETE" }),
  login: (creds) => request("/login", { method: "POST", body: JSON.stringify(creds) }),

  // Hiện diện con trỏ nhiều người dùng như Excel (Presence)
  sendPresence: (presence) => request("/presence", { method: "POST", body: JSON.stringify(presence) }),
  getPresence: (sheet) => request(sheet ? `/presence?sheet=${encodeURIComponent(sheet)}` : "/presence"),
};
