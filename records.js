/**
 * 仓管智能体 - 借还记录页面逻辑
 * 从 API 获取活动记录，支持按类型、设备、日期筛选。
 */

let allRecords = [];
let allDevices = [];

const filters = {
  type: "全部",   // "全部" | "借用" | "归还"
  device: "",     // 设备名称，空字符串表示全部
  dateFrom: "",   // YYYY-MM-DD
  dateTo: "",     // YYYY-MM-DD
};

// ── DOM 元素 ─────────────────────────────────────────────────────────

const recordsBody = document.querySelector("#recordsBody");
const recordCount = document.querySelector("#recordCount");
const deviceFilter = document.querySelector("#deviceFilter");
const dateFrom = document.querySelector("#dateFrom");
const dateTo = document.querySelector("#dateTo");

// ── 数据获取 ─────────────────────────────────────────────────────────

async function fetchData() {
  const [actRes, devRes] = await Promise.all([
    fetch("/api/activities"),
    fetch("/api/devices"),
  ]);
  const actData = await actRes.json();
  const devData = await devRes.json();
  allRecords = actData.activities || [];
  allDevices = devData.devices || [];
  populateDeviceFilter();
  renderRecords();
}

function populateDeviceFilter() {
  const current = deviceFilter.value;
  deviceFilter.replaceChildren();

  const allOption = document.createElement("option");
  allOption.value = "";
  allOption.textContent = "全部设备";
  deviceFilter.append(allOption);

  // 按名称去重排序
  const names = [...new Set(allDevices.map((d) => d.name))].sort();
  names.forEach((name) => {
    const opt = document.createElement("option");
    opt.value = name;
    opt.textContent = name;
    deviceFilter.append(opt);
  });

  deviceFilter.value = current;
}

// ── 筛选 ─────────────────────────────────────────────────────────────

function getFilteredRecords() {
  return allRecords.filter((r) => {
    // 类型筛选
    if (filters.type !== "全部" && r.action !== filters.type) return false;

    // 设备筛选
    if (filters.device && r.deviceName !== filters.device) return false;

    // 日期筛选
    if (filters.dateFrom || filters.dateTo) {
      const recordDate = r.time ? r.time.substring(0, 10) : "";
      if (filters.dateFrom && recordDate < filters.dateFrom) return false;
      if (filters.dateTo && recordDate > filters.dateTo) return false;
    }

    return true;
  });
}

// ── 渲染 ─────────────────────────────────────────────────────────────

function renderRecords() {
  const filtered = getFilteredRecords();
  recordsBody.replaceChildren();

  recordCount.textContent = `共 ${filtered.length} 条记录（总计 ${allRecords.length} 条）`;

  if (filtered.length === 0) {
    const tr = document.createElement("tr");
    const td = document.createElement("td");
    td.colSpan = 6;
    td.className = "empty-cell";
    td.textContent = allRecords.length === 0 ? "暂无借还记录" : "没有匹配的记录，请调整筛选条件";
    tr.append(td);
    recordsBody.append(tr);
    return;
  }

  const fragment = document.createDocumentFragment();

  filtered.forEach((r) => {
    const tr = document.createElement("tr");

    // 时间
    const tdTime = document.createElement("td");
    tdTime.textContent = formatDateTime(r.time);
    tdTime.style.whiteSpace = "nowrap";
    tr.append(tdTime);

    // 类型
    const tdAction = document.createElement("td");
    const badge = document.createElement("span");
    const badgeClass = { "借用": "borrow", "归还": "return", "拒绝": "reject" };
    badge.className = `action-badge ${badgeClass[r.action] || "borrow"}`;
    badge.textContent = r.action;
    tdAction.append(badge);
    tr.append(tdAction);

    // 设备名称
    const tdDevice = document.createElement("td");
    tdDevice.textContent = r.deviceName || "-";
    tdDevice.style.fontWeight = "600";
    tr.append(tdDevice);

    // 操作人
    const tdPerson = document.createElement("td");
    tdPerson.textContent = r.person || "-";
    tr.append(tdPerson);

    // 详情
    const tdDetail = document.createElement("td");
    tdDetail.className = "detail-text";
    tdDetail.textContent = r.detail || "-";
    tr.append(tdDetail);

    // 照片
    const tdPhoto = document.createElement("td");
    if (r.photo) {
      const link = document.createElement("a");
      link.href = `/uploads/${r.photo}`;
      link.target = "_blank";
      link.className = "photo-link";
      link.textContent = "查看";
      tdPhoto.append(link);
    } else {
      tdPhoto.textContent = "-";
    }
    tr.append(tdPhoto);

    fragment.append(tr);
  });

  recordsBody.append(fragment);
}

// ── 工具函数 ─────────────────────────────────────────────────────────

function formatDateTime(value) {
  if (!value) return "-";
  try {
    const d = new Date(value);
    const pad = (n) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  } catch {
    return value;
  }
}

// ── 导出 CSV ─────────────────────────────────────────────────────────

function exportCsv() {
  const filtered = getFilteredRecords();
  if (filtered.length === 0) return;

  const BOM = "\uFEFF";
  const header = "时间,类型,设备名称,操作人,详情,照片\n";
  const rows = filtered.map((r) => {
    const fields = [
      formatDateTime(r.time),
      r.action,
      r.deviceName || "",
      r.person || "",
      (r.detail || "").replace(/"/g, '""'),
      r.photo || "",
    ];
    return fields.map((f) => `"${f}"`).join(",");
  });

  const csv = BOM + header + rows.join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob);

  const a = document.createElement("a");
  a.href = url;
  a.download = `借还记录_${new Date().toISOString().substring(0, 10)}.csv`;
  document.body.append(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

// ── 事件绑定 ─────────────────────────────────────────────────────────

// 类型标签切换
document.querySelectorAll(".type-tab").forEach((tab) => {
  tab.addEventListener("click", () => {
    document.querySelectorAll(".type-tab").forEach((t) => t.classList.remove("is-active"));
    tab.classList.add("is-active");
    filters.type = tab.dataset.type;
    renderRecords();
  });
});

// 设备筛选
deviceFilter.addEventListener("change", () => {
  filters.device = deviceFilter.value;
  renderRecords();
});

// 日期筛选
dateFrom.addEventListener("change", () => {
  filters.dateFrom = dateFrom.value;
  renderRecords();
});

dateTo.addEventListener("change", () => {
  filters.dateTo = dateTo.value;
  renderRecords();
});

// 清除筛选
document.querySelector("#resetFilter").addEventListener("click", () => {
  filters.type = "全部";
  filters.device = "";
  filters.dateFrom = "";
  filters.dateTo = "";

  document.querySelectorAll(".type-tab").forEach((t) => t.classList.remove("is-active"));
  document.querySelector('.type-tab[data-type="全部"]').classList.add("is-active");
  deviceFilter.value = "";
  dateFrom.value = "";
  dateTo.value = "";

  renderRecords();
});

// 导出
document.querySelector("#exportCsv").addEventListener("click", exportCsv);

// ── 初始化 ───────────────────────────────────────────────────────────

fetchData().catch((err) => {
  recordsBody.innerHTML =
    '<tr><td colspan="6" class="empty-cell">加载失败，请确保后端服务已启动</td></tr>';
  console.error(err);
});
