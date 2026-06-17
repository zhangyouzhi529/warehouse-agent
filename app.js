/**
 * 仓管智能体 - 前端逻辑
 * 通过 Flask API 与后端交互，Excel 作为数据源。
 */

const state = {
  devices: [],
  activities: [],
  requests: [],
  category: "全部",
  status: "全部",
  search: "",
  approvalTab: "pending",  // "pending" | "history"
};

// 设备选定状态（点击卡片按钮切换）
let selectedIds = [];
// 借用表单多选
let borrowSelectedIds = [];
// 归还表单多选
let returnSelectedIds = [];

function clearSelection() {
  selectedIds = [];
  renderDevices();
}

const elements = {
  deviceGrid: document.querySelector("#deviceGrid"),
  totalCount: document.querySelector("#totalCount"),
  availableCount: document.querySelector("#availableCount"),
  borrowedCount: document.querySelector("#borrowedCount"),
  maintenanceCount: document.querySelector("#maintenanceCount"),
  filterNote: document.querySelector("#filterNote"),
  searchInput: document.querySelector("#searchInput"),
  statusRing: document.querySelector("#statusRing"),
  borrowModal: document.querySelector("#borrowModal"),
  returnModal: document.querySelector("#returnModal"),
  borrowForm: document.querySelector("#borrowForm"),
  returnForm: document.querySelector("#returnForm"),
  activityList: document.querySelector("#activityList"),
  toast: document.querySelector("#toast"),
  approvalModal: document.querySelector("#approvalModal"),
  approvalBody: document.querySelector("#approvalBody"),
  approvalBadge: document.querySelector("#approvalBadge"),
  pendingTabCount: document.querySelector("#pendingTabCount"),
  maintenanceModal: document.querySelector("#maintenanceModal"),
  maintenanceForm: document.querySelector("#maintenanceForm"),
  maintenanceDevicesDisplay: document.querySelector("#maintenanceDevicesDisplay"),
  returnDeviceSelect: document.querySelector("#returnDeviceSelect"),
  returnDeviceDisplay: document.querySelector("#returnDeviceDisplay"),
  returnDeviceDropdown: document.querySelector("#returnDeviceDropdown"),
  borrowDeviceSelect: document.querySelector("#borrowDeviceSelect"),
  borrowDeviceDisplay: document.querySelector("#borrowDeviceDisplay"),
  borrowDeviceDropdown: document.querySelector("#borrowDeviceDropdown"),
  addDeviceModal: document.querySelector("#addDeviceModal"),
  addDeviceForm: document.querySelector("#addDeviceForm"),
};

// ── 通用多选组件 ──────────────────────────────────────────────────────

/**
 * 创建一个多选下拉管理器
 * @param {Object} opts - { container, display, dropdown, getIds, setIds }
 */
function createMultiSelect(opts) {
  const { container, display, dropdown, getIds, setIds, getDeviceList } = opts;

  function toggle(deviceId) {
    const ids = [...getIds()];
    const idx = ids.indexOf(deviceId);
    if (idx >= 0) ids.splice(idx, 1);
    else ids.push(deviceId);
    setIds(ids);
    renderDisplay();
    updateCheckboxes();
  }

  function renderDisplay() {
    display.innerHTML = "";
    const ids = getIds();
    if (ids.length === 0) {
      const ph = document.createElement("span");
      ph.className = "multi-select-placeholder";
      ph.textContent = "请选择设备";
      display.append(ph);
    } else {
      ids.forEach((id) => {
        const device = state.devices.find((d) => d.id === id);
        if (!device) return;
        const tag = document.createElement("span");
        tag.className = "multi-select-tag";
        tag.textContent = device.name;
        const removeBtn = document.createElement("button");
        removeBtn.type = "button";
        removeBtn.textContent = "×";
        removeBtn.addEventListener("click", (e) => {
          e.stopPropagation();
          toggle(id);
        });
        tag.append(removeBtn);
        display.append(tag);
      });
    }
    const arrow = document.createElement("span");
    arrow.className = "multi-select-arrow";
    arrow.textContent = "▾";
    display.append(arrow);
  }

  function updateCheckboxes() {
    const ids = getIds();
    dropdown.querySelectorAll(".multi-select-option").forEach((opt) => {
      const cb = opt.querySelector("input[type='checkbox']");
      if (cb) {
        cb.checked = ids.includes(cb.value);
        opt.classList.toggle("is-selected", cb.checked);
      }
    });
  }

  function populate(deviceList) {
    dropdown.replaceChildren();
    const ids = getIds();
    if (deviceList.length === 0) {
      const empty = document.createElement("div");
      empty.className = "multi-select-option";
      empty.textContent = "暂无可选设备";
      empty.style.color = "var(--muted)";
      dropdown.append(empty);
      return;
    }
    deviceList.forEach((device) => {
      const option = document.createElement("label");
      option.className = "multi-select-option";
      if (ids.includes(device.id)) option.classList.add("is-selected");
      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.value = device.id;
      cb.checked = ids.includes(device.id);
      cb.addEventListener("change", () => toggle(device.id));
      const label = document.createElement("span");
      label.textContent = device.name;
      option.append(cb, label);
      dropdown.append(option);
    });
  }

  display.addEventListener("click", () => container.classList.toggle("is-open"));
  document.addEventListener("click", (e) => {
    if (!container.contains(e.target)) container.classList.remove("is-open");
  });

  return { populate, renderDisplay, updateCheckboxes };
}

// 借用多选
const borrowMulti = createMultiSelect({
  container: elements.borrowDeviceSelect,
  display: elements.borrowDeviceDisplay,
  dropdown: elements.borrowDeviceDropdown,
  getIds: () => borrowSelectedIds,
  setIds: (ids) => { borrowSelectedIds = ids; },
});

// 归还多选
const returnMulti = createMultiSelect({
  container: elements.returnDeviceSelect,
  display: elements.returnDeviceDisplay,
  dropdown: elements.returnDeviceDropdown,
  getIds: () => returnSelectedIds,
  setIds: (ids) => { returnSelectedIds = ids; },
});

// ── API 请求 ─────────────────────────────────────────────────────────

async function apiGetDevices() {
  const res = await fetch("/api/devices");
  const data = await res.json();
  state.devices = data.devices;
}

async function apiGetActivities() {
  const res = await fetch("/api/activities");
  const data = await res.json();
  state.activities = data.activities;
}

async function apiBorrow(formData) {
  const res = await fetch("/api/borrow", {
    method: "POST",
    body: formData,
  });
  return res.json();
}

async function apiReturn(formData) {
  const res = await fetch("/api/return", {
    method: "POST",
    body: formData,
  });
  return res.json();
}

async function apiReset() {
  const res = await fetch("/api/reset", { method: "POST" });
  return res.json();
}

async function apiGetRequests() {
  const res = await fetch("/api/requests");
  const data = await res.json();
  state.requests = data.requests;
}

async function apiApprove(requestId) {
  const res = await fetch(`/api/approve/${requestId}`, { method: "POST" });
  return res.json();
}

async function apiReject(requestId, reason) {
  const res = await fetch(`/api/reject/${requestId}`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ reason }),
  });
  return res.json();
}

async function apiMaintenance(payload) {
  const res = await fetch("/api/maintenance", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  return res.json();
}

async function apiMaintenanceComplete(deviceId) {
  const res = await fetch(`/api/maintenance_complete/${deviceId}`, {
    method: "POST",
  });
  return res.json();
}

async function apiAddDevice(payload) {
  const res = await fetch("/api/devices/add", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  return res.json();
}

async function apiDeleteDevice(deviceId) {
  const res = await fetch(`/api/devices/${deviceId}`, {
    method: "DELETE",
  });
  return res.json();
}

async function apiGetCategories() {
  const res = await fetch("/api/categories");
  return res.json();
}

// ── 工具函数 ─────────────────────────────────────────────────────────

function getCounts() {
  return state.devices.reduce(
    (c, d) => {
      c.total += 1;
      if (d.status === "在库") c.available += 1;
      if (d.status === "借出") c.borrowed += 1;
      if (d.status === "维护") c.maintenance += 1;
      return c;
    },
    { total: 0, available: 0, borrowed: 0, maintenance: 0 },
  );
}

function getStatusClass(status) {
  if (status === "在库") return "available";
  if (status === "借出") return "borrowed";
  if (status === "维护") return "maintenance";
  return "";
}

function getVisibleDevices() {
  const keyword = state.search.trim().toLowerCase();
  return state.devices.filter((d) => {
    const inCategory = state.category === "全部" || d.category === state.category;
    const inStatus = state.status === "全部" || d.status === state.status;
    const inSearch =
      !keyword || `${d.name} ${d.category} ${d.status}`.toLowerCase().includes(keyword);
    return inCategory && inStatus && inSearch;
  });
}

function toLocalDatetimeValue(date) {
  const pad = (n) => String(n).padStart(2, "0");
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}T${pad(date.getHours())}:${pad(date.getMinutes())}`;
}

function formatTime(value) {
  try {
    return new Intl.DateTimeFormat("zh-CN", {
      month: "2-digit",
      day: "2-digit",
      hour: "2-digit",
      minute: "2-digit",
    }).format(new Date(value));
  } catch {
    return value;
  }
}

let toastTimer;
function showToast(message) {
  // 关闭所有弹窗，确保 toast 不被 dialog 遮挡
  if (elements.borrowModal.open) elements.borrowModal.close();
  if (elements.returnModal.open) elements.returnModal.close();
  if (elements.approvalModal.open) elements.approvalModal.close();
  if (elements.maintenanceModal && elements.maintenanceModal.open) elements.maintenanceModal.close();

  clearTimeout(toastTimer);
  elements.toast.innerHTML = "";
  // 支持 \n 换行显示
  const lines = message.split("\n");
  lines.forEach((line, i) => {
    elements.toast.append(document.createTextNode(line));
    if (i < lines.length - 1) {
      elements.toast.append(document.createElement("br"));
    }
  });
  elements.toast.classList.add("is-visible");
  toastTimer = setTimeout(() => {
    elements.toast.classList.remove("is-visible");
  }, 3600);
}

// ── 渲染 ─────────────────────────────────────────────────────────────

function renderSummary() {
  const counts = getCounts();
  elements.totalCount.textContent = counts.total;
  elements.availableCount.textContent = counts.available;
  elements.borrowedCount.textContent = counts.borrowed;
  elements.maintenanceCount.textContent = counts.maintenance;

  if (counts.total > 0) {
    const availableDeg = (counts.available / counts.total) * 360;
    const borrowedDeg = availableDeg + (counts.borrowed / counts.total) * 360;
    elements.statusRing.style.background = `conic-gradient(
      var(--green) 0deg ${availableDeg}deg,
      var(--amber) ${availableDeg}deg ${borrowedDeg}deg,
      var(--rose) ${borrowedDeg}deg 360deg
    )`;
  }
}

function renderDevices() {
  const visibleDevices = getVisibleDevices();
  elements.deviceGrid.replaceChildren();
  elements.filterNote.textContent =
    state.category === "全部" ? "全部分类" : `${state.category} · ${visibleDevices.length} 台`;

  if (visibleDevices.length === 0) {
    const empty = document.createElement("div");
    empty.className = "empty-state";
    empty.textContent = "没有匹配的设备，请调整搜索或筛选条件。";
    elements.deviceGrid.append(empty);
    return;
  }

  const fragment = document.createDocumentFragment();
  visibleDevices.forEach((device) => {
    const card = document.createElement("article");
    card.className = "device-card";
    if (selectedIds.includes(device.id)) card.classList.add("is-selected");

    // 删除按钮（悬停显示）
    const deleteBtn = document.createElement("button");
    deleteBtn.className = "card-delete-btn";
    deleteBtn.type = "button";
    deleteBtn.textContent = "\u2715";
    deleteBtn.title = `删除设备「${device.name}」`;
    deleteBtn.addEventListener("click", async (e) => {
      e.stopPropagation();
      const statusText = device.status === "在库" ? "在库" : device.status === "维护" ? "维修中" : device.status;
      if (device.status === "借出") {
        showToast("设备已借出，请先归还后再删除");
        return;
      }
      if (!confirm(`确定删除设备「${device.name}」？\n当前状态：${statusText}\n此操作不可撤销。`)) return;
      deleteBtn.disabled = true;
      try {
        const result = await apiDeleteDevice(device.id);
        if (result.error) {
          showToast(result.error);
          return;
        }
        showToast(result.message || `已删除设备「${device.name}」`);
        selectedIds = selectedIds.filter((id) => id !== device.id);
        await refreshData();
      } catch (err) {
        showToast("删除失败，请重试");
        console.error(err);
      } finally {
        deleteBtn.disabled = false;
      }
    });
    card.append(deleteBtn);

    const body = document.createElement("div");
    const title = document.createElement("h4");
    title.className = "device-title";
    title.textContent = device.name;
    const category = document.createElement("div");
    category.className = "device-category";
    category.textContent = device.category;
    body.append(title, category);

    // 预约标识（设备有预约时间段时显示）
    if (device.reservation) {
      const reservationBadge = document.createElement("div");
      reservationBadge.className = "reservation-badge";
      reservationBadge.title = "点击查看预约详情";
      reservationBadge.innerHTML = `<span class="reservation-icon">&#128197;</span> 预约中`;
      reservationBadge.addEventListener("click", (e) => {
        e.stopPropagation();
        const r = device.reservation;
        let timeText = "";
        if (r.borrowStartTime && r.borrowEndTime) {
          timeText = `${formatTime(r.borrowStartTime)} ~ ${formatTime(r.borrowEndTime)}`;
        } else if (r.borrowStartTime) {
          timeText = formatTime(r.borrowStartTime);
        } else {
          timeText = "未指定时段";
        }
        showToast(
          `借用人：${r.borrower || "-"}\n客户：${r.customer || "-"}\n借用时间：${timeText}\n用途：${r.purpose || "-"}`
        );
      });
      body.append(reservationBadge);
    }

    // 维修信息标识
    if (device.status === "维护" && device.maintenanceInfo) {
      const maintenanceBadge = document.createElement("div");
      maintenanceBadge.className = "maintenance-badge";
      maintenanceBadge.title = "点击查看维修详情";
      maintenanceBadge.textContent = "维修中";
      maintenanceBadge.addEventListener("click", (e) => {
        e.stopPropagation();
        const reason = device.maintenanceInfo.reason || "未知";
        const repairTime = device.maintenanceInfo.estimatedRepairTime
          ? formatTime(device.maintenanceInfo.estimatedRepairTime)
          : "待定";
        showToast(`维修原因：${reason} | 预计修复：${repairTime}`);
      });
      body.append(maintenanceBadge);
    }

    const meta = document.createElement("div");
    meta.className = "device-meta";
    const status = document.createElement("span");
    status.className = `status-pill ${getStatusClass(device.status)}`;
    status.textContent = device.status;

    // 主操作按钮（借/还 选定）
    const action = document.createElement("button");
    action.className = "card-action";
    action.type = "button";

    if (device.status === "在库" && !device.reservation) {
      action.textContent = "借";
      action.title = "选定此设备用于借用";
    } else if (device.status === "借出" || (device.status === "在库" && device.reservation)) {
      action.textContent = "还";
      action.title = "选定此设备用于归还";
    } else if (device.status === "维护") {
      action.textContent = "完";
      action.title = "标记维修完成";
      action.classList.add("maintenance-complete-btn");
    }

    // 主按钮点击事件
    action.addEventListener("click", async () => {
      if (device.status === "维护") {
        // 维护中的设备：直接标记维修完成
        if (!confirm(`确认「${device.name}」维修完成，恢复在库？`)) return;
        action.disabled = true;
        action.textContent = "…";
        try {
          const result = await apiMaintenanceComplete(device.id);
          if (result.error) {
            showToast(result.error);
            return;
          }
          showToast(result.message || `${device.name} 已恢复在库`);
          await refreshData();
        } catch (err) {
          showToast("操作失败，请重试");
          console.error(err);
        } finally {
          action.disabled = false;
          action.textContent = "完";
        }
      } else {
        // 其他设备：切换选定状态
        const idx = selectedIds.indexOf(device.id);
        if (idx >= 0) {
          selectedIds.splice(idx, 1);
        } else {
          selectedIds.push(device.id);
        }
        renderDevices();
      }
    });

    meta.append(status, action);

    // 非维修设备额外显示一个"维"按钮（用于选定维修）
    if (device.status !== "维护") {
      const maintBtn = document.createElement("button");
      maintBtn.className = "card-action card-action-small maintenance-select-btn";
      maintBtn.type = "button";
      maintBtn.textContent = "维";
      maintBtn.title = "选定此设备用于维修登记";
      maintBtn.addEventListener("click", (e) => {
        e.stopPropagation();
        const idx = selectedIds.indexOf(device.id);
        if (idx >= 0) {
          selectedIds.splice(idx, 1);
        } else {
          selectedIds.push(device.id);
        }
        renderDevices();
      });
      meta.append(maintBtn);
    }

    card.append(body, meta);
    fragment.append(card);
  });

  elements.deviceGrid.append(fragment);
}

function renderOptions() {
  const borrowableDevices = state.devices.filter((d) => d.status === "在库" && !d.reservation);
  const returnableDevices = state.devices.filter(
    (d) => d.status === "借出" || (d.status === "在库" && d.reservation)
  );
  borrowMulti.populate(borrowableDevices);
  returnMulti.populate(returnableDevices);
}

function populateSelect(select, deviceList) {
  select.replaceChildren();
  const placeholder = document.createElement("option");
  placeholder.value = "";
  placeholder.textContent = deviceList.length ? "请选择设备" : "暂无可选设备";
  placeholder.disabled = true;
  placeholder.selected = true;
  select.append(placeholder);

  deviceList.forEach((device) => {
    const option = document.createElement("option");
    option.value = device.id;
    option.textContent = device.name;
    select.append(option);
  });
}

function renderActivities() {
  elements.activityList.replaceChildren();

  if (state.activities.length === 0) {
    const empty = document.createElement("li");
    empty.textContent = "暂无借还记录。";
    elements.activityList.append(empty);
    return;
  }

  state.activities.slice(0, 8).forEach((activity) => {
    const item = document.createElement("li");
    const content = document.createElement("div");

    let text = "";
    if (activity.action === "借用") {
      text = `${activity.person} 借用了 ${activity.deviceName}`;
      if (activity.detail) text += `（${activity.detail}）`;
    } else if (activity.action === "归还") {
      text = `${activity.person} 归还了 ${activity.deviceName}`;
    } else if (activity.action === "拒绝") {
      text = `拒绝了 ${activity.person} 对 ${activity.deviceName} 的借用申请`;
      if (activity.detail) text += `（${activity.detail}）`;
    } else {
      text = `${activity.action}: ${activity.deviceName} - ${activity.person}`;
      if (activity.detail) text += ` ${activity.detail}`;
    }

    content.textContent = text;

    // 如果有归还照片，追加查看链接
    if (activity.photo) {
      const sep = document.createTextNode(" ");
      const photoLink = document.createElement("a");
      photoLink.href = `/uploads/${activity.photo}`;
      photoLink.target = "_blank";
      photoLink.textContent = "[查看照片]";
      photoLink.style.marginLeft = "4px";
      photoLink.style.fontSize = "12px";
      content.append(sep, photoLink);
    }

    const time = document.createElement("time");
    time.dateTime = activity.time;
    time.textContent = formatTime(activity.time);
    item.append(content, time);
    elements.activityList.append(item);
  });
}

function render() {
  renderSummary();
  renderDevices();
  renderOptions();
  renderActivities();
  updateApprovalBadge();
}

// ── 弹窗 ─────────────────────────────────────────────────────────────

function openBorrowModal() {
  // 过滤出可用于借用的选定设备
  borrowSelectedIds = selectedIds.filter((id) => {
    const d = state.devices.find((x) => x.id === id);
    return d && d.status === "在库" && !d.reservation;
  });
  renderOptions();
  elements.borrowForm.reset();
  borrowMulti.renderDisplay();
  elements.borrowForm.elements.borrowTime.value = toLocalDatetimeValue(new Date());
  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  elements.borrowForm.elements.borrowEndTime.value = toLocalDatetimeValue(tomorrow);
  elements.borrowModal.showModal();
}

function openReturnModal() {
  // 过滤出可用于归还的选定设备
  returnSelectedIds = selectedIds.filter((id) => {
    const d = state.devices.find((x) => x.id === id);
    return d && (d.status === "借出" || (d.status === "在库" && d.reservation));
  });
  renderOptions();
  elements.returnForm.reset();
  returnMulti.renderDisplay();
  elements.returnModal.showModal();
}

function openMaintenanceModal() {
  // 过滤出可用于维修的选定设备（在库且无预约）
  const validIds = selectedIds.filter((id) => {
    const d = state.devices.find((x) => x.id === id);
    return d && d.status === "在库" && !d.reservation;
  });
  if (validIds.length === 0) {
    showToast("请先在设备列表中选定可维修的设备");
    return;
  }
  // 显示选定设备
  const display = elements.maintenanceDevicesDisplay;
  display.innerHTML = "";
  validIds.forEach((id) => {
    const device = state.devices.find((d) => d.id === id);
    if (!device) return;
    const tag = document.createElement("span");
    tag.className = "multi-select-tag";
    tag.textContent = device.name;
    display.append(tag);
  });
  elements.maintenanceForm.reset();
  // Restore display after reset
  elements.maintenanceForm.elements.maintenanceReason.value = "";
  display.innerHTML = "";
  validIds.forEach((id) => {
    const device = state.devices.find((d) => d.id === id);
    if (!device) return;
    const tag = document.createElement("span");
    tag.className = "multi-select-tag";
    tag.textContent = device.name;
    display.append(tag);
  });
  // Store valid IDs for form submission
  elements.maintenanceForm.dataset.deviceIds = JSON.stringify(validIds);
  elements.maintenanceModal.showModal();
}

// ── 事件绑定 ─────────────────────────────────────────────────────────

// 侧栏分类导航
document.querySelectorAll(".nav-item").forEach((button) => {
  button.addEventListener("click", () => {
    document.querySelectorAll(".nav-item").forEach((item) => item.classList.remove("is-active"));
    button.classList.add("is-active");
    state.category = button.dataset.filter;
    renderDevices();
  });
});

// 状态筛选标签
document.querySelectorAll(".status-tab").forEach((button) => {
  button.addEventListener("click", () => {
    document.querySelectorAll(".status-tab").forEach((item) => item.classList.remove("is-active"));
    button.classList.add("is-active");
    state.status = button.dataset.status;
    renderDevices();
  });
});

// 搜索
elements.searchInput.addEventListener("input", (event) => {
  state.search = event.target.value;
  renderDevices();
});

// 打开借用/归还/维修弹窗（基于已选定的设备）
document.querySelector("#openBorrow").addEventListener("click", () => {
  const borrowableSelected = selectedIds.filter((id) => {
    const d = state.devices.find((x) => x.id === id);
    return d && d.status === "在库" && !d.reservation;
  });
  if (borrowableSelected.length === 0) {
    showToast("请先在设备列表中点击「借」选定要借用的设备");
    return;
  }
  openBorrowModal();
});

document.querySelector("#openReturn").addEventListener("click", () => {
  const returnableSelected = selectedIds.filter((id) => {
    const d = state.devices.find((x) => x.id === id);
    return d && (d.status === "借出" || (d.status === "在库" && d.reservation));
  });
  if (returnableSelected.length === 0) {
    showToast("请先在设备列表中点击「还」选定要归还的设备");
    return;
  }
  openReturnModal();
});

document.querySelector("#openMaintenance").addEventListener("click", () => {
  const maintenanceSelected = selectedIds.filter((id) => {
    const d = state.devices.find((x) => x.id === id);
    return d && d.status === "在库" && !d.reservation;
  });
  if (maintenanceSelected.length === 0) {
    showToast("请先在设备列表中点击「维」选定要维修的设备");
    return;
  }
  openMaintenanceModal();
});

// 关闭弹窗
document.querySelectorAll("[data-close]").forEach((button) => {
  button.addEventListener("click", () => {
    document.querySelector(`#${button.dataset.close}`).close();
  });
});

// 借用表单提交（支持多设备选择，提交申请等待审批，支持文件上传）
elements.borrowForm.addEventListener("submit", async (event) => {
  event.preventDefault();

  if (borrowSelectedIds.length === 0) {
    showToast("请至少选择一台设备");
    return;
  }

  const submitBtn = elements.borrowForm.querySelector('[type="submit"]');
  submitBtn.disabled = true;
  submitBtn.textContent = "提交中…";

  try {
    const fd = new FormData();
    fd.append("deviceIds", JSON.stringify(borrowSelectedIds));
    fd.append("borrower", elements.borrowForm.elements.borrower.value.trim());
    fd.append("phone", elements.borrowForm.elements.phone.value.trim());
    fd.append("customer", elements.borrowForm.elements.customer.value.trim());
    fd.append("borrowTime", elements.borrowForm.elements.borrowTime.value);
    fd.append("borrowEndTime", elements.borrowForm.elements.borrowEndTime.value);
    fd.append("purpose", elements.borrowForm.elements.purpose.value.trim());

    const attachmentFile = elements.borrowForm.elements.attachment.files[0];
    if (attachmentFile) {
      fd.append("attachment", attachmentFile);
    }

    const result = await apiBorrow(fd);

    if (result.error) {
      showToast(result.error);
      return;
    }

    elements.borrowModal.close();
    showToast(result.message || "借用申请已提交，等待管理员审批");
    borrowSelectedIds = [];
    clearSelection();
    await refreshData();
  } catch (err) {
    showToast("提交失败，请检查网络连接");
    console.error(err);
  } finally {
    submitBtn.disabled = false;
    submitBtn.textContent = "确认借用";
  }
});

// 归还表单提交（支持多设备整组归还）
elements.returnForm.addEventListener("submit", async (event) => {
  event.preventDefault();

  if (returnSelectedIds.length === 0) {
    showToast("请至少选择一台设备");
    return;
  }

  const returner = elements.returnForm.elements.returner.value.trim();
  if (!returner) {
    showToast("请填写归还人姓名");
    return;
  }

  const submitBtn = elements.returnForm.querySelector('[type="submit"]');
  submitBtn.disabled = true;
  submitBtn.textContent = "提交中…";

  try {
    // 逐个归还设备（后端会自动处理同组设备）
    let lastResult;
    for (const deviceId of returnSelectedIds) {
      const fd = new FormData();
      fd.append("deviceId", deviceId);
      fd.append("returner", returner);
      const photoFile = elements.returnForm.elements.returnPhoto.files[0];
      if (photoFile) fd.append("returnPhoto", photoFile);
      lastResult = await apiReturn(fd);
      if (lastResult.error) break;
    }

    if (lastResult.error) {
      showToast(lastResult.error);
      return;
    }

    elements.returnModal.close();
    showToast(lastResult.message || "设备已登记为在库");
    returnSelectedIds = [];
    clearSelection();
    await refreshData();
  } catch (err) {
    showToast("提交失败，请检查网络连接");
    console.error(err);
  } finally {
    submitBtn.disabled = false;
    submitBtn.textContent = "确认归还";
  }
});

// 重置状态
document.querySelector("#resetState").addEventListener("click", async () => {
  if (!confirm("确定要重置所有设备状态和活动记录吗？")) return;

  try {
    const result = await apiReset();
    if (result.success) {
      state.devices = result.devices;
      state.activities = [];
      state.requests = [];
      render();
      showToast("已恢复为 Excel 初始状态");
    }
  } catch (err) {
    showToast("重置失败，请检查网络连接");
    console.error(err);
  }
});

// ── 审批管理 ─────────────────────────────────────────────────────────

function getPendingCount() {
  // Count unique groups with pending status
  const pendingGroups = new Set();
  state.requests.forEach((r) => {
    if (r.status === "待审批") {
      pendingGroups.add(r.groupId || r.id);
    }
  });
  return pendingGroups.size;
}

function updateApprovalBadge() {
  const count = getPendingCount();
  elements.approvalBadge.textContent = count;
  if (count > 0) {
    elements.approvalBadge.classList.add("has-pending");
  } else {
    elements.approvalBadge.classList.remove("has-pending");
  }
  elements.pendingTabCount.textContent = count;
}

function renderApprovalPanel() {
  const body = elements.approvalBody;
  body.replaceChildren();

  const filteredRequests = state.requests.filter((r) => {
    if (state.approvalTab === "pending") return r.status === "待审批";
    return r.status === "已批准" || r.status === "已拒绝" || r.status === "已归还";
  });

  // Group requests by groupId
  const groupMap = {};
  filteredRequests.forEach((req) => {
    const gid = req.groupId || req.id;
    if (!groupMap[gid]) groupMap[gid] = [];
    groupMap[gid].push(req);
  });

  const groups = Object.values(groupMap);

  if (groups.length === 0) {
    const empty = document.createElement("div");
    empty.className = "empty-state";
    empty.textContent = state.approvalTab === "pending" ? "暂无待审批的借用申请" : "暂无已处理的申请";
    body.append(empty);
    return;
  }

  groups.forEach((groupReqs) => {
    const firstReq = groupReqs[0];
    const deviceNames = groupReqs.map((r) => r.deviceName).join("、");
    const card = document.createElement("div");
    card.className = "request-card";

    // 头部：设备名 + 状态标签
    const header = document.createElement("div");
    header.className = "request-header";
    const deviceName = document.createElement("h4");
    deviceName.className = "request-device";
    deviceName.textContent = deviceNames;
    const statusSpan = document.createElement("span");
    const statusMap = { "待审批": "pending", "已批准": "approved", "已拒绝": "rejected", "已归还": "approved" };
    statusSpan.className = `request-status ${statusMap[firstReq.status] || "pending"}`;
    statusSpan.textContent = firstReq.status;
    header.append(deviceName, statusSpan);
    card.append(header);

    // 设备列表（如果多于1台）
    if (groupReqs.length > 1) {
      const deviceList = document.createElement("div");
      deviceList.className = "request-device-list";
      deviceList.textContent = `设备：${deviceNames}（共 ${groupReqs.length} 台）`;
      card.append(deviceList);
    }

    // 详情
    const details = document.createElement("dl");
    details.className = "request-details";
    const fields = [
      ["申请人", firstReq.borrower],
      ["手机号", firstReq.phone],
      ["客户", firstReq.customer],
      ["借用时间", firstReq.borrowEndTime
        ? `${formatTime(firstReq.borrowTime)} ~ ${formatTime(firstReq.borrowEndTime)}`
        : (firstReq.borrowTime ? formatTime(firstReq.borrowTime) : "-")],
      ["提交时间", formatTime(firstReq.time)],
    ];
    fields.forEach(([label, value]) => {
      const dt = document.createElement("dt");
      dt.textContent = label;
      const dd = document.createElement("dd");
      dd.textContent = value || "-";
      details.append(dt, dd);
    });
    // 用途跨两列
    const purposeDt = document.createElement("dt");
    purposeDt.textContent = "用途";
    purposeDt.style.gridColumn = "1";
    const purposeDd = document.createElement("dd");
    purposeDd.textContent = firstReq.purpose || "-";
    purposeDd.style.gridColumn = "2";
    details.append(purposeDt, purposeDd);

    // 附件（如果有）
    if (firstReq.attachment) {
      const attachDt = document.createElement("dt");
      attachDt.textContent = "附件";
      attachDt.style.gridColumn = "1";
      const attachDd = document.createElement("dd");
      attachDd.style.gridColumn = "2";
      const attachLink = document.createElement("a");
      attachLink.href = `/uploads/${firstReq.attachment}`;
      attachLink.target = "_blank";
      attachLink.textContent = "查看文件";
      attachLink.style.color = "var(--blue)";
      attachDd.append(attachLink);
      details.append(attachDt, attachDd);
    }

    card.append(details);

    // 操作按钮（仅待审批状态显示）
    if (firstReq.status === "待审批") {
      const actions = document.createElement("div");
      actions.className = "request-actions";

      const rejectBtn = document.createElement("button");
      rejectBtn.className = "reject-btn";
      rejectBtn.textContent = "拒绝";
      rejectBtn.addEventListener("click", async () => {
        const reason = prompt("请输入拒绝原因（可选）：");
        if (reason === null) return;
        rejectBtn.disabled = true;
        rejectBtn.textContent = "处理中…";
        try {
          const result = await apiReject(firstReq.id, reason);
          if (result.error) {
            showToast(result.error);
            return;
          }
          showToast(result.message || `已拒绝 ${firstReq.borrower} 的借用申请`);
          await refreshData();
        } catch (err) {
          showToast("操作失败，请重试");
          console.error(err);
        } finally {
          rejectBtn.disabled = false;
          rejectBtn.textContent = "拒绝";
        }
      });

      const approveBtn = document.createElement("button");
      approveBtn.className = "approve-btn";
      const deviceCountText = groupReqs.length > 1 ? ` ${groupReqs.length} 台设备` : `「${firstReq.deviceName}」`;
      approveBtn.textContent = `批准借出${groupReqs.length > 1 ? ` (${groupReqs.length}台)` : ""}`;
      approveBtn.addEventListener("click", async () => {
        if (!confirm(`确认批准 ${firstReq.borrower} 借用${deviceCountText}？`)) return;
        approveBtn.disabled = true;
        approveBtn.textContent = "处理中…";
        try {
          const result = await apiApprove(firstReq.id);
          if (result.error) {
            showToast(result.error);
            return;
          }
          showToast(result.message || `已批准借出给 ${firstReq.borrower}`);
          await refreshData();
        } catch (err) {
          showToast("操作失败，请重试");
          console.error(err);
        } finally {
          approveBtn.disabled = false;
          approveBtn.textContent = `批准借出${groupReqs.length > 1 ? ` (${groupReqs.length}台)` : ""}`;
        }
      });

      actions.append(rejectBtn, approveBtn);
      card.append(actions);
    }

    body.append(card);
  });
}

// 审批弹窗标签切换
document.querySelectorAll(".approval-tab").forEach((tab) => {
  tab.addEventListener("click", () => {
    document.querySelectorAll(".approval-tab").forEach((t) => t.classList.remove("is-active"));
    tab.classList.add("is-active");
    state.approvalTab = tab.dataset.tab;
    renderApprovalPanel();
  });
});

// 打开审批弹窗
document.querySelector("#openApproval").addEventListener("click", () => {
  renderApprovalPanel();
  elements.approvalModal.showModal();
});

// ── 设备维修 ─────────────────────────────────────────────────────────

elements.maintenanceForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const deviceIds = JSON.parse(elements.maintenanceForm.dataset.deviceIds || "[]");
  const reason = elements.maintenanceForm.elements.maintenanceReason.value.trim();
  const estimatedRepairTime = elements.maintenanceForm.elements.estimatedRepairTime.value;

  if (deviceIds.length === 0 || !reason) {
    showToast("请选择设备并填写维修原因");
    return;
  }

  const submitBtn = elements.maintenanceForm.querySelector('[type="submit"]');
  submitBtn.disabled = true;
  submitBtn.textContent = "提交中…";

  try {
    let lastResult;
    for (const deviceId of deviceIds) {
      lastResult = await apiMaintenance({ deviceId, reason, estimatedRepairTime });
      if (lastResult.error) break;
    }
    if (lastResult.error) {
      showToast(lastResult.error);
      return;
    }
    elements.maintenanceModal.close();
    showToast(lastResult.message || `已将 ${deviceIds.length} 台设备设为维修状态`);
    clearSelection();
    await refreshData();
  } catch (err) {
    showToast("提交失败，请检查网络连接");
    console.error(err);
  } finally {
    submitBtn.disabled = false;
    submitBtn.textContent = "确认维修";
  }
});

// ── 添加设备 ─────────────────────────────────────────────────────────

let categoriesCache = null;

document.querySelector("#openAddDevice").addEventListener("click", async () => {
  const select = elements.addDeviceForm.elements.deviceCategory;
  // 加载分类列表（只加载一次）
  if (!categoriesCache) {
    try {
      const data = await apiGetCategories();
      categoriesCache = data.categories || [];
    } catch {
      categoriesCache = [];
    }
  }
  // 填充下拉
  select.innerHTML = '<option value="" disabled selected>请选择分类</option>';
  categoriesCache.forEach((cat) => {
    const opt = document.createElement("option");
    opt.value = cat;
    opt.textContent = cat;
    select.append(opt);
  });
  elements.addDeviceForm.reset();
  elements.addDeviceModal.showModal();
});

elements.addDeviceForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const name = elements.addDeviceForm.elements.deviceName.value.trim();
  const category = elements.addDeviceForm.elements.deviceCategory.value;

  if (!name || !category) {
    showToast("请填写设备名称并选择分类");
    return;
  }

  const submitBtn = elements.addDeviceForm.querySelector('[type="submit"]');
  submitBtn.disabled = true;
  submitBtn.textContent = "添加中…";

  try {
    const result = await apiAddDevice({ name, category });
    if (result.error) {
      showToast(result.error);
      return;
    }
    elements.addDeviceModal.close();
    showToast(result.message || `已添加设备「${name}」`);
    await refreshData();
  } catch (err) {
    showToast("添加失败，请重试");
    console.error(err);
  } finally {
    submitBtn.disabled = false;
    submitBtn.textContent = "确认添加";
  }
});

// ── 数据刷新 ─────────────────────────────────────────────────────────

async function refreshData() {
  await Promise.all([apiGetDevices(), apiGetActivities(), apiGetRequests()]);
  render();
}

// ── 初始化 ───────────────────────────────────────────────────────────

async function init() {
  elements.deviceGrid.innerHTML = '<div class="empty-state">正在加载数据…</div>';

  try {
    await refreshData();
  } catch (err) {
    elements.deviceGrid.innerHTML =
      '<div class="empty-state">加载失败，请确保后端服务已启动（python server.py）</div>';
    console.error("初始化失败:", err);
  }
}

init();
