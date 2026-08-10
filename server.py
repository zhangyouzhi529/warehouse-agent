"""
仓管智能体 - Flask 后端 (MVP)
Excel 作为数据库，直接读写设备状态和活动日志。
启动方式: python server.py
访问地址: http://localhost:5000
"""

import os
import uuid
import json
import threading
from datetime import datetime

from flask import (
    Flask,
    jsonify,
    request,
    send_from_directory,
    send_file,
)
from openpyxl import load_workbook

# ── 路径配置 ──────────────────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(BASE_DIR, "data", "(四、部门硬件资产管理).xlsx")
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

app = Flask(__name__, static_folder=BASE_DIR, static_url_path="")

# ── Excel 列映射 ─────────────────────────────────────────────────────
# 每个分类占两列：名称列 + 状态列，数据从第 2 行开始（第 1 行是表头）
CATEGORIES = [
    {"key": "一体式系统+无人机组", "name_col": 1, "status_col": 2},
    {"key": "高光谱相机+环境光", "name_col": 3, "status_col": 4},
    {"key": "反射板+镜头", "name_col": 5, "status_col": 6},
    {"key": "标定监测仪器+工具", "name_col": 7, "status_col": 8},
]
ACTIVITY_SHEET = "活动日志"
REQUEST_SHEET = "借用申请"
MAINTENANCE_SHEET = "设备维修"
HEADER_ROW = 1
DATA_START_ROW = 2

# ── 运行时状态 ────────────────────────────────────────────────────────
devices = []       # [{id, category, name, status, _row, _cat_idx}, ...]
activities = []    # [{time, action, deviceName, deviceId, person, detail, photo}, ...]
requests = []      # [{id, time, deviceId, deviceName, borrower, customer, borrowTime, purpose, status}, ...]
lock = threading.Lock()


# ═══════════════════════════════════════════════════════════════════════
#  Excel 工具函数
# ═══════════════════════════════════════════════════════════════════════

def _open_workbook():
    """打开 Excel 工作簿。"""
    return load_workbook(EXCEL_PATH)


def _safe_save(wb):
    """安全保存 Excel 工作簿，处理文件被占用的情况。"""
    try:
        wb.save(EXCEL_PATH)
        wb.close()
    except PermissionError:
        wb.close()
        raise PermissionError(
            "Excel 文件被其他程序占用（可能是 Excel 正在打开该文件），"
            "请关闭后重试。"
        )


def _ensure_activity_sheet(wb):
    """确保活动日志 sheet 存在。"""
    if ACTIVITY_SHEET not in wb.sheetnames:
        wb.create_sheet(ACTIVITY_SHEET)


def _ensure_request_sheet(wb):
    """确保借用申请 sheet 存在。"""
    if REQUEST_SHEET not in wb.sheetnames:
        wb.create_sheet(REQUEST_SHEET)


def load_devices_from_excel():
    """从 Excel 读取所有设备，返回设备列表。"""
    wb = _open_workbook()
    # 设备数据在第一个 sheet（原始 sheet）
    ws = wb.worksheets[0]
    result = []
    for cat_idx, cat in enumerate(CATEGORIES):
        for row in range(DATA_START_ROW, ws.max_row + 1):
            name = ws.cell(row=row, column=cat["name_col"]).value
            if not name:
                continue
            name = str(name).strip()
            if not name:
                continue
            status = ws.cell(row=row, column=cat["status_col"]).value or "在库"
            result.append({
                "id": f"cat{cat_idx}-row{row}",
                "category": cat["key"],
                "name": str(name).strip(),
                "status": str(status).strip(),
                "_row": row,
                "_cat_idx": cat_idx,
            })
    wb.close()
    return result


def find_device(device_id):
    """根据 id 查找设备（返回列表索引和设备字典）。"""
    for i, d in enumerate(devices):
        if d["id"] == device_id:
            return i, d
    return -1, None


def update_status_in_excel(row, cat_idx, new_status):
    """将 Excel 中指定行、指定分类的状态列更新为新值。"""
    wb = _open_workbook()
    ws = wb.worksheets[0]
    ws.cell(row=row, column=CATEGORIES[cat_idx]["status_col"], value=new_status)
    _safe_save(wb)


def log_activity(action, device_name, device_id, person, detail="", photo="", group_id="", device_ids=None):
    """将一条活动记录追加到 Excel 活动日志 sheet，并同步到内存。"""
    wb = _open_workbook()
    _ensure_activity_sheet(wb)
    ws = wb[ACTIVITY_SHEET]
    # 找到第一个空行写入
    next_row = 1
    for r in range(1, (ws.max_row or 0) + 2):
        if ws.cell(row=r, column=1).value is None:
            next_row = r
            break
    else:
        next_row = (ws.max_row or 0) + 1
    timestamp = datetime.now().isoformat()
    ws.cell(row=next_row, column=1, value=timestamp)
    ws.cell(row=next_row, column=2, value=action)
    ws.cell(row=next_row, column=3, value=device_name)
    ws.cell(row=next_row, column=4, value=device_id)
    ws.cell(row=next_row, column=5, value=person)
    ws.cell(row=next_row, column=6, value=detail)
    ws.cell(row=next_row, column=7, value=photo)
    ws.cell(row=next_row, column=8, value=group_id)
    ws.cell(row=next_row, column=9, value=json.dumps(device_ids or [device_id], ensure_ascii=False))
    _safe_save(wb)

    entry = {
        "time": timestamp,
        "action": action,
        "deviceName": device_name,
        "deviceId": device_id,
        "person": person,
        "detail": detail,
        "photo": photo,
        "groupId": group_id,
        "deviceIds": device_ids or [device_id],
    }
    activities.append(entry)
    return entry


def load_activities_from_excel():
    """从 Excel 活动日志 sheet 读取所有记录。"""
    wb = _open_workbook()
    _ensure_activity_sheet(wb)
    ws = wb[ACTIVITY_SHEET]
    result = []
    for row in range(1, (ws.max_row or 0) + 1):
        timestamp = ws.cell(row=row, column=1).value
        if not timestamp:
            continue
        device_ids_raw = ws.cell(row=row, column=9).value or ""
        try:
            device_ids = json.loads(device_ids_raw) if device_ids_raw else []
        except (json.JSONDecodeError, TypeError):
            device_ids = [d.strip() for d in str(device_ids_raw).split(",") if d.strip()]
        device_id = ws.cell(row=row, column=4).value or ""
        result.append({
            "time": str(timestamp),
            "action": ws.cell(row=row, column=2).value or "",
            "deviceName": ws.cell(row=row, column=3).value or "",
            "deviceId": device_id,
            "person": ws.cell(row=row, column=5).value or "",
            "detail": ws.cell(row=row, column=6).value or "",
            "photo": ws.cell(row=row, column=7).value or "",
            "groupId": ws.cell(row=row, column=8).value or "",
            "deviceIds": device_ids or ([device_id] if device_id else []),
        })
    wb.close()
    return result


def clear_activities_in_excel():
    """清空活动日志 sheet 的所有内容。"""
    wb = _open_workbook()
    _ensure_activity_sheet(wb)
    ws = wb[ACTIVITY_SHEET]
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row or 1, max_col=9):
        for cell in row:
            cell.value = None
    _safe_save(wb)


# ── 借用申请 Excel 函数 ───────────────────────────────────────────────

def save_request_to_excel(req):
    """将一条借用申请追加到 Excel 借用申请 sheet。"""
    wb = _open_workbook()
    _ensure_request_sheet(wb)
    ws = wb[REQUEST_SHEET]
    next_row = 1
    for r in range(1, (ws.max_row or 0) + 2):
        if ws.cell(row=r, column=1).value is None:
            next_row = r
            break
    else:
        next_row = (ws.max_row or 0) + 1
    ws.cell(row=next_row, column=1, value=req["id"])
    ws.cell(row=next_row, column=2, value=req["time"])
    ws.cell(row=next_row, column=3, value=req["deviceId"])
    ws.cell(row=next_row, column=4, value=req["deviceName"])
    ws.cell(row=next_row, column=5, value=req["borrower"])
    ws.cell(row=next_row, column=6, value=req["customer"])
    ws.cell(row=next_row, column=7, value=req["borrowTime"])
    ws.cell(row=next_row, column=8, value=req["purpose"])
    ws.cell(row=next_row, column=9, value=req["status"])
    ws.cell(row=next_row, column=10, value=req.get("borrowEndTime", ""))
    ws.cell(row=next_row, column=11, value=req.get("attachment", ""))
    ws.cell(row=next_row, column=12, value=req.get("groupId", ""))
    ws.cell(row=next_row, column=13, value=req.get("phone", ""))
    _safe_save(wb)


def load_requests_from_excel():
    """从 Excel 借用申请 sheet 读取所有申请。"""
    wb = _open_workbook()
    _ensure_request_sheet(wb)
    ws = wb[REQUEST_SHEET]
    result = []
    for row in range(1, (ws.max_row or 0) + 1):
        req_id = ws.cell(row=row, column=1).value
        if not req_id:
            continue
        result.append({
            "id": str(req_id),
            "time": ws.cell(row=row, column=2).value or "",
            "deviceId": ws.cell(row=row, column=3).value or "",
            "deviceName": ws.cell(row=row, column=4).value or "",
            "borrower": ws.cell(row=row, column=5).value or "",
            "customer": ws.cell(row=row, column=6).value or "",
            "borrowTime": ws.cell(row=row, column=7).value or "",
            "purpose": ws.cell(row=row, column=8).value or "",
            "status": ws.cell(row=row, column=9).value or "已借出",
            "borrowEndTime": ws.cell(row=row, column=10).value or "",
            "attachment": ws.cell(row=row, column=11).value or "",
            "groupId": ws.cell(row=row, column=12).value or str(req_id),
            "phone": ws.cell(row=row, column=13).value or "",
        })
    wb.close()
    return result


def update_request_status_in_excel(req_id, new_status):
    """更新 Excel 中指定申请的状态。"""
    wb = _open_workbook()
    _ensure_request_sheet(wb)
    ws = wb[REQUEST_SHEET]
    for row in range(1, (ws.max_row or 0) + 1):
        if ws.cell(row=row, column=1).value == req_id:
            ws.cell(row=row, column=9, value=new_status)
            break
    _safe_save(wb)


def clear_requests_in_excel():
    """清空借用申请 sheet 的所有内容。"""
    wb = _open_workbook()
    _ensure_request_sheet(wb)
    ws = wb[REQUEST_SHEET]
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row or 1, max_col=13):
        for cell in row:
            cell.value = None
    _safe_save(wb)


# ── 维修记录 Excel 函数 ───────────────────────────────────────────────

def _ensure_maintenance_sheet(wb):
    """确保设备维修 sheet 存在。"""
    if MAINTENANCE_SHEET not in wb.sheetnames:
        wb.create_sheet(MAINTENANCE_SHEET)


def save_maintenance_to_excel(record):
    """将一条维修记录写入 Excel 设备维修 sheet。"""
    wb = _open_workbook()
    _ensure_maintenance_sheet(wb)
    ws = wb[MAINTENANCE_SHEET]
    next_row = 1
    for r in range(1, (ws.max_row or 0) + 2):
        if ws.cell(row=r, column=1).value is None:
            next_row = r
            break
    else:
        next_row = (ws.max_row or 0) + 1
    ws.cell(row=next_row, column=1, value=record["deviceId"])
    ws.cell(row=next_row, column=2, value=record["deviceName"])
    ws.cell(row=next_row, column=3, value=record["reason"])
    ws.cell(row=next_row, column=4, value=record["estimatedRepairTime"])
    ws.cell(row=next_row, column=5, value=record["time"])
    _safe_save(wb)


def load_maintenance_from_excel():
    """从 Excel 设备维修 sheet 读取所有维修中的记录。"""
    wb = _open_workbook()
    _ensure_maintenance_sheet(wb)
    ws = wb[MAINTENANCE_SHEET]
    result = []
    for row in range(1, (ws.max_row or 0) + 1):
        device_id = ws.cell(row=row, column=1).value
        if not device_id:
            continue
        result.append({
            "deviceId": str(device_id),
            "deviceName": ws.cell(row=row, column=2).value or "",
            "reason": ws.cell(row=row, column=3).value or "",
            "estimatedRepairTime": ws.cell(row=row, column=4).value or "",
            "time": ws.cell(row=row, column=5).value or "",
        })
    wb.close()
    return result


def remove_maintenance_from_excel(device_id):
    """从 Excel 设备维修 sheet 中删除指定设备的维修记录。"""
    wb = _open_workbook()
    _ensure_maintenance_sheet(wb)
    ws = wb[MAINTENANCE_SHEET]
    for row in range(1, (ws.max_row or 0) + 1):
        if ws.cell(row=row, column=1).value == device_id:
            for col in range(1, 6):
                ws.cell(row=row, column=col, value=None)
            break
    _safe_save(wb)


def clear_maintenance_in_excel():
    """清空设备维修 sheet 的所有内容。"""
    wb = _open_workbook()
    _ensure_maintenance_sheet(wb)
    ws = wb[MAINTENANCE_SHEET]
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row or 1, max_col=5):
        for cell in row:
            cell.value = None
    _safe_save(wb)


# ── 设备增删 Excel 函数 ───────────────────────────────────────────────

def add_device_to_excel(name, category_key):
    """在 Excel 中添加一台新设备，返回新设备字典。"""
    cat_idx = next((i for i, c in enumerate(CATEGORIES) if c["key"] == category_key), None)
    if cat_idx is None:
        return None, "分类不存在"

    cat = CATEGORIES[cat_idx]
    wb = _open_workbook()
    ws = wb.worksheets[0]

    # 找到该分类最后一个有数据的行，在其下一行添加
    last_row = DATA_START_ROW - 1
    for row in range(DATA_START_ROW, (ws.max_row or 0) + 1):
        if ws.cell(row=row, column=cat["name_col"]).value is not None:
            last_row = row

    new_row = last_row + 1
    ws.cell(row=new_row, column=cat["name_col"], value=name)
    ws.cell(row=new_row, column=cat["status_col"], value="在库")
    _safe_save(wb)

    device_id = f"cat{cat_idx}-row{new_row}"
    device = {
        "id": device_id,
        "category": category_key,
        "name": name,
        "status": "在库",
        "_row": new_row,
        "_cat_idx": cat_idx,
    }
    devices.append(device)
    return device, None


def delete_device_in_excel(device_id):
    """从 Excel 中删除一台设备（行上移），返回 (success, error_message)。"""
    idx, device = find_device(device_id)
    if device is None:
        return False, "设备不存在"
    if device["status"] == "借出":
        return False, "设备已借出，请先归还后再删除"

    cat_idx = device["_cat_idx"]
    row = device["_row"]
    cat = CATEGORIES[cat_idx]

    wb = _open_workbook()
    ws = wb.worksheets[0]
    max_row = ws.max_row or 0

    # 将该行下方的同分类数据上移一行，并记录需要清空的尾行
    last_data_row = row  # 默认为被删除行本身（下方无数据时直接清空此行）
    for r in range(row, max_row):
        next_name = ws.cell(row=r + 1, column=cat["name_col"]).value
        next_status = ws.cell(row=r + 1, column=cat["status_col"]).value
        if next_name is None and next_status is None:
            last_data_row = r
            break
        ws.cell(row=r, column=cat["name_col"], value=next_name)
        ws.cell(row=r, column=cat["status_col"], value=next_status)
        last_data_row = r + 1
    # 清空移走数据后的尾行（用空字符串确保 openpyxl 写入）
    ws.cell(row=last_data_row, column=cat["name_col"], value="")
    ws.cell(row=last_data_row, column=cat["status_col"], value="")
    _safe_save(wb)

    # 清理维修记录（如有）
    if device["status"] == "维护":
        remove_maintenance_from_excel(device_id)

    # 重新加载设备列表以同步行号和 ID
    global devices
    devices = load_devices_from_excel()

    return True, None


# ── 全局错误处理 ──────────────────────────────────────────────────────

@app.errorhandler(PermissionError)
def handle_permission_error(e):
    """Excel 文件被占用时返回友好的 JSON 错误。"""
    return jsonify({"error": str(e)}), 503

@app.route("/")
def serve_index():
    return send_file(os.path.join(BASE_DIR, "index.html"))


@app.route("/records")
def serve_records():
    return send_file(os.path.join(BASE_DIR, "records.html"))


# ═══════════════════════════════════════════════════════════════════════
#  REST API
# ═══════════════════════════════════════════════════════════════════════

@app.route("/api/devices", methods=["GET"])
def api_devices():
    """获取全部设备列表（含借用和维修信息）。"""
    # 构建所有借出设备的信息映射，用于在卡片上展示借用人和用途。
    reservation_map = {}
    for req in requests:
        if req["status"] == "已借出":
            # 同一设备只保留最新的借用记录
            if req["deviceId"] not in reservation_map:
                reservation_map[req["deviceId"]] = {
                    "borrowStartTime": req.get("borrowTime", ""),
                    "borrowEndTime": req.get("borrowEndTime", ""),
                    "borrower": req.get("borrower", ""),
                    "customer": req.get("customer", ""),
                    "purpose": req.get("purpose", ""),
                    "reqStatus": req.get("status", ""),
                }
    # 构建维修信息映射
    maintenance_records = load_maintenance_from_excel()
    maintenance_map = {m["deviceId"]: m for m in maintenance_records}

    public = []
    for d in devices:
        item = {
            "id": d["id"], "category": d["category"],
            "name": d["name"], "status": d["status"],
        }
        if d["id"] in reservation_map:
            item["reservation"] = reservation_map[d["id"]]
        if d["status"] == "维护" and d["id"] in maintenance_map:
            m = maintenance_map[d["id"]]
            item["maintenanceInfo"] = {
                "reason": m["reason"],
                "estimatedRepairTime": m["estimatedRepairTime"],
            }
        public.append(item)
    return jsonify({"devices": public})


@app.route("/api/devices/add", methods=["POST"])
def api_add_device():
    """添加一台新设备到指定分类。"""
    with lock:
        data = request.get_json(silent=True) or {}
        name = (data.get("name") or "").strip()
        category_key = (data.get("category") or "").strip()

        if not name:
            return jsonify({"error": "请输入设备名称"}), 400
        if not category_key:
            return jsonify({"error": "请选择所属分类"}), 400

        # 检查同名设备
        for d in devices:
            if d["category"] == category_key and d["name"] == name:
                return jsonify({"error": f"分类「{category_key}」中已有同名设备「{name}」"}), 400

        device, error = add_device_to_excel(name, category_key)
        if error:
            return jsonify({"error": error}), 400

        return jsonify({
            "success": True,
            "device": {
                "id": device["id"],
                "category": device["category"],
                "name": device["name"],
                "status": device["status"],
            },
            "message": f"已添加设备「{device['name']}」",
        })


@app.route("/api/devices/<device_id>", methods=["DELETE"])
def api_delete_device(device_id):
    """删除一台设备（仅限非借出状态）。"""
    with lock:
        success, error = delete_device_in_excel(device_id)
        if not success:
            return jsonify({"error": error}), 400
        return jsonify({"success": True, "message": "设备已删除"})


@app.route("/api/categories", methods=["GET"])
def api_categories():
    """返回所有设备分类列表。"""
    return jsonify({"categories": [c["key"] for c in CATEGORIES]})


@app.route("/api/activities", methods=["GET"])
def api_activities():
    """获取活动日志，最新在前。"""
    enriched = []
    latest_request_by_device = {}
    requests_by_group = {}
    for req in requests:
        latest_request_by_device[req["deviceId"]] = req
        requests_by_group.setdefault(req.get("groupId") or req["id"], []).append(req)

    for activity in activities:
        item = dict(activity)
        item["returnable"] = False
        item["returnDeviceIds"] = []
        if item.get("action") == "借用":
            source_req = latest_request_by_device.get(item.get("deviceId", ""))
            group_id = item.get("groupId") or (source_req.get("groupId") if source_req else "")
            item["groupId"] = group_id
            if group_id and group_id in requests_by_group:
                group_reqs = requests_by_group[group_id]
                item["deviceIds"] = [req["deviceId"] for req in group_reqs]
                item["deviceName"] = "、".join(req["deviceName"] for req in group_reqs)
            activity_device_ids = [str(d) for d in item.get("deviceIds", []) if str(d)]
            pending = []
            for req in requests:
                same_group = group_id and req.get("groupId") == group_id
                same_device = not group_id and req.get("deviceId") in activity_device_ids
                if (same_group or same_device) and req.get("status") == "已借出":
                    pending.append(req["deviceId"])
            item["returnable"] = bool(pending)
            item["returnDeviceIds"] = pending
        enriched.append(item)

    grouped = []
    borrow_group_index = {}
    for item in enriched:
        group_id = item.get("groupId") or ""
        if item.get("action") == "借用" and group_id:
            key = ("借用", group_id)
            existing_index = borrow_group_index.get(key)
            if existing_index is None:
                borrow_group_index[key] = len(grouped)
                grouped.append(item)
            else:
                existing = grouped[existing_index]
                if item.get("time", "") > existing.get("time", ""):
                    existing["time"] = item["time"]
                existing["returnDeviceIds"] = sorted(set(existing.get("returnDeviceIds", []) + item.get("returnDeviceIds", [])))
                existing["returnable"] = bool(existing["returnDeviceIds"])
            continue
        grouped.append(item)

    return jsonify({"activities": list(reversed(grouped))})


@app.route("/api/borrow", methods=["POST"])
def api_borrow():
    """借用登记：网页端提交后立即借出设备。"""
    with lock:
        # 支持 multipart（含文件）和 JSON 两种提交方式
        if request.content_type and "multipart" in request.content_type:
            data = request.form
        else:
            data = request.get_json(silent=True) or {}

        device_ids_raw = data.get("deviceIds") or data.get("deviceId") or ""
        # 支持逗号分隔字符串、JSON 数组或单个值
        if isinstance(device_ids_raw, list):
            device_ids = [d.strip() for d in device_ids_raw if d.strip()]
        else:
            raw_str = str(device_ids_raw).strip()
            # 尝试解析 JSON 数组（前端 FormData 发送 JSON.stringify 结果）
            try:
                parsed = json.loads(raw_str)
                if isinstance(parsed, list):
                    device_ids = [str(d).strip() for d in parsed if str(d).strip()]
                else:
                    device_ids = [raw_str] if raw_str else []
            except (json.JSONDecodeError, ValueError):
                device_ids = [d.strip() for d in raw_str.split(",") if d.strip()]

        borrower  = (data.get("borrower") or "").strip()
        phone     = (data.get("phone") or "").strip()
        customer  = (data.get("customer") or "").strip()
        purpose   = (data.get("purpose") or "").strip()
        borrow_time = data.get("borrowTime", "")
        borrow_end_time = data.get("borrowEndTime", "")

        if not device_ids:
            return jsonify({"error": "请选择至少一台设备"}), 400
        if not all([borrower, phone, customer, purpose]):
            return jsonify({"error": "请填写完整的借用信息"}), 400

        # 验证所有设备
        valid_devices = []
        for did in device_ids:
            idx, device = find_device(did)
            if device is None:
                return jsonify({"error": f"设备 {did} 不存在"}), 404
            if device["status"] != "在库":
                return jsonify({"error": f"设备「{device['name']}」当前状态为「{device['status']}」，无法借用"}), 400
            for req in requests:
                if req["deviceId"] == did and req["status"] == "已借出":
                    return jsonify({"error": f"设备「{device['name']}」已有未归还的借用记录"}), 400
            valid_devices.append((idx, device))

        # 处理附件上传（选填）
        attachment_filename = ""
        attachment_file = request.files.get("attachment")
        if attachment_file and attachment_file.filename:
            attachment_filename = f"{uuid.uuid4().hex}_{attachment_file.filename}"
            attachment_file.save(os.path.join(UPLOAD_DIR, attachment_filename))

        # 为所有设备创建同一组借用记录，并立即更新设备状态
        group_id = f"grp-{uuid.uuid4().hex[:8]}"
        created_reqs = []
        now = datetime.now().isoformat()
        for idx, device in valid_devices:
            req_id = f"req-{uuid.uuid4().hex[:8]}"
            req = {
                "id": req_id,
                "groupId": group_id,
                "time": now,
                "deviceId": device["id"],
                "deviceName": device["name"],
                "borrower": borrower,
                "phone": phone,
                "customer": customer,
                "borrowTime": borrow_time,
                "borrowEndTime": borrow_end_time,
                "purpose": purpose,
                "status": "已借出",
                "attachment": attachment_filename,
            }
            update_status_in_excel(device["_row"], device["_cat_idx"], "借出")
            devices[idx]["status"] = "借出"
            save_request_to_excel(req)
            requests.append(req)
            created_reqs.append(req)

        time_display = borrow_time or "-"
        if borrow_end_time:
            time_display = f"{borrow_time} ~ {borrow_end_time}"
        detail = f"客户：{customer}，借用时间：{time_display}，用途：{purpose}"
        if attachment_filename:
            detail += f"，附件：{attachment_filename}"
        log_activity(
            "借用",
            "、".join(r["deviceName"] for r in created_reqs),
            created_reqs[0]["deviceId"],
            borrower,
            detail,
            group_id=group_id,
            device_ids=[r["deviceId"] for r in created_reqs],
        )

        device_names = "、".join(r["deviceName"] for r in created_reqs)
        return jsonify({
            "success": True,
            "groupId": group_id,
            "requests": created_reqs,
            "message": f"已借出 {len(created_reqs)} 台设备：{device_names}",
        })


@app.route("/api/return", methods=["POST"])
def api_return():
    """归还登记：网页端填写归还人和照片后直接归还。"""
    with lock:
        return_group_id = (request.form.get("groupId") or "").strip()
        device_ids_raw = request.form.get("deviceIds") or request.form.get("deviceId") or ""
        if isinstance(device_ids_raw, list):
            device_ids = [d.strip() for d in device_ids_raw if d.strip()]
        else:
            raw_str = str(device_ids_raw).strip()
            try:
                parsed = json.loads(raw_str)
                if isinstance(parsed, list):
                    device_ids = [str(d).strip() for d in parsed if str(d).strip()]
                else:
                    device_ids = [raw_str] if raw_str else []
            except (json.JSONDecodeError, ValueError):
                device_ids = [d.strip() for d in raw_str.split(",") if d.strip()]
        returner  = (request.form.get("returner") or "").strip()

        if not (device_ids or return_group_id) or not returner:
            return jsonify({"error": "请填写完整的归还信息"}), 400

        # 收集所有待归还设备。若设备来自同一借用组，只处理一次。
        group_devices = []
        seen_request_ids = set()
        seen_device_ids = set()
        if return_group_id:
            for i, req in enumerate(requests):
                if req.get("groupId") == return_group_id and req["status"] == "已借出":
                    seen_request_ids.add(req["id"])
                    group_devices.append((i, req))

        for device_id in device_ids:
            _, device = find_device(device_id)
            if device is None:
                return jsonify({"error": "设备不存在"}), 404

            group_id = None
            for req in requests:
                if req["deviceId"] == device_id and req["status"] == "已借出":
                    group_id = req.get("groupId", req["id"])
                    break

            if group_id:
                for i, req in enumerate(requests):
                    if req.get("groupId") == group_id and req["status"] == "已借出":
                        if req["id"] in seen_request_ids:
                            continue
                        seen_request_ids.add(req["id"])
                        group_devices.append((i, req))
            else:
                if device["status"] != "借出":
                    return jsonify({"error": f"设备「{device['name']}」当前状态为「{device['status']}」，无法归还"}), 400
                if device_id in seen_device_ids:
                    continue
                seen_device_ids.add(device_id)
                group_devices.append((-1, {"deviceId": device_id, "deviceName": device["name"], "id": ""}))

        if not group_devices:
            return jsonify({"error": "没有可归还的借用设备"}), 400

        # 处理照片上传
        photo_file = request.files.get("returnPhoto")
        if not photo_file or not photo_file.filename:
            return jsonify({"error": "请上传归还照片"}), 400
        photo_filename = f"{uuid.uuid4().hex}_{photo_file.filename}"
        photo_file.save(os.path.join(UPLOAD_DIR, photo_filename))

        returned_names = []
        returned_ids = []
        group_id_for_activity = return_group_id
        for ri, req in group_devices:
            dev_idx, dev = find_device(req["deviceId"])
            if dev is None:
                continue

            # 更新设备状态为在库
            if dev["status"] == "借出":
                update_status_in_excel(dev["_row"], dev["_cat_idx"], "在库")
                devices[dev_idx]["status"] = "在库"

            # 更新申请状态为已归还
            if req["id"]:
                update_request_status_in_excel(req["id"], "已归还")
                if ri >= 0:
                    requests[ri]["status"] = "已归还"

            returned_names.append(dev["name"])
            returned_ids.append(dev["id"])
            group_id_for_activity = group_id_for_activity or req.get("groupId", "")

        device_names_str = "、".join(returned_names)
        detail = f"照片：{photo_filename}" if photo_filename else ""
        entry = log_activity(
            "归还",
            device_names_str,
            returned_ids[0] if returned_ids else "",
            returner,
            detail,
            photo_filename,
            group_id_for_activity,
            returned_ids,
        ) if returned_ids else None
        return jsonify({
            "success": True,
            "activity": entry,
            "returnedDevices": returned_names,
            "message": f"已归还 {len(returned_names)} 台设备：{device_names_str}"
        })


@app.route("/api/requests", methods=["GET"])
def api_requests():
    """获取所有借用记录，最新在前。"""
    return jsonify({"requests": list(reversed(requests))})


@app.route("/api/maintenance", methods=["POST"])
def api_maintenance():
    """将设备置为维修状态，记录维修原因和预计修复时间。"""
    with lock:
        data = request.get_json(silent=True) or {}
        device_id = (data.get("deviceId") or "").strip()
        reason = (data.get("reason") or "").strip()
        estimated_repair_time = data.get("estimatedRepairTime", "")

        if not all([device_id, reason]):
            return jsonify({"error": "请填写设备名称和维修原因"}), 400

        idx, device = find_device(device_id)
        if device is None:
            return jsonify({"error": "设备不存在"}), 404
        if device["status"] != "在库":
            return jsonify({"error": f"设备当前状态为「{device['status']}」，请先归还后再设置维修"}), 400

        # 更新 Excel 设备状态
        update_status_in_excel(device["_row"], device["_cat_idx"], "维护")
        devices[idx]["status"] = "维护"

        # 保存维修记录到 Excel
        record = {
            "deviceId": device_id,
            "deviceName": device["name"],
            "reason": reason,
            "estimatedRepairTime": estimated_repair_time,
            "time": datetime.now().isoformat(),
        }
        save_maintenance_to_excel(record)

        # 记录到活动日志
        detail = f"维修原因：{reason}"
        if estimated_repair_time:
            detail += f"，预计修复：{estimated_repair_time}"
        entry = log_activity("维修", device["name"], device["id"], "", detail)

        return jsonify({"success": True, "message": f"{device['name']} 已设为维修状态", "activity": entry})


@app.route("/api/maintenance_complete/<device_id>", methods=["POST"])
def api_maintenance_complete(device_id):
    """完成维修，将设备恢复为在库状态。"""
    with lock:
        idx, device = find_device(device_id)
        if device is None:
            return jsonify({"error": "设备不存在"}), 404
        if device["status"] != "维护":
            return jsonify({"error": f"设备当前状态为「{device['status']}」，不在维修中"}), 400

        # 更新 Excel 设备状态
        update_status_in_excel(device["_row"], device["_cat_idx"], "在库")
        devices[idx]["status"] = "在库"

        # 删除维修记录
        remove_maintenance_from_excel(device_id)

        # 记录到活动日志
        entry = log_activity("维修完成", device["name"], device["id"], "", "设备已恢复在库")

        return jsonify({"success": True, "message": f"{device['name']} 维修完成，已恢复在库", "activity": entry})


@app.route("/uploads/<filename>")
def serve_upload(filename):
    """提供已上传的照片文件。"""
    return send_from_directory(UPLOAD_DIR, filename)


# ═══════════════════════════════════════════════════════════════════════
#  启动
# ═══════════════════════════════════════════════════════════════════════

def _init_data():
    """加载 Excel 数据到内存。"""
    global devices, activities, requests
    devices = load_devices_from_excel()
    activities = load_activities_from_excel()
    requests = load_requests_from_excel()


if __name__ == "__main__":
    HOST = os.environ.get("HOST", "0.0.0.0")
    PORT = int(os.environ.get("PORT", "5000"))
    DEBUG = os.environ.get("FLASK_DEBUG", "0") == "1"

    print("=" * 56)
    print("  仓管智能体 · Flask 后端 MVP")
    print(f"  Excel 数据源: {EXCEL_PATH}")
    print(f"  照片上传目录: {UPLOAD_DIR}")
    print()

    _init_data()
    print(f"  已加载 {len(devices)} 台设备")
    print(f"  已有 {len(activities)} 条活动记录")
    print(f"  已有 {len(requests)} 条借用记录")
    print()

    print("  外部消息: 已关闭（仅网页端操作）")
    print(f"  访问地址: http://{HOST}:{PORT}")
    print("=" * 56)

    if DEBUG:
        # 开发模式: Flask 内置服务器 + 热重载
        print("[模式] 开发环境 (debug)")
        app.run(host=HOST, port=PORT, debug=True)
    else:
        # 生产模式: waitress WSGI 服务器 (跨平台, 无需额外依赖)
        try:
            from waitress import serve
            print("[模式] 生产环境 (waitress)")
            serve(app, host=HOST, port=PORT, threads=8)
        except ImportError:
            print("[模式] waitress 未安装, 回退到 Flask 内置服务器")
            print("       生产环境请运行: pip install waitress")
            app.run(host=HOST, port=PORT, debug=False)
