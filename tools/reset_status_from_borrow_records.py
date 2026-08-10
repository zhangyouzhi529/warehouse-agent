from __future__ import annotations

import argparse
import json
import re
import uuid
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook


CATEGORIES = [
    {"key": "一体式系统+无人机组", "name_col": 1, "status_col": 2},
    {"key": "高光谱相机+环境光", "name_col": 3, "status_col": 4},
    {"key": "反射板+镜头", "name_col": 5, "status_col": 6},
    {"key": "标定监测仪器+工具", "name_col": 7, "status_col": 8},
]

REQUEST_SHEET = "借用申请"
ACTIVITY_SHEET = "活动日志"


def normalize(value: object) -> str:
    text = "" if value is None else str(value)
    text = text.strip().lower()
    replace_map = {
        "（": "(",
        "）": ")",
        "％": "%",
        "－": "-",
        "—": "-",
        "–": "-",
        "　": "",
        " ": "",
    }
    for old, new in replace_map.items():
        text = text.replace(old, new)
    return text


def split_devices(value: object) -> list[str]:
    if value is None:
        return []
    text = str(value).strip()
    if not text:
        return []
    parts = re.split(r"[,，、\n\r]+", text)
    return [part.strip() for part in parts if part and part.strip()]


def excel_time(value: object) -> str:
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%dT%H:%M")
    if value is None:
        return ""
    text = str(value).strip()
    if not text:
        return ""
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%dT%H:%M")
        except ValueError:
            pass
    return text


def ensure_sheet(wb, name: str):
    if name not in wb.sheetnames:
        return wb.create_sheet(name)
    return wb[name]


def clear_sheet(ws, max_col: int):
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row or 1, max_col=max_col):
        for cell in row:
            cell.value = None


def load_assets(ws):
    assets = {}
    aliases = {}
    for cat_idx, cat in enumerate(CATEGORIES):
        for row in range(2, ws.max_row + 1):
            name = ws.cell(row=row, column=cat["name_col"]).value
            if not name:
                continue
            device_id = f"cat{cat_idx}-row{row}"
            item = {
                "id": device_id,
                "name": str(name).strip(),
                "row": row,
                "cat_idx": cat_idx,
                "name_col": cat["name_col"],
                "status_col": cat["status_col"],
            }
            assets[device_id] = item
            aliases[normalize(name)] = item
    return assets, aliases


def read_borrow_rows(path: Path):
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    rows = []
    for row in range(2, ws.max_row + 1):
        borrower = ws.cell(row=row, column=1).value
        sales = ws.cell(row=row, column=2).value
        customer = ws.cell(row=row, column=3).value
        devices = split_devices(ws.cell(row=row, column=4).value)
        borrow_time = ws.cell(row=row, column=5).value
        return_time = ws.cell(row=row, column=6).value
        needs_maintenance = ws.cell(row=row, column=7).value
        remark = ws.cell(row=row, column=8).value
        if not any([borrower, sales, customer, devices, borrow_time, return_time, needs_maintenance, remark]):
            continue
        rows.append({
            "sourceRow": row,
            "borrower": str(borrower or "").strip(),
            "sales": str(sales or "").strip(),
            "customer": str(customer or "").strip(),
            "devices": devices,
            "borrowTime": excel_time(borrow_time),
            "returnTime": excel_time(return_time),
            "needsMaintenance": str(needs_maintenance or "").strip(),
            "remark": str(remark or "").strip(),
        })
    wb.close()
    return rows


def build_plan(asset_path: Path, borrow_path: Path):
    wb = load_workbook(asset_path)
    ws = wb.worksheets[0]
    assets, aliases = load_assets(ws)
    borrow_rows = read_borrow_rows(borrow_path)

    status_by_id = {device_id: "在库" for device_id in assets}
    requests = []
    activities = []
    unmatched = []
    matched_rows = []

    for row in borrow_rows:
        matched = []
        missing = []
        for raw_name in row["devices"]:
            asset = aliases.get(normalize(raw_name))
            if asset:
                matched.append(asset)
            else:
                missing.append(raw_name)
        if missing:
            unmatched.append({
                "sourceRow": row["sourceRow"],
                "borrower": row["borrower"],
                "devices": missing,
            })
        if not matched:
            continue

        is_returned = bool(row["returnTime"])
        needs_maintenance = row["needsMaintenance"] == "是"
        group_id = f"grp-{uuid.uuid5(uuid.NAMESPACE_URL, json.dumps(row, ensure_ascii=False)).hex[:8]}"
        names = "、".join(asset["name"] for asset in matched)
        detail = f"客户：{row['customer'] or '-'}，借用时间：{row['borrowTime'] or '-'}"
        if row["returnTime"]:
            detail += f"，归还时间：{row['returnTime']}"
        if row["sales"]:
            detail += f"，对接销售：{row['sales']}"
        if row["remark"]:
            detail += f"，备注：{row['remark']}"

        activities.append({
            "time": row["borrowTime"] or datetime.now().isoformat(),
            "action": "借用",
            "deviceName": names,
            "deviceId": matched[0]["id"],
            "person": row["borrower"],
            "detail": detail,
            "photo": "",
            "groupId": group_id,
            "deviceIds": [asset["id"] for asset in matched],
        })

        if is_returned:
            activities.append({
                "time": row["returnTime"],
                "action": "归还",
                "deviceName": names,
                "deviceId": matched[0]["id"],
                "person": row["borrower"],
                "detail": "按历史借用登记表导入",
                "photo": "",
                "groupId": group_id,
                "deviceIds": [asset["id"] for asset in matched],
            })

        for asset in matched:
            if not is_returned:
                status_by_id[asset["id"]] = "借出"
            elif needs_maintenance:
                status_by_id[asset["id"]] = "维护"

            requests.append({
                "id": f"req-{uuid.uuid5(uuid.NAMESPACE_URL, f'{group_id}:{asset['id']}').hex[:8]}",
                "time": row["borrowTime"] or datetime.now().isoformat(),
                "deviceId": asset["id"],
                "deviceName": asset["name"],
                "borrower": row["borrower"],
                "customer": row["customer"],
                "borrowTime": row["borrowTime"],
                "purpose": row["remark"] or "历史借用登记导入",
                "status": "已归还" if is_returned else "已借出",
                "borrowEndTime": row["returnTime"],
                "attachment": "",
                "groupId": group_id,
                "phone": "",
            })

        matched_rows.append({
            "sourceRow": row["sourceRow"],
            "status": "已归还" if is_returned else "已借出",
            "deviceNames": [asset["name"] for asset in matched],
        })

    return wb, ws, assets, status_by_id, requests, activities, matched_rows, unmatched


def apply_plan(asset_path: Path, borrow_path: Path, dry_run: bool):
    wb, ws, assets, status_by_id, requests, activities, matched_rows, unmatched = build_plan(asset_path, borrow_path)

    if not dry_run:
        for asset in assets.values():
            ws.cell(row=asset["row"], column=asset["status_col"], value=status_by_id[asset["id"]])

        req_ws = ensure_sheet(wb, REQUEST_SHEET)
        clear_sheet(req_ws, 13)
        for idx, req in enumerate(requests, start=1):
            values = [
                req["id"], req["time"], req["deviceId"], req["deviceName"], req["borrower"],
                req["customer"], req["borrowTime"], req["purpose"], req["status"],
                req["borrowEndTime"], req["attachment"], req["groupId"], req["phone"],
            ]
            for col, value in enumerate(values, start=1):
                req_ws.cell(row=idx, column=col, value=value)

        act_ws = ensure_sheet(wb, ACTIVITY_SHEET)
        clear_sheet(act_ws, 9)
        for idx, activity in enumerate(activities, start=1):
            values = [
                activity["time"], activity["action"], activity["deviceName"], activity["deviceId"],
                activity["person"], activity["detail"], activity["photo"], activity["groupId"],
                json.dumps(activity["deviceIds"], ensure_ascii=False),
            ]
            for col, value in enumerate(values, start=1):
                act_ws.cell(row=idx, column=col, value=value)

        wb.save(asset_path)
    wb.close()

    counts = defaultdict(int)
    for status in status_by_id.values():
        counts[status] += 1
    summary = {
        "dryRun": dry_run,
        "assetCount": len(assets),
        "matchedBorrowRows": len(matched_rows),
        "requestRows": len(requests),
        "activityRows": len(activities),
        "statusCounts": dict(counts),
        "unmatchedCount": sum(len(item["devices"]) for item in unmatched),
        "unmatched": unmatched,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--asset", required=True, type=Path)
    parser.add_argument("--borrow", required=True, type=Path)
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()
    apply_plan(args.asset, args.borrow, args.dry_run)


if __name__ == "__main__":
    main()
