#!/usr/bin/env python3
"""
寓小二 (www.yuxiaor.com) 房源信息自动匹配与同步脚本
支持读取 Excel (.xlsx) 或 CSV 文件，按统一规则刷新：
  1. 房间名称（默认格式：{栋号}-{单元号}-{门牌号}，如 1-1-101、2-2-201）
  2. 房屋面积 (㎡)
  3. 户型（如 1室0厅0卫、2室1厅1卫；若表格为空则保留原户型）

用法示例:
  python scripts/yuxiaor_sync.py --file 房源表.xlsx --phone 18575676648 --password ****** --dry-run
  python scripts/yuxiaor_sync.py --file 房源表.xlsx --phone 18575676648 --password ******
"""

import argparse
import csv
import os
import re
import sys
from typing import Any, Dict, List, Optional, Tuple

import requests

BASE_URL = "https://www.yuxiaor.com"


def extract_digits(val: Any) -> str:
    """从 '1号楼'、'2栋'、'1' 中提取纯数字或去后缀标识。"""
    s = str(val or "").strip()
    m = re.search(r"\d+", s)
    return m.group(0) if m else s


def parse_layout(layout_str: str) -> Optional[Tuple[int, int, int]]:
    """解析户型字符串（如 '2室1厅1卫'、'1房0厅1卫'）为 (bedRooms, livingRooms, bathRooms)。"""
    s = str(layout_str or "").strip()
    if not s:
        return None
    bed = re.search(r"(\d+)\s*[室房卧]", s)
    liv = re.search(r"(\d+)\s*厅", s)
    bath = re.search(r"(\d+)\s*卫", s)
    if not (bed or liv or bath):
        return None
    return (
        int(bed.group(1)) if bed else 0,
        int(liv.group(1)) if liv else 0,
        int(bath.group(1)) if bath else 0,
    )


def parse_area(val: Any) -> Optional[float]:
    s = str(val or "").strip()
    if not s:
        return None
    m = re.search(r"\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else None


def read_table(file_path: str) -> List[Dict[str, str]]:
    """读取 .xlsx 或 .csv 文件，自动定位包含 '门牌号' 或 '房间' 的表头行。"""
    ext = os.path.splitext(file_path)[1].lower()
    raw_rows: List[List[str]] = []

    if ext in (".xlsx", ".xlsm"):
        import openpyxl

        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(values_only=True):
            raw_rows.append(["" if c is None else str(c).strip() for c in row])
    elif ext == ".csv":
        for enc in ("utf-8-sig", "utf-8", "gbk", "gb18030"):
            try:
                with open(file_path, "r", encoding=enc, newline="") as f:
                    raw_rows = [[c.strip() for c in r] for r in csv.reader(f)]
                break
            except UnicodeDecodeError:
                continue
    else:
        raise ValueError(f"不支持的文件格式: {ext}，请使用 .xlsx 或 .csv")

    header_idx = -1
    for i, row in enumerate(raw_rows):
        joined = " ".join(row)
        if ("门牌号" in joined or "房间号" in joined) and ("面积" in joined or "小区" in joined):
            header_idx = i
            break

    if header_idx == -1:
        raise ValueError("未在表格中找到表头行（需包含 '门牌号'/'房间号' 及 '面积'/'小区' 列）")

    headers = raw_rows[header_idx]
    records: List[Dict[str, str]] = []
    for row in raw_rows[header_idx + 1 :]:
        if not any(cell.strip() for cell in row):
            continue
        rec = {}
        for idx, h in enumerate(headers):
            if h:
                rec[h] = row[idx].strip() if idx < len(row) else ""
        records.append(rec)
    return records


def find_col(rec: Dict[str, str], keywords: List[str]) -> str:
    for k, v in rec.items():
        for kw in keywords:
            if kw in k:
                return v
    return ""


def load_excel_rooms(file_path: str, name_format: str = "{building}-{unit}-{room}") -> List[Dict[str, Any]]:
    records = read_table(file_path)
    rooms = []
    for idx, rec in enumerate(records, start=1):
        estate = find_col(rec, ["小区", "公寓", "园区", "项目"])
        building_raw = find_col(rec, ["座", "栋", "楼"])
        unit_raw = find_col(rec, ["单元"])
        room_no = find_col(rec, ["门牌号", "房间号", "房号"])
        layout_raw = find_col(rec, ["户型"])
        area_raw = find_col(rec, ["面积"])

        if not room_no:
            continue

        b_num = extract_digits(building_raw)
        u_num = extract_digits(unit_raw) if unit_raw else b_num
        target_name = name_format.format(building=b_num, unit=u_num, room=room_no)

        rooms.append({
            "row_index": idx,
            "estate": estate,
            "building": b_num,
            "unit": u_num,
            "room_no": room_no,
            "target_name": target_name,
            "area": parse_area(area_raw),
            "layout": parse_layout(layout_raw),
            "layout_raw": layout_raw,
        })
    return rooms


class YuxiaorClient:
    def __init__(self, phone: str, password: str):
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Accept": "application/json, text/plain, */*",
            "Content-Type": "application/json;charset=UTF-8",
            "Origin": BASE_URL,
            "Referer": f"{BASE_URL}/v2/",
        })
        self.phone = phone
        self.password = password
        self.token: Optional[str] = None

    def login(self) -> Dict[str, Any]:
        url = f"{BASE_URL}/api/v1/sys/multi/userLogin"
        payload = {
            "mobile": self.phone,
            "password": self.password,
            "type": 1,
            "session": "",
            "remember": 1,
        }
        resp = self.session.post(url, json=payload, timeout=20)
        resp.raise_for_status()
        data = resp.json()
        token = data.get("access_token")
        if not token:
            raise RuntimeError(f"登录失败: {data}")
        self.token = token
        self.session.headers["xxx-yuxiaor-token"] = token
        self.session.headers["xxx-yuxiaor-pc"] = "pms"
        self.session.headers["xxx-yuxiaor-version"] = "1.1.30"
        self.session.headers["x-requested-with"] = "XMLHttpRequest"
        return data

    def list_rooms(self, estate_name: str, biz_type: int = 3) -> List[Dict[str, Any]]:
        url = f"{BASE_URL}/api/v1/edit-house-list"
        params = {
            "offset": 0,
            "limit": 2000,
            "searchKey": estate_name,
            "bizType": biz_type,
            "commonType": 0,
            "unFinished": 0,
            "hasPics": 0,
            "departmentId": "",
            "departmentRouter": "",
            "liableUserId": "",
            "lendHouseUserId": 0,
            "startPrice": "",
            "endPrice": "",
        }
        resp = self.session.get(url, params=params, timeout=20)
        resp.raise_for_status()
        return resp.json().get("data", [])

    def get_house_details(self, house_id: int, biz_status: int = 3) -> Dict[str, Any]:
        url = f"{BASE_URL}/api/v1/houses/house-details-info"
        resp = self.session.get(url, params={"bizStatus": biz_status, "houseId": house_id, "roomId": 0}, timeout=20)
        resp.raise_for_status()
        return resp.json()

    def rename_room(self, house_id: int, new_name: str) -> Dict[str, Any]:
        url = f"{BASE_URL}/api/v1/houses/edit-house-name/{house_id}"
        resp = self.session.put(url, json={"room": new_name}, timeout=20)
        resp.raise_for_status()
        data = resp.json()
        if str(data.get("errorCode", "0")) != "0":
            raise RuntimeError(f"改名失败 (houseId={house_id}): {data}")
        return data

    def update_house_info(
        self,
        house_id: int,
        area: Optional[float] = None,
        layout: Optional[Tuple[int, int, int]] = None,
    ) -> Dict[str, Any]:
        detail = self.get_house_details(house_id)
        payload = dict(detail.get("houseInfo") or detail)
        payload["houseId"] = house_id

        if area is not None:
            payload["spaceBd"] = area
            payload["space"] = f"{area:.2f}m²"

        if layout is not None:
            bed, liv, bath = layout
            payload["bedRooms"] = bed
            payload["livingRooms"] = liv
            payload["bathRooms"] = bath
            payload["housingType"] = f"{bed}室{liv}厅{bath}卫"

        # 寓小二接口校验：跳过非必填项（特色/配备/描述）校验，且可住人数不能小于 1
        payload["skipParamsCheck"] = True
        if not payload.get("peopleNum") or int(payload["peopleNum"]) < 1:
            payload["peopleNum"] = 1

        url = f"{BASE_URL}/api/v1/houses/change-house-info"
        resp = self.session.post(url, json=payload, timeout=20)
        resp.raise_for_status()
        data = resp.json() if resp.text.strip() else {}
        if isinstance(data, dict) and data.get("errorCode") not in (None, "0", 0):
            raise RuntimeError(f"更新房源信息失败 (houseId={house_id}): {data}")
        return data


def normalize_room_tail(room_name: str) -> str:
    """从 '1-1-101'、'101'、'4-4-4-1' 中提取尾部门牌号，用于匹配。"""
    s = str(room_name or "").strip()
    if "-" in s:
        return s.split("-")[-1]
    return s


def match_remote_room(
    excel_item: Dict[str, Any],
    remote_rooms: List[Dict[str, Any]],
    used_ids: set,
) -> Optional[Dict[str, Any]]:
    target = excel_item["target_name"]
    room_no = excel_item["room_no"]
    building = excel_item["building"]

    # 1. 精确匹配目标房间名
    for r in remote_rooms:
        if r["houseId"] in used_ids:
            continue
        if str(r.get("room", "")).strip() == target:
            return r

    # 2. 匹配门牌号或尾部门牌号（同时校验楼层一致优先）
    for r in remote_rooms:
        if r["houseId"] in used_ids:
            continue
        r_name = str(r.get("room", "")).strip()
        r_floor = str(r.get("floor", "")).strip()
        if r_name == room_no or normalize_room_tail(r_name) == room_no:
            if not building or r_floor == building:
                return r

    # 3. 容错匹配：如 '4-4-4-1'（对应 4 楼 401）
    for r in remote_rooms:
        if r["houseId"] in used_ids:
            continue
        r_name = str(r.get("room", "")).strip()
        r_floor = str(r.get("floor", "")).strip()
        if r_floor == building and r_name.startswith(f"{building}-"):
            # 检查尾部数字是否与 room_no 末尾一致（如 4-4-4-1 vs 401）
            tail = normalize_room_tail(r_name)
            if room_no.endswith(tail):
                return r

    return None


def main():
    parser = argparse.ArgumentParser(description="寓小二房源信息同步工具")
    parser.add_argument("--file", required=True, help="Excel (.xlsx) 或 CSV 房源文件路径")
    parser.add_argument("--phone", required=True, help="寓小二登录手机号")
    parser.add_argument("--password", required=True, help="寓小二登录密码")
    parser.add_argument("--estate", default="", help="指定小区/园区名称（默认从表格自动读取）")
    parser.add_argument("--name-format", default="{building}-{unit}-{room}", help="房间命名格式，默认 {building}-{unit}-{room}")
    parser.add_argument("--dry-run", action="store_true", help="仅预览匹配与变更，不实际提交修改")
    args = parser.parse_args()

    excel_rooms = load_excel_rooms(args.file, name_format=args.name_format)
    if not excel_rooms:
        print("未从文件中解析到任何房源记录。")
        sys.exit(1)

    estate_name = args.estate or excel_rooms[0]["estate"]
    print(f"[1/3] 已解析表格房源 {len(excel_rooms)} 条，目标项目：{estate_name}")

    client = YuxiaorClient(args.phone, args.password)
    user = client.login()
    print(f"[2/3] 登录成功：{user.get('userName')} ({args.phone})")

    remote_rooms = client.list_rooms(estate_name)
    print(f"[3/3] 寓小二线上获取到 {len(remote_rooms)} 间房源，开始匹配与同步...")

    used_ids = set()
    stats = {"renamed": 0, "info_updated": 0, "unchanged": 0, "unmatched": 0, "failed": 0}

    for item in excel_rooms:
        remote = match_remote_room(item, remote_rooms, used_ids)
        if not remote:
            stats["unmatched"] += 1
            print(f"  [未匹配] 行{item['row_index']}: 目标={item['target_name']} (面积={item['area']})")
            continue

        hid = remote["houseId"]
        used_ids.add(hid)
        cur_name = str(remote.get("room", "")).strip()
        cur_area = float(remote.get("space") or 0)
        cur_layout = (
            int(remote.get("bedRooms") or 0),
            int(remote.get("livingRooms") or 0),
            int(remote.get("bathRooms") or 0),
        )

        need_rename = cur_name != item["target_name"]
        need_area = item["area"] is not None and abs(cur_area - item["area"]) > 1e-6
        need_layout = item["layout"] is not None and cur_layout != item["layout"]

        if not (need_rename or need_area or need_layout):
            stats["unchanged"] += 1
            continue

        changes = []
        if need_rename:
            changes.append(f"房名: {cur_name} -> {item['target_name']}")
        if need_area:
            changes.append(f"面积: {cur_area:g} -> {item['area']:g}㎡")
        if need_layout:
            changes.append(f"户型: {cur_layout} -> {item['layout']}")

        if args.dry_run:
            print(f"  [预览] houseId={hid} | " + " ; ".join(changes))
            if need_rename:
                stats["renamed"] += 1
            if need_area or need_layout:
                stats["info_updated"] += 1
            continue

        try:
            if need_rename:
                client.rename_room(hid, item["target_name"])
                stats["renamed"] += 1
            if need_area or need_layout:
                client.update_house_info(
                    hid,
                    area=item["area"] if need_area else None,
                    layout=item["layout"] if need_layout else None,
                )
                stats["info_updated"] += 1
            print(f"  [已更新] houseId={hid} | " + " ; ".join(changes))
        except Exception as e:
            stats["failed"] += 1
            print(f"  [失败] houseId={hid} ({cur_name}): {e}")

    print("\n===== 同步完成汇总 =====")
    print(f"改名成功: {stats['renamed']} | 面积/户型更新: {stats['info_updated']} | 无需变更: {stats['unchanged']} | 未匹配: {stats['unmatched']} | 失败: {stats['failed']}")


if __name__ == "__main__":
    main()
