#!/usr/bin/env python3
"""
Phase 3: 规则校验与双引擎交付脚本（v1.6.1）
功能：
1. 读取 work/manifest.json、work/platform_config.json 与 work/batches/*.json（兼容 UTF-8 BOM）
2. 校验序号完整性、完成时间格式(YYYY-MM-DD且不晚于今天)、完成地点三级行政区划(省市区/直辖市区/不设区地级市与省直辖县级市)、标题长度与查重、各字段字数上下限、跨记录正文防抄袭雷同、以及占位脏词拦截
3. 引擎 A（纯标准库零依赖，100% 真单文件，按 platform_config.json 动态渲染适配全国各省）：
   - 缩略图 Base64 内嵌，单独移到桌面也能看图；STORAGE_KEY 路径哈希隔离绝不串号
   - 醒目蓝色「复制图片路径（传图用）」+ 4 步快捷传图步骤提示
   - 顶部吸顶导航栏醒目「✓ 标记本件已提交并跳下一件」主按钮，界面简洁无多余按钮
4. 引擎 B：自动生成半屏美化版「版权登记文案对应表.xlsx」（缺 openpyxl 时降级 CSV）
"""

from __future__ import annotations

import argparse
import base64
import csv
import datetime as dt
import difflib
import hashlib
import html
import json
import math
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


# 核心画面与过程字段：雷同或高度相似直接报错拦截，防止 AI 偷懒套模板
CORE_UNIQUE_FIELDS = {
    "作品简介",
    "创作起因",
    "具体过程",
    "创作过程",
    "创作过程说明",
    "创作说明书",
}

# 禁止混入“一键复制字段”的占位提醒词（应移至独立的「核对备注」字段）
PLACEHOLDER_REGEX = re.compile(
    r"(待核对|待确认|待补充|待修改|待填写|具体城市|具体位置|具体地点|具体店名|具体楼栋|XX省|XX市|请替换为|请填写)"
)


def configure_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def load_json(path: Path) -> Any:
    """读取 JSON，兼容 Windows 记事本/PowerShell 常见的 UTF-8 BOM。"""
    with path.open("r", encoding="utf-8-sig") as f:
        try:
            return json.load(f)
        except json.JSONDecodeError as exc:
            raise SystemExit(f"错误：{path} 不是合法 JSON（{exc}）。请检查批次文件是否被改坏。")


def cn_char_units(text: str) -> float:
    """按中文/全角计 1 单位、ASCII 半角计 0.5 单位计算，对齐“20 中文字 / 40 英文字”规则。"""
    total = 0.0
    for ch in text:
        total += 0.5 if ord(ch) < 128 else 1.0
    return total


def normalize_for_similarity(text: str) -> str:
    """去除空白与标点，用于判断多条文案是否套模板雷同。"""
    return re.sub(r"[\s，。！？、；：“”‘’（）()【】\[\],.!?;:'\"\-—_]+", "", text)


def natural_batch_sort(path: Path) -> List[Any]:
    return [int(p) if p.isdigit() else p.lower() for p in re.split(r"(\d+)", path.name)]


def load_batch_records(batches_dir: Path) -> List[Dict[str, Any]]:
    records: List[Dict[str, Any]] = []
    if not batches_dir.exists():
        return records

    for bf in sorted(batches_dir.glob("*.json"), key=natural_batch_sort):
        raw = load_json(bf)
        if isinstance(raw, list):
            records.extend(raw)
        elif isinstance(raw, dict) and isinstance(raw.get("items"), list):
            records.extend(raw["items"])
    return records


def check_location_admin_levels(loc: str) -> Optional[str]:
    """校验国内完成地点是否写全三级行政区划（普通省：省+市+区/县/县级市；直辖市：市+区/县），避免官网下拉框选不到区。"""
    text = loc.strip()
    if not text or text.startswith("海外"):
        return None
    # 直辖市：北京市/上海市/天津市/重庆市 + 区/县
    m_direct = re.match(r"^(北京市|上海市|天津市|重庆市)(.+)$", text)
    if m_direct:
        rest = m_direct.group(2)
        if not re.search(r"(区|县)", rest):
            return f"直辖市完成地点缺少「区/县」（当前 '{text}'），请补全如 '{m_direct.group(1)}XX区...' 方便官网下拉框选择"
        return None
    # 特别行政区
    if re.search(r"(香港|澳门)", text):
        return None
    # 不设区的地级市 & 常见省/自治区直辖县级行政区（无第三级区/县，避免误拦）
    no_third_level = (
        "东莞市", "中山市", "儋州市", "嘉峪关市",
        "仙桃市", "潜江市", "天门市", "神农架林区", "济源市",
        "五指山市", "琼海市", "文昌市", "万宁市", "东方市",
        "石河子市", "阿拉尔市", "图木舒克市", "五家渠市",
    )
    # 普通省 / 自治区：省/自治区 + 市/州/地区/盟 + 区/县/旗/县级市
    m_prov = re.search(r"(省|自治区)(.+)$", text)
    if not m_prov:
        return f"完成地点缺少「省/自治区/直辖市」（当前 '{text}'），请补全三级行政区划（省+市+区/县）方便官网选择"
    rest = m_prov.group(2)
    if any(rest.startswith(c) for c in no_third_level):
        return None
    m_pref = re.search(r"(市|自治州|地区|盟)(.+)$", rest)
    if not m_pref:
        return f"完成地点缺少「市/州/区县」（当前 '{text}'），请补全三级行政区划（省+市+区/县）"
    after_pref = m_pref.group(2)
    if not re.search(r"(?:区|县|旗|(?<![城超夜集菜])市)", after_pref):
        return f"完成地点缺少第三级「区/县/县级市」（当前 '{text}'），官网必填省市区三级下拉框，请补全具体区/县名称"
    return None


def check_date_valid(date_str: str, today: dt.date) -> Optional[str]:
    text = date_str.strip()
    if not text:
        return "完成时间为空，请补全 YYYY-MM-DD 格式日期"
    if not re.match(r"^\d{4}-\d{2}-\d{2}$", text):
        return f"完成时间格式不合规（当前 '{text}'，必须为 YYYY-MM-DD，如 2026-08-04）"
    try:
        parsed = dt.date.fromisoformat(text)
    except ValueError:
        return f"完成时间不是合法的日历日期：{text}"
    if parsed > today:
        return f"完成时间晚于今天（{text} > {today.isoformat()}），平台无法受理未来日期"
    return None


def validate_records(
    records: List[Dict[str, Any]],
    manifest_items: List[Dict[str, Any]],
    config: Dict[str, Any],
) -> Dict[str, Any]:
    errors: List[Dict[str, Any]] = []
    warnings: List[Dict[str, Any]] = []
    today = dt.date.today()

    expected_nums = [int(x["序号"]) for x in manifest_items] if manifest_items else []
    manifest_map = {int(m["序号"]): m for m in manifest_items}
    by_num: Dict[int, Dict[str, Any]] = {}
    dup_nums: List[int] = []

    for item in records:
        num = item.get("序号")
        if isinstance(num, bool) or not isinstance(num, int):
            if isinstance(num, bool):
                errors.append({"序号": num, "字段": "序号", "问题": "缺少合法整数序号"})
                continue
            try:
                num = int(num)
                item["序号"] = num
            except Exception:
                errors.append({"序号": num, "字段": "序号", "问题": "缺少合法整数序号"})
                continue
        if num in by_num:
            dup_nums.append(num)
        by_num[num] = item

    if dup_nums:
        errors.append({"序号": dup_nums, "字段": "序号", "问题": f"存在重复序号：{sorted(set(dup_nums))}"})

    if expected_nums:
        missing = [n for n in expected_nums if n not in by_num]
        if missing:
            errors.append(
                {
                    "序号": missing,
                    "字段": "序号",
                    "问题": f"缺少以下编号的文案：{'、'.join(str(n) for n in missing)}",
                }
            )
        extra = [n for n in by_num if n not in expected_nums]
        if extra:
            warnings.append(
                {
                    "序号": extra,
                    "字段": "序号",
                    "问题": f"存在照片清单外的编号：{'、'.join(str(n) for n in extra)}（可能是上一次的旧批次残留，请确认是否需要删掉）",
                }
            )

    sorted_items = [by_num[k] for k in sorted(by_num.keys())]
    title_max = float(config.get("title_max_cn_chars", 20))
    dup_title_allowed = bool(config.get("duplicate_title_allowed", False))
    fields_cfg = config.get("fields", [])

    seen_titles: Dict[str, int] = {}
    # 用于跨记录正文相似度/复读校验：{field_key: [(num, norm_text), ...]}
    field_norms: Dict[str, List[Tuple[int, str]]] = {f["key"]: [] for f in fields_cfg}

    for item in sorted_items:
        num = item["序号"]
        title = str(item.get("作品名称", "")).strip()
        if not title:
            errors.append({"序号": num, "字段": "作品名称", "问题": "作品名称为空"})
        else:
            units = cn_char_units(title)
            if units > title_max:
                errors.append(
                    {
                        "序号": num,
                        "字段": "作品名称",
                        "问题": f"作品名称过长（折合 {units:g} 中文字 > 上限 {title_max:g} 字）：{title}",
                    }
                )
            if not dup_title_allowed:
                if title in seen_titles:
                    errors.append(
                        {
                            "序号": num,
                            "字段": "作品名称",
                            "问题": f"作品名称与第 {seen_titles[title]} 条重复：{title}",
                        }
                    )
                else:
                    seen_titles[title] = num

        # 完成时间格式与合理性校验（若批次未填则尝试沿用 manifest 拍摄日期后再校验）
        m_info = manifest_map.get(num, {})
        date_val = str(item.get("完成时间") or m_info.get("拍摄日期") or "").strip()
        date_err = check_date_valid(date_val, today)
        if date_err:
            errors.append({"序号": num, "字段": "完成时间", "问题": date_err})
        elif m_info.get("日期来源") == "exif" and m_info.get("拍摄日期") and date_val != m_info.get("拍摄日期"):
            warnings.append(
                {
                    "序号": num,
                    "字段": "完成时间",
                    "问题": f"填写日期（{date_val}）与原图 EXIF 拍摄日期（{m_info['拍摄日期']}）不一致，请确认是否误改",
                }
            )

        loc_val = str(item.get("完成地点", "")).strip()
        if not loc_val:
            warnings.append({"序号": num, "字段": "完成地点", "问题": "完成地点为空"})
        else:
            pm = PLACEHOLDER_REGEX.search(loc_val)
            if pm:
                errors.append(
                    {
                        "序号": num,
                        "字段": "完成地点",
                        "问题": f"包含占位提醒词「{pm.group(1)}」，严禁写入要复制到官网的字段，请改为干净表述并将提醒移至独立的「核对备注」字段",
                    }
                )
            else:
                loc_err = check_location_admin_levels(loc_val)
                if loc_err:
                    errors.append({"序号": num, "字段": "完成地点", "问题": loc_err})

        if title:
            pm_t = PLACEHOLDER_REGEX.search(title)
            if pm_t:
                errors.append(
                    {
                        "序号": num,
                        "字段": "作品名称",
                        "问题": f"包含占位提醒词「{pm_t.group(1)}」，请改写为干净标题并将提醒移至「核对备注」字段",
                    }
                )

        for fcfg in fields_cfg:
            fkey = fcfg["key"]
            min_c = int(fcfg.get("min_chars", 0))
            max_c = int(fcfg.get("max_chars", 99999))
            val = str(item.get(fkey, "")).strip()
            length = len(val)
            pm_f = PLACEHOLDER_REGEX.search(val)
            if pm_f:
                errors.append(
                    {
                        "序号": num,
                        "字段": fkey,
                        "问题": f"包含占位提醒词「{pm_f.group(1)}」，请清理正文并将提醒移至独立的「核对备注」字段",
                    }
                )
            if length < min_c:
                errors.append(
                    {
                        "序号": num,
                        "字段": fkey,
                        "问题": f"字数不足（当前 {length} 字 < 要求 {min_c} 字）",
                    }
                )
            elif length > max_c:
                errors.append(
                    {
                        "序号": num,
                        "字段": fkey,
                        "问题": f"字数超出上限（当前 {length} 字 > 上限 {max_c} 字）",
                    }
                )
            if val:
                field_norms[fkey].append((num, normalize_for_similarity(val)))

    # 跨记录「防 AI 偷懒抄袭/套模板」校验
    for fcfg in fields_cfg:
        fkey = fcfg["key"]
        entries = field_norms.get(fkey, [])
        if len(entries) < 2:
            continue

        if fkey in CORE_UNIQUE_FIELDS:
            # 核心画面字段：完全重复或高度雷同（>=0.85）直接判错拦截
            flagged_nums = set()
            for i in range(len(entries)):
                num_a, text_a = entries[i]
                if not text_a or num_a in flagged_nums:
                    continue
                for j in range(i + 1, len(entries)):
                    num_b, text_b = entries[j]
                    if not text_b or num_b in flagged_nums:
                        continue
                    if text_a == text_b:
                        errors.append(
                            {
                                "序号": num_b,
                                "字段": fkey,
                                "问题": f"正文与第 {num_a} 条完全雷同（严禁套模板复制，请结合该照片实际画面重写）",
                            }
                        )
                        flagged_nums.add(num_b)
                    elif len(text_a) >= 20 and len(text_b) >= 20:
                        # 长度差异不大时再用 SequenceMatcher 检查高相似度，兼顾性能与精准度
                        len_ratio = min(len(text_a), len(text_b)) / max(len(text_a), len(text_b))
                        if len_ratio >= 0.78:
                            sm = difflib.SequenceMatcher(None, text_a, text_b)
                            if sm.real_quick_ratio() >= 0.85 and sm.quick_ratio() >= 0.85:
                                sim = sm.ratio()
                                if sim >= 0.85:
                                    errors.append(
                                        {
                                            "序号": num_b,
                                            "字段": fkey,
                                            "问题": f"正文与第 {num_a} 条高度雷同（相似度 {sim:.0%}），疑似套模板，请改写画面细节",
                                        }
                                    )
                                    flagged_nums.add(num_b)
        else:
            # 辅助声明字段（如作者身份/使用过程/独创性说明）：出现超过 3 条一模一样时发警告提醒变换句式
            counts: Dict[str, List[int]] = {}
            for num_i, txt_i in entries:
                counts.setdefault(txt_i, []).append(num_i)
            for txt_val, nums in counts.items():
                if len(nums) > 3:
                    warnings.append(
                        {
                            "序号": nums,
                            "字段": fkey,
                            "问题": f"第 {'/'.join(str(x) for x in nums[:5])}{'等' if len(nums) > 5 else ''} 共 {len(nums)} 条使用了完全相同的文案，建议适当变换句式",
                        }
                    )

    return {
        "checked_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "total_records": len(sorted_items),
        "error_count": len(errors),
        "warning_count": len(warnings),
        "errors": errors,
        "warnings": warnings,
        "sorted_items": sorted_items,
    }


def merge_with_manifest(
    sorted_items: List[Dict[str, Any]],
    manifest_items: List[Dict[str, Any]],
    config: Dict[str, Any],
    output_root: Path,
) -> List[Dict[str, Any]]:
    manifest_map = {int(m["序号"]): m for m in manifest_items}
    default_cat = config.get("work_category", "摄影作品")
    merged: List[Dict[str, Any]] = []

    for item in sorted_items:
        num = int(item["序号"])
        m = manifest_map.get(num, {})
        row = dict(item)
        row["照片文件名"] = row.get("照片文件名") or m.get("照片文件名") or f"{num:03d}.jpg"
        row["作品类别"] = row.get("作品类别") or default_cat
        row["完成时间"] = row.get("完成时间") or m.get("拍摄日期") or ""
        thumb_rel = m.get("缩略图路径") or m.get("输出路径") or f"成品照片/{row['照片文件名']}"
        photo_rel = m.get("输出路径") or f"成品照片/{row['照片文件名']}"
        row["_thumb_rel"] = thumb_rel
        row["_photo_rel"] = photo_rel
        photo_abs_path = (output_root / photo_rel).resolve()
        row["_photo_abs"] = str(photo_abs_path)
        row["_photo_dir_abs"] = str(photo_abs_path.parent)
        row["_size_kb"] = m.get("输出大小_KB", "")
        row["_date_source"] = m.get("日期来源", "")

        # 将缩略图编码为 Base64 Data URI 内嵌，保证 HTML 单独移走时依然能看图
        thumb_abs = output_root / thumb_rel
        if thumb_abs.exists() and thumb_abs.is_file():
            try:
                b64 = base64.b64encode(thumb_abs.read_bytes()).decode("ascii")
                row["_thumb_data"] = f"data:image/jpeg;base64,{b64}"
            except Exception:
                row["_thumb_data"] = ""
        else:
            row["_thumb_data"] = ""

        merged.append(row)
    return merged


def write_excel_or_csv(
    merged_items: List[Dict[str, Any]],
    config: Dict[str, Any],
    output_root: Path,
) -> Tuple[Path, str]:
    """生成开箱即用的半屏美化 Excel，缺 openpyxl 时降级 CSV，并自动清理另一种旧格式文件。"""
    fields_cfg = config.get("fields", [])
    preset_cols = config.get("excel_columns")

    if preset_cols:
        col_defs = list(preset_cols)
    else:
        col_defs = [
            {"key": "序号", "width": 6},
            {"key": "作品名称", "width": 16},
            {"key": "完成时间", "width": 12},
            {"key": "完成地点", "width": 24},
        ] + [{"key": f["key"], "width": 34} for f in fields_cfg]

    if any(str(it.get("核对备注", "")).strip() for it in merged_items) and all(c["key"] != "核对备注" for c in col_defs):
        col_defs.append({"key": "核对备注", "width": 26})

    min_len_map = {f["key"]: int(f.get("min_chars", 0)) for f in fields_cfg}
    xlsx_path = output_root / "版权登记文案对应表.xlsx"
    csv_path = output_root / "版权登记文案对应表.csv"

    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        headers = [c["key"] for c in col_defs]
        with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(headers)
            for item in merged_items:
                writer.writerow([item.get(h, "") for h in headers])
        if xlsx_path.exists():
            xlsx_path.unlink()
        return csv_path, "未安装 openpyxl，已自动降级导出 UTF-8 BOM CSV（Excel/WPS 可直接打开）"

    wb = Workbook()
    ws = wb.active
    ws.title = "版权登记文案"

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F2F6FC", end_color="F2F6FC", fill_type="solid")
    normal_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    warn_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    body_font = Font(name="微软雅黑", size=9.5, color="1F2329")
    thin_side = Side(style="thin", color="D0D7DE")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.row_dimensions[1].height = 26
    for c_idx, cdef in enumerate(col_defs, start=1):
        cell = ws.cell(row=1, column=c_idx, value=cdef["key"])
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
        ws.column_dimensions[get_column_letter(c_idx)].width = cdef.get("width", 28)

    for r_offset, item in enumerate(merged_items, start=2):
        is_zebra = (r_offset % 2 == 1)
        row_fill = zebra_fill if is_zebra else normal_fill
        max_lines = 2

        for c_idx, cdef in enumerate(col_defs, start=1):
            key = cdef["key"]
            val = item.get(key, "")
            cell = ws.cell(row=r_offset, column=c_idx, value=val)
            cell.font = body_font
            cell.border = cell_border

            if key in ("序号", "完成时间"):
                cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

            if key in min_len_map and len(str(val).strip()) < min_len_map[key]:
                cell.fill = warn_fill
            else:
                cell.fill = row_fill

            width = max(int(cdef.get("width", 24)), 8)
            est_lines = max(1, math.ceil(len(str(val)) / max(width * 0.52, 6)))
            max_lines = max(max_lines, est_lines)

        ws.row_dimensions[r_offset].height = min(max(24, max_lines * 14 + 8), 220)

    ws.freeze_panes = "A2"
    wb.save(xlsx_path)
    if csv_path.exists():
        csv_path.unlink()
    return xlsx_path, "已生成半屏优化版 Excel（窄列宽 + 隔行斑马纹 + 冻结首行）"


def generate_html_workbench(
    merged_items: List[Dict[str, Any]],
    config: Dict[str, Any],
    output_root: Path,
) -> Path:
    """生成 100% 真·单文件纯本地 HTML 登记工作台（内嵌缩略图 + 多项目路径哈希隔离）。"""
    payload = {
        "platform_name": config.get("platform_name", "版权登记工作台"),
        "work_category": config.get("work_category", "摄影作品"),
        "upload_hint": config.get("upload_hint", "点官网上传按钮 → 在文件弹窗直接 Ctrl+V 回车即可秒选对应照片"),
        "title_max_cn_chars": config.get("title_max_cn_chars", 20),
        "fields": config.get("fields", []),
        "items": merged_items,
    }
    data_json = (
        json.dumps(payload, ensure_ascii=False)
        .replace("</", "<\\/")
        .replace("\u2028", "\\u2028")
        .replace("\u2029", "\\u2029")
    )
    platform_title = html.escape(str(payload["platform_name"]))
    preset_slug = re.sub(r"[^a-zA-Z0-9]+", "_", str(config.get("preset_id", "default")))
    path_hash = hashlib.sha256(str(output_root.resolve()).lower().encode("utf-8")).hexdigest()[:8]
    storage_key = f"cpr_workbench_{preset_slug}_{path_hash}"

    html_doc = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>{platform_title} - 版权登记工作台</title>
<style>
  :root {{
    --bg: #f4f6f9;
    --card: #ffffff;
    --border: #dfe3ea;
    --text: #1f2329;
    --muted: #646a73;
    --primary: #2563eb;
    --primary-hover: #1d4ed8;
    --success: #16a34a;
    --warn: #d97706;
    --warn-bg: #fffbeb;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft YaHei", sans-serif;
    background: var(--bg);
    color: var(--text);
    font-size: 14px;
    line-height: 1.5;
  }}
  .topbar {{
    position: sticky;
    top: 0;
    z-index: 20;
    background: #ffffff;
    border-bottom: 1px solid var(--border);
    padding: 10px 14px;
    box-shadow: 0 2px 6px rgba(0,0,0,0.04);
  }}
  .topbar-row {{
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    align-items: center;
    justify-content: space-between;
  }}
  .title-wrap h1 {{
    margin: 0;
    font-size: 15px;
    font-weight: 700;
  }}
  .title-wrap .sub {{
    font-size: 12px;
    color: var(--muted);
  }}
  .progress-wrap {{
    display: flex;
    align-items: center;
    gap: 8px;
    font-size: 12px;
    font-weight: 600;
  }}
  .progress-bar {{
    width: 110px;
    height: 8px;
    background: #e5e7eb;
    border-radius: 999px;
    overflow: hidden;
  }}
  .progress-fill {{
    height: 100%;
    background: var(--success);
    width: 0%;
    transition: width 0.2s;
  }}
  .toolbar {{
    margin-top: 8px;
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
    align-items: center;
  }}
  .toolbar select, .toolbar input {{
    padding: 5px 8px;
    border: 1px solid var(--border);
    border-radius: 6px;
    font-size: 12px;
    background: #fff;
  }}
  .btn {{
    border: 1px solid var(--border);
    background: #fff;
    color: var(--text);
    padding: 5px 10px;
    border-radius: 6px;
    cursor: pointer;
    font-size: 12px;
    font-weight: 500;
    transition: all 0.15s;
  }}
  .btn:hover {{ background: #f1f5f9; }}
  .btn-primary {{
    background: var(--primary);
    border-color: var(--primary);
    color: #fff;
  }}
  .btn-primary:hover {{ background: var(--primary-hover); }}
  .btn-success {{
    background: var(--success);
    border-color: var(--success);
    color: #fff;
  }}
  .notice {{
    margin: 10px 14px 0;
    padding: 8px 12px;
    background: #eff6ff;
    border: 1px solid #bfdbfe;
    border-radius: 8px;
    font-size: 12px;
    color: #1e40af;
  }}
  .main {{
    padding: 10px 14px 28px;
    max-width: 980px;
    margin: 0 auto;
  }}
  .pills {{
    display: flex;
    flex-wrap: wrap;
    gap: 5px;
    max-height: 108px;
    overflow-y: auto;
    padding: 8px;
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 8px;
    margin-bottom: 10px;
  }}
  .pill {{
    padding: 3px 8px;
    border-radius: 999px;
    border: 1px solid var(--border);
    background: #f8fafc;
    font-size: 12px;
    cursor: pointer;
    user-select: none;
  }}
  .pill.active {{
    background: var(--primary);
    border-color: var(--primary);
    color: #fff;
    font-weight: 600;
  }}
  .pill.done {{
    border-color: #86efac;
    background: #f0fdf4;
    color: #166534;
  }}
  .pill.done.active {{
    background: var(--success);
    color: #fff;
  }}
  .hero-card {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 12px;
    display: flex;
    gap: 12px;
    align-items: flex-start;
    margin-bottom: 10px;
  }}
  .thumb-box {{
    width: 178px;
    flex-shrink: 0;
    text-align: center;
  }}
  .thumb-box img {{
    width: 178px;
    height: 120px;
    object-fit: cover;
    border-radius: 6px;
    border: 1px solid var(--border);
    cursor: zoom-in;
    background: #e5e7eb;
  }}
  .file-badge {{
    margin-top: 6px;
    padding: 6px;
    background: #f1f5f9;
    border-radius: 6px;
    font-size: 12px;
    display: flex;
    flex-direction: column;
    gap: 5px;
  }}
  .file-badge-top {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-weight: 700;
  }}
  .upload-tip {{
    margin-top: 6px;
    font-size: 11.5px;
    color: #1e3a8a;
    background: #eff6ff;
    border: 1.5px solid #93c5fd;
    border-radius: 6px;
    padding: 6px 8px;
    text-align: left;
    line-height: 1.45;
  }}
  .upload-tip strong {{
    display: block;
    color: #1d4ed8;
    margin-bottom: 2px;
  }}
  .btn-submit-main {{
    background: var(--primary);
    border-color: var(--primary);
    color: #fff;
    padding: 6px 14px;
    font-size: 13px;
    font-weight: 700;
    border-radius: 7px;
  }}
  .btn-submit-main:hover {{ background: var(--primary-hover); }}
  .btn-submit-main.done {{
    background: var(--success);
    border-color: var(--success);
  }}
  .btn-subtle {{
    color: var(--muted);
    font-size: 11px;
    padding: 4px 8px;
  }}
  .meta-grid {{
    flex: 1;
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
    gap: 8px;
  }}
  .field-card {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 10px 12px;
    margin-bottom: 8px;
  }}
  .field-card.warn {{
    border-color: #f59e0b;
    background: var(--warn-bg);
  }}
  .field-head {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    margin-bottom: 6px;
  }}
  .field-title {{
    font-weight: 600;
    font-size: 13px;
  }}
  .field-meta {{
    font-size: 11px;
    color: var(--muted);
    margin-left: 6px;
  }}
  .field-meta.bad {{ color: var(--warn); font-weight: 600; }}
  .copy-btn {{
    padding: 4px 12px;
    font-size: 12px;
    border-radius: 6px;
    border: 1px solid #cbd5e1;
    background: #f8fafc;
    cursor: pointer;
    font-weight: 600;
    flex-shrink: 0;
  }}
  .copy-btn:hover {{ background: #e2e8f0; }}
  .copy-btn.copied, .btn.copied {{
    background: var(--success);
    border-color: var(--success);
    color: #fff;
  }}
  textarea, input.inline-input {{
    width: 100%;
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 7px 9px;
    font-family: inherit;
    font-size: 13px;
    color: var(--text);
    background: #fff;
    resize: vertical;
  }}
  textarea:focus, input.inline-input:focus {{
    outline: 2px solid rgba(37, 99, 235, 0.2);
    border-color: var(--primary);
  }}
  .status-strip {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 6px 12px;
    margin-bottom: 10px;
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 8px;
    font-size: 12.5px;
    color: var(--muted);
    font-weight: 600;
  }}
  .modal {{
    display: none;
    position: fixed;
    inset: 0;
    background: rgba(0,0,0,0.75);
    z-index: 50;
    justify-content: center;
    align-items: center;
    padding: 16px;
  }}
  .modal.open {{ display: flex; }}
  .modal img {{
    max-width: 95vw;
    max-height: 92vh;
    border-radius: 8px;
    background: #fff;
  }}
  .pill.has-note {{
    border-color: #f59e0b;
  }}
  .review-banner {{
    margin-bottom: 10px;
    padding: 8px 12px;
    background: #fffbeb;
    border: 1px solid #fcd34d;
    border-radius: 8px;
    font-size: 12px;
    color: #92400e;
  }}
</style>
</head>
<body>
  <div class="topbar">
    <div class="topbar-row">
      <div class="title-wrap">
        <h1 id="platformTitle">{platform_title}</h1>
        <div class="sub">建议左半屏打开本工作台，右半屏打开登记官网；支持当场微调错字并一键复制</div>
      </div>
      <div class="progress-wrap">
        <span id="progressText">0 / 0</span>
        <div class="progress-bar"><div class="progress-fill" id="progressFill"></div></div>
      </div>
    </div>
    <div class="toolbar">
      <select id="filterSelect">
        <option value="all">全部作品</option>
        <option value="todo">仅看未提交</option>
        <option value="done">仅看已提交</option>
        <option value="review">仅看有核对提醒</option>
      </select>
      <input id="searchInput" type="text" placeholder="搜索编号/名称/地点..." style="width:150px;" />
      <button class="btn" id="prevBtn">← 上一件</button>
      <button class="btn" id="nextBtn">下一件 →</button>
      <button class="btn btn-submit-main" id="topSubmitBtn">✓ 标记已提交并跳下一件</button>
      <button class="btn btn-subtle" id="resetBtn" title="清除浏览器本地记录" style="margin-left:auto;">重置进度</button>
    </div>
  </div>

  <div class="notice">
    <strong>快捷传图（4步）：</strong>① 点下方蓝按钮<strong>「复制图片路径」</strong> → ② 官网点上传弹出选文件框 → ③ 在弹窗里<strong>先按 <code>Ctrl+V</code> 粘贴</strong> → ④ <strong>再按 <code>回车</code></strong> 完成上传。<em>（如需一键复制路径，请保持本 HTML 与 <code>成品照片/</code> 在同一文件夹内。）</em>
  </div>

  <div class="main">
    <div class="pills" id="pillList"></div>
    <div class="status-strip" id="statusStrip"></div>
    <div id="workArea"></div>
  </div>

  <div class="modal" id="imgModal" onclick="this.classList.remove('open')">
    <img id="modalImg" src="" alt="大图预览" />
  </div>

<script>
const APP_DATA = {data_json};
const STORAGE_KEY = "{storage_key}";

let state = {{
  currentIndex: 0,
  submitted: {{}},
  edits: {{}}
}};

try {{
  const saved = localStorage.getItem(STORAGE_KEY);
  if (saved) {{
    const parsed = JSON.parse(saved);
    state = Object.assign(state, parsed);
  }}
}} catch (e) {{}}

function saveState() {{
  try {{
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  }} catch (e) {{}}
}}

function cnUnits(str) {{
  let u = 0;
  for (const ch of String(str || "")) {{
    u += ch.charCodeAt(0) < 128 ? 0.5 : 1.0;
  }}
  return u;
}}

function getVal(item, key) {{
  const idx = String(item["序号"]);
  if (state.edits[idx] && Object.prototype.hasOwnProperty.call(state.edits[idx], key)) {{
    return state.edits[idx][key];
  }}
  return item[key] ?? "";
}}

function setVal(item, key, value) {{
  const idx = String(item["序号"]);
  if (!state.edits[idx]) state.edits[idx] = {{}};
  state.edits[idx][key] = value;
  saveState();
}}

function copyText(text, btn) {{
  const finish = () => {{
    const old = btn.dataset.orig || btn.textContent;
    btn.dataset.orig = old;
    btn.textContent = "✓ 已复制";
    btn.classList.add("copied");
    setTimeout(() => {{
      btn.textContent = old;
      btn.classList.remove("copied");
    }}, 1600);
  }};

  if (navigator.clipboard && window.isSecureContext) {{
    navigator.clipboard.writeText(text).then(finish).catch(() => fallbackCopy(text, finish));
  }} else {{
    fallbackCopy(text, finish);
  }}
}}

function resolveLivePhotoPath(item, dirOnly = false) {{
  // 优先按当前 file:// 真实路径动态拼接（哪怕用户把整个输出文件夹拷到桌面/别处也能 100% 准确！）
  let rel = String(item["_photo_rel"] || ("成品照片/" + item["照片文件名"]));
  while (rel.startsWith("/")) rel = rel.slice(1);
  if (window.location.protocol === "file:") {{
    try {{
      let p = decodeURIComponent(window.location.pathname || "");
      const isWin = p.length >= 3 && p[0] === "/" && p[2] === ":";
      if (isWin) {{
        p = p.slice(1);
      }}
      const lastSlash = p.lastIndexOf("/");
      if (lastSlash > 0) {{
        const baseDir = p.slice(0, lastSlash);
        const relClean = dirOnly ? rel.slice(0, Math.max(rel.lastIndexOf("/"), 0)) : rel;
        const joined = relClean ? (baseDir + "/" + relClean) : baseDir;
        return isWin ? joined.split("/").join(String.fromCharCode(92)) : joined;
      }}
    }} catch (e) {{}}
  }}
  return dirOnly ? (item["_photo_dir_abs"] || "") : (item["_photo_abs"] || item["照片文件名"]);
}}

function fallbackCopy(text, cb) {{
  const ta = document.createElement("textarea");
  ta.value = text;
  ta.style.position = "fixed";
  ta.style.left = "-9999px";
  document.body.appendChild(ta);
  ta.select();
  try {{ document.execCommand("copy"); }} catch (e) {{}}
  document.body.removeChild(ta);
  cb();
}}

function getFilteredIndices() {{
  const filter = document.getElementById("filterSelect").value;
  const kw = document.getElementById("searchInput").value.trim().toLowerCase();
  const indices = [];
  APP_DATA.items.forEach((item, i) => {{
    const isDone = !!state.submitted[String(item["序号"])];
    const hasNote = !!String(item["核对备注"] || "").trim();
    if (filter === "todo" && isDone) return;
    if (filter === "done" && !isDone) return;
    if (filter === "review" && !hasNote) return;
    if (kw) {{
      const hay = [
        item["序号"],
        item["照片文件名"],
        getVal(item, "作品名称"),
        getVal(item, "完成地点"),
        item["核对备注"] || ""
      ].join(" ").toLowerCase();
      if (!hay.includes(kw)) return;
    }}
    indices.push(i);
  }});
  return indices;
}}

function renderProgress() {{
  const total = APP_DATA.items.length;
  const doneCount = APP_DATA.items.filter(it => !!state.submitted[String(it["序号"])]).length;
  document.getElementById("progressText").textContent = `${{doneCount}} / ${{total}} 已提交`;
  const pct = total ? Math.round((doneCount / total) * 100) : 0;
  document.getElementById("progressFill").style.width = `${{pct}}%`;
}}

function renderPills(filtered) {{
  const pillList = document.getElementById("pillList");
  pillList.innerHTML = "";
  filtered.forEach((idx) => {{
    const item = APP_DATA.items[idx];
    const done = !!state.submitted[String(item["序号"])];
    const hasNote = !!String(item["核对备注"] || "").trim();
    const pill = document.createElement("button");
    pill.className = "pill" + (done ? " done" : "") + (hasNote ? " has-note" : "") + (idx === state.currentIndex ? " active" : "");
    pill.textContent = (done ? "✓ " : (hasNote ? "• " : "")) + String(item["序号"]).padStart(3, "0");
    pill.onclick = () => {{
      state.currentIndex = idx;
      saveState();
      render();
    }};
    pillList.appendChild(pill);
  }});
}}

function createFieldCard(item, key, label, opts = {{}}) {{
  const val = String(getVal(item, key));
  const minChars = opts.minChars || 0;
  const maxChars = opts.maxChars || 0;
  const maxUnits = opts.maxUnits || 0;
  const rows = opts.rows || 3;

  const card = document.createElement("div");
  card.className = "field-card";

  const head = document.createElement("div");
  head.className = "field-head";

  const left = document.createElement("div");
  const titleSpan = document.createElement("span");
  titleSpan.className = "field-title";
  titleSpan.textContent = label;
  const metaSpan = document.createElement("span");
  metaSpan.className = "field-meta";
  left.appendChild(titleSpan);
  left.appendChild(metaSpan);

  const btn = document.createElement("button");
  btn.className = "copy-btn";
  btn.textContent = "复制";

  head.appendChild(left);
  head.appendChild(btn);
  card.appendChild(head);

  const input = opts.singleLine ? document.createElement("input") : document.createElement("textarea");
  if (opts.singleLine) {{
    input.type = "text";
    input.className = "inline-input";
  }} else {{
    input.rows = rows;
  }}
  input.value = val;

  function refreshMeta() {{
    const cur = input.value;
    if (maxUnits > 0) {{
      const u = cnUnits(cur);
      const bad = !cur.trim() || u > maxUnits;
      metaSpan.textContent = `折合 ${{u}} / ${{maxUnits}} 中文字`;
      metaSpan.className = "field-meta" + (bad ? " bad" : "");
      card.classList.toggle("warn", bad);
    }} else if (minChars > 0 || maxChars > 0) {{
      const len = cur.trim().length;
      const tooShort = minChars > 0 && len < minChars;
      const tooLong = maxChars > 0 && len > maxChars;
      const bad = tooShort || tooLong;
      if (tooLong) {{
        metaSpan.textContent = `${{len}} 字（超出上限 ${{maxChars}} 字）`;
      }} else if (minChars > 0 && maxChars > 0) {{
        metaSpan.textContent = `${{len}} / ${{maxChars}} 字（要求 ≥${{minChars}} 字）`;
      }} else if (minChars > 0) {{
        metaSpan.textContent = `${{len}} 字（要求 ≥${{minChars}} 字）`;
      }} else {{
        metaSpan.textContent = `${{len}} / ${{maxChars}} 字`;
      }}
      metaSpan.className = "field-meta" + (bad ? " bad" : "");
      card.classList.toggle("warn", bad);
    }} else {{
      metaSpan.textContent = `${{cur.trim().length}} 字`;
    }}
  }}

  input.addEventListener("input", () => {{
    setVal(item, key, input.value);
    refreshMeta();
  }});
  btn.onclick = () => copyText(input.value, btn);

  refreshMeta();
  card.appendChild(input);
  return card;
}}

function render() {{
  renderProgress();
  const filtered = getFilteredIndices();
  if (filtered.length === 0) {{
    renderPills([]);
    document.getElementById("statusStrip").textContent = "当前无匹配作品";
    document.getElementById("workArea").innerHTML = `<div class="field-card">没有匹配筛选条件的作品。</div>`;
    const topSubmitBtn = document.getElementById("topSubmitBtn");
    if (topSubmitBtn) {{
      topSubmitBtn.disabled = true;
      topSubmitBtn.style.opacity = "0.5";
      topSubmitBtn.textContent = "当前无待操作作品";
      topSubmitBtn.onclick = null;
    }}
    return;
  }}
  if (!filtered.includes(state.currentIndex)) {{
    state.currentIndex = filtered[0];
  }}
  renderPills(filtered);

  const item = APP_DATA.items[state.currentIndex];
  const isDone = !!state.submitted[String(item["序号"])];
  const statusStrip = document.getElementById("statusStrip");
  statusStrip.innerHTML = `<span>当前第 <b>${{item["序号"]}}</b> 件 / 共 <b>${{APP_DATA.items.length}}</b> 件</span><span style="color:${{isDone ? '#16a34a' : '#646a73'}}">${{isDone ? '✓ 本件已标记提交' : '待提交'}}</span>`;
  const workArea = document.getElementById("workArea");
  workArea.innerHTML = "";

  const hero = document.createElement("div");
  hero.className = "hero-card";

  const thumbBox = document.createElement("div");
  thumbBox.className = "thumb-box";
  const img = document.createElement("img");
  // 优先使用内嵌 Base64 缩略图（单文件移动后也能看），无则回退相对路径
  img.src = item["_thumb_data"] || item["_thumb_rel"];
  img.onerror = () => {{
    if (item["_thumb_rel"] && img.src !== item["_thumb_rel"]) {{
      img.src = item["_thumb_rel"];
    }}
  }};
  img.alt = item["照片文件名"];
  img.title = "点击查看大图";
  img.onclick = () => {{
    const modalImg = document.getElementById("modalImg");
    modalImg.onerror = () => {{
      if (item["_thumb_data"]) modalImg.src = item["_thumb_data"];
    }};
    modalImg.src = item["_photo_rel"] || item["_thumb_data"] || item["_thumb_rel"];
    document.getElementById("imgModal").classList.add("open");
  }};

  const fbadge = document.createElement("div");
  fbadge.className = "file-badge";

  const ftop = document.createElement("div");
  ftop.className = "file-badge-top";
  const ftext = document.createElement("span");
  ftext.textContent = `照片: ${{item["照片文件名"]}}`;
  const fsize = document.createElement("span");
  fsize.style.cssText = "font-size:11px;font-weight:400;color:#646a73;";
  fsize.textContent = `${{item["_size_kb"] || "-"}} KB`;
  ftop.appendChild(ftext);
  ftop.appendChild(fsize);

  const pathCopyBtn = document.createElement("button");
  pathCopyBtn.className = "btn btn-primary";
  pathCopyBtn.style.cssText = "width:100%;padding:7px 8px;font-size:12.5px;font-weight:700;";
  pathCopyBtn.textContent = "复制图片路径（传图用）";
  pathCopyBtn.title = resolveLivePhotoPath(item, false);
  pathCopyBtn.onclick = () => copyText(resolveLivePhotoPath(item, false), pathCopyBtn);

  fbadge.appendChild(ftop);
  fbadge.appendChild(pathCopyBtn);

  const uploadTip = document.createElement("div");
  uploadTip.className = "upload-tip";
  const hintStr = (APP_DATA.upload_hint || "官网点上传按钮弹出选文件框").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  uploadTip.innerHTML = `<strong>怎么传这张图（4步）：</strong>1. 点上方蓝按钮复制路径<br/>2. ${{hintStr}}<br/>3. 弹窗里<b>先按 Ctrl+V</b> 粘贴<br/>4. <b>再按回车键</b>完成上传`;

  thumbBox.appendChild(img);
  thumbBox.appendChild(fbadge);
  thumbBox.appendChild(uploadTip);
  hero.appendChild(thumbBox);

  const metaGrid = document.createElement("div");
  metaGrid.className = "meta-grid";
  metaGrid.appendChild(createFieldCard(item, "作品名称", "作品名称", {{ singleLine: true, maxUnits: APP_DATA.title_max_cn_chars }}));
  metaGrid.appendChild(createFieldCard(item, "完成时间", "完成时间（YYYY-MM-DD）", {{ singleLine: true }}));
  metaGrid.appendChild(createFieldCard(item, "完成地点", "完成地点", {{ singleLine: true }}));
  hero.appendChild(metaGrid);
  workArea.appendChild(hero);

  const reviewNote = String(item["核对备注"] || "").trim();
  if (reviewNote) {{
    const banner = document.createElement("div");
    banner.className = "review-banner";
    banner.innerHTML = `<strong>⚠ 核对提醒（不会混入复制内容）：</strong>` + reviewNote.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    workArea.appendChild(banner);
  }}

  APP_DATA.fields.forEach((f) => {{
    const groupHint = f.group ? `[${{f.group}}] ` : "";
    workArea.appendChild(createFieldCard(item, f.key, `${{groupHint}}${{f.label || f.key}}`, {{
      minChars: f.min_chars || 0,
      maxChars: f.max_chars || 0,
      rows: 3
    }}));
  }});

  function toggleCurrentSubmitted() {{
    const k = String(item["序号"]);
    if (state.submitted[k]) {{
      delete state.submitted[k];
      saveState();
      render();
    }} else {{
      state.submitted[k] = true;
      const pos = filtered.indexOf(state.currentIndex);
      if (pos >= 0 && pos + 1 < filtered.length) {{
        state.currentIndex = filtered[pos + 1];
      }}
      saveState();
      render();
      window.scrollTo({{ top: 0, behavior: "smooth" }});
    }}
  }}

  // 同步更新顶部导航栏的醒目主按钮（底部不再重复放置悬浮条）
  const topSubmitBtn = document.getElementById("topSubmitBtn");
  if (topSubmitBtn) {{
    topSubmitBtn.disabled = false;
    topSubmitBtn.style.opacity = "1";
    topSubmitBtn.className = "btn btn-submit-main" + (isDone ? " done" : "");
    topSubmitBtn.textContent = isDone ? "✓ 本件已提交（点此取消）" : "✓ 标记本件已提交并跳下一件";
    topSubmitBtn.onclick = toggleCurrentSubmitted;
  }}
}}

document.getElementById("filterSelect").onchange = render;
document.getElementById("searchInput").oninput = render;
document.getElementById("prevBtn").onclick = () => {{
  const filtered = getFilteredIndices();
  const pos = filtered.indexOf(state.currentIndex);
  if (pos > 0) {{
    state.currentIndex = filtered[pos - 1];
    saveState();
    render();
  }}
}};
document.getElementById("nextBtn").onclick = () => {{
  const filtered = getFilteredIndices();
  const pos = filtered.indexOf(state.currentIndex);
  if (pos >= 0 && pos + 1 < filtered.length) {{
    state.currentIndex = filtered[pos + 1];
    saveState();
    render();
  }}
}};
document.getElementById("resetBtn").onclick = () => {{
  if (confirm("确定清除浏览器保存的已提交标记和临时修改吗？（原文件不受影响）")) {{
    localStorage.removeItem(STORAGE_KEY);
    state = {{ currentIndex: 0, submitted: {{}}, edits: {{}} }};
    render();
  }}
}};

render();
</script>
</body>
</html>
"""

    html_path = output_root / "登记工作台.html"
    with html_path.open("w", encoding="utf-8") as f:
        f.write(html_doc)
    return html_path


def main() -> int:
    configure_stdio()

    parser = argparse.ArgumentParser(description="版权登记规则校验与双引擎输出脚本")
    parser.add_argument("--work", required=True, help="工作根目录路径（包含 work/ 子目录）")
    parser.add_argument("--config", default="", help="平台配置文件路径（默认读取 work/platform_config.json）")
    parser.add_argument("--preset", default="hebei_photo", help="兜底预设 ID")
    parser.add_argument(
        "--force-output",
        "--allow-warnings",
        dest="force_output",
        action="store_true",
        help="存在校验错误时仍强制生成输出文件（不建议）",
    )
    args = parser.parse_args()

    output_root = Path(args.work).expanduser().resolve()
    work_dir = output_root / "work"
    batches_dir = work_dir / "batches"

    config_path = Path(args.config).expanduser().resolve() if args.config else (work_dir / "platform_config.json")
    if config_path.exists():
        config = load_json(config_path)
    else:
        presets_file = Path(__file__).resolve().parent.parent / "references" / "platform_presets.json"
        presets = load_json(presets_file).get("presets", {})
        config = presets.get(args.preset) or next(iter(presets.values()))

    manifest_path = work_dir / "manifest.json"
    manifest_items = load_json(manifest_path).get("items", []) if manifest_path.exists() else []
    records = load_batch_records(batches_dir)

    if not records:
        print(f"错误：未在 {batches_dir} 下找到任何批次 JSON 文案文件。", file=sys.stderr)
        return 1

    report = validate_records(records, manifest_items, config)
    report_to_save = {k: v for k, v in report.items() if k != "sorted_items"}
    report_path = work_dir / "校验报告.json"
    with report_path.open("w", encoding="utf-8") as f:
        json.dump(report_to_save, f, ensure_ascii=False, indent=2)

    print(
        f"校验完成：共检查 {report['total_records']} 条记录，"
        f"错误 {report['error_count']} 处，警告 {report['warning_count']} 处。"
    )
    if report["warnings"]:
        print("=== 校验提醒（不阻断生成，但建议核对）===")
        for w in report["warnings"][:15]:
            print(f"  - 第 {w['序号']} 条 [{w['字段']}]: {w['问题']}")
    if report["errors"]:
        print("=== 校验错误详情（前 20 条）===")
        for err in report["errors"][:20]:
            print(f"  - 第 {err['序号']} 条 [{err['字段']}]: {err['问题']}")
        if not args.force_output:
            print(f"已中止交付生成，请先修复上述错误（详见 {report_path}）。", file=sys.stderr)
            stale_left = [
                p.name
                for p in (
                    output_root / "登记工作台.html",
                    output_root / "版权登记文案对应表.xlsx",
                    output_root / "版权登记文案对应表.csv",
                )
                if p.exists()
            ]
            if stale_left:
                print(
                    f"提醒：目录里还留着上次生成的 {'、'.join(stale_left)}，它不是这次的数据，别直接拿去提交。",
                    file=sys.stderr,
                )
            return 1

    merged = merge_with_manifest(report["sorted_items"], manifest_items, config, output_root)
    table_path, table_msg = write_excel_or_csv(merged, config, output_root)
    html_path = generate_html_workbench(merged, config, output_root)

    print(f"交付物 1（表格）：{table_path} —— {table_msg}")
    print(f"交付物 2（工作台）：{html_path} —— 100% 真·单文件（缩略图已内嵌），直接浏览器打开即可左半屏一键复制")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
