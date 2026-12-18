#!/usr/bin/env python3
"""
Phase 1: 摄影作品批处理脚本（v1.6.1）
功能：
1. 自动过滤手机截图、过小杂图及实况动态视频（绝不悄悄混入凑数，不误杀 wx_camera 实拍）
2. 优先提取原始 EXIF 拍摄时间，并将拍摄日期与 Orientation=1 真实写回输出 JPG
3. 支持 HEIC/PNG/BMP/WEBP 转标准 RGB JPEG，自动纠正 EXIF 旋转方向
4. 按目标省份配置双向控制文件体积（既支持河北 >=2MB 扩容，也支持外省 <=5MB 压缩），防止纯色图无限放大
5. [v1.3 新增] 支持 --append 增量补图：保留已有 001~N 编号和旧批次文案不动，只给新图顺延编号
6. [v1.3 新增] 支持 --rotate 006:180,002:90 单张快速转正（同步更新缩略图与 manifest.json）
7. [v1.3 新增] 批量缺失 EXIF 预警（提醒微信普通发图丢日期，给出无损导图建议）
"""

from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import math
import os
import re
import shutil
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple


SUPPORTED_IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".heic", ".heif"}
LIVE_VIDEO_EXTS = {".mp4", ".mov"}
# 注意：不包含 wx_camera，避免误杀微信相机实拍照片
SCREENSHOT_KEYWORDS = (
    "screenshot",
    "screen_shot",
    "screen-shot",
    "截屏",
    "截图",
    "录屏",
)
MAX_EXPAND_EDGE = 8000


def configure_stdio() -> None:
    """尽量将标准输出切换为 UTF-8，避免 Windows 终端编码报错。"""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def read_json_file(path: Path) -> Any:
    """读取 JSON，兼容 Windows 记事本/PowerShell 常见的 UTF-8 BOM。"""
    with path.open("r", encoding="utf-8-sig") as f:
        try:
            return json.load(f)
        except json.JSONDecodeError as exc:
            print(f"错误：{path} 不是合法 JSON（{exc}）。请检查是否被改坏或少了括号。", file=sys.stderr)
            raise SystemExit(2)


def file_sha256_short(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()[:12]


def load_config(config_path: Optional[Path], preset_id: str) -> Dict[str, Any]:
    """加载用户自定义配置文件或内置平台预设。"""
    if config_path and config_path.exists():
        data = read_json_file(config_path)
        if "presets" in data:
            return data["presets"].get(preset_id) or next(iter(data["presets"].values()))
        return data

    default_presets_file = Path(__file__).resolve().parent.parent / "references" / "platform_presets.json"
    if default_presets_file.exists():
        presets = read_json_file(default_presets_file).get("presets", {})
        if preset_id in presets:
            return presets[preset_id]
        if presets:
            return next(iter(presets.values()))

    return {
        "preset_id": "hebei_photo",
        "platform_name": "默认摄影作品登记配置",
        "work_category": "摄影作品",
        "min_size_mb": 2.0,
        "max_size_mb": 20.0,
        "output_format": "jpg",
        "title_max_cn_chars": 20,
    }


def init_imaging():
    """检测 Pillow 与可选 pillow-heif 依赖，缺失时给出清晰中文指引。"""
    try:
        from PIL import ExifTags, Image, ImageOps
    except ImportError:
        print("错误：当前 Python 环境缺少图片处理库 Pillow。", file=sys.stderr)
        print("请执行以下命令安装后重试：", file=sys.stderr)
        print("  pip install pillow pillow-heif", file=sys.stderr)
        sys.exit(2)

    heif_ready = False
    try:
        import pillow_heif

        pillow_heif.register_heif_opener()
        heif_ready = True
    except ImportError:
        heif_ready = False

    return Image, ImageOps, ExifTags, heif_ready


def is_screenshot_name(filename: str) -> bool:
    lower = filename.lower()
    return any(kw in lower for kw in SCREENSHOT_KEYWORDS)


def parse_exif_date(raw_value: Any) -> Optional[str]:
    if not raw_value:
        return None
    if isinstance(raw_value, bytes):
        raw_value = raw_value.decode("utf-8", errors="ignore")
    text = str(raw_value).strip()
    m = re.search(r"(\d{4})[:\-/](\d{1,2})[:\-/](\d{1,2})", text)
    if not m:
        return None
    year, month, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if 1990 <= year <= 2100:
        try:
            return dt.date(year, month, day).isoformat()
        except ValueError:
            return None
    return None


def extract_capture_info(img: Any, source_path: Path) -> Tuple[str, str, Optional[str]]:
    """
    提取拍摄日期、来源，以及用于写回输出 JPG 的原始 EXIF 时间串（YYYY:MM:DD HH:MM:SS）。
    """
    try:
        exif = img.getexif()
        if exif:
            candidates: List[Any] = []
            if hasattr(exif, "get_ifd"):
                sub_ifd = exif.get_ifd(0x8769)
                if sub_ifd:
                    candidates.extend([sub_ifd.get(36867), sub_ifd.get(36868)])
            candidates.extend([exif.get(36867), exif.get(36868), exif.get(306)])

            for raw_val in candidates:
                parsed = parse_exif_date(raw_val)
                if parsed:
                    if isinstance(raw_val, bytes):
                        raw_str = raw_val.decode("utf-8", errors="ignore").strip()
                    else:
                        raw_str = str(raw_val).strip()
                    if re.match(r"^\d{4}:\d{2}:\d{2}\s+\d{2}:\d{2}:\d{2}$", raw_str):
                        raw_exif_dt = raw_str
                    else:
                        raw_exif_dt = parsed.replace("-", ":") + " 12:00:00"
                    return parsed, "exif", raw_exif_dt
    except Exception:
        pass

    fname_match = re.search(r"(20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])", source_path.name)
    if fname_match:
        try:
            d_str = dt.date(int(fname_match.group(1)), int(fname_match.group(2)), int(fname_match.group(3))).isoformat()
            return d_str, "filename_date", None
        except ValueError:
            pass

    mtime = dt.datetime.fromtimestamp(source_path.stat().st_mtime)
    return mtime.strftime("%Y-%m-%d"), "file_mtime", None


def build_output_exif_bytes(Image_mod: Any, raw_exif_dt: Optional[str]) -> Optional[bytes]:
    """构造干净的输出 EXIF：固定 Orientation=1，并在原图有 EXIF 时间时写回拍摄时间标签。"""
    try:
        exif = Image_mod.Exif()
        exif[274] = 1  # Orientation = 1（方向已纠正）
        if raw_exif_dt:
            exif[306] = raw_exif_dt    # DateTime (IFD0)
            exif[36867] = raw_exif_dt  # DateTimeOriginal
            exif[36868] = raw_exif_dt  # DateTimeDigitized
        return exif.tobytes()
    except Exception:
        return None


def to_rgb_image(img: Any, ImageOps_mod: Any, Image_mod: Any) -> Any:
    """纠正方向并转换为纯 RGB 模式（解决透明 PNG / P 模式无法保存为 JPEG 的问题）。"""
    img = ImageOps_mod.exif_transpose(img)
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        bg = Image_mod.new("RGB", img.size, (255, 255, 255))
        rgba = img.convert("RGBA")
        bg.paste(rgba, mask=rgba.split()[-1])
        return bg
    if img.mode != "RGB":
        return img.convert("RGB")
    return img


def save_jpeg_with_size_bounds(
    rgb_img: Any,
    output_path: Path,
    min_bytes: int,
    max_bytes: int,
    Image_mod: Any,
    exif_bytes: Optional[bytes] = None,
) -> Tuple[int, Tuple[int, int], str]:
    """将图片保存为 JPEG（写回 EXIF），并控制在 [min_bytes, max_bytes] 区间内。"""
    current = rgb_img
    action_note = "standard_save"

    def save_once(im: Any, quality: int, subsampling: int = 2) -> int:
        save_kwargs: Dict[str, Any] = {
            "format": "JPEG",
            "quality": quality,
            "subsampling": subsampling,
            "optimize": False,
        }
        if exif_bytes:
            save_kwargs["exif"] = exif_bytes
        im.save(output_path, **save_kwargs)
        return output_path.stat().st_size

    size = save_once(current, quality=95, subsampling=2)

    if min_bytes > 0 and size < min_bytes:
        action_note = "upscaled_to_min_size"
        for q, sub in ((97, 1), (99, 0), (100, 0)):
            size = save_once(current, quality=q, subsampling=sub)
            if size >= min_bytes:
                break

        attempts = 0
        while size < min_bytes and attempts < 6:
            attempts += 1
            ratio = math.sqrt(min_bytes / max(size, 1))
            scale = max(1.08, min(ratio * 1.06, 2.0))
            new_w = max(1, int(current.width * scale))
            new_h = max(1, int(current.height * scale))
            if new_w > MAX_EXPAND_EDGE or new_h > MAX_EXPAND_EDGE:
                action_note = "upscale_capped_at_8000px"
                break
            current = current.resize((new_w, new_h), Image_mod.Resampling.LANCZOS)
            size = save_once(current, quality=100, subsampling=0)

    if max_bytes > 0 and size > max_bytes:
        action_note = "compressed_to_max_size"
        for q in (92, 88, 84, 80, 75, 70):
            size = save_once(current, quality=q, subsampling=2)
            if size <= max_bytes:
                break

        attempts = 0
        while size > max_bytes and attempts < 6:
            attempts += 1
            ratio = math.sqrt(max_bytes / max(size, 1))
            scale = min(0.9, max(ratio * 0.94, 0.45))
            new_w = max(400, int(current.width * scale))
            new_h = max(400, int(current.height * scale))
            current = current.resize((new_w, new_h), Image_mod.Resampling.LANCZOS)
            size = save_once(current, quality=85, subsampling=2)

    return size, current.size, action_note


def save_thumbnail(rgb_img: Any, thumb_path: Path, Image_mod: Any, max_edge: int = 480) -> None:
    thumb = rgb_img.copy()
    thumb.thumbnail((max_edge, max_edge), Image_mod.Resampling.LANCZOS)
    thumb.save(thumb_path, format="JPEG", quality=80, optimize=True)


def natural_sort_key(path: Path) -> List[Any]:
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", path.name)]


def resolve_processed_dir(output_root: Path, existing_only: bool = False) -> Path:
    """新项目统一使用中文目录「成品照片」，旧项目若已有 processed_photos 则平滑兼容。"""
    cn_dir = output_root / "成品照片"
    legacy_dir = output_root / "processed_photos"
    if existing_only:
        if cn_dir.exists():
            return cn_dir
        if legacy_dir.exists():
            return legacy_dir
        return cn_dir
    if legacy_dir.exists() and not cn_dir.exists():
        return legacy_dir
    return cn_dir


def handle_rotate_mode(
    output_root: Path,
    rotate_spec: str,
    config_path: Optional[Path],
    preset_id: str,
) -> int:
    """原地顺时针旋转指定编号成品图，并同步刷新缩略图与 manifest.json。"""
    Image_mod, ImageOps_mod, _, _ = init_imaging()
    work_dir = output_root / "work"
    processed_dir = resolve_processed_dir(output_root, existing_only=True)
    thumbs_dir = work_dir / "thumbs"
    manifest_path = work_dir / "manifest.json"
    active_cfg_path = config_path if (config_path and config_path.exists()) else (work_dir / "platform_config.json")
    config = load_config(active_cfg_path if active_cfg_path.exists() else None, preset_id)

    min_bytes = int(float(config.get("min_size_mb", 0)) * 1024 * 1024)
    # 留出 +5% 安全缓冲（如要求 >=2.0MB 时目标扩至 ~2.10MB），避免 2.01MB 压线被个别平台卡死
    target_min_bytes = int(min_bytes * 1.05) if min_bytes > 0 else 0
    max_bytes = int(float(config.get("max_size_mb", 0)) * 1024 * 1024)
    if max_bytes > 0 and target_min_bytes > max_bytes:
        target_min_bytes = min_bytes

    tasks: List[Tuple[int, int]] = []
    for token in re.split(r"[,，;\s]+", rotate_spec.strip()):
        if not token:
            continue
        m = re.match(r"^(\d+):(\d+)$", token)
        if not m:
            print(f"错误：旋转参数格式不正确 '{token}'，应为如 006:180,002:90（顺时针角度 90/180/270）。", file=sys.stderr)
            return 1
        num = int(m.group(1))
        deg = int(m.group(2)) % 360
        if deg not in (90, 180, 270):
            print(f"错误：编号 {num:03d} 的旋转角度 {deg} 不支持，仅支持顺时针 90 / 180 / 270。", file=sys.stderr)
            return 1
        tasks.append((num, deg))

    if not tasks:
        print("错误：未解析到任何有效旋转任务。", file=sys.stderr)
        return 1

    manifest = read_json_file(manifest_path) if manifest_path.exists() else None
    item_map = {int(it["序号"]): it for it in manifest.get("items", [])} if manifest else {}

    transpose_map = {
        90: Image_mod.Transpose.ROTATE_270,   # Pillow ROTATE_270 = 顺时针 90°
        180: Image_mod.Transpose.ROTATE_180,
        270: Image_mod.Transpose.ROTATE_90,   # Pillow ROTATE_90 = 顺时针 270°
    }

    for num, deg in tasks:
        fname = f"{num:03d}.jpg"
        photo_path = processed_dir / fname
        thumb_path = thumbs_dir / fname
        if not photo_path.exists():
            print(f"错误：找不到待旋转成品图：{photo_path}", file=sys.stderr)
            return 1

        with Image_mod.open(photo_path) as im:
            _, _, raw_exif_dt = extract_capture_info(im, photo_path)
            rgb = to_rgb_image(im, ImageOps_mod, Image_mod)
            rotated = rgb.transpose(transpose_map[deg])

        exif_bytes = build_output_exif_bytes(Image_mod, raw_exif_dt)
        out_size, final_dims, action_note = save_jpeg_with_size_bounds(
            rotated, photo_path, target_min_bytes, max_bytes, Image_mod, exif_bytes=exif_bytes
        )
        thumbs_dir.mkdir(parents=True, exist_ok=True)
        save_thumbnail(rotated, thumb_path, Image_mod)

        size_ok = (min_bytes == 0 or out_size >= min_bytes) and (max_bytes == 0 or out_size <= max_bytes)
        if num in item_map:
            item_map[num]["宽"] = final_dims[0]
            item_map[num]["高"] = final_dims[1]
            item_map[num]["输出大小_KB"] = round(out_size / 1024, 1)
            item_map[num]["体积达标"] = size_ok
            item_map[num]["处理动作"] = f"rotated_{deg}deg_{action_note}"

        print(f"已顺时针旋转 {fname} {deg}° -> 新尺寸 {final_dims[0]}x{final_dims[1]}，大小 {out_size/1024:.1f}KB，缩略图已同步刷新。")

    if manifest is not None:
        manifest["updated_at"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with manifest_path.open("w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=2)
    print("提示：图片已转正。请重新运行 build_outputs.py 刷新工作台网页里的内嵌缩略图。")
    return 0


def write_report(
    report_path: Path,
    manifest: Dict[str, Any],
    processed_dir: Path,
    live_videos_ignored: int,
    non_image_ignored: int,
    archived_notes: List[str],
    archive_dir: Path,
    png_no_exif_alerts: List[str],
    undersized: List[str],
    missing_exif_warning: bool,
    append_added_names: Optional[List[str]] = None,
) -> None:
    manifest_items = manifest.get("items", [])
    skipped = manifest.get("skipped", [])
    report_lines = [
        f"批处理完成时间：{manifest.get('updated_at') or manifest['generated_at']}",
        f"目标平台：{manifest['platform_name']}",
        f"体积规则：{manifest['min_size_mb']} MB ~ {manifest['max_size_mb']} MB",
        f"累计有效照片：{len(manifest_items)} 张（输出至 {processed_dir}）",
        f"跳过/忽略：{len(skipped)} 项（本次实况/视频 {live_videos_ignored} 项，非图片文件 {non_image_ignored} 个）",
    ]
    if append_added_names is not None:
        report_lines.append(f"本次增量追加：{len(append_added_names)} 张（{'、'.join(append_added_names)}）")
    if missing_exif_warning:
        report_lines.extend(
            [
                "",
                "【重要提示：绝大多数照片缺少相机 EXIF 拍摄时间】",
                "常见原因：通过微信直接发送图片（即使勾选原图也会抹掉拍摄时间与方向）。",
                "建议：如需保留真实日期，请改用 QQ 传原文件 / 照片打包 ZIP 发微信 / 网盘 / 隔空投送 / 数据线导出；",
                "如不方便重导，请在 Phase 2 告知 AI 大致拍摄时间段，或提交前在工作台微调日期。",
            ]
        )
    report_lines.extend(["", "序号\t新文件名\t原文件名\t大小(KB)\t拍摄日期(来源)\tEXIF写回"])
    for item in manifest_items:
        report_lines.append(
            f"{item['序号']}\t{item['照片文件名']}\t{item['原始文件名']}\t"
            f"{item['输出大小_KB']}\t{item['拍摄日期']}({item['日期来源']})\t{'是' if item.get('EXIF已写回') else '否'}"
        )
    if archived_notes:
        report_lines.extend(["", "=== 已归档的上次残留 ==="])
        report_lines.append(f"以下内容已移动到 {archive_dir}：")
        for note in archived_notes:
            report_lines.append(f"- {note}")
    if png_no_exif_alerts:
        report_lines.extend(["", "=== 无 EXIF 的 PNG 提醒（请人工确认非手机截屏）==="])
        for p_name in png_no_exif_alerts:
            report_lines.append(f"- {p_name}")
    if undersized:
        report_lines.extend(["", "=== 体积未达标（请人工处理或换更丰富的原图）==="])
        for u in undersized:
            report_lines.append(f"- {u}")
    if skipped:
        report_lines.extend(["", "=== 已跳过文件清单 ==="])
        for s in skipped:
            report_lines.append(f"- {s['file']}: {s['reason']}")

    with report_path.open("w", encoding="utf-8") as f:
        f.write("\n".join(report_lines))


def main() -> int:
    configure_stdio()

    parser = argparse.ArgumentParser(description="版权登记摄影作品批处理脚本（v1.6.1）")
    parser.add_argument("--input", default="", help="原始照片所在目录路径（仅执行 --rotate 时可省略）")
    parser.add_argument("--output", required=True, help="工作输出目录路径（将生成 成品照片/ 与 work/）")
    parser.add_argument("--config", default="", help="平台规则配置文件路径（默认读取内置河北预设或已有生效规则）")
    parser.add_argument("--preset", default="hebei_photo", help="当未传自定义 config 时使用的预设 ID")
    parser.add_argument("--append", action="store_true", help="增量追加模式：保留已有编号与文案，仅将新增照片顺延追加编号")
    parser.add_argument("--rotate", default="", help="单张顺时针转正模式，如 006:180,002:90（同步刷新缩略图与清单）")
    parser.add_argument("--include-screenshots", action="store_true", help="默认跳过截图，传入此参数则保留大于阈值的截图")
    parser.add_argument("--recursive", action="store_true", help="递归扫描子文件夹（手机相册按日期分文件夹时使用）")
    parser.add_argument("--min-source-kb", type=int, default=80, help="过滤小于该体积(KB)的缩略图/图标干扰项，默认 80KB")
    parser.add_argument("--limit", type=int, default=0, help="最多处理张数（0 表示不限制）")
    args = parser.parse_args()

    output_root = Path(args.output).expanduser().resolve()
    config_path = Path(args.config).expanduser().resolve() if args.config else None

    # 快捷单张旋转模式
    if args.rotate.strip():
        return handle_rotate_mode(output_root, args.rotate, config_path, args.preset)

    if not args.input:
        print("错误：请提供 --input <原始照片目录>（或使用 --rotate 006:180 执行单张转正）。", file=sys.stderr)
        return 1

    input_dir = Path(args.input).expanduser().resolve()
    if not input_dir.exists() or not input_dir.is_dir():
        print(f"错误：输入目录不存在或不是文件夹：{input_dir}", file=sys.stderr)
        return 1

    Image_mod, ImageOps_mod, _, heif_ready = init_imaging()

    processed_dir = resolve_processed_dir(output_root, existing_only=args.append)
    work_dir = output_root / "work"
    thumbs_dir = work_dir / "thumbs"
    batches_dir = work_dir / "batches"
    manifest_path = work_dir / "manifest.json"
    active_config_path = work_dir / "platform_config.json"

    for d in (processed_dir, work_dir, thumbs_dir, batches_dir):
        d.mkdir(parents=True, exist_ok=True)

    existing_manifest: Optional[Dict[str, Any]] = None
    existing_items: List[Dict[str, Any]] = []
    seen_hashes: Set[str] = set()
    legacy_seen_names: Set[str] = set()
    archived_notes: List[str] = []
    archive_dir = work_dir / "archive" / dt.datetime.now().strftime("%Y%m%d_%H%M%S")

    if args.append and manifest_path.exists():
        # 增量追加模式：优先沿用当前项目的生效配置，绝不清空旧图与旧文案
        if config_path and config_path.exists():
            config = load_config(config_path, args.preset)
        elif active_config_path.exists():
            config = load_config(active_config_path, args.preset)
        else:
            config = load_config(None, args.preset)

        existing_manifest = read_json_file(manifest_path)
        existing_items = list(existing_manifest.get("items", []))
        for it in existing_items:
            if it.get("源图SHA256"):
                seen_hashes.add(str(it["源图SHA256"]))
            elif it.get("原始文件名"):
                # 仅对缺少 SHA256 的历史清单兜底按路径名去重，避免误杀不同子文件夹里同名的不同照片
                legacy_seen_names.add(str(it["原始文件名"]))
        seq = max((int(it["序号"]) for it in existing_items), default=0)
    else:
        config = load_config(config_path, args.preset)
        seq = 0
        # 全量模式：清理上次残留，把旧批次和旧交付物归档，防止串图
        for stale in list(processed_dir.glob("*")) + list(thumbs_dir.glob("*")):
            if stale.is_file():
                stale.unlink()
        for stale_file in (
            output_root / "登记工作台.html",
            output_root / "版权登记文案对应表.xlsx",
            output_root / "版权登记文案对应表.csv",
        ):
            if stale_file.exists():
                archive_dir.mkdir(parents=True, exist_ok=True)
                shutil.move(str(stale_file), str(archive_dir / stale_file.name))
                archived_notes.append(stale_file.name)
        if batches_dir.exists() and any(batches_dir.iterdir()):
            archive_dir.mkdir(parents=True, exist_ok=True)
            shutil.move(str(batches_dir), str(archive_dir / "batches"))
            archived_notes.append(f"batches/（{len(list((archive_dir / 'batches').glob('*.json')))} 个旧批次文件）")
        batches_dir.mkdir(parents=True, exist_ok=True)

        old_preset = ""
        if active_config_path.exists():
            try:
                old_preset = str(read_json_file(active_config_path).get("preset_id", ""))
            except SystemExit:
                old_preset = ""
        with active_config_path.open("w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
        new_preset = str(config.get("preset_id", ""))
        if old_preset and new_preset and old_preset != new_preset:
            print(f"提示：生效规则已从「{old_preset}」切换为「{new_preset}」，work/platform_config.json 已同步更新。")

    min_bytes = int(float(config.get("min_size_mb", 0)) * 1024 * 1024)
    # 留出 +5% 安全缓冲（如要求 >=2.0MB 时目标扩至 ~2.10MB），避免 2.01MB 压线被个别平台卡死
    target_min_bytes = int(min_bytes * 1.05) if min_bytes > 0 else 0
    max_bytes = int(float(config.get("max_size_mb", 0)) * 1024 * 1024)
    if max_bytes > 0 and target_min_bytes > max_bytes:
        target_min_bytes = min_bytes

    all_entries: List[Path] = []
    ignored_dirs: List[Path] = []
    output_is_inside_input = False
    try:
        output_root.relative_to(input_dir)
        output_is_inside_input = True
    except ValueError:
        output_is_inside_input = False
    internal_dir_names = {"成品照片", "processed_photos", "work"}

    def _is_internal_output(p: Path) -> bool:
        if not output_is_inside_input:
            return False
        rp = p.resolve()
        if output_root != input_dir:
            try:
                rp.relative_to(output_root)
                return True
            except ValueError:
                return False
        try:
            rel_parts = rp.relative_to(input_dir).parts
            return bool(rel_parts) and rel_parts[0] in internal_dir_names
        except ValueError:
            return False

    if args.recursive:
        all_entries = sorted(
            (p for p in input_dir.rglob("*") if p.is_file() and not _is_internal_output(p)),
            key=lambda p: [
                int(part) if part.isdigit() else part.lower()
                for part in re.split(r"(\d+)", str(p.relative_to(input_dir)).replace("\\", "/"))
            ],
        )
    else:
        for entry in sorted(input_dir.iterdir(), key=natural_sort_key):
            if entry.is_dir():
                if not _is_internal_output(entry):
                    ignored_dirs.append(entry)
                continue
            all_entries.append(entry)

    valid_files: List[Tuple[Path, str]] = []
    skipped: List[Dict[str, str]] = list(existing_manifest.get("skipped", [])) if (args.append and existing_manifest) else []
    skipped_keys: Set[Tuple[str, str]] = {(s.get("file", ""), s.get("reason", "")) for s in skipped}

    def add_skipped(file_name: str, reason: str) -> None:
        key = (file_name, reason)
        if key not in skipped_keys:
            skipped_keys.add(key)
            skipped.append({"file": file_name, "reason": reason})
    live_videos_ignored = 0
    heic_missing_lib = 0
    non_image_ignored = 0
    already_existing_skipped = 0

    for d_ in ignored_dirs:
        add_skipped(
            d_.name + "/",
            "子文件夹未处理（手机相册导出常见；如需包含请加 --recursive 重新运行）",
        )

    for entry in all_entries:
        display_name = str(entry.relative_to(input_dir)).replace("\\", "/") if args.recursive else entry.name
        ext = entry.suffix.lower()
        if ext in LIVE_VIDEO_EXTS:
            live_videos_ignored += 1
            add_skipped(display_name, "实况照片动态视频或普通视频（已忽略）")
            continue

        if ext not in SUPPORTED_IMAGE_EXTS:
            non_image_ignored += 1
            continue

        if ext in (".heic", ".heif") and not heif_ready:
            heic_missing_lib += 1
            add_skipped(display_name, "未安装 pillow-heif，无法读取 HEIC（可执行 pip install pillow-heif）")
            continue

        if not args.include_screenshots and is_screenshot_name(entry.name):
            add_skipped(display_name, "疑似手机截图/截屏（默认过滤以防非原创驳回）")
            continue

        src_size = entry.stat().st_size
        if src_size < args.min_source_kb * 1024:
            add_skipped(display_name, f"原图过小（{src_size/1024:.1f}KB < {args.min_source_kb}KB，疑似缓存缩略图）")
            continue

        src_hash = file_sha256_short(entry)
        if args.append and existing_manifest is not None:
            if src_hash in seen_hashes or display_name in legacy_seen_names:
                already_existing_skipped += 1
                continue

        valid_files.append((entry, src_hash))

    if args.limit > 0:
        valid_files = valid_files[: args.limit]

    if not valid_files:
        if args.append and existing_items:
            print(
                f"增量检查完成：输入目录中没有新的有效照片需要追加（已保留现有 {len(existing_items)} 张，跳过已处理 {already_existing_skipped} 张）。"
            )
            return 0
        print("未发现符合条件的有效照片。请检查输入目录或过滤报告。", file=sys.stderr)
        if heic_missing_lib > 0:
            print(f"提示：目录中有 {heic_missing_lib} 张 HEIC 照片因缺少 pillow-heif 被跳过。", file=sys.stderr)
        return 1

    new_items: List[Dict[str, Any]] = []
    undersized: List[str] = []
    png_no_exif_alerts: List[str] = list(existing_manifest.get("png_no_exif_alerts", [])) if existing_manifest else []

    for src_path, src_hash in valid_files:
        rel_src = str(src_path.relative_to(input_dir)).replace("\\", "/") if args.recursive else src_path.name
        next_seq = seq + 1
        out_name = f"{next_seq:03d}.jpg"
        out_path = processed_dir / out_name
        thumb_path = thumbs_dir / out_name
        try:
            with Image_mod.open(src_path) as im:
                capture_date, date_source, raw_exif_dt = extract_capture_info(im, src_path)
                if src_path.suffix.lower() == ".png" and date_source != "exif" and rel_src not in png_no_exif_alerts:
                    png_no_exif_alerts.append(rel_src)

                rgb = to_rgb_image(im, ImageOps_mod, Image_mod)
                save_thumbnail(rgb, thumb_path, Image_mod)
                exif_bytes = build_output_exif_bytes(Image_mod, raw_exif_dt)
                out_size, final_dims, action_note = save_jpeg_with_size_bounds(
                    rgb, out_path, target_min_bytes, max_bytes, Image_mod, exif_bytes=exif_bytes
                )

            seq = next_seq
            size_ok = (min_bytes == 0 or out_size >= min_bytes) and (max_bytes == 0 or out_size <= max_bytes)
            if not size_ok:
                undersized.append(
                    f"{out_name}（{out_size / 1024:.0f}KB，要求 {min_bytes / 1024:.0f}~{max_bytes / 1024:.0f}KB，动作：{action_note}）"
                )

            new_items.append(
                {
                    "序号": seq,
                    "照片文件名": out_name,
                    "原始文件名": rel_src,
                    "源图SHA256": src_hash,
                    "输出路径": os.path.relpath(out_path, output_root).replace("\\", "/"),
                    "缩略图路径": os.path.relpath(thumb_path, output_root).replace("\\", "/"),
                    "输出大小_KB": round(out_size / 1024, 1),
                    "宽": final_dims[0],
                    "高": final_dims[1],
                    "拍摄日期": capture_date,
                    "日期来源": date_source,
                    "EXIF已写回": bool(raw_exif_dt),
                    "处理动作": action_note,
                    "体积达标": size_ok,
                }
            )
            seen_hashes.add(src_hash)
        except Exception as exc:
            for partial in (out_path, thumb_path):
                if partial.exists():
                    try:
                        partial.unlink()
                    except OSError:
                        pass
            add_skipped(rel_src, f"读取或转换异常：{exc}")

    all_items = existing_items + new_items
    if len(new_items) == 0 and len(existing_items) == 0:
        print("错误：所有待处理图片均转换失败（0 张成功），请检查图片是否损坏。", file=sys.stderr)
        return 1

    mtime_count = sum(1 for it in all_items if it.get("日期来源") == "file_mtime")
    missing_exif_warning = bool(all_items) and (mtime_count / len(all_items) >= 0.8)

    now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    manifest = {
        "generated_at": existing_manifest.get("generated_at", now_str) if existing_manifest else now_str,
        "updated_at": now_str,
        "platform_name": config.get("platform_name", ""),
        "work_category": config.get("work_category", "摄影作品"),
        "min_size_mb": config.get("min_size_mb", 0),
        "max_size_mb": config.get("max_size_mb", 0),
        "total_processed": len(all_items),
        "total_skipped": len(skipped),
        "missing_exif_warning": missing_exif_warning,
        "items": all_items,
        "skipped": skipped,
        "png_no_exif_alerts": png_no_exif_alerts,
    }

    with manifest_path.open("w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)

    report_path = work_dir / "处理报告.txt"
    added_names = [it["照片文件名"] for it in new_items] if (args.append and existing_manifest is not None) else None
    write_report(
        report_path=report_path,
        manifest=manifest,
        processed_dir=processed_dir,
        live_videos_ignored=live_videos_ignored,
        non_image_ignored=non_image_ignored,
        archived_notes=archived_notes,
        archive_dir=archive_dir,
        png_no_exif_alerts=png_no_exif_alerts,
        undersized=undersized,
        missing_exif_warning=missing_exif_warning,
        append_added_names=added_names,
    )

    if added_names is not None:
        print(
            f"增量追加完成：新增 {len(added_names)} 张（{'、'.join(added_names)}），"
            f"原有 {len(existing_items)} 张编号与文案均未改动，当前累计 {len(all_items)} 张。"
        )
    else:
        print(f"批处理完成：共输出 {len(all_items)} 张合规照片，跳过 {len(skipped)} 项。")

    if archived_notes:
        print(f"已把上次残留（{'、'.join(archived_notes)}）移入 {archive_dir}。")
    if missing_exif_warning:
        print(
            "提示：检测到绝大多数照片缺少相机 EXIF 拍摄时间（常见于微信直接发图），"
            "建议改用 QQ 原文件/压缩包/网盘/数据线导出，或在 Phase 2 告知大致拍摄时间段。"
        )
    if png_no_exif_alerts:
        print(f"提醒：有 {len(png_no_exif_alerts)} 张无相机 EXIF 的 PNG 图片已保留，请确认非手机截屏。")
    if undersized:
        print(f"注意：有 {len(undersized)} 张体积未落进要求区间，详见处理报告。")
    if heic_missing_lib > 0:
        print(f"提醒：有 {heic_missing_lib} 张 HEIC 照片因未安装 pillow-heif 被跳过，如需转换请先运行 pip install pillow-heif。")
    print(f"清单文件：{manifest_path}")
    print(f"可读报告：{report_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
