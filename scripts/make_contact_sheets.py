#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从参考视频按固定间隔抽帧，生成带时间戳的高清 Contact Sheet 拼版图。

用法::

    python scripts/make_contact_sheets.py \\
        --video reference.mp4 \\
        --out work/contact_sheets \\
        --interval 2.0 --cols 4 --rows 4

输出的每张拼版包含 ``cols * rows`` 张缩略帧，每帧左下角标注时间码。
当帧数超过单张容量时会自动拆成多张，文件名按 ``_01``、``_02`` 递增。

依赖: opencv-python-headless、Pillow。
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

# 单帧缩略图尺寸（16:9）
CELL_W = 640
CELL_H = 360
GAP = 14
CANVAS_BG = (18, 19, 22)
CELL_BG = (8, 9, 11)
LABEL_BG = (12, 13, 16)
LABEL_FG = (245, 245, 245)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="从视频按间隔抽帧，生成带时间戳标签的高清 Contact Sheet。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
        epilog=(
            "示例：\n"
            "  python scripts/make_contact_sheets.py --video ref.mp4 --out work/sheets\n"
            "  python scripts/make_contact_sheets.py --video ref.mp4 --out work/sheets/ref.png \\\n"
            "      --interval 1.5 --cols 3 --rows 3\n\n"
            "说明：--out 以 .png 结尾时视为输出文件前缀，多张时自动加 _01/_02；\n"
            "      否则视为输出目录，文件名为 sheet_01.png、sheet_02.png …"
        ),
    )
    parser.add_argument("--video", required=True, help="参考视频路径（mp4/mov/mkv/avi/webm 等 OpenCV 可读格式）")
    parser.add_argument("--out", required=True, help="输出目录，或以 .png 结尾的输出文件前缀")
    parser.add_argument("--interval", type=float, default=2.0, help="抽帧间隔（秒），必须 > 0")
    parser.add_argument("--cols", type=int, default=4, help="每张拼版的列数，必须 >= 1")
    parser.add_argument("--rows", type=int, default=4, help="每张拼版的行数，必须 >= 1")
    parser.add_argument("--cell-width", type=int, default=CELL_W, help="单帧缩略图宽度（像素）")
    parser.add_argument("--cell-height", type=int, default=CELL_H, help="单帧缩略图高度（像素）")
    return parser


def _load_pillow():
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError as exc:  # pragma: no cover - 环境相关
        raise SystemExit("缺少 Pillow，请先执行: python -m pip install Pillow") from exc
    return Image, ImageDraw, ImageFont


def _load_cv2():
    try:
        import cv2
    except ImportError as exc:  # pragma: no cover - 环境相关
        raise SystemExit(
            "缺少 opencv-python-headless，请先执行: python -m pip install opencv-python-headless"
        ) from exc
    return cv2


def _load_font(size: int):
    Image, _, ImageFont = _load_pillow()
    candidates = [
        "C:/Windows/Fonts/consolab.ttf",
        "C:/Windows/Fonts/consola.ttf",
        "C:/Windows/Fonts/arialbd.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                continue
    return ImageFont.load_default()


def format_timestamp(seconds: float) -> str:
    """把秒格式化为 MM:SS.s 或 HH:MM:SS.s。"""
    seconds = max(0.0, float(seconds))
    hours = int(seconds // 3600)
    minutes = int((seconds % 3600) // 60)
    secs = seconds % 60
    if hours > 0:
        return f"{hours:02d}:{minutes:02d}:{secs:04.1f}"
    return f"{minutes:02d}:{secs:04.1f}"


def _extract_frames(video_path: Path, interval: float, cv2, Image):
    """返回 [(PIL.Image, timestamp_text), ...]。"""
    cap = cv2.VideoCapture(str(video_path))
    if not cap.isOpened():
        raise RuntimeError(f"无法打开视频: {video_path}")

    frames: List[Tuple[object, str]] = []
    try:
        fps = float(cap.get(cv2.CAP_PROP_FPS) or 0.0)
        frame_count = int(cap.get(cv2.CAP_PROP_FRAME_COUNT) or 0)
        duration = (frame_count / fps) if (fps > 0 and frame_count > 0) else 0.0

        if fps > 0 and duration > 0:
            times = []
            t = 0.0
            # 保留末尾前的一帧；至少抽一帧
            limit = max(duration - 0.05, 0.0)
            while t <= limit or not times:
                times.append(t)
                t += interval

            last_idx = max(frame_count - 1, 0)
            for t in times:
                idx = min(int(round(t * fps)), last_idx)
                cap.set(cv2.CAP_PROP_POS_FRAMES, idx)
                ok, frame = cap.read()
                if not ok and idx > 0:
                    cap.set(cv2.CAP_PROP_POS_FRAMES, max(idx - 1, 0))
                    ok, frame = cap.read()
                if not ok or frame is None:
                    continue
                rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                frames.append((Image.fromarray(rgb), format_timestamp(t)))
        else:
            # 元数据不可靠时：顺序读取并按帧步长抽样
            step = max(1, int(round((fps if fps > 0 else 25.0) * interval)))
            idx = 0
            while True:
                ok, frame = cap.read()
                if not ok or frame is None:
                    break
                if idx % step == 0:
                    ts = (idx / fps) if fps > 0 else (idx / max(fps, 25.0))
                    rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                    frames.append((Image.fromarray(rgb), format_timestamp(ts)))
                idx += 1
    finally:
        cap.release()

    if not frames:
        raise RuntimeError(f"未从视频中抽取到任何帧: {video_path}")
    return frames


def _fit_contain(img, target_w: int, target_h: int, Image):
    """等比缩放到目标框内，不拉伸。"""
    src_w, src_h = img.size
    if src_w <= 0 or src_h <= 0:
        return img
    scale = min(target_w / src_w, target_h / src_h)
    new_w = max(1, int(round(src_w * scale)))
    new_h = max(1, int(round(src_h * scale)))
    resample = getattr(getattr(Image, "Resampling", Image), "LANCZOS", Image.LANCZOS)
    return img.resize((new_w, new_h), resample)


def _compose_sheet(
    items: Sequence[Tuple[object, str]],
    cols: int,
    rows: int,
    cell_w: int,
    cell_h: int,
    sheet_index: int,
):
    Image, ImageDraw, ImageFont = _load_pillow()
    gap = GAP
    canvas_w = cols * cell_w + (cols + 1) * gap
    canvas_h = rows * cell_h + (rows + 1) * gap
    canvas = Image.new("RGB", (canvas_w, canvas_h), CANVAS_BG)
    draw = ImageDraw.Draw(canvas)

    font_size = max(14, int(cell_h * 0.055))
    font = _load_font(font_size)

    for i, (img, label) in enumerate(items):
        row = i // cols
        col = i % cols
        x = gap + col * (cell_w + gap)
        y = gap + row * (cell_h + gap)

        # 单元格底
        draw.rectangle([x, y, x + cell_w - 1, y + cell_h - 1], fill=CELL_BG)

        thumb = _fit_contain(img, cell_w, cell_h, Image)
        tx = x + (cell_w - thumb.width) // 2
        ty = y + (cell_h - thumb.height) // 2
        canvas.paste(thumb, (tx, ty))

        # 左下角时间戳胶囊
        pad_x = max(8, cell_w // 80)
        pad_y = max(5, cell_h // 120)
        bbox = draw.textbbox((0, 0), label, font=font)
        text_w = bbox[2] - bbox[0]
        text_h = bbox[3] - bbox[1]
        pill_w = text_w + pad_x * 2
        pill_h = text_h + pad_y * 2
        px = x + gap // 2
        py = y + cell_h - pill_h - gap // 2
        radius = max(3, pill_h // 4)
        draw.rounded_rectangle(
            [px, py, px + pill_w, py + pill_h],
            radius=radius,
            fill=LABEL_BG,
        )
        draw.text(
            (px + pad_x - bbox[0], py + pad_y - bbox[1]),
            label,
            font=font,
            fill=LABEL_FG,
        )

    # 右下角标注拼版序号
    tag = f"SHEET {sheet_index:02d}"
    tag_font = _load_font(max(12, int(cell_h * 0.045)))
    tb = draw.textbbox((0, 0), tag, font=tag_font)
    draw.text(
        (canvas_w - (tb[2] - tb[0]) - gap * 2, canvas_h - (tb[3] - tb[1]) - gap),
        tag,
        font=tag_font,
        fill=(150, 155, 165),
    )
    return canvas


def _resolve_outputs(out_arg: str, count: int) -> List[Path]:
    out = Path(out_arg)
    if out.suffix.lower() == ".png":
        parent = out.parent if str(out.parent) else Path(".")
        parent.mkdir(parents=True, exist_ok=True)
        stem = out.stem
        return [parent / f"{stem}_{i:02d}.png" for i in range(1, count + 1)]
    out.mkdir(parents=True, exist_ok=True)
    return [out / f"sheet_{i:02d}.png" for i in range(1, count + 1)]


def run(args: argparse.Namespace) -> int:
    if args.interval <= 0:
        raise ValueError("--interval 必须大于 0")
    if args.cols < 1 or args.rows < 1:
        raise ValueError("--cols 与 --rows 必须 >= 1")
    if args.cell_width < 64 or args.cell_height < 64:
        raise ValueError("--cell-width 与 --cell-height 必须 >= 64")

    video_path = Path(args.video).expanduser()
    if not video_path.exists():
        raise FileNotFoundError(f"找不到视频文件: {video_path}")
    if not video_path.is_file():
        raise ValueError(f"--video 不是文件: {video_path}")

    cv2 = _load_cv2()
    Image, _, _ = _load_pillow()
    frames = _extract_frames(video_path, args.interval, cv2, Image)

    per_sheet = args.cols * args.rows
    sheets = [frames[i : i + per_sheet] for i in range(0, len(frames), per_sheet)]
    outputs = _resolve_outputs(args.out, len(sheets))

    for idx, (items, out_path) in enumerate(zip(sheets, outputs), start=1):
        canvas = _compose_sheet(
            items=items,
            cols=args.cols,
            rows=args.rows,
            cell_w=args.cell_width,
            cell_h=args.cell_height,
            sheet_index=idx,
        )
        canvas.save(out_path, optimize=True)
        print(f"[contact] sheet {idx}/{len(sheets)} -> {out_path} ({len(items)} frames)")

    print(
        f"[contact] DONE | frames={len(frames)} | sheets={len(sheets)} "
        f"| interval={args.interval}s | grid={args.cols}x{args.rows}"
    )
    return 0


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return run(args)
    except (FileNotFoundError, ValueError, RuntimeError) as exc:
        print(f"[contact] ERROR: {exc}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("[contact] 已中断", file=sys.stderr)
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
