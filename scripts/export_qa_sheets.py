#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""全量 PPTX 视觉验收：通过 Windows PowerPoint COM 导出全部页面 PNG，
并拼接为带 P01 / P02 角标的高清 QA Contact Sheet。

用法::

    python scripts/export_qa_sheets.py \\
        --pptx work/deck-animated.pptx \\
        --out work/qa \\
        --cols 2 --rows 5

要求：Windows + 桌面版 Microsoft PowerPoint + pywin32。
依赖: python-pptx 不需要；需要 pywin32、Pillow。
"""
from __future__ import annotations

import argparse
import os
import shutil
import sys
import tempfile
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

CANVAS_BG = (18, 19, 22)
CELL_BG = (8, 9, 11)
LABEL_BG = (12, 13, 16)
LABEL_FG = (245, 245, 245)
LABEL_ACCENT = (201, 164, 97)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="用 PowerPoint COM 导出全部幻灯片 PNG，并拼成带页码角标的高清 QA Contact Sheet。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
        epilog=(
            "示例：\n"
            "  python scripts/export_qa_sheets.py --pptx deck.pptx --out work/qa\n"
            "  python scripts/export_qa_sheets.py --pptx deck.pptx --out work/qa/deck.png \\\n"
            "      --cols 2 --rows 5 --export-width 1920 --export-height 1080\n\n"
            "说明：--out 以 .png 结尾时视为输出文件前缀，多张时自动加 _01/_02；\n"
            "      否则视为输出目录，文件名为 qa_sheet_01.png、qa_sheet_02.png …\n"
            "      若需保留 COM 导出的单页 PNG，可加 --keep-png 目录。"
        ),
    )
    parser.add_argument("--pptx", required=True, help="输入 PPTX 路径")
    parser.add_argument("--out", required=True, help="输出目录，或以 .png 结尾的输出文件前缀")
    parser.add_argument("--cols", type=int, default=2, help="每张 QA 拼版列数，必须 >= 1")
    parser.add_argument("--rows", type=int, default=5, help="每张 QA 拼版行数，必须 >= 1")
    parser.add_argument("--export-width", type=int, default=1920, help="COM 导出单页宽度（像素）")
    parser.add_argument("--export-height", type=int, default=1080, help="COM 导出单页高度（像素）")
    parser.add_argument("--cell-width", type=int, default=960, help="QA 拼版中单页缩略图宽度（像素）")
    parser.add_argument("--cell-height", type=int, default=540, help="QA 拼版中单页缩略图高度（像素）")
    parser.add_argument("--keep-png", default="", help="可选：保存单页 PNG 的目录；留空则用临时目录")
    return parser


def _load_pillow():
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError as exc:  # pragma: no cover
        raise SystemExit("缺少 Pillow，请先执行: python -m pip install Pillow") from exc
    return Image, ImageDraw, ImageFont


def _load_font(size: int):
    Image, _, ImageFont = _load_pillow()
    candidates = [
        "C:/Windows/Fonts/consolab.ttf",
        "C:/Windows/Fonts/consola.ttf",
        "C:/Windows/Fonts/arialbd.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                continue
    return ImageFont.load_default()


def _export_slides_with_powerpoint(pptx_path: Path, out_dir: Path, width: int, height: int) -> List[Path]:
    """调用 PowerPoint COM 导出每页 PNG，返回按页码排序的路径列表。"""
    if os.name != "nt":
        raise RuntimeError(
            "PowerPoint COM 导出仅支持 Windows。"
            "请在 Windows + 桌面版 PowerPoint 环境中运行本脚本。"
        )

    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError(
            "缺少 pywin32。请执行: python -m pip install pywin32"
        ) from exc

    if not pptx_path.exists():
        raise FileNotFoundError(f"找不到 PPTX 文件: {pptx_path}")

    out_dir.mkdir(parents=True, exist_ok=True)
    pptx_abs = str(pptx_path.resolve())

    pythoncom.CoInitialize()
    ppt = None
    pres = None
    exported: List[Path] = []
    try:
        try:
            ppt = win32com.client.DispatchEx("PowerPoint.Application")
        except Exception as exc:  # noqa: BLE001
            raise RuntimeError(
                "未检测到可用的 Microsoft PowerPoint（COM 注册失败）。"
                "请确认已安装桌面版 PowerPoint，且能正常启动后再运行。"
            ) from exc

        try:
            ppt.Visible = True
        except Exception:  # noqa: BLE001
            pass

        # ReadOnly=1, Untitled=0, WithWindow=-1
        try:
            pres = ppt.Presentations.Open(pptx_abs, True, False, True)
        except Exception as exc:  # noqa: BLE001
            raise RuntimeError(f"PowerPoint 打开文件失败: {pptx_abs} | {exc}") from exc

        slide_count = int(pres.Slides.Count)
        if slide_count <= 0:
            raise RuntimeError("PPTX 中没有可导出的幻灯片")

        for i in range(1, slide_count + 1):
            slide = pres.Slides.Item(i)
            png_path = out_dir / f"P{i:02d}.png"
            slide.Export(str(png_path), "PNG", int(width), int(height))
            if not png_path.exists():
                raise RuntimeError(f"第 {i} 页导出失败：未生成 {png_path}")
            exported.append(png_path)
            print(f"[qa] export slide {i:02d}/{slide_count:02d} -> {png_path}")

    finally:
        if pres is not None:
            try:
                pres.Saved = True
            except Exception:  # noqa: BLE001
                pass
            try:
                pres.Close()
            except Exception:  # noqa: BLE001
                pass
        if ppt is not None:
            try:
                ppt.Quit()
            except Exception:  # noqa: BLE001
                pass
        pres = None
        ppt = None
        try:
            pythoncom.CoUninitialize()
        except Exception:  # noqa: BLE001
            pass

    return exported


def _fit_contain(img, target_w: int, target_h: int, Image):
    src_w, src_h = img.size
    if src_w <= 0 or src_h <= 0:
        return img
    scale = min(target_w / float(src_w), target_h / float(src_h))
    new_w = max(1, int(round(src_w * scale)))
    new_h = max(1, int(round(src_h * scale)))
    resample = getattr(getattr(Image, "Resampling", Image), "LANCZOS", Image.LANCZOS)
    return img.resize((new_w, new_h), resample)


def _compose_qa_sheet(
    items: Sequence[Tuple[Path, int]],
    cols: int,
    rows: int,
    cell_w: int,
    cell_h: int,
    sheet_index: int,
):
    Image, ImageDraw, _ = _load_pillow()
    gap = 16
    canvas_w = cols * cell_w + (cols + 1) * gap
    canvas_h = rows * cell_h + (rows + 1) * gap
    canvas = Image.new("RGB", (canvas_w, canvas_h), CANVAS_BG)
    draw = ImageDraw.Draw(canvas)

    font_size = max(18, int(cell_h * 0.055))
    font = _load_font(font_size)

    for i, (png_path, page_no) in enumerate(items):
        row = i // cols
        col = i % cols
        x = gap + col * (cell_w + gap)
        y = gap + row * (cell_h + gap)

        draw.rectangle([x, y, x + cell_w - 1, y + cell_h - 1], fill=CELL_BG)
        with Image.open(png_path) as src:
            img = src.convert("RGB")
            thumb = _fit_contain(img, cell_w, cell_h, Image)
            tx = x + (cell_w - thumb.width) // 2
            ty = y + (cell_h - thumb.height) // 2
            canvas.paste(thumb, (tx, ty))

        # 左上角页码角标 P01
        label = f"P{page_no:02d}"
        pad_x = max(8, cell_w // 90)
        pad_y = max(5, cell_h // 120)
        bbox = draw.textbbox((0, 0), label, font=font)
        text_w = bbox[2] - bbox[0]
        text_h = bbox[3] - bbox[1]
        pill_w = text_w + pad_x * 2 + 10
        pill_h = text_h + pad_y * 2
        px = x + gap // 2
        py = y + gap // 2
        draw.rounded_rectangle(
            [px, py, px + pill_w, py + pill_h],
            radius=max(4, pill_h // 4),
            fill=LABEL_BG,
        )
        # 左侧金色竖条点缀
        draw.rectangle(
            [px + 5, py + 5, px + 8, py + pill_h - 5],
            fill=LABEL_ACCENT,
        )
        draw.text(
            (px + 13 + pad_x // 2 - bbox[0], py + pad_y - bbox[1]),
            label,
            font=font,
            fill=LABEL_FG,
        )

    # 右下角拼版序号
    tag = f"QA SHEET {sheet_index:02d}"
    tag_font = _load_font(max(14, int(cell_h * 0.045)))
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
    return [out / f"qa_sheet_{i:02d}.png" for i in range(1, count + 1)]


def run(args: argparse.Namespace) -> int:
    if args.cols < 1 or args.rows < 1:
        raise ValueError("--cols 与 --rows 必须 >= 1")
    if args.export_width < 64 or args.export_height < 64:
        raise ValueError("--export-width / --export-height 必须 >= 64")
    if args.cell_width < 64 or args.cell_height < 64:
        raise ValueError("--cell-width / --cell-height 必须 >= 64")

    pptx_path = Path(args.pptx).expanduser()
    if not pptx_path.exists():
        raise FileNotFoundError(f"找不到 PPTX 文件: {pptx_path}")

    keep_dir = Path(args.keep_png).expanduser() if args.keep_png else None
    temp_dir = None
    if keep_dir is not None:
        export_dir = keep_dir
    else:
        temp_dir = Path(tempfile.mkdtemp(prefix="pv_to_ppt_qa_"))
        export_dir = temp_dir

    try:
        pngs = _export_slides_with_powerpoint(
            pptx_path=pptx_path,
            out_dir=export_dir,
            width=args.export_width,
            height=args.export_height,
        )

        items = [(p, i + 1) for i, p in enumerate(pngs)]
        per_sheet = args.cols * args.rows
        sheets = [items[i : i + per_sheet] for i in range(0, len(items), per_sheet)]
        outputs = _resolve_outputs(args.out, len(sheets))

        for idx, (chunk, out_path) in enumerate(zip(sheets, outputs), start=1):
            canvas = _compose_qa_sheet(
                items=chunk,
                cols=args.cols,
                rows=args.rows,
                cell_w=args.cell_width,
                cell_h=args.cell_height,
                sheet_index=idx,
            )
            canvas.save(out_path, optimize=True)
            print(f"[qa] sheet {idx}/{len(sheets)} -> {out_path} ({len(chunk)} pages)")

        print(
            f"[qa] DONE | slides={len(items)} | sheets={len(sheets)} "
            f"| grid={args.cols}x{args.rows}"
        )
        return 0
    finally:
        if temp_dir is not None and temp_dir.exists():
            shutil.rmtree(temp_dir, ignore_errors=True)


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return run(args)
    except (FileNotFoundError, ValueError, RuntimeError) as exc:
        print(f"[qa] ERROR: {exc}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("[qa] 已中断", file=sys.stderr)
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
