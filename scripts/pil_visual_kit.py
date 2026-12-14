#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""通用 Pillow 高精装饰渲染库，供海报级 PPT 生成脚本 import 使用。

提供的核心函数::

    draw_geometric_pattern_tile(width, height, bg_rgb, line_rgb, ...)
    crop_circle_photo(src, diameter, focus=(0.5, 0.5), ...)
    crop_and_fade_edge(src, size, edge="right", fade_px=None, ...)
    draw_double_border_hexagon(radius, fill_rgb, outer_rgb, inner_rgb, ...)
    add_soft_glow(base, center, radius, color, ...)

所有颜色参数均为 ``(r, g, b)`` 0~255 元组；返回 ``PIL.Image``（RGBA 模式）。
图片参数 ``src`` / ``base`` 既可以是文件路径，也可以是 ``PIL.Image.Image``。

命令行快速自检::

    python scripts/pil_visual_kit.py --demo-out work/demo_assets
"""
from __future__ import annotations

import argparse
import math
import sys
from pathlib import Path
from typing import Iterable, Optional, Sequence, Tuple, Union

try:
    from PIL import Image, ImageDraw, ImageFilter
except ImportError as exc:  # pragma: no cover
    raise SystemExit("缺少 Pillow，请先执行: python -m pip install Pillow") from exc

RGB = Tuple[int, int, int]
ColorLike = Sequence[int]
ImageSource = Union[str, Path, Image.Image]


# ---------------------------------------------------------------------------
# 内部工具
# ---------------------------------------------------------------------------

def _norm_rgb(color: ColorLike) -> RGB:
    """把颜色规范为 (r, g, b) 三元组。"""
    values = list(color)
    if len(values) < 3:
        raise ValueError("颜色需要至少 3 个分量: (r, g, b)")
    r, g, b = (max(0, min(255, int(v))) for v in values[:3])
    return r, g, b


def _open_rgba(src: ImageSource) -> Image.Image:
    if isinstance(src, Image.Image):
        return src.convert("RGBA")
    path = Path(src).expanduser()
    if not path.exists():
        raise FileNotFoundError(f"找不到图片: {path}")
    return Image.open(path).convert("RGBA")


def _resample_lanczos():
    return getattr(getattr(Image, "Resampling", Image), "LANCZOS", Image.LANCZOS)


def _supersample():
    return getattr(getattr(Image, "Resampling", Image), "LANCZOS", Image.LANCZOS)


def hex_points(cx: float, cy: float, radius: float) -> list[Tuple[float, float]]:
    """返回尖顶正六边形的 6 个顶点（尖角朝上）。"""
    points = []
    for k in range(6):
        angle = math.radians(60 * k - 90)
        points.append((cx + radius * math.cos(angle), cy + radius * math.sin(angle)))
    return points


# ---------------------------------------------------------------------------
# 1. 几何暗纹底块
# ---------------------------------------------------------------------------

def draw_geometric_pattern_tile(
    width: int,
    height: int,
    bg_rgb: ColorLike,
    line_rgb: ColorLike,
    step: int = 44,
    line_width: int = 2,
    opacity: int = 48,
    style: str = "huiwen",
    margin: int = 4,
) -> Image.Image:
    """绘制几何/回纹暗纹底块，返回 RGBA 图片。

    Args:
        width: 画布宽度（像素）。
        height: 画布高度（像素）。
        bg_rgb: 底色。
        line_rgb: 纹样线色。
        step: 单元尺寸（像素），建议 36~64。
        line_width: 线宽（像素）。
        opacity: 线 alpha（0~255），建议 24~64，避免抢正文。
        style: ``"huiwen"``（中式回纹）、``"grid"``（细网格）、``"diagonal"``（斜纹）。
        margin: 回纹单元内缩边距。

    Returns:
        RGBA 模式的 ``PIL.Image.Image``。
    """
    if width <= 0 or height <= 0:
        raise ValueError("width/height 必须大于 0")
    if step <= 0:
        raise ValueError("step 必须大于 0")

    bg = _norm_rgb(bg_rgb)
    line = _norm_rgb(line_rgb)
    alpha = max(0, min(255, int(opacity)))
    line_width = max(1, int(line_width))
    style = (style or "huiwen").lower()

    image = Image.new("RGBA", (int(width), int(height)), (*bg, 255))
    # 在独立透明层上绘制半透明纹样，再合成到底色，避免出现透明空洞
    overlay = Image.new("RGBA", (int(width), int(height)), (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    stroke = (*line, alpha)
    stroke_weak = (*line, max(0, int(alpha * 0.7)))

    if style == "huiwen":
        m = max(0, int(margin))
        inner_gap = max(2, int(round(step * 0.18)))
        for y in range(-step, int(height) + step, step):
            for x in range(-step, int(width) + step, step):
                # 外框
                draw.rectangle(
                    [x + m, y + m, x + step - m, y + step - m],
                    outline=stroke,
                    width=line_width,
                )
                # 内框
                draw.rectangle(
                    [x + m + inner_gap, y + m + inner_gap, x + step - m - inner_gap, y + step - m - inner_gap],
                    outline=stroke_weak,
                    width=line_width,
                )
                # 回纹折线
                mid = y + step // 2
                draw.line(
                    [(x + m, mid), (x + m + inner_gap, mid)],
                    fill=stroke,
                    width=line_width,
                )
                draw.line(
                    [(x + step // 2, y + m), (x + step // 2, y + m + inner_gap)],
                    fill=stroke_weak,
                    width=line_width,
                )
    elif style == "grid":
        for x in range(0, int(width) + 1, step):
            draw.line([(x, 0), (x, height)], fill=stroke, width=line_width)
        for y in range(0, int(height) + 1, step):
            draw.line([(0, y), (width, y)], fill=stroke, width=line_width)
    elif style == "diagonal":
        for offset in range(-int(height), int(width) + step, step):
            draw.line(
                [(offset, height), (offset + int(height), 0)],
                fill=stroke,
                width=line_width,
            )
    else:
        raise ValueError(f"不支持的 style: {style!r}（可选 huiwen / grid / diagonal）")

    image.alpha_composite(overlay)
    return image


# ---------------------------------------------------------------------------
# 2. 圆形居中裁切（月洞门）
# ---------------------------------------------------------------------------

def _cover_crop(src: Image.Image, target_w: int, target_h: int, focus: Tuple[float, float]) -> Image.Image:
    """等比缩放并居中裁切到目标尺寸，不拉伸；focus=(0~1) 控制裁切重心。"""
    sw, sh = src.size
    if sw <= 0 or sh <= 0:
        raise ValueError("源图片尺寸无效")
    target_ratio = target_w / float(target_h)
    src_ratio = sw / float(sh)
    fx, fy = float(focus[0]), float(focus[1])
    fx = max(0.0, min(1.0, fx))
    fy = max(0.0, min(1.0, fy))

    if src_ratio > target_ratio:
        # 源图更宽：裁左右
        crop_h = sh
        crop_w = max(1, int(round(sh * target_ratio)))
        extra_x = sw - crop_w
        left = int(round(extra_x * fx))
        top = 0
    else:
        # 源图更高：裁上下
        crop_w = sw
        crop_h = max(1, int(round(sw / target_ratio)))
        extra_y = sh - crop_h
        left = 0
        top = int(round(extra_y * fy))

    box = (left, top, left + crop_w, top + crop_h)
    cropped = src.crop(box)
    return cropped.resize((int(target_w), int(target_h)), _resample_lanczos())


def crop_circle_photo(
    src: ImageSource,
    diameter: int,
    focus: Tuple[float, float] = (0.5, 0.5),
    border_width: int = 0,
    border_rgb: ColorLike = (255, 255, 255),
) -> Image.Image:
    """把图片居中裁成圆形（月洞门），无拉伸，输出 RGBA 透明底。

    Args:
        src: 图片路径或 PIL Image。
        diameter: 输出圆的直径（像素）。
        focus: 裁切重心 ``(x, y)``，各 0~1，默认 (0.5, 0.5)。
        border_width: 可选圆环描边宽度（像素），0 表示不描边。
        border_rgb: 描边颜色。

    Returns:
        尺寸为 ``diameter × diameter`` 的 RGBA 图片。
    """
    diameter = int(diameter)
    if diameter < 8:
        raise ValueError("diameter 必须 >= 8")

    img = _open_rgba(src)
    square = _cover_crop(img, diameter, diameter, focus)

    # 用 4 倍超采样绘制圆形蒙版，得到平滑抗锯齿边缘
    ss = 4
    mask = Image.new("L", (diameter * ss, diameter * ss), 0)
    ImageDraw.Draw(mask).ellipse(
        [0, 0, diameter * ss - 1, diameter * ss - 1],
        fill=255,
    )
    mask = mask.resize((diameter, diameter), _supersample())
    square.putalpha(mask)

    if border_width > 0:
        overlay = Image.new("RGBA", (diameter, diameter), (0, 0, 0, 0))
        od = ImageDraw.Draw(overlay)
        bw = max(1, int(border_width))
        od.ellipse(
            [bw // 2, bw // 2, diameter - 1 - bw // 2, diameter - 1 - bw // 2],
            outline=(*_norm_rgb(border_rgb), 255),
            width=bw,
        )
        square.alpha_composite(overlay)

    return square


# ---------------------------------------------------------------------------
# 3. 居中裁切 + 单侧平滑羽化
# ---------------------------------------------------------------------------

def crop_and_fade_edge(
    src: ImageSource,
    size: Union[Tuple[int, int], int],
    edge: str = "right",
    fade_px: Optional[int] = None,
    focus: Tuple[float, float] = (0.5, 0.5),
    fade_ratio: float = 0.22,
) -> Image.Image:
    """居中裁切到目标尺寸，并将指定单侧做平滑 alpha 羽化，便于融入背景。

    Args:
        src: 图片路径或 PIL Image。
        size: 目标尺寸 ``(w, h)`` 或单个正方形边长。
        edge: 羽化边，可选 ``"left"`` / ``"right"`` / ``"top"`` / ``"bottom"``。
        fade_px: 羽化像素宽度；为 None 时使用短边 × fade_ratio。
        focus: 裁切重心 ``(x, y)``，各 0~1。
        fade_ratio: 默认羽化宽度比例（0.05~0.45）。

    Returns:
        目标尺寸的 RGBA 图片，羽化边 alpha 渐变到 0。
    """
    if isinstance(size, int):
        target_w = target_h = int(size)
    else:
        target_w, target_h = int(size[0]), int(size[1])
    if target_w < 8 or target_h < 8:
        raise ValueError("size 至少为 8x8")

    edge = (edge or "right").lower()
    if edge not in ("left", "right", "top", "bottom"):
        raise ValueError("edge 只能是 left / right / top / bottom")

    img = _open_rgba(src)
    base = _cover_crop(img, target_w, target_h, focus)

    short_side = min(target_w, target_h)
    if fade_px is None:
        ratio = max(0.05, min(0.45, float(fade_ratio)))
        fade_px = max(1, int(round(short_side * ratio)))
    else:
        fade_px = int(fade_px)

    if edge in ("left", "right"):
        limit = target_w
    else:
        limit = target_h
    fade_px = max(1, min(int(fade_px), limit))

    mask = Image.new("L", (target_w, target_h), 255)
    px = mask.load()
    denom = max(1, fade_px - 1)

    if edge == "right":
        for d in range(fade_px):
            a = int(round(255 * d / denom))
            x = target_w - 1 - d
            for y in range(target_h):
                px[x, y] = a
    elif edge == "left":
        for d in range(fade_px):
            a = int(round(255 * d / denom))
            for y in range(target_h):
                px[d, y] = a
    elif edge == "bottom":
        for d in range(fade_px):
            a = int(round(255 * d / denom))
            y = target_h - 1 - d
            for x in range(target_w):
                px[x, y] = a
    else:  # top
        for d in range(fade_px):
            a = int(round(255 * d / denom))
            for x in range(target_w):
                px[x, d] = a

    # 与源图已有 alpha 相乘，避免覆盖透明区域
    if base.getextrema()[3] != (255, 255):
        from PIL import ImageChops  # 局部导入，保持顶层简洁

        mask = ImageChops.multiply(mask, base.getchannel("A"))

    base.putalpha(mask)
    return base


# ---------------------------------------------------------------------------
# 4. 双描边尖顶正六边形
# ---------------------------------------------------------------------------

def draw_double_border_hexagon(
    radius: float,
    fill_rgb: ColorLike,
    outer_rgb: ColorLike,
    inner_rgb: ColorLike,
    accent_rgb: ColorLike = (201, 164, 97),
    outer_width: int = 7,
    inner_width: int = 7,
    shadow: bool = True,
    padding: int = 14,
    supersample: int = 2,
) -> Image.Image:
    """绘制双描边尖顶正六边形徽章，返回透明底 RGBA 图片。

    层次由外到内：外描边色 → 内描边色 → 主体填充色 → 极细点缀内框。

    Args:
        radius: 六边形外接圆半径（像素）。
        fill_rgb: 主体填充色。
        outer_rgb: 最外层粗描边色。
        inner_rgb: 第二层描边色（与 outer_rgb 形成撞色）。
        accent_rgb: 最内层极细线颜色。
        outer_width: 最外层描边宽度。
        inner_width: 第二层描边宽度。
        shadow: 是否绘制柔和投影。
        padding: 画布留白（像素），需容纳投影与抗锯齿。
        supersample: 超采样倍数（1~4），越大边缘越平滑。

    Returns:
        尺寸 ``(2*(radius+padding), 2*(radius+padding))`` 的 RGBA 图片。
    """
    radius = float(radius)
    if radius < 8:
        raise ValueError("radius 必须 >= 8")
    pad = max(0, int(padding))
    ss = max(1, min(4, int(supersample)))

    size = int(math.ceil((radius + pad) * 2))
    big = size * ss
    cx = big / 2.0

    fill = _norm_rgb(fill_rgb)
    outer = _norm_rgb(outer_rgb)
    inner = _norm_rgb(inner_rgb)
    accent = _norm_rgb(accent_rgb)
    ow = max(1, int(outer_width))
    iw = max(0, int(inner_width))

    layer = Image.new("RGBA", (big, big), (0, 0, 0, 0))
    draw = ImageDraw.Draw(layer)

    # 外层 / 第二层 / 填充
    draw.polygon(hex_points(cx, cx, radius * ss), fill=(*outer, 255))
    r2 = max(1.0, radius - ow)
    draw.polygon(hex_points(cx, cx, r2 * ss), fill=(*inner, 255))
    r3 = max(1.0, radius - ow - iw)
    draw.polygon(hex_points(cx, cx, r3 * ss), fill=(*fill, 255))

    # 最内极细点缀线
    r4 = max(1.0, radius - ow - iw - max(2.0, radius * 0.035))
    line_w = max(1, int(round(max(1.0, radius * 0.012) * ss)))
    draw.polygon(hex_points(cx, cx, r4 * ss), outline=(*accent, 255), width=line_w)

    # 缩回目标尺寸
    layer = layer.resize((size, size), _supersample())

    if not shadow:
        return layer

    # 柔和投影：向下偏移，再模糊叠加
    shadow_layer = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    sd = ImageDraw.Draw(shadow_layer)
    offset_y = max(2, int(round(radius * 0.045)))
    sd.polygon(
        hex_points(size / 2.0, size / 2.0 + offset_y, radius),
        fill=(20, 22, 26, 60),
    )
    blur = max(1.0, radius * 0.06)
    shadow_layer = shadow_layer.filter(ImageFilter.GaussianBlur(blur))

    result = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    result.alpha_composite(shadow_layer)
    result.alpha_composite(layer)
    return result


# ---------------------------------------------------------------------------
# 5. 柔和光晕 / 日晕
# ---------------------------------------------------------------------------

def add_soft_glow(
    base: ImageSource,
    center: Tuple[float, float],
    radius: Union[float, Tuple[float, float]],
    color: ColorLike,
    blur_radius: float = 70,
    alpha: int = 150,
) -> Image.Image:
    """在图片上叠加柔和椭圆光晕 / 日晕，返回新的 RGBA 图片。

    Args:
        base: 底图路径或 PIL Image。
        center: 光晕中心 ``(x, y)``（像素）。
        radius: 半径或椭圆半轴 ``(rx, ry)``（像素）。
        color: 光晕颜色。
        blur_radius: 高斯模糊半径，越大越柔。
        alpha: 光晕强度（0~255）。

    Returns:
        与底图同尺寸的新 RGBA 图片（不修改原图）。
    """
    canvas = _open_rgba(base).copy()
    if isinstance(radius, (tuple, list)):
        rx, ry = float(radius[0]), float(radius[1])
    else:
        rx = ry = float(radius)
    if rx <= 0 or ry <= 0:
        raise ValueError("radius 必须大于 0")

    cx, cy = float(center[0]), float(center[1])
    glow_color = _norm_rgb(color)
    a = max(0, min(255, int(alpha)))
    blur = max(0.0, float(blur_radius))

    layer = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(layer)
    draw.ellipse(
        [cx - rx, cy - ry, cx + rx, cy + ry],
        fill=(*glow_color, a),
    )
    if blur > 0:
        layer = layer.filter(ImageFilter.GaussianBlur(blur))
    canvas.alpha_composite(layer)
    return canvas


# ---------------------------------------------------------------------------
# CLI 自检 / 示例生成
# ---------------------------------------------------------------------------

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="通用 Pillow 高精装饰渲染库（可 import，也可生成演示素材自检）。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
        epilog=(
            "函数清单：\n"
            "  draw_geometric_pattern_tile  回纹/网格/斜纹底块\n"
            "  crop_circle_photo            月洞门圆形居中裁切\n"
            "  crop_and_fade_edge           居中裁切 + 单侧羽化融底\n"
            "  draw_double_border_hexagon   双描边尖顶正六边形徽章\n"
            "  add_soft_glow                柔和光晕/日晕叠层\n\n"
            "示例：\n"
            "  python scripts/pil_visual_kit.py --demo-out work/demo_assets"
        ),
    )
    parser.add_argument("--demo-out", default="", help="生成演示素材的目录；留空则仅打印帮助")
    return parser


def _make_demo_images(out_dir: Path) -> Iterable[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    outputs = []

    # 回纹底块
    tile = draw_geometric_pattern_tile(
        960, 540, bg_rgb=(0xE6, 0xEE, 0xEE), line_rgb=(0x36, 0x59, 0x63),
        step=48, opacity=36, style="huiwen",
    )
    p1 = out_dir / "demo_pattern_tile.png"
    tile.save(p1)
    outputs.append(p1)

    # 用渐变合成一张假照片，演示圆裁与羽化
    fake = Image.new("RGB", (1280, 720), (0x36, 0x59, 0x63))
    fd = ImageDraw.Draw(fake)
    for y in range(720):
        t = y / 719.0
        r = int(0x36 + (0xC9 - 0x36) * t)
        g = int(0x59 + (0xA4 - 0x59) * t)
        b = int(0x63 + (0x61 - 0x63) * t)
        fd.line([(0, y), (1280, y)], fill=(r, g, b))
    fd.ellipse([440, 180, 840, 580], fill=(0xF3, 0xED, 0xE2))

    circle = crop_circle_photo(fake, 420, focus=(0.5, 0.5), border_width=4, border_rgb=(0xC9, 0xA4, 0x61))
    p2 = out_dir / "demo_circle_photo.png"
    circle.save(p2)
    outputs.append(p2)

    faded = crop_and_fade_edge(fake, (640, 360), edge="right", fade_ratio=0.24)
    p3 = out_dir / "demo_fade_edge.png"
    faded.save(p3)
    outputs.append(p3)

    hexagon = draw_double_border_hexagon(
        radius=150,
        fill_rgb=(0xFC, 0xFA, 0xF7),
        outer_rgb=(0xB2, 0x1D, 0x34),
        inner_rgb=(0x36, 0x59, 0x63),
        accent_rgb=(0xC9, 0xA4, 0x61),
        outer_width=8,
        inner_width=8,
    )
    p4 = out_dir / "demo_hexagon.png"
    hexagon.save(p4)
    outputs.append(p4)

    glow = add_soft_glow(
        tile, center=(300, 160), radius=(260, 220),
        color=(0xF7, 0xDB, 0xB2), blur_radius=70, alpha=160,
    )
    p5 = out_dir / "demo_soft_glow.png"
    glow.save(p5)
    outputs.append(p5)

    return outputs


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if not args.demo_out:
        parser.print_help()
        return 0
    try:
        outputs = list(_make_demo_images(Path(args.demo_out)))
    except Exception as exc:  # noqa: BLE001 - CLI 需要友好报错
        print(f"[visual-kit] ERROR: {exc}", file=sys.stderr)
        return 2
    for p in outputs:
        print(f"[visual-kit] demo -> {p}")
    print(f"[visual-kit] DONE | {len(outputs)} files")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
