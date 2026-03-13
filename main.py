#!/usr/bin/env python3
"""
图片转 Excel 工具
将图片的每个像素点映射到 Excel 单元格的背景色中
"""

import argparse
import sys
from pathlib import Path

from PIL import Image
import xlsxwriter


# Excel 行列限制
MAX_ROWS = 1048576
MAX_COLS = 16384

# 默认最大尺寸（避免 Excel 过大）
DEFAULT_MAX_SIZE = 500

# Excel 单位转换
# 列宽：1 单位约等于 7.5 像素（取决于默认字体）
# 行高：1 磅约等于 1.333 像素
PIXELS_PER_COLUMN_UNIT = 7.5
PIXELS_PER_POINT = 1.333

# 默认行高（磅）
DEFAULT_ROW_HEIGHT = 15


def calculate_aspect_ratio_dimensions(width, height, target_row_height=DEFAULT_ROW_HEIGHT):
    """
    根据图片长宽比计算合适的列宽和行高

    Args:
        width: 图片宽度（像素）
        height: 图片高度（像素）
        target_row_height: 目标行高（磅）

    Returns:
        (column_width, row_height): 列宽（字符单位）和行高（磅）
    """
    row_height = target_row_height
    # 计算行高对应的像素数
    row_height_pixels = row_height * PIXELS_PER_POINT

    # 计算需要的列宽，使长宽比与原图一致
    column_width = (width / height) * row_height_pixels / PIXELS_PER_COLUMN_UNIT

    return column_width, row_height


def calculate_optimal_zoom(width, height, column_width, row_height):
    """
    计算最佳缩放比例，使图片在打开时能完整显示

    Args:
        width: 图片宽度（像素数/列数）
        height: 图片高度（像素数/行数）
        column_width: 列宽（字符单位）
        row_height: 行高（磅）

    Returns:
        zoom_scale: 缩放比例 (10-400)
    """
    # 计算 Excel 表格的实际像素尺寸
    sheet_width_pixels = width * column_width * PIXELS_PER_COLUMN_UNIT
    sheet_height_pixels = height * row_height * PIXELS_PER_POINT

    # 假设典型屏幕分辨率（留出边距）
    typical_screen_width = 1920
    typical_screen_height = 1080

    # 计算需要的缩放比例
    width_zoom = (typical_screen_width / sheet_width_pixels) * 100
    height_zoom = (typical_screen_height / sheet_height_pixels) * 100

    # 取较小值以确保完全显示，限制在 10-400 范围内
    zoom = min(width_zoom, height_zoom)
    zoom = max(10, min(400, zoom))

    # 确保至少 40% 避免显示异常
    zoom = max(40, zoom)

    return int(zoom)


def rgb_to_hex(r, g, b):
    """
    将 RGB 元组转换为十六进制颜色字符串

    注意：xlsxwriter 使用 RGB 格式，不需要 alpha 前缀
    """
    return f'{r:02X}{g:02X}{b:02X}'


def resize_image(image, max_size=None):
    """
    调整图片大小以适应 Excel 限制

    Args:
        image: PIL Image 对象
        max_size: 最大边长，None 表示不缩放

    Returns:
        调整后的 PIL Image 对象
    """
    width, height = image.size

    # 检查是否超过 Excel 限制
    if width > MAX_COLS or height > MAX_ROWS:
        # 计算缩放比例以适应 Excel 限制
        width_ratio = MAX_COLS / width
        height_ratio = MAX_ROWS / height
        scale = min(width_ratio, height_ratio)
        new_width = int(width * scale)
        new_height = int(height * scale)
        print(f"图片超过 Excel 限制，缩放到 {new_width}x{new_height}")
        return image.resize((new_width, new_height), Image.Resampling.LANCZOS)

    # 应用用户指定的最大尺寸
    if max_size and (width > max_size or height > max_size):
        if width > height:
            new_width = max_size
            new_height = int(height * (max_size / width))
        else:
            new_height = max_size
            new_width = int(width * (max_size / height))
        print(f"图片缩放到 {new_width}x{new_height}")
        return image.resize((new_width, new_height), Image.Resampling.LANCZOS)

    return image


def image_to_excel(image_path, output_path, max_size=None, show_progress=True):
    """
    将图片转换为 Excel 文件

    Args:
        image_path: 输入图片路径
        output_path: 输出 Excel 文件路径
        max_size: 最大边长，None 表示不缩放
        show_progress: 是否显示进度
    """
    # 打开图片
    print(f"正在读取图片: {image_path}")
    image = Image.open(image_path)

    # 转换为 RGB 模式（处理 RGBA 等其他格式）
    if image.mode != 'RGB':
        image = image.convert('RGB')
        print("图片已转换为 RGB 模式")

    # 调整大小
    image = resize_image(image, max_size)
    width, height = image.size

    print(f"图片尺寸: {width} x {height} ({width * height} 个像素)")

    # 创建 Excel 工作簿
    print("正在创建 Excel 工作簿...")
    workbook = xlsxwriter.Workbook(output_path)
    worksheet = workbook.add_worksheet('Image')

    # 根据图片长宽比计算合适的列宽和行高
    column_width, row_height = calculate_aspect_ratio_dimensions(width, height)
    print(f"单元格尺寸: 列宽={column_width:.2f}, 行高={row_height}")

    # 设置列宽
    worksheet.set_column(0, width - 1, column_width)

    # 设置行高
    for row in range(height):
        worksheet.set_row(row, row_height)

    # 设置缩放比例
    zoom_scale = calculate_optimal_zoom(width, height, column_width, row_height)
    worksheet.set_zoom(zoom_scale)
    print(f"Excel 缩放比例: {zoom_scale}%")

    # 获取像素数据
    pixel_data = image.getdata()

    # 颜色量化：将颜色值舍入到最近的 8 的倍数，减少格式对象数量
    # WPS 对格式对象数量有限制，必须控制颜色数量
    print("正在量化颜色...")
    quantized_data = []
    for r, g, b in pixel_data:
        # 将 RGB 值舍入到最近的 8 的倍数（更激进的量化）
        r = (r // 8) * 8
        g = (g // 8) * 8
        b = (b // 8) * 8
        quantized_data.append((r, g, b))

    unique_colors = set(quantized_data)
    print(f"量化后颜色数量: {len(unique_colors)}")

    # 写入像素数据
    print("正在写入像素数据...")
    total_pixels = width * height
    progress_interval = max(1, total_pixels // 100)

    # xlsxwriter 使用格式对象来设置样式
    # 为了提高性能，我们按需创建格式对象并缓存
    # 注意：xlsxwriter 中需要同时设置 fg_color 和 pattern 才能显示背景色
    format_cache = {}

    for y in range(height):
        for x in range(width):
            idx = y * width + x
            r, g, b = quantized_data[idx]
            hex_color = rgb_to_hex(r, g, b)

            # 获取或创建格式对象
            if hex_color not in format_cache:
                format_cache[hex_color] = workbook.add_format({
                    'fg_color': hex_color,
                    'pattern': 1,  # solid fill
                })

            # 写入单元格
            worksheet.write(y, x, '', format_cache[hex_color])

            # 显示进度
            if show_progress and (idx + 1) % progress_interval == 0:
                progress = (idx + 1) / total_pixels * 100
                print(f"\r进度: {progress:.1f}%", end='', flush=True)

    if show_progress:
        print(f"\r进度: 100.0%")

    # 关闭工作簿
    print(f"正在保存到: {output_path}")
    workbook.close()
    print("完成!")


def main():
    parser = argparse.ArgumentParser(
        description='将图片转换为 Excel 文件，每个像素对应一个单元格',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  %(prog)s input.png                    # 使用默认输出文件名
  %(prog)s input.png -o output.xlsx     # 指定输出文件
  %(prog)s input.png -s 100             # 限制最大尺寸为 100x100
  %(prog)s input.png -s 0               # 不缩放（注意大图片会很慢）
        """
    )

    parser.add_argument('input', help='输入图片路径')
    parser.add_argument('-o', '--output', help='输出 Excel 文件路径（默认: 输入文件名.xlsx）')
    parser.add_argument('-s', '--max-size', type=int, default=DEFAULT_MAX_SIZE,
                        help=f'最大边长（像素），0 表示不缩放（默认: {DEFAULT_MAX_SIZE}）')
    parser.add_argument('-q', '--quiet', action='store_true', help='静默模式，不显示进度')

    args = parser.parse_args()

    # 验证输入文件
    input_path = Path(args.input)
    if not input_path.exists():
        print(f"错误: 找不到文件 '{args.input}'", file=sys.stderr)
        sys.exit(1)

    # 确定输出路径
    if args.output:
        output_path = Path(args.output)
    else:
        output_path = input_path.with_suffix('.xlsx')

    # 处理 max_size
    max_size = None if args.max_size == 0 else args.max_size

    # 转换
    try:
        image_to_excel(
            str(input_path),
            str(output_path),
            max_size=max_size,
            show_progress=not args.quiet
        )
    except Exception as e:
        print(f"错误: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == '__main__':
    main()
