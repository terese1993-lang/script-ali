"""Export seven-column Markdown shot tables. Python 3.10+ and openpyxl."""
import argparse
import json
import math
import re
import sys
import unicodedata
from io import BytesIO
from pathlib import Path

HEAD = "镜号 场景 人物 动作描述 主画面描述 运镜 台词".split()
CAST = "人物ID 人物姓名 人物形象提示词 人物参考图".split()


def cells(line):
    line = line.strip()
    if not (line.startswith("|") and line.endswith("|")):
        raise ValueError("分镜每行首尾都需要 |")
    fields = re.split(r"(?<!\\)\|", line[1:-1])
    return [re.sub(r"<br\s*/?>", "\n", item.strip().replace(r"\|", "|"), flags=re.I)
            for item in fields]


def parse(text):
    lines = text.splitlines()
    rows, seen = [], set()
    n = 0
    while n < len(lines):
        line = lines[n].strip()
        n += 1
        if not re.match(r"^\|?\s*镜号\s*\|", line):
            continue
        if cells(line) != HEAD:
            raise ValueError(f"第 {n} 行表头有误，七列应为 {' / '.join(HEAD)}")
        if n >= len(lines):
            raise ValueError("表头后缺分隔行")
        dividers = cells(lines[n])
        n += 1
        if len(dividers) != 7 or not all(re.fullmatch(r":?-{3,}:?", x) for x in dividers):
            raise ValueError(f"第 {n} 行需要七个分隔符 ---")
        start = n
        while n < len(lines) and lines[n].strip():
            row = cells(lines[n])
            n += 1
            if len(row) != 7 or not all(row):
                raise ValueError(f"第 {n} 行需七个非空值，无内容写 —")
            key = row[0].splitlines()[0].strip()
            if key in seen or not key or key in ("—", "无", "镜号"):
                raise ValueError(f"第 {n} 行镜号重复或无效 {key}")
            seen.add(key)
            rows.append(row)
        if start == n:
            raise ValueError("空镜表")
    if not rows:
        raise ValueError("没有找到分镜表，请按示例给出七列")
    return rows


def cast_data(path):
    if path is None:
        return [], {}
    items = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(items, list):
        raise ValueError("人物清单应为数组")
    rows, images, ids = [], {}, set()
    root = path.resolve().parent
    for i, item in enumerate(items, 2):
        if not isinstance(item, dict) or set(item) - {"id", "name", "prompt", "image"}:
            raise ValueError(f"请检查第 {i-1} 个人物的字段")
        ident, name, prompt, pic = [item.get(k, "") for k in ("id", "name", "prompt", "image")]
        if not all(isinstance(x, str) for x in (ident, name, prompt, pic)):
            raise ValueError("人物字段必须为文字")
        ident = ident.strip()
        if not ident or not name.strip() or ident in ids:
            raise ValueError("请检查人物编号与姓名，编号须唯一")
        ids.add(ident)
        if pic:
            from PIL import Image
            from openpyxl.drawing.image import Image as Drawing
            if Path(pic).anchor or ":" in pic or "\\" in pic or ".." in Path(pic).parts:
                raise ValueError("图片请用清单目录内的相对路径，以 / 分隔")
            f = (root / pic).resolve()
            if not f.is_relative_to(root) or f.suffix.lower() not in {".png", ".jpg", ".jpeg"}:
                raise ValueError("仅接受清单目录内的 PNG 或 JPEG")
            raw = f.read_bytes()
            with Image.open(BytesIO(raw)) as source:
                if source.format not in {"JPEG", "PNG"} or source.width * source.height > 40000000:
                    raise ValueError("图片格式或尺寸不合适")
                source.load()
            img = Drawing(BytesIO(raw))
            scale = min(152 / img.width, 156 / img.height, 1)
            img.width, img.height = round(img.width * scale), round(img.height * scale)
            images[i] = img
        rows.append([ident, name, prompt or "—", None if pic else "未配图"])
    return rows, images


def display_length(text):
    return sum(2 if unicodedata.east_asian_width(ch) in "FWA" else 1 for ch in text)


def fill(ws, rows, widths, images):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    ws.freeze_panes = "B2"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.print_title_rows = "1:1"
    for c, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = width
    for r, row in enumerate(rows, 1):
        height = 132 if r in images else 32
        for c, value in enumerate(row, 1):
            cell = ws.cell(r, c)
            if value is not None:
                if len(value.encode("utf-16-le")) // 2 > 32767:
                    raise ValueError(f"{ws.title} {cell.coordinate} 超出 Excel 容量")
                cell.value = value
                cell.data_type = "s"
                lines = sum(max(1, math.ceil(display_length(line) / (widths[c-1] - 4)))
                            for line in value.split("\n"))
                height = max(height, 12 + 19 * lines)
            color = "163B49" if r == 1 else ("EDF5F6" if r % 2 == 0 else "FAFCFC")
            cell.fill = PatternFill("solid", fgColor=color)
            cell.font = Font(name="Microsoft YaHei", size=11, bold=r == 1 or c == 1,
                             color="FFFFFF" if r == 1 else ("126257" if c == 1 else "20323B"))
            cell.alignment = Alignment(horizontal="left", vertical="center" if r == 1 else "top",
                                       wrap_text=True)
        if height > 409:
            raise ValueError(f"{ws.title} 第 {r} 行过高，请调整列宽或排版，保留原话")
        ws.row_dimensions[r].height = height
        if r in images:
            ws.add_image(images[r], f"D{r}")
    if len(rows) > 1 and not images:
        ws.auto_filter.ref = ws.dimensions


def export(source, output, people=None):
    from openpyxl import Workbook, load_workbook
    if output.suffix.lower() != ".xlsx":
        raise ValueError("输出文件须为 .xlsx")
    shots = parse(source.read_text(encoding="utf-8-sig"))
    cast, images = cast_data(people)
    book = Workbook()
    first = book.active
    first.title = "Sheet1"
    expected = [[HEAD] + shots]
    fill(first, expected[0], [22, 20, 24, 43, 48, 32, 42], {})
    if people:
        expected.append([CAST] + cast)
        fill(book.create_sheet("Sheet2"), expected[1], [18, 22, 80, 27], images)
    buf = BytesIO()
    book.save(buf)
    buf.seek(0)
    check = load_workbook(buf, data_only=False)
    if check.sheetnames != ["Sheet1", "Sheet2"][:len(expected)]:
        raise ValueError("工作表回读失败")
    for sheet, table in zip(check, expected):
        actual = [list(row) for row in sheet.values]
        if actual != table or any(c.data_type == "f" for row in sheet for c in row):
            raise ValueError(f"{sheet.title} 回读与原表不符")
    if images:
        anchors = sorted((im.anchor._from.row+1, im.anchor._from.col+1) for im in check["Sheet2"]._images)
        if anchors != [(r, 4) for r in sorted(images)]:
            raise ValueError("人物图位置核对失败")
    check.close()
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("xb") as dest:
        dest.write(buf.getvalue())
    return f"{output} · {len(shots)} 镜 · {len(cast)} 个人物条目 · {len(images)} 张图"


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="将逐镜文字表另存为 Excel，保留已有文件")
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--characters", type=Path, help="可选人物清单 JSON")
    args = parser.parse_args()
    try:
        print(export(args.source, args.output, args.characters))
    except ImportError:
        sys.exit("导出需要 openpyxl，嵌图另需 Pillow。文字分镜可独立使用。")
    except FileExistsError:
        sys.exit("已有同名文件，请改用新文件名。")
    except (ValueError, OSError) as err:
        sys.exit(f"导出未完成。{err}")
