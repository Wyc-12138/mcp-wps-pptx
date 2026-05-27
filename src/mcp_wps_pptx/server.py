"""mcp-wps-pptx MCP Server — 通过 Windows COM 实时操控 WPS 演示程序."""

import sys
import os
import traceback
from pathlib import Path
from typing import Any

from mcp.server.fastmcp import FastMCP

# ---------------------------------------------------------------------------
# Platform guard
# ---------------------------------------------------------------------------

if sys.platform != "win32":
    print(
        "ERROR: mcp-wps-pptx only runs on Windows (requires WPS COM automation).\n"
        f"Current platform: {sys.platform}",
        file=sys.stderr,
    )
    sys.exit(1)

# ---------------------------------------------------------------------------
# MCP server
# ---------------------------------------------------------------------------

mcp = FastMCP("mcp-wps-pptx")

# ---------------------------------------------------------------------------
# WPS COM wrapper
# ---------------------------------------------------------------------------

# Slide layout constants (matching WPS / PowerPoint ppLayoutType)
LAYOUTS = {
    "title": 1,            # ppLayoutTitle – 标题页
    "text": 2,             # ppLayoutText – 标题+正文
    "two_column": 3,       # ppLayoutTwoColumnText
    "table": 4,            # ppLayoutTable
    "text_and_chart": 5,   # ppLayoutTextAndChart
    "chart_and_text": 6,   # ppLayoutChartAndText
    "title_only": 11,      # ppLayoutTitleOnly
    "blank": 12,           # ppLayoutBlank
}

# Reverse map for display
LAYOUT_NAMES = {v: k for k, v in LAYOUTS.items()}


class WPSApp:
    """Manage the WPS COM application singleton."""

    def __init__(self) -> None:
        self._app: Any = None

    @property
    def app(self) -> Any:
        if self._app is None:
            import win32com.client

            try:
                self._app = win32com.client.Dispatch("KWPP.Application")
            except Exception:
                try:
                    # Some WPS versions use different ProgID
                    self._app = win32com.client.Dispatch("WPP.Application")
                except Exception as exc:
                    raise RuntimeError(
                        "Cannot connect to WPS. Please make sure WPS Office is installed.\n"
                        "Download: https://www.wps.cn/\n"
                        f"COM error: {exc}"
                    ) from exc
        return self._app

    def ensure_visible(self) -> None:
        """Make WPS window visible."""
        try:
            self.app.Visible = True
        except Exception:
            pass

    @property
    def active_presentation(self) -> Any:
        """Return the active presentation, or None."""
        try:
            presentations = self.app.Presentations
            if presentations.Count > 0:
                return presentations.Item(1)
        except Exception:
            pass
        return None

    @property
    def active_slide(self) -> Any:
        """Return the currently active slide, or None."""
        pres = self.active_presentation
        if pres is None:
            return None
        try:
            view = self.app.ActiveWindow.View
            return view.Slide
        except Exception:
            # Fallback: first slide
            try:
                return pres.Slides.Item(1)
            except Exception:
                return None

    def create_presentation(self) -> Any:
        """Create a new blank presentation and return it."""
        self.ensure_visible()
        presentations = self.app.Presentations
        return presentations.Add()

    def add_slide(self, layout_name: str = "blank") -> Any:
        """Add a slide with the given layout, return the slide object."""
        pres = self.active_presentation
        if pres is None:
            pres = self.create_presentation()

        layout_val = LAYOUTS.get(layout_name, LAYOUTS["blank"])
        slide_count = pres.Slides.Count
        slide = pres.Slides.Add(slide_count + 1, layout_val)

        # Navigate to the new slide
        try:
            self.app.ActiveWindow.View.GotoSlide(slide.SlideIndex)
        except Exception:
            pass

        return slide


wps = WPSApp()


def _to_pt(emus: int) -> float:
    """Convert EMU to points (approximate, for display)."""
    return round(emus / 12700, 1)


# ---------------------------------------------------------------------------
# Tools
# ---------------------------------------------------------------------------

@mcp.tool()
def launch_wps(visible: bool = True) -> str:
    """启动 WPS 演示程序（或连接已运行的实例）。

    Args:
        visible: 是否显示 WPS 窗口，默认 True。
    """
    try:
        app = wps.app
        app.Visible = visible
        return "WPS 演示程序已启动（或已连接运行中的实例）。"
    except RuntimeError as e:
        return str(e)


@mcp.tool()
def create_presentation() -> str:
    """新建一个空白演示文稿。"""
    try:
        pres = wps.create_presentation()
        count = pres.Slides.Count
        return f"已创建新演示文稿，当前 {count} 页幻灯片。"
    except Exception as e:
        return f"错误：{e}\n{traceback.format_exc()}"


@mcp.tool()
def list_slide_layouts() -> str:
    """列出所有可用的幻灯片版式名称，供 add_slide 使用。"""
    lines = ["可用的幻灯片版式："]
    for name, val in sorted(LAYOUTS.items(), key=lambda x: x[1]):
        lines.append(f"  {val:>2} — {name}")
    return "\n".join(lines)


@mcp.tool()
def add_slide(layout: str = "blank") -> str:
    """在当前演示文稿末尾添加一页幻灯片。

    Args:
        layout: 版式名称，可选: title, text, two_column, table,
                text_and_chart, chart_and_text, title_only, blank。
                默认 blank（空白页）。
    """
    if layout not in LAYOUTS:
        return (
            f"未知版式: '{layout}'。\n"
            f"可用版式: {', '.join(LAYOUTS.keys())}\n"
            f"请调用 list_slide_layouts 查看详情。"
        )
    try:
        slide = wps.add_slide(layout)
        idx = slide.SlideIndex
        name = LAYOUT_NAMES.get(slide.Layout, layout)
        return f"已添加第 {idx} 页幻灯片（版式: {name}）。"
    except Exception as e:
        return f"错误：{e}"


@mcp.tool()
def add_title(text: str) -> str:
    """在当前幻灯片的标题占位符填入文字。

    Args:
        text: 标题内容。
    """
    slide = wps.active_slide
    if slide is None:
        return "错误：没有打开任何演示文稿，请先调用 create_presentation。"

    try:
        title = slide.Shapes.Title.TextFrame.TextRange
        title.Text = text
        return f"已设置标题: {text}"
    except Exception:
        # No title placeholder — create a textbox at the top
        try:
            left, top, width, height = 50, 40, 860, 80
            tb = slide.Shapes.AddTextbox(1, left, top, width, height)  # msoTextOrientationHorizontal=1
            tb.TextFrame.TextRange.Text = text
            tb.TextFrame.TextRange.Font.Size = 36
            tb.TextFrame.TextRange.Font.Bold = True
            return f"已添加标题文本框: {text}"
        except Exception as e2:
            return f"错误：无法添加标题 — {e2}"


@mcp.tool()
def add_body_text(text: str) -> str:
    """在当前幻灯片的正文占位符填入文字。

    Args:
        text: 正文内容。可用 \\n 换行。
    """
    slide = wps.active_slide
    if slide is None:
        return "错误：没有打开任何演示文稿，请先调用 create_presentation。"

    # Replace literal \n (as typed by model) with actual newlines
    text = text.replace("\\n", "\n")

    # Try body placeholder first
    try:
        for shape in slide.Shapes:
            if shape.HasTextFrame:
                tf = shape.TextFrame
                if tf.HasText and "Click to add text" in str(tf.TextRange.Text).lower():
                    tf.TextRange.Text = text
                    return f"已填入正文。"
    except Exception:
        pass

    # Fallback: add a textbox in the body area
    try:
        left, top, width, height = 50, 140, 860, 400
        tb = slide.Shapes.AddTextbox(1, left, top, width, height)
        tb.TextFrame.TextRange.Text = text
        tb.TextFrame.TextRange.Font.Size = 20
        return f"已添加正文文本框。"
    except Exception as e:
        return f"错误：{e}"


@mcp.tool()
def add_bullet_points(items: str) -> str:
    """在当前幻灯片添加项目符号列表。

    Args:
        items: 项目列表，每行一项。例如:
              "第一点\n第二点\n第三点"
    """
    slide = wps.active_slide
    if slide is None:
        return "错误：没有打开任何演示文稿，请先调用 create_presentation。"

    items = items.replace("\\n", "\n")
    bullet_texts = [line.strip() for line in items.split("\n") if line.strip()]

    if not bullet_texts:
        return "错误：items 不能为空。"

    try:
        left, top, width, height = 60, 140, 840, 400
        tb = slide.Shapes.AddTextbox(1, left, top, width, height)
        tr = tb.TextFrame.TextRange
        tr.Font.Size = 20

        for i, bt in enumerate(bullet_texts):
            if i == 0:
                tr.Text = bt
            else:
                tr.InsertAfter("\r" + bt)  # WPS uses \r for paragraph breaks

        # Apply bullet formatting to all paragraphs
        for para in tr.Paragraphs():
            try:
                para.ParagraphFormat.Bullet.Type = 1  # ppBulletUnnumbered
            except Exception:
                pass

        return f"已添加 {len(bullet_texts)} 条项目符号。"
    except Exception as e:
        return f"错误：{e}"


@mcp.tool()
def add_image(image_path: str, left: int = 50, top: int = 120, width: int = 0, height: int = 0) -> str:
    """在当前幻灯片插入图片。

    Args:
        image_path: 图片文件路径（本地绝对路径或相对路径）。
        left:   左边距（单位：磅），默认 50。
        top:    上边距（单位：磅），默认 120。
        width:  图片宽度（单位：磅），0 = 保持原比例。
        height: 图片高度（单位：磅），0 = 保持原比例。
    """
    slide = wps.active_slide
    if slide is None:
        return "错误：没有打开任何演示文稿，请先调用 create_presentation。"

    img_path = Path(image_path).resolve()
    if not img_path.exists():
        return f"错误：图片文件不存在 — {img_path}"
    if not img_path.is_file():
        return f"错误：路径不是文件 — {img_path}"

    try:
        shape = slide.Shapes.AddPicture(
            str(img_path),
            False,   # LinkToFile
            True,    # SaveWithDocument
            left, top,
            width if width > 0 else -1,
            height if height > 0 else -1,
        )
        return f"已插入图片: {img_path.name}（位置: left={left}, top={top}）。"
    except Exception as e:
        return f"错误：{e}"


@mcp.tool()
def add_table(rows: int, cols: int, data: str = "",
              left: int = 50, top: int = 120, width: int = 860, height: int = 300) -> str:
    """在当前幻灯片插入表格。

    Args:
        rows:   行数。
        cols:   列数。
        data:   表格数据，用逗号分隔，用换行分隔行。第一行作表头。
                例如: "项目,状态,进度\n模块A,完成,100%\n模块B,进行中,60%"
        left:   左边距（磅）。
        top:    上边距（磅）。
        width:  表格总宽度（磅）。
        height: 表格总高度（磅）。
    """
    slide = wps.active_slide
    if slide is None:
        return "错误：没有打开任何演示文稿，请先调用 create_presentation。"

    try:
        table_shape = slide.Shapes.AddTable(rows, cols, left, top, width, height)
        table = table_shape.Table

        if data:
            data = data.replace("\\n", "\n")
            lines = data.strip().split("\n")
            for r in range(min(rows, len(lines))):
                cells = [c.strip() for c in lines[r].split(",")]
                for c in range(min(cols, len(cells))):
                    val = cells[c]
                    # Strip quotes if present
                    if val.startswith('"') and val.endswith('"'):
                        val = val[1:-1]
                    table.Cell(r + 1, c + 1).Shape.TextFrame.TextRange.Text = val

        return f"已插入 {rows}×{cols} 表格。"
    except Exception as e:
        return f"错误：{e}"


@mcp.tool()
def add_shape(shape_type: str = "rectangle",
              left: int = 100, top: int = 100, width: int = 200, height: int = 100,
              fill_color: str = "") -> str:
    """在当前幻灯片插入一个形状。

    Args:
        shape_type: 形状类型 — rectangle, rounded_rectangle, oval,
                    arrow_right, arrow_left, arrow_up, arrow_down, line, triangle。
        left:       左边距（磅）。
        top:        上边距（磅）。
        width:      宽度（磅）。
        height:     高度（磅）。
        fill_color: 填充颜色，可选，如 "#4472C4" 或 "red"。留空则默认蓝色。
    """
    SHAPE_TYPES = {
        "rectangle": 1,           # msoShapeRectangle
        "rounded_rectangle": 5,   # msoShapeRoundedRectangle
        "oval": 9,                # msoShapeOval
        "arrow_right": 33,        # msoShapeRightArrow
        "arrow_left": 34,         # msoShapeLeftArrow
        "arrow_up": 35,           # msoShapeUpArrow
        "arrow_down": 36,         # msoShapeDownArrow
        "line": 59,               # msoShapeLine
        "triangle": 7,            # msoShapeIsoscelesTriangle
    }

    if shape_type not in SHAPE_TYPES:
        return (
            f"未知形状: '{shape_type}'。\n"
            f"可选: {', '.join(SHAPE_TYPES.keys())}"
        )

    slide = wps.active_slide
    if slide is None:
        return "错误：没有打开任何演示文稿，请先调用 create_presentation。"

    try:
        shape = slide.Shapes.AddShape(SHAPE_TYPES[shape_type], left, top, width, height)
        if fill_color:
            try:
                shape.Fill.ForeColor.RGB = _parse_color(fill_color)
            except Exception:
                pass
        return f"已添加 {shape_type} 形状（{left},{top} {width}×{height}）。"
    except Exception as e:
        return f"错误：{e}"


def _parse_color(color: str) -> int:
    """Parse a color string like '#4472C4' or 'red' into an RGB integer.

    Simple implementation — for production, use a color library.
    """
    COLOR_MAP = {
        "red": 0xFF0000, "green": 0x00FF00, "blue": 0x0000FF,
        "white": 0xFFFFFF, "black": 0x000000, "yellow": 0xFFFF00,
        "orange": 0xFFA500, "purple": 0x800080, "gray": 0x808080, "grey": 0x808080,
        "cyan": 0x00FFFF, "magenta": 0xFF00FF,
    }
    color_lower = color.strip().lower()
    if color_lower in COLOR_MAP:
        return COLOR_MAP[color_lower]
    # Parse hex
    if color.startswith("#"):
        h = color[1:]
        if len(h) == 6:
            return int(h, 16)
        if len(h) == 3:
            h = "".join(c * 2 for c in h)
            return int(h, 16)
    raise ValueError(f"Cannot parse color: {color}")


@mcp.tool()
def set_slide_background(color: str) -> str:
    """设置当前幻灯片的背景颜色。

    Args:
        color: 颜色名或十六进制色值，如 "white"、"#1A1A2E"。
    """
    slide = wps.active_slide
    if slide is None:
        return "错误：没有打开任何演示文稿，请先调用 create_presentation。"

    try:
        rgb = _parse_color(color)
        slide.FollowMasterBackground = False
        slide.Background.Fill.ForeColor.RGB = rgb
        slide.Background.Fill.Solid()
        return f"已将第 {slide.SlideIndex} 页背景色设为 {color}。"
    except ValueError as e:
        return f"错误：{e}"
    except Exception as e:
        return f"错误：{e}"


@mcp.tool()
def save_presentation(filepath: str) -> str:
    """保存当前演示文稿到指定路径。

    Args:
        filepath: 保存路径，例如 "C:\\Users\\me\\Desktop\\demo.pptx"。
                  如果只给文件名，保存到当前工作目录。
    """
    pres = wps.active_presentation
    if pres is None:
        return "错误：没有打开任何演示文稿，请先调用 create_presentation。"

    path = Path(filepath)
    if not path.is_absolute():
        path = Path.cwd() / path
    if path.suffix.lower() not in (".pptx", ".ppt"):
        path = path.with_suffix(".pptx")

    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        pres.SaveAs(str(path))
        return f"已保存到: {path}"
    except Exception as e:
        return f"保存失败：{e}"


@mcp.tool()
def get_slide_count() -> str:
    """获取当前演示文稿的幻灯片总数。"""
    pres = wps.active_presentation
    if pres is None:
        return "当前没有打开的演示文稿。"
    try:
        total = pres.Slides.Count
        try:
            current = wps.active_slide.SlideIndex
        except Exception:
            current = total
        return f"共 {total} 页幻灯片，当前在第 {current} 页。"
    except Exception as e:
        return f"错误：{e}"


@mcp.tool()
def goto_slide(index: int) -> str:
    """跳转到指定幻灯片。

    Args:
        index: 幻灯片序号（从 1 开始）。
    """
    pres = wps.active_presentation
    if pres is None:
        return "错误：没有打开任何演示文稿，请先调用 create_presentation。"

    try:
        total = pres.Slides.Count
        if index < 1 or index > total:
            return f"错误：序号 {index} 超出范围（共 {total} 页）。"
        wps.app.ActiveWindow.View.GotoSlide(index)
        return f"已跳转到第 {index} 页。"
    except Exception as e:
        return f"错误：{e}"


@mcp.tool()
def close_presentation() -> str:
    """关闭当前演示文稿（不会自动保存）。"""
    pres = wps.active_presentation
    if pres is None:
        return "当前没有打开的演示文稿。"
    try:
        pres.Close()
        return "已关闭演示文稿。"
    except Exception as e:
        return f"错误：{e}"


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main() -> None:
    """Run the MCP server via stdio."""
    mcp.run()


if __name__ == "__main__":
    main()
