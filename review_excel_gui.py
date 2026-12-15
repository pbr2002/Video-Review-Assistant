#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
人工辅助视频审核 GUI 工具（纯 tk 兼容版）
兼容：macOS / Python 3.11

本版优化：
1. 选择 Excel 文件后在窗口底部显示状态
2. 当前行号更明显（顶部 banner + 窗口标题）
3. 加载新记录时先刷新 GUI，再自动打开链接
4. 选择“不通过原因”后，直接自动判定为“审核不通过”
5. 移除“审核不通过”按钮
6. 进入下一条时自动清空原因，避免残留
"""

import re
import sys
import logging
import math
import webbrowser
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Optional, Set, Tuple
from urllib.parse import urlparse

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from openpyxl import load_workbook
    from openpyxl.workbook.workbook import Workbook
    from openpyxl.worksheet.worksheet import Worksheet
except ImportError:
    load_workbook = None

    class Workbook:  # type: ignore[no-redef]
        pass

    class Worksheet:  # type: ignore[no-redef]
        pass

#这些是全局配置，规定默认工作表、Excel 关键列名、审核结果枚举值和不通过原因白名单。
DEFAULT_SHEET_NAME = "Sheet1"

COL_VIDEO_ID = "视频ID"
COL_VIDEO_URL = "视频链接"
COL_PLATFORM = "Unnamed: 2"
COL_REVIEW_RESULT = "*审核结果（必填；仅可选择审核通过/审核不通过）"
COL_REASON = "原因（下拉选择，填选项以外会导致上传失败；不通过原因必选！）"

REVIEW_PASS = "审核通过"
REVIEW_FAIL = "审核不通过"

REASON_WHITELIST = [
    "社区注水内容",
    "内容制作粗糙",
    "话题配置不符合活动要求",
    "投稿作品可能存在删除后投稿/作品重复投稿/文件或者链接异常等情况",
    "标题文案无效",
    "专题活动无关",
    "作品重复投稿",
    "作品曝光数据异常",
    "违规传播涉密/著作权内容",
    "违反社区发布规则",
    "不良游戏体验",
    "敏感游戏行为",
    "消极不良引导",
    "游戏相关性低",
    "有效内容不足",
    "作品时长不足，不符合活动要求",
    "图片数量不足，不符合活动要求",
    "其他",
    "复检不通过（慎用）",
]
REASON_SET = set(REASON_WHITELIST)  # type: Set[str]

DEFAULT_INVALID_LINK_REASON = "投稿作品可能存在删除后投稿/作品重复投稿/文件或者链接异常等情况"

logger = logging.getLogger("review_excel_gui")


@dataclass
#这是“当前这一行审核数据”的打包对象，里面放了行号、视频 ID、链接、平台、当前审核结果和原因。
class RowData:
    row_idx: int
    video_id: str
    video_url: str
    platform: str
    current_review_result: str
    current_reason: str

#配置日志输出，后面保存成功、跳过当前行、加载失败这些都会打印到控制台。
def setup_logging() -> None:
    logger.setLevel(logging.INFO)
    logger.handlers = []

    handler = logging.StreamHandler(sys.stdout)
    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    handler.setFormatter(formatter)
    logger.addHandler(handler)

#把表头文本“清洗”一下：去空格、去换行、统一格式，方便做列名匹配。
def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    text = text.replace("\u3000", " ")
    text = text.replace("\n", "")
    text = text.replace("\r", "")
    text = re.sub(r"\s+", "", text)
    return text

#安全地把单元格内容转成字符串；如果是空值，就返回空字符串。
def safe_str(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()

#建立“别名词典”。比如“视频链接”“投稿链接”“作品链接”都映射成同一个标准字段。
def build_header_alias_map() -> Dict[str, str]:
    aliases = {
        COL_VIDEO_ID: ["视频ID", "视频id"],
        COL_VIDEO_URL: ["视频链接", "链接", "作品链接", "投稿链接"],
        COL_PLATFORM: ["Unnamed: 2", "Unnamed:2", "unnamed:2", "平台"],
        COL_REVIEW_RESULT: [
            "*审核结果（必填；仅可选择审核通过/审核不通过）",
            "审核结果",
            "*审核结果",
        ],
        COL_REASON: [
            "原因（下拉选择，填选项以外会导致上传失败；不通过原因必选！）",
            "原因",
        ],
    }

    alias_map = {}  # type: Dict[str, str]
    for canonical, names in aliases.items():
        for name in names:
            alias_map[normalize_text(name)] = canonical
    return alias_map


HEADER_ALIAS_MAP = build_header_alias_map()

#把某个表头值拿来判断，它属于哪个标准列。
def match_header_name(raw_header: Any) -> Optional[str]:
    norm = normalize_text(raw_header)
    if not norm:
        return None

    if norm in HEADER_ALIAS_MAP:
        return HEADER_ALIAS_MAP[norm]

    if "视频链接" in norm:
        return COL_VIDEO_URL
    if "审核结果" in norm:
        return COL_REVIEW_RESULT
    if norm.startswith("原因"):
        return COL_REASON
    if norm in {"unnamed:2", "平台"}:
        return COL_PLATFORM
    if norm == "视频id":
        return COL_VIDEO_ID
    return None

#从 Excel 单元格里提取链接。既支持普通超链接，也支持 =HYPERLINK(...) 公式。
def extract_url_from_cell(cell: Any) -> str:
    if cell is None:
        return ""

    try:
        if cell.hyperlink and cell.hyperlink.target:
            return str(cell.hyperlink.target).strip()
    except Exception:
        pass

    value = cell.value
    if value is None:
        return ""

    text = str(value).strip()
    if not text:
        return ""

    match = re.match(r'^\s*=HYPERLINK\(\s*"([^"]+)"\s*,', text, flags=re.IGNORECASE)
    if match:
        return match.group(1).strip()

    return text

#判断一个字符串看起来像不像合法的 http/https 链接。
def is_probably_url(url: str) -> bool:
    if not url:
        return False
    try:
        parsed = urlparse(url.strip())
        return parsed.scheme in {"http", "https"} and bool(parsed.netloc)
    except Exception:
        return False

#打开 Excel 文件和指定工作表；如果文件不存在、被占用、工作表不存在，就报错
def load_workbook_and_sheet(excel_path: Path, sheet_name: str) -> Tuple[Workbook, Worksheet]:
    if load_workbook is None:
        raise RuntimeError(
            "当前 Python 环境未安装 openpyxl，无法读取 Excel。\n"
            "请在项目目录运行：python3 -m pip install -r requirements.txt"
        )

    if not excel_path.exists():
        raise FileNotFoundError("Excel 文件不存在：{0}".format(excel_path))

    try:
        wb = load_workbook(filename=str(excel_path), read_only=False, data_only=False)
    except PermissionError as exc:
        raise PermissionError(
            "无法读取文件，可能没有权限，或文件正在被其他程序占用：{0}".format(excel_path)
        ) from exc
    except Exception as exc:
        raise RuntimeError("读取 Excel 失败：{0}".format(exc)) from exc

    if sheet_name not in wb.sheetnames:
        raise ValueError("未找到工作表 {0}，现有工作表：{1}".format(sheet_name, wb.sheetnames))

    return wb, wb[sheet_name]

#按列映射把某一行的内容读出来，封装成 RowData。
def locate_columns(ws: Worksheet, header_search_rows: int = 20) -> Tuple[int, Dict[str, int]]:
    required = {COL_VIDEO_URL, COL_REVIEW_RESULT, COL_REASON}
    best_row_idx = None  # type: Optional[int]
    best_map = {}  # type: Dict[str, int]

    search_end = min(header_search_rows, ws.max_row)

    for row_idx in range(1, search_end + 1):
        current_map = {}  # type: Dict[str, int]

        for col_idx in range(1, ws.max_column + 1):
            raw_header = ws.cell(row=row_idx, column=col_idx).value
            canonical = match_header_name(raw_header)
            if canonical and canonical not in current_map:
                current_map[canonical] = col_idx

        if len(current_map) > len(best_map):
            best_map = current_map
            best_row_idx = row_idx

        if required.issubset(set(current_map.keys())):
            best_map = current_map
            best_row_idx = row_idx
            break

    if best_row_idx is None or not required.issubset(set(best_map.keys())):
        raise ValueError(
            "未能识别必要列。必要列包括：{0}；当前识别到：{1}".format(sorted(required), best_map)
        )

    if COL_VIDEO_ID not in best_map:
        logger.warning("未识别到“视频ID”列，后续将显示为空。")
    if COL_PLATFORM not in best_map:
        logger.warning("未识别到“平台”列，后续将显示为空。")

    return best_row_idx, best_map

#把审核结果和原因写回 Excel 当前行。
def get_row_data(ws: Worksheet, row_idx: int, column_map: Dict[str, int]) -> RowData:
    video_id = ""
    if COL_VIDEO_ID in column_map:
        video_id = safe_str(ws.cell(row=row_idx, column=column_map[COL_VIDEO_ID]).value)

    platform = ""
    if COL_PLATFORM in column_map:
        platform = safe_str(ws.cell(row=row_idx, column=column_map[COL_PLATFORM]).value)

    video_url = extract_url_from_cell(ws.cell(row=row_idx, column=column_map[COL_VIDEO_URL]))
    current_review_result = safe_str(ws.cell(row=row_idx, column=column_map[COL_REVIEW_RESULT]).value)
    current_reason = safe_str(ws.cell(row=row_idx, column=column_map[COL_REASON]).value)

    return RowData(
        row_idx=row_idx,
        video_id=video_id,
        video_url=video_url,
        platform=platform,
        current_review_result=current_review_result,
        current_reason=current_reason,
    )


def calculate_review_stats(
    ws: Worksheet,
    header_row_idx: int,
    column_map: Dict[str, int],
) -> Dict[str, int]:
    """统计工作表中的记录数，以及已审核、通过和不通过数量。"""
    stats = {"total": 0, "reviewed": 0, "passed": 0, "failed": 0}
    relevant_fields = [COL_VIDEO_ID, COL_VIDEO_URL, COL_PLATFORM, COL_REVIEW_RESULT, COL_REASON]

    for row_idx in range(header_row_idx + 1, ws.max_row + 1):
        has_record = False
        for field in relevant_fields:
            column_idx = column_map.get(field)
            if column_idx is None:
                continue
            cell = ws.cell(row=row_idx, column=column_idx)
            value = extract_url_from_cell(cell) if field == COL_VIDEO_URL else safe_str(cell.value)
            if value:
                has_record = True
                break

        if not has_record:
            continue

        stats["total"] += 1
        result = safe_str(ws.cell(row=row_idx, column=column_map[COL_REVIEW_RESULT]).value)
        if result == REVIEW_PASS:
            stats["passed"] += 1
        elif result == REVIEW_FAIL:
            stats["failed"] += 1

    stats["reviewed"] = stats["passed"] + stats["failed"]
    return stats

#从开始位置往后找第一条“还没审核”的记录。
def get_next_unreviewed_row(
    ws: Worksheet,
    header_row_idx: int,
    column_map: Dict[str, int],
    start_row: Optional[int],
    skip_reviewed: bool,
) -> Optional[int]:
    review_col = column_map[COL_REVIEW_RESULT]
    begin_row = max(header_row_idx + 1, start_row or (header_row_idx + 1))

    for row_idx in range(begin_row, ws.max_row + 1):
        current_review = safe_str(ws.cell(row=row_idx, column=review_col).value)
        if skip_reviewed:
            if not current_review:
                return row_idx
        else:
            return row_idx

    return None

#从当前行往后找下一条要处理的记录。
def get_next_row_after_current(
    ws: Worksheet,
    column_map: Dict[str, int],
    current_row_idx: int,
    skip_reviewed: bool,
) -> Optional[int]:
    review_col = column_map[COL_REVIEW_RESULT]

    for row_idx in range(current_row_idx + 1, ws.max_row + 1):
        current_review = safe_str(ws.cell(row=row_idx, column=review_col).value)
        if skip_reviewed:
            if not current_review:
                return row_idx
        else:
            return row_idx

    return None

#检查审核结果和原因是否合法：
#通过时，原因必须为空
#不通过时，原因必须在白名单里
def validate_review_result(review_result: str, reason: str) -> Tuple[str, str]:
    if review_result not in {REVIEW_PASS, REVIEW_FAIL}:
        raise ValueError("非法审核结果：{0}".format(review_result))

    if review_result == REVIEW_PASS:
        if reason not in {"", None}:
            raise ValueError("审核通过时原因必须为空，当前为：{0}".format(reason))
        return REVIEW_PASS, ""

    if reason not in REASON_SET:
        raise ValueError("审核不通过时原因必须属于白名单，当前为：{0}".format(reason))

    return REVIEW_FAIL, reason


def write_result_to_row(
    ws: Worksheet,
    row_idx: int,
    column_map: Dict[str, int],
    review_result: str,
    reason: str,
) -> None:
    review_result, reason = validate_review_result(review_result, reason)

    review_col = column_map[COL_REVIEW_RESULT]
    reason_col = column_map[COL_REASON]

    ws.cell(row=row_idx, column=review_col).value = review_result
    if review_result == REVIEW_PASS:
        ws.cell(row=row_idx, column=reason_col).value = None
    else:
        ws.cell(row=row_idx, column=reason_col).value = reason

#真正执行保存动作。如果 Excel/WPS 正占着文件，就提示保存失败。
def save_workbook(wb: Workbook, excel_path: Path) -> None:
    try:
        wb.save(str(excel_path))
    except PermissionError as exc:
        raise PermissionError(
            "保存失败：文件可能正在被 Excel/WPS/Numbers 等程序占用，或当前没有写权限。\n文件：{0}".format(excel_path)
        ) from exc
    except Exception as exc:
        raise RuntimeError("保存失败：{0}".format(exc)) from exc

#尝试用默认浏览器打开视频链接；如果链接空了或格式不对，就返回失败信息。
def maybe_open_url(video_url: str) -> Tuple[bool, str]:
    if not video_url:
        return False, "当前链接为空，不打开浏览器，请手动处理。"

    if not is_probably_url(video_url):
        return False, "当前链接格式明显不合法，不打开浏览器，请手动处理。"

    try:
        opened = webbrowser.open(video_url, new=2)
        if opened:
            return True, "已尝试在默认浏览器中打开当前视频链接。"
        return False, "未能自动打开浏览器，请手动复制链接查看。"
    except Exception as exc:
        return False, "自动打开浏览器失败：{0}".format(exc)

#这是全程序最重要的类。你可以把它理解成“界面 + 主流程控制器”。它既保存当前状态，也响应按钮和下拉框事件。
class RoundedPanel(tk.Frame):
    """A lightweight rounded surface drawn on a canvas behind normal Tk children."""

    def __init__(
        self,
        parent,
        *,
        background,
        surface,
        border=None,
        radius=24,
        border_width=1,
        **kwargs,
    ):
        super().__init__(parent, bg=background, bd=0, highlightthickness=0, **kwargs)
        self._surface = surface
        self._border = border or surface
        self._radius = radius
        self._border_width = border_width
        self._canvas = tk.Canvas(
            self,
            bg=background,
            bd=0,
            highlightthickness=0,
            takefocus=0,
        )
        self._canvas.place(x=0, y=0, relwidth=1, relheight=1)
        self.bind("<Configure>", self._draw_surface, add="+")

    def _draw_surface(self, _event=None):
        width = self.winfo_width()
        height = self.winfo_height()
        if width < 2 or height < 2:
            return

        radius = min(self._radius, width / 2, height / 2)
        steps = 8
        corners = (
            (width - radius, radius, -90),
            (width - radius, height - radius, 0),
            (radius, height - radius, 90),
            (radius, radius, 180),
        )
        points = []
        for center_x, center_y, start_angle in corners:
            for step in range(steps + 1):
                angle = (start_angle + 90 * step / steps) * math.pi / 180
                points.extend(
                    (
                        center_x + radius * math.cos(angle),
                        center_y + radius * math.sin(angle),
                    )
                )

        self._canvas.delete("surface")
        self._canvas.create_polygon(
            *points,
            fill=self._surface,
            outline=self._border,
            width=self._border_width,
            smooth=True,
            splinesteps=24,
            tags="surface",
        )


class RoundedEntry(tk.Frame):
    """Borderless native text field inset into a soft rounded outline."""

    def __init__(self, parent, *, textvariable=None, width=None, foreground="#1c1c1e"):
        surface = getattr(parent, "_surface", parent.cget("bg"))
        super().__init__(parent, bg=surface, bd=0, highlightthickness=0)
        self._surface = surface
        self._border = "#ded5ef"
        self._canvas = tk.Canvas(
            self,
            bg=surface,
            bd=0,
            highlightthickness=0,
            takefocus=0,
        )
        self._canvas.place(x=0, y=0, relwidth=1, relheight=1)
        self.entry = tk.Entry(
            self,
            textvariable=textvariable,
            width=width,
            bg=surface,
            fg=foreground,
            insertbackground=foreground,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=("TkDefaultFont", 11),
        )
        self.entry.pack(fill="both", expand=True, padx=13, pady=7)
        self.bind("<Configure>", self._draw_surface, add="+")
        self.entry.bind("<FocusIn>", self._draw_surface, add="+")
        self.entry.bind("<FocusOut>", self._draw_surface, add="+")

    def _draw_surface(self, _event=None):
        width = self.winfo_width()
        height = self.winfo_height()
        if width < 2 or height < 2:
            return

        radius = min(12, width / 2, height / 2)
        steps = 8
        corners = (
            (width - radius - 1, radius + 1, -90),
            (width - radius - 1, height - radius - 1, 0),
            (radius + 1, height - radius - 1, 90),
            (radius + 1, radius + 1, 180),
        )
        points = []
        for center_x, center_y, start_angle in corners:
            for step in range(steps + 1):
                angle = (start_angle + 90 * step / steps) * math.pi / 180
                points.extend((center_x + radius * math.cos(angle), center_y + radius * math.sin(angle)))

        self._canvas.delete("surface")
        self._canvas.create_polygon(
            *points,
            fill=self._surface,
            outline="#8c75c4" if self.focus_get() == self.entry else self._border,
            width=1,
            smooth=True,
            splinesteps=16,
            tags="surface",
        )


class ReviewApp:
    #初始化窗口、各种状态变量，以及当前工作簿/当前行这些核心对象。
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("视频审核助手")
        self.root.geometry("1180x860")
        self.root.minsize(1040, 760)

        icon_dir = Path(__file__).resolve().parent / "assets" / "video_review.iconset"
        icon_path = icon_dir / "icon_32x32.png"
        self._header_icon = None
        if icon_path.exists():
            try:
                self._header_icon = tk.PhotoImage(master=self.root, file=str(icon_path))
                # Aqua's iconphoto replaces the Dock icon. Let the bundle's ICNS
                # provide the right resolution for Dock magnification and Retina.
                if self.root.tk.call("tk", "windowingsystem") != "aqua":
                    self.root.iconphoto(True, self._header_icon)
            except tk.TclError:
                self._header_icon = None

        self.workbook = None            # type: Optional[Workbook]
        self.worksheet = None           # type: Optional[Worksheet]
        self.excel_path = None          # type: Optional[Path]
        self.column_map = None          # type: Optional[Dict[str, int]]
        self.header_row_idx = None      # type: Optional[int]
        self.current_row = None         # type: Optional[RowData]

        self.file_path_var = tk.StringVar()
        self.sheet_name_var = tk.StringVar(value=DEFAULT_SHEET_NAME)
        self.start_row_var = tk.StringVar()
        self.skip_reviewed_var = tk.BooleanVar(value=True)
        self.auto_open_next_var = tk.BooleanVar(value=True)

        self.selected_file_name_var = tk.StringVar(value="未选择文件")
        self.current_row_banner_var = tk.StringVar(value="当前行：-")
        self.row_idx_var = tk.StringVar(value="-")
        self.video_id_var = tk.StringVar(value="-")
        self.platform_var = tk.StringVar(value="-")
        self.video_url_var = tk.StringVar(value="-")
        self.current_review_var = tk.StringVar(value="-")
        self.current_reason_var = tk.StringVar(value="-")
        self.progress_var = tk.StringVar(value="未加载文件")
        self.status_var = tk.StringVar(value="请先选择 Excel 文件")
        self.total_records_var = tk.StringVar(value="0")
        self.reviewed_records_var = tk.StringVar(value="0")
        self.passed_records_var = tk.StringVar(value="0")
        self.failed_records_var = tk.StringVar(value="0")
        self.pass_rate_var = tk.StringVar(value="0.0%")
        self.review_progress_value = tk.DoubleVar(value=0.0)

        self.reason_var = tk.StringVar(value="")
        self._is_loading_reason = False

        self.BG = "#f5f3f8"
        self.FG = "#211f26"
        self.PANEL_BG = "#ffffff"
        self.MUTED = "#696570"
        self.BORDER = "#e5e1e9"
        self.PRIMARY = "#6650a4"
        self.SUCCESS = "#16836b"
        self.DANGER = "#c83c4a"

        self.style = ttk.Style(self.root)
        self.style.theme_use("clam")
        self._control_images = []
        self._configure_controls()

        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def _control_tile(self, size, radius, fill, border=None):
        """Draw a small rounded image with softened edges for ttk to stretch."""
        image = tk.PhotoImage(master=self.root, width=size, height=size)
        surface_rgb = self.root.winfo_rgb(self.PANEL_BG)
        fill_rgb = self.root.winfo_rgb(fill)
        border_rgb = self.root.winfo_rgb(border or fill)
        center = size / 2
        rows = []
        for y in range(size):
            row = []
            for x in range(size):
                dx = max(0, abs(x + 0.5 - center) - (center - radius))
                dy = max(0, abs(y + 0.5 - center) - (center - radius))
                distance = math.hypot(dx, dy)
                opacity = min(1, max(0, radius - distance + 0.5))
                inner = min(1, max(0, radius - distance - 0.5))
                rgb = (
                    round((outside * (1 - opacity) + edge * (opacity - inner) + inside * inner) / 257)
                    for outside, edge, inside in zip(surface_rgb, border_rgb, fill_rgb)
                )
                row.append("#%02x%02x%02x" % tuple(rgb))
            rows.append("{" + " ".join(row) + "}")
        image.put(" ".join(rows))
        self._control_images.append(image)
        return image

    def _configure_controls(self):
        styles = (
            ("Review.TButton", "#f0ebfa", "#e6dcf7", "#d8caef", "#4f397d", "normal"),
            ("Review.Primary.TButton", "#60469c", "#523884", "#432b72", "#ffffff", "bold"),
        )
        for name, fill, hover, press, foreground, weight in styles:
            element = name + ".surface"
            self.style.element_create(
                element, "image", self._control_tile(34, 13, fill),
                ("pressed", self._control_tile(34, 13, press)),
                ("focus", self._control_tile(34, 13, hover, "#967ec3")),
                ("active", self._control_tile(34, 13, hover)),
                border=13, padding=0, sticky="nsew",
            )
            self.style.layout(name, [(element, {"sticky": "nsew", "children": [
                ("Button.padding", {"sticky": "nsew", "children": [
                    ("Button.label", {"sticky": "nsew"}),
                ]}),
            ]})])
            self.style.configure(name, font=("TkDefaultFont", 11, weight), padding=(16, 8),
                                 foreground=foreground, background=fill)
            self.style.map(name, foreground=[("!disabled", foreground)])

        unchecked = self._control_tile(16, 5, "#ffffff", "#a18bbf")
        checked = self._control_tile(16, 5, self.PRIMARY)
        for x, y in ((4, 7), (5, 8), (6, 9), (7, 8), (8, 7), (9, 6), (10, 5)):
            checked.put("#ffffff", to=(x, y, x + 2, y + 2))
        self.style.element_create(
            "Review.Checkbutton.indicator", "image", unchecked,
            ("selected", checked), padding=(0, 0, 6, 0),
        )
        self.style.layout("Review.TCheckbutton", [
            ("Checkbutton.padding", {"sticky": "nsew", "children": [
                ("Review.Checkbutton.indicator", {"side": "left"}),
                ("Checkbutton.focus", {"side": "left", "children": [
                    ("Checkbutton.label", {"sticky": "w"}),
                ]}),
            ]}),
        ])
        self.style.configure("Review.TCheckbutton", background=self.PANEL_BG,
                             foreground=self.FG, font=("TkDefaultFont", 10), padding=2)
        self.style.map("Review.TCheckbutton", background=[("!disabled", self.PANEL_BG)])

        arrow = tk.PhotoImage(master=self.root, width=26, height=16)
        for x, y in ((5, 5), (6, 6), (7, 7), (8, 8), (9, 7), (10, 6), (11, 5)):
            arrow.put(self.PRIMARY, to=(x, y, x + 2, y + 2))
        self._control_images.append(arrow)
        self.style.element_create("Review.Picker.arrow", "image", arrow, sticky="e")
        self.style.element_create(
            "Review.Picker.field", "image", self._control_tile(34, 13, "#ffffff", "#ded5ef"),
            ("focus", self._control_tile(34, 13, "#ffffff", "#8c75c4")),
            ("active", self._control_tile(34, 13, "#f4effb", "#ded5ef")),
            border=13, padding=0, sticky="nsew",
        )
        self.style.layout("Review.Picker.TButton", [
            ("Review.Picker.field", {"sticky": "nsew", "children": [
                ("Review.Picker.arrow", {"side": "right", "sticky": "e"}),
                ("Button.padding", {"sticky": "nsew", "children": [
                    ("Button.label", {"sticky": "w"}),
                ]}),
            ]}),
        ])
        self.style.configure("Review.Picker.TButton", font=("TkDefaultFont", 11),
                             padding=(12, 7), foreground="#594679")
        self.style.layout("Review.Vertical.TScrollbar", [
            ("Vertical.Scrollbar.trough", {"sticky": "ns", "children": [
                ("Vertical.Scrollbar.thumb", {"expand": "1", "sticky": "ns"}),
            ]}),
        ])
        self.style.configure(
            "Review.Vertical.TScrollbar", troughcolor="#f6f1fa", background="#c6b5e3",
            bordercolor="#f6f1fa", lightcolor="#c6b5e3", darkcolor="#c6b5e3",
            gripcount=0, width=8,
        )
        self.style.map("Review.Vertical.TScrollbar", background=[("active", "#a38acb")])

    def _make_entry(self, parent, textvariable=None, width=None):
        return RoundedEntry(
            parent,
            textvariable=textvariable,
            width=width,
            foreground=self.FG,
        )

    def _make_button(self, parent, text, command, width=None, kind="neutral"):
        style = "Review.Primary.TButton" if kind == "primary" else "Review.TButton"
        return ttk.Button(
            parent,
            text=text,
            command=command,
            width=width,
            cursor="pointinghand",
            style=style,
        )

    def _make_value_label(self, parent, textvariable, wraplength=None, justify="left", font=None):
        lbl = tk.Label(
            parent,
            textvariable=textvariable,
            bg=self.PANEL_BG,
            fg=self.FG,
            anchor="w",
            justify=justify,
            wraplength=wraplength,
            font=font or ("TkDefaultFont", 10),
        )
        return lbl

    def _make_stat(self, parent, column, title, value_var, accent):
        stat = tk.Frame(parent, bg=self.PANEL_BG)
        stat.grid(row=0, column=column, sticky="nsew", padx=17, pady=12)
        stat.columnconfigure(0, weight=1)
        tk.Label(
            stat,
            text=title,
            bg=self.PANEL_BG,
            fg=self.MUTED,
            anchor="w",
            font=("TkDefaultFont", 10),
        ).grid(row=0, column=0, sticky="w")
        tk.Label(
            stat,
            textvariable=value_var,
            bg=self.PANEL_BG,
            fg=accent,
            anchor="w",
            font=("TkDefaultFont", 21, "bold"),
        ).grid(row=1, column=0, sticky="w", pady=(3, 0))
        return stat

    #使用 macOS 原生控件、宽松留白和少量圆角分组，避免每个区域都像独立卡片。
    def _build_ui(self) -> None:
        self.root.configure(bg=self.BG)
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(3, weight=1)

        header = tk.Frame(self.root, bg=self.BG)
        header.grid(row=0, column=0, sticky="ew", padx=24, pady=(16, 11))
        header.columnconfigure(1, weight=1)
        if self._header_icon is not None:
            tk.Label(header, image=self._header_icon, bg=self.BG).grid(
                row=0, column=0, rowspan=2, sticky="w", padx=(0, 12)
            )
        tk.Label(
            header,
            text="视频审核助手",
            bg=self.BG,
            fg=self.FG,
            anchor="w",
            font=("TkDefaultFont", 20, "bold"),
        ).grid(row=0, column=1, sticky="w")
        tk.Label(
            header,
            text="管理 Excel 审核任务，实时查看通过率",
            bg=self.BG,
            fg=self.MUTED,
            anchor="w",
            font=("TkDefaultFont", 11),
        ).grid(row=1, column=1, sticky="w", pady=(2, 0))

        file_panel = RoundedPanel(
            self.root,
            background=self.BG,
            surface=self.PANEL_BG,
            border=self.BORDER,
            radius=34,
            padx=0,
            pady=0,
        )
        file_panel.grid(row=1, column=0, sticky="ew", padx=24, pady=(0, 10))
        file_panel.columnconfigure(0, weight=1)

        tk.Label(
            file_panel,
            text="审核工作簿",
            bg=self.PANEL_BG,
            fg=self.FG,
            anchor="w",
            font=("TkDefaultFont", 13, "bold"),
        ).grid(row=0, column=0, columnspan=3, sticky="w", padx=22, pady=(15, 10))

        self._make_entry(file_panel, textvariable=self.file_path_var).grid(
            row=1, column=0, sticky="ew", padx=(22, 0)
        )
        self._make_button(file_panel, "选择文件…", self.choose_file).grid(
            row=1, column=1, padx=(10, 7)
        )
        start_button = self._make_button(
            file_panel, "开始审核", self.start_review, kind="primary"
        )
        start_button.grid(row=1, column=2, padx=(7, 22))

        options = tk.Frame(file_panel, bg=self.PANEL_BG)
        options.grid(row=2, column=0, columnspan=3, sticky="ew", padx=22, pady=(12, 0))

        tk.Label(
            options,
            text="工作表",
            bg=self.PANEL_BG,
            fg=self.MUTED,
            font=("TkDefaultFont", 10),
        ).grid(row=0, column=0, sticky="w")
        self._make_entry(options, textvariable=self.sheet_name_var, width=14).grid(
            row=0, column=1, sticky="w", padx=(7, 18)
        )

        tk.Label(
            options,
            text="起始行",
            bg=self.PANEL_BG,
            fg=self.MUTED,
            font=("TkDefaultFont", 10),
        ).grid(row=0, column=2, sticky="w")
        self._make_entry(options, textvariable=self.start_row_var, width=8).grid(
            row=0, column=3, sticky="w", padx=(7, 18)
        )

        ttk.Checkbutton(
            options,
            text="跳过已审核行",
            variable=self.skip_reviewed_var,
            style="Review.TCheckbutton",
        ).grid(row=0, column=4, sticky="w", padx=(0, 18))

        ttk.Checkbutton(
            options,
            text="进入新记录时自动打开链接",
            variable=self.auto_open_next_var,
            style="Review.TCheckbutton",
        ).grid(row=0, column=5, sticky="w")

        tk.Label(
            file_panel,
            textvariable=self.selected_file_name_var,
            bg=self.PANEL_BG,
            fg=self.MUTED,
            anchor="w",
            font=("TkDefaultFont", 10),
        ).grid(row=3, column=0, columnspan=3, sticky="w", padx=22, pady=(10, 15))

        stats_panel = RoundedPanel(
            self.root,
            background=self.BG,
            surface=self.PANEL_BG,
            border=self.BORDER,
            radius=34,
            padx=0,
            pady=0,
        )
        stats_panel.grid(row=2, column=0, sticky="ew", padx=24, pady=(0, 10))
        for column in range(5):
            stats_panel.columnconfigure(column, weight=1, uniform="stats")

        stat_cards = [
            ("总记录", self.total_records_var, self.PRIMARY),
            ("已审核", self.reviewed_records_var, "#5b6475"),
            ("审核通过", self.passed_records_var, self.SUCCESS),
            ("审核不通过", self.failed_records_var, self.DANGER),
            ("通过率", self.pass_rate_var, "#7047c4"),
        ]
        for column, (title, value_var, accent) in enumerate(stat_cards):
            self._make_stat(stats_panel, column, title, value_var, accent)
            if column:
                tk.Frame(stats_panel, bg=self.BORDER, width=1, height=38).place(
                    relx=column / 5, rely=0.5, anchor="center"
                )

        main_area = tk.Frame(self.root, bg=self.BG)
        main_area.grid(row=3, column=0, sticky="nsew", padx=24, pady=(0, 8))
        main_area.columnconfigure(0, weight=3, uniform="main")
        main_area.columnconfigure(1, weight=2, uniform="main")
        main_area.rowconfigure(0, weight=1)

        info = RoundedPanel(
            main_area,
            background=self.BG,
            surface=self.PANEL_BG,
            border=self.BORDER,
            radius=34,
            padx=0,
            pady=0,
        )
        info.grid(row=0, column=0, sticky="nsew", padx=(0, 7))
        info.columnconfigure(1, weight=1)

        tk.Label(
            info,
            text="当前作品",
            bg=self.PANEL_BG,
            fg=self.FG,
            anchor="w",
            font=("TkDefaultFont", 16, "bold"),
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=22, pady=(16, 0))

        row_banner = RoundedPanel(
            info,
            background=self.PANEL_BG,
            surface="#f1edfa",
            border="#f1edfa",
            radius=20,
            border_width=0,
            padx=0,
            pady=0,
        )
        row_banner.grid(
            row=1, column=0, columnspan=2, sticky="ew", padx=22, pady=(10, 14)
        )
        tk.Label(
            row_banner,
            textvariable=self.current_row_banner_var,
            bg="#f1edfa",
            fg=self.PRIMARY,
            anchor="w",
            font=("TkDefaultFont", 13, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=14, pady=10)

        tk.Label(
            info, text="视频 ID", bg=self.PANEL_BG, fg=self.MUTED,
            anchor="w", font=("TkDefaultFont", 10),
        ).grid(row=2, column=0, sticky="w", padx=(22, 14), pady=(0, 4))
        self._make_value_label(info, self.video_id_var, font=("TkDefaultFont", 13, "bold")).grid(
            row=3, column=0, sticky="w", padx=(22, 24), pady=(0, 10)
        )
        tk.Label(
            info, text="平台", bg=self.PANEL_BG, fg=self.MUTED,
            anchor="w", font=("TkDefaultFont", 10),
        ).grid(row=2, column=1, sticky="w", padx=22, pady=(0, 4))
        self._make_value_label(info, self.platform_var, font=("TkDefaultFont", 13, "bold")).grid(
            row=3, column=1, sticky="w", padx=22, pady=(0, 10)
        )

        tk.Label(
            info, text="视频链接", bg=self.PANEL_BG, fg=self.MUTED,
            anchor="w", font=("TkDefaultFont", 10),
        ).grid(row=4, column=0, sticky="w", padx=(22, 14), pady=(0, 4))
        url_line = tk.Frame(info, bg=self.PANEL_BG)
        url_line.grid(
            row=5, column=0, columnspan=2, sticky="ew", padx=22, pady=(0, 12)
        )
        url_line.columnconfigure(0, weight=1)
        self._make_value_label(
            url_line, self.video_url_var, wraplength=570,
            font=("TkDefaultFont", 11),
        ).grid(row=0, column=0, sticky="ew", padx=(0, 12))
        self._make_button(url_line, "打开视频", self.on_open_current).grid(
            row=0, column=1, sticky="e"
        )

        detail_row = tk.Frame(info, bg=self.PANEL_BG)
        detail_row.grid(
            row=6, column=0, columnspan=2, sticky="ew", padx=22, pady=(0, 10)
        )
        detail_row.columnconfigure(1, weight=1)
        tk.Label(
            detail_row, text="已有审核", bg=self.PANEL_BG, fg=self.MUTED,
            font=("TkDefaultFont", 10),
        ).grid(row=0, column=0, sticky="w", padx=(0, 12))
        self._make_value_label(detail_row, self.current_review_var, font=("TkDefaultFont", 11, "bold")).grid(
            row=0, column=1, sticky="w"
        )
        tk.Label(
            detail_row, text="已有原因", bg=self.PANEL_BG, fg=self.MUTED,
            font=("TkDefaultFont", 10),
        ).grid(row=1, column=0, sticky="nw", padx=(0, 12), pady=(8, 0))
        self._make_value_label(
            detail_row, self.current_reason_var, wraplength=560,
            font=("TkDefaultFont", 11),
        ).grid(row=1, column=1, sticky="w", pady=(8, 0))

        progress_line = tk.Frame(info, bg=self.PANEL_BG)
        progress_line.grid(
            row=7, column=0, columnspan=2, sticky="ew", padx=22, pady=(2, 16)
        )
        progress_line.columnconfigure(0, weight=1)
        tk.Label(
            progress_line, textvariable=self.progress_var, bg=self.PANEL_BG,
            fg=self.MUTED, anchor="w", font=("TkDefaultFont", 10),
        ).grid(row=0, column=0, sticky="w")
        self.review_progress = tk.Canvas(progress_line, height=8, bg=self.PANEL_BG,
                                         bd=0, highlightthickness=0)
        self.review_progress.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        self.review_progress.bind("<Configure>", self._draw_progress)
        self.review_progress_value.trace_add("write", self._draw_progress)

        action = RoundedPanel(
            main_area,
            background=self.BG,
            surface=self.PANEL_BG,
            border=self.BORDER,
            radius=34,
            padx=0,
            pady=0,
        )
        action.grid(row=0, column=1, sticky="nsew", padx=(7, 0))
        action.columnconfigure(0, weight=1)
        action.columnconfigure(1, weight=1)

        tk.Label(
            action,
            text="审核结论",
            bg=self.PANEL_BG,
            fg=self.FG,
            anchor="w",
            font=("TkDefaultFont", 16, "bold"),
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=22, pady=(16, 0))
        tk.Label(
            action,
            text="确认作品内容后，选择审核结论。",
            bg=self.PANEL_BG,
            fg=self.MUTED,
            anchor="w",
            font=("TkDefaultFont", 10),
        ).grid(row=1, column=0, columnspan=2, sticky="w", padx=22, pady=(5, 14))

        self._make_button(
            action, "审核通过", self.on_pass, kind="primary"
        ).grid(
            row=2, column=0, columnspan=2, sticky="ew", padx=22, pady=(0, 14)
        )

        tk.Label(
            action,
            text="不通过原因",
            bg=self.PANEL_BG,
            fg=self.MUTED,
            anchor="w",
            font=("TkDefaultFont", 10, "bold"),
        ).grid(row=3, column=0, columnspan=2, sticky="w", padx=22, pady=(0, 7))

        self.reason_picker = ttk.Button(
            action, text="选择原因…", command=self._choose_reason,
            style="Review.Picker.TButton", cursor="pointinghand",
        )
        self.reason_picker.grid(row=4, column=0, columnspan=2, sticky="ew", padx=22)

        tk.Label(
            action,
            text="选择原因后会自动保存，并进入下一条。",
            bg=self.PANEL_BG,
            fg=self.MUTED,
            anchor="w",
            justify="left",
            wraplength=350,
            font=("TkDefaultFont", 10),
        ).grid(row=5, column=0, columnspan=2, sticky="w", padx=22, pady=(8, 14))

        tk.Frame(action, height=1, bg=self.BORDER).grid(
            row=6, column=0, columnspan=2, sticky="ew", padx=22, pady=(0, 14)
        )
        self._make_button(action, "跳过", self.on_skip).grid(
            row=7, column=0, sticky="ew", padx=(22, 5), pady=(0, 16)
        )
        self._make_button(action, "保存并退出", self.on_save_and_quit).grid(
            row=7, column=1, sticky="ew", padx=(5, 22), pady=(0, 16)
        )

        self.reason_var.trace_add("write", self.on_reason_selected)

        bottom = tk.Frame(self.root, bg=self.BG)
        bottom.grid(row=4, column=0, sticky="ew", padx=24, pady=(0, 10))
        bottom.columnconfigure(1, weight=1)
        tk.Frame(bottom, height=1, bg=self.BORDER).grid(
            row=0, column=0, columnspan=2, sticky="ew", pady=(0, 10)
        )

        tk.Label(
            bottom,
            text="状态",
            bg=self.BG,
            fg=self.PRIMARY,
            font=("TkDefaultFont", 10, "bold"),
        ).grid(row=1, column=0, sticky="w", padx=(0, 10))
        tk.Label(
            bottom,
            textvariable=self.status_var,
            bg=self.BG,
            fg=self.FG,
            anchor="w",
            font=("TkDefaultFont", 10),
        ).grid(row=1, column=1, sticky="ew")

    def _choose_reason(self):
        action = self.reason_picker.master
        panel = RoundedPanel(action, background=self.BG, surface=self.PANEL_BG,
                             border=self.BORDER, radius=34)
        panel.place(x=0, y=0, relwidth=1, relheight=1)
        panel.columnconfigure(0, weight=1)
        panel.rowconfigure(1, weight=1)
        tk.Label(panel, text="选择不通过原因", bg=self.PANEL_BG, fg=self.FG,
                 font=("TkDefaultFont", 15, "bold")).grid(row=0, column=0, sticky="w", padx=20, pady=15)
        canvas = tk.Canvas(panel, bg=self.PANEL_BG, bd=0, highlightthickness=0, width=1, height=1)
        canvas.grid(row=1, column=0, sticky="nsew", padx=(12, 4), pady=(0, 5))
        scrollbar = ttk.Scrollbar(panel, orient="vertical", command=canvas.yview,
                                  style="Review.Vertical.TScrollbar")
        scrollbar.grid(row=1, column=1, sticky="ns", padx=(0, 16), pady=(0, 5))
        canvas.configure(yscrollcommand=scrollbar.set)
        choices = tk.Frame(canvas, bg=self.PANEL_BG)
        list_window = canvas.create_window(0, 0, anchor="nw", window=choices)
        choices.bind("<Configure>", lambda _: canvas.configure(scrollregion=canvas.bbox("all")))

        def dismiss():
            panel.destroy()
            self.reason_picker.focus_set()

        def select(reason):
            dismiss()
            self.reason_var.set(reason)

        def scroll(event):
            if event.num == 4:
                units = -1
            elif event.num == 5:
                units = 1
            else:
                divisor = 120 if self.root.tk.call("tk", "windowingsystem") == "win32" else 1
                units = -int(event.delta / divisor)
            canvas.yview_scroll(units, "units")
            return "break"

        labels = []

        def move_focus(index, offset):
            labels[max(0, min(index + offset, len(labels) - 1))].focus_set()
            return "break"

        def show_row(row):
            row.configure(bg="#eee7fa")
            top = canvas.canvasy(0)
            bottom = top + canvas.winfo_height()
            start = row.winfo_y()
            end = start + row.winfo_height()
            total = max(1, choices.winfo_height())
            if start < top:
                canvas.yview_moveto(start / total)
            elif end > bottom:
                canvas.yview_moveto((end - canvas.winfo_height()) / total)

        for index, reason in enumerate(REASON_WHITELIST):
            row = tk.Label(
                choices, text=reason, anchor="w", justify="left", bg=self.PANEL_BG,
                fg=self.FG, font=("TkDefaultFont", 11), padx=12, pady=7,
                wraplength=470, cursor="pointinghand", takefocus=True,
            )
            row.pack(fill="x", pady=1)
            row.bind("<ButtonRelease-1>", lambda _, value=reason: select(value))
            row.bind("<Return>", lambda _, value=reason: select(value))
            row.bind("<space>", lambda _, value=reason: select(value))
            row.bind("<Up>", lambda _, n=index: move_focus(n, -1))
            row.bind("<Down>", lambda _, n=index: move_focus(n, 1))
            row.bind("<FocusIn>", lambda _, widget=row: show_row(widget))
            row.bind("<FocusOut>", lambda _, widget=row: widget.configure(bg=self.PANEL_BG))
            row.bind("<Enter>", lambda _, widget=row: widget.configure(bg="#eee7fa"))
            row.bind("<Leave>", lambda _, widget=row: widget.configure(
                bg="#eee7fa" if panel.focus_get() == widget else self.PANEL_BG))
            labels.append(row)

        def resize(event):
            canvas.itemconfigure(list_window, width=event.width)
            for row in labels:
                row.configure(wraplength=max(1, event.width - 24))

        canvas.bind("<Configure>", resize)
        cancel = self._make_button(panel, "取消", dismiss)
        cancel.grid(row=0, column=0, columnspan=2, sticky="e", padx=20, pady=10)
        tk.Label(panel, text="选中后自动保存并进入下一条", fg=self.MUTED,
                 bg=self.PANEL_BG, font=("TkDefaultFont", 10)).grid(
                     row=2, column=0, sticky="w", padx=20, pady=(5, 14))
        for widget in [canvas, choices, cancel, scrollbar, *labels]:
            widget.bindtags((str(panel), *widget.bindtags()))
        panel.bind("<MouseWheel>", scroll)
        if self.root.tk.call("tk", "windowingsystem") == "x11":
            panel.bind("<Button-4>", scroll)
            panel.bind("<Button-5>", scroll)
        panel.bind("<Escape>", lambda _: dismiss())
        panel.bind("<Button-1>", lambda e: dismiss() if e.widget == panel else None)
        labels[-1].bind("<Tab>", lambda _: (cancel.focus_set(), "break")[1])
        cancel.bind("<Shift-Tab>", lambda _: (labels[-1].focus_set(), "break")[1])
        panel.grab_set()
        cancel.focus_set()

    def _draw_progress(self, *_):
        canvas = self.review_progress
        width = canvas.winfo_width()
        canvas.delete("all")
        if width <= 8:
            return
        canvas.create_line(4, 4, width - 4, 4, fill="#eee8f8", width=8, capstyle="round")
        progress = self.review_progress_value.get() / 100
        if progress > 0:
            canvas.create_line(4, 4, 4 + (width - 8) * progress, 4,
                               fill=self.PRIMARY, width=8, capstyle="round")

    def choose_file(self) -> None:
        file_path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[
                ("Excel 文件", "*.xlsx"),
                ("所有文件", "*.*"),
            ],
        )

        if not file_path:
            self.status_var.set("未选择文件。")
            return

        self.file_path_var.set(file_path)
        self.selected_file_name_var.set("当前文件：{0}".format(Path(file_path).name))
        self.status_var.set("工作簿已选好，点击“开始审核”即可载入。")
        self.root.update_idletasks()

    def refresh_review_stats(self) -> None:
        if self.worksheet is None or self.header_row_idx is None or self.column_map is None:
            return

        stats = calculate_review_stats(
            self.worksheet,
            self.header_row_idx,
            self.column_map,
        )
        self.total_records_var.set(str(stats["total"]))
        self.reviewed_records_var.set(str(stats["reviewed"]))
        self.passed_records_var.set(str(stats["passed"]))
        self.failed_records_var.set(str(stats["failed"]))

        rate = (stats["passed"] / stats["total"] * 100) if stats["total"] else 0.0
        self.pass_rate_var.set("{0:.1f}%".format(rate))
        progress = (stats["reviewed"] / stats["total"] * 100) if stats["total"] else 0.0
        self.review_progress_value.set(progress)
        self.progress_var.set("已审核 {0} / {1} 条".format(stats["reviewed"], stats["total"]))

    #把用户填的“起始行”解析成数字，并校验是否合法。
    def parse_start_row(self) -> Optional[int]:
        text = self.start_row_var.get().strip()
        if not text:
            return None
        if not text.isdigit():
            raise ValueError("起始行必须为空或正整数。")
        value = int(text)
        if value <= 0:
            raise ValueError("起始行必须为空或正整数。")
        return value
    '''这是“加载并开始”的总入口，负责：
        检查文件有没有选
        解析工作表和起始行
        确认会覆盖原文件
        打开 Excel
        定位关键列
        找第一条待审核记录
        调用 load_row() 加载它。'''
    def start_review(self) -> None:
        try:
            path_text = self.file_path_var.get().strip()
            if not path_text:
                messagebox.showwarning("提示", "请先选择 Excel 文件。")
                return

            excel_path = Path(path_text).expanduser().resolve()
            sheet_name = self.sheet_name_var.get().strip() or DEFAULT_SHEET_NAME
            start_row = self.parse_start_row()

            confirm = messagebox.askyesno(
                "确认覆盖",
                "该工具会直接覆盖原 Excel 文件。\n\n文件：{0}\n\n是否继续？".format(excel_path),
            )
            if not confirm:
                self.status_var.set("已取消，不会修改原文件。")
                return

            workbook, worksheet = load_workbook_and_sheet(excel_path, sheet_name)
            header_row_idx, column_map = locate_columns(worksheet, header_search_rows=20)

            self.workbook = workbook
            self.worksheet = worksheet
            self.excel_path = excel_path
            self.header_row_idx = header_row_idx
            self.column_map = column_map
            self.refresh_review_stats()

            next_row = get_next_unreviewed_row(
                ws=self.worksheet,
                header_row_idx=self.header_row_idx,
                column_map=self.column_map,
                start_row=start_row,
                skip_reviewed=self.skip_reviewed_var.get(),
            )

            if next_row is None:
                self.clear_current_display()
                self.status_var.set("未找到可处理的记录。")
                messagebox.showinfo("提示", "从当前起点开始，未找到可处理的记录。")
                return

            self.load_row(next_row)
            self.status_var.set("加载成功，开始审核。")

        except Exception as exc:
            logger.exception("加载失败：%s", exc)
            messagebox.showerror("错误", str(exc))
            self.status_var.set("加载失败：{0}".format(exc))
    #把某一条记录真正显示到界面上，同时更新 banner、标题、进度；如果开启自动打开链接，还会自动打开浏览器。
    def load_row(self, row_idx: int) -> None:
        if self.worksheet is None or self.column_map is None:
            return

        row = get_row_data(self.worksheet, row_idx, self.column_map)
        self.current_row = row

        self.row_idx_var.set(str(row.row_idx))
        self.video_id_var.set(row.video_id or "空")
        self.platform_var.set(row.platform or "空")
        self.video_url_var.set(row.video_url or "空")
        self.current_review_var.set(row.current_review_result or "空")
        self.current_reason_var.set(row.current_reason or "空")

        self._is_loading_reason = True
        self.reason_var.set("")
        self._is_loading_reason = False

        self.current_row_banner_var.set(
            "当前行：{0}    视频ID：{1}".format(row.row_idx, row.video_id or "空")
        )
        self.status_var.set(
            "当前正在处理第 {0} 行，视频ID：{1}".format(row.row_idx, row.video_id or "空")
        )
        self.root.title("视频审核助手")

        self.root.update_idletasks()

        if self.auto_open_next_var.get():
            self.root.after(200, self.open_current_url)
    #当没有记录可处理了，或者还没加载文件时，把界面恢复成空状态。
    def clear_current_display(self) -> None:
        self.current_row = None
        self.row_idx_var.set("-")
        self.video_id_var.set("-")
        self.platform_var.set("-")
        self.video_url_var.set("-")
        self.current_review_var.set("-")
        self.current_reason_var.set("-")
        self.progress_var.set("已完成或未加载")
        self.current_row_banner_var.set("当前行：-")
        self.root.title("视频审核助手")

        self._is_loading_reason = True
        self.reason_var.set("")
        self._is_loading_reason = False
    #打开当前记录的视频链接；如果链接无效，会提示“建议判为哪种不通过原因”。
    def open_current_url(self) -> None:
        if self.current_row is None:
            messagebox.showinfo("提示", "当前没有可处理的记录。")
            return

        opened, msg = maybe_open_url(self.current_row.video_url)
        self.status_var.set(msg)

        if not opened:
            if not self.current_row.video_url or not is_probably_url(self.current_row.video_url):
                messagebox.showinfo(
                    "链接提示",
                    "{0}\n\n如需判为不通过，建议原因：\n{1}".format(msg, DEFAULT_INVALID_LINK_REASON),
                )
    #“打开当前视频”按钮的事件函数，本质就是调用 open_current_url()。
    def on_open_current(self) -> None:
        self.open_current_url()
    #这是全程序最值钱的一个函数。它监听“不通过原因”的变化，只要用户选了一个合法原因，就自动触发保存和跳转。
    def on_reason_selected(self, *args) -> None:
        if self._is_loading_reason:
            return

        if self.current_row is None:
            return

        reason = self.reason_var.get().strip()
        if not reason:
            return

        if reason not in REASON_SET:
            self.status_var.set("选择的原因不合法，请重新选择。")
            return

        self.status_var.set(
            "第 {0} 行已选择不通过原因：{1}，正在自动保存...".format(
                self.current_row.row_idx, reason
            )
        )
        self.root.update_idletasks()
        self.save_current_result_and_go_next(REVIEW_FAIL, reason)
    '''这是“保存并流转”的核心函数。它会：
        检查当前是否已加载文件和当前行
        校验审核结果
        写回 Excel
        保存文件
        找下一条
        加载下一条，或者提示全部完成。'''
    def save_current_result_and_go_next(self, review_result: str, reason: str) -> None:
        if self.workbook is None or self.worksheet is None or self.excel_path is None or self.column_map is None:
            messagebox.showwarning("提示", "请先加载 Excel 文件。")
            return

        if self.current_row is None:
            messagebox.showinfo("提示", "当前没有可处理的记录。")
            return

        try:
            review_result, reason = validate_review_result(review_result, reason)
            current_row_idx = self.current_row.row_idx

            write_result_to_row(
                ws=self.worksheet,
                row_idx=current_row_idx,
                column_map=self.column_map,
                review_result=review_result,
                reason=reason,
            )

            save_workbook(self.workbook, self.excel_path)
            self.refresh_review_stats()
            logger.info(
                "保存成功 | row=%s | review_result=%s | reason=%s",
                current_row_idx,
                review_result,
                reason,
            )
            self.status_var.set("第 {0} 行已保存。".format(current_row_idx))

            next_row = get_next_row_after_current(
                ws=self.worksheet,
                column_map=self.column_map,
                current_row_idx=current_row_idx,
                skip_reviewed=self.skip_reviewed_var.get(),
            )

            if next_row is None:
                self.clear_current_display()
                self.status_var.set("全部处理完成。")
                messagebox.showinfo("完成", "全部可处理记录已完成。")
                return

            self.load_row(next_row)

        except Exception as exc:
            logger.exception("保存失败：%s", exc)
            messagebox.showerror("错误", str(exc))
            self.status_var.set("保存失败：{0}".format(exc))
    #点“审核通过”按钮时，调用统一保存函数，并传入“通过 + 空原因”。
    def on_pass(self) -> None:
        self.save_current_result_and_go_next(REVIEW_PASS, "")
    #跳过当前行，不写结果，直接切到下一条。
    def on_skip(self) -> None:
        if self.worksheet is None or self.column_map is None or self.current_row is None:
            messagebox.showinfo("提示", "当前没有可处理的记录。")
            return

        current_row_idx = self.current_row.row_idx
        next_row = get_next_row_after_current(
            ws=self.worksheet,
            column_map=self.column_map,
            current_row_idx=current_row_idx,
            skip_reviewed=self.skip_reviewed_var.get(),
        )

        logger.info("用户跳过当前行 | row=%s", current_row_idx)

        if next_row is None:
            self.clear_current_display()
            self.status_var.set("全部处理完成。")
            messagebox.showinfo("完成", "全部可处理记录已完成。")
            return

        self.load_row(next_row)
    #退出前先保存，再关闭窗口。
    def on_save_and_quit(self) -> None:
        try:
            if self.workbook is not None and self.excel_path is not None:
                save_workbook(self.workbook, self.excel_path)
            self.root.destroy()
        except Exception as exc:
            messagebox.showerror("错误", str(exc))
    #用户点窗口右上角关闭时，先弹确认框，再决定是否退出。
    def on_close(self) -> None:
        confirm = messagebox.askyesno("退出确认", "确定退出吗？")
        if not confirm:
            return
        self.on_save_and_quit()

#初始化日志，创建 Tkinter 根窗口，实例化 ReviewApp，最后启动 mainloop()。
def main() -> int:
    setup_logging()
    root = tk.Tk()
    app = ReviewApp(root)
    try:
        from _video_review_macos import set_dock_icon
    except ImportError:
        pass
    else:
        if not set_dock_icon():
            logger.warning("无法载入应用图标")
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
