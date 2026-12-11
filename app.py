import base64
import copy
import json
import os
import subprocess
import sys
import threading
import tempfile
from datetime import datetime
import ctypes
from ctypes import wintypes
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

try:
    import windnd
except ImportError:
    windnd = None


APP_DIR = Path(__file__).resolve().parent
MAPPER = APP_DIR / "excel_mapper.ps1"
# 上架全流程的第④步：把文件 C 的 EAN 写进 Product ID，并把文件 C 里已分配的
# 行按红→黄→蓝循环填充颜色标记（不再删除）。
EAN_MAPPER = APP_DIR / "excel_ean.ps1"
EAN_INSUFFICIENT_CODE = "EAN_INSUFFICIENT"
EAN_INSUFFICIENT_MESSAGE = "匹配商品上架模板EAN不足，请更新EAN编码文件。"
# 填充结束后的 Excel 残留清扫（C44）。Excel 自动化实例即使调过 Quit() 也可能
# 留在后台；实例非正常退出后，Office 还会以 /restore 拉起一个停在「开始屏幕」
# 的可见 Excel。整批任务结束后按「本批开始时间」定向清理：只碰本批期间新出现
# 的 /automation 与 /restore 实例，绝不碰用户自己打开的表格。
# {since} 由 build_excel_sweep_command 填入；脚本里不使用 .format，避免大括号冲突。
EXCEL_SWEEP_SCRIPT = """$ErrorActionPreference = 'SilentlyContinue'
$since = [datetime]::ParseExact('{since}', 'yyyy-MM-ddTHH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)
$cutoff = Get-Date
# 第 1 轮：本批期间产生的自动化实例（可见的 /restore 恢复窗口不在此列）。
Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'" |
    Where-Object {
        $_.CommandLine -and $_.CommandLine -match '/automation' -and
        $_.CreationDate -and $_.CreationDate -ge $since -and $_.CreationDate -lt $cutoff
    } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
Start-Sleep -Milliseconds 900
# 第 2 轮：清理因上一轮结束而由 Office 重新拉起的恢复窗口。只认 /restore，
# 这样即使此时用户正好开始新一批填充（它的 Excel 是 /automation），也不会误伤。
Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'" |
    Where-Object {
        $_.CommandLine -and $_.CommandLine -match '/restore' -and
        $_.CreationDate -and $_.CreationDate -ge $since
    } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
"""


def build_excel_sweep_command(since):
    """构造残留清扫命令。since 之前就已存在的 Excel 一律不动。"""
    stamp = since.strftime("%Y-%m-%dT%H:%M:%S")
    return [
        "powershell.exe",
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-Command",
        EXCEL_SWEEP_SCRIPT.replace("{since}", stamp),
    ]
APP_ICON = APP_DIR / "assets" / "app_icon.ico"
SETTINGS_PATH = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".config") / "WalmartShelfAssistant" / "settings.json"
PROFILE_LABELS = {"商品基础数据": "Mainline", "自定义SKU": "Req02", "获取价格数据": "Req03", "上传价格数据": "Req04", "物流数据": "Req05"}
PROFILE_KEYS = {value: label for label, value in PROFILE_LABELS.items()}
# 合并方案只在界面层存在：它复用「自定义SKU」与「物流数据」的路径、范围与常量变量，
# 不进入 PROFILE_LABELS，因此五个方案的初始化、保存与路径记忆遍历都不受影响。
COMBO_LABEL = "自定义SKU/物流数据"
COMBO_CODE = "Combo02_05"
# 合并页由这两个方案拼成，改其中任一方案的文件都会影响合并页的显示与状态栏。
COMBO_MEMBERS = ("自定义SKU", "物流数据")
# 「上架全流程」把三个方案串成一条流水线（选品 → 价格计算 → 价格信息），
# 末尾接第④步：从文件 C 取 EAN 写入 Product ID，并把已分配行按红/黄/蓝填充标记。
# 与合并方案一样只在界面层存在，复用三个子方案的路径/范围/常量变量。
CHAIN_LABEL = "上架全流程"
CHAIN_CODE = "Chain01_03_04"
CHAIN_MEMBERS = ("商品基础数据", "获取价格数据", "上传价格数据")
# 「一键生成」：三件互不依赖的事同时跑——上架全流程、自定义SKU、物流数据
# （上架全流程内部仍是四步串行，含 EAN 分配）。它同样只是界面层的组合：① ② ③
# 分别绑定下面几个组合项/单方案已经在用的那一份变量，没有第二套配置。
TRIPLE_LABEL = "一键生成"
TRIPLE_CODE = "Triple02_05_010304"
# 三块任务各用哪一份路径/范围/常量。页面顺序（C32）是 ① 上架全流程、② 自定义SKU、
# ③ 物流数据；本元组只是登记「哪几个任务」，并行执行无先后，顺序仅供参考。
# 注意：它目前没有任何代码读取，页面结构以 _build_triple_page 为准——改顺序时
# 两处都要改，别把它当成驱动页面的唯一来源。
TRIPLE_TASKS = (CHAIN_LABEL, "自定义SKU", "物流数据")
# 「一键生成」的输入框绑在这四个方案上，任一被改都要刷新本页的状态栏与缺项框。
TRIPLE_MEMBERS = ("自定义SKU", "物流数据", "商品基础数据", "获取价格数据")
# 本页的拖放不需要翻译表：每个输入框在 _file_row 里就绑好了自己的变量、
# 控件键与所属方案（kind / profile_label），拖入后直接复用单方案那条校验链。
# 第④步的输入文件：一列 EAN 编码，分配后用红/黄/蓝循环填充颜色标记（不删除）。
CHAIN_EAN_LABEL = "文件 C（EAN编码）"
# 派生输出名的后缀（2026-12-11 用户裁决，C43）：程序自动算出的输出文件名一律是
# 「<模板主名>_已填充<扩展名>」，不再与模板同名。这样产物一眼可辨是填充结果，
# 也让「A 与模板同目录时派生值正好等于模板」这个长期坑从根上不存在——不再依赖
# 「撞上输入才改名」的条件判断。用户手选/手填的输出不受影响，撞上输入仍照 C37
# 拦截。
FILLED_SUFFIX = "_已填充"


def filled_output_name(target):
    """模板文件名 → 默认输出文件名：主名 + FILLED_SUFFIX + 扩展名（C43）。

    幂等：主名已以「_已填充」结尾时原样返回，避免拿上次产物继续跑时累积成
    「X_已填充_已填充.xlsx」。扩展名保留原样（.xls / .xlsx / .xlsm 都可）。
    """
    name = Path(target).name
    stem = Path(target).stem
    if stem.endswith(FILLED_SUFFIX):
        return name
    return stem + FILLED_SUFFIX + Path(target).suffix


def legacy_output_path(source, target):
    """旧规则（C43 之前）的派生值：A 目录 + 模板名本身，不含「_已填充」。

    只用于识别**老配置里存下来的输出**——那是程序写的，不是用户手填的。不识别
    的话，升级后它会被当成手填值，换模板时不再跟随（正是用户以前报过的现象）。
    """
    if not source or not target:
        return ""
    return str(Path(source).parent / Path(target).name)
# 「文件 A」在七个方案里统一叫「初始数据」（2026-11-27 用户裁决）。它是待填充的
# 原始选品表，也是整条流水线的起点；叫「源数据」会和「同步物流数据的源数据」
# 这类叙述撞词，读起来分不清指的是文件还是文件里的行。单方案页、合并页、链页
# 与两处校验提示全部引用这一个常量，改文案只改这里。
SOURCE_LABEL = "文件 A（初始数据）"
# 「文件 B」按各方案实际要填的模板命名（2026-11-27 用户裁决，T120；C30 起合并页
# 也查这张表）。七个位置共五种叫法：商品基础数据与上传价格数据都指向同一份上架
# 模板，物流数据（含合并页 ②）同一份物流模板。键是方案名，链页不在这张表里
# （它自己有 B=价格模板、D=上架模板）。
# C30：合并页 ① 原本单列一张 COMBO_TARGET_LABELS 叫「（自定义SKU）」，用户后来
# 要求统一成「（自定义模板）」。两表内容随之完全重合，故收成这一张——合并页与
# 单方案页的 B 行文案从此只有一个来源，不会再出现「同名方案两个叫法」。
TARGET_LABELS = {
    "商品基础数据": "文件 B（上架模板）",
    "获取价格数据": "文件 B（价格模板）",
    "上传价格数据": "文件 B（上架模板）",
    "自定义SKU": "文件 B（自定义模板）",
    "物流数据": "文件 B（物流模板）",
}
# 方案下拉的显示顺序（2026-11-27 用户指定）：「一键生成」排第一（C28 起它也就是
# 启动默认页），其后是全流程与合并项，三个单方案按「基础数据 → 价格读取 → 价格
# 上传」的业务先后排列。顺序只影响下拉列表与默认页，不改变任何内部键或持久化键。
PROFILE_ORDER = (
    TRIPLE_LABEL,
    CHAIN_LABEL,
    COMBO_LABEL,
    "商品基础数据",
    "获取价格数据",
    "上传价格数据",
    "自定义SKU",
    "物流数据",
)
# 覆盖全部八个方案：五个单方案 + 三个界面层组合项。
ALL_PROFILE_LABELS = PROFILE_ORDER
# 少一个或多一个都会让下拉漏项，且只在下拉里看得出来，因此在导入时就断言。
if set(PROFILE_ORDER) != set(PROFILE_LABELS) | {COMBO_LABEL, CHAIN_LABEL, TRIPLE_LABEL}:
    raise RuntimeError("PROFILE_ORDER 与方案集合不一致：请同步 PROFILE_LABELS / 组合方案标签")
PROFILE_CODE_BY_LABEL = {
    **PROFILE_LABELS,
    COMBO_LABEL: COMBO_CODE,
    CHAIN_LABEL: CHAIN_CODE,
    TRIPLE_LABEL: TRIPLE_CODE,
}
PATH_KEYS = ("source", "target", "output")
# 路径记忆（店铺）只保存「输入路径」；output 是产物路径，每次切店/启动按当前店铺
# 的模板名 + 文件 A 目录重新生成，不随店铺记忆保存（各店铺模板名不同，不能串用）。
MEMORY_KEYS = ("source", "target")
ROW_MODES = ("Visible", "All")
PALETTE = {
    "canvas": "#f6f7f9",
    "surface": "#ffffff",
    "text": "#252b32",
    "heading": "#18212b",
    "muted": "#66717e",
    "border": "#cbd2dc",
    "border_soft": "#dce2e9",
    "disabled": "#edf0f3",
    "accent": "#0071ce",
    "accent_hover": "#005eae",
    "accent_pressed": "#004f99",
    "accent_soft": "#e8f2fc",
    "success": "#197348",
    "warning": "#b45309",
    "warning_soft": "#fff8eb",
    "error": "#b63838",
}
SPACING = {
    "outer_x": 28,
    "outer_y": 18,
    "section_gap": 14,
    "button_x": 14,
    "button_y": 8,
    "entry": 9,
    "constant_entry": 4,
}
TYPO = {
    "body": ("Microsoft YaHei UI", 10),
    "section": ("Microsoft YaHei UI", 11, "bold"),
    "title": ("Microsoft YaHei UI", 22, "bold"),
}
# 方案页滚动视口的高度分配：页面区可以伸缩，但不能小到放不下两行输入。
PAGE_AREA_MIN_HEIGHT = 120
# 常量列弹窗按内容量取尺寸：22 项的主线需要滚动区，4 项与 3 项的支线够放两行。
CONSTANTS_WINDOW_SIZE = {
    # 宽度统一 900（与主窗口默认宽、与商品基础数据一致）：窄窗 780 会让两列输入框
    # 与其它方案对不齐，切换方案时窗口左右边缘跳动。高度按内容需求反推。
    "商品基础数据": (900, 486),
    # 4 项与 3 项都是两行，面板需求高 101px。原来给 168 时客户区只剩 137px，
    # 减去内边距 24 与顶栏 35 后放不下 101px 的面板，第三行输入框被窗口底边切掉；
    # 200 留了 9px 余量，缩放主题下也不至于再截断。
    "上传价格数据": (900, 200),
    "物流数据": (900, 200),
    # 上架全流程把两组常量上下并列（22 项 + 4 项 = 13 行，另加两个分组标题
    # 与一行说明）。高度取「第一组刚好占满、第二组一行都不露」的中值：
    # 实测 ① 组边框底距画布顶 475px、② 组边框顶 481px，画布落在 475~481 之间
    # 才同时满足两条；560 给出 478px（两侧各 3px 容差）。内容总高 592px，
    # 余下的 ② 组（4 项）靠内部竖向滚动查看。
    "上架全流程": (900, 560),
    # 「一键生成」把三组常量上下并列（22 + 4 + 3 = 15 行，另加三个分组标题与一行
    # 说明）。高度与「上架全流程」一致取 560：三组的前两组几何与链页完全相同
    # （① 组 bottom 475、② 组 top 481），560 下画布 478px 正好只露出第一组，
    # ② ③ 两组靠内部竖向滚动查看（C34：与上架全流程弹窗同策略，用户确认）。
    "一键生成": (900, 560),
}
# 浮窗（处理记录、常量列）打开时相对主窗口居中；贴到屏幕边缘时至少留这么多。
FLOAT_WINDOW_MIN_TOP = 8
LOG_WINDOW_HEIGHT = 440
MAINLINE_CONSTANT_FIELDS = {
    "SpecProductType": ("E", "Spec Product Type"),
    "ProductIdType": ("F", "Product ID Type"),
    "BrandName": ("I", "Brand Name"),
    "CountryOfOrigin": ("L", "Country of Origin - Substantial Transformation"),
    "Condition": ("M", "Condition"),
    "FulfillmentCenterId": ("N", "Fulfillment Center ID"),
    "InventoryQuantity": ("O", "Inventory Quantity"),
    "CountPerPack": ("X", "Count Per Pack"),
    "MultipackQuantity": ("Y", "Multipack Quantity"),
    "Prop65WarningRequired": ("Z", "Is Prop 65 Warning Required"),
    "HasWrittenWarranty": ("AB", "Has Written Warranty"),
    "Unit": ("AC", "Unit"),
    "Measure": ("AD", "Measure"),
    "AdditionalFeatures": ("AE", "Additional Features (+)"),
    "Prop65WarningText": ("AV", "California Prop 65 Warning Text"),
    "WarrantyText": ("BS", "Warranty Text"),
    "VariantAttributeName1": ("BV", "Variant Attribute Names (+)"),
    "VariantAttributeName2": ("BW", "Variant Attribute Names 1(+)"),
    "SwatchVariantAttribute": ("BY", "Swatch Variant Attribute"),
    "FulfillmentLagTime": ("CG", "Fulfillment Lag Time"),
    "ShipsInOriginalPackaging": ("CH", "Ships in Original Packaging"),
    "MustShipAlone": ("CI", "Must ship alone?"),
}
REQ04_UNIT_FIELDS = {
    "AssembledProductDepthUnit": ("AO", "组装后深度单位"),
    "AssembledProductHeightUnit": ("AQ", "组装后高度单位"),
    "AssembledProductWeightUnit": ("AS", "组装后重量单位"),
    "AssembledProductWidthUnit": ("AU", "组装后宽度单位"),
}
# 物流数据的三项常量。三处面板（合并页行内、常量列窗口、一键生成行内）共用这一份，
# 标签文案只在这里改。
REQ05_FIELDS = (
    ("shipping_template_id", "Shipping Template ID"),
    ("fulfillment_center_id", "Fulfillment Center ID"),
    ("action_type", "Action Type"),
)
MAINLINE_CONSTANT_HELP = {
    "SpecProductType": "商品类型",
    "ProductIdType": "商品 ID 类型",
    "BrandName": "品牌名称",
    "CountryOfOrigin": "原产国（实质性转型）",
    "Condition": "商品状况",
    "FulfillmentCenterId": "履约中心 ID",
    "InventoryQuantity": "库存数量",
    "CountPerPack": "每包数量",
    "MultipackQuantity": "组合包装数量",
    "Prop65WarningRequired": "是否需要 Prop 65 警告",
    "HasWrittenWarranty": "是否有书面保修",
    "Unit": "净含量单位",
    "Measure": "净含量数值",
    "AdditionalFeatures": "附加特性",
    "Prop65WarningText": "加州 Prop 65 警告文本",
    "WarrantyText": "保修文本",
    "VariantAttributeName1": "变体属性名称 1",
    "VariantAttributeName2": "变体属性名称 2",
    "SwatchVariantAttribute": "色板变体属性",
    "FulfillmentLagTime": "履约延迟时间",
    "ShipsInOriginalPackaging": "是否使用原包装发货",
    "MustShipAlone": "是否必须单独发货",
}


class CompletionDialog(tk.Toplevel):
    def __init__(self, parent, message, *, title="处理完成", icon=None):
        super().__init__(parent)
        self.withdraw()
        self.title(title)
        self.transient(parent)
        self.resizable(False, False)
        self.parent = parent
        self._pending = None
        body = ttk.Frame(self, padding=24)
        body.pack(fill="both", expand=True)
        if icon:
            ttk.Label(body, text=icon, font=("Segoe UI", 24)).pack(pady=(0, 8))
        ttk.Label(body, text=message, wraplength=320).pack(pady=(0, 22))
        self.confirm = ttk.Button(body, text="确定", command=self.destroy)
        self.confirm.pack(anchor="e")
        self.bind("<Return>", lambda event: self.destroy())
        self.bind("<Escape>", lambda event: self.destroy())
        # 主窗口有订阅机制就用它（与浮窗共存，拆除时不会误删别人的回调）；
        # 其它窗口退回直接 bind。
        add_listener = getattr(parent, "add_configure_listener", None)
        if add_listener is not None:
            add_listener(self._schedule_center)
            self._parent_binding = None
        else:
            self._parent_binding = parent.bind("<Configure>", self._schedule_center, add="+")
        self.bind("<Configure>", self._schedule_center)
        self.update_idletasks()
        self._center()
        self.deiconify()
        self.confirm.focus_set()

    def _schedule_center(self, event):
        if event.widget in (self.parent, self) and self._pending is None:
            self._pending = self.after_idle(self._center)

    def _center(self):
        self._pending = None
        if sys.platform == "win32":
            # Tk sizes describe client areas; Windows rectangles include the
            # title bar and borders, which must participate in centering.
            user32 = ctypes.WinDLL("user32", use_last_error=True)
            user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
            user32.GetAncestor.restype = wintypes.HWND
            user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
            user32.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND, ctypes.c_int,
                                          ctypes.c_int, ctypes.c_int, ctypes.c_int, wintypes.UINT]
            owner = user32.GetAncestor(self.parent.winfo_id(), 2)
            dialog = user32.GetAncestor(self.winfo_id(), 2)
            parent_rect, dialog_rect = wintypes.RECT(), wintypes.RECT()
            if user32.GetWindowRect(owner, ctypes.byref(parent_rect)) and user32.GetWindowRect(dialog, ctypes.byref(dialog_rect)):
                x = (parent_rect.left + parent_rect.right - dialog_rect.right + dialog_rect.left) // 2
                y = (parent_rect.top + parent_rect.bottom - dialog_rect.bottom + dialog_rect.top) // 2
                if (dialog_rect.left, dialog_rect.top) != (x, y):
                    user32.SetWindowPos(dialog, None, x, y, 0, 0, 0x0015)
                return
        x = self.parent.winfo_rootx() + (self.parent.winfo_width() - self.winfo_width()) // 2
        y = self.parent.winfo_rooty() + (self.parent.winfo_height() - self.winfo_height()) // 2
        if (self.winfo_x(), self.winfo_y()) != (x, y):
            self.geometry(f"+{x}+{y}")

    def destroy(self):
        if self._pending is not None:
            self.after_cancel(self._pending)
            self._pending = None
        if self._parent_binding is not None:
            self.parent.unbind("<Configure>", self._parent_binding)
        else:
            remove_listener = getattr(self.parent, "remove_configure_listener", None)
            if remove_listener is not None:
                remove_listener(self._schedule_center)
        super().destroy()


class MessageDialog(CompletionDialog):
    """Modal warning/error that remains centred on its owning app window."""

    @classmethod
    def _show(cls, title, message, *, parent, icon):
        previous_focus = parent.focus_get()
        previous_grab = parent.grab_current()
        dialog = cls(parent, message, title=title, icon=icon)
        dialog.wait_visibility()
        dialog.grab_set()
        parent.wait_window(dialog)
        if parent.winfo_exists():
            if previous_grab is not None and previous_grab.winfo_exists():
                previous_grab.grab_set()
            if previous_focus is not None and previous_focus.winfo_exists():
                previous_focus.focus_set()
        return "ok"

    @classmethod
    def showwarning(cls, title, message, *, parent):
        return cls._show(title, message, parent=parent, icon="⚠")

    @classmethod
    def showerror(cls, title, message, *, parent):
        return cls._show(title, message, parent=parent, icon="✖")


class OutputModeDialog(tk.Toplevel):
    def __init__(self, parent, output_name, profile_label=None):
        super().__init__(parent)
        self.withdraw()
        self.title("输出文件已存在")
        self.transient(parent)
        self.resizable(False, False)
        self.result = None
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.bind("<Escape>", lambda _event: self.destroy())

        body = ttk.Frame(self, padding=24)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text=f"{output_name} 已存在。请选择处理方式：", wraplength=440).pack(anchor="w")
        ttk.Label(body, text="替换文件：以文件 B 重新生成输出。", style="Hint.TLabel").pack(anchor="w", pady=(12, 2))
        append_hint = "继续写入：保留现有内容，紧接已有数据末行追加。"
        if profile_label == "上传价格数据":
            append_hint += " 会再次追加本次匹配数据，不会自动去重；若要得到单批结果请选择替换文件。"
        ttk.Label(body, text=append_hint, style="Hint.TLabel", wraplength=440).pack(anchor="w")

        actions = ttk.Frame(body)
        actions.pack(fill="x", pady=(22, 0))
        ttk.Button(actions, text="取消", command=self.destroy).pack(side="right")
        ttk.Button(actions, text="继续写入", command=lambda: self._select("AppendExisting")).pack(side="right", padx=8)
        replace = ttk.Button(actions, text="替换文件", command=lambda: self._select("Replace"))
        replace.pack(side="right")

        self.update_idletasks()
        x = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{max(0, x)}+{max(0, y)}")
        self.deiconify()
        self.grab_set()
        replace.focus_set()

    def _select(self, result):
        self.result = result
        self.destroy()

    @classmethod
    def ask(cls, parent, output_name, profile_label=None):
        dialog = cls(parent, output_name, profile_label)
        parent.wait_window(dialog)
        return dialog.result


class ParallelOutputModeDialog(tk.Toplevel):
    """并行任务中已存在的输出一次性询问，避免连续弹两个模态框。

    每个文件独立选择「替换 / 继续写入」；取消返回 None，不启动任何任务。
    """

    def __init__(self, parent, entries):
        super().__init__(parent)
        self.withdraw()
        self.title("输出文件已存在")
        self.transient(parent)
        self.resizable(False, False)
        self.result = None
        self._choices = {}
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.bind("<Escape>", lambda _event: self.destroy())

        body = ttk.Frame(self, padding=24)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="以下输出文件已存在，请分别选择处理方式：", style="Section.TLabel").pack(anchor="w")

        grid = ttk.Frame(body)
        grid.pack(fill="x", pady=(14, 0))
        grid.columnconfigure(1, weight=1)
        ttk.Label(grid, text="方案", style="Hint.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(grid, text="文件", style="Hint.TLabel").grid(row=0, column=1, sticky="w", padx=(14, 0))
        ttk.Label(grid, text="处理方式", style="Hint.TLabel").grid(row=0, column=2, sticky="w", padx=(14, 0))
        for index, (label, name) in enumerate(entries, start=1):
            choice = tk.StringVar(value="Replace")
            self._choices[label] = choice
            ttk.Label(grid, text=label).grid(row=index, column=0, sticky="w", pady=5)
            ttk.Label(grid, text=name, style="Hint.TLabel").grid(row=index, column=1, sticky="w", padx=(14, 0))
            cell = ttk.Frame(grid)
            cell.grid(row=index, column=2, sticky="w", padx=(14, 0))
            ttk.Radiobutton(cell, text="替换", value="Replace", variable=choice).pack(side="left")
            ttk.Radiobutton(cell, text="继续写入", value="AppendExisting",
                            variable=choice).pack(side="left", padx=(10, 0))

        ttk.Label(
            body,
            text="替换：以文件 B 重新生成。继续写入：保留现有内容，紧接已有数据末行追加。",
            style="Hint.TLabel", wraplength=480,
        ).pack(anchor="w", pady=(14, 0))

        actions = ttk.Frame(body)
        actions.pack(fill="x", pady=(20, 0))
        ttk.Button(actions, text="取消", command=self.destroy).pack(side="right")
        ttk.Button(actions, text="开始填充", command=self._confirm).pack(side="right", padx=8)

        self.update_idletasks()
        x = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{max(0, x)}+{max(0, y)}")
        self.deiconify()
        self.grab_set()

    def _confirm(self):
        self.result = {label: variable.get() for label, variable in self._choices.items()}
        self.destroy()

    @classmethod
    def ask(cls, parent, entries):
        dialog = cls(parent, entries)
        parent.wait_window(dialog)
        return dialog.result


class FloatWindow(tk.Toplevel):
    """可收起的工具窗口：关闭只隐藏窗口，内容与位置在本次会话内保留。

    处理记录与常量列各有一个窗口，打开时都**相对主窗口居中**，同一时刻只显示
    一个。用 withdraw 而不是 destroy，是因为 Tk 的控件不能换父容器：日志 Text 和
    常量输入框在启动时就建在窗口里，销毁后无法重建回原来那份变量绑定。
    """

    def __init__(self, master, title, size=(720, 340), match_master_width=False):
        super().__init__(master)
        self.withdraw()
        self._size = size
        # 处理记录要跟主窗口同宽，常量列按各方案的内容宽度走。
        self._match_master_width = match_master_width
        self.title(title)
        self.geometry(f"{size[0]}x{size[1]}")
        self.minsize(420, 150)
        self.transient(master)
        self.protocol("WM_DELETE_WINDOW", self.hide)
        self.bind("<Escape>", lambda _event: self.hide())
        self.body = ttk.Frame(self, padding=(14, 12))
        self.body.pack(fill="both", expand=True)
        self._follow_job = None
        # 主窗口移动/缩放时跟着重新居中（C22）：弹窗是 transient 子窗口，但 Tk 不会
        # 让子窗口跟着 owner 走，必须自己算。
        self._bind_master_follow()
        # deiconify 之后 state() 要等窗口管理器处理 map 才变 normal，
        # 这里用显式标记，保证「点一下就知道开没开」。
        self._visible = False

    def is_open(self):
        try:
            return self._visible and bool(self.winfo_exists())
        except tk.TclError:
            return False

    def set_title(self, text):
        self.title(text)

    def set_size(self, width, height):
        """按当前方案的内容量调整窗口；已打开时保持中心点不动。

        居中关系靠「中心点不变」维系：从 900×676 切到 780×168 时，若像以前
        那样钉住左上角，窗口会整体偏到左上方。
        """
        if (width, height) == self._size:
            return
        self._size = (width, height)
        if not self.is_open():
            self.geometry(f"{width}x{height}")
            return
        try:
            # 中心点用 winfo_x/y（外框坐标），与 geometry 的 +x+y 同一套度量。
            center_x = self.winfo_x() + self.winfo_width() // 2
            center_y = self.winfo_y() + self.winfo_height() // 2
        except tk.TclError:
            self.geometry(f"{width}x{height}")
            return
        master = self._master_geometry_now()
        target_width = width if master is None else min(width, master[2])
        x, y = self._clamp_to_screen(
            center_x - target_width // 2, center_y - height // 2, target_width, height
        )
        self.geometry(f"{target_width}x{height}+{x}+{y}")

    def show(self):
        self._sync_position()
        self.deiconify()
        self._visible = True
        self.lift()
        try:
            self.focus_force()
        except tk.TclError:
            pass

    def hide(self):
        if not self._visible:
            return
        self._visible = False
        self._cancel_follow()
        try:
            self.withdraw()
        except tk.TclError:
            pass

    def toggle(self):
        if self.is_open():
            self.hide()
        else:
            self.show()
        return self.is_open()

    def destroy(self):
        self._cancel_follow()
        master = self.master
        remove_listener = getattr(master, "remove_configure_listener", None)
        if remove_listener is not None:
            remove_listener(self._on_master_configure)
        super().destroy()

    def _bind_master_follow(self):
        """主窗口移动或缩放时让浮窗跟着重新居中。

        走主窗口的订阅机制而不是自己 bind：Python 3.8 的 `unbind(seq, funcid)`
        会把该序列的全部回调一起清掉（模态对话框关闭时就踩过），共用一条绑定
        才不会互相误删。
        """
        master = self.master
        add_listener = getattr(master, "add_configure_listener", None)
        if add_listener is not None:
            add_listener(self._on_master_configure)

    def _on_master_configure(self, event):
        # 子控件的 Configure 也走主窗口的 bindtag，不过滤会被页面里的控件反复触发。
        if event.widget is not self.master or not self._visible:
            return
        if self._follow_job is not None:
            return
        try:
            self._follow_job = self.after_idle(self._follow_master)
        except tk.TclError:
            self._follow_job = None

    def _follow_master(self):
        self._follow_job = None
        if not self._visible:
            return
        geometry = self._master_geometry_now()
        if geometry is None:
            return
        self._place_centered(geometry)

    def _cancel_follow(self):
        if self._follow_job is None:
            return
        try:
            self.after_cancel(self._follow_job)
        except tk.TclError:
            pass
        self._follow_job = None

    def _sync_position(self):
        """打开前把窗口放到主窗口正中：每次都重算，不保留上次拖到的位置（C22）。"""
        geometry = self._master_geometry_now()
        if geometry is None:
            return
        self._place_centered(geometry)

    def _master_geometry_now(self):
        """主窗口的外框几何 (x, y, w, h)。

        用 ``winfo_x/y`` 而不是 ``winfo_rootx/rooty``：前者与 ``geometry`` 同为
        外框坐标（含标题栏与边框），后者是客户区左上，两者差 8px 边框 + 31px
        标题栏，混用会让居中偏出半个边框。
        """
        master = self.master
        if master is None:
            return None
        try:
            geometry = (
                master.winfo_x(),
                master.winfo_y(),
                master.winfo_width(),
                master.winfo_height(),
            )
        except tk.TclError:
            return None
        if geometry[2] <= 1 or geometry[3] <= 1:
            return None
        return geometry

    def _place_centered(self, geometry):
        """把窗口摆到主窗口正中：两个外框的中心点重合。

        主窗口与浮窗共用同一套窗口装饰（标题栏等高），外框中心重合即客户区
        中心也重合，视觉上是正中的。宽度不超过主窗口：主窗口缩到最小 720 宽
        时，居中不能靠溢出主窗口来实现。
        """
        master_x, master_y, master_w, master_h = geometry
        width = master_w if self._match_master_width else self._size[0]
        width = min(width, master_w)
        height = self._size[1]
        x = master_x + (master_w - width) // 2
        y = master_y + (master_h - height) // 2
        x, y = self._clamp_to_screen(x, y, width, height)
        # 不把夹紧后的宽度写回 _size：那是本方案的内容宽度，主窗口放大后还要用回它。
        try:
            if self.winfo_ismapped() and (
                self.winfo_x(), self.winfo_y(), self.winfo_width(), self.winfo_height()
            ) == (x, y, width, height):
                return
        except tk.TclError:
            pass
        self.geometry(f"{width}x{height}+{x}+{y}")

    def _clamp_to_screen(self, x, y, width, height):
        """把越界的坐标拉回屏幕内：主窗口贴边、屏幕比弹窗还矮时的兜底。"""
        try:
            screen_w = self.winfo_screenwidth()
            screen_h = self.winfo_screenheight()
        except tk.TclError:
            return x, y
        x = max(8, min(x, screen_w - width - 8))
        y = max(FLOAT_WINDOW_MIN_TOP, min(y, screen_h - height - 8))
        return x, y


class ShelfAssistant(tk.Tk):
    def __init__(self, settings_path=None):
        super().__init__()
        # Keep the taskbar window hidden until its icon and controls are ready.
        self.withdraw()
        self.title("沃尔玛上架助手")
        if APP_ICON.is_file():
            try:
                self.iconbitmap(bitmap=str(APP_ICON), default=str(APP_ICON))
            except tk.TclError:
                pass
        self.geometry("900x760")
        self.minsize(720, 620)
        self.configure(bg=PALETTE["canvas"])
        # 主窗口几何变化的订阅者（浮窗跟随居中、模态对话框居中）。只在这里 bind
        # 一次，靠 add/remove 增删回调；不要各自 bind + unbind —— Python 3.8 的
        # `unbind(seq, funcid)` 会清空该序列的全部回调，把别人的监听一起带走。
        self._configure_listeners = []
        self.bind("<Configure>", self._dispatch_configure, add="+")
        # 下拉初值 = 方案顺序第一项（C28）；_load_paths 不再改它。
        self.profile_var = tk.StringVar(value=PROFILE_ORDER[0])
        self._profile_path_vars = {
            label: {key: tk.StringVar() for key in PATH_KEYS}
            for label in PROFILE_LABELS
        }
        self._profile_row_mode_vars = {
            label: tk.StringVar(value="Visible")
            for label in PROFILE_LABELS
        }
        self._profile_req05_vars = {
            label: {key: tk.StringVar() for key in ("shipping_template_id", "fulfillment_center_id", "action_type")}
            for label in PROFILE_LABELS
        }
        # 合并方案的界面状态；它不拥有独立路径或常量。
        self._combo_entries = {}
        self._combo_controls = []
        self._combo_constants_expanded = False
        self._combo_req05_toggle_var = tk.StringVar(value="")
        # 「上架全流程」的界面状态：复用三个子方案的路径/范围变量，只额外拥有
        # 「输出文件」与「文件 C（EAN编码）」两个字段。
        self._chain_entries = {}
        self._chain_controls = []
        self.chain_final_output_var = tk.StringVar(value="")
        self.chain_ean_var = tk.StringVar(value="")
        # 「一键生成」的界面状态：三块任务各用既有方案那一份变量，这里只保存控件引用。
        # 物流常量不在页面上就地展开——它已经包含在左下角「常量列」浮窗的
        # 「一键生成 常量列」面板里（22 + 4 + 3），页面上再放一份是重复的。
        self._triple_entries = {}
        self._triple_controls = []
        self._jobs = {}
        self._mainline_constant_vars = {
            key: tk.StringVar() for key in MAINLINE_CONSTANT_FIELDS
        }
        self._req04_unit_vars = {
            key: tk.StringVar() for key in REQ04_UNIT_FIELDS
        }
        self.mainline_constants_count_var = tk.StringVar(value="已填 0/22")
        self.req04_constants_count_var = tk.StringVar(value="已填 0/4")
        self.req05_constants_count_var = tk.StringVar(value="已填 0/3")
        # 链页的常量列是「商品基础数据 + 上传价格数据」两组，计数要把两组分开写，
        # 否则只看到一个 26 项的总数，看不出哪一组还没填。
        self.chain_constants_count_var = tk.StringVar(
            value="商品基础数据 已填 0/22 · 上传价格数据 已填 0/4"
        )
        # 「一键生成」的常量面板是 22 + 4 + 3 = 29 项，三段各报各的计数。
        self.triple_constants_count_var = tk.StringVar(
            value="商品基础数据 已填 0/22 · 上传价格数据 已填 0/4 · 物流数据 已填 0/3"
        )
        self._profile_output_labels = {
            label: tk.StringVar(value="输出文件")
            for label in PROFILE_LABELS
        }
        # 合并方案共享两个子方案的同名变量：在合并页改路径等同于在对应单方案页改，
        # 因此不需要新增配置键，也不会出现两份互相打架的路径。
        self._profile_path_vars[COMBO_LABEL] = self._profile_path_vars["自定义SKU"]
        self._profile_row_mode_vars[COMBO_LABEL] = self._profile_row_mode_vars["自定义SKU"]
        self._profile_req05_vars[COMBO_LABEL] = self._profile_req05_vars["物流数据"]
        self._profile_output_labels[COMBO_LABEL] = self._profile_output_labels["自定义SKU"]
        # 「上架全流程」同样复用三个子方案的变量：A/B 绑定「商品基础数据」，
        # 中间产物绑定「获取价格数据」的输出，最终输出副本在运行时动态生成。
        self._profile_path_vars[CHAIN_LABEL] = self._profile_path_vars["商品基础数据"]
        self._profile_row_mode_vars[CHAIN_LABEL] = self._profile_row_mode_vars["商品基础数据"]
        self._profile_req05_vars[CHAIN_LABEL] = self._profile_req05_vars["物流数据"]
        self._profile_output_labels[CHAIN_LABEL] = self._profile_output_labels["商品基础数据"]
        # 「一键生成」= ① 上架全流程 + ② 自定义SKU + ③ 物流数据（C32 顺序）。
        # A 以「商品基础数据」的 source 为准（① 与它共用），② ③ 的 A 在编辑/开跑
        # 时被同步过去；_path_vars 因此复用「商品基础数据」那一份（A、D、范围）。
        # 输出文案用独立变量：① 的输出是链页那一行，不能借道改「商品基础数据」的标签。
        self._profile_path_vars[TRIPLE_LABEL] = self._profile_path_vars["商品基础数据"]
        self._profile_row_mode_vars[TRIPLE_LABEL] = self._profile_row_mode_vars["商品基础数据"]
        self._profile_req05_vars[TRIPLE_LABEL] = self._profile_req05_vars["物流数据"]
        self._profile_output_labels[TRIPLE_LABEL] = tk.StringVar(value="输出文件")
        # 启动固定停在方案顺序的第一页（C28）。配置里的 last_profile 只写不读：
        # 用户要的是「每次打开都在同一个起点」，而不是接着上次的页面。
        self._active_profile_label = PROFILE_ORDER[0]
        self._profile_change_guard = False
        self._activate_profile_vars(self._active_profile_label)
        self.status_var = tk.StringVar(value="请选择文件 A 和文件 B")
        self.running = False
        self._closing = False
        # 在途的子进程句柄（映射/EAN 的 powershell.exe）。destroy() 会遍历终止，
        # 避免用户中途关窗后留下孤儿 PowerShell/Excel 进程。三处 worker 线程都会
        # 并发写，所以配一把锁。
        self._active_subprocesses = []
        self._subprocess_lock = threading.Lock()
        # 本批任务的开始时间；非 None 表示有一批 Excel 自动化跑过、结束后需要
        # 清扫残留进程（C44）。整批结算与关窗各清一次，清理完立即置 None。
        self._batch_started_at = None
        # 本批真正拉起过几个 PowerShell（含 Excel）。校验失败、测试里线程被 patch
        # 掉时计数为 0，清扫直接跳过，不去碰现场。
        self._excel_runs_started = 0
        self.completion_dialog = None
        self._field_tip = None
        self.last_output = None
        self._profile_last_outputs = {label: None for label in PROFILE_LABELS}
        self._profile_last_outputs[COMBO_LABEL] = None
        self._profile_last_outputs[CHAIN_LABEL] = None
        self._profile_last_outputs[TRIPLE_LABEL] = None
        self.summary_var = tk.StringVar(
            value="尚无处理结果　·　处理记录与常量列点上方按钮查看"
        )
        self.settings_path = Path(settings_path) if settings_path is not None else SETTINGS_PATH
        self._paths_dirty = False
        # 装载配置/切换路径记忆期间置 True：那段时间写入的变量是"批量还原"，
        # 不能触发「一键生成」的共用 A 同步，否则会把另外两个方案的 A 改掉。
        self._applying_paths = False
        # 输出框默认由「文件 A 目录 + 文件 B 文件名」派生。
        # C42（2026-12-11 用户裁决）：换文件 A 或切换店铺时**一律跟随**，覆盖
        # 用户临时指定的输出名；换文件 B（模板改名）时只有当前值仍是派生值才
        # 跟着改名，避免只是换个模板就把手选的输出位置冲掉。
        # `_last_default_output` 记上一次派生的值，用来识别「当前值是否仍是派生值」；
        # `_normalizing_paths` 在开跑前清理路径引号/空白期间置位，那不算 A/B 变化。
        self._last_default_output = {label: "" for label in PROFILE_LABELS}
        self._last_chain_default = ""
        self._normalizing_paths = False
        # 合并页 / 一键生成页把「共用 A」覆盖到另外两个方案时置 True。那是程序性
        # 写入，不是用户换 A：若照常触发 `_source_changed` 的强制跟随，进页或开跑
        # 就会把用户为 ①② 手选的输出名冲回派生值（C42 回归）。
        self._syncing_shared_source = False
        self._path_memories = {}
        self._active_path_memory = "默认路径"
        self._memory_customized = False
        self._load_paths()
        if not self._path_memories:
            self._path_memories = {self._active_path_memory: self._snapshot_memory()}
        self.memory_var = tk.StringVar(value=self._active_path_memory)
        self._update_mainline_constants_count()
        self._update_req04_constants_count()
        self._update_req05_constants_count()
        self._activate_profile_vars(self.profile_var.get())
        # 只遍历五个真实方案：合并方案的变量是「自定义SKU」「物流数据」的同一对象，
        # 在这里再注册一次会得到重复回调。
        for label in PROFILE_LABELS:
            for variable in self._profile_path_vars[label].values():
                variable.trace_add("write", lambda *_args, profile_label=label: self._mark_paths_dirty(profile_label))
            self._profile_row_mode_vars[label].trace_add(
                "write", lambda *_args, profile_label=label: self._mark_paths_dirty(profile_label)
            )
            for variable in self._profile_req05_vars[label].values():
                variable.trace_add("write", lambda *_args, profile_label=label: self._req05_constants_changed(profile_label))
            # 换文件 B（键入 / 浏览 / 拖放都会写这一格）：自动生成的输出名要跟随新模板，
            # 否则换模板后输出仍是旧名字，与 B 的扩展名对不上会被开跑前校验拦住（C37 追加）。
            self._profile_path_vars[label]["target"].trace_add(
                "write", lambda *_args, profile_label=label: self._target_changed(profile_label)
            )
            # 换文件 A：输出目录跟随 A 所在文件夹（只换目录、不换模板时同样要跟）。
            self._profile_path_vars[label]["source"].trace_add(
                "write", lambda *_args, profile_label=label: self._source_changed(profile_label)
            )
        for variable in self._mainline_constant_vars.values():
            variable.trace_add("write", lambda *_args: self._mainline_constants_changed())
        for variable in self._req04_unit_vars.values():
            variable.trace_add("write", lambda *_args: self._req04_constants_changed())
        self._profile_path_vars["自定义SKU"]["source"].trace_add(
            "write", lambda *_args: self._combo_source_changed()
        )
        # 文件 C 属于链页私有状态（不挂在任何单方案下），改动同样计入待保存。
        self.chain_ean_var.trace_add(
            "write", lambda *_args: self._mark_paths_dirty(CHAIN_LABEL)
        )
        # 最终输出文件：默认值由「文件 D 变了就重算」得来，而 _mark_paths_dirty 的
        # 刷新发生在赋值之前，光靠它橙框会慢一拍；这里在赋值后补一次（C29）。
        self.chain_final_output_var.trace_add("write", self._on_chain_output_changed)
        # 「一键生成」只有一行 A：它绑定「商品基础数据」的 source。**不挂变量 trace**——
        # 变量 trace 会把「切换路径记忆」「程序性赋值」也当成用户改 A，静默改写另外
        # 两个方案的 A（路径记忆本来承诺五个方案各自独立）。改为只在用户真的动这一行
        # 时同步：键入 / 粘贴 / 失焦 / 浏览 / 拖放，以及开跑前。
        self._build_ui()
        self.bind("<Control-Return>", self._run_from_shortcut)
        self.profile_var.trace_add("write", self._on_profile_var_changed)
        self._refresh_ready_status()
        self.deiconify()
        focus_entry = self._profile_path_entries.get(self._active_profile_label, {}).get("source")
        if focus_entry is not None:
            focus_entry.focus_set()

    def _activate_profile_vars(self, label):
        if label not in self._profile_path_vars:
            label = "商品基础数据"
        self._active_profile_label = label
        if self.profile_var.get() != label:
            self.profile_var.set(label)
        self._path_vars = self._profile_path_vars[label]
        self.source_var = self._path_vars["source"]
        self.target_var = self._path_vars["target"]
        self.output_var = self._path_vars["output"]
        self.row_mode_var = self._profile_row_mode_vars[label]
        self.output_label_var = self._profile_output_labels[label]
        req05 = self._profile_req05_vars[label]
        self.shipping_template_var = req05["shipping_template_id"]
        self.fulfillment_center_var = req05["fulfillment_center_id"]
        self.action_type_var = req05["action_type"]
        self.mainline_constant_vars = self._mainline_constant_vars

    def _validated_path_value(self, key, value):
        if key in ("source", "target") and value:
            try:
                exists = Path(value.strip()).is_file()
            except (OSError, ValueError):
                exists = False
            if not exists:
                self._paths_dirty = True
                return ""
        return value

    def _load_paths(self):
        try:
            settings = json.loads(self.settings_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return
        if not isinstance(settings, dict):
            return

        self._load_path_memories(settings)
        profiles = settings.get("profiles")
        if isinstance(profiles, dict):
            for profile_key, label in PROFILE_KEYS.items():
                values = profiles.get(profile_key)
                if not isinstance(values, dict):
                    continue
                for key, variable in self._profile_path_vars[label].items():
                    value = values.get(key)
                    if isinstance(value, str):
                        if not self._path_memories:
                            variable.set(self._validated_path_value(key, value))
                row_mode = values.get("row_mode")
                if isinstance(row_mode, str) and row_mode in ROW_MODES:
                    self._profile_row_mode_vars[label].set(row_mode)
                req05_values = values.get("req05")
                if isinstance(req05_values, dict):
                    for key, variable in self._profile_req05_vars[label].items():
                        value = req05_values.get(key)
                        if isinstance(value, str):
                            variable.set(value)
                if profile_key == "Req04":
                    constant_values = values.get("req04_unit_constants")
                    if isinstance(constant_values, dict):
                        for key, variable in self._req04_unit_vars.items():
                            value = constant_values.get(key)
                            if isinstance(value, str):
                                variable.set(value)
                if profile_key == "Mainline":
                    constant_values = values.get("mainline_constants")
                    if isinstance(constant_values, dict):
                        for key, variable in self._mainline_constant_vars.items():
                            value = constant_values.get(key)
                            if isinstance(value, str):
                                variable.set(value)
            # C28 起不再恢复 last_profile：启动固定停在 PROFILE_ORDER 第一页。键仍照旧
            # 写入（老版本便携包降级时还能按上次页面打开），这里读到也不使用。
            if self._path_memories:
                self._apply_memory_paths(self._path_memories[self._active_path_memory])
            else:
                # v2 配置但还没有店铺记忆：文件 C 走顶层单套配置。
                self._apply_legacy_chain_ean(settings)
                # 保留已存的输出（A/B 没变就不动），只把空值补成派生值。
                self._remember_default_outputs()
                for label in PROFILE_LABELS:
                    self._set_default_output(label)
                self._update_chain_final_output()
            return

        if self._path_memories:
            self._apply_memory_paths(self._path_memories[self._active_path_memory])
            return

        legacy_target = settings.get("target")
        legacy_label = self._profile_label_for_target(legacy_target) if isinstance(legacy_target, str) else None
        legacy_label = legacy_label or "商品基础数据"
        for key, variable in self._profile_path_vars[legacy_label].items():
            value = settings.get(key)
            if isinstance(value, str):
                variable.set(self._validated_path_value(key, value))
        legacy_row_mode = settings.get("row_mode")
        if isinstance(legacy_row_mode, str) and legacy_row_mode in ROW_MODES:
            self._profile_row_mode_vars[legacy_label].set(legacy_row_mode)
        # 旧配置没有店铺记忆时，文件 C 停在顶层单套配置里。
        self._apply_legacy_chain_ean(settings)
        if any(key in settings for key in PATH_KEYS):
            # 旧版顶层配置只迁到它所属方案的变量里；页面仍停第一页（C28），
            # 但标记为脏，让下次保存把文件改写成 v2 结构。
            self._paths_dirty = True
        # 输出一律由 A/B 派生（C42），但已存的值若仍是派生值就保持一致；
        # 记下派生值，后续换模板才知道当前值是否仍属于派生值。
        self._remember_default_outputs()
        for label in PROFILE_LABELS:
            self._set_default_output(label)
        self._update_chain_final_output()

    def _apply_legacy_chain_ean(self, settings):
        """读取顶层 chain_ean；非字符串（旧配置或手改坏）一律忽略。"""
        value = settings.get("chain_ean")
        if isinstance(value, str):
            self.chain_ean_var.set(value)

    def _shares_active_paths(self, profile_label):
        """这一份路径变更是否影响当前页面的显示。

        合并页复用「自定义SKU」「物流数据」的变量对象，但当前方案是 COMBO_LABEL，
        直接比较字符串会漏掉这两个方案的写入——状态栏文案与缺省红框都靠它触发。
        """
        if profile_label is None:
            return True
        if profile_label == self._active_profile_label:
            return True
        if self._active_profile_label == COMBO_LABEL and profile_label in COMBO_MEMBERS:
            return True
        if self._active_profile_label == CHAIN_LABEL and profile_label in CHAIN_MEMBERS:
            return True
        if self._active_profile_label == TRIPLE_LABEL and profile_label in TRIPLE_MEMBERS:
            return True
        return False

    def _on_chain_output_changed(self, *_args):
        """链页「输出文件」变动后重判缺项橙框与就绪状态。

        自动命名、浏览选择、拖放、手工清空都走这里。`_mark_paths_dirty` 的刷新
        发生在 `_update_chain_final_output()` 赋值之前，所以那一条不足以覆盖
        「文件 D 填好 → 输出被自动填上」这个顺序，两者都要在。
        """
        if self.running or not hasattr(self, "status_label") or self._applying_paths:
            return
        self._refresh_ready_status()

    def _mark_paths_dirty(self, profile_label=None):
        self._paths_dirty = True
        if self._shares_active_paths(profile_label) and hasattr(self, "status_label") and not self.running:
            self._refresh_ready_status()

    def _memory_constant_groups(self):
        return (
            ("Mainline", "mainline_constants", self._mainline_constant_vars),
            ("Req04", "req04_unit_constants", self._req04_unit_vars),
            ("Req05", "req05", self._profile_req05_vars["物流数据"]),
        )

    def _snapshot_memory(self, *, blank=False):
        # 记忆存「输入路径」（source/target）与**用户手填过的输出名**。
        # 自动生成的输出名不存：它是「模板名 + 文件 A 目录」当场算出来的，各店铺
        # 模板名不同，沿用旧店铺的自动名会把结果写进别的店铺文件。
        snapshot = {
            profile: {
                key: "" if blank else self._profile_path_vars[label][key].get()
                for key in MEMORY_KEYS
            }
            for label, profile in PROFILE_LABELS.items()
        }
        for _label, profile in PROFILE_LABELS.items():
            # 输出不存入记忆（C42）：它由「A 目录 + B 文件名」当场派生。跨店铺搬用
            # 旧输出只会把结果写进别的店铺文件里，这正是用户报的「输出不跟随」。
            snapshot[profile]["output"] = ""
        snapshot["chain_output"] = ""
        # 文件 C 是链页私有路径，不挂在任何单方案下；随同一套店铺记忆保存，
        # 因此每个店铺可以有自己的 EAN 池。
        snapshot["ean_path"] = "" if blank else self.chain_ean_var.get()
        for profile, group, variables in self._memory_constant_groups():
            snapshot[profile][group] = {
                key: "" if blank else variable.get() for key, variable in variables.items()
            }
        return snapshot

    def _load_path_memories(self, settings):
        memories = settings.get("path_memories")
        if not isinstance(memories, dict):
            return
        for name, profiles in memories.items():
            if not isinstance(name, str) or not name.strip() or not isinstance(profiles, dict):
                continue
            paths = {}
            for profile in PROFILE_KEYS:
                values = profiles.get(profile)
                values = values if isinstance(values, dict) else {}
                paths[profile] = {
                    key: values[key] if isinstance(values.get(key), str) else ""
                    for key in MEMORY_KEYS
                }
                # 用户手填的输出名（旧配置没有这个键，读成空串＝没有手填）。
                remembered_output = values.get("output")
                paths[profile]["output"] = (
                    remembered_output if isinstance(remembered_output, str) else ""
                )
            paths["chain_output"] = (
                profiles.get("chain_output")
                if isinstance(profiles.get("chain_output"), str) else ""
            )
            paths["ean_path"] = (
                profiles.get("ean_path") if isinstance(profiles.get("ean_path"), str) else ""
            )
            self._path_memories[name] = paths
            # Older memories only held paths. Seed each from the previously
            # shared constants once; an explicitly empty group stays empty.
            legacy_profiles = settings.get("profiles")
            legacy_profiles = legacy_profiles if isinstance(legacy_profiles, dict) else {}
            for profile, group, variables in self._memory_constant_groups():
                values = profiles.get(profile)
                values = values if isinstance(values, dict) else {}
                if group in values:
                    constants = values[group]
                else:
                    legacy = legacy_profiles.get(profile)
                    constants = legacy.get(group) if isinstance(legacy, dict) else None
                    self._paths_dirty = True
                constants = constants if isinstance(constants, dict) else {}
                paths[profile][group] = {
                    key: constants[key] if isinstance(constants.get(key), str) else ""
                    for key in variables
                }
        if self._path_memories:
            active = settings.get("active_path_memory")
            self._active_path_memory = active if isinstance(active, str) and active in self._path_memories else next(iter(self._path_memories))
            self._memory_customized = True

    def _apply_memory_paths(self, paths):
        self._applying_paths = True
        try:
            for profile, label in PROFILE_KEYS.items():
                for key in MEMORY_KEYS:
                    self._profile_path_vars[label][key].set(paths.get(profile, {}).get(key, ""))
            self.chain_ean_var.set(paths.get("ean_path", ""))
            for profile, group, variables in self._memory_constant_groups():
                constants = paths.get(profile, {}).get(group, {})
                for key, variable in variables.items():
                    variable.set(constants.get(key, ""))
        finally:
            self._applying_paths = False
        # 输出框不恢复记忆里的旧值（C42）：各店铺模板名不同，沿用旧输出会把结果
        # 写进别的店铺文件；一律按当前店铺的「A 目录 + B/D 文件名」重新派生。
        self._regenerate_default_outputs()

    def _regenerate_default_outputs(self):
        """清空所有输出框并按当前店铺的模板名 + 文件 A 目录重新生成默认输出。

        覆盖链页最终输出与五个单方案页的输出；链页复用「商品基础数据」的 source/target，
        单方案页各自读自己的 source/target。
        """
        self._set_chain_output_path("")
        for label in PROFILE_LABELS:
            self._set_output_path(label, "")
        # 链页最终输出：跟随文件 D（上架模板）名 + 文件 A 目录。
        self._update_chain_final_output()
        # 五个单方案页：各自跟随文件 B（模板）名 + 文件 A 目录。
        for label in PROFILE_LABELS:
            self._set_default_output(label)
        self._remember_default_outputs()

    def _refresh_memory_controls(self):
        self.memory_var.set(self._active_path_memory)
        self.memory_combo.configure(values=tuple(self._path_memories),
                                    state="disabled" if self.running else "readonly")
        self.memory_button.configure(state="disabled" if self.running else "normal")
        if len(self._path_memories) > 1:
            self.memory_selector.pack(side="left", fill="x", expand=True, before=self.memory_button)
        else:
            self.memory_selector.pack_forget()

    def _commit_path_memories(self, memories, active):
        """Save atomically; a failed write must not switch or discard paths."""
        old_memories = self._path_memories
        old_active = self._active_path_memory
        old_customized = self._memory_customized
        old_paths = self._snapshot_memory()
        self._path_memories = memories
        self._active_path_memory = active
        self._memory_customized = True
        self._apply_memory_paths(memories[active])
        self._paths_dirty = True
        if not self._save_paths():
            self._path_memories = old_memories
            self._active_path_memory = old_active
            self._memory_customized = old_customized
            self._apply_memory_paths(old_paths)
            self._refresh_memory_controls()
            return False
        if old_paths != self._snapshot_memory():
            self._profile_last_outputs = {label: None for label in ALL_PROFILE_LABELS}
            self.last_output = None
            self.open_output_button.configure(state="disabled")
            for variable in self._profile_output_labels.values():
                variable.set("输出文件")
            self.summary_var.set("尚无处理结果　·　处理记录与常量列点上方按钮查看")
            self._clear_log()
            if self.completion_dialog is not None and self.completion_dialog.winfo_exists():
                self.completion_dialog.destroy()
        self._refresh_memory_controls()
        self._refresh_ready_status()
        return True

    def _current_path_memories(self):
        memories = copy.deepcopy(self._path_memories)
        memories[self._active_path_memory] = self._snapshot_memory()
        return memories

    def _switch_path_memory(self, name):
        if self.running or name not in self._path_memories:
            self._refresh_memory_controls()
            return False
        if name == self._active_path_memory:
            return True
        return self._commit_path_memories(self._current_path_memories(), name)

    def _valid_memory_name(self, name, *, ignore=None):
        """校验新名称；`ignore` 是正在重命名的那一条，不能算作「与自己重复」。

        Windows 文件名习惯大小写不敏感，重命名时用户常只改大小写（`ShopA` →
        `shopa`）。不排除自身的话，这条合法改名会被判成重复并弹「名称无效」。
        """
        name = name.strip()
        duplicate = any(
            name.casefold() == existing.casefold() and existing != ignore
            for existing in self._path_memories
        )
        if not name or duplicate:
            MessageDialog.showwarning("名称无效", "请输入不为空且不重复的路径记忆名称。", parent=self)
            return None
        return name

    def _add_path_memory(self, name, *, blank=False):
        if self.running:
            return False
        name = self._valid_memory_name(name)
        if name is None:
            return False
        memories = self._current_path_memories()
        memories[name] = self._snapshot_memory(blank=blank)
        return self._commit_path_memories(memories, name)

    def _rename_path_memory(self, name):
        if self.running:
            return False
        if name.strip() == self._active_path_memory:
            return True
        name = self._valid_memory_name(name, ignore=self._active_path_memory)
        if name is None:
            return False
        memories = {name if key == self._active_path_memory else key: paths
                    for key, paths in self._current_path_memories().items()}
        return self._commit_path_memories(memories, name)

    def _delete_path_memory(self):
        if self.running:
            return False
        memories = self._current_path_memories()
        del memories[self._active_path_memory]
        if not memories:
            memories = {"默认路径": self._snapshot_memory(blank=True)}
        return self._commit_path_memories(memories, next(iter(memories)))

    def _prompt_add_path_memory(self, blank=False):
        if self.running:
            return
        name = simpledialog.askstring("新增路径记忆", "为所有方案的这套路径和常量命名：", parent=self)
        if name is not None:
            self._add_path_memory(name, blank=blank)

    def _prompt_rename_path_memory(self):
        if self.running:
            return
        name = simpledialog.askstring("重命名路径记忆", "新的名称：", initialvalue=self._active_path_memory, parent=self)
        if name is not None:
            self._rename_path_memory(name)

    def _prompt_delete_path_memory(self):
        if self.running:
            return
        if messagebox.askyesno("删除路径记忆", f"删除“{self._active_path_memory}”？\n仅删除路径记忆，不删除实际文件。", parent=self):
            self._delete_path_memory()

    def _update_mainline_constants_count(self):
        filled = sum(bool(variable.get().strip()) for variable in self._mainline_constant_vars.values())
        self.mainline_constants_count_var.set(f"已填 {filled}/22")
        self._update_triple_constants_count()
        if hasattr(self, "mainline_constants_view_button"):
            attention = filled and not self._constants_view_active("商品基础数据")
            self.mainline_constants_view_button.configure(
                style="MainlineAttention.TButton" if attention else "TButton"
            )
        self._update_chain_constants_count()

    def _mainline_constants_changed(self):
        self._update_mainline_constants_count()
        self._mark_paths_dirty("商品基础数据")

    def _update_req05_constants_count(self):
        filled = sum(
            bool(variable.get().strip())
            for variable in self._profile_req05_vars["物流数据"].values()
        )
        self.req05_constants_count_var.set(f"已填 {filled}/3")
        self._update_triple_constants_count()
        if hasattr(self, "_combo_req05_toggle_var"):
            self._update_combo_constants_toggle()
        if hasattr(self, "mainline_constants_view_button") and self._active_profile_label == "物流数据":
            attention = filled and not self._constants_view_active("物流数据")
            self.mainline_constants_view_button.configure(
                style="MainlineAttention.TButton" if attention else "TButton"
            )

    def _req05_constants_changed(self, profile_label):
        if profile_label == "物流数据":
            self._update_req05_constants_count()
        self._mark_paths_dirty(profile_label)

    def _update_req04_constants_count(self):
        filled = sum(bool(variable.get().strip()) for variable in self._req04_unit_vars.values())
        self.req04_constants_count_var.set(f"已填 {filled}/4")
        self._update_triple_constants_count()
        if hasattr(self, "mainline_constants_view_button") and self._active_profile_label == "上传价格数据":
            attention = filled and not self._constants_view_active("上传价格数据")
            self.mainline_constants_view_button.configure(
                style="MainlineAttention.TButton" if attention else "TButton"
            )
        self._update_chain_constants_count()

    def _update_chain_constants_count(self):
        """链页常量列：两组各自计数，并负责该页按钮的「待填」高亮。

        两组值分别来自 _mainline_constant_vars 与 _req04_unit_vars（与单方案页
        同一份变量），所以两个单方案的计数更新都必须把它带上。
        """
        mainline_filled = sum(
            bool(variable.get().strip()) for variable in self._mainline_constant_vars.values()
        )
        req04_filled = sum(
            bool(variable.get().strip()) for variable in self._req04_unit_vars.values()
        )
        self.chain_constants_count_var.set(
            f"商品基础数据 已填 {mainline_filled}/22 · 上传价格数据 已填 {req04_filled}/4"
        )
        if hasattr(self, "mainline_constants_view_button") and self._active_profile_label == CHAIN_LABEL:
            attention = (mainline_filled or req04_filled) and not self._constants_view_active(CHAIN_LABEL)
            self.mainline_constants_view_button.configure(
                style="MainlineAttention.TButton" if attention else "TButton"
            )

    def _req04_constants_changed(self):
        self._update_req04_constants_count()
        self._mark_paths_dirty("上传价格数据")

    def _update_triple_constants_count(self):
        """「一键生成」常量列：三组各报各的，并负责该页按钮的「待填」高亮。

        三个数据源与单方案页是同一份变量，所以三处计数更新都要把它带上。
        """
        mainline_filled = sum(
            bool(variable.get().strip()) for variable in self._mainline_constant_vars.values()
        )
        req04_filled = sum(
            bool(variable.get().strip()) for variable in self._req04_unit_vars.values()
        )
        req05_filled = sum(
            bool(variable.get().strip())
            for variable in self._profile_req05_vars["物流数据"].values()
        )
        self.triple_constants_count_var.set(
            f"商品基础数据 已填 {mainline_filled}/22 · 上传价格数据 已填 {req04_filled}/4"
            f" · 物流数据 已填 {req05_filled}/3"
        )
        if hasattr(self, "mainline_constants_view_button") and self._active_profile_label == TRIPLE_LABEL:
            attention = (mainline_filled or req04_filled or req05_filled) and not self._constants_view_active(TRIPLE_LABEL)
            self.mainline_constants_view_button.configure(
                style="MainlineAttention.TButton" if attention else "TButton"
            )

    def add_configure_listener(self, callback):
        """订阅主窗口的几何变化（移动/缩放）。回调收到 Tk 的 Configure 事件。"""
        if callback not in self._configure_listeners:
            self._configure_listeners.append(callback)

    def remove_configure_listener(self, callback):
        try:
            self._configure_listeners.remove(callback)
        except ValueError:
            pass

    def _dispatch_configure(self, event):
        # 子控件的 Configure 也会走主窗口的 bindtag，只转发主窗口自身的。
        if event.widget is not self:
            return
        for callback in list(self._configure_listeners):
            try:
                callback(event)
            except tk.TclError:
                pass

    def _on_pages_configure(self, _event=None):
        self.page_canvas.configure(scrollregion=self.page_canvas.bbox("all"))
        self._fit_page_viewport()

    def _on_page_canvas_configure(self, event):
        self.page_canvas.itemconfigure(self._pages_window, width=event.width)

    def _current_page(self):
        pages = getattr(self, "_profile_pages", None)
        if not pages:
            return None
        return pages.get(self._active_profile_label)

    @staticmethod
    def _pack_pady(widget):
        """读 pack 的上下留白；pack_info 可能给 int、元组或 '10 10' 字符串。"""
        try:
            pady = widget.pack_info().get("pady", 0)
        except tk.TclError:
            return 0
        values = pady if isinstance(pady, (tuple, list)) else str(pady).split()
        total = 0
        for index, value in enumerate(values):
            try:
                amount = int(float(value))
            except (TypeError, ValueError):
                amount = 0
            total += amount * (2 if index == 0 and len(values) == 1 else 1)
        return total

    def _page_cavity(self):
        """页面区可用的竖直空间（像素）。

        用需求高度反推，而不是读实际高度：实际高度要等 pack 完成分配才准，
        布局没跑完时读到的是上一轮的旧值，会让高度重复放量、把尾部控件挤出
        视野。外框高度减去其余所有正在 pack 的控件需求高度与留白，剩下的
        就是页面区可以占的空间。日志区已移入弹窗，不再与页面区抢高度。
        """
        outer_now = self.outer.winfo_height()
        if outer_now <= 1:
            return None
        chrome = sum(
            child.winfo_reqheight() + self._pack_pady(child)
            for child in self.outer.pack_slaves()
            if child is not self.page_view
        )
        cavity = outer_now - 2 * SPACING["outer_y"] - chrome
        return cavity if cavity > PAGE_AREA_MIN_HEIGHT else None

    def _fit_page_viewport(self):
        """视口高度 = min(当前页内容高度, 可用高度)；内容超出才出现滚动条。

        六页叠在同一个 grid 单元里，self.pages 的需求高度取的是最高那页
        （合并页），所以要按当前页自己的需求高度算，否则单方案页会凭空
        多出一条滚动条。
        """
        if getattr(self, "_closing", False) or getattr(self, "_fitting_viewport", False):
            return
        if not hasattr(self, "page_canvas"):
            return
        try:
            if not self.page_view.winfo_manager():
                return
        except tk.TclError:
            # 窗口已销毁（测试用 tk.Tk.destroy 绕过了本类的 destroy）：
            # 别让排队的 after 回调在 stderr 留一条「invalid command name」。
            return
        self._fitting_viewport = True
        try:
            self.update_idletasks()
            current = int(float(self.page_canvas.cget("height") or 0))
            page = self._current_page()
            content = page.winfo_reqheight() if page is not None else self.pages.winfo_reqheight()
            self.page_canvas.configure(
                scrollregion=(0, 0, self.page_canvas.winfo_width() or 1, content)
            )
            cavity = self._page_cavity()
            if cavity is None:
                # 窗口太矮，推不出可用高度：不动视口高度，但滚动范围与滚动条必须
                # 跟当前页对齐，否则会留下「内容溢出却滚不动」的死状态。
                self._sync_page_scrollbar(content > current)
                return
            target = max(PAGE_AREA_MIN_HEIGHT, min(content, cavity))
            if abs(target - current) > 1:
                self.page_canvas.configure(height=target)
            self._sync_page_scrollbar(content > target)
        finally:
            self._fitting_viewport = False

    def _sync_page_scrollbar(self, needed):
        if needed:
            if not self.page_scrollbar.winfo_manager():
                self.page_scrollbar.grid(row=0, column=1, sticky="ns")
        elif self.page_scrollbar.winfo_manager():
            self.page_scrollbar.grid_remove()
            self.page_canvas.yview_moveto(0)

    def _sync_page_scroll_area(self):
        """滚轮前把滚动范围与滚动条对齐到当前页；返回当前页内容是否可滚。

        视口高度与 `scrollregion` 靠 `<Configure>` 事件维护，启动或切页时事件
        顺序偶尔会留下「内容 741px、`scrollregion` 还停在 186px、滚动条被移除」
        这个组合。此时若只按「滚动条是否显示」判断可滚性，滚轮会被直接放行，
        表现为文件区怎么滚都不动，而且不会自愈（没有新事件来纠正）。
        这里一律以当前页的请求高度为准，先把状态修好再决定能不能滚。
        """
        if getattr(self, "_closing", False):
            return False
        if not hasattr(self, "page_canvas") or not self.page_view.winfo_manager():
            return False
        page = self._current_page()
        if page is None:
            return False
        content = page.winfo_reqheight()
        view = self.page_canvas.winfo_height()
        if content <= view:
            return False
        try:
            parts = [int(float(value)) for value in str(self.page_canvas.cget("scrollregion")).split()]
        except (tk.TclError, ValueError):
            parts = []
        region_height = parts[3] - parts[1] if len(parts) == 4 else 0
        if region_height < content:
            self.page_canvas.configure(
                scrollregion=(0, 0, self.page_canvas.winfo_width() or 1, content)
            )
        if not self.page_scrollbar.winfo_manager():
            self._sync_page_scrollbar(True)
        return True

    def _scroll_page_view(self, event):
        if not self._sync_page_scroll_area():
            return None
        self.page_canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")
        return "break"

    def _bind_page_wheel(self, widget):
        # 只补空缺：合并页常量输入框已各自绑定透传/滚动处理，不能覆盖。
        if not widget.bind("<MouseWheel>"):
            widget.bind("<MouseWheel>", self._scroll_page_view)
        for child in widget.winfo_children():
            self._bind_page_wheel(child)

    def _is_descendant(self, widget, ancestor):
        """判断 widget 是否是 ancestor 的后代（含自身）。widget 可能已销毁。"""
        if widget is None or ancestor is None:
            return False
        node = widget
        while node is not None:
            if node is ancestor:
                return True
            try:
                node = node.master
            except tk.TclError:
                return False
        return False

    def _global_mousewheel(self, event):
        """全局滚轮兜底：Tk 在 Windows 上把滚轮事件发给焦点控件而非鼠标下的控件，
        当焦点落在滚动区外的控件（如刚点过的按钮、滚动条）时，鼠标停在框内滚轮
        也无效。这里用鼠标实际坐标命中，滚动它所属的那块画布，做到「框内任意
        位置滚轮即可滑动」，与右侧滑动列（滚动条）并存、互不干扰。

        只处理三类已知画布；日志 Text、下拉框等自带滚动的控件不在命中范围时
        直接放行，交回各自默认行为。
        """
        if not event.delta:
            return None
        # Tk 在 Windows 上把滚轮事件发给焦点控件（event.widget 是焦点控件，不是
        # 鼠标下的控件），所以必须先按鼠标实际屏幕坐标命中它悬停的控件，否则
        # 「焦点在滚动区外、鼠标在框内」这一目标场景会被 event.widget 误导而放行。
        target = None
        try:
            target = self.winfo_containing(event.x_root, event.y_root)
        except (tk.TclError, AttributeError):
            target = None
        # 坐标命中失败（例如合成事件、坐标越界）时，退回事件自身携带的控件。
        if target is None:
            target = getattr(event, "widget", None)

        step = -1 if event.delta > 0 else 1
        # 常量弹窗的三块画布：内容超高时滚动它们自己。
        for canvas in (
            getattr(self, "chain_constants_canvas", None),
            getattr(self, "triple_constants_canvas", None),
            getattr(self, "mainline_constants_canvas", None),
        ):
            if canvas is None:
                continue
            if self._is_descendant(target, canvas):
                # 没有可滚动空间时放行：别把事件吞掉，让容器里其它可滚动控件
                # （以及 Tk 的默认行为）还能收到它。
                if not self._canvas_scrollable(canvas):
                    return None
                canvas.yview_scroll(step, "units")
                return "break"
        # 主页面表单区：命中 pages 子树（或画布本身）滚 page_canvas。
        # 可滚性以内容高度为准（_sync_page_scroll_area 会顺手修好滚动条状态），
        # 不能只看滚动条是否显示——那正是「文件区滚不动」的来路。
        if self._is_descendant(target, self.page_canvas) or self._is_descendant(target, self.pages):
            if self._sync_page_scroll_area():
                self.page_canvas.yview_scroll(step, "units")
            return "break"
        # 其它区域（日志 Text、下拉框等）放行，不吞事件。
        return None

    def _canvas_scrollable(self, canvas):
        """画布是否真的有可滚动空间（scrollregion 高于视口）。"""
        try:
            region = canvas.cget("scrollregion")
            if not region:
                return False
            top, bottom = canvas.yview()
            return bottom < 1.0
        except tk.TclError:
            return False

    def _refresh_ready_status(self):
        ready = all(variable.get().strip() for variable in self._path_vars.values())
        combo = self._active_profile_label == COMBO_LABEL
        if combo:
            ready = ready and all(
                variable.get().strip()
                for variable in self._profile_path_vars["物流数据"].values()
            )
        chain = self._active_profile_label == CHAIN_LABEL
        if chain:
            # A/B 绑定「商品基础数据」的 source/target；self._path_vars 里的 output 是
            # 「商品基础数据」自己的输出框，不是链页这一行的，所以不能算进来（C29）。
            # 链页要求 A、B（价格模板）、C、D（上架模板）与最终输出全部就绪：
            # 输出为空时开跑校验本来就会拦，状态栏不该先说「就绪」。
            ready = (
                self._profile_path_vars["商品基础数据"]["source"].get().strip()
                and self._profile_path_vars["商品基础数据"]["target"].get().strip()
                and self.chain_ean_var.get().strip()
                and self._profile_path_vars["获取价格数据"]["target"].get().strip()
                and self.chain_final_output_var.get().strip()
            )
        triple = self._active_profile_label == TRIPLE_LABEL
        if triple:
            # 九个路径框全部要填：三个模板、三个输出、C 与 D，以及共用 A。
            ready = all(variable.get().strip() for variable in self._triple_path_variables().values())
        if ready:
            if combo:
                self.status_var.set("就绪（两个方案将同时执行）")
            elif triple:
                self.status_var.set("就绪（三个任务将同时执行）")
            elif chain:
                self.status_var.set("就绪（四个过程将顺序执行）")
            else:
                self.status_var.set("就绪")
        else:
            # 合并页顶部只有一行共用文件 A，不能再说「两个方案的文件 A」。
            if combo:
                self.status_var.set("请补全文件 A、两个方案的文件 B 和输出位置")
            elif chain:
                self.status_var.set("请补全文件 A、文件 B、文件 C、文件 D 和输出文件")
            elif triple:
                self.status_var.set("请补全文件 A、三个任务的模板与输出位置")
            else:
                self.status_var.set("请选择文件 A、文件 B 和输出位置")
        self.status_label.configure(style="Hint.TLabel")
        if hasattr(self, "_profile_path_entries"):
            entries = self._profile_path_entries.get(self._active_profile_label, {})
            for key, variable in self._path_vars.items():
                if key in entries:
                    entries[key].configure(style="TEntry" if variable.get().strip() else "Missing.TEntry")
        if combo:
            for (label, key), entry in self._combo_entries.items():
                value = self._profile_path_vars[label][key].get()
                entry.configure(style="TEntry" if value.strip() else "Missing.TEntry")
        if chain and hasattr(self, "_chain_entries"):
            # 链页的 C（EAN）、B（价格模板）与「输出文件」不挂在 _path_vars 上，
            # 橙框要单独标，否则它们空着也显示成普通输入框，和 A / D 的「缺项」
            # 提示不一致（C29：最后一个框曾长期漏标）。
            for key, variable in (
                ("ean", self.chain_ean_var),
                ("price_target", self._profile_path_vars["获取价格数据"]["target"]),
                ("final_output", self.chain_final_output_var),
            ):
                entry = self._chain_entries.get(key)
                if entry is not None:
                    entry.configure(
                        style="TEntry" if variable.get().strip() else "Missing.TEntry"
                    )
        if triple and hasattr(self, "_triple_entries"):
            # 九个框分别绑在三个方案上，只有 A 会走上面的通用循环；其余八个（含
            # 被复用的最终输出）在这里统一判定，保证同页橙框规则一致（C31）。
            for key, variable in self._triple_path_variables().items():
                entry = self._triple_entries.get(key)
                if entry is not None:
                    entry.configure(
                        style="TEntry" if variable.get().strip() else "Missing.TEntry"
                    )

    def _save_paths(self, *, silent=False):
        """写配置；silent=True 时（关窗路径）不弹模态框。

        关闭窗口时磁盘写入失败，用户已无法处理该错误；此时弹「路径保存失败」
        会阻塞 destroy() 直到用户点确定，等于关不掉窗口。静默返回 False 即可，
        路径变更本就只是「下次启动的便利」，不影响本次结果。
        """
        if not self._paths_dirty:
            return True
        temporary = None
        try:
            self.settings_path.parent.mkdir(parents=True, exist_ok=True)
            settings = {
                "version": 2,
                "last_profile": PROFILE_CODE_BY_LABEL[self._active_profile_label],
                # 链页的 EAN 路径不属任何单方案，单独存一份供无店铺记忆时读取。
                "chain_ean": self.chain_ean_var.get(),
                "profiles": {
                    profile_key: {
                        **{
                            key: variable.get()
                            for key, variable in self._profile_path_vars[label].items()
                        },
                        "row_mode": self._profile_row_mode_vars[label].get(),
                        **({"req05": {
                            key: variable.get()
                            for key, variable in self._profile_req05_vars[label].items()
                        }} if profile_key == "Req05" else {}),
                        **({"req04_unit_constants": {
                            key: variable.get()
                            for key, variable in self._req04_unit_vars.items()
                        }} if profile_key == "Req04" and any(
                            variable.get() for variable in self._req04_unit_vars.values()
                        ) else {}),
                        **({"mainline_constants": {
                            key: variable.get()
                            for key, variable in self._mainline_constant_vars.items()
                        }} if profile_key == "Mainline" and any(
                            variable.get() for variable in self._mainline_constant_vars.values()
                        ) else {}),
                    }
                    for label, profile_key in PROFILE_LABELS.items()
                },
            }
            if self._memory_customized:
                self._path_memories[self._active_path_memory] = self._snapshot_memory()
                settings["path_memories"] = self._path_memories
                settings["active_path_memory"] = self._active_path_memory
            # Replace only after the complete JSON has been written successfully.
            with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=self.settings_path.parent,
                                             suffix=".tmp", delete=False) as stream:
                temporary = Path(stream.name)
                json.dump(settings, stream, ensure_ascii=False, indent=2)
            os.replace(temporary, self.settings_path)
            self._paths_dirty = False
            return True
        except OSError as exc:
            if not silent:
                MessageDialog.showwarning("路径保存失败", f"无法保存上次使用的路径：{exc}", parent=self)
            return False
        finally:
            if temporary is not None:
                try:
                    temporary.unlink(missing_ok=True)
                except OSError:
                    pass

    def destroy(self):
        if self._closing:
            return
        self._closing = True
        if hasattr(self, "progress"):
            self.progress.stop()
        self._hide_field_tip()
        if getattr(self, "_fit_after_id", None) is not None:
            # 启动补算的 after_idle 还没跑就关窗：不取消会在销毁后触发
            # Tcl「invalid command name」，在 stderr 留一条无主异常。
            try:
                self.after_cancel(self._fit_after_id)
            except tk.TclError:
                pass
            self._fit_after_id = None
        self._terminate_active_subprocesses()
        # 关窗时进程马上退出，后台线程来不及跑完，必须同步清扫；先把窗口收掉，
        # 别让用户等着一个已经"关了一半"的界面（C44）。
        try:
            self.withdraw()
        except tk.TclError:  # pragma: no cover - 窗口已销毁
            pass
        self._sweep_excel_leftovers(blocking=True)
        self._save_paths(silent=True)
        super().destroy()

    def _build_constant_grid(self, parent, fields, variables, bind_mousewheel=False,
                             passthrough_mousewheel=False, tooltips=None, scroll_canvas=None):
        """一排两列的常量输入网格。

        scroll_canvas 给出时，滚轮滚的是那块画布（链页两组常量共用一个滚动区），
        标签与输入框都绑上；bind_mousewheel 是主线面板的历史参数，滚固定画布。
        """
        parent.columnconfigure(1, weight=1)
        parent.columnconfigure(3, weight=1)
        if passthrough_mousewheel:
            parent.bind("<MouseWheel>", self._pass_constant_mousewheel)
        if scroll_canvas is not None:
            # 分组容器本身也绑上：标题栏、边框、label/entry 之间的空隙都能滚，
            # 否则鼠标停在空白处滚轮会失效，只能退回那条滑动列。
            parent.bind(
                "<MouseWheel>",
                lambda event, target=scroll_canvas: self._scroll_constants(event, target),
            )
        labels = []
        controls = []
        for index, (key, label_text) in enumerate(fields):
            row, side = divmod(index, 2)
            label_column = side * 2
            entry_column = label_column + 1
            label = ttk.Label(parent, text=label_text, style="Hint.TLabel")
            label.grid(
                row=row,
                column=label_column,
                sticky="w",
                padx=(8 if side == 0 else 18, 6),
                pady=3,
            )
            entry = ttk.Entry(
                parent,
                textvariable=variables[key],
                width=18,
                foreground="#252b32",
                style="Constant.TEntry",
            )
            entry.grid(row=row, column=entry_column, sticky="ew", padx=(0, 8), pady=3)
            if scroll_canvas is not None:
                label.bind("<MouseWheel>", lambda event, target=scroll_canvas: self._scroll_constants(event, target))
                entry.bind("<MouseWheel>", lambda event, target=scroll_canvas: self._scroll_constants(event, target))
            elif bind_mousewheel:
                label.bind("<MouseWheel>", self._scroll_mainline_constants)
                entry.bind("<MouseWheel>", self._scroll_mainline_constants)
            elif passthrough_mousewheel:
                label.bind("<MouseWheel>", self._pass_constant_mousewheel)
                entry.bind("<MouseWheel>", self._pass_constant_mousewheel)
            if tooltips and key in tooltips:
                tip_text = tooltips[key]
                label.bind("<Enter>", lambda event, text=tip_text: self._show_field_tip(event, text))
                label.bind("<Leave>", self._hide_field_tip)
            labels.append(label)
            controls.append(entry)
        return labels, controls

    def _build_ui(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        font = TYPO["body"]
        self.option_add("*Font", font)
        style.configure(".", font=font, background=PALETTE["canvas"], foreground=PALETTE["text"])
        style.configure("Title.TLabel", font=TYPO["title"], foreground=PALETTE["heading"])
        style.configure("Section.TLabel", font=TYPO["section"], foreground=PALETTE["heading"])
        style.configure("Hint.TLabel", foreground=PALETTE["muted"])
        style.configure("TLabelFrame", background=PALETTE["canvas"], bordercolor=PALETTE["border_soft"],
                        lightcolor=PALETTE["border_soft"], darkcolor=PALETTE["border_soft"], relief="solid")
        style.configure("TLabelFrame.Label", background=PALETTE["canvas"], foreground=PALETTE["heading"],
                        font=TYPO["section"])
        style.configure("TEntry", padding=SPACING["entry"], foreground=PALETTE["text"],
                        fieldbackground=PALETTE["surface"], bordercolor=PALETTE["border"],
                        lightcolor=PALETTE["surface"], darkcolor=PALETTE["surface"])
        style.configure("Constant.TEntry", padding=SPACING["constant_entry"], foreground=PALETTE["text"],
                        fieldbackground=PALETTE["surface"], bordercolor=PALETTE["border"],
                        lightcolor=PALETTE["surface"], darkcolor=PALETTE["surface"])
        style.configure("Missing.TEntry", padding=SPACING["entry"], foreground=PALETTE["text"],
                        fieldbackground=PALETTE["warning_soft"], bordercolor=PALETTE["warning"],
                        lightcolor=PALETTE["warning_soft"], darkcolor=PALETTE["warning_soft"])
        entry_map = {
            "bordercolor": [("focus", PALETTE["accent"])],
            "foreground": [("disabled", PALETTE["text"]), ("!disabled", PALETTE["text"])],
            "fieldbackground": [("disabled", PALETTE["disabled"])],
        }
        for entry_style in ("TEntry", "Constant.TEntry", "Missing.TEntry"):
            style.map(entry_style, **entry_map)
        style.configure("TButton", padding=(SPACING["button_x"], SPACING["button_y"]),
                        background=PALETTE["surface"], bordercolor=PALETTE["border"],
                        foreground=PALETTE["text"])
        style.configure("MainlineAttention.TButton", foreground=PALETTE["warning"])
        style.map("TButton",
                  background=[("pressed", PALETTE["accent_soft"]), ("active", PALETTE["accent_soft"]),
                              ("disabled", PALETTE["disabled"])],
                  bordercolor=[("focus", PALETTE["accent"])])
        style.configure("Run.TButton", font=TYPO["section"], padding=(24, 10),
                        background=PALETTE["accent"], foreground=PALETTE["surface"], borderwidth=0)
        style.map("Run.TButton", background=[("disabled", "#dce2e9"),
                                             ("pressed", PALETTE["accent_pressed"]),
                                             ("active", PALETTE["accent_hover"])],
                  foreground=[("disabled", "#7a8592")], bordercolor=[("focus", PALETTE["heading"])])
        style.configure("TRadiobutton", padding=(0, 5))
        style.map("TRadiobutton", background=[("active", PALETTE["canvas"]), ("focus", PALETTE["canvas"])],
                  foreground=[("focus", PALETTE["accent"])])
        style.configure("Horizontal.TProgressbar", background=PALETTE["accent"], troughcolor="#e4e9ef",
                        borderwidth=0, lightcolor=PALETTE["accent"], darkcolor=PALETTE["accent"])
        style.configure("Success.TLabel", foreground=PALETTE["success"])
        style.configure("Error.TLabel", foreground=PALETTE["error"])

        outer = ttk.Frame(self, padding=(SPACING["outer_x"], SPACING["outer_y"]))
        self.outer = outer
        outer.pack(fill="both", expand=True)
        header = ttk.Frame(outer)
        header.pack(fill="x", pady=(0, 18))
        # 窗口标题栏仍叫「沃尔玛上架助手」，这里的标题说明这一行是干什么的：
        # 右侧是店铺（路径记忆）下拉与管理菜单。
        ttk.Label(header, text="店铺管理", style="Title.TLabel").pack(side="left")
        self.profile_combo = ttk.Combobox(header, textvariable=self.profile_var,
                                          values=ALL_PROFILE_LABELS, state="readonly", width=24)
        self.profile_combo.pack(side="right", padx=(0, 18), pady=4)
        self.profile_combo.bind("<<ComboboxSelected>>", self._on_profile_selected)
        ttk.Label(header, text="方案", style="Hint.TLabel").pack(side="right", padx=(0, 6), pady=6)
        memory_bar = ttk.Frame(header)
        memory_bar.pack(side="left", fill="x", expand=True, padx=(12, 12))
        self.memory_selector = ttk.Frame(memory_bar)
        self.memory_combo = ttk.Combobox(self.memory_selector, textvariable=self.memory_var, state="readonly", width=14)
        self.memory_combo.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.memory_combo.bind("<<ComboboxSelected>>", lambda _event: self._switch_path_memory(self.memory_var.get()))
        self.memory_button = ttk.Menubutton(memory_bar, text="路径记忆管理")
        memory_menu = tk.Menu(self.memory_button, tearoff=False)
        memory_menu.add_command(label="新增：复制当前路径和常量", command=self._prompt_add_path_memory)
        memory_menu.add_command(label="新增：空白路径和常量", command=lambda: self._prompt_add_path_memory(blank=True))
        memory_menu.add_separator()
        memory_menu.add_command(label="重命名当前记忆", command=self._prompt_rename_path_memory)
        memory_menu.add_command(label="删除当前记忆", command=self._prompt_delete_path_memory)
        self.memory_button.configure(menu=memory_menu)
        self.memory_button.pack(side="right")
        self._refresh_memory_controls()
        ttk.Separator(outer).pack(fill="x", pady=(0, SPACING["section_gap"]))
        # 页面放在滚动视口里：合并页比窗口高，五个单方案页不超出视口时
        # 视口等于内容高度、滚动条不出现，外观与改动前一致。
        self.page_view = ttk.Frame(outer)
        # 页面区保持内容高度、靠上排列；日志区让出的高度由底部状态栏吸收（见下方 side="bottom"）。
        self.page_view.pack(fill="x")
        self.page_view.columnconfigure(0, weight=1)
        self.page_canvas = tk.Canvas(
            self.page_view, highlightthickness=0, bg=PALETTE["canvas"], height=186,
        )
        self.page_canvas.grid(row=0, column=0, sticky="ew")
        self.page_scrollbar = ttk.Scrollbar(
            self.page_view, orient="vertical", command=self.page_canvas.yview,
        )
        self.page_canvas.configure(yscrollcommand=self.page_scrollbar.set)
        self.pages = ttk.Frame(self.page_canvas)
        self.pages.columnconfigure(0, weight=1)
        self._pages_window = self.page_canvas.create_window((0, 0), window=self.pages, anchor="nw")
        self.pages.bind("<Configure>", self._on_pages_configure)
        self.page_canvas.bind("<Configure>", self._on_page_canvas_configure)
        self.page_view.bind("<Configure>", lambda _event: self._fit_page_viewport())
        # 切页后控件需求高度会变，重新映射时补算一次，避免沿用上一页的视口高度。
        self.page_view.bind("<Map>", lambda _event: self._fit_page_viewport())
        self._profile_pages = {}
        self._profile_file_controls = {}
        self._profile_path_entries = {}
        for label in PROFILE_LABELS:
            page = ttk.Frame(self.pages)
            page.grid(row=0, column=0, sticky="nsew")
            page.columnconfigure(0, weight=1)
            self._profile_path_entries[label] = {}
            controls = self._build_single_profile_page(page, label)
            self._profile_pages[label] = page
            self._profile_file_controls[label] = controls
        combo_page = ttk.Frame(self.pages)
        combo_page.grid(row=0, column=0, sticky="nsew")
        # 列宽由 _build_combo_page 自己定：0 列标签、1 列输入框（唯一拉伸列）。
        self._profile_path_entries[COMBO_LABEL] = {}
        self._profile_pages[COMBO_LABEL] = combo_page
        self._profile_file_controls[COMBO_LABEL] = self._build_combo_page(combo_page)
        chain_page = ttk.Frame(self.pages)
        chain_page.grid(row=0, column=0, sticky="nsew")
        self._profile_path_entries[CHAIN_LABEL] = {}
        self._profile_pages[CHAIN_LABEL] = chain_page
        self._profile_file_controls[CHAIN_LABEL] = self._build_chain_page(chain_page)
        triple_page = ttk.Frame(self.pages)
        triple_page.grid(row=0, column=0, sticky="nsew")
        self._profile_path_entries[TRIPLE_LABEL] = {}
        self._profile_pages[TRIPLE_LABEL] = triple_page
        self._profile_file_controls[TRIPLE_LABEL] = self._build_triple_page(triple_page)
        self.all_file_controls = [
            control
            for controls in self._profile_file_controls.values()
            for control in controls
        ]
        self.file_controls = []

        # 三类常量面板不放在主窗口：它们各自建在「常量列」弹窗里（见
        # _build_constants_window），主窗口只留入口按钮与已填计数。
        self.row_mode_heading = ttk.Label(outer, text="导出范围", style="Section.TLabel")
        self.row_mode_heading.pack(anchor="w", pady=(18, 4))
        self.row_mode_options = ttk.Frame(outer)
        self.row_mode_options.pack(fill="x")
        self.row_mode_buttons = []
        for value, label in (
            ("Visible", "仅可见行（跳过隐藏行）"),
            ("All", "全部数据行（包含隐藏行）"),
        ):
            button = ttk.Radiobutton(self.row_mode_options, text=label, variable=self.row_mode_var,
                                     value=value, cursor="hand2")
            button.pack(side="left", padx=(0, 24))
            self.row_mode_buttons.append(button)

        self.bottom_bar = ttk.Frame(outer)
        self.bottom_bar.pack(fill="x", pady=(18, 0))
        self.run_button = ttk.Button(self.bottom_bar, text="开始填充", style="Run.TButton",
                                     command=self.run_mapping, cursor="hand2")
        self.run_button.pack(side="right")
        self.status_label = ttk.Label(self.bottom_bar, textvariable=self.status_var, style="Hint.TLabel")
        self.status_label.pack(side="left")
        self.progress = ttk.Progressbar(outer, mode="indeterminate", maximum=100)
        self.log_toolbar = ttk.Frame(outer)
        self.mainline_constants_view_button = ttk.Button(
            self.log_toolbar, text="常量列", command=lambda: self._toggle_detail("constants"), cursor="hand2"
        )
        self.mainline_log_view_button = ttk.Button(
            self.log_toolbar, text="处理记录", command=lambda: self._toggle_detail("log"), cursor="hand2"
        )
        self.mainline_log_view_button.pack(side="left", padx=(0, 8))
        self.mainline_constants_count_label = ttk.Label(
            self.log_toolbar, textvariable=self.mainline_constants_count_var, style="Hint.TLabel"
        )
        self.open_output_button = ttk.Button(self.log_toolbar, text="打开输出位置", command=self._open_output_location,
                                             state="disabled", cursor="hand2")
        self.open_output_button.pack(side="right")
        # 主窗口只留一行反馈：详细日志与常量列都在弹窗里，不再常驻占高。
        self.summary_label = ttk.Label(outer, textvariable=self.summary_var, style="Hint.TLabel")
        # 进度、工具条、摘要固定在窗口底部（side="bottom" 先 pack 的在最下）：
        # 窗口拉高时多出的空间落在表单与状态栏之间，而不是把表单行拉开。
        self.summary_label.pack(side="bottom", fill="x", pady=(6, 2))
        self.log_toolbar.pack(side="bottom", fill="x", pady=(0, 6))
        self.progress.pack(side="bottom", fill="x", pady=(10, 10))
        self.log_window = self._build_log_window()
        self.constants_window = self._build_constants_window()
        if hasattr(self, "pages"):
            self._bind_page_wheel(self.pages)
        # 全局滚轮兜底：Tk 在 Windows 上把滚轮发给焦点控件，鼠标停在框内但焦点
        # 在别处时滚轮会失效，这里按鼠标实际坐标命中并滚动所属画布（C38）。
        self.bind_all("<MouseWheel>", self._global_mousewheel, add="+")
        self._show_profile_page(self._active_profile_label)
        # 启动那一刻布局还没跑完，_page_cavity() 可能拿不到可用高度而早退，
        # 视口与滚动条就停在初始值。布局稳定后补算一次，避免留下「内容溢出
        # 却没有滚动条、滚轮也判定为不可滚」的死状态。
        self._fit_after_id = self.after_idle(self._fit_page_viewport)

    def _build_log_window(self):
        """处理记录弹窗。日志 Text 从启动起就存在，_write_log 随时可写。"""
        window = FloatWindow(self, "处理记录 — 沃尔玛上架助手",
                             size=(900, LOG_WINDOW_HEIGHT), match_master_width=True)
        header = ttk.Frame(window.body)
        header.pack(fill="x", pady=(0, 8))
        ttk.Label(header, text="处理记录", style="Section.TLabel").pack(side="left")
        ttk.Label(header, text="按时间顺序记录每次填充的结果与警告", style="Hint.TLabel").pack(
            side="left", padx=(12, 0)
        )
        ttk.Button(header, text="清空", command=self._clear_log, cursor="hand2").pack(side="right")
        body = ttk.Frame(window.body)
        body.pack(fill="both", expand=True)
        self.log = tk.Text(body, height=5, width=1, state="disabled", bg=PALETTE["surface"], fg="#394552",
                           font=TYPO["body"], relief="flat", wrap="word", cursor="xterm",
                           padx=12, pady=10, spacing1=3, spacing3=3,
                           highlightthickness=1, highlightbackground=PALETTE["border_soft"])
        self.log.tag_configure("timestamp", foreground="#8a96a3")
        self.log.tag_configure("muted", foreground=PALETTE["muted"])
        self.log.tag_configure("warning", foreground=PALETTE["warning"])
        self.log.tag_configure("error", foreground=PALETTE["error"])
        self.log.tag_configure("success", foreground=PALETTE["success"])
        self.log.bind("<Control-c>", self._copy_log_selection)
        scrollbar = ttk.Scrollbar(body, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.log.pack(side="left", fill="both", expand=True)
        return window

    def _build_constants_window(self):
        """常量列弹窗：三个方案的面板叠放在同一块区域，只显示当前方案那个。"""
        window = FloatWindow(self, "常量列", size=(900, 430))
        header = ttk.Frame(window.body)
        header.pack(fill="x", pady=(0, 8))
        self.constants_title_label = ttk.Label(header, text="常量列", style="Section.TLabel")
        self.constants_title_label.pack(side="left")
        self.constants_count_label = ttk.Label(
            header, textvariable=self.mainline_constants_count_var, style="Hint.TLabel"
        )
        self.constants_count_label.pack(side="left", padx=(12, 0))
        ttk.Label(header, text="留空的项不写入该列", style="Hint.TLabel").pack(side="right")
        self.constants_host = ttk.Frame(window.body)
        self.constants_host.pack(fill="both", expand=True)

        self.req05_panel = ttk.LabelFrame(self.constants_host, text="物流数据 常量列")
        req05 = self._profile_req05_vars["物流数据"]
        self.req05_labels, self.req05_controls = self._build_constant_grid(
            self.req05_panel,
            REQ05_FIELDS,
            req05,
            passthrough_mousewheel=True,
        )

        self.req04_constants_panel = ttk.LabelFrame(self.constants_host, text="上传价格数据 常量列")
        self.req04_constant_labels, self.req04_constant_controls = self._build_constant_grid(
            self.req04_constants_panel,
            tuple((key, label_text) for key, (_column, label_text) in REQ04_UNIT_FIELDS.items()),
            self._req04_unit_vars,
            passthrough_mousewheel=True,
            tooltips={
                key: f"{label_text}\nExcel 列：{column}\n留空则不写入该列"
                for key, (column, label_text) in REQ04_UNIT_FIELDS.items()
            },
        )

        self.mainline_constants_panel = ttk.LabelFrame(self.constants_host, text="商品基础数据 常量列")
        self.mainline_constants_canvas = tk.Canvas(
            self.mainline_constants_panel,
            highlightthickness=0,
            bg=PALETTE["canvas"],
        )
        constants_scrollbar = ttk.Scrollbar(
            self.mainline_constants_panel,
            orient="vertical",
            command=self.mainline_constants_canvas.yview,
        )
        self.mainline_constants_canvas.configure(yscrollcommand=constants_scrollbar.set)
        constants_scrollbar.pack(side="right", fill="y")
        self.mainline_constants_canvas.pack(side="left", fill="both", expand=True)
        self.mainline_constants_inner = ttk.Frame(self.mainline_constants_canvas)
        self._mainline_constants_window = self.mainline_constants_canvas.create_window(
            (0, 0), window=self.mainline_constants_inner, anchor="nw"
        )
        self.mainline_constants_inner.bind(
            "<Configure>",
            lambda _event: self.mainline_constants_canvas.configure(
                scrollregion=self.mainline_constants_canvas.bbox("all")
            ),
        )
        self.mainline_constants_canvas.bind(
            "<Configure>",
            lambda event: self.mainline_constants_canvas.itemconfigure(
                self._mainline_constants_window, width=event.width
            ),
        )
        self.mainline_constant_labels, self.mainline_constant_controls = self._build_constant_grid(
            self.mainline_constants_inner,
            tuple((key, label_text) for key, (_column, label_text) in MAINLINE_CONSTANT_FIELDS.items()),
            self._mainline_constant_vars,
            bind_mousewheel=True,
            tooltips={
                key: f"{MAINLINE_CONSTANT_HELP[key]}\nExcel 列：{column}\n留空则不写入该列"
                for key, (column, _label_text) in MAINLINE_CONSTANT_FIELDS.items()
            },
        )
        # 画布空白处（含 label 与 entry 之间的空隙、底边留白）也要能滚，
        # 否则只有压着输入框才滚得动，容易被当成滚动条失灵。
        self.mainline_constants_canvas.bind(
            "<MouseWheel>", self._scroll_mainline_constants
        )

        # 上架全流程要一次跑完「商品基础数据 → 获取价格数据 → 上传价格数据」，
        # 两组常量都得在这一页填，所以合并成一块面板：上下两个带标题的分组共用
        # 一个滚动区。值仍绑在 _mainline_constant_vars / _req04_unit_vars 上
        # （与两个单方案页是同一份），这里只多一套输入控件，不是第二份配置。
        self.chain_constants_panel = ttk.LabelFrame(self.constants_host, text="上架全流程 常量列")
        self.chain_constants_canvas = tk.Canvas(
            self.chain_constants_panel,
            highlightthickness=0,
            bg=PALETTE["canvas"],
        )
        chain_scrollbar = ttk.Scrollbar(
            self.chain_constants_panel,
            orient="vertical",
            command=self.chain_constants_canvas.yview,
        )
        self.chain_constants_canvas.configure(yscrollcommand=chain_scrollbar.set)
        chain_scrollbar.pack(side="right", fill="y")
        self.chain_constants_canvas.pack(side="left", fill="both", expand=True)
        self.chain_constants_inner = ttk.Frame(self.chain_constants_canvas)
        self._chain_constants_window = self.chain_constants_canvas.create_window(
            (0, 0), window=self.chain_constants_inner, anchor="nw"
        )
        self.chain_constants_inner.bind(
            "<Configure>",
            lambda _event: self.chain_constants_canvas.configure(
                scrollregion=self.chain_constants_canvas.bbox("all")
            ),
        )
        self.chain_constants_canvas.bind(
            "<Configure>",
            lambda event: self.chain_constants_canvas.itemconfigure(
                self._chain_constants_window, width=event.width
            ),
        )
        self.chain_hint_label = ttk.Label(
            self.chain_constants_inner,
            text="两组常量与单方案页共用同一份配置：在这里填，那两页也跟着变，反之亦然。",
            style="Hint.TLabel",
        )
        self.chain_hint_label.pack(anchor="w", padx=12, pady=(10, 0))
        chain_mainline_group = ttk.LabelFrame(
            self.chain_constants_inner,
            text=f"① 商品基础数据 常量列（{len(MAINLINE_CONSTANT_FIELDS)} 项，写入最终输出的基础列）",
        )
        chain_mainline_group.pack(fill="x", padx=10, pady=(8, 6))
        _labels, self.chain_mainline_controls = self._build_constant_grid(
            chain_mainline_group,
            tuple((key, label_text) for key, (_column, label_text) in MAINLINE_CONSTANT_FIELDS.items()),
            self._mainline_constant_vars,
            scroll_canvas=self.chain_constants_canvas,
            tooltips={
                key: f"{MAINLINE_CONSTANT_HELP[key]}\nExcel 列：{column}\n留空则不写入该列"
                for key, (column, _label_text) in MAINLINE_CONSTANT_FIELDS.items()
            },
        )
        chain_req04_columns = " / ".join(column for column, _label in REQ04_UNIT_FIELDS.values())
        chain_req04_group = ttk.LabelFrame(
            self.chain_constants_inner,
            text=f"② 上传价格数据 常量列（{len(REQ04_UNIT_FIELDS)} 项，写入同一批行的单位列 {chain_req04_columns}）",
        )
        chain_req04_group.pack(fill="x", padx=10, pady=(0, 10))
        _labels, self.chain_req04_controls = self._build_constant_grid(
            chain_req04_group,
            tuple((key, label_text) for key, (_column, label_text) in REQ04_UNIT_FIELDS.items()),
            self._req04_unit_vars,
            scroll_canvas=self.chain_constants_canvas,
            tooltips={
                key: f"{label_text}\nExcel 列：{column}\n留空则不写入该列"
                for key, (column, label_text) in REQ04_UNIT_FIELDS.items()
            },
        )
        # 鼠标停在空白处（画布底色、说明行、分组边框、组间空隙）也要能滚，
        # 否则只有压着输入框才滚得动，容易被当成滚动条失灵。
        for area in (
            self.chain_constants_canvas,
            self.chain_hint_label,
            chain_mainline_group,
            chain_req04_group,
        ):
            area.bind(
                "<MouseWheel>",
                lambda event: self._scroll_constants(event, self.chain_constants_canvas),
            )
        self.chain_constant_controls = [*self.chain_mainline_controls, *self.chain_req04_controls]

        # 「一键生成」要一次跑三件事，三组常量都得在这一页填：在链页那两组后面
        # 追加物流数据的 3 项，29 项共用同一个滚动画布（滑窗），高度不够时向下滚。
        self.triple_constants_panel = ttk.LabelFrame(self.constants_host, text="一键生成 常量列")
        self.triple_constants_canvas = tk.Canvas(
            self.triple_constants_panel,
            highlightthickness=0,
            bg=PALETTE["canvas"],
        )
        triple_scrollbar = ttk.Scrollbar(
            self.triple_constants_panel,
            orient="vertical",
            command=self.triple_constants_canvas.yview,
        )
        self.triple_constants_canvas.configure(yscrollcommand=triple_scrollbar.set)
        triple_scrollbar.pack(side="right", fill="y")
        self.triple_constants_canvas.pack(side="left", fill="both", expand=True)
        self.triple_constants_inner = ttk.Frame(self.triple_constants_canvas)
        self._triple_constants_window = self.triple_constants_canvas.create_window(
            (0, 0), window=self.triple_constants_inner, anchor="nw"
        )
        self.triple_constants_inner.bind(
            "<Configure>",
            lambda _event: self.triple_constants_canvas.configure(
                scrollregion=self.triple_constants_canvas.bbox("all")
            ),
        )
        self.triple_constants_canvas.bind(
            "<Configure>",
            lambda event: self.triple_constants_canvas.itemconfigure(
                self._triple_constants_window, width=event.width
            ),
        )
        self.triple_hint_label = ttk.Label(
            self.triple_constants_inner,
            text="三组常量与对应单方案页共用同一份配置：在这里填，那几页也跟着变，反之亦然。",
            style="Hint.TLabel",
        )
        self.triple_hint_label.pack(anchor="w", padx=12, pady=(10, 0))
        triple_mainline_group = ttk.LabelFrame(
            self.triple_constants_inner,
            text=f"① 商品基础数据 常量列（{len(MAINLINE_CONSTANT_FIELDS)} 项，写入最终输出的基础列）",
        )
        triple_mainline_group.pack(fill="x", padx=10, pady=(8, 6))
        _labels, self.triple_mainline_controls = self._build_constant_grid(
            triple_mainline_group,
            tuple((key, label_text) for key, (_column, label_text) in MAINLINE_CONSTANT_FIELDS.items()),
            self._mainline_constant_vars,
            scroll_canvas=self.triple_constants_canvas,
            tooltips={
                key: f"{MAINLINE_CONSTANT_HELP[key]}\nExcel 列：{column}\n留空则不写入该列"
                for key, (column, _label_text) in MAINLINE_CONSTANT_FIELDS.items()
            },
        )
        triple_req04_columns = " / ".join(column for column, _label in REQ04_UNIT_FIELDS.values())
        triple_req04_group = ttk.LabelFrame(
            self.triple_constants_inner,
            text=f"② 上传价格数据 常量列（{len(REQ04_UNIT_FIELDS)} 项，写入同一批行的单位列 {triple_req04_columns}）",
        )
        triple_req04_group.pack(fill="x", padx=10, pady=(0, 6))
        _labels, self.triple_req04_controls = self._build_constant_grid(
            triple_req04_group,
            tuple((key, label_text) for key, (_column, label_text) in REQ04_UNIT_FIELDS.items()),
            self._req04_unit_vars,
            scroll_canvas=self.triple_constants_canvas,
            tooltips={
                key: f"{label_text}\nExcel 列：{column}\n留空则不写入该列"
                for key, (column, label_text) in REQ04_UNIT_FIELDS.items()
            },
        )
        triple_req05_group = ttk.LabelFrame(
            self.triple_constants_inner,
            text=f"③ 物流数据 常量列（{len(REQ05_FIELDS)} 项，写入物流模板对应列）",
        )
        triple_req05_group.pack(fill="x", padx=10, pady=(0, 10))
        _labels, self.triple_req05_controls = self._build_constant_grid(
            triple_req05_group,
            REQ05_FIELDS,
            self._profile_req05_vars["物流数据"],
            scroll_canvas=self.triple_constants_canvas,
        )
        for area in (
            self.triple_constants_canvas,
            self.triple_hint_label,
            triple_mainline_group,
            triple_req04_group,
            triple_req05_group,
        ):
            area.bind(
                "<MouseWheel>",
                lambda event: self._scroll_constants(event, self.triple_constants_canvas),
            )
        self.triple_constant_controls = [
            *self.triple_mainline_controls,
            *self.triple_req04_controls,
            *self.triple_req05_controls,
        ]
        return window

    def _clear_log(self):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _build_single_profile_page(self, page, label):
        """五方案中除「自定义SKU」外的通用文件区块：A、B、输出三行。"""
        ttk.Label(page, text=f"{label} 文件", style="Section.TLabel").grid(
            row=0, column=0, sticky="w", pady=(0, 4)
        )
        panel = ttk.Frame(page)
        panel.grid(row=1, column=0, sticky="ew")
        panel.columnconfigure(1, weight=1)
        controls = []
        path_vars = self._profile_path_vars[label]
        self._file_row(panel, 0, SOURCE_LABEL, path_vars["source"], self._choose_source, "source", label, controls)
        self._file_row(panel, 1, TARGET_LABELS[label], path_vars["target"], self._choose_target, "target", label, controls)
        self._file_row(panel, 2, self._profile_output_labels[label], path_vars["output"], self._choose_output,
                       "output", label, controls)
        return controls

    def _build_combo_page(self, page):
        """合并方案页：顶部一行共用文件 A，两个方案上下排列，物流常量默认折叠。

        两个任务读的是同一份选品表，所以 A 只留一行放在最上面，① ② 只剩
        B、输出与导出范围。两个区块绑定各自方案的变量，因此这里改的就是单
        方案页那一份配置，不存在第二套路径；共用 A 绑定「自定义SKU」的
        source，并在进页/改值/开跑三个时刻覆盖到「物流数据」的 source
        （见 _sync_combo_shared_source）。

        五行路径框同属页面容器这一张 grid 的三列（标签 / 输入框 / 浏览），
        其余控件一律 columnspan=3，这样五行的左边缘与宽度才像素级一致。
        """
        controls = []
        range_buttons = []
        # 所有路径行都画在这一张 grid 上：共用 A 与 ①② 的四行共用同一组列宽
        # （0 标签 / 1 输入框 / 2 浏览按钮）。各自套一层 Frame 时 grid 只在容器
        # 内部共享列宽，各行的标签宽度只要差一个字，输入框就会错位 12px。
        page.columnconfigure(0, weight=0)   # 标签列：按本页最长标签的自然宽度
        page.columnconfigure(1, weight=1)   # 输入框列：吃掉剩余宽度
        row = 0
        entry, _button = self._file_row(
            page, row, SOURCE_LABEL, self._profile_path_vars["自定义SKU"]["source"],
            lambda: self._choose_combo_path("自定义SKU", "source"),
            "source", "自定义SKU", controls, register=False,
        )
        self._combo_entries[("自定义SKU", "source")] = entry
        self._profile_path_entries[COMBO_LABEL]["source"] = entry
        row += 1
        for label, title in (
            ("自定义SKU", "① 自定义SKU"),
            ("物流数据", "② 物流数据"),
        ):
            ttk.Separator(page).grid(row=row, column=0, columnspan=3, sticky="ew", pady=(12, 10))
            row += 1
            # 标题行跨三列：折叠按钮若直接放第 2 列，会把「浏览...」那一列撑到
            # 按钮宽度（247px），五行的输入框一起窄掉 130px。
            header = ttk.Frame(page)
            header.grid(row=row, column=0, columnspan=3, sticky="ew")
            header.columnconfigure(0, weight=1)
            ttk.Label(header, text=title, style="Section.TLabel").grid(
                row=0, column=0, sticky="w", pady=(0, 4)
            )
            if label == "物流数据":
                # 折叠按钮放在区块标题右侧：常量面板在页面底部，标题这一行
                # 才是稳定可见的落点。sticky="e" 让它与「浏览...」右边缘齐平。
                self._combo_req05_toggle = ttk.Button(
                    header, textvariable=self._combo_req05_toggle_var,
                    command=self._toggle_combo_constants, cursor="hand2",
                )
                self._combo_req05_toggle.grid(row=0, column=1, sticky="e", pady=(0, 4))
            row += 1
            path_vars = self._profile_path_vars[label]
            for kind, row_label in (
                ("target", TARGET_LABELS[label]),
                ("output", self._profile_output_labels[label]),
            ):
                entry, _button = self._file_row(
                    page, row, row_label, path_vars[kind],
                    lambda k=kind, name=label: self._choose_combo_path(name, k),
                    kind, label, controls, register=False,
                )
                self._combo_entries[(label, kind)] = entry
                if label == "自定义SKU":
                    # 合并页的当前方案就是「自定义SKU」，其 entry 供
                    # _refresh_ready_status 的通用缺省样式逻辑使用。
                    self._profile_path_entries[COMBO_LABEL][kind] = entry
                row += 1
            range_row = ttk.Frame(page)
            range_row.grid(row=row, column=0, columnspan=3, sticky="w", pady=(6, 0))
            row += 1
            ttk.Label(range_row, text="导出范围", style="Hint.TLabel").pack(side="left", padx=(0, 8))
            for value, text in (("Visible", "仅可见行"), ("All", "全部数据行")):
                button = ttk.Radiobutton(
                    range_row, text=text, value=value, cursor="hand2",
                    variable=self._profile_row_mode_vars[label],
                )
                button.pack(side="left", padx=(0, 12))
                range_buttons.append(button)

        self._combo_constants_panel = ttk.LabelFrame(page, text="物流数据 常量列")
        # 第一项返回的是标签控件列表，本页没有用到（只有 controls 要参与启用/禁用）。
        _labels, self._combo_constant_controls = self._build_constant_grid(
            self._combo_constants_panel,
            REQ05_FIELDS,
            self._profile_req05_vars["物流数据"],
            scroll_canvas=self.page_canvas,
        )
        self._combo_constants_row = row
        # 合并页独有、且不在 all_file_controls 里的控件：折叠按钮、三个
        # 常量输入框、两个导出范围单选。运行时由 _set_busy_ui 统一禁用。
        self._combo_controls = [
            self._combo_req05_toggle,
            *self._combo_constant_controls,
            *range_buttons,
        ]
        self._update_combo_constants_toggle()
        return controls

    def _build_chain_page(self, page):
        """「上架全流程」方案页：一次点击顺序跑完四个过程。

        前三个过程复用「商品基础数据」「获取价格数据」「上传价格数据」的路径与
        范围变量，因此这里改的就是单方案页那一份配置，不存在第二套路径：

        - 文件 A（初始数据）   绑定「商品基础数据」的 source（也是获取价格数据的 A）
        - 文件 B（价格模板）   绑定「获取价格数据」的 target（XPY沃尔玛价格计算.xls）
        - 文件 C（EAN编码）    链页私有路径：第④步分配到 Product ID，分配后按红/黄/蓝填充颜色标记
        - 文件 D（上架模板）   绑定「商品基础数据」的 target（也是上传价格数据的 D）
        - 输出文件             最终输出路径，默认按「日期+店铺名」自动填，可手动改
        - 导出范围             统一一份，绑定「商品基础数据」的 row_mode

        行序按字母 A→B→C→D 排。文件 C 排在 B 与 D 之间只是字母序的结果，它并不
        依赖上架模板那一行——EAN 写的是最终输出的 Product ID。行布局与合并页一致：
        所有路径行画在同一张 grid 的三列上，保证左边缘对齐。
        """
        controls = []
        range_buttons = []
        page.columnconfigure(0, weight=0)
        page.columnconfigure(1, weight=1)
        row = 0
        # 文件 A 绑定「商品基础数据」的 source（选品与价格计算共用）。
        entry, _button = self._file_row(
            page, row, SOURCE_LABEL, self._profile_path_vars["商品基础数据"]["source"],
            lambda: self._choose_chain_path("source"),
            "source", CHAIN_LABEL, controls, register=False,
        )
        self._chain_entries["source"] = entry
        self._profile_path_entries[CHAIN_LABEL]["source"] = entry
        row += 1
        # 文件 B 是价格计算模板，绑定「获取价格数据」的 target。
        entry, _button = self._file_row(
            page, row, "文件 B（价格模板）", self._profile_path_vars["获取价格数据"]["target"],
            lambda: self._choose_chain_path("price_target"),
            "price_target", CHAIN_LABEL, controls, register=False,
        )
        self._chain_entries["price_target"] = entry
        row += 1
        # 文件 C（EAN编码）是第④步的输入，按字母序排在 B 与 D 之间。
        entry, _button = self._file_row(
            page, row, CHAIN_EAN_LABEL, self.chain_ean_var,
            lambda: self._choose_chain_ean(),
            "ean", CHAIN_LABEL, controls, register=False,
        )
        self._chain_entries["ean"] = entry
        row += 1
        # 文件 D 是上架模板，绑定「商品基础数据」的 target（选品与价格信息共用）。
        entry, _button = self._file_row(
            page, row, "文件 D（上架模板）", self._profile_path_vars["商品基础数据"]["target"],
            lambda: self._choose_chain_path("target"),
            "target", CHAIN_LABEL, controls, register=False,
        )
        self._chain_entries["target"] = entry
        self._profile_path_entries[CHAIN_LABEL]["target"] = entry
        row += 1
        # 输出文件：默认按「文件 A 目录 + 文件 D 文件名」自动填，可手动改（与单方案页
        # 「输出文件」同样式）。
        # 它与上面的输入行之间不再画分隔线，靠行距分组。
        entry, button = self._file_row(
            page, row, "输出文件", self.chain_final_output_var,
            lambda: self._choose_chain_final_output(),
            "output", CHAIN_LABEL, controls, register=False,
        )
        self._chain_entries["final_output"] = entry
        self._chain_controls.extend((entry, button))
        row += 1
        ttk.Separator(page).grid(row=row, column=0, columnspan=3, sticky="ew", pady=(12, 10))
        row += 1
        # 三个过程统一一份导出范围。
        range_row = ttk.Frame(page)
        range_row.grid(row=row, column=0, columnspan=3, sticky="w", pady=(6, 0))
        row += 1
        ttk.Label(range_row, text="导出范围（前三个过程统一）", style="Hint.TLabel").pack(side="left", padx=(0, 8))
        for value, text in (("Visible", "仅可见行"), ("All", "全部数据行")):
            button = ttk.Radiobutton(
                range_row, text=text, value=value, cursor="hand2",
                variable=self._profile_row_mode_vars["商品基础数据"],
            )
            button.pack(side="left", padx=(0, 12))
            range_buttons.append(button)
        self._chain_controls.extend(range_buttons)
        self._update_chain_final_output()
        return controls

    def _build_triple_page(self, page):
        """「一键生成」：共用一行文件 A，下面三块任务竖排，点一次并行跑三件（C31）。

        三块任务都不拥有自己的配置：
        - A 以「商品基础数据」的 source 为准，进页/改值/开跑时覆盖到「自定义SKU」
          与「物流数据」的 A（这两个方案各自还留着单方案页那一份变量）；
        - ① 上架全流程 用「获取价格数据」的 B（价格模板）、链页私有的文件 C、
          「商品基础数据」的 D 与最终输出（与链页同一份）；
        - ② 自定义SKU 用 Req02 的 B / 输出 / 范围；
        - ③ 物流数据 用 Req05 的 B / 输出 / 范围与三项常量。

        任务顺序（C32，2026-11-27 用户调整）：① 上架全流程 → ② 自定义SKU → ③ 物流数据。

        布局沿用合并页/链页：所有路径行画在同一张 grid 的三列上，其余控件
        columnspan=3，保证九个输入框左边缘像素级对齐。
        """
        controls = []
        range_buttons = []
        page.columnconfigure(0, weight=0)
        page.columnconfigure(1, weight=1)
        row = 0

        # 共用文件 A：绑定「商品基础数据」的 source（① 的选品表与 ② ③ 的初始数据）。
        entry, _button = self._file_row(
            page, row, SOURCE_LABEL, self._profile_path_vars["商品基础数据"]["source"],
            lambda: self._choose_triple_path("source"),
            "source", TRIPLE_LABEL, controls, register=False,
        )
        self._triple_entries["source"] = entry
        self._profile_path_entries[TRIPLE_LABEL]["source"] = entry
        # 用户在这一行键入 / 粘贴 / 失焦时同步另外两个方案的 A。不用变量 trace，
        # 那会把「切记忆 / 配置还原」也当成用户改 A（路径记忆承诺五方案各自独立）。
        for sequence in ("<KeyRelease>", "<<Paste>>", "<FocusOut>"):
            entry.bind(sequence, lambda _event: self._triple_source_changed())
        row += 1

        # ① 上架全流程（四步串行，最后一步分配 EAN）
        ttk.Separator(page).grid(row=row, column=0, columnspan=3, sticky="ew", pady=(12, 10))
        row += 1
        ttk.Label(page, text="① 上架全流程", style="Section.TLabel").grid(
            row=row, column=0, columnspan=3, sticky="w", pady=(0, 4)
        )
        row += 1
        for key, text, command in (
            ("price_target", "文件 B（价格模板）", lambda: self._choose_triple_path("price_target")),
            ("ean", CHAIN_EAN_LABEL, self._choose_chain_ean),
            ("template", "文件 D（上架模板）", lambda: self._choose_triple_path("template")),
            ("final_output", "输出文件", self._choose_chain_final_output),
        ):
            entry, _button = self._file_row(
                page, row, text, self._triple_path_variables()[key],
                command, key, TRIPLE_LABEL, controls, register=False,
            )
            self._triple_entries[key] = entry
            row += 1
        range_buttons.extend(self._build_triple_range(
            page, row, self._profile_row_mode_vars["商品基础数据"], "导出范围（前三个过程统一）"
        ))
        row += 1

        # ② 自定义SKU
        ttk.Separator(page).grid(row=row, column=0, columnspan=3, sticky="ew", pady=(12, 10))
        row += 1
        ttk.Label(page, text="② 自定义SKU", style="Section.TLabel").grid(
            row=row, column=0, columnspan=3, sticky="w", pady=(0, 4)
        )
        row += 1
        for key, text, command in (
            ("req02_target", TARGET_LABELS["自定义SKU"], lambda: self._choose_triple_path("req02_target")),
            ("req02_output", "输出文件", lambda: self._choose_triple_output("req02_output")),
        ):
            entry, _button = self._file_row(
                page, row, text, self._triple_path_variables()[key],
                command, key, TRIPLE_LABEL, controls, register=False,
            )
            self._triple_entries[key] = entry
            row += 1
        range_buttons.extend(self._build_triple_range(
            page, row, self._profile_row_mode_vars["自定义SKU"], "导出范围"
        ))
        row += 1

        # ③ 物流数据：标题与 ② 完全同款（纯 Label）。物流常量只在左下角「常量列」
        # 浮窗里填一次，页面上不再重复一份折叠面板（2026-11-28 用户裁决）。
        ttk.Separator(page).grid(row=row, column=0, columnspan=3, sticky="ew", pady=(12, 10))
        row += 1
        ttk.Label(page, text="③ 物流数据", style="Section.TLabel").grid(
            row=row, column=0, columnspan=3, sticky="w", pady=(0, 4)
        )
        row += 1
        for key, text, command in (
            ("req05_target", TARGET_LABELS["物流数据"], lambda: self._choose_triple_path("req05_target")),
            ("req05_output", "输出文件", lambda: self._choose_triple_output("req05_output")),
        ):
            entry, _button = self._file_row(
                page, row, text, self._triple_path_variables()[key],
                command, key, TRIPLE_LABEL, controls, register=False,
            )
            self._triple_entries[key] = entry
            row += 1
        range_buttons.extend(self._build_triple_range(
            page, row, self._profile_row_mode_vars["物流数据"], "导出范围"
        ))
        row += 1

        self._triple_controls = [*range_buttons]
        self._update_chain_final_output()
        return controls

    def _triple_path_variables(self):
        """「一键生成」九个路径框各自绑定的变量，按控件键索引。"""
        return {
            "source": self._profile_path_vars["商品基础数据"]["source"],
            "req02_target": self._profile_path_vars["自定义SKU"]["target"],
            "req02_output": self._profile_path_vars["自定义SKU"]["output"],
            "req05_target": self._profile_path_vars["物流数据"]["target"],
            "req05_output": self._profile_path_vars["物流数据"]["output"],
            "price_target": self._profile_path_vars["获取价格数据"]["target"],
            "ean": self.chain_ean_var,
            "template": self._profile_path_vars["商品基础数据"]["target"],
            "final_output": self.chain_final_output_var,
        }

    def _build_triple_range(self, page, row, variable, text):
        """三块任务各有一行导出范围；返回单选按钮供运行期禁用。"""
        frame = ttk.Frame(page)
        frame.grid(row=row, column=0, columnspan=3, sticky="w", pady=(6, 0))
        ttk.Label(frame, text=text, style="Hint.TLabel").pack(side="left", padx=(0, 8))
        buttons = []
        for value, label in (("Visible", "仅可见行"), ("All", "全部数据行")):
            button = ttk.Radiobutton(
                frame, text=label, value=value, cursor="hand2", variable=variable,
            )
            button.pack(side="left", padx=(0, 12))
            buttons.append(button)
        return buttons

    def _choose_triple_path(self, key):
        """「一键生成」的浏览按钮：按控件键找目标变量与标题。

        source 走这里（它绑「商品基础数据」的 source），选完同步 ①② 的 A 并刷新
        最终输出默认值；其余是三个模板，选完按各自方案补默认输出。
        """
        variable = self._triple_path_variables()[key]
        titles = {
            "source": "选择文件 A",
            "req02_target": "选择文件 B（自定义模板）",
            "req05_target": "选择文件 B（物流模板）",
            "price_target": "选择文件 B（价格模板）",
            "template": "选择文件 D（上架模板）",
        }
        path = filedialog.askopenfilename(
            title=titles.get(key, "选择文件"),
            filetypes=[("Excel 文件", "*.xls;*.xlsx;*.xlsm"), ("所有文件", "*.*")],
            **self._browse_options(variable),
        )
        if not path:
            return
        variable.set(path)
        if key == "source":
            self._triple_source_changed()
            self._update_chain_final_output()
        elif key == "req02_target":
            self._set_default_output("自定义SKU")
        elif key == "req05_target":
            self._set_default_output("物流数据")
        elif key == "template":
            self._set_default_output("商品基础数据")
            self._update_chain_final_output()
        elif key == "price_target":
            self._update_chain_final_output()

    def _choose_triple_output(self, key):
        """① ② 的输出文件：扩展名跟随各自模板，默认 .xls/.xlsx 由 _set_default_output 定。"""
        label = "自定义SKU" if key == "req02_output" else "物流数据"
        variable = self._triple_path_variables()[key]
        target = self._profile_path_vars[label]["target"].get().strip()
        suffix = Path(target).suffix if target else ".xlsx"
        path = filedialog.asksaveasfilename(
            title="选择输出文件",
            defaultextension=suffix or ".xlsx",
            confirmoverwrite=False,
            filetypes=(("Excel 文件", "*.xls;*.xlsx;*.xlsm"), ("所有文件", "*.*")),
            **self._browse_options(variable, save=True),
        )
        if path:
            variable.set(path)

    def _sync_triple_shared_source(self, *, log=False, follow_output=True):
        """「一键生成」只有一行 A：把它覆盖到 ① ② 两个方案的初始数据。

        与合并页同一套语义（覆盖式，不是「为空才跟随」）：本页显示的 A 必须就是
        三个任务实际读的文件。单方案页不调用它，那两页仍各存各的。

        `follow_output=False` 用于「进页 / 开跑」这类程序性同步：只把空值与仍是
        派生值的输出挪到新目录，不动用户手选的输出名。用户主动改 A 时传 True
        （C42：换 A 一律跟随）。
        """
        source = self._profile_path_vars["商品基础数据"]["source"].get()
        changed = []
        self._syncing_shared_source = True
        try:
            for label in ("自定义SKU", "物流数据"):
                variable = self._profile_path_vars[label]["source"]
                if variable.get() != source:
                    variable.set(source)
                    changed.append(label)
        finally:
            self._syncing_shared_source = False
        # 共用 A 换了文件夹时，②③ 的自动输出也要跟着落到新目录（手填的不动）。
        # `dir_only=True`：连带同步只挪目录、不改用户为 ①② 起的输出名。
        for label in changed:
            self._set_default_output(label, force=follow_output, dir_only=True)
        if changed and log and hasattr(self, "log"):
            self._write_log("已按共用文件 A 同步自定义SKU 与物流数据的初始数据。")
        return bool(changed)

    def _triple_source_changed(self):
        """共用 A 改动时同步；离开本页或正在批量还原路径（记忆/配置）时不同步。"""
        if self._active_profile_label != TRIPLE_LABEL or self._applying_paths:
            return
        self._sync_triple_shared_source()

    def _update_chain_final_output(self, *, force=False):
        """按文件 A 目录 + 文件 D 文件名重算链页「输出文件」。

        输出文件的默认目录跟随「文件 A」，而不是文件 D（上架模板）：用户确认
        （C37 追加），与中间产物「沃尔玛价格计算」一样落在文件 A 目录，便于在
        同一文件夹里找到全部产物。C42：换 A 时强制跟随（覆盖手填）；换 D 时只
        跟随仍为派生值的输出。
        """
        current = self.chain_final_output_var.get().strip()
        default_now = self._chain_default_output()
        previous_default = self._last_chain_default
        self._last_chain_default = default_now
        # 老配置里的链页输出同样是旧规则派生值，按派生值对待（C43 兼容）。
        chain_source = self._profile_path_vars["商品基础数据"]["source"].get().strip()
        chain_template = self._profile_path_vars["商品基础数据"]["target"].get().strip()
        legacy_default = legacy_output_path(chain_source, chain_template)
        if (
            current
            and legacy_default
            and not self._same_path(current, default_now)
            and self._same_path(current, legacy_default)
        ):
            current = ""
        # 文件 A 与文件 D（上架模板）都就绪才生成默认名；否则清空，避免先选 A 时
        # 用兜底名占住输出框，导致之后选 D 时因「输出非空」不再更新成模板真名。
        if not default_now:
            if current and (force or self._same_path(current, previous_default)):
                self._set_chain_output_path("")
            return
        value = self._next_output_value(current, default_now, previous_default, force=force)
        if value is not None:
            self._set_chain_output_path(value)

    def _choose_chain_final_output(self):
        """「输出文件」浏览按钮：选择最终输出的保存路径（默认 .xlsx）。"""
        target = self._profile_path_vars["商品基础数据"]["target"].get().strip()
        suffix = Path(target).suffix if target else ".xlsx"
        path = filedialog.asksaveasfilename(
            title="选择输出文件",
            defaultextension=suffix or ".xlsx",
            confirmoverwrite=False,
            filetypes=(("Excel 文件", "*.xlsx"), ("所有文件", "*.*")),
            **self._browse_options(self.chain_final_output_var, save=True),
        )
        if path:
            self.chain_final_output_var.set(path)

    def _choose_chain_ean(self):
        """「文件 C（EAN编码）」浏览按钮：选择 EAN 池文件。"""
        path = filedialog.askopenfilename(
            title="选择文件 C（EAN编码）",
            filetypes=[("Excel 文件", "*.xls;*.xlsx;*.xlsm"), ("所有文件", "*.*")],
            **self._browse_options(self.chain_ean_var),
        )
        if path:
            self.chain_ean_var.set(path)

    def _choose_chain_path(self, kind):
        """「上架全流程」的浏览按钮：A / D 操作「商品基础数据」的变量，
        B（价格模板）操作「获取价格数据」的变量。"""
        if kind == "price_target":
            variable = self._profile_path_vars["获取价格数据"]["target"]
            title = "选择文件 B（价格模板）"
        else:
            variable = self._profile_path_vars["商品基础数据"][kind]
            title = "选择文件 A" if kind == "source" else "选择文件 D（上架模板）"
        path = filedialog.askopenfilename(
            title=title,
            filetypes=[("Excel 文件", "*.xls;*.xlsx;*.xlsm"), ("所有文件", "*.*")],
            **self._browse_options(variable),
        )
        if path:
            variable.set(path)
            if kind == "target":
                self._set_default_output("商品基础数据")
            self._update_chain_final_output()

    def _toggle_combo_constants(self):
        self._combo_constants_expanded = not self._combo_constants_expanded
        self._apply_combo_constants_state()
        self.update_idletasks()
        self._fit_page_viewport()
        if self._combo_constants_expanded and hasattr(self, "page_canvas"):
            # 面板在页面底部，展开后直接滚到底，省掉手动拖动。
            self.page_canvas.yview_moveto(1.0)

    def _apply_combo_constants_state(self):
        if not hasattr(self, "_combo_constants_panel"):
            return
        if self._combo_constants_expanded:
            self._combo_constants_panel.grid(
                row=self._combo_constants_row, column=0, columnspan=3, sticky="ew", pady=(10, 10)
            )
        else:
            self._combo_constants_panel.grid_remove()
        self._update_combo_constants_toggle()

    def _update_combo_constants_toggle(self):
        if not hasattr(self, "_combo_req05_toggle_var"):
            return
        filled = sum(
            bool(variable.get().strip())
            for variable in self._profile_req05_vars["物流数据"].values()
        )
        arrow = "▼" if self._combo_constants_expanded else "▶"
        self._combo_req05_toggle_var.set(f"{arrow} 物流数据 常量列（已填 {filled}/3）")

    def _sync_combo_shared_source(self, *, log=False, follow_output=True):
        """合并页只有一个文件 A：把它覆盖到「物流数据」的初始数据。

        原来两行 A 各自独立、物流那边只在为空时跟随；合成一行后如果还保留
        「仅空时跟随」，用户看到的 A 与 ② 实际读的文件可能不是同一个，所以
        改成覆盖式同步。单方案页不调用它，两个方案在那里仍各存各的。

        `follow_output=False` 用于「进页 / 开跑」这类程序性同步：只把空值与仍是
        派生值的输出挪到新目录。否则仅切到合并页就会把用户为 ② 手选的输出名冲掉，
        A 与模板同目录时派生值还等于模板本身，开跑直接被「输出不能覆盖输入」拦住。
        """
        source = self._profile_path_vars["自定义SKU"]["source"].get()
        target_variable = self._profile_path_vars["物流数据"]["source"]
        if target_variable.get() == source:
            return False
        self._syncing_shared_source = True
        try:
            target_variable.set(source)
        finally:
            self._syncing_shared_source = False
        self._set_default_output("物流数据", force=follow_output, dir_only=True)
        if log and hasattr(self, "log"):
            self._write_log("已按共用文件 A 同步物流数据的初始数据。")
        return True

    def _combo_source_changed(self):
        """共用 A 改动时同步；单方案页保持两个方案各自独立。"""
        if self._active_profile_label != COMBO_LABEL:
            return
        self._sync_combo_shared_source()

    def _choose_combo_path(self, label, kind):
        """合并页的浏览按钮：操作指定方案的变量，而不是当前页面的变量。"""
        path_vars = self._profile_path_vars[label]
        variable = path_vars[kind]
        if kind == "output":
            target = path_vars["target"].get().strip()
            require_xlsx = label == "物流数据"
            extension = Path(target).suffix if (require_xlsx and target) else ".xlsx"
            filetypes = (("Excel 文件", "*.xlsx"),) if require_xlsx else (
                ("Excel 文件", "*.xls;*.xlsx;*.xlsm"), ("所有文件", "*.*")
            )
            path = filedialog.asksaveasfilename(
                title="选择输出文件",
                defaultextension=extension,
                confirmoverwrite=False,
                filetypes=filetypes,
                **self._browse_options(variable, save=True),
            )
            if path and require_xlsx and Path(path).suffix.lower() != ".xlsx":
                MessageDialog.showwarning("输出格式不支持", "物流数据的输出文件必须使用 .xlsx 格式。", parent=self)
                return
        else:
            path = filedialog.askopenfilename(
                title="选择文件 A" if kind == "source" else "选择文件 B",
                filetypes=[("Excel 文件", "*.xls;*.xlsx;*.xlsm"), ("所有文件", "*.*")],
                **self._browse_options(variable),
            )
        if path:
            variable.set(path)
            if kind in {"source", "target"}:
                self._set_default_output(label)
                if kind == "source":
                    self._sync_combo_shared_source()

    def _file_row(self, parent, row, label, variable, command, kind, profile_label, controls, register=True):
        label_options = {"textvariable": label} if isinstance(label, tk.Variable) else {"text": label}
        ttk.Label(parent, **label_options).grid(row=row, column=0, sticky="w", padx=(0, 18), pady=6)
        entry = ttk.Entry(parent, textvariable=variable, width=12,
                          font=TYPO["body"], foreground=PALETTE["text"])
        entry.grid(row=row, column=1, sticky="ew", pady=6)
        entry.xview_moveto(1)
        button = ttk.Button(parent, text="浏览...", command=command, cursor="hand2")
        button.grid(row=row, column=2, padx=(10, 0), pady=6)
        if register:
            self._profile_path_entries[profile_label][kind] = entry
        if kind == "output":
            # 必须把该行自己的变量传进去：链页的输出框绑的是
            # chain_final_output_var，用 self.output_var 会打开另一个文件的位置。
            entry.bind(
                "<Double-Button-1>",
                lambda event, v=variable: self._open_output_from_entry(v, event),
            )
        if windnd is not None:
            try:
                windnd.hook_dropfiles(
                    entry,
                    func=lambda paths, v=variable, k=kind, p=profile_label: self.after(
                        0, self._handle_drop_paths, paths, v, k, p
                    ),
                    force_unicode=True,
                )
            # windnd uses a process-wide hook counter and raises TypeError
            # (from an invalid string raise) after its internal limit. Drag
            # and drop is optional, so a failed hook must not block the UI.
            except (OSError, RuntimeError, TypeError):
                pass
        controls.extend((entry, button))
        return entry, button

    def _scroll_constants(self, event, canvas):
        """滚轮滚指定常量画布：主线面板与链页两组的滚动区各有各的画布。"""
        if event.delta:
            canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")
        return "break"

    def _scroll_mainline_constants(self, event):
        return self._scroll_constants(event, self.mainline_constants_canvas)

    def _pass_constant_mousewheel(self, _event):
        return None

    def _show_field_tip(self, event, text):
        self._hide_field_tip()
        tip = tk.Toplevel(self)
        tip.transient(self)
        tip.wm_overrideredirect(True)
        tip.configure(bg=PALETTE["heading"])
        tk.Label(
            tip,
            text=text,
            justify="left",
            bg=PALETTE["heading"],
            fg=PALETTE["surface"],
            font=TYPO["body"],
            padx=10,
            pady=7,
        ).pack()
        tip.geometry(f"+{event.x_root + 12}+{event.y_root + 16}")
        tip.lift()
        self._field_tip = tip

    def _hide_field_tip(self, _event=None):
        if self._field_tip is not None:
            try:
                self._field_tip.destroy()
            except tk.TclError:
                pass
            self._field_tip = None

    def _run_from_shortcut(self, _event=None):
        if not self.running:
            self.run_mapping()
        return "break"

    def _copy_log_selection(self, _event=None):
        try:
            selected = self.log.get("sel.first", "sel.last")
        except tk.TclError:
            return "break"
        self.clipboard_clear()
        self.clipboard_append(selected)
        return "break"

    def _constants_panels(self):
        return {
            # 上架全流程复用两组常量：面板里商品基础数据在上、上传价格数据在下。
            CHAIN_LABEL: getattr(self, "chain_constants_panel", None),
            # 一键生成是三组（22 + 4 + 3），同一块画布里滚动查看。
            TRIPLE_LABEL: getattr(self, "triple_constants_panel", None),
            "商品基础数据": getattr(self, "mainline_constants_panel", None),
            "上传价格数据": getattr(self, "req04_constants_panel", None),
            "物流数据": getattr(self, "req05_panel", None),
        }

    def _constants_count_vars(self):
        return {
            CHAIN_LABEL: self.chain_constants_count_var,
            TRIPLE_LABEL: self.triple_constants_count_var,
            "商品基础数据": self.mainline_constants_count_var,
            "上传价格数据": self.req04_constants_count_var,
            "物流数据": self.req05_constants_count_var,
        }

    def _select_constants_panel(self, label):
        """把当前方案的面板放到常量列弹窗里；该方案没有常量时返回 False。"""
        panels = self._constants_panels()
        target = panels.get(label)
        if target is None:
            return False
        for panel in panels.values():
            if panel is not None and panel is not target:
                panel.place_forget()
        target.place(in_=self.constants_host, x=0, y=0, relwidth=1, relheight=1)
        target.lift()
        # 链页两组内容高于窗口，只能靠内部滚动看全。每次切到它都回到顶部：
        # 否则上次滚到底、关掉再打开会直接停在中段，看着像上半部分丢了。
        if target is getattr(self, "chain_constants_panel", None):
            self.chain_constants_canvas.yview_moveto(0.0)
        elif target is getattr(self, "triple_constants_panel", None):
            self.triple_constants_canvas.yview_moveto(0.0)
        self.constants_count_label.configure(textvariable=self._constants_count_vars()[label])
        self.constants_window.set_size(*CONSTANTS_WINDOW_SIZE[label])
        self.constants_window.set_title(f"常量列 — {label}")
        return True

    def _constants_view_active(self, label=None):
        """常量列弹窗是否正开着并显示指定方案（用于按钮的「待填」高亮判定）。"""
        if not hasattr(self, "constants_window"):
            return False
        if label is not None and self._active_profile_label != label:
            return False
        return self.constants_window.is_open()

    def _refresh_constants_attention(self):
        for updater in (
            self._update_mainline_constants_count,
            self._update_req04_constants_count,
            self._update_req05_constants_count,
        ):
            updater()

    def _toggle_detail(self, mode):
        """工具条按钮：同一个按钮再点一次就收起，× 关闭也只是隐藏。

        两个窗口位置相同，同时打开必然互相遮挡，因此互斥：打开一个就收起另一个。
        """
        if not hasattr(self, "log_window"):
            return
        if mode == "log":
            self.constants_window.hide()
            self.log_window.toggle()
            if self.log_window.is_open():
                self.log.see("end")
        else:
            if not self._select_constants_panel(self._active_profile_label):
                return
            self.log_window.hide()
            self.constants_window.toggle()
        self._refresh_constants_attention()

    def _auto_show_log(self):
        """校验失败或运行出错时把处理记录提到眼前；正常流程不自动弹。"""
        if getattr(self, "_closing", False) or not hasattr(self, "log_window"):
            return
        self.constants_window.hide()
        self.log_window.show()
        self.log.see("end")

    def _sync_detail_windows(self, label):
        """切页时同步工具条按钮与常量列弹窗的内容。"""
        if not hasattr(self, "constants_window"):
            return
        has_constants = self._select_constants_panel(label)
        button = self.mainline_constants_view_button
        count_label = self.mainline_constants_count_label
        if has_constants:
            if not button.winfo_manager():
                button.pack(side="left", padx=(0, 8), before=self.mainline_log_view_button)
            if not count_label.winfo_manager():
                count_label.pack(side="left", padx=(0, 12))
            # 计数跟着当前方案走：链页是「基础 + 价格」两组分开的计数，物流页是
            # 3 项。固定挂主线的 22 项会让这几页显示另一套数字。
            count_label.configure(textvariable=self._constants_count_vars()[label])
        else:
            button.pack_forget()
            count_label.pack_forget()
            self.constants_window.hide()
        self._refresh_constants_attention()

    def _show_profile_page(self, label):
        if self.running and label != self._active_profile_label:
            return False
        self._activate_profile_vars(label)
        if label == COMBO_LABEL:
            # 进合并页先把两条 A 拉齐；确实改过值时在处理记录里留一行。
            # 进页同步不动用户手选的输出名（只跟随空值与派生值）。
            self._sync_combo_shared_source(log=True, follow_output=False)
        # 链页/一键生成的输出文件不在这里重算：A、D 的变量 trace 已经负责
        # （`_source_changed` / `_target_changed`）。进页重算会把用户刚临时改过的
        # 输出名又冲回默认值，与「只在输入变化时跟随」不符。
        if label == COMBO_LABEL and hasattr(self, "_combo_constants_panel"):
            self._apply_combo_constants_state()
        if hasattr(self, "page_canvas"):
            self.page_canvas.yview_moveto(0)
        if hasattr(self, "row_mode_buttons"):
            for button in self.row_mode_buttons:
                button.configure(variable=self.row_mode_var)
            self._update_row_mode_controls()
        if hasattr(self, "_profile_pages"):
            self._profile_pages[label].tkraise()
            self.file_controls = self._profile_file_controls[label]
        self._sync_detail_windows(label)
        if hasattr(self, "open_output_button"):
            self.last_output = self._profile_last_outputs[label]
            state = "normal" if self.last_output is not None else "disabled"
            self.open_output_button.configure(state=state)
        self._apply_row_mode_row(label)
        if hasattr(self, "status_label") and not self.running:
            self._refresh_ready_status()
        return True

    def _apply_row_mode_row(self, label):
        """合并页与链页自带导出范围，底部的全局导出范围只服务五个单方案页。"""
        if not hasattr(self, "row_mode_heading"):
            return
        if label in (COMBO_LABEL, CHAIN_LABEL, TRIPLE_LABEL):
            self.row_mode_heading.pack_forget()
            self.row_mode_options.pack_forget()
        else:
            if not self.row_mode_heading.winfo_manager():
                self.row_mode_heading.pack(anchor="w", pady=(18, 4), before=self.log_toolbar)
            if not self.row_mode_options.winfo_manager():
                self.row_mode_options.pack(fill="x", before=self.log_toolbar)
        # 全局导出范围的显隐会改变可用高度，必须在显隐之后重算视口。
        self._fit_page_viewport()

    def _update_row_mode_controls(self):
        if not hasattr(self, "row_mode_buttons"):
            return
        locked = self.running
        for button in self.row_mode_buttons:
            button.configure(state="disabled" if locked else "normal")

    def _on_profile_selected(self, _event=None):
        self._on_profile_var_changed()

    def _on_profile_var_changed(self, *_):
        if self._profile_change_guard:
            return
        requested = self.profile_var.get()
        previous = self._active_profile_label
        if requested not in ALL_PROFILE_LABELS or (self.running and requested != previous):
            self._profile_change_guard = True
            try:
                self.profile_var.set(previous)
            finally:
                self._profile_change_guard = False
            return
        if self._show_profile_page(requested) and requested != previous:
            self._paths_dirty = True

    def _profile_label_for_target(self, target):
        if not isinstance(target, str):
            return None
        target_norm = target.strip().replace("/", "\\").lower()
        if target_norm.rsplit("\\", 1)[-1] == "xpy沃尔玛价格计算.xls":
            return "获取价格数据"
        if target_norm.endswith("\\02\\b模板.xls") or "\\02\\b模板.xls" in target_norm:
            return "自定义SKU"
        if "\\04\\" in target_norm and target_norm.rsplit("\\", 1)[-1].startswith("b模板"):
            return "上传价格数据"
        if "\\01\\" in target_norm and target_norm.rsplit("\\", 1)[-1].startswith("b模板"):
            return "商品基础数据"
        if "\\05\\" in target_norm and target_norm.rsplit("\\", 1)[-1].startswith("模板b"):
            return "物流数据"
        return None

    def _parse_drop_paths(self, data):
        if isinstance(data, (list, tuple)):
            return [Path(os.fsdecode(item)) for item in data if item]
        text = str(data or "").strip()
        if not text:
            return []
        # Tcl 的 splitlist 把反斜杠当转义符：直接喂 Windows 路径会把 `\t` 解成
        # 制表符、`\U` 解成 `U`，得到一条不存在的路径。带反斜杠或本身已存在的
        # 路径一律按单条处理；只有「多文件」形态（带空格、可能是 `{..} {..}`）
        # 才交给 splitlist。
        # 单条被 Tcl 包成 `{C:\My Files\a.xls}` 时先脱一层大括号，否则大括号会
        # 留在文件名里、扩展名变成 `.xls}`，被「文件类型不支持」拒掉。
        if text.count("{") == 1 and text.count("}") == 1 and text.startswith("{") and text.endswith("}"):
            text = text[1:-1].strip()
        if "\\" in text or Path(text).exists():
            return [Path(text)]
        try:
            items = self.tk.splitlist(text)
        except (tk.TclError, TypeError, ValueError):
            return []
        return [Path(item) for item in items if str(item).strip()]

    def _handle_drop(self, event, variable, kind, profile_label=None):
        return self._handle_drop_paths(getattr(event, "data", ""), variable, kind, profile_label)

    def _handle_drop_paths(self, data, variable, kind, profile_label=None):
        if self.running:
            return "break"
        paths = self._parse_drop_paths(data)
        if len(paths) != 1:
            MessageDialog.showwarning("无法导入", "请每次只拖入一个 Excel 文件。", parent=self)
            return "break"
        path = paths[0]
        if path.suffix.lower() not in {".xls", ".xlsx", ".xlsm"}:
            MessageDialog.showwarning("文件类型不支持", "请选择 .xls、.xlsx 或 .xlsm 文件。", parent=self)
            return "break"
        if kind != "output" and not path.is_file():
            MessageDialog.showwarning("文件不存在", "拖入的 Excel 文件不存在。", parent=self)
            return "break"
        profile_label = profile_label or self._active_profile_label
        if kind == "output" and profile_label == "获取价格数据" and path.suffix.lower() != ".xls":
            MessageDialog.showwarning("输出格式不支持", "获取价格数据的输出文件必须使用 .xls 格式。", parent=self)
            return "break"
        if kind == "output" and profile_label in {"上传价格数据", "物流数据"}:
            target = self._profile_path_vars[profile_label]["target"].get().strip()
            if target and path.suffix.lower() != Path(target).suffix.lower():
                MessageDialog.showwarning("输出格式不支持", f"{profile_label}的输出扩展名必须跟随文件 B。", parent=self)
                return "break"
        if kind == "target":
            # 合并页第 ② 区块拖入物流模板时不要弹「切换方案」：那会把用户
            # 从合并页带走，正在配置的两个区块随即被替换掉。
            if not (
                self._active_profile_label == COMBO_LABEL
                and profile_label in {"自定义SKU", "物流数据"}
            ):
                profile_label = self._resolve_target_profile(path, profile_label)
            variable = self._profile_path_vars[profile_label]["target"]
        variable.set(str(path))
        if kind in {"source", "target"}:
            self._set_default_output(profile_label)
        if kind == "source" and self._active_profile_label == TRIPLE_LABEL:
            # 拖入「一键生成」的共用 A 后同步另外两个方案的 A。
            self._triple_source_changed()
        return "break"

    def _browse_options(self, variable, save=False):
        options = {"parent": self}
        for value in (variable.get(), self.target_var.get(), self.source_var.get()):
            if not value.strip():
                continue
            try:
                path = Path(value.strip()).absolute()
                directory = path if path.is_dir() else path.parent
                for candidate in (directory, *directory.parents):
                    if candidate.is_dir():
                        options["initialdir"] = str(candidate)
                        break
                if "initialdir" in options:
                    break
            except (OSError, ValueError):
                continue
        if save and variable.get().strip():
            options["initialfile"] = Path(variable.get().strip()).name
        return options

    def _open_output_location(self):
        if self.running or self.last_output is None:
            return
        try:
            if not self.last_output.is_file():
                MessageDialog.showwarning("输出文件不存在", "输出文件已移动或删除。", parent=self)
                return
            os.startfile(str(self.last_output.parent))
        except OSError as exc:
            MessageDialog.showerror("无法打开输出位置", str(exc), parent=self)

    def _open_output_from_entry(self, variable=None, _event=None):
        """双击「输出文件」框打开它所指向文件所在的文件夹。

        取值必须来自**被双击的那一行自己绑定的变量**：链页（上架全流程）的输出框
        绑的是 `chain_final_output_var`，而 `self.output_var` 永远指向当前激活方案的
        输出，用错就会打开另一个文件的位置（用户看到的是「双击没反应」或打开了
        别的文件）。未传变量时退回 `self.output_var`，保持单方案页的旧行为。
        """
        if self.running:
            return "break"
        # 未传变量（旧调用）或误传了事件对象时，退回当前方案的输出。
        variable = variable if hasattr(variable, "get") else self.output_var
        try:
            candidate = Path(variable.get().strip()).resolve()
        except (OSError, ValueError):
            return "break"
        if candidate.is_file():
            self.last_output = candidate
            # 记进本方案自己的「上次输出」并放行工具条按钮：双击打开过文件之后，
            # 切页再回来按钮又变灰、`last_output` 被清空，用户会以为刚打开的文件
            # 丢了（实际上只是状态没记）。
            self._profile_last_outputs[self._active_profile_label] = candidate
            if hasattr(self, "open_output_button"):
                self.open_output_button.configure(state="normal")
            self._open_output_location()
        return "break"

    def _choose_source(self):
        path = filedialog.askopenfilename(
            title="选择文件 A",
            filetypes=[("Excel 文件", "*.xls;*.xlsx;*.xlsm"), ("所有文件", "*.*")],
            **self._browse_options(self.source_var),
        )
        if path:
            self.source_var.set(path)
            self._set_default_output()

    def _choose_target(self):
        path = filedialog.askopenfilename(
            title="选择文件 B",
            filetypes=[("Excel 文件", "*.xlsx;*.xlsm;*.xls"), ("所有文件", "*.*")],
            **self._browse_options(self.target_var),
        )
        if path:
            profile_label = self._resolve_target_profile(Path(path), self._active_profile_label)
            self._profile_path_vars[profile_label]["target"].set(path)
            self._set_default_output(profile_label)

    def _choose_output(self):
        target = self.target_var.get().strip()
        is_req03 = self._active_profile_label == "获取价格数据"
        is_req04 = self._active_profile_label == "上传价格数据"
        is_req05 = self._active_profile_label == "物流数据"
        default_extension = Path(target).suffix if (is_req04 or is_req05) and target else (".xls" if is_req03 else ".xlsx")
        filetypes = (("Excel 97-2003 工作簿", "*.xls"), ("所有文件", "*.*")) if is_req03 else (
            ("Excel 文件", "*.xls;*.xlsx;*.xlsm"), ("所有文件", "*.*")
        )
        path = filedialog.asksaveasfilename(
            title="选择输出文件",
            defaultextension=default_extension,
            confirmoverwrite=False,
            filetypes=filetypes,
            **self._browse_options(self.output_var, save=True),
        )
        if path:
            self.output_var.set(path)

    def _choose_existing_output_mode(self, output):
        if self._active_profile_label == "上传价格数据":
            return OutputModeDialog.ask(self, output.name, self._active_profile_label)
        return OutputModeDialog.ask(self, output.name)

    def _set_output_action(self, profile_label, output_mode, completed=False, output_exists=True):
        if not output_exists:
            action = "已生成" if completed else "将生成"
        elif output_mode == "AppendExisting":
            action = "已继续写入" if completed else "将继续写入"
        elif output_mode == "Replace":
            action = "已替换" if completed else "将替换"
        else:
            action = ""
        suffix = f"（{action}）" if action else ""
        self._profile_output_labels[profile_label].set("输出文件" + suffix)

    def _effective_output_path(self, output, target):
        if output.suffix or not target.suffix:
            return output
        return output.with_name(output.name + target.suffix)

    def _chain_output_path_for(self, template):
        """链页最终输出的实际路径：裸文件名补上「文件 D」的扩展名，并写回界面。

        第④步按「路径存在」打开输出文件；若框里只有不带扩展名的名字，前三个
        过程写出的实际文件是 `<名字>.<D 的扩展名>`，第④步却拿 `<名字>` 去找，
        必然报「输出文件不存在」——而那时前面几步已经跑完了。开跑前统一成真实
        路径，四步与「上次输出」用的才是同一个文件。
        """
        raw = self.chain_final_output_var.get().strip()
        if not raw:
            return None
        path = Path(raw)
        if not path.suffix and template is not None and template.suffix:
            path = path.with_name(path.name + template.suffix)
            if str(path) != raw:
                self._set_chain_output_path(str(path))
        return path

    def _target_changed(self, profile_label):
        """文件 B 变化：输出仍是派生值时才跟着改名（C37 的自动语义）。"""
        if self._applying_paths or self.running or self._normalizing_paths:
            return
        self._set_default_output(profile_label)
        if profile_label == "商品基础数据":
            # 链页的最终输出用的是文件 D（商品基础数据的 target），同样只跟随派生值。
            self._update_chain_final_output()

    def _source_changed(self, profile_label):
        """文件 A 变化：输出目录强制跟随新 A，覆盖临时手填的输出名（C42）。

        只改 A（不换模板）时，输出名不变、目录要跟着走——否则换到新批次目录
        （如 011/1128）后，输出仍指向上一个批次，会把结果写进旧文件夹。
        """
        if self._applying_paths or self.running or self._normalizing_paths or self._syncing_shared_source:
            return
        self._set_default_output(profile_label, force=True)
        if profile_label == "商品基础数据":
            self._update_chain_final_output(force=True)

    @staticmethod
    def _same_path(left, right):
        """两个路径是否指向同一个位置（不访问磁盘）。

        Windows 路径大小写不敏感，`..`、盘符大小写、短路径都会让字符串不同。
        C42 之前用原字符串比较，`Path.resolve()` 写回的值与派生值字符串不一致时
        会被误判成「用户手填」，换 A / 切店铺后输出就不再跟随。
        """
        if not left or not right:
            return False
        try:
            return os.path.normcase(os.path.abspath(str(left))) == os.path.normcase(
                os.path.abspath(str(right))
            )
        except (OSError, ValueError):
            return str(left) == str(right)

    def _set_output_path(self, profile_label, value):
        """程序性写入输出框（不再有手填/自动标记，只是单纯赋值）。"""
        self._profile_path_vars[profile_label]["output"].set(value)

    def _set_chain_output_path(self, value):
        """链页「输出文件」的程序性写入。"""
        self.chain_final_output_var.set(value)

    def _derived_output_path(self, source, target):
        """派生默认输出：「文件 A 目录 + <模板主名>_已填充<扩展名>」（C43）。

        以前是与模板完全同名，于是 A 与模板同目录时派生值正好等于模板本身，开跑
        被「输出不能覆盖输入」拦下；当时的补法（C42）是撞上了才改名，仍要靠一次
        路径比较来兜。改成一律带后缀后，这种重合在结构上就不存在了，判断随之
        删除。用户手选/手填的输出撞上输入仍照 C37 拦截，不受这里影响。
        """
        return str(Path(source).parent / filled_output_name(target))

    def _default_output_for(self, profile_label):
        """按当前的文件 A / 文件 B 算出该方案的默认输出路径；缺任一项返回空串。"""
        path_vars = self._profile_path_vars[profile_label]
        source = path_vars["source"].get().strip()
        target = path_vars["target"].get().strip()
        if not source or not target:
            return ""
        # 输出默认命名 = 模板（文件 B）主文件名 + 「_已填充」+ 扩展名；目录跟随文件 A。
        return self._derived_output_path(source, target)

    def _chain_default_output(self):
        """链页最终输出的默认路径：文件 D 的主名 + 「_已填充」+ 扩展名，落在 A 目录。"""
        source = self._profile_path_vars["商品基础数据"]["source"].get().strip()
        template = self._profile_path_vars["商品基础数据"]["target"].get().strip()
        if not source or not template:
            return ""
        return self._derived_output_path(source, template)

    def _remember_default_outputs(self):
        """记下当前 A/B 组合派生出的默认值，供「当前输出是否仍是派生值」判断。"""
        for label in PROFILE_LABELS:
            self._last_default_output[label] = self._default_output_for(label)
        self._last_chain_default = self._chain_default_output()

    def _next_output_value(self, current, default_now, previous_default, *, force, dir_only=False):
        """输出框该变成什么；返回 None 表示保持原值。

        1. 空值或仍是上一次的派生值 → 完全跟随（名字与目录一起重算）。
        2. 用户手选的名字 + `force` + `dir_only=False`（用户直接改本方案的 A）→
           完全覆盖（C42）。
        3. 用户手选的名字 + `force` + `dir_only=True`（合并页/一键生成把共用 A
           连带同步到另一方案）→ **只跟随目录**，名字保留。连带写入不是用户改
           那个方案的 A，冲掉他为该方案单独起的名字没有依据。
        4. 用户手选的名字 + 非 `force`（换文件 B）→ 不动（C37）。
        """
        if self._same_path(default_now, current):
            return None
        if not current or self._same_path(current, previous_default):
            return default_now
        if not force:
            return None
        if not dir_only:
            return default_now
        moved = str(Path(default_now).parent / Path(current).name)
        return None if self._same_path(moved, current) else moved

    def _set_default_output(self, profile_label=None, *, force=False, dir_only=False):
        """按「A 目录 + B 文件名」重算输出。

        `force=True`（换文件 A / 切店铺）：无条件覆盖，包括用户临时手填的名字；
        `dir_only=True` 时只把目录挪到新 A 目录，名字保留（连带同步用）。
        `force=False`（换文件 B）：只在当前值为空、或仍是上一次的派生值时改名；
        用户手选/手填的输出位置保留（C37）。
        文件 A 或文件 B 未就绪时：强制场景清空输出，否则保留原值。
        """
        profile_label = profile_label or self._active_profile_label
        path_vars = self._profile_path_vars[profile_label]
        current = path_vars["output"].get().strip()
        default_now = self._default_output_for(profile_label)
        previous_default = self._last_default_output.get(profile_label, "")
        self._last_default_output[profile_label] = default_now
        # 老配置里存的输出可能是旧规则派生值（模板名本身）。它是程序写的，不是用户
        # 手填的，按派生值对待——否则升级后换模板不再跟随（C43 兼容）。
        legacy_default = legacy_output_path(
            path_vars["source"].get().strip(), path_vars["target"].get().strip()
        )
        if (
            current
            and legacy_default
            and not self._same_path(current, default_now)
            and self._same_path(current, legacy_default)
        ):
            current = ""
        if not default_now:
            if current and (force or self._same_path(current, previous_default)):
                self._set_output_path(profile_label, "")
            return
        value = self._next_output_value(
            current, default_now, previous_default, force=force, dir_only=dir_only
        )
        if value is not None:
            self._set_output_path(profile_label, value)

    def _resolve_target_profile(self, path, current_label):
        suggested = self._profile_label_for_target(str(path))
        if suggested and suggested != current_label:
            should_switch = messagebox.askyesno(
                "切换方案",
                f"该目标文件看起来属于“{suggested}”。是否切换到对应页面？",
                parent=self,
            )
            if should_switch:
                self._show_profile_page(suggested)
                self._paths_dirty = True
                return suggested
        return current_label

    def _write_log(self, text, prefix=""):
        # 标记按正文判定：并行任务的前缀不应改变「错误 / 警告」的着色。
        if text.startswith(("错误：", "失败阶段：")):
            message_tag = "error"
        elif text.startswith("警告："):
            message_tag = "warning"
        elif text.startswith("跳过："):
            message_tag = "muted"
        elif text.startswith(("映射完成", "处理完成", "输出文件：")):
            message_tag = "success"
        else:
            message_tag = None
        self.log.configure(state="normal")
        self.log.insert("end", f"{datetime.now():%H:%M:%S}  ", "timestamp")
        self.log.insert("end", prefix + text, message_tag or ())
        self.log.insert("end", "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _set_busy_ui(self, *, parallel=False):
        """进入运行态：禁用所有输入控件，启动不确定进度条。"""
        if parallel:
            self.status_var.set(f"正在并行处理 {len(self._jobs)} 个任务...")
        elif self._active_profile_label == CHAIN_LABEL:
            self.status_var.set("正在顺序处理四个过程...")
        else:
            self.status_var.set("正在处理...")
        self.open_output_button.configure(state="disabled")
        self.summary_var.set("正在生成输出文件...")
        self.status_label.configure(style="Hint.TLabel")
        self.progress.start(12)
        self.running = True
        self._batch_started_at = datetime.now()
        self._excel_runs_started = 0
        self.run_button.configure(state="disabled", text="正在填充...")
        for control in self.all_file_controls:
            control.configure(state="disabled")
        for control in self._combo_controls:
            control.configure(state="disabled")
        for control in self._chain_controls:
            control.configure(state="disabled")
        for control in self._triple_controls:
            control.configure(state="disabled")
        for control in self.req05_controls:
            control.configure(state="disabled")
        for control in self.req04_constant_controls:
            control.configure(state="disabled")
        for control in self.mainline_constant_controls:
            control.configure(state="disabled")
        for control in self.chain_constant_controls:
            control.configure(state="disabled")
        for control in self.triple_constant_controls:
            control.configure(state="disabled")
        # 「处理记录」运行中保持可用：日志已移入弹窗，用户需要能边跑边看。
        self.mainline_constants_view_button.configure(state="disabled")
        self.profile_combo.configure(state="disabled")
        self._refresh_memory_controls()
        for button in self.row_mode_buttons:
            button.configure(state="disabled")

    def _restore_idle_ui(self):
        """退出运行态：恢复所有输入控件。并行任务需等两个都结束再调用。"""
        self.running = False
        self.progress.stop()
        self.progress.configure(value=0)
        self.run_button.configure(state="normal", text="开始填充")
        for control in self.all_file_controls:
            control.configure(state="normal")
        for control in self._combo_controls:
            control.configure(state="normal")
        for control in self._chain_controls:
            control.configure(state="normal")
        for control in self._triple_controls:
            control.configure(state="normal")
        for control in self.req05_controls:
            control.configure(state="normal")
        for control in self.req04_constant_controls:
            control.configure(state="normal")
        for control in self.mainline_constant_controls:
            control.configure(state="normal")
        for control in self.chain_constant_controls:
            control.configure(state="normal")
        for control in self.triple_constant_controls:
            control.configure(state="normal")
        self.mainline_constants_view_button.configure(state="normal")
        self.profile_combo.configure(state="readonly")
        self._refresh_memory_controls()
        self._update_row_mode_controls()
        # 整批任务已结束（并行页要等所有任务都结束才走到这里），清掉 Excel 残留。
        self._sweep_excel_leftovers()

    def run_mapping(self):
        if self.running:
            return
        if self._active_profile_label == COMBO_LABEL:
            self._run_parallel_mapping()
            return
        if self._active_profile_label == CHAIN_LABEL:
            self._run_chain_mapping()
            return
        if self._active_profile_label == TRIPLE_LABEL:
            self._run_triple_mapping()
            return
        # Explorer's "Copy as path" includes quotes; the file picker does not.
        # Normalize the actual bound variables before saving or validating them.
        # 这段只去掉引号/空白，不算「换了 A 或 B」：用 `_normalizing_paths` 挡住
        # 输出重算，否则开跑时会把用户刚选好的输出名冲回派生值。
        self._normalizing_paths = True
        try:
            for variable in self._path_vars.values():
                value = variable.get().strip()
                if len(value) >= 2 and value.startswith('"') and value.endswith('"'):
                    value = value[1:-1].strip()
                if value != variable.get():
                    variable.set(value)
        finally:
            self._normalizing_paths = False
        if self._active_profile_label == "物流数据":
            for variable in self._profile_req05_vars["物流数据"].values():
                variable.set(variable.get().strip())
        elif self._active_profile_label == "商品基础数据":
            for variable in self._mainline_constant_vars.values():
                variable.set(variable.get().strip())
        self._save_paths()
        source = Path(self.source_var.get().strip())
        target = Path(self.target_var.get().strip())
        output = Path(self.output_var.get().strip())
        invalid_inputs = []
        for label, path, variable in (
            (SOURCE_LABEL, source, self.source_var),
            (TARGET_LABELS[self._active_profile_label], target, self.target_var),
        ):
            try:
                if not variable.get():
                    reason = "未填写路径"
                elif path.is_file():
                    continue
                elif path.is_dir():
                    reason = "该路径是文件夹，请填写完整文件名和扩展名"
                elif not path.parent.is_dir():
                    reason = "所在文件夹不存在或无法访问"
                else:
                    reason = "该文件不存在或无法访问，请核对文件名和扩展名"
            except (OSError, ValueError) as exc:
                reason = f"无法检查路径：{exc}"
            # repr exposes invisible characters while keeping Chinese readable.
            invalid_inputs.append(f"{label}：{reason}\n输入路径：{variable.get()!r}")
        if invalid_inputs:
            detail = "\n\n".join(invalid_inputs)
            self._write_log("路径校验失败：\n" + detail)
            MessageDialog.showwarning("缺少文件", detail, parent=self)
            # 校验失败是用户最需要看细节的时候：把处理记录提到眼前。
            self._auto_show_log()
            return
        if not self.output_var.get().strip():
            MessageDialog.showwarning("缺少输出路径", "请选择输出文件路径。", parent=self)
            return
        effective_output = self._effective_output_path(output, target)
        if self._active_profile_label == "获取价格数据" and effective_output.suffix.lower() != ".xls":
            MessageDialog.showwarning("输出格式不支持", "获取价格数据的输出文件必须使用 .xls 格式。", parent=self)
            return
        if self._active_profile_label == "上传价格数据" and effective_output.suffix.lower() != target.suffix.lower():
            MessageDialog.showwarning("输出格式不支持", "上传价格数据的输出扩展名必须跟随文件 B。", parent=self)
            return
        if self._active_profile_label == "物流数据":
            if target.suffix.lower() != ".xlsx" or effective_output.suffix.lower() != ".xlsx":
                MessageDialog.showwarning("输出格式不支持", "物流数据的文件 B 和输出必须使用 .xlsx 格式。", parent=self)
                return
        if effective_output.resolve() in (target.resolve(), source.resolve()):
            # 默认输出已带「_已填充」后缀，不会与 A/B 重名（C43）；这里拦的是用户手填
            # 的名字恰好指到某个输入文件。错误必须让人看见，所以文案直接给处置办法。
            MessageDialog.showwarning(
                "输出路径无效",
                "输出文件不能覆盖文件 A 或文件 B。\n"
                "这个文件名是你填写的（默认名带「_已填充」后缀，不会与输入重名），"
                "请把「输出文件」改成另一个文件名后重试。",
                parent=self,
            )
            return
        if effective_output.exists() and not effective_output.is_file():
            MessageDialog.showwarning("输出路径无效", "输出路径必须是 Excel 文件，不能是文件夹。", parent=self)
            return
        output_exists = effective_output.is_file()
        output_mode = "Replace"
        if output_exists:
            output_mode = self._choose_existing_output_mode(effective_output)
            if output_mode is None:
                return
        self._set_output_action(self._active_profile_label, output_mode, output_exists=output_exists)
        self.last_output = None
        self._profile_last_outputs[self._active_profile_label] = None
        self._set_busy_ui()
        row_mode = self.row_mode_var.get()
        self._write_log(f"开始处理：{source.name} -> {target.name}")
        self._write_log("导出范围：" + ("仅可见行" if row_mode == "Visible" else "全部数据行（包含隐藏行）"))
        profile = PROFILE_LABELS.get(self.profile_var.get(), "Mainline")
        self._write_log("映射方案：" + self.profile_var.get())
        output_action = (
            "在现有输出中继续写入"
            if output_mode == "AppendExisting"
            else ("替换现有输出" if output_exists else "生成新输出")
        )
        self._write_log("输出处理：" + output_action)
        worker_kwargs = {"output_exists": output_exists}
        if profile == "Req05":
            worker_kwargs.update({
                "shipping_template_id": self.shipping_template_var.get().strip(),
                "fulfillment_center_id": self.fulfillment_center_var.get().strip(),
                "action_type": self.action_type_var.get().strip(),
            })
        elif profile == "Req04":
            worker_kwargs["req04_unit_constants"] = {
                key: variable.get().strip()
                for key, variable in self._req04_unit_vars.items()
            }
        elif profile == "Mainline":
            worker_kwargs["mainline_constants"] = {
                key: variable.get().strip()
                for key, variable in self._mainline_constant_vars.items()
            }
        try:
            threading.Thread(
                target=self._run_worker,
                args=(source, target, output, row_mode, profile, output_mode),
                kwargs=worker_kwargs,
                daemon=True,
            ).start()
        except Exception as exc:  # pragma: no cover - 线程创建失败极罕见
            # 与并行/链路径一致：启动失败要复位 busy 态，否则界面永久禁用。
            self._schedule_finish({"success": False, "message": f"无法启动处理线程：{exc}"},
                                  1, output_mode, output_exists)

    def _collect_parallel_job(self, label):
        """收集并校验单个并行任务，返回 (job, errors)。不弹窗、不启动子进程。"""
        errors = []
        variables = self._profile_path_vars[label]
        paths = {}
        for key, display, is_output in (
            ("source", SOURCE_LABEL, False),
            ("target", TARGET_LABELS[label], False),
            ("output", "输出文件", True),
        ):
            raw = variables[key].get().strip()
            prefix = f"{label} {display}"
            if not raw:
                errors.append(f"{prefix}：未填写路径")
                continue
            try:
                path = Path(raw)
            except (OSError, ValueError) as exc:
                errors.append(f"{prefix}：无法解析路径：{exc}\n输入路径：{raw!r}")
                continue
            if is_output:
                if path.exists() and not path.is_file():
                    errors.append(f"{prefix}：输出路径必须是 Excel 文件，不能是文件夹")
                    continue
            elif path.is_file():
                pass
            elif path.is_dir():
                errors.append(f"{prefix}：该路径是文件夹，请填写完整文件名和扩展名")
                continue
            elif not path.parent.is_dir():
                errors.append(f"{prefix}：所在文件夹不存在或无法访问")
                continue
            else:
                errors.append(f"{prefix}：该文件不存在或无法访问，请核对文件名和扩展名")
                continue
            paths[key] = path
        if errors:
            return None, errors

        source, target, output = paths["source"], paths["target"], paths["output"]
        effective = self._effective_output_path(output, target)
        if label == "物流数据" and (
            target.suffix.lower() != ".xlsx" or effective.suffix.lower() != ".xlsx"
        ):
            errors.append("物流数据：文件 B 和输出必须使用 .xlsx 格式。")
        try:
            effective_resolved = effective.resolve()
            if effective_resolved in (target.resolve(), source.resolve()):
                errors.append(
                    f"{label}：输出文件不能覆盖文件 A 或文件 B。\n"
                    "这个文件名是你填写的（默认名带「_已填充」后缀，不会与输入重名），"
                    "请把该方案的「输出文件」改成另一个文件名后重试。"
                )
        except (OSError, ValueError) as exc:
            errors.append(f"{label}：无法解析输出路径：{exc}")
            return None, errors
        if errors:
            return None, errors
        return {
            "label": label,
            "profile": "Req02" if label == "自定义SKU" else "Req05",
            "source": source,
            "target": target,
            "output": effective,
            "output_resolved": effective_resolved,
            "row_mode": self._profile_row_mode_vars[label].get(),
            "output_mode": "Replace",
            "output_exists": effective_resolved.is_file(),
        }, []

    def _run_parallel_mapping(self):
        """一次点击并发启动 Req02 与 Req05 两个独立子进程。

        两个任务各自持有独立 Excel 实例和私有 B 副本，唯一的共享资源是
        用户的输入文件（只读）与 settings（由主线程独占写入）。
        """
        self._normalizing_paths = True
        try:
            for label in ("自定义SKU", "物流数据"):
                for variable in self._profile_path_vars[label].values():
                    value = variable.get().strip()
                    if len(value) >= 2 and value.startswith('"') and value.endswith('"'):
                        value = value[1:-1].strip()
                    if value != variable.get():
                        variable.set(value)
        finally:
            self._normalizing_paths = False
        for variable in self._profile_req05_vars["物流数据"].values():
            variable.set(variable.get().strip())
        # 两个任务必须读同一个 A：开跑前再拉齐一次，避免用户在单方案页改过之后直接进来。
        # 开跑前的同步不改用户手选的输出名——此刻再改写只会让用户看到「点了运行，
        # 输出名自己变了」。
        self._sync_combo_shared_source(follow_output=False)
        self._save_paths()

        jobs = {}
        errors = []
        for label in ("自定义SKU", "物流数据"):
            job, job_errors = self._collect_parallel_job(label)
            errors.extend(job_errors)
            if job is not None:
                jobs[label] = job

        if len(jobs) == 2:
            out2 = jobs["自定义SKU"]["output_resolved"]
            out5 = jobs["物流数据"]["output_resolved"]
            if out2 == out5:
                errors.append("两个方案的输出路径不能相同：\n" + str(out2))
            if out2 == jobs["物流数据"]["source"].resolve():
                errors.append(
                    "自定义SKU 的输出被设为物流数据的文件 A。\n"
                    "这是先后依赖，不能并行；请先单独运行自定义SKU，再用它的输出运行物流数据。"
                )
            if out5 == jobs["自定义SKU"]["source"].resolve():
                errors.append(
                    "物流数据的输出被设为自定义SKU 的文件 A。\n"
                    "这是先后依赖，不能并行；请先单独运行物流数据，再用它的输出运行自定义SKU。"
                )
        if errors:
            detail = "\n\n".join(errors)
            self._write_log("并行任务校验失败：\n" + detail)
            MessageDialog.showwarning("无法开始并行任务", detail, parent=self)
            self._auto_show_log()
            return

        pending = [
            (label, job["output"].name)
            for label, job in jobs.items() if job["output_exists"]
        ]
        if pending:
            choices = ParallelOutputModeDialog.ask(self, pending)
            if choices is None:
                self._refresh_ready_status()
                return
            for label, mode in choices.items():
                jobs[label]["output_mode"] = mode

        self.last_output = None
        for label in jobs:
            self._profile_last_outputs[label] = None
        self._jobs = {
            label: {
                "profile": job["profile"],
                "status": "running",
                "output": job["output"],
                "output_mode": job["output_mode"],
                "output_exists": job["output_exists"],
                "payload": None,
            }
            for label, job in jobs.items()
        }
        self._set_busy_ui(parallel=True)
        self._write_log("开始并行处理：" + " + ".join(jobs))
        for label, job in jobs.items():
            prefix = f"[{label}] "
            self._write_log(
                f"{job['source'].name} → {job['target'].name}，输出 {job['output'].name}",
                prefix=prefix,
            )
            self._write_log(
                "导出范围：" + ("仅可见行" if job["row_mode"] == "Visible" else "全部数据行（包含隐藏行）"),
                prefix=prefix,
            )
            worker_kwargs = {
                "output_exists": job["output_exists"],
                "job_id": label,
            }
            if job["profile"] == "Req05":
                req05 = self._profile_req05_vars["物流数据"]
                worker_kwargs.update({
                    "shipping_template_id": req05["shipping_template_id"].get(),
                    "fulfillment_center_id": req05["fulfillment_center_id"].get(),
                    "action_type": req05["action_type"].get(),
                })
            try:
                threading.Thread(
                    target=self._run_worker,
                    args=(job["source"], job["target"], job["output"], job["row_mode"],
                          job["profile"], job["output_mode"]),
                    kwargs=worker_kwargs,
                    daemon=True,
                ).start()
            except Exception as exc:  # pragma: no cover - 线程创建失败极罕见
                # 启动失败也必须结算，否则该任务永远停在 running，界面无法恢复。
                self._jobs[label]["status"] = "failed"
                self._jobs[label]["payload"] = {"success": False, "message": f"无法启动任务：{exc}"}
                self._write_log(f"错误：无法启动任务：{exc}", prefix=prefix)
        if not any(state["status"] == "running" for state in self._jobs.values()):
            self._restore_idle_ui()
            self._show_parallel_summary()

    def _chain_input_files(self, source, template, price_target, ean_source):
        """链页四个输入文件与显示名，供「输出不能覆盖输入」统一比对。"""
        return (
            ("文件 A（初始数据）", source),
            ("文件 B（价格模板）", price_target),
            ("文件 C（EAN编码）", ean_source),
            ("文件 D（上架模板）", template),
        )

    def _chain_output_conflict(self, final_output, inputs):
        """输出路径与某个输入文件是同一个文件时返回该输入的名称，否则返回 None。

        默认输出已带「_已填充」后缀，结构上不会与 A/D 重合（C43）。这道检查现在
        拦的是**用户手填**的名字恰好指到某个输入：第①步读 D 当模板、第③步又拿 D
        当追加基底，等于用模板覆盖自己，而且要跑完前两步才在第③步报错，日志也不
        指向真正的原因。所以两处入口（链页与一键生成的 ①）都先过这一关（C37）。
        """
        try:
            target = final_output.resolve()
        except (OSError, ValueError):
            return None
        for name, path in inputs:
            try:
                if path is not None and path.resolve() == target:
                    return name
            except (OSError, ValueError):
                continue
        return None

    def _collect_triple_chain_job(self):
        """校验并打包「一键生成」的 ①：上架全流程四步（含 EAN）。

        路径口径与链页一致：A 与 D 取「商品基础数据」，B 取「获取价格数据」，
        C 取链页私有的 EAN 文件，最终输出取链页那一行。中间产物与链页同名规则，
        生成在 A 所在目录。
        """
        errors = []
        # 先取原文再构造 Path：Path("") 等于当前目录，is_dir() 为真，会把「未填写」
        # 误报成「该路径是文件夹」。原文为空时必须直接判空。
        raws = {
            SOURCE_LABEL: self._profile_path_vars["商品基础数据"]["source"].get().strip(),
            "文件 D（上架模板）": self._profile_path_vars["商品基础数据"]["target"].get().strip(),
            CHAIN_EAN_LABEL: self.chain_ean_var.get().strip(),
            "文件 B（价格模板）": self._profile_path_vars["获取价格数据"]["target"].get().strip(),
        }
        paths = {label: (Path(raw) if raw else None) for label, raw in raws.items()}
        source = paths[SOURCE_LABEL]
        template = paths["文件 D（上架模板）"]
        ean_source = paths[CHAIN_EAN_LABEL]
        price_target = paths["文件 B（价格模板）"]
        for label, raw in raws.items():
            path = paths[label]
            try:
                if not raw:
                    errors.append(f"① {label}：未填写路径")
                elif path.is_file():
                    continue
                elif path.is_dir():
                    errors.append(f"① {label}：该路径是文件夹，请填写完整文件名和扩展名")
                elif not path.parent.is_dir():
                    errors.append(f"① {label}：所在文件夹不存在或无法访问")
                else:
                    errors.append(f"① {label}：该文件不存在或无法访问，请核对文件名和扩展名")
            except (OSError, ValueError) as exc:
                errors.append(f"① {label}：无法检查路径：{exc}")
        final_output = self._chain_output_path_for(template)
        if final_output is None:
            errors.append("① 输出文件：未填写（最终输出保存路径）")
        elif final_output.exists() and not final_output.is_file():
            errors.append("① 输出文件：该路径是文件夹，请填写完整的 Excel 文件名")
        elif template is not None and template.suffix and final_output.suffix.lower() != template.suffix.lower():
            # 第③步（上传价格数据）要求输出扩展名与上架模板一致；不提前拦，会在
            # 前两个过程跑完之后才失败。
            errors.append(f"① 输出文件：扩展名必须与文件 D（上架模板）一致（{template.suffix}）。")
        bracketed = next(
            (value for value in (*raws.values(), str(final_output or ""))
             if "[" in value or "]" in value),
            None,
        )
        if bracketed is not None:
            errors.append(f"① 路径包含 Excel 不支持的方括号：{bracketed}\n请重命名文件或文件夹后重试。")
        if errors:
            return None, errors
        conflict = self._chain_output_conflict(
            final_output,
            self._chain_input_files(source, template, price_target, ean_source),
        )
        if conflict is not None:
            return None, [
                f"③ 输出文件不能覆盖{conflict}。\n"
                f"输出文件与该输入是同一个文件：{final_output}\n"
                "请把「输出文件」改成另一个文件名后重试（默认名带「_已填充」后缀，"
                "本来不会与输入重名；这里是你手填的名字与输入重合）。"
            ]
        # 中间产物名 = 「文件 B（价格模板）」主名 + 「_已填充」、落在文件 A 目录（C43）。
        # 带后缀后它与价格模板本身结构上不会重合，C37 那条「第②步写坏模板」的隐患
        # 从根上消失；这里保留同名校验作兜底（如用户把模板命名成 X_已填充 且幂等
        # 生效时仍可能撞上）。
        middle_name = filled_output_name(price_target)
        middle_conflict = self._chain_output_conflict(
            source.parent / middle_name, (("文件 B（价格模板）", price_target),)
        )
        if middle_conflict is not None:
            return None, [
                f"③ 中间产物与{middle_conflict}是同一个文件，第②步会覆盖价格模板。\n"
                f"请把价格模板改名或移到其他文件夹：{price_target}"
            ]
        # 文件 C 会被删行写回：开跑前先确认没被 Excel/WPS 占用，否则跑完三步才失败。
        try:
            with open(ean_source, "rb+") as probe:
                probe.read(0)
        except OSError as exc:
            return None, [
                f"③ {CHAIN_EAN_LABEL}：无法写入，可能正在 Excel/WPS 中打开。"
                f"请关闭该文件后重试。\n原始错误：{exc}"
            ]
        row_mode = self._profile_row_mode_vars["商品基础数据"].get()
        middle_output = source.parent / middle_name
        steps = self._build_chain_steps(source, template, price_target, ean_source,
                                        final_output, middle_output, row_mode)
        return {
            "profile": CHAIN_CODE,
            "kind": "chain",
            "source": source,
            "target": template,
            "price_target": price_target,
            "ean": ean_source,
            "output": final_output,
            "output_resolved": final_output.resolve(),
            "middle_output": middle_output,
            "final_output": final_output,
            "steps": steps,
            "row_mode": row_mode,
            "output_mode": "Replace",
            "output_exists": final_output.is_file(),
        }, []

    def _triple_cross_checks(self, jobs):
        """三个任务之间的路径互斥：输出不能互撞，也不能落在任何输入文件上。"""
        errors = []
        chain = jobs[CHAIN_LABEL]
        inputs = (
            ("文件 A（初始数据）", chain["source"]),
            ("① 文件 B（价格模板）", chain["price_target"]),
            ("① 文件 C（EAN编码）", chain["ean"]),
            ("① 文件 D（上架模板）", chain["target"]),
            ("② 文件 B（自定义模板）", jobs["自定义SKU"]["target"]),
            ("③ 文件 B（物流模板）", jobs["物流数据"]["target"]),
        )
        outputs = (
            ("① 上架全流程的最终输出", chain["output_resolved"]),
            ("① 的中间产物", chain["middle_output"].resolve()),
            ("② 自定义SKU 的输出", jobs["自定义SKU"]["output_resolved"]),
            ("③ 物流数据 的输出", jobs["物流数据"]["output_resolved"]),
        )
        for index, (name, path) in enumerate(outputs):
            for other_name, other_path in outputs[index + 1:]:
                if path == other_path:
                    errors.append(f"{name} 与 {other_name} 指向同一个文件，不能并行：\n{path}")
            for input_name, input_path in inputs:
                try:
                    same = path == input_path.resolve()
                except (OSError, ValueError):
                    same = False
                if same:
                    errors.append(
                        f"{name} 被设为{input_name} 本身，并行时会互相覆盖。\n"
                        f"请换一个输出路径：{path}"
                    )
        return errors

    def _run_triple_mapping(self):
        """「一键生成」：① 上架全流程、② 自定义SKU、③ 物流数据 同时开始。

        三个任务各占一个线程、各自一个 Excel 实例；① 内部仍是四步串行，失败时
        只停它自己，另外两个照常跑完（与合并页一致的失败语义）。
        """
        if self.running:
            return
        self._normalizing_paths = True
        try:
            for label in PROFILE_LABELS:
                for variable in self._profile_path_vars[label].values():
                    value = variable.get().strip()
                    if len(value) >= 2 and value.startswith('"') and value.endswith('"'):
                        value = value[1:-1].strip()
                    if value != variable.get():
                        variable.set(value)
            for variable in (self.chain_ean_var, self.chain_final_output_var):
                value = variable.get().strip()
                if len(value) >= 2 and value.startswith('"') and value.endswith('"'):
                    value = value[1:-1].strip()
                if value != variable.get():
                    variable.set(value)
        finally:
            self._normalizing_paths = False
        for group in (
            self._mainline_constant_vars,
            self._req04_unit_vars,
            self._profile_req05_vars["物流数据"],
        ):
            for variable in group.values():
                variable.set(variable.get().strip())
        # 三个任务必须读同一个 A：开跑前再拉齐一次。程序性同步不覆盖手选输出名。
        self._sync_triple_shared_source(log=True, follow_output=False)
        self._save_paths()

        jobs = {}
        errors = []
        chain_job, chain_errors = self._collect_triple_chain_job()
        errors.extend(chain_errors)
        if chain_job is not None:
            jobs[CHAIN_LABEL] = chain_job
        for label in ("自定义SKU", "物流数据"):
            job, job_errors = self._collect_parallel_job(label)
            errors.extend(job_errors)
            if job is not None:
                jobs[label] = job
        if not errors and len(jobs) == 3:
            errors.extend(self._triple_cross_checks(jobs))
        if errors:
            detail = "\n\n".join(errors)
            self._write_log("一键生成校验失败：\n" + detail)
            MessageDialog.showwarning("无法开始一键生成", detail, parent=self)
            self._auto_show_log()
            return

        # ② ③ 的输出已存在时沿用并行页的「替换 / 继续写入」；① 的第①步一直是替换
        # 生成（链页也没有确认步骤），这里只留一行日志，不改变既有语义。
        pending = [
            (label, job["output"].name)
            for label, job in jobs.items() if label != CHAIN_LABEL and job["output_exists"]
        ]
        if pending:
            choices = ParallelOutputModeDialog.ask(self, pending)
            if choices is None:
                self._refresh_ready_status()
                return
            for label, mode in choices.items():
                jobs[label]["output_mode"] = mode
        if jobs[CHAIN_LABEL]["output_exists"]:
            self._write_log(
                "① 最终输出已存在，第①步将替换它：" + jobs[CHAIN_LABEL]["output"].name
            )

        self.last_output = None
        for label in jobs:
            self._profile_last_outputs[label] = None
        self._jobs = {
            label: {
                "profile": job["profile"],
                "kind": job.get("kind", "mapping"),
                "status": "running",
                "output": job["output"],
                "output_mode": job["output_mode"],
                "output_exists": job["output_exists"],
                "payload": None,
            }
            for label, job in jobs.items()
        }
        self._set_busy_ui(parallel=True)
        self._write_log("开始一键生成：" + " + ".join(jobs))
        self._write_log(
            "三个任务并行执行：① 上架全流程内部仍按 选品 → 价格计算 → 价格信息 → EAN 顺序进行"
        )
        for label in ("自定义SKU", "物流数据"):
            job = jobs[label]
            prefix = f"[{label}] "
            self._write_log(
                f"{job['source'].name} → {job['target'].name}，输出 {job['output'].name}",
                prefix=prefix,
            )
            self._write_log(
                "导出范围：" + ("仅可见行" if job["row_mode"] == "Visible" else "全部数据行（包含隐藏行）"),
                prefix=prefix,
            )
            worker_kwargs = {"output_exists": job["output_exists"], "job_id": label}
            if job["profile"] == "Req05":
                req05 = self._profile_req05_vars["物流数据"]
                worker_kwargs.update({
                    "shipping_template_id": req05["shipping_template_id"].get(),
                    "fulfillment_center_id": req05["fulfillment_center_id"].get(),
                    "action_type": req05["action_type"].get(),
                })
            try:
                threading.Thread(
                    target=self._run_worker,
                    args=(job["source"], job["target"], job["output"], job["row_mode"],
                          job["profile"], job["output_mode"]),
                    kwargs=worker_kwargs,
                    daemon=True,
                ).start()
            except Exception as exc:  # pragma: no cover - 线程创建失败极罕见
                self._jobs[label]["status"] = "failed"
                self._jobs[label]["payload"] = {"success": False, "message": f"无法启动任务：{exc}"}
                self._write_log(f"错误：无法启动任务：{exc}", prefix=prefix)

        chain = jobs[CHAIN_LABEL]
        chain_prefix = f"[{CHAIN_LABEL}] "
        self._write_log(f"{SOURCE_LABEL}：{chain['source'].name}", prefix=chain_prefix)
        self._write_log(f"文件 B（价格模板）：{chain['price_target'].name}", prefix=chain_prefix)
        self._write_log(f"{CHAIN_EAN_LABEL}：{chain['ean'].name}", prefix=chain_prefix)
        self._write_log(f"文件 D（上架模板）：{chain['target'].name}", prefix=chain_prefix)
        self._write_log(
            "导出范围：" + ("仅可见行" if chain["row_mode"] == "Visible" else "全部数据行（包含隐藏行）"),
            prefix=chain_prefix,
        )
        self._write_log(f"中间产物：{chain['middle_output'].name}（保留存档）", prefix=chain_prefix)
        self._write_log(f"最终输出：{chain['output'].name}", prefix=chain_prefix)
        try:
            threading.Thread(
                target=self._run_chain_worker,
                args=(chain["steps"], chain["final_output"], chain["middle_output"], CHAIN_LABEL),
                daemon=True,
            ).start()
        except Exception as exc:  # pragma: no cover - 线程创建失败极罕见
            self._jobs[CHAIN_LABEL]["status"] = "failed"
            self._jobs[CHAIN_LABEL]["payload"] = {"success": False, "message": f"无法启动任务：{exc}"}
            self._write_log(f"错误：无法启动任务：{exc}", prefix=chain_prefix)
        if not any(state["status"] == "running" for state in self._jobs.values()):
            self._restore_idle_ui()
            self._show_parallel_summary()

    def _build_chain_steps(self, source, template, price_target, ean_source,
                           final_output, middle_output, row_mode):
        """链页与「一键生成」共用的四步定义。

        第③步的 `write_start_row` 与第④步的 `start_row`/`row_count` 留空，由
        `_run_chain_worker` 在运行期从第①步的结果回填——两页共用同一份步骤表，
        避免「一键生成」里的四步跟链页悄悄跑偏。
        """
        return [
            {
                "name": "① 商品基础数据",
                "profile": "Mainline",
                "source": source,
                "target": template,
                "output": final_output,
                "output_mode": "Replace",
                "row_mode": row_mode,
                "constants": {k: v.get().strip() for k, v in self._mainline_constant_vars.items()},
                "constants_kind": "mainline",
            },
            {
                "name": "② 获取价格数据",
                "profile": "Req03",
                "source": source,
                "target": price_target,
                "output": middle_output,
                "output_mode": "Replace",
                "row_mode": row_mode,
                "constants": {},
                "constants_kind": None,
            },
            {
                "name": "③ 上传价格数据",
                "profile": "Req04",
                "source": middle_output,
                "target": template,
                "output": final_output,
                "output_mode": "AppendExisting",
                "row_mode": row_mode,
                "constants": {k: v.get().strip() for k, v in self._req04_unit_vars.items()},
                "constants_kind": "req04",
                "write_start_row": None,  # 由第①步的 writeStartRow 回填
            },
            {
                "name": "④ EAN 编码分配",
                "kind": "ean",
                "output": final_output,
                "ean": ean_source,
                # 起点与行数取第①步的结果，绝不扫描推断：输出里可能留着历史批次行。
                "start_row": None,
                "row_count": None,
            },
        ]

    def _run_chain_mapping(self):
        """「上架全流程」：一次点击顺序跑完选品 → 价格计算 → 价格信息 → EAN 分配。

        四个过程在同一个后台线程里串行执行，后一步依赖前一步的产出：
        ① 选品信息把基础信息写进最终输出；② 价格计算生成中间产物；③ 价格
        信息以中间产物为 A、以最终输出为追加基底，把价格列对齐写进同一批行；
        ④ 把文件 C 的 EAN 写进这批行的 Product ID，并用红/黄/蓝循环给文件 C
        的已用行填充颜色（不删除行，见 C36）。
        """
        if self.running:
            return
        # 规范化文件 A / B / C / D 的路径变量。只去引号/空白，不算 A/B 变化。
        self._normalizing_paths = True
        try:
            for label in ("商品基础数据", "获取价格数据"):
                for variable in self._profile_path_vars[label].values():
                    value = variable.get().strip()
                    if len(value) >= 2 and value.startswith('"') and value.endswith('"'):
                        value = value[1:-1].strip()
                    if value != variable.get():
                        variable.set(value)
            ean_value = self.chain_ean_var.get().strip()
            if len(ean_value) >= 2 and ean_value.startswith('"') and ean_value.endswith('"'):
                ean_value = ean_value[1:-1].strip()
            if ean_value != self.chain_ean_var.get():
                self.chain_ean_var.set(ean_value)
        finally:
            self._normalizing_paths = False
        for variable in self._mainline_constant_vars.values():
            variable.set(variable.get().strip())
        for variable in self._req04_unit_vars.values():
            variable.set(variable.get().strip())
        self._save_paths()

        source_var = self._profile_path_vars["商品基础数据"]["source"]
        template_var = self._profile_path_vars["商品基础数据"]["target"]
        price_target_var = self._profile_path_vars["获取价格数据"]["target"]

        errors = []
        # 先取原文再构造 Path：Path("") 等于当前目录，is_dir() 为真，会把「未填写」
        # 误报成「该路径是文件夹」。
        raws = {
            SOURCE_LABEL: source_var.get().strip(),
            "文件 D（上架模板）": template_var.get().strip(),
            CHAIN_EAN_LABEL: self.chain_ean_var.get().strip(),
            "文件 B（价格模板）": price_target_var.get().strip(),
        }
        paths = {label: (Path(raw) if raw else None) for label, raw in raws.items()}
        source = paths[SOURCE_LABEL]
        template = paths["文件 D（上架模板）"]
        ean_source = paths[CHAIN_EAN_LABEL]
        price_target = paths["文件 B（价格模板）"]
        for label, raw in raws.items():
            path = paths[label]
            try:
                if not raw:
                    errors.append(f"{label}：未填写路径")
                elif path.is_file():
                    continue
                elif path.is_dir():
                    errors.append(f"{label}：该路径是文件夹，请填写完整文件名和扩展名")
                elif not path.parent.is_dir():
                    errors.append(f"{label}：所在文件夹不存在或无法访问")
                else:
                    errors.append(f"{label}：该文件不存在或无法访问，请核对文件名和扩展名")
            except (OSError, ValueError) as exc:
                errors.append(f"{label}：无法检查路径：{exc}")

        # 最终输出路径由用户填写（或由 _update_chain_final_output 自动填默认值）。
        # 裸文件名在这里补齐文件 D 的扩展名：第④步是按「路径存在」打开输出文件的，
        # 不补就会在前三步跑完后报「输出文件不存在」。
        final_output = self._chain_output_path_for(template)
        if final_output is None:
            errors.append("输出文件：未填写（最终输出保存路径）")
        elif final_output.exists() and not final_output.is_file():
            errors.append("输出文件：该路径是文件夹，请填写完整的 Excel 文件名")
        elif template is not None and template.suffix and final_output.suffix.lower() != template.suffix.lower():
            # 第③步要求输出扩展名与文件 D 一致；不提前拦，会白跑前两个过程。
            errors.append(f"输出文件：扩展名必须与文件 D（上架模板）一致（{template.suffix}）。")
        # 默认输出已带「_已填充」后缀，不会与 A/D 重名（C43）；这里拦的是用户手填
        # 的名字恰好指到某个输入文件。必须在开跑前拦住：否则要跑完前两步才在第③步
        # 失败（C37）。
        if final_output is not None and not errors:
            conflict = self._chain_output_conflict(
                final_output,
                self._chain_input_files(source, template, price_target, ean_source),
            )
            if conflict is not None:
                errors.append(
                    f"输出文件不能覆盖{conflict}。\n"
                    f"输出文件与该输入是同一个文件：{final_output}\n"
                    "请把「输出文件」改成另一个文件名后重试（默认名带「_已填充」后缀，"
                    "本来不会与输入重名；这里是你手填的名字与输入重合）。"
                )
        # 中间产物 = 文件 A 目录 + 「价格模板主名_已填充」。带后缀后与价格模板本身
        # 结构上不重合（C43）；保留该检查作兜底。
        if not errors:
            middle_conflict = self._chain_output_conflict(
                source.parent / filled_output_name(price_target),
                (("文件 B（价格模板）", price_target),),
            )
            if middle_conflict is not None:
                errors.append(
                    f"中间产物与{middle_conflict}是同一个文件，第②步会覆盖价格模板。\n"
                    f"请把价格模板移到其他文件夹：{price_target}"
                )
        if not errors:
            # 文件 C 会被删行写回：先确认它没被 Excel/WPS 占用，否则要跑完
            # 前三个过程才在第④步失败，白白等几分钟。
            try:
                with open(ean_source, "rb+") as probe:
                    probe.read(0)
            except OSError as exc:
                errors.append(
                    f"{CHAIN_EAN_LABEL}：无法写入，可能正在 Excel/WPS 中打开。"
                    f"请关闭该文件后重试。\n原始错误：{exc}"
                )
        if errors:
            detail = "\n\n".join(errors)
            self._write_log("上架全流程校验失败：\n" + detail)
            MessageDialog.showwarning("无法开始上架全流程", detail, parent=self)
            self._auto_show_log()
            return

        # 中间产物自动生成在 A 所在目录并保留；最终输出取用户填写的路径
        # （final_output 已在上面校验段解析，这里不要再次覆盖）。
        source_dir = source.parent
        middle_output = source_dir / filled_output_name(price_target)

        row_mode = self._profile_row_mode_vars["商品基础数据"].get()
        self.last_output = None
        self._profile_last_outputs[CHAIN_LABEL] = None

        steps = self._build_chain_steps(source, template, price_target, ean_source,
                                       final_output, middle_output, row_mode)

        self._set_busy_ui()
        self._write_log("开始上架全流程：商品基础数据 → 获取价格数据 → 上传价格数据 → EAN 编码分配")
        self._write_log(f"{SOURCE_LABEL}：{source.name}")
        self._write_log(f"文件 B（价格模板）：{price_target.name}")
        self._write_log(f"{CHAIN_EAN_LABEL}：{ean_source.name}")
        self._write_log(f"文件 D（上架模板）：{template.name}")
        self._write_log("导出范围：" + ("仅可见行" if row_mode == "Visible" else "全部数据行（包含隐藏行）"))
        self._write_log(f"中间产物：{middle_output.name}（保留存档）")
        self._write_log(f"最终输出：{final_output.name}")

        try:
            threading.Thread(target=self._run_chain_worker, args=(steps, final_output, middle_output),
                             daemon=True).start()
        except Exception as exc:  # pragma: no cover - 线程创建失败极罕见
            self._restore_idle_ui()
            self._write_log(f"错误：无法启动上架全流程：{exc}")
            MessageDialog.showerror("处理失败", f"无法启动上架全流程：{exc}", parent=self)

    def _run_subprocess_with_timeout(self, command, timeout=1800):
        """跑一个映射/EAN 子进程，带超时与句柄跟踪。

        - 用 Popen + communicate(timeout) 而非 subprocess.run，这样既能给 Excel
          挂起设上限，又能把活跃句柄登记进 self._active_subprocesses，让 destroy()
          在用户中途关窗时终止它们（否则留下孤儿 powershell.exe / Excel 进程）。
        - 超时默认 1800s（30 分钟）：映射单批通常秒级，30 分钟远大于任何合理规模，
          只是给"Excel 弹隐藏对话框/文件被锁"这类真正卡死兜底，正常路径永不触发。
        """
        proc = subprocess.Popen(
            command,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        with self._subprocess_lock:
            self._active_subprocesses.append(proc)
        self._excel_runs_started += 1
        try:
            out, err = proc.communicate(timeout=timeout)
        except subprocess.TimeoutExpired:
            try:
                proc.kill()
                proc.communicate()
            except Exception:  # pragma: no cover
                pass
            # 超时是「我们主动终止」的结果，不该把 TimeoutExpired 链在异常链上：
            # 上层只处理 TimeoutError 这一种语义。
            raise TimeoutError(
                f"处理超时（超过 {timeout // 60} 分钟），已终止该步骤。请检查 Excel 是否有未关闭的对话框。"
            ) from None
        finally:
            with self._subprocess_lock:
                try:
                    self._active_subprocesses.remove(proc)
                except ValueError:
                    pass
        completed = subprocess.CompletedProcess(command, proc.returncode, out, err)
        return completed

    def _terminate_active_subprocesses(self):
        """销毁窗口时终止所有在途映射/EAN 子进程，避免留下孤儿进程。"""
        with self._subprocess_lock:
            procs = list(self._active_subprocesses)
            self._active_subprocesses.clear()
        for proc in procs:
            try:
                if proc.poll() is None:
                    proc.terminate()
            except Exception:  # pragma: no cover
                pass
        # 给 terminate 一点时间，超时再 kill（不阻塞主线程太久）。
        for proc in procs:
            try:
                proc.wait(timeout=2)
            except subprocess.TimeoutExpired:
                try:
                    proc.kill()
                except Exception:  # pragma: no cover
                    pass
            except Exception:  # pragma: no cover
                pass

    def _sweep_excel_leftovers(self, *, blocking=False):
        """清扫本批任务留下的 Excel 残留（C44）。

        整批任务结束时（`_restore_idle_ui`）异步跑一次；关窗时（`destroy`）同步跑，
        因为进程马上要退出，后台线程来不及完成。没跑过任务（`_batch_started_at`
        为 None）就什么都不做——绝不动用户自己打开的 Excel。
        """
        since = getattr(self, "_batch_started_at", None)
        if since is None:
            return
        self._batch_started_at = None
        # 一次 PowerShell 都没真起过（校验期失败、或测试里线程被 patch），
        # 现场不会有我们留下的 Excel，清扫必须完全跳过。
        if getattr(self, "_excel_runs_started", 0) <= 0:
            return
        self._excel_runs_started = 0
        if os.name != "nt":
            return
        if blocking:
            self._sweep_excel_leftovers_worker(since)
            return
        try:
            threading.Thread(target=self._sweep_excel_leftovers_worker, args=(since,),
                             daemon=True).start()
        except Exception:  # pragma: no cover - 线程创建失败极罕见
            # 清扫只是收尾兜底，起不了线程绝不能影响已经完成的填充结果。
            pass

    def _sweep_excel_leftovers_worker(self, since):
        try:
            subprocess.run(
                build_excel_sweep_command(since),
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=20,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except Exception:  # pragma: no cover - 清扫失败保持静默
            pass

    def _run_chain_step(self, step):
        """同步执行一个链步骤（subprocess 调用对应 PowerShell 脚本），返回 (payload, returncode)。"""
        if step.get("kind") == "ean":
            return self._run_ean_step(step)
        command = [
            "powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(MAPPER),
            "-SourcePath", str(step["source"]),
            "-TargetPath", str(step["target"]),
            "-OutputPath", str(step["output"]),
            "-Profile", step["profile"],
            "-RowMode", step["row_mode"],
            "-OutputMode", step["output_mode"],
        ]
        if step.get("write_start_row"):
            command.extend(["-WriteStartRow", str(step["write_start_row"])])
        if step["profile"] == "Req04" and step["constants"]:
            constants_json = json.dumps(step["constants"], ensure_ascii=False).encode("utf-8")
            command.extend(["-Req04UnitConstantsBase64", base64.b64encode(constants_json).decode("ascii")])
        elif step["profile"] == "Mainline" and step["constants"]:
            constants_json = json.dumps(step["constants"], ensure_ascii=False).encode("utf-8")
            command.extend(["-MainlineConstantsBase64", base64.b64encode(constants_json).decode("ascii")])
        bracketed = next(
            (p for p in (step["source"], step["target"], step["output"]) if "[" in str(p) or "]" in str(p)),
            None,
        )
        if bracketed is not None:
            return {"success": False, "message": f"路径包含 Excel 不支持的方括号：{bracketed}\n请重命名文件或文件夹后重试。"}, 1
        if not MAPPER.is_file():
            return {"success": False, "message": f"映射脚本不存在：{MAPPER}。请重新安装完整的应用程序。"}, 1
        try:
            completed = self._run_subprocess_with_timeout(command)
        except Exception as exc:  # pragma: no cover - UI error path
            return {"success": False, "message": str(exc)}, 1
        return self._parse_mapper_payload(completed)

    @staticmethod
    def _parse_mapper_payload(completed):
        """取 PowerShell 脚本 stdout 的最后一行 JSON，兼容非 JSON 的崩溃输出。"""
        raw = completed.stdout.strip().splitlines()
        if raw:
            try:
                return json.loads(raw[-1]), completed.returncode
            except json.JSONDecodeError:
                detail = completed.stderr.strip() or completed.stdout.strip()
                return {"success": False, "message": f"映射器未返回有效结果：{detail[-1000:]}"}, completed.returncode
        detail = completed.stderr.strip() or "未收到映射器输出。"
        return {"success": False, "message": detail[-1000:]}, completed.returncode

    def _run_ean_step(self, step):
        """执行第④步：调用 excel_ean.ps1 写 Product ID 并消耗文件 C。

        与映射步骤共用子进程契约（末行 JSON + 退出码），但脚本、参数和失败
        语义独立：不足时的 message 必须原样透传给用户。
        """
        output = step["output"]
        ean = step["ean"]
        bracketed = next(
            (p for p in (output, ean) if "[" in str(p) or "]" in str(p)),
            None,
        )
        if bracketed is not None:
            return {"success": False, "message": f"路径包含 Excel 不支持的方括号：{bracketed}\n请重命名文件或文件夹后重试。"}, 1
        if not EAN_MAPPER.is_file():
            return {"success": False, "message": f"EAN 分配脚本不存在：{EAN_MAPPER}。请重新安装完整的应用程序。"}, 1
        command = [
            "powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(EAN_MAPPER),
            "-OutputPath", str(output),
            "-EanPath", str(ean),
            "-StartRow", str(step["start_row"]),
            "-RowCount", str(step["row_count"]),
        ]
        try:
            completed = self._run_subprocess_with_timeout(command)
        except Exception as exc:  # pragma: no cover - UI error path
            return {"success": False, "message": str(exc)}, 1
        return self._parse_mapper_payload(completed)

    def _run_chain_worker(self, steps, final_output, middle_output, job_id=None):
        """后台线程：串行执行四步，任一步失败即停止。

        链页直接回调 `_finish_chain`；「一键生成」传入 `job_id`，整套四步算一个
        并行任务，结果照"单个映射任务"的样子回传，由 `_finish_parallel` 统一收尾。
        """
        prefix = f"[{CHAIN_LABEL}] " if job_id else ""
        results = []
        try:
            for step in steps:
                if self._closing:
                    return
                if step.get("profile") == "Req04" and step.get("write_start_row") is None:
                    # 第③步对齐第①步的写入起点（同一批 SKU 的同一批行）。
                    first_payload = results[0][1] if results else {}
                    step["write_start_row"] = first_payload.get("writeStartRow") or 7
                if step.get("kind") == "ean":
                    # 第④步的行区间同样来自第①步，不扫描输出：历史批次行不能被动到。
                    first_payload = results[0][1] if results else {}
                    step["start_row"] = first_payload.get("writeStartRow") or 7
                    step["row_count"] = self._rows_written_or_zero(first_payload)
                    if step["row_count"] <= 0:
                        self._schedule_chain_log("④ EAN 编码分配 已跳过：本批没有新增数据行。", prefix)
                        results.append((step, {
                            "success": True, "skipped": True, "eanUsed": 0,
                            "message": "本批没有新增数据行，未分配 EAN，文件 C 未改动。",
                        }, 0))
                        continue
                self._schedule_chain_log(f"正在执行 {step['name']}…", prefix)
                payload, returncode = self._run_chain_step(step)
                results.append((step, payload, returncode))
                if self._closing:
                    return
                if not (payload.get("success") and returncode == 0):
                    self._finish_chain_after(results, final_output, middle_output, job_id, prefix)
                    return
            self._finish_chain_after(results, final_output, middle_output, job_id, prefix)
        except Exception as exc:  # pragma: no cover - 守护线程兜底，防止 UI 永久卡死
            # 四步里任一步抛出未预期异常（如 rowsWritten 非数值）时，绝不能让它
            # 静默杀掉守护线程——否则 self.running 永远不复位、界面永久禁用。
            results.append(({"name": "未知步骤", "kind": "internal"}, {
                "success": False, "message": f"上架全流程执行异常：{exc}",
            }, 1))
            self._finish_chain_after(results, final_output, middle_output, job_id, prefix)

    @staticmethod
    def _rows_written_or_zero(payload):
        """把 rowsWritten 安全转成 int；非数值/缺失一律归零，避免 int() 抛异常。"""
        try:
            return int(payload.get("rowsWritten") or 0)
        except (TypeError, ValueError):
            return 0

    def _finish_chain_after(self, results, final_output, middle_output, job_id, prefix):
        """把链任务结果交回主线程结算（带窗口关闭兜底，与 _schedule_finish 对齐）。"""
        if self._closing:
            return
        if job_id:
            self._finish_chain_job(results, final_output, job_id, prefix)
            return
        try:
            self.after(0, self._finish_chain, results, final_output, middle_output)
        except (tk.TclError, RuntimeError):
            # 用户在链任务收尾前关了窗口；结果已无意义，静默丢弃。
            return

    def _finish_chain_job(self, results, final_output, job_id, prefix=""):
        """把四步的结果压成一个并行任务的结果，交回主线程结算。

        成功时按"一个任务"汇报（写入行数取第①步，输出取最终输出）；失败时把
        失败那一步的 message/stage 原样带上，日志里另附逐步明细。
        """
        failed = [(step, payload) for step, payload, code in results
                  if not (payload.get("success") and code == 0)]
        if failed:
            step, payload = failed[0]
            for item_step, item_payload in failed:
                if item_payload.get("stage"):
                    self._schedule_chain_log(f"{item_step['name']} 失败阶段：" + item_payload["stage"], prefix)
                if item_payload.get("detail"):
                    self._schedule_chain_log(f"{item_step['name']} 明细：" + str(item_payload["detail"])[:800], prefix)
            combined = dict(payload)
            combined["success"] = False
            combined["message"] = f"{step['name']} 失败：" + (payload.get("message") or "Excel 处理失败。")
            combined["failedStep"] = step["name"]
            try:
                self.after(0, self._finish_parallel, job_id, combined, 1)
            except (tk.TclError, RuntimeError):
                pass
            return
        first = results[0][1] if results else {}
        ean_step = next((payload for step, payload, _code in results
                         if step.get("kind") == "ean"), {})
        combined = {
            "success": True,
            "output": str(final_output),
            "rowsRead": sum((payload.get("rowsRead", 0) for _s, payload, _c in results), 0),
            "rowsWritten": int(first.get("rowsWritten") or 0),
            "message": "四步完成：选品 + 价格计算 + 价格信息 + EAN 分配",
            "eanUsed": ean_step.get("eanUsed", 0),
            "eanRemaining": ean_step.get("eanRemaining"),
            "skippedEan": bool(ean_step.get("skipped")),
        }
        for step, payload, _code in results:
            if step.get("kind") == "ean":
                if payload.get("skipped"):
                    self._schedule_chain_log(f"{step['name']} 已跳过：" + (payload.get("message") or ""), prefix)
                else:
                    self._schedule_chain_log(
                        f"{step['name']} 完成：写入 {payload.get('eanUsed', 0)} 条 EAN，"
                        f"文件 C 剩余 {payload.get('eanRemaining', 0)} 条。", prefix,
                    )
            else:
                self._schedule_chain_log(
                    f"{step['name']} 完成：读取 {payload.get('rowsRead', 0)} 行，"
                    f"写入 {payload.get('rowsWritten', 0)} 行。", prefix,
                )
        try:
            self.after(0, self._finish_parallel, job_id, combined, 0)
        except (tk.TclError, RuntimeError):
            pass

    def _schedule_chain_log(self, text, prefix=""):
        if self._closing:
            return
        try:
            self.after(0, self._write_log, text, prefix)
        except (tk.TclError, RuntimeError):
            return

    def _finish_chain(self, results, final_output, middle_output):
        """四步全部结束（成功或中途失败）后恢复界面并汇总。"""
        self._restore_idle_ui()
        failed = [(step, payload) for step, payload, code in results
                  if not (payload.get("success") and code == 0)]
        if failed:
            self.status_var.set("处理失败")
            self.status_label.configure(style="Error.TLabel")
            insufficient = next(
                (payload for _step, payload in failed
                 if payload.get("errorCode") == EAN_INSUFFICIENT_CODE),
                None,
            )
            if insufficient is not None:
                # 前三个过程已完成，结果写进了 final_output；把它设为「上次输出」，
                # 让「打开输出位置」按钮可用，与「输出已保留」的文案一致（C35）。
                self.last_output = Path(final_output).resolve()
                self._profile_last_outputs[CHAIN_LABEL] = self.last_output
                self.open_output_button.configure(state="normal")
            else:
                self.last_output = None
                self._profile_last_outputs[CHAIN_LABEL] = None
            self.summary_var.set(
                "上架全流程失败：EAN 编码不足，前三个过程的输出已保留"
                if insufficient is not None
                else "上架全流程失败，详情见处理记录"
            )
            for step, payload in failed:
                if payload.get("stage"):
                    self._write_log(f"{step['name']} 失败阶段：" + payload["stage"])
                if payload.get("errorLine"):
                    self._write_log(f"{step['name']} 脚本行号：{payload['errorLine']}；类型：{payload.get('errorType', '')}")
                self._write_log(f"{step['name']} 错误：" + (payload.get("message") or "Excel 处理失败。"))
                if payload.get("detail"):
                    self._write_log(f"{step['name']} 明细：" + payload["detail"])
            if insufficient is not None:
                # 需求指定文案，不加改装饰；计数放进下方处理记录。
                MessageDialog.showwarning(
                    "EAN 编码不足",
                    insufficient.get("message") or EAN_INSUFFICIENT_MESSAGE,
                    parent=self,
                )
            else:
                MessageDialog.showerror("处理失败", "上架全流程未完成，详情见处理记录。", parent=self)
            self._auto_show_log()
            return
        # 四步全成功。
        self.status_var.set("处理完成")
        self.status_label.configure(style="Success.TLabel")
        total_read = sum((payload.get("rowsRead", 0) for _, payload, _ in results), 0)
        self.summary_var.set("上架全流程完成：选品 + 价格计算 + 价格信息 + EAN 分配 四步均已完成")
        self.last_output = final_output.resolve()
        self._profile_last_outputs[CHAIN_LABEL] = self.last_output
        self.open_output_button.configure(state="normal")
        for step, payload, _code in results:
            if step.get("kind") == "ean":
                if payload.get("skipped"):
                    self._write_log(f"{step['name']} 已跳过：" + (payload.get("message") or ""))
                else:
                    self._write_log(
                        f"{step['name']} 完成：写入 {payload.get('eanUsed', 0)} 条 EAN，"
                        f"文件 C 剩余 {payload.get('eanRemaining', 0)} 条。"
                    )
            else:
                self._write_log(f"{step['name']} 完成：读取 {payload.get('rowsRead', 0)} 行，"
                                f"写入 {payload.get('rowsWritten', 0)} 行。")
            for warning in payload.get("warnings", []):
                self._write_log("警告：" + warning)
        self._write_log(f"中间产物（保留存档）：{middle_output}")
        self._write_log(f"最终输出：{final_output}")
        self._write_log(f"前三个过程合计读取 {total_read} 行（不含第④步 EAN 分配）。")
        if self.completion_dialog is not None and self.completion_dialog.winfo_exists():
            self.completion_dialog.destroy()
        self.completion_dialog = CompletionDialog(self, "上架全流程完成。")

    def _finish_parallel(self, label, payload, returncode):
        """单个并行任务结束；两个都结束才恢复界面并汇总。"""
        job = self._jobs.get(label)
        if job is None or job["status"] != "running":
            return
        success = bool(payload.get("success")) and returncode == 0
        job["payload"] = payload
        job["status"] = "done" if success else "failed"
        prefix = f"[{label}] "
        if success:
            if job.get("kind") != "chain":
                # 链任务是四步组合，输出标签讲不清「替换/继续写入」，不挂动作后缀。
                self._set_output_action(label, job["output_mode"], completed=True,
                                        output_exists=job["output_exists"])
            output_path = payload.get("output")
            if output_path:
                try:
                    resolved = Path(output_path).resolve()
                except (OSError, ValueError):
                    # 脚本回传的 output 可能是非法路径（含非法字符等），不因它中断结算。
                    resolved = None
                if resolved is not None:
                    self.last_output = resolved
                    self._profile_last_outputs[label] = resolved
            self._write_log(payload.get("message", "映射完成。"), prefix=prefix)
            self._write_log(f"输出文件：{payload.get('output', job['output'])}", prefix=prefix)
            self._write_log(
                f"读取 {payload.get('rowsRead', 0)} 行，写入 {payload.get('rowsWritten', 0)} 行；"
                f"跳过隐藏行 {payload.get('rowsHiddenSkipped', 0)} 行。",
                prefix=prefix,
            )
            if payload.get("writeStartRow") and payload.get("rowsWritten", 0):
                self._write_log(
                    f"本批次从第 {payload['writeStartRow']} 行开始写入；"
                    f"已有数据末行：{payload.get('existingLastRow', 0)}。",
                    prefix=prefix,
                )
            for warning in payload.get("warnings", []):
                self._write_log("警告：" + warning, prefix=prefix)
            for item in payload.get("skipped", []):
                self._write_log("跳过：" + item, prefix=prefix)
        else:
            # EAN 不足时前三个过程已经把结果写进最终输出（C35）：并行路径同样要
            # 把「上次输出」指向它并让按钮可用，否则用户无法打开这份已保留的结果。
            if payload.get("errorCode") == EAN_INSUFFICIENT_CODE:
                try:
                    preserved = Path(job["output"]).resolve()
                except (OSError, ValueError):
                    preserved = None
                # 解析不出路径时不要覆盖 last_output：同批另一个任务可能已经成功，
                # 那个产物仍应能被「打开输出位置」打开。
                if preserved is not None:
                    self.last_output = preserved
                self._profile_last_outputs[label] = preserved
            else:
                self._profile_last_outputs[label] = None
            if payload.get("stage"):
                self._write_log("失败阶段：" + payload["stage"], prefix=prefix)
            self._write_log(
                "错误：" + (payload.get("message") or "Excel 处理失败，请确认本机已安装 Microsoft Excel。"),
                prefix=prefix,
            )

        remaining = [item for item, state in self._jobs.items() if state["status"] == "running"]
        if remaining:
            done = len(self._jobs) - len(remaining)
            self.summary_var.set(f"并行任务进行中：已完成 {done}/{len(self._jobs)}")
            return
        # 只要这一批里有任何一个任务失败就把处理记录提到眼前。此前只看「最后完成的
        # 那一个」的状态，先失败、后被别的任务收尾时错误会被静默掉（T130 缺陷 8）。
        if any(state["status"] == "failed" for state in self._jobs.values()):
            self._auto_show_log()
        self._restore_idle_ui()
        self._show_parallel_summary()

    def _show_parallel_summary(self):
        results = list(self._jobs.items())
        succeeded = [(label, state) for label, state in results if state["status"] == "done"]
        failed = [(label, state) for label, state in results if state["status"] == "failed"]
        self.open_output_button.configure(state="normal" if self.last_output else "disabled")
        if not failed:
            self.status_var.set("处理完成")
            self.status_label.configure(style="Success.TLabel")
            self.summary_var.set("     ".join(
                f"{label} 写入 {(state['payload'] or {}).get('rowsWritten', 0)} 行"
                for label, state in succeeded
            ))
            # 合并页是 2 个任务，「一键生成」是 3 个；文案按实际条数走。
            lines = [f"{len(results)} 个任务均已完成。"]
            for label, state in succeeded:
                payload = state["payload"] or {}
                extra = ""
                if state.get("kind") == "chain":
                    extra = f"，EAN 写入 {payload.get('eanUsed', 0)} 条"
                lines.append(
                    f"{label}：读取 {payload.get('rowsRead', 0)} 行，"
                    f"写入 {payload.get('rowsWritten', 0)} 行{extra}"
                )
            message, title = "\n".join(lines), "并行任务完成"
        else:
            self.status_var.set("部分任务未完成")
            self.status_label.configure(style="Error.TLabel")
            self.summary_var.set("有任务失败，详情见处理记录")
            lines = ["并行任务结束："]
            for label, state in results:
                payload = state["payload"] or {}
                if state["status"] == "done":
                    lines.append(f"{label}：完成，写入 {payload.get('rowsWritten', 0)} 行")
                else:
                    detail = (payload.get("message") or "未知原因")[:120]
                    if payload.get("errorCode") == EAN_INSUFFICIENT_CODE:
                        # 与单页路径同一口径（C35）：前三步的产物仍然有效。
                        detail += "（前三个过程的输出已保留）"
                    lines.append(f"{label}：失败——{detail}")
            message, title = "\n".join(lines), "部分任务未完成"
        if self.completion_dialog is not None and self.completion_dialog.winfo_exists():
            self.completion_dialog.destroy()
        self.completion_dialog = CompletionDialog(self, message, title=title)

    def _run_worker(self, source, target, output, row_mode="Visible", profile="Mainline",
                    output_mode="Replace", output_exists=True, shipping_template_id="",
                    fulfillment_center_id="", action_type="", mainline_constants=None,
                    req04_unit_constants=None, job_id=None):
        command = [
            "powershell.exe",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(MAPPER),
            "-SourcePath",
            str(source),
            "-TargetPath",
            str(target),
            "-OutputPath",
            str(output),
            "-Profile",
            profile,
            "-RowMode",
            row_mode,
            "-OutputMode",
            output_mode,
        ]
        if profile == "Req05":
            command.extend([
                "-ShippingTemplateId", shipping_template_id,
                "-FulfillmentCenterId", fulfillment_center_id,
                "-ActionType", action_type,
            ])
        elif profile == "Req04" and req04_unit_constants:
            constants_json = json.dumps(req04_unit_constants, ensure_ascii=False).encode("utf-8")
            command.extend(["-Req04UnitConstantsBase64", base64.b64encode(constants_json).decode("ascii")])
        elif profile == "Mainline" and mainline_constants:
            constants_json = json.dumps(mainline_constants, ensure_ascii=False).encode("utf-8")
            command.extend(["-MainlineConstantsBase64", base64.b64encode(constants_json).decode("ascii")])
        try:
            bracketed = next(
                (path for path in (source, target, output) if "[" in str(path) or "]" in str(path)),
                None,
            )
            if bracketed is not None:
                self._schedule_finish({
                    "success": False,
                    "message": f"路径包含 Excel 不支持的方括号：{bracketed}\n请重命名文件或文件夹后重试。",
                }, 1, output_mode, output_exists, job_id)
                return
            if not MAPPER.is_file():
                self._schedule_finish({
                    "success": False,
                    "message": f"映射脚本不存在：{MAPPER}。请重新安装完整的应用程序。",
                }, 1, output_mode, output_exists, job_id)
                return
            completed = self._run_subprocess_with_timeout(command)
            raw = completed.stdout.strip().splitlines()
            if raw:
                try:
                    payload = json.loads(raw[-1])
                except json.JSONDecodeError:
                    detail = completed.stderr.strip() or completed.stdout.strip()
                    payload = {"success": False, "message": f"映射器未返回有效结果：{detail[-1000:]}"}
            else:
                detail = completed.stderr.strip() or "未收到映射器输出。"
                payload = {"success": False, "message": detail[-1000:]}
            self._schedule_finish(payload, completed.returncode, output_mode, output_exists, job_id)
        except Exception as exc:  # pragma: no cover - UI error path
            self._schedule_finish({"success": False, "message": str(exc)}, 1, output_mode, output_exists, job_id)

    def _schedule_finish(self, payload, returncode, output_mode, output_exists, job_id=None):
        if self._closing:
            return
        try:
            self.after(0, self._finish, payload, returncode, output_mode, output_exists, job_id)
        except (tk.TclError, RuntimeError):
            # The user may close the window while the worker is still running.
            # There is no UI left to restore in that case.
            return

    def _finish(self, payload, returncode, output_mode=None, output_exists=True, job_id=None):
        if job_id is not None and job_id in self._jobs:
            self._finish_parallel(job_id, payload, returncode)
            return
        self._restore_idle_ui()
        if payload.get("success") and returncode == 0:
            self.summary_var.set(f"读取 {payload.get('rowsRead', 0)} 行    写入 {payload.get('rowsWritten', 0)} 行    跳过隐藏 {payload.get('rowsHiddenSkipped', 0)} 行")
            output_path = payload.get("output") or self.output_var.get()
            if output_path:
                try:
                    resolved = Path(output_path).resolve()
                except (OSError, ValueError):
                    resolved = None
                if resolved is not None:
                    self.last_output = resolved
                    self._profile_last_outputs[self._active_profile_label] = self.last_output
                    self.output_var.set(str(self.last_output))
                    self.open_output_button.configure(state="normal")
            self._set_output_action(self._active_profile_label, output_mode or "Replace", completed=True,
                                    output_exists=output_exists)
            self.status_var.set("处理完成")
            self.status_label.configure(style="Success.TLabel")
            self._write_log(payload.get("message", "映射完成。"))
            self._write_log(f"输出文件：{payload.get('output', self.output_var.get())}")
            self._write_log(f"读取 {payload.get('rowsRead', 0)} 行，写入 {payload.get('rowsWritten', 0)} 行。")
            if payload.get('writeStartRow') and payload.get('rowsWritten', 0):
                self._write_log(f"本批次从第 {payload['writeStartRow']} 行开始写入；已有数据末行：{payload.get('existingLastRow', 0)}。")
            self._write_log(f"跳过隐藏行：{payload.get('rowsHiddenSkipped', 0)} 行。")
            for warning in payload.get("warnings", []):
                self._write_log("警告：" + warning)
            for item in payload.get("skipped", []):
                self._write_log("跳过：" + item)
            if self.completion_dialog is not None and self.completion_dialog.winfo_exists():
                self.completion_dialog.destroy()
            self.completion_dialog = CompletionDialog(self, payload.get("message", "映射完成。"))
        else:
            self.summary_var.set("本次处理失败，详情见处理记录")
            self.last_output = None
            self._profile_last_outputs[self._active_profile_label] = None
            self.open_output_button.configure(state="disabled")
            self.status_var.set("处理失败")
            self.status_label.configure(style="Error.TLabel")
            message = payload.get("message") or "Excel 处理失败，请确认本机已安装 Microsoft Excel。"
            if payload.get("stage"):
                self._write_log("失败阶段：" + payload["stage"])
            if payload.get("errorLine"):
                self._write_log(f"脚本行号：{payload['errorLine']}；类型：{payload.get('errorType', '')}")
            self._write_log("错误：" + message)
            MessageDialog.showerror("处理失败", message, parent=self)
            self._auto_show_log()


if __name__ == "__main__":
    app = ShelfAssistant()
    app.mainloop()
