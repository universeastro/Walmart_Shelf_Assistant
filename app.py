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
APP_ICON = APP_DIR / "assets" / "app_icon.ico"
SETTINGS_PATH = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".config") / "WalmartShelfAssistant" / "settings.json"
PROFILE_LABELS = {"上架选品信息": "Mainline", "自定义SKU": "Req02", "代入价格计算": "Req03", "上架价格信息": "Req04", "填充物流信息": "Req05"}
PROFILE_KEYS = {value: label for label, value in PROFILE_LABELS.items()}
PATH_KEYS = ("source", "target", "output")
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
        self.parent.unbind("<Configure>", self._parent_binding)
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
        append_hint = "继续写入：保留现有内容，在末尾留 3 行后追加。"
        if profile_label == "上架价格信息":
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
        self.profile_var = tk.StringVar(value="上架选品信息")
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
        self._mainline_constant_vars = {
            key: tk.StringVar() for key in MAINLINE_CONSTANT_FIELDS
        }
        self._req04_unit_vars = {
            key: tk.StringVar() for key in REQ04_UNIT_FIELDS
        }
        self.mainline_constants_count_var = tk.StringVar(value="已填 0/22")
        self.req04_constants_count_var = tk.StringVar(value="已填 0/4")
        self.req05_constants_count_var = tk.StringVar(value="已填 0/3")
        self._profile_output_labels = {
            label: tk.StringVar(value="输出文件")
            for label in PROFILE_LABELS
        }
        self._active_profile_label = "上架选品信息"
        self._profile_change_guard = False
        self._activate_profile_vars(self._active_profile_label)
        self.status_var = tk.StringVar(value="请选择文件 A 和文件 B")
        self.running = False
        self._closing = False
        self.completion_dialog = None
        self._field_tip = None
        self.last_output = None
        self._profile_last_outputs = {label: None for label in PROFILE_LABELS}
        self._mainline_detail_mode_pref = "log"
        self._mainline_detail_mode = "log"
        self._req04_detail_mode_pref = "log"
        self._req04_detail_mode = "log"
        self._req05_detail_mode_pref = "log"
        self._req05_detail_mode = "log"
        self.summary_var = tk.StringVar(value="尚无处理结果")
        self.settings_path = Path(settings_path) if settings_path is not None else SETTINGS_PATH
        self._paths_dirty = False
        self._path_memories = {}
        self._active_path_memory = "默认路径"
        self._memory_customized = False
        self._load_paths()
        if not self._path_memories:
            self._path_memories = {self._active_path_memory: self._snapshot_memory()}
        self.memory_var = tk.StringVar(value=self._active_path_memory)
        self._mainline_detail_mode = self._mainline_detail_mode_pref
        self._req04_detail_mode = self._req04_detail_mode_pref
        self._req05_detail_mode = self._req05_detail_mode_pref
        self._update_mainline_constants_count()
        self._update_req04_constants_count()
        self._update_req05_constants_count()
        self._activate_profile_vars(self.profile_var.get())
        for label, path_vars in self._profile_path_vars.items():
            for variable in path_vars.values():
                variable.trace_add("write", lambda *_args, profile_label=label: self._mark_paths_dirty(profile_label))
            self._profile_row_mode_vars[label].trace_add(
                "write", lambda *_args, profile_label=label: self._mark_paths_dirty(profile_label)
            )
            for variable in self._profile_req05_vars[label].values():
                variable.trace_add("write", lambda *_args, profile_label=label: self._req05_constants_changed(profile_label))
        for variable in self._mainline_constant_vars.values():
            variable.trace_add("write", lambda *_args: self._mainline_constants_changed())
        for variable in self._req04_unit_vars.values():
            variable.trace_add("write", lambda *_args: self._req04_constants_changed())
        self._build_ui()
        self.bind("<Control-Return>", self._run_from_shortcut)
        self.profile_var.trace_add("write", self._on_profile_var_changed)
        self._refresh_ready_status()
        self.deiconify()
        self._profile_path_entries[self._active_profile_label]["source"].focus_set()

    def _activate_profile_vars(self, label):
        if label not in self._profile_path_vars:
            label = "上架选品信息"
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
            last_profile = settings.get("last_profile")
            if isinstance(last_profile, str) and last_profile in PROFILE_KEYS:
                self.profile_var.set(PROFILE_KEYS[last_profile])
            if self._path_memories:
                self._apply_memory_paths(self._path_memories[self._active_path_memory])
            return

        if self._path_memories:
            self._apply_memory_paths(self._path_memories[self._active_path_memory])
            return

        legacy_target = settings.get("target")
        legacy_label = self._profile_label_for_target(legacy_target) if isinstance(legacy_target, str) else None
        legacy_label = legacy_label or "上架选品信息"
        for key, variable in self._profile_path_vars[legacy_label].items():
            value = settings.get(key)
            if isinstance(value, str):
                variable.set(self._validated_path_value(key, value))
        legacy_row_mode = settings.get("row_mode")
        if isinstance(legacy_row_mode, str) and legacy_row_mode in ROW_MODES:
            self._profile_row_mode_vars[legacy_label].set(legacy_row_mode)
        if any(key in settings for key in PATH_KEYS):
            self.profile_var.set(legacy_label)
            self._paths_dirty = True

    def _mark_paths_dirty(self, profile_label=None):
        self._paths_dirty = True
        if (profile_label is None or profile_label == self._active_profile_label) and hasattr(self, "status_label") and not self.running:
            self._refresh_ready_status()

    def _snapshot_paths(self):
        return {
            profile: {key: var.get() for key, var in self._profile_path_vars[label].items()}
            for label, profile in PROFILE_LABELS.items()
        }

    def _memory_constant_groups(self):
        return (
            ("Mainline", "mainline_constants", self._mainline_constant_vars),
            ("Req04", "req04_unit_constants", self._req04_unit_vars),
            ("Req05", "req05", self._profile_req05_vars["填充物流信息"]),
        )

    def _snapshot_memory(self, *, blank=False):
        snapshot = self._snapshot_paths()
        if blank:
            snapshot = {profile: dict.fromkeys(PATH_KEYS, "") for profile in PROFILE_KEYS}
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
                    for key in PATH_KEYS
                }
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
        for profile, label in PROFILE_KEYS.items():
            for key, variable in self._profile_path_vars[label].items():
                variable.set(paths.get(profile, {}).get(key, ""))
        for profile, group, variables in self._memory_constant_groups():
            constants = paths.get(profile, {}).get(group, {})
            for key, variable in variables.items():
                variable.set(constants.get(key, ""))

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
            self._profile_last_outputs = {label: None for label in PROFILE_LABELS}
            self.last_output = None
            self.open_output_button.configure(state="disabled")
            for variable in self._profile_output_labels.values():
                variable.set("输出文件")
            self.summary_var.set("尚无处理结果")
            self.log.configure(state="normal")
            self.log.delete("1.0", "end")
            self.log.configure(state="disabled")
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

    def _valid_memory_name(self, name):
        name = name.strip()
        if not name or any(name.casefold() == existing.casefold() for existing in self._path_memories):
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
        name = self._valid_memory_name(name)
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
        if hasattr(self, "mainline_constants_view_button"):
            style = "MainlineAttention.TButton" if filled and self._mainline_detail_mode != "constants" else "TButton"
            self.mainline_constants_view_button.configure(style=style)

    def _mainline_constants_changed(self):
        self._update_mainline_constants_count()
        self._mark_paths_dirty("上架选品信息")

    def _update_req05_constants_count(self):
        filled = sum(
            bool(variable.get().strip())
            for variable in self._profile_req05_vars["填充物流信息"].values()
        )
        self.req05_constants_count_var.set(f"已填 {filled}/3")
        if hasattr(self, "mainline_constants_view_button") and self._active_profile_label == "填充物流信息":
            style = "MainlineAttention.TButton" if filled and self._req05_detail_mode != "constants" else "TButton"
            self.mainline_constants_view_button.configure(style=style)

    def _req05_constants_changed(self, profile_label):
        if profile_label == "填充物流信息":
            self._update_req05_constants_count()
        self._mark_paths_dirty(profile_label)

    def _update_req04_constants_count(self):
        filled = sum(bool(variable.get().strip()) for variable in self._req04_unit_vars.values())
        self.req04_constants_count_var.set(f"已填 {filled}/4")
        if hasattr(self, "mainline_constants_view_button") and self._active_profile_label == "上架价格信息":
            style = "MainlineAttention.TButton" if filled and self._req04_detail_mode != "constants" else "TButton"
            self.mainline_constants_view_button.configure(style=style)

    def _req04_constants_changed(self):
        self._update_req04_constants_count()
        self._mark_paths_dirty("上架价格信息")

    def _refresh_ready_status(self):
        ready = all(variable.get().strip() for variable in self._path_vars.values())
        self.status_var.set("就绪" if ready else "请选择文件 A、文件 B 和输出位置")
        self.status_label.configure(style="Hint.TLabel")
        if hasattr(self, "_profile_path_entries"):
            entries = self._profile_path_entries.get(self._active_profile_label, {})
            for key, variable in self._path_vars.items():
                if key in entries:
                    entries[key].configure(style="TEntry" if variable.get().strip() else "Missing.TEntry")

    def _save_paths(self):
        if not self._paths_dirty:
            return True
        temporary = None
        try:
            self.settings_path.parent.mkdir(parents=True, exist_ok=True)
            settings = {
                "version": 2,
                "last_profile": PROFILE_LABELS[self._active_profile_label],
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
        self._save_paths()
        super().destroy()

    def _build_constant_grid(self, parent, fields, variables, bind_mousewheel=False,
                             passthrough_mousewheel=False, tooltips=None):
        parent.columnconfigure(1, weight=1)
        parent.columnconfigure(3, weight=1)
        if passthrough_mousewheel:
            parent.bind("<MouseWheel>", self._pass_constant_mousewheel)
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
            if bind_mousewheel:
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
        outer.pack(fill="both", expand=True)
        header = ttk.Frame(outer)
        header.pack(fill="x", pady=(0, 18))
        ttk.Label(header, text="沃尔玛上架助手", style="Title.TLabel").pack(side="left")
        self.profile_combo = ttk.Combobox(header, textvariable=self.profile_var,
                                          values=tuple(PROFILE_LABELS), state="readonly", width=12)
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
        self.pages = ttk.Frame(outer)
        self.pages.pack(fill="x")
        self.pages.columnconfigure(0, weight=1)
        self._profile_pages = {}
        self._profile_file_controls = {}
        self._profile_path_entries = {}
        for label in PROFILE_LABELS:
            page = ttk.Frame(self.pages)
            page.grid(row=0, column=0, sticky="nsew")
            page.columnconfigure(0, weight=1)
            ttk.Label(page, text=f"{label} 文件", style="Section.TLabel").grid(
                row=0, column=0, sticky="w", pady=(0, 4)
            )
            panel = ttk.Frame(page)
            panel.grid(row=1, column=0, sticky="ew")
            panel.columnconfigure(1, weight=1)
            controls = []
            self._profile_path_entries[label] = {}
            path_vars = self._profile_path_vars[label]
            self._file_row(panel, 0, "文件 A（源数据）", path_vars["source"], self._choose_source, "source", label, controls)
            self._file_row(panel, 1, "文件 B（目标文件）", path_vars["target"], self._choose_target, "target", label, controls)
            self._file_row(panel, 2, self._profile_output_labels[label], path_vars["output"], self._choose_output,
                           "output", label, controls)
            self._profile_pages[label] = page
            self._profile_file_controls[label] = controls
        self.all_file_controls = [
            control
            for controls in self._profile_file_controls.values()
            for control in controls
        ]
        self.file_controls = []

        self.req05_panel = ttk.LabelFrame(outer, text="填充物流信息 常量列")
        req05 = self._profile_req05_vars["填充物流信息"]
        self.req05_labels, self.req05_controls = self._build_constant_grid(
            self.req05_panel,
            (
                ("shipping_template_id", "Shipping Template ID"),
                ("fulfillment_center_id", "Fulfillment Center ID"),
                ("action_type", "Action Type"),
            ),
            req05,
            passthrough_mousewheel=True,
        )

        self.req04_constants_panel = ttk.LabelFrame(outer, text="上架价格信息 常量列")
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

        self.mainline_constants_panel = ttk.LabelFrame(outer, text="上架选品信息 常量列")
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
        self.progress.pack(fill="x", pady=(10, 10))
        self.log_toolbar = ttk.Frame(outer)
        self.log_toolbar.pack(fill="x", pady=(0, 6))
        self.mainline_constants_view_button = ttk.Button(
            self.log_toolbar, text="常量列", command=lambda: self._show_active_detail("constants"), cursor="hand2"
        )
        self.mainline_log_view_button = ttk.Button(
            self.log_toolbar, text="处理记录", command=lambda: self._show_active_detail("log"), cursor="hand2"
        )
        self.mainline_constants_count_label = ttk.Label(
            self.log_toolbar, textvariable=self.mainline_constants_count_var, style="Hint.TLabel"
        )
        self.open_output_button = ttk.Button(self.log_toolbar, text="打开输出位置", command=self._open_output_location,
                                             state="disabled", cursor="hand2")
        self.open_output_button.pack(side="right")
        self.summary_label = ttk.Label(outer, textvariable=self.summary_var, style="Hint.TLabel")
        self.summary_label.pack(anchor="w", pady=(0, 8))
        self.log_frame = ttk.Frame(outer)
        self.log_frame.pack(fill="both", expand=True)
        self.log = tk.Text(self.log_frame, height=5, width=1, state="disabled", bg=PALETTE["surface"], fg="#394552",
                           font=TYPO["body"], relief="flat", wrap="word", cursor="xterm",
                           padx=12, pady=10, spacing1=3, spacing3=3,
                           highlightthickness=1, highlightbackground=PALETTE["border_soft"])
        self.log.tag_configure("timestamp", foreground="#8a96a3")
        self.log.tag_configure("muted", foreground=PALETTE["muted"])
        self.log.tag_configure("warning", foreground=PALETTE["warning"])
        self.log.tag_configure("error", foreground=PALETTE["error"])
        self.log.tag_configure("success", foreground=PALETTE["success"])
        self.log.bind("<Control-c>", self._copy_log_selection)
        scrollbar = ttk.Scrollbar(self.log_frame, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.log.pack(side="left", fill="both", expand=True)
        self._show_profile_page(self._active_profile_label)

    def _file_row(self, parent, row, label, variable, command, kind, profile_label, controls):
        label_options = {"textvariable": label} if isinstance(label, tk.Variable) else {"text": label}
        ttk.Label(parent, **label_options).grid(row=row, column=0, sticky="w", padx=(0, 18), pady=6)
        entry = ttk.Entry(parent, textvariable=variable, width=12,
                          font=TYPO["body"], foreground=PALETTE["text"])
        entry.grid(row=row, column=1, sticky="ew", pady=6)
        entry.xview_moveto(1)
        button = ttk.Button(parent, text="浏览...", command=command, cursor="hand2")
        button.grid(row=row, column=2, padx=(10, 0), pady=6)
        self._profile_path_entries[profile_label][kind] = entry
        if kind == "output":
            entry.bind("<Double-Button-1>", self._open_output_from_entry)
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

    def _scroll_mainline_constants(self, event):
        if event.delta:
            self.mainline_constants_canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")
        return "break"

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

    def _set_mainline_detail_layout(self, show_constants):
        compact_widgets = (
            self.pages,
            self.row_mode_heading,
            self.row_mode_options,
            self.bottom_bar,
            self.progress,
            self.summary_label,
        )
        if show_constants:
            for widget in compact_widgets:
                widget.pack_forget()
            return
        if not self.row_mode_heading.winfo_manager():
            self.pages.pack(fill="x", before=self.log_toolbar)
            self.row_mode_heading.pack(anchor="w", pady=(18, 4), before=self.log_toolbar)
            self.row_mode_options.pack(fill="x", before=self.log_toolbar)
            self.bottom_bar.pack(fill="x", pady=(18, 0), before=self.log_toolbar)
            self.progress.pack(fill="x", pady=(10, 10), before=self.log_toolbar)
        if not self.summary_label.winfo_manager():
            self.summary_label.pack(anchor="w", pady=(0, 8), before=self.log_frame)

    def _show_mainline_detail(self, mode, persist=True):
        if mode not in {"constants", "log"}:
            mode = "log"
        if persist:
            self._mainline_detail_mode_pref = mode
        self._mainline_detail_mode = mode
        if not hasattr(self, "log_frame"):
            return
        show_constants = self._active_profile_label == PROFILE_KEYS["Mainline"] and mode == "constants"
        self._set_mainline_detail_layout(show_constants)
        if show_constants:
            self.mainline_constants_panel.place(in_=self.log_frame, x=0, y=0, relwidth=1, relheight=1)
            self.mainline_constants_panel.lift()
        else:
            self.mainline_constants_panel.place_forget()
        self._update_mainline_constants_count()

    def _show_req05_detail(self, mode, persist=True):
        if mode not in {"constants", "log"}:
            mode = "log"
        if persist:
            self._req05_detail_mode_pref = mode
        self._req05_detail_mode = mode
        if not hasattr(self, "log_frame"):
            return
        show_constants = self._active_profile_label == "填充物流信息" and mode == "constants"
        self._set_mainline_detail_layout(show_constants)
        if show_constants:
            self.req05_panel.place(in_=self.log_frame, x=0, y=0, relwidth=1, relheight=1)
            self.req05_panel.lift()
        else:
            self.req05_panel.place_forget()
        self._update_req05_constants_count()

    def _show_req04_detail(self, mode, persist=True):
        if mode not in {"constants", "log"}:
            mode = "log"
        if persist:
            self._req04_detail_mode_pref = mode
        self._req04_detail_mode = mode
        if not hasattr(self, "log_frame"):
            return
        show_constants = self._active_profile_label == "上架价格信息" and mode == "constants"
        self._set_mainline_detail_layout(show_constants)
        if show_constants:
            self.req04_constants_panel.place(in_=self.log_frame, x=0, y=0, relwidth=1, relheight=1)
            self.req04_constants_panel.lift()
        else:
            self.req04_constants_panel.place_forget()
        self._update_req04_constants_count()

    def _show_active_detail(self, mode, persist=True):
        if self._active_profile_label == "上架选品信息":
            self._show_mainline_detail(mode, persist=persist)
        elif self._active_profile_label == "上架价格信息":
            self._show_req04_detail(mode, persist=persist)
        elif self._active_profile_label == "填充物流信息":
            self._show_req05_detail(mode, persist=persist)

    def _show_profile_page(self, label):
        if self.running and label != self._active_profile_label:
            return False
        self._activate_profile_vars(label)
        if hasattr(self, "row_mode_buttons"):
            for button in self.row_mode_buttons:
                button.configure(variable=self.row_mode_var)
            self._update_row_mode_controls()
        if hasattr(self, "_profile_pages"):
            self._profile_pages[label].tkraise()
            self.file_controls = self._profile_file_controls[label]
        is_mainline = label == PROFILE_KEYS["Mainline"]
        is_req04 = label == PROFILE_KEYS["Req04"]
        is_req05 = label == PROFILE_KEYS["Req05"]
        if hasattr(self, "mainline_constants_panel") and not is_mainline:
            self._show_mainline_detail("log", persist=False)
        if hasattr(self, "req05_panel"):
            if not is_req05:
                self._show_req05_detail("log", persist=False)
            self.req05_panel.place_forget()
        if hasattr(self, "req04_constants_panel"):
            if not is_req04:
                self._show_req04_detail("log", persist=False)
            self.req04_constants_panel.place_forget()
        if hasattr(self, "mainline_constants_panel"):
            self.mainline_constants_panel.pack_forget()
            for button in (self.mainline_constants_view_button, self.mainline_log_view_button):
                button.pack_forget()
            self.mainline_constants_count_label.pack_forget()
            for button in (self.mainline_constants_view_button, self.mainline_log_view_button):
                if is_mainline or is_req04 or is_req05:
                    button.pack(side="left", padx=(10, 0))
            if is_mainline or is_req04 or is_req05:
                count_var = (
                    self.mainline_constants_count_var if is_mainline else
                    self.req04_constants_count_var if is_req04 else
                    self.req05_constants_count_var
                )
                self.mainline_constants_count_label.configure(textvariable=count_var)
                self.mainline_constants_count_label.pack(side="left", padx=(10, 0))
            if is_mainline:
                self._show_mainline_detail(self._mainline_detail_mode_pref, persist=False)
            elif is_req04:
                self._show_req04_detail(self._req04_detail_mode_pref, persist=False)
            elif is_req05:
                self._show_req05_detail(self._req05_detail_mode_pref, persist=False)
        if hasattr(self, "open_output_button"):
            self.last_output = self._profile_last_outputs[label]
            state = "normal" if self.last_output is not None else "disabled"
            self.open_output_button.configure(state=state)
        if hasattr(self, "status_label") and not self.running:
            self._refresh_ready_status()
        return True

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
        if requested not in PROFILE_LABELS or (self.running and requested != previous):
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
            return "代入价格计算"
        if target_norm.endswith("\\02\\b模板.xls") or "\\02\\b模板.xls" in target_norm:
            return "自定义SKU"
        if "\\04\\" in target_norm and target_norm.rsplit("\\", 1)[-1].startswith("b模板"):
            return "上架价格信息"
        if "\\01\\" in target_norm and target_norm.rsplit("\\", 1)[-1].startswith("b模板"):
            return "上架选品信息"
        if "\\05\\" in target_norm and target_norm.rsplit("\\", 1)[-1].startswith("模板b"):
            return "填充物流信息"
        return None

    def _parse_drop_paths(self, data):
        if isinstance(data, (list, tuple)):
            return [Path(os.fsdecode(item)) for item in data if item]
        try:
            return [Path(item) for item in self.tk.splitlist(data) if item.strip()]
        except (tk.TclError, TypeError, ValueError):
            return []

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
        if kind == "output" and profile_label == "代入价格计算" and path.suffix.lower() != ".xls":
            MessageDialog.showwarning("输出格式不支持", "代入价格计算的输出文件必须使用 .xls 格式。", parent=self)
            return "break"
        if kind == "output" and profile_label in {"上架价格信息", "填充物流信息"}:
            target = self._profile_path_vars[profile_label]["target"].get().strip()
            if target and path.suffix.lower() != Path(target).suffix.lower():
                MessageDialog.showwarning("输出格式不支持", f"{profile_label}的输出扩展名必须跟随文件 B。", parent=self)
                return "break"
        if kind == "target":
            profile_label = self._resolve_target_profile(path, profile_label)
            variable = self._profile_path_vars[profile_label]["target"]
        variable.set(str(path))
        if kind in {"source", "target"}:
            self._set_default_output(profile_label)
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

    def _open_output_from_entry(self, _event=None):
        if self.running:
            return "break"
        try:
            candidate = Path(self.output_var.get().strip()).resolve()
        except (OSError, ValueError):
            return "break"
        if candidate.is_file():
            self.last_output = candidate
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
        is_req03 = self._active_profile_label == "代入价格计算"
        is_req04 = self._active_profile_label == "上架价格信息"
        is_req05 = self._active_profile_label == "填充物流信息"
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
        if self._active_profile_label == "上架价格信息":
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

    def _set_default_output(self, profile_label=None):
        profile_label = profile_label or self._active_profile_label
        path_vars = self._profile_path_vars[profile_label]
        target = path_vars["target"].get().strip()
        if target and not path_vars["output"].get().strip():
            target_path = Path(target)
            suffix = Path(target).suffix if profile_label in {"上架价格信息", "填充物流信息"} and Path(target).suffix else (".xls" if profile_label == "代入价格计算" else ".xlsx")
            path_vars["output"].set(str(target_path.with_name(target_path.stem + "_已填充" + suffix)))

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

    def _select_profile_for_target(self, target):
        label = self._profile_label_for_target(target)
        if label:
            self._show_profile_page(label)

    def _write_log(self, text):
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
        self.log.insert("end", text, message_tag or ())
        self.log.insert("end", "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def run_mapping(self):
        if self.running:
            return
        # Explorer's "Copy as path" includes quotes; the file picker does not.
        # Normalize the actual bound variables before saving or validating them.
        for variable in self._path_vars.values():
            value = variable.get().strip()
            if len(value) >= 2 and value.startswith('"') and value.endswith('"'):
                value = value[1:-1].strip()
            if value != variable.get():
                variable.set(value)
        if self._active_profile_label == "填充物流信息":
            for variable in self._profile_req05_vars["填充物流信息"].values():
                variable.set(variable.get().strip())
        elif self._active_profile_label == "上架选品信息":
            for variable in self._mainline_constant_vars.values():
                variable.set(variable.get().strip())
        self._save_paths()
        source = Path(self.source_var.get().strip())
        target = Path(self.target_var.get().strip())
        output = Path(self.output_var.get().strip())
        invalid_inputs = []
        for label, path, variable in (
            ("文件 A（源数据）", source, self.source_var),
            ("文件 B（目标文件）", target, self.target_var),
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
            self._show_active_detail("log", persist=False)
            self._write_log("路径校验失败：\n" + detail)
            MessageDialog.showwarning("缺少文件", detail, parent=self)
            return
        if not self.output_var.get().strip():
            MessageDialog.showwarning("缺少输出路径", "请选择输出文件路径。", parent=self)
            return
        effective_output = self._effective_output_path(output, target)
        if self._active_profile_label == "代入价格计算" and effective_output.suffix.lower() != ".xls":
            MessageDialog.showwarning("输出格式不支持", "代入价格计算的输出文件必须使用 .xls 格式。", parent=self)
            return
        if self._active_profile_label == "上架价格信息" and effective_output.suffix.lower() != target.suffix.lower():
            MessageDialog.showwarning("输出格式不支持", "上架价格信息的输出扩展名必须跟随文件 B。", parent=self)
            return
        if self._active_profile_label == "填充物流信息":
            if target.suffix.lower() != ".xlsx" or effective_output.suffix.lower() != ".xlsx":
                MessageDialog.showwarning("输出格式不支持", "填充物流信息的文件 B 和输出必须使用 .xlsx 格式。", parent=self)
                return
        if effective_output.resolve() in (target.resolve(), source.resolve()):
            MessageDialog.showwarning("输出路径无效", "输出文件不能覆盖文件 A 或文件 B。", parent=self)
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
        self.status_var.set("正在处理...")
        self.last_output = None
        self._profile_last_outputs[self._active_profile_label] = None
        self.open_output_button.configure(state="disabled")
        self.summary_var.set("正在生成输出文件...")
        self.status_label.configure(style="Hint.TLabel")
        self.progress.start(12)
        self.running = True
        self.run_button.configure(state="disabled", text="正在填充...")
        for control in self.all_file_controls:
            control.configure(state="disabled")
        for control in self.req05_controls:
            control.configure(state="disabled")
        for control in self.req04_constant_controls:
            control.configure(state="disabled")
        for control in self.mainline_constant_controls:
            control.configure(state="disabled")
        for control in (self.mainline_constants_view_button, self.mainline_log_view_button):
            control.configure(state="disabled")
        self.profile_combo.configure(state="disabled")
        self._refresh_memory_controls()
        row_mode = self.row_mode_var.get()
        for button in self.row_mode_buttons:
            button.configure(state="disabled")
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
        self._show_active_detail("log", persist=False)
        threading.Thread(
            target=self._run_worker,
            args=(source, target, output, row_mode, profile, output_mode),
            kwargs=worker_kwargs,
            daemon=True,
        ).start()

    def _run_worker(self, source, target, output, row_mode="Visible", profile="Mainline",
                    output_mode="Replace", output_exists=True, shipping_template_id="",
                    fulfillment_center_id="", action_type="", mainline_constants=None,
                    req04_unit_constants=None):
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
                }, 1, output_mode, output_exists)
                return
            if not MAPPER.is_file():
                self._schedule_finish({
                    "success": False,
                    "message": f"映射脚本不存在：{MAPPER}。请重新安装完整的应用程序。",
                }, 1, output_mode, output_exists)
                return
            completed = subprocess.run(
                command,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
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
            self._schedule_finish(payload, completed.returncode, output_mode, output_exists)
        except Exception as exc:  # pragma: no cover - UI error path
            self._schedule_finish({"success": False, "message": str(exc)}, 1, output_mode, output_exists)

    def _schedule_finish(self, payload, returncode, output_mode, output_exists):
        if self._closing:
            return
        try:
            self.after(0, self._finish, payload, returncode, output_mode, output_exists)
        except (tk.TclError, RuntimeError):
            # The user may close the window while the worker is still running.
            # There is no UI left to restore in that case.
            return

    def _finish(self, payload, returncode, output_mode=None, output_exists=True):
        self.running = False
        self.progress.stop()
        self.progress.configure(value=0)
        self.run_button.configure(state="normal", text="开始填充")
        for control in self.all_file_controls:
            control.configure(state="normal")
        for control in self.req05_controls:
            control.configure(state="normal")
        for control in self.req04_constant_controls:
            control.configure(state="normal")
        for control in self.mainline_constant_controls:
            control.configure(state="normal")
        for control in (self.mainline_constants_view_button, self.mainline_log_view_button):
            control.configure(state="normal")
        self.profile_combo.configure(state="readonly")
        self._refresh_memory_controls()
        self._update_row_mode_controls()
        if payload.get("success") and returncode == 0:
            self.summary_var.set(f"读取 {payload.get('rowsRead', 0)} 行    写入 {payload.get('rowsWritten', 0)} 行    跳过隐藏 {payload.get('rowsHiddenSkipped', 0)} 行")
            output_path = payload.get("output") or self.output_var.get()
            if output_path:
                self.last_output = Path(output_path).resolve()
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


if __name__ == "__main__":
    app = ShelfAssistant()
    app.mainloop()
