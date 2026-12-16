"""审计离线工具箱

两个功能：对方科目自动生成、银行流水自动核对。
纯本地运行，不联网；原始文件只读，结果另存为新文件。

界面按 DESIGN.md（Deloitte Inspired）：黑色顶部导航、白色画布、单一青蓝强调色
#007cb0、思源黑体字阶（内置 Noto Sans SC 可变字体，SIL OFL 1.1）、胶囊按钮、细线直角卡片、
黑色页脚 + 青蓝 8px 分隔带。

命令行自检：python main.py --selftest
"""
from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import traceback
from datetime import datetime
from pathlib import Path

APP_NAME = "审计离线工具箱"
APP_VERSION = "1.9.0"
BRAND_LINE = "本软件是免费的，如果你花钱了就被骗了"
FOOTER_NOTE = "纯本地运行 · 不联网 · 原始文件只读"
REPO_URL = "https://github.com/9host-bot/audit-offline-tool"

if getattr(sys, "frozen", False):
    APP_DIR = Path(sys.executable).resolve().parent
else:
    APP_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(APP_DIR))

from engine import aging, bank, confirmation, counterparty, tableio  # noqa: E402

RES_DIR = Path(getattr(sys, "_MEIPASS", APP_DIR)) / "assets"
FONT_DIR = RES_DIR / "fonts"


def asset(name: str) -> Path:
    return RES_DIR / name


def _register_bundled_fonts() -> list[str]:
    """把随 exe 分发的字体注册到当前进程。

    用 AddFontResourceExW + FR_PRIVATE：只对本进程可见，不写系统字体目录，
    也不需要管理员权限。注册后 Tk 就能按族名找到它们。
    """
    if sys.platform != "win32" or not FONT_DIR.is_dir():
        return []
    import ctypes

    FR_PRIVATE = 0x10
    added: list[str] = []
    for path in sorted(FONT_DIR.iterdir()):
        if path.suffix.lower() not in (".ttf", ".otf", ".ttc"):
            continue
        try:
            count = ctypes.windll.gdi32.AddFontResourceExW(str(path), FR_PRIVATE, 0)
        except Exception:  # noqa: BLE001
            count = 0
        if count:
            added.append(path.name)
    return added
from engine.tableio import TableError  # noqa: E402

# ---------------------------------------------------------------- 设计令牌

C = {
    "primary": "#007cb0",
    "primary_hover": "#006a97",
    "link": "#0076a8",
    "ink": "#000000",
    "charcoal": "#53565a",
    "on_primary": "#ffffff",
    "canvas": "#ffffff",
    "warm": "#d0d0ce",
    "nav": "#000000",
    "hairline": "#d0d0ce",
    "soft": "#ededed",
    "divider": "#707070",
    "error": "#d23939",
    "green": "#c4e9ad",
    "muted": "#c9c9c9",
}

PX = 0.75   # 规范用 px，Tk 用 pt

# 显示器缩放系数，由 _enable_high_dpi() 在创建窗口前按实际 DPI 设定：
# 96 DPI（100%）为 1.0，192 DPI（200%）为 2.0。
SCALE = 1.0


def _screen_scale() -> float:
    """当前主显示器的缩放倍数。"""
    if sys.platform != "win32":
        return 1.0
    import ctypes
    try:
        hdc = ctypes.windll.user32.GetDC(0)
        dpi = ctypes.windll.gdi32.GetDeviceCaps(hdc, 88)   # LOGPIXELSX
        ctypes.windll.user32.ReleaseDC(0, hdc)
        if dpi:
            return max(1.0, dpi / 96.0)
    except Exception:  # noqa: BLE001
        pass
    return 1.0


def _enable_high_dpi() -> None:
    """在创建任何窗口之前声明 DPI 感知，并据此确定缩放系数。

    不声明的话，Windows 会把整个窗口按 96 DPI 渲染成位图再拉伸到实际分辨率，
    高缩放屏上文字和圆角都会发虚——这正是界面"看起来分辨率很低"的原因。
    """
    global SCALE
    if sys.platform != "win32":
        return
    import ctypes

    user32 = ctypes.windll.user32
    try:
        func = user32.SetProcessDpiAwarenessContext
        func.argtypes = [ctypes.c_void_p]
        func.restype = ctypes.c_bool
        func(ctypes.c_void_p(-4))          # PER_MONITOR_AWARE_V2
    except Exception:  # noqa: BLE001
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:  # noqa: BLE001
            try:
                user32.SetProcessDPIAware()
            except Exception:  # noqa: BLE001
                pass
    SCALE = _screen_scale()


def _window_dpi(root) -> int:
    """窗口所在显示器的 DPI；取不到时按 96 处理。"""
    if sys.platform != "win32":
        return 96
    import ctypes
    try:
        func = ctypes.windll.user32.GetDpiForWindow
        func.argtypes = [ctypes.c_void_p]
        func.restype = ctypes.c_uint
        return int(func(ctypes.c_void_p(root.winfo_id()))) or 96
    except Exception:  # noqa: BLE001
        return 96


def _calibrate_scale(root) -> None:
    """按窗口所在显示器的 DPI 校准缩放系数，只在启动时算一次。

    GetDeviceCaps 取的是主显示器；如果程序在多屏的副屏上启动会有偏差，
    GetDpiForWindow 更准。不做运行时监视——单显示器场景用不上。
    """
    global SCALE
    dpi = _window_dpi(root)
    if dpi:
        SCALE = max(1.0, dpi / 96.0)


def _work_area():
    """桌面工作区（不含任务栏），返回 (x, y, width, height)；失败时返回 None。"""
    if sys.platform != "win32":
        return None
    import ctypes
    import ctypes.wintypes as wt

    rect = wt.RECT()
    try:
        if ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0):
            return (rect.left, rect.top, rect.right - rect.left, rect.bottom - rect.top)
    except Exception:  # noqa: BLE001
        pass
    return None


def dp(value: float) -> int:
    """逻辑像素（96 DPI 下的设计尺寸）→ 当前屏幕的物理像素。"""
    return max(0, int(round(value * SCALE)))


def px(value: float) -> int:
    """设计像素 → Tk 点值。Tk 会再按 DPI 把点换算回物理像素，故此处不乘 SCALE。"""
    return max(8, int(round(value * PX)))


def _photo_from_png(png: bytes):
    """PNG 字节 → Tk PhotoImage。

    走 base64 而不是 PIL.ImageTk：ImageTk 依赖 _imagingtk 扩展，
    打包成 exe 后容易找不到；PhotoImage 直接吃 PNG 更稳。
    """
    import base64
    import tkinter as tk

    return tk.PhotoImage(data=base64.b64encode(png).decode("ascii"))


def _scaled_photo(master, path: Path, factor: float = 1.0):
    """按屏幕缩放重采样图片，避免高 DPI 下被系统整体放大而发虚。"""
    import io

    from PIL import Image

    image = Image.open(path).convert("RGBA")
    ratio = SCALE * factor
    if abs(ratio - 1.0) > 0.01:
        size = (max(1, int(round(image.width * ratio))),
                max(1, int(round(image.height * ratio))))
        image = image.resize(size, Image.LANCZOS)
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    return _photo_from_png(buffer.getvalue())


class Type:
    """字阶。

    只使用可自由商用的字体：思源黑体（Source Han Sans）与 Noto Sans CJK
    同源同设计，均为 SIL OFL 1.1，允许免费商用、随软件分发、修改后沿用同协议。
    微软雅黑不在候选里——它由方正授权微软"随系统显示"，商业发布需另取得授权。
    """

    def __init__(self, root):
        import tkinter.font as tkfont
        families = set(tkfont.families(root))

        def pick(*names):
            for name in names:
                if name in families:
                    return name
            return "TkDefaultFont"

        # 只用可自由商用的字体：思源黑体 / Noto Sans CJK 同为 SIL OFL 1.1。
        # 不再把「微软雅黑」列入候选——它由方正授权微软，商业发布需另行取得授权。
        #
        # 打包进 exe 的是 Noto Sans SC 可变字体（一个文件涵盖 7 个字重），
        # 所以把它排在最前：标题、正文、按钮都能用真字重，不靠 GDI 合成粗体。
        # 后面几个是同一套字形的其他发布名，用于字体没打进包时的兜底。
        self.regular = pick("Noto Sans SC", "Noto Sans CJK SC", "Noto Sans SC Regular",
                            "思源黑体", "Source Han Sans SC", "Source Han Sans CN",
                            "Source Han Sans", "Segoe UI")
        self.light = pick("思源黑体 Light", "Source Han Sans SC Light", "Source Han Sans Light",
                          "Noto Sans SC Light", self.regular)
        self.medium = pick("思源黑体 Medium", "Source Han Sans SC Medium", "Source Han Sans Medium",
                           "Noto Sans SC Medium", self.regular)

    def get(self, px_size: float, bold: bool = False):
        family = self.regular if bold else self.light
        return (family, px(px_size), "bold" if bold else "normal")

    def display_sm(self):
        return self.get(28, True)

    def heading_lg(self):
        return self.get(24, True)

    def heading_md(self):
        return self.get(20, True)

    def heading_sm(self):
        return self.get(18, True)

    def body_lg(self):
        return self.get(18)

    def body(self):
        return self.get(16)

    def small(self):
        return self.get(14)

    def caption(self):
        # 小字用常规字重，Light 在 9pt 下偏细
        return (self.regular, px(12), "normal")

    def fine(self):
        return self.get(10)

    def button(self):
        return (self.medium, px(14), "normal")

    def nav(self):
        return (self.medium, px(14), "normal")


def _measure(widget, font, text):
    import tkinter.font as tkfont
    return tkfont.Font(root=widget, font=font).measure(text)


# ---------------------------------------------------------------- 控件

class PillButton:
    """胶囊按钮：实心青蓝（primary）／青蓝描边（outline）／纯文字（text）。

    圆角用 PIL 按 4 倍超采样绘制、再 LANCZOS 缩回目标尺寸，然后作为图片贴到
    Canvas 上。Tk Canvas 的 create_oval / create_arc 没有抗锯齿，直接画会看到
    明显的阶梯状边缘——尤其是在把窗口按 100% 渲染再拉伸的高分屏上更丑。
    """

    def __init__(self, master, text, command, kind="primary", fonts=None,
                 height=None, side="left"):
        import tkinter as tk

        self.kind = kind
        self.command = command
        self.text = text
        self.font = fonts.button() if fonts else ("Segoe UI", 10)
        self._enabled = True
        self._height = dp(height or 38)
        pad = 76 if kind != "text" else 28
        self._width = _measure(master, self.font, text) + dp(pad)
        self.canvas = tk.Canvas(master, width=self._width, height=self._height, bd=0,
                                highlightthickness=0, bg=master["bg"], cursor="hand2")
        self.canvas.pack(side=side)
        self._images: dict[str, object] = {}
        self._build_images()
        self._paint()
        self.canvas.bind("<Button-1>", self._click)
        self.canvas.bind("<Enter>", lambda _e: self._paint(hover=True))
        self.canvas.bind("<Leave>", lambda _e: self._paint())

    def _palette(self, hover=False):
        if not self._enabled:
            if self.kind == "primary":
                return C["warm"], "", C["divider"]
            return C["canvas"], C["warm"], C["warm"]
        if self.kind == "primary":
            return (C["primary_hover"] if hover else C["primary"]), "", C["on_primary"]
        if self.kind == "outline":
            return C["canvas"], C["primary"], C["primary"]
        return C["canvas"], "", C["link"]

    def _rounded(self, fill: str, outline: str):
        import io

        from PIL import Image, ImageDraw

        width, height = max(1, self._width), max(1, self._height)
        ss = 4
        image = Image.new("RGBA", (width * ss, height * ss), (0, 0, 0, 0))
        draw = ImageDraw.Draw(image)
        box = (0, 0, width * ss - 1, height * ss - 1)
        radius = (height * ss - 1) / 2
        if outline:
            draw.rounded_rectangle(box, radius=radius, fill=fill, outline=outline, width=ss)
        else:
            draw.rounded_rectangle(box, radius=radius, fill=fill)
        image = image.resize((width, height), Image.LANCZOS)
        buffer = io.BytesIO()
        image.save(buffer, format="PNG")
        return _photo_from_png(buffer.getvalue())

    def _build_images(self):
        if self.kind == "text":
            return
        saved = self._enabled
        for key, enabled, hover in (("normal", True, False), ("hover", True, True),
                                    ("disabled", False, False)):
            self._enabled = enabled
            fill, outline, _ = self._palette(hover)
            self._images[key] = self._rounded(fill, outline or "")
        self._enabled = saved

    def _paint(self, hover=False):
        self.canvas.delete("all")
        if self.kind != "text":
            key = "disabled" if not self._enabled else ("hover" if hover else "normal")
            photo = self._images.get(key)
            if photo is not None:
                self.canvas.create_image(0, 0, image=photo, anchor="nw")
        _, _, text_color = self._palette(hover)
        self.canvas.create_text(self._width / 2, self._height / 2,
                                text=self.text, fill=text_color, font=self.font)

    def _click(self, _event):
        if self._enabled and self.command:
            self.command()

    def set_enabled(self, enabled: bool):
        self._enabled = enabled
        self.canvas.configure(cursor="hand2" if enabled else "arrow")
        self._paint()


def show_about(app):
    """「关于」对话框：版本、运行环境、字体授权、仓库地址。"""
    import platform
    import tkinter as tk
    import webbrowser

    root = app.root
    win = tk.Toplevel(root)
    win.title("关于")
    win.configure(bg=C["canvas"])
    win.resizable(False, False)
    win.transient(root)

    head = tk.Frame(win, bg=C["nav"], height=dp(88))
    head.pack(fill="x")
    head.pack_propagate(False)
    tk.Label(head, text=APP_NAME, bg=C["nav"], fg=C["on_primary"],
             font=app.fonts.heading_md()).pack(anchor="w", padx=dp(24), pady=(dp(18), dp(0)))
    tk.Label(head, text=f"版本 {APP_VERSION}", bg=C["nav"], fg=C["muted"],
             font=app.fonts.caption()).pack(anchor="w", padx=dp(24), pady=(dp(2), 0))
    tk.Frame(win, bg=C["primary"], height=dp(8)).pack(fill="x")

    body = tk.Frame(win, bg=C["canvas"])
    body.pack(fill="both", expand=True, padx=dp(24), pady=(dp(18), dp(10)))

    tk.Label(body, text="对方科目自动生成 · 银行流水自动核对 · 账龄自动划分",
             bg=C["canvas"], fg=C["ink"], font=app.fonts.body()).pack(anchor="w")
    tk.Label(body, text="纯本地运行，不联网，不上传账套；原始 Excel 只读。",
             bg=C["canvas"], fg=C["charcoal"], font=app.fonts.small()).pack(
        anchor="w", pady=(dp(4), dp(16)))

    tk.Frame(body, bg=C["hairline"], height=max(1, dp(1))).pack(fill="x", pady=(dp(0), dp(14)))

    try:
        tk_version = root.tk.call("info", "patchlevel")
    except Exception:  # noqa: BLE001
        tk_version = "—"
    rows = [
        ("运行环境", f"Python {platform.python_version()} · Tk {tk_version} · {platform.system()}"),
        ("内置字体", "Noto Sans SC（SIL Open Font License 1.1）"),
        ("许可证", "MIT License"),
        ("仓库", REPO_URL.replace("https://", "")),
    ]
    grid = tk.Frame(body, bg=C["canvas"])
    grid.pack(fill="x")
    for i, (key, value) in enumerate(rows):
        tk.Label(grid, text=key, bg=C["canvas"], fg=C["charcoal"], width=7, anchor="w",
                 font=app.fonts.caption()).grid(row=i, column=0, sticky="w", pady=dp(3))
        tk.Label(grid, text=value, bg=C["canvas"], fg=C["ink"],
                 font=app.fonts.caption()).grid(row=i, column=1, sticky="w", pady=dp(3))

    tk.Label(body, text="本软件是免费的，如果你花钱了就被骗了", bg=C["canvas"],
             fg=C["charcoal"], font=app.fonts.caption()).pack(anchor="w", pady=(dp(16), dp(0)))

    bar = tk.Frame(win, bg=C["canvas"])
    bar.pack(fill="x", padx=dp(24), pady=(dp(0), dp(16)))
    PillButton(bar, "关闭", win.destroy, "outline", app.fonts, 36, side="right")
    PillButton(bar, "打开仓库", lambda: webbrowser.open(REPO_URL), "primary",
               app.fonts, 36, side="right")

    win.bind("<Escape>", lambda _e: win.destroy())
    win.update_idletasks()
    x = root.winfo_rootx() + (root.winfo_width() - win.winfo_width()) // 2
    y = root.winfo_rooty() + max(dp(40), (root.winfo_height() - win.winfo_height()) // 3)
    win.geometry(f"+{x}+{y}")
    win.grab_set()
    win.focus_set()


class NavBar:
    """纯黑导航条：字标靠左，链接靠右，活动项带青蓝下划线。"""

    def __init__(self, master, fonts, on_select, on_about=None):
        import tkinter as tk
        self.frame = tk.Frame(master, bg=C["nav"], height=dp(64))
        self.frame.pack(fill="x")
        self.frame.pack_propagate(False)
        self.links = {}

        tk.Label(self.frame, text=APP_NAME, bg=C["nav"], fg=C["on_primary"],
                 font=fonts.get(18, True)).pack(side="left", padx=(dp(32), dp(40)))

        right = tk.Frame(self.frame, bg=C["nav"])
        right.pack(side="right", padx=(dp(0), dp(32)))
        for key, label in (("home", "首页"), ("counterparty", "对方科目生成"),
                   ("bank", "银行流水核对"), ("aging", "账龄自动划分"),
                   ("confirmation", "银行询证函")):
            holder = tk.Frame(right, bg=C["nav"])
            holder.pack(side="left", padx=(dp(26), dp(0)))
            text = tk.Label(holder, text=label, bg=C["nav"], fg=C["muted"],
                            font=fonts.nav(), cursor="hand2")
            text.pack()
            line = tk.Frame(holder, bg=C["nav"], height=max(2, dp(2)))
            line.pack(fill="x", pady=(dp(6), dp(0)))
            text.bind("<Button-1>", lambda _e, k=key: on_select(k))
            self.links[key] = (text, line)

        if on_about is not None:
            about = tk.Label(right, text="关于", bg=C["nav"], fg=C["on_primary"],
                             font=fonts.nav(), cursor="hand2")
            about.pack(side="left", padx=(dp(30), dp(0)))
            about.bind("<Button-1>", lambda _e: on_about())

    def set_active(self, key: str):
        for name, (text, line) in self.links.items():
            active = name == key
            text.config(fg=C["on_primary"] if active else C["muted"])
            line.config(bg=C["primary"] if active else C["nav"])


class Footer:
    """黑色页脚，上方 8px 青蓝分隔带。"""

    def __init__(self, master, fonts):
        import tkinter as tk
        bar = tk.Frame(master, bg=C["nav"])
        bar.pack(fill="x", side="bottom")
        tk.Frame(master, bg=C["primary"], height=dp(8)).pack(fill="x", side="bottom")
        inner = tk.Frame(bar, bg=C["nav"])
        inner.pack(fill="x", padx=dp(32), pady=dp(12))
        tk.Label(inner, text=f"© 2026 {APP_NAME}", bg=C["nav"], fg=C["warm"],
                 font=fonts.fine()).pack(side="left")
        tk.Label(inner, text=f"{FOOTER_NOTE}　|　{BRAND_LINE}", bg=C["nav"], fg=C["warm"],
                 font=fonts.fine()).pack(side="right")


class Card:
    """白底、1px 细线、直角。"""

    def __init__(self, master, padding=None):
        import tkinter as tk
        padding = dp(16) if padding is None else padding
        self.frame = tk.Frame(master, bg=C["canvas"],
                              highlightbackground=C["hairline"],
                              highlightthickness=max(1, dp(1)))
        self.body = tk.Frame(self.frame, bg=C["canvas"])
        self.body.pack(fill="both", expand=True, padx=padding, pady=padding)

    def pack(self, **kwargs):
        self.frame.pack(**kwargs)
        return self


class ScrollBody:
    """竖向滚动容器。"""

    def __init__(self, master):
        import tkinter as tk
        from tkinter import ttk
        self.outer = tk.Frame(master, bg=C["canvas"])
        self.canvas = tk.Canvas(self.outer, bg=C["canvas"], highlightthickness=0, bd=0)
        self.vbar = ttk.Scrollbar(self.outer, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=C["canvas"])
        self._id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vbar.set)
        self.inner.bind("<Configure>",
                        lambda _e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self._id, width=e.width))
        self.canvas.bind("<Enter>", lambda _e: self.canvas.bind_all("<MouseWheel>", self._wheel))
        self.canvas.bind("<Leave>", lambda _e: self.canvas.unbind_all("<MouseWheel>"))
        self.canvas.pack(side="left", fill="both", expand=True)
        self.vbar.pack(side="right", fill="y")

    def _wheel(self, event):
        self.canvas.yview_scroll(int(-event.delta / 120), "units")


def fluid_label(master, text, font, fg, bg=None, inset=12, **kwargs):
    """换行宽度跟着容器实际宽度走的标签。

    固定 wraplength 在窄窗口或大字号缩放下会超出容器，文字被裁掉一半；
    这里让换行宽度随 <Configure> 更新，窗口再窄也能完整显示。
    """
    import tkinter as tk

    label = tk.Label(master, text=text, font=font, fg=fg, bg=bg or master["bg"],
                     justify="left", anchor="w", **kwargs)

    def _fit(event):
        if event.width < 160:
            return
        target = event.width - dp(inset)
        try:
            current = int(float(label.cget("wraplength") or 0))
        except (TypeError, ValueError):
            current = 0
        if abs(current - target) > dp(6):
            label.configure(wraplength=target)

    label.bind("<Configure>", _fit)
    return label


def make_check(parent, text, variable, fonts):
    """原生复选框：白底、黑字、无边框，勾选为系统对勾而非 ttk 的叉。"""
    import tkinter as tk
    return tk.Checkbutton(parent, text=text, variable=variable, bg=C["canvas"], fg=C["ink"],
                          activebackground=C["canvas"], activeforeground=C["ink"],
                          selectcolor=C["canvas"], font=fonts.small(), bd=0,
                          highlightthickness=0, anchor="w", cursor="hand2", padx=dp(0))


class FileCard:
    """文件 → 工作表 → 表头行 → 字段映射。"""

    def __init__(self, master, title, scope, hint, fonts, on_loaded=None, eyebrow=""):
        import tkinter as tk
        from tkinter import ttk

        self.scope = scope
        self.path = None
        self.table = None
        self.headers = []
        self.on_loaded = on_loaded
        self.var_widgets = {}
        self.fonts = fonts

        self.frame = tk.Frame(master, bg=C["canvas"])
        head = tk.Frame(self.frame, bg=C["canvas"])
        head.pack(fill="x")
        if eyebrow:
            tk.Label(head, text=eyebrow, bg=C["canvas"], fg=C["primary"],
                     font=fonts.caption()).pack(anchor="w")
        tk.Label(head, text=title, bg=C["canvas"], fg=C["ink"],
                 font=fonts.heading_sm()).pack(anchor="w", pady=(dp(2), dp(0)))
        fluid_label(self.frame, hint, fonts.small(), C["charcoal"]).pack(
            fill="x", anchor="w", pady=(dp(4), dp(8)))

        row = tk.Frame(self.frame, bg=C["canvas"])
        row.pack(fill="x", pady=(dp(0), dp(6)))
        tk.Label(row, text="文件", bg=C["canvas"], fg=C["charcoal"], width=5, anchor="w",
                 font=fonts.small()).pack(side="left")
        self.var_path = tk.StringVar()
        tk.Entry(row, textvariable=self.var_path, relief="flat", bg=C["canvas"], fg=C["ink"],
                 font=fonts.small(), highlightthickness=1, highlightbackground=C["divider"],
                 highlightcolor=C["primary"], insertbackground=C["ink"]).pack(
            side="left", fill="x", expand=True, padx=(dp(0), dp(12)), ipady=dp(5))
        PillButton(row, "选择文件…", self.choose, "outline", fonts, 34)

        row2 = tk.Frame(self.frame, bg=C["canvas"])
        row2.pack(fill="x", pady=(dp(0), dp(6)))
        tk.Label(row2, text="工作表", bg=C["canvas"], fg=C["charcoal"], width=5, anchor="w",
                 font=fonts.small()).pack(side="left")
        self.var_sheet = tk.StringVar()
        self.cmb_sheet = ttk.Combobox(row2, textvariable=self.var_sheet, state="readonly",
                                      width=24, style="D.TCombobox")
        self.cmb_sheet.pack(side="left", padx=(dp(0), dp(22)))
        self.cmb_sheet.bind("<<ComboboxSelected>>", lambda _e: self.load_header())
        tk.Label(row2, text="表头行", bg=C["canvas"], fg=C["charcoal"],
                 font=fonts.small()).pack(side="left")
        self.var_header = tk.StringVar(value="1")
        ttk.Spinbox(row2, from_=1, to=50, width=5, textvariable=self.var_header,
                    style="D.TSpinbox", command=self.load_header).pack(side="left", padx=(dp(8), dp(0)))
        self.var_header.trace_add("write", lambda *_a: self.load_header())

        self.lbl_status = tk.Label(self.frame, text="尚未读取表头", bg=C["canvas"],
                                   fg=C["charcoal"], font=fonts.caption(), anchor="w")
        self.lbl_status.pack(fill="x", pady=(dp(2), dp(6)))

        self.mapping_frame = tk.Frame(self.frame, bg=C["canvas"])
        self.mapping_frame.pack(fill="x")

    def choose(self):
        from tkinter import filedialog, messagebox
        path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xls *.xlsm"), ("所有文件", "*.*")])
        if not path:
            return
        self.var_path.set(path)
        self.path = path
        try:
            sheets = tableio.list_sheets(path)
        except TableError as exc:
            messagebox.showerror("无法读取", str(exc), parent=self.frame)
            return
        if not sheets:
            messagebox.showerror("无法读取", "工作簿中没有可读取的工作表。", parent=self.frame)
            return
        self.cmb_sheet["values"] = sheets
        self.var_sheet.set(sheets[0])
        self.load_header()

    def load_header(self):
        if not self.path:
            return
        sheet = self.var_sheet.get()
        try:
            header_row = int(self.var_header.get())
        except (TypeError, ValueError):
            return
        if not sheet or header_row < 1:
            return
        try:
            table = tableio.read_table(self.path, sheet, header_row, limit=30000)
        except TableError as exc:
            self.lbl_status.config(text=str(exc), fg=C["error"])
            self.table = None
            return
        self.table = table
        self.headers = table.headers
        self.lbl_status.config(
            text=f"已读取　{len(table.headers)} 列 × {len(table.rows)} 行　·　第 {header_row} 行为表头，"
                 f"数据自第 {table.first_data_row} 行起", fg=C["primary"])
        self._build_mapping()
        if self.on_loaded:
            self.on_loaded(self)

    def _build_mapping(self):
        import tkinter as tk
        from tkinter import ttk

        for child in self.mapping_frame.winfo_children():
            child.destroy()
        self.var_widgets.clear()

        guess = tableio.guess_mapping(self.headers, self.scope)
        options = ["（未映射）"] + [f"{i + 1}. {h}" for i, h in enumerate(self.headers)]
        required = set(tableio.REQUIRED[self.scope])
        fields = tableio.candidates(self.scope)

        tk.Label(self.mapping_frame, text="字段映射", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small()).grid(row=0, column=0, sticky="w", pady=(dp(8), dp(4)))
        tk.Label(self.mapping_frame, text="带 * 为必需，其余可选", bg=C["canvas"], fg=C["charcoal"],
                 font=self.fonts.caption()).grid(row=0, column=1, columnspan=3, sticky="w", pady=(dp(8), dp(4)))

        rows = 1
        for idx, fid in enumerate(fields):
            label = tableio.field_label(fid) + (" *" if fid in required else "")
            col = 0 if idx % 2 == 0 else 2
            if idx % 2 == 0 and idx:
                rows += 1
            tk.Label(self.mapping_frame, text=label, bg=C["canvas"],
                     fg=C["ink"] if fid in required else C["charcoal"],
                     font=self.fonts.caption(), width=15, anchor="w").grid(
                row=rows, column=col, sticky="w", pady=dp(1))
            var = tk.StringVar()
            cmb = ttk.Combobox(self.mapping_frame, textvariable=var, values=options,
                               state="readonly", width=22, style="D.TCombobox")
            cmb.grid(row=rows, column=col + 1, sticky="w", padx=(dp(0), dp(24)), pady=dp(1))
            if fid in guess:
                var.set(options[guess[fid] + 1])
            self.var_widgets[fid] = (var, cmb)

    def mapping(self) -> dict:
        result = {}
        for fid, (var, _cmb) in self.var_widgets.items():
            value = var.get()
            if not value or value.startswith("（未映射）"):
                continue
            try:
                result[fid] = int(value.split(".", 1)[0]) - 1
            except (ValueError, IndexError):
                continue
        return result

    def is_ready(self) -> bool:
        return bool(self.path) and bool(self.table)

    def column_values(self, fid: str, limit: int = 40000) -> list[str]:
        mapping = self.mapping()
        if fid not in mapping or self.table is None:
            return []
        index = mapping[fid]
        seen, out = set(), []
        for row in self.table.rows[:limit]:
            value = row[index] if index < len(row) else None
            text = "" if value is None else str(value).strip()
            if text and text not in seen:
                seen.add(text)
                out.append(text)
        return out


# ---------------------------------------------------------------- 页面

class Page:
    eyebrow = ""
    title = ""
    intro = ""

    def __init__(self, master, app):
        import tkinter as tk
        self.app = app
        self.fonts = app.fonts
        self.frame = tk.Frame(master, bg=C["canvas"])
        self.log_text = None

        head = tk.Frame(self.frame, bg=C["canvas"])
        head.pack(fill="x", padx=dp(32), pady=(dp(20), dp(0)))
        if self.eyebrow:
            tk.Label(head, text=self.eyebrow, bg=C["canvas"], fg=C["primary"],
                     font=self.fonts.caption()).pack(anchor="w")
        if self.title:
            tk.Label(head, text=self.title, bg=C["canvas"], fg=C["ink"],
                     font=self.fonts.heading_lg()).pack(anchor="w", pady=(dp(4), dp(0)))
        if self.intro:
            fluid_label(head, self.intro, self.fonts.small(), C["charcoal"]).pack(
                fill="x", anchor="w", pady=(dp(4), dp(0)))

    def log(self, text: str):
        widget = self.log_text
        if widget is None:
            return
        try:
            widget.config(state="normal")
            widget.insert("end", str(text).rstrip() + "\n")
            widget.see("end")
            widget.config(state="disabled")
        except Exception:  # noqa: BLE001
            pass

    def make_log(self, parent, height=5):
        import tkinter as tk
        wrap = tk.Frame(parent, bg=C["canvas"], highlightbackground=C["hairline"],
                        highlightthickness=1)
        head = tk.Frame(wrap, bg=C["canvas"])
        head.pack(fill="x", padx=dp(12), pady=(dp(8), dp(0)))
        tk.Label(head, text="运行记录", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small()).pack(side="left")
        text = tk.Text(wrap, height=height, bg=C["canvas"], fg=C["charcoal"], relief="flat",
                       font=self.fonts.caption(), wrap="word", padx=dp(10), pady=dp(8),
                       highlightthickness=0, bd=0)
        text.configure(state="disabled")
        text.pack(fill="both", expand=True, padx=dp(2), pady=(dp(2), dp(8)))
        self.log_text = text
        return wrap


class HomePage(Page):
    def __init__(self, master, app):
        import tkinter as tk
        super().__init__(master, app)

        hero = tk.Frame(self.frame, bg=C["nav"])
        hero.pack(fill="x")
        hero.columnconfigure(0, weight=1)
        inner = tk.Frame(hero, bg=C["nav"])
        inner.grid(row=0, column=0, sticky="w", padx=(dp(32), dp(0)), pady=(dp(18), dp(16)))
        tk.Label(inner, text=APP_NAME, bg=C["nav"], fg=C["on_primary"],
                 font=self.fonts.display_sm()).pack(anchor="w")
        tk.Label(inner, text="对方科目自动生成　·　银行流水自动核对　·　账龄自动划分　·　银行询证函",
                 bg=C["nav"], fg=C["on_primary"], font=self.fonts.body_lg()).pack(anchor="w", pady=(dp(10), dp(0)))
        tk.Label(inner, text=FOOTER_NOTE, bg=C["nav"], fg=C["muted"],
                 font=self.fonts.small()).pack(anchor="w", pady=(dp(8), dp(0)))

        self._hero_photo = None
        hero_png = asset("hero.png")
        if hero_png.exists():
            try:
                self._hero_photo = _scaled_photo(hero, hero_png, 0.55)
                tk.Label(hero, image=self._hero_photo, bg=C["nav"], bd=0).grid(
                    row=0, column=1, sticky="e")
            except Exception:  # noqa: BLE001
                self._hero_photo = None
        tk.Frame(self.frame, bg=C["primary"], height=dp(8)).pack(fill="x")

        scroll = ScrollBody(self.frame)
        scroll.outer.pack(fill="both", expand=True)
        body = scroll.inner

        title_row = tk.Frame(body, bg=C["canvas"])
        title_row.pack(fill="x", padx=dp(32), pady=(dp(12), dp(6)))
        tk.Label(title_row, text="工具箱", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.heading_md()).pack(side="left")
        PillButton(title_row, "导出诊断日志", app.export_diagnostics, "outline", self.fonts, 34,
                   side="right")

        cards = tk.Frame(body, bg=C["canvas"])
        cards.pack(fill="x", padx=dp(32))
        cards.columnconfigure(0, weight=1, uniform="c")
        cards.columnconfigure(1, weight=1, uniform="c")
        cards.rowconfigure(0, weight=1, uniform="r")
        cards.rowconfigure(1, weight=1, uniform="r")

        items = (
            ("counterparty", "对方科目自动生成",
             "按凭证配对借贷，一对多按 FIFO 拆行；借贷不平的凭证整张标出。"),
            ("bank", "银行流水自动核对",
             "序时账与流水并排核对，证据分级；重复金额、组合、冲销等分别标注。"),
            ("aging", "账龄自动划分",
             "按往来单位逐笔还原未结算金额，算到基准日的账龄。期初、红字、方向异常分开处理。"),
            ("confirmation", "银行询证函",
             "按银行分组生成 14 项版询证函：录入账户即出 Word，抬头、基准日、回函信息自动填。"),
        )
        for idx, (key, title, desc) in enumerate(items):
            card = Card(cards, padding=dp(14))
            row_i, col_i = divmod(idx, 2)
            card.frame.grid(row=row_i, column=col_i, sticky="nsew",
                            padx=(dp(0), dp(12)) if col_i == 0 else (dp(0), dp(0)),
                            pady=(dp(0), dp(12)) if row_i == 0 else (dp(0), dp(0)))
            tk.Label(card.body, text=f"0{idx + 1}", bg=C["canvas"], fg=C["primary"],
                     font=self.fonts.caption()).pack(anchor="w")
            tk.Label(card.body, text=title, bg=C["canvas"], fg=C["ink"],
                     font=self.fonts.heading_sm()).pack(anchor="w", pady=(dp(4), dp(8)))
            fluid_label(card.body, desc, self.fonts.small(), C["charcoal"], inset=44).pack(
                fill="x", anchor="w")
            holder = tk.Frame(card.body, bg=C["canvas"])
            holder.pack(anchor="w", pady=(dp(10), dp(0)))
            PillButton(holder, "进入", lambda k=key: app.show(k), "primary", self.fonts, 36)

        band = tk.Frame(body, bg=C["green"])
        band.pack(fill="x", pady=(dp(14), dp(0)))
        band_in = tk.Frame(band, bg=C["green"])
        band_in.pack(fill="x", padx=dp(32), pady=dp(10))
        tk.Label(band_in, text="使用约定", bg=C["green"], fg=C["ink"],
                 font=self.fonts.heading_sm()).pack(anchor="w", pady=(dp(0), dp(8)))
        for line in (
            "原始 Excel 只读，结果另存为「原文件名_对方科目结果.xlsx」「原文件名_银行流水核对结果.xlsx」，同名自动加序号。",
            "表头不一定在第 1 行：导入后先确认表头所在行；字段映射会自动猜，猜错可手动改。",
            "结果里带颜色的行代表不同状态，汇总页有图例；浅红与橙色行务必人工复核。",
            "全程离线，不联网、不上传账套。",
        ):
            fluid_label(band_in, "·　" + line, self.fonts.small(), C["ink"], C["green"]).pack(
                fill="x", anchor="w", pady=dp(1))

        tk.Frame(body, bg=C["canvas"], height=dp(8)).pack(fill="x")


class CounterpartyPage(Page):
    eyebrow = "01 · 对方科目"
    title = "对方科目自动生成"
    intro = "读一份序时账，按凭证把借贷两方配对，生成每一行的对方科目。一对多按 FIFO 拆行，保证每行金额与对方相符。"

    def __init__(self, master, app):
        import tkinter as tk
        from tkinter import ttk
        super().__init__(master, app)

        actions = tk.Frame(self.frame, bg=C["canvas"])
        actions.pack(side="bottom", fill="x", padx=dp(32), pady=(dp(2), dp(8)))
        self.log_wrap = self.make_log(self.frame, height=2)
        self.log_wrap.pack(side="bottom", fill="x", padx=dp(32), pady=(dp(0), dp(14)))

        scroll = ScrollBody(self.frame)
        scroll.outer.pack(side="top", fill="both", expand=True, padx=dp(32), pady=(dp(12), dp(6)))
        body = scroll.inner

        card = Card(body, padding=dp(16))
        card.pack(fill="x")
        self.file_card = FileCard(
            card.body, "序时账", "journal",
            "支持 .xlsx / .xls。必要字段：日期、摘要、科目名称 + 借方金额或贷方金额（或方向 + 金额）。"
            "凭证编号强烈建议映射，用于按凭证分组。", self.fonts)
        self.file_card.frame.pack(fill="x")

        opt = Card(body, padding=dp(16))
        opt.pack(fill="x", pady=(dp(12), dp(0)))
        tk.Label(opt.body, text="金额格式", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small()).pack(anchor="w", pady=(dp(0), dp(8)))
        self.var_mode = tk.StringVar(value="split")
        ttk.Radiobutton(opt.body, text="借方金额 + 贷方金额（两列）", value="split",
                        variable=self.var_mode, style="D.TRadiobutton").pack(side="left", padx=(dp(0), dp(28)))
        ttk.Radiobutton(opt.body, text="方向 + 金额（一列方向、一列金额）", value="single",
                        variable=self.var_mode, style="D.TRadiobutton").pack(side="left")

        opt2 = tk.Frame(opt.body, bg=C["canvas"])
        opt2.pack(fill="x", pady=(dp(10), dp(0)))
        self.var_check_date = tk.BooleanVar(value=True)
        make_check(opt2, "日期无法识别的行标记为错误", self.var_check_date, self.fonts).pack(
            side="left", padx=(dp(0), dp(28)))
        self.var_split = tk.BooleanVar(value=True)
        make_check(opt2, "一对多按 FIFO 拆行（取消则并列一行）", self.var_split, self.fonts).pack(side="left")

        self.btn_run = PillButton(actions, "开始生成对方科目", self.run, "primary", self.fonts, 40)
        self.btn_open = PillButton(actions, "打开结果所在文件夹", self.app.open_result_dir, "outline",
                                   self.fonts, 40)
        self.btn_open.set_enabled(False)
        self.progress = ttk.Progressbar(actions, mode="indeterminate", length=dp(160),
                                        style="D.Horizontal.TProgressbar")
        self.progress.pack(side="left", padx=(dp(16), dp(0)))

    def run(self):
        if not self.file_card.is_ready():
            self.app.alert("请先选择序时账文件并读取表头。")
            return
        options = counterparty.Options(mode=self.var_mode.get(),
                                       check_date=self.var_check_date.get(),
                                       split_rows=self.var_split.get())
        args = dict(path=self.file_card.path, sheet=self.file_card.var_sheet.get(),
                    header_row=int(self.file_card.var_header.get()),
                    mapping=self.file_card.mapping(), options=options)

        def task():
            return counterparty.run(**args)

        self.app.run_async(task, self.on_done, self.btn_run, self.progress)

    def on_done(self, result):
        self.app.result_dir = result.output_path.parent if result.output_path else None
        self.btn_open.set_enabled(True)
        self.app.last_stats = {"功能": "对方科目自动生成", **result.stats}
        self.log(f"已生成：{result.output_path}")
        self.log(f"原始数据 {result.stats['input_rows']} 行，输出 {result.stats['output_rows']} 行，"
                 f"正常 {result.stats['normal_rows']} 行，数据错误 {result.stats['error_rows']} 行。")
        for msg in result.messages:
            self.log("！ " + msg)
        for warn in result.warnings:
            self.log("！ " + warn)
        self.app.alert("生成完成", f"结果已保存到：\n{result.output_path}")


class BankPage(Page):
    eyebrow = "02 · 银行流水"
    title = "银行流水自动核对"
    intro = "序时账（指定银行账户）与银行流水并排核对。金额与方向必须一致，再按摘要、对方户名、流水号、期次加权判断。"

    def __init__(self, master, app):
        import tkinter as tk
        from tkinter import ttk
        super().__init__(master, app)

        actions = tk.Frame(self.frame, bg=C["canvas"])
        actions.pack(side="bottom", fill="x", padx=dp(32), pady=(dp(2), dp(8)))
        self.log_wrap = self.make_log(self.frame, height=2)
        self.log_wrap.pack(side="bottom", fill="x", padx=dp(32), pady=(dp(0), dp(14)))

        scroll = ScrollBody(self.frame)
        scroll.outer.pack(side="top", fill="both", expand=True, padx=dp(32), pady=(dp(12), dp(6)))
        body = scroll.inner

        card = Card(body, padding=dp(16))
        card.pack(fill="x")
        self.journal_card = FileCard(
            card.body, "序时账", "journal",
            "必要字段：日期、摘要、科目名称、金额（借方/贷方 或 方向+金额）。映射科目名称后，下方会列出候选银行账户。",
            self.fonts, on_loaded=self.refresh_accounts)
        self.journal_card.frame.pack(fill="x")

        acct = Card(body, padding=dp(20))
        acct.pack(fill="x", pady=(dp(16), dp(0)))
        tk.Label(acct.body, text="本次核对银行账户", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small()).pack(anchor="w")
        tk.Label(acct.body, text="取自「科目名称」实际取值，银行类已排在前面；也可手动输入下级科目",
                 bg=C["canvas"], fg=C["charcoal"], font=self.fonts.caption()).pack(anchor="w", pady=(dp(2), dp(8)))
        row = tk.Frame(acct.body, bg=C["canvas"])
        row.pack(fill="x")
        self.var_account = tk.StringVar()
        self.cmb_account = ttk.Combobox(row, textvariable=self.var_account, width=40,
                                        style="D.TCombobox")
        self.cmb_account.pack(side="left")
        self.var_children = tk.BooleanVar(value=True)
        make_check(row, "包含下级科目", self.var_children, self.fonts).pack(side="left", padx=(dp(20), dp(0)))
        self.var_foreign = tk.BooleanVar(value=False)
        make_check(row, "外币账户（用原币金额核对）", self.var_foreign, self.fonts).pack(
            side="left", padx=(dp(20), dp(0)))

        bcard = Card(body, padding=dp(20))
        bcard.pack(fill="x", pady=(dp(16), dp(0)))
        self.bank_card = FileCard(
            bcard.body, "银行流水", "bank",
            "必要字段：交易日期、摘要 + 支出金额/收入金额（或 方向+金额）。对方户名与流水号强烈建议映射，用于重复金额消歧。",
            self.fonts)
        self.bank_card.frame.pack(fill="x")

        adv = Card(body, padding=dp(20))
        adv.pack(fill="x", pady=(dp(16), dp(0)))
        tk.Label(adv.body, text="高级设置", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small()).pack(anchor="w", pady=(dp(0), dp(8)))
        r1 = tk.Frame(adv.body, bg=C["canvas"])
        r1.pack(fill="x")
        tk.Label(r1, text="日期窗口：序时账日期允许落在银行交易日前", bg=C["canvas"],
                 fg=C["charcoal"], font=self.fonts.small()).pack(side="left")
        self.var_back = tk.StringVar(value="15")
        ttk.Spinbox(r1, from_=0, to=365, width=5, textvariable=self.var_back,
                    style="D.TSpinbox").pack(side="left", padx=(dp(8), dp(4)))
        tk.Label(r1, text="天、后", bg=C["canvas"], fg=C["charcoal"],
                 font=self.fonts.small()).pack(side="left")
        self.var_forward = tk.StringVar(value="31")
        ttk.Spinbox(r1, from_=0, to=365, width=5, textvariable=self.var_forward,
                    style="D.TSpinbox").pack(side="left", padx=(dp(8), dp(4)))
        tk.Label(r1, text="天", bg=C["canvas"], fg=C["charcoal"],
                 font=self.fonts.small()).pack(side="left")

        r2 = tk.Frame(adv.body, bg=C["canvas"])
        r2.pack(fill="x", pady=(dp(10), dp(0)))
        self.var_extend = tk.BooleanVar(value=True)
        make_check(r2, "对残余项做扩展核对，范围", self.var_extend, self.fonts).pack(side="left")
        self.var_months = tk.StringVar(value="7")
        ttk.Spinbox(r2, from_=0, to=36, width=5, textvariable=self.var_months,
                    style="D.TSpinbox").pack(side="left", padx=(dp(8), dp(4)))
        tk.Label(r2, text="个月（仅用于金额唯一且文本证据充分的残余项）", bg=C["canvas"],
                 fg=C["charcoal"], font=self.fonts.caption()).pack(side="left")

        self.btn_run = PillButton(actions, "开始银行流水核对", self.run, "primary", self.fonts, 40)
        self.btn_open = PillButton(actions, "打开结果所在文件夹", self.app.open_result_dir, "outline",
                                   self.fonts, 40)
        self.btn_open.set_enabled(False)
        self.progress = ttk.Progressbar(actions, mode="indeterminate", length=dp(160),
                                        style="D.Horizontal.TProgressbar")
        self.progress.pack(side="left", padx=(dp(16), dp(0)))

    def refresh_accounts(self, card):
        values = card.column_values("account")
        self.cmb_account["values"] = values
        if values:
            preferred = [v for v in values if "银行存款" in v or "银行" in v]
            self.var_account.set(preferred[0] if preferred else values[0])
            self.log(f"序时账「科目名称」共 {len(values)} 个取值，已按相关性排序并选中首个银行账户。")

    def run(self):
        if not self.journal_card.is_ready():
            self.app.alert("请先选择序时账文件并读取表头。")
            return
        if not self.bank_card.is_ready():
            self.app.alert("请先选择银行流水文件并读取表头。")
            return
        account = self.var_account.get().strip()
        if not account:
            self.app.alert("请选择本次要核对的银行账户。")
            return
        try:
            back = int(self.var_back.get())
            forward = int(self.var_forward.get())
            months = int(self.var_months.get())
        except ValueError:
            self.app.alert("日期窗口与扩展范围必须是整数。")
            return
        if not (0 <= back <= 365 and 0 <= forward <= 365):
            self.app.alert("常规日期范围必须在 0～365 天之间。")
            return
        if not (0 <= months <= 36):
            self.app.alert("扩展核对范围必须在 0～36 个月之间。")
            return

        options = bank.Options(back_days=back, forward_days=forward, extend_months=months,
                               extend=self.var_extend.get(), foreign_currency=self.var_foreign.get(),
                               include_children=self.var_children.get())
        args = dict(
            journal_path=self.journal_card.path, journal_sheet=self.journal_card.var_sheet.get(),
            journal_header=int(self.journal_card.var_header.get()), journal_map=self.journal_card.mapping(),
            bank_path=self.bank_card.path, bank_sheet=self.bank_card.var_sheet.get(),
            bank_header=int(self.bank_card.var_header.get()), bank_map=self.bank_card.mapping(),
            account=account, options=options)

        def task():
            return bank.run(**args)

        self.app.run_async(task, self.on_done, self.btn_run, self.progress)

    def on_done(self, result):
        self.app.result_dir = result.output_path.parent if result.output_path else None
        self.btn_open.set_enabled(True)
        self.app.last_stats = {"功能": "银行流水自动核对", **result.stats}
        self.log(f"已生成：{result.output_path}")
        for msg in result.messages:
            self.log(msg)
        for warn in result.warnings:
            self.log("！ " + warn)
        self.app.alert("核对完成",
                       "\n".join(result.messages[:2]) + f"\n\n结果已保存到：\n{result.output_path}")


class AgingPage(Page):
    eyebrow = "03 · 账龄"
    title = "账龄自动划分"
    intro = ("按往来单位把未结算的发生额逐笔还原：先欠先还逐笔冲销，剩下的按基准日算账龄。"
             "期初余额、红字冲减、余额方向异常分别处理。")

    def __init__(self, master, app):
        import tkinter as tk
        from tkinter import ttk
        super().__init__(master, app)

        actions = tk.Frame(self.frame, bg=C["canvas"])
        actions.pack(side="bottom", fill="x", padx=dp(32), pady=(dp(2), dp(8)))
        self.log_wrap = self.make_log(self.frame, height=2)
        self.log_wrap.pack(side="bottom", fill="x", padx=dp(32), pady=(dp(0), dp(14)))

        scroll = ScrollBody(self.frame)
        scroll.outer.pack(side="top", fill="both", expand=True, padx=dp(32), pady=(dp(12), dp(6)))
        body = scroll.inner

        card = Card(body, padding=dp(16))
        card.pack(fill="x")
        self.file_card = FileCard(
            card.body, "往来明细账", "aging",
            "支持 .xlsx / .xls。必要字段：日期、往来单位、科目名称 + 借方金额 / 贷方金额。"
            "科目名称用来判断余额方向：应收类看借方，应付类看贷方。", self.fonts)
        self.file_card.frame.pack(fill="x")

        opt = Card(body, padding=dp(16))
        opt.pack(fill="x", pady=(dp(12), dp(0)))

        row = tk.Frame(opt.body, bg=C["canvas"])
        row.pack(fill="x")
        tk.Label(row, text="基准日", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small()).pack(side="left")
        self.var_base = tk.StringVar(value=f"{datetime.now().year}-12-31")
        tk.Entry(row, textvariable=self.var_base, relief="flat", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small(), width=12, highlightthickness=1,
                 highlightbackground=C["divider"], highlightcolor=C["primary"],
                 insertbackground=C["ink"]).pack(side="left", padx=(dp(8), dp(20)), ipady=dp(4))

        tk.Label(row, text="区间", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small()).pack(side="left")
        self.var_scheme = tk.StringVar(value="按年四档")
        ttk.Combobox(row, textvariable=self.var_scheme, state="readonly", width=10,
                     values=["按年四档", "按月六档"], style="D.TCombobox").pack(
            side="left", padx=(dp(8), dp(20)))

        tk.Label(row, text="余额方向", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small()).pack(side="left")
        self.var_side = tk.StringVar(value="自动判断")
        ttk.Combobox(row, textvariable=self.var_side, state="readonly", width=10,
                     values=["自动判断", "借方余额", "贷方余额"], style="D.TCombobox").pack(
            side="left", padx=(dp(8), dp(16)))
        tk.Label(row, text="按科目名称区分应收 / 应付", bg=C["canvas"],
                 fg=C["charcoal"], font=self.fonts.caption()).pack(side="left")

        sep = tk.Frame(opt.body, bg=C["hairline"], height=max(1, dp(1)))
        sep.pack(fill="x", pady=(dp(14), dp(12)))

        row4 = tk.Frame(opt.body, bg=C["canvas"])
        row4.pack(fill="x")
        tk.Label(row4, text="期初余额", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small()).pack(side="left")
        self.var_opening = tk.StringVar(value="oldest")
        ttk.Radiobutton(row4, text="无上期表：归最老一档并标记", value="oldest",
                        variable=self.var_opening, style="D.TRadiobutton").pack(
            side="left", padx=(dp(8), dp(20)))
        ttk.Radiobutton(row4, text="有上期账龄表：按档位结转", value="carry",
                        variable=self.var_opening, style="D.TRadiobutton").pack(side="left")

        row5 = tk.Frame(opt.body, bg=C["canvas"])
        row5.pack(fill="x", pady=(dp(10), dp(0)))
        tk.Label(row5, text="上期表", bg=C["canvas"], fg=C["charcoal"],
                 font=self.fonts.small()).pack(side="left")
        self.var_prev = tk.StringVar()
        tk.Entry(row5, textvariable=self.var_prev, relief="flat", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small(), width=32, highlightthickness=1,
                 highlightbackground=C["divider"], highlightcolor=C["primary"],
                 insertbackground=C["ink"]).pack(side="left", padx=(dp(8), dp(10)), ipady=dp(4))
        PillButton(row5, "选择…", self.choose_previous, "outline", self.fonts, 32)
        tk.Label(row5, text="上期基准日", bg=C["canvas"], fg=C["charcoal"],
                 font=self.fonts.small()).pack(side="left", padx=(dp(18), dp(8)))
        self.var_prev_base = tk.StringVar(value=f"{datetime.now().year - 1}-12-31")
        tk.Entry(row5, textvariable=self.var_prev_base, relief="flat", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small(), width=10, highlightthickness=1,
                 highlightbackground=C["divider"], highlightcolor=C["primary"],
                 insertbackground=C["ink"]).pack(side="left", ipady=dp(4))

        tk.Label(opt.body, text="上期表默认读第一个工作表、第 1 行表头；需要一个往来单位列，"
                                "以及与本期间同名的金额列",
                 bg=C["canvas"], fg=C["charcoal"], font=self.fonts.caption()).pack(
            anchor="w", pady=(dp(8), dp(0)))

        self.btn_run = PillButton(actions, "开始划分账龄", self.run, "primary", self.fonts, 40)
        self.btn_open = PillButton(actions, "打开结果所在文件夹", self.app.open_result_dir, "outline",
                                   self.fonts, 40)
        self.btn_open.set_enabled(False)
        self.progress = ttk.Progressbar(actions, mode="indeterminate", length=dp(160),
                                        style="D.Horizontal.TProgressbar")
        self.progress.pack(side="left", padx=(dp(16), 0))

    def choose_previous(self):
        from tkinter import filedialog
        path = filedialog.askopenfilename(
            title="选择上期账龄表",
            filetypes=[("Excel 文件", "*.xlsx *.xls *.xlsm"), ("所有文件", "*.*")])
        if path:
            self.var_prev.set(path)

    def run(self):
        from engine.textutil import parse_date

        if not self.file_card.is_ready():
            self.app.alert("请先选择往来明细账并读取表头。")
            return

        base = parse_date(self.var_base.get().strip(), None)
        if base is None:
            self.app.alert("基准日格式不对", "请按 2025-12-31 的格式填写基准日。")
            return

        scheme = "month" if self.var_scheme.get().startswith("按月") else "year"
        side = {"自动判断": "auto", "借方余额": "debit", "贷方余额": "credit"}.get(
            self.var_side.get(), "auto")
        previous = None
        prev_base = None
        if self.var_opening.get() == "carry":
            prev_path = self.var_prev.get().strip()
            if not prev_path:
                self.app.alert("缺少上期账龄表", "选择了按上期表结转，请先选择上期账龄表。")
                return
            prev_base = parse_date(self.var_prev_base.get().strip(), None)
            if prev_base is None:
                self.app.alert("上期基准日格式不对", "请按 2024-12-31 的格式填写。")
                return
            try:
                sheets = tableio.list_sheets(prev_path)
                if not sheets:
                    self.app.alert("上期表读不了", "文件里没有可读的工作表。")
                    return
                previous, warns = aging.load_previous(
                    prev_path, sheets[0], 1, aging.SCHEMES.get(scheme, aging.YEAR_BUCKETS))
            except TableError as exc:
                self.app.alert("上期表读不了", str(exc))
                return
            for warn in warns:
                self.log("！ " + warn)
            if not previous:
                self.log("！ 上期表没有读到可用数据，期初将按「归入最老一档」处理。")

        options = aging.Options(base_date=base, scheme=scheme, side=side,
                                opening=self.var_opening.get(), prev_base=prev_base)
        args = dict(path=self.file_card.path, sheet=self.file_card.var_sheet.get(),
                    header_row=int(self.file_card.var_header.get()),
                    mapping=self.file_card.mapping(), options=options, previous=previous)

        def task():
            return aging.run(**args)

        self.app.run_async(task, self.on_done, self.btn_run, self.progress)

    def on_done(self, result):
        self.app.result_dir = result.output_path.parent if result.output_path else None
        self.btn_open.set_enabled(True)
        self.app.last_stats = {"功能": "账龄自动划分", **result.stats}
        self.log(f"已生成：{result.output_path}")
        self.log(f"读取 {result.stats['input_rows']} 行，{result.stats['groups']} 个单位，"
                 f"期末余额 {result.stats['balance']}，未核销 {result.stats['detail']} 笔。")
        for msg in result.messages:
            self.log("！ " + msg)
        self.app.alert("划分完成", f"结果已保存到：\n{result.output_path}")


class ConfirmationPage(Page):
    eyebrow = "04 · 询证函"
    title = "银行询证函"
    intro = ("按银行分组生成 14 项版银行询证函：填写事务所与公司信息、录入银行账户，"
             "每家银行一份 Word。第 1 项存款明细自动带出，其余项按策略填「无」。")

    FIELDS = [
        ("company", "公司名称", 24), ("firm", "会计师事务所", 24),
        ("year", "年度", 6), ("base_date", "基准日", 12),
        ("prefix", "编号前缀", 10), ("reply_address", "回函地址", 38),
        ("contact", "联系人", 10), ("phone", "电话", 14),
        ("postcode", "邮编", 8), ("email", "电子邮箱", 22),
    ]
    ACC_COLS = [
        ("bank", "银行名称", 18), ("account_no", "银行账号", 20), ("currency", "币种", 6),
        ("account_type", "账户类型", 8), ("balance", "余额", 12), ("rate", "利率", 7),
        ("remark", "备注", 12),
    ]

    def __init__(self, master, app):
        import tkinter as tk
        from tkinter import ttk
        super().__init__(master, app)
        self.acc_rows: list[dict] = []

        actions = tk.Frame(self.frame, bg=C["canvas"])
        actions.pack(side="bottom", fill="x", padx=dp(32), pady=(dp(2), dp(8)))
        self.log_wrap = self.make_log(self.frame, height=1)
        self.log_wrap.pack(side="bottom", fill="x", padx=dp(32), pady=(dp(0), dp(10)))

        scroll = ScrollBody(self.frame)
        scroll.outer.pack(side="top", fill="both", expand=True, padx=dp(32), pady=(dp(10), dp(6)))
        body = scroll.inner

        defaults = {
            "year": str(datetime.now().year),
            "base_date": f"{datetime.now().year}-12-31",
            "prefix": f"{datetime.now().year}-YH-",
        }

        # ---------- 基本信息（3 行）+ 输出与策略
        cfg_card = Card(body, padding=dp(12))
        cfg_card.pack(fill="x")
        tk.Label(cfg_card.body, text="基本信息", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small()).pack(anchor="w", pady=(dp(0), dp(4)))
        self.vars = {}

        def field(row, key, label, width, default=""):
            tk.Label(row, text=label, bg=C["canvas"], fg=C["charcoal"],
                     font=self.fonts.caption()).pack(side="left")
            var = tk.StringVar(value=default)
            tk.Entry(row, textvariable=var, width=width, relief="flat", bg=C["canvas"], fg=C["ink"],
                     font=self.fonts.caption(), highlightthickness=1,
                     highlightbackground=C["divider"], highlightcolor=C["primary"],
                     insertbackground=C["ink"]).pack(side="left", padx=(dp(6), dp(14)),
                                                       ipady=dp(3))
            self.vars[key] = var

        r1 = tk.Frame(cfg_card.body, bg=C["canvas"])
        r1.pack(fill="x", pady=dp(2))
        field(r1, "company", "公司名称", 20)
        field(r1, "firm", "会计师事务所", 20)
        field(r1, "year", "年度", 5, defaults["year"])

        r2 = tk.Frame(cfg_card.body, bg=C["canvas"])
        r2.pack(fill="x", pady=dp(2))
        field(r2, "base_date", "基准日", 11, defaults["base_date"])
        field(r2, "prefix", "编号前缀", 9, defaults["prefix"])
        field(r2, "reply_address", "回函地址", 26)

        r3 = tk.Frame(cfg_card.body, bg=C["canvas"])
        r3.pack(fill="x", pady=dp(2))
        field(r3, "contact", "联系人", 9)
        field(r3, "phone", "电话", 11)
        field(r3, "postcode", "邮编", 6)
        field(r3, "email", "电子邮箱", 17)

        tk.Frame(cfg_card.body, bg=C["hairline"], height=max(1, dp(1))).pack(
            fill="x", pady=(dp(8), dp(6)))

        r4 = tk.Frame(cfg_card.body, bg=C["canvas"])
        r4.pack(fill="x", pady=dp(2))
        tk.Label(r4, text="输出目录", bg=C["canvas"], fg=C["charcoal"],
                 font=self.fonts.caption()).pack(side="left")
        self.var_out = tk.StringVar(value=str(Path.home() / "Documents" / "银行询证函"))
        tk.Entry(r4, textvariable=self.var_out, relief="flat", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.caption(), highlightthickness=1,
                 highlightbackground=C["divider"], highlightcolor=C["primary"],
                 insertbackground=C["ink"]).pack(side="left", fill="x", expand=True,
                                                padx=(dp(6), dp(10)), ipady=dp(3))
        PillButton(r4, "选择…", self.choose_output, "outline", self.fonts, 30)

        r5 = tk.Frame(cfg_card.body, bg=C["canvas"])
        r5.pack(fill="x", pady=(dp(6), dp(0)))
        tk.Label(r5, text="其余项", bg=C["canvas"], fg=C["charcoal"],
                 font=self.fonts.caption()).pack(side="left")
        self.var_blank = tk.StringVar(value="none")
        ttk.Radiobutton(r5, text="第 2–14 项统一填「无」（建议，空白格银行会退）", value="none",
                        variable=self.var_blank, style="D.TRadiobutton").pack(
            side="left", padx=(dp(6), dp(16)))
        ttk.Radiobutton(r5, text="留空，自己填", value="leave",
                        variable=self.var_blank, style="D.TRadiobutton").pack(side="left")

        # ---------- 银行账户
        acc_card = Card(body, padding=dp(12))
        acc_card.pack(fill="x", pady=(dp(10), dp(0)))
        tk.Label(acc_card.body, text="银行账户", bg=C["canvas"], fg=C["ink"],
                 font=self.fonts.small()).pack(anchor="w")
        tk.Label(acc_card.body, text="同一家银行的多个账号写相同银行名称，会合并到一份函证；银行名称就是抬头。",
                 bg=C["canvas"], fg=C["charcoal"], font=self.fonts.caption()).pack(
            anchor="w", pady=(dp(2), dp(6)))
        self.acc_grid = tk.Frame(acc_card.body, bg=C["canvas"])
        self.acc_grid.pack(fill="x")
        self._rebuild([{}])

        bar = tk.Frame(acc_card.body, bg=C["canvas"])
        bar.pack(fill="x", pady=(dp(6), dp(0)))
        PillButton(bar, "添加一行", lambda: self._rebuild(
            [self._row_values(r) for r in self.acc_rows] + [{}]), "outline", self.fonts, 30)

        # ---------- 动作栏
        self.btn_run = PillButton(actions, "开始生成询证函", self.run, "primary", self.fonts, 40)
        self.btn_open = PillButton(actions, "打开输出目录", self.open_output, "outline",
                                   self.fonts, 40)
        self.btn_open.set_enabled(True)
        self.progress = ttk.Progressbar(actions, mode="indeterminate", length=dp(160),
                                        style="D.Horizontal.TProgressbar")
        self.progress.pack(side="left", padx=(dp(16), 0))

    # ---------- 账户行
    def _row_values(self, row: dict) -> dict:
        return {key: row[key].get().strip() for key, _, _ in self.ACC_COLS}

    def _rebuild(self, data: list[dict]):
        import tkinter as tk
        for w in self.acc_grid.winfo_children():
            w.destroy()
        self.acc_rows = []
        for ci, (_key, label, _width) in enumerate(self.ACC_COLS):
            tk.Label(self.acc_grid, text=label, bg=C["canvas"], fg=C["charcoal"],
                     font=self.fonts.caption()).grid(row=0, column=ci, sticky="w",
                                                     padx=(dp(0), dp(6)), pady=(dp(0), dp(4)))
        tk.Label(self.acc_grid, text="", bg=C["canvas"]).grid(row=0, column=len(self.ACC_COLS))
        for values in data:
            self._add_row(values or {})

    def _add_row(self, values: dict):
        import tkinter as tk
        r = len(self.acc_rows) + 1
        row = {}
        for ci, (key, _label, width) in enumerate(self.ACC_COLS):
            entry = tk.Entry(self.acc_grid, width=width, relief="flat", bg=C["canvas"], fg=C["ink"],
                             font=self.fonts.caption(), highlightthickness=1,
                             highlightbackground=C["divider"], highlightcolor=C["primary"],
                             insertbackground=C["ink"])
            entry.grid(row=r, column=ci, sticky="w", padx=(dp(0), dp(6)), pady=dp(2), ipady=dp(3))
            if values.get(key):
                entry.insert(0, values[key])
            elif key == "currency":
                entry.insert(0, "CNY")
            elif key == "account_type":
                entry.insert(0, "基本户")
            row[key] = entry
        idx = len(self.acc_rows)
        remove = tk.Label(self.acc_grid, text="×", bg=C["canvas"], fg=C["charcoal"],
                          font=self.fonts.small(), cursor="hand2", padx=dp(4))
        remove.grid(row=r, column=len(self.ACC_COLS), sticky="w")
        remove.bind("<Button-1>", lambda _e, i=idx: self._remove_row(i))
        self.acc_rows.append(row)

    def _remove_row(self, idx: int):
        data = [self._row_values(row) for row in self.acc_rows]
        if 0 <= idx < len(data):
            data.pop(idx)
        if not data:
            data = [{}]
        self._rebuild(data)

    def choose_output(self):
        from tkinter import filedialog
        folder = filedialog.askdirectory(title="选择输出目录")
        if folder:
            self.var_out.set(folder)

    def open_output(self):
        d = self.var_out.get().strip()
        if d and Path(d).is_dir():
            os.startfile(d)  # noqa: S606
        else:
            self.app.alert("目录不存在", d or "请先选择输出目录。")

    # ---------- 生成
    def run(self):
        from decimal import Decimal, InvalidOperation

        from engine.textutil import parse_date

        cfg = {k: v.get().strip() for k, v in self.vars.items()}
        if not cfg["company"] or not cfg["firm"]:
            self.app.alert("缺少必填项", "公司名称和会计师事务所名称必须填写。")
            return
        try:
            year = int(cfg["year"])
        except ValueError:
            self.app.alert("年度格式不对", "请填写四位年份，如 2025。")
            return
        base = parse_date(cfg["base_date"], year)
        if base is None:
            self.app.alert("基准日格式不对", "请按 2025-12-31 的格式填写。")
            return

        accounts = []
        for row in self.acc_rows:
            v = self._row_values(row)
            if not v["bank"] and not v["account_no"]:
                continue
            if not v["bank"] or not v["account_no"]:
                self.app.alert("账户行不完整", "每一行都需要银行名称和银行账号；空行请删除。")
                return
            try:
                balance = Decimal(v["balance"].replace(",", "")) if v["balance"] else Decimal("0")
            except InvalidOperation:
                self.app.alert("余额不是数字", f"「{v['bank']}」账号 {v['account_no']} 的余额：{v['balance']}")
                return
            accounts.append(confirmation.Account(
                bank=v["bank"], account_no=v["account_no"], currency=v["currency"] or "CNY",
                account_type=v["account_type"] or "基本户", balance=balance,
                rate=v["rate"], remark=v["remark"]))
        if not accounts:
            self.app.alert("还没有银行账户", "至少录入一行：银行名称 + 账号。")
            return

        out_dir = self.var_out.get().strip()
        if not out_dir:
            self.app.alert("请选择输出目录")
            return

        config = confirmation.Config(
            company=cfg["company"], firm=cfg["firm"], year=year, base_date=base,
            reply_address=cfg["reply_address"], contact=cfg["contact"], phone=cfg["phone"],
            postcode=cfg["postcode"], email=cfg["email"], prefix=cfg["prefix"],
            blank_policy=self.var_blank.get())

        def task():
            return confirmation.run(config, accounts, out_dir)

        self.app.run_async(task, self.on_done, self.btn_run, self.progress)

    def on_done(self, result):
        self.app.result_dir = result.output_dir
        self.app.last_stats = {"功能": "银行询证函", **result.stats}
        self.log(f"已生成 {result.stats.get('files', 0)} 份，输出目录：{result.output_dir}")
        for msg in result.messages:
            self.log(msg)
        for warn in result.warnings:
            self.log("！ " + warn)
        names = "\n".join(f.name for f in result.files[:6])
        more = f"\n… 共 {len(result.files)} 份" if len(result.files) > 6 else ""
        self.app.alert("生成完成", f"{names}{more}\n\n输出目录：{result.output_dir}")


# ---------------------------------------------------------------- 应用

class App:
    def __init__(self):
        import tkinter as tk
        from tkinter import ttk  # noqa: F401

        self.result_dir = None
        self.last_stats = {}
        self.queue = queue.Queue()

        self.root = tk.Tk()
        # 先用窗口所在显示器的真实 DPI 校准一次，再据此锁定 Tk 的点值换算比例。
        _calibrate_scale(self.root)
        self.root.tk.call("tk", "scaling", SCALE * 96.0 / 72.0)
        self.root.title(f"{APP_NAME} v{APP_VERSION}")
        width, height = dp(1180), dp(800)
        area = _work_area()
        if area:
            area_x, area_y, area_w, area_h = area
        else:
            area_x, area_y = 0, 0
            area_w, area_h = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        title_bar = dp(40)          # 标题栏 + 边框的预留高度
        width = min(width, area_w - dp(32))
        height = min(height, area_h - title_bar - dp(16))
        pos_x = area_x + max(dp(8), (area_w - width) // 2)
        pos_y = area_y + max(dp(8), (area_h - height - title_bar) // 2)
        self.root.geometry(f"{width}x{height}+{pos_x}+{pos_y}")
        self.root.minsize(min(dp(900), width), min(dp(600), height))
        self.root.configure(bg=C["canvas"])

        icon = asset("icon.ico")
        if icon.exists():
            try:
                self.root.iconbitmap(default=str(icon))
            except Exception:  # noqa: BLE001
                pass

        self.fonts = Type(self.root)
        self._init_styles()

        self.nav = NavBar(self.root, self.fonts, lambda key: self.show(key),
                          lambda: show_about(self))
        Footer(self.root, self.fonts)

        self.content = tk.Frame(self.root, bg=C["canvas"])
        self.content.pack(fill="both", expand=True)

        self.pages = {}
        self.pages["home"] = HomePage(self.content, self)
        self.pages["counterparty"] = CounterpartyPage(self.content, self)
        self.pages["bank"] = BankPage(self.content, self)
        self.pages["aging"] = AgingPage(self.content, self)
        self.pages["confirmation"] = ConfirmationPage(self.content, self)
        for page in self.pages.values():
            page.frame.place(relx=0, rely=0, relwidth=1, relheight=1)

        self.show("home")
        self.root.after(120, self._drain)

    def _init_styles(self):
        from tkinter import ttk
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:  # noqa: BLE001
            pass
        f = self.fonts
        style.configure("D.TEntry", fieldbackground=C["canvas"], foreground=C["ink"],
                        bordercolor=C["divider"], borderwidth=1, padding=dp(6), font=f.small())
        style.map("D.TEntry", bordercolor=[("focus", C["primary"])])
        style.configure("D.TCombobox", fieldbackground=C["canvas"], background=C["canvas"],
                        foreground=C["ink"], bordercolor=C["divider"], arrowcolor=C["primary"],
                        padding=dp(4), font=f.caption())
        style.map("D.TCombobox",
                  fieldbackground=[("readonly", C["canvas"]), ("!readonly", C["canvas"])],
                  foreground=[("readonly", C["ink"])],
                  selectbackground=[("readonly", C["canvas"])],
                  selectforeground=[("readonly", C["ink"])],
                  bordercolor=[("focus", C["primary"])])
        style.configure("D.TSpinbox", fieldbackground=C["canvas"], foreground=C["ink"],
                        bordercolor=C["divider"], arrowcolor=C["primary"], padding=dp(4),
                        font=f.caption())
        style.configure("D.TCheckbutton", background=C["canvas"], foreground=C["ink"],
                        font=f.small(), focuscolor=C["canvas"])
        style.map("D.TCheckbutton", background=[("active", C["canvas"])])
        style.configure("D.TRadiobutton", background=C["canvas"], foreground=C["ink"],
                        font=f.small(), focuscolor=C["canvas"])
        style.map("D.TRadiobutton", background=[("active", C["canvas"])])
        style.configure("D.Horizontal.TProgressbar", background=C["primary"],
                        troughcolor=C["soft"], borderwidth=0, thickness=dp(4))

    def show(self, key: str):
        self.current_key = key
        for name, page in self.pages.items():
            if name == key:
                page.frame.lift()
            else:
                page.frame.lower()
        self.nav.set_active(key)

    def log(self, message: str):
        page = self.pages.get(getattr(self, "current_key", ""))
        if page is not None:
            page.log(message)

    def run_async(self, func, on_success, button, progress):
        button.set_enabled(False)
        progress.start(12)
        self.log("开始处理，请稍候…")

        def worker():
            try:
                result = func()
                self.queue.put(("ok", result, on_success))
            except TableError as exc:
                self.queue.put(("err", str(exc), None))
            except Exception as exc:  # noqa: BLE001
                self.queue.put(("err", f"{exc}\n\n{traceback.format_exc()}", None))
            finally:
                self.queue.put(("done", None, (button, progress)))

        threading.Thread(target=worker, daemon=True).start()

    def _drain(self):
        try:
            while True:
                kind, payload, extra = self.queue.get_nowait()
                if kind == "ok":
                    try:
                        extra(payload)
                    except Exception:  # noqa: BLE001
                        self.log(traceback.format_exc())
                elif kind == "err":
                    self.log("！ " + str(payload).splitlines()[0])
                    self.alert("处理失败", str(payload))
                elif kind == "done":
                    button, progress = extra
                    progress.stop()
                    button.set_enabled(True)
        except queue.Empty:
            pass
        self.root.after(120, self._drain)

    def alert(self, title: str, message: str = ""):
        from tkinter import messagebox
        if message:
            messagebox.showinfo(title, message, parent=self.root)
        else:
            messagebox.showinfo("提示", title, parent=self.root)

    def export_diagnostics(self):
        from tkinter import filedialog
        import platform
        default = f"审计离线工具箱_诊断日志_{datetime.now():%Y%m%d_%H%M%S}.txt"
        path = filedialog.asksaveasfilename(
            title="保存诊断日志", initialfile=default, defaultextension=".txt",
            filetypes=[("文本文件", "*.txt")], parent=self.root)
        if not path:
            return
        lines = [
            f"{APP_NAME} 诊断日志",
            f"生成时间：{datetime.now():%Y-%m-%d %H:%M:%S}",
            f"程序版本：{APP_VERSION}",
            f"Python：{platform.python_version()}",
            f"系统：{platform.system()} {platform.release()} ({platform.machine()})",
            f"打包运行：{'是' if getattr(sys, 'frozen', False) else '否（源码）'}",
            f"界面字体：{self.fonts.family}",
            "",
            "最近一次运行的统计（不含账簿明细、科目名称与金额）：",
        ]
        if self.last_stats:
            for key, value in self.last_stats.items():
                lines.append(f"  {key}: {value}")
        else:
            lines.append("  （本次启动后尚未运行任何功能）")
        lines += ["", "本日志不包含账簿明细、科目名称或原始数据，仅用于定位功能性问题。"]
        try:
            Path(path).write_text("\n".join(lines) + "\n", encoding="utf-8")
        except OSError as exc:
            self.alert("无法导出日志", str(exc))
            return
        self.alert("诊断日志已保存", path)

    def open_result_dir(self):
        target = self.result_dir
        if not target or not Path(target).exists():
            self.alert("还没有可打开的结果目录。")
            return
        try:
            if sys.platform == "win32":
                os.startfile(str(target))  # noqa: S606
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(target)])
            else:
                subprocess.Popen(["xdg-open", str(target)])
        except Exception as exc:  # noqa: BLE001
            self.alert("无法打开文件夹", f"{exc}\n请在文件资源管理器中手动打开：{target}")

    def run(self):
        self.root.mainloop()


# ---------------------------------------------------------------- 自检

def selftest() -> int:
    lines: list[str] = []

    def say(*parts):
        text = " ".join(str(p) for p in parts)
        lines.append(text)
        try:
            print(text)
        except Exception:  # noqa: BLE001
            pass

    argv = sys.argv
    sample_dir = APP_DIR / "样例数据"
    if "--selftest" in argv:
        idx = argv.index("--selftest")
        if idx + 1 < len(argv) and not argv[idx + 1].startswith("-"):
            sample_dir = Path(argv[idx + 1])

    journal = sample_dir / "样例_序时账.xlsx"
    bank_file = sample_dir / "样例_银行流水.xlsx"
    if not journal.exists() or not bank_file.exists():
        say("未找到样例数据：", sample_dir)
        _write_selftest_log(lines)
        return 2

    try:
        table = tableio.read_table(str(journal), "序时账", 1)
        mapping = tableio.guess_mapping(table.headers, "journal")
        say("序时账表头：", table.headers)
        say("识别字段：", {tableio.field_label(k): table.headers[v] for k, v in mapping.items()})
        res = counterparty.run(str(journal), "序时账", 1, mapping, counterparty.Options(mode="split"))
        say("对方科目结果：", res.stats)
        say("  输出：", res.output_path)

        b_table = tableio.read_table(str(bank_file), "流水", 1)
        b_map = tableio.guess_mapping(b_table.headers, "bank")
        accounts = bank.list_accounts(str(journal), "序时账", 1, mapping["account"])
        account = next((a for a in accounts if "工行" in a), accounts[0])
        say("候选账户：", accounts, "→ 选中", account)
        res2 = bank.run(str(journal), "序时账", 1, mapping,
                        str(bank_file), "流水", 1, b_map, account, bank.Options())
        say("核对结果：", res2.stats)
        for msg in res2.messages:
            say("  ", msg)
        for warn in res2.warnings:
            say(" !", warn)
        say("  输出：", res2.output_path)

        aging_file = sample_dir / "样例_往来明细账.xlsx"
        if aging_file.exists():
            import datetime as _dt
            a_table = tableio.read_table(str(aging_file), "往来明细账", 1)
            a_map = tableio.guess_mapping(a_table.headers, "aging")
            a_res = aging.run(str(aging_file), "往来明细账", 1, a_map,
                              aging.Options(base_date=_dt.date(2025, 12, 31)))
            say("账龄结果：", a_res.stats)
            for msg in a_res.messages:
                say("  ", msg)
            say("  输出：", a_res.output_path)

        # 询证函：内存数据直接生成到临时目录
        import tempfile as _tempfile
        from decimal import Decimal as _Dec
        cfg = confirmation.Config(company="样例公司", firm="样例会计师事务所", year=2025,
                                  base_date=_dt.date(2025, 12, 31), reply_address="样例回函地址",
                                  contact="张三", phone="010-00000000", postcode="100000",
                                  email="confirm@example.com", prefix="2025-YH-")
        accts = [confirmation.Account("样例银行", "6222000000000001", "CNY", "基本户",
                                      _Dec("100000"), "0.20%", "")]
        c_res = confirmation.run(cfg, accts, Path(_tempfile.mkdtemp()) / "yh")
        say("询证函结果：", c_res.stats)
        say("  输出：", c_res.files[0] if c_res.files else "（无）")
        code = 0
    except Exception as exc:  # noqa: BLE001
        say("自检失败：", exc)
        say(traceback.format_exc())
        code = 1
    _write_selftest_log(lines)
    return code


def _write_selftest_log(lines) -> None:
    try:
        (Path.cwd() / "自检结果.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass


def main():
    if "--selftest" in sys.argv:
        raise SystemExit(selftest())
    _enable_high_dpi()
    _register_bundled_fonts()
    App().run()


if __name__ == "__main__":
    main()
