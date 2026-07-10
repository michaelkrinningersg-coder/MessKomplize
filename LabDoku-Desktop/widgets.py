"""
LabDoku Desktop - Wiederverwendbare GUI-Bausteine
=================================================

Diese Widgets und Helfer stammen aus dem MessKomplize-Projekt und bilden
die gemeinsame "Handschrift" der Desktop-Apps (abgerundete Buttons,
verzoegerte Tooltips, Icon-Handling). Ergaenzt um ein zentrales
Farb-/Stil-Schema, das das helle Slate/Blau-Design von LabDoku nachbildet.
"""

import os
import sys
import tkinter as tk


# --- Zentrales Farb- und Stilschema (angelehnt an LabDoku-Web) ------------
class Style:
    BG = "#f1f5f9"           # slate-100  (App-Hintergrund)
    CARD = "#ffffff"          # Karten/Panels
    HEADER = "#0f172a"        # slate-900  (Header dunkel)
    HEADER_FG = "#f8fafc"
    TEXT = "#1e293b"          # slate-800
    MUTED = "#64748b"         # slate-500
    BORDER = "#cbd5e1"        # slate-300
    ACCENT = "#2563eb"        # blue-600   (Primaeraktion)
    ACCENT_DARK = "#1d4ed8"
    ACCENT_FG = "#ffffff"

    # Statusfarben
    STATUS_DRAFT = "#64748b"      # grau
    STATUS_IN_REVIEW = "#2563eb"  # blau
    STATUS_APPROVED = "#16a34a"   # gruen
    STATUS_ARCHIVED = "#dc2626"   # rot
    OVERDUE = "#dc2626"
    WARN_BG = "#fef2f2"           # rot-50
    OK_BG = "#f0fdf4"             # gruen-50

    FONT = "Segoe UI"
    FONT_FALLBACK = "Arial"

    @classmethod
    def font(cls, size=10, weight="normal"):
        # Segoe UI ist unter Windows Standard; Tk faellt sonst automatisch
        # auf eine aehnliche Schrift zurueck.
        return (cls.FONT, size, weight)


STATUS_COLORS = {
    "draft": Style.STATUS_DRAFT,
    "in_review": Style.STATUS_IN_REVIEW,
    "approved": Style.STATUS_APPROVED,
    "archived": Style.STATUS_ARCHIVED,
}


def get_asset_path(filename):
    """Findet Assets sowohl im Skript- als auch im PyInstaller-Modus."""
    base_path = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_path, filename)


def apply_window_icon(root):
    """Setzt das App-Icon (Icon.ico bevorzugt, sonst Icon.png)."""
    ico_path = get_asset_path("Icon.ico")
    png_path = get_asset_path("Icon.png")
    try:
        if os.path.exists(ico_path):
            root.iconbitmap(ico_path)
    except Exception:
        pass
    try:
        if os.path.exists(png_path):
            icon_image = tk.PhotoImage(file=png_path)
            root.iconphoto(True, icon_image)
            root._window_icon_image = icon_image  # Referenz halten
    except Exception:
        pass


class ToolTip:
    """Verzoegerter Mouseover-Hinweis (600 ms), wie in MessKomplize."""

    def __init__(self, widget, text):
        self.widget = widget
        self.text = text
        self.tipwindow = None
        self.id = None
        self.widget.bind("<Enter>", self.enter)
        self.widget.bind("<Leave>", self.leave)

    def enter(self, event=None):
        self.id = self.widget.after(600, self.showtip)

    def leave(self, event=None):
        if self.id:
            self.widget.after_cancel(self.id)
            self.id = None
        self.hidetip()

    def showtip(self, event=None):
        x = self.widget.winfo_rootx() + 20
        y = self.widget.winfo_rooty() + 20
        self.tipwindow = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        lbl = tk.Label(tw, text=self.text, justify=tk.LEFT, background="#ffffe0",
                       relief=tk.SOLID, borderwidth=1, font=("Arial", 9))
        lbl.pack(ipadx=3, ipady=3)

    def hidetip(self):
        if self.tipwindow:
            self.tipwindow.destroy()
            self.tipwindow = None


class RoundedButton(tk.Canvas):
    """Abgerundeter Button auf Canvas-Basis (aus MessKomplize uebernommen).

    Unterstuetzt Hover-Effekt und disabled-Zustand. Farben lassen sich
    zur Laufzeit aendern.
    """

    def __init__(self, parent, command=None, text="", textvariable=None, width=160,
                 height=40, radius=12, bg=Style.ACCENT, fg=Style.ACCENT_FG,
                 hover=None, font=None, state="normal"):
        super().__init__(parent, width=width, height=height, highlightthickness=0,
                         bd=0, relief="flat", bg=parent["bg"] if "bg" in parent.keys() else Style.BG)
        self._command = command
        self._text = text
        self._textvariable = textvariable
        self._width = width
        self._height = height
        self._radius = max(6, min(radius, width // 2, height // 2))
        self._bg = bg
        self._fg = fg
        self._hover = hover or _darken(bg)
        self._font = font or Style.font(10, "bold")
        self._state = state
        self._hovering = False
        self._trace_id = None

        if self._textvariable is not None:
            self._trace_id = self._textvariable.trace_add("write", lambda *a: self._redraw())

        self.bind("<Button-1>", self._on_click)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        # Bei Groessenaenderung (z. B. pack(fill="x")) die tatsaechliche
        # Breite uebernehmen, damit langer Text nicht abgeschnitten wird.
        self.bind("<Configure>", self._on_configure)
        self._redraw()

    def _on_configure(self, event):
        changed = False
        if event.width > 1 and event.width != self._width:
            self._width = event.width
            self._radius = max(6, min(self._radius, event.width // 2))
            changed = True
        if event.height > 1 and event.height != self._height:
            self._height = event.height
            changed = True
        if changed:
            self._redraw()

    def _on_click(self, event=None):
        if self._state != "disabled" and self._command:
            self._command()

    def _on_enter(self, event=None):
        self._hovering = True
        if self._state != "disabled":
            self.configure(cursor="hand2")
        self._redraw()

    def _on_leave(self, event=None):
        self._hovering = False
        self._redraw()

    def _current_text(self):
        if self._textvariable is not None:
            return self._textvariable.get()
        return self._text

    def _colors(self):
        if self._state == "disabled":
            return "#e2e8f0", "#94a3b8"
        if self._hovering:
            return self._hover, self._fg
        return self._bg, self._fg

    def _redraw(self):
        self.delete("all")
        fill_color, text_color = self._colors()
        w, h, r = self._width, self._height, self._radius
        points = [
            r, 0, w - r, 0, w, 0, w, r, w, h - r, w, h,
            w - r, h, r, h, 0, h, 0, h - r, 0, r, 0, 0,
        ]
        self.create_polygon(points, smooth=True, splinesteps=24,
                            fill=fill_color, outline=fill_color)
        self.create_text(w // 2, h // 2, text=self._current_text(),
                        fill=text_color, font=self._font)

    def config(self, **kwargs):
        if "command" in kwargs:
            self._command = kwargs.pop("command")
        if "text" in kwargs:
            self._text = kwargs.pop("text")
        if "bg" in kwargs:
            self._bg = kwargs.pop("bg")
            self._hover = _darken(self._bg)
        if "fg" in kwargs:
            self._fg = kwargs.pop("fg")
        if "font" in kwargs:
            self._font = kwargs.pop("font")
        if "state" in kwargs:
            self._state = kwargs.pop("state")
        if kwargs:
            super().config(**kwargs)
        self._redraw()

    configure = config


def _darken(hex_color, factor=0.85):
    """Verdunkelt eine Hex-Farbe fuer Hover-Effekte."""
    try:
        hex_color = hex_color.lstrip("#")
        r = int(hex_color[0:2], 16)
        g = int(hex_color[2:4], 16)
        b = int(hex_color[4:6], 16)
        r, g, b = int(r * factor), int(g * factor), int(b * factor)
        return f"#{r:02x}{g:02x}{b:02x}"
    except Exception:
        return hex_color


def make_badge(parent, text, color, fg="#ffffff"):
    """Kleines farbiges Status-Label ("Badge")."""
    lbl = tk.Label(parent, text=text, bg=color, fg=fg,
                   font=Style.font(8, "bold"), padx=8, pady=2)
    return lbl
