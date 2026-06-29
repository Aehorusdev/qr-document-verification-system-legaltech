"""
ui_widgets.py — Widgets y helpers UI reutilizables.
Tooltip, efecto hover, y colores semánticos compartidos.
"""

import tkinter as tk



C_EXPEDIDO_BG  = "#e8f5e9"
C_EXPEDIDO_FG  = "#1b5e20"
C_PENDIENTE_BG = "#fff8e1"
C_PENDIENTE_FG = "#5d4000"
C_VACIO_BG     = "#f3e5f5"
C_VACIO_FG     = "#4a148c"
C_HOVER_BTN    = "#1e4976"
C_HOVER_GREEN  = "#219150"



class Tooltip:
    """Tooltip simple que aparece al pasar el mouse sobre cualquier widget."""

    def __init__(self, widget, text):
        self.widget = widget
        self.text   = text
        self.win    = None
        widget.bind("<Enter>",  self._show)
        widget.bind("<Leave>",  self._hide)
        widget.bind("<Button>", self._hide)

    def _show(self, event=None):
        if self.win:
            return
        x = self.widget.winfo_rootx() + 20
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        self.win = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        tk.Label(
            tw, text=self.text,
            font=("Segoe UI", 9), bg="#fffde7", fg="#333",
            relief="solid", bd=1, padx=8, pady=4,
            wraplength=300, justify="left",
        ).pack()

    def _hide(self, event=None):
        if self.win:
            self.win.destroy()
            self.win = None


def tip(widget, text):
    """Atajo para crear un tooltip sobre un widget."""
    Tooltip(widget, text)



def hover(btn, color_normal, color_hover):
    """Agrega efecto hover visual a un botón tkinter."""
    btn.bind("<Enter>", lambda e: btn.config(bg=color_hover))
    btn.bind("<Leave>", lambda e: btn.config(bg=color_normal))
