
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import tkinter.font as tkfont

class ScrollableFrame(ttk.Frame):
    def __init__(self, parent, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)

        self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0)
        vscroll = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=vscroll.set)

        vscroll.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        # The frame you will put your content in:
        self.interior = ttk.Frame(self.canvas)
        self.win_id = self.canvas.create_window((0, 0), window=self.interior, anchor="nw")

        # Resize scrollregion whenever interior changes
        self.interior.bind("<Configure>", self._on_interior_configure)
        # Keep the interior frame width in sync with the canvas width
        self.canvas.bind("<Configure>", self._on_canvas_configure)

        # Mousewheel support
        self.interior.bind("<Enter>", self._bind_mousewheel)
        self.interior.bind("<Leave>", self._unbind_mousewheel)

    def _on_interior_configure(self, event):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event):
        # match interior width to canvas width
        self.canvas.itemconfigure(self.win_id, width=event.width)

    # Windows & macOS wheel
    def _on_mousewheel(self, event):
        # On Windows, event.delta is multiples of 120
        self.canvas.yview_scroll(-int(event.delta/120), "units")

    # Linux wheel events
    def _on_wheel_up(self, event):   self.canvas.yview_scroll(-1, "units")
    def _on_wheel_down(self, event): self.canvas.yview_scroll( 1, "units")

    def _bind_mousewheel(self, _):
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)   # Win/mac
        self.canvas.bind_all("<Button-4>", self._on_wheel_up)       # X11
        self.canvas.bind_all("<Button-5>", self._on_wheel_down)     # X11

    def _unbind_mousewheel(self, _):
        self.canvas.unbind_all("<MouseWheel>")
        self.canvas.unbind_all("<Button-4>")
        self.canvas.unbind_all("<Button-5>")