#!/usr/bin/env python3
"""
BT Labels App.py — Tkinter GUI for generate_bt_labels.py

Double-click "BT Labels Generator.app" to launch,
or run directly:  python3 "BT Labels App.py"
"""

import sys
import threading
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext
from pathlib import Path

# Core logic lives next to this file
sys.path.insert(0, str(Path(__file__).parent))
import generate_bt_labels as core


# ── Colour palette (dark log area) ───────────────────────────────────────────
_BG        = "#1e1e1e"
_FG        = "#d4d4d4"
_SUCCESS   = "#4ec9b0"
_ERROR     = "#f48771"
_DIM       = "#888888"
_ACCENT    = "#0078d4"


class BTLabelsApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("BT Labels Generator")
        self.minsize(640, 500)
        self._output_path = None
        self._build_ui()
        self._center(700, 560)
        # Bring window to front on macOS
        self.lift()
        self.attributes("-topmost", True)
        self.after(200, lambda: self.attributes("-topmost", False))
        self.focus_force()

    # ── Layout ───────────────────────────────────────────────────────────────

    def _center(self, w: int, h: int):
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw - w) // 2}+{(sh - h) // 2}")

    def _build_ui(self):
        # ── Header ───────────────────────────────────────────────────────────
        hdr = ttk.Frame(self)
        hdr.pack(fill="x", padx=20, pady=(20, 8))

        ttk.Label(hdr, text="BT Labels Generator",
                  font=("", 20, "bold")).pack(anchor="w")
        ttk.Label(hdr, text="Generate a Bartender CSV from a Distro Schedule XLSM",
                  foreground="gray").pack(anchor="w")

        ttk.Separator(self).pack(fill="x", padx=20, pady=8)

        # ── File fields ───────────────────────────────────────────────────────
        form = ttk.Frame(self)
        form.pack(fill="x", padx=20, pady=4)
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="Schedule XLSM:").grid(
            row=0, column=0, sticky="w", pady=6)
        self._input_var = tk.StringVar()
        ttk.Entry(form, textvariable=self._input_var).grid(
            row=0, column=1, sticky="ew", padx=(8, 4))
        ttk.Button(form, text="Browse…",
                   command=self._browse_input).grid(row=0, column=2)

        ttk.Label(form, text="Output CSV:").grid(
            row=1, column=0, sticky="w", pady=6)
        self._output_var = tk.StringVar()
        ttk.Entry(form, textvariable=self._output_var).grid(
            row=1, column=1, sticky="ew", padx=(8, 4))
        ttk.Button(form, text="Browse…",
                   command=self._browse_output).grid(row=1, column=2)

        self._append_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            form,
            text="Update existing CSV — keep print status, add new labels only",
            variable=self._append_var,
        ).grid(row=2, column=1, columnspan=2, sticky="w", padx=(8, 4), pady=(2, 0))

        ttk.Separator(self).pack(fill="x", padx=20, pady=8)

        # ── Buttons ───────────────────────────────────────────────────────────
        btn_row = ttk.Frame(self)
        btn_row.pack(pady=4)

        self._gen_btn = ttk.Button(btn_row, text="⚡  Generate Labels",
                                   command=self._run)
        self._gen_btn.pack(side="left", padx=4)

        self._reveal_btn = ttk.Button(btn_row, text="Show in Finder",
                                      command=self._reveal, state="disabled")
        self._reveal_btn.pack(side="left", padx=4)

        # ── Log panel ─────────────────────────────────────────────────────────
        log_frame = ttk.LabelFrame(self, text="Log")
        log_frame.pack(fill="both", expand=True, padx=20, pady=(4, 4))

        self._log = scrolledtext.ScrolledText(
            log_frame, state="disabled", wrap="word",
            font=("Menlo", 11), background=_BG, foreground=_FG,
            insertbackground="white", relief="flat", borderwidth=0)
        self._log.pack(fill="both", expand=True, padx=4, pady=4)

        self._log.tag_config("info",    foreground=_FG)
        self._log.tag_config("dim",     foreground=_DIM)
        self._log.tag_config("success", foreground=_SUCCESS)
        self._log.tag_config("error",   foreground=_ERROR)

        # ── Status bar ────────────────────────────────────────────────────────
        self._status_var = tk.StringVar(value="Ready")
        status_bar = ttk.Frame(self)
        status_bar.pack(fill="x", side="bottom")
        ttk.Separator(status_bar).pack(fill="x")
        ttk.Label(status_bar, textvariable=self._status_var,
                  foreground="gray").pack(side="left", padx=12, pady=4)

    # ── File pickers ──────────────────────────────────────────────────────────

    def _browse_input(self):
        p = filedialog.askopenfilename(
            title="Select Distro Schedule",
            filetypes=[("Excel workbook", "*.xlsm *.xlsx"), ("All files", "*.*")])
        if not p:
            return
        self._input_var.set(p)
        # Auto-fill output next to the source file if still blank
        if not self._output_var.get():
            self._output_var.set(str(Path(p).parent / "BT_Labels.csv"))

    def _browse_output(self):
        current = self._output_var.get() or str(Path.home() / "BT_Labels.csv")
        p = filedialog.asksaveasfilename(
            title="Save CSV as",
            initialfile=Path(current).name,
            initialdir=str(Path(current).parent),
            defaultextension=".csv",
            filetypes=[("CSV file", "*.csv"), ("All files", "*.*")])
        if p:
            self._output_var.set(p)

    # ── Log helpers ───────────────────────────────────────────────────────────

    def _log_append(self, msg: str, tag: str = "info"):
        self._log.configure(state="normal")
        self._log.insert("end", msg + "\n", tag)
        self._log.see("end")
        self._log.configure(state="disabled")

    def _log_clear(self):
        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")

    # ── Generation ────────────────────────────────────────────────────────────

    def _run(self):
        input_str  = self._input_var.get().strip().strip("'\"")
        output_str = self._output_var.get().strip().strip("'\"")

        if not input_str:
            self._log_append("⚠  Please select a Schedule XLSM file.", "error")
            return
        if not output_str:
            self._log_append("⚠  Please specify an output CSV path.", "error")
            return

        self._log_clear()
        self._reveal_btn.configure(state="disabled")
        self._gen_btn.configure(state="disabled")
        self._status_var.set("Generating…")
        self._output_path = None
        append = self._append_var.get()

        def worker():
            import warnings, threading
            warnings.filterwarnings("ignore")
            try:
                def log(msg: str):
                    if msg.startswith("Written") or msg.startswith("\nBy"):
                        tag = "success"
                    elif msg.strip().startswith("Schedule") or msg.strip().startswith("Loaded"):
                        tag = "dim"
                    else:
                        tag = "info"
                    self.after(0, self._log_append, msg, tag)

                def extras_confirm(items):
                    """
                    Show the extras dialog on the main thread; block the
                    worker until the user closes it.  Returns list[bool]
                    aligned with `items`.
                    """
                    result  = [[False] * len(items)]
                    barrier = threading.Event()

                    def ask():
                        try:
                            result[0] = self._show_extras_dialog(items)
                        finally:
                            barrier.set()

                    self.after(0, ask)
                    barrier.wait()
                    return result[0]

                rows, by_cable, by_loc = core.generate(
                    Path(input_str), Path(output_str), log=log,
                    extras_confirm=extras_confirm, append=append)

                out_path = Path(output_str)
                summary = (
                    f"\n{'─' * 44}\n"
                    f"✓  {len(rows)} labels written to {out_path.name}\n"
                    f"   Cable types : {by_cable}\n"
                    f"   Locations   : {by_loc}"
                )
                self.after(0, self._log_append, summary, "success")
                self.after(0, self._status_var.set,
                           f"Done — {len(rows)} labels written")
                self.after(0, self._set_output_path, out_path)

            except Exception as exc:
                import traceback
                self.after(0, self._log_append, f"✗  {exc}", "error")
                self.after(0, self._log_append,
                           traceback.format_exc(), "error")
                self.after(0, self._status_var.set, "Error — see log")
            finally:
                self.after(0, self._gen_btn.configure, {"state": "normal"})

        threading.Thread(target=worker, daemon=True).start()

    # ── Extras dialog ─────────────────────────────────────────────────────────

    def _show_extras_dialog(self, items: list) -> list:
        """
        Modal dialog with per-item checkboxes grouped by category.  Returns a
        list[bool] matching `items` (True = include).  Cancel returns all
        False.
        """
        import tkinter as tk
        from tkinter import ttk

        dlg = tk.Toplevel(self)
        dlg.title("Extra Labels Detected")
        dlg.transient(self)
        dlg.grab_set()
        dlg.resizable(True, True)

        # ── Intro ─────────────────────────────────────────────────────────────
        intro = ttk.Frame(dlg)
        intro.pack(fill="x", padx=16, pady=(14, 6))
        ttk.Label(
            intro,
            text="Extra labels detected",
            font=("", 14, "bold"),
        ).pack(anchor="w")
        ttk.Label(
            intro,
            text="These entries were found outside the normal label rules. "
                 "Check the ones you want to include in the CSV.",
            foreground="gray",
            wraplength=560,
            justify="left",
        ).pack(anchor="w", pady=(2, 0))

        # ── Scrollable body with categories ───────────────────────────────────
        body_outer = ttk.Frame(dlg)
        body_outer.pack(fill="both", expand=True, padx=16, pady=6)

        canvas = tk.Canvas(body_outer, highlightthickness=0, borderwidth=0)
        scroll = ttk.Scrollbar(body_outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        body = ttk.Frame(canvas)
        body_window = canvas.create_window((0, 0), window=body, anchor="nw")

        def _on_body_configure(_event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
        body.bind("<Configure>", _on_body_configure)

        def _on_canvas_configure(event):
            canvas.itemconfigure(body_window, width=event.width)
        canvas.bind("<Configure>", _on_canvas_configure)

        # Mouse-wheel scrolling (macOS & others)
        def _on_mousewheel(event):
            delta = -1 * (event.delta if abs(event.delta) >= 1 else 0)
            canvas.yview_scroll(delta, "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)

        # Group items by category, preserving EXTRAS_CATEGORIES order
        by_cat = {}
        for i, item in enumerate(items):
            by_cat.setdefault(item["category"], []).append(i)

        vars_ = [tk.BooleanVar(value=False) for _ in items]
        ordered_cats = [c for c, _ in core.EXTRAS_CATEGORIES if c in by_cat]
        # Append unknown categories at the end (defensive)
        for c in by_cat:
            if c not in ordered_cats:
                ordered_cats.append(c)

        for cat in ordered_cats:
            idxs = by_cat[cat]
            cat_label = items[idxs[0]]["category_label"]
            group = ttk.LabelFrame(body, text=cat_label)
            group.pack(fill="x", expand=True, pady=(6, 2))

            # Per-category All / None row — bound to just this category's vars.
            cat_vars = [vars_[i] for i in idxs]

            def _make_setter(target_vars, value):
                def _set():
                    for v in target_vars:
                        v.set(value)
                return _set

            cat_btns = ttk.Frame(group)
            cat_btns.pack(fill="x", padx=8, pady=(4, 2))
            ttk.Button(cat_btns, text="All",  width=6,
                       command=_make_setter(cat_vars, True )).pack(side="left")
            ttk.Button(cat_btns, text="None", width=6,
                       command=_make_setter(cat_vars, False)).pack(side="left", padx=(4, 0))

            for i in idxs:
                cb = ttk.Checkbutton(
                    group,
                    text=items[i]["description"],
                    variable=vars_[i],
                )
                cb.pack(anchor="w", padx=8, pady=1)

        # ── Buttons ───────────────────────────────────────────────────────────
        btn_row = ttk.Frame(dlg)
        btn_row.pack(fill="x", padx=16, pady=(6, 14))

        state = {"result": [False] * len(items)}

        def _on_ok():
            state["result"] = [v.get() for v in vars_]
            dlg.destroy()

        def _on_cancel():
            state["result"] = [False] * len(items)
            dlg.destroy()

        ttk.Button(btn_row, text="Cancel", command=_on_cancel).pack(side="right")
        ttk.Button(btn_row, text="OK",     command=_on_ok    ).pack(side="right", padx=(0, 6))

        dlg.protocol("WM_DELETE_WINDOW", _on_cancel)

        # Sizing + centering
        dlg.update_idletasks()
        w = max(560, dlg.winfo_reqwidth())
        h = min(600, max(320, dlg.winfo_reqheight()))
        sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
        dlg.geometry(f"{w}x{h}+{(sw - w) // 2}+{(sh - h) // 2}")

        dlg.lift()
        dlg.focus_force()

        self.wait_window(dlg)
        # Clean up the global mousewheel binding we installed on the canvas
        try:
            canvas.unbind_all("<MouseWheel>")
        except Exception:
            pass
        return state["result"]

    def _set_output_path(self, path: Path):
        self._output_path = path
        self._reveal_btn.configure(state="normal")

    def _reveal(self):
        if self._output_path and self._output_path.exists():
            subprocess.run(["open", "-R", str(self._output_path)])


# ── Entry point ───────────────────────────────────────────────────────────────

if __name__ == "__main__":
    app = BTLabelsApp()
    app.mainloop()
