#!/usr/bin/env python3
"""Headless check that a wheel over the Pay Schedule moves payday rows.

Tk 8.6 rejects <Button-6>, and that used to abort the window while the wheel
bind was being installed. The hit test also has to follow stacking order: a
smaller widget from another tab can still contain the pointer while it sits
behind the schedule.
"""

import os
import sys
import tempfile
import time

os.environ.setdefault("XDG_CONFIG_HOME", tempfile.mkdtemp(prefix="dpp-scroll-"))

import tkinter as tk
import customtkinter as ctk

import debt_payoff_app as appmod


def fail(message):
    print("FAIL:", message)
    raise SystemExit(1)


def pump(root, seconds):
    end = time.time() + seconds
    while time.time() < end:
        root.update()
        time.sleep(0.02)


def warp(widget, x, y):
    widget.event_generate("<Motion>", x=x, y=y, warp=True)
    widget.update_idletasks()


def visible_text(canvas):
    top = canvas.canvasy(0)
    found = []
    for item in canvas.find_overlapping(0, top, 8000, top + 80):
        if canvas.type(item) == "text" and "period-header" not in canvas.gettags(item):
            found.append(canvas.itemcget(item, "text"))
    return tuple(found)


def header_stuck(canvas):
    view = canvas.canvasy(0)
    titles = [
        canvas.itemcget(item, "text")
        for item in canvas.find_withtag("period-header")
        if canvas.type(item) == "text"
    ]
    tops = [
        canvas.coords(item)[1]
        for item in canvas.find_withtag("period-header")
        if canvas.type(item) == "rectangle" and len(canvas.coords(item)) >= 2
    ]
    return titles, tops, view


def wheel_down(widget):
    widget.event_generate("<Button-5>", x=30, y=30)
    widget.update_idletasks()


def main():
    root = ctk.CTk()
    appmod.choose_ui_font_family(root)
    try:
        app = appmod.DebtPayoffApp(root)
    except tk.TclError as error:
        fail(f"window did not finish building: {error}")
    if not getattr(app, "_wheel_bound", False):
        fail("wheel handler was not installed")

    root.deiconify()
    root.geometry("1100x640+30+30")
    root.update()
    for number in range(1, 22):
        app.debts.append({
            "id": number,
            "short_name": f"Card {number}",
            "full_name": f"Card {number}",
            "current": 4000 + number * 50,
            "rate": 0.18,
            "min_payment": 40,
            "due_day": 1,
            "frequency": "monthly",
            "debt_type": "Credit Card",
            "include_min": True,
        })
    app.settings["projection_periods"] = 36
    app.recalculate()
    root.update()

    app.notebook.set("Pay Schedule")
    root.update_idletasks()
    canvas = app.sched_canvas
    frozen = app.sched_frozen_canvas
    if canvas.winfo_width() < 40 or canvas.winfo_height() < 40:
        fail(f"schedule list has no size ({canvas.winfo_width()}x{canvas.winfo_height()})")
    if len((getattr(canvas, "_period_model", None) or {}).get("rows") or []) < 8:
        fail("schedule did not draw enough payday rows")

    # Other tabs are still mapped for a moment after a tab change. The wheel
    # still has to move the schedule, which is the list on top.
    warp(canvas, canvas.winfo_width() // 2, canvas.winfo_height() // 2)
    before_rows = visible_text(canvas)
    before_y = canvas.yview()[0]
    wheel_down(canvas)
    if canvas.yview()[0] <= before_y + 0.001:
        fail(f"wheel over the schedule did not scroll ({before_y} -> {canvas.yview()[0]})")
    after_rows = visible_text(canvas)
    if after_rows == before_rows:
        fail("payday rows did not change when the schedule scrolled")
    titles, tops, view = header_stuck(canvas)
    frozen_titles, frozen_tops, frozen_view = header_stuck(frozen)
    if "Additional" not in titles or "Period" not in frozen_titles:
        fail(f"column titles disappeared ({titles}, {frozen_titles})")
    if not tops or abs(tops[0] - view) > 1 or not frozen_tops or abs(frozen_tops[0] - frozen_view) > 1:
        fail(f"column titles did not stay at the top ({tops} vs {view}, {frozen_tops} vs {frozen_view})")
    if abs(frozen.yview()[0] - canvas.yview()[0]) > 0.02:
        fail("frozen columns and the money grid scrolled apart")

    one_step = canvas.yview()[0]
    wheel_down(canvas)
    second = canvas.yview()[0] - one_step
    first = one_step - before_y
    if second > first * 1.6:
        fail("one wheel notch scrolled the schedule more than once")

    pump(root, 0.25)
    held = canvas.yview()[0]
    warp(canvas, canvas.winfo_width() // 2, 50)
    wheel_down(canvas)
    if canvas.yview()[0] <= held + 0.001:
        fail("wheel stopped scrolling after the tab finished opening")

    # On Windows the wheel event is delivered to the focused widget, not the
    # canvas. The handler still has to scroll the list under the pointer.
    held = canvas.yview()[0]
    warp(canvas, canvas.winfo_width() // 2, canvas.winfo_height() // 2)
    root.focus_set()
    root.event_generate("<MouseWheel>", delta=-120, x=10, y=10)
    root.update_idletasks()
    if canvas.yview()[0] <= held + 0.001:
        fail("MouseWheel delivered to the window did not scroll the schedule under the pointer")

    schedule_at = canvas.yview()[0]
    app.notebook.set("Debts")
    pump(root, 0.25)
    sheet = app.debt_tree
    root.update()
    if sheet.winfo_width() < 40 or sheet.winfo_height() < 40:
        fail("debt list has no size")
    warp(sheet, max(sheet.winfo_width() // 2, 1), max(sheet.winfo_height() // 2, 1))
    debt_before = sheet.yview()[0]
    wheel_down(sheet)
    if abs(canvas.yview()[0] - schedule_at) > 0.001:
        fail("a wheel over Debts also scrolled the Pay Schedule")
    if sheet.yview()[0] <= debt_before + 0.001:
        fail(f"wheel over Debts did not scroll that list ({debt_before} -> {sheet.yview()[0]})")

    print("pay schedule wheel scroll ok")
    root.destroy()


if __name__ == "__main__":
    main()
