#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Stepwise mit fertigen Beispielschritten starten – zum Ausprobieren ohne Aufnahme.   python demo.py"""
import os

from PIL import Image, ImageDraw, ImageFont

import stepwise_web as web
import stepwise as sw

TEAL, INK, LINE = (15, 118, 110), (29, 43, 42), (203, 211, 218)


def font(size, bold=False):
    try:
        return ImageFont.truetype(f"segoeui{'b' if bold else ''}.ttf", size)
    except OSError:
        return ImageFont.load_default(size)


def screenshot(subject="", priority="Normal", marked=False):
    """Nachgestelltes Helpdesk-Fenster; gibt (JPEG, Rahmen der Bedienelemente) zurück."""
    img = Image.new("RGB", (1600, 900), (244, 246, 248))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, 1600, 100], fill=TEAL)
    d.text((48, 28), "Helpdesk", font=font(34, True), fill="white")
    d.rectangle([0, 100, 320, 900], fill=(30, 41, 59))          # dunkle Leiste, zum Testen der Farben
    for n, entry in enumerate(("Übersicht", "Tickets", "Geräte", "Wissen")):
        d.text((48, 150 + n * 70), entry, font=font(26), fill=(203, 213, 225))
    d.rounded_rectangle([370, 140, 1550, 850], 24, fill="white", outline=LINE, width=2)
    rects = {}

    def box(name, rect, text, fill="white", color=INK):
        rects[name] = rect
        d.rounded_rectangle(rect, 12, fill=fill, outline=LINE, width=2)
        d.text((rect[0] + 22, (rect[1] + rect[3]) / 2), text, font=font(26), fill=color, anchor="lm")

    box("new", [420, 180, 660, 248], "+ Neues Ticket", (230, 244, 241), TEAL)
    d.text((420, 290), "Betreff", font=font(22, True), fill=INK)
    box("subject", [420, 325, 1100, 393], subject)
    d.text((1160, 290), "Priorität", font=font(22, True), fill=INK)
    box("priority", [1160, 325, 1500, 393], priority)
    d.text((420, 430), "Beschreibung", font=font(22, True), fill=INK)
    text = "Der Drucker im 2. Stock zeigt „offline“ an."
    if marked:
        d.rectangle([442, 482, 450 + d.textlength(text, font=font(26)), 522], fill=(180, 213, 254))
    rects["text"] = [442, 482, int(450 + d.textlength(text, font=font(26))), 522]
    d.text((446, 486), text, font=font(26), fill=INK)
    box("send", [420, 750, 620, 818], "Senden", TEAL, "white")
    return sw.encode_jpeg(img), rects


def demo_steps():
    win = {"kind": "window", "title": "Helpdesk", "proc": "helpdesk.exe", "hwnd": 1}

    def step(n, kind, target, name, typ, shot, **extra):
        img, rects = shot
        l, t, r, b = rects[target]
        pt = [(l + r) // 2, (t + b) // 2]
        return dict(dict(kind=kind, t=n * 4.0, _t=n * 4.0, x=pt[0], y=pt[1], pt=pt, img=img, win=win,
                         el={"name": name, "type": typ}, click={"pt": pt, "rect": rects[target]}), **extra)

    full = "Drucker ist offline"
    marked = screenshot(full, marked=True)
    l, t, r, b = marked[1]["text"]
    return [
        step(0, "click", "new", "Neues Ticket", "Button", screenshot()),
        step(1, "type", "subject", "Betreff", "Edit", screenshot(full), text=full),
        step(2, "click", "priority", "Priorität", "ComboBox", screenshot(full, "Hoch")),
        step(3, "drag", "text", "Beschreibung", "Edit", marked, mark=True, x2=r, y2=b, el2=None,
             click={"rect": [l, t, r, b]}),
        step(4, "click", "send", "Senden", "Button", screenshot(full, "Hoch")),
    ]


if __name__ == "__main__":
    web.main(demo_steps(), library=os.path.join(sw.settings_dir(), "demo-guides"))   # echte Liste bleibt sauber
