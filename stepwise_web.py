#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Neue Web-Oberfläche (WebView2) über dem Kern in stepwise.py.   Start: python stepwise_web.py"""
import base64
import datetime as dt
import io
import os
import queue
import threading
import time
import traceback

import stepwise as sw          # zuerst: setzt die DPI-Einstellung, bevor ein Fenster entsteht
from PIL import Image

WEB = os.path.join(os.path.dirname(os.path.abspath(__file__)), "web")


def data_url(img, box=None):
    img = img.copy()
    if box:
        img.thumbnail(box, Image.LANCZOS)
    buf = io.BytesIO()
    if img.mode == "RGBA":
        img.save(buf, "PNG")
        mime = "png"
    else:
        img.save(buf, "JPEG", quality=88)
        mime = "jpeg"
    return f"data:image/{mime};base64," + base64.b64encode(buf.getvalue()).decode("ascii")


class Controller:
    """Aufnahme und Anzeige-Daten, ohne Fenster. on_change() meldet der Oberfläche Neuigkeiten."""

    def __init__(self, settings, recorder_cls=sw.Recorder, on_change=lambda: None):
        self.s = settings
        self.guide = sw.Guide()
        self.title, self.error = "", None
        self.recorder = None
        self.q = queue.Queue()
        self.on_change = on_change
        self._recorder_cls = recorder_cls
        self._lock = threading.RLock()
        self._scan = None                    # laufende Suche nach sensiblen Daten
        self.folder = os.path.expandvars(os.path.expanduser(settings.get("export_dir") or "")) \
            or settings.get("last_dir") or sw.documents_dir()
        self.exported = []
        self._pictures = {}                  # fertig gezeichnete Bilder je Schritt-Zustand
        sw.set_tone(settings.get("desc_tone"))

    @property
    def recording(self):
        return self.recorder is not None

    @property
    def count(self):
        return len(self.guide.steps)

    def start(self):
        with self._lock:
            if self.recorder:
                return False
            self.guide.discard()
            self.title, self.error = "", None
            self.q = queue.Queue()
            self.recorder = self._recorder_cls(self.s, self.q, self.guide.steps)
            return True

    def listen(self):
        """Erst nach dem Minimieren aufrufen, damit der Klick auf „Aufnahme starten“ nicht zählt."""
        with self._lock:
            if not self.recorder:
                return
            try:
                self.recorder.start()
            except Exception as e:
                sw.log(traceback.format_exc())
                self.error = str(e)
                self.stop()

    def stop(self):
        with self._lock:
            rec, self.recorder = self.recorder, None
            if not rec:
                return False
            new = self.guide.finish_recording(rec.stop(), 0, None, self.s)
            if self.s.get("auto_title", True) and new:
                self.title = sw.suggest_title(self.guide.steps, self.s["ui_lang"]) or ""
        if self.s.get("auto_sensitive", True) and new:
            self._scan = threading.Thread(target=self.scan_sensitive, args=(new,), daemon=True)
            self._scan.start()
        return True

    def scan_sensitive(self, steps):
        """Sensible Daten per Windows-Texterkennung suchen und als Verpixelung eintragen."""
        found = []
        for s in steps:
            if s["kind"] in ("section", "key") or not s.get("img"):
                continue
            try:
                boxes = sw.find_sensitive(sw.ocr_lines(Image.open(io.BytesIO(s["img"])).convert("RGB")))
            except Exception:
                sw.log(traceback.format_exc())
                break                                  # Texterkennung nicht verfügbar
            if boxes:
                found.append((s, boxes))
        with self._lock:
            total = self.guide.add_sensitive(found)
        if total:
            self.on_change()

    def handle(self, msg):
        """Meldung des Rekorders verarbeiten. Pause und Notiz folgen mit Aufgabe 10."""
        if msg == ("hotkey", "stop"):
            self.stop()
        elif msg[0] == "error":
            self.error = msg[1]
            self.stop()
        elif msg[0] != "count":
            return
        self.on_change()

    # ── Bearbeiten ──
    def _edit(self, i, change):
        """Führt change() aus, wenn gerade nicht aufgenommen wird und der Schritt existiert."""
        with self._lock:
            if not self.recording and 0 <= i < len(self.guide.steps):
                change()
            return self.view()

    def set_text(self, i, text, new_undo_point):
        def change():
            if new_undo_point:               # ein Rückgängig-Punkt je Bearbeitung, nicht je Anschlag
                self.guide.snapshot()
            self.guide.set_text(i, text.strip(), self.s["ui_lang"])
        return self._edit(i, change)

    def set_show_image(self, i, show):
        return self._edit(i, lambda: self.guide.set_show_image(i, show))

    def delete(self, i):
        return self._edit(i, lambda: self.guide.delete(i))

    def move(self, src, ins):
        return self._edit(src, lambda: self.guide.move(src, max(0, min(ins, len(self.guide.steps)))))

    def merge(self, keep, other):
        return self._edit(keep, lambda: self.guide.merge(keep, other, self.s["ui_lang"]))

    def undo(self):
        with self._lock:
            if not self.recording:
                self.guide.undo()
            return self.view()

    # ── Export ──
    def export_options(self):
        """Auswahlmöglichkeiten, vorausgewählt wie beim letzten Mal."""
        formats = [[f, sw.FORMAT_LABELS[f], bool(self.s["formats"].get(f))] for f in sw.FORMATS]
        langs = [[l, sw.LANG_NAMES[l], l in self.s["export_langs"]] for l in sw.LANGS]
        styles = [[k, name, k == self.s["doc_style"]] for k, name in
                  (("simple", "Einfach"), ("modern", "Modern"), ("premium", "Premium"))]
        return {"formats": formats, "langs": langs, "styles": styles, "folder": self.folder, "title": self.title}

    def export(self, formats, langs, style, title):
        formats = [f for f in sw.FORMATS if f in formats]
        langs = [l for l in sw.LANGS if l in langs]
        if self.recording or not self.guide.steps:
            return {"error": "Es gibt noch keine Schritte."}
        if not formats or not langs:
            return {"error": "Bitte mindestens ein Format und eine Sprache wählen."}
        if style not in ("simple", "modern", "premium"):
            style = "modern"
        self.title = title.strip()
        self.s["formats"] = {f: f in formats for f in sw.FORMATS}
        self.s["export_langs"], self.s["doc_style"] = langs, style
        sw.save_settings(self.s)
        if self._scan:
            self._scan.join()                # sonst gingen sensible Daten unverpixelt in die Datei
        try:
            os.makedirs(self.folder, exist_ok=True)
        except OSError as e:
            return {"error": f"Der Speicherort ist nicht nutzbar. Bitte einen anderen wählen.\n{e}"}
        name = f"{sw.file_stem(self.title, self.s['ui_lang'])} {dt.datetime.now():%Y-%m-%d %H-%M}"
        with self._lock:
            self.exported, errors = sw.export_guide(
                sw.free_base(self.folder, name, formats, langs), formats, langs, self.title,
                self.guide.steps, style, sw.brand_of(self.s), self.guide.doc)
        return {"files": [os.path.basename(p) for p in self.exported], "folder": self.folder,
                "failed": [f"{sw.FORMAT_LABELS[f]}: {e}" for f, e in errors]}

    def open_file(self, i):
        """Nur selbst geschriebene Dateien öffnen: die Seite nennt eine Nummer, keinen Pfad."""
        if 0 <= i < len(self.exported):
            sw.open_path(self.exported[i])

    def open_folder(self):
        if self.exported:
            sw.open_path(os.path.dirname(self.exported[0]))

    # ── Anzeige-Daten ──
    def _picture(self, s, box=None):
        if sw.show_image(s):
            brand = sw.brand_of(self.s)
            return data_url(sw.render_layers(s, brand["click_style"], brand["color"])[0], box)
        keys = sw.step_keys(s, self.s["ui_lang"])
        return data_url(sw.keycaps_image(keys, s.get("count", 1), 64), box) if keys else None

    def _picture_key(self, s):
        brand = sw.brand_of(self.s)
        return repr((id(s["img"]), sw.layers_key(s, brand["click_style"], brand["color"], None),
                     sw.show_image(s), tuple(s.get("keys") or ()), s.get("count", 1)))

    def _thumb(self, s, key):
        if key not in self._pictures:        # das Bild mit ablegen, damit seine id nicht neu vergeben wird
            self._pictures[key] = (s["img"], self._picture(s, (192, 108)))
        return self._pictures[key][1]

    def _step_view(self, s):
        key = self._picture_key(s)
        text = s["title"] if s["kind"] == "section" else sw.describe(s, self.s["ui_lang"])
        return {"text": text, "thumb": None if s["kind"] == "section" else self._thumb(s, key), "key": key,
                "section": s["kind"] == "section", "showImage": sw.show_image(s)}

    def view(self):
        with self._lock:
            steps = [] if self.recorder else list(self.guide.steps)
            return {"recording": self.recording, "title": self.title, "error": self.error,
                    "stopKey": " + ".join(sw.hotkey_parts(self.s["hotkey_stop"], self.s["ui_lang"])),
                    "canUndo": not self.recorder and bool(self.guide.undo_stack),
                    "steps": [self._step_view(s) for s in steps]}

    def image(self, i):
        with self._lock:
            if not 0 <= i < len(self.guide.steps):
                return None
            return self._picture(self.guide.steps[i])


# ── Fenster ──────────────────────────────────────────────────────────────
def hwnd_of(window):
    return window.native.Handle.ToInt64()


class Api:
    """Von JavaScript aufrufbar. Attribute mit _ bleiben für die Seite unsichtbar."""

    def __init__(self, controller):
        self._c = controller
        self._main = self._overlay = None
        self._minimized = False

    def view(self):
        return self._c.view()

    def image(self, i):
        return self._c.image(int(i))

    def set_text(self, i, text, new_undo_point):
        return self._c.set_text(int(i), str(text), bool(new_undo_point))

    def set_show_image(self, i, show):
        return self._c.set_show_image(int(i), bool(show))

    def delete(self, i):
        return self._c.delete(int(i))

    def move(self, src, ins):
        return self._c.move(int(src), int(ins))

    def merge(self, keep, other):
        return self._c.merge(int(keep), int(other))

    def undo(self):
        return self._c.undo()

    def export_options(self):
        return self._c.export_options()

    def export(self, formats, langs, style, title):
        return self._c.export(formats, langs, style, str(title))

    def open_file(self, i):
        self._c.open_file(int(i))

    def open_folder(self):
        self._c.open_folder()

    def choose_folder(self):
        import webview
        picked = self._main.create_file_dialog(webview.FileDialog.FOLDER, directory=self._c.folder)
        if picked:
            self._c.folder = self._c.s["last_dir"] = picked[0]
            sw.save_settings(self._c.s)
        return self._c.folder

    def start(self):
        if not sw.IS_WIN or not self._c.start():
            return
        self._main.minimize()
        self._minimized = True
        self._show_overlay()
        sw.beep("start", self._c.s["sounds"])
        time.sleep(0.4)
        self._c.listen()
        self._refresh()

    def stop(self):
        if self._c.stop():
            self._refresh()

    def _show_overlay(self):
        if not self._c.s.get("show_overlay", True):
            return
        try:
            hwnd = hwnd_of(self._overlay)
            if not sw.user32.SetWindowDisplayAffinity(hwnd, 0x11):     # sonst wäre sie in den Screenshots
                return
            ex = sw.user32.GetWindowLongW(hwnd, -20)
            sw.user32.SetWindowLongW(hwnd, -20, ex | 0x08000000 | 0x00000080)   # NOACTIVATE | TOOLWINDOW
            self._overlay.evaluate_js("reset()")
            sw.user32.ShowWindow(hwnd, 4)                               # SW_SHOWNOACTIVATE
        except Exception:
            sw.log(traceback.format_exc())

    def _refresh(self):
        """Nach jeder Änderung: Anzeige zählt mit; nach dem Stoppen kommt das Fenster zurück."""
        if self._c.recording:
            self._overlay.evaluate_js(f"count({self._c.count})")
            return
        if self._overlay_visible():
            self._overlay.hide()
            sw.beep("stop", self._c.s["sounds"])
        if self._minimized:
            self._minimized = False
            self._main.restore()
        self._main.evaluate_js("refresh()")

    def _overlay_visible(self):
        return bool(sw.user32.IsWindowVisible(hwnd_of(self._overlay)))

    def _pump(self):
        while True:
            try:                  # mit Timeout: jede Aufnahme bringt eine neue Warteschlange mit
                self._c.handle(self._c.q.get(timeout=0.1))
            except queue.Empty:
                pass
            except Exception:
                sw.log(traceback.format_exc())


def main():
    import ctypes
    from ctypes import wintypes
    import webview

    sw.user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
    sw.user32.IsWindowVisible.argtypes = [wintypes.HWND]

    api = Api(Controller(sw.load_settings()))
    api._c.on_change = api._refresh
    api._main = webview.create_window("Stepwise", os.path.join(WEB, "index.html"), js_api=api,
                                      width=1280, height=800, min_size=(900, 600), confirm_close=True,
                                      localization={"global.quitConfirmation":
                                                    "Stepwise beenden? Die Aufnahme wird noch nicht gespeichert."})
    width = 320
    api._overlay = webview.create_window("Stepwise Aufnahme", os.path.join(WEB, "overlay.html"), js_api=api,
                                         width=width, height=60, frameless=True, on_top=True, hidden=True,
                                         resizable=False, min_size=(width, 60), x=(webview.screens[0].width - width) // 2, y=10)
    # shortcut: schließt man das Hauptfenster, wird die versteckte Anzeige mit zerstört
    api._main.events.closed += lambda: api._overlay.destroy()
    webview.start(lambda: threading.Thread(target=api._pump, daemon=True).start())


if __name__ == "__main__":
    try:
        main()
    except Exception:
        sw.log(traceback.format_exc())
        raise
