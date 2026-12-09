#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Neue Web-Oberfläche (WebView2) über dem Kern in stepwise.py.   Start: python stepwise_web.py"""
import base64
import datetime as dt
import io
import json
import os
import queue
import re
import tempfile
import shutil
import sys
import threading
import time
import traceback
import uuid

import stepwise as sw          # zuerst: setzt die DPI-Einstellung, bevor ein Fenster entsteht
import stepwise_ai as ai
from PIL import Image, ImageDraw

WEB = os.path.join(os.path.dirname(os.path.abspath(__file__)), "web")
with open(os.path.join(WEB, "i18n.json"), encoding="utf-8") as _f:
    I18N = json.load(_f)                 # {deutscher Text: [englisch, rumänisch]}

BOOL_SETTINGS = ("record_text", "all_monitors", "record_scroll", "show_overlay", "sounds", "mark_plain",
                 "ai_auto") + sw.AUTO_KEYS
CHOICES = {"ui_lang": sw.LANGS, "appearance": ("system", "light", "dark"), "hide_mode": ("minimize", "hide"),
           "capture_mode": sw.CAPTURE_MODES, "desc_tone": ("formal", "informal", "protocol"),
           "click_style": sw.CLICK_STYLES, "loupe_mode": ("all", "off"), "ai_provider": ai.PROVIDER_CHOICES}
TEXT_SETTINGS = ("ai_model", "ai_base_url")
RANGES = {"loupe_zoom": (1.5, 5.0), "loupe_size": (0.2, 0.6)}
# Texte der Einstellungsseite, die es schon dreisprachig in stepwise.py gibt
SETTING_TEXTS = ("s_title tab_general tab_rec tab_auto tab_docs tab_store s_lang_hdr s_ui_lang s_look_hdr s_appearance "
                 "ap_light ap_dark ap_system s_hk_hdr s_hk_stop s_hk_pause s_hk_note s_hk_shot s_change hk_prompt "
                 "hk_esc hk_invalid hk_same s_rec_hdr s_on_start s_minimize s_hide s_capture s_capture_sub cap_window "
                 "cap_screen cap_click s_monitors s_monitors_sub s_text s_text_sub s_scroll s_scroll_sub s_overlay "
                 "s_sounds s_auto_hdr s_text_hdr s_tone s_tone_sub tone_formal tone_informal tone_protocol s_click "
                 "s_click_sub s_brand_hdr s_color s_color_sub s_logo s_logo_sub no_logo s_loupe_hdr s_loupe_mode "
                 "lm_all lm_off s_loupe_zoom s_loupe_size s_store_hdr s_export_dir s_export_dir_sub s_ask_each "
                 "s_central_hdr s_central s_central_sub s_not_set s_central_make s_central_make_sub b_save_as "
                 "s_central_active b_reset b_choose b_remove").split() \
    + ["ck_" + k for k in sw.CLICK_STYLES] + [v + e for v in sw.AUTO_LABELS.values() for e in ("", "_sub")]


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

    def __init__(self, settings, recorder_cls=sw.Recorder, on_change=lambda: None, library=None):
        self.s = settings
        self.library_dir = library or os.path.join(sw.settings_dir(), "guides")
        self.gid = self.save_error = None    # Ordnername der geöffneten Anleitung in der Bibliothek
        self._covers = {}
        self.guide = sw.Guide()
        self.title, self.error = "", None
        self.recorder = None
        self.paused = self.noting = False
        self._insert = None                  # (Position, ersetzen), während in eine Anleitung aufgenommen wird
        self._rec_steps = []                 # die Liste, in die der Rekorder schreibt
        self.focus = 0                       # Schritt, der nach der Aufnahme ausgewählt ist
        self.q = queue.Queue()
        self.on_change = on_change
        self._recorder_cls = recorder_cls
        self._lock = threading.RLock()
        self._scan = None                    # laufende Suche nach sensiblen Daten
        self._ai = None                      # laufende KI-Prüfung
        self.ai_error, self.ai_found = None, None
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
        return len(self._rec_steps if self.recorder else self.guide.steps)

    def t(self, text, **values):
        """Oberflächentext in der gewählten Sprache."""
        lang = self.s.get("ui_lang", "de")
        if lang != "de" and text in I18N:
            text = I18N[text][lang == "ro"]
        return text.format(**values) if values else text

    def ui(self):
        """Sprache, Übersetzungen und Hell/Dunkel für die Seite."""
        lang = self.s["ui_lang"]
        return {"lang": lang, "theme": self.s.get("appearance", "system"),
                "texts": {} if lang == "de" else {k: v[lang == "ro"] for k, v in I18N.items()}}

    # ── Einstellungen ──
    def settings_view(self, error=""):
        s, lang = self.s, self.s["ui_lang"]
        central = s.get("_central")
        logo = sw.resolve_logo(s.get("logo"))
        preview = None
        if logo:
            try:
                preview = data_url(Image.open(logo).convert("RGBA"), (240, 80))
            except Exception:
                sw.log(traceback.format_exc())
        return {"values": {k: s[k] for k in (*BOOL_SETTINGS, *CHOICES, *RANGES, *TEXT_SETTINGS, "brand_color", "mark_color",
                                             "export_dir", "central_file")},
                "hotkeys": [[k, " + ".join(sw.hotkey_parts(s[k], lang))] for k in sw.HOTKEYS],
                "autoKeys": [[k, sw.AUTO_LABELS[k]] for k in sw.AUTO_KEYS],
                "logo": preview, "locked": central["keys"] if central else [],
                "ai": {"providers": [[k, v["name"], v["model"], v["url"] if not v["key"] else ""]
                                     for k, v in ai.PROVIDERS.items()],
                       "keySet": bool(ai.get_key(s.get("ai_provider"))), "ready": bool(ai.config(s))},
                "centralPath": central["path"] if central else "",
                "langs": [[l, sw.LANG_NAMES[l]] for l in sw.LANGS],
                "T": {k: sw.UI[lang].get(k, k) for k in SETTING_TEXTS}, "error": error}

    def _apply_settings(self):
        """Speichern und neu laden: zentrale Vorgaben gelten sofort wieder."""
        sw.save_settings(self.s)
        fresh = sw.load_settings()
        self.s.clear()
        self.s.update(fresh)
        sw.set_tone(self.s.get("desc_tone"))
        self.folder = os.path.expandvars(os.path.expanduser(self.s.get("export_dir") or "")) \
            or self.s.get("last_dir") or sw.documents_dir()
        self._pictures, self._covers = {}, {}

    def _locked(self, key):
        return key in (self.s.get("_central") or {}).get("keys", ())

    def set_setting(self, key, value):
        with self._lock:
            if self.recording or self._locked(key):
                return self.settings_view()
            if key in BOOL_SETTINGS and isinstance(value, bool):
                pass
            elif key in CHOICES and value in CHOICES[key]:
                pass
            elif key in RANGES:
                value = min(RANGES[key][1], max(RANGES[key][0], float(value)))
            elif key == "brand_color" and (value == "" or sw.valid_color(value)):
                value = value or sw.DEFAULT_BRAND
            elif key == "mark_color" and (value == "" or sw.valid_color(value)):
                value = sw.valid_color(value)
            elif key in TEXT_SETTINGS and isinstance(value, str) and len(value) <= 300:
                value = value.strip()
            elif key in ("export_dir", "central_file", "logo") and value == "":
                pass                                  # Pfade nur über die Dateiauswahl, hier nur leeren
            else:
                return self.settings_view()
            self.s[key] = value
            self._apply_settings()
            return self.settings_view()

    def set_hotkey(self, key, vk, mods):
        """Neues Tastenkürzel: Windows-Tastencode und gedrückte Zusatztasten."""
        with self._lock:
            token = sw.vk_to_token(vk)
            mods = set(mods) & set(sw.MODIFIERS)
            if self.recording or key not in sw.HOTKEYS or token in sw.MODIFIERS or token is None:
                return self.settings_view()
            words = sw.UI[self.s["ui_lang"]]
            if not (re.fullmatch(r"f\d{1,2}", token) or token in ("pause", "scrolllock")
                    or mods & {"ctrl", "alt", "win"}):
                return self.settings_view(words["hk_invalid"])
            combo = mods | {token}
            if any(set(self.s[k].split("+")) == combo for k in sw.HOTKEYS if k != key):
                return self.settings_view(words["hk_same"])
            self.s[key] = "+".join(sw.order_tokens(combo))
            self._apply_settings()
            return self.settings_view()

    def set_path(self, kind, path):
        """Gewähltes Logo, Exportordner oder zentrale Datei übernehmen."""
        with self._lock:
            if self.recording or self._locked(kind):
                return self.settings_view()
            if kind == "logo":
                try:
                    image = Image.open(path)
                    image.load()
                    image = image.convert("RGBA")
                    image.thumbnail((900, 400), Image.LANCZOS)
                    target = os.path.join(sw.settings_dir(), f"logo_{time.time_ns()}.png")
                    image.save(target, "PNG")
                except Exception as e:
                    sw.log(traceback.format_exc())
                    return self.settings_view(sw.UI[self.s["ui_lang"]]["logo_error"].format(err=e))
                self.s["logo"] = target
            elif kind in ("export_dir", "central_file"):
                self.s[kind] = os.path.normpath(path)
            else:
                return self.settings_view()
            self._apply_settings()
            return self.settings_view()

    def make_central(self, path):
        """Aktuelle Einstellungen als zentrale Datei für alle speichern."""
        try:
            sw.write_central(path, self.s)
        except Exception as e:
            sw.log(traceback.format_exc())
            return self.settings_view(str(e))
        return self.settings_view()

    # ── Bibliothek: ein Ordner je Anleitung, automatisch gespeichert, nie von selbst gelöscht ──
    def _folder(self, gid):
        return os.path.join(self.library_dir, gid)

    def _ids(self):
        try:
            return os.listdir(self.library_dir)
        except OSError:
            return []

    def save(self):
        with self._lock:
            g = self.guide
            steps = g.steps
            if self.recorder and self._insert:       # Zwischenstand schon an seinem Platz sichern
                at = self._insert[0]
                steps = steps[:at] + list(self._rec_steps) + steps[at:]
            if not (self.gid or steps or g.trash):
                return
            try:
                self.gid = self.gid or uuid.uuid4().hex
                sw.write_folder(self._folder(self.gid), steps, self.title, g.doc, g.trash)
                self.save_error = None
            except Exception as e:
                sw.log(traceback.format_exc())
                self.save_error = self.t("Die Anleitung konnte nicht gespeichert werden.") + f"\n{e}"

    def _show(self, guide, gid, title):
        """Eine andere Anleitung wird die geöffnete."""
        self.guide, self.gid, self.title = guide, gid, title
        self.error = self.save_error = None
        self.exported, self._pictures = [], {}
        self.focus = 0

    def _cover(self, folder, steps):
        for s in steps:
            if s["kind"] != "section" and sw.show_image(s):
                with open(os.path.join(folder, "images", s["img"]), "rb") as f:
                    return self._frame(dict(s, img=f.read()), 1, (320, 180))["src"]
        return None

    def library(self):
        """Alle gespeicherten Anleitungen, neueste zuerst."""
        found = []
        for gid in self._ids():
            folder = self._folder(gid)
            try:
                with open(os.path.join(folder, "project.json"), encoding="utf-8") as f:
                    meta = json.load(f)
                key = (gid, meta.get("saved"))
                if key not in self._covers:
                    self._covers[key] = self._cover(folder, meta["steps"])
                found.append({"id": gid, "title": meta.get("title") or "", "saved": meta.get("saved") or 0,
                              "count": sum(s["kind"] != "section" for s in meta["steps"]),
                              "thumb": self._covers[key]})
            except Exception:
                sw.log(traceback.format_exc())      # unlesbar: nicht anzeigen, aber auch nicht anfassen
        return sorted(found, key=lambda g: g["saved"], reverse=True)

    def open_guide(self, gid):
        if gid not in self._ids():               # nur Namen aus der Bibliothek, nie ein Pfad der Seite
            return self.view()
        self._join_scan()
        with self._lock:
            if self.recording:
                return self.view()
            try:
                project = sw.load_project(self._folder(gid))
            except Exception:
                sw.log(traceback.format_exc())
                self.error = self.t("Diese Anleitung lässt sich nicht öffnen.")
                return self.view()
            guide = sw.Guide()
            guide.load(project, saved=True)
            self._show(guide, gid, project["title"])
        self._scan_pending()
        return self.view()

    def delete_guide(self, gid):
        if gid in self._ids():
            self._join_scan()                    # sonst legte die Suche den Ordner gleich wieder an
            with self._lock:
                if gid == self.gid:
                    if self.recording:
                        return self.library()
                    self._show(sw.Guide(), None, "")
                try:
                    shutil.rmtree(self._folder(gid))
                except OSError:
                    sw.log(traceback.format_exc())
        return self.library()

    def import_file(self, path):
        """.stepwise-Datei öffnen: Sie kommt als Kopie in die Bibliothek, die Datei bleibt unverändert."""
        try:
            source = {"path": os.path.normcase(os.path.abspath(path)), "mtime": os.path.getmtime(path)}
            for gid in self._ids():              # dieselbe Datei schon einmal geöffnet?
                try:
                    with open(os.path.join(self._folder(gid), "source.json"), encoding="utf-8") as f:
                        if json.load(f) == source:
                            return self.open_guide(gid)
                except (OSError, ValueError):
                    pass
            project = sw.load_project(path)
        except Exception:
            sw.log(traceback.format_exc())
            self.error = self.t("„{name}“ lässt sich nicht öffnen.", name=os.path.basename(path))
            return self.view()
        self._join_scan()
        with self._lock:
            if self.recording:
                return self.view()
            guide = sw.Guide()
            guide.load(project, saved=True)
            self._show(guide, None, project["title"])
            self.save()
            if self.gid and not self.save_error:
                with open(os.path.join(self._folder(self.gid), "source.json"), "w", encoding="utf-8") as f:
                    json.dump(source, f)
        self._scan_pending()
        return self.view()

    # ── Aufnahme ──
    def start(self, insert_at=None, replace=False):
        """Ohne insert_at entsteht eine neue Anleitung. Sonst wird an dieser Stelle der geöffneten
        eingefügt; replace nimmt den Schritt dort neu auf."""
        self._join_scan()
        with self._lock:
            if self.recorder:
                return False
            if insert_at is None:
                self._show(sw.Guide(), None, "")     # die bisherige liegt schon in der Bibliothek
                self._insert, steps = None, self.guide.steps
            else:
                old = self.guide.steps
                if not 0 <= insert_at <= len(old) - bool(replace) or (replace and old[insert_at]["kind"] == "section"):
                    return False
                self.guide.snapshot()
                self._insert, steps = (insert_at, bool(replace)), []
                self.error = None
            self.paused = self.noting = False
            self._rec_steps = steps
            self.q = queue.Queue()
            self.recorder = self._recorder_cls(self.s, self.q, steps)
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
            insert, self._insert = self._insert, None
            self.paused = self.noting = False
            new = self.guide.finish_recording(rec.stop(), 0, insert, self.s)
            if insert and not new:
                self.guide.undo_stack.pop()          # nichts geändert, nichts zurückzunehmen
            if self.s.get("auto_title", True) and new and not insert:
                self.title = sw.suggest_title(self.guide.steps, self.s["ui_lang"]) or ""
            self.focus = insert[0] if insert else 0
            self._mark_unscanned(new)
            self.save()
        self._scan_pending()
        if new and self.s.get("ai_auto") and ai.config(self.s):
            self.ai_review()
        return True

    # ── KI (optional) ──
    def set_ai_key(self, key):
        """API-Schlüssel des eingestellten Anbieters sicher ablegen (leer = entfernen)."""
        with self._lock:
            provider = self.s.get("ai_provider")
            if self.recording or provider not in ai.PROVIDERS:
                return self.settings_view()
            try:
                ai.set_key(provider, str(key).strip())
            except ai.AiError as e:
                return self.settings_view(str(e))
            return self.settings_view()

    def test_ai(self):
        try:
            ai.test_connection(self.s)
        except ai.AiError as e:
            return self.settings_view(self.t("KI-Verbindung fehlgeschlagen: {e}", e=str(e)))
        view = self.settings_view()
        view["aiOk"] = True
        return view

    def ai_review(self):
        """KI-Prüfung im Hintergrund starten. Die Oberfläche erfährt das Ergebnis über on_change()."""
        with self._lock:
            if self.recording or (self._ai and self._ai.is_alive()) or not self.guide.steps:
                return self.view()
            self.ai_error, self.ai_found = None, None
            steps = list(self.guide.steps)
            self._ai = threading.Thread(target=self._ai_run, args=(steps,), daemon=True)
            self._ai.start()
            return self.view()

    def _ai_run(self, steps):
        lang, brand = self.s["ui_lang"], self._brand()
        try:
            found = ai.review(self.s, steps, lang, self.s.get("desc_tone"), lambda st: sw.describe(st, lang),
                              lambda st, n: sw.compose(st, "simple", brand, n)[:2], sw.log)
        except ai.AiError as e:
            self.ai_error = str(e)
        except Exception as e:
            sw.log(traceback.format_exc())
            self.ai_error = f"{type(e).__name__}: {e}"
        else:
            with self._lock:
                self.ai_found = self.guide.add_ai(found) if not self.recording else 0
                self.save()
        self.on_change()

    def take_ai(self, i, field, accept):
        return self._edit(i, lambda: self.guide.take_ai(i, field, accept, self.s["ui_lang"]))

    def take_hint(self, i, k, accept):
        return self._edit(i, lambda: self.guide.take_hint(i, k, accept))

    def take_all_ai(self, accept):
        with self._lock:
            if not self.recording and self.guide.take_all_ai(accept, self.s["ui_lang"]):
                self.save()
            return self.view()

    def confirm_redact(self, i, keep):
        return self._edit(i, lambda: self.guide.confirm_redact(i, keep))

    # „unscanned“ wird mitgespeichert: Wird Stepwise vor der Suche beendet, läuft sie beim Öffnen nach.
    def _mark_unscanned(self, steps):
        if self.s.get("auto_sensitive", True):
            for s in list(steps):
                s["unscanned"] = True

    def _scan_pending(self):
        pending = [s for s in self.guide.steps if s.get("unscanned")]
        if pending and self.s.get("auto_sensitive", True):
            self._scan = threading.Thread(target=self.scan_sensitive, args=(pending,), daemon=True)
            self._scan.start()

    def _join_scan(self):
        if self._scan:
            self._scan.join()

    def scan_sensitive(self, steps):
        """Sensible Daten per Windows-Texterkennung suchen und als Verpixelung eintragen."""
        found, done = [], []
        for s in steps:
            if s["kind"] in ("section", "key") or not s.get("img"):
                done.append(s)
                continue
            try:
                boxes = sw.find_sensitive(sw.ocr_lines(Image.open(io.BytesIO(s["img"])).convert("RGB")))
            except Exception:
                sw.log(traceback.format_exc())
                break                                  # Texterkennung nicht verfügbar
            done.append(s)
            if boxes:
                found.append((s, boxes))
        with self._lock:
            total = self.guide.add_sensitive(found)
            images = {id(s.get("img")) for s in done}
            for steps_ in [self.guide.steps, *self.guide.undo_stack]:
                for s in steps_:
                    if id(s.get("img")) in images:
                        s.pop("unscanned", None)
            self.save()
        if total:
            self.on_change()

    def pause(self):
        with self._lock:
            if not self.recorder or self.noting:
                return False
            self.paused = self.recorder.paused = not self.paused
            return True

    def shot(self):
        with self._lock:
            if self.recorder:
                self.recorder.request_shot()

    def begin_note(self, shot_taken=False):
        """Für die Dauer der Eingabe hält die Aufnahme an. Das Bild zeigt den Stand davor."""
        with self._lock:
            if not self.recorder or self.noting:
                return False
            if not shot_taken:
                self.recorder.request_note_shot()
            self.noting = self.recorder.paused = True
            return True

    def end_note(self, text):
        with self._lock:
            if not self.noting:
                return False
            self.noting = False
            if self.recorder:
                if text.strip():
                    self.recorder.add_note(text.strip())
                self.recorder.paused = self.paused
            return True

    def restore(self, i=None):
        """Aussortierte Klicks aus dem Papierkorb zurückholen: Nummer i oder alle."""
        self._join_scan()
        with self._lock:
            trash = self.guide.trash
            if self.recording or not (i is None or 0 <= i < len(trash)):
                return self.view()
            items = list(trash) if i is None else [trash[i]]
            self.guide.restore_trash(items)
            back = [s for s in self.guide.steps if any(s["img"] is t["img"] for t in items)]
            self._mark_unscanned(back)           # Aussortiertes wurde noch nicht durchsucht
            self.save()
        self._scan_pending()
        return self.view()

    def handle(self, msg):
        """Meldung des Rekorders verarbeiten. Das Bild zum Tastenkürzel „Foto“ macht er selbst."""
        if msg == ("hotkey", "stop"):
            self.stop()
        elif msg == ("hotkey", "pause"):
            self.pause()
        elif msg == ("hotkey", "note"):
            self.begin_note(shot_taken=True)
        elif msg[0] == "error":
            self.error = msg[1]
            self.stop()
        elif msg[0] != "count":
            return
        else:
            with self._lock:                          # schon während der Aufnahme: Absturz kostet nichts
                if self.recording:
                    self._mark_unscanned(self._rec_steps)
                    self.save()
        self.on_change()

    # ── Bearbeiten ──
    def _edit(self, i, change):
        """Führt change() aus, wenn gerade nicht aufgenommen wird und der Schritt existiert."""
        with self._lock:
            if not self.recording and 0 <= i < len(self.guide.steps):
                change()
                self.save()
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

    def settle(self, i, remove):
        """Wahrscheinlich überflüssigen Schritt i (oder alle, i = None) entfernen oder behalten."""
        with self._lock:
            if not self.recording and self.guide.settle(i, remove):
                self.save()
            return self.view()

    def undo(self):
        with self._lock:
            if not self.recording and self.guide.undo():
                self.save()
            return self.view()

    # ── Dokumentangaben ──
    def _change(self, change):
        with self._lock:
            if not self.recording:
                change()
                self.save()
            return self.view()

    def set_title(self, title):
        return self._change(lambda: setattr(self, "title", title.strip()[:200]))

    def set_doc(self, key, value):
        """Einleitung ("intro"), Abschluss ("outro") oder ein Feld des Dokumentkopfs (sw.QM_FIELDS)."""
        def change():
            if key in ("intro", "outro"):
                self.guide.doc[key] = value.rstrip()
            elif key in sw.QM_FIELDS:
                qm = {k: v for k, v in (self.guide.doc.get("qm") or {}).items() if k != key}
                if value.strip():
                    qm[key] = value.strip()
                self.guide.doc["qm"] = qm
        return self._change(change)

    def add_section(self, pos):
        def change():
            if 0 <= pos <= len(self.guide.steps):
                self.guide.add_section(pos, self.t("Neuer Abschnitt"))
        return self._change(change)

    # ── Export ──
    def export_options(self):
        """Auswahlmöglichkeiten, vorausgewählt wie beim letzten Mal."""
        formats = [[f, sw.FORMAT_LABELS[f], bool(self.s["formats"].get(f))] for f in sw.FORMATS]
        langs = [[l, sw.LANG_NAMES[l], l in self.s["export_langs"]] for l in sw.LANGS]
        styles = [[k, self.t(name), k == self.s["doc_style"]] for k, name in
                  (("simple", "Einfach"), ("modern", "Modern"), ("premium", "Premium"))]
        return {"formats": formats, "langs": langs, "styles": styles, "folder": self.folder, "title": self.title}

    def export(self, formats, langs, style, title):
        formats = [f for f in sw.FORMATS if f in formats]
        langs = [l for l in sw.LANGS if l in langs]
        if self.recording or not self.guide.steps:
            return {"error": self.t("Es gibt noch keine Schritte.")}
        if not formats or not langs:
            return {"error": self.t("Bitte mindestens ein Format und eine Sprache wählen.")}
        if style not in ("simple", "modern", "premium"):
            style = "modern"
        self.title = title.strip()
        self.save()
        self.s["formats"] = {f: f in formats for f in sw.FORMATS}
        self.s["export_langs"], self.s["doc_style"] = langs, style
        sw.save_settings(self.s)
        self._join_scan()                    # sonst gingen sensible Daten unverpixelt in die Datei
        try:
            os.makedirs(self.folder, exist_ok=True)
        except OSError as e:
            return {"error": self.t("Der Speicherort ist nicht nutzbar. Bitte einen anderen wählen.") + f"\n{e}"}
        name = f"{sw.file_stem(self.title, self.s['ui_lang'])} {dt.datetime.now():%Y-%m-%d %H-%M}"
        with self._lock:
            self.exported, errors = sw.export_guide(
                sw.free_base(self.folder, name, formats, langs), formats, langs, self.title,
                self.guide.steps, style, self._brand(), self.guide.doc)
        return {"files": [os.path.basename(p) for p in self.exported], "folder": self.folder,
                "failed": [f"{sw.FORMAT_LABELS[f]}: {self.t(e)}" for f, e in errors]}


    def save_file(self, path, title):
        """Anleitung als .stepwise-Datei zum Weitergeben. Ohne Papierkorb: er soll nicht unbemerkt mitgehen."""
        if self.recording or not self.guide.steps:
            return {"error": self.t("Es gibt noch keine Schritte.")}
        if not path.lower().endswith(sw.PROJECT_EXT):
            path += sw.PROJECT_EXT
        self._join_scan()                    # automatisch Verpixeltes muss in der Datei stehen
        try:
            with self._lock:
                sw.save_project(path, self.guide.steps, title.strip(), self.guide.doc)
        except OSError as e:
            sw.log(traceback.format_exc())
            return {"error": self.t("Die Anleitung konnte nicht gespeichert werden.") + f"\n{e}"}
        return {"saved": os.path.basename(path)}

    def preview(self, fmt, lang, style, title):
        """Dieselbe Datei wie beim Export, nur vorübergehend: so stimmt die Vorschau mit ihr überein."""
        if (fmt not in ("pdf", "html", "gif") or lang not in sw.LANGS
                or style not in ("simple", "modern", "premium") or self.recording or not self.guide.steps):
            return {"error": self.t("Die Vorschau konnte nicht erstellt werden.")}
        self._join_scan()
        with self._lock, tempfile.TemporaryDirectory() as folder:
            done, errors = sw.export_guide(os.path.join(folder, "vorschau"), [fmt], [lang], title.strip(),
                                           self.guide.steps, style, self._brand(), self.guide.doc)
            if errors:
                return {"error": self.t("Die Vorschau konnte nicht erstellt werden.") + f"\n{errors[0][1]}"}
            with open(done[0], "rb") as f:
                return {"data": base64.b64encode(f.read()).decode("ascii")}

    def open_file(self, i):
        """Nur selbst geschriebene Dateien öffnen: die Seite nennt eine Nummer, keinen Pfad."""
        if 0 <= i < len(self.exported):
            sw.open_path(self.exported[i])

    def open_folder(self):
        folder = os.path.dirname(self.exported[0]) if self.exported else self.folder
        if folder and os.path.isdir(folder):
            sw.open_path(os.path.normpath(folder))

    # ── Lupe, Klickmarke, Schwärzen, Zuschneiden, Markierungen ──
    @staticmethod
    def _full_size(s):
        return Image.open(io.BytesIO(s["img"])).size

    def _auto_zoom(self, s):
        """Ausschnitt rund um den Klick – oder None (kleines Bild, kein Klick)."""
        c = s.get("click") or {}
        r = c.get("rect")
        focus = c.get("pt") or ([(r[0] + r[2]) // 2, (r[1] + r[3]) // 2] if r else None)
        return sw.auto_zoom_box(*self._full_size(s), focus, r, c.get("end"))

    def _shaped(self, s, change, size, off):
        """Neue Liste der Markierungen: index None + shape = neu, shape None = entfernen, sonst ändern."""
        shapes = [dict(x) for x in s.get("shapes") or []]
        k, new = change.get("index"), change.get("shape")
        if k is not None:
            k = int(k)
            if not 0 <= k < len(shapes):
                return shapes
        if new is None:
            if k is not None:
                del shapes[k]
            return shapes
        at = lambda p: [round(min(max(float(p[n]), 0), size[n])) + off[n] for n in (0, 1)]
        t = shapes[k]["t"] if k is not None else new.get("t")
        if t == "arrow":
            item = {"t": t, "p1": at(new["p1"]), "p2": at(new["p2"])}
            if abs(item["p1"][0] - item["p2"][0]) + abs(item["p1"][1] - item["p2"][1]) < 8:
                return shapes
        elif t == "text":
            item = {"t": t, "pt": at(new["pt"]), "text": str(new.get("text") or "").strip()[:80] or "Text"}
        elif t == "num":
            label = new.get("label") or {}
            item = {"t": t, "pt": at(new["pt"]),
                    "label": {l: str(label[l])[:200] for l in sw.LANGS if str(label.get(l) or "").strip()}}
        else:
            return shapes
        if k is None:
            shapes.append(item)
        else:
            shapes[k] = item
        return shapes

    def _shape_handles(self, s, off, size):
        """Markierungen mit ihrer Lage im angezeigten Bild (nur die im Ausschnitt)."""
        full, out = self._full_size(s), []
        move = lambda p: [p[0] - off[0], p[1] - off[1]]
        inside = lambda p: 0 <= p[0] < size[0] and 0 <= p[1] < size[1]
        number = 0
        for k, sh in enumerate(s.get("shapes") or []):
            item = {"index": k, "t": sh["t"]}
            if sh["t"] == "arrow":
                item["p1"], item["p2"] = move(sh["p1"]), move(sh["p2"])
                visible = inside(item["p1"]) or inside(item["p2"])
            elif sh["t"] == "text":
                x, y, w, h, _ = sw.label_box(full, sh["pt"], sh.get("text", ""))
                item["pt"] = move((round(x), round(y)))
                item.update(size=[round(w), round(h)], text=sh.get("text", ""))
                visible = inside(item["pt"])
            else:
                number += 1
                item.update(pt=move(sh["pt"]), r=sw.marker_radius(full), n=number, label=sh.get("label") or {})
                visible = inside(item["pt"])
            if visible:
                out.append(item)
        return out

    def _brand(self):
        """Wie in den Einstellungen – nur entsteht keine Lupe erst beim Export („Premium“-Automatik):
        Exportiert wird, was beim Bearbeiten zu sehen ist."""
        b = sw.brand_of(self.s)
        if b["loupe_mode"] != "all":
            b["loupe_mode"] = "off"
        return b

    def _adjusted(self, s, change):
        """Kopie von s mit geänderter Klickmarke, Lupe oder Schwärzung. Koordinaten kommen aus dem
        angezeigten (ggf. zugeschnittenen) Bild."""
        s = dict(s)
        img, off = sw.render_layers(dict(s, click=None))
        if "marker" in change and s.get("click"):
            old, click = self._marker(s, off), dict(s["click"])
            if old:
                x = min(max(float(change["marker"][0]), 0), img.width - 1)
                y = min(max(float(change["marker"][1]), 0), img.height - 1)
                dx, dy = round(x - old[0]), round(y - old[1])
                if click.get("pt"):
                    click["pt"] = [click["pt"][0] + dx, click["pt"][1] + dy]
                if click.get("rect"):
                    l, t, r, b = click["rect"]
                    click["rect"] = [l + dx, t + dy, r + dx, b + dy]
                s["click"] = click
        if "shape" in change:
            s["shapes"] = self._shaped(s, change["shape"], img.size, off)
        if "crop" in change:
            box = change["crop"]
            if box is None:
                s.pop("zoom", None)
            elif box == "auto":
                s["zoom"] = self._auto_zoom(s) or s.get("zoom")
                if not s["zoom"]:
                    del s["zoom"]
            else:
                xs = sorted(min(max(float(v), 0), img.width) for v in box[0::2])
                ys = sorted(min(max(float(v), 0), img.height) for v in box[1::2])
                if xs[1] - xs[0] >= 40 and ys[1] - ys[0] >= 40:
                    s["zoom"] = [round(xs[0]) + off[0], round(ys[0]) + off[1],
                                 round(xs[1]) + off[0], round(ys[1]) + off[1]]
        if "redact" in change:
            s["redact"] = self._redacted(s, change["redact"], img.size, off)
        if "loupe" in change:
            lp = change["loupe"]
            if lp is None:
                s["loupe"] = {"on": False}
            elif lp == "new":
                inside = lambda p: p and 0 <= p[0] - off[0] < img.width and 0 <= p[1] - off[1] < img.height
                pt = next((p for p in (s.get("pt"), (s.get("click") or {}).get("pt")) if inside(p)),
                          [off[0] + img.width // 2, off[1] + img.height // 2])
                s["loupe"] = {"on": True, "pt": list(pt)}
            else:
                at = lambda x, y: [round(float(x) + off[0]), round(float(y) + off[1])]
                limit = lambda v, lo, hi: min(hi, max(lo, float(v)))
                keep = {"click": True} if (s.get("loupe") or {}).get("click") else {}
                s["loupe"] = {**keep, "on": True, "pt": at(lp["px"], lp["py"]), "pos": at(lp["x"], lp["y"]),
                              "size": 2 * float(lp["r"]) / min(img.size), "zoom": limit(lp["zoom"], 1.5, 4),
                              "shape": "rect" if lp["shape"] == "rect" else "circle",
                              "aspect": limit(lp["aspect"], 0.5, 8), "beam": limit(lp["beam"], 0, 0.5)}
        if "loupe_click" in change:           # Klickmarke auch in der Lupe zeigen
            own = dict(s.get("loupe") or {})
            own.pop("click", None)
            if change["loupe_click"]:
                own["click"] = True
            s["loupe"] = own
        return s

    def _redacted(self, s, change, size, off):
        """Neue Liste der Bereiche: index None + box = neu, box None = entfernen, sonst ändern."""
        areas = [dict(r) for r in s.get("redact") or []]
        k, box = change.get("index"), change.get("box")
        if k is not None and not 0 <= int(k) < len(areas):
            return areas
        if box is None:
            if k is not None:
                del areas[int(k)]
            return areas
        xs = sorted(min(max(float(v), 0), size[0]) for v in box[0::2])
        ys = sorted(min(max(float(v), 0), size[1]) for v in box[1::2])
        if xs[1] - xs[0] < 4 or ys[1] - ys[0] < 4:          # versehentlicher Klick
            return areas
        new = {"box": [round(xs[0]) + off[0], round(ys[0]) + off[1], round(xs[1]) + off[0], round(ys[1]) + off[1]],
               "mode": "black" if change.get("mode") == "black" else "pixel"}
        if k is None:
            areas.append(new)
        else:
            areas[int(k)].update(new)
        return areas

    def adjust(self, i, change, preview):
        """preview: nur das Bild liefern, wie es aussähe (während des Ziehens). Sonst übernehmen."""
        with self._lock:
            if self.recording or not 0 <= i < len(self.guide.steps):
                return None if preview else self.view()
            new = self._adjusted(self.guide.steps[i], change)
            if preview:
                return self._frame(new, self._number(i))
            self.guide.snapshot()
            step = self.guide.steps[i]
            for k in ("click", "loupe", "redact", "shapes", "zoom"):
                if k in new:
                    step[k] = new[k]
                else:
                    step.pop(k, None)            # z. B. „Ganzes Bild“
            self.save()
            return self.view()

    def set_mark(self, i, key, value):
        """Klickmarke (click_style), Farbe (mark_color) oder schlicht (mark_plain) wählen.
        i = None: für die ganze Anleitung (eigene Wahl einzelner Schritte entfällt)."""
        valid = {"click_style": lambda v: v in sw.CLICK_STYLES, "mark_plain": lambda v: isinstance(v, bool),
                 "mark_color": lambda v: v == "" or v == sw.valid_color(v)}
        with self._lock:
            if self.recording or key not in valid or not valid[key](value):
                return self.view()
            if i is None:
                self.s[key] = value
                sw.save_settings(self.s)
                if any(key in s for s in self.guide.steps):
                    self.guide.snapshot()
                    for s in self.guide.steps:
                        s.pop(key, None)
            elif 0 <= i < len(self.guide.steps):
                self.guide.snapshot()
                self.guide.steps[i][key] = value
            self.save()
            return self.view()

    def samples(self, color="", plain=False):
        """Kleines Beispielbild je Klickmarke, gezeichnet wie im Export."""
        base = Image.new("RGB", (150, 100), (240, 241, 246))
        ImageDraw.Draw(base).rounded_rectangle([48, 42, 128, 74], 7, fill="white", outline=(205, 208, 218))
        color = sw.hex_to_rgb(color) if sw.valid_color(color) else self._brand()["color"]
        click = {"pt": [80, 58], "rect": [48, 42, 128, 74]}
        return {k: data_url(sw.draw_click(base.copy(), click, k, color, 1, bool(plain)))
                for k in ("ring", "spotlight", "cursor", "number", "frame", "none")}

    # ── Anzeige-Daten ──
    def _number(self, i):
        return sum(1 for s in self.guide.steps[:i + 1] if s["kind"] != "section")

    def _marker(self, s, off):
        """Anfasser der Klickmarke im angezeigten Bild – oder None."""
        click = s.get("click") or {}
        if (s.get("click_style") or self._brand()["click_style"]) == "none":
            return None
        r = click.get("rect")
        p = click.get("pt") or ([(r[0] + r[2]) / 2, (r[1] + r[3]) / 2] if r else None)
        return [p[0] - off[0], p[1] - off[1]] if p else None

    def _frame(self, s, n, box=None):
        """Bild eines Schritts samt Lage der ziehbaren Teile – oder None (ohne Bild)."""
        if sw.show_image(s):
            img, off, geo = sw.compose(s, self.s["doc_style"], self._brand(), n)
            areas = []
            for k, r in enumerate(s.get("redact") or []):
                left, top, right, bottom = (v - off[n % 2] for n, v in enumerate(r["box"]))
                if right > 0 and bottom > 0 and left < img.width and top < img.height:   # im Ausschnitt
                    areas.append({"index": k, "box": [left, top, right, bottom], "mode": r.get("mode", "pixel"),
                                  "auto": r.get("auto")})
            return {"src": data_url(img, box), "w": img.width, "h": img.height, "marker": self._marker(s, off),
                    "redact": areas, "shapes": self._shape_handles(s, off, img.size), "loupe": dict(zip(("px", "py", "x", "y", "r", "zoom", "aspect", "shape", "beam"), geo)) if geo else None}
        keys = sw.step_keys(s, self.s["ui_lang"])
        if not keys:
            return None
        img = sw.keycaps_image(keys, s.get("count", 1), 64)
        return {"src": data_url(img, box), "w": img.width, "h": img.height, "marker": None, "loupe": None,
                "redact": [], "shapes": []}

    def _picture_key(self, s, n):
        brand = self._brand()
        return repr((id(s["img"]), sw.layers_key(sw.effective_marks(s, brand), brand["click_style"], brand["color"], n), s.get("loupe"),
                     sw.loupe_params(s, self.s["doc_style"], brand), sw.show_image(s),
                     tuple(s.get("keys") or ()), s.get("count", 1)))

    def _thumb(self, s, n, key):
        if key not in self._pictures:        # das Bild mit ablegen, damit seine id nicht neu vergeben wird
            frame = self._frame(s, n, (192, 108))
            self._pictures[key] = (s["img"], frame and frame["src"])
        return self._pictures[key][1]

    def _step_view(self, s, n):
        section = s["kind"] == "section"
        key = self._picture_key(s, n)
        lp = sw.loupe_params(s, self.s["doc_style"], self._brand())
        own = s.get("loupe") or {}
        marks = sw.effective_marks(s, self._brand())
        return {"text": s["title"] if section else sw.describe(s, self.s["ui_lang"]),
                "thumb": None if section else self._thumb(s, n, key), "key": key, "section": section,
                "showImage": sw.show_image(s), "hasImage": not section, "clickable": bool(s.get("click")),
                "zoomed": bool(s.get("zoom")), "canAutoZoom": not section and bool(self._auto_zoom(s)),
                "shapes": [{"t": x["t"], "text": x.get("text", ""), "label": x.get("label") or {}}
                           for x in s.get("shapes") or []],
                "suspect": s.get("suspect"), "aiReason": s.get("ai_reason"),
                "aiText": s.get("ai_text"), "aiMerge": s.get("ai_merge"),
                "hints": [{"t": h["t"], "src": h.get("src"), "why": h.get("why"), "text": h.get("text")}
                          for h in s.get("hints") or []],
                "autoRedact": sorted({r["auto"] for r in s.get("redact") or [] if r.get("auto") and not r.get("ok")}),
                "ownStyle": s.get("click_style"), "color": marks["mark_color"], "plain": marks["mark_plain"],
                "loupe": {"zoom": lp[1], "shape": own.get("shape", "circle"), "click": bool(own.get("click")),
                          "beam": own.get("beam", sw.LOUPE_BEAM)} if lp else None}

    def _trash_view(self, s):
        return {"text": sw.describe(s, self.s["ui_lang"]), "thumb": self._thumb(s, 1, self._picture_key(s, 1))}

    def view(self):
        with self._lock:
            steps = [] if self.recorder else list(self.guide.steps)
            n, views = 0, []
            for s in steps:
                n += s["kind"] != "section"
                views.append(self._step_view(s, n))
            lang, doc = self.s["ui_lang"], self.guide.doc
            return {"recording": self.recording, "title": self.title, "error": self.error,
                    "suggestion": "" if self.title or not steps else sw.suggest_title(steps, lang) or "",
                    "doc": {"intro": doc.get("intro", ""), "outro": doc.get("outro", ""), "qm": dict(doc.get("qm") or {})},
                    "qmFields": [[k, sw.DOC[lang]["qm_" + k]] for k in sw.QM_FIELDS],
                    "id": self.gid, "saveError": self.save_error,
                    "focus": self.focus,
                    "ai": {"ready": bool(ai.config(self.s)), "busy": bool(self._ai and self._ai.is_alive()),
                           "error": self.ai_error, "found": self.ai_found,
                           "provider": ai.PROVIDERS.get(self.s.get("ai_provider"), {}).get("name", "")},
                    "trash": [] if self.recorder else [self._trash_view(t) for t in self.guide.trash],
                    "stopKey": " + ".join(sw.hotkey_parts(self.s["hotkey_stop"], self.s["ui_lang"])),
                    "canUndo": not self.recorder and bool(self.guide.undo_stack),
                    "markStyle": self.s["click_style"], "steps": views,
                    "langs": [[l, sw.LANG_NAMES[l]] for l in sorted(sw.LANGS, key=lambda l: l != self.s["ui_lang"])]}

    def image(self, i):
        with self._lock:
            if not 0 <= i < len(self.guide.steps):
                return None
            return self._frame(self.guide.steps[i], self._number(i))


# ── Fenster ──────────────────────────────────────────────────────────────
def hwnd_of(window):
    return window.native.Handle.ToInt64()


class Api:
    """Von JavaScript aufrufbar. Attribute mit _ bleiben für die Seite unsichtbar."""

    def __init__(self, controller):
        self._c = controller
        self._main = self._overlay = self._note = None
        self._minimized = self._note_open = False
        self._before_note = None             # Fenster, das nach der Notiz wieder nach vorn kommt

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

    def settle(self, i, remove):
        return self._c.settle(None if i is None else int(i), bool(remove))

    def take_ai(self, i, field, accept):
        return self._c.take_ai(int(i), str(field), bool(accept))

    def take_hint(self, i, k, accept):
        return self._c.take_hint(int(i), int(k), bool(accept))

    def take_all_ai(self, accept):
        return self._c.take_all_ai(bool(accept))

    def confirm_redact(self, i, keep):
        return self._c.confirm_redact(int(i), bool(keep))

    def ai_review(self):
        return self._c.ai_review()

    def set_ai_key(self, key):
        return self._c.set_ai_key(str(key))

    def test_ai(self):
        return self._c.test_ai()

    def undo(self):
        return self._c.undo()

    def adjust(self, i, change, preview):
        return self._c.adjust(int(i), dict(change), bool(preview))

    def set_mark(self, i, key, value):
        return self._c.set_mark(None if i is None else int(i), str(key), value)

    def samples(self, color, plain):
        return self._c.samples(str(color), bool(plain))

    def library(self):
        return self._c.library()

    def open_guide(self, gid):
        return self._c.open_guide(str(gid))

    def delete_guide(self, gid):
        return self._c.delete_guide(str(gid))

    def ui(self):
        return self._c.ui()

    def settings(self):
        return self._c.settings_view()

    def set_setting(self, key, value):
        return self._c.set_setting(str(key), value)

    def set_hotkey(self, key, vk, mods):
        return self._c.set_hotkey(str(key), int(vk), [str(m) for m in mods])

    def choose_path(self, kind):
        """Dateiauswahl für Logo, Exportordner, zentrale Datei bzw. „zentrale Datei speichern“."""
        import webview
        c, json_type = self._c, ("Stepwise JSON (*.json)",)
        if kind == "export_dir":
            picked = self._main.create_file_dialog(webview.FileDialog.FOLDER)
        elif kind == "logo":
            picked = self._main.create_file_dialog(webview.FileDialog.OPEN,
                                                   file_types=("PNG JPG (*.png;*.jpg;*.jpeg)",))
        elif kind == "central_file":
            picked = self._main.create_file_dialog(webview.FileDialog.OPEN, file_types=json_type)
        else:
            picked = self._main.create_file_dialog(webview.FileDialog.SAVE, save_filename=sw.CENTRAL_NAME,
                                                   file_types=json_type)
        if not picked:
            return c.settings_view()
        path = picked if isinstance(picked, str) else picked[0]
        return c.make_central(path) if kind == "central_save" else c.set_path(kind, path)

    def save_file_dialog(self, title):
        import webview
        picked = self._main.create_file_dialog(
            webview.FileDialog.SAVE, directory=self._c.folder,
            save_filename=sw.file_stem(str(title).strip(), self._c.s["ui_lang"]) + sw.PROJECT_EXT,
            file_types=(self._c.t("Stepwise Anleitung") + " (*.stepwise)",))
        if not picked:
            return None
        return self._c.save_file(picked if isinstance(picked, str) else picked[0], str(title))

    def import_dialog(self):
        import webview
        picked = self._main.create_file_dialog(webview.FileDialog.OPEN, directory=sw.documents_dir(),
                                               file_types=(self._c.t("Stepwise Anleitung") + " (*.stepwise)",))
        return self._c.import_file(picked[0]) if picked else None

    def set_title(self, title):
        return self._c.set_title(str(title))

    def set_doc(self, key, value):
        return self._c.set_doc(str(key), str(value))

    def add_section(self, pos):
        return self._c.add_section(int(pos))

    def export_options(self):
        return self._c.export_options()

    def preview(self, fmt, lang, style, title):
        return self._c.preview(str(fmt), str(lang), str(style), str(title))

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

    def start(self, insert_at=None, replace=False):
        if not sw.IS_WIN or not self._c.start(None if insert_at is None else int(insert_at), bool(replace)):
            return
        if self._c.s.get("hide_mode") == "hide":
            self._main.hide()
        else:
            self._main.minimize()
        self._minimized = True
        self._show_overlay()
        sw.beep("start", self._c.s["sounds"])
        time.sleep(0.4)
        self._c.listen()
        self._refresh()

    def stop(self):
        self._finish_note()
        if self._c.stop():
            self._refresh()

    def pause(self):
        if self._c.pause():
            sw.beep("pause" if self._c.paused else "resume", self._c.s["sounds"])
            self._refresh()

    def shot(self):
        self._c.shot()
        sw.beep("note", self._c.s["sounds"])

    def note(self):
        if self._c.begin_note():
            self._refresh()

    def note_done(self, text):
        if self._c.end_note(str(text)):
            if str(text).strip():
                sw.beep("note", self._c.s["sounds"])
            self._refresh()

    def restore(self, i):
        return self._c.restore(None if i is None else int(i))

    def _finish_note(self):
        """Vor dem Beenden: ein angefangener Hinweis geht nicht verloren."""
        if self._c.noting:
            self.note_done(self._note.evaluate_js("document.getElementById('text').value") or "")

    def _sync_note(self):
        """Eingabefenster zeigen bzw. verstecken, je nachdem ob gerade eine Notiz entsteht."""
        if self._c.noting == self._note_open:
            return
        self._note_open = self._c.noting
        try:
            if self._note_open:
                self._before_note = sw.user32.GetForegroundWindow()
                hwnd = hwnd_of(self._note)
                sw.user32.SetWindowDisplayAffinity(hwnd, 0x11)
                self._note.show()
                sw.user32.keybd_event(0x12, 0, 0, 0)         # kurzer Alt-Druck hebt die Fokus-Sperre auf
                sw.user32.keybd_event(0x12, 0, 2, 0)
                sw.user32.SetForegroundWindow(hwnd)
                self._note.evaluate_js(f"reset({json.dumps(self._c.ui()['texts'])})")
            else:
                self._note.hide()
                if self._before_note:
                    sw.user32.SetForegroundWindow(self._before_note)
        except Exception:
            sw.log(traceback.format_exc())

    def _show_overlay(self):
        if not self._c.s.get("show_overlay", True):
            return
        try:
            hwnd = hwnd_of(self._overlay)
            if not sw.user32.SetWindowDisplayAffinity(hwnd, 0x11):     # sonst wäre sie in den Screenshots
                return
            ex = sw.user32.GetWindowLongW(hwnd, -20)
            sw.user32.SetWindowLongW(hwnd, -20, ex | 0x08000000 | 0x00000080)   # NOACTIVATE | TOOLWINDOW
            keys = {k: " + ".join(sw.hotkey_parts(self._c.s["hotkey_" + k], self._c.s["ui_lang"]))
                    for k in ("stop", "pause", "note", "shot")}
            self._overlay.evaluate_js(f"reset({json.dumps(keys)},{json.dumps(self._c.ui()['texts'])})")
            sw.user32.ShowWindow(hwnd, 4)                               # SW_SHOWNOACTIVATE
        except Exception:
            sw.log(traceback.format_exc())

    def _refresh(self):
        """Nach jeder Änderung: Anzeige zählt mit; nach dem Stoppen kommt das Fenster zurück."""
        self._sync_note()
        if self._c.recording:
            self._overlay.evaluate_js(f"count({self._c.count},{json.dumps(self._c.paused)})")
            return
        if self._overlay_visible():
            self._overlay.hide()
            sw.beep("stop", self._c.s["sounds"])
        if self._minimized:
            self._minimized = False
            self._main.show()
            self._main.restore()
        self._main.evaluate_js("refresh()")

    def _overlay_visible(self):
        return bool(sw.user32.IsWindowVisible(hwnd_of(self._overlay)))

    def _pump(self):
        while True:
            try:                  # mit Timeout: jede Aufnahme bringt eine neue Warteschlange mit
                msg = self._c.q.get(timeout=0.1)
                if msg == ("hotkey", "stop") or msg[0] == "error":
                    self._finish_note()
                paused = self._c.paused
                self._c.handle(msg)
                if self._c.paused != paused and self._c.recording:
                    sw.beep("pause" if self._c.paused else "resume", self._c.s["sounds"])
                elif msg == ("hotkey", "shot"):
                    sw.beep("note", self._c.s["sounds"])
            except queue.Empty:
                pass
            except Exception:
                sw.log(traceback.format_exc())


def close_splash():
    """Startbild der portablen EXE schließen, sobald das Fenster da ist (nur dort gibt es pyi_splash)."""
    try:
        import pyi_splash
        pyi_splash.close()
    except Exception:
        pass


def unblock_bundle():
    """Entfernt die Download-Markierung (Mark of the Web) von den .NET-Dateien des Programmordners.

    Wird die portable ZIP aus dem Internet geladen und mit dem Explorer entpackt, bekommt jede Datei
    einen Zone.Identifier-Stream. .NET Framework lädt solche Assemblys nicht ("Failed to resolve
    Python.Runtime.Loader.Initialize"), und das Fenster (pywebview über pythonnet) startet nicht."""
    base = getattr(sys, "_MEIPASS", None)
    if not sw.IS_WIN or not getattr(sys, "frozen", False) or not base:
        return
    for sub in ("pythonnet", "clr_loader", "webview"):
        for root, _, names in os.walk(os.path.join(base, sub)):
            for name in names:
                if name.lower().endswith((".dll", ".exe")):
                    try:
                        os.remove(os.path.join(root, name) + ":Zone.Identifier")
                    except OSError:
                        pass                 # keine Markierung (der Normalfall) oder kein Schreibrecht


def main(steps=(), path=None, library=None):
    """steps: fertige Schritte zum Vorladen, library: eigener Speicherort (beides demo.py).
    path: .stepwise-Datei, die gleich geöffnet wird (Doppelklick)."""
    import ctypes
    from ctypes import wintypes
    unblock_bundle()
    import webview

    sw.user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
    sw.user32.IsWindowVisible.argtypes = [wintypes.HWND]

    api = Api(Controller(sw.load_settings(), library=library))
    api._c.guide.steps = list(steps)
    if path:
        api._c.import_file(path)
    api._c.on_change = api._refresh
    api._main = webview.create_window("Stepwise", os.path.join(WEB, "index.html"), js_api=api,
                                      width=1280, height=800, min_size=(900, 600))

    def closing():                       # mitten in der Aufnahme geschlossen: abschließen und speichern
        api._c.stop()                    # kein Rückgabewert, False würde das Schließen verhindern

    api._main.events.closing += closing
    api._main.events.shown += close_splash
    width = 520
    api._overlay = webview.create_window("Stepwise Aufnahme", os.path.join(WEB, "overlay.html"), js_api=api,
                                         width=width, height=60, frameless=True, on_top=True, hidden=True,
                                         resizable=False, min_size=(width, 60), x=(webview.screens[0].width - width) // 2, y=10)
    screen = webview.screens[0]
    api._note = webview.create_window("Stepwise Notiz", os.path.join(WEB, "note.html"), js_api=api,
                                      width=460, height=240, frameless=True, on_top=True, hidden=True,
                                      resizable=False, x=(screen.width - 460) // 2, y=(screen.height - 240) // 3)
    # shortcut: schließt man das Hauptfenster, werden die versteckten Fenster mit zerstört
    api._main.events.closed += lambda: (api._overlay.destroy(), api._note.destroy())
    webview.start(lambda: threading.Thread(target=api._pump, daemon=True).start())


if __name__ == "__main__":
    try:
        main(path=next((a for a in sys.argv[1:] if a.lower().endswith(sw.PROJECT_EXT)), None))
    except Exception:
        sw.log(traceback.format_exc())
        raise
