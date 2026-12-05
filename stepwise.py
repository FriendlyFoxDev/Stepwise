#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Stepwise – record your clicks, get a finished step-by-step guide.

A modern replacement for the Windows Steps Recorder (psr.exe). Records mouse
clicks, keyboard input and scrolling together with screenshots and turns them
into a step-by-step guide (Word, PDF, HTML, PowerPoint, GIF, Markdown) in
English, German and/or Romanian.

Run:          python stepwise.py  [project.stepwise]
Make icon:    python stepwise.py --make-icon icon.ico
Version:      python stepwise.py --version

License: MIT (see LICENSE). Code comments are in German.
"""

APP_NAME = "Stepwise"
VERSION = "1.0.0"

import base64
import copy
import ctypes
import datetime as dt
import hashlib
import html as htmllib
import io
import json
import math
import os
import platform
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import zipfile

IS_WIN = sys.platform == "win32"

# Muss vor jedem Fenster passieren, damit Maus-, Screenshot- und
# UI-Automation-Koordinaten alle in echten Bildschirmpixeln vorliegen.
if IS_WIN:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    try:  # eigenes Taskleisten-Icon statt Python-Icon
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Stepwise.App")
    except Exception:
        pass

from PIL import Image, ImageChops, ImageDraw, ImageFilter

# ════════════════════════════════════════════════════════════════════════
#  Konstanten
# ════════════════════════════════════════════════════════════════════════

FORMATS = ("docx", "pdf", "html", "pptx", "gif", "md")
FORMAT_LABELS = {"docx": "Word", "pdf": "PDF", "html": "HTML", "pptx": "PowerPoint", "gif": "GIF", "md": "Markdown"}
LANGS = ("de", "en", "ro")
LANG_NAMES = {"de": "Deutsch", "en": "English", "ro": "Română"}
LANG_SHORT = {"de": "DE", "en": "EN", "ro": "RO"}
MODIFIERS = ("ctrl", "alt", "shift", "win")
HOTKEYS = ("hotkey_stop", "hotkey_pause", "hotkey_note", "hotkey_shot")
AUTO_KEYS = ("merge_keys", "merge_clicks", "merge_menus", "auto_clean", "auto_redact_pw", "auto_sensitive",
             "auto_zoom", "keys_no_image", "auto_title")
AUTO_LABELS = {"merge_keys": "s_merge_keys", "merge_clicks": "s_merge_clicks", "auto_clean": "s_auto_clean",
               "auto_redact_pw": "s_auto_pw", "keys_no_image": "s_keys_noimg", "merge_menus": "s_merge_menus",
               "auto_sensitive": "s_auto_sens", "auto_zoom": "s_auto_zoom", "auto_title": "s_auto_title"}
KEY_SHOT_DELAY = 0.6         # Sekunden nach einem Tastendruck, bis der Screenshot gemacht wird
BROWSERS = {"chrome.exe", "msedge.exe", "brave.exe", "firefox.exe", "opera.exe", "vivaldi.exe", "chromium.exe",
            "iexplore.exe", "arc.exe"}
PROJECT_EXT = ".stepwise"
DRAG_THRESHOLD = 12          # Pixel, ab denen ein Klick als Ziehen gilt
CAPTURE_MODES = ("window", "screen", "click")
CROP_MARGIN = 20             # Rand um das Fenster beim Zuschnitt (Pixel)
CLICK_AREA = (960, 600)      # Ausschnitt „Bereich um den Klick“ bei 1080p, skaliert mit der Auflösung
DOC_DPI = 110                # kleine Ausschnitte werden im Dokument nicht hochskaliert
MAX_IMG_WIDTH = 1600         # Screenshots werden darauf verkleinert
JPEG_QUALITY = 82
UNDO_LIMIT = 40

DEFAULT_BRAND = "#E8505B"          # Koralle (wie das Icon) – in den Einstellungen änderbar
ACCENT_RGB = (232, 80, 91)
AMBER_RGB = (232, 163, 23)
ACCENT = "#E8505B"
ACCENT_HOVER = "#C9404B"
RED = "#E03131"                    # Aufnahme
RED_HOVER = "#C92A2A"
BG = ("#F4F4F6", "#161618")
CARD = ("#FFFFFF", "#232326")
CHIP = ("#ECECEF", "#323236")
TEXT = ("#1F1F23", "#ECECEE")
MUTED = ("#6E6E78", "#A0A0AA")
BORDER = ("#DCDCE1", "#3C3C42")
GREEN = "#1E9E5A"
AMBER = "#E8A317"

WM_KEYDOWN, WM_KEYUP, WM_SYSKEYDOWN, WM_SYSKEYUP = 0x100, 0x101, 0x104, 0x105

# ════════════════════════════════════════════════════════════════════════
#  Texte der Oberfläche
# ════════════════════════════════════════════════════════════════════════

UI = {
    "de": dict(
        app_sub="Aufzeichnen. Dokumentieren. Fertig.",
        start="●   Aufzeichnung starten", stop="■   Aufzeichnung beenden",
        pause="Pause", resume="Fortsetzen", settings="⚙  Einstellungen",
        open="Projekt öffnen", save_project="Projekt speichern",
        title_ph="Titel der Anleitung",
        steps_hdr="Aufgezeichnete Schritte",
        list_hint="Klick: bearbeiten  ·  Ziehen: sortieren  ·  ↑↓  ·  Entf",
        pn_text_hint="Text anklicken und direkt lostippen – wird sofort übernommen.",
        pn_auto_text="↺  Automatischen Text verwenden",
        pn_hint_none="Werkzeug oben wählen – oder eine Markierung im Bild anklicken, um sie zu verschieben oder zu löschen.",
        pn_hint_crop="Rahmen aufziehen – alles außerhalb wird abgeschnitten.",
        pn_hint_black="Rechteck aufziehen, um einen Bereich zu schwärzen.",
        pn_hint_pixel="Rechteck aufziehen, um einen Bereich zu verpixeln.",
        pn_hint_loupe="Auf die Stelle klicken, die vergrößert werden soll.",
        undo="↶  Rückgängig", clear_all="Alle verwerfen",
        empty="Noch keine Schritte.\n\nStarte eine Aufnahme – das Fenster verschwindet automatisch "
              "in den Hintergrund und kommt mit dem Tastenkürzel wieder.",
        step="Schritt {n}",
        output="Format", langs="Sprachen", style="Stil", style_simple="Schlicht", style_modern="Modern", style_premium="Premium",
        export="Exportieren", preview="Vorschau", preview_busy="Vorschau wird erstellt …",
        st_ready="Bereit", st_rec="Aufnahme läuft · {n} Schritte", st_paused="Pausiert · {n} Schritte",
        st_done="{n} Schritte",
        hint_stop="Beenden", hint_pause="Pause", hint_note="Notiz",
        rec_title="● REC – Stepwise", paused_title="⏸ Pause – Stepwise",
        q_existing="Es gibt noch nicht gespeicherte Schritte.\nNeu beginnen oder an die bestehende Aufnahme anhängen?",
        b_new="Neu beginnen", b_append="Anhängen", b_cancel="Abbrechen",
        q_discard="Alle aufgezeichneten Schritte verwerfen?",
        no_steps="Es wurden noch keine Schritte aufgezeichnet.",
        no_format="Bitte mindestens ein Ausgabeformat auswählen.",
        no_lang="Bitte mindestens eine Sprache auswählen.",
        saved="Exportiert:", b_open="Ordner öffnen", b_close="Schließen",
        save_error="Fehler beim Speichern ({fmt}):\n{err}",
        project_type="Stepwise-Projekt", project_saved="Projekt gespeichert:",
        project_error="Das Projekt konnte nicht geöffnet werden:\n{err}",
        q_open_unsaved="Die aktuellen Schritte sind nicht gespeichert.\nTrotzdem ein anderes Projekt öffnen?",
        b_open_anyway="Öffnen",
        q_recover="Es wurde eine nicht gespeicherte Aufnahme gefunden\n({n} Schritte vom {date}).\n\nWiederherstellen?",
        b_restore="Wiederherstellen", b_drop="Verwerfen",
        edit_title="Beschreibung bearbeiten", edit_prompt="Beschreibung für Schritt {n} ({lang}):", b_ok="OK",
        q_quit="Es gibt nicht gespeicherte Schritte. Trotzdem beenden?", b_quit="Beenden",
        note_title="Notiz hinzufügen", note_prompt="Hinweis, der als eigener Schritt in der Anleitung erscheint:",
        tr_title='Aussortierte Klicks',
        tr_info='Diese Klicks hatten kein erkennbares Ziel (z. B. nur ein Fenster aktiviert) oder waren Wiederholungen. Du kannst sie einzeln oder alle zurückholen.',
        tr_restore='Wiederherstellen',
        tr_restore_all='Alle wiederherstellen',
        tr_empty='Papierkorb leeren',
        s_hk_shot='Bildschirmfoto als Schritt',
        hint_shot='Foto',
        tab_auto='Automatik',
        s_auto_hdr='Intelligente Aufnahme',
        s_merge_keys='Enter/Tab an die Eingabe anhängen',
        s_merge_keys_sub='„… eingegeben und mit [Enter] bestätigt“ statt zwei Schritten.',
        s_merge_clicks='Klick ins Feld mit der Eingabe zusammenfassen',
        s_merge_clicks_sub='Der Klick zum Aktivieren eines Feldes wird kein eigener Schritt.',
        s_auto_clean='Leerlauf-Klicks aussortieren',
        s_auto_clean_sub='Klicks ohne erkennbares Ziel und Wiederholungen landen im Papierkorb.',
        s_auto_pw='Passwortfelder im Bild schwärzen',
        s_auto_pw_sub='Das Feld wird im Screenshot automatisch unkenntlich gemacht.',
        s_keys_noimg='Tastenschritte ohne Bild',
        s_keys_noimg_sub='Tasten erscheinen als Tastensymbole; pro Schritt umschaltbar.',
        card_doc='Dokument & Einleitung',
        card_outro='Abschluss',
        card_empty='leer',
        card_filled='{n} Angaben',
        add_section='+ Abschnitt',
        new_section='Neuer Abschnitt',
        pn_section='Abschnitt – Zwischenüberschrift im Dokument',
        pn_show_img='Bild im Dokument',
        pn_img_hidden='Bild erscheint nicht im Dokument',
        pn_doc_hint='Erscheint oben im Dokument – leere Felder werden weggelassen.',
        pn_outro_hint='Erscheint am Ende des Dokuments – z. B. Ergebnis oder Ansprechpartner.',
        pn_intro='Einleitung (Ziel, Voraussetzungen)',
        ed_arrow='Pfeil',
        ed_text='Text',
        ed_marker='Nummer',
        pn_text_prompt='Text für die Markierung:',
        pn_hint_arrow='Mit der Maus ziehen: Pfeil vom Start- zum Zielpunkt.',
        pn_hint_text='Ins Bild klicken und den Text für das Schild eingeben.',
        pn_hint_marker='Ins Bild klicken – setzt fortlaufende Nummern ①②③.',
        b_add="Hinzufügen", note_keys="Strg+Enter = Hinzufügen   ·   Esc = Abbrechen",
        ed_title="Bild bearbeiten", ed_black="Schwärzen", ed_pixel="Verpixeln", ed_crop="Zuschneiden",
        ed_hint_crop="Rahmen um den Bereich aufziehen, der übrig bleiben soll.",
        ed_loupe="Lupe", ed_hint_loupe="Auf die Stelle klicken, die vergrößert werden soll.",
        lp_show="Lupe", lp_auto="Automatisch", lp_on="An", lp_off="Aus", lp_zoom="Vergrößerung",
        lp_size="Größe", lp_corner="Position",
        s_loupe_hdr="Lupe", s_loupe_mode="Automatisch einblenden",
        s_loupe_mode_sub="Pro Schritt im Bild-Editor änderbar.",
        lm_premium="Nur bei Premium", lm_all="In allen Stilen", lm_off="Nie (nur manuell)",
        s_loupe_zoom="Standard-Vergrößerung", s_loupe_size="Standard-Größe",
        ed_hint="Rechteck mit der Maus aufziehen, um einen Bereich unkenntlich zu machen.",
        ed_undo="↶  Rückgängig", ed_done="Fertig", q_ed_close="Änderungen am Bild übernehmen?",
        b_apply_changes="Übernehmen", b_discard_changes="Verwerfen",
        s_title="Einstellungen", tab_general="Allgemein", tab_rec="Aufnahme", tab_docs="Dokumente",
        s_lang_hdr="Sprache", s_ui_lang="Oberfläche",
        s_hk_hdr="Tastenkürzel", s_hk_stop="Aufnahme beenden", s_hk_pause="Pause / Fortsetzen",
        s_hk_note="Notiz hinzufügen", s_change="Ändern",
        s_rec_hdr="Aufnahme", s_on_start="Beim Start",
        s_minimize="In Taskleiste minimieren", s_hide="Komplett ausblenden",
        s_capture="Bildausschnitt", s_capture_sub="Was auf jedem Screenshot zu sehen ist.",
        cap_window="Aktives Fenster", cap_screen="Ganzer Bildschirm", cap_click="Bereich um den Klick",
        s_monitors="Alle Monitore aufnehmen", s_monitors_sub="Nur bei „Ganzer Bildschirm“.",
        s_text="Getippten Text im Klartext dokumentieren",
        s_text_sub="Passwortfelder werden immer ausgeblendet.",
        s_scroll="Scrollen aufzeichnen", s_scroll_sub="Mausrad-Bewegungen als eigene Schritte.",
        s_overlay="Aufnahme-Anzeige oben mittig",
        s_overlay_sub="Timer und – mit der Maus darüber – alle Tastenkürzel. Erscheint nie auf den Screenshots.",
        s_sounds="Signaltöne bei Start, Pause und Ende",
        s_look_hdr="Darstellung", s_appearance="Erscheinungsbild",
        ap_light="Hell", ap_dark="Dunkel", ap_system="System",
        s_brand_hdr="Branding (Modern & Premium)", s_color="Firmenfarbe",
        s_color_sub="Kopfbereich, Nummern und Akzente im Dokument.",
        s_logo="Firmenlogo", s_logo_sub="PNG oder JPG – erscheint oben im Dokument.",
        tab_store='Ablage',
        s_store_hdr='Speicherort',
        s_export_dir='Standard-Exportordner',
        s_export_dir_sub='Dokumente werden ohne Nachfrage dorthin gespeichert.',
        s_ask_each='Jedes Mal fragen',
        s_central_hdr='Zentrale Einstellungen',
        s_central='Zentrale Datei',
        s_central_sub='JSON z. B. auf einem Netzlaufwerk – gibt Farbe, Logo, Stil, Formate und Ordner für alle vor. Alternativ: „stepwise-central.json“ neben die Stepwise.exe legen.',
        s_not_set='Keine',
        s_central_make='Aktuelle Einstellungen als zentrale Datei',
        s_central_make_sub='Erzeugt die Datei für das Netzlaufwerk (Logo eingebettet).',
        b_save_as='Speichern unter …',
        s_central_active='Zentral vorgegeben: {n} Einstellungen aus {p}. Änderungen daran werden beim nächsten Start überschrieben.',
        s_central_saved='Zentrale Datei gespeichert:\n{p}',
        export_dir_err='Der Exportordner ist nicht erreichbar:\n{p}\n\nBitte Speicherort wählen.',
        ov_pause='Pause',
        ov_resume='Weiter',
        ov_note='Notiz',
        ov_stop='Beenden',
        ov_paused='Pausiert',
        ov_steps='· {n} Schritte',
        s_merge_menus='Menüpfade zusammenfassen',
        s_merge_menus_sub='„Datei › Speichern unter“ wird ein Schritt statt mehrerer Klicks – auch bei Rechtsklick-Menüs.',
        s_auto_sens='Sensible Daten verpixeln',
        s_auto_sens_sub='E-Mail-Adressen, Telefonnummern, IBANs und Kartennummern per Texterkennung von Windows – im Bild-Editor wieder entfernbar.',
        s_auto_zoom='Auto-Zoom',
        s_auto_zoom_sub='Bei großen Fenstern automatisch auf den Bereich um den Klick zuschneiden – mit „Ganzes Bild“ jederzeit aufhebbar.',
        s_auto_title='Titel vorschlagen',
        s_auto_title_sub='Nach der Aufnahme einen Titel aus Programm und Seite vorschlagen, solange noch keiner eingetragen ist.',
        s_text_hdr='Beschreibung & Klick',
        s_tone='Beschreibungsstil',
        s_tone_sub='Wie die Schritte formuliert werden.',
        tone_formal='Anleitung (Sie)',
        tone_informal='Anleitung (du)',
        tone_protocol='Protokoll',
        s_click='Mausklick-Darstellung',
        s_click_sub='Gilt für alle Schritte; pro Schritt im Bild-Editor änderbar.',
        ck_default='Klick: wie eingestellt',
        ck_ring='Ring mit Lichthof',
        ck_spotlight='Spotlight',
        ck_cursor='Mauszeiger',
        ck_number='Nummer',
        ck_frame='Nur Rahmen',
        ck_classic='Klassisch',
        ck_none='Ohne Markierung',
        pn_unzoom='Ganzes Bild',
        pn_del_layer='Markierung löschen',
        pn_sel='Markierung ausgewählt – ziehen zum Verschieben, Entf zum Löschen.',
        pn_sel_auto='Automatisch unkenntlich gemacht – mit Entf oder „Markierung löschen“ wieder entfernen.',
        pn_legend_ph='Text zur Nummer – erscheint unter dem Bild …',
        pn_rec_after='⏺  Danach aufnehmen',
        pn_rec_replace='↻  Neu aufnehmen',
        st_sensitive='Suche sensible Daten …',
        st_sensitive_done='{n} sensible Stellen verpixelt – im Bild-Editor wieder entfernbar.',
        b_choose="Auswählen", b_remove="Entfernen", b_reset="Standard", no_logo="Kein Logo",
        b_apply="Übernehmen",
        hk_title="Tastenkürzel festlegen", hk_prompt="Drücke jetzt die gewünschte Tastenkombination",
        hk_esc="Esc = Abbrechen",
        hk_invalid="Diese Kombination ist nicht geeignet.\nBitte Strg, Alt oder Win mit einer Taste kombinieren – "
                   "oder eine F-Taste verwenden.",
        hk_same="Diese Tastenkombination ist bereits vergeben.",
        missing="Fehlende Komponente: {mod}\nBitte mit „pip install -r requirements.txt“ installieren.",
        not_windows="Die Aufzeichnung funktioniert nur unter Windows.",
        error="Fehler", logo_error="Das Bild konnte nicht geladen werden:\n{err}",
    ),
    "en": dict(
        app_sub="Record. Document. Done.",
        start="●   Start recording", stop="■   Stop recording",
        pause="Pause", resume="Resume", settings="⚙  Settings",
        open="Open project", save_project="Save project",
        title_ph="Title of the guide",
        steps_hdr="Recorded steps",
        list_hint="Click: edit  ·  Drag: reorder  ·  ↑↓  ·  Del",
        pn_text_hint="Click the text and just start typing – changes apply instantly.",
        pn_auto_text="↺  Use automatic text",
        pn_hint_none="Choose a tool above – or click a mark in the image to move or delete it.",
        pn_hint_crop="Drag a frame – everything outside is cut away.",
        pn_hint_black="Drag a rectangle to black out an area.",
        pn_hint_pixel="Drag a rectangle to pixelate an area.",
        pn_hint_loupe="Click the spot you want to magnify.",
        undo="↶  Undo", clear_all="Discard all",
        empty="No steps yet.\n\nStart a recording – the window moves to the background automatically "
              "and comes back with the hotkey.",
        step="Step {n}",
        output="Format", langs="Languages", style="Style", style_simple="Simple", style_modern="Modern", style_premium="Premium",
        export="Export", preview="Preview", preview_busy="Creating preview …",
        st_ready="Ready", st_rec="Recording · {n} steps", st_paused="Paused · {n} steps",
        st_done="{n} steps",
        hint_stop="Stop", hint_pause="Pause", hint_note="Note",
        rec_title="● REC – Stepwise", paused_title="⏸ Paused – Stepwise",
        q_existing="There are unsaved steps.\nStart over or append to the existing recording?",
        b_new="Start over", b_append="Append", b_cancel="Cancel",
        q_discard="Discard all recorded steps?",
        no_steps="No steps have been recorded yet.",
        no_format="Please select at least one output format.",
        no_lang="Please select at least one language.",
        saved="Exported:", b_open="Open folder", b_close="Close",
        save_error="Error while saving ({fmt}):\n{err}",
        project_type="Stepwise project", project_saved="Project saved:",
        project_error="The project could not be opened:\n{err}",
        q_open_unsaved="The current steps are not saved.\nOpen another project anyway?",
        b_open_anyway="Open",
        q_recover="An unsaved recording was found\n({n} steps from {date}).\n\nRestore it?",
        b_restore="Restore", b_drop="Discard",
        edit_title="Edit description", edit_prompt="Description for step {n} ({lang}):", b_ok="OK",
        q_quit="There are unsaved steps. Quit anyway?", b_quit="Quit",
        note_title="Add note", note_prompt="Note that appears as a separate step in the guide:",
        tr_title='Filtered clicks',
        tr_info='These clicks had no recognizable target (e.g. only activated a window) or were repeats. You can restore them one by one or all at once.',
        tr_restore='Restore',
        tr_restore_all='Restore all',
        tr_empty='Empty bin',
        s_hk_shot='Screenshot as a step',
        hint_shot='Shot',
        tab_auto='Automation',
        s_auto_hdr='Smart recording',
        s_merge_keys='Attach Enter/Tab to the input',
        s_merge_keys_sub='“… typed and confirmed with [Enter]” instead of two steps.',
        s_merge_clicks='Merge click into field with the input',
        s_merge_clicks_sub='The click that activates a field is not a separate step.',
        s_auto_clean='Filter idle clicks',
        s_auto_clean_sub='Clicks without a recognizable target and repeats go to the bin.',
        s_auto_pw='Black out password fields in images',
        s_auto_pw_sub='The field is made unreadable in the screenshot automatically.',
        s_keys_noimg='Key steps without image',
        s_keys_noimg_sub='Keys are shown as key symbols; can be switched per step.',
        card_doc='Document & introduction',
        card_outro='Conclusion',
        card_empty='empty',
        card_filled='{n} entries',
        add_section='+ Section',
        new_section='New section',
        pn_section='Section – heading in the document',
        pn_show_img='Image in document',
        pn_img_hidden='Image does not appear in the document',
        pn_doc_hint='Shown at the top of the document – empty fields are left out.',
        pn_outro_hint='Shown at the end of the document – e.g. result or contact person.',
        pn_intro='Introduction (goal, prerequisites)',
        ed_arrow='Arrow',
        ed_text='Text',
        ed_marker='Number',
        pn_text_prompt='Label text:',
        pn_hint_arrow='Drag with the mouse: arrow from start to end point.',
        pn_hint_text='Click into the image and enter the label text.',
        pn_hint_marker='Click into the image – places running numbers ①②③.',
        b_add="Add", note_keys="Ctrl+Enter = add   ·   Esc = cancel",
        ed_title="Edit image", ed_black="Black out", ed_pixel="Pixelate", ed_crop="Crop",
        ed_hint_crop="Drag a frame around the area you want to keep.",
        ed_loupe="Magnifier", ed_hint_loupe="Click the spot you want to magnify.",
        lp_show="Magnifier", lp_auto="Automatic", lp_on="On", lp_off="Off", lp_zoom="Zoom",
        lp_size="Size", lp_corner="Position",
        s_loupe_hdr="Magnifier", s_loupe_mode="Show automatically",
        s_loupe_mode_sub="Can be changed per step in the image editor.",
        lm_premium="Premium only", lm_all="In all styles", lm_off="Never (manual only)",
        s_loupe_zoom="Default zoom", s_loupe_size="Default size",
        ed_hint="Drag a rectangle with the mouse to make an area unreadable.",
        ed_undo="↶  Undo", ed_done="Done", q_ed_close="Apply the changes to the image?",
        b_apply_changes="Apply", b_discard_changes="Discard",
        s_title="Settings", tab_general="General", tab_rec="Recording", tab_docs="Documents",
        s_lang_hdr="Language", s_ui_lang="Interface",
        s_hk_hdr="Hotkeys", s_hk_stop="Stop recording", s_hk_pause="Pause / resume",
        s_hk_note="Add note", s_change="Change",
        s_rec_hdr="Recording", s_on_start="On start",
        s_minimize="Minimize to taskbar", s_hide="Hide completely",
        s_capture="Screenshot area", s_capture_sub="What each screenshot shows.",
        cap_window="Active window", cap_screen="Full screen", cap_click="Area around the click",
        s_monitors="Capture all monitors", s_monitors_sub="Only with “Full screen”.",
        s_text="Record typed text in plain text",
        s_text_sub="Password fields are always hidden.",
        s_scroll="Record scrolling", s_scroll_sub="Mouse wheel movements as separate steps.",
        s_overlay="Recording indicator (top centre)",
        s_overlay_sub="Timer and – on mouse-over – all shortcuts. Never appears in screenshots.",
        s_sounds="Sound signals on start, pause and stop",
        s_look_hdr="Appearance", s_appearance="Theme",
        ap_light="Light", ap_dark="Dark", ap_system="System",
        s_brand_hdr="Branding (Modern & Premium)", s_color="Company color",
        s_color_sub="Header, numbers and accents in the document.",
        s_logo="Company logo", s_logo_sub="PNG or JPG – shown at the top of the document.",
        tab_store='Storage',
        s_store_hdr='Location',
        s_export_dir='Default export folder',
        s_export_dir_sub='Documents are saved there without asking.',
        s_ask_each='Ask every time',
        s_central_hdr='Central settings',
        s_central='Central file',
        s_central_sub='JSON e.g. on a network drive – sets colour, logo, style, formats and folder for everyone. Alternatively place “stepwise-central.json” next to Stepwise.exe.',
        s_not_set='None',
        s_central_make='Save current settings as central file',
        s_central_make_sub='Creates the file for the network drive (logo embedded).',
        b_save_as='Save as …',
        s_central_active='Centrally managed: {n} settings from {p}. Changes to them are overwritten on next start.',
        s_central_saved='Central file saved:\n{p}',
        export_dir_err='The export folder is not reachable:\n{p}\n\nPlease choose a location.',
        ov_pause='Pause',
        ov_resume='Resume',
        ov_note='Note',
        ov_stop='Stop',
        ov_paused='Paused',
        ov_steps='· {n} steps',
        s_merge_menus='Combine menu paths',
        s_merge_menus_sub='“File › Save as” becomes one step instead of several clicks – context menus too.',
        s_auto_sens='Pixelate sensitive data',
        s_auto_sens_sub='Email addresses, phone numbers, IBANs and card numbers via Windows text recognition – removable in the image editor.',
        s_auto_zoom='Auto zoom',
        s_auto_zoom_sub='Crop large windows to the area around the click – undo any time with “Whole image”.',
        s_auto_title='Suggest a title',
        s_auto_title_sub='After recording, suggest a title from program and page if none is set yet.',
        s_text_hdr='Description & click',
        s_tone='Description style',
        s_tone_sub='How the steps are worded.',
        tone_formal='Instructions (formal)',
        tone_informal='Instructions (informal)',
        tone_protocol='Log',
        s_click='Click marker',
        s_click_sub='Applies to all steps; can be changed per step in the image editor.',
        ck_default='Click: as set',
        ck_ring='Ring with glow',
        ck_spotlight='Spotlight',
        ck_cursor='Mouse pointer',
        ck_number='Number',
        ck_frame='Frame only',
        ck_classic='Classic',
        ck_none='No marker',
        pn_unzoom='Whole image',
        pn_del_layer='Delete mark',
        pn_sel='Mark selected – drag to move, Del to delete.',
        pn_sel_auto='Hidden automatically – remove it with Del or “Delete mark”.',
        pn_legend_ph='Text for this number – shown below the image …',
        pn_rec_after='⏺  Record after this',
        pn_rec_replace='↻  Re-record',
        st_sensitive='Looking for sensitive data …',
        st_sensitive_done='{n} sensitive spots pixelated – removable in the image editor.',
        b_choose="Choose", b_remove="Remove", b_reset="Default", no_logo="No logo",
        b_apply="Apply",
        hk_title="Set hotkey", hk_prompt="Press the key combination you want to use",
        hk_esc="Esc = cancel",
        hk_invalid="This combination is not suitable.\nPlease combine Ctrl, Alt or Win with a key – "
                   "or use a function key.",
        hk_same="This key combination is already in use.",
        missing="Missing component: {mod}\nPlease install it with “pip install -r requirements.txt”.",
        not_windows="Recording only works on Windows.",
        error="Error", logo_error="The image could not be loaded:\n{err}",
    ),
    "ro": dict(
        app_sub="Înregistrează. Documentează. Gata.",
        start="●   Pornește înregistrarea", stop="■   Oprește înregistrarea",
        pause="Pauză", resume="Continuă", settings="⚙  Setări",
        open="Deschide proiect", save_project="Salvează proiectul",
        title_ph="Titlul ghidului",
        steps_hdr="Pași înregistrați",
        list_hint="Clic: editare  ·  Trage: reordonare  ·  ↑↓  ·  Del",
        pn_text_hint="Clic pe text și scrie direct – se aplică imediat.",
        pn_auto_text="↺  Folosește textul automat",
        pn_hint_none="Alege un instrument – sau fă clic pe un marcaj din imagine pentru a-l muta sau șterge.",
        pn_hint_crop="Trage un cadru – tot ce e în afară se taie.",
        pn_hint_black="Trage un dreptunghi pentru a înnegri o zonă.",
        pn_hint_pixel="Trage un dreptunghi pentru a pixela o zonă.",
        pn_hint_loupe="Clic pe zona care trebuie mărită.",
        undo="↶  Anulează", clear_all="Renunță la toți",
        empty="Niciun pas încă.\n\nPornește o înregistrare – fereastra trece automat în fundal "
              "și revine cu combinația de taste.",
        step="Pasul {n}",
        output="Format", langs="Limbi", style="Stil", style_simple="Simplu", style_modern="Modern", style_premium="Premium",
        export="Exportă", preview="Previzualizare", preview_busy="Se creează previzualizarea …",
        st_ready="Pregătit", st_rec="Înregistrare în curs · {n} pași", st_paused="În pauză · {n} pași",
        st_done="{n} pași",
        hint_stop="Oprire", hint_pause="Pauză", hint_note="Notă",
        rec_title="● REC – Stepwise", paused_title="⏸ Pauză – Stepwise",
        q_existing="Există pași nesalvați.\nVrei să începi din nou sau să adaugi la înregistrarea existentă?",
        b_new="Începe din nou", b_append="Adaugă", b_cancel="Anulează",
        q_discard="Renunți la toți pașii înregistrați?",
        no_steps="Nu a fost înregistrat încă niciun pas.",
        no_format="Selectează cel puțin un format de ieșire.",
        no_lang="Selectează cel puțin o limbă.",
        saved="Exportat:", b_open="Deschide folderul", b_close="Închide",
        save_error="Eroare la salvare ({fmt}):\n{err}",
        project_type="Proiect Stepwise", project_saved="Proiect salvat:",
        project_error="Proiectul nu a putut fi deschis:\n{err}",
        q_open_unsaved="Pașii actuali nu sunt salvați.\nDeschizi totuși alt proiect?",
        b_open_anyway="Deschide",
        q_recover="A fost găsită o înregistrare nesalvată\n({n} pași din {date}).\n\nO restaurezi?",
        b_restore="Restaurează", b_drop="Renunță",
        edit_title="Editează descrierea", edit_prompt="Descrierea pentru pasul {n} ({lang}):", b_ok="OK",
        q_quit="Există pași nesalvați. Închizi oricum?", b_quit="Închide",
        note_title="Adaugă o notă", note_prompt="Notă care apare ca pas separat în ghid:",
        tr_title='Clicuri eliminate',
        tr_info='Aceste clicuri nu aveau o țintă recunoscută (de ex. doar au activat o fereastră) sau erau repetări. Le poți restaura pe rând sau pe toate.',
        tr_restore='Restaurează',
        tr_restore_all='Restaurează tot',
        tr_empty='Golește coșul',
        s_hk_shot='Captură de ecran ca pas',
        hint_shot='Captură',
        tab_auto='Automatizare',
        s_auto_hdr='Înregistrare inteligentă',
        s_merge_keys='Atașează Enter/Tab la text',
        s_merge_keys_sub='„… introdus și confirmat cu [Enter]” în loc de doi pași.',
        s_merge_clicks='Combină clicul în câmp cu textul',
        s_merge_clicks_sub='Clicul de activare a câmpului nu devine pas separat.',
        s_auto_clean='Elimină clicurile inutile',
        s_auto_clean_sub='Clicurile fără țintă și repetările ajung în coș.',
        s_auto_pw='Înnegrește câmpurile de parolă',
        s_auto_pw_sub='Câmpul devine ilizibil automat în captură.',
        s_keys_noimg='Pași de taste fără imagine',
        s_keys_noimg_sub='Tastele apar ca simboluri; comutabil pentru fiecare pas.',
        card_doc='Document și introducere',
        card_outro='Încheiere',
        card_empty='gol',
        card_filled='{n} date',
        add_section='+ Secțiune',
        new_section='Secțiune nouă',
        pn_section='Secțiune – titlu intermediar în document',
        pn_show_img='Imagine în document',
        pn_img_hidden='Imaginea nu apare în document',
        pn_doc_hint='Apare în partea de sus a documentului – câmpurile goale sunt omise.',
        pn_outro_hint='Apare la sfârșitul documentului – de ex. rezultat sau persoană de contact.',
        pn_intro='Introducere (scop, cerințe)',
        ed_arrow='Săgeată',
        ed_text='Text',
        ed_marker='Număr',
        pn_text_prompt='Textul etichetei:',
        pn_hint_arrow='Trage cu mouse-ul: săgeată de la start la destinație.',
        pn_hint_text='Clic în imagine și introdu textul etichetei.',
        pn_hint_marker='Clic în imagine – plasează numere consecutive ①②③.',
        b_add="Adaugă", note_keys="Ctrl+Enter = adaugă   ·   Esc = anulare",
        ed_title="Editează imaginea", ed_black="Înnegrește", ed_pixel="Pixelează", ed_crop="Decupează",
        ed_hint_crop="Trage un cadru în jurul zonei care trebuie păstrată.",
        ed_loupe="Lupă", ed_hint_loupe="Clic pe zona care trebuie mărită.",
        lp_show="Lupă", lp_auto="Automat", lp_on="Pornit", lp_off="Oprit", lp_zoom="Mărire",
        lp_size="Mărime", lp_corner="Poziție",
        s_loupe_hdr="Lupă", s_loupe_mode="Afișare automată",
        s_loupe_mode_sub="Se poate schimba pentru fiecare pas în editorul de imagine.",
        lm_premium="Doar la Premium", lm_all="În toate stilurile", lm_off="Niciodată (doar manual)",
        s_loupe_zoom="Mărire implicită", s_loupe_size="Mărime implicită",
        ed_hint="Trage un dreptunghi cu mouse-ul pentru a face o zonă ilizibilă.",
        ed_undo="↶  Anulează", ed_done="Gata", q_ed_close="Aplici modificările imaginii?",
        b_apply_changes="Aplică", b_discard_changes="Renunță",
        s_title="Setări", tab_general="General", tab_rec="Înregistrare", tab_docs="Documente",
        s_lang_hdr="Limbă", s_ui_lang="Interfață",
        s_hk_hdr="Combinații de taste", s_hk_stop="Oprește înregistrarea", s_hk_pause="Pauză / continuare",
        s_hk_note="Adaugă o notă", s_change="Schimbă",
        s_rec_hdr="Înregistrare", s_on_start="La pornire",
        s_minimize="Minimizează în bara de activități", s_hide="Ascunde complet",
        s_capture="Zona capturii", s_capture_sub="Ce se vede în fiecare captură de ecran.",
        cap_window="Fereastra activă", cap_screen="Tot ecranul", cap_click="Zona din jurul clicului",
        s_monitors="Capturează toate monitoarele", s_monitors_sub="Doar cu „Tot ecranul”.",
        s_text="Documentează textul tastat în clar",
        s_text_sub="Câmpurile de parolă sunt mereu ascunse.",
        s_scroll="Înregistrează derularea", s_scroll_sub="Mișcările rotiței mouse-ului ca pași separați.",
        s_overlay="Indicator de înregistrare (sus, centru)",
        s_overlay_sub="Cronometru și – cu mouse-ul deasupra – toate combinațiile de taste. Nu apare niciodată în capturi.",
        s_sounds="Semnale sonore la pornire, pauză și oprire",
        s_look_hdr="Aspect", s_appearance="Temă",
        ap_light="Luminos", ap_dark="Întunecat", ap_system="Sistem",
        s_brand_hdr="Branding (Modern & Premium)", s_color="Culoarea firmei",
        s_color_sub="Antet, numere și accente în document.",
        s_logo="Sigla firmei", s_logo_sub="PNG sau JPG – apare în partea de sus a documentului.",
        tab_store='Stocare',
        s_store_hdr='Locație',
        s_export_dir='Folder de export implicit',
        s_export_dir_sub='Documentele se salvează acolo fără întrebare.',
        s_ask_each='Întreabă de fiecare dată',
        s_central_hdr='Setări centrale',
        s_central='Fișier central',
        s_central_sub='JSON de ex. pe o unitate de rețea – stabilește culoarea, sigla, stilul, formatele și folderul pentru toți. Alternativ: puneți „stepwise-central.json” lângă Stepwise.exe.',
        s_not_set='Niciunul',
        s_central_make='Salvează setările curente ca fișier central',
        s_central_make_sub='Creează fișierul pentru unitatea de rețea (cu siglă).',
        b_save_as='Salvează ca …',
        s_central_active='Gestionat central: {n} setări din {p}. Modificările lor se suprascriu la următoarea pornire.',
        s_central_saved='Fișier central salvat:\n{p}',
        export_dir_err='Folderul de export nu este accesibil:\n{p}\n\nAlegeți o locație.',
        ov_pause='Pauză',
        ov_resume='Continuă',
        ov_note='Notă',
        ov_stop='Oprește',
        ov_paused='În pauză',
        ov_steps='· {n} pași',
        s_merge_menus='Combină căile de meniu',
        s_merge_menus_sub='„Fișier › Salvare ca” devine un singur pas în loc de mai multe clicuri – și la meniul contextual.',
        s_auto_sens='Pixelează datele sensibile',
        s_auto_sens_sub='Adrese de e-mail, numere de telefon, IBAN-uri și numere de card prin recunoașterea textului din Windows – se pot elimina în editor.',
        s_auto_zoom='Zoom automat',
        s_auto_zoom_sub='La ferestre mari, decupează automat zona din jurul clicului – anulabil oricând cu „Imagine întreagă”.',
        s_auto_title='Propune un titlu',
        s_auto_title_sub='După înregistrare propune un titlu din program și pagină, dacă nu există încă unul.',
        s_text_hdr='Descriere și clic',
        s_tone='Stilul descrierii',
        s_tone_sub='Cum sunt formulați pașii.',
        tone_formal='Instrucțiuni (dvs.)',
        tone_informal='Instrucțiuni (tu)',
        tone_protocol='Protocol',
        s_click='Marcarea clicului',
        s_click_sub='Pentru toți pașii; modificabil pe pas în editorul de imagine.',
        ck_default='Clic: ca în setări',
        ck_ring='Inel cu halou',
        ck_spotlight='Reflector',
        ck_cursor='Cursor',
        ck_number='Număr',
        ck_frame='Doar chenar',
        ck_classic='Clasic',
        ck_none='Fără marcaj',
        pn_unzoom='Imagine întreagă',
        pn_del_layer='Șterge marcajul',
        pn_sel='Marcaj selectat – trage pentru a-l muta, Del pentru a-l șterge.',
        pn_sel_auto='Ascuns automat – elimină cu Del sau „Șterge marcajul”.',
        pn_legend_ph='Text pentru acest număr – apare sub imagine …',
        pn_rec_after='⏺  Înregistrează după',
        pn_rec_replace='↻  Reînregistrează',
        st_sensitive='Caut date sensibile …',
        st_sensitive_done='{n} zone sensibile pixelate – se pot elimina în editor.',
        b_choose="Alege", b_remove="Elimină", b_reset="Implicit", no_logo="Fără siglă",
        b_apply="Aplică",
        hk_title="Setează combinația de taste", hk_prompt="Apasă acum combinația de taste dorită",
        hk_esc="Esc = anulare",
        hk_invalid="Această combinație nu este potrivită.\nCombină Ctrl, Alt sau Win cu o tastă – "
                   "sau folosește o tastă F.",
        hk_same="Această combinație de taste este deja folosită.",
        missing="Componentă lipsă: {mod}\nInstaleaz-o cu „pip install -r requirements.txt”.",
        not_windows="Înregistrarea funcționează doar pe Windows.",
        error="Eroare", logo_error="Imaginea nu a putut fi încărcată:\n{err}",
    ),
}

# ════════════════════════════════════════════════════════════════════════
#  Texte der Dokumente
# ════════════════════════════════════════════════════════════════════════

DOC = {
    "de": dict(
        menu_then=", dann {m} gewählt",
        act_click="Linksklick", act_double="Doppelklick", act_right="Rechtsklick", act_middle="Mittelklick",
        on=" auf ", at_pos=" bei Position ({x}, {y})", pos="Position ({x}, {y})",
        drag="Ziehen von {a} nach {b}", mark="Text markieren",
        type_text="Texteingabe {text}", type_hidden="Texteingabe ({n} Zeichen, ausgeblendet)",
        type_pw="Passworteingabe (ausgeblendet)", into=" in ",
        key="Taste {k} gedrückt", combo="Tastenkombination {k} gedrückt",
        scroll_down="Nach unten gescrollt", scroll_up="Nach oben gescrollt",
        scroll_right="Nach rechts gescrollt", scroll_left="Nach links gescrollt", in_el=" in ",
        in_window=" im Fenster {w}", in_taskbar=" in der Taskleiste", on_desktop=" auf dem Desktop",
        on_page=" auf der Seite {p}", opens=" – öffnet {w}", shot="Aktuelle Ansicht",
        confirm_enter=" und mit {k} bestätigt", confirm_tab=" und mit {k} zum nächsten Feld gewechselt",
        qm_docno='Dokument-Nr.',
        qm_rev='Revision',
        qm_author='Erstellt von',
        qm_checker='Geprüft von',
        qm_released='Freigegeben am',
        intro_hdr='Einleitung',
        outro_hdr='Abschluss',
        section='Abschnitt',
        step="Schritt {n}", note="Hinweis", guide="Schritt-für-Schritt-Anleitung", title_default="Schrittaufzeichnung", overview="Übersicht",
        recorded="Aufgezeichnet", duration="Dauer", count="Schritte", user="Benutzer",
        computer="Computer", os="System", program="Programm",
        created_with="Erstellt mit Stepwise", page="Seite",
        date_fmt="%d.%m.%Y, %H:%M Uhr",
    ),
    "en": dict(
        menu_then=", then chose {m}",
        act_click="Left-click", act_double="Double-click", act_right="Right-click", act_middle="Middle-click",
        on=" on ", at_pos=" at position ({x}, {y})", pos="position ({x}, {y})",
        drag="Drag from {a} to {b}", mark="Select text",
        type_text="Typed {text}", type_hidden="Typed text ({n} characters, hidden)",
        type_pw="Entered password (hidden)", into=" into ",
        key="Pressed {k}", combo="Pressed key combination {k}",
        scroll_down="Scrolled down", scroll_up="Scrolled up",
        scroll_right="Scrolled right", scroll_left="Scrolled left", in_el=" in ",
        in_window=" in window {w}", in_taskbar=" on the taskbar", on_desktop=" on the desktop",
        on_page=" on the page {p}", opens=" – opens {w}", shot="Current view",
        confirm_enter=" and confirmed with {k}", confirm_tab=" and moved to the next field with {k}",
        qm_docno='Document no.',
        qm_rev='Revision',
        qm_author='Created by',
        qm_checker='Checked by',
        qm_released='Released on',
        intro_hdr='Introduction',
        outro_hdr='Conclusion',
        section='Section',
        step="Step {n}", note="Note", guide="Step-by-step guide", title_default="Recorded steps", overview="Overview",
        recorded="Recorded", duration="Duration", count="Steps", user="User",
        computer="Computer", os="System", program="Program",
        created_with="Created with Stepwise", page="Page",
        date_fmt="%Y-%m-%d, %H:%M",
    ),
    "ro": dict(
        menu_then=", apoi s-a ales {m}",
        act_click="Clic stânga", act_double="Dublu clic", act_right="Clic dreapta", act_middle="Clic de mijloc",
        on=" pe ", at_pos=" la poziția ({x}, {y})", pos="poziția ({x}, {y})",
        drag="Tragere de la {a} la {b}", mark="Selectare text",
        type_text="Text introdus {text}", type_hidden="Text introdus ({n} caractere, ascuns)",
        type_pw="Parolă introdusă (ascunsă)", into=" în ",
        key="Tasta {k} apăsată", combo="Combinația de taste {k} apăsată",
        scroll_down="Derulare în jos", scroll_up="Derulare în sus",
        scroll_right="Derulare la dreapta", scroll_left="Derulare la stânga", in_el=" în ",
        in_window=" în fereastra {w}", in_taskbar=" în bara de activități", on_desktop=" pe desktop",
        on_page=" pe pagina {p}", opens=" – deschide {w}", shot="Vizualizare curentă",
        confirm_enter=" și confirmat cu {k}", confirm_tab=" și trecut la câmpul următor cu {k}",
        qm_docno='Nr. document',
        qm_rev='Revizie',
        qm_author='Creat de',
        qm_checker='Verificat de',
        qm_released='Aprobat la',
        intro_hdr='Introducere',
        outro_hdr='Încheiere',
        section='Secțiune',
        step="Pasul {n}", note="Notă", guide="Ghid pas cu pas", title_default="Pași înregistrați", overview="Prezentare generală",
        recorded="Înregistrat", duration="Durată", count="Pași", user="Utilizator",
        computer="Computer", os="Sistem", program="Program",
        created_with="Creat cu Stepwise", page="Pagina",
        date_fmt="%d.%m.%Y, ora %H:%M",
    ),
}

QUOTES = {"de": ("„", "“"), "en": ("“", "”"), "ro": ("„", "”")}

# Steuerelement-Typen aus UI Automation → Bezeichnung (de, en, ro)
CTRL_NAMES = {
    "Button": ("Schaltfläche", "button", "buton"),
    "SplitButton": ("Schaltfläche", "button", "buton"),
    "CheckBox": ("Kontrollkästchen", "checkbox", "casetă de selectare"),
    "ComboBox": ("Auswahlfeld", "combo box", "casetă combo"),
    "Edit": ("Eingabefeld", "text box", "casetă de text"),
    "Document": ("Dokument", "document", "document"),
    "Hyperlink": ("Link", "link", "link"),
    "Image": ("Bild", "image", "imagine"),
    "List": ("Liste", "list", "listă"),
    "ListItem": ("Listeneintrag", "list item", "element de listă"),
    "Menu": ("Menü", "menu", "meniu"),
    "MenuBar": ("Menüleiste", "menu bar", "bară de meniu"),
    "MenuItem": ("Menüeintrag", "menu item", "element de meniu"),
    "RadioButton": ("Optionsfeld", "radio button", "buton radio"),
    "ScrollBar": ("Bildlaufleiste", "scroll bar", "bară de defilare"),
    "Slider": ("Schieberegler", "slider", "glisor"),
    "Spinner": ("Drehfeld", "spin box", "casetă numerică"),
    "Tab": ("Registerkarten", "tab control", "set de file"),
    "TabItem": ("Registerkarte", "tab", "filă"),
    "Table": ("Tabelle", "table", "tabel"),
    "DataGrid": ("Datentabelle", "data grid", "grilă de date"),
    "DataItem": ("Datenelement", "data item", "element de date"),
    "Text": ("Text", "text", "text"),
    "ToolBar": ("Symbolleiste", "toolbar", "bară de instrumente"),
    "ToolTip": ("QuickInfo", "tooltip", "sfat ecran"),
    "Tree": ("Strukturansicht", "tree view", "arbore"),
    "TreeItem": ("Strukturelement", "tree item", "element de arbore"),
    "TitleBar": ("Titelleiste", "title bar", "bară de titlu"),
    "Header": ("Kopfzeile", "header", "antet"),
    "HeaderItem": ("Spaltenkopf", "column header", "antet de coloană"),
    "StatusBar": ("Statusleiste", "status bar", "bară de stare"),
    "ProgressBar": ("Fortschrittsanzeige", "progress bar", "bară de progres"),
    "Calendar": ("Kalender", "calendar", "calendar"),
    "AppBar": ("App-Leiste", "app bar", "bară de aplicație"),
    "Group": ("Gruppe", "group", "grup"),
    "Pane": ("Bereich", "pane", "panou"),
    "Window": ("Fenster", "window", "fereastră"),
    "Custom": ("Element", "element", "element"),
}
GENERIC_TYPES = {"Pane", "Window", "Custom", "Group", "Thumb", "SemanticZoom", "Separator", ""}
SCROLL_CONTAINERS = {"List", "Document", "Tree", "DataGrid", "Table", "Edit", "ComboBox"}

KEY_LABELS = {
    "de": dict(ctrl="Strg", alt="Alt", shift="Umschalt", win="Win", enter="Eingabe", esc="Esc",
               backspace="Rücktaste", delete="Entf", insert="Einfg", space="Leertaste", tab="Tab",
               up="Pfeil oben", down="Pfeil unten", left="Pfeil links", right="Pfeil rechts",
               pageup="Bild auf", pagedown="Bild ab", home="Pos1", end="Ende", capslock="Feststelltaste",
               printscreen="Druck", menu="Kontextmenü", pause="Pause", numlock="Num", scrolllock="Rollen"),
    "en": dict(ctrl="Ctrl", alt="Alt", shift="Shift", win="Win", enter="Enter", esc="Esc",
               backspace="Backspace", delete="Delete", insert="Insert", space="Space", tab="Tab",
               up="Up", down="Down", left="Left", right="Right",
               pageup="Page Up", pagedown="Page Down", home="Home", end="End", capslock="Caps Lock",
               printscreen="Print Screen", menu="Menu", pause="Pause", numlock="Num Lock",
               scrolllock="Scroll Lock"),
    "ro": dict(ctrl="Ctrl", alt="Alt", shift="Shift", win="Win", enter="Enter", esc="Esc",
               backspace="Backspace", delete="Delete", insert="Insert", space="Spațiu", tab="Tab",
               up="Săgeată sus", down="Săgeată jos", left="Săgeată stânga", right="Săgeată dreapta",
               pageup="Page Up", pagedown="Page Down", home="Home", end="End", capslock="Caps Lock",
               printscreen="Print Screen", menu="Meniu", pause="Pause", numlock="Num Lock",
               scrolllock="Scroll Lock"),
}

VK_NAMES = {
    0x08: "backspace", 0x09: "tab", 0x0D: "enter", 0x13: "pause", 0x14: "capslock", 0x1B: "esc",
    0x20: "space", 0x21: "pageup", 0x22: "pagedown", 0x23: "end", 0x24: "home", 0x25: "left",
    0x26: "up", 0x27: "right", 0x28: "down", 0x2C: "printscreen", 0x2D: "insert", 0x2E: "delete",
    0x5D: "menu", 0x90: "numlock", 0x91: "scrolllock",
    0x10: "shift", 0xA0: "shift", 0xA1: "shift", 0x11: "ctrl", 0xA2: "ctrl", 0xA3: "ctrl",
    0x12: "alt", 0xA4: "alt", 0xA5: "alt", 0x5B: "win", 0x5C: "win",
}
# Einzeltasten, die (ohne Strg/Alt/Win) als eigener Schritt dokumentiert werden
SINGLE_KEYS = {"enter", "tab", "esc", "delete", "backspace", "insert", "up", "down", "left", "right",
               "pageup", "pagedown", "home", "end", "menu", "printscreen"} | {f"f{i}" for i in range(1, 25)}


NUMPAD_CHARS = {0x60 + i: str(i) for i in range(10)}
NUMPAD_CHARS.update({0x6A: "*", 0x6B: "+", 0x6D: "-", 0x6F: "/"})
_DECIMAL = None


def decimal_separator():
    """Dezimaltrennzeichen der Ländereinstellung (für die Komma-Taste am Ziffernblock)."""
    global _DECIMAL
    if _DECIMAL is None:
        _DECIMAL = "."
        if IS_WIN:
            try:
                buf = ctypes.create_unicode_buffer(8)
                if ctypes.windll.kernel32.GetLocaleInfoW(0x0400, 0x0E, buf, 8):
                    _DECIMAL = buf.value or "."
            except Exception:
                pass
    return _DECIMAL


def fallback_char(vk, mods):
    """Zeichen für Tasten, die das Tastatur-Modul ohne Zeichen meldet (v. a. Ziffernblock)."""
    if vk in NUMPAD_CHARS:
        return NUMPAD_CHARS[vk]
    if vk == 0x6E:
        return decimal_separator()
    if not mods and 0x30 <= vk <= 0x39:
        return chr(vk)
    return None


def browser_page_title(title):
    """„Prüfplanung Übersicht - Brave“ → „Prüfplanung Übersicht“."""
    t = re.sub(r"\s+[-–—]\s+(Google Chrome|Brave|Microsoft\u200b?\s?Edge|Mozilla Firefox|Opera|Vivaldi|Chromium|"
               r"Internet Explorer|Arc)$", "", title.strip())
    t = re.sub(r"\s+[-–—]\s+(Profil|Profile|Person|Persoana)\s*\d*$", "", t)
    t = re.sub(r"\s+(und|and|și)\s+\d+\s+\S+\s+\S+$", "", t)          # „… und 2 weitere Seiten“
    return clean_text(t, 80)


def url_host(value):
    """Adresszeile → Hostname (z. B. „localhost:8000“ oder „intranet.example.com“)."""
    if not value or " " in value.strip():
        return None
    v = re.sub(r"^[a-z]+://", "", value.strip(), flags=re.I)
    host = v.split("/")[0].split("?")[0].split("#")[0]
    host = re.sub(r"^www\.", "", host)
    return host if "." in host or ":" in host or host == "localhost" else None


def vk_to_token(vk):
    if vk is None:
        return None
    if vk in VK_NAMES:
        return VK_NAMES[vk]
    if 0x30 <= vk <= 0x39 or 0x41 <= vk <= 0x5A:
        return chr(vk).lower()
    if 0x70 <= vk <= 0x87:
        return f"f{vk - 0x6F}"
    if 0x60 <= vk <= 0x69:
        return f"num{vk - 0x60}"
    return f"vk{vk}"


def order_tokens(tokens):
    mods = [m for m in MODIFIERS if m in tokens]
    rest = sorted(t for t in tokens if t not in MODIFIERS)
    return mods + rest


def display_key(tok, lang):
    labels = KEY_LABELS[lang]
    if tok in labels:
        return labels[tok]
    if re.fullmatch(r"f\d{1,2}", tok):
        return tok.upper()
    if tok.startswith("num") and tok[3:].isdigit():
        return "Num " + tok[3:]
    if tok.startswith("vk") and tok[2:].isdigit():
        if IS_WIN:
            try:
                ch = ctypes.windll.user32.MapVirtualKeyW(int(tok[2:]), 2) & 0xFFFF
                if ch:
                    return chr(ch).upper()
            except Exception:
                pass
        return "VK " + tok[2:]
    return tok.upper()


def display_hotkey(hk, lang):
    return " + ".join(display_key(t, lang) for t in order_tokens(hk.split("+")))


def hotkey_parts(hk, lang):
    return [display_key(t, lang) for t in order_tokens(hk.split("+"))]


# ════════════════════════════════════════════════════════════════════════
#  Einstellungen & Hilfsfunktionen
# ════════════════════════════════════════════════════════════════════════

def settings_dir():
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    d = os.path.join(base, APP_NAME)
    os.makedirs(d, exist_ok=True)
    return d


def log(msg):
    try:
        path = os.path.join(settings_dir(), "log.txt")
        if os.path.exists(path) and os.path.getsize(path) > 1_000_000:
            os.remove(path)
        with open(path, "a", encoding="utf-8") as f:
            f.write(f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}  {msg}\n")
    except Exception:
        pass


def detect_lang():
    try:
        if IS_WIN:
            lid = ctypes.windll.kernel32.GetUserDefaultUILanguage() & 0x3FF
            return {0x07: "de", 0x18: "ro"}.get(lid, "en")
        import locale
        code = (locale.getlocale()[0] or "").lower()
        return "de" if code.startswith("de") else "ro" if code.startswith("ro") else "en"
    except Exception:
        return "en"


def documents_dir():
    d = os.path.join(os.path.expanduser("~"), "Documents")
    return d if os.path.isdir(d) else os.path.expanduser("~")


def default_settings():
    lang = detect_lang()
    return {
        "ui_lang": lang, "export_langs": [lang],
        "formats": {"docx": True, "pdf": True, "html": False, "pptx": False, "gif": False, "md": False},
        "doc_style": "modern",
        "hotkey_stop": "ctrl+shift+f12", "hotkey_pause": "ctrl+shift+f11", "hotkey_note": "ctrl+shift+f10",
        "hotkey_shot": "ctrl+shift+f9",
        "merge_keys": True, "merge_clicks": True, "auto_clean": True, "auto_redact_pw": True,
        "keys_no_image": True, "merge_menus": True, "auto_sensitive": True, "auto_zoom": True, "auto_title": True,
        "click_style": "ring", "mark_color": "", "mark_plain": False, "desc_tone": "formal",
        "hide_mode": "minimize", "record_text": True, "all_monitors": False, "sounds": True,
        "capture_mode": "window", "record_scroll": True, "show_overlay": True,
        "loupe_mode": "premium", "loupe_zoom": 2.3, "loupe_size": 0.38,
        "brand_color": DEFAULT_BRAND, "logo": "",
        "appearance": "system", "last_dir": documents_dir(),
        "export_dir": "", "central_file": "",
    }


def settings_path():
    return os.path.join(settings_dir(), "settings.json")


def load_settings():
    s = default_settings()
    try:
        with open(settings_path(), encoding="utf-8") as f:
            data = json.load(f)
        for k, v in data.items():
            if k == "formats" and isinstance(v, dict):
                s["formats"].update({f: bool(v.get(f)) for f in FORMATS if f in v})
            elif k in s:
                s[k] = v
        if "export_langs" not in data and data.get("doc_lang") in LANGS:   # ältere Version
            s["export_langs"] = [data["doc_lang"]]
    except Exception:
        pass
    apply_central(s)
    if s["ui_lang"] not in LANGS:
        s["ui_lang"] = "en"
    s["export_langs"] = [l for l in LANGS if l in (s.get("export_langs") or [])] or [s["ui_lang"]]
    if s["doc_style"] not in ("simple", "modern", "premium"):
        s["doc_style"] = "modern"
    if s.get("desc_tone") not in ("formal", "informal", "protocol"):
        s["desc_tone"] = "formal"
    if s.get("click_style") not in ("ring", "spotlight", "cursor", "number", "frame", "classic", "none"):
        s["click_style"] = "ring"
    s["mark_color"], s["mark_plain"] = valid_color(s.get("mark_color")), bool(s.get("mark_plain"))
    if s["capture_mode"] not in CAPTURE_MODES:
        s["capture_mode"] = "window"
    if s["loupe_mode"] not in ("premium", "all", "off"):
        s["loupe_mode"] = "premium"
    try:
        s["loupe_zoom"] = min(5.0, max(1.5, float(s["loupe_zoom"])))
        s["loupe_size"] = min(0.6, max(0.2, float(s["loupe_size"])))
    except Exception:
        s["loupe_zoom"], s["loupe_size"] = 2.3, 0.38
    try:
        hex_to_rgb(s["brand_color"])
    except Exception:
        s["brand_color"] = DEFAULT_BRAND
    if s.get("logo") and not os.path.exists(str(s.get("logo"))):
        s["logo"] = ""
    return s


def save_settings(s):
    try:
        tmp = settings_path() + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({k: v for k, v in s.items() if not k.startswith("_")}, f, indent=2, ensure_ascii=False)
        os.replace(tmp, settings_path())
    except Exception as e:
        log(f"Einstellungen nicht gespeichert: {e}")


# ── Zentrale Einstellungen (z. B. auf einem Netzlaufwerk) ──
#  Eine JSON-Datei legt Firmenfarbe, Logo, Stil, Formate, Exportordner usw. für alle Nutzer fest.
#  Gesucht wird (in dieser Reihenfolge): Umgebungsvariable STEPWISE_CENTRAL, die in den Einstellungen
#  gewählte Datei, „stepwise-central.json“ neben der Stepwise.exe.

CENTRAL_NAME = "stepwise-central.json"
CENTRAL_KEYS = ("brand_color", "doc_style", "formats", "export_langs", "export_dir", "loupe_mode", "loupe_zoom",
                "loupe_size", "capture_mode", "record_text", "record_scroll", "click_style", "mark_color", "mark_plain",
                "desc_tone") + AUTO_KEYS
CENTRAL_NEVER = ("last_dir", "central_file", "logo")


def app_dir():
    """Ordner der Stepwise.exe (bzw. des Skripts)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def central_candidates(s):
    return [p for p in (os.environ.get("STEPWISE_CENTRAL"), s.get("central_file"),
                        os.path.join(app_dir(), CENTRAL_NAME)) if p]


def apply_central(s):
    """Zentrale Vorgaben über die eigenen Einstellungen legen. Merkt sich in s["_central"], was vorgegeben ist."""
    s.pop("_central", None)
    for path in central_candidates(s):
        try:
            if not os.path.isfile(path):
                continue
            with open(path, encoding="utf-8") as f:
                data = json.load(f)
            values = data.get("settings", data)
            keys = []
            for k, v in values.items():
                if k == "formats" and isinstance(v, dict):
                    s["formats"] = {f: bool(v.get(f)) for f in FORMATS}
                    keys.append(k)
                elif k in s and k not in CENTRAL_NEVER:
                    s[k] = v
                    keys.append(k)
            if data.get("logo_png"):
                raw = base64.b64decode(data["logo_png"])
                lp = os.path.join(settings_dir(), f"logo_central_{hashlib.sha1(raw).hexdigest()[:12]}.png")
                if not os.path.exists(lp):
                    with open(lp, "wb") as f:
                        f.write(raw)
                s["logo"] = lp
                keys.append("logo")
            elif "logo" in data and not data["logo"]:
                s["logo"] = ""
                keys.append("logo")
            s["_central"] = {"path": path, "keys": keys}
            return path
        except Exception as e:
            log(f"Zentrale Einstellungen nicht lesbar ({path}): {e}")
    return None


def write_central(path, s):
    """Aktuelle Einstellungen als zentrale Datei speichern (inkl. Logo als Base64)."""
    data = {"stepwise_central": 1, "created": dt.datetime.now().isoformat(timespec="seconds"),
            "settings": {k: s[k] for k in CENTRAL_KEYS if k in s}}
    logo = resolve_logo(s.get("logo"))
    if not logo:
        data["logo"] = ""
    else:
        with open(logo, "rb") as f:
            data["logo_png"] = base64.b64encode(f.read()).decode("ascii")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)


def unique_path(path):
    """„Datei.pdf“ → „Datei (2).pdf“, falls schon vorhanden."""
    stem, ext = os.path.splitext(path)
    n = 2
    while os.path.exists(path):
        path = f"{stem} ({n}){ext}"
        n += 1
    return path


def clean_text(s, limit=90):
    s = re.sub(r"\s+", " ", s or "").strip()
    return s if len(s) <= limit else s[: limit - 1].rstrip() + "…"


def os_name():
    if IS_WIN:
        ver = platform.version()
        try:
            build = int(ver.split(".")[2])
            rel = "11" if build >= 22000 else platform.release()
        except Exception:
            rel = platform.release()
        return f"Windows {rel} ({ver})"
    return platform.platform()


def open_path(path):
    """Datei oder Ordner mit dem Standardprogramm des Systems öffnen."""
    try:
        if IS_WIN:
            os.startfile(path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception:
        log(traceback.format_exc())


def beep(kind, enabled=True):
    if not (IS_WIN and enabled):
        return

    def run():
        try:
            import winsound
            tones = {"start": [(660, 90), (990, 120)], "stop": [(990, 90), (660, 140)],
                     "pause": [(520, 160)], "resume": [(520, 90), (780, 110)],
                     "note": [(880, 70), (880, 70)]}[kind]
            for freq, ms in tones:
                winsound.Beep(freq, ms)
        except Exception:
            pass
    threading.Thread(target=run, daemon=True).start()


# ── Farben / Branding ──

def hex_to_rgb(h):
    h = h.strip().lstrip("#")
    if len(h) != 6:
        raise ValueError(h)
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def rgb_to_hex(c):
    return "#%02X%02X%02X" % tuple(c)


def mix(c, other, t):
    return tuple(round(a + (b - a) * t) for a, b in zip(c, other))


def is_light(c):
    r, g, b = (v / 255 for v in c)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b > 0.62


def resolve_logo(value):
    if value in ("", "default", None):           # Standard: kein Logo
        return None
    return value if value and os.path.exists(value) else None


def set_ui_accent(hex_color):
    """Akzentfarbe der Oberfläche an die Markenfarbe anpassen (zu helle Farben → Standard)."""
    global ACCENT, ACCENT_HOVER
    try:
        c = hex_to_rgb(hex_color or DEFAULT_BRAND)
    except Exception:
        c = hex_to_rgb(DEFAULT_BRAND)
    if is_light(c) or sum(c) > 600:
        c = hex_to_rgb(DEFAULT_BRAND)
    ACCENT, ACCENT_HOVER = rgb_to_hex(c), rgb_to_hex(mix(c, (0, 0, 0), 0.16))


def valid_color(value):
    """"#rrggbb" oder "" (= Standardfarbe)."""
    value = str(value or "").lower()
    return value if re.fullmatch(r"#[0-9a-f]{6}", value) else ""


def brand_of(settings=None):
    settings = settings or {}
    try:
        color = hex_to_rgb(settings.get("brand_color") or DEFAULT_BRAND)
    except Exception:
        color = ACCENT_RGB
    logo = resolve_logo(settings.get("logo"))
    on = (31, 31, 35) if is_light(color) else (255, 255, 255)
    ink = mix(color, (0, 0, 0), 0.45) if is_light(color) else color      # Akzent als Schrift auf Weiß
    return {"color": color, "logo": logo, "on": on, "on_muted": mix(on, color, 0.22), "ink": ink,
            "dark": mix(color, (0, 0, 0), 0.22), "soft": mix(color, (255, 255, 255), 0.88),
            "loupe_mode": settings.get("loupe_mode", "premium"),
            "mark_color": valid_color(settings.get("mark_color")), "mark_plain": bool(settings.get("mark_plain")),
            "click_style": settings.get("click_style", "ring") if settings.get("click_style") in CLICK_STYLES else "ring",
            "loupe_zoom": float(settings.get("loupe_zoom", 2.3)), "loupe_size": float(settings.get("loupe_size", 0.38))}


# ════════════════════════════════════════════════════════════════════════
#  Win32-Helfer (ctypes)
# ════════════════════════════════════════════════════════════════════════

if IS_WIN:
    from ctypes import wintypes
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    user32.WindowFromPoint.argtypes = [wintypes.POINT]
    user32.WindowFromPoint.restype = wintypes.HWND
    user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
    user32.GetAncestor.restype = wintypes.HWND
    user32.GetForegroundWindow.restype = wintypes.HWND
    user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
    user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
    user32.GetAsyncKeyState.argtypes = [ctypes.c_int]
    user32.GetAsyncKeyState.restype = ctypes.c_short
    user32.LoadCursorW.argtypes = [wintypes.HINSTANCE, ctypes.c_void_p]
    user32.LoadCursorW.restype = ctypes.c_void_p

    class CURSORINFO(ctypes.Structure):
        _fields_ = [("cbSize", wintypes.DWORD), ("flags", wintypes.DWORD),
                    ("hCursor", ctypes.c_void_p), ("pt", wintypes.POINT)]

    def text_cursor():
        """Zeigt die Maus gerade den Textzeiger (I-Balken)?"""
        ci = CURSORINFO(cbSize=ctypes.sizeof(CURSORINFO))
        return bool(user32.GetCursorInfo(ctypes.byref(ci))
                    and ci.hCursor == user32.LoadCursorW(None, 32513))    # IDC_IBEAM
    user32.SetWindowDisplayAffinity.argtypes = [wintypes.HWND, wintypes.DWORD]
    user32.SetForegroundWindow.argtypes = [wintypes.HWND]
    user32.GetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int]
    user32.SetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_long]
    kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    kernel32.OpenProcess.restype = wintypes.HANDLE
    kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR,
                                                    ctypes.POINTER(wintypes.DWORD)]
    kernel32.CloseHandle.argtypes = [wintypes.HANDLE]


def current_modifiers():
    if not IS_WIN:
        return set()
    ks = user32.GetAsyncKeyState
    m = set()
    if ks(0x11) & 0x8000:
        m.add("ctrl")
    if ks(0x12) & 0x8000:
        m.add("alt")
    if ks(0x10) & 0x8000:
        m.add("shift")
    if (ks(0x5B) & 0x8000) or (ks(0x5C) & 0x8000):
        m.add("win")
    return m


def _process_name(pid):
    h = kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(1024)
        size = wintypes.DWORD(1024)
        if kernel32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size)):
            return os.path.basename(buf.value)
    finally:
        kernel32.CloseHandle(h)
    return ""


def window_info(hwnd):
    """Titel, Prozess und Art des Hauptfensters zu einem Fenster-Handle."""
    if not (IS_WIN and hwnd):
        return {}
    root = user32.GetAncestor(hwnd, 2) or hwnd  # GA_ROOT
    title = ctypes.create_unicode_buffer(512)
    user32.GetWindowTextW(root, title, 512)
    cls = ctypes.create_unicode_buffer(256)
    user32.GetClassNameW(root, cls, 256)
    pid = wintypes.DWORD(0)
    user32.GetWindowThreadProcessId(root, ctypes.byref(pid))
    kind = "window"
    if cls.value in ("Shell_TrayWnd", "Shell_SecondaryTrayWnd"):
        kind = "taskbar"
    elif cls.value in ("Progman", "WorkerW"):
        kind = "desktop"
    return {"title": clean_text(title.value, 80), "proc": _process_name(pid.value), "kind": kind,
            "own": pid.value == os.getpid(), "hwnd": root, "pid": pid.value}


def window_at(x, y):
    if not IS_WIN:
        return {}
    return window_info(user32.WindowFromPoint(wintypes.POINT(x, y)))


def window_rect(hwnd):
    """Sichtbarer Fensterrahmen (ohne den unsichtbaren Schattenrand von Windows 10/11)."""
    if not (IS_WIN and hwnd):
        return None
    r = wintypes.RECT()
    try:
        if ctypes.windll.dwmapi.DwmGetWindowAttribute(wintypes.HWND(hwnd), 9, ctypes.byref(r),
                                                      ctypes.sizeof(r)) == 0:   # DWMWA_EXTENDED_FRAME_BOUNDS
            return (r.left, r.top, r.right, r.bottom)
    except Exception:
        pass
    if user32.GetWindowRect(hwnd, ctypes.byref(r)):
        return (r.left, r.top, r.right, r.bottom)
    return None


if IS_WIN:
    class MONITORINFO(ctypes.Structure):
        _fields_ = [("cbSize", wintypes.DWORD), ("rcMonitor", wintypes.RECT), ("rcWork", wintypes.RECT),
                    ("dwFlags", wintypes.DWORD)]
    user32.MonitorFromWindow.argtypes = [wintypes.HWND, wintypes.DWORD]
    user32.MonitorFromWindow.restype = wintypes.HANDLE
    user32.GetMonitorInfoW.argtypes = [wintypes.HANDLE, ctypes.POINTER(MONITORINFO)]


def work_area(hwnd):
    """Arbeitsbereich des Monitors, auf dem das Fenster liegt (Bildschirm ohne Taskleiste)."""
    if not (IS_WIN and hwnd):
        return None
    try:
        mi = MONITORINFO()
        mi.cbSize = ctypes.sizeof(MONITORINFO)
        if user32.GetMonitorInfoW(user32.MonitorFromWindow(hwnd, 2), ctypes.byref(mi)):
            r = mi.rcWork
            return (r.left, r.top, r.right, r.bottom)
    except Exception:
        pass
    return None


def window_center(hwnd):
    r = wintypes.RECT()
    if hwnd and user32.GetWindowRect(hwnd, ctypes.byref(r)):
        return (r.left + r.right) // 2, (r.top + r.bottom) // 2
    p = wintypes.POINT()
    user32.GetCursorPos(ctypes.byref(p))
    return p.x, p.y


def tk_hwnd(win):
    """Windows-Handle des äußeren Fensters zu einem Tk-Fenster."""
    try:
        return user32.GetAncestor(win.winfo_id(), 2) or win.winfo_id()
    except Exception:
        return None


def exclude_from_capture(win):
    """Fenster von Screenshots ausschließen (Windows 10 2004+). Gibt True bei Erfolg zurück."""
    if not IS_WIN:
        return False
    try:
        win.update_idletasks()
        return bool(user32.SetWindowDisplayAffinity(tk_hwnd(win), 0x11))   # WDA_EXCLUDEFROMCAPTURE
    except Exception:
        return False


def make_no_activate(win):
    """Klicks auf das Fenster nehmen dem aktiven Programm nicht den Fokus."""
    if not IS_WIN:
        return
    try:
        hwnd = tk_hwnd(win)
        ex = user32.GetWindowLongW(hwnd, -20)
        user32.SetWindowLongW(hwnd, -20, ex | 0x08000000 | 0x00000080)   # NOACTIVATE | TOOLWINDOW
    except Exception:
        pass


def force_foreground(win):
    """Holt ein Fenster nach vorn, auch wenn gerade ein anderes Programm aktiv ist."""
    try:
        win.deiconify()
        win.lift()
        win.attributes("-topmost", True)
        if IS_WIN:
            user32.keybd_event(0x12, 0, 0, 0)        # kurzer Alt-Tastendruck hebt die Fokus-Sperre auf
            user32.keybd_event(0x12, 0, 2, 0)
            user32.SetForegroundWindow(tk_hwnd(win))
        win.focus_force()
    except Exception:
        pass


# ════════════════════════════════════════════════════════════════════════
#  Bildbearbeitung
# ════════════════════════════════════════════════════════════════════════

def annotate(img, point=None, rect=None, end=None):
    """Markiert Element (grüner Rahmen), Klickpunkt (roter Ring) und ggf. Zieh-Pfeil."""
    d = ImageDraw.Draw(img)
    lw = max(3, img.height // 320)
    if rect:
        l, t, r, b = rect
        area = (r - l) * (b - t)
        if r - l > 3 and b - t > 3 and area < 0.30 * img.width * img.height:
            d.rounded_rectangle([l - 3, t - 3, r + 3, b + 3], radius=6, outline=(30, 158, 90), width=lw)
    red = (229, 50, 45)
    if point and end:
        d.line([point, end], fill=red, width=lw + 1)
        ang = math.atan2(end[1] - point[1], end[0] - point[0])
        size = lw * 6
        p1 = (end[0] - size * math.cos(ang - 0.45), end[1] - size * math.sin(ang - 0.45))
        p2 = (end[0] - size * math.cos(ang + 0.45), end[1] - size * math.sin(ang + 0.45))
        d.polygon([end, p1, p2], fill=red)
    if point:
        rad = max(14, img.height // 55)
        x, y = point
        d.ellipse([x - rad, y - rad, x + rad, y + rad], outline=red, width=lw + 1)
        d.ellipse([x - 3, y - 3, x + 3, y + 3], fill=red)
    return img


def redact(img, box, mode):
    """Schwärzt oder verpixelt einen Bereich (Bildkoordinaten)."""
    l, t, r, b = (int(round(v)) for v in box)
    l, r = sorted((max(0, l), min(img.width, r)))
    t, b = sorted((max(0, t), min(img.height, b)))
    if r - l < 2 or b - t < 2:
        return False
    if mode == "black":
        ImageDraw.Draw(img).rectangle([l, t, r, b], fill=(17, 17, 17))
    else:
        block = max(10, min(r - l, b - t) // 5)
        region = img.crop((l, t, r, b))
        small = region.resize((max(1, (r - l) // block), max(1, (b - t) // block)), Image.BILINEAR)
        img.paste(small.resize(region.size, Image.NEAREST), (l, t))
    return True


def _mark_font(size):
    from PIL import ImageFont
    fp = bold_font_path()
    return ImageFont.truetype(fp, int(size)) if fp else ImageFont.load_default(int(size))


def draw_arrow(img, p1, p2, color):
    """Markierungspfeil (mit weißem Rand, damit er auf jedem Hintergrund sichtbar ist)."""
    d = ImageDraw.Draw(img)
    lw = max(5, min(img.size) // 95)
    ang = math.atan2(p2[1] - p1[1], p2[0] - p1[0])
    head = lw * 4.5
    base = (p2[0] - math.cos(ang) * head * 0.8, p2[1] - math.sin(ang) * head * 0.8)
    tip = [p2, (p2[0] - head * math.cos(ang - 0.45), p2[1] - head * math.sin(ang - 0.45)),
           (p2[0] - head * math.cos(ang + 0.45), p2[1] - head * math.sin(ang + 0.45))]
    d.line([p1, base], fill=(255, 255, 255), width=lw + 4)
    d.polygon(tip, fill=(255, 255, 255), outline=(255, 255, 255), width=3)
    d.line([p1, base], fill=color, width=lw)
    d.polygon(tip, fill=color)
    r = lw * 0.9
    d.ellipse([p1[0] - r, p1[1] - r, p1[0] + r, p1[1] + r], fill=color, outline=(255, 255, 255), width=2)


def label_box(size, pt, text):
    """Lage eines Textschilds in einem Bild der Größe size: (x, y, Breite, Höhe, Schrift)."""
    fs = max(16, min(size) // 26)
    font = _mark_font(fs)
    w = font.getlength(text) + 2 * fs * 0.55
    h = fs * 1.5
    return min(max(pt[0], 4), size[0] - w - 4), min(max(pt[1], 4), size[1] - h - 4), w, h, font


def marker_radius(size):
    return max(16, min(size) // 28)


def draw_label(img, pt, text, color):
    """Textmarke: farbiges Schild mit weißer Schrift."""
    d = ImageDraw.Draw(img)
    x, y, w, h, font = label_box(img.size, pt, text)
    d.rounded_rectangle([x + 2, y + 3, x + w + 2, y + h + 3], radius=h / 3, fill=(0, 0, 0))
    d.rounded_rectangle([x, y, x + w, y + h], radius=h / 3, fill=color, outline=(255, 255, 255), width=2)
    d.text((x + w / 2, y + h / 2), text, font=font, fill=(255, 255, 255), anchor="mm")


def draw_marker(img, pt, n, color):
    """Nummerierter Kreis als Markierung."""
    d = ImageDraw.Draw(img)
    r = marker_radius(img.size)
    x, y = pt
    d.ellipse([x - r - 2, y - r - 2, x + r + 2, y + r + 2], fill=(255, 255, 255))
    d.ellipse([x - r, y - r, x + r, y + r], fill=color)
    d.text((x, y), str(n), font=_mark_font(r * 1.15), fill=(255, 255, 255), anchor="mm")


def rect_union(a, b):
    if not a:
        return b
    if not b:
        return a
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3]))


def rect_intersect(a, b):
    if not a or not b:
        return a or b
    r = (max(a[0], b[0]), max(a[1], b[1]), min(a[2], b[2]), min(a[3], b[3]))
    return r if r[2] > r[0] and r[3] > r[1] else None


def store_scale(img):
    """Faktor, mit dem Bildkoordinaten ins gespeicherte (ggf. verkleinerte) JPEG umgerechnet werden."""
    return min(1.0, MAX_IMG_WIDTH / img.width)


def scaled(v, f):
    """Punkt oder Rechteck mit Faktor f umrechnen (None bleibt None)."""
    return [round(c * f) for c in v] if v else None


def click_layer(img, pt=None, rect=None, end=None):
    f = store_scale(img)
    inside = lambda p: p and 0 <= p[0] < img.width and 0 <= p[1] < img.height
    c = {"pt": scaled(pt, f) if inside(pt) else None, "rect": scaled(rect, f),
         "end": scaled(end, f) if inside(end) else None}
    return {k: v for k, v in c.items() if v}


def focus_point(img, pt):
    """Punkt im Bild → Koordinaten im gespeicherten (ggf. verkleinerten) JPEG, für die Lupe."""
    if not pt:
        return None
    x, y = pt
    if not (0 <= x < img.width and 0 <= y < img.height):
        return None
    f = min(1.0, MAX_IMG_WIDTH / img.width)
    return [round(x * f), round(y * f)]


def rect_expand(r, m):
    return (r[0] - m, r[1] - m, r[2] + m, r[3] + m) if r else None


def click_region(x, y, mon):
    """Fester Ausschnitt um einen Punkt, innerhalb des Monitors gehalten. mon = (l, t, r, b)."""
    mw, mh = mon[2] - mon[0], mon[3] - mon[1]
    scale = max(1.0, mh / 1080)
    w, h = min(int(CLICK_AREA[0] * scale), mw), min(int(CLICK_AREA[1] * scale), mh)
    left = min(max(x - w // 2, mon[0]), mon[2] - w)
    top = min(max(y - h // 2, mon[1]), mon[3] - h)
    return (left, top, left + w, top + h)


def crop_region(img, off, region, min_size=120, full_ratio=0.985):
    """Schneidet einen Bildschirmbereich (Bildschirmkoordinaten) aus dem Monitorbild aus.
    Gibt (Bild, neuer Offset) zurück; bei ungeeignetem Bereich bleibt das Bild unverändert."""
    if not region:
        return img, off
    left = max(region[0] - off[0], 0)
    top = max(region[1] - off[1], 0)
    right = min(region[2] - off[0], img.width)
    bottom = min(region[3] - off[1], img.height)
    if right - left < min_size or bottom - top < min_size:
        return img, off
    if (right - left) * (bottom - top) >= full_ratio * img.width * img.height:
        return img, off
    return img.crop((left, top, right, bottom)), (off[0] + left, off[1] + top)


def encode_jpeg(img, quality=JPEG_QUALITY):
    img = img.convert("RGB")
    if img.width > MAX_IMG_WIDTH:
        img = img.resize((MAX_IMG_WIDTH, round(img.height * MAX_IMG_WIDTH / img.width)), Image.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=quality, optimize=True)
    return buf.getvalue()


def make_icon_image(size=256):
    """App-Icon: Mauszeiger steigt eine Treppe hinauf – Klicks werden Schritt für Schritt zur Anleitung."""
    S, S2 = 512, 1024
    k = S / 1024
    top, bot = (255, 140, 120), (214, 60, 90)                  # Koralle
    v = Image.linear_gradient("L").resize((S, S))
    grad = Image.blend(v, v.rotate(90), 0.5).transpose(Image.FLIP_LEFT_RIGHT)
    bg = Image.merge("RGB", [grad.point(lambda x, a=a, b=b: round(a + (b - a) * x / 255))
                             for a, b in zip(top, bot)]).convert("RGBA")
    mask = Image.new("L", (S2, S2), 0)
    ImageDraw.Draw(mask).rounded_rectangle([20, 20, S2 - 20, S2 - 20], radius=230, fill=255)
    mask = mask.resize((S, S), Image.LANCZOS)
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    img.paste(bg, (0, 0), mask)

    def shape(fn, color, shadow=False):
        hi = Image.new("L", (S2, S2), 0)
        fn(ImageDraw.Draw(hi), 2)
        lo = hi.resize((S, S), Image.LANCZOS)
        if shadow:
            sh = ImageChops.offset(lo, int(10 * k), int(18 * k)).filter(ImageFilter.GaussianBlur(18 * k))
            sh = ImageChops.multiply(sh.point(lambda q: q * 0.45), mask)
            img.paste(Image.new("RGBA", (S, S), (70, 15, 30, 255)), (0, 0), sh)
        img.paste(Image.new("RGBA", (S, S), color + (255,)), (0, 0), lo)
        return hi

    # Treppe
    x0, y0, sw, sh_ = 170 * k, 820 * k, 205 * k, 150 * k
    pts, x, y = [(x0, y0)], x0, y0
    for _ in range(3):
        y -= sh_
        pts += [(x, y), (x + sw, y)]
        x += sw
    pts.append((x, y0))
    shape(lambda d, z: d.polygon([(a * z, b * z) for a, b in pts], fill=255), (255, 255, 255), shadow=True)
    # Mauszeiger mit weißem Rand
    cx, cy, sc = 625 * k, 150 * k, 1.15 * k
    cur = [(0, 0), (0, 230), (58, 178), (98, 268), (138, 250), (98, 162), (170, 162)]
    P = [(cx + a * sc, cy + b * sc) for a, b in cur]
    hi = Image.new("L", (S2, S2), 0)
    ImageDraw.Draw(hi).polygon([(a * 2, b * 2) for a, b in P], fill=255)
    big = hi.filter(ImageFilter.MaxFilter(int(26 * k * 2) | 1)).resize((S, S), Image.LANCZOS)
    img.paste(Image.new("RGBA", (S, S), (255, 255, 255, 255)), (0, 0), big)
    shape(lambda d, z: d.polygon([(a * z, b * z) for a, b in P], fill=255), (60, 40, 90))
    return img.resize((size, size), Image.LANCZOS)


def make_icon_file(path):
    make_icon_image(256).save(path, format="ICO",
                              sizes=[(16, 16), (20, 20), (24, 24), (32, 32), (40, 40), (48, 48),
                                     (64, 64), (128, 128), (256, 256)])
    return path


def bold_font_path():
    for f in (os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "segoeuib.ttf"),
              "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"):
        if os.path.exists(f):
            return f
    return None


# ── Bild-Effekte für die Dokumente (Schatten, runde Ecken, Lupe) ──

def _aa_mask(size, shape, radius=0, scale=3):
    """Weiche (kantengeglättete) Maske: Rechteck mit runden Ecken oder Kreis."""
    w, h = size
    m = Image.new("L", (w * scale, h * scale), 0)
    d = ImageDraw.Draw(m)
    if shape == "circle":
        d.ellipse([0, 0, w * scale - 1, h * scale - 1], fill=255)
    else:
        d.rounded_rectangle([0, 0, w * scale - 1, h * scale - 1], radius * scale, fill=255)
    return m.reduce(scale)          # Box-Verkleinerung: glatte Kanten, sehr schnell


def shadow_card(img, bg=(255, 255, 255), strong=False):
    """Screenshot mit runden Ecken, feinem Rand und weichem Schatten auf Hintergrundfarbe.
    Gibt (Bild, Rand in Pixeln) zurück – der Rand ist der Platz für den Schatten."""
    from PIL import ImageFilter
    img = img.convert("RGB")
    w, h = img.size
    radius = max(8, w // 90)
    blur = max(10, w // (55 if strong else 75))
    off = blur // 2 + 2
    pad = blur * 2 + off
    W, H = w + 2 * pad, h + 2 * pad
    canvas = Image.new("RGB", (W, H), bg)
    k = 4      # Schatten in 1/4 Auflösung weichzeichnen – sieht gleich aus, ist viel schneller
    sh = Image.new("L", (W // k + 1, H // k + 1), 0)
    ImageDraw.Draw(sh).rounded_rectangle([pad / k, (pad + off) / k, (pad + w) / k, (pad + h + off) / k],
                                         radius / k, fill=95 if strong else 70)
    sh = sh.filter(ImageFilter.GaussianBlur(blur / k)).resize((W, H), Image.BILINEAR)
    canvas.paste(Image.new("RGB", (W, H), (25, 25, 32)), (0, 0), sh)
    canvas.paste(img, (pad, pad), _aa_mask((w, h), "round", radius, scale=2))
    ImageDraw.Draw(canvas).rounded_rectangle([pad, pad, pad + w - 1, pad + h - 1], radius,
                                             outline=(214, 214, 220), width=1)
    return canvas, pad


LOUPE_KINDS = ("click", "double", "right", "middle", "drag", "type", "scroll")
LOUPE_CORNERS = ("auto", "tl", "tr", "bl", "br")


def loupe_params(step, style, brand):
    """Wirksame Lupe eines Schritts als (Mitte, Zoom, Größe, Ecke) – oder None.
    Pro Schritt im Bild-Editor gesetzte Werte haben Vorrang vor den Einstellungen."""
    lp = step.get("loupe") or {}
    on = lp.get("on")                       # True / False / None (= automatisch)
    center = lp.get("pt") or step.get("pt")
    if on is None:
        mode = brand.get("loupe_mode", "premium")
        on = ((mode == "all" or (mode == "premium" and style == "premium"))
              and bool(step.get("pt")) and step["kind"] in LOUPE_KINDS)
    if not on or not center:
        return None
    return (tuple(center), float(lp.get("zoom") or brand.get("loupe_zoom", 2.3)),
            float(lp.get("size") or brand.get("loupe_size", 0.38)), lp.get("corner") or "auto")


LOUPE_BEAM = 0.16                            # Deckkraft des Lichtstrahls, 0 = unsichtbar


def _loupe_unit(r, shape):
    """Maßeinheit für Rand und Schatten; flache Rechtecke bekommen keinen hauchdünnen Rand."""
    return (max(r, 60) if shape == "rect" else r) / 84


def loupe_geometry(w, h, pt, zoom=2.3, size=0.38, corner="auto", pos=None, shape="circle", aspect=1.0,
                   beam=LOUPE_BEAM):
    """Lage der Lupe in einem w×h-Bild: (px, py, x, y, r, zoom, aspect, shape, beam). (px, py) = Quellpunkt,
    (x, y) = Linsenmitte, r = halbe Höhe, halbe Breite = r*aspect. None = Bild zu klein.
    Ohne feste Ecke oder Position wird eine Stelle neben dem Quellpunkt vorgeschlagen."""
    if not pt:
        return None
    m = min(w, h)
    D = int(min(m * size, m * 0.62, 720))
    shape = "rect" if shape == "rect" else "circle"
    if D < (40 if shape == "rect" else 70):
        return None
    zoom = max(1.1, zoom)
    r = D / 2
    aspect = min(max(aspect, 0.5), 8.0, w * 0.46 / r) if shape == "rect" else 1.0
    hw = r * aspect
    clamp = lambda v, lo, hi: min(max(v, lo), max(lo, hi))
    px, py = clamp(pt[0], hw / zoom, w - hw / zoom), clamp(pt[1], r / zoom, h - r / zoom)
    margin = m * 0.04
    corners = {"tl": (margin + hw, margin + r), "tr": (w - margin - hw, margin + r),
               "bl": (margin + hw, h - margin - r), "br": (w - margin - hw, h - margin - r)}
    down = 1 if py < h * 0.6 else -1
    if corner in corners:
        x, y = corners[corner]
    elif pos:
        x, y = pos
    elif shape == "rect":                    # breite Linse: darunter bzw. darüber
        x, y = px, py + down * (r + r / zoom + m * 0.08)
    else:
        x, y = px + (1 if px < w / 2 else -1) * D * 1.15, py + down * D * 0.55
    e = 6 * _loupe_unit(r, shape)            # Platz für den Rand, damit nichts abgeschnitten wird
    return (px, py, clamp(x, hw + e, w - hw - e), clamp(y, r + e, h - r - e), r, zoom, aspect, shape, beam)


def _outline(cx, cy, hw, hh, rad):
    """Randpunkte eines abgerundeten Rechtecks (rad = hw = hh ergibt den Kreis)."""
    pts = []
    for sx, sy, start in ((1, 1, 0), (-1, 1, 90), (-1, -1, 180), (1, -1, 270)):
        for step in range(19):
            a = math.radians(start + step * 5)
            pts.append((cx + sx * (hw - rad) + rad * math.cos(a), cy + sy * (hh - rad) + rad * math.sin(a)))
    return pts


def _hull(points):
    """Konvexe Hülle (Andrew) – für den Strahl, der Quelle und Linse vollständig einschließt."""
    pts = sorted(set(points))
    def half(seq):
        out = []
        for p in seq:
            while len(out) > 1 and ((out[-1][0] - out[-2][0]) * (p[1] - out[-2][1])
                                    - (out[-1][1] - out[-2][1]) * (p[0] - out[-2][0])) <= 0:
                out.pop()
            out.append(p)
        return out[:-1]
    return half(pts) + half(reversed(pts))


def draw_loupe(img, clean, geo, color, mark=None):
    """Zeichnet die Lupe auf img; vergrößert wird aus clean (Bild ohne Klickmarke).
    mark = Argumente für draw_click (Klick in clean-Koordinaten): Marke auch in der Linse zeigen."""
    img = img.convert("RGB").copy()
    px, py, x, y, r, zoom, aspect, shape, beam = geo
    u, hw = _loupe_unit(r, shape), r * aspect
    sw_, sh_ = hw / zoom, r / zoom                      # halbe Maße der Quellstelle
    rad = r if shape == "circle" else min(r * 0.45, 22 * u)
    srad = sh_ if shape == "circle" else rad / zoom
    stops, white = mark_colors(color), (255, 255, 255)

    def form(cx, cy, w2, h2, corner, grow, width=0):
        """(Bildausschnitt, Zeichenfunktion) der Form, um grow vergrößert; width > 0 = nur der Rand."""
        box = [cx - w2 - grow, cy - h2 - grow, cx + w2 + grow, cy + h2 + grow]
        if shape == "circle":
            return box, _circle(cx, cy, h2 + grow, width)
        return box, _rrect((cx - w2, cy - h2, cx + w2, cy + h2), grow, corner + grow, width)

    def paint(spec, fill, alpha=255):
        _paint(img, spec[0], spec[1], fill, alpha)

    if beam > 0:
        pts = _hull(_outline(px, py, sw_, sh_, srad) + _outline(x, y, hw, r, rad))
        box = [min(p[0] for p in pts), min(p[1] for p in pts), max(p[0] for p in pts), max(p[1] for p in pts)]
        _paint(img, box, lambda d, z, ox, oy: d.polygon([((qx - ox) * z, (qy - oy) * z) for qx, qy in pts],
                                                        fill=255), stops, round(min(beam, 1) * 255))
    # Quellstelle
    paint(form(px, py, sw_, sh_, srad, 1.5 * u, 3 * u), white, 230)
    paint(form(px, py, sw_, sh_, srad, 0.75 * u, 1.5 * u), stops)
    # Linse: Schatten, weißer Rand, Inhalt, Glanz, Verlaufsring
    box, fn = form(x, y + 14 * u, hw, r, rad, 4 * u)
    _paint(img, [box[0] - 36 * u, box[1] - 36 * u, box[2] + 36 * u, box[3] + 36 * u], fn, (23, 16, 58), 100,
           blur=16 * u)
    paint(form(x, y, hw, r, rad, 4 * u), white)
    W, H = int(hw * 2), int(r * 2)
    src = clean.convert("RGB").resize((W, H), Image.LANCZOS, box=(max(0, px - sw_), max(0, py - sh_),
                                      min(clean.width, px + sw_), min(clean.height, py + sh_)))
    if mark:        # Lage mit vergrößert, die Marke selbst so groß und scharf wie im Bild
        at = lambda qx, qy: [(qx - px + sw_) * W / (2 * sw_), (qy - py + sh_) * H / (2 * sh_)]
        click = {k: [c for n in range(0, len(v), 2) for c in at(v[n], v[n + 1])]
                 for k, v in mark["click"].items() if v}
        src = draw_click(src, **dict(mark, click=click))
    mask = _aa_mask((W, H), "circle") if shape == "circle" else _aa_mask((W, H), "round", rad)
    img.paste(src, (round(x - hw), round(y - r)), mask)
    if shape == "circle":
        arc = [x - r * 0.8 - 2.5 * u, y - r * 0.8 - 2.5 * u, x + r * 0.8 + 2.5 * u, y + r * 0.8 + 2.5 * u]
        _paint(img, [x - r, y - r, x + r, y + r], lambda d, z, ox, oy: d.arc(
            [(v - o) * z for v, o in zip(arc, (ox, oy, ox, oy))], 194, 256,
            fill=255, width=max(1, int(5 * u * z))), white, 190)
    paint(form(x, y, hw, r, rad, 5.5 * u, 3 * u), stops)
    return img


def add_loupe(img, pt, accent=ACCENT_RGB, zoom=2.3, size=0.38, corner="auto", pos=None, clean=None):
    geo = loupe_geometry(img.width, img.height, pt, zoom, size, corner, pos)
    return draw_loupe(img, clean or img, geo, accent) if geo else img.convert("RGB").copy()


# ── Ebenen über dem Screenshot ──────────────────────────────────────────
#  Der Screenshot bleibt unverändert gespeichert. Darüber liegen (alles in Bildkoordinaten):
#    step["click"]  = {"pt": [x, y], "rect": [l, t, r, b], "end": [x, y]}   Klick / Element / Ziehen
#    step["shapes"] = [{"t": "arrow", "p1", "p2"} | {"t": "text", "pt", "text"} | {"t": "num", "pt", "label": {lang: …}}]
#    step["redact"] = [{"box": [l, t, r, b], "mode": "black"|"pixel", "auto": None|"pw"|"sensitive"}]
#    step["zoom"]   = [l, t, r, b]   Ausschnitt (z. B. Auto-Zoom), jederzeit aufhebbar
#  Gezeichnet wird erst bei Anzeige und Export – so bleibt alles änderbar und löschbar.

CLICK_STYLES = ("ring", "spotlight", "cursor", "number", "frame", "classic", "none")
LAYER_KEYS = ("click", "shapes", "redact", "zoom", "loupe")


def _region_mask(size, box, fn, scale=3, blur=0):
    """Kantengeglättete Maske nur für einen Bildausschnitt (schnell, auch bei großen Bildern)."""
    l, t, r, b = (int(v) for v in box)
    l, t = max(0, l), max(0, t)
    r, b = min(size[0], r), min(size[1], b)
    if r - l < 2 or b - t < 2:
        return None, None
    m = Image.new("L", ((r - l) * scale, (b - t) * scale), 0)
    fn(ImageDraw.Draw(m), scale, l, t)
    m = m.resize((r - l, b - t), Image.LANCZOS)
    if blur:
        m = m.filter(ImageFilter.GaussianBlur(blur))
    return m, (l, t, r, b)


def mark_colors(color):
    """Drei Stützfarben des Verlaufs für Lupe und Klickmarken. Mit der Standardfarbe der abgenommene
    Verlauf, mit eigener Firmenfarbe Abstufungen davon."""
    color = tuple(color)
    if color == hex_to_rgb(DEFAULT_BRAND):
        return [(255, 122, 89), (255, 61, 119), (177, 76, 255)]
    return [mix(color, (255, 255, 255), 0.25), color, mix(color, (0, 0, 0), 0.2)]


def _gradient(size, stops):
    """Diagonaler Verlauf über drei Farben (wie linear-gradient 135deg, Mitte bei 55 %)."""
    v = Image.linear_gradient("L")
    diag = Image.blend(v, v.transpose(Image.TRANSPOSE), 0.5).resize(size, Image.BILINEAR)
    a, b, c = stops
    lut = lambda i: [round(a[i] + (b[i] - a[i]) * n / 140) if n <= 140
                     else round(b[i] + (c[i] - b[i]) * (n - 140) / 115) for n in range(256)]
    return Image.merge("RGB", [diag.point(lut(i)) for i in range(3)])


def _paint(img, box, fn, color, alpha=255, blur=0):
    """color = eine Farbe oder eine Liste aus drei Farben (Verlauf)."""
    m, bx = _region_mask(img.size, box, fn, blur=blur)
    if m is None:
        return
    if alpha < 255:
        m = m.point(lambda v: v * alpha // 255)
    size = (bx[2] - bx[0], bx[3] - bx[1])
    img.paste(_gradient(size, color) if isinstance(color, list) else Image.new("RGB", size, color), bx[:2], m)


def _circle(cx, cy, r, width=0):
    def fn(d, z, ox, oy):
        bb = [(cx - r - ox) * z, (cy - r - oy) * z, (cx + r - ox) * z, (cy + r - oy) * z]
        if width:
            d.ellipse(bb, outline=255, width=max(1, int(width * z)))
        else:
            d.ellipse(bb, fill=255)
    return fn


def _rrect(rect, pad, radius, width=0):
    l, t, r, b = rect
    def fn(d, z, ox, oy):
        bb = [(l - pad - ox) * z, (t - pad - oy) * z, (r + pad - ox) * z, (b + pad - oy) * z]
        if width:
            d.rounded_rectangle(bb, radius=radius * z, outline=255, width=max(1, int(width * z)))
        else:
            d.rounded_rectangle(bb, radius=radius * z, fill=255)
    return fn


def _usable_rect(img, rect):
    if not rect:
        return None
    l, t, r, b = rect
    if r - l > 3 and b - t > 3 and (r - l) * (b - t) < 0.30 * img.width * img.height:
        return rect
    return None


def _mark_scale(size):
    return max(0.6, min(2.0, math.sqrt(size[0] * size[1]) / 1200))


def draw_click(img, click, style, color, n=None, plain=False, scale=None):
    """Zeichnet den Klick im gewählten Stil (siehe CLICK_STYLES). plain = ohne Leuchten, Höfe und Verlauf.
    scale = Markengröße vorgeben (Ausschnitt in der Lupe), der Rahmen ist dann schon geprüft."""
    if not click or style == "none":
        return img
    pt, end = click.get("pt"), click.get("end")
    rect = click.get("rect") if scale else _usable_rect(img, click.get("rect"))
    if style == "classic":
        return annotate(img, pt, rect, end)
    k = scale or _mark_scale(img.size)
    white = (255, 255, 255)
    if pt and end:
        draw_arrow(img, tuple(pt), tuple(end), color)
    if style == "number" and not n:
        style = "ring"
    if not pt and style in ("ring", "cursor", "number"):
        style = "frame" if rect else "none"
    if style == "frame" and not rect:
        style = "ring" if pt else "none"
    if style == "none":
        return img
    u = 1.4 * k                       # Maßeinheit des Entwurfs
    stops = [color] * 3 if plain else mark_colors(color)
    # Kontur, die sich von der Farbe abhebt: dunkel um helle Farben, sonst weiß
    edge = (23, 22, 43) if is_light(color) else white
    pink = stops[1]
    frame = None
    if rect:
        frame = [rect[0] - 6 * u, rect[1] - 6 * u, rect[2] + 6 * u, rect[3] + 6 * u]
    grow = lambda r, d: [r[0] - d, r[1] - d, r[2] + d, r[3] + d]
    around = lambda cx, cy, r: [cx - r, cy - r, cx + r, cy + r]
    if style == "spotlight":
        hole = Image.new("L", img.size, 0)
        hd = ImageDraw.Draw(hole)
        if frame:
            hd.rounded_rectangle(frame, radius=12 * u, fill=255)
        for p in (pt, end):
            if p and not (rect and rect[0] <= p[0] <= rect[2] and rect[1] <= p[1] <= rect[3]):
                hd.ellipse(around(p[0], p[1], 50 * u), fill=255)
        hole = hole.filter(ImageFilter.GaussianBlur(u))
        dark = Image.blend(img, Image.new("RGB", img.size, (18, 15, 42)), 0.62)
        img.paste(Image.composite(img, dark, hole))
        if frame:
            if not plain:
                _paint(img, grow(frame, 30 * u), _rrect(frame, 2 * u, 14 * u, 5 * u), white, 105, blur=7 * u)
            _paint(img, grow(frame, 3 * u), _rrect(frame, 1.25 * u, 13 * u, 2.5 * u), white)
        return img
    if style == "frame":
        if not plain:
            _paint(img, grow(frame, 4 * u), _rrect(frame, 0, 12 * u), pink, 18)
            _paint(img, grow(frame, 30 * u), _rrect(frame, 4 * u, 15 * u, 7 * u), pink, 150, blur=7 * u)
        _paint(img, grow(frame, 4 * u), _rrect(frame, 3.5 * u, 15 * u, 7 * u), edge)
        _paint(img, grow(frame, 2 * u), _rrect(frame, 1.75 * u, 13 * u, 3.5 * u), stops)
        return img
    x, y = pt
    if style == "ring" and plain:
        _paint(img, around(x, y, 23 * u), _circle(x, y, 22 * u, 6.5 * u), edge)
        _paint(img, around(x, y, 21 * u), _circle(x, y, 20.5 * u, 3.5 * u), color)
    elif style == "ring":
        _paint(img, around(x, y, 60 * u), _circle(x, y, 30 * u), pink, 120, blur=9 * u)
        _paint(img, around(x, y, 19 * u), _circle(x, y, 19 * u), pink, 31)
        _paint(img, around(x, y, 23 * u), _circle(x, y, 22 * u, 6 * u), edge)
        _paint(img, around(x, y, 21 * u), _circle(x, y, 20.5 * u, 3 * u), stops)
        _paint(img, around(x, y, 7 * u), _circle(x, y, 7 * u), edge)
        _paint(img, around(x, y, 5 * u), _circle(x, y, 5 * u), stops)
    elif style == "cursor":
        if not plain:
            _paint(img, around(x, y, 32 * u), _circle(x, y, 30.75 * u, 1.5 * u), pink, 77)
            _paint(img, around(x, y, 18 * u), _circle(x, y, 18 * u), pink, 36)
            _paint(img, around(x, y, 20 * u), _circle(x, y, 19 * u, 2 * u), pink, 204)
        cur = [(0, 0), (0, 34), (9, 26), (15, 40), (22, 37), (16, 24), (28, 24)]
        box = [x - 12 * u, y - 12 * u, x + 44 * u, y + 56 * u]
        poly = lambda dy, width=0: (lambda d, z, ox, oy: (
            d.line([((x + qx * u - ox) * z, (y + qy * u + dy - oy) * z) for qx, qy in cur + cur[:2]],
                   fill=255, width=max(1, int(width * z)), joint="curve") if width else
            d.polygon([((x + qx * u - ox) * z, (y + qy * u + dy - oy) * z) for qx, qy in cur], fill=255)))
        # schlicht: der gewohnte weiße Zeiger, mit eigener Farbe in dieser Farbe
        own = plain and color != hex_to_rgb(DEFAULT_BRAND)
        _paint(img, box, poly(4 * u), (0, 0, 0), 60 if plain else 100, blur=4 * u)
        _paint(img, box, poly(0), color if own else white)
        _paint(img, box, poly(0, 2 * u), edge if own else (23, 22, 43))
    elif style == "number":
        bx = x - 42 * u if x - 64 * u >= 0 else x + 42 * u
        by = y - 42 * u if y - 64 * u >= 0 else y + 42 * u
        box = [min(x, bx) - 2 * u, min(y, by) - 2 * u, max(x, bx) + 2 * u, max(y, by) + 2 * u]
        _paint(img, box, lambda d, z, ox, oy: d.line([((x - ox) * z, (y - oy) * z), ((bx - ox) * z, (by - oy) * z)],
                                                     fill=255, width=max(1, int(3 * u * z))), stops)
        _paint(img, around(x, y, 8 * u), _circle(x, y, 7 * u), edge)
        _paint(img, around(x, y, 6 * u), _circle(x, y, 5 * u), pink)
        if not plain:
            _paint(img, around(bx, by + 5 * u, 36 * u), _circle(bx, by + 5 * u, 19 * u), pink, 130, blur=6 * u)
        _paint(img, around(bx, by, 21 * u), _circle(bx, by, 20.5 * u), edge)
        _paint(img, around(bx, by, 18 * u), _circle(bx, by, 17.5 * u), stops)
        on = (31, 31, 35) if is_light(pink) else white
        ImageDraw.Draw(img).text((bx, by), str(n), font=_mark_font((18 if n < 100 else 13) * u), fill=on,
                                 anchor="mm")
    return img


def render_layers(step, click_style="ring", color=ACCENT_RGB, n=None, zoom=True):
    """Screenshot mit allen Ebenen. Gibt (Bild, Versatz des Ausschnitts) zurück."""
    img = Image.open(io.BytesIO(step["img"])).convert("RGB")
    for r in step.get("redact") or []:
        redact(img, r["box"], r.get("mode", "pixel"))
    own = valid_color(step.get("mark_color"))
    draw_click(img, step.get("click"), step.get("click_style") or click_style,
               hex_to_rgb(own) if own else tuple(color), n, bool(step.get("mark_plain")))
    num = 0
    for sh in step.get("shapes") or []:
        t = sh.get("t")
        if t == "arrow":
            draw_arrow(img, tuple(sh["p1"]), tuple(sh["p2"]), tuple(color))
        elif t == "text":
            draw_label(img, tuple(sh["pt"]), sh.get("text", ""), tuple(color))
        elif t == "num":
            num += 1
            draw_marker(img, tuple(sh["pt"]), num, tuple(color))
    off = (0, 0)
    z = step.get("zoom") if zoom else None
    if z:
        l, t, r, b = (int(round(v)) for v in z)
        l, t = max(0, l), max(0, t)
        r, b = min(img.width, r), min(img.height, b)
        if r - l > 20 and b - t > 20:
            img, off = img.crop((l, t, r, b)), (l, t)
    return img, off


def layers_key(step, click_style, color, n):
    return (hashlib.sha1(step["img"]).digest(),
            json.dumps({k: step.get(k) for k in ("click", "shapes", "redact", "zoom", "click_style", "mark_color", "mark_plain")},
                       sort_keys=True), click_style, tuple(color), n)


def legend_items(step, lang):
    """Texte zu den Nummern-Markierungen: [(1, "…"), …] – nur Nummern mit Text."""
    out, n = [], 0
    for sh in step.get("shapes") or []:
        if sh.get("t") == "num":
            n += 1
            lab = sh.get("label") or {}
            text = (lab.get(lang) or next((v for v in lab.values() if v), "")) if isinstance(lab, dict) else str(lab)
            if text.strip():
                out.append((n, text.strip()))
    return out


def shift_layers(step, dx, dy, w, h):
    """Nach dem Zuschneiden: alle Ebenen verschieben; was ganz herausfällt, entfällt."""
    inside = lambda p: p is not None and 0 <= p[0] - dx < w and 0 <= p[1] - dy < h
    mv = lambda p: [p[0] - dx, p[1] - dy]
    def clip(r):
        l, t, rr, b = r[0] - dx, r[1] - dy, r[2] - dx, r[3] - dy
        l, t, rr, b = max(0, l), max(0, t), min(w, rr), min(h, b)
        return [l, t, rr, b] if rr - l > 2 and b - t > 2 else None
    c = step.get("click")
    if c:
        c = dict(c)
        c["pt"] = mv(c["pt"]) if inside(c.get("pt")) else None
        c["end"] = mv(c["end"]) if inside(c.get("end")) else None
        c["rect"] = clip(c["rect"]) if c.get("rect") else None
        step["click"] = {k: v for k, v in c.items() if v}
    shapes = []
    for sh in step.get("shapes") or []:
        sh = dict(sh)
        if sh.get("t") == "arrow":
            if not (inside(sh["p1"]) or inside(sh["p2"])):
                continue
            sh["p1"], sh["p2"] = mv(sh["p1"]), mv(sh["p2"])
        else:
            if not inside(sh.get("pt")):
                continue
            sh["pt"] = mv(sh["pt"])
        shapes.append(sh)
    step["shapes"] = shapes
    red = []
    for r in step.get("redact") or []:
        b = clip(r["box"])
        if b:
            red.append(dict(r, box=b))
    step["redact"] = red
    step.pop("zoom", None)
    for key in ("pt",):
        if step.get(key):
            step[key] = mv(step[key]) if inside(step[key]) else None
            if not step[key]:
                step.pop(key)
    lp = step.get("loupe")
    if lp and lp.get("pt"):
        lp = dict(lp)
        lp["pt"] = mv(lp["pt"]) if inside(lp["pt"]) else None
        step["loupe"] = {k: v for k, v in lp.items() if v is not None}
    lp = step.get("loupe")
    if lp and lp.get("pos"):
        step["loupe"] = dict(lp, pos=mv(lp["pos"]))



_DOC_IMG_CACHE = {}


def step_loupe(step, style, brand, size, off):
    """Lupe eines Schritts im (ggf. zugeschnittenen) Bild der Größe size – siehe loupe_geometry."""
    lp = loupe_params(step, style, brand)
    if not lp:
        return None
    center, zoom, diameter, corner = lp
    center = (center[0] - off[0], center[1] - off[1])
    if not (0 <= center[0] < size[0] and 0 <= center[1] < size[1]):
        return None
    own = step.get("loupe") or {}
    pos = own.get("pos")
    pos = (pos[0] - off[0], pos[1] - off[1]) if pos else None
    return loupe_geometry(size[0], size[1], center, zoom, diameter, corner, pos, own.get("shape"),
                          float(own.get("aspect") or 1), float(own.get("beam", LOUPE_BEAM)))


def effective_marks(step, brand):
    """Schritt mit der wirksamen Markenfarbe und -art: eigene Wahl vor der für die ganze Anleitung."""
    return dict(step, mark_color=step.get("mark_color", brand.get("mark_color", "")),
                mark_plain=step.get("mark_plain", brand.get("mark_plain", False)))


def compose(step, style, brand, n=None):
    """Fertiges Schrittbild mit Klickmarke, Ebenen und Lupe – für Export und Oberfläche dasselbe.
    Gibt (Bild, Versatz des Ausschnitts, Lupen-Geometrie oder None) zurück."""
    cs = brand.get("click_style", "ring")
    step = effective_marks(step, brand)
    img, off = render_layers(step, cs, brand["color"], n)
    geo = step_loupe(step, style, brand, img.size, off)
    if geo:
        clean, _ = render_layers(dict(step, click=None), cs, brand["color"], n)
        color = hex_to_rgb(step["mark_color"]) if valid_color(step["mark_color"]) else brand["color"]
        mark = None
        click = step.get("click")
        if click and (step.get("loupe") or {}).get("click"):
            full = Image.open(io.BytesIO(step["img"]))
            rect = _usable_rect(full, click.get("rect"))
            move = lambda v: v and [c - off[i % 2] for i, c in enumerate(v)]
            mark = dict(click={"pt": move(click.get("pt")), "end": move(click.get("end")), "rect": move(rect)},
                        style=step.get("click_style") or cs, color=color, n=n, plain=bool(step["mark_plain"]),
                        scale=_mark_scale(full.size))
        img = draw_loupe(img, clean, geo, color, mark)
    return img, off, geo


_DOC_IMG_CACHE = {}


def doc_image(step, style, brand, bake_shadow, n=None):
    """Bild eines Schritts für den Export: wie compose(), ab Modern mit Schatten.
    Gibt (JPEG-Bytes, Breite, Höhe, Schattenrand) zurück. Ergebnisse werden zwischengespeichert,
    damit der Export in mehreren Sprachen/Formaten die Bilder nur einmal berechnet."""
    cs = brand.get("click_style", "ring")
    key = (layers_key(effective_marks(step, brand), cs, brand["color"], n), loupe_params(step, style, brand),
           repr(step.get("loupe")), style, bool(bake_shadow))
    if key not in _DOC_IMG_CACHE:
        if len(_DOC_IMG_CACHE) > 300:
            _DOC_IMG_CACHE.clear()
        img, _, _ = compose(step, style, brand, n)
        pad = 0
        if bake_shadow:
            img, pad = shadow_card(img, strong=style == "premium")
        buf = io.BytesIO()
        img.save(buf, "JPEG", quality=86, optimize=True)
        _DOC_IMG_CACHE[key] = (buf.getvalue(), img.width, img.height, pad)
    return _DOC_IMG_CACHE[key]


def cover_image(brand, w=1240, h=1754):
    """Premium-Titelblatt: Verlauf in Firmenfarbe mit dezenten Kreisen."""
    from PIL import ImageFilter
    c, dark = brand["color"], mix(brand["color"], (0, 0, 0), 0.45)
    grad = Image.linear_gradient("L").resize((w, h)).rotate(-35, expand=False, fillcolor=255)
    img = Image.composite(Image.new("RGB", (w, h), dark), Image.new("RGB", (w, h), c), grad)
    deco = Image.new("L", (w, h), 0)
    dd = ImageDraw.Draw(deco)
    dd.ellipse([int(w * 0.48), int(-h * 0.12), int(w * 1.45), int(h * 0.55)], fill=34)
    dd.ellipse([int(w * 0.62), int(h * 0.30), int(w * 1.25), int(h * 0.75)], fill=22)
    dd.ellipse([int(-w * 0.35), int(h * 0.70), int(w * 0.40), int(h * 1.25)], fill=18)
    deco = deco.filter(ImageFilter.GaussianBlur(2))
    img.paste(Image.new("RGB", (w, h), (255, 255, 255)), (0, 0), deco)
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=90)
    return buf.getvalue()


# ════════════════════════════════════════════════════════════════════════
#  Projektdateien (.stepwise) und Absturzsicherung
# ════════════════════════════════════════════════════════════════════════

def _img_name(data):
    return hashlib.sha1(data).hexdigest()[:20] + ".jpg"


def _step_json(s, name):
    d = {k: v for k, v in s.items() if k != "img"}
    d["img"] = name
    return d


def empty_doc():
    """Dokumentangaben eines Projekts: Einleitung, Abschluss und optionaler QM-Kopf."""
    return {"intro": "", "outro": "", "qm": {}}


def _project_meta(title, steps_json, doc=None, trash_json=None):
    return {"app": APP_NAME, "format": 2, "version": VERSION, "title": title, "saved": time.time(),
            "steps": steps_json, "doc": doc or empty_doc(), "trash": trash_json or []}


def save_project(path, steps, title, doc=None, trash=None):
    tmp = path + ".tmp"
    written = set()
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        def pack(lst):
            out = []
            for s in lst:
                name = _img_name(s["img"])
                if name not in written:
                    z.writestr("images/" + name, s["img"], compress_type=zipfile.ZIP_STORED)
                    written.add(name)
                out.append(_step_json(s, name))
            return out
        meta = _project_meta(title, pack(steps), doc, pack(trash or []))
        z.writestr("project.json", json.dumps(meta, ensure_ascii=False, indent=1))
    os.replace(tmp, path)


def load_project(path):
    """Lädt ein Projekt aus einer .stepwise-Datei oder einem Ordner.
    Gibt ein Dict mit title, steps, saved, doc und trash zurück."""
    z = None
    try:
        if os.path.isdir(path):
            with open(os.path.join(path, "project.json"), encoding="utf-8") as f:
                meta = json.load(f)

            def read(name):
                with open(os.path.join(path, "images", name), "rb") as f:
                    return f.read()
        else:
            z = zipfile.ZipFile(path)
            meta = json.loads(z.read("project.json").decode("utf-8"))

            def read(name):
                return z.read("images/" + name)
        if not isinstance(meta.get("steps"), list):
            raise ValueError("Keine Stepwise-Projektdatei")

        def unpack(lst):
            out = []
            for s in lst or []:
                s = dict(s)
                s["img"] = read(s["img"])
                out.append(s)
            return out
        steps, trash = unpack(meta.get("steps")), unpack(meta.get("trash"))
    finally:
        if z:
            z.close()
    doc = empty_doc()
    doc.update({k: v for k, v in (meta.get("doc") or {}).items() if k in doc})
    return {"title": meta.get("title") or "", "steps": steps, "saved": meta.get("saved"), "doc": doc,
            "trash": trash}


def recovery_dir():
    return os.path.join(settings_dir(), "recovery")


def write_recovery(steps, title, doc=None, trash=None):
    d = recovery_dir()
    if not steps and not trash:
        shutil.rmtree(d, ignore_errors=True)
        return
    write_folder(d, steps, title, doc, trash)


def write_folder(d, steps, title, doc=None, trash=None):
    """Projekt als Ordner speichern: nur neue Bilder schreiben, alles per Umbenennen (absturzsicher)."""
    imgs = os.path.join(d, "images")
    os.makedirs(imgs, exist_ok=True)
    names = set()

    def pack(lst):
        out = []
        for s in list(lst or []):
            name = _img_name(s["img"])
            p = os.path.join(imgs, name)
            if not os.path.exists(p):
                with open(p + ".tmp", "wb") as f:
                    f.write(s["img"])
                os.replace(p + ".tmp", p)
            names.add(name)
            out.append(_step_json(s, name))
        return out
    meta = _project_meta(title, pack(steps), doc, pack(trash))
    tmp = os.path.join(d, "project.json.tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False)
    os.replace(tmp, os.path.join(d, "project.json"))
    for f in os.listdir(imgs):
        if f not in names:
            try:
                os.remove(os.path.join(imgs, f))
            except Exception:
                pass


def read_recovery():
    d = recovery_dir()
    if not os.path.exists(os.path.join(d, "project.json")):
        return None
    try:
        return load_project(d)
    except Exception:
        log(traceback.format_exc())
        return None


def clear_recovery():
    shutil.rmtree(recovery_dir(), ignore_errors=True)


# ════════════════════════════════════════════════════════════════════════
#  Schritt-Beschreibung (sprachabhängig, erst beim Export erzeugt)
# ════════════════════════════════════════════════════════════════════════

def q(text, lang):
    a, b = QUOTES[lang]
    return f"{a}{text}{b}"


def target_phrase(el, lang):
    if not el:
        return None
    li = LANGS.index(lang)
    typ = el.get("type", "")
    noun = CTRL_NAMES.get(typ, (None, None, None))[li]
    name = el.get("name")
    if name:
        return f"{q(name, lang)} ({noun})" if noun and typ not in GENERIC_TYPES else q(name, lang)
    if noun and typ not in GENERIC_TYPES:
        return noun
    return None


def window_phrase(win, lang):
    T = DOC[lang]
    if not win:
        return ""
    if win.get("kind") == "taskbar":
        return T["in_taskbar"]
    if win.get("kind") == "desktop":
        return T["on_desktop"]
    if win.get("page"):
        return T["on_page"].format(p=q(win["page"], lang)) + (f" ({win['host']})" if win.get("host") else "")
    name = win.get("title") or win.get("proc")
    return T["in_window"].format(w=q(name, lang)) if name else ""


def custom_text(step, lang):
    c = step.get("custom")
    if isinstance(c, dict):
        return c.get(lang)
    return c or None



# ── Anleitungston: Schritte als Handlungsanweisung ("Klicken Sie auf …") ──
TONES = ("formal", "informal", "protocol")
_TONE = {"v": "formal"}


def set_tone(tone):
    _TONE["v"] = tone if tone in TONES else "formal"


def current_tone():
    return _TONE["v"]


_G_DE = {
    "formal": dict(
        click="Klicken Sie{loc} auf {t}.", click_none="Klicken Sie{loc} an die markierte Stelle.",
        click_field="Klicken Sie in das Feld {t}.", select="Wählen Sie {t}.", menu="Wählen Sie im Menü {t}.",
        tab="Wechseln Sie zur Registerkarte {t}.", check="Klicken Sie auf das Kontrollkästchen {t}.",
        option="Wählen Sie die Option {t}.",
        double="Doppelklicken Sie{loc} auf {t}.", double_none="Doppelklicken Sie{loc} an die markierte Stelle.",
        right="Klicken Sie{loc} mit der rechten Maustaste auf {t}.",
        right_none="Klicken Sie{loc} mit der rechten Maustaste an die markierte Stelle.",
        right_menu="Klicken Sie{loc} mit der rechten Maustaste auf {t} und wählen Sie {m}.",
        middle="Klicken Sie{loc} mit der mittleren Maustaste auf {t}.",
        middle_none="Klicken Sie{loc} mit der mittleren Maustaste an die markierte Stelle.",
        opens=" Es öffnet sich {w}.",
        drag="Ziehen Sie {a} auf {b}.", mark="Markieren Sie den gezeigten Text.",
        type="Geben Sie {text} in {f} ein", type_nf="Geben Sie {text} ein",
        type_pw="Geben Sie Ihr Passwort in {f} ein", type_pw_nf="Geben Sie Ihr Passwort ein",
        type_hidden="Geben Sie den gewünschten Text in {f} ein", type_hidden_nf="Geben Sie den gewünschten Text ein",
        enter=" und bestätigen Sie mit {k}", tab_next=" und wechseln Sie mit {k} zum nächsten Feld",
        key="Drücken Sie {k}.", key_n="Drücken Sie {n}-mal {k}.",
        scroll_down="Scrollen Sie{i} nach unten.", scroll_up="Scrollen Sie{i} nach oben.",
        scroll_right="Scrollen Sie{i} nach rechts.", scroll_left="Scrollen Sie{i} nach links.",
        shot="So sieht die Ansicht jetzt aus.",
    ),
    "informal": dict(
        click="Klicke{loc} auf {t}.", click_none="Klicke{loc} an die markierte Stelle.",
        click_field="Klicke in das Feld {t}.", select="Wähle {t}.", menu="Wähle im Menü {t}.",
        tab="Wechsle zur Registerkarte {t}.", check="Klicke auf das Kontrollkästchen {t}.",
        option="Wähle die Option {t}.",
        double="Doppelklicke{loc} auf {t}.", double_none="Doppelklicke{loc} an die markierte Stelle.",
        right="Klicke{loc} mit der rechten Maustaste auf {t}.",
        right_none="Klicke{loc} mit der rechten Maustaste an die markierte Stelle.",
        right_menu="Klicke{loc} mit der rechten Maustaste auf {t} und wähle {m}.",
        middle="Klicke{loc} mit der mittleren Maustaste auf {t}.",
        middle_none="Klicke{loc} mit der mittleren Maustaste an die markierte Stelle.",
        opens=" Es öffnet sich {w}.",
        drag="Zieh {a} auf {b}.", mark="Markiere den gezeigten Text.",
        type="Gib {text} in {f} ein", type_nf="Gib {text} ein",
        type_pw="Gib dein Passwort in {f} ein", type_pw_nf="Gib dein Passwort ein",
        type_hidden="Gib den gewünschten Text in {f} ein", type_hidden_nf="Gib den gewünschten Text ein",
        enter=" und bestätige mit {k}", tab_next=" und wechsle mit {k} zum nächsten Feld",
        key="Drück {k}.", key_n="Drück {n}-mal {k}.",
        scroll_down="Scrolle{i} nach unten.", scroll_up="Scrolle{i} nach oben.",
        scroll_right="Scrolle{i} nach rechts.", scroll_left="Scrolle{i} nach links.",
        shot="So sieht die Ansicht jetzt aus.",
    ),
}
_G_EN = dict(
    click="Click {t}{loc}.", click_none="Click the highlighted spot{loc}.",
    click_field="Click into the {t} field.", select="Select {t}.", menu="Choose {t} from the menu.",
    tab="Switch to the {t} tab.", check="Click the {t} checkbox.", option="Select the {t} option.",
    double="Double-click {t}{loc}.", double_none="Double-click the highlighted spot{loc}.",
    right="Right-click {t}{loc}.", right_none="Right-click the highlighted spot{loc}.",
    right_menu="Right-click {t}{loc} and choose {m}.",
    middle="Middle-click {t}{loc}.", middle_none="Middle-click the highlighted spot{loc}.",
    opens=" {w} opens.",
    drag="Drag {a} to {b}.", mark="Select the text shown.",
    type="Type {text} into {f}", type_nf="Type {text}",
    type_pw="Enter your password in {f}", type_pw_nf="Enter your password",
    type_hidden="Enter the required text in {f}", type_hidden_nf="Enter the required text",
    enter=" and press {k}", tab_next=" and press {k} to move to the next field",
    key="Press {k}.", key_n="Press {k} {n} times.",
    scroll_down="Scroll down{i}.", scroll_up="Scroll up{i}.", scroll_right="Scroll right{i}.",
    scroll_left="Scroll left{i}.",
    shot="This is what the view looks like now.",
)
_G_RO = {
    "formal": dict(
        click="Faceți clic pe {t}{loc}.", click_none="Faceți clic pe locul marcat{loc}.",
        click_field="Faceți clic în câmpul {t}.", select="Selectați {t}.", menu="Alegeți din meniu {t}.",
        tab="Treceți la fila {t}.", check="Faceți clic pe caseta de selectare {t}.",
        option="Selectați opțiunea {t}.",
        double="Faceți dublu clic pe {t}{loc}.", double_none="Faceți dublu clic pe locul marcat{loc}.",
        right="Faceți clic dreapta pe {t}{loc}.", right_none="Faceți clic dreapta pe locul marcat{loc}.",
        right_menu="Faceți clic dreapta pe {t}{loc} și alegeți {m}.",
        middle="Faceți clic cu butonul din mijloc pe {t}{loc}.",
        middle_none="Faceți clic cu butonul din mijloc pe locul marcat{loc}.",
        opens=" Se deschide {w}.",
        drag="Trageți {a} pe {b}.", mark="Selectați textul indicat.",
        type="Introduceți {text} în {f}", type_nf="Introduceți {text}",
        type_pw="Introduceți parola în {f}", type_pw_nf="Introduceți parola",
        type_hidden="Introduceți textul dorit în {f}", type_hidden_nf="Introduceți textul dorit",
        enter=" și confirmați cu {k}", tab_next=" și treceți cu {k} la câmpul următor",
        key="Apăsați {k}.", key_n="Apăsați {k} de {n} ori.",
        scroll_down="Derulați în jos{i}.", scroll_up="Derulați în sus{i}.",
        scroll_right="Derulați la dreapta{i}.", scroll_left="Derulați la stânga{i}.",
        shot="Așa arată acum ecranul.",
    ),
    "informal": dict(
        click="Fă clic pe {t}{loc}.", click_none="Fă clic pe locul marcat{loc}.",
        click_field="Fă clic în câmpul {t}.", select="Selectează {t}.", menu="Alege din meniu {t}.",
        tab="Treci la fila {t}.", check="Fă clic pe caseta de selectare {t}.", option="Selectează opțiunea {t}.",
        double="Fă dublu clic pe {t}{loc}.", double_none="Fă dublu clic pe locul marcat{loc}.",
        right="Fă clic dreapta pe {t}{loc}.", right_none="Fă clic dreapta pe locul marcat{loc}.",
        right_menu="Fă clic dreapta pe {t}{loc} și alege {m}.",
        middle="Fă clic cu butonul din mijloc pe {t}{loc}.",
        middle_none="Fă clic cu butonul din mijloc pe locul marcat{loc}.",
        opens=" Se deschide {w}.",
        drag="Trage {a} pe {b}.", mark="Selectează textul indicat.",
        type="Introdu {text} în {f}", type_nf="Introdu {text}",
        type_pw="Introdu parola în {f}", type_pw_nf="Introdu parola",
        type_hidden="Introdu textul dorit în {f}", type_hidden_nf="Introdu textul dorit",
        enter=" și confirmă cu {k}", tab_next=" și treci cu {k} la câmpul următor",
        key="Apasă {k}.", key_n="Apasă {k} de {n} ori.",
        scroll_down="Derulează în jos{i}.", scroll_up="Derulează în sus{i}.",
        scroll_right="Derulează la dreapta{i}.", scroll_left="Derulează la stânga{i}.",
        shot="Așa arată acum ecranul.",
    ),
}
_G_LOC = {"de": {"taskbar": " in der Taskleiste", "desktop": " auf dem Desktop"},
          "en": {"taskbar": " on the taskbar", "desktop": " on the desktop"},
          "ro": {"taskbar": " în bara de activități", "desktop": " pe desktop"}}
_G_IN = {"de": " in {t}", "en": " in {t}", "ro": " în {t}"}
_G_PLACE = {"de": ("Seite {p}", "Fenster {w}"), "en": ("Page {p}", "Window {w}"), "ro": ("Pagina {p}", "Fereastra {w}")}
MENU_SEP = " › "


def guide_texts(lang, tone):
    if lang == "en":
        return _G_EN
    return (_G_DE if lang == "de" else _G_RO)["informal" if tone == "informal" else "formal"]


def place_label(win, lang):
    """Seite bzw. Fenster für die Detailzeile (im Anleitungston steht es nicht im Satz)."""
    if not win or win.get("kind") in ("taskbar", "desktop"):
        return None
    pg, wn = _G_PLACE[lang]
    if win.get("page"):
        return pg.format(p=q(win["page"], lang)) + (f" ({win['host']})" if win.get("host") else "")
    name = win.get("title")
    return wn.format(w=q(name, lang)) if name else None


def describe_guide(step, lang, tone):
    G = guide_texts(lang, tone)
    kind = step["kind"]
    win = step.get("win") or {}
    loc = _G_LOC[lang].get(win.get("kind"), "")
    el = step.get("el") or {}
    name, typ = el.get("name"), el.get("type", "")
    t = q(name, lang) if name else None
    keyfmt = lambda k: f"[{display_key(k, lang)}]"
    if kind == "shot":
        return G["shot"]
    if kind in ("click", "double", "right", "middle"):
        opens = G["opens"].format(w=q(step["opens"], lang)) if step.get("opens") else ""
        if kind == "right" and step.get("menu"):
            m = q(MENU_SEP.join(step["menu"]), lang)
            return G["right_menu"].format(t=t or q("…", lang), m=m, loc=loc) + opens
        if kind == "click" and t:
            if typ in ("MenuItem", "MenuPath"):
                return G["menu" if typ == "MenuItem" else "select"].format(t=t) + opens
            if typ in ("ListItem", "TreeItem", "DataItem", "ComboBox"):
                return G["select"].format(t=t) + opens
            if typ == "TabItem":
                return G["tab"].format(t=t) + opens
            if typ == "CheckBox":
                return G["check"].format(t=t) + opens
            if typ == "RadioButton":
                return G["option"].format(t=t) + opens
            if typ in ("Edit", "Document"):
                return G["click_field"].format(t=t) + opens
        if t:
            return G[kind].format(t=t, loc=loc) + opens
        return G[kind + "_none"].format(loc=loc) + opens
    nm = lambda e: q(e["name"], lang) if e and e.get("name") else target_phrase(e, lang)
    if kind == "drag" and step.get("mark"):
        return G["mark"]
    if kind == "drag":
        a = nm(step.get("el")) or q("…", lang)
        b = nm(step.get("el2")) or q("…", lang)
        return G["drag"].format(a=a, b=b)
    if kind == "type":
        f = t
        if step.get("password"):
            s = G["type_pw" if f else "type_pw_nf"].format(f=f)
        elif step.get("text") is None:
            s = G["type_hidden" if f else "type_hidden_nf"].format(f=f)
        else:
            s = G["type" if f else "type_nf"].format(text=q(clean_text(step["text"], 200), lang), f=f)
        if step.get("confirm") == "enter":
            s += G["enter"].format(k=keyfmt("enter"))
        elif step.get("confirm") == "tab":
            s += G["tab_next"].format(k=keyfmt("tab"))
        return s + "."
    if kind == "key":
        keys = " + ".join(keyfmt(k) for k in step["keys"])
        n = step.get("count", 1)
        return G["key_n"].format(k=keys, n=n) if n > 1 else G["key"].format(k=keys)
    if kind == "scroll":
        tgt = nm(step.get("el"))
        i = _G_IN[lang].format(t=tgt) if tgt else ""
        return G["scroll_" + step.get("dir", "down")].format(i=i)
    return kind

def describe(step, lang, tone=None):
    c = custom_text(step, lang)
    if c:
        return c
    T = DOC[lang]
    kind = step["kind"]
    if kind == "note":
        return step.get("note", "")
    if kind == "section":
        return step.get("title", "")
    tone = tone or current_tone()
    if tone != "protocol":
        return describe_guide(step, lang, tone)
    win = window_phrase(step.get("win"), lang)
    if kind == "shot":
        return T["shot"] + win
    if kind in ("click", "double", "right", "middle"):
        verb = T["act_" + kind]
        tgt = target_phrase(step.get("el"), lang)
        opens = T["opens"].format(w=q(step["opens"], lang)) if step.get("opens") else ""
        if tgt and kind == "right" and step.get("menu"):
            return f"{verb}{T['on']}{tgt}{win}{T['menu_then'].format(m=q(MENU_SEP.join(step['menu']), lang))}{opens}"
        if tgt:
            return f"{verb}{T['on']}{tgt}{win}{opens}"
        if win:
            return verb + win + opens
        return verb + T["at_pos"].format(x=step["x"], y=step["y"]) + opens
    if kind == "drag" and step.get("mark"):
        return T["mark"] + win
    if kind == "drag":
        a = target_phrase(step.get("el"), lang) or T["pos"].format(x=step["x"], y=step["y"])
        b = target_phrase(step.get("el2"), lang) or T["pos"].format(x=step["x2"], y=step["y2"])
        return T["drag"].format(a=a, b=b) + win
    if kind == "type":
        if step.get("password"):
            s = T["type_pw"]
        elif step.get("text") is None:
            s = T["type_hidden"].format(n=step.get("n", 0))
        else:
            s = T["type_text"].format(text=q(clean_text(step["text"], 200), lang))
        tgt = target_phrase(step.get("el"), lang)
        if tgt:
            s += T["into"] + tgt
        s += win
        if step.get("confirm") in ("enter", "tab"):
            s += T["confirm_" + step["confirm"]].format(k=f"[{display_key(step['confirm'], lang)}]")
        return s
    if kind == "key":
        keys = " + ".join(f"[{display_key(k, lang)}]" for k in step["keys"])
        s = (T["combo"] if len(step["keys"]) > 1 else T["key"]).format(k=keys)
        if step.get("count", 1) > 1:
            s += f" ({step['count']}×)"
        return s + win
    if kind == "scroll":
        s = T["scroll_" + step.get("dir", "down")]
        tgt = target_phrase(step.get("el"), lang)
        if tgt:
            s += T["in_el"] + tgt
        return s + win
    return kind



# ── Automatiken nach der Aufnahme ───────────────────────────────────────

def merge_menus(steps):
    """Menü-Klickfolgen zusammenfassen: „Datei“ → „Speichern unter“ wird ein Schritt
    („Datei › Speichern unter“); ein Rechtsklick mit anschließender Menüauswahl ebenso."""
    out, i = [], 0
    while i < len(steps):
        s = steps[i]
        proc = (s.get("win") or {}).get("proc")
        last_t, chain, j = s.get("_t", s["t"]), [], i + 1
        while j < len(steps):
            n = steps[j]
            el = n.get("el") or {}
            if (n["kind"] == "click" and el.get("type") == "MenuItem" and el.get("name") and not n.get("custom")
                    and n["t"] - last_t < 8 and (n.get("win") or {}).get("proc") == proc):
                chain.append(n)
                last_t = n.get("_t", n["t"])
                j += 1
            else:
                break
        el0 = s.get("el") or {}
        if chain and s["kind"] == "right" and not s.get("custom"):
            last = chain[-1]
            m = dict(s, menu=[c["el"]["name"] for c in chain], _t=last.get("_t", last["t"]))
            for k in ("img", "click", "pt", "zoom", "redact", "loupe"):
                if k in last:
                    m[k] = last[k]
                else:
                    m.pop(k, None)
            out.append(m)
            i = j
            continue
        if chain and s["kind"] == "click" and el0.get("type") == "MenuItem" and el0.get("name") \
                and not s.get("custom"):
            m = dict(chain[-1])
            m["el"] = {"name": MENU_SEP.join([el0["name"]] + [c["el"]["name"] for c in chain]), "type": "MenuPath"}
            m["t"] = s["t"]
            out.append(m)
            i = j
            continue
        out.append(s)
        i += 1
    return out


def auto_zoom_box(w, h, focus, rect=None, end=None):
    """Ausschnitt um die Klickstelle für große Fenster (gespeicherte Bildkoordinaten) – oder None."""
    if w < 1200 or not focus:
        return None
    zw = max(960, round(w * 0.6))
    zh = round(zw * 10 / 16)
    if zw >= w * 0.9 or zh >= h * 0.9:
        return None
    xs, ys = [focus[0]], [focus[1]]
    for r in (rect,):
        if r:
            xs += [r[0], r[2]]
            ys += [r[1], r[3]]
    if end:
        xs.append(end[0])
        ys.append(end[1])
    if max(xs) - min(xs) > zw * 0.9 or max(ys) - min(ys) > zh * 0.9:
        return None
    cx, cy = (min(xs) + max(xs)) / 2, (min(ys) + max(ys)) / 2
    l = round(min(max(cx - zw / 2, 0), w - zw))
    t = round(min(max(cy - zh / 2, 0), h - zh))
    return [l, t, l + zw, t + zh]


def suggest_title(steps, lang):
    """Titelvorschlag aus der häufigsten Seite bzw. dem häufigsten Fenster und dem Programm."""
    from collections import Counter
    cnt, app_of = Counter(), {}
    for s in steps:
        w = s.get("win") or {}
        if s["kind"] == "section" or w.get("kind") not in ("window", None) or not (w.get("page") or w.get("title")):
            continue
        page = w.get("page") or w.get("title")
        cnt[page] += 1
        app_of.setdefault(page, w.get("host") or "")
    if not cnt:
        return None
    page = cnt.most_common(1)[0][0]
    app = app_of.get(page)
    return clean_text(f"{page} ({app})" if app else page, 80)


SENSITIVE_PATTERNS = (
    re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+"),                                  # E-Mail
    re.compile(r"\b[A-Z]{2}\d{2}(?: ?[A-Z0-9]{4}){2,7}(?: ?[A-Z0-9]{1,4})?\b"),    # IBAN
    re.compile(r"(?<![\w.])(?:\+|00)\d[\d /().-]{7,}\d"),                           # internationale Telefonnummer
    re.compile(r"(?<![\w.])0\d{2,5}[ /-]\d[\d /-]{4,}\d"),                          # nationale Telefonnummer
    re.compile(r"\b(?:\d[ -]?){13,19}\b"),                                          # Kartennummer (Luhn-Prüfung)
)


def _luhn_ok(digits):
    total, alt = 0, False
    for ch in reversed(digits):
        d = int(ch)
        if alt:
            d = d * 2 - 9 if d > 4 else d * 2
        total += d
        alt = not alt
    return total % 10 == 0


def ocr_lines(img):
    """Texterkennung von Windows (Windows.Media.Ocr): [[(Wort, (l, t, r, b)), …], …] je Zeile."""
    import asyncio
    from winrt.windows.media.ocr import OcrEngine
    from winrt.windows.graphics.imaging import BitmapDecoder
    from winrt.windows.storage.streams import InMemoryRandomAccessStream, DataWriter

    async def run():
        engine = OcrEngine.try_create_from_user_profile_languages()
        if engine is None:
            return []
        buf = io.BytesIO()
        img.save(buf, "PNG")
        stream = InMemoryRandomAccessStream()
        writer = DataWriter(stream)
        try:
            writer.write_bytes(buf.getvalue())
        except TypeError:
            writer.write_bytes(list(buf.getvalue()))
        await writer.store_async()
        writer.detach_stream()
        stream.seek(0)
        decoder = await BitmapDecoder.create_async(stream)
        bitmap = await decoder.get_software_bitmap_async()
        result = await engine.recognize_async(bitmap)
        out = []
        for line in result.lines:
            words = []
            for w in line.words:
                r = w.bounding_rect
                words.append((w.text, (r.x, r.y, r.x + r.width, r.y + r.height)))
            out.append(words)
        return out
    return asyncio.run(run())


def find_sensitive(lines):
    """Bereiche mit E-Mail-Adressen, Telefonnummern, IBANs und Kartennummern (aus ocr_lines)."""
    boxes = []
    for words in lines:
        text, spans, pos = "", [], 0
        for w, r in words:
            if text:
                text += " "
                pos += 1
            spans.append((pos, pos + len(w), r))
            text += w
            pos += len(w)
        for pat in SENSITIVE_PATTERNS:
            for m in pat.finditer(text):
                val = m.group(0)
                digits = re.sub(r"\D", "", val)
                if pat is SENSITIVE_PATTERNS[4] and not _luhn_ok(digits):
                    continue
                if pat in (SENSITIVE_PATTERNS[2], SENSITIVE_PATTERNS[3]) and len(digits) < 8:
                    continue
                hit = [r for a, b, r in spans if a < m.end() and b > m.start()]
                if hit:
                    l, t = min(h[0] for h in hit), min(h[1] for h in hit)
                    rr, bb = max(h[2] for h in hit), max(h[3] for h in hit)
                    box = [round(l - 3), round(t - 3), round(rr + 3), round(bb + 3)]
                    if box not in boxes:
                        boxes.append(box)
    inside = lambda a, b: a is not b and a[0] >= b[0] and a[1] >= b[1] and a[2] <= b[2] and a[3] <= b[3]
    return [b for b in boxes if not any(inside(b, o) for o in boxes)]


def clean_steps(steps):
    """Leerlauf-Klicks aussortieren: Klicks ohne erkennbares Ziel (nur zum Aktivieren eines Fensters)
    und direkte Wiederholungen desselben Klicks. Doppelklicks, Rechtsklicks usw. bleiben immer.
    Gibt (behaltene Schritte, aussortierte Schritte) zurück."""
    kept, trash = [], []
    for i, s in enumerate(steps):
        if s["kind"] == "click" and not s.get("custom") and not s.get("opens"):
            win = s.get("win") or {}
            no_target = target_phrase(s.get("el"), "de") is None and win.get("kind") == "window"
            prev = kept[-1] if kept else None
            repeat = (prev is not None and prev["kind"] == "click" and prev.get("el") == s.get("el")
                      and (prev.get("win") or {}).get("hwnd") == win.get("hwnd") and s["t"] - prev.get("_t", 0) < 3)
            if no_target or repeat:
                trash.append(dict(s, _orig=i))
                continue
        kept.append(s)
    return kept, trash


def step_details(step, lang, place=True):
    T = DOC[lang]
    parts = [dt.datetime.fromtimestamp(step["t"]).strftime("%H:%M:%S")]
    if step["kind"] == "note":
        parts.insert(0, T["note"])
    elif place and current_tone() != "protocol":
        pl = place_label(step.get("win"), lang)
        if pl:
            parts.append(pl)
    proc = (step.get("win") or {}).get("proc")
    if proc:
        parts.append(f"{T['program']}: {proc}")
    return "  ·  ".join(parts)


def doc_items(steps):
    """(Nummer, Schritt) für den Export – Abschnitte haben keine Nummer."""
    n, out = 0, []
    for s in steps:
        if s["kind"] == "section":
            out.append((None, s))
        else:
            n += 1
            out.append((n, s))
    return out


def show_image(step):
    """Erscheint das Bild dieses Schritts im Dokument? (pro Schritt in der Arbeitsfläche umschaltbar)"""
    return step["kind"] != "section" and step.get("show_img", True) is not False


def step_keys(step, lang):
    """Tasten eines Tastenschritts als Beschriftungen, z. B. ["Strg", "S"]."""
    return [display_key(k, lang) for k in step.get("keys", [])] if step["kind"] == "key" else []


QM_FIELDS = ("docno", "rev", "author", "checker", "released")


def qm_rows(doc, lang):
    T = DOC[lang]
    qm = (doc or {}).get("qm") or {}
    return [(T["qm_" + k], qm[k].strip()) for k in QM_FIELDS if (qm.get(k) or "").strip()]


def legend_html(step, lang, color, premium=False):
    """Legende zu den Nummern-Markierungen (HTML)."""
    items = legend_items(step, lang)
    if not items:
        return ""
    e = htmllib.escape
    on = "#1F1F23" if is_light(color) else "#FFFFFF"
    rows = "".join(
        f'<div style="display:flex;gap:10px;align-items:flex-start;margin:6px 0">'
        f'<span style="flex:0 0 24px;height:24px;border-radius:12px;background:{rgb_to_hex(color)};color:{on};'
        f'font-weight:700;font-size:13px;display:flex;align-items:center;justify-content:center">{n}</span>'
        f'<span style="line-height:24px">{e(t)}</span></div>' for n, t in items)
    return f'<div class="legend" style="margin:{14 if premium else 10}px 4px 0">{rows}</div>'


def pdf_legend(pdf, font, txt, step, lang, x, y, w, color, size=9.5):
    """Legende zu den Nummern-Markierungen (PDF). Gibt die Höhe zurück."""
    items = legend_items(step, lang)
    y0 = y
    for n, t in items:
        pdf.set_fill_color(*color)
        pdf.ellipse(x, y, 5.6, 5.6, style="F")
        pdf.set_font(font, "B", 7.5)
        pdf.set_text_color(*((31, 31, 35) if is_light(color) else (255, 255, 255)))
        pdf.set_xy(x, y + 0.1)
        pdf.cell(5.6, 5.4, str(n), align="C")
        pdf.set_font(font, "", size)
        pdf.set_text_color(40, 40, 46)
        pdf.set_xy(x + 8, y + 0.4)
        pdf.multi_cell(w - 8, 4.8, txt(t))
        y = max(pdf.get_y(), y + 5.6) + 1.6
    return y - y0


def legend_height(step, lang):
    return 7.6 * len(legend_items(step, lang))


def kbdify_html(escaped):
    """[Strg] → <kbd>Strg</kbd> (Text ist bereits HTML-escaped)."""
    return re.sub(r"\[([^\[\]]{1,24})\]", r"<kbd>\1</kbd>", escaped)


def keycaps_image(labels, count=1, height=72, dark=False):
    """Tastenkappen als Bild (für Vorschaubilder, GIF und PowerPoint)."""
    from PIL import ImageFont
    fp = bold_font_path()
    font = ImageFont.truetype(fp, int(height * 0.36)) if fp else ImageFont.load_default(int(height * 0.36))
    pad, gap, plus = int(height * 0.32), int(height * 0.18), int(height * 0.45)
    widths = [max(height, int(font.getlength(l)) + 2 * pad) for l in labels]
    extra = int(font.getlength(f"{count}×")) + gap * 2 if count > 1 else 0
    W = sum(widths) + (len(labels) - 1) * (plus + 2 * gap) + extra + 8
    img = Image.new("RGBA", (W, height + 10), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    x = 4
    face, edge, txt = ((60, 60, 66), (32, 32, 36), (240, 240, 244)) if dark else \
        ((252, 252, 253), (200, 200, 208), (31, 31, 35))
    for i, (lab, w) in enumerate(zip(labels, widths)):
        if i:
            d.text((x + gap + plus / 2, height / 2), "+", font=font, fill=(130, 130, 140), anchor="mm")
            x += plus + 2 * gap
        d.rounded_rectangle([x, 6, x + w, height + 6], radius=height // 6, fill=edge)
        d.rounded_rectangle([x, 0, x + w, height], radius=height // 6, fill=face, outline=edge, width=2)
        d.text((x + w / 2, height / 2), lab, font=font, fill=txt, anchor="mm")
        x += w
    if count > 1:
        d.text((x + gap, height / 2), f"{count}×", font=font, fill=(130, 130, 140), anchor="lm")
    return img


def _logo_size(path, max_w, max_h):
    with Image.open(path) as im:
        w, h = im.size
    f = min(max_w / w, max_h / h)
    return w * f, h * f


# ════════════════════════════════════════════════════════════════════════
#  Export: HTML
# ════════════════════════════════════════════════════════════════════════

CSS_MODERN = """
*{box-sizing:border-box}
body{font-family:"Segoe UI",system-ui,-apple-system,Arial,sans-serif;margin:0;background:#F4F4F6;color:#1F1F23}
header{background:linear-gradient(135deg,%A% 0%,%A2% 100%);color:%ON%;padding:44px 0 72px}
.wrap{max-width:1040px;margin:0 auto;padding:0 28px}
header .wrap{display:flex;justify-content:space-between;align-items:flex-start;gap:24px}
header .logo{max-height:64px;max-width:220px;background:rgba(255,255,255,.92);border-radius:10px;padding:8px 12px}
header .tag{display:inline-block;background:rgba(255,255,255,.18);border-radius:99px;padding:4px 12px;
  font-size:12px;letter-spacing:.08em;text-transform:uppercase;margin-bottom:14px}
header h1{margin:0 0 12px;font-size:32px;font-weight:700;letter-spacing:-.01em}
header p{margin:3px 0;font-size:13.5px;color:%ONM%}
main{margin-top:-44px;padding-bottom:40px}
.card{background:#fff;border-radius:14px;box-shadow:0 1px 2px rgba(20,20,24,.06),0 6px 20px rgba(20,20,24,.06)}
nav.card{padding:22px 28px;margin-bottom:26px}
nav h2{margin:0 0 10px;font-size:13px;text-transform:uppercase;letter-spacing:.08em;color:#6E6E78}
nav ol{margin:0;padding:0;list-style:none;counter-reset:s;columns:2;column-gap:32px}
nav li{counter-increment:s;margin:5px 0;font-size:14px;break-inside:avoid;display:flex;gap:10px}
nav li::before{content:counter(s);flex:none;width:22px;height:22px;border-radius:50%;background:%AS%;
  color:%AI%;font-size:11.5px;font-weight:700;display:flex;align-items:center;justify-content:center;margin-top:1px}
nav li.note::before{background:#FDF1D8;color:#B7790B}
nav a{color:#1F1F23;text-decoration:none} nav a:hover{color:%AI%}
.step{padding:22px 28px 26px;margin-bottom:22px}
.step.note{border-left:5px solid #E8A317}
.head{display:flex;gap:16px;align-items:flex-start;margin-bottom:16px}
.num{flex:none;width:40px;height:40px;border-radius:50%;background:%A%;color:%ON%;font-weight:700;
  font-size:16px;display:flex;align-items:center;justify-content:center;box-shadow:0 4px 12px rgba(%AR%,.35)}
.note .num{background:#E8A317;color:#fff;box-shadow:0 4px 12px rgba(232,163,23,.35)}
.desc{font-size:17px;font-weight:600;margin:1px 0 4px;line-height:1.35;white-space:pre-line}
.det{font-size:12.5px;color:#6E6E78;margin:0}
.shot{text-align:center;padding:4px 0 10px}
.shot img{display:inline-block;max-width:100%;border-radius:12px;cursor:zoom-in;
  box-shadow:0 1px 2px rgba(20,20,24,.08),0 14px 34px rgba(20,20,24,.14)}
img.zoom{position:fixed;inset:0;margin:auto;width:auto!important;max-width:96vw;max-height:94vh;z-index:9;
  cursor:zoom-out;border-radius:8px;box-shadow:0 0 0 100vmax rgba(10,14,24,.82)}
footer{text-align:center;color:#8C8C96;font-size:12px;padding:10px 0 34px}
nav li.sec{counter-increment:none;font-weight:700;margin-top:10px;color:%AI%;font-size:12.5px;text-transform:uppercase;
  letter-spacing:.06em}
nav li.sec::before{display:none}
h2.sec{font-size:15px;text-transform:uppercase;letter-spacing:.08em;color:%AI%;margin:34px 4px 14px;display:flex;
  align-items:center;gap:12px}
h2.sec::after{content:"";flex:1;height:2px;background:%AS%}
.qm{padding:14px 28px;margin-bottom:18px;display:flex;flex-wrap:wrap;gap:8px 34px;font-size:13px}
.qm b{display:block;font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:#8C8C96;font-weight:700}
.txt{padding:22px 28px;margin-bottom:22px;line-height:1.55;white-space:pre-line}
.txt h2{margin:0 0 8px;font-size:13px;text-transform:uppercase;letter-spacing:.08em;color:#6E6E78;white-space:normal}
kbd{display:inline-block;font:600 .86em "Segoe UI",system-ui,sans-serif;padding:1px 8px;border-radius:6px;
  background:#fff;border:1px solid #CFCFD6;box-shadow:0 2px 0 #CFCFD6;color:#1F1F23;margin:0 1px}
.keys{display:flex;align-items:center;gap:8px;flex-wrap:wrap;padding:6px 0 2px 56px}
.keys kbd{font-size:17px;padding:8px 16px;border-radius:9px;box-shadow:0 3px 0 #CFCFD6}
.keys span{color:#8C8C96;font-weight:700}
@media(max-width:760px){nav ol{columns:1}}
@media print{body{background:#fff}header{padding:24px 0}main{margin-top:0}.card{box-shadow:none;border:1px solid #E4E4E8}
  nav{display:none}.step{break-inside:avoid}}
"""

CSS_SIMPLE = """
body{font-family:Arial,Helvetica,sans-serif;margin:0;background:#fff;color:#111}
.wrap{max-width:960px;margin:0 auto;padding:0 24px}
header{padding:28px 0 8px;border-bottom:2px solid #111;margin-bottom:20px}
header .wrap{display:flex;justify-content:space-between;align-items:flex-start;gap:24px}
header .logo{max-height:56px;max-width:200px}
header .tag{display:none}
header h1{margin:0 0 8px;font-size:26px}
header p{margin:2px 0;font-size:13px;color:#555}
nav h2{font-size:16px;margin:0 0 6px}
nav ol{margin:0 0 24px;padding-left:22px} nav li{margin:3px 0;font-size:14px}
nav a{color:#111}
.step{padding:16px 0 22px;border-top:1px solid #ccc}
.num{font-weight:bold;font-size:14px;margin-bottom:4px}
.desc{font-size:15px;margin:0 0 3px;white-space:pre-line}
.note .desc{border-left:3px solid #111;padding-left:10px;font-style:italic}
.det{font-size:12px;color:#666;margin:0 0 10px}
.shot img{display:block;max-width:100%;border:1px solid #999;cursor:zoom-in}
img.zoom{position:fixed;inset:0;margin:auto;max-width:96vw;max-height:94vh;z-index:9;cursor:zoom-out;
  box-shadow:0 0 0 100vmax rgba(0,0,0,.8)}
footer{color:#777;font-size:12px;padding:14px 0 30px;border-top:1px solid #ccc;margin-top:10px}
nav li.sec{list-style:none;font-weight:bold;margin:10px 0 4px -22px}
h2.sec{font-size:18px;margin:26px 0 4px;padding-bottom:4px;border-bottom:2px solid #111}
.qm{margin:0 0 16px;border-collapse:collapse;font-size:13px}
.qm td{border:1px solid #999;padding:4px 10px}.qm td:first-child{font-weight:bold;background:#f2f2f2}
.txt{margin:0 0 18px;line-height:1.5;white-space:pre-line}.txt h2{font-size:16px;margin:0 0 4px;white-space:normal}
kbd{font-family:inherit;border:1px solid #888;border-radius:4px;padding:0 5px;background:#f5f5f5}
.keys{padding:4px 0}.keys kbd{font-size:15px;padding:3px 10px}
@media print{nav{display:none}.step{break-inside:avoid}}
"""


def export_html(path, steps, title, lang, style, brand=None, doc=None):
    brand = brand or brand_of()
    doc = doc or empty_doc()
    if style == "premium":
        return export_html_premium(path, steps, title, lang, brand, doc)
    T = DOC[lang]
    e = htmllib.escape
    modern = style == "modern"
    c = brand["color"]
    css = CSS_MODERN if modern else CSS_SIMPLE
    for k, v in (("%AI%", rgb_to_hex(brand["ink"])), ("%A2%", rgb_to_hex(brand["dark"])),
                 ("%AS%", rgb_to_hex(brand["soft"])), ("%AR%", "%d,%d,%d" % c),
                 ("%ONM%", rgb_to_hex(brand["on_muted"])), ("%ON%", rgb_to_hex(brand["on"])), ("%A%", rgb_to_hex(c))):
        css = css.replace(k, v)
    card = " card" if modern else ""
    logo = ""
    if brand.get("logo"):
        with open(brand["logo"], "rb") as f:
            logo = f'<img class="logo" alt="" src="data:image/png;base64,{base64.b64encode(f.read()).decode()}">'
    out = [f'<!DOCTYPE html><html lang="{lang}"><head><meta charset="utf-8">'
           f'<meta name="viewport" content="width=device-width,initial-scale=1">'
           f"<title>{e(title)}</title><style>{css}</style></head><body>",
           f'<header><div class="wrap"><div><div class="tag">{e(T["guide"])}</div><h1>{e(title)}</h1>']
    out.append(f"</div>{logo}</div></header><main class=\"wrap\">")
    rows = qm_rows(doc, lang)
    if rows:
        if modern:
            out.append('<div class="qm card">' + "".join(f"<div><b>{e(k)}</b>{e(v)}</div>" for k, v in rows) + "</div>")
        else:
            out.append('<table class="qm">' + "".join(f"<tr><td>{e(k)}</td><td>{e(v)}</td></tr>" for k, v in rows)
                       + "</table>")
    if doc.get("intro", "").strip():
        out.append(f'<section class="txt{card}"><h2>{e(T["intro_hdr"])}</h2>{e(doc["intro"].strip())}</section>')
    items = doc_items(steps)
    out.append(f'<nav class="card"><h2>{e(T["overview"])}</h2><ol>')
    for n, s in items:
        if n is None:
            out.append(f'<li class="sec">{e(describe(s, lang))}</li>')
        else:
            out.append(f'<li{" class=note" if s["kind"] == "note" else ""}><a href="#s{n}">'
                       f'{kbdify_html(e(clean_text(describe(s, lang), 160)))}</a></li>')
    out.append("</ol></nav>")
    for n, s in items:
        if n is None:
            out.append(f'<h2 class="sec">{e(describe(s, lang))}</h2>')
            continue
        label = e(T["step"].format(n=n))
        note = " note" if s["kind"] == "note" else ""
        if show_image(s):
            data, *_ = doc_image(s, style, brand, False, n)
            b64 = base64.b64encode(data).decode("ascii")
            img = (f'<div class="shot"><img alt="{label}" src="data:image/jpeg;base64,{b64}" '
                   f"onclick=\"this.classList.toggle('zoom')\"></div>") + legend_html(s, lang, brand["color"])
        elif step_keys(s, lang):
            caps = "<span>+</span>".join(f"<kbd>{e(k)}</kbd>" for k in step_keys(s, lang))
            img = f'<div class="keys">{caps}' + (f"<span>{s['count']}×</span>" if s.get("count", 1) > 1 else "") \
                  + "</div>"
        else:
            img = ""
        desc = (f'<p class="desc">{kbdify_html(e(describe(s, lang)))}</p>'
                f'<p class="det">{e(step_details(s, lang))}</p>')
        if modern:
            out.append(f'<section class="step card{note}" id="s{n}"><div class="head">'
                       f'<div class="num" title="{label}">{n}</div><div>{desc}</div></div>{img}</section>')
        else:
            out.append(f'<section class="step{note}" id="s{n}"><div class="num">{label}</div>{desc}{img}</section>')
    if doc.get("outro", "").strip():
        out.append(f'<section class="txt{card}"><h2>{e(T["outro_hdr"])}</h2>{e(doc["outro"].strip())}</section>')
    out.append(f'</main><footer class="wrap">{e(T["created_with"])} {VERSION}</footer></body></html>')
    with open(path, "w", encoding="utf-8") as f:
        f.write("".join(out))


# ════════════════════════════════════════════════════════════════════════
#  Export: Word (.docx)
# ════════════════════════════════════════════════════════════════════════

def export_docx(path, steps, title, lang, style, brand=None, doc=None):
    from docx import Document
    from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    brand = brand or brand_of()
    meta_doc = doc or empty_doc()
    T = DOC[lang]
    premium = style == "premium"
    modern = style in ("modern", "premium")
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    for side in ("left_margin", "right_margin"):
        setattr(sec, side, Cm(2))
    sec.top_margin, sec.bottom_margin = Cm(2.2 if premium else 1.8), Cm(1.8)
    content_w = 17.0

    normal = doc.styles["Normal"]
    normal.font.name = "Segoe UI" if modern else "Calibri"
    normal.font.size = Pt(10.5 if modern else 11)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), normal.font.name)
    dark = RGBColor(0x1F, 0x1F, 0x23)
    muted = RGBColor(0x6E, 0x6E, 0x78)
    accent = RGBColor(*brand["ink"])
    accent_hex = rgb_to_hex(brand["color"])[1:]
    amber_hex = rgb_to_hex(AMBER_RGB)[1:]
    on, on_muted = RGBColor(*brand["on"]), RGBColor(*brand["on_muted"])
    soft = RGBColor(*mix(brand["color"], (255, 255, 255), 0.55))
    soft_amber = RGBColor(*mix(AMBER_RGB, (255, 255, 255), 0.35))

    def shade(cell, hexcolor):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), hexcolor)
        tcPr.append(shd)

    def cell_margins(cell, top=0, left=0, bottom=0, right=0):
        tcPr = cell._tc.get_or_add_tcPr()
        mar = OxmlElement("w:tcMar")
        for side, val in (("top", top), ("start", left), ("bottom", bottom), ("end", right)):
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:w"), str(val))
            el.set(qn("w:type"), "dxa")
            mar.append(el)
        tcPr.append(mar)

    def no_borders(table):
        tblPr = table._tbl.tblPr
        b = OxmlElement("w:tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:val"), "nil")
            b.append(el)
        tblPr.append(b)

    def fixed_widths(table, widths_cm):
        table.autofit = False
        for col, w in zip(table.columns, widths_cm):
            col.width = Cm(w)
            for cell in col.cells:
                cell.width = Cm(w)
        tblPr = table._tbl.tblPr
        for old in tblPr.findall(qn("w:tblW")):
            tblPr.remove(old)
        tblW = OxmlElement("w:tblW")
        tblW.set(qn("w:w"), str(int(sum(widths_cm) * 567)))
        tblW.set(qn("w:type"), "dxa")
        tblPr.append(tblW)
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "fixed")
        tblPr.append(layout)

    def para(container, text, size=None, bold=False, color=None, after=0, before=0, keep=False, italic=False):
        p = container.add_paragraph()
        pf = p.paragraph_format
        pf.space_after, pf.space_before = Pt(after), Pt(before)
        pf.keep_with_next = keep
        r = p.add_run(text)
        r.bold, r.italic = bold, italic
        if size:
            r.font.size = Pt(size)
        if color is not None:
            r.font.color.rgb = color
        return p

    def page_field(p, size=16):
        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), "PAGE")
        run = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(size))
        rpr.append(sz)
        run.append(rpr)
        t = OxmlElement("w:t")
        t.text = "1"
        run.append(t)
        fld.append(run)
        p._p.append(fld)

    def bottom_border(p, hexcolor, size=12):
        pPr = p._p.get_or_add_pPr()
        bdr = OxmlElement("w:pBdr")
        b = OxmlElement("w:bottom")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), str(size))
        b.set(qn("w:space"), "6")
        b.set(qn("w:color"), hexcolor)
        bdr.append(b)
        pPr.append(bdr)

    def keycaps(step):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(16)
        if premium:
            p.paragraph_format.left_indent = Cm(0)
        for k, lab in enumerate(step_keys(step, lang)):
            if k:
                r = p.add_run("  +  ")
                r.bold, r.font.color.rgb = True, muted
            r = p.add_run(f"\u2009{lab}\u2009")
            r.bold, r.font.size = True, Pt(14 if premium else 12)
            rpr = r._r.get_or_add_rPr()
            bdr = OxmlElement("w:bdr")
            for kk, vv in (("w:val", "single"), ("w:sz", "8"), ("w:space", "1"), ("w:color", "C8C8D0")):
                bdr.set(qn(kk), vv)
            rpr.append(bdr)
            shd = OxmlElement("w:shd")
            for kk, vv in (("w:val", "clear"), ("w:color", "auto"), ("w:fill", "F6F6F8")):
                shd.set(qn(kk), vv)
            rpr.append(shd)
        if step.get("count", 1) > 1:
            r = p.add_run(f"   {step['count']}×")
            r.bold, r.font.color.rgb = True, muted

    def legend(step):
        items = legend_items(step, lang)
        for k, (num, t) in enumerate(items):
            lp_ = doc.add_paragraph()
            lp_.paragraph_format.space_after = Pt(14 if k == len(items) - 1 else 2)
            lp_.paragraph_format.left_indent = Cm(0.4)
            rn_ = lp_.add_run(f" {num} ")
            rn_.bold, rn_.font.size = True, Pt(9.5)
            rn_.font.color.rgb = on
            rpr_ = rn_._r.get_or_add_rPr()
            shd_ = OxmlElement("w:shd")
            for kk, vv in (("w:val", "clear"), ("w:color", "auto"), ("w:fill", accent_hex)):
                shd_.set(qn(kk), vv)
            rpr_.append(shd_)
            rt_ = lp_.add_run("  " + t)
            rt_.font.size = Pt(10)
            rt_.font.color.rgb = dark

    def picture(step, n=None):
        _picture(step, n)
        if show_image(step):
            legend(step)

    def _picture(step, n=None):
        if not show_image(step):
            if step_keys(step, lang):
                keycaps(step)
            else:
                para(doc, "", after=8)
            return
        data, W, H, pad = doc_image(step, style, brand, modern, n)
        w_px, h_px = W - 2 * pad, H - 2 * pad
        w_cm = min(content_w - (0.8 if pad else 0), w_px / DOC_DPI * 2.54)
        if w_cm * h_px / w_px > 18:
            w_cm = 18 * w_px / h_px
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2 if pad else 6)
        p.paragraph_format.space_after = Pt(4 if legend_items(step, lang) else 14 if pad else 18)
        pic = p.add_run().add_picture(io.BytesIO(data), width=Cm(w_cm * W / w_px))
        if pad:
            return
        try:     # Schlicht: feiner grauer Rahmen
            spPr = pic._inline.graphic.graphicData.pic.spPr
            ln = OxmlElement("a:ln")
            ln.set("w", "9525")
            fill = OxmlElement("a:solidFill")
            clr = OxmlElement("a:srgbClr")
            clr.set("val", "808080")
            fill.append(clr)
            ln.append(fill)
            spPr.append(ln)
        except Exception:
            pass

    logo = brand.get("logo")
    # ── Kopfbereich ──
    if premium:
        # Titelblatt
        sec.different_first_page_header_footer = True
        if logo:
            lp = doc.add_paragraph()
            lp.paragraph_format.space_after = Pt(28)
            lw, lh = _logo_size(logo, 5.0, 1.8)
            lp.add_run().add_picture(logo, width=Cm(lw))
        t = doc.add_table(rows=1, cols=1)
        no_borders(t)
        row = t.rows[0]
        row.height, row.height_rule = Cm(19.5), WD_ROW_HEIGHT_RULE.EXACTLY
        c = t.cell(0, 0)
        shade(c, accent_hex)
        cell_margins(c, 700, 700, 900, 700)
        c.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
        p = c.paragraphs[0]
        r = p.add_run(T["guide"].upper())
        r.bold, r.font.size, r.font.color.rgb = True, Pt(10), on_muted
        p.paragraph_format.space_after = Pt(10)
        para(c, title, 36, True, on, after=4)
        doc.add_page_break()
        # Kopfzeile ab Seite 2: Titel links, Logo rechts, Linie in Firmenfarbe
        hp = sec.header.paragraphs[0]
        tabs = hp.paragraph_format.tab_stops
        for pos in (Cm(8.255), Cm(16.51)):          # Standard-Tabs der Kopfzeilen-Vorlage entfernen
            tabs.add_tab_stop(pos, WD_TAB_ALIGNMENT.CLEAR)
        tabs.add_tab_stop(Cm(content_w), WD_TAB_ALIGNMENT.RIGHT)
        hr = hp.add_run(clean_text(title, 70))
        hr.font.size, hr.bold, hr.font.color.rgb = Pt(8), True, muted
        if logo:
            hp.add_run("\t")
            lw, lh = _logo_size(logo, 2.6, 0.6)
            hp.add_run().add_picture(logo, width=Cm(lw))
        bottom_border(hp, accent_hex)
    elif modern:
        if logo:      # Logo über dem Farbband – so bleibt es auf jedem Firmenfarbton gut lesbar
            lp = doc.add_paragraph()
            lp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            lp.paragraph_format.space_after = Pt(6)
            lw, lh = _logo_size(logo, 4.0, 1.5)
            lp.add_run().add_picture(logo, width=Cm(lw))
        t = doc.add_table(rows=1, cols=1)
        no_borders(t)
        c = t.cell(0, 0)
        shade(c, accent_hex)
        cell_margins(c, 360, 400, 360, 400)
        p = c.paragraphs[0]
        r = p.add_run(T["guide"].upper())
        r.font.size, r.bold = Pt(8), True
        r.font.color.rgb = on_muted
        p.paragraph_format.space_after = Pt(4)
        para(c, title, 22, True, on, after=2)
        para(doc, "", after=6)
    else:
        if logo:
            lp = doc.add_paragraph()
            lp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            lw, lh = _logo_size(logo, 4.0, 1.5)
            lp.add_run().add_picture(logo, width=Cm(lw))
        h = doc.add_heading(title, 0)
        for r in h.runs:
            r.font.color.rgb = RGBColor(0, 0, 0)
        para(doc, "", after=4)

    # ── QM-Kopf und Einleitung ──
    rows = qm_rows(meta_doc, lang)
    if rows:
        t = doc.add_table(rows=2, cols=len(rows))
        if modern:
            no_borders(t)
        else:
            t.style = "Table Grid"
        for k, (lab, val) in enumerate(rows):
            for r_, (txt_, size, bold, col) in enumerate(((lab.upper(), 7, True, muted), (val, 10, True, dark))):
                cell = t.cell(r_, k)
                if modern:
                    shade(cell, "F4F4F6")
                    cell_margins(cell, 80 if r_ == 0 else 0, 160, 0 if r_ == 0 else 100, 120)
                pp = cell.paragraphs[0]
                rr = pp.add_run(txt_)
                rr.bold, rr.font.size, rr.font.color.rgb = bold, Pt(size), col
        para(doc, "", after=6)
    if meta_doc.get("intro", "").strip():
        para(doc, T["intro_hdr"].upper() if modern else T["intro_hdr"], 9 if modern else 13, True,
             muted if modern else RGBColor(0, 0, 0), after=3, before=4, keep=True)
        para(doc, meta_doc["intro"].strip(), 10.5, False, dark, after=12)
    items = doc_items(steps)

    # ── Übersicht ──
    if premium:
        para(doc, T["overview"], 22, True, dark, after=14, before=10)
        for i, s in items:
            if i is None:
                para(doc, describe(s, lang).upper(), 9, True, accent, before=8, after=4)
                continue
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.space_after = Pt(7)
            pf.left_indent = Cm(1.4)
            pf.first_line_indent = Cm(-1.4)
            pf.tab_stops.add_tab_stop(Cm(1.4))
            rn = p.add_run(f"{i:02d}\t")
            rn.bold, rn.font.size = True, Pt(12)
            rn.font.color.rgb = RGBColor(*AMBER_RGB) if s["kind"] == "note" else accent
            p.add_run(clean_text(describe(s, lang), 160)).font.size = Pt(10.5)
    else:
        para(doc, T["overview"], 13, True, accent if modern else RGBColor(0, 0, 0), after=6, before=4)
        for i, s in items:
            if i is None:
                para(doc, describe(s, lang).upper() if modern else describe(s, lang), 10, True,
                     accent if modern else RGBColor(0, 0, 0), before=6, after=2)
                continue
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.left_indent = Cm(0.8)
            p.paragraph_format.first_line_indent = Cm(-0.8)
            rn = p.add_run(f"{i}.\t")
            rn.bold = True
            if modern:
                rn.font.color.rgb = RGBColor(*AMBER_RGB) if s["kind"] == "note" else accent
            p.add_run(clean_text(describe(s, lang), 160)).font.size = Pt(10)
    doc.add_page_break()

    # ── Schritte ──
    sec_no = 0
    for i, s in items:
        if i is None:                                      # Abschnitt
            sec_no += 1
            if premium:
                para(doc, f"{T['section'].upper()} {sec_no:02d}", 8, True, accent, before=10, keep=True)
                hp_ = para(doc, describe(s, lang), 20, True, dark, after=12, keep=True)
            elif modern:
                hp_ = para(doc, describe(s, lang).upper(), 12, True, accent, before=10, after=10, keep=True)
            else:
                hp_ = para(doc, describe(s, lang), 14, True, RGBColor(0, 0, 0), before=10, after=8, keep=True)
            bottom_border(hp_, accent_hex if modern else "000000", 12 if modern else 8)
            continue
        desc, det = describe(s, lang), step_details(s, lang)
        is_note = s["kind"] == "note"
        if premium:
            p = para(doc, f"{i:02d}", 40, True, soft_amber if is_note else soft, keep=True, before=4)
            p.paragraph_format.line_spacing = Pt(42)
            if is_note:
                para(doc, T["note"].upper(), 8, True, RGBColor(*AMBER_RGB), keep=True, after=2)
            para(doc, desc, 14, True, dark, keep=True, after=2)
            para(doc, det, 8.5, False, muted, keep=True, after=4)
            picture(s, i)
        elif modern:
            t = doc.add_table(rows=1, cols=2)
            no_borders(t)
            fixed_widths(t, [1.4, content_w - 1.4])
            left, right = t.cell(0, 0), t.cell(0, 1)
            shade(left, amber_hex if is_note else accent_hex)
            shade(right, "FDF6E7" if is_note else "F4F4F6")
            cell_margins(left, 120, 60, 120, 60)
            cell_margins(right, 140, 240, 140, 200)
            left.vertical_alignment = right.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            lp = left.paragraphs[0]
            lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            lp.paragraph_format.keep_with_next = True
            rn = lp.add_run(str(i))
            rn.bold, rn.font.size = True, Pt(15)
            rn.font.color.rgb = RGBColor(255, 255, 255) if is_note else on
            rp = right.paragraphs[0]
            rp.paragraph_format.keep_with_next = True
            rp.paragraph_format.space_after = Pt(2)
            rr = rp.add_run(desc)
            rr.bold, rr.font.size = True, Pt(11)
            rr.font.color.rgb = dark
            para(right, det, 8.5, False, muted, keep=True)
            picture(s, i)
        else:
            label = T["step"].format(n=i) + (f" – {T['note']}" if is_note else "")
            para(doc, label, 12, True, RGBColor(0, 0, 0), after=2, before=6, keep=True)
            para(doc, desc, 11, False, None, after=1, keep=True, italic=is_note)
            para(doc, det, 8.5, False, muted, keep=True)
            picture(s, i)

    if meta_doc.get("outro", "").strip():
        para(doc, T["outro_hdr"].upper() if modern else T["outro_hdr"], 9 if modern else 13, True,
             muted if modern else RGBColor(0, 0, 0), after=3, before=10, keep=True)
        para(doc, meta_doc["outro"].strip(), 10.5, False, dark, after=6)

    # ── Fußzeile mit Seitenzahl ──
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fr = fp.add_run(f"{T['created_with']}   ·   {T['page']} ")
    fr.font.size = Pt(8)
    fr.font.color.rgb = muted
    page_field(fp)
    doc.core_properties.title = title
    doc.core_properties.author = "Stepwise"
    doc.save(path)


# ════════════════════════════════════════════════════════════════════════
#  Export: PDF
# ════════════════════════════════════════════════════════════════════════

def _find_fonts(modern):
    windir = os.environ.get("WINDIR", r"C:\Windows")
    fonts = os.path.join(windir, "Fonts")
    candidates = []
    if modern:
        candidates.append((os.path.join(fonts, "segoeui.ttf"), os.path.join(fonts, "segoeuib.ttf")))
    candidates += [
        (os.path.join(fonts, "arial.ttf"), os.path.join(fonts, "arialbd.ttf")),
        (os.path.join(fonts, "segoeui.ttf"), os.path.join(fonts, "segoeuib.ttf")),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
         "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
    ]
    for reg, bold in candidates:
        if os.path.exists(reg):
            return reg, bold if os.path.exists(bold) else reg
    return None, None


def pdf_keycaps(pdf, font, txt, x, y, labels, count=1, size=11, premium=False):
    """Zeichnet Tasten als Kappen ins PDF und gibt die Höhe zurück."""
    h = size * 0.85
    pdf.set_font(font, "B", size)
    for i, lab in enumerate(labels):
        if i:
            pdf.set_text_color(140, 140, 150)
            pdf.set_xy(x, y)
            pdf.cell(6, h, "+", align="C")
            x += 6
        w = max(h, pdf.get_string_width(txt(lab)) + size * 0.7)
        pdf.set_fill_color(205, 205, 212)
        pdf.rect(x, y + 0.9, w, h, "F", round_corners=True, corner_radius=1.6)
        pdf.set_fill_color(255, 255, 255)
        pdf.set_draw_color(205, 205, 212)
        pdf.set_line_width(0.3)
        pdf.rect(x, y, w, h, "DF", round_corners=True, corner_radius=1.6)
        pdf.set_text_color(31, 31, 35)
        pdf.set_xy(x, y)
        pdf.cell(w, h, txt(lab), align="C")
        x += w
    if count > 1:
        pdf.set_text_color(140, 140, 150)
        pdf.set_xy(x + 2, y)
        pdf.cell(12, h, f"{count}×")
    return h + 1.5


def export_pdf(path, steps, title, lang, style, brand=None, doc=None):
    from fpdf import FPDF
    from fpdf.enums import XPos, YPos

    brand = brand or brand_of()
    doc = doc or empty_doc()
    if style == "premium":
        return export_pdf_premium(path, steps, title, lang, brand, doc)
    T = DOC[lang]
    modern = style == "modern"
    reg, bold = _find_fonts(modern)
    accent, on, on_muted, ink = brand["color"], brand["on"], brand["on_muted"], brand["ink"]

    class PDF(FPDF):
        def footer(self):
            self.set_y(-13)
            if modern:
                self.set_draw_color(220, 220, 225)
                self.set_line_width(0.2)
                self.line(self.l_margin, self.h - 14, self.w - self.r_margin, self.h - 14)
            self.set_font(FONT, "", 7.5)
            self.set_text_color(140, 140, 150)
            self.set_x(self.l_margin)
            self.cell(self.epw / 2, 6, txt(T["created_with"]), align="L")
            self.cell(self.epw / 2, 6, f"{txt(T['page'])} {self.page_no()} / {{nb}}", align="R")

    pdf = PDF(format="A4")
    if reg:
        pdf.add_font("Main", "", reg)
        pdf.add_font("Main", "B", bold)
        FONT = "Main"

        def txt(s):
            return s
    else:
        FONT = "helvetica"

        def txt(s):
            s = s.replace("„", '"').replace("“", '"').replace("”", '"').replace("…", "...").replace("·", "-")
            return s.encode("latin-1", "replace").decode("latin-1")

    pdf.set_auto_page_break(True, margin=18)
    pdf.set_margins(16, 16, 16)
    pdf.set_title(title)
    pdf.set_author("Stepwise")
    pdf.add_page()
    epw = pdf.epw
    L = pdf.l_margin
    dark, muted = (31, 31, 35), (110, 110, 120)

    def mc(w, h, text, size, style_="", color=dark, x=None):
        pdf.set_font(FONT, style_, size)
        pdf.set_text_color(*color)
        if x is not None:
            pdf.set_x(x)
        pdf.multi_cell(w, h, txt(text), align="L", new_x=XPos.LMARGIN, new_y=YPos.NEXT)

    def text_height(text, w, size, style_, lh):
        pdf.set_font(FONT, style_, size)
        lines = 0
        for para_ in txt(text).split("\n"):
            lines += max(1, math.ceil(pdf.get_string_width(para_) / max(w - 2, 1)))
        return lines * lh

    logo = brand.get("logo")
    lw = lh = 0
    if logo:
        lw, lh = _logo_size(logo, 48, 16)
    title_w = epw - (lw + 8 if logo else 0)
    # ── Kopf ──
    if modern:
        pdf.set_fill_color(*accent)
        th = text_height(title, title_w, 21, "B", 9)
        band_h = max(28 + th, 12 + lh + 12 if logo else 0)
        pdf.rect(0, 0, pdf.w, band_h, "F")
        if logo:
            pad = 2.5
            pdf.set_fill_color(255, 255, 255)
            x0 = pdf.w - pdf.r_margin - lw
            pdf.rect(x0 - pad, 12 - pad, lw + 2 * pad, lh + 2 * pad, "F", round_corners=True, corner_radius=2)
            pdf.image(logo, x=x0, y=12, w=lw, h=lh)
        pdf.set_xy(L, 13)
        pdf.set_font(FONT, "B", 7.5)
        pdf.set_text_color(*on_muted)
        pdf.cell(0, 4, txt(T["guide"].upper()), new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        pdf.ln(2)
        mc(title_w, 9, title, 21, "B", on)
        pdf.set_y(band_h + 10)
    else:
        if logo:
            pdf.image(logo, x=pdf.w - pdf.r_margin - lw, y=14, w=lw, h=lh)
        mc(title_w, 9, title, 19, "B", (0, 0, 0))
        pdf.set_y(max(pdf.get_y(), 14 + lh))
        pdf.ln(2)
        pdf.set_draw_color(0, 0, 0)
        pdf.set_line_width(0.5)
        pdf.line(L, pdf.get_y(), L + epw, pdf.get_y())
        pdf.ln(6)

    # ── QM-Kopf und Einleitung ──
    rows = qm_rows(doc, lang)
    if rows:
        cw = epw / len(rows)
        y = pdf.get_y()
        if modern:
            pdf.set_fill_color(244, 244, 246)
            pdf.rect(L, y, epw, 13, "F", round_corners=True, corner_radius=2)
        else:
            pdf.set_draw_color(120, 120, 120)
            pdf.set_line_width(0.2)
        for k, (lab, val) in enumerate(rows):
            x = L + k * cw
            if not modern:
                pdf.rect(x, y, cw, 13)
            pdf.set_xy(x + 3, y + 1.8)
            pdf.set_font(FONT, "B", 6.5)
            pdf.set_text_color(*muted)
            pdf.cell(cw - 6, 4, txt(lab.upper()))
            pdf.set_xy(x + 3, y + 6.2)
            pdf.set_font(FONT, "B", 9.5)
            pdf.set_text_color(*dark)
            pdf.cell(cw - 6, 5, txt(clean_text(val, 40)))
        pdf.set_y(y + 19)

    def text_block(head, body):
        mc(epw, 6, head.upper() if modern else head, 9 if modern else 12, "B", muted if modern else (0, 0, 0))
        pdf.ln(1)
        mc(epw, 5.4, body.strip(), 10.5, "", dark)
        pdf.ln(6)

    if doc.get("intro", "").strip():
        text_block(T["intro_hdr"], doc["intro"])

    items = doc_items(steps)
    # ── Übersicht ──
    mc(epw, 7, T["overview"], 12.5, "B", ink if modern else (0, 0, 0))
    pdf.ln(1.5)
    for n, s in items:
        y = pdf.get_y()
        if y > pdf.h - 26:
            pdf.add_page()
            y = pdf.get_y()
        if n is None:
            pdf.ln(2)
            mc(epw, 5.6, describe(s, lang).upper() if modern else describe(s, lang), 9.5, "B",
               ink if modern else (0, 0, 0))
            pdf.ln(0.6)
            continue
        pdf.set_font(FONT, "B", 9.5)
        pdf.set_text_color(*((AMBER_RGB if s["kind"] == "note" else ink) if modern else (0, 0, 0)))
        pdf.set_xy(L, y)
        pdf.cell(9, 5.2, f"{n}.")
        mc(epw - 9, 5.2, clean_text(describe(s, lang), 160), 9.5, "", dark, x=L + 9)
        pdf.ln(0.6)

    def need(s):
        """Platzbedarf eines Schritts (mm) – damit eine Abschnittsüberschrift nie allein unten steht."""
        extra, ih = 0, 0
        if show_image(s):
            _, W, H, pad = doc_image(s, style, brand, modern)
            w_px, h_px = W - 2 * pad, H - 2 * pad
            iw = min(epw - (6 if pad else 0), w_px / DOC_DPI * 25.4)
            ih = min(150, iw * h_px / w_px)
            extra = pad * ih / max(1, h_px * 25.4 / DOC_DPI) if pad else 0
        elif step_keys(s, lang):
            ih = 11
        tw = epw - (12 if modern else 0)
        return text_height(describe(s, lang), tw, 11.5 if modern else 11, "B" if modern else "", 5.6) + 11 + ih + extra

    # ── Schritte ──
    pdf.add_page()
    for idx, (n, s) in enumerate(items):
        if n is None:                                        # Abschnitt
            nxt = next((x for m, x in items[idx + 1:] if m is not None), None)
            if pdf.get_y() > pdf.h - 60 or (nxt and pdf.get_y() + 18 + need(nxt) > pdf.h - pdf.b_margin):
                pdf.add_page()
            pdf.ln(3)
            if modern:
                mc(epw, 7, describe(s, lang).upper(), 12, "B", ink)
                pdf.set_draw_color(*brand["soft"])
                pdf.set_line_width(0.8)
            else:
                mc(epw, 7, describe(s, lang), 14, "B", (0, 0, 0))
                pdf.set_draw_color(0, 0, 0)
                pdf.set_line_width(0.5)
            pdf.line(L, pdf.get_y() + 1, L + epw, pdf.get_y() + 1)
            pdf.ln(7)
            continue
        desc, det = describe(s, lang), step_details(s, lang)
        is_note = s["kind"] == "note"
        with_img = show_image(s)
        keys = [] if with_img else step_keys(s, lang)
        if with_img:
            data, W, H, pad = doc_image(s, style, brand, modern, n)
            w_px, h_px = W - 2 * pad, H - 2 * pad
            iw = min(epw - (6 if pad else 0), w_px / DOC_DPI * 25.4)
            ih = iw * h_px / w_px
            if ih > 150:
                ih = 150
                iw = ih * w_px / h_px
            sc = iw / w_px
        else:
            pad = sc = 0
            ih = 11 if keys else 0
        lg_h = legend_height(s, lang) if with_img else 0
        tx = L + 12 if modern else L
        tw = epw - (12 if modern else 0)
        head_h = (text_height(desc, tw, 11.5 if modern else 11, "B" if modern else "", 5.6)
                  + 5 + (0 if modern else 6))
        if pdf.get_y() + head_h + ih + pad * sc + 6 + lg_h > pdf.h - pdf.b_margin:
            pdf.add_page()
        y0 = pdf.get_y()
        if modern:
            badge = AMBER_RGB if is_note else accent
            pdf.set_fill_color(*badge)
            pdf.ellipse(L, y0, 8.5, 8.5, style="F")
            pdf.set_xy(L, y0 + 0.1)
            pdf.set_font(FONT, "B", 10 if n < 100 else 8)
            pdf.set_text_color(*((255, 255, 255) if is_note else on))
            pdf.cell(8.5, 8.3, str(n), align="C")
            pdf.set_xy(tx, y0 + 0.6)
            mc(tw, 5.6, desc, 11.5, "B", dark, x=tx)
            mc(tw, 4.6, det, 8, "", AMBER_RGB if is_note else muted, x=tx)
            y = max(pdf.get_y(), y0 + 9) + max(3.5, pad * sc + 0.5)
        else:
            label = T["step"].format(n=n) + (f" – {T['note']}" if is_note else "")
            mc(epw, 6, label, 11.5, "B", (0, 0, 0))
            mc(epw, 5.6, desc, 11, "", (0, 0, 0))
            mc(epw, 4.6, det, 8, "", muted)
            y = pdf.get_y() + 2.5
        if with_img:
            x = L + (epw - iw) / 2
            pdf.image(io.BytesIO(data), x=x - pad * sc, y=y - pad * sc, w=W * sc, h=H * sc)
            if not modern:
                pdf.set_draw_color(120, 120, 120)
                pdf.set_line_width(0.2)
                pdf.rect(x, y, iw, ih)
            if lg_h:
                hh = pdf_legend(pdf, FONT, txt, s, lang, x, y + ih + pad * sc * 0.4 + 4, iw, accent)
                pdf.set_y(y + ih + pad * sc * 0.4 + 4 + hh + (8 if modern else 5))
            else:
                pdf.set_y(y + ih + (13 if modern else 9))
        elif keys:
            hk = pdf_keycaps(pdf, FONT, txt, tx, y - (2 if modern else 0), keys, s.get("count", 1), 11)
            pdf.set_y(y + hk + 6)
        else:
            pdf.set_y(y + 4)
        if not modern and n < len(steps) and pdf.get_y() < pdf.h - pdf.b_margin - 10:
            pdf.set_draw_color(200, 200, 200)
            pdf.line(L, pdf.get_y() - 4, L + epw, pdf.get_y() - 4)
    if doc.get("outro", "").strip():
        if pdf.get_y() > pdf.h - 50:
            pdf.add_page()
        pdf.ln(4)
        text_block(T["outro_hdr"], doc["outro"])
    pdf.output(path)


def export_pdf_premium(path, steps, title, lang, brand, doc=None):
    """PDF im Stil „Premium“: Titelblatt, Zeitleisten-Übersicht, große Nummern, Lupe und Schatten."""
    from fpdf import FPDF
    from fpdf.enums import XPos, YPos

    T = DOC[lang]
    reg, bold = _find_fonts(True)
    accent, ink = brand["color"], brand["ink"]
    soft = mix(accent, (255, 255, 255), 0.55)
    soft_amber = mix(AMBER_RGB, (255, 255, 255), 0.35)
    dark, muted, white = (31, 31, 35), (110, 110, 120), (255, 255, 255)
    logo = brand.get("logo")

    class PDF(FPDF):
        def header(self):
            if self.page_no() == 1:
                return
            self.set_fill_color(*accent)
            self.rect(0, 0, self.w, 2.2, "F")
            self.set_font(FONT, "B", 7.5)
            self.set_text_color(*muted)
            self.set_xy(self.l_margin, 8.5)
            self.cell(120, 5, txt(clean_text(title, 80)))
            if logo:
                lw, lh = _logo_size(logo, 26, 6.5)
                self.image(logo, x=self.w - self.r_margin - lw, y=8, w=lw, h=lh)
            self.set_draw_color(232, 232, 236)
            self.set_line_width(0.2)
            self.line(self.l_margin, 17, self.w - self.r_margin, 17)
            self.set_y(25)

        def footer(self):
            if self.page_no() == 1:
                return
            self.set_y(-13)
            self.set_font(FONT, "", 7.5)
            self.set_text_color(140, 140, 150)
            self.set_x(self.l_margin)
            self.cell(self.epw / 2, 6, txt(T["created_with"]), align="L")
            self.set_font(FONT, "B", 8.5)
            self.set_text_color(*ink)
            self.cell(self.epw / 2, 6, f"{self.page_no() - 1:02d}", align="R")

    pdf = PDF(format="A4")
    if reg:
        pdf.add_font("Main", "", reg)
        pdf.add_font("Main", "B", bold)
        FONT = "Main"

        def txt(s):
            return s
    else:
        FONT = "helvetica"

        def txt(s):
            s = s.replace("„", '"').replace("“", '"').replace("”", '"').replace("…", "...").replace("·", "-")
            return s.encode("latin-1", "replace").decode("latin-1")

    pdf.set_auto_page_break(True, margin=18)
    pdf.set_margins(18, 25, 18)
    pdf.set_title(title)
    pdf.set_author("Stepwise")
    L = pdf.l_margin

    def mc(w, h, text, size, style_="", color=dark, x=None):
        pdf.set_font(FONT, style_, size)
        pdf.set_text_color(*color)
        if x is not None:
            pdf.set_x(x)
        pdf.multi_cell(w, h, txt(text), align="L", new_x=XPos.LMARGIN, new_y=YPos.NEXT)

    def text_height(text, w, size, style_, lh):
        pdf.set_font(FONT, style_, size)
        lines = 0
        for para_ in txt(text).split("\n"):
            lines += max(1, math.ceil(pdf.get_string_width(para_) / max(w - 2, 1)))
        return lines * lh

    # ── Titelblatt ──
    pdf.set_auto_page_break(False)
    pdf.add_page()
    epw = pdf.epw
    pdf.image(io.BytesIO(cover_image(brand)), x=0, y=0, w=pdf.w, h=pdf.h)
    if logo:
        lw, lh = _logo_size(logo, 50, 14)
        pad = 4.5
        pdf.set_fill_color(255, 255, 255)
        pdf.rect(L - pad, 22 - pad, lw + 2 * pad, lh + 2 * pad, "F", round_corners=True, corner_radius=3)
        pdf.image(logo, x=L, y=22, w=lw, h=lh)
    th = text_height(title, epw, 34, "B", 14)
    y = 222 - th
    pdf.set_xy(L, y - 13)
    pdf.set_font(FONT, "B", 10)
    pdf.set_text_color(*brand["on_muted"])
    try:
        pdf.set_char_spacing(1.6)
    except Exception:
        pass
    pdf.cell(0, 6, txt(T["guide"].upper()))
    try:
        pdf.set_char_spacing(0)
    except Exception:
        pass
    pdf.set_xy(L, y)
    mc(epw, 14, title, 34, "B", brand["on"])
    pdf.set_fill_color(*brand["on"])
    pdf.rect(L, pdf.get_y() + 6, 30, 1.6, "F", round_corners=True, corner_radius=0.8)
    pdf.set_auto_page_break(True, margin=18)

    doc = doc or empty_doc()
    items = doc_items(steps)
    pdf.add_page()
    # ── QM-Kopf und Einleitung ──
    rows = qm_rows(doc, lang)
    if rows:
        cw = epw / len(rows)
        y = pdf.get_y()
        pdf.set_fill_color(246, 246, 248)
        pdf.rect(L, y, epw, 15, "F", round_corners=True, corner_radius=3)
        for k, (lab, val) in enumerate(rows):
            x = L + k * cw
            pdf.set_xy(x + 4, y + 2.4)
            pdf.set_font(FONT, "B", 6.5)
            pdf.set_text_color(140, 140, 150)
            pdf.cell(cw - 8, 4, txt(lab.upper()))
            pdf.set_xy(x + 4, y + 7.4)
            pdf.set_font(FONT, "B", 10)
            pdf.set_text_color(*dark)
            pdf.cell(cw - 8, 5, txt(clean_text(val, 40)))
        pdf.set_y(y + 22)

    def text_card(head, body):
        y = pdf.get_y()
        h = text_height(body.strip(), epw - 14, 11, "", 5.8) + 16
        if y + h > pdf.h - pdf.b_margin:
            pdf.add_page()
            y = pdf.get_y()
        pdf.set_fill_color(*accent)
        pdf.rect(L, y, 1.8, h, "F")
        pdf.set_xy(L + 8, y + 2)
        pdf.set_font(FONT, "B", 7.5)
        pdf.set_text_color(140, 140, 150)
        pdf.cell(0, 5, txt(head.upper()))
        pdf.set_xy(L + 8, y + 9)
        mc(epw - 10, 5.8, body.strip(), 11, "", dark, x=L + 8)
        pdf.set_y(y + h + 8)

    if doc.get("intro", "").strip():
        text_card(T["intro_hdr"], doc["intro"])

    # ── Übersicht als Zeitleiste ──
    mc(epw, 12, T["overview"], 22, "B", dark)
    pdf.ln(5)
    nums = [n for n, _ in items if n is not None]
    last_n = nums[-1] if nums else 0
    for n, s in items:
        if n is None:
            if pdf.get_y() > pdf.h - 34:
                pdf.add_page()
            pdf.set_x(L + 13)
            mc(epw - 13, 6, describe(s, lang).upper(), 8.5, "B", ink, x=L + 13)
            pdf.ln(1.5)
            continue
        desc = clean_text(describe(s, lang), 160)
        h_item = max(8, text_height(desc, epw - 14, 10.5, "", 5.2))
        y = pdf.get_y()
        if y + h_item > pdf.h - 24:
            pdf.add_page()
            y = pdf.get_y()
        if n < last_n:
            pdf.set_draw_color(228, 228, 233)
            pdf.set_line_width(0.6)
            pdf.line(L + 3.75, y + 8, L + 3.75, y + h_item + 4.2)
        pdf.set_fill_color(*(AMBER_RGB if s["kind"] == "note" else accent))
        pdf.ellipse(L, y, 7.5, 7.5, style="F")
        pdf.set_xy(L, y + 0.15)
        pdf.set_font(FONT, "B", 8 if n < 100 else 6.5)
        pdf.set_text_color(*white)
        pdf.cell(7.5, 7.2, str(n), align="C")
        pdf.set_xy(L + 13, y + 1.2)
        mc(epw - 13, 5.2, desc, 10.5, "", dark, x=L + 13)
        pdf.set_y(y + h_item + 4.2)

    # ── Schritte ──
    def need(s):
        """Platzbedarf eines Schritts (mm) – damit eine Abschnittsüberschrift nie allein unten steht."""
        ih = 0
        if show_image(s):
            _, W, H, pad = doc_image(s, "premium", brand, True)
            w_px, h_px = W - 2 * pad, H - 2 * pad
            iw = min(epw - 6, w_px / DOC_DPI * 25.4)
            ih = min(140, iw * h_px / w_px) + 10
        elif step_keys(s, lang):
            ih = 14
        pdf.set_font(FONT, "B", 36)
        tw = epw - pdf.get_string_width("00") - 5
        return max(16, text_height(describe(s, lang), tw, 13, "B", 6.2) + 6) + ih + 8

    pdf.add_page()
    sec_no = 0
    for idx, (n, s) in enumerate(items):
        if n is None:                                          # Abschnitt
            sec_no += 1
            nxt = next((x for m, x in items[idx + 1:] if m is not None), None)
            if pdf.get_y() > pdf.h - 80 or (nxt and pdf.get_y() + 32 + need(nxt) > pdf.h - pdf.b_margin):
                pdf.add_page()
            y = pdf.get_y() + 2
            pdf.set_xy(L, y)
            pdf.set_font(FONT, "B", 8)
            pdf.set_text_color(*ink)
            pdf.cell(0, 5, txt(f"{T['section'].upper()} {sec_no:02d}"))
            pdf.set_xy(L, y + 6)
            mc(epw, 10, describe(s, lang), 20, "B", dark)
            pdf.set_fill_color(*accent)
            pdf.rect(L, pdf.get_y() + 2, 26, 1.4, "F", round_corners=True, corner_radius=0.7)
            pdf.ln(12)
            continue
        desc, det = describe(s, lang), step_details(s, lang)
        is_note = s["kind"] == "note"
        with_img = show_image(s)
        keys = [] if with_img else step_keys(s, lang)
        if with_img:
            data, W, H, pad = doc_image(s, "premium", brand, True, n)
            w_px, h_px = W - 2 * pad, H - 2 * pad
            iw = min(epw - 6, w_px / DOC_DPI * 25.4)
            ih = iw * h_px / w_px
            if ih > 140:
                ih = 140
                iw = ih * w_px / h_px
            sc = iw / w_px
        else:
            pad = sc = 0
            ih = 14 if keys else 0
        lg_h = legend_height(s, lang) if with_img else 0
        num = f"{n:02d}"
        pdf.set_font(FONT, "B", 36)
        nw = pdf.get_string_width(num) + 5
        tw = epw - nw
        head_h = max(16, text_height(desc, tw, 13, "B", 6.2) + (5 if is_note else 0) + 6)
        if pdf.get_y() + head_h + ih + pad * sc + 8 + lg_h > pdf.h - pdf.b_margin:
            pdf.add_page()
        y0 = pdf.get_y()
        pdf.set_xy(L, y0 - 3)
        pdf.set_font(FONT, "B", 36)
        pdf.set_text_color(*(soft_amber if is_note else soft))
        pdf.cell(nw, 16, num)
        ty = y0 + 1
        if is_note:
            pdf.set_font(FONT, "B", 7)
            label = txt(T["note"].upper())
            cw = pdf.get_string_width(label) + 6
            pdf.set_fill_color(253, 241, 216)
            pdf.rect(L + nw, ty, cw, 4.8, "F", round_corners=True, corner_radius=2.4)
            pdf.set_xy(L + nw, ty + 0.1)
            pdf.set_text_color(168, 112, 10)
            pdf.cell(cw, 4.6, label, align="C")
            ty += 6.5
        pdf.set_xy(L + nw, ty)
        mc(tw, 6.2, desc, 13, "B", dark, x=L + nw)
        mc(tw, 4.6, det, 8, "", muted, x=L + nw)
        if with_img:
            y = max(pdf.get_y(), y0 + 15) + pad * sc + 1
            x = L + (epw - iw) / 2
            pdf.image(io.BytesIO(data), x=x - pad * sc, y=y - pad * sc, w=W * sc, h=H * sc)
            if lg_h:
                hh = pdf_legend(pdf, FONT, txt, s, lang, x + 2, y + ih + pad * sc * 0.5 + 3, iw - 4, accent, 10)
                pdf.set_y(y + ih + pad * sc * 0.5 + 3 + hh + 10)
            else:
                pdf.set_y(y + ih + 15)
        elif keys:
            y = max(pdf.get_y(), y0 + 13) + 2
            hk = pdf_keycaps(pdf, FONT, txt, L + nw, y, keys, s.get("count", 1), 14, premium=True)
            pdf.set_y(y + hk + 12)
        else:
            pdf.set_y(max(pdf.get_y(), y0 + 15) + 10)
    if doc.get("outro", "").strip():
        if pdf.get_y() > pdf.h - 60:
            pdf.add_page()
        text_card(T["outro_hdr"], doc["outro"])
    pdf.output(path)


CSS_PREMIUM = """
:root{--a:%A%;--a2:%A2%;--ai:%AI%}
*{box-sizing:border-box} html{scroll-behavior:smooth}
body{margin:0;font-family:"Segoe UI",system-ui,-apple-system,Arial,sans-serif;background:#F6F6F8;color:#1F1F23;
  -webkit-font-smoothing:antialiased}
.cover{min-height:94vh;color:%ON%;display:flex;position:relative;overflow:hidden;
  background:radial-gradient(circle at 88% 8%,rgba(255,255,255,.18) 0,rgba(255,255,255,0) 38%),
  linear-gradient(140deg,var(--a) 0%,var(--a2) 100%)}
.cover::before,.cover::after{content:"";position:absolute;border-radius:50%;background:rgba(255,255,255,.07)}
.cover::before{right:-14vw;top:-22vw;width:62vw;height:62vw}
.cover::after{left:-18vw;bottom:-30vw;width:56vw;height:56vw;background:rgba(255,255,255,.05)}
.cover-in{max-width:1120px;margin:0 auto;padding:48px 36px 56px;width:100%;display:flex;flex-direction:column;
  justify-content:space-between;position:relative;z-index:1}
.logo-chip{background:#fff;border-radius:16px;padding:14px 20px;display:inline-flex;align-self:flex-start;
  box-shadow:0 14px 34px rgba(0,0,0,.20)} .logo-chip img{height:46px;display:block}
.kicker{font-size:13px;letter-spacing:.24em;text-transform:uppercase;color:%ONM%;font-weight:700;margin-bottom:20px}
.cover h1{font-size:clamp(38px,6.2vw,78px);line-height:1.04;margin:0;font-weight:800;letter-spacing:-.025em;max-width:960px}
.cover .bar{width:92px;height:6px;background:%ON%;border-radius:3px;margin-top:30px}
.cue{color:%ON%;text-decoration:none;font-size:20px;width:54px;height:54px;border:2px solid currentColor;opacity:.75;
  border-radius:50%;display:flex;align-items:center;justify-content:center;animation:bob 2.2s ease-in-out infinite}
@keyframes bob{50%{transform:translateY(9px)}}
.topbar{position:sticky;top:0;z-index:5;background:rgba(255,255,255,.88);backdrop-filter:saturate(1.4) blur(14px);
  -webkit-backdrop-filter:saturate(1.4) blur(14px);border-bottom:1px solid #EAEAEE}
.topbar .wrap{display:flex;align-items:center;gap:16px;height:58px}
.topbar img{height:22px} .topbar span{font-weight:600;font-size:14px;color:#55555F;white-space:nowrap;overflow:hidden;
  text-overflow:ellipsis}
.progress{height:3px} .progress i{display:block;height:100%;width:0;background:linear-gradient(90deg,var(--a),var(--a2))}
.wrap{max-width:1120px;margin:0 auto;padding:0 36px}
.overview{background:#fff;border-radius:22px;padding:36px 44px;margin:56px 0 72px;
  box-shadow:0 1px 2px rgba(20,20,24,.05),0 20px 56px rgba(20,20,24,.08)}
.overview h2{font-size:13px;letter-spacing:.2em;text-transform:uppercase;color:#8C8C96;margin:0 0 22px}
.timeline{list-style:none;margin:0;padding:0;position:relative}
.timeline::before{content:"";position:absolute;left:16px;top:10px;bottom:10px;width:2px;background:#ECECF0}
.timeline a{display:flex;gap:18px;align-items:flex-start;text-decoration:none;color:#1F1F23;padding:7px 12px 7px 0;
  border-radius:12px;transition:background .2s,transform .2s}
.timeline a:hover{background:#F6F6F8;transform:translateX(3px)}
.dot{flex:none;width:34px;height:34px;border-radius:50%;background:var(--a);color:%ON%;font-weight:700;font-size:13px;
  display:flex;align-items:center;justify-content:center;position:relative;z-index:1;
  box-shadow:0 0 0 6px #fff,0 6px 16px rgba(%AR%,.35)}
.timeline .note .dot{background:#E8A317;color:#fff;box-shadow:0 0 0 6px #fff,0 6px 16px rgba(232,163,23,.35)}
.timeline .txt{padding-top:7px;font-size:15.5px;line-height:1.4}
.step{display:grid;grid-template-columns:128px 1fr;gap:8px 30px;margin:0 0 88px}
.num{font-size:84px;line-height:.86;font-weight:800;letter-spacing:-.05em;position:sticky;top:84px;align-self:start;
  background:linear-gradient(180deg,var(--a) 0%,var(--a2) 100%);-webkit-background-clip:text;background-clip:text;
  color:transparent}
.note .num{background-image:linear-gradient(180deg,#F2B53A,#C9860B)}
.body h3{font-size:23px;line-height:1.35;margin:4px 0 6px;font-weight:700;white-space:pre-line}
.chip{display:inline-block;background:#FDF1D8;color:#A8700A;font-size:11px;font-weight:800;letter-spacing:.14em;
  text-transform:uppercase;border-radius:99px;padding:5px 12px;margin-top:6px}
.det{color:#8C8C96;font-size:13px;margin:0 0 22px}
figure{margin:0;display:inline-block;max-width:100%;border-radius:18px;overflow:hidden;background:#fff;
  box-shadow:0 2px 4px rgba(20,20,24,.06),0 26px 64px rgba(20,20,24,.17);transition:transform .35s ease,box-shadow .35s ease}
figure:hover{transform:translateY(-4px);box-shadow:0 2px 4px rgba(20,20,24,.06),0 34px 76px rgba(20,20,24,.22)}
figure img{display:block;max-width:100%;height:auto;cursor:zoom-in}
.note figure{box-shadow:0 0 0 3px #F6D48A,0 26px 64px rgba(20,20,24,.14)}
img.zoom{position:fixed;inset:0;margin:auto;width:auto!important;max-width:94vw;max-height:92vh;z-index:20;cursor:zoom-out;
  border-radius:14px;box-shadow:0 0 0 100vmax rgba(10,10,14,.86)}
.reveal{opacity:0;transform:translateY(30px);transition:opacity .75s ease,transform .75s cubic-bezier(.2,.7,.2,1)}
.reveal.in{opacity:1;transform:none}
footer{text-align:center;color:#9A9AA4;font-size:12px;padding:10px 0 60px}
.timeline .sec{margin:18px 0 6px 52px;font-size:12px;font-weight:800;letter-spacing:.16em;text-transform:uppercase;
  color:var(--ai)}
.sechead{display:flex;align-items:center;gap:18px;margin:10px 0 44px}
.sechead span{font-size:13px;font-weight:800;letter-spacing:.2em;text-transform:uppercase;color:var(--ai);white-space:nowrap}
.sechead h2{margin:0;font-size:30px;font-weight:800;letter-spacing:-.01em}
.sechead::after{content:"";flex:1;height:3px;border-radius:2px;background:linear-gradient(90deg,var(--a),transparent)}
.qm{display:flex;flex-wrap:wrap;gap:10px 40px;background:#fff;border-radius:18px;padding:20px 30px;margin:40px 0 -24px;
  box-shadow:0 1px 2px rgba(20,20,24,.05),0 12px 34px rgba(20,20,24,.06);font-size:14px}
.qm b{display:block;font-size:11px;letter-spacing:.14em;text-transform:uppercase;color:#8C8C96}
.txtcard{background:#fff;border-radius:22px;padding:30px 40px;margin:56px 0 0;font-size:16.5px;line-height:1.6;
  white-space:pre-line;box-shadow:0 1px 2px rgba(20,20,24,.05),0 20px 56px rgba(20,20,24,.08);border-left:6px solid var(--a)}
.txtcard h2{margin:0 0 10px;font-size:13px;letter-spacing:.2em;text-transform:uppercase;color:#8C8C96;white-space:normal}
.outro{margin:0 0 72px}
kbd{display:inline-block;font:700 .82em "Segoe UI",system-ui,sans-serif;padding:2px 9px;border-radius:7px;background:#fff;
  border:1px solid #D2D2D9;box-shadow:0 2px 0 #D2D2D9;color:#1F1F23;margin:0 2px;vertical-align:.08em}
.keys{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin:8px 0 6px}
.keys kbd{font-size:22px;padding:12px 22px;border-radius:12px;box-shadow:0 4px 0 #D2D2D9,0 10px 24px rgba(20,20,24,.10)}
.keys span{color:#8C8C96;font-weight:800;font-size:20px}
@media(max-width:760px){.step{grid-template-columns:1fr}.num{position:static;font-size:58px}.overview{padding:26px}}
@media print{.topbar,.cue{display:none}.cover{min-height:0;height:96vh;break-after:page;-webkit-print-color-adjust:exact;
  print-color-adjust:exact}.reveal{opacity:1;transform:none}.step{break-inside:avoid}.num{position:static}
  figure{box-shadow:0 0 0 1px #ddd}}
@media(prefers-reduced-motion:reduce){.reveal{opacity:1;transform:none;transition:none}.cue{animation:none}}
"""

JS_PREMIUM = """
(function(){
  var io=new IntersectionObserver(function(es){es.forEach(function(e){if(e.isIntersecting){e.target.classList.add('in');io.unobserve(e.target)}})},{threshold:.06});
  document.querySelectorAll('.reveal').forEach(function(el){io.observe(el)});
  var bar=document.querySelector('.progress i');
  function prog(){var h=document.documentElement;bar.style.width=(100*h.scrollTop/Math.max(1,h.scrollHeight-h.clientHeight))+'%'}
  addEventListener('scroll',prog,{passive:true});prog();
  document.querySelectorAll('figure img').forEach(function(i){i.addEventListener('click',function(){i.classList.toggle('zoom')})});
  addEventListener('keydown',function(e){if(e.key==='Escape')document.querySelectorAll('img.zoom').forEach(function(i){i.classList.remove('zoom')})});
})();
"""


def export_html_premium(path, steps, title, lang, brand, doc=None):
    T = DOC[lang]
    e = htmllib.escape
    doc = doc or empty_doc()
    c = brand["color"]
    css = CSS_PREMIUM
    for k, v in (("%AI%", rgb_to_hex(brand["ink"])), ("%A2%", rgb_to_hex(brand["dark"])),
                 ("%AR%", "%d,%d,%d" % c), ("%ONM%", rgb_to_hex(brand["on_muted"])),
                 ("%ON%", rgb_to_hex(brand["on"])), ("%A%", rgb_to_hex(c))):
        css = css.replace(k, v)
    logo_src = ""
    if brand.get("logo"):
        with open(brand["logo"], "rb") as f:
            logo_src = "data:image/png;base64," + base64.b64encode(f.read()).decode()
    out = [f'<!DOCTYPE html><html lang="{lang}"><head><meta charset="utf-8">'
           f'<meta name="viewport" content="width=device-width,initial-scale=1"><title>{e(title)}</title>'
           f"<style>{css}</style><noscript><style>.reveal{{opacity:1;transform:none}}</style></noscript></head><body>"]
    out.append('<header class="cover"><div class="cover-in">')
    out.append(f'<div class="logo-chip"><img alt="" src="{logo_src}"></div>' if logo_src else "<div></div>")
    out.append(f'<div><div class="kicker">{e(T["guide"])}</div><h1>{e(title)}</h1><div class="bar"></div></div>'
               f'<a class="cue" href="#overview" aria-label="{e(T["overview"])}">&#8595;</a></div></header>')
    out.append('<div class="topbar"><div class="wrap">'
               + (f'<img alt="" src="{logo_src}">' if logo_src else "")
               + f'<span>{e(title)}</span></div><div class="progress"><i></i></div></div><main class="wrap">')
    rows = qm_rows(doc, lang)
    if rows:
        out.append('<div class="qm reveal">' + "".join(f"<div><b>{e(k)}</b>{e(v)}</div>" for k, v in rows) + "</div>")
    if doc.get("intro", "").strip():
        out.append(f'<section class="txtcard reveal"><h2>{e(T["intro_hdr"])}</h2>{e(doc["intro"].strip())}</section>')
    items = doc_items(steps)
    out.append(f'<section class="overview reveal" id="overview"><h2>{e(T["overview"])}</h2><ol class="timeline">')
    for n, s in items:
        if n is None:
            out.append(f'<li class="sec">{e(describe(s, lang))}</li>')
            continue
        cls = ' class="note"' if s["kind"] == "note" else ""
        out.append(f'<li{cls}><a href="#s{n}"><span class="dot">{n}</span>'
                   f'<span class="txt">{kbdify_html(e(clean_text(describe(s, lang), 160)))}</span></a></li>')
    out.append("</ol></section>")
    sec_no = 0
    for n, s in items:
        if n is None:
            sec_no += 1
            out.append(f'<div class="sechead reveal"><span>{e(T["section"])} {sec_no:02d}</span>'
                       f'<h2>{e(describe(s, lang))}</h2></div>')
            continue
        note = s["kind"] == "note"
        chip = f'<div class="chip">{e(T["note"])}</div>' if note else ""
        if show_image(s):
            data, *_ = doc_image(s, "premium", brand, False, n)
            b64 = base64.b64encode(data).decode("ascii")
            media = (f'<figure><img alt="{e(T["step"].format(n=n))}" src="data:image/jpeg;base64,{b64}"></figure>'
                     + legend_html(s, lang, brand["color"], premium=True))
        elif step_keys(s, lang):
            media = ('<div class="keys">' + "<span>+</span>".join(f"<kbd>{e(k)}</kbd>" for k in step_keys(s, lang))
                     + (f"<span>{s['count']}×</span>" if s.get("count", 1) > 1 else "") + "</div>")
        else:
            media = ""
        out.append(f'<section class="step reveal{" note" if note else ""}" id="s{n}"><div class="num">{n:02d}</div>'
                   f'<div class="body">{chip}<h3>{kbdify_html(e(describe(s, lang)))}</h3>'
                   f'<p class="det">{e(step_details(s, lang))}</p>{media}</div></section>')
    if doc.get("outro", "").strip():
        out.append(f'<section class="txtcard outro reveal"><h2>{e(T["outro_hdr"])}</h2>'
                   f'{e(doc["outro"].strip())}</section>')
    out.append(f'</main><footer>{e(T["created_with"])} {VERSION}</footer><script>{JS_PREMIUM}</script></body></html>')
    with open(path, "w", encoding="utf-8") as f:
        f.write("".join(out))


# ════════════════════════════════════════════════════════════════════════
#  Export: PowerPoint, animiertes GIF, Markdown
# ════════════════════════════════════════════════════════════════════════

def regular_font_path():
    for f in (os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "segoeui.ttf"),
              "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if os.path.exists(f):
            return f
    return None


def _pil_font(size, bold=False):
    from PIL import ImageFont
    fp = bold_font_path() if bold else regular_font_path()
    return ImageFont.truetype(fp, int(size)) if fp else ImageFont.load_default(int(size))


def wrap_px(text, font, max_w, max_lines=None):
    """Text auf Pixelbreite umbrechen (für Bilder)."""
    lines, cur = [], ""
    for word in text.split():
        trial = f"{cur} {word}".strip()
        if font.getlength(trial) <= max_w or not cur:
            cur = trial
        else:
            lines.append(cur)
            cur = word
    if cur:
        lines.append(cur)
    if max_lines and len(lines) > max_lines:
        lines = lines[:max_lines]
        while lines[-1] and font.getlength(lines[-1] + " …") > max_w:
            lines[-1] = lines[-1][:-1]
        lines[-1] = lines[-1].rstrip() + " …"
    return lines


def plain_keys(text):
    """[Strg] → Strg (für Formate ohne Tastenkappen-Darstellung)."""
    return re.sub(r"\[([^\[\]]{1,24})\]", r"\1", text)


def section_numbers(steps):
    """Fortlaufende Nummer je Abschnitt (für „ABSCHNITT 01“)."""
    out, n = {}, 0
    for i, s in enumerate(steps):
        if s["kind"] == "section":
            n += 1
            out[i] = n
    return out


def export_pptx(path, steps, title, lang, style, brand=None, doc=None):
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    brand = brand or brand_of()
    doc = doc or empty_doc()
    T = DOC[lang]
    premium, plain = style == "premium", style == "simple"
    font = "Segoe UI"
    C = lambda c: RGBColor(*[int(v) for v in c])
    color, ink = brand["color"], brand["ink"]
    GREY, DARK = (110, 110, 118), (31, 31, 35)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    SW, SH = prs.slide_width, prs.slide_height
    blank = prs.slide_layouts[6]

    def rect(slide, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE):
        s = slide.shapes.add_shape(shape, x, y, w, h)
        s.fill.solid()
        s.fill.fore_color.rgb = C(fill)
        s.line.fill.background()
        s.shadow.inherit = False
        return s

    def text(slide, x, y, w, h, value, size, col=DARK, bold=False, align=None, anchor=None, spacing=None):
        tb = slide.shapes.add_textbox(x, y, w, h)
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        if anchor:
            tf.vertical_anchor = anchor
        for i, line in enumerate(str(value).split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            if align:
                p.alignment = align
            if spacing:
                p.space_after = Pt(spacing)
            r = p.add_run()
            r.text = line
            r.font.size, r.font.bold, r.font.name = Pt(size), bold, font
            r.font.color.rgb = C(col)
        return tb

    def picture(slide, data, box, max_scale=None):
        bx, by, bw, bh = box
        with Image.open(io.BytesIO(data)) as im:
            iw, ih = im.size
        sc = min(bw / iw, bh / ih)
        if max_scale:
            sc = min(sc, max_scale)
        w, h = int(iw * sc), int(ih * sc)
        slide.shapes.add_picture(io.BytesIO(data), bx + (bw - w) // 2, by + (bh - h) // 2, w, h)

    def footer(slide, dark=False):
        text(slide, Inches(0.6), SH - Inches(0.45), Inches(9), Inches(0.3), title, 10,
             (200, 200, 205) if dark else GREY)
        if brand.get("logo") and not dark:
            try:
                with open(brand["logo"], "rb") as f:
                    picture(slide, f.read(), (SW - Inches(2.1), SH - Inches(0.55), Inches(1.5), Inches(0.38)))
            except Exception:
                pass

    def accent_bar(slide):
        rect(slide, 0, 0, Inches(0.16) if not plain else Inches(0.1), SH, color)

    # Titelfolie
    s = prs.slides.add_slide(blank)
    if premium:
        s.shapes.add_picture(io.BytesIO(cover_image(brand, 1920, 1080)), 0, 0, SW, SH)
        on = brand["on"]
    else:
        accent_bar(s)
        on = DARK
    if brand.get("logo") and not premium:
        try:
            with open(brand["logo"], "rb") as f:
                picture(s, f.read(), (SW - Inches(3.6), Inches(0.6), Inches(3), Inches(0.9)))
        except Exception:
            pass
    text(s, Inches(0.9), Inches(2.3), Inches(11.5), Inches(0.4), T["guide"].upper(), 14,
         brand["on_muted"] if premium else ink, bold=True)
    text(s, Inches(0.9), Inches(2.8), Inches(11.5), Inches(1.9), title, 44, on, bold=True)
    rows = qm_rows(doc, lang)
    if rows:
        text(s, Inches(0.9), Inches(5.4), Inches(11.5), Inches(1.4),
             "\n".join(f"{k}:  {v}" for k, v in rows), 12, brand["on_muted"] if premium else GREY)

    def text_slide(header, body):
        s = prs.slides.add_slide(blank)
        accent_bar(s)
        text(s, Inches(0.9), Inches(0.7), Inches(11.5), Inches(0.8), header, 30, ink, bold=True)
        text(s, Inches(0.9), Inches(1.7), Inches(11.5), Inches(5), body, 18, DARK, spacing=8)
        footer(s)

    if doc.get("intro", "").strip():
        text_slide(T["intro_hdr"], doc["intro"].strip())
    secs = section_numbers(steps)
    for idx, (n, st) in enumerate(doc_items(steps)):
        s = prs.slides.add_slide(blank)
        if n is None:
            if premium:
                rect(s, 0, 0, SW, SH, color)
                fg, sub = brand["on"], brand["on_muted"]
            else:
                accent_bar(s)
                fg, sub = DARK, ink
            label = f"{T['section'].upper()} {secs[idx]:02d}"
            text(s, Inches(0.9), Inches(2.6), Inches(11.5), Inches(0.5), label, 16, sub, bold=True)
            text(s, Inches(0.9), Inches(3.1), Inches(11.5), Inches(1.6), describe(st, lang), 40, fg, bold=True)
            footer(s, dark=premium)
            continue
        accent_bar(s)
        badge = rect(s, Inches(0.6), Inches(0.45), Inches(0.75), Inches(0.75), color,
                     MSO_SHAPE.OVAL if not plain else MSO_SHAPE.ROUNDED_RECTANGLE)
        tf = badge.text_frame
        tf.margin_left = tf.margin_right = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(n)
        r.font.size, r.font.bold, r.font.name = Pt(22 if n < 100 else 16), True, font
        r.font.color.rgb = C(brand["on"])
        desc = plain_keys(describe(st, lang))
        size = 22 if len(desc) < 90 else 18 if len(desc) < 170 else 15
        text(s, Inches(1.6), Inches(0.42), Inches(11.1), Inches(0.95), desc, size, DARK, bold=True,
             anchor=MSO_ANCHOR.MIDDLE)
        text(s, Inches(1.6), Inches(1.38), Inches(11.1), Inches(0.3), step_details(st, lang), 11, GREY)
        lg = legend_items(st, lang) if show_image(st) else []
        lg_h = Inches(0.34) * len(lg)
        area = (Inches(0.6), Inches(1.85), SW - Inches(1.2), SH - Inches(2.45) - lg_h)
        if show_image(st):
            data, *_ = doc_image(st, style, brand, not plain, n)
            picture(s, data, area)
            for k_, (num_, t_) in enumerate(lg):
                yy = SH - Inches(0.6) - lg_h + Inches(0.34) * k_
                b_ = rect(s, Inches(0.9), yy, Inches(0.26), Inches(0.26), color, MSO_SHAPE.OVAL)
                tf_ = b_.text_frame
                tf_.margin_left = tf_.margin_right = tf_.margin_top = tf_.margin_bottom = 0
                tf_.vertical_anchor = MSO_ANCHOR.MIDDLE
                pp_ = tf_.paragraphs[0]
                pp_.alignment = PP_ALIGN.CENTER
                rr_ = pp_.add_run()
                rr_.text = str(num_)
                rr_.font.size, rr_.font.bold, rr_.font.name = Pt(10), True, font
                rr_.font.color.rgb = C(brand["on"])
                text(s, Inches(1.3), yy - Inches(0.02), Inches(11), Inches(0.3), t_, 13, DARK)
        elif step_keys(st, lang):
            buf = io.BytesIO()
            keycaps_image(step_keys(st, lang), st.get("count", 1), height=150).save(buf, "PNG")
            picture(s, buf.getvalue(), area, max_scale=Emu(9525))      # Originalgröße (1 px = 1/96 in)
        s.notes_slide.notes_text_frame.text = f"{T['step'].format(n=n)}: {desc}\n{step_details(st, lang)}"
        footer(s)
    if doc.get("outro", "").strip():
        text_slide(T["outro_hdr"], doc["outro"].strip())
    prs.core_properties.title = title
    prs.save(path)


def export_gif(path, steps, title, lang, style, brand=None, doc=None, width=1280):
    """Animiertes GIF: ein Bild pro Schritt mit Beschriftung – ideal zum Verschicken per Teams/Mail."""
    brand = brand or brand_of()
    doc = doc or empty_doc()
    T = DOC[lang]
    color, on = brand["color"], brand["on"]
    W, BAR = width, 150
    H = BAR + round(width * 9 / 16)
    f_desc, f_num, f_det = _pil_font(30, True), _pil_font(34, True), _pil_font(20)
    f_big, f_small = _pil_font(56, True), _pil_font(24, True)
    frames, durations = [], []

    def centered(d, y, lines, font, fill, gap=12):
        for line in lines:
            d.text((W / 2, y), line, font=font, fill=fill, anchor="mt")
            y += font.size + gap
        return y

    def title_frame(kicker, head, sub=None):
        im = Image.new("RGB", (W, H), color)
        d = ImageDraw.Draw(im)
        lines = wrap_px(head, f_big, W - 200, 3)
        y = H / 2 - (len(lines) * 70) / 2 - 20
        d.text((W / 2, y - 50), kicker, font=f_small, fill=brand["on_muted"], anchor="mt")
        y = centered(d, y, lines, f_big, on, 14)
        if sub:
            centered(d, y + 20, wrap_px(sub, f_det, W - 260, 3), f_det, brand["on_muted"], 8)
        return im

    frames.append(title_frame(T["guide"].upper(), title, doc.get("intro", "").strip()[:260] or None))
    durations.append(2600)
    secs = section_numbers(steps)
    for idx, (n, st) in enumerate(doc_items(steps)):
        if n is None:
            frames.append(title_frame(f"{T['section'].upper()} {secs[idx]:02d}", describe(st, lang)))
            durations.append(1800)
            continue
        im = Image.new("RGB", (W, H), (244, 244, 246))
        d = ImageDraw.Draw(im)
        d.rectangle([0, 0, W, BAR], fill=(255, 255, 255))
        d.rectangle([0, BAR - 4, W, BAR], fill=color)
        r = 34
        d.ellipse([40, BAR / 2 - r - 8, 40 + 2 * r, BAR / 2 + r - 8], fill=color)
        d.text((40 + r, BAR / 2 - 8), str(n), font=f_num if n < 100 else f_desc, fill=on, anchor="mm")
        desc = plain_keys(describe(st, lang))
        lines = wrap_px(desc, f_desc, W - 170, 3)
        fd = f_desc if len(lines) < 3 else _pil_font(24, True)
        lines = wrap_px(desc, fd, W - 170, 3)
        y = BAR / 2 - 8 - len(lines) * (fd.size + 6) / 2
        for line in lines:
            d.text((130, y), line, font=fd, fill=(31, 31, 35))
            y += fd.size + 6
        d.text((130, BAR - 30), step_details(st, lang), font=f_det, fill=(120, 120, 128), anchor="ls")
        legend = legend_items(st, lang) if show_image(st) else []
        area = (30, BAR + 24, W - 60, H - BAR - 48 - 34 * len(legend))
        for k, (num, text) in enumerate(legend):
            ly = H - 24 - 34 * (len(legend) - k) + 17
            d.ellipse([40, ly - 14, 68, ly + 14], fill=color)
            d.text((54, ly), str(num), font=f_det, fill=on, anchor="mm")
            d.text((82, ly), wrap_px(text, f_det, W - 130, 1)[0], font=f_det, fill=(31, 31, 35), anchor="lm")
        pic = None
        if show_image(st):
            data, *_ = doc_image(st, style, brand, False, n)
            pic = Image.open(io.BytesIO(data)).convert("RGB")
        elif step_keys(st, lang):
            pic = keycaps_image(step_keys(st, lang), st.get("count", 1), height=120)
        if pic is not None:
            sc = min(area[2] / pic.width, area[3] / pic.height, 1.0 if pic.mode == "RGBA" else 9)
            pic = pic.resize((max(1, round(pic.width * sc)), max(1, round(pic.height * sc))), Image.LANCZOS)
            x = area[0] + (area[2] - pic.width) // 2
            yy = area[1] + (area[3] - pic.height) // 2
            if pic.mode == "RGBA":
                im.paste(pic, (x, yy), pic)
            else:
                d.rectangle([x - 1, yy - 1, x + pic.width, yy + pic.height], outline=(215, 215, 220))
                im.paste(pic, (x, yy))
        frames.append(im)
        durations.append(min(6500, 2600 + len(desc) * 22))
    if doc.get("outro", "").strip():
        frames.append(title_frame(T["outro_hdr"].upper(), doc["outro"].strip()[:160]))
        durations.append(3200)
    pal = [f.convert("P", palette=Image.ADAPTIVE, colors=255) for f in frames]
    pal[0].save(path, save_all=True, append_images=pal[1:], duration=durations, loop=0, optimize=True,
                disposal=1)


def export_md(path, steps, title, lang, style, brand=None, doc=None):
    """Markdown (Wiki, Confluence, GitLab, Azure DevOps) mit Bilder-Ordner daneben."""
    brand = brand or brand_of()
    doc = doc or empty_doc()
    T = DOC[lang]
    stem = os.path.splitext(os.path.basename(path))[0]
    folder_name = re.sub(r"\s+", "_", stem) + "_img"
    folder = os.path.join(os.path.dirname(os.path.abspath(path)), folder_name)
    esc = lambda t: htmllib.escape(t, quote=False).replace("|", "\\|")
    md = lambda t: kbdify_html(esc(t))
    out = [f"# {esc(title)}", ""]
    rows = qm_rows(doc, lang)
    if rows:
        out += ["| | |", "|---|---|"] + [f"| **{esc(k)}** | {esc(v)} |" for k, v in rows] + [""]
    if doc.get("intro", "").strip():
        out += [f"## {esc(T['intro_hdr'])}", "", esc(doc["intro"].strip()).replace("\n", "  \n"), ""]
    items = doc_items(steps)
    if any(n is None for n, _ in items):
        out += [f"## {esc(T['overview'])}", ""]
        for n, st in items:
            if n is None:
                out.append(f"- **{esc(describe(st, lang))}**")
        out.append("")
    for n, st in items:
        if n is None:
            out += [f"## {esc(describe(st, lang))}", ""]
            continue
        prefix = f"{esc(T['note'])}: " if st["kind"] == "note" else ""
        out += [f"### {n}. {prefix}{md(describe(st, lang))}", ""]
        if show_image(st):
            os.makedirs(folder, exist_ok=True)
            data, *_ = doc_image(st, style, brand, False, n)
            name = f"{T['step'].format(n='').strip().lower()}-{n:02d}.jpg"
            name = re.sub(r"[^\w.-]+", "-", name)
            with open(os.path.join(folder, name), "wb") as f:
                f.write(data)
            out += [f"![{esc(T['step'].format(n=n))}]({folder_name}/{name})", ""]
            lg = legend_items(st, lang)
            if lg:
                out += [f"**{num}** – {esc(t)}  " for num, t in lg] + [""]
        elif step_keys(st, lang):
            caps = " + ".join(f"<kbd>{esc(k)}</kbd>" for k in step_keys(st, lang))
            out += [caps + (f" ({st['count']}×)" if st.get("count", 1) > 1 else ""), ""]
        out += [f"<sub>{esc(step_details(st, lang))}</sub>", ""]
    if doc.get("outro", "").strip():
        out += [f"## {esc(T['outro_hdr'])}", "", esc(doc["outro"].strip()).replace("\n", "  \n"), ""]
    out += ["---", f"<sub>{esc(T['created_with'])} {VERSION}</sub>", ""]
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(out))


EXPORTERS = {"docx": export_docx, "pdf": export_pdf, "html": export_html,
             "pptx": export_pptx, "gif": export_gif, "md": export_md}


def file_stem(title, lang):
    """Titel als Dateiname."""
    return re.sub(r'[\\/:*?"<>|]+', "_", title or DOC[lang]["title_default"]).strip() or "Stepwise"


def export_targets(base, formats, langs):
    """[(Format, Sprache, Pfad)]; die Sprache steht nur bei mehreren Sprachen im Namen."""
    return [(f, l, f"{base}_{LANG_SHORT[l]}.{f}" if len(langs) > 1 else f"{base}.{f}")
            for l in langs for f in formats]


def free_base(folder, name, formats, langs):
    """Basisname im Ordner, bei dem keine vorhandene Datei überschrieben wird."""
    stem = base = os.path.join(folder, name)
    n = 2
    while any(os.path.exists(path) for _, _, path in export_targets(base, formats, langs)):
        base, n = f"{stem} ({n})", n + 1
    return base


def export_guide(base, formats, langs, title, steps, style, brand, doc):
    """Schreibt alle Dateien. Gibt (geschriebene Pfade, [(Format, Fehlertext)]) zurück."""
    done, errors = [], []
    defaults = {DOC[l]["title_default"] for l in LANGS}
    for f, lang, target in export_targets(base, formats, langs):
        doc_title = DOC[lang]["title_default"] if (not title or title in defaults) else title
        try:
            EXPORTERS[f](target, steps, doc_title, lang, style, brand, doc)
            done.append(target)
        except Exception as e:
            log(traceback.format_exc())
            errors.append((f, str(e)))
    return done, errors


# ════════════════════════════════════════════════════════════════════════
#  Aufnahme
# ════════════════════════════════════════════════════════════════════════

class Recorder:
    """Globale Maus-/Tastatur-Hooks + Worker-Thread für Screenshots und UI Automation.

    Die Hook-Callbacks legen nur Ereignisse in eine Queue (Windows entfernt Hooks,
    die zu lange brauchen). Alles Aufwendige passiert im Worker-Thread.
    """

    def __init__(self, settings, ui_queue, steps=None):
        self.s = settings
        self.ui_q = ui_queue
        self.steps = steps if steps is not None else []
        self.ev_q = queue.Queue()
        self.running = False
        self.paused = False
        self.combos = {frozenset(settings[k].split("+")): k.split("_")[1] for k in HOTKEYS}
        self._hot_vks = set()
        self._pending = None
        self._typing = None
        self._scroll = None
        self._note_shot = None
        self._last_click = None
        self._pkey = None              # Tastenschritt, dessen Screenshot noch aussteht
        self._dbl_watch = None         # Doppelklick, nach dem auf ein neues Fenster gewartet wird
        self._url_cache = {}
        self.kb = self.ms = self.worker = None
        try:
            self.dbl_time = user32.GetDoubleClickTime() / 1000.0 if IS_WIN else 0.5
        except Exception:
            self.dbl_time = 0.5

    @property
    def mode(self):
        return self.s.get("capture_mode", "window")

    # ── Steuerung ──
    def start(self):
        from pynput import keyboard, mouse
        self.running = True
        self.worker = threading.Thread(target=self._work, daemon=True)
        self.worker.start()
        self.kb = keyboard.Listener(on_press=self._on_press, win32_event_filter=self._kb_filter)
        self.ms = mouse.Listener(on_click=self._on_click, on_scroll=self._on_scroll)
        self.kb.start()
        self.ms.start()

    def stop(self):
        self.running = False
        for listener in (self.kb, self.ms):
            try:
                if listener:
                    listener.stop()
            except Exception:
                pass
        if self.worker:
            self.ev_q.put(None)
            self.worker.join(timeout=15)
        return self.steps

    def request_note_shot(self):
        self.ev_q.put(("note_shot", time.time()))

    def request_shot(self):
        """Einzelnes Bildschirmfoto als Schritt."""
        self.ev_q.put(("shot", time.time()))

    def add_note(self, text):
        self.ev_q.put(("note", time.time(), text))

    # ── Hook-Callbacks (müssen schnell sein) ──
    def _kb_filter(self, msg, data):
        vk = data.vkCode
        if msg in (WM_KEYDOWN, WM_SYSKEYDOWN):
            tok = vk_to_token(vk)
            if tok not in MODIFIERS:
                action = self.combos.get(frozenset(current_modifiers() | {tok}))
                if action:
                    if vk not in self._hot_vks:      # Auto-Repeat ignorieren
                        self._hot_vks.add(vk)
                        if action == "note":
                            self.request_note_shot()  # Screenshot sofort, bevor das Notizfenster erscheint
                        elif action == "shot":
                            self.request_shot()
                        self.ui_q.put(("hotkey", action))
                    self.kb.suppress_event()          # Tastenkürzel nicht an andere Programme weitergeben
        elif msg in (WM_KEYUP, WM_SYSKEYUP) and vk in self._hot_vks:
            self._hot_vks.discard(vk)
            self.kb.suppress_event()
        return True

    def _on_press(self, key):
        if self.paused or not self.running:
            return
        vk = getattr(key, "vk", None)
        if vk is None:
            vk = getattr(getattr(key, "value", None), "vk", None)
        tok = vk_to_token(vk)
        if tok is None or tok in MODIFIERS:
            return
        char = getattr(key, "char", None)
        mods = current_modifiers()
        if tok == "space":
            char = " "
        elif not char and vk is not None:
            char = fallback_char(vk, mods)      # Ziffernblock liefert sonst kein Zeichen
        self.ev_q.put(("key", time.time(), tok, char, mods))

    def _on_click(self, x, y, button, pressed):
        if self.paused or not self.running:
            return
        self.ev_q.put(("mouse", time.time(), int(x), int(y), button.name, pressed, pressed and text_cursor()))

    def _on_scroll(self, x, y, dx, dy):
        if self.paused or not self.running or not self.s.get("record_scroll", True):
            return
        self.ev_q.put(("scroll", time.time(), int(x), int(y), dx, dy))

    # ── Worker ──
    def _work(self):
        try:
            import mss
            import uiautomation as auto
        except Exception as e:
            self.ui_q.put(("error", f"{type(e).__name__}: {e}"))
            return
        self.auto = auto
        handlers = {"mouse": self._handle_mouse, "key": self._handle_key, "scroll": self._handle_scroll,
                    "note_shot": self._handle_note_shot, "note": self._handle_note, "shot": self._handle_shot}
        try:
            with auto.UIAutomationInitializerInThread(), mss.mss() as sct:
                self.sct = sct
                while True:
                    try:
                        ev = self.ev_q.get(timeout=0.15)
                    except queue.Empty:
                        self._idle()
                        continue
                    if ev is None:
                        self._flush_key()
                        self._flush_scroll()
                        self._flush_typing()
                        break
                    try:
                        handlers[ev[0]](*ev[1:])
                    except Exception:
                        log(traceback.format_exc())
        except Exception:
            log(traceback.format_exc())
            self.ui_q.put(("error", traceback.format_exc(limit=2)))

    def _add(self, step):
        if (self.s.get("auto_zoom", True) and self.mode != "click" and step.get("click")
                and step["kind"] in ("click", "double", "right", "middle", "type", "drag")):
            try:
                with Image.open(io.BytesIO(step["img"])) as im:
                    w, h = im.size
                c = step["click"]
                r = c.get("rect")
                focus = c.get("pt") or ([(r[0] + r[2]) // 2, (r[1] + r[3]) // 2] if r else None)
                z = auto_zoom_box(w, h, focus, r, c.get("end"))
                if z:
                    step["zoom"] = z
            except Exception:
                log(traceback.format_exc())
        if step.get("win"):
            try:
                self._enrich_win(step["win"])
            except Exception:
                log(traceback.format_exc())
        self.steps.append(step)
        self._notify()

    def _notify(self):
        self.ui_q.put(("count", len(self.steps)))

    def _grab(self, x, y):
        """Screenshot des Monitors, auf dem (x, y) liegt (bzw. aller Monitore)."""
        mons = self.sct.monitors
        if (self.mode == "screen" and self.s.get("all_monitors")) or len(mons) < 2:
            mon = mons[0]
        else:
            mon = next((m for m in mons[1:] if m["left"] <= x < m["left"] + m["width"]
                        and m["top"] <= y < m["top"] + m["height"]), mons[1])
        raw = self.sct.grab(mon)
        img = Image.frombytes("RGB", raw.size, raw.bgra, "raw", "BGRX")
        return img, (mon["left"], mon["top"])

    def _element(self, ctrl):
        if not ctrl:
            return None
        try:
            name = clean_text(ctrl.Name)
            typ = (ctrl.ControlTypeName or "").replace("Control", "")
            if not name and typ in GENERIC_TYPES | {"Image", "Text"}:
                parent = ctrl.GetParentControl()
                ptype = (parent.ControlTypeName or "").replace("Control", "") if parent else ""
                if parent and parent.Name and ptype not in ("Window", "Pane"):
                    ctrl, name, typ = parent, clean_text(parent.Name), ptype
            el = {"name": name, "type": typ}
            try:
                r = ctrl.BoundingRectangle
                el["rect"] = (r.left, r.top, r.right, r.bottom)
            except Exception:
                pass
            try:
                el["pw"] = bool(ctrl.IsPassword)
            except Exception:
                el["pw"] = False
            return el
        except Exception:
            return None

    def _element_at(self, x, y):
        try:
            return self._element(self.auto.ControlFromPoint(x, y))
        except Exception:
            return None

    def _scroll_target(self, x, y):
        """Sucht den scrollbaren Container (Liste, Dokument …) unter dem Mauszeiger."""
        try:
            ctrl = self.auto.ControlFromPoint(x, y)
            for _ in range(6):
                if not ctrl:
                    break
                typ = (ctrl.ControlTypeName or "").replace("Control", "")
                if typ in SCROLL_CONTAINERS:
                    el = self._element(ctrl)
                    if el:
                        el.pop("rect", None)
                    return el
                if typ == "Window":
                    break
                ctrl = ctrl.GetParentControl()
        except Exception:
            pass
        return None

    @staticmethod
    def _mon_rect(img, off):
        return (off[0], off[1], off[0] + img.width, off[1] + img.height)

    def _window_region(self, win):
        """Hauptfenster + zugehörige Popups (Menüs, Dropdowns) desselben Programms."""
        if not win or win.get("kind") != "window" or not win.get("hwnd"):
            return None                      # Taskleiste/Desktop → ganzer Bildschirm
        rect = window_rect(win["hwnd"])
        if not rect:
            return None
        fg = window_info(user32.GetForegroundWindow())
        if fg.get("hwnd") and fg["hwnd"] != win["hwnd"] and fg.get("pid") == win.get("pid"):
            rect = rect_union(rect, window_rect(fg["hwnd"]))
        region = rect_expand(rect, CROP_MARGIN)
        # nie über den Arbeitsbereich hinaus – sonst landet bei maximierten Fenstern die Taskleiste im Bild
        return rect_intersect(region, work_area(win["hwnd"])) or region

    def _grab_at(self, x, y, win):
        """Screenshot rund um einen Punkt, je nach Modus zugeschnitten."""
        img, off = self._grab(x, y)
        if self.mode == "window":
            region = self._window_region(win)
        elif self.mode == "click":
            region = click_region(x, y, self._mon_rect(img, off))
        else:
            region = None
        return crop_region(img, off, region)

    def _grab_window(self, hwnd, el=None):
        """Screenshot für Tastatur-Schritte, je nach Modus zugeschnitten."""
        x, y = window_center(hwnd)
        img, off = self._grab(x, y)
        if self.mode == "screen":
            return img, off
        if self.mode == "click" and el and el.get("rect"):
            l, t, r, b = el["rect"]
            region = click_region((l + r) // 2, (t + b) // 2, self._mon_rect(img, off))
        else:
            region = self._window_region(window_info(hwnd))
        return crop_region(img, off, region)

    @staticmethod
    def _rel_rect(el, off):
        if el and el.get("rect"):
            l, t, r, b = el["rect"]
            return (l - off[0], t - off[1], r - off[0], b - off[1])
        return None

    # Maus
    def _handle_mouse(self, t, x, y, button, pressed, text=False):
        if pressed:
            self._check_dbl(t)
            self._flush_key()
            self._flush_scroll()
            self._flush_typing()
            win = window_at(x, y)
            if win.get("own"):
                self._pending = None
                return
            img, off = self._grab(x, y)          # Screenshot zuerst – so nah wie möglich am Klick
            el = self._element_at(x, y)
            if self.mode == "window":
                region = self._window_region(win)
            elif self.mode == "click":
                region = click_region(x, y, self._mon_rect(img, off))
            else:
                region = None
            self._pending = dict(t=t, x=x, y=y, button=button, img=img, off=off, el=el, win=win,
                                 region=region, text=text)
            return
        p = self._pending
        if not p or p["button"] != button:
            return
        self._pending = None
        region = p["region"]
        if button == "left" and math.hypot(x - p["x"], y - p["y"]) > DRAG_THRESHOLD:
            el2 = self._element_at(x, y)
            if self.mode == "window" and region:
                region = rect_union(region, self._window_region(window_at(x, y)))
            elif self.mode == "click":
                region = rect_union(region, click_region(x, y, self._mon_rect(p["img"], p["off"])))
            mark = p["text"]                  # mit dem Textzeiger gezogen = Text markiert
            # beim Markieren erst jetzt fotografieren, damit die Markierung im Bild ist
            full, off = self._grab(p["x"], p["y"]) if mark else (p["img"], p["off"])
            img, off = crop_region(full, off, region)
            pt = (p["x"] - off[0], p["y"] - off[1])
            end = (x - off[0], y - off[1])
            if mark:    # Rahmen um die Markierung statt Pfeil quer durch den Text
                # shortcut: Rahmen aus Anfangs-/Endpunkt; bei mehrzeiligem Markieren ggf. zu schmal
                box = (min(pt[0], end[0]), min(pt[1], end[1]) - 14, max(pt[0], end[0]), max(pt[1], end[1]) + 14)
                cl = click_layer(img, rect=box)
                pt = ((pt[0] + end[0]) // 2, (pt[1] + end[1]) // 2)
            else:
                cl = click_layer(img, pt, self._rel_rect(p["el"], off), end)
            self._add(dict(kind="drag", mark=mark, t=t, _t=t, x=p["x"], y=p["y"], x2=x, y2=y, el=p["el"], el2=el2,
                           win=p["win"], pt=focus_point(img, pt), click=cl, img=encode_jpeg(img)))
            self._last_click = None
            return
        kind = {"left": "click", "right": "right", "middle": "middle"}.get(button, "click")
        lc = self._last_click
        if (kind == "click" and lc and lc["kind"] == "click" and p["t"] - lc["_press"] <= self.dbl_time
                and abs(p["x"] - lc["x"]) <= 5 and abs(p["y"] - lc["y"]) <= 5):
            lc["kind"] = "double"
            self._last_click = None
            # beobachten, ob der Doppelklick ein Programm/Fenster öffnet
            self._dbl_watch = dict(step=lc, t=t, hwnd=(lc.get("win") or {}).get("hwnd"))
            self._notify()
            return
        img, off = crop_region(p["img"], p["off"], region)
        pt = (p["x"] - off[0], p["y"] - off[1])
        step = dict(kind=kind, t=p["t"], _t=t, _press=p["t"], x=p["x"], y=p["y"], el=p["el"],
                    win=p["win"], pt=focus_point(img, pt), click=click_layer(img, pt, self._rel_rect(p["el"], off)),
                    img=encode_jpeg(img))
        self._add(step)
        self._last_click = step if kind == "click" else None

    def _check_dbl(self, now):
        """Nach einem Doppelklick: Hat sich ein neues Fenster geöffnet? Dann „öffnet …“ ergänzen."""
        w = self._dbl_watch
        if not w or now - w["t"] < 0.9:
            return
        self._dbl_watch = None
        if now - w["t"] > 8 or not IS_WIN:
            return
        fg = window_info(user32.GetForegroundWindow())
        if fg.get("hwnd") and fg["hwnd"] != w["hwnd"] and fg.get("title") and not fg.get("own") \
                and fg.get("kind") == "window":
            w["step"]["opens"] = self._enrich_win(dict(fg)).get("page") or fg["title"]
            self._notify()

    # Scrollen
    def _handle_scroll(self, t, x, y, dx, dy):
        win = window_at(x, y)
        if win.get("own"):
            return
        self._flush_key()
        direction = "down" if dy < 0 else "up" if dy > 0 else "right" if dx > 0 else "left"
        sc = self._scroll
        if sc and (sc["dir"] != direction or sc["hwnd"] != win.get("hwnd") or t - sc["last"] > 2.0):
            self._flush_scroll()
            sc = None
        if not sc:
            self._flush_typing()
            sc = self._scroll = dict(t=t, last=t, x=x, y=y, dir=direction, hwnd=win.get("hwnd"), win=win,
                                     el=self._scroll_target(x, y), n=0)
        sc["n"] += abs(dy) or abs(dx)
        sc["last"] = t

    def _flush_scroll(self):
        sc, self._scroll = self._scroll, None
        if not sc:
            return
        img, off = self._grab_at(sc["x"], sc["y"], sc["win"])    # Bild nach dem Scrollen
        self._add(dict(kind="scroll", t=sc["t"], _t=sc["last"], x=sc["x"], y=sc["y"], dir=sc["dir"],
                       n=sc["n"], el=sc["el"], win=sc["win"],
                       pt=focus_point(img, (sc["x"] - off[0], sc["y"] - off[1])), img=encode_jpeg(img)))

    # Notizen und Bildschirmfoto per Tastenkürzel
    def _fg_shot(self):
        hwnd = user32.GetForegroundWindow() if IS_WIN else None
        win = window_info(hwnd)
        if win.get("own"):
            win = {}
        img, _ = self._grab_window(hwnd)
        return img, win

    def _handle_note_shot(self, t):
        self._flush_key()
        self._flush_scroll()
        self._flush_typing()
        img, win = self._fg_shot()
        self._note_shot = (img, win, t)

    def _handle_note(self, t, text):
        shot = self._note_shot
        self._note_shot = None
        if not shot:
            img, win = self._fg_shot()
            shot = (img, win, t)
        img, win, t0 = shot
        self._add(dict(kind="note", note=text, t=t0, _t=t, win=win, img=encode_jpeg(img)))

    def _handle_shot(self, t):
        self._flush_key()
        self._flush_scroll()
        self._flush_typing()
        img, win = self._fg_shot()
        self._add(dict(kind="shot", t=t, _t=t, win=win, img=encode_jpeg(img)))

    # Tastatur
    def _handle_key(self, t, tok, char, mods):
        self._flush_scroll()
        hwnd = user32.GetForegroundWindow() if IS_WIN else None
        win = window_info(hwnd)
        if win.get("own"):
            return
        typing_ok = not (mods - {"shift"}) or {"ctrl", "alt"} <= mods   # AltGr = Strg+Alt
        if char and char.isprintable() and typing_ok:
            self._flush_key()
            if self._typing and self._typing["hwnd"] != hwnd:
                self._flush_typing()
            if not self._typing:
                try:
                    el = self._element(self.auto.GetFocusedControl())
                except Exception:
                    el = None
                self._typing = dict(t=t, hwnd=hwnd, win=win, el=el, text="", shot=None, last=t)
            self._typing["text"] += char
            self._typing["last"], self._typing["shot"] = t, None
            return
        if tok == "backspace" and not (mods - {"shift"}) and self._typing:
            self._typing["text"] = self._typing["text"][:-1]
            self._typing["last"], self._typing["shot"] = t, None
            return
        # Enter/Tab direkt nach einer Eingabe → an die Eingabe anhängen statt eigener Schritt
        if tok in ("enter", "tab") and not (mods - {"shift"}) and self.s.get("merge_keys", True):
            if self._typing and self._typing["text"]:
                self._flush_typing(confirm=tok)
                return
            last = self.steps[-1] if self.steps else None
            if (last and last["kind"] == "type" and not last.get("confirm") and t - last.get("_t", 0) < 2.0
                    and (last.get("win") or {}).get("hwnd") == win.get("hwnd")):
                last["confirm"] = tok
                self._notify()
                return
        self._flush_typing()
        if not (mods - {"shift"} or tok in SINGLE_KEYS):
            return
        keys = order_tokens(mods | {tok})
        pk = self._pkey
        if pk and pk["keys"] == keys and pk["hwnd"] == hwnd and t - pk["last"] < 2.0:
            pk["count"] += 1                       # gleiche Taste mehrmals → ein Schritt mit „(3×)“
            pk["last"], pk["due"] = t, t + KEY_SHOT_DELAY
            return
        self._flush_key()
        # Screenshot kurz NACH dem Tastendruck – dann zeigt er das Ergebnis (Dialog, Suchtreffer …)
        self._pkey = dict(keys=keys, t=t, last=t, due=t + KEY_SHOT_DELAY, hwnd=hwnd, win=win, count=1)

    def _flush_key(self):
        pk, self._pkey = self._pkey, None
        if not pk:
            return
        img, _ = self._grab_window(pk["hwnd"])
        step = dict(kind="key", keys=pk["keys"], t=pk["t"], _t=pk["last"], win=pk["win"], count=pk["count"],
                    img=encode_jpeg(img))
        if self.s.get("keys_no_image", True):
            step["show_img"] = False
        self._add(step)

    def _idle(self):
        now = time.time()
        self._check_dbl(now)
        if self._pkey and now >= self._pkey["due"]:
            self._flush_key()
        if self._scroll and now - self._scroll["last"] > 0.9:
            self._flush_scroll()
        ty = self._typing
        if ty and ty["shot"] is None and now - ty["last"] > 0.3:
            ty["shot"] = self._grab_window(ty["hwnd"], ty["el"])

    @staticmethod
    def _same_target(click, el, win):
        """Gehört der vorherige Klick zum selben Eingabefeld wie die Eingabe?"""
        cel = click.get("el") or {}
        if (click.get("win") or {}).get("hwnd") != (win or {}).get("hwnd"):
            return False
        if cel.get("rect") and el and el.get("rect"):
            a, b = cel["rect"], el["rect"]
            if a[0] < b[2] and b[0] < a[2] and a[1] < b[3] and b[1] < a[3]:
                return True
        if cel.get("name") and el and cel.get("name") == el.get("name") and cel.get("type") == el.get("type"):
            return True
        return not cel.get("name") or cel.get("type") in GENERIC_TYPES | {"Edit", "Document", "Text"}

    def _flush_typing(self, confirm=None):
        ty, self._typing = self._typing, None
        if not ty or not ty["text"]:
            return
        img, off = ty["shot"] or self._grab_window(ty["hwnd"], ty["el"])
        el = ty["el"]
        rel = self._rel_rect(el, off)
        pt = focus_point(img, ((rel[0] + rel[2]) // 2, (rel[1] + rel[3]) // 2)) if rel else None
        step = dict(kind="type", t=ty["t"], _t=ty["last"], win=ty["win"], el=el, n=len(ty["text"]),
                    pt=pt, click=click_layer(img, None, rel), img=encode_jpeg(img))
        if el and el.get("pw") and rel and self.s.get("auto_redact_pw", True):
            # Passwortfeld automatisch schwärzen – als Ebene, also im Bild-Editor wieder entfernbar
            step["redact"] = [{"box": scaled(rel, store_scale(img)), "mode": "black", "auto": "pw"}]
        if confirm:
            step["confirm"] = confirm
        if el and el.get("pw"):
            step["password"] = True
        elif self.s.get("record_text", True):
            step["text"] = ty["text"]
        else:
            step["text"] = None
        # Klick ins Feld unmittelbar davor → in die Eingabe aufnehmen (ein Schritt statt zwei)
        last = self.steps[-1] if self.steps else None
        if (self.s.get("merge_clicks", True) and last and last["kind"] == "click"
                and ty["t"] - last.get("_t", 0) < 15 and self._same_target(last, el, ty["win"])):
            self.steps.pop()
            if self._last_click is last:
                self._last_click = None
            if not step.get("pt") and last.get("pt"):
                step["pt"] = last["pt"]
            step["t"] = last["t"]
        self._add(step)

    # ── Browser: Seitentitel und Adresse statt Fenstername ──
    def _enrich_win(self, win):
        if not win or win.get("page") is not None:
            return win
        if (win.get("proc") or "").lower() in BROWSERS and win.get("title"):
            win["page"] = browser_page_title(win["title"])
            host = self._browser_host(win.get("hwnd"))
            if host:
                win["host"] = host
        return win

    def _browser_host(self, hwnd):
        if not hwnd:
            return None
        now = time.time()
        hit = self._url_cache.get(hwnd)
        if hit and now - hit[0] < 4:
            return hit[1]
        host = None
        try:
            edit = self.auto.ControlFromHandle(hwnd).EditControl(searchDepth=18)
            if edit.Exists(0, 0):
                host = url_host(edit.GetValuePattern().Value)
        except Exception:
            pass
        self._url_cache[hwnd] = (now, host)
        return host

# ════════════════════════════════════════════════════════════════════════
#  Anleitung: Zustand und Änderungen (ohne Oberfläche)
# ════════════════════════════════════════════════════════════════════════

class _Snapshot(list):
    """Schritte eines Rückgängig-Stands samt Papierkorb – sonst wäre Zurückgeholtes nach „Rückgängig“ weg."""
    trash = ()


class Guide:
    """Schritte, Dokumentangaben, Papierkorb und „Rückgängig“ einer Anleitung."""

    def __init__(self):
        self.steps, self.trash, self.doc = [], [], empty_doc()
        self.undo_stack = []
        self.saved = True

    def load(self, proj, saved):
        """Inhalt aus load_project()/read_recovery() übernehmen."""
        self.steps, self.doc, self.trash = proj["steps"], proj["doc"], proj["trash"]
        self.undo_stack, self.saved = [], saved

    def discard(self):
        """Alles verwerfen, bevor neu aufgenommen wird (Schritte bleiben per „Rückgängig“ holbar)."""
        self.snapshot()
        self.steps, self.trash, self.doc = [], [], empty_doc()

    def snapshot(self):
        state = _Snapshot(dict(s, custom=dict(s["custom"]) if isinstance(s.get("custom"), dict)
                               else s.get("custom"),
                               **{k: copy.deepcopy(s[k]) for k in LAYER_KEYS if k in s})
                          for s in self.steps)
        state.trash = list(self.trash)
        self.undo_stack.append(state)
        del self.undo_stack[:-UNDO_LIMIT]

    def undo(self):
        if not self.undo_stack:
            return False
        state = self.undo_stack.pop()
        self.steps, self.trash = list(state), list(state.trash)
        return True

    def mark_changed(self):
        self.saved = not self.steps and not self.undo_stack

    def finish_recording(self, recorded, start, insert, settings):
        """Nachbearbeitung nach dem Stoppen. recorded = Schritte des Rekorders; ohne insert enthält die
        Liste ab Index 0 auch die schon vorhandenen Schritte. insert = (Position, ersetzen) oder None.
        Gibt die neu hinzugekommenen Schritte zurück."""
        if insert:
            start, new = insert[0], list(recorded)
        else:
            new = recorded[start:]
            self.steps = recorded[:start]
        if settings.get("merge_menus", True):     # „Datei › Speichern unter“ als ein Schritt
            new = merge_menus(new)
        if settings.get("auto_clean", True):      # Leerlauf-Klicks dieser Aufnahme in den Papierkorb
            new, trash = clean_steps(new)
            for t_ in trash:
                t_["_orig"] += start
            self.trash += trash
        if insert and not new:          # nichts aufgenommen: der zu ersetzende Schritt bleibt
            return new
        if insert:
            tail = self.steps[start + (1 if insert[1] else 0):]
            self.steps = self.steps[:start] + new + tail
        else:
            self.steps = self.steps + new
        self.saved = not self.steps
        return new

    def delete(self, i):
        if i is None or not (0 <= i < len(self.steps)):
            return False
        self.snapshot()
        del self.steps[i]
        return True

    def clear(self):
        self.snapshot()
        self.steps = []

    def move(self, src, ins):
        """Schritt src vor die Position ins ziehen. Gibt den neuen Index zurück, None = unverändert."""
        if ins is None or ins in (src, src + 1):
            return None
        dst = ins - 1 if ins > src else ins
        self.snapshot()
        self.steps.insert(dst, self.steps.pop(src))
        return dst

    def merge(self, keep, other, lang):
        """Zwei benachbarte Schritte zu einem machen: Texte in Dokumentreihenfolge, Bild und Markierungen
        von keep. Gibt den neuen Index zurück, None = nicht möglich."""
        if abs(keep - other) != 1 or not all(0 <= i < len(self.steps) and self.steps[i]["kind"] != "section"
                                             for i in (keep, other)):
            return None
        self.snapshot()
        at = min(keep, other)

        def joined(lang_):
            texts = [describe(s, lang_).strip() for s in self.steps[at:at + 2]]
            return " ".join(t if t.endswith((".", "!", "?", ":", "…")) else t + "." for t in texts if t)

        step = dict(self.steps[keep])
        if step["kind"] == "note":
            step["note"] = joined(lang)
            step.pop("custom", None)
        else:       # je Sprache festhalten, damit auch jeder Export beide Texte enthält
            step["custom"] = {l: joined(l) for l in LANGS}
        self.steps[at:at + 2] = [step]
        return at

    def restore_trash(self, items):
        self.snapshot()
        for t_ in sorted(items, key=lambda x: x.get("_orig", 0)):
            if t_ in self.trash:
                self.trash.remove(t_)
            step = {k: v for k, v in t_.items() if k != "_orig"}
            self.steps.insert(min(t_.get("_orig", len(self.steps)), len(self.steps)), step)

    # Die Textänderungen legen keinen Rückgängig-Punkt an: Beim Tippen setzt der Aufrufer
    # einmal snapshot() je Bearbeitung, nicht je Anschlag.
    def set_text(self, i, text, lang):
        s = self.steps[i]
        if s["kind"] == "note":
            if text:
                s["note"] = text
        elif s["kind"] == "section":
            s["title"] = text
        else:
            base = describe({**s, "custom": None}, lang)
            c = s.get("custom")
            c = dict(c) if isinstance(c, dict) else ({lang: c} if c else {})
            if text and text != base:
                c[lang] = text
            else:
                c.pop(lang, None)
            if c:
                s["custom"] = c
            else:
                s.pop("custom", None)

    def reset_text(self, i, lang):
        """Eigenen Text verwerfen, wieder den automatischen zeigen."""
        self.snapshot()
        s = self.steps[i]
        c = dict(s.get("custom") or {}) if isinstance(s.get("custom"), dict) else {}
        c.pop(lang, None)
        if c:
            s["custom"] = c
        else:
            s.pop("custom", None)

    def set_show_image(self, i, show):
        self.snapshot()
        if show:
            self.steps[i].pop("show_img", None)
        else:
            self.steps[i]["show_img"] = False

    def add_section(self, pos, title):
        self.snapshot()
        t = self.steps[pos]["t"] if self.steps and pos < len(self.steps) else time.time()
        img = self.steps[0]["img"] if self.steps else encode_jpeg(Image.new("RGB", (8, 8), "white"))
        self.steps.insert(pos, dict(kind="section", title=title, t=t, _t=t, img=img))

    def add_sensitive(self, results):
        """[(Schritt, Rahmen)] aus der Texterkennung als entfernbare Verpixelung eintragen – auch in die
        Rückgängig-Stände, damit „Rückgängig“ nichts wieder lesbar macht. Gelöschte Schritte werden sonst
        übergangen. Gibt die Anzahl neuer Verpixelungen in der Anleitung zurück."""
        total = 0
        for st, boxes in results:
            for lst in [self.steps, *self.undo_stack]:
                for other in lst:
                    if other["img"] is st["img"] and other["kind"] == st["kind"]:   # Kopien teilen das Bild
                        have = [r["box"] for r in other.get("redact") or []]
                        add = [{"box": b, "mode": "pixel", "auto": "sensitive"} for b in boxes if b not in have]
                        if add:
                            other["redact"] = list(other.get("redact") or []) + add
                            if lst is self.steps:
                                total += len(add)
        if total:
            self.saved = False
        return total


def _from_guide(name):
    return property(lambda self: getattr(self.guide, name),
                    lambda self, value: setattr(self.guide, name, value))


# ════════════════════════════════════════════════════════════════════════
#  Oberfläche (customtkinter)
# ════════════════════════════════════════════════════════════════════════

FONT_FAMILY = "Segoe UI" if IS_WIN else "DejaVu Sans"


def run_app():
    import tkinter as tk
    import customtkinter as ctk
    from PIL import ImageTk

    ctk.set_default_color_theme("blue")

    def is_dark():
        return ctk.get_appearance_mode() == "Dark"

    # ── Dialog ────────────────────────────────────────────────────────────
    class Dialog(ctk.CTkToplevel):
        """Moderner Ersatz für messagebox/askstring."""

        def __init__(self, app, title, message, buttons, entry=None, files=None, topmost=False):
            super().__init__(app.root, fg_color=BG)
            self.app, self.result, self.entry = app, None, None
            self.title(title)
            self.resizable(False, False)
            if not topmost:
                self.transient(app.root)
            app.apply_icon(self)
            box = ctk.CTkFrame(self, fg_color="transparent")
            box.pack(fill="both", expand=True, padx=24, pady=(22, 18))
            ctk.CTkLabel(box, text=message, font=app.f_body, text_color=TEXT, justify="left",
                         anchor="w", wraplength=440).pack(fill="x")
            for f in files or []:
                ctk.CTkLabel(box, text="•  " + f, font=app.f_small, text_color=MUTED, anchor="w",
                             justify="left", wraplength=440).pack(fill="x", pady=(4, 0))
            if entry is not None:
                self.entry = ctk.CTkEntry(box, width=460, height=38, font=app.f_body, corner_radius=8,
                                          border_color=BORDER)
                self.entry.insert(0, entry)
                self.entry.pack(fill="x", pady=(12, 0))
            row = ctk.CTkFrame(box, fg_color="transparent")
            row.pack(fill="x", pady=(20, 0))
            primary = None
            for text, value, kind in reversed(buttons):
                app.button(row, text, lambda v=value: self.done(v), kind).pack(side="right", padx=(8, 0))
                if kind in ("primary", "danger") and primary is None:
                    primary = value
            self.protocol("WM_DELETE_WINDOW", lambda: self.done(None))
            self.bind("<Escape>", lambda e: self.done(None))
            self.bind("<Return>", lambda e: self.done(primary if primary is not None else buttons[0][1]))
            app.center(self)
            if topmost:
                self.after(60, lambda: force_foreground(self))
            self.after(120, self._focus)

        def _focus(self):
            try:
                self.grab_set()
                (self.entry or self).focus_force()
                if self.entry:
                    self.entry.select_range(0, "end")
            except Exception:
                pass

        def done(self, value):
            self.result = (value, self.entry.get()) if self.entry is not None else value
            try:
                self.grab_release()
            except Exception:
                pass
            self.destroy()

    # ── Notiz während der Aufnahme ────────────────────────────────────────
    class NoteDialog(ctk.CTkToplevel):
        def __init__(self, app, callback):
            super().__init__(app.root, fg_color=BG)
            T = app.T
            self.callback = callback
            self.title(T["note_title"])
            self.resizable(False, False)
            app.apply_icon(self)
            box = ctk.CTkFrame(self, fg_color="transparent")
            box.pack(fill="both", expand=True, padx=22, pady=(18, 16))
            hdr = ctk.CTkFrame(box, fg_color="transparent")
            hdr.pack(fill="x")
            ctk.CTkLabel(hdr, text="✎", font=ctk.CTkFont(FONT_FAMILY, 22), text_color=AMBER).pack(side="left")
            ctk.CTkLabel(hdr, text=T["note_title"], font=app.f_h2, text_color=TEXT).pack(side="left", padx=8)
            ctk.CTkLabel(box, text=T["note_prompt"], font=app.f_small, text_color=MUTED, anchor="w",
                         wraplength=440, justify="left").pack(fill="x", pady=(6, 6))
            self.text = ctk.CTkTextbox(box, width=460, height=110, font=app.f_body, wrap="word",
                                       border_width=1, border_color=BORDER, corner_radius=8, fg_color=CARD)
            self.text.pack(fill="x")
            row = ctk.CTkFrame(box, fg_color="transparent")
            row.pack(fill="x", pady=(14, 0))
            ctk.CTkLabel(row, text=T["note_keys"], font=app.f_small, text_color=MUTED).pack(side="left")
            app.button(row, T["b_add"], self.ok, "primary").pack(side="right")
            app.button(row, T["b_cancel"], self.cancel, "secondary").pack(side="right", padx=8)
            self.bind("<Escape>", lambda e: self.cancel())
            self.bind("<Control-Return>", lambda e: self.ok())
            self.protocol("WM_DELETE_WINDOW", self.cancel)
            self.update_idletasks()
            x = (self.winfo_screenwidth() - self.winfo_width()) // 2
            y = self.winfo_screenheight() // 3 - self.winfo_height() // 2
            self.geometry(f"+{x}+{max(0, y)}")
            exclude_from_capture(self)
            self.after(50, self._show)

        def _show(self):
            force_foreground(self)
            self.text.focus_set()

        def ok(self):
            text = self.text.get("1.0", "end").strip()
            self.destroy()
            self.callback(text or None)

        def cancel(self):
            self.destroy()
            self.callback(None)

    # ── Aufnahme-Anzeige ──────────────────────────────────────────────────
    class Overlay(ctk.CTkToplevel):
        """Aufnahme-Anzeige oben mittig (wie bei der Windows-Bildschirmaufnahme).

        Klein: pulsierender Punkt, Timer, Schrittzahl. Maus darüber → klappt auf und zeigt alle
        Tastenkürzel plus Knöpfe. Erscheint nie auf Screenshots und nimmt keinem Programm den Fokus.
        """
        KEY = "#010203"
        BG, LINE, CHIPC, SUB = "#1E1E22", "#3A3A42", "#34343C", "#A8A8B3"
        ALPHA_SMALL, ALPHA_OPEN = 0.86, 0.97

        def __init__(self, app):
            key = self.KEY if IS_WIN else self.BG
            super().__init__(app.root, fg_color=key)
            self.app = app
            T, lang = app.T, app.s["ui_lang"]
            self.overrideredirect(True)
            self.attributes("-topmost", True)
            if IS_WIN:
                self.attributes("-transparentcolor", self.KEY)
            self._alpha(self.ALPHA_SMALL)
            self.card = ctk.CTkFrame(self, fg_color=self.BG, corner_radius=18, bg_color=key,
                                     border_width=1, border_color=self.LINE)
            self.card.pack()
            # Kopfzeile (immer sichtbar)
            head = ctk.CTkFrame(self.card, fg_color="transparent")
            head.pack(fill="x", padx=14, pady=(7, 7))
            self.dot = ctk.CTkLabel(head, text="●", font=ctk.CTkFont(FONT_FAMILY, 15), text_color=RED, width=16)
            self.dot.pack(side="left", padx=(0, 6))
            self.time = ctk.CTkLabel(head, text="00:00", font=ctk.CTkFont(FONT_FAMILY, 13, "bold"),
                                     text_color="white")
            self.time.pack(side="left")
            self.count = ctk.CTkLabel(head, text="", font=app.f_small, text_color=self.SUB)
            self.count.pack(side="left", padx=(8, 0))
            self.chev = ctk.CTkLabel(head, text="⌨", font=ctk.CTkFont(FONT_FAMILY, 13), text_color=self.SUB)
            self.chev.pack(side="left", padx=(12, 0))
            # aufgeklappter Teil: Kürzel + Knöpfe
            self.body = ctk.CTkFrame(self.card, fg_color="transparent")
            ctk.CTkFrame(self.body, height=1, fg_color=self.LINE).pack(fill="x", padx=12)
            grid = ctk.CTkFrame(self.body, fg_color="transparent")
            grid.pack(padx=16, pady=(8, 4), anchor="w")
            for r, hk in enumerate(HOTKEYS):
                ctk.CTkLabel(grid, text=T["hint_" + hk.split("_")[1]], font=app.f_small, text_color=self.SUB,
                             anchor="w").grid(row=r, column=0, sticky="w", padx=(0, 14), pady=2)
                chips = ctk.CTkFrame(grid, fg_color="transparent")
                chips.grid(row=r, column=1, sticky="w", pady=2)
                for i, part in enumerate(hotkey_parts(app.s[hk], lang)):
                    if i:
                        ctk.CTkLabel(chips, text="+", font=app.f_small, text_color=self.SUB).pack(side="left", padx=3)
                    ctk.CTkLabel(chips, text=f" {part} ", font=app.f_chip, text_color="white", fg_color=self.CHIPC,
                                 corner_radius=6, height=22).pack(side="left")
            btns = ctk.CTkFrame(self.body, fg_color="transparent")
            btns.pack(fill="x", padx=12, pady=(6, 10))

            def btn(text, cmd, primary=False):
                b = ctk.CTkButton(btns, text=text, command=cmd, height=30, corner_radius=15,
                                  font=ctk.CTkFont(FONT_FAMILY, 12, "bold"),
                                  fg_color=RED if primary else self.CHIPC,
                                  hover_color=RED_HOVER if primary else "#44444D", text_color="white", width=86)
                b.pack(side="left", padx=4)
                return b

            self.b_pause = btn("⏸  " + T["ov_pause"], app.toggle_pause)
            btn("✎  " + T["ov_note"], app.request_note)
            btn("■  " + T["ov_stop"], app.stop_recording, primary=True)
            for w in (self.card, head, self.dot, self.time, self.count, self.chev):
                w.bind("<ButtonPress-1>", self._drag_start)
                w.bind("<B1-Motion>", self._drag)
            self.open = False
            self.paused = None
            self.blink = False
            self._inside_since = self._outside_since = None
            self._hold_until = time.time() + 3.5          # zum Start kurz aufgeklappt zeigen
            self.update_idletasks()
            self.cx = self.winfo_screenwidth() // 2          # Mitte oben auf dem Hauptbildschirm
            self.top = 10
            self._set_open(True)
            self.ok = exclude_from_capture(self) or not IS_WIN
            make_no_activate(self)
            self._job = self.after(120, self._watch)

        def _alpha(self, a):
            try:
                self.attributes("-alpha", a)
            except Exception:
                pass

        def _place(self):
            self.update_idletasks()
            w = self.winfo_reqwidth()
            self.geometry(f"+{int(self.cx - w / 2)}+{int(self.top)}")

        def _set_open(self, on):
            if on == self.open:
                return
            self.open = on
            if on:
                self.body.pack(fill="x")
                self.chev.pack_forget()
            else:
                self.body.pack_forget()
                self.chev.pack(side="left", padx=(12, 0))
            self._alpha(self.ALPHA_OPEN if on else self.ALPHA_SMALL)
            self._place()

        def _watch(self):
            """Maus über der Anzeige? → aufklappen; weg → nach kurzer Zeit wieder zuklappen."""
            try:
                px, py = self.winfo_pointerxy()
                x, y = self.winfo_rootx(), self.winfo_rooty()
                m = 6
                inside = x - m <= px <= x + self.winfo_width() + m and y - m <= py <= y + self.winfo_height() + m
                now = time.time()
                if inside:
                    self._outside_since = None
                    self._inside_since = self._inside_since or now
                    if not self.open and now - self._inside_since > 0.15:
                        self._set_open(True)
                else:
                    self._inside_since = None
                    self._outside_since = self._outside_since or now
                    if self.open and now > self._hold_until and now - self._outside_since > 0.6:
                        self._set_open(False)
            except Exception:
                pass
            self._job = self.after(120, self._watch)

        def destroy(self):
            try:
                self.after_cancel(self._job)
            except Exception:
                pass
            super().destroy()

        def _drag_start(self, e):
            self._dx, self._dy = e.x_root - self.cx, e.y_root - self.top

        def _drag(self, e):
            self.cx, self.top = e.x_root - self._dx, max(0, e.y_root - self._dy)
            self._place()

        def update_state(self, seconds, n, paused):
            T = self.app.T
            self.blink = not self.blink
            if paused != self.paused:
                self.paused = paused
                self.card.configure(border_color=AMBER if paused else self.LINE)
                self.b_pause.configure(text=("▶  " + T["ov_resume"]) if paused else ("⏸  " + T["ov_pause"]))
            self.dot.configure(text_color=AMBER if paused else (RED if self.blink else "#6E2328"))
            m, s = divmod(int(seconds), 60)
            h, m = divmod(m, 60)
            t = f"{h}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"
            self.time.configure(text=f"{T['ov_paused']} · {t}" if paused else t)
            self.count.configure(text=T["ov_steps"].format(n=n))
            self._place()

    # ── Arbeitsfläche: ausgewählter Schritt, direkt bearbeitbar ───────────
    _KEEP = object()

    class StepPanel(ctk.CTkFrame):
        """Rechter Bereich: Text und Bild des ausgewählten Schritts, alles wird sofort übernommen."""

        def __init__(self, master, app):
            super().__init__(master, fg_color="transparent")
            self.app = app
            T = app.T
            self.idx, self.img, self.pt, self.loupe = None, None, None, {}
            self.scale, self._sel, self._start = 1.0, [], None
            self.off, self._view, self._view_key = (0, 0), None, None
            self.sel_layer, self._sel_items, self._drag_layer = None, [], None
            self._legend_burst, self._legend_job = False, None
            self._job = self._text_job = self._burst_job = None
            self._text_burst = self._slider_burst = self._loading = False
            self._doc_job = None
            self.stepf = ctk.CTkFrame(self, fg_color="transparent")
            self.stepf.pack(fill="both", expand=True)
            self.docf = ctk.CTkFrame(self, fg_color="transparent")
            self._build_doc()

            # Kopfzeile: große Nummer, Details, Navigation
            top = ctk.CTkFrame(self.stepf, fg_color="transparent")
            top.pack(fill="x", padx=20, pady=(14, 0))
            self.top = top
            self.num = ctk.CTkLabel(top, text="", font=ctk.CTkFont(FONT_FAMILY, 30, "bold"), text_color=ACCENT)
            self.num.pack(side="left")
            self.meta = ctk.CTkLabel(top, text="", font=app.f_small, text_color=MUTED)
            self.meta.pack(side="left", padx=12, pady=(8, 0))
            for sym, cmd in (("✕", lambda: app.delete_step(self.idx)), ("›", lambda: app.select(self.idx + 1)),
                             ("‹", lambda: app.select(self.idx - 1))):
                ctk.CTkButton(top, text=sym, width=36, height=36, corner_radius=18, command=cmd,
                              fg_color="transparent", hover_color=CHIP, text_color=MUTED,
                              font=ctk.CTkFont(FONT_FAMILY, 17, "bold")).pack(side="right", padx=1)

            # Beschreibung – direkt bearbeitbar
            self.text = ctk.CTkTextbox(self.stepf, height=62, font=app.f_h2, wrap="word", fg_color="transparent",
                                       border_width=1, border_color=CARD, text_color=TEXT, corner_radius=10,
                                       activate_scrollbars=False)
            self.text.pack(fill="x", padx=12, pady=(2, 0))
            self.text.bind("<KeyRelease>", self._text_changed)
            self.text.bind("<FocusIn>", lambda e: self.text.configure(border_color=ACCENT))
            self.text.bind("<FocusOut>", lambda e: (self.text.configure(border_color=CARD), self._commit_text()))
            self.text.bind("<Enter>", lambda e: self.text.configure(border_color=ACCENT if self.text.focus_get()
                                                                   == self.text._textbox else BORDER))
            self.text.bind("<Leave>", lambda e: self.text.configure(border_color=ACCENT if self.text.focus_get()
                                                                   == self.text._textbox else CARD))
            tr = ctk.CTkFrame(self.stepf, fg_color="transparent")
            tr.pack(fill="x", padx=20)
            self.tr = tr
            self.text_hint = ctk.CTkLabel(tr, text=T["pn_text_hint"], font=app.f_small, text_color=MUTED)
            self.text_hint.pack(side="left")
            self.btn_auto = ctk.CTkButton(tr, text=T["pn_auto_text"], command=self.reset_text, height=24,
                                          fg_color="transparent", hover_color=CHIP, text_color=ACCENT,
                                          font=app.f_small)
            for key, cmd in (("pn_rec_replace", lambda: app.record_replace(self.idx)),
                             ("pn_rec_after", lambda: app.record_after(self.idx))):
                ctk.CTkButton(tr, text=T[key], command=cmd, height=26, corner_radius=13, fg_color=CHIP,
                              hover_color=BORDER, text_color=TEXT, font=app.f_small,
                              width=10).pack(side="right", padx=(6, 0))

            # Werkzeugleiste
            tb = ctk.CTkFrame(self.stepf, fg_color="transparent")
            tb.pack(fill="x", padx=16, pady=(10, 6))
            self.tb = tb
            edit = {"crop": "✂ " + T["ed_crop"], "black": "▮ " + T["ed_black"], "pixel": "▦ " + T["ed_pixel"]}
            mark = {"loupe": "◎ " + T["ed_loupe"], "arrow": "➜ " + T["ed_arrow"], "text": "T  " + T["ed_text"],
                    "marker": "① " + T["ed_marker"]}
            self.tool_map = {**edit, **mark}
            self.v_tool = tk.StringVar(value="")
            for group in (edit, mark):
                ctk.CTkSegmentedButton(tb, values=list(group.values()), variable=self.v_tool, font=app.f_body,
                                       selected_color=ACCENT, selected_hover_color=ACCENT_HOVER, height=32,
                                       command=lambda _: self._tool_changed()).pack(side="left", padx=(0, 10))
            self.btn_undo = app.button(tb, "↶", app.undo, "ghost", width=36, height=32)
            self.btn_undo.configure(font=ctk.CTkFont(FONT_FAMILY, 17, "bold"))
            self.btn_undo.pack(side="left")
            self.size_lbl = ctk.CTkLabel(tb, text="", font=app.f_chip, text_color=MUTED, fg_color=CHIP,
                                         corner_radius=6, height=24)
            self.size_lbl.pack(side="right")
            self.click_map = {k: T["ck_" + k] for k in CLICK_STYLES}
            self.v_click = tk.StringVar(value=T["ck_default"])
            self.click_menu = ctk.CTkOptionMenu(self.top, values=[T["ck_default"]] + list(self.click_map.values()),
                                                variable=self.v_click, command=self._click_changed, width=170,
                                                height=30, font=app.f_small, dropdown_font=app.f_body,
                                                fg_color=CHIP, button_color=CHIP, button_hover_color=BORDER,
                                                text_color=TEXT)
            self.btn_unzoom = app.button(tb, "⤢  " + T["pn_unzoom"], self.unzoom, "ghost", height=30)
            self.v_img = tk.BooleanVar(value=True)
            self.sw_img = ctk.CTkSwitch(self.top, text=T["pn_show_img"], variable=self.v_img, onvalue=True,
                                        offvalue=False, command=self._img_toggled, progress_color=ACCENT,
                                        font=app.f_small, width=40)
            self.sw_img.pack(side="right", padx=(0, 14))

            # Bildfläche
            self.area = ctk.CTkFrame(self.stepf, fg_color=("#EDEDF0", "#1B1B1E"), corner_radius=12)
            self.area.pack(fill="both", expand=True, padx=14)
            self.canvas = tk.Canvas(self.area, highlightthickness=0, cursor="arrow", bd=0)
            self.canvas.place(relx=0.5, rely=0.5, anchor="center")
            self.area.bind("<Configure>", lambda e: self._schedule_refresh())
            self.canvas.bind("<ButtonPress-1>", self._press)
            self.canvas.bind("<B1-Motion>", self._motion)
            self.canvas.bind("<ButtonRelease-1>", self._release)
            for k in ("<Delete>", "<BackSpace>"):
                self.canvas.bind(k, lambda e: "break" if self.delete_layer() else None)
            self.legf = ctk.CTkFrame(self.stepf, fg_color="transparent")
            self.btn_del_layer = app.button(self.stepf, "🗑  " + T["pn_del_layer"], self.delete_layer, "secondary",
                                            height=30)

            # Lupen-Einstellungen (nur mit Werkzeug „Lupe“)
            self.lbar = ctk.CTkFrame(self.stepf, fg_color="transparent")
            lb = self.lbar

            def lab(text, col):
                ctk.CTkLabel(lb, text=text.upper(), font=app.f_tag, text_color=MUTED).grid(
                    row=0, column=col, sticky="w", padx=(6, 8))

            lab(T["lp_show"], 0)
            self.show_map = {None: T["lp_auto"], True: T["lp_on"], False: T["lp_off"]}
            self.v_show = tk.StringVar(value=T["lp_auto"])
            ctk.CTkSegmentedButton(lb, values=list(self.show_map.values()), variable=self.v_show, font=app.f_body,
                                   selected_color=ACCENT, selected_hover_color=ACCENT_HOVER,
                                   command=lambda _: self._loupe_ui(record=True)).grid(row=1, column=0, padx=6,
                                                                                        sticky="w")
            lab(T["lp_zoom"], 1)
            zf = ctk.CTkFrame(lb, fg_color="transparent")
            zf.grid(row=1, column=1, padx=6, sticky="w")
            self.v_zoom = tk.DoubleVar(value=app.s["loupe_zoom"])
            ctk.CTkSlider(zf, from_=1.5, to=5.0, number_of_steps=35, variable=self.v_zoom, width=130,
                          button_color=ACCENT, button_hover_color=ACCENT_HOVER, progress_color=ACCENT,
                          command=lambda _: self._loupe_ui()).pack(side="left")
            self.zoom_lbl = ctk.CTkLabel(zf, text="", font=app.f_chip, text_color=TEXT, width=40)
            self.zoom_lbl.pack(side="left", padx=(4, 0))
            lab(T["lp_size"], 2)
            self.v_size = tk.DoubleVar(value=app.s["loupe_size"])
            ctk.CTkSlider(lb, from_=0.2, to=0.6, number_of_steps=40, variable=self.v_size, width=130,
                          button_color=ACCENT, button_hover_color=ACCENT_HOVER, progress_color=ACCENT,
                          command=lambda _: self._loupe_ui()).grid(row=1, column=2, padx=6)
            lab(T["lp_corner"], 3)
            self.corner_map = {"auto": T["lp_auto"], "tl": "↖", "tr": "↗", "bl": "↙", "br": "↘"}
            self.v_corner = tk.StringVar(value=T["lp_auto"])
            ctk.CTkSegmentedButton(lb, values=list(self.corner_map.values()), variable=self.v_corner,
                                   font=app.f_body, selected_color=ACCENT, selected_hover_color=ACCENT_HOVER,
                                   command=lambda _: self._loupe_ui(record=True)).grid(row=1, column=3, padx=6,
                                                                                        sticky="w")
            self.hint = ctk.CTkLabel(self.stepf, text="", font=app.f_small, text_color=MUTED)
            self.hint.pack(pady=(6, 10))
            self._tool_changed(refresh=False)

        # ── Laden ──
        def _pack_step(self, section):
            for w in (self.tr, self.tb, self.area, self.hint, self.lbar, self.sw_img, self.legf,
                      self.btn_del_layer):
                w.pack_forget()
            if section:
                return
            self.sw_img.pack(side="right", padx=(0, 14))
            self.tr.pack(fill="x", padx=20)
            self.tb.pack(fill="x", padx=16, pady=(10, 6))
            self.area.pack(fill="both", expand=True, padx=14)
            self.hint.pack(pady=(6, 10))
            self._tool_changed(refresh=False)

        def load(self, idx):
            app = self.app
            self._commit_text()
            self._commit_doc()
            if isinstance(idx, str):                     # „Dokument & Einleitung“ oder „Abschluss“
                self.idx = None
                self.stepf.pack_forget()
                self.docf.pack(fill="both", expand=True)
                self._show_doc(idx)
                return
            self.docf.pack_forget()
            self.stepf.pack(fill="both", expand=True)
            if idx is None or not (0 <= idx < len(app.steps)):
                self.idx = None
                return
            self.idx = idx
            s = app.steps[idx]
            section = s["kind"] == "section"
            self._pack_step(section)
            self.v_img.set(show_image(s))
            self.img = Image.open(io.BytesIO(s["img"])).convert("RGB")
            self.pt = list(s["pt"]) if s.get("pt") else None
            self.loupe = dict(s.get("loupe") or {})
            self._view_key, self.sel_layer = None, None
            self.off = tuple((s.get("zoom") or [0, 0])[:2])
            self.btn_del_layer.pack_forget()
            note = s["kind"] == "note"
            num = app.step_number(idx)
            if section:
                self.num.configure(text="§", text_color=ACCENT)
                self.meta.configure(text=app.T["pn_section"])
            else:
                self.num.configure(text=f"{num:02d}", text_color=AMBER if note else ACCENT)
                self.meta.configure(text=step_details(s, app.lang, place=False) + f"   ·   {idx + 1} / {len(app.steps)}")
            self._loading = True
            self.text.delete("1.0", "end")
            self.text.insert("1.0", describe(s, app.lang))
            self._loading = False
            self._text_burst = False
            self._update_auto_btn()
            self.v_show.set(self.show_map[self.loupe.get("on")])
            self.v_zoom.set(float(self.loupe.get("zoom") or app.s["loupe_zoom"]))
            self.v_size.set(float(self.loupe.get("size") or app.s["loupe_size"]))
            self.v_corner.set(self.corner_map[self.loupe.get("corner") or "auto"])
            self.zoom_lbl.configure(text=f"{float(self.v_zoom.get()):.1f}×")
            self.btn_undo.configure(state="normal" if app.undo_stack else "disabled")
            if not section:
                self._build_legend()
            self.refresh()

        def step(self):
            return self.app.steps[self.idx] if self.idx is not None and self.idx < len(self.app.steps) else None

        # ── Text ──
        def _update_auto_btn(self):
            s = self.step()
            if s and s["kind"] not in ("note", "section") and custom_text(s, self.app.lang):
                self.btn_auto.pack(side="right")
            else:
                self.btn_auto.pack_forget()

        def _text_changed(self, _=None):
            if self._loading or self.step() is None:
                return
            if not self._text_burst:          # ein Rückgängig-Schritt pro Bearbeitung
                self.app.snapshot()
                self._text_burst = True
            if self._text_job:
                self.after_cancel(self._text_job)
            self._text_job = self.after(350, self._commit_text)

        def _commit_text(self):
            if self._text_job:
                self.after_cancel(self._text_job)
                self._text_job = None
            s = self.step()
            if s is None or not self._text_burst:
                return
            self.app.guide.set_text(self.idx, self.text.get("1.0", "end").strip(), self.app.lang)
            self.app.step_edited(self.idx)
            self._update_auto_btn()
            if self.text.focus_get() != self.text._textbox:
                self._text_burst = False

        def reset_text(self):
            if not self.step():
                return
            self.app.guide.reset_text(self.idx, self.app.lang)
            self.app.step_edited(self.idx)
            self.load(self.idx)

        def _img_toggled(self):
            if not self.step():
                return
            self.app.guide.set_show_image(self.idx, self.v_img.get())
            self.app.step_edited(self.idx, image=True)
            self._build_legend()
            self.refresh()

        # ── Dokumentangaben (Einleitung/Abschluss/QM) ──
        def _build_doc(self):
            app, D = self.app, DOC[self.app.lang]
            f = self.docf
            self.doc_title = ctk.CTkLabel(f, text="", font=ctk.CTkFont(FONT_FAMILY, 22, "bold"), text_color=TEXT,
                                          anchor="w")
            self.doc_title.pack(fill="x", padx=22, pady=(18, 0))
            self.doc_hint = ctk.CTkLabel(f, text="", font=app.f_small, text_color=MUTED, anchor="w")
            self.doc_hint.pack(fill="x", padx=22, pady=(2, 10))
            self.qmf = ctk.CTkFrame(f, fg_color="transparent")
            self.qm_entries = {}
            for k, key in enumerate(QM_FIELDS):
                ctk.CTkLabel(self.qmf, text=D["qm_" + key].upper(), font=app.f_tag, text_color=MUTED).grid(
                    row=0, column=k, sticky="w", padx=(0, 10))
                ent = ctk.CTkEntry(self.qmf, width=150, height=34, font=app.f_body, border_color=BORDER, fg_color=CARD)
                ent.grid(row=1, column=k, sticky="w", padx=(0, 10), pady=(2, 0))
                ent.bind("<KeyRelease>", lambda e: self._doc_changed())
                self.qm_entries[key] = ent
            self.doc_lbl = ctk.CTkLabel(f, text="", font=app.f_tag, text_color=MUTED, anchor="w")
            self.doc_lbl.pack(fill="x", padx=22, pady=(14, 2))
            self.doc_text = ctk.CTkTextbox(f, font=app.f_body, wrap="word", border_width=1, border_color=BORDER,
                                           fg_color=CARD, corner_radius=10)
            self.doc_text.pack(fill="both", expand=True, padx=20, pady=(0, 18))
            self.doc_text.bind("<KeyRelease>", lambda e: self._doc_changed())
            self.doc_mode = None

        def _show_doc(self, mode):
            T, doc = self.app.T, self.app.doc
            self.doc_mode = mode
            intro = mode == "doc"
            self.doc_title.configure(text=T["card_doc"] if intro else T["card_outro"])
            self.doc_hint.configure(text=T["pn_doc_hint"] if intro else T["pn_outro_hint"])
            if intro:
                self.qmf.pack(fill="x", padx=22, before=self.doc_lbl)
                for k, ent in self.qm_entries.items():
                    ent.delete(0, "end")
                    ent.insert(0, (doc.get("qm") or {}).get(k, ""))
            else:
                self.qmf.pack_forget()
            self.doc_lbl.configure(text=(T["pn_intro"] if intro else T["card_outro"]).upper())
            self.doc_text.delete("1.0", "end")
            self.doc_text.insert("1.0", doc.get("intro" if intro else "outro", ""))

        def _doc_changed(self):
            if self._doc_job:
                self.after_cancel(self._doc_job)
            self._doc_job = self.after(300, self._commit_doc)

        def _commit_doc(self):
            if self._doc_job:
                self.after_cancel(self._doc_job)
                self._doc_job = None
            if not self.doc_mode:
                return
            doc = self.app.doc
            text = self.doc_text.get("1.0", "end").rstrip()
            if self.doc_mode == "doc":
                doc["qm"] = {k: e.get().strip() for k, e in self.qm_entries.items() if e.get().strip()}
                doc["intro"] = text
            else:
                doc["outro"] = text
            self.app.saved = False
            self.app.update_doc_cards()
            self.app.schedule_recovery()

        # ── Werkzeuge ──
        def tool(self):
            return next((k for k, v in self.tool_map.items() if v == self.v_tool.get()), "")

        def _tool_changed(self, refresh=True):
            t, T = self.tool(), self.app.T
            if t and self.sel_layer:
                self.sel_layer = None
                self.btn_del_layer.pack_forget()
            self.hint.configure(text=T["pn_hint_" + (t or "none")])
            self.canvas.configure(cursor="crosshair" if t else "arrow")
            if t == "loupe":
                self.lbar.pack(before=self.hint, pady=(10, 0))
            else:
                self.lbar.pack_forget()
            if refresh:
                self.refresh()

        def _loupe_from_ui(self):
            lp = dict(self.loupe)
            lp["on"] = next(k for k, v in self.show_map.items() if v == self.v_show.get())
            for key, var, nd in (("zoom", self.v_zoom, 2), ("size", self.v_size, 3)):
                v = round(float(var.get()), nd)
                if abs(v - float(self.app.s["loupe_" + key])) > 0.005 or key in self.loupe:
                    lp[key] = v
            lp["corner"] = next(k for k, v in self.corner_map.items() if v == self.v_corner.get())
            return lp

        def _loupe_ui(self, record=False):
            if self.step() is None:
                return
            self.zoom_lbl.configure(text=f"{float(self.v_zoom.get()):.1f}×")
            snap = record or not self._slider_burst
            if not record:            # Regler: ein Rückgängig-Schritt pro Bewegung
                self._slider_burst = True
                if self._burst_job:
                    self.after_cancel(self._burst_job)
                self._burst_job = self.after(900, lambda: setattr(self, "_slider_burst", False))
            self._commit(loupe=self._loupe_from_ui(), snapshot=snap)

        # ── Übernehmen ──
        def _commit(self, img=None, pt=_KEEP, loupe=_KEEP, snapshot=True):
            s = self.step()
            if s is None:
                return
            if snapshot:
                self.app.snapshot()
            if img is not None:
                self.img = img
                s["img"] = encode_jpeg(img, quality=90)
            if pt is not _KEEP:
                self.pt = pt
                if pt:
                    s["pt"] = pt
                else:
                    s.pop("pt", None)
            if loupe is not _KEEP:
                lp = {k: v for k, v in loupe.items() if v is not None and not (k == "corner" and v == "auto")}
                self.loupe = dict(lp)
                if lp:
                    s["loupe"] = lp
                else:
                    s.pop("loupe", None)
            self.app.step_edited(self.idx, image=img is not None)
            self._schedule_refresh(30)

        # ── Darstellung ──
        def _schedule_refresh(self, delay=60):
            if self._job:
                self.after_cancel(self._job)
            self._job = self.after(delay, self.refresh)

        def _display_image(self):
            """So, wie es im Dokument erscheint: mit allen Ebenen und (außer beim Bearbeiten) mit Lupe."""
            s = self.step()
            app = self.app
            brand = brand_of(app.s)
            n = app.step_number(self.idx) if self.idx is not None else None
            key = (layers_key(s, brand["click_style"], brand["color"], n), json.dumps(self.loupe, sort_keys=True),
                   app.s["doc_style"], self.tool() in ("crop", "black", "pixel"))
            if self._view_key != key:
                img, off = render_layers(s, brand["click_style"], brand["color"], n)
                if self.tool() not in ("crop", "black", "pixel"):
                    probe = {"kind": s["kind"], "pt": self.pt, "loupe": self.loupe}
                    lp = loupe_params(probe, app.s["doc_style"], brand)
                    if lp:
                        c, z, s_, corner = lp
                        c = (c[0] - off[0], c[1] - off[1])
                        if 0 <= c[0] < img.width and 0 <= c[1] < img.height:
                            lpos = self.loupe.get("pos")
                            img = add_loupe(img, c, brand["color"], z, s_, corner,
                                            lpos and (lpos[0] - off[0], lpos[1] - off[1]))
                self._view, self.off, self._view_key = img, off, key
            return self._view

        # Bildkoordinaten (gespeichertes Bild) ↔ Leinwand
        def _to_img(self, x, y):
            return [round(x / self.scale + self.off[0]), round(y / self.scale + self.off[1])]

        def _to_canvas(self, p):
            return ((p[0] - self.off[0]) * self.scale, (p[1] - self.off[1]) * self.scale)

        def refresh(self):
            self._job = None
            if self.img is None or self.step() is None:
                self.canvas.delete("all")
                return
            s = self.step()
            if s["kind"] == "section":
                return
            self._update_extras()
            if not show_image(s):          # so, wie es im Dokument erscheint
                bg = "#1B1B1E" if is_dark() else "#EDEDF0"
                if step_keys(s, self.app.lang):
                    im = keycaps_image(step_keys(s, self.app.lang), s.get("count", 1), 96, dark=is_dark())
                    self.photo = ImageTk.PhotoImage(im)
                    self.canvas.configure(width=im.width, height=im.height, bg=bg)
                    self.canvas.delete("all")
                    self.canvas.create_image(0, 0, anchor="nw", image=self.photo)
                else:
                    self.canvas.configure(width=420, height=60, bg=bg)
                    self.canvas.delete("all")
                    self.canvas.create_text(210, 30, text=self.app.T["pn_img_hidden"], fill="#8C8C96",
                                            font=(FONT_FAMILY, 12, "bold"))
                self.size_lbl.configure(text=f"  {self.img.width} × {self.img.height} px  ")
                return
            view = self._display_image()
            aw, ah = self.area.winfo_width() - 24, self.area.winfo_height() - 24
            if aw < 60 or ah < 60:
                aw, ah = 700, 400
            self.scale = min(aw / view.width, ah / view.height, 1.0)
            dw, dh = max(1, int(view.width * self.scale)), max(1, int(view.height * self.scale))
            self.canvas.configure(width=dw, height=dh, bg="#1B1B1E" if is_dark() else "#EDEDF0")
            self.photo = ImageTk.PhotoImage(view.resize((dw, dh), Image.LANCZOS))
            self.canvas.delete("all")
            self.canvas.create_image(0, 0, anchor="nw", image=self.photo)
            self._sel = []
            if self.tool() == "loupe":
                c = self.loupe.get("pt") or self.pt
                if c:
                    x, y = self._to_canvas(c)
                    for col, wd in (("white", 5), (ACCENT, 2)):
                        self.canvas.create_line(x - 14, y, x + 14, y, fill=col, width=wd)
                        self.canvas.create_line(x, y - 14, x, y + 14, fill=col, width=wd)
            self._draw_selection()
            self.btn_undo.configure(state="normal" if self.app.undo_stack else "disabled")
            self.size_lbl.configure(text=f"  {view.width} × {view.height} px  ")

        # ── Ebenen: auswählen, verschieben, löschen ──
        def _layer_bbox(self, kind, i):
            """Umriss einer Ebene in Bildkoordinaten."""
            s = self.step()
            if kind == "redact":
                return list(s["redact"][i]["box"])
            sh = s["shapes"][i]
            k = max(0.6, math.sqrt(self.img.width * self.img.height) / 1200)
            if sh["t"] == "arrow":
                (x1, y1), (x2, y2) = sh["p1"], sh["p2"]
                return [min(x1, x2) - 8, min(y1, y2) - 8, max(x1, x2) + 8, max(y1, y2) + 8]
            x, y = sh["pt"]
            if sh["t"] == "num":
                r = max(16, min(self.img.size) // 28) + 4
                return [x - r, y - r, x + r, y + r]
            size = max(16, min(self.img.size) // 26)
            w = _mark_font(size).getlength(sh.get("text", "")) + size * 1.1
            return [x, y, x + w, y + size * 1.5 + 4 * k]

        def _hit(self, p):
            s = self.step()
            x, y = p
            tol = 10 / max(self.scale, 0.05)
            for i in range(len(s.get("shapes") or []) - 1, -1, -1):
                sh = s["shapes"][i]
                if sh["t"] == "arrow":
                    (x1, y1), (x2, y2) = sh["p1"], sh["p2"]
                    dx, dy = x2 - x1, y2 - y1
                    L2 = dx * dx + dy * dy or 1
                    u = max(0, min(1, ((x - x1) * dx + (y - y1) * dy) / L2))
                    if math.hypot(x - (x1 + u * dx), y - (y1 + u * dy)) <= tol + 4:
                        return ("shapes", i)
                else:
                    l, t, r, b = self._layer_bbox("shapes", i)
                    if l - tol <= x <= r + tol and t - tol <= y <= b + tol:
                        return ("shapes", i)
            for i in range(len(s.get("redact") or []) - 1, -1, -1):
                l, t, r, b = s["redact"][i]["box"]
                if l <= x <= r and t <= y <= b:
                    return ("redact", i)
            return None

        def _draw_selection(self):
            self._sel_items = []
            if not self.sel_layer or self.step() is None:
                return
            try:
                l, t, r, b = self._layer_bbox(*self.sel_layer)
            except (IndexError, KeyError):
                self.sel_layer = None
                return
            (x0, y0), (x1, y1) = self._to_canvas((l, t)), self._to_canvas((r, b))
            for col, dash in (("white", None), (ACCENT, (5, 3))):
                self._sel_items.append(self.canvas.create_rectangle(x0 - 3, y0 - 3, x1 + 3, y1 + 3, outline=col,
                                                                    width=2, dash=dash))

        def _select_layer(self, layer):
            self.sel_layer = layer
            T = self.app.T
            if layer:
                kind, i = layer
                r = self.step()["redact"][i] if kind == "redact" else None
                msg = T["pn_sel_auto"] if r and r.get("auto") else T["pn_sel"]
                self.hint.configure(text=msg)
                self.btn_del_layer.pack(before=self.hint, pady=(6, 0))
            else:
                self._tool_changed(refresh=False)
                self.btn_del_layer.pack_forget()
            self.refresh()

        def delete_layer(self):
            if not self.sel_layer:
                return False
            kind, i = self.sel_layer
            def fn(s):
                lst = list(s.get(kind) or [])
                if i < len(lst):
                    lst.pop(i)
                s[kind] = lst
            self._mutate(fn)
            self._select_layer(None)
            self._build_legend()
            return True

        def _mutate(self, fn, snapshot=True):
            """Ebenen ändern: Rückgängig-Punkt, Änderung, Karte und Anzeige aktualisieren."""
            s = self.step()
            if s is None:
                return
            if snapshot:
                self.app.snapshot()
            fn(s)
            self.app.step_edited(self.idx, image=True)
            self._schedule_refresh(30)

        # ── Legende (Texte zu den Nummern) ──
        def _build_legend(self):
            for w in self.legf.winfo_children():
                w.destroy()
            s = self.step()
            nums = [i for i, sh in enumerate((s or {}).get("shapes") or []) if sh.get("t") == "num"]
            if not s or not nums or not show_image(s):
                self.legf.pack_forget()
                return
            T, lang = self.app.T, self.app.lang
            cols = 2 if len(nums) > 1 else 1
            for c_ in range(2):
                self.legf.grid_columnconfigure(c_, weight=1 if c_ < cols else 0, uniform="leg" if c_ < cols else "")
            for n, i in enumerate(nums, 1):
                row = ctk.CTkFrame(self.legf, fg_color="transparent")
                row.grid(row=(n - 1) // cols, column=(n - 1) % cols, sticky="ew", padx=(0, 10), pady=2)
                ctk.CTkLabel(row, text="", image=self.app.badge(n), width=30).pack(side="left", padx=(0, 6))
                ent = ctk.CTkEntry(row, placeholder_text=T["pn_legend_ph"], font=self.app.f_small, height=28,
                                   border_width=1, border_color=BORDER, fg_color=CARD, text_color=TEXT)
                ent.pack(side="left", fill="x", expand=True)
                lab = s["shapes"][i].get("label") or {}
                val = lab.get(lang, "") if isinstance(lab, dict) else str(lab)
                if val:
                    ent.insert(0, val)
                ent.bind("<KeyRelease>", lambda e, i=i, ent=ent: self._legend_typed(i, ent))
                ctk.CTkButton(row, text="✕", width=26, height=26, corner_radius=13, fg_color="transparent",
                              hover_color=CHIP, text_color=MUTED,
                              command=lambda i=i: (setattr(self, "sel_layer", ("shapes", i)),
                                                   self.delete_layer())).pack(side="left", padx=(6, 0))
            self.legf.pack(fill="x", padx=18, pady=(6, 0), before=self.hint)

        def _legend_typed(self, i, ent):
            s = self.step()
            if s is None or i >= len(s.get("shapes") or []):
                return
            text = ent.get()
            lang = self.app.lang
            first = not self._legend_burst
            self._legend_burst = True
            if self._legend_job:
                self.after_cancel(self._legend_job)
            self._legend_job = self.after(1200, lambda: setattr(self, "_legend_burst", False))
            def fn(st):
                shapes = [dict(x) for x in st["shapes"]]
                lab = dict(shapes[i].get("label") or {}) if isinstance(shapes[i].get("label"), dict) else {}
                if text.strip():
                    lab[lang] = text
                else:
                    lab.pop(lang, None)
                shapes[i]["label"] = lab
                st["shapes"] = shapes
            if first:
                self.app.snapshot()
            fn(s)
            self.app.saved = False
            self.app.schedule_recovery()

        # ── Klick-Darstellung pro Schritt, Ausschnitt ──
        def _update_extras(self):
            s = self.step()
            T = self.app.T
            if s and s.get("click") and show_image(s):
                cur = s.get("click_style")
                self.v_click.set(self.click_map.get(cur, T["ck_default"]) if cur else T["ck_default"])
                self.click_menu.pack(side="right", padx=(0, 12), after=self.sw_img)
            else:
                self.click_menu.pack_forget()
            if s and s.get("zoom") and show_image(s):
                self.size_lbl.pack_forget()
                self.btn_unzoom.pack(side="right")
            else:
                self.btn_unzoom.pack_forget()
                self.size_lbl.pack(side="right")

        def _click_changed(self, label):
            key = next((k for k, v in self.click_map.items() if v == label), None)
            def fn(s):
                if key:
                    s["click_style"] = key
                else:
                    s.pop("click_style", None)
            self._mutate(fn)

        def unzoom(self):
            self._mutate(lambda s: s.pop("zoom", None))

        # ── Maus im Bild ──
        def _clamp(self, x, y):
            w, h = int(self.canvas["width"]), int(self.canvas["height"])
            return min(max(x, 0), w), min(max(y, 0), h)

        def _clear_sel(self):
            for item in self._sel:
                self.canvas.delete(item)
            self._sel = []

        def _press(self, e):
            t = self.tool()
            self._clear_sel()
            self._start = self._drag_layer = None
            if self.step() is None or not show_image(self.step()):
                return
            self.canvas.focus_set()
            x, y = self._clamp(e.x, e.y)
            if not t:
                hit = self._hit(self._to_img(x, y))
                if hit != self.sel_layer:
                    self._select_layer(hit)
                if hit:
                    self._drag_layer = (hit, self._to_img(x, y))
                return
            if self.sel_layer:
                self._select_layer(None)
            if t == "loupe":
                lp = self._loupe_from_ui()
                lp["pt"] = self._to_img(x, y)
                if lp.get("on") is not True and not loupe_params(
                        {"kind": self.step()["kind"], "pt": self.pt, "loupe": {**lp, "on": None}},
                        self.app.s["doc_style"], brand_of(self.app.s)):
                    lp["on"] = True                       # sonst wäre die neue Lupe gar nicht sichtbar
                    self.v_show.set(self.show_map[True])
                self._commit(loupe=lp)
                return
            if t in ("text", "marker"):
                p = self._to_img(x, y)
                if t == "text":
                    T = self.app.T
                    r = self.app.ask(T["ed_text"], T["pn_text_prompt"],
                                     [(T["b_cancel"], None, "secondary"), (T["b_ok"], "ok", "primary")], entry="")
                    if not (r and r[0] == "ok" and r[1].strip()):
                        return
                    item = {"t": "text", "pt": p, "text": r[1].strip()}
                else:
                    item = {"t": "num", "pt": p, "label": {}}
                self._mutate(lambda s: s.__setitem__("shapes", list(s.get("shapes") or []) + [item]))
                if t == "marker":
                    self._build_legend()
                    rows = self.legf.winfo_children()
                    if rows:
                        ents = [w for w in rows[-1].winfo_children() if isinstance(w, ctk.CTkEntry)]
                        if ents:
                            self.after(50, ents[0].focus_set)
                return
            self._start = (x, y)

        def _motion(self, e):
            if self._drag_layer:
                (kind, i), p0 = self._drag_layer
                p1 = self._to_img(*self._clamp(e.x, e.y))
                dx, dy = (p1[0] - p0[0]) * self.scale, (p1[1] - p0[1]) * self.scale
                for item in self._sel_items:
                    self.canvas.delete(item)
                l, t, r, b = self._layer_bbox(kind, i)
                (x0, y0), (x1, y1) = self._to_canvas((l, t)), self._to_canvas((r, b))
                self._sel_items = [self.canvas.create_rectangle(x0 + dx - 3, y0 + dy - 3, x1 + dx + 3, y1 + dy + 3,
                                                                outline=ACCENT, width=2, dash=(5, 3))]
                return
            if not self._start:
                return
            (x0, y0), (x1, y1) = self._start, self._clamp(e.x, e.y)
            l, t, r, b = min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)
            W, H = int(self.canvas["width"]), int(self.canvas["height"])
            self._clear_sel()
            c, add = self.canvas, self._sel.append
            if self.tool() == "arrow":
                add(c.create_line(x0, y0, x1, y1, fill="white", width=7, arrow="last", arrowshape=(18, 22, 8)))
                add(c.create_line(x0, y0, x1, y1, fill=ACCENT, width=4, arrow="last", arrowshape=(16, 20, 6)))
                return
            if self.tool() == "crop":
                for box in ((0, 0, W, t), (0, b, W, H), (0, t, l, b), (r, t, W, b)):
                    if box[2] > box[0] and box[3] > box[1]:
                        add(c.create_rectangle(*box, fill="#000000", stipple="gray50", outline=""))
                add(c.create_rectangle(l, t, r, b, outline="white", width=2))
                add(c.create_rectangle(l, t, r, b, outline=ACCENT, width=2, dash=(6, 4)))
                for gx in (l, (l + r) / 2, r):
                    for gy in (t, (t + b) / 2, b):
                        if (gx, gy) != ((l + r) / 2, (t + b) / 2):
                            add(c.create_rectangle(gx - 4, gy - 4, gx + 4, gy + 4, fill="white", outline=ACCENT))
                label = f"{int((r - l) / self.scale)} × {int((b - t) / self.scale)}"
                ty = t - 22 if t > 26 else b + 6
                add(c.create_rectangle(l, ty, l + 9 * len(label) + 14, ty + 18, fill=ACCENT, outline=""))
                add(c.create_text(l + 7, ty + 9, text=label, anchor="w", fill="white",
                                  font=(FONT_FAMILY, 9, "bold")))
            else:
                fill = {"black": "#111111", "pixel": "#888888"}[self.tool()]
                add(c.create_rectangle(l, t, r, b, fill=fill, stipple="gray50", outline=ACCENT, width=2,
                                       dash=(4, 3)))

        def _release(self, e):
            if self._drag_layer:
                (kind, i), p0 = self._drag_layer
                self._drag_layer = None
                p1 = self._to_img(*self._clamp(e.x, e.y))
                dx, dy = p1[0] - p0[0], p1[1] - p0[1]
                if abs(dx) + abs(dy) < 2:
                    return
                def fn(s):
                    lst = [dict(x) for x in s[kind]]
                    it = lst[i]
                    mv = lambda q: [q[0] + dx, q[1] + dy]
                    if kind == "redact":
                        b = it["box"]
                        it["box"] = [b[0] + dx, b[1] + dy, b[2] + dx, b[3] + dy]
                    elif it["t"] == "arrow":
                        it["p1"], it["p2"] = mv(it["p1"]), mv(it["p2"])
                    else:
                        it["pt"] = mv(it["pt"])
                    s[kind] = lst
                self._mutate(fn)
                return
            if not self._start:
                return
            (x0, y0), (x1, y1) = self._start, self._clamp(e.x, e.y)
            self._start = None
            self._clear_sel()
            if self.tool() == "arrow":
                if math.hypot(x1 - x0, y1 - y0) < 12:
                    return
                item = {"t": "arrow", "p1": self._to_img(x0, y0), "p2": self._to_img(x1, y1)}
                self._mutate(lambda s: s.__setitem__("shapes", list(s.get("shapes") or []) + [item]))
                return
            a, b = self._to_img(min(x0, x1), min(y0, y1)), self._to_img(max(x0, x1), max(y0, y1))
            box = [a[0], a[1], b[0], b[1]]
            if box[2] - box[0] < 12 or box[3] - box[1] < 12:
                return
            if self.tool() == "crop":
                def fn(s):
                    s["img"] = encode_jpeg(self.img.crop(box), quality=90)
                    shift_layers(s, box[0], box[1], box[2] - box[0], box[3] - box[1])
                self._mutate(fn)
                self.img = Image.open(io.BytesIO(self.step()["img"])).convert("RGB")
                self.pt = list(self.step()["pt"]) if self.step().get("pt") else None
                self.loupe = dict(self.step().get("loupe") or {})
                self._build_legend()
                self.v_tool.set("")                       # nach dem Zuschneiden kein zweiter Schnitt aus Versehen
                self._tool_changed(refresh=False)
            else:
                item = {"box": box, "mode": self.tool()}
                self._mutate(lambda s: s.__setitem__("redact", list(s.get("redact") or []) + [item]))

    # ── Papierkorb (aussortierte Leerlauf-Klicks) ───────────────────────
    class TrashDialog(ctk.CTkToplevel):
        def __init__(self, app):
            super().__init__(app.root, fg_color=BG)
            self.app = app
            T = app.T
            self.title(T["tr_title"])
            self.transient(app.root)
            app.apply_icon(self)
            ctk.CTkLabel(self, text=T["tr_info"], font=app.f_small, text_color=MUTED, wraplength=520,
                         justify="left").pack(fill="x", padx=20, pady=(16, 6))
            self.lst = ctk.CTkScrollableFrame(self, fg_color="transparent", width=540, height=340)
            self.lst.pack(fill="both", expand=True, padx=12)
            row = ctk.CTkFrame(self, fg_color="transparent")
            row.pack(fill="x", padx=20, pady=(8, 16))
            app.button(row, T["b_close"], self.destroy, "secondary").pack(side="right")
            app.button(row, T["tr_restore_all"], lambda: self._restore(list(app.trash)), "primary").pack(
                side="right", padx=8)
            app.button(row, T["tr_empty"], self._empty, "ghost").pack(side="left")
            self.render()
            app.center(self)
            self.after(120, lambda: (self.grab_set(), self.focus_force()))

        def render(self):
            for w in self.lst.winfo_children():
                w.destroy()
            if not self.app.trash:
                self.destroy()
                return
            for t_ in self.app.trash:
                card = ctk.CTkFrame(self.lst, fg_color=CARD, corner_radius=10)
                card.pack(fill="x", pady=3)
                ctk.CTkLabel(card, text="", image=self.app.thumb(t_, small=True)).pack(side="left", padx=8, pady=6)
                ctk.CTkLabel(card, text=clean_text(describe(t_, self.app.lang), 90), font=self.app.f_small,
                             text_color=TEXT, wraplength=300, justify="left", anchor="w").pack(side="left", padx=6)
                self.app.button(card, self.app.T["tr_restore"], lambda x=t_: self._restore([x]), "secondary",
                                height=30).pack(side="right", padx=8)

        def _restore(self, items):
            self.app.restore_trash(items)
            self.render()

        def _empty(self):
            self.app.trash = []
            self.app.update_controls()
            self.app.schedule_recovery()
            self.destroy()

    # ── Tastenkürzel erfassen ─────────────────────────────────────────────
    class HotkeyCapture(ctk.CTkToplevel):
        def __init__(self, app, callback):
            super().__init__(app.root, fg_color=BG)
            T = app.T
            self.app, self.callback, self.done_flag = app, callback, False
            self.title(T["hk_title"])
            self.resizable(False, False)
            self.transient(app.root)
            app.apply_icon(self)
            box = ctk.CTkFrame(self, fg_color=CARD, corner_radius=14)
            box.pack(fill="both", expand=True, padx=18, pady=18)
            ctk.CTkLabel(box, text="⌨", font=ctk.CTkFont(FONT_FAMILY, 40), text_color=ACCENT).pack(pady=(22, 4))
            ctk.CTkLabel(box, text=T["hk_prompt"], font=app.f_h2, text_color=TEXT,
                         wraplength=380).pack(padx=30)
            self.msg = ctk.CTkLabel(box, text=T["hk_esc"], font=app.f_small, text_color=MUTED,
                                    wraplength=380, justify="center")
            self.msg.pack(pady=(8, 24), padx=30)
            self.q = queue.Queue()
            app.center(self)
            self.protocol("WM_DELETE_WINDOW", self.cancel)
            self.listener = None
            if IS_WIN:
                from pynput import keyboard

                def filt(msg, data):
                    if msg in (WM_KEYDOWN, WM_SYSKEYDOWN) and not self.done_flag:
                        tok = vk_to_token(data.vkCode)
                        if tok not in MODIFIERS:
                            self.done_flag = True
                            self.q.put((tok, current_modifiers()))
                    self.listener.suppress_event()   # Tasten während der Erfassung nicht weitergeben
                self.listener = keyboard.Listener(win32_event_filter=filt)
                self.listener.start()
            self.after(120, self._grab)
            self.after(50, self._poll)

        def _grab(self):
            try:
                self.grab_set()
                self.focus_force()
            except Exception:
                pass

        def _poll(self):
            try:
                tok, mods = self.q.get_nowait()
            except queue.Empty:
                self.after(50, self._poll)
                return
            if tok == "esc" and not mods:
                return self.cancel()
            valid = bool(re.fullmatch(r"f\d{1,2}", tok) or tok in ("pause", "scrolllock")
                         or mods & {"ctrl", "alt", "win"})
            if not valid:
                self.msg.configure(text=self.app.T["hk_invalid"], text_color=RED)
                self.done_flag = False
                self.after(50, self._poll)
                return
            self._stop_listener()
            self.grab_release()
            self.destroy()
            self.callback("+".join(order_tokens(mods | {tok})))

        def cancel(self):
            self._stop_listener()
            try:
                self.grab_release()
            except Exception:
                pass
            self.destroy()

        def _stop_listener(self):
            try:
                if self.listener:
                    self.listener.stop()
            except Exception:
                pass

    # ── Einstellungen ─────────────────────────────────────────────────────
    class SettingsDialog(ctk.CTkToplevel):
        TABS = ("tab_general", "tab_rec", "tab_auto", "tab_docs", "tab_store")

        def __init__(self, app, state=None, tab=0):
            super().__init__(app.root, fg_color=BG)
            self.app = app
            T = app.T
            s = dict(app.s)
            s.update(state or {})          # noch nicht übernommene Eingaben (nach Sprachwechsel)
            self.title(T["s_title"])
            self.resizable(False, False)
            self.transient(app.root)
            app.apply_icon(self)
            self.hk = {k: s[k] for k in HOTKEYS}
            self.v_ui = tk.StringVar(value=LANG_NAMES[s["ui_lang"]])
            self.v_hide = tk.StringVar(value=s["hide_mode"])
            self.v_text = tk.BooleanVar(value=s["record_text"])
            self.v_mon = tk.BooleanVar(value=s["all_monitors"])
            self.v_snd = tk.BooleanVar(value=s["sounds"])
            self.v_scroll = tk.BooleanVar(value=s["record_scroll"])
            self.v_overlay = tk.BooleanVar(value=s["show_overlay"])
            self.cap_map = {"window": T["cap_window"], "screen": T["cap_screen"], "click": T["cap_click"]}
            self.v_cap = tk.StringVar(value=self.cap_map[s["capture_mode"]])
            self.ap_map = {"light": T["ap_light"], "dark": T["ap_dark"], "system": T["ap_system"]}
            self.v_ap = tk.StringVar(value=self.ap_map.get(s["appearance"], T["ap_system"]))
            self.brand_color = s["brand_color"]
            self.logo_path = s.get("logo") or ""      # eigener Pfad oder "" (kein Logo)
            self.logo_img = s.get("_logo_img")   # neu gewähltes Logo (PIL), wird beim Übernehmen gespeichert

            tabs = ctk.CTkTabview(self, fg_color="transparent", segmented_button_selected_color=ACCENT,
                                  segmented_button_selected_hover_color=ACCENT_HOVER, width=600, height=520,
                                  text_color=("white", "white"))
            tabs.pack(fill="both", expand=True, padx=12, pady=(6, 0))
            t_gen, t_rec, t_auto, t_doc, t_store = (tabs.add(T[k]) for k in self.TABS)
            self.tabs = tabs

            def scroll(tab):
                f = ctk.CTkScrollableFrame(tab, fg_color="transparent")
                f.pack(fill="both", expand=True)
                return f
            t_auto, t_doc = scroll(t_auto), scroll(t_doc)
            self.export_dir = s.get("export_dir") or ""
            self.central_file = s.get("central_file") or ""
            self.auto_vars = {k: tk.BooleanVar(value=bool(s.get(k, True))) for k in AUTO_KEYS}

            def section(parent, title):
                ctk.CTkLabel(parent, text=title.upper(), font=app.f_tag, text_color=MUTED,
                             anchor="w", height=18).pack(fill="x", padx=4, pady=(4, 4))
                card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=12)
                card.pack(fill="x", pady=(0, 10))
                card.grid_columnconfigure(0, weight=1)
                return card

            def row_label(card, r, text, sub=None):
                f = ctk.CTkFrame(card, fg_color="transparent")
                f.grid(row=r, column=0, sticky="w", padx=16, pady=6)
                ctk.CTkLabel(f, text=text, font=app.f_body, text_color=TEXT, anchor="w",
                             height=22).pack(anchor="w")
                if sub:
                    ctk.CTkLabel(f, text=sub, font=app.f_small, text_color=MUTED, anchor="w",
                                 height=16, wraplength=220, justify="left").pack(anchor="w")

            def switch(card, r, var):
                ctk.CTkSwitch(card, text="", variable=var, onvalue=True, offvalue=False, width=46,
                              progress_color=ACCENT).grid(row=r, column=1, columnspan=3, sticky="e", padx=10)

            def option(card, r, values, var, width=200, command=None):
                ctk.CTkOptionMenu(card, values=values, variable=var, width=width, font=app.f_body,
                                  fg_color=ACCENT, button_color=ACCENT_HOVER, button_hover_color=ACCENT_HOVER,
                                  dropdown_font=app.f_body, command=command).grid(row=r, column=1, columnspan=3, sticky="e",
                                                                 padx=16, pady=8)

            # Allgemein
            c = section(t_gen, T["s_lang_hdr"])
            row_label(c, 0, T["s_ui_lang"])
            option(c, 0, [LANG_NAMES[l] for l in LANGS], self.v_ui, 170, command=self._lang_changed)
            c = section(t_gen, T["s_look_hdr"])
            row_label(c, 0, T["s_appearance"])
            ctk.CTkSegmentedButton(c, values=list(self.ap_map.values()), variable=self.v_ap,
                                   font=app.f_body, selected_color=ACCENT, selected_hover_color=ACCENT_HOVER,
                                   command=self._preview_ap).grid(row=0, column=1, columnspan=3, sticky="e",
                                                                  padx=16, pady=10)
            c = section(t_gen, T["s_hk_hdr"])
            self.hk_frames = {}
            for r, key in enumerate(HOTKEYS):
                row_label(c, r, T["s_hk_" + key.split("_")[1]])
                fr = ctk.CTkFrame(c, fg_color="transparent")
                fr.grid(row=r, column=1, sticky="e", padx=(0, 8))
                self.hk_frames[key] = fr
                app.button(c, T["s_change"], lambda k=key: self.capture(k), "secondary",
                           width=90, height=32).grid(row=r, column=2, padx=(0, 16), pady=6)
                self._show_hk(key)

            # Aufnahme
            c = section(t_rec, T["s_rec_hdr"])
            row_label(c, 0, T["s_on_start"])
            rf = ctk.CTkFrame(c, fg_color="transparent")
            rf.grid(row=0, column=1, columnspan=3, sticky="e", padx=16, pady=8)
            ctk.CTkRadioButton(rf, text=T["s_minimize"], variable=self.v_hide, value="minimize",
                               font=app.f_body, fg_color=ACCENT).pack(anchor="w", pady=2)
            ctk.CTkRadioButton(rf, text=T["s_hide"], variable=self.v_hide, value="hide",
                               font=app.f_body, fg_color=ACCENT).pack(anchor="w", pady=2)
            row_label(c, 1, T["s_capture"], T["s_capture_sub"])
            option(c, 1, list(self.cap_map.values()), self.v_cap, 210)
            for r, (var, key) in enumerate(((self.v_mon, "s_monitors"), (self.v_text, "s_text"),
                                            (self.v_scroll, "s_scroll"), (self.v_overlay, "s_overlay"),
                                            (self.v_snd, "s_sounds")), start=2):
                row_label(c, r, T[key], T.get(key + "_sub"))
                switch(c, r, var)

            # Automatik
            c = section(t_auto, T["s_auto_hdr"])
            for r, k in enumerate(AUTO_KEYS):
                label = AUTO_LABELS[k]
                row_label(c, r, T[label], T[label + "_sub"])
                switch(c, r, self.auto_vars[k])

            # Dokumente: Beschreibung & Klick
            c = section(t_doc, T["s_text_hdr"])
            self.tone_map = {k: T["tone_" + k] for k in TONES}
            self.v_tone = tk.StringVar(value=self.tone_map.get(s.get("desc_tone"), T["tone_formal"]))
            row_label(c, 0, T["s_tone"], T["s_tone_sub"])
            option(c, 0, list(self.tone_map.values()), self.v_tone, 210)
            self.ck_map = {k: T["ck_" + k] for k in CLICK_STYLES}
            self.v_ck = tk.StringVar(value=self.ck_map.get(s.get("click_style"), T["ck_ring"]))
            row_label(c, 1, T["s_click"], T["s_click_sub"])
            option(c, 1, list(self.ck_map.values()), self.v_ck, 210)

            # Dokumente / Branding
            c = section(t_doc, T["s_brand_hdr"])
            row_label(c, 0, T["s_color"], T["s_color_sub"])
            self.swatch = ctk.CTkFrame(c, width=34, height=34, corner_radius=8, fg_color=self.brand_color,
                                       border_width=1, border_color=BORDER)
            self.swatch.grid(row=0, column=1, padx=(0, 8))
            app.button(c, T["s_change"], self.pick_color, "secondary", width=90, height=32).grid(row=0, column=2)
            app.button(c, T["b_reset"], self.reset_color, "ghost", width=80, height=32).grid(
                row=0, column=3, padx=(4, 12))
            row_label(c, 1, T["s_logo"], T["s_logo_sub"])
            self.logo_lbl = ctk.CTkLabel(c, text="", font=app.f_small, text_color=MUTED, width=120)
            self.logo_lbl.grid(row=1, column=1, padx=(0, 8), pady=8)
            app.button(c, T["b_choose"], self.pick_logo, "secondary", width=90, height=32).grid(row=1, column=2)
            app.button(c, T["b_remove"], self.remove_logo, "ghost", width=80, height=32).grid(
                row=1, column=3, padx=(4, 12))
            self._show_logo()

            c = section(t_doc, T["s_loupe_hdr"])
            self.lm_map = {"premium": T["lm_premium"], "all": T["lm_all"], "off": T["lm_off"]}
            self.v_lm = tk.StringVar(value=self.lm_map[s["loupe_mode"]])
            row_label(c, 0, T["s_loupe_mode"], T["s_loupe_mode_sub"])
            option(c, 0, list(self.lm_map.values()), self.v_lm, 210)
            self.v_lz = tk.DoubleVar(value=s["loupe_zoom"])
            self.v_ls = tk.DoubleVar(value=s["loupe_size"])
            for r, (key, var, lo, hi, n, fmt) in enumerate((("s_loupe_zoom", self.v_lz, 1.5, 5.0, 35, "{:.1f}×"),
                                                            ("s_loupe_size", self.v_ls, 0.2, 0.6, 40, "{:.0%}")),
                                                           start=1):
                row_label(c, r, T[key])
                val = ctk.CTkLabel(c, text=fmt.format(var.get()), font=app.f_chip, text_color=TEXT, width=48)
                val.grid(row=r, column=3, columnspan=2, sticky="w", padx=(0, 12))
                ctk.CTkSlider(c, from_=lo, to=hi, number_of_steps=n, variable=var, width=200,
                              button_color=ACCENT, button_hover_color=ACCENT_HOVER, progress_color=ACCENT,
                              command=lambda v, l=val, f=fmt: l.configure(text=f.format(v))).grid(
                    row=r, column=1, columnspan=2, sticky="e", padx=(0, 8), pady=8)

            # Ablage & zentrale Einstellungen
            c = section(t_store, T["s_store_hdr"])
            row_label(c, 0, T["s_export_dir"], T["s_export_dir_sub"])
            self.dir_lbl = ctk.CTkLabel(c, text="", font=app.f_small, text_color=MUTED, width=150, anchor="e")
            self.dir_lbl.grid(row=0, column=1, padx=(0, 8))
            app.button(c, T["b_choose"], self.pick_dir, "secondary", width=90, height=32).grid(row=0, column=2)
            app.button(c, "✕", lambda: self._set_dir(""), "ghost", width=36, height=32).grid(
                row=0, column=3, padx=(4, 12))
            c = section(t_store, T["s_central_hdr"])
            row_label(c, 0, T["s_central"], T["s_central_sub"])
            self.cen_lbl = ctk.CTkLabel(c, text="", font=app.f_small, text_color=MUTED, width=150, anchor="e")
            self.cen_lbl.grid(row=0, column=1, padx=(0, 8))
            app.button(c, T["b_choose"], self.pick_central, "secondary", width=90, height=32).grid(row=0, column=2)
            app.button(c, "✕", lambda: self._set_central(""), "ghost", width=36, height=32).grid(
                row=0, column=3, padx=(4, 12))
            row_label(c, 1, T["s_central_make"], T["s_central_make_sub"])
            app.button(c, T["b_save_as"], self.make_central, "secondary", height=32).grid(
                row=1, column=1, columnspan=3, sticky="e", padx=12, pady=8)
            cen = s.get("_central")
            self.cen_info = ctk.CTkLabel(t_store, text="", font=app.f_small, text_color=ACCENT, anchor="w",
                                         justify="left", wraplength=560)
            self.cen_info.pack(fill="x", padx=6, pady=(2, 0))
            if cen:
                self.cen_info.configure(text="●  " + T["s_central_active"].format(
                    n=len(cen["keys"]), p=cen["path"]))
            self._set_dir(self.export_dir)
            self._set_central(self.central_file)

            row = ctk.CTkFrame(self, fg_color="transparent")
            row.pack(fill="x", padx=18, pady=(4, 16))
            app.button(row, T["b_apply"], self.apply, "primary").pack(side="right")
            app.button(row, T["b_cancel"], self.cancel, "secondary").pack(side="right", padx=8)
            self.protocol("WM_DELETE_WINDOW", self.cancel)
            self.bind("<Escape>", lambda e: self.cancel())
            if tab:
                try:
                    tabs.set(T[self.TABS[tab]])
                except Exception:
                    pass
            if state and "appearance" in state:
                ctk.set_appearance_mode(state["appearance"])
            app.center(self)
            self.after(120, lambda: (self.grab_set(), self.focus_force()))

        def _values(self):
            """Alle Eingaben des Dialogs als Einstellungen (noch ohne zu speichern)."""
            inv = {v: k for k, v in LANG_NAMES.items()}
            return dict(ui_lang=inv[self.v_ui.get()], hide_mode=self.v_hide.get(),
                        record_text=bool(self.v_text.get()), all_monitors=bool(self.v_mon.get()),
                        sounds=bool(self.v_snd.get()), record_scroll=bool(self.v_scroll.get()),
                        show_overlay=bool(self.v_overlay.get()), appearance=self._ap_key(),
                        **{k: bool(v.get()) for k, v in self.auto_vars.items()},
                        capture_mode=next((k for k, v in self.cap_map.items() if v == self.v_cap.get()), "window"),
                        brand_color=self.brand_color, logo=self.logo_path,
                        loupe_mode=next((k for k, v in self.lm_map.items() if v == self.v_lm.get()), "premium"),
                        loupe_zoom=round(float(self.v_lz.get()), 2), loupe_size=round(float(self.v_ls.get()), 3),
                        export_dir=self.export_dir, central_file=self.central_file,
                        desc_tone=next((k for k, v in self.tone_map.items() if v == self.v_tone.get()), "formal"),
                        click_style=next((k for k, v in self.ck_map.items() if v == self.v_ck.get()), "ring"),
                        **self.hk)

        def _lang_changed(self, _=None):
            """Oberflächensprache sofort umstellen – Hauptfenster und Dialog werden neu aufgebaut,
            alle anderen (noch nicht übernommenen) Eingaben bleiben erhalten."""
            app = self.app
            state = self._values()
            if state["ui_lang"] == app.s["ui_lang"]:
                return
            state["_logo_img"] = self.logo_img
            try:
                tab = [app.T[k] for k in self.TABS].index(self.tabs.get())
            except Exception:
                tab = 0
            if app.get_title() in {DOC[l]["title_default"] for l in LANGS}:      # Standardtitel mitübersetzen
                app.set_title(DOC[state["ui_lang"]]["title_default"])
                app.pending_title = DOC[state["ui_lang"]]["title_default"]
            else:
                app.pending_title = app.get_title()
            app.s["ui_lang"] = state["ui_lang"]
            save_settings(app.s)
            try:
                self.grab_release()
            except Exception:
                pass
            self.destroy()
            app.build()
            app.root.after(50, lambda: SettingsDialog(app, state, tab))

        def _show_hk(self, key):
            fr = self.hk_frames[key]
            for w in fr.winfo_children():
                w.destroy()
            self.app.key_chips(fr, self.hk[key], self.app.s["ui_lang"]).pack()

        def capture(self, key):
            T = self.app.T

            def got(hk):
                used = [frozenset(v.split("+")) for k, v in self.hk.items() if k != key]
                if frozenset(hk.split("+")) in used:
                    self.app.ask(T["error"], T["hk_same"], [(T["b_ok"], True, "primary")])
                else:
                    self.hk[key] = hk
                    self._show_hk(key)
                self.after(100, lambda: (self.grab_set(), self.focus_force()))

            if not IS_WIN:
                self.app.ask(T["error"], T["not_windows"], [(T["b_ok"], True, "primary")])
                return
            self.grab_release()
            HotkeyCapture(self.app, got)

        @staticmethod
        def _short(p, n=24):
            return p if len(p) <= n else "…" + p[-(n - 1):]

        def _set_dir(self, p):
            self.export_dir = p
            self.dir_lbl.configure(text=self._short(p) if p else self.app.T["s_ask_each"])

        def _set_central(self, p):
            self.central_file = p
            self.cen_lbl.configure(text=self._short(p) if p else self.app.T["s_not_set"])

        def pick_dir(self):
            from tkinter import filedialog
            self.grab_release()
            p = filedialog.askdirectory(parent=self, initialdir=self.export_dir or documents_dir())
            self.grab_set()
            if p:
                self._set_dir(os.path.normpath(p))

        def pick_central(self):
            from tkinter import filedialog
            self.grab_release()
            p = filedialog.askopenfilename(parent=self, filetypes=[("Stepwise JSON", "*.json")])
            self.grab_set()
            if p:
                self._set_central(os.path.normpath(p))

        def make_central(self):
            from tkinter import filedialog
            T = self.app.T
            self.grab_release()
            p = filedialog.asksaveasfilename(parent=self, initialfile=CENTRAL_NAME, defaultextension=".json",
                                             filetypes=[("Stepwise JSON", "*.json")])
            self.grab_set()
            if not p:
                return
            snap = dict(self.app.s, brand_color=self.brand_color, export_dir=self.export_dir)
            if self.logo_img is not None:
                tmp = os.path.join(tempfile.gettempdir(), "stepwise_logo_tmp.png")
                self.logo_img.save(tmp, "PNG")
                snap["logo"] = tmp
            else:
                snap["logo"] = self.logo_path
            try:
                write_central(p, snap)
                self.app.ask("Stepwise", T["s_central_saved"].format(p=p), [(T["b_ok"], True, "primary")])
            except Exception as e:
                self.app.ask(T["error"], str(e), [(T["b_ok"], True, "primary")])
            self.after(100, lambda: (self.grab_set(), self.focus_force()))

        def pick_color(self):
            from tkinter import colorchooser
            self.grab_release()
            res = colorchooser.askcolor(color=self.brand_color, parent=self, title=self.app.T["s_color"])
            self.grab_set()
            if res and res[1]:
                self.brand_color = res[1].upper()
                self.swatch.configure(fg_color=self.brand_color)

        def reset_color(self):
            self.brand_color = DEFAULT_BRAND
            self.swatch.configure(fg_color=self.brand_color)

        def pick_logo(self):
            from tkinter import filedialog
            T = self.app.T
            self.grab_release()
            path = filedialog.askopenfilename(parent=self, filetypes=[("PNG / JPG", "*.png *.jpg *.jpeg")])
            self.grab_set()
            if not path:
                return
            try:
                im = Image.open(path)
                im.load()
                im = im.convert("RGBA")
                im.thumbnail((900, 400), Image.LANCZOS)
                self.logo_img = im
            except Exception as e:
                self.app.ask(T["error"], T["logo_error"].format(err=e), [(T["b_ok"], True, "primary")])
            self._show_logo()

        def remove_logo(self):
            self.logo_img, self.logo_path = None, ""
            self._show_logo()

        def _show_logo(self):
            im = self.logo_img
            if im is None and resolve_logo(self.logo_path):
                try:
                    im = Image.open(resolve_logo(self.logo_path))
                except Exception:
                    im = None
            if im is None:
                self.logo_lbl.configure(text=self.app.T["no_logo"], image=None)
                self._logo_ctk = None
                return
            prev = im.copy()
            prev.thumbnail((240, 64), Image.LANCZOS)
            self._logo_ctk = ctk.CTkImage(light_image=prev, dark_image=prev,
                                          size=(prev.width // 2, prev.height // 2))
            self.logo_lbl.configure(text="", image=self._logo_ctk)

        def _ap_key(self):
            return next((k for k, v in self.ap_map.items() if v == self.v_ap.get()), "system")

        def _preview_ap(self, _=None):
            ctk.set_appearance_mode(self._ap_key())

        def cancel(self):
            ctk.set_appearance_mode(self.app.s["appearance"])
            try:
                self.grab_release()
            except Exception:
                pass
            self.destroy()

        def apply(self):
            s = self.app.s
            if self.logo_img is not None:
                path = os.path.join(settings_dir(), f"logo_{int(time.time())}.png")
                self.logo_img.save(path, "PNG")
                if s.get("logo") and os.path.exists(s["logo"]) and s["logo"] != path:
                    try:
                        os.remove(s["logo"])
                    except Exception:
                        pass
                self.logo_path = path
            s.update(self._values())
            save_settings(s)
            fresh = load_settings()                      # zentrale Vorgaben sofort (neu) anwenden
            s.clear()
            s.update(fresh)
            try:
                self.grab_release()
            except Exception:
                pass
            self.destroy()
            self.app.build()

    # ══════════════════════════════════════════════════════════════════════
    #  Hauptfenster
    # ══════════════════════════════════════════════════════════════════════
    class App:
        steps, trash, doc = _from_guide("steps"), _from_guide("trash"), _from_guide("doc")
        undo_stack, saved = _from_guide("undo_stack"), _from_guide("saved")

        def __init__(self, open_path=None):
            self.s = load_settings()
            set_ui_accent(self.s.get("brand_color"))
            set_tone(self.s.get("desc_tone"))
            ctk.set_appearance_mode(self.s["appearance"])
            self.root = ctk.CTk(fg_color=BG)
            try:
                sc = ctk.ScalingTracker.get_window_scaling(self.root)
            except Exception:
                sc = 1.0
            sw, sh = self.root.winfo_screenwidth() / sc, self.root.winfo_screenheight() / sc
            w, h = int(min(1380, sw * 0.92)), int(min(920, sh * 0.88))
            self.root.geometry(f"{w}x{h}")
            self.root.minsize(min(1080, w), min(680, h))
            self.sel = 0
            self.icon_path = None
            self.apply_icon(self.root)
            self.f_h1 = ctk.CTkFont(FONT_FAMILY, 22, "bold")
            self.f_h2 = ctk.CTkFont(FONT_FAMILY, 15, "bold")
            self.f_body = ctk.CTkFont(FONT_FAMILY, 13)
            self.f_bold = ctk.CTkFont(FONT_FAMILY, 13, "bold")
            self.f_small = ctk.CTkFont(FONT_FAMILY, 11)
            self.f_tag = ctk.CTkFont(FONT_FAMILY, 10, "bold")
            self.f_big = ctk.CTkFont(FONT_FAMILY, 16, "bold")
            self.f_chip = ctk.CTkFont(FONT_FAMILY, 11, "bold")
            self.logo = ctk.CTkImage(light_image=make_icon_image(128), size=(46, 46))
            self.ui_q = queue.Queue()
            self.guide = Guide()
            self.state, self.recorder, self.rec_count = "idle", None, 0
            self.project_path = None
            self.overlay = None
            self.rec_seconds, self._tick_last = 0.0, None
            self.note_open = False
            self._recovery_job = None
            self.pending_title = DOC[self.s["ui_lang"]]["title_default"]
            self.fmt_vars, self.lang_vars = {}, {}
            for f in FORMATS:
                v = tk.BooleanVar(value=bool(self.s["formats"].get(f)))
                v.trace_add("write", lambda *a, f=f: self._fmt_changed(f))
                self.fmt_vars[f] = v
            for l in LANGS:
                v = tk.BooleanVar(value=l in self.s["export_langs"])
                v.trace_add("write", lambda *a: self._langs_changed())
                self.lang_vars[l] = v
            self.thumb_cache, self._badges = {}, {}
            self.build()
            r = self.root
            r.protocol("WM_DELETE_WINDOW", self.on_close)
            r.bind_all("<Control-z>", lambda e: self._shortcut(self.undo))
            r.bind_all("<Control-s>", lambda e: self._shortcut(self.save_project))
            r.bind_all("<Control-o>", lambda e: self._shortcut(self.open_project))
            r.bind_all("<Control-e>", lambda e: self._shortcut(self.export))
            r.bind_all("<Control-p>", lambda e: self._shortcut(self.preview))
            r.bind_all("<Up>", lambda e: self._nav_key(e, -1))
            r.bind_all("<Down>", lambda e: self._nav_key(e, 1))
            r.bind_all("<Delete>", lambda e: self._nav_key(e, delete=True))
            r.after(100, self._poll)
            r.after(500, self._tick)
            if open_path:
                r.after(300, lambda: self.load_project_file(open_path))
            else:
                r.after(400, self.check_recovery)

        # ── Hilfen ──
        @property
        def T(self):
            return UI[self.s["ui_lang"]]

        @property
        def lang(self):
            return self.s["ui_lang"]

        def _shortcut(self, fn):
            try:
                focus = self.root.focus_get()
            except Exception:
                return
            if self.state != "idle" or focus is None or focus.winfo_toplevel() is not self.root:
                return
            if fn == self.undo and isinstance(focus, (tk.Entry, tk.Text)):
                return            # Strg+Z im Titelfeld gehört dem Textfeld
            fn()

        def apply_icon(self, win):
            if IS_WIN:
                try:
                    if not self.icon_path:
                        self.icon_path = os.path.join(settings_dir(), "icon.ico")
                        make_icon_file(self.icon_path)
                    # customtkinter setzt nach ~200 ms sein eigenes Icon – daher verzögert überschreiben
                    win.after(250, lambda: win.iconbitmap(self.icon_path))
                    win.iconbitmap(self.icon_path)
                except Exception:
                    pass
            else:
                try:
                    self._tk_icon = ImageTk.PhotoImage(make_icon_image(64))
                    win.iconphoto(False, self._tk_icon)
                except Exception:
                    pass

        def center(self, win):
            win.update_idletasks()
            r = self.root
            if r.state() in ("iconic", "withdrawn"):
                x = (win.winfo_screenwidth() - win.winfo_width()) // 2
                y = (win.winfo_screenheight() - win.winfo_height()) // 3
            else:
                x = r.winfo_rootx() + (r.winfo_width() - win.winfo_width()) // 2
                y = r.winfo_rooty() + (r.winfo_height() - win.winfo_height()) // 3
            win.geometry(f"+{max(0, x)}+{max(0, y)}")

        def button(self, master, text, command, kind="secondary", width=None, height=38):
            styles = {
                "primary": dict(fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white"),
                "danger": dict(fg_color=RED, hover_color=RED_HOVER, text_color="white"),
                "secondary": dict(fg_color="transparent", hover_color=CHIP, text_color=TEXT,
                                  border_width=1, border_color=BORDER),
                "ghost": dict(fg_color="transparent", hover_color=CHIP, text_color=MUTED),
            }
            kw = dict(text=text, command=command, height=height, corner_radius=10, font=self.f_bold,
                      **styles[kind])
            if width:
                kw["width"] = width
            return ctk.CTkButton(master, **kw)

        def key_chips(self, master, hk, lang):
            f = ctk.CTkFrame(master, fg_color="transparent")
            for i, part in enumerate(hotkey_parts(hk, lang)):
                if i:
                    ctk.CTkLabel(f, text="+", font=self.f_small, text_color=MUTED).pack(side="left", padx=3)
                ctk.CTkLabel(f, text=f" {part} ", font=self.f_chip, text_color=TEXT, fg_color=CHIP,
                             corner_radius=6, height=24).pack(side="left")
            return f

        def ask(self, title, message, buttons, entry=None, files=None, topmost=False):
            d = Dialog(self, title, message, buttons, entry, files, topmost)
            self.root.wait_window(d)
            return d.result

        def get_title(self):
            try:
                return self.title_entry.get().strip()
            except Exception:
                return self.pending_title or ""

        def set_title(self, title):
            try:
                self.title_entry.delete(0, "end")
                if title:
                    self.title_entry.insert(0, title)
            except Exception:
                self.pending_title = title

        def _fmt_changed(self, f):
            self.s["formats"][f] = bool(self.fmt_vars[f].get())
            save_settings(self.s)

        def _langs_changed(self):
            self.s["export_langs"] = [l for l in LANGS if self.lang_vars[l].get()]
            save_settings(self.s)

        # ── Aufbau ──
        def build(self):
            if self.pending_title is None and hasattr(self, "title_entry"):
                self.pending_title = self.get_title()
            for w in self.root.winfo_children():
                w.destroy()
            set_ui_accent(self.s.get("brand_color"))
            set_tone(self.s.get("desc_tone"))
            T = self.T
            self.root.title("Stepwise")
            ctk.set_appearance_mode(self.s["appearance"])

            # Kopf
            head = ctk.CTkFrame(self.root, fg_color="transparent")
            head.pack(fill="x", padx=24, pady=(16, 0))
            ctk.CTkLabel(head, text="", image=self.logo).pack(side="left")
            tbox = ctk.CTkFrame(head, fg_color="transparent")
            tbox.pack(side="left", padx=(12, 0))
            ctk.CTkLabel(tbox, text="Stepwise", font=self.f_h1, text_color=TEXT, anchor="w").pack(anchor="w")
            ctk.CTkLabel(tbox, text=T["app_sub"], font=self.f_small, text_color=MUTED, anchor="w").pack(anchor="w")
            self.btn_settings = self.button(head, T["settings"], self.open_settings, "secondary")
            self.btn_settings.pack(side="right")
            self.btn_saveproj = self.button(head, T["save_project"], self.save_project, "secondary")
            self.btn_saveproj.pack(side="right", padx=8)
            self.btn_open = self.button(head, T["open"], self.open_project, "secondary")
            self.btn_open.pack(side="right")

            # Aufnahme-Leiste (kompakt)
            hero = ctk.CTkFrame(self.root, fg_color=CARD, corner_radius=16)
            hero.pack(fill="x", padx=24, pady=(14, 0))
            self.btn_rec = ctk.CTkButton(hero, text=T["start"], command=self.toggle_record, height=48,
                                         width=260, corner_radius=24, font=self.f_big, fg_color=RED,
                                         hover_color=RED_HOVER, text_color="white")
            self.btn_rec.pack(side="left", padx=(16, 0), pady=14)
            self.btn_pause = self.button(hero, T["pause"], self.toggle_pause, "secondary", width=100, height=48)
            self.btn_pause.configure(corner_radius=24)
            self.btn_pause.pack(side="left", padx=(10, 0))
            st = ctk.CTkFrame(hero, fg_color="transparent")
            st.pack(side="left", padx=18)
            self.dot = ctk.CTkLabel(st, text="●", font=self.f_body, text_color=GREEN)
            self.dot.pack(side="left", padx=(0, 6))
            self.status = ctk.CTkLabel(st, text="", font=self.f_bold, text_color=TEXT)
            self.status.pack(side="left")
            keys = ctk.CTkFrame(hero, fg_color="transparent")
            keys.pack(side="right", padx=16, pady=8)
            for i, key in enumerate(HOTKEYS):
                r, c = i % 2, (i // 2) * 2
                ctk.CTkLabel(keys, text=T["hint_" + key.split("_")[1]], font=self.f_small, text_color=MUTED,
                             height=22).grid(row=r, column=c, sticky="e", padx=(16 if c else 0, 8))
                self.key_chips(keys, self.s[key], self.lang).grid(row=r, column=c + 1, sticky="e", pady=2)

            # Titel
            self.title_entry = ctk.CTkEntry(self.root, height=40, corner_radius=10, font=self.f_body,
                                            placeholder_text=T["title_ph"], border_width=1,
                                            border_color=BORDER, fg_color=CARD, text_color=TEXT)
            self.title_entry.pack(fill="x", padx=24, pady=(12, 0))
            if self.pending_title:
                self.title_entry.insert(0, self.pending_title)
            self.pending_title = None

            # Arbeitsbereich: links Liste, rechts ausgewählter Schritt
            body = ctk.CTkFrame(self.root, fg_color="transparent")
            body.pack(fill="both", expand=True, padx=24, pady=(12, 0))
            body.grid_columnconfigure(1, weight=1)
            body.grid_rowconfigure(0, weight=1)
            self.body = body
            left = ctk.CTkFrame(body, fg_color="transparent", width=390)
            left.grid(row=0, column=0, sticky="ns")
            left.grid_propagate(False)
            left.pack_propagate(False)
            self.left = left
            lh = ctk.CTkFrame(left, fg_color="transparent")
            lh.pack(fill="x", padx=4, pady=(0, 4))
            ctk.CTkLabel(lh, text=T["steps_hdr"].upper(), font=self.f_tag, text_color=MUTED).pack(side="left")
            self.count_lbl = ctk.CTkLabel(lh, text="", font=self.f_tag, text_color=ACCENT)
            self.count_lbl.pack(side="left", padx=8)
            self.btn_clear = self.button(lh, T["clear_all"], self.clear_all, "ghost", height=26)
            self.btn_clear.pack(side="right")
            self.btn_trash = self.button(lh, "🗑", self.open_trash, "ghost", height=26)
            self.btn_trash.pack(side="right")
            self.btn_undo = self.button(lh, "↶", self.undo, "ghost", width=32, height=26)
            self.btn_undo.configure(font=ctk.CTkFont(FONT_FAMILY, 16, "bold"))
            self.btn_undo.pack(side="right")
            hr = ctk.CTkFrame(left, fg_color="transparent")
            hr.pack(fill="x", padx=4)
            self.hint_lbl = ctk.CTkLabel(hr, text="", font=self.f_small, text_color=MUTED, anchor="w")
            self.hint_lbl.pack(side="left", padx=2)
            self.btn_section = self.button(hr, T["add_section"], self.add_section, "ghost", height=24)
            self.btn_section.configure(text_color=ACCENT, font=self.f_small)
            self.btn_section.pack(side="right")
            self.list = ctk.CTkScrollableFrame(left, fg_color="transparent", corner_radius=0)
            self.list.pack(fill="both", expand=True)
            self.list.grid_columnconfigure(0, weight=1)
            self.right = ctk.CTkFrame(body, fg_color=CARD, corner_radius=16)
            self.right.grid(row=0, column=1, sticky="nsew", padx=(12, 0))
            self.panel = StepPanel(self.right, self)
            self.panel.pack(fill="both", expand=True)
            self.empty = ctk.CTkFrame(body, fg_color=CARD, corner_radius=16)
            ctk.CTkLabel(self.empty, text="◎", font=ctk.CTkFont(FONT_FAMILY, 46), text_color=BORDER).pack(
                pady=(70, 6))
            ctk.CTkLabel(self.empty, text=T["empty"], font=self.f_body, text_color=MUTED, justify="center",
                         wraplength=560).pack(padx=30, pady=(0, 40))

            # Fußleiste
            foot = ctk.CTkFrame(self.root, fg_color=CARD, corner_radius=16)
            foot.pack(fill="x", padx=24, pady=(12, 18))
            ff = ctk.CTkFrame(foot, fg_color="transparent")
            ff.pack(side="left", padx=18, pady=12)

            def group(col, title):
                ctk.CTkLabel(ff, text=title.upper(), font=self.f_tag, text_color=MUTED).grid(
                    row=0, column=col, sticky="w", padx=(0, 18))
                g = ctk.CTkFrame(ff, fg_color="transparent")
                g.grid(row=1, column=col, sticky="w", padx=(0, 18), pady=(4, 0))
                return g

            def check(master, text, var):
                ctk.CTkCheckBox(master, text=text, variable=var, font=self.f_body, fg_color=ACCENT,
                                hover_color=ACCENT_HOVER, checkbox_width=20, checkbox_height=20,
                                corner_radius=6, width=20).pack(side="left", padx=(0, 10))

            g = group(0, T["output"])
            for i, f in enumerate(FORMATS):           # 2 Zeilen à 3 Formate
                ctk.CTkCheckBox(g, text=FORMAT_LABELS[f], variable=self.fmt_vars[f], font=self.f_body,
                                fg_color=ACCENT, hover_color=ACCENT_HOVER, checkbox_width=20, checkbox_height=20,
                                corner_radius=6, width=20).grid(row=i // 3, column=i % 3, sticky="w",
                                                                padx=(0, 12), pady=(0, 4 if i < 3 else 0))
            g = group(1, T["langs"])
            for l in LANGS:
                check(g, LANG_SHORT[l], self.lang_vars[l])
            g = group(2, T["style"])
            self.style_map = {"simple": T["style_simple"], "modern": T["style_modern"],
                              "premium": T["style_premium"]}
            self.v_style = tk.StringVar(value=self.style_map[self.s["doc_style"]])
            ctk.CTkSegmentedButton(g, values=list(self.style_map.values()), variable=self.v_style,
                                   font=self.f_body, selected_color=ACCENT, selected_hover_color=ACCENT_HOVER,
                                   command=self._style_changed).pack(side="left")
            self.btn_export = self.button(foot, T["export"], self.export, "primary", width=140, height=44)
            self.btn_export.pack(side="right", padx=(8, 18))
            self.btn_preview = self.button(foot, T["preview"], self.preview, "secondary", height=44)
            self.btn_preview.pack(side="right")

            self.render_steps()
            self.update_controls()

        def _style_changed(self, _=None):
            inv = {v: k for k, v in self.style_map.items()}
            self.s["doc_style"] = inv.get(self.v_style.get(), "modern")
            save_settings(self.s)
            self.panel.refresh()         # Lupe je nach Stil sofort in der Arbeitsfläche zeigen

        def thumb(self, step, small=False):
            hidden = not show_image(step)
            brand = brand_of(self.s)
            key = (layers_key(step, brand["click_style"], brand["color"], None), small, hidden,
                   tuple(step.get("keys") or ()), step.get("count", 1))
            if key not in self.thumb_cache:
                box = (152, 86) if small else (256, 144)
                if hidden and step_keys(step, self.lang):            # Tastenschritt: Tastensymbole zeigen
                    im = keycaps_image(step_keys(step, self.lang), step.get("count", 1), 64)
                    bg = Image.new("RGBA", box, (0, 0, 0, 0))
                    im.thumbnail((box[0] - 8, box[1] - 8), Image.LANCZOS)
                    bg.paste(im, ((box[0] - im.width) // 2, (box[1] - im.height) // 2), im)
                    im = bg
                else:
                    im, _ = render_layers(step, brand["click_style"], brand["color"])
                    im.thumbnail(box, Image.LANCZOS)
                    if hidden:                                        # ausgeblendet: blass darstellen
                        im = Image.blend(im, Image.new("RGB", im.size, (236, 236, 240)), 0.7)
                # Bytes mit ablegen, damit die id nicht wiederverwendet werden kann
                self.thumb_cache[key] = (step["img"], ctk.CTkImage(light_image=im, dark_image=im,
                                                                   size=(im.width // 2, im.height // 2)))
            return self.thumb_cache[key][1]

        def badge(self, n, note=False):
            """Runde Nummern-Plakette, als Bild gezeichnet (wirkt auf jedem System gleich)."""
            key = (n, note, ACCENT)
            if key not in self._badges:
                from PIL import ImageFont
                S = 64
                im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
                d = ImageDraw.Draw(im)
                d.ellipse([0, 0, S - 1, S - 1], fill=(AMBER_RGB if note else hex_to_rgb(ACCENT)) + (255,))
                size = 30 if n < 10 else 26 if n < 100 else 20
                fp = bold_font_path()
                font = ImageFont.truetype(fp, size) if fp else ImageFont.load_default(size)
                d.text((S / 2, S / 2), str(n), fill="white", font=font, anchor="mm")
                self._badges[key] = ctk.CTkImage(light_image=im, dark_image=im, size=(30, 30))
            return self._badges[key]

        def grip(self):
            """Sechs Punkte als Griff-Symbol (gezeichnet, damit es überall gleich aussieht)."""
            if not hasattr(self, "_grip"):
                imgs = []
                for col in ((168, 168, 176), (110, 110, 118)):
                    im = Image.new("RGBA", (20, 32), (0, 0, 0, 0))
                    d = ImageDraw.Draw(im)
                    for cx in (5, 14):
                        for cy in (7, 16, 25):
                            d.ellipse([cx - 2.6, cy - 2.6, cx + 2.6, cy + 2.6], fill=col + (255,))
                    imgs.append(im)
                self._grip = ctk.CTkImage(light_image=imgs[0], dark_image=imgs[1], size=(10, 16))
            return self._grip

        def step_number(self, i):
            """Nummer eines Schritts im Dokument (Abschnitte werden nicht gezählt)."""
            return sum(1 for s in self.steps[:i + 1] if s["kind"] != "section")

        def _fixed_card(self, row, key, icon, title):
            card = ctk.CTkFrame(self.list, fg_color=CARD, corner_radius=12, border_width=2,
                                border_color=ACCENT if self.sel == key else CARD)
            card.grid(row=row, column=0, sticky="ew", padx=(2, 8), pady=3)
            lab = ctk.CTkLabel(card, text=f"{icon}   {title}", font=self.f_bold, text_color=TEXT, anchor="w")
            lab.pack(side="left", padx=14, pady=10)
            sub = ctk.CTkLabel(card, text="", font=self.f_small, text_color=MUTED, anchor="e")
            sub.pack(side="right", padx=12)
            for w in (card, lab, sub):
                w.bind("<Button-1>", lambda e, k=key: self.select(k))
            return card, sub

        def update_doc_cards(self):
            T, d = self.T, self.doc
            if getattr(self, "doc_sub", None):
                filled = len([v for v in (d.get("qm") or {}).values() if v]) + (1 if d.get("intro", "").strip() else 0)
                self.doc_sub.configure(text=T["card_filled"].format(n=filled) if filled else T["card_empty"])
            if getattr(self, "outro_sub", None):
                self.outro_sub.configure(text="✓" if d.get("outro", "").strip() else T["card_empty"])

        def render_steps(self):
            for w in self.list.winfo_children():
                w.destroy()
            T, lang = self.T, self.lang
            self.cards, self.card_refs = [], []
            self._indicator = None
            self.doc_sub = self.outro_sub = None
            n_steps = len([s for s in self.steps if s["kind"] != "section"])
            self.count_lbl.configure(text=str(n_steps) if n_steps else "")
            busy = self.state != "idle"
            self.hint_lbl.configure(text=T["list_hint"] if self.steps and not busy else "")
            if not self.steps:
                self.left.grid_remove()
                self.right.grid_remove()
                self.empty.grid(row=0, column=0, columnspan=2, sticky="nsew")
                self.panel.load(None)
                return
            self.empty.grid_remove()
            self.left.grid()
            self.right.grid()
            sel = getattr(self, "sel", 0)
            if not isinstance(sel, str):
                self.sel = min(max(sel, 0), len(self.steps) - 1)
            self.doc_card, self.doc_sub = self._fixed_card(0, "doc", "📄", T["card_doc"])
            num = 0
            for i, s in enumerate(self.steps):
                section = s["kind"] == "section"
                is_note = s["kind"] == "note"
                card = ctk.CTkFrame(self.list, fg_color=CARD, corner_radius=12, border_width=2,
                                    border_color=ACCENT if i == self.sel else CARD)
                card.grid(row=i + 1, column=0, sticky="ew", padx=(2, 8), pady=(10 if section else 3, 3))
                card.grid_columnconfigure(3, weight=1)
                self.cards.append(card)
                grip = ctk.CTkLabel(card, text="", image=self.grip(), width=14, cursor="" if busy else "fleur")
                grip.grid(row=0, column=0, padx=(8, 0))
                if section:
                    bar = ctk.CTkFrame(card, width=5, height=26, corner_radius=3, fg_color=ACCENT)
                    bar.grid(row=0, column=1, padx=(8, 8), pady=10)
                    th = ctk.CTkLabel(card, text="§", font=self.f_h2, text_color=ACCENT, width=20)
                    th.grid(row=0, column=2)
                    desc = ctk.CTkLabel(card, text=clean_text(describe(s, lang), 60).upper() or "…", font=self.f_bold,
                                        text_color=ACCENT, anchor="w", justify="left", wraplength=230)
                    desc.grid(row=0, column=3, sticky="w", padx=(8, 4))
                    badge = bar
                else:
                    num += 1
                    badge = ctk.CTkLabel(card, text="", image=self.badge(num, is_note), width=30, height=30)
                    badge.grid(row=0, column=1, padx=(6, 8), pady=8)
                    th = ctk.CTkLabel(card, text="", image=self.thumb(s, small=True))
                    th.grid(row=0, column=2, pady=8)
                    desc = ctk.CTkLabel(card, text=clean_text(describe(s, lang), 72), font=self.f_small,
                                        text_color=TEXT, anchor="w", justify="left", wraplength=156)
                    desc.grid(row=0, column=3, sticky="w", padx=(10, 4))
                self.card_refs.append((desc, th))
                ctk.CTkButton(card, text="✕", width=26, height=26, corner_radius=13,
                              command=lambda n=i: self.delete_step(n), fg_color="transparent", hover_color=CHIP,
                              text_color=MUTED, font=self.f_bold, state="disabled" if busy else "normal").grid(
                    row=0, column=4, padx=(0, 6))
                if not busy:
                    for w in (card, grip, badge, th, desc):
                        self._bind_drag(w, i, click=lambda n=i: self.select(n))
            self.outro_card, self.outro_sub = self._fixed_card(len(self.steps) + 1, "outro", "🏁", T["card_outro"])
            self.update_doc_cards()
            self.panel.load(self.sel)

        def select(self, i, scroll=True):
            if not self.steps or i is None:
                return
            if not isinstance(i, str):
                if i < 0:
                    i = "doc"
                elif i >= len(self.steps):
                    i = "outro"
            old = getattr(self, "sel", 0)
            self.sel = i
            for key, card in (("doc", getattr(self, "doc_card", None)), ("outro", getattr(self, "outro_card", None))):
                if card is not None:
                    card.configure(border_color=ACCENT if i == key else CARD)
            if isinstance(old, int) and old < len(self.cards):
                self.cards[old].configure(border_color=CARD)
            if isinstance(i, int) and i < len(self.cards):
                self.cards[i].configure(border_color=ACCENT)
                if scroll:
                    self._scroll_to(i)
            self.panel.load(i)

        def add_section(self):
            if self.state != "idle":
                return
            pos = self.sel if isinstance(self.sel, int) else (0 if self.sel == "doc" else len(self.steps))
            self.guide.add_section(pos, self.T["new_section"])
            self.sel = pos
            self.changed()
            self.panel.text.focus_set()
            self.panel.text._textbox.tag_add("sel", "1.0", "end")

        def _scroll_to(self, i):
            """Ausgewählte Karte in den sichtbaren Bereich der Liste holen."""
            try:
                self.root.update_idletasks()
                canvas = self.list._parent_canvas
                total = max(1, self.list.winfo_height())
                card = self.cards[i]
                top, bottom = card.winfo_y() / total, (card.winfo_y() + card.winfo_height()) / total
                v0, v1 = canvas.yview()
                if top < v0:
                    canvas.yview_moveto(top)
                elif bottom > v1:
                    canvas.yview_moveto(bottom - (v1 - v0))
            except Exception:
                pass

        def step_edited(self, i, image=False):
            """Nach einer Änderung in der Arbeitsfläche: nur die betroffene Karte aktualisieren."""
            self.saved = False
            if 0 <= i < len(self.card_refs):
                desc, th = self.card_refs[i]
                desc.configure(text=clean_text(describe(self.steps[i], self.lang), 72))
                if image:
                    th.configure(image=self.thumb(self.steps[i], small=True))
            self.update_controls()
            self.schedule_recovery()

        def _nav_key(self, e, delta=0, delete=False):
            try:
                focus = self.root.focus_get()
            except Exception:
                return
            if self.state != "idle" or not self.steps or isinstance(focus, (tk.Entry, tk.Text)):
                return
            if focus is not None and focus.winfo_toplevel() is not self.root:
                return
            if delete:
                if isinstance(self.sel, int):
                    self.delete_step(self.sel)
            elif self.sel == "doc":
                self.select(0 if delta > 0 else "doc")
            elif self.sel == "outro":
                self.select(len(self.steps) - 1 if delta < 0 else "outro")
            else:
                self.select(self.sel + delta)
            return "break"

        # ── Sortieren per Drag & Drop ──
        def _bind_drag(self, w, i, click=None):
            w.bind("<ButtonPress-1>", lambda e: self._drag_press(e, i, click), add="+")
            w.bind("<B1-Motion>", self._drag_motion, add="+")
            w.bind("<ButtonRelease-1>", self._drag_release, add="+")

        def _drag_press(self, e, i, click):
            self._drag = dict(src=i, x0=e.x_root, y0=e.y_root, click=click, active=False, ins=None)

        def _drag_motion(self, e):
            d = getattr(self, "_drag", None)
            if not d:
                return
            if not d["active"]:
                if math.hypot(e.x_root - d["x0"], e.y_root - d["y0"]) < 6:
                    return
                self._drag_begin()
            self._ghost_move(e.x_root, e.y_root)
            self._drag_target(e.y_root)

        def _drag_begin(self):
            d = self._drag
            d["active"] = True
            src = self.cards[d["src"]]
            src.configure(fg_color=("#EDEDF0", "#1B1B1E"), border_color=BORDER)
            self.root.configure(cursor="fleur")
            self.root.bind("<Escape>", lambda e: self._drag_cancel())
            # schwebende Karte am Mauszeiger
            s = self.steps[d["src"]]
            key = "#010203"
            g = tk.Toplevel(self.root)
            g.overrideredirect(True)
            g.attributes("-topmost", True)
            try:
                g.attributes("-alpha", 0.94)
                if IS_WIN:
                    g.attributes("-transparentcolor", key)
            except Exception:
                pass
            g.configure(bg=key if IS_WIN else (CARD[1] if is_dark() else CARD[0]))
            box = ctk.CTkFrame(g, fg_color=CARD, corner_radius=14, border_width=2, border_color=ACCENT,
                               bg_color=key if IS_WIN else "transparent")
            box.pack()
            ctk.CTkLabel(box, text="", image=self.badge(d["src"] + 1, s["kind"] == "note"), width=30).pack(
                side="left", padx=(12, 8), pady=10)
            ctk.CTkLabel(box, text="", image=self.thumb(s)).pack(side="left", pady=8)
            ctk.CTkLabel(box, text=clean_text(describe(s, self.lang), 48), font=self.f_bold, text_color=TEXT,
                         anchor="w").pack(side="left", padx=(12, 18))
            d["ghost"] = g
            # Einfügelinie (Punkt + Linie in Akzentfarbe)
            bgc = BG[1] if is_dark() else BG[0]
            ind = tk.Canvas(self.list, height=12, highlightthickness=0, bg=bgc)

            def draw(_=None):
                ind.delete("all")
                w = ind.winfo_width()
                ind.create_line(14, 6, w - 4, 6, fill=ACCENT, width=3, capstyle="round")
                ind.create_oval(3, 1, 13, 11, outline=ACCENT, width=3, fill=bgc)
            ind.bind("<Configure>", draw)
            self._indicator = ind
            self._drag_autoscroll()

        def _ghost_move(self, x, y):
            g = self._drag.get("ghost")
            if g:
                g.geometry(f"+{x + 16}+{y - 24}")

        def _drag_target(self, y_root):
            d = self._drag
            if not d or not self.cards:
                return
            y = y_root - self.list.winfo_rooty()
            ins = len(self.cards)
            for k, c in enumerate(self.cards):
                if y < c.winfo_y() + c.winfo_height() / 2:
                    ins = k
                    break
            d["ins"] = ins
            if ins in (d["src"], d["src"] + 1):
                self._indicator.place_forget()
                return
            if ins < len(self.cards):
                ly = self.cards[ins].winfo_y() - 10
            else:
                last = self.cards[-1]
                ly = last.winfo_y() + last.winfo_height() - 2
            self._indicator.place(x=4, y=ly, relwidth=1.0, width=-10)
            self._indicator.tk.call("raise", self._indicator._w)   # Fenster nach vorn (nicht Canvas-Element)

        def _drag_autoscroll(self):
            d = getattr(self, "_drag", None)
            if not d or not d["active"]:
                return
            try:
                canvas = self.list._parent_canvas
                py = self.root.winfo_pointery()
                top, h = canvas.winfo_rooty(), canvas.winfo_height()
                zone = 70
                step = 0
                if py < top + zone:
                    step = -1 - int((top + zone - py) / 25)
                elif py > top + h - zone:
                    step = 1 + int((py - (top + h - zone)) / 25)
                if step:
                    canvas.yview_scroll(step, "units")
                    self._drag_target(py)
            except Exception:
                pass
            self.root.after(45, self._drag_autoscroll)

        def _drag_cleanup(self):
            d = getattr(self, "_drag", None)
            self._drag = None
            self.root.configure(cursor="")
            self.root.unbind("<Escape>")
            if d and d.get("ghost"):
                d["ghost"].destroy()
            if self._indicator:
                self._indicator.destroy()
                self._indicator = None
            return d

        def _drag_cancel(self):
            d = self._drag_cleanup()
            if d and d["src"] < len(self.cards):
                self.cards[d["src"]].configure(fg_color=CARD, border_color=CARD)

        def _drag_release(self, e):
            d = getattr(self, "_drag", None)
            if not d:
                return
            if not d["active"]:
                self._drag = None
                if d["click"]:
                    d["click"]()
                return
            self._drag_cleanup()
            src, ins = d["src"], d["ins"]
            dst = self.guide.move(src, ins)
            if dst is None:
                if src < len(self.cards):
                    self.cards[src].configure(fg_color=CARD, border_color=CARD)
                return
            sel = getattr(self, "sel", 0)
            if not isinstance(sel, int):
                pass
            elif sel == src:
                self.sel = dst
            elif src < sel <= dst:
                self.sel = sel - 1
            elif dst <= sel < src:
                self.sel = sel + 1
            self.changed()
            self._flash(dst)

        def _flash(self, k, frame=0):
            """Verschobene Karte kurz rot aufleuchten lassen und sanft ausblenden."""
            if k >= len(self.cards):
                return
            frames = 14
            t = frame / frames
            light = rgb_to_hex(mix(hex_to_rgb(ACCENT), hex_to_rgb(CARD[0]), t))
            dark = rgb_to_hex(mix(hex_to_rgb(ACCENT), hex_to_rgb(CARD[1]), t))
            try:
                self.cards[k].configure(border_color=(light, dark))
            except Exception:
                return
            if frame < frames:
                self.root.after(450 if frame == 0 else 40, lambda: self._flash(k, frame + 1))

        # ── Rückgängig & Änderungen ──
        def snapshot(self):
            self.guide.snapshot()

        def undo(self):
            if self.state == "idle" and self.guide.undo():
                self.changed()

        def changed(self, render=True):
            self.guide.mark_changed()
            if render:
                self.render_steps()
            self.update_controls()
            self.schedule_recovery()

        def schedule_recovery(self, delay=1200):
            if self._recovery_job:
                self.root.after_cancel(self._recovery_job)
            self._recovery_job = self.root.after(delay, self._write_recovery)

        def _write_recovery(self):
            self._recovery_job = None
            try:
                write_recovery(self.steps, self.get_title(), self.doc, self.trash)
            except Exception:
                log(traceback.format_exc())

        def check_recovery(self):
            rec = read_recovery()
            if not rec or not (rec["steps"] or rec["trash"]):
                return
            T = self.T
            when = dt.datetime.fromtimestamp(rec["saved"] or time.time()).strftime("%d.%m.%Y %H:%M")
            r = self.ask("Stepwise", T["q_recover"].format(n=len(rec["steps"]), date=when),
                         [(T["b_drop"], "drop", "secondary"), (T["b_restore"], "restore", "primary")])
            if r == "restore":
                self.guide.load(rec, saved=False)
                self.set_title(rec["title"])
                self.render_steps()
                self.update_controls()
            elif r == "drop":
                clear_recovery()

        def update_controls(self):
            T = self.T
            rec = self.state != "idle"
            self.btn_rec.configure(text=T["stop"] if rec else T["start"],
                                   fg_color=("#2B2B2F", "#3D3D43") if rec else RED,
                                   hover_color=("#1C1C1F", "#4A4A52") if rec else RED_HOVER)
            self.btn_pause.configure(state="normal" if rec else "disabled",
                                     text=T["resume"] if self.state == "paused" else T["pause"])
            for b in (self.btn_settings, self.btn_export, self.btn_preview, self.btn_open, self.btn_saveproj,
                      self.btn_clear, self.btn_section):
                b.configure(state="disabled" if rec else "normal")
            self.btn_undo.configure(state="normal" if self.undo_stack and not rec else "disabled")
            self.btn_trash.configure(text=f"🗑 {len(self.trash)}" if self.trash else "🗑",
                                     state="normal" if self.trash and not rec else "disabled")
            n = self.rec_count if rec else len([x for x in self.steps if x["kind"] != "section"])
            if self.state == "recording":
                self.status.configure(text=T["st_rec"].format(n=n))
                self.dot.configure(text_color=RED)
                self.root.title(T["rec_title"])
            elif self.state == "paused":
                self.status.configure(text=T["st_paused"].format(n=n))
                self.dot.configure(text_color=AMBER)
                self.root.title(T["paused_title"])
            else:
                self.status.configure(text=T["st_done"].format(n=n) if n else T["st_ready"])
                self.dot.configure(text_color=GREEN)
                name = f" – {os.path.basename(self.project_path)}" if self.project_path else ""
                self.root.title("Stepwise" + name)

        # ── Aufnahme ──
        def record_after(self, idx):
            """Ab dem gewählten Schritt weitere Schritte aufnehmen (werden danach eingefügt)."""
            if self.state == "idle" and isinstance(idx, int):
                self.toggle_record(insert_at=idx + 1)

        def record_replace(self, idx):
            """Den gewählten Schritt neu aufnehmen (die Aufnahme ersetzt ihn)."""
            if self.state == "idle" and isinstance(idx, int):
                self.toggle_record(insert_at=idx, replace=True)

        def toggle_record(self, insert_at=None, replace=False):
            if self.state != "idle":
                return self.stop_recording()
            T = self.T
            if not IS_WIN:
                return self.ask(T["error"], T["not_windows"], [(T["b_ok"], True, "primary")])
            for mod in ("pynput", "mss", "uiautomation"):
                try:
                    __import__(mod)
                except Exception:
                    return self.ask(T["error"], T["missing"].format(mod=mod), [(T["b_ok"], True, "primary")])
            self._insert = None
            if insert_at is not None:
                self.snapshot()
                self._insert = (insert_at, replace)
            elif self.steps and not self.saved:
                r = self.ask("Stepwise", T["q_existing"],
                             [(T["b_cancel"], None, "secondary"), (T["b_append"], "append", "secondary"),
                              (T["b_new"], "new", "primary")])
                if r is None:
                    return
                if r == "new":
                    self.guide.discard()
            elif self.steps:
                self.guide.discard()
                self.project_path = None
            if self._insert:
                self._rec_start = 0
                self.recorder = Recorder(self.s, self.ui_q, [])
                self.rec_count = 0
            else:
                self._rec_start = len(self.steps)
                self.recorder = Recorder(self.s, self.ui_q, self.steps)
                self.rec_count = len(self.steps)
            self.rec_seconds, self._tick_last = 0.0, time.time()
            self.state = "recording"
            self.update_controls()
            self.render_steps()
            if self.s["hide_mode"] == "hide":
                self.root.withdraw()
            else:
                self.root.iconify()
            if self.s.get("show_overlay", True):
                try:
                    self.overlay = Overlay(self)
                    if not self.overlay.ok:       # Ausschluss aus Screenshots nicht möglich → lieber ohne
                        self.overlay.destroy()
                        self.overlay = None
                except Exception:
                    log(traceback.format_exc())
                    self.overlay = None
            beep("start", self.s["sounds"])
            # kurz warten, damit der Klick auf den Start-Button nicht mit aufgezeichnet wird
            self.root.after(400, self._start_hooks)

        def _start_hooks(self):
            if self.state == "idle" or not self.recorder:
                return
            try:
                self.recorder.start()
            except Exception as e:
                log(traceback.format_exc())
                self.stop_recording()
                self.ask(self.T["error"], str(e), [(self.T["b_ok"], True, "primary")])

        def stop_recording(self):
            if self.state == "idle":
                return
            rec, self.recorder = self.recorder, None
            ins, self._insert = getattr(self, "_insert", None), None
            recorded = rec.stop() if rec else []
            self.state = "idle"
            start = ins[0] if ins else getattr(self, "_rec_start", 0)
            if not rec and not ins:
                recorded = self.steps
            new = self.guide.finish_recording(recorded, start, ins, self.s)
            if (self.s.get("auto_title", True) and new and not ins
                    and self.get_title() in {"", *(DOC[l]["title_default"] for l in LANGS)}):
                t_ = suggest_title(self.steps, self.lang)
                if t_:
                    self.set_title(t_)
                    self.pending_title = t_
            if self.s.get("auto_sensitive", True) and new:
                self.scan_sensitive(new)
            self.sel = max(0, min(start, len(self.steps) - 1))
            if self.overlay:
                self.overlay.destroy()
                self.overlay = None
            beep("stop", self.s["sounds"])
            self.root.deiconify()
            self.root.lift()
            self.root.attributes("-topmost", True)
            self.root.after(600, lambda: self.root.attributes("-topmost", False))
            self.root.focus_force()
            self.render_steps()
            self.update_controls()
            self.schedule_recovery(100)

        def scan_sensitive(self, steps):
            """Sensible Daten per Windows-Texterkennung suchen (im Hintergrund) und als entfernbare
            Verpixelung eintragen."""
            if not IS_WIN:
                return
            todo = [s for s in steps if s["kind"] not in ("section", "key") and s.get("img")]
            if not todo:
                return
            results = []

            def work():
                for s in todo:
                    try:
                        img = Image.open(io.BytesIO(s["img"])).convert("RGB")
                        boxes = find_sensitive(ocr_lines(img))
                        if boxes:
                            results.append((s, boxes))
                    except Exception:
                        log(traceback.format_exc())
                        break                       # Texterkennung nicht verfügbar
                results.append(None)

            def poll():
                if not results or results[-1] is not None:
                    self.root.after(300, poll)
                    return
                total = self.guide.add_sensitive(results[:-1])
                if total:
                    self.render_steps()
                    if self.panel.idx is not None:
                        self.panel.load(self.panel.idx)
                    try:
                        self.status.configure(text=self.T["st_sensitive_done"].format(n=total))
                    except Exception:
                        pass
                    self.schedule_recovery()
            try:
                self.status.configure(text=self.T["st_sensitive"])
            except Exception:
                pass
            threading.Thread(target=work, daemon=True).start()
            self.root.after(300, poll)

        def toggle_pause(self):
            if self.state == "recording":
                self.state = "paused"
                self.recorder.paused = True
                beep("pause", self.s["sounds"])
            elif self.state == "paused":
                self.state = "recording"
                self.recorder.paused = False
                beep("resume", self.s["sounds"])
            self.update_controls()

        def request_note(self, shot_taken=False):
            if self.state == "idle" or self.note_open or not self.recorder:
                return
            rec = self.recorder
            if not shot_taken:
                rec.request_note_shot()
            self.note_open = True
            was_paused = rec.paused
            rec.paused = True

            def done(text):
                self.note_open = False
                if text and self.recorder is rec:
                    rec.add_note(text)
                    beep("note", self.s["sounds"])
                if self.recorder is rec:
                    rec.paused = was_paused if self.state == "recording" else True
            self.root.after(30, lambda: NoteDialog(self, done))

        def _tick(self):
            now = time.time()
            if self.state != "idle" and self._tick_last:
                if self.state == "recording":
                    self.rec_seconds += now - self._tick_last
                if self.overlay:
                    try:
                        self.overlay.update_state(self.rec_seconds, self.rec_count, self.state == "paused")
                    except Exception:
                        pass
            self._tick_last = now
            self.root.after(500, self._tick)

        def _poll(self):
            try:
                while True:
                    msg = self.ui_q.get_nowait()
                    if msg[0] == "hotkey":
                        if msg[1] == "stop":
                            self.stop_recording()
                        elif msg[1] == "pause":
                            self.toggle_pause()
                        elif msg[1] == "note":
                            self.request_note(shot_taken=True)
                        elif msg[1] == "shot":
                            beep("note", self.s["sounds"])
                    elif msg[0] == "count":
                        self.rec_count = msg[1]
                        if self.state != "idle":
                            self.update_controls()
                            self.schedule_recovery(1500)
                    elif msg[0] == "error":
                        self.stop_recording()
                        self.ask(self.T["error"], msg[1], [(self.T["b_ok"], True, "primary")])
            except queue.Empty:
                pass
            self.root.after(80, self._poll)

        # ── Schritte bearbeiten ──
        def delete_step(self, i):
            if self.state != "idle" or not self.guide.delete(i):
                return
            self.sel = min(i, len(self.steps) - 1) if self.steps else 0
            self.changed()

        def clear_all(self):
            T = self.T
            if not self.steps:
                return
            if self.ask("Stepwise", T["q_discard"],
                        [(T["b_cancel"], None, "secondary"), (T["clear_all"], True, "danger")]):
                self.guide.clear()
                self.project_path = None
                self.changed()

        def open_trash(self):
            if self.trash and self.state == "idle":
                TrashDialog(self)

        def restore_trash(self, items):
            self.guide.restore_trash(items)
            self.changed()

        def open_settings(self):
            if self.state == "idle":
                self.pending_title = self.get_title()
                SettingsDialog(self)

        # ── Projekte ──
        def open_project(self):
            from tkinter import filedialog
            T = self.T
            if self.state != "idle":
                return
            if self.steps and not self.saved:
                if not self.ask("Stepwise", T["q_open_unsaved"],
                                [(T["b_cancel"], None, "secondary"), (T["b_open_anyway"], True, "primary")]):
                    return
            path = filedialog.askopenfilename(parent=self.root, initialdir=self.s.get("last_dir"),
                                              filetypes=[(T["project_type"], "*" + PROJECT_EXT)])
            if path:
                self.load_project_file(path)

        def load_project_file(self, path):
            T = self.T
            try:
                proj = load_project(path)
            except Exception as e:
                log(traceback.format_exc())
                return self.ask(T["error"], T["project_error"].format(err=e), [(T["b_ok"], True, "primary")])
            self.guide.load(proj, saved=True)
            self.sel = 0
            self.project_path = path
            self.s["last_dir"] = os.path.dirname(path)
            save_settings(self.s)
            self.set_title(proj["title"])
            self.changed()
            self.saved = True

        def save_project(self):
            from tkinter import filedialog
            T = self.T
            if self.state != "idle":
                return
            if not self.steps:
                return self.ask("Stepwise", T["no_steps"], [(T["b_ok"], True, "primary")])
            path = self.project_path
            if not path:
                title = self.get_title() or DOC[self.lang]["title_default"]
                safe = re.sub(r'[\\/:*?"<>|]+', "_", title).strip() or "Stepwise"
                path = filedialog.asksaveasfilename(
                    parent=self.root, initialdir=self.s.get("last_dir") or documents_dir(),
                    initialfile=safe + PROJECT_EXT, defaultextension=PROJECT_EXT,
                    filetypes=[(T["project_type"], "*" + PROJECT_EXT)])
                if not path:
                    return
            try:
                save_project(path, self.steps, self.get_title(), self.doc, self.trash)
            except Exception as e:
                log(traceback.format_exc())
                return self.ask(T["error"], T["save_error"].format(fmt=T["project_type"], err=e),
                                [(T["b_ok"], True, "primary")])
            self.project_path = path
            self.s["last_dir"] = os.path.dirname(path)
            save_settings(self.s)
            self.saved = True
            self.update_controls()
            self.ask("Stepwise", T["project_saved"], [(T["b_ok"], True, "primary")],
                     files=[os.path.basename(path)])

        # ── Export ──
        def export(self):
            from tkinter import filedialog
            T = self.T
            if self.state != "idle":
                return
            if not self.steps:
                return self.ask("Stepwise", T["no_steps"], [(T["b_ok"], True, "primary")])
            fmts = [f for f in FORMATS if self.fmt_vars[f].get()]
            langs = [l for l in LANGS if self.lang_vars[l].get()]
            if not fmts:
                return self.ask("Stepwise", T["no_format"], [(T["b_ok"], True, "primary")])
            if not langs:
                return self.ask("Stepwise", T["no_lang"], [(T["b_ok"], True, "primary")])
            title = self.get_title()
            initial = f"{file_stem(title, self.lang)} {dt.datetime.now():%Y-%m-%d %H-%M}"
            path = None
            folder = os.path.expandvars(os.path.expanduser(self.s.get("export_dir") or ""))
            if folder:                                  # Standard-Exportordner: ohne Nachfragen speichern
                try:
                    os.makedirs(folder, exist_ok=True)
                    path = free_base(folder, initial, fmts, langs) + "." + fmts[0]
                except Exception as e:
                    log(f"Exportordner nicht nutzbar: {e}")
                    self.ask(T["error"], T["export_dir_err"].format(p=folder), [(T["b_ok"], True, "primary")])
            if not path:
                path = filedialog.asksaveasfilename(
                    parent=self.root, initialdir=self.s.get("last_dir") or documents_dir(), initialfile=initial,
                    defaultextension="." + fmts[0], filetypes=[(FORMAT_LABELS[f], "*." + f) for f in fmts])
                if not path:
                    return
                self.s["last_dir"] = os.path.dirname(path)
                save_settings(self.s)
            base = os.path.splitext(path)[0]
            self.root.configure(cursor="watch")
            self.root.update()
            done, errors = export_guide(base, fmts, langs, title, self.steps, self.s["doc_style"],
                                        brand_of(self.s), self.doc)
            for f, e in errors:
                self.ask(T["error"], T["save_error"].format(fmt=FORMAT_LABELS[f], err=e),
                         [(T["b_ok"], True, "primary")])
            self.root.configure(cursor="")
            if done:
                self.saved = True
                r = self.ask("Stepwise", T["saved"], [(T["b_close"], None, "secondary"),
                                                           (T["b_open"], "open", "primary")],
                             files=[os.path.basename(p) for p in done])
                if r == "open":
                    open_path(os.path.dirname(done[0]))

        def preview(self):
            """Dokument im gewählten Stil als temporäre Datei erzeugen und sofort öffnen."""
            T = self.T
            if self.state != "idle":
                return
            if not self.steps:
                return self.ask("Stepwise", T["no_steps"], [(T["b_ok"], True, "primary")])
            fmts = [f for f in FORMATS if self.fmt_vars[f].get()]
            langs = [l for l in LANGS if self.lang_vars[l].get()]
            fmt = "pdf" if "pdf" in fmts or not fmts else fmts[0]
            lang = langs[0] if langs else self.lang
            title = self.get_title()
            if not title or title in {DOC[l]["title_default"] for l in LANGS}:
                title = DOC[lang]["title_default"]
            folder = os.path.join(tempfile.gettempdir(), "Stepwise-Preview")
            os.makedirs(folder, exist_ok=True)
            for old in os.listdir(folder):           # alte Vorschauen aufräumen (geöffnete bleiben gesperrt)
                try:
                    os.remove(os.path.join(folder, old))
                except Exception:
                    pass
            path = os.path.join(folder, f"{T['preview']}_{dt.datetime.now():%H-%M-%S}.{fmt}")
            self.status.configure(text=T["preview_busy"])
            self.btn_preview.configure(state="disabled")
            self.root.configure(cursor="watch")
            self.root.update()
            try:
                EXPORTERS[fmt](path, self.steps, title, lang, self.s["doc_style"], brand_of(self.s), self.doc)
                open_path(path)
            except Exception as e:
                log(traceback.format_exc())
                self.ask(T["error"], T["save_error"].format(fmt=FORMAT_LABELS[fmt], err=e),
                         [(T["b_ok"], True, "primary")])
            finally:
                self.root.configure(cursor="")
                self.btn_preview.configure(state="normal")
                self.update_controls()

        def on_close(self):
            T = self.T
            if self.state != "idle":
                self.stop_recording()
            if self.steps and not self.saved:
                if not self.ask("Stepwise", T["q_quit"],
                                [(T["b_cancel"], None, "secondary"), (T["b_quit"], True, "danger")]):
                    return
            if self._recovery_job:
                self.root.after_cancel(self._recovery_job)
            clear_recovery()
            self.root.destroy()

        def run(self):
            self.root.mainloop()

    App.Overlay, App.NoteDialog, App.StepPanel = Overlay, NoteDialog, StepPanel   # für Tests
    return App


def main():
    if "--version" in sys.argv:
        print(VERSION)
        return
    if "--make-icon" in sys.argv:
        i = sys.argv.index("--make-icon")
        path = sys.argv[i + 1] if len(sys.argv) > i + 1 else "icon.ico"
        make_icon_file(path)
        print("Icon geschrieben:", path)
        return
    open_path = next((a for a in sys.argv[1:] if a.lower().endswith(PROJECT_EXT)
                      and os.path.exists(a)), None)
    try:
        App = run_app()
        App(open_path).run()
    except Exception:
        log(traceback.format_exc())
        raise


if __name__ == "__main__":
    main()
