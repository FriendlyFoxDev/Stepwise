"""Controller der Web-Oberfläche mit nachgestelltem Rekorder."""
import base64
import io
import json
import os
import re
import sys
import tempfile
import zipfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ["APPDATA"] = tempfile.mkdtemp()       # Bibliothek und Protokoll der Tests, nicht die echten
import stepwise as sw  # noqa: E402
import stepwise_web as web  # noqa: E402
from PIL import Image  # noqa: E402

SETTINGS = dict(sw.default_settings(), ui_lang="de", auto_sensitive=False)


class FakeOneNote:
    """Stellt die OneNote-Desktop-App nach (anstelle von sw.onenote_run) und merkt sich die Seiten."""
    def __init__(self):
        self.pages = {}

    def __call__(self, xml):
        import xml.etree.ElementTree as ET
        page = "{seite-%d}" % (len(self.pages) + 1)
        xml = xml.replace(sw.ONENOTE_PAGE_TOKEN, page)
        assert ET.fromstring(xml.encode("utf-8")).get("ID") == page          # muss gültiges XML sein
        self.pages[page] = xml
        return page, "onenote:///C:/Notizbuch/Schnelle%20Notizen.one#" + page


def onenote_data(xml):
    """Eingebettete Bilder einer OneNote-Seite als Bytes."""
    return b"".join(base64.b64decode(m) for m in re.findall(r"<one:Data>([A-Za-z0-9+/=]+)</one:Data>", xml))


class FakeRecorder:
    def __init__(self, settings, ui_queue, steps):
        self.steps = steps

    def start(self):
        img = sw.encode_jpeg(Image.new("RGB", (400, 200), "white"))
        self.steps.append(dict(kind="key", keys=["ctrl", "s"], t=0.0, _t=0.0, img=img))

    def stop(self):
        return self.steps


class Recording(unittest.TestCase):
    def setUp(self):
        self.changes = []
        self.c = web.Controller(dict(SETTINGS), FakeRecorder, lambda: self.changes.append(1))

    def test_record_and_stop_by_hotkey(self):
        self.assertTrue(self.c.start())
        self.assertFalse(self.c.start())                       # läuft schon
        self.c.listen()
        self.assertEqual(self.c.view()["steps"], [])           # während der Aufnahme nichts anzeigen
        self.c.handle(("hotkey", "stop"))
        v = self.c.view()
        self.assertFalse(v["recording"])
        self.assertEqual(len(v["steps"]), 1)
        self.assertTrue(v["steps"][0]["thumb"].startswith("data:image/"))
        self.assertIn("F12", v["stopKey"])
        self.assertTrue(self.c.image(0)["src"].startswith("data:image/"))
        self.assertIsNone(self.c.image(7))
        self.assertTrue(self.changes)

    def test_error_stops_and_is_shown(self):
        self.c.start()
        self.c.handle(("error", "kaputt"))
        self.assertEqual((self.c.recording, self.c.view()["error"]), (False, "kaputt"))

    def test_stop_without_recording(self):
        self.assertFalse(self.c.stop())


class Editing(unittest.TestCase):
    def setUp(self):
        self.c = web.Controller(dict(SETTINGS), FakeRecorder)
        self.c.start()
        self.c.listen()
        self.c.stop()
        first = self.c.guide.steps[0]
        self.c.guide.steps.append(dict(first, keys=["ctrl", "p"]))

    def texts(self, v):
        return [s["text"] for s in v["steps"]]

    def test_typing_is_one_undo_step(self):
        before = self.texts(self.c.view())
        self.c.set_text(0, "Ab", True)
        v = self.c.set_text(0, "Abc ", False)
        self.assertEqual(self.texts(v)[0], "Abc")
        self.assertEqual(self.texts(self.c.undo()), before)
        self.assertEqual(self.texts(self.c.set_text(0, "", True)), before)   # leer = automatischer Text

    def test_hide_image(self):
        old = self.c.view()["steps"][0]
        new = self.c.set_show_image(0, False)["steps"][0]
        self.assertFalse(new["showImage"])
        self.assertNotEqual(new["key"], old["key"])        # sonst zeigte die Seite das alte Bild
        self.assertTrue(self.c.undo()["steps"][0]["showImage"])

    def test_delete_all_can_be_undone(self):
        self.c.delete(1)
        v = self.c.delete(0)
        self.assertEqual((v["steps"], v["canUndo"]), ([], True))
        self.assertEqual(len(self.c.undo()["steps"]), 1)

    def test_move(self):
        before = self.texts(self.c.view())
        self.assertEqual(self.texts(self.c.move(0, 2)), before[::-1])
        self.assertEqual(self.texts(self.c.move(1, 99)), before[::-1])       # schon am Ende

    def test_ignored_while_recording_or_out_of_range(self):
        self.assertEqual(len(self.c.delete(9)["steps"]), 2)
        self.c.start()
        self.c.delete(0)
        self.c.undo()
        self.assertEqual(self.c.guide.steps, [])


class ClickRecorder(FakeRecorder):
    def start(self):
        img = sw.encode_jpeg(Image.new("RGB", (800, 500), "white"))
        self.steps.append(dict(kind="click", x=100, y=100, el=None, win={"kind": "window"}, t=0.0, _t=0.0, img=img,
                               pt=[100, 100], click={"pt": [100, 100], "rect": [60, 85, 160, 115]},
                               zoom=[20, 20, 720, 480]))


@mock.patch.object(sw, "save_settings", lambda s: None)
class LoupeAndMarker(unittest.TestCase):
    def setUp(self):
        self.c = web.Controller(dict(SETTINGS, auto_clean=False, auto_title=False, doc_style="premium"), ClickRecorder)
        self.c.start()
        self.c.listen()
        self.c.stop()

    def test_no_loupe_unless_added(self):
        self.assertIsNone(self.c.image(0)["loupe"])            # keine heimliche Premium-Lupe

    def test_add_move_remove_loupe(self):
        self.c.adjust(0, {"loupe": "new"}, False)
        geo = self.c.image(0)["loupe"]
        self.assertEqual((geo["px"], geo["py"]), (80, 80))     # Klickpunkt, um den Ausschnitt verschoben
        want = dict(geo, x=500, y=300, px=200, py=150, r=90, zoom=3)
        self.assertEqual(self.c.adjust(0, {"loupe": want}, True)["loupe"], want)
        self.assertNotIn("pos", self.c.guide.steps[0]["loupe"])           # Vorschau ändert nichts
        self.c.adjust(0, {"loupe": want}, False)
        self.assertEqual(self.c.image(0)["loupe"], want)
        step, brand = self.c.guide.steps[0], self.c._brand()
        self.assertEqual(sw.step_loupe(step, "modern", brand, (700, 460), (20, 20))[2:4], (500, 300))   # Export
        self.c.adjust(0, {"loupe": None}, False)
        self.assertIsNone(self.c.image(0)["loupe"])
        self.c.undo()
        self.assertEqual(self.c.image(0)["loupe"], want)

    def test_rectangle_loupe_and_beam(self):
        self.c.adjust(0, {"loupe": "new"}, False)
        geo = self.c.image(0)["loupe"]
        self.assertEqual((geo["shape"], geo["beam"]), ("circle", sw.LOUPE_BEAM))
        want = dict(geo, shape="rect", aspect=3.0, r=40.0, beam=0.0, x=400, y=300, px=300, py=150)
        self.c.adjust(0, {"loupe": want}, False)
        self.assertEqual(self.c.image(0)["loupe"], want)
        shown = self.c.view()["steps"][0]["loupe"]
        self.assertEqual((shown["shape"], shown["beam"]), ("rect", 0.0))

    def test_beam_fills_the_whole_source(self):
        white = Image.new("RGB", (800, 500), "white")
        for shape in ("circle", "rect"):
            geo = sw.loupe_geometry(800, 500, (150, 150), pos=(550, 300), shape=shape, aspect=2, beam=0.5)
            img = sw.draw_loupe(white, white, geo, sw.ACCENT_RGB)
            half_w = geo[4] * geo[6] / geo[5]
            for dx in (-0.8, 0.8):                      # auch die der Linse abgewandte Seite ist getönt
                self.assertNotEqual(img.getpixel((int(150 + dx * half_w), 150)), (255, 255, 255), shape)
            plain = sw.draw_loupe(white, white, geo[:8] + (0.0,), sw.ACCENT_RGB)
            self.assertEqual(plain.getpixel((150, 150)), (255, 255, 255), shape)

    def test_move_marker_moves_point_and_frame(self):
        self.assertEqual(self.c.image(0)["marker"], [80, 80])
        self.c.adjust(0, {"marker": [180, 130]}, False)
        self.assertEqual(self.c.guide.steps[0]["click"], {"pt": [200, 150], "rect": [160, 135, 260, 165]})
        self.c.undo()
        self.assertEqual(self.c.guide.steps[0]["click"]["pt"], [100, 100])

    def test_marker_style_per_step_and_for_all(self):
        self.c.set_mark(0, "click_style", "none")
        self.assertIsNone(self.c.image(0)["marker"])
        v = self.c.set_mark(None, "click_style", "frame")
        self.assertEqual((v["markStyle"], v["steps"][0]["ownStyle"]), ("frame", None))
        self.assertEqual(set(self.c.samples()), {"ring", "spotlight", "cursor", "number", "frame", "none"})

    def test_mark_color_and_plain(self):
        def pixels():
            return sw.compose(self.c.guide.steps[0], "modern", self.c._brand(), 1)[0].tobytes()

        fancy = pixels()
        v = self.c.set_mark(None, "mark_plain", True)
        self.assertTrue(v["steps"][0]["plain"])
        plain = pixels()
        self.assertNotEqual(plain, fancy)
        v = self.c.set_mark(0, "mark_color", "#12a150")
        self.assertEqual(v["steps"][0]["color"], "#12a150")
        self.assertNotEqual(pixels(), plain)
        self.assertEqual(self.c.set_mark(0, "mark_color", "rot")["steps"][0]["color"], "#12a150")   # Unsinn ignoriert
        reset = self.c.set_mark(0, "mark_color", "")
        self.assertNotEqual(reset["steps"][0]["key"], v["steps"][0]["key"])

    def test_every_style_draws_on_any_click(self):
        img = Image.new("RGB", (300, 200), "white")
        for style in sw.CLICK_STYLES:
            for click in ({"pt": [2, 2]}, {"rect": [10, 10, 80, 40]}, {"pt": [150, 100], "end": [290, 190]}):
                sw.draw_click(img.copy(), click, style, sw.ACCENT_RGB, 3)
                sw.draw_click(img.copy(), click, style, (255, 255, 255), 3, True)
        for pt in ((0, 0), (299, 199)):
            sw.add_loupe(img, pt)


def secret_image():
    """Weißes Bild mit rot-blauem Muster als „Geheimnis“: Reines Rot darf nie im Export landen."""
    img = Image.new("RGB", (800, 500), "white")
    for x in range(200, 400, 8):
        for y in range(200, 280, 8):
            img.paste((255, 0, 0) if (x + y) // 8 % 2 else (0, 0, 255), (x, y, x + 8, y + 8))
    return img


@mock.patch.object(sw, "save_settings", lambda s: None)
class DocumentDetails(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = tmp.name
        self.c = web.Controller(dict(SETTINGS), FakeRecorder, library=os.path.join(tmp.name, "guides"))
        self.c.folder = tmp.name
        self.c.start()
        self.c.listen()
        self.c.stop()

    def test_everything_is_saved_and_exported(self):
        self.c.set_title("  Mein Titel  ")
        self.c.set_doc("intro", "Vorweg gesagt")
        self.c.set_doc("outro", "Zum Schluss")
        self.c.set_doc("author", " Erika ")
        self.c.set_doc("rev", "7")
        self.c.set_doc("rev", "  ")                            # geleert = weg
        self.c.set_doc("unsinn", "x")
        v = self.c.add_section(0)
        self.assertTrue(v["steps"][0]["section"])
        self.c.set_text(0, "Erster Teil", True)
        again = web.Controller(dict(SETTINGS), library=self.c.library_dir).open_guide(self.c.gid)
        self.assertEqual((again["title"], again["doc"]),
                         ("Mein Titel", {"intro": "Vorweg gesagt", "outro": "Zum Schluss", "qm": {"author": "Erika"}}))
        for style in ("simple", "modern", "premium"):
            self.assertEqual(self.c.export(["md", "html"], ["de"], style, self.c.title)["failed"], [])
            for path in self.c.exported:
                with open(path, encoding="utf-8") as f:
                    data = f.read()
                for word in ("Mein Titel", "Vorweg gesagt", "Zum Schluss", "Erika", "Erster Teil"):
                    self.assertIn(word, data, (style, path))

    def test_section_can_be_undone_and_title_is_suggested(self):
        self.c.set_title("")
        self.c.add_section(1)
        self.assertEqual(len(self.c.undo()["steps"]), 1)
        self.assertEqual(len(self.c.add_section(9)["steps"]), 1)
        self.c.guide.steps[0]["win"] = {"kind": "window", "title": "Helpdesk"}
        self.assertIn("Helpdesk", self.c.view()["suggestion"])
        self.assertEqual(self.c.set_title("Eigener")["suggestion"], "")


class ScriptRecorder(FakeRecorder):
    """Merkt sich die Befehle; die Schritte legt der Test selbst an."""
    def __init__(self, settings, ui_queue, steps):
        self.steps, self.paused, self.calls = steps, False, []

    def start(self):
        pass

    def request_shot(self):
        self.calls.append("shot")

    def request_note_shot(self):
        self.calls.append("note_shot")

    def add_note(self, text):
        self.calls.append(("note", text))


def key(k):
    img = sw.encode_jpeg(Image.new("RGB", (400, 200), "white"))
    return dict(kind="key", keys=["ctrl", k], t=0.0, _t=0.0, img=img)


class RecordingExtras(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = tmp.name
        self.c = web.Controller(dict(SETTINGS, merge_menus=False, auto_title=False), ScriptRecorder, library=self.dir)
        self.record(None, False, "a", "b", "c")

    def record(self, at, replace, *keys):
        self.assertTrue(self.c.start(at, replace))
        self.c.recorder.steps.extend(key(k) for k in keys)
        self.c.stop()

    def keys(self, steps=None):
        return [s["keys"][1] for s in (self.c.guide.steps if steps is None else steps)]

    def saved(self):
        return self.keys(sw.load_project(os.path.join(self.dir, self.c.gid))["steps"])

    def test_hotkeys_pause_note_and_shot(self):
        self.c.start()
        rec = self.c.recorder
        self.c.handle(("hotkey", "pause"))
        self.assertEqual((rec.paused, self.c.paused), (True, True))
        self.c.handle(("hotkey", "pause"))
        self.assertFalse(rec.paused)
        self.c.handle(("hotkey", "note"))                      # Bild macht der Rekorder beim Kürzel selbst
        self.assertEqual((rec.paused, self.c.noting, rec.calls), (True, True, []))
        self.c.handle(("hotkey", "pause"))                     # während der Notiz ohne Wirkung
        self.assertTrue(self.c.end_note("  Achtung  "))
        self.assertEqual((rec.paused, rec.calls), (False, [("note", "Achtung")]))
        self.c.pause()
        self.assertTrue(self.c.begin_note())                   # Knopf: Bild erst anfordern
        self.c.end_note("")
        self.assertEqual((rec.paused, rec.calls[-1]), (True, "note_shot"))   # bleibt pausiert
        self.c.shot()
        self.assertEqual(rec.calls[-1], "shot")

    def test_continue_after_a_step(self):
        gid = self.c.gid
        self.record(2, False, "x", "y")
        self.assertEqual((self.keys(), self.c.gid, self.c.view()["focus"]), (list("abxyc"), gid, 2))
        self.assertEqual(self.saved(), list("abxyc"))
        self.c.undo()
        self.assertEqual(self.keys(), list("abc"))

    def test_record_a_step_again(self):
        self.record(1, True, "x", "y")
        self.assertEqual(self.keys(), list("axyc"))
        self.record(0, True)                                   # nichts aufgenommen: alter Schritt bleibt
        self.assertEqual(self.keys(), list("axyc"))
        self.assertFalse(self.c.start(4, True))                # gibt es nicht
        self.c.undo()
        self.assertEqual(self.keys(), list("abc"))

    def test_crash_while_inserting_keeps_everything(self):
        self.c.start(1, True)
        self.c.recorder.steps.append(key("x"))
        self.c.handle(("count", 1))
        self.assertEqual(self.c.count, 1)
        self.assertEqual(self.saved(), list("axbc"))           # alter Schritt noch da, neuer schon gesichert

    def test_trash_can_be_restored_and_undone(self):
        self.c.guide.trash = [dict(key("t"), _orig=1), dict(key("u"), _orig=9)]
        self.assertEqual(len(self.c.view()["trash"]), 2)
        v = self.c.restore(0)
        self.assertEqual((self.keys(), len(v["trash"])), (list("atbc"), 1))
        v = self.c.undo()
        self.assertEqual((self.keys(), len(v["trash"])), (list("abc"), 2))
        self.assertEqual(self.c.restore(None)["trash"], [])
        self.assertEqual(self.saved(), list("atbcu"))
        self.assertEqual(len(self.c.restore(5)["steps"]), 5)


class ClickInLens(unittest.TestCase):
    def setUp(self):
        self.c = web.Controller(dict(SETTINGS, auto_clean=False), ClickRecorder)
        self.c.start()
        self.c.listen()
        self.c.stop()
        self.c.adjust(0, {"loupe": "new"}, False)

    def lens(self):
        """Bild und die Stelle in der Linse, an der der geklickte Punkt erscheint."""
        img, off, geo = sw.compose(self.c.guide.steps[0], "modern", self.c._brand(), 1)
        px, py, x, y, r, zoom = geo[:6]
        pt = self.c.guide.steps[0]["click"]["pt"]
        return img, (round(x + (pt[0] - off[0] - px) * zoom), round(y + (pt[1] - off[1] - py) * zoom))

    def white(self, img, at):
        return min(img.getpixel(at)) > 245

    def test_off_by_default_and_exactly_on_the_click_when_on(self):
        img, at = self.lens()
        self.assertTrue(self.white(img, at))                   # weißes Testbild, keine Marke
        self.assertTrue(self.c.adjust(0, {"loupe_click": True}, False)["steps"][0]["loupe"]["click"])
        img, at = self.lens()
        self.assertFalse(self.white(img, at))
        # Lupe verschieben: Wahl bleibt, die Marke sitzt weiter auf dem Klick
        frame = self.c.image(0)
        v = self.c.adjust(0, {"loupe": dict(frame["loupe"], px=frame["loupe"]["px"] + 15, x=500)}, False)
        self.assertTrue(v["steps"][0]["loupe"]["click"])
        self.assertFalse(self.white(*self.lens()))
        self.assertFalse(self.c.adjust(0, {"loupe_click": False}, False)["steps"][0]["loupe"]["click"])
        self.assertTrue(self.white(*self.lens()))

    def test_export_picture_changes_and_redaction_stays(self):
        brand = self.c._brand()
        before = sw.doc_image(self.c.guide.steps[0], "modern", brand, False, 1)[0]
        self.c.adjust(0, {"redact": {"index": None, "mode": "black", "box": [60, 60, 140, 140]}}, False)
        self.c.adjust(0, {"loupe_click": True}, False)
        self.assertNotEqual(sw.doc_image(self.c.guide.steps[0], "modern", brand, False, 1)[0], before)
        img, at = self.lens()
        self.assertLess(max(img.getpixel((at[0] + 25, at[1] + 25))), 30)     # in der Linse weiter schwarz


class SecretRecorder(FakeRecorder):
    def start(self):
        self.steps.append(dict(kind="click", x=600, y=100, el=None, win={"kind": "window"}, t=0.0, _t=0.0,
                               img=sw.encode_jpeg(secret_image(), 95), pt=[600, 100], click={"pt": [600, 100]}))


def embedded_images(data):
    """Alle Bilder, die in einer exportierten Datei stecken (auch in Zip, Base64 und PDF)."""
    if data[:2] == b"PK":
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for name in z.namelist():
                yield from embedded_images(z.read(name))
        return
    for m in re.finditer(rb"base64,([A-Za-z0-9+/=]+)", data):
        yield from embedded_images(base64.b64decode(m.group(1)))
    for m in re.finditer(rb"\xff\xd8\xff|\x89PNG\r\n|GIF8[79]a", data):
        try:
            im = Image.open(io.BytesIO(data[m.start():]))
            for frame in range(getattr(im, "n_frames", 1)):
                im.seek(frame)
                yield im.convert("RGB")
        except OSError:
            pass


def has_red(img):
    return any(r > 200 and g < 70 and b < 70 for _, (r, g, b) in img.getcolors(img.width * img.height))


@mock.patch.object(sw, "save_settings", lambda s: None)
class Redaction(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.c = web.Controller(dict(SETTINGS, auto_clean=False, auto_title=False, click_style="none"),
                                SecretRecorder)
        self.c.folder = self.tmp.name
        self.c.start()
        self.c.listen()
        self.c.stop()

    def area(self, **change):
        return self.c.adjust(0, {"redact": change}, False)

    def test_add_change_remove_undo(self):
        self.area(index=None, mode="black", box=[400, 280, 200, 200])     # rückwärts aufgezogen
        self.assertEqual(self.c.image(0)["redact"], [{"index": 0, "box": [200, 200, 400, 280], "mode": "black",
                                                     "auto": None}])
        self.area(index=0, mode="black", box=[100, 100, 200, 150])
        self.assertEqual(self.c.guide.steps[0]["redact"][0]["box"], [100, 100, 200, 150])
        self.area(index=0, box=None)
        self.assertEqual(self.c.image(0)["redact"], [])
        self.c.undo()
        self.assertEqual(len(self.c.image(0)["redact"]), 1)
        self.area(index=None, mode="pixel", box=[5, 5, 6, 6])             # versehentlicher Klick
        self.area(index=9, box=None)
        self.assertEqual(len(self.c.guide.steps[0]["redact"]), 1)

    def test_automatic_hit_is_removable(self):
        self.c.guide.add_sensitive([(self.c.guide.steps[0], [[200, 200, 400, 280]])])
        self.assertEqual(self.c.image(0)["redact"][0]["auto"], "sensitive")
        self.area(index=0, box=None)
        self.assertEqual(self.c.image(0)["redact"], [])

    def export_all(self):
        """{Format+Stil: enthält irgendein eingebettetes Bild reines Rot?}"""
        found = {}
        for style in ("simple", "modern", "premium"):
            for fmt in sw.FORMATS:
                folder = tempfile.mkdtemp(dir=self.tmp.name)
                self.c.folder = folder
                onenote = FakeOneNote()
                with mock.patch.object(sw, "onenote_run", onenote):
                    self.assertEqual(self.c.export([fmt], ["de"], style, "T")["failed"], [])
                images = [i for xml in onenote.pages.values() for i in embedded_images(onenote_data(xml))]
                for root, _, names in os.walk(folder):
                    for name in names:
                        with open(os.path.join(root, name), "rb") as f:
                            data = f.read()
                        self.assertNotIn(self.c.guide.steps[0]["img"], data, name)    # Original nicht beigelegt
                        images += list(embedded_images(data))
                self.assertTrue(images, (fmt, style))
                found[fmt, style] = any(has_red(i) for i in images)
        return found

    def test_secret_is_baked_into_every_export(self):
        self.c.adjust(0, {"loupe": "new"}, False)
        lupe = self.c.image(0)["loupe"]
        self.c.adjust(0, {"loupe": dict(lupe, px=300, py=240)}, False)     # Lupe genau über dem Geheimnis
        self.assertTrue(all(self.export_all().values()))                   # Gegenprobe: Suche findet es
        for mode in ("black", "pixel"):
            self.area(index=None, mode=mode, box=[196, 196, 404, 284])
            self.assertEqual([k for k, red in self.export_all().items() if red], [], mode)
            self.area(index=0, box=None)


@mock.patch.object(sw, "save_settings", lambda s: None)
class CropAndShapes(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.c = web.Controller(dict(SETTINGS, auto_clean=False, auto_title=False), ClickRecorder)
        self.c.folder = self.tmp.name
        self.c.start()
        self.c.listen()
        self.c.stop()

    def change(self, **change):
        self.c.adjust(0, change, False)
        return self.c.image(0)

    def shape(self, index=None, **shape):
        return self.change(shape={"index": index, "shape": shape or None})["shapes"]

    def test_crop_and_whole_image(self):
        before = self.c.image(0)                            # Aufnahme ist schon gezoomt: 700 x 460
        self.assertEqual((before["w"], before["h"]), (700, 460))
        cut = self.change(crop=[400, 300, 100, 50])
        self.assertEqual((cut["w"], cut["h"]), (300, 250))
        self.assertEqual(self.c.guide.steps[0]["zoom"], [120, 70, 420, 320])
        self.assertEqual(self.change(crop=[0, 0, 10, 10])["w"], 300)       # zu klein: unverändert
        self.assertEqual(self.change(crop=None)["w"], 800)
        self.assertNotIn("zoom", self.c.guide.steps[0])
        self.assertFalse(self.c.view()["steps"][0]["zoomed"])
        self.c.undo()
        self.assertEqual(self.c.image(0)["w"], 300)

    def test_shapes_add_move_edit_remove(self):
        self.assertEqual(self.shape(t="arrow", p1=[10, 10], p2=[200, 100])[0]["p2"], [200, 100])
        self.assertEqual(self.shape(t="text", pt=[300, 200], text="Hier")[1]["text"], "Hier")
        marks = self.shape(t="num", pt=[400, 300], label={})
        self.assertEqual((len(marks), marks[2]["n"]), (3, 1))
        self.assertEqual(self.c.guide.steps[0]["shapes"][0]["p1"], [30, 30])      # Bild- statt Anzeigekoordinaten
        moved = self.shape(2, pt=[50, 60], label={"de": "Knopf", "en": "Button", "ro": " "})
        self.assertEqual((moved[2]["pt"], moved[2]["label"]), ([50, 60], {"de": "Knopf", "en": "Button"}))
        step = self.c.guide.steps[0]
        self.assertEqual(sw.legend_items(step, "en"), [(1, "Button")])
        self.assertEqual(self.shape(1, pt=[300, 200], text="  ")[1]["text"], "Text")
        self.assertEqual([m["t"] for m in self.shape(0)], ["text", "num"])
        self.assertEqual(len(self.shape(9)), 2)
        self.assertEqual(len(self.shape(t="arrow", p1=[5, 5], p2=[6, 6])), 2)    # versehentlicher Klick

    def test_legend_is_in_every_export_in_its_language(self):
        self.shape(t="num", pt=[400, 300], label={"de": "Zauberwort", "en": "Magicword"})
        for style in ("simple", "modern", "premium"):
            for fmt in ("html", "md", "docx", "pptx", "pdf", "gif", "onenote"):
                for lang, word in (("de", b"Zauberwort"), ("en", b"Magicword")):
                    folder = tempfile.mkdtemp(dir=self.tmp.name)
                    self.c.folder = folder
                    onenote = FakeOneNote()
                    with mock.patch.object(sw, "legend_items", wraps=sw.legend_items) as asked, \
                            mock.patch.object(sw, "onenote_run", onenote):
                        sw._DOC_IMG_CACHE.clear()
                        self.assertEqual(self.c.export([fmt], [lang], style, "T")["failed"], [])
                    self.assertTrue(asked.called, (fmt, style))
                    if fmt == "onenote":
                        self.assertIn(word.decode(), "".join(onenote.pages.values()), (style, lang))
                    elif fmt in ("html", "md", "docx", "pptx"):
                        data = b""
                        with open(self.c.exported[0], "rb") as f:
                            data = f.read()
                        if data[:2] == b"PK":
                            with zipfile.ZipFile(io.BytesIO(data)) as z:
                                data = b"".join(z.read(n) for n in z.namelist() if n.endswith(".xml"))
                        self.assertIn(word, data, (fmt, style, lang))


class Library(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = tmp.name
        self.dir = os.path.join(self.tmp, "guides")

    def controller(self, recorder=FakeRecorder, **settings):
        return web.Controller(dict(SETTINGS, **settings), recorder, library=self.dir)

    def record(self, c):
        c.start()
        c.listen()
        c.stop()
        return c.gid

    def test_every_recording_and_edit_is_kept(self):
        c = self.controller()
        self.assertEqual(c.library(), [])
        first = self.record(c)
        c.set_text(0, "Eigener Text", True)
        second = self.record(c)
        self.assertNotEqual(first, second)
        again = self.controller()                              # Programm neu gestartet
        self.assertEqual([g["id"] for g in again.library()], [second, first])
        self.assertTrue(again.library()[0]["thumb"].startswith("data:image/"))
        v = again.open_guide(first)
        self.assertEqual((v["id"], v["steps"][0]["text"]), (first, "Eigener Text"))
        v = again.delete(0)                                    # leere Anleitung bleibt in der Liste
        self.assertEqual([g["count"] for g in again.library() if g["id"] == first], [0])
        self.assertEqual(len(again.undo()["steps"]), 1)
        self.assertEqual(len(self.controller().open_guide(first)["steps"]), 1)

    def test_delete_only_the_chosen_one(self):
        c = self.controller()
        first, second = self.record(c), self.record(c)
        self.assertEqual(len(c.delete_guide("..")), 2)         # nur Namen aus der Bibliothek
        self.assertEqual([g["id"] for g in c.delete_guide(second)], [first])
        self.assertEqual((c.view()["id"], c.view()["steps"]), (None, []))   # war geöffnet

    def test_crash_while_recording_loses_nothing(self):
        c = self.controller(auto_sensitive=True)
        c.start()
        c.listen()
        c.handle(("count", 1))                                 # danach Absturz: kein stop()
        again = self.controller()
        (found,) = again.library()
        self.assertEqual(found["count"], 1)
        self.assertTrue(again.guide.steps == [] and again.open_guide(found["id"])["steps"])
        self.assertTrue(again.guide.steps[0]["unscanned"])     # Suche nach sensiblen Daten steht noch aus

    def test_missed_search_for_sensitive_data_runs_on_open(self):
        c = self.controller(ClickRecorder, auto_sensitive=True)
        c.start()
        c.listen()
        c.handle(("count", 1))
        gid = c.gid
        box = [10, 10, 90, 30]
        with mock.patch.object(sw, "ocr_lines", lambda img: []), \
                mock.patch.object(sw, "find_sensitive", lambda lines: [box]):
            again = self.controller(auto_sensitive=True)
            again.open_guide(gid)
            again._join_scan()
        saved = sw.load_project(os.path.join(self.dir, gid))["steps"][0]
        self.assertEqual([r["box"] for r in saved["redact"]], [box])
        self.assertNotIn("unscanned", saved)

    def test_old_project_file_is_copied_once(self):
        img = sw.encode_jpeg(Image.new("RGB", (400, 200), "white"))
        path = os.path.join(self.tmp, "alt.stepwise")
        sw.save_project(path, [dict(kind="key", keys=["ctrl", "s"], t=0.0, _t=0.0, img=img)], "Alt")
        with open(path, "rb") as f:
            original = f.read()
        c = self.controller()
        v = c.import_file(path)
        self.assertEqual((v["title"], len(v["steps"])), ("Alt", 1))
        c.set_text(0, "Neu", True)
        self.assertEqual(c.import_file(path)["steps"][0]["text"], "Neu")    # keine zweite Kopie
        self.assertEqual(len(c.library()), 1)
        with open(path, "rb") as f:
            self.assertEqual(f.read(), original)
        with mock.patch.object(sw, "log", lambda m: None):
            self.assertIn("kaputt.stepwise", c.import_file(os.path.join(self.tmp, "kaputt.stepwise"))["error"])

    def test_failed_save_is_shown(self):
        c = self.controller()
        self.record(c)
        with mock.patch.object(sw, "write_folder", mock.Mock(side_effect=OSError("voll"))), \
                mock.patch.object(sw, "log", lambda m: None):
            self.assertIn("voll", c.set_text(0, "x", True)["saveError"])
        self.assertIsNone(c.set_text(0, "y", True)["saveError"])


@mock.patch.object(sw, "save_settings", lambda s: None)       # echte Einstellungen nicht anfassen
class Export(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.c = web.Controller(dict(SETTINGS), FakeRecorder)
        self.c.folder = self.tmp.name
        self.c.start()
        self.c.listen()
        self.c.stop()

    def test_all_formats_styles_and_languages(self):
        onenote = FakeOneNote()
        for style in ("simple", "modern", "premium"):
            with mock.patch.object(sw, "onenote_run", onenote):
                r = self.c.export(list(sw.FORMATS), list(sw.LANGS), style, "Test: A/B")
            self.assertEqual(r["failed"], [], style)
            self.assertEqual(len(r["files"]), len(sw.FORMATS) * len(sw.LANGS))
            files = [p for p in self.c.exported if not p.startswith("onenote:")]
            self.assertEqual(len(files), (len(sw.FORMATS) - 1) * len(sw.LANGS))
            self.assertTrue(all(os.path.getsize(p) > 0 for p in files))
        self.assertEqual(len([n for n in os.listdir(self.tmp.name) if n.endswith(".pdf")]), 9)  # nichts überschrieben
        self.assertEqual(len(onenote.pages), 9)                 # eine Seite je Stil und Sprache
        self.assertFalse([n for n in os.listdir(self.tmp.name) if "onenote" in n])

    def test_onenote_page(self):
        onenote = FakeOneNote()
        self.c.guide.doc["intro"] = "Erst <das> & dann ]]> das"
        self.c.guide.doc["qm"] = {"docno": "QM-7"}
        self.c.guide.add_section(0, "Speichern")
        with mock.patch.object(sw, "onenote_run", onenote), \
                mock.patch.object(sw, "open_path") as opened:
            r = self.c.export(["onenote", "md"], ["de"], "modern", "Ablage & Co")
            self.assertEqual(r["failed"], [])
            self.assertEqual(r["files"][1], "OneNote-Seite: Ablage & Co")
            self.c.open_file(1)
            opened.assert_called_with("onenote:///C:/Notizbuch/Schnelle%20Notizen.one#{seite-1}")
            self.c.open_folder()
            opened.assert_called_with(self.tmp.name)
            self.assertTrue(r["hasFolder"])
            self.assertFalse(self.c.export(["onenote"], ["de"], "modern", "X")["hasFolder"])
        xml = onenote.pages["{seite-1}"]
        self.assertIn("<![CDATA[Ablage &amp; Co]]>", xml)
        self.assertIn("Erst &lt;das&gt; &amp; dann ]]&gt; das", xml)        # CDATA bleibt heil
        for text in ("Speichern", "QM-7", "1. Drücken Sie", "[Strg]", "Erstellt mit"):
            self.assertIn(text, xml)
        self.assertEqual(len(list(embedded_images(onenote_data(xml)))), 1)  # Bild steckt in der Seite

    def test_onenote_via_powershell(self):
        """Das Seiten-XML geht als Datei an PowerShell; das Ergebnis kommt als JSON-Datei zurück."""
        seen, result = {}, {}

        def run(args, **kw):
            env = kw["env"]
            with open(env["STEPWISE_ONENOTE_XML"], encoding="utf-8") as f:
                seen["xml"] = f.read()
            seen["args"] = args
            seen["script"] = base64.b64decode(args[args.index("-EncodedCommand") + 1]).decode("utf-16-le")
            if result:
                with open(env["STEPWISE_ONENOTE_OUT"], "w", encoding="utf-8-sig") as f:
                    json.dump(result, f)
            return mock.Mock(returncode=0 if result else 1, stdout="",
                             stderr='#< CLIXML\r\n<Objs><S S="Error">Etwas &amp; ging schief_x000D__x000A_</S>'
                                    '<S S="Error">Zeile 2_x000D__x000A_</S></Objs>')

        with mock.patch.object(sw, "IS_WIN", True), mock.patch.object(sw.subprocess, "run", run), \
                mock.patch.object(sw, "log", lambda m: None):
            result.update(page="{seite}", link="onenote:///Notizen.one#Größe", step="done", error="")
            self.assertEqual(sw.onenote_run("<one:Page ID='STEPWISE-NEUE-SEITE'>Ä</one:Page>"),
                             ("{seite}", "onenote:///Notizen.one#Größe"))
            self.assertIn("-NoProfile", seen["args"])
            self.assertEqual(seen["xml"], "<one:Page ID='STEPWISE-NEUE-SEITE'>Ä</one:Page>")
            self.assertIn("Replace('%s', $page)" % sw.ONENOTE_PAGE_TOKEN, seen["script"])
            result.update(step="UpdatePageContent", error="Ausnahme von HRESULT: 0x80042001", hresult=0x80042001 - 2 ** 32)
            with self.assertRaisesRegex(RuntimeError, r"^UpdatePageContent: XML ungültig – .*\(0x80042001\)$"):
                sw.onenote_run("<x/>")
            result.update(missing=True)
            with self.assertRaises(sw.OneNoteUnavailable):
                sw.onenote_run("<x/>")
            result.clear()                                       # PowerShell selbst gescheitert
            with self.assertRaisesRegex(RuntimeError, "^Etwas & ging schief$"):
                sw.onenote_run("<x/>")

    def test_onenote_missing(self):
        def missing(xml):
            raise sw.OneNoteUnavailable("Klasse nicht registriert")
        with mock.patch.object(sw, "onenote_run", missing):
            r = self.c.export(["onenote"], ["de"], "modern", "")
        self.assertEqual(r["files"], [])
        self.assertEqual(r["failed"], ["OneNote: " + sw.ONENOTE_MISSING])
        self.c.s["ui_lang"] = "en"
        with mock.patch.object(sw, "onenote_run", missing):
            self.assertIn("desktop app", self.c.export(["onenote"], ["de"], "modern", "")["failed"][0])

    def test_selection_is_remembered(self):
        self.c.export(["md"], ["en"], "simple", "T")
        o = self.c.export_options()
        self.assertEqual([k for k, _, on in o["formats"] if on], ["md"])
        self.assertEqual([k for k, _, on in o["styles"] if on], ["simple"])

    def test_errors_are_reported_and_steps_stay(self):
        self.assertIn("error", self.c.export([], ["de"], "modern", ""))
        with mock.patch.dict(sw.EXPORTERS, {"md": mock.Mock(side_effect=OSError("voll"))}), \
                mock.patch.object(sw, "log", lambda m: None):
            r = self.c.export(["md"], ["de"], "modern", "")
        self.assertEqual((r["files"], r["failed"]), ([], ["Markdown: voll"]))
        self.c.folder = os.path.abspath(__file__)                  # eine Datei, kein Ordner
        self.assertIn("Speicherort", self.c.export(["md"], ["de"], "modern", "")["error"])
        self.assertEqual(len(self.c.guide.steps), 1)


class Settings(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        patcher = mock.patch.dict(os.environ, {"APPDATA": self.dir})
        patcher.start()
        self.addCleanup(patcher.stop)
        self.c = web.Controller(sw.load_settings(), library=os.path.join(self.dir, "guides"))

    def test_every_setting_is_shown_and_saved(self):
        view = self.c.settings_view()
        shown = set(view["values"]) | {k for k, _ in view["hotkeys"]} | {"logo"}
        internal = {"last_dir", "doc_style", "formats", "export_langs", "schema"}  # Wahl der Exportseite
        self.assertEqual(set(sw.default_settings()) - shown - internal, set())
        self.c.set_setting("sounds", False)
        self.c.set_setting("loupe_zoom", 99)
        self.c.set_setting("capture_mode", "screen")
        loaded = sw.load_settings()
        self.assertEqual((loaded["sounds"], loaded["loupe_zoom"], loaded["capture_mode"]), (False, 5.0, "screen"))

    def test_wrong_values_are_ignored(self):
        before = dict(self.c.s)
        for key, value in (("sounds", "nein"), ("capture_mode", "x"), ("brand_color", "rot"),
                           ("export_dir", "C:/x"), ("unbekannt", 1)):
            self.c.set_setting(key, value)
        self.assertEqual(self.c.s, before)

    def test_company_values_win_at_every_start(self):
        path = os.path.join(self.dir, "firma.json")
        sw.write_central(path, dict(sw.default_settings(), brand_color="#112233"))
        self.c.set_path("central_file", path)
        self.assertIn("brand_color", self.c.settings_view()["locked"])
        self.c.set_setting("brand_color", "#ff0000")
        self.assertEqual(self.c.s["brand_color"], "#112233")
        self.assertEqual(sw.load_settings()["brand_color"], "#112233")

    def test_existing_settings_are_taken_over(self):
        sw.save_settings(dict(sw.default_settings(), ui_lang="en", hotkey_stop="ctrl+f2"))
        view = web.Controller(sw.load_settings(), library=self.dir).settings_view()
        self.assertEqual(view["values"]["ui_lang"], "en")
        self.assertIn("F2", dict(view["hotkeys"])["hotkey_stop"])

    def test_hotkeys(self):
        old = self.c.s["hotkey_stop"]
        self.assertTrue(self.c.set_hotkey("hotkey_stop", ord("A"), [])["error"])        # ohne Strg/Alt
        pause = self.c.s["hotkey_pause"].split("+")
        self.c.set_setting("sounds", True)
        self.assertEqual(self.c.s["hotkey_stop"], old)
        self.c.set_hotkey("hotkey_stop", ord("K"), ["ctrl", "alt"])
        self.assertEqual(set(self.c.s["hotkey_stop"].split("+")), {"ctrl", "alt", "k"})
        self.assertTrue(self.c.set_hotkey("hotkey_pause", ord("K"), ["alt", "ctrl"])["error"])  # doppelt
        self.assertEqual(self.c.s["hotkey_pause"].split("+"), pause)

    def test_logo_is_copied(self):
        source = os.path.join(self.dir, "logo.png")
        Image.new("RGB", (1800, 400), "red").save(source)
        view = self.c.set_path("logo", source)
        self.assertTrue(view["logo"].startswith("data:image"))
        self.assertNotEqual(self.c.s["logo"], source)
        self.assertEqual(self.c.set_setting("logo", "")["logo"], None)

    def test_surface_language(self):
        self.c.set_setting("ui_lang", "ro")
        self.assertEqual(self.c.ui()["texts"]["Einstellungen"], "Setări")
        self.c.add_section(0)
        self.assertEqual(self.c.guide.steps[0]["title"], "Secțiune nouă")

    def test_every_surface_text_is_translated(self):
        pattern = r"\btr\(\s*(?:[^()']*\?)?\s*'((?:[^'\\\n]|\\.)*)'(?:\s*:\s*'((?:[^'\\\n]|\\.)*)')?"
        used = set()
        for name in ("index.html", "overlay.html", "note.html"):
            with open(os.path.join(web.WEB, name), encoding="utf-8") as f:
                page = f.read()
            for match in re.findall(pattern, page):
                used |= {t for t in match if t}
            for const in re.findall(r"^const (?:HINTS|SHAPES|COLORS|MARKS)=(.*)$", page, re.M):
                used |= {t for t in re.findall(r"'([A-ZÄÖÜ][^']*)'", const)}
        with open(os.path.join(os.path.dirname(web.WEB), "stepwise_web.py"), encoding="utf-8") as f:
            used |= set(re.findall(r'\.t\("([^"]+)"', f.read()))
        self.assertGreater(len(used), 150)
        self.assertEqual(sorted(used - set(web.I18N)), [])


class Preview(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.c = web.Controller(dict(SETTINGS), library=os.path.join(self.dir, "guides"))
        self.c.folder = os.path.join(self.dir, "out")
        self.c.guide.add_section(0, "Anfang")

    def page(self, lang="de", style="modern"):
        return base64.b64decode(self.c.preview("html", lang, style, "Titel")["data"])

    def test_preview_is_the_exported_file(self):
        for style in ("simple", "modern", "premium"):
            shown = self.page(style=style)
            self.c.export(["html"], ["de"], style, "Titel")
            with open(self.c.exported[0], "rb") as f:
                self.assertEqual(shown, f.read(), style)

    def test_style_and_language_change_the_preview(self):
        self.assertNotEqual(self.page(style="simple"), self.page(style="premium"))
        self.assertNotEqual(self.page("de"), self.page("en"))
        self.assertTrue(base64.b64decode(self.c.preview("pdf", "ro", "modern", "")["data"]).startswith(b"%PDF"))

    def test_preview_changes_nothing(self):
        before = (self.c.title, dict(self.c.s))
        self.page()
        self.assertEqual((self.c.title, self.c.s), before)
        self.assertFalse(os.path.exists(self.c.folder))
        self.assertTrue(self.c.preview("exe", "de", "modern", "")["error"])


class SaveFile(unittest.TestCase):
    def test_saved_file_opens_again_without_trash(self):
        folder = tempfile.mkdtemp()
        c = web.Controller(dict(SETTINGS), library=os.path.join(folder, "guides"))
        self.assertTrue(c.save_file(os.path.join(folder, "leer.stepwise"), "")["error"])
        c.guide.add_section(0, "Anfang")
        c.guide.trash = [dict(c.guide.steps[0])]
        result = c.save_file(os.path.join(folder, "Mein Ablauf"), " Titel ")
        self.assertEqual(result, {"saved": "Mein Ablauf.stepwise"})
        project = sw.load_project(os.path.join(folder, "Mein Ablauf.stepwise"))
        self.assertEqual((project["title"], len(project["steps"]), project["trash"]), ("Titel", 1, []))


if __name__ == "__main__":
    unittest.main()
