"""Controller der Web-Oberfläche mit nachgestelltem Rekorder."""
import os
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import stepwise as sw  # noqa: E402
import stepwise_web as web  # noqa: E402
from PIL import Image  # noqa: E402

SETTINGS = dict(sw.default_settings(), ui_lang="de", auto_sensitive=False)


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
        self.assertTrue(self.c.image(0).startswith("data:image/"))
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
        for style in ("simple", "modern", "premium"):
            r = self.c.export(list(sw.FORMATS), list(sw.LANGS), style, "Test: A/B")
            self.assertEqual(r["failed"], [], style)
            self.assertEqual(len(r["files"]), len(sw.FORMATS) * len(sw.LANGS))
            self.assertTrue(all(os.path.getsize(p) > 0 for p in self.c.exported))
        self.assertEqual(len([n for n in os.listdir(self.tmp.name) if n.endswith(".pdf")]), 9)  # nichts überschrieben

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


if __name__ == "__main__":
    unittest.main()
