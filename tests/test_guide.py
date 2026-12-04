"""Kern-Tests ohne Fenster:  .venv\\Scripts\\python -m unittest discover tests"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import stepwise as sw  # noqa: E402


def key(name, t=0.0, **extra):
    return dict(kind="key", keys=["ctrl", name], t=t, _t=t, img=b"x", **extra)


def idle_click(t=0.0):          # Klick ohne Ziel → Papierkorb
    return dict(kind="click", t=t, _t=t, img=b"x", el=None, win={"kind": "window", "hwnd": 1})


def names(steps):
    return [s["keys"][-1] if s["kind"] == "key" else s["kind"] for s in steps]


def guide(*letters):
    g = sw.Guide()
    g.steps = [key(x) for x in letters]
    return g


class FinishRecording(unittest.TestCase):
    def test_appends_after_existing_steps_and_trashes_idle_clicks(self):
        g = guide("a")
        recorded = g.steps + [idle_click(), key("b")]      # Rekorder schreibt in dieselbe Liste
        new = g.finish_recording(recorded, 1, None, {})
        self.assertEqual(names(g.steps), ["a", "b"])
        self.assertEqual(names(new), ["b"])
        self.assertEqual([t["_orig"] for t in g.trash], [1])
        self.assertFalse(g.saved)

    def test_insert_and_replace(self):
        g = guide("a", "b", "c")
        g.finish_recording([key("x")], 0, (1, False), {})
        self.assertEqual(names(g.steps), ["a", "x", "b", "c"])
        g.finish_recording([key("y")], 0, (2, True), {})
        self.assertEqual(names(g.steps), ["a", "x", "y", "c"])

    def test_auto_clean_can_be_switched_off(self):
        g = sw.Guide()
        g.finish_recording([idle_click()], 0, None, {"auto_clean": False})
        self.assertEqual(names(g.steps), ["click"])

    def test_nothing_recorded(self):
        g = sw.Guide()
        self.assertEqual(g.finish_recording([], 0, None, {}), [])
        self.assertTrue(g.saved)


class Editing(unittest.TestCase):
    def test_delete_and_undo(self):
        g = guide("a", "b")
        g.delete(0)
        g.mark_changed()
        self.assertEqual(names(g.steps), ["b"])
        self.assertTrue(g.undo())
        self.assertEqual(names(g.steps), ["a", "b"])
        self.assertFalse(g.undo())
        self.assertFalse(g.delete(5))

    def test_undo_restores_nested_layers(self):
        g = guide("a")
        g.steps[0]["redact"] = [{"box": [0, 0, 1, 1]}]
        g.snapshot()
        g.steps[0]["redact"][0]["box"][0] = 9
        g.undo()
        self.assertEqual(g.steps[0]["redact"][0]["box"][0], 0)

    def test_undo_is_limited(self):
        g = guide("a")
        for _ in range(sw.UNDO_LIMIT + 5):
            g.snapshot()
        self.assertEqual(len(g.undo_stack), sw.UNDO_LIMIT)

    def test_move(self):
        g = guide("a", "b", "c")
        self.assertEqual(g.move(0, 3), 2)
        self.assertEqual(names(g.steps), ["b", "c", "a"])
        self.assertIsNone(g.move(1, 2))                    # an dieselbe Stelle: nichts zu tun
        self.assertEqual(len(g.undo_stack), 1)

    def test_restore_trash(self):
        g = guide("a", "c")
        g.trash = [key("b", _orig=1)]
        g.restore_trash(list(g.trash))
        self.assertEqual(names(g.steps), ["a", "b", "c"])
        self.assertEqual(g.trash, [])
        self.assertNotIn("_orig", g.steps[1])

    def test_text_override_and_reset(self):
        g = guide("a")
        auto = sw.describe(g.steps[0], "de")
        g.set_text(0, "Eigener Text", "de")
        self.assertEqual(sw.describe(g.steps[0], "de"), "Eigener Text")
        g.reset_text(0, "de")
        self.assertEqual(sw.describe(g.steps[0], "de"), auto)
        self.assertNotIn("custom", g.steps[0])

    def test_note_and_section_text(self):
        g = sw.Guide()
        g.steps = [dict(kind="note", note="alt", t=0, img=b"x"), dict(kind="section", title="alt", t=0, img=b"x")]
        g.set_text(0, "", "de")                            # leere Notiz behält ihren Text
        g.set_text(1, "neu", "de")
        self.assertEqual((g.steps[0]["note"], g.steps[1]["title"]), ("alt", "neu"))

    def test_show_image(self):
        g = guide("a")
        g.set_show_image(0, False)
        self.assertFalse(sw.show_image(g.steps[0]))
        g.set_show_image(0, True)
        self.assertNotIn("show_img", g.steps[0])

    def test_sensitive_boxes_are_added_once_and_only_to_live_steps(self):
        g = guide("a")
        live, gone = g.steps[0], key("b")
        found = [(live, [[0, 0, 1, 1]]), (gone, [[1, 1, 2, 2]])]
        self.assertEqual(g.add_sensitive(found), 1)
        self.assertEqual(g.add_sensitive(found), 0)
        self.assertNotIn("redact", gone)

    def test_load(self):
        g = guide("a")
        g.snapshot()
        g.load({"steps": [key("z")], "doc": sw.empty_doc(), "trash": []}, saved=True)
        self.assertEqual((names(g.steps), g.undo_stack, g.saved), (["z"], [], True))


if __name__ == "__main__":
    unittest.main()
