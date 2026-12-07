"""Kern-Tests ohne Fenster:  .venv\\Scripts\\python -m unittest discover tests"""
import os
import sys
import unittest
from unittest import mock

from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import stepwise as sw  # noqa: E402


def key(name, t=0.0, **extra):
    return dict(kind="key", keys=["ctrl", name], t=t, _t=t, img=b"x", **extra)


def idle_click(t=0.0):          # Klick ohne Ziel → wahrscheinlich überflüssig
    return dict(kind="click", t=t, _t=t, img=b"x", el=None, win={"kind": "window", "hwnd": 1})


def click(name, t=0.0, typ="Button", hwnd=1, **extra):
    return dict(kind="click", t=t, _t=t, x=10, y=10, img=b"x", el={"name": name, "type": typ},
                win={"kind": "window", "hwnd": hwnd}, **extra)


def typed(text, t=0.0, hwnd=1, name="Suche", **extra):
    return dict(kind="type", t=t, _t=t, img=b"x", text=text, n=len(text), el={"name": name, "type": "Edit"},
                win={"kind": "window", "hwnd": hwnd}, **extra)


def press(*keys, t=0.0, hwnd=1):
    return dict(kind="key", keys=list(keys), t=t, _t=t, img=b"x", count=1, win={"kind": "window", "hwnd": hwnd})


def names(steps):
    return [s["keys"][-1] if s["kind"] == "key" else s["kind"] for s in steps]


def guide(*letters):
    g = sw.Guide()
    g.steps = [key(x) for x in letters]
    return g


class FinishRecording(unittest.TestCase):
    def test_appends_after_existing_steps_and_trashes_repeated_clicks(self):
        g = guide("a")
        recorded = g.steps + [click("OK", 0), click("OK", 1), key("b", 2)]   # Rekorder schreibt in dieselbe Liste
        new = g.finish_recording(recorded, 1, None, {})
        self.assertEqual(names(g.steps), ["a", "click", "b"])
        self.assertEqual(names(new), ["click", "b"])
        self.assertEqual([t["_orig"] for t in g.trash], [2])
        self.assertFalse(g.saved)

    def test_idle_click_is_only_marked(self):
        g = sw.Guide()
        g.finish_recording([idle_click(), key("b", 1)], 0, None, {})
        self.assertEqual(names(g.steps), ["click", "b"])
        self.assertEqual([s.get("suspect") for s in g.steps], ["empty", None])
        self.assertEqual(g.trash, [])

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


class Misclicks(unittest.TestCase):
    def suspects(self, *steps):
        steps = [dict(s) for s in steps]
        sw.find_suspects(steps)
        return [s.get("suspect") for s in steps]

    def test_click_with_no_visible_change(self):
        self.assertEqual(self.suspects(click("Speichern", 0, still=True), click("OK", 3)), ["still", None])
        self.assertEqual(self.suspects(click("Speichern", 0), click("OK", 3)), [None, None])

    def test_click_into_field_before_paste_is_needed(self):
        self.assertEqual(self.suspects(click("Suche", 0, "Edit", still=True), press("ctrl", "v", t=1)),
                         [None, None])

    def test_click_cancelled_with_esc_or_undo(self):
        self.assertEqual(self.suspects(click("Ansicht", 0), press("esc", t=1), click("OK", 2)),
                         ["undone", "undone", None])
        self.assertEqual(self.suspects(dict(click("Fett", 0), kind="right"), press("ctrl", "z", t=1)),
                         ["undone", "undone"])
        self.assertEqual(self.suspects(click("Fett", 0), press("ctrl", "z", t=9)), [None, None])

    def test_window_closed_right_after_opening(self):
        self.assertEqual(self.suspects(click("Optionen", 0), click("Schließen", 2, hwnd=7)), ["closed", "closed"])
        self.assertEqual(self.suspects(click("Optionen", 0), press("alt", "f4", t=2, hwnd=7)), ["closed", "closed"])
        # Fenster, das schon vorher offen war: kein Fehlklick
        self.assertEqual(self.suspects(click("A", 0, hwnd=7), click("Optionen", 1), click("Schließen", 2, hwnd=7)),
                         [None, None, None])

    def test_custom_text_and_double_clicks_are_never_marked(self):
        self.assertEqual(self.suspects(dict(idle_click(), custom={"de": "Hier klicken"}),
                                       dict(idle_click(1), kind="double")), [None, None])

    def test_screen_changed(self):
        a = Image.new("RGB", (200, 100), "white")
        b = a.copy()
        b.paste((0, 0, 0), (10, 10, 11, 28))              # blinkender Textcursor
        self.assertFalse(sw.screen_changed(a, b))
        b.paste((0, 0, 0), (50, 50, 62, 62))              # Häkchen gesetzt
        self.assertTrue(sw.screen_changed(a, b))
        self.assertFalse(sw.screen_changed(a, b, (100, 0, 200, 100)))   # außerhalb des Fensters

    def test_recorder_marks_click_without_effect(self):
        r = sw.Recorder.__new__(sw.Recorder)
        r.s, r.steps, r.mode_ = {"capture_mode": "screen"}, [], None
        screens = [Image.new("RGB", (400, 200), "white")]

        r._grab = lambda x, y: (screens[-1].copy(), (0, 0))
        r._add, r._element_at = r.steps.append, lambda x, y: {"name": "Weiter", "type": "Button"}
        r._check_dbl = lambda t: None
        r._flush_key = r._flush_scroll = r._flush_typing = lambda: None
        r._last_click, r.dbl_time = None, 0.5
        with mock.patch.object(sw, "window_at", lambda x, y: {"kind": "window"}):
            r._handle_mouse(0.0, 50, 100, "left", True)
            r._handle_mouse(0.1, 50, 100, "left", False)
            r._check_after()                                # nichts passiert
            self.assertTrue(r.steps[0].get("still"))
            r._handle_mouse(2.0, 50, 100, "left", True)
            r._handle_mouse(2.1, 50, 100, "left", False)
            screens.append(Image.new("RGB", (400, 200), "gray"))   # neue Seite
            r._handle_mouse(4.0, 90, 100, "left", True)     # Bild beim nächsten Klick = „danach“
        self.assertFalse(r.steps[1].get("still"))


class ToolHints(unittest.TestCase):
    def step(self, size=(1600, 900), rect=(400, 300, 480, 330), **extra):
        img = sw.encode_jpeg(Image.new("RGB", size, "white"))
        return dict(kind="click", t=0, _t=0, img=img, click={"pt": [440, 315], "rect": list(rect)}, **extra)

    def test_loupe_for_small_target_in_large_image(self):
        self.assertEqual([h["t"] for h in sw.tool_hints(self.step())], ["loupe"])
        self.assertEqual(sw.tool_hints(self.step(size=(800, 500))), [])          # kleines Bild: lesbar
        self.assertEqual(sw.tool_hints(self.step(zoom=[0, 0, 900, 560])), [])     # schon zugeschnitten
        self.assertEqual(sw.tool_hints(self.step(rect=(0, 0, 900, 400))), [])     # großes Ziel
        self.assertEqual(sw.tool_hints(self.step(), loupe_all=True), [])
        self.assertEqual(sw.tool_hints(dict(self.step(), kind="key")), [])

    def test_arrow_for_tiny_target(self):
        hints = sw.tool_hints(self.step(size=(800, 500), rect=(430, 305, 450, 325)))
        self.assertEqual([h["t"] for h in hints], ["arrow"])
        self.assertLess(hints[0]["p1"][0], hints[0]["p2"][0])

    def test_finish_recording_suggests_and_take_or_discard(self):
        g = sw.Guide()
        g.finish_recording([self.step(el={"name": "OK", "type": "Button"}, win={"kind": "window", "hwnd": 1})],
                           0, None, {})
        self.assertEqual([h["t"] for h in g.steps[0]["hints"]], ["loupe"])
        self.assertTrue(g.take_hint(0, 0, True))
        self.assertEqual(g.steps[0]["loupe"], {"on": True, "pt": [440, 315]})
        self.assertNotIn("hints", g.steps[0])
        g.undo()
        self.assertNotIn("loupe", g.steps[0])
        self.assertTrue(g.take_hint(0, 0, False))
        self.assertNotIn("loupe", g.steps[0])
        self.assertFalse(g.take_hint(0, 0, True))
        g = sw.Guide()
        g.finish_recording([self.step()], 0, None, {"suggest_tools": False})
        self.assertNotIn("hints", g.steps[0])

    def test_text_and_redact_hints(self):
        s = self.step()
        sw.apply_hint(s, {"t": "text", "pt": [1, 2], "text": "Hier"})
        sw.apply_hint(s, {"t": "redact", "box": [1, 2, 30, 40]})
        self.assertEqual(s["shapes"], [{"t": "text", "pt": [1, 2], "text": "Hier"}])
        self.assertEqual(s["redact"], [{"box": [1, 2, 30, 40], "mode": "pixel"}])

    def test_confirm_automatic_redaction(self):
        g = sw.Guide()
        g.steps = [self.step(redact=[{"box": [1, 1, 9, 9], "mode": "pixel", "auto": "sensitive"},
                                     {"box": [5, 5, 50, 50], "mode": "black"}])]
        self.assertTrue(g.confirm_redact(0, True))
        self.assertTrue(g.steps[0]["redact"][0]["ok"])
        self.assertFalse(g.confirm_redact(0, False))                # schon bestätigt
        g.undo()
        self.assertTrue(g.confirm_redact(0, False))
        self.assertEqual(g.steps[0]["redact"], [{"box": [5, 5, 50, 50], "mode": "black"}])


class Merging(unittest.TestCase):
    def test_typing_in_the_same_field_becomes_one_step(self):
        steps = sw.merge_typing([typed("Max ", 0), typed("Mustermann", 3, confirm="enter"), typed("x", 4, name="PLZ")])
        self.assertEqual([(s["text"], s["n"], s["t"], s.get("confirm")) for s in steps],
                         [("Max Mustermann", 14, 0, "enter"), ("x", 1, 4, None)])

    def test_typing_after_confirm_or_in_another_window_stays_apart(self):
        self.assertEqual(len(sw.merge_typing([typed("a", 0, confirm="enter"), typed("b", 1)])), 2)
        self.assertEqual(len(sw.merge_typing([typed("a", 0), typed("b", 1, hwnd=2)])), 2)
        self.assertEqual(len(sw.merge_typing([typed("a", 0), typed("b", 99)])), 2)

    def test_password_stays_hidden(self):
        s, = sw.merge_typing([typed("geh", 0), dict(typed("eim", 1), password=True)])
        self.assertTrue(s["password"])
        self.assertNotIn("text", s)

    def test_finish_recording_merges_typing(self):
        g = sw.Guide()
        g.finish_recording([typed("Max ", 0), typed("Mustermann", 3)], 0, None, {})
        self.assertEqual([s["text"] for s in g.steps], ["Max Mustermann"])
        g = sw.Guide()
        g.finish_recording([typed("Max ", 0), typed("Mustermann", 3)], 0, None, {"merge_typing": False})
        self.assertEqual(len(g.steps), 2)


class Editing(unittest.TestCase):
    def test_settle_suspects(self):
        g = guide("a", "b", "c", "d")
        g.steps[1]["suspect"] = g.steps[3]["suspect"] = "empty"
        self.assertEqual(g.settle(0, True), 0)              # nicht markiert: bleibt
        self.assertEqual(g.settle(1, False), 1)
        self.assertEqual((names(g.steps), g.steps[1].get("suspect")), (list("abcd"), None))
        g.steps[1]["suspect"] = "still"
        self.assertEqual(g.settle(None, True), 2)
        self.assertEqual((names(g.steps), [t["keys"][-1] for t in g.trash]), (list("ac"), list("bd")))
        g.restore_trash(list(g.trash))
        self.assertEqual(names(g.steps), list("abcd"))
        self.assertFalse(any(s.get("suspect") for s in g.steps))
        g.undo()
        g.undo()
        self.assertEqual(names(g.steps), list("abcd"))
        self.assertEqual(g.steps[3].get("suspect"), "empty")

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

    def test_merge_joins_texts_in_order_and_keeps_chosen_image(self):
        g = guide("a", "b", "c")
        g.steps[1]["img"] = b"b"
        first, second = (sw.describe(s, "de") for s in g.steps[:2])
        self.assertEqual(g.merge(1, 0, "de"), 0)
        self.assertEqual((names(g.steps), g.steps[0]["img"]), (["b", "c"], b"b"))
        text = sw.describe(g.steps[0], "de")
        self.assertLess(text.index(first.rstrip(".")), text.index(second.rstrip(".")))
        self.assertIn("Press", sw.describe(g.steps[0], "en"))
        g.undo()
        self.assertEqual(names(g.steps), ["a", "b", "c"])
        self.assertFalse(g.steps[1].get("custom"))

    def test_merge_only_neighbouring_steps(self):
        g = guide("a", "b", "c")
        g.add_section(2, "Teil 2")
        for pair in ((0, 2), (0, 0), (0, -1), (1, 2)):
            self.assertIsNone(g.merge(*pair, "de"))
        self.assertEqual(len(g.steps), 4)

    def test_merge_note(self):
        g = guide("a")
        g.steps.insert(0, dict(kind="note", note="Vorher prüfen", t=0, img=b"n"))
        self.assertEqual(g.merge(0, 1, "de"), 0)
        self.assertTrue(g.steps[0]["note"].startswith("Vorher prüfen. "))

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
        live, gone = g.steps[0], dict(key("b"), img=b"anderes Bild")   # jedes Bildschirmfoto ist ein eigenes
        found = [(live, [[0, 0, 1, 1]]), (gone, [[1, 1, 2, 2]])]
        self.assertEqual(g.add_sensitive(found), 1)
        self.assertEqual(g.add_sensitive(found), 0)
        self.assertNotIn("redact", gone)

    def test_undo_cannot_bring_back_unpixelated_data(self):
        g = guide("a", "b")
        scanned = g.steps[1]
        g.delete(1)                                        # gelöscht, während die Suche noch läuft
        g.add_sensitive([(scanned, [[0, 0, 1, 1]])])
        g.undo()
        self.assertEqual(g.steps[1]["redact"][0]["box"], [0, 0, 1, 1])

    def test_load(self):
        g = guide("a")
        g.snapshot()
        g.load({"steps": [key("z")], "doc": sw.empty_doc(), "trash": []}, saved=True)
        self.assertEqual((names(g.steps), g.undo_stack, g.saved), (["z"], [], True))

class TextSelection(unittest.TestCase):
    def record_drag(self, text):
        r = sw.Recorder.__new__(sw.Recorder)
        r.s, r.steps, r.grabs = {"capture_mode": "screen"}, [], 0

        def grab(x, y):
            r.grabs += 1
            return Image.new("RGB", (400, 200)), (0, 0)

        r._grab, r._add, r._element_at = grab, r.steps.append, lambda x, y: None
        r._check_dbl = lambda t: None
        r._flush_key = r._flush_scroll = r._flush_typing = lambda: None
        with mock.patch.object(sw, "window_at", lambda x, y: {"kind": "window"}):
            r._handle_mouse(0.0, 50, 100, "left", True, text)
            r._handle_mouse(0.1, 250, 100, "left", False)
        return r.steps[0], r.grabs

    def test_text_cursor_means_selection(self):
        step, grabs = self.record_drag(True)
        self.assertEqual(sw.describe(step, "de", "formal"), "Markieren Sie den gezeigten Text.")
        self.assertEqual(grabs, 2)                         # Bild nach dem Markieren
        self.assertNotIn("end", step["click"])             # kein Pfeil durch den Text
        for lang in ("de", "en", "ro"):
            for tone in ("formal", "informal", "protocol"):
                self.assertTrue(sw.describe(step, lang, tone))

    def test_other_cursor_stays_a_drag(self):
        step, grabs = self.record_drag(False)
        self.assertIn("Ziehen Sie", sw.describe(step, "de", "formal"))
        self.assertEqual(grabs, 1)
        self.assertIn("end", step["click"])


class Details(unittest.TestCase):
    def test_no_window_or_program_line_in_guides(self):
        self.addCleanup(sw.set_tone, "formal")
        step = dict(kind="click", t=0, win={"kind": "window", "title": "Privates", "proc": "brave.exe"})
        for tone in ("formal", "informal"):
            sw.set_tone(tone)
            self.assertEqual(sw.step_details(step, "de"), "")
            self.assertEqual(sw.step_details(dict(step, kind="note"), "de"), sw.DOC["de"]["note"])
        sw.set_tone("protocol")
        self.assertIn("brave.exe", sw.step_details(step, "de"))
        self.assertNotIn("Privates", sw.step_details(step, "de"))


if __name__ == "__main__":
    unittest.main()
