"""KI-Prüfung ohne Netz: Anfragen je Anbieter, Auswertung der Antwort und Übernahme der Vorschläge."""
import io
import json
import os
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ["APPDATA"] = tempfile.mkdtemp()
import stepwise as sw  # noqa: E402
import stepwise_ai as ai  # noqa: E402
import stepwise_web as web  # noqa: E402
from PIL import Image  # noqa: E402

IMG = sw.encode_jpeg(Image.new("RGB", (300, 200), "white"))
ANSWER = {"unnecessary": [{"step": 2, "reason": "Klick ohne Wirkung"}],
          "merge": [{"steps": [3, 4], "text": "Wählen Sie Datei › Speichern."}],
          "texts": [{"step": 1, "text": "Klicken Sie auf „Neu“."}],
          "tools": [{"step": 5, "tool": "redact", "box": [100, 100, 300, 200], "reason": "Name"},
                    {"step": 5, "tool": "text", "x": 500, "y": 500, "text": "Speichern"},
                    {"step": 5, "tool": "zaubern", "x": 1, "y": 1}, {"step": 9, "tool": "loupe", "x": 1, "y": 1},
                    {"step": 5, "tool": "redact", "box": [1, 1]}]}


def click(name, t=0.0):
    return dict(kind="click", t=t, _t=t, img=IMG, el={"name": name, "type": "Button"}, win={"kind": "window", "hwnd": 1})


def steps():
    return [click("", 0), click("Leer", 1), click("Datei", 2), click("Speichern", 3), click("OK", 4)]


class FakeResponse(io.BytesIO):
    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


class Providers(unittest.TestCase):
    def run_with(self, provider, reply, **settings):
        sent = []

        def urlopen(req, timeout):
            sent.append((req.full_url, dict(req.header_items()), json.loads(req.data)))
            return FakeResponse(json.dumps(reply).encode())
        s = dict(dict(ai_provider=provider, ai_model="", ai_base_url=""), **settings)
        with mock.patch.object(ai, "get_key", lambda p: "geheim"), \
                mock.patch.object(ai.urllib.request, "urlopen", urlopen):
            found = ai.review(s, steps(), "de", "formal", lambda st: sw.describe(st, "de"),
                              lambda st, n: (Image.new("RGB", (2000, 1000), "white"), (100, 50)))
        return found, sent[0]

    def check(self, found):
        self.assertEqual(sorted((f, s["el"]["name"]) for s, f, _ in found),
                         [("ai_merge", "Datei"), ("ai_text", ""), ("hint", "OK"), ("hint", "OK"), ("suspect", "Leer")])
        hints = [v for _, f, v in found if f == "hint"]
        # 0–1000 auf das gezeigte Bild (2000×1000, Versatz 100/50) umgerechnet
        self.assertEqual(hints[0], {"t": "redact", "src": "ai", "why": "Name", "box": [300, 150, 700, 250]})
        self.assertEqual((hints[1]["t"], hints[1]["pt"], hints[1]["text"]), ("text", [1100, 550], "Speichern"))

    def test_gemini(self):
        found, (url, headers, body) = self.run_with("gemini", {"candidates": [{"content": {"parts": [
            {"text": "```json\n" + json.dumps(ANSWER) + "\n```"}]}}]})
        self.check(found)
        self.assertIn("/models/gemini-3.8-flash:generateContent", url)
        self.assertEqual(headers.get("X-goog-api-key"), "geheim")
        parts = body["contents"][0]["parts"]
        self.assertEqual(sum("inline_data" in p for p in parts), 5)

    def test_claude(self):
        found, (url, headers, body) = self.run_with("claude", {"content": [{"type": "text", "text": json.dumps(ANSWER)}],
                                                               "stop_reason": "end_turn"})
        self.check(found)
        self.assertTrue(url.endswith("/v1/messages"))
        self.assertEqual((headers.get("X-api-key"), body["model"]), ("geheim", "claude-opus-5-5"))
        self.assertEqual(sum(c["type"] == "image" for c in body["messages"][0]["content"]), 5)

    def test_openai_and_compatible(self):
        reply = {"choices": [{"message": {"content": json.dumps(ANSWER)}}]}
        found, (url, headers, body) = self.run_with("openai", reply)
        self.check(found)
        self.assertEqual((url, headers.get("Authorization")), ("https://api.openai.com/v1/chat/completions", "Bearer geheim"))
        self.assertIn("response_format", body)
        found, (url, headers, body) = self.run_with("compatible", reply, ai_model="llava")
        self.assertEqual(url, "http://localhost:11434/v1/chat/completions")
        self.assertNotIn("response_format", body)
        self.assertEqual(body["model"], "llava")

    def test_images_are_small(self):
        _, (_, _, body) = self.run_with("claude", {"content": [{"type": "text", "text": "{}"}]})
        import base64
        img = next(c for c in body["messages"][0]["content"] if c["type"] == "image")
        w, h = Image.open(io.BytesIO(base64.b64decode(img["source"]["data"]))).size
        self.assertLessEqual((w, h), ai.IMG_BOX)

    def test_off_without_key(self):
        with mock.patch.object(ai, "get_key", lambda p: ""):
            self.assertIsNone(ai.config({"ai_provider": "gemini"}))
            self.assertIsNotNone(ai.config({"ai_provider": "compatible", "ai_model": "llava"}))
        self.assertIsNone(ai.config({"ai_provider": "off"}))

    def test_wrong_key_is_explained(self):
        err = ai.urllib.error.HTTPError("u", 401, "x", {}, io.BytesIO(b'{"error": {"message": "invalid key"}}'))
        with mock.patch.object(ai, "get_key", lambda p: "x"), \
                mock.patch.object(ai.urllib.request, "urlopen", mock.Mock(side_effect=err)):
            with self.assertRaisesRegex(ai.AiError, "Schlüssel.*invalid key"):
                ai.test_connection({"ai_provider": "openai"})


class Suggestions(unittest.TestCase):
    def test_nonsense_is_dropped(self):
        numbered = {n + 1: s for n, s in enumerate(steps())}
        found = ai.suggestions({"merge": [{"steps": [1, 3], "text": "x"}, {"steps": [9, 10], "text": "x"},
                                          {"steps": "a"}],
                                "unnecessary": [{"step": 99}, {"step": "x"}],
                                "texts": [{"step": 1, "text": ""}]}, numbered)
        self.assertEqual(found, [])
        with self.assertRaises(ai.AiError):
            ai.parse("Tut mir leid.")

    def test_flagged_steps_are_not_flagged_again(self):
        numbered = {1: dict(click("A"), suspect="still")}
        self.assertEqual(ai.suggestions({"unnecessary": [{"step": 1, "reason": "x"}]}, numbered), [])


class Taking(unittest.TestCase):
    def guide(self):
        g = sw.Guide()
        g.steps = steps()
        numbered = {n + 1: s for n, s in enumerate(g.steps)}
        self.assertEqual(g.add_ai(ai.suggestions(ANSWER, numbered)), 3)
        return g

    def test_merge_text_and_suspect(self):
        g = self.guide()
        self.assertEqual((g.steps[1]["suspect"], g.steps[1]["ai_reason"]), ("ai", "Klick ohne Wirkung"))
        self.assertTrue(g.take_ai(2, "ai_merge", True, "de"))
        self.assertEqual(len(g.steps), 4)
        self.assertEqual(sw.describe(g.steps[2], "de"), "Wählen Sie Datei › Speichern.")
        self.assertEqual(g.steps[2]["el"]["name"], "Speichern")          # Bild vom letzten Schritt
        self.assertTrue(g.take_ai(0, "ai_text", True, "de"))
        self.assertEqual(sw.describe(g.steps[0], "de"), "Klicken Sie auf „Neu“.")
        self.assertEqual(g.settle(1, True), 1)
        g.undo()
        g.undo()
        g.undo()
        self.assertEqual(len(g.steps), 5)
        self.assertIn("ai_merge", g.steps[2])

    def test_take_all_is_one_undo_step(self):
        g = self.guide()
        self.assertEqual(g.take_all_ai(True, "de"), 2)               # Text + Zusammenführen
        self.assertEqual(len(g.steps), 4)
        self.assertEqual(sw.describe(g.steps[0], "de"), "Klicken Sie auf „Neu“.")
        self.assertEqual(sw.describe(g.steps[2], "de"), "Wählen Sie Datei › Speichern.")
        self.assertEqual(g.steps[1]["suspect"], "ai")                 # entscheidet „Alle entfernen/behalten“
        g.undo()
        self.assertEqual(len(g.steps), 5)
        self.assertTrue(g.steps[0].get("ai_text"))
        self.assertEqual(g.take_all_ai(False, "de"), 2)
        self.assertFalse(any(s.get("ai_text") or s.get("ai_merge") or s.get("custom") for s in g.steps))
        self.assertEqual(g.take_all_ai(True, "de"), 0)

    def test_unchanged_text_is_no_suggestion(self):
        numbered = ai._Numbered()
        numbered[1], numbered.desc[1] = click("OK"), "Klicken Sie auf „OK“."
        self.assertEqual(ai.suggestions({"texts": [{"step": 1, "text": "Klicken Sie auf „OK“."}]}, numbered), [])

    def test_discard_and_rerun_replaces_old_suggestions(self):
        g = self.guide()
        self.assertTrue(g.take_ai(0, "ai_text", False, "de"))
        self.assertNotIn("ai_text", g.steps[0])
        self.assertNotIn("custom", g.steps[0])
        self.assertEqual(g.add_ai([]), 0)
        self.assertFalse(any(s.get("suspect") or s.get("ai_merge") for s in g.steps))

    def test_merge_is_skipped_when_steps_changed(self):
        g = sw.Guide()
        g.steps = steps()
        found = ai.suggestions(ANSWER, {n + 1: s for n, s in enumerate(g.steps)})
        del g.steps[3]
        g.add_ai(found)
        self.assertFalse(any(s.get("ai_merge") for s in g.steps))


class Controller(unittest.TestCase):
    def test_review_runs_in_background_and_is_saved(self):
        c = web.Controller(dict(sw.default_settings(), ui_lang="de", auto_sensitive=False, ai_provider="gemini"),
                           library=tempfile.mkdtemp())
        c.guide.steps = steps()
        changes = []
        c.on_change = lambda: changes.append(1)
        with mock.patch.object(ai, "get_key", lambda p: "k"), \
                mock.patch.object(ai, "ask", lambda *a: json.dumps(ANSWER)):
            self.assertTrue(c.view()["ai"]["ready"])
            c.ai_review()
            c._ai.join()
            v = c.view()
        self.assertEqual((v["ai"]["found"], v["ai"]["error"], changes), (5, None, [1]))
        self.assertEqual([h["t"] for h in v["steps"][4]["hints"]], ["redact", "text"])
        v = c.take_hint(4, 0, True)
        self.assertEqual(len(c.guide.steps[4]["redact"]), 1)
        self.assertEqual([h["t"] for h in v["steps"][4]["hints"]], ["text"])
        self.assertEqual(v["steps"][1]["suspect"], "ai")
        self.assertEqual(v["steps"][2]["aiMerge"]["count"], 2)
        v = c.take_ai(2, "ai_merge", True)
        self.assertEqual(len(v["steps"]), 4)

    def test_error_is_shown(self):
        c = web.Controller(dict(sw.default_settings(), ui_lang="de", auto_sensitive=False, ai_provider="openai"),
                           library=tempfile.mkdtemp())
        c.guide.steps = steps()
        with mock.patch.object(ai, "get_key", lambda p: "k"), \
                mock.patch.object(ai, "ask", mock.Mock(side_effect=ai.AiError("Keine Verbindung"))):
            c.ai_review()
            c._ai.join()
        self.assertEqual(c.view()["ai"]["error"], "Keine Verbindung")
        self.assertEqual(len(c.guide.steps), 5)

    def test_settings(self):
        c = web.Controller(sw.load_settings(), library=tempfile.mkdtemp())
        c.set_setting("ai_provider", "claude")
        c.set_setting("ai_model", "  claude-haiku-5-5 ")
        c.set_setting("ai_provider", "gibtsnicht")
        loaded = sw.load_settings()
        self.assertEqual((loaded["ai_provider"], loaded["ai_model"]), ("claude", "claude-haiku-5-5"))
        stored = {}
        with mock.patch.object(ai, "set_key", lambda p, k: stored.update({p: k})), \
                mock.patch.object(ai, "get_key", lambda p: stored.get(p, "")):
            v = c.set_ai_key(" sk-123 ")
            self.assertEqual(stored, {"claude": "sk-123"})
            self.assertTrue(v["ai"]["keySet"])
        with open(sw.settings_path(), encoding="utf-8") as f:
            self.assertNotIn("sk-123", f.read())


if __name__ == "__main__":
    unittest.main()
