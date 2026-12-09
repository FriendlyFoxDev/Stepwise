# -*- coding: utf-8 -*-
"""Optionale KI-Prüfung einer Aufnahme: weitere Fehlklicks, zusammenfassbare Schritte und bessere Texte.

Ohne Anbieter und Schlüssel ist sie aus. Die KI macht nur Vorschläge (step["suspect"] = "ai",
step["ai_merge"], step["ai_text"]); übernommen wird erst nach einem Klick in der Oberfläche.
Unterstützt: Google Gemini, Anthropic Claude, OpenAI und jede OpenAI-kompatible Adresse
(OpenRouter, Ollama, LM Studio …). Absichtlich ohne Hersteller-Bibliotheken, nur HTTP –
so bleibt die Programmdatei klein und jeder Anbieter funktioniert gleich.
"""
import base64
import io
import json
import re
import sys
import urllib.error
import urllib.request

PROVIDERS = {
    # Standardmodelle laut Doku der Anbieter (Dezember 2026); in den Einstellungen änderbar
    "gemini": {"name": "Google Gemini", "model": "gemini-3.8-flash", "key": True,
               "url": "https://generativelanguage.googleapis.com/v1beta"},
    "claude": {"name": "Anthropic Claude", "model": "claude-opus-5-5", "key": True,
               "url": "https://api.anthropic.com/v1"},
    "openai": {"name": "OpenAI", "model": "gpt-6-luna", "key": True, "url": "https://api.openai.com/v1"},
    "compatible": {"name": "OpenAI-kompatibel", "model": "", "key": False, "url": "http://localhost:11434/v1"},
}
PROVIDER_CHOICES = ("off",) + tuple(PROVIDERS)
CRED_TARGET = "Stepwise KI {}"
MAX_STEPS = 80                # mehr Schritte schickt eine Prüfung nicht mit (Kosten und Größe der Anfrage)
IMG_BOX = (960, 600)          # Bilder werden vorher verkleinert
TIMEOUT = 180


class AiError(Exception):
    """Fehler, den die Oberfläche so anzeigen kann."""


# ── Schlüssel: Windows-Anmeldeinformationsverwaltung, sonst keyring ─────────────────────
def _win_cred():
    import ctypes
    from ctypes import wintypes

    class CREDENTIAL(ctypes.Structure):
        _fields_ = [("Flags", wintypes.DWORD), ("Type", wintypes.DWORD), ("TargetName", wintypes.LPWSTR),
                    ("Comment", wintypes.LPWSTR), ("LastWritten", wintypes.FILETIME),
                    ("CredentialBlobSize", wintypes.DWORD), ("CredentialBlob", ctypes.POINTER(ctypes.c_char)),
                    ("Persist", wintypes.DWORD), ("AttributeCount", wintypes.DWORD),
                    ("Attributes", ctypes.c_void_p), ("TargetAlias", wintypes.LPWSTR),
                    ("UserName", wintypes.LPWSTR)]
    adv = ctypes.WinDLL("advapi32", use_last_error=True)
    adv.CredReadW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                              ctypes.POINTER(ctypes.POINTER(CREDENTIAL))]
    adv.CredWriteW.argtypes = [ctypes.POINTER(CREDENTIAL), wintypes.DWORD]
    adv.CredDeleteW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD]
    adv.CredFree.argtypes = [ctypes.c_void_p]
    return ctypes, CREDENTIAL, adv


def get_key(provider):
    if not provider or provider == "off":
        return ""
    target = CRED_TARGET.format(provider)
    if sys.platform == "win32":
        ctypes, CREDENTIAL, adv = _win_cred()
        p = ctypes.POINTER(CREDENTIAL)()
        if not adv.CredReadW(target, 1, 0, ctypes.byref(p)):      # 1 = CRED_TYPE_GENERIC
            return ""
        try:
            c = p.contents
            return ctypes.string_at(c.CredentialBlob, c.CredentialBlobSize).decode("utf-16-le")
        finally:
            adv.CredFree(p)
    try:
        import keyring
        return keyring.get_password("Stepwise", target) or ""
    except Exception:
        return ""


def set_key(provider, key):
    """Schlüssel sicher ablegen (leer = löschen). Landet nie in der Einstellungsdatei."""
    target = CRED_TARGET.format(provider)
    if sys.platform == "win32":
        ctypes, CREDENTIAL, adv = _win_cred()
        if not key:
            adv.CredDeleteW(target, 1, 0)
            return
        blob = key.encode("utf-16-le")
        buf = ctypes.create_string_buffer(blob, len(blob))
        cred = CREDENTIAL(Type=1, TargetName=target, CredentialBlobSize=len(blob),
                          CredentialBlob=ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)), Persist=2,
                          UserName="Stepwise")                       # 2 = CRED_PERSIST_LOCAL_MACHINE
        if not adv.CredWriteW(ctypes.byref(cred), 0):
            raise AiError(f"Schlüssel nicht gespeichert (Fehler {ctypes.get_last_error()})")
        return
    try:
        import keyring
    except Exception:
        raise AiError("Schlüssel kann hier nicht sicher gespeichert werden (Paket „keyring“ fehlt).")
    if key:
        keyring.set_password("Stepwise", target, key)
    else:
        try:
            keyring.delete_password("Stepwise", target)
        except Exception:
            pass


def config(settings):
    """(Anbieter, Modell, Adresse, Schlüssel) aus den Einstellungen – oder None, wenn die KI aus ist."""
    provider = settings.get("ai_provider", "off")
    if provider not in PROVIDERS:
        return None
    p = PROVIDERS[provider]
    model = (settings.get("ai_model") or "").strip() or p["model"]
    url = ((settings.get("ai_base_url") or "").strip() or p["url"]).rstrip("/")
    key = get_key(provider)
    if (p["key"] and not key) or not model:
        return None
    return provider, model, url, key


# ── Anfrage ───────────────────────────────────────────────────────────────────────────
LANG_NAMES = {"de": "German", "en": "English", "ro": "Romanian"}
TONES = {"formal": "polite imperative (German: Sie-Form, e.g. „Klicken Sie auf …“)",
         "informal": "friendly imperative (German: du-Form, e.g. „Klicke auf …“)",
         "protocol": "past-tense log style (e.g. „Auf … geklickt.“)"}

INSTRUCTIONS = """You review a screen recording that was turned into a step-by-step guide.
Each step has a number, what was recorded (kind, window, element, typed text) and the current text.
Screenshots follow, labelled with their step number; the click spot is marked on them.

Find:
1. "unnecessary": steps that are probably misclicks or do nothing for the guide (clicking around,
   opening something and closing it again, repeated attempts). Steps marked "flagged" were already
   flagged by rules; do not list them again. When unsure, leave a step out.
2. "merge": runs of consecutive steps that a reader would do as one action (e.g. menu > submenu > entry,
   several inputs into one form field). Give the step numbers and one text for the merged step.
3. "texts": a better text for every step whose current text can be improved. Look at the screenshot:
   name the visible label of the button, menu entry, tab or field that was clicked (the click spot is
   marked), say what is typed where and what a key press does. Always rewrite generic texts such as
   "Click the marked spot" or texts that only name an element type. Keep texts that are already
   specific and correct.
4. "tools": image edits that help a reader, using coordinates on that step's screenshot, normalized
   to 0-1000 (x from left, y from top):
   - "redact": personal or confidential data still readable in the screenshot (names of people, addresses,
     customer/contract numbers, amounts, tokens, private messages). Give "box": [x1, y1, x2, y2].
     Already blacked out or pixelated areas are fine.
   - "loupe": a spot too small to read where a magnifier helps. Give "x", "y".
   - "text": a short label (max. 4 words, in {lang}) next to an important element. Give "x", "y", "text".
   - "arrow": an arrow to an element that is hard to find. Give "x", "y" of the tip.
   Only suggest edits that clearly help; most steps need none. Add "reason" (max. 8 words, in {lang}).

Write every text in {lang}, as a {tone}, one sentence, without step numbers.
Never invent steps. Keep reasons short (max. 12 words, in {lang}).
Answer with JSON only, exactly in this shape:
{{"unnecessary": [{{"step": 3, "reason": "..."}}], "merge": [{{"steps": [4, 5], "text": "..."}}],
 "texts": [{{"step": 2, "text": "..."}}],
 "tools": [{{"step": 2, "tool": "redact", "box": [100, 200, 300, 240], "reason": "..."}}]}}"""


class _Numbered(dict):
    """{Nummer: Schritt} plus die Bildmaße je Nummer."""
    def __init__(self):
        super().__init__()
        self.frames, self.desc = {}, {}


def _jpeg(img):
    img = img.convert("RGB")
    img.thumbnail(IMG_BOX)
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=70)
    return base64.b64encode(buf.getvalue()).decode("ascii")


def payload(steps, lang, tone, describe, picture):
    """Text und Bilder für die Anfrage. describe(step) → Text, picture(step, n) → (PIL-Bild, Versatz) oder None
    (mit Schwärzungen – unverpixelte Bilder verlassen den Rechner nicht).
    Gibt (Anweisung, Schrittliste als Text, [(Nummer, base64-JPEG)], {Nummer: Schritt}) zurück;
    numbered.frames[Nummer] = (Breite, Höhe, Versatz) des gezeigten Bildes, für die Koordinaten."""
    numbered, n = _Numbered(), 0
    lines, images = [], []
    for s in steps:
        if s["kind"] == "section":
            continue
        n += 1
        if n > MAX_STEPS:
            break
        numbered[n] = s
        win = s.get("win") or {}
        el = s.get("el") or {}
        info = {"step": n, "kind": s["kind"], "text": describe(s)}
        numbered.desc[n] = info["text"]
        if win.get("page") or win.get("title") or win.get("proc"):
            info["window"] = win.get("page") or win.get("title") or win.get("proc")
        if el.get("name") or el.get("type"):
            info["element"] = " ".join(x for x in (el.get("type"), el.get("name")) if x)
        if s["kind"] == "type" and s.get("text") and not s.get("password"):
            info["typed"] = s["text"][:200]
        if s["kind"] == "key":
            info["keys"] = "+".join(s.get("keys") or [])
        if s.get("suspect"):
            info["flagged"] = True
        lines.append(json.dumps(info, ensure_ascii=False))
        try:
            shot = picture(s, n)
        except Exception:
            shot = None
        if shot is not None:
            img, off = shot
            numbered.frames[n] = (img.width, img.height, tuple(off))
            images.append((n, _jpeg(img)))
    text = INSTRUCTIONS.format(lang=LANG_NAMES.get(lang, "English"), tone=TONES.get(tone, TONES["formal"]))
    return text, "\n".join(lines), images, numbered


def _post(url, headers, body):
    req = urllib.request.Request(url, json.dumps(body).encode("utf-8"),
                                 dict(headers, **{"Content-Type": "application/json"}), method="POST")
    try:
        with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        try:
            detail = json.loads(e.read().decode("utf-8", "replace"))
            detail = (detail.get("error") or {}).get("message") if isinstance(detail.get("error"), dict) \
                else detail.get("error") or detail.get("message") or ""
        except Exception:
            detail = ""
        if e.code in (401, 403):
            raise AiError(f"Der Anbieter lehnt den Schlüssel ab ({e.code}). {detail}".strip())
        if e.code == 404:
            raise AiError(f"Modell oder Adresse nicht gefunden (404). {detail}".strip())
        if e.code == 429:
            raise AiError(f"Zu viele Anfragen oder Guthaben aufgebraucht (429). {detail}".strip())
        raise AiError(f"Fehler beim Anbieter ({e.code}). {detail}".strip())
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        raise AiError(f"Keine Verbindung zum Anbieter: {getattr(e, 'reason', e)}")


def ask(cfg, instructions, steps_text, images):
    """Eine Anfrage an den eingestellten Anbieter. Gibt den Antworttext zurück."""
    provider, model, url, key = cfg
    if provider == "gemini":
        parts = [{"text": instructions + "\n\nSteps:\n" + steps_text}]
        for n, b64 in images:
            parts += [{"text": f"Screenshot of step {n}:"}, {"inline_data": {"mime_type": "image/jpeg", "data": b64}}]
        r = _post(f"{url}/models/{model}:generateContent", {"x-goog-api-key": key},
                  {"contents": [{"role": "user", "parts": parts}],
                   "generationConfig": {"responseMimeType": "application/json"}})
        try:
            return "".join(p.get("text", "") for p in r["candidates"][0]["content"]["parts"])
        except (KeyError, IndexError, TypeError):
            raise AiError("Die Antwort von Gemini war leer (evtl. blockiert).")
    if provider == "claude":
        content = []
        for n, b64 in images:
            content += [{"type": "text", "text": f"Screenshot of step {n}:"},
                        {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": b64}}]
        content.append({"type": "text", "text": "Steps:\n" + steps_text})
        r = _post(f"{url}/messages", {"x-api-key": key, "anthropic-version": "2026-10-21"},
                  {"model": model, "max_tokens": 16000, "system": instructions,
                   "messages": [{"role": "user", "content": content}]})
        if r.get("stop_reason") == "refusal":
            raise AiError("Claude hat die Anfrage abgelehnt.")
        return "".join(b.get("text", "") for b in r.get("content", []) if b.get("type") == "text")
    # OpenAI und alles, was dieselbe Schnittstelle spricht
    content = [{"type": "text", "text": "Steps:\n" + steps_text}]
    for n, b64 in images:
        content += [{"type": "text", "text": f"Screenshot of step {n}:"},
                    {"type": "image_url", "image_url": {"url": "data:image/jpeg;base64," + b64}}]
    body = {"model": model, "messages": [{"role": "system", "content": instructions},
                                         {"role": "user", "content": content}]}
    if provider == "openai":
        body["response_format"] = {"type": "json_object"}
    r = _post(f"{url}/chat/completions", {"Authorization": f"Bearer {key}"} if key else {}, body)
    try:
        return r["choices"][0]["message"]["content"] or ""
    except (KeyError, IndexError, TypeError):
        raise AiError("Die Antwort des Anbieters war leer.")


def parse(answer):
    """JSON aus der Antwort holen – auch wenn das Modell es in ```json … ``` verpackt."""
    m = re.search(r"\{.*\}", answer or "", re.S)
    try:
        data = json.loads(m.group(0)) if m else None
    except ValueError:
        data = None
    if not isinstance(data, dict):
        raise AiError("Die Antwort der KI war kein gültiges JSON.")
    return data


def suggestions(data, numbered):
    """Antwort der KI in Vorschläge für konkrete Schritte übersetzen; Unsinn wird verworfen.
    Gibt [(Schritt, Feld, Wert)] zurück, Feld ∈ suspect, ai_merge, ai_text."""
    out, merged = [], set()
    clean = lambda t: re.sub(r"\s+", " ", str(t or "")).strip()[:300]
    for g in data.get("merge") or []:
        try:
            nums = sorted({int(x) for x in g.get("steps") or []})
        except (TypeError, ValueError, AttributeError):
            continue
        text = clean(g.get("text"))
        if len(nums) < 2 or not text or nums != list(range(nums[0], nums[-1] + 1)) \
                or not all(n in numbered for n in nums) or merged & set(nums):
            continue
        merged |= set(nums)
        out.append((numbered[nums[0]], "ai_merge", {"count": len(nums), "text": text,
                                                    "ids": [id(numbered[n]) for n in nums]}))
    for u in data.get("unnecessary") or []:
        try:
            s = numbered.get(int(u.get("step")))
        except (TypeError, ValueError, AttributeError):
            continue
        if s is not None and not s.get("suspect") and id(s) not in {id(numbered[n]) for n in merged}:
            out.append((s, "suspect", clean(u.get("reason")) or "–"))
    frames = getattr(numbered, "frames", {})
    for h in data.get("tools") or []:
        try:
            n = int(h.get("step"))
            kind = h.get("tool")
            w, hh, off = frames[n]
            px = lambda x, y: [round(min(max(float(x), 0), 1000) / 1000 * w + off[0]),
                               round(min(max(float(y), 0), 1000) / 1000 * hh + off[1])]
            hint = {"t": kind, "src": "ai", "why": clean(h.get("reason"))[:120]}
            if kind == "redact":
                a, b = px(*h["box"][:2]), px(*h["box"][2:4])
                hint["box"] = [min(a[0], b[0]), min(a[1], b[1]), max(a[0], b[0]), max(a[1], b[1])]
                if hint["box"][2] - hint["box"][0] < 4 or hint["box"][3] - hint["box"][1] < 4:
                    continue
            elif kind in ("loupe", "text"):
                hint["pt"] = px(h["x"], h["y"])
                if kind == "text":
                    hint["text"] = clean(h.get("text"))[:40]
                    if not hint["text"]:
                        continue
            elif kind == "arrow":
                tip = px(h["x"], h["y"])
                hint["p2"], hint["p1"] = tip, [max(0, tip[0] - round(w * 0.08)), max(0, tip[1] - round(hh * 0.08))]
            else:
                continue
        except (KeyError, TypeError, ValueError, AttributeError, IndexError):
            continue
        out.append((numbered[n], "hint", hint))
    for t in data.get("texts") or []:
        try:
            n = int(t.get("step"))
        except (TypeError, ValueError, AttributeError):
            continue
        s, text = numbered.get(n), clean(t.get("text"))
        if s is not None and text and not s.get("custom") and text != getattr(numbered, "desc", {}).get(n):
            out.append((s, "ai_text", text))
    return out


def review(settings, steps, lang, tone, describe, picture, log=None):
    """Ganze Prüfung: Anfrage stellen und Vorschläge liefern (siehe suggestions)."""
    cfg = config(settings)
    if not cfg:
        raise AiError("Keine KI eingerichtet. Anbieter und Schlüssel stehen in den Einstellungen.")
    instructions, text, images, numbered = payload(steps, lang, tone, describe, picture)
    if not numbered:
        return []
    answer = ask(cfg, instructions, text, images)
    if log:
        log(f"KI ({cfg[0]}, {cfg[1]}): {len(numbered)} Schritte, {len(images)} Bilder gesendet. Antwort: {answer[:4000]}")
    return suggestions(parse(answer), numbered)


def test_connection(settings):
    """Kurze Probeanfrage ohne Bilder. Gibt None zurück oder wirft AiError."""
    cfg = config(settings)
    if not cfg:
        raise AiError("Bitte Anbieter, Modell und Schlüssel eintragen.")
    parse(ask(cfg, 'Answer with JSON only: {"ok": true}', "(none)", []))
