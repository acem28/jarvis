"""Jarvis voice tool: turns a voice note into text, on this laptop (no audio leaves the PC).

Usage: py %USERPROFILE%\\Jarvis\\tools\\jarvis_voice.py FILE
Prints {"ok": true, "text": "...", "seconds": 12.3}. English only (model small.en, CPU).
The model (~480 MB) downloads once on first use, then works offline.
"""
import json
import sys
import time

# Words Whisper would otherwise mishear on site; nudges spelling, never adds content.
HINT = ("Construction site notes. Cement bags, rebar, scaffolding couples, concrete pump, formwork, "
        "lek, ALL, euro, EUR, Vila 4, Kamez, Test Site, day rate, advance, paid, invoice.")


def main():
    if len(sys.argv) != 2:
        print(json.dumps({"ok": False, "error": "Usage: jarvis_voice.py FILE"}))
        sys.exit(1)
    from faster_whisper import WhisperModel
    t0 = time.time()
    try:
        model = WhisperModel("small.en", device="cpu", compute_type="int8")
        segments, info = model.transcribe(sys.argv[1], language="en", vad_filter=True, initial_prompt=HINT)
        text = " ".join(s.text.strip() for s in segments).strip()
    except Exception as ex:
        print(json.dumps({"ok": False, "error": f"Could not transcribe: {ex}"}))
        sys.exit(1)
    print(json.dumps({"ok": True, "text": text, "audio_seconds": round(info.duration, 1),
                      "took_seconds": round(time.time() - t0, 1)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
