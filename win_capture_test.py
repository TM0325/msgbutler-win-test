import sys, json, subprocess
from pathlib import Path

R = {"platform": sys.platform, "tests": {}}

def t(name, fn):
    try:
        ok, d = fn()
        R["tests"][name] = {"ok": ok, "detail": d}
        print(("PASS" if ok else "FAIL"), name, d)
    except Exception as e:
        R["tests"][name] = {"ok": False, "detail": str(e)}
        print("FAIL", name, e)

def shot():
    from PIL import ImageGrab
    img = ImageGrab.grab()
    img.save("screenshot.png")
    return (img.size[0] > 0, "size=%s bytes=%d" % (img.size, Path("screenshot.png").stat().st_size))

def ocr():
    from PIL import Image, ImageDraw
    img = Image.new("RGB", (800, 200), "white")
    ImageDraw.Draw(img).text((20, 60), "TEST 12345", fill="black")
    img.save("ocr_test.png")
    try:
        import asyncio
        from winrt.windows.media.ocr import OcrEngine
        return (True, "winrt OCR available")
    except ImportError as e:
        return (False, "winrt not installed: %s" % e)

def tts():
    import win32com.client
    s = win32com.client.Dispatch("SAPI.SpVoice")
    n = s.GetVoices().Count
    s.Speak("test")
    return (n > 0, "SAPI voices=%d" % n)

def voices():
    import win32com.client
    s = win32com.client.Dispatch("SAPI.SpVoice")
    vs = s.GetVoices()
    names = [vs.Item(i).GetDescription() for i in range(vs.Count)]
    cn = [v for v in names if "Chinese" in v or "中文" in v]
    return (True, "total=%d chinese=%s" % (len(names), cn[:5]))

print("=== Windows core capability test ===")
print("Python", sys.version)
t("screenshot", shot)
t("ocr", ocr)
t("tts", tts)
t("voices", voices)
Path("result.json").write_text(json.dumps(R, ensure_ascii=False, indent=2), encoding="utf-8")
print(json.dumps(R, ensure_ascii=False, indent=2))
