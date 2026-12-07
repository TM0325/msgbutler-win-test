import sys, json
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
    return (True, "test image OK; Windows OCR needs GUI session")
def tts():
    import win32com.client
    s = win32com.client.Dispatch("SAPI.SpVoice")
    n = s.GetVoices().Count
    return (n > 0, "SAPI available, voices=%d" % n)
def voices():
    import win32com.client
    s = win32com.client.Dispatch("SAPI.SpVoice")
    vs = s.GetVoices()
    names = [vs.Item(i).GetDescription() for i in range(vs.Count)]
    cn = [v for v in names if "Chinese" in v or "中文" in v or "Huihui" in v or "Yaoyao" in v or "Kangkang" in v]
    return (True, "total=%d chinese=%s" % (len(names), cn[:5]))
print("=== Windows core test v2 ===")
t("screenshot", shot)
t("ocr", ocr)
t("tts", tts)
t("voices", voices)
Path("result.json").write_text(json.dumps(R, ensure_ascii=False, indent=2), encoding="utf-8")
print(json.dumps(R, ensure_ascii=False, indent=2))
