"""يضيف ضبط TESSDATA_PREFIX إلى Convert_PDF.py تلقائياً (آمن للتشغيل أكثر من مرة)."""
import io

P = "Convert_PDF.py"
src = io.open(P, encoding="utf-8").read()

if "TESSDATA_PREFIX" in src:
    print("already patched")
else:
    marker = '    resolved_lang = resolve_lang(lang, tools["tesseract"])'
    add = (
        '    _td = os.path.join(resource_base_dir(), "Tesseract-OCR", "tessdata")\n'
        '    if os.path.isdir(_td):\n'
        '        os.environ["TESSDATA_PREFIX"] = _td\n'
    )
    assert marker in src, "marker not found"
    io.open(P, "w", encoding="utf-8").write(src.replace(marker, add + marker, 1))
    print("patched")
