from pathlib import Path
import base64
import json
import sys
import zlib

SOURCE = Path(__file__).resolve().parent
root = SOURCE / "dist"
config = json.loads((root / "asset_config.json").read_text(encoding="utf-8"))
for item in config["layouts"]:
    item["data"] = base64.b64encode((root / item["file"]).read_bytes()).decode("ascii")
config["workbook"] = base64.b64encode((root / "ventilation-batch.xlsx").read_bytes()).decode("ascii")
config["quickWorkbook"] = base64.b64encode((root / "ventilation-quick.xlsx").read_bytes()).decode("ascii")


def script(source):
    return "<script>\n" + source.replace("</script", "<\\/script") + "\n</script>"


def embedded_data(identifier, payload):
    encoded = base64.b64encode(zlib.compress(payload, level=9)).decode("ascii")
    return f'<script type="application/octet-stream" id="{identifier}">{encoded}</script>'


def scheme_components():
    pdf_package = (SOURCE / "node_modules/pdfjs-dist")
    resources = {
        "cMapUrl": sorted((pdf_package / "cmaps").glob("*.bcmap")),
        "standardFontDataUrl": sorted(
            path for path in (pdf_package / "standard_fonts").iterdir()
            if path.suffix in {".ttf", ".pfb"}
        ),
        "wasmUrl": [pdf_package / "wasm" / name for name in ("openjpeg.wasm", "jbig2.wasm")],
    }
    data = {
        kind: {path.name: base64.b64encode(path.read_bytes()).decode("ascii") for path in files}
        for kind, files in resources.items()
    }
    licenses = [
        pdf_package / "LICENSE",
        *sorted((pdf_package / "cmaps").glob("LICENSE*")),
        *sorted((pdf_package / "standard_fonts").glob("LICENSE*")),
        *sorted((pdf_package / "wasm").glob("LICENSE*JBIG2")),
        *sorted((pdf_package / "wasm").glob("LICENSE*OPENJPEG")),
    ]
    notices = "\n\n".join(f"{path.relative_to(pdf_package)}\n{path.read_text(encoding='utf-8')}" for path in licenses)
    scheme_script = (SOURCE / "scheme-files.js").read_text(encoding="utf-8")
    return "\n".join([
        embedded_data("pto-pdf-main", (pdf_package / "build/pdf.min.mjs").read_bytes()),
        embedded_data("pto-pdf-worker", (pdf_package / "build/pdf.worker.min.mjs").read_bytes()),
        embedded_data("pto-pdf-resources", json.dumps(data, separators=(",", ":")).encode("utf-8")),
        script("/* PDF.js and embedded resources\n" + notices.replace("*/", "* /") + "\n*/\n" + scheme_script),
    ])


packages = [
    "pizzip/dist/pizzip.min.js", "docxtemplater/build/docxtemplater.min.js",
    "exceljs/dist/exceljs.min.js", "jszip/dist/jszip.min.js",
    "docx-preview/dist/docx-preview.min.js",
]
libraries = []
for name in packages:
    dependency = (SOURCE / "node_modules") / name
    code = dependency.read_text(encoding="utf-8")
    code = "\n".join(line for line in code.splitlines() if not line.startswith("//# sourceMappingURL="))
    license_path = next(iter(dependency.parent.parent.glob("LICENSE*")), None)
    license_text = license_path.read_text(encoding="utf-8") if license_path else ""
    libraries.append(script("/* " + name + "\n" + license_text + "\n*/\n" + code))

assets = "const assets = " + json.dumps(config, ensure_ascii=False, separators=(",", ":")) + ";\n"
assets += "const assetBytes = base64 => Uint8Array.from(atob(base64), character => character.charCodeAt(0));\n"
app = (SOURCE / "app.html").read_text(encoding="utf-8")
style = (SOURCE / "app.css").read_text(encoding="utf-8")
font_license = (SOURCE / "fonts/roboto-license.txt").read_text(encoding="utf-8")
fonts = ["/* " + font_license + " */"]
for weight, name in [(400, "regular"), (700, "bold")]:
    contents = base64.b64encode((SOURCE / "fonts" / ("roboto-" + name + ".ttf")).read_bytes()).decode("ascii")
    fonts.append('@font-face { font-family: Roboto; font-weight: ' + str(weight) +
                 '; font-display: swap; src: url("data:font/ttf;base64,' + contents + '") format("truetype"); }')
style = style.replace("/* ROBOTO_FONTS */", "\n".join(fonts))
components = {
    "APP_STYLE": "<style>\n" + style + "</style>",
    "WORD_LIBRARIES": "\n".join(libraries),
    "SCHEME_FILES": scheme_components(),
    "ASSET_DATA": script(assets),
}
modules = {
    "FLOW_CALCULATION": "flow-calculation.js",
    "PASSPORT_MODEL": "passport-model.js",
    "APP_MAIN": "app-main.js",
    "SCHEME_WORD": "scheme-word.js",
    "WORD_APP": "word-app.js",
    "PRINT_APP": "print-app.js",
    "WORKBOOK_IMPORT": "workbook-import.js",
    "SCHEME_BATCH": "scheme-batch.js",
    "BATCH_APP": "batch-app.js",
}
for name, filename in modules.items():
    components[name] = script((SOURCE / filename).read_text(encoding="utf-8"))
for name, contents in components.items():
    marker = f"<!-- {name} -->"
    if app.count(marker) != 1:
        raise ValueError(f"Expected one {marker} in app.html")
    app = app.replace(marker, contents)
output = Path(sys.argv[1]) if len(sys.argv) > 1 else root / "ventilation-passport.html"
output.write_text(app, encoding="utf-8")
