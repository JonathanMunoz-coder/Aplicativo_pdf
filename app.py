import io, os, re, json, socket, zipfile, difflib, ipaddress, subprocess, tempfile, collections
from pathlib import Path
from urllib.parse import urlparse
import pymupdf as fitz
from flask import Flask, request, send_file, jsonify, Response

app = Flask(__name__, static_folder=None)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024
TOOLS = {}
IMG = ".jpg,.jpeg,.png,.webp,.bmp,.tif,.tiff"

def tool(id, group, name, fields=(), accept=".pdf", multi=False, chain=False):
    def add(fn):
        TOOLS[id] = dict(fn=fn, group=group, name=name, fields=list(fields), accept=accept, multi=multi, chain=chain)
        return fn
    return add

def one(files, exts=(".pdf",)):
    for f in files:
        if f.suffix in exts: return f
    raise ValueError("Falta un archivo " + " o ".join(exts))

def doc(files):
    d = fitz.open(one(files))
    if d.needs_pass: raise ValueError("El PDF tiene contraseña. Use primero Desbloquear.")
    return d

def save(d, t, **kw):
    out = t / f"r{len(list(t.iterdir()))}.pdf"
    d.save(out, **{"garbage": 3, "deflate": True, **kw})
    return out

def text_out(t, s, name="resultado.txt"):
    (t / name).write_text(s, encoding="utf-8")
    return t / name

def zipped(t, items):
    out = t / "resultado.zip"
    with zipfile.ZipFile(out, "w") as z:
        for name, data in items: z.writestr(name, data)
    return out

def pages(spec, n):
    if not spec.strip(): return list(range(n))
    res = []
    for part in spec.split(","):
        m = re.fullmatch(r"\s*(\d+)(?:\s*-\s*(\d+))?\s*", part)
        if not m: raise ValueError("Páginas no válidas. Ejemplo: 1-3,5")
        a, b = int(m[1]), int(m[2] or m[1])
        if not (1 <= a <= n and 1 <= b <= n): raise ValueError(f"El PDF tiene {n} páginas.")
        res += range(a - 1, b, 1) if a <= b else range(a - 1, b - 2, -1)
    return res

def run(*cmd):
    r = subprocess.run([str(c) for c in cmd], capture_output=True, timeout=300)
    if r.returncode: raise ValueError(f"{cmd[0]} falló: {r.stderr.decode(errors='replace')[-300:]}")

def fulltext(d):
    s = "\n".join(p.get_text() for p in d)
    if not s.strip(): raise ValueError("No hay texto. Aplique OCR primero.")
    return s

PG = ["pages", "Páginas (ej. 1-3,5; vacío = todas)", "text", ""]
G1, G2, G3, G4, G5, G6 = "Organizar", "Optimizar", "Convertir", "Editar", "Proteger y firmar", "Procesar"

@tool("merge", G1, "Unir PDF", multi=True)
def merge(f, p, t):
    out = fitz.open()
    for x in f: out.insert_pdf(doc([x]))
    return save(out, t)

@tool("split", G1, "Dividir PDF", [["ranges", "Un archivo por rango, separados por ; (vacío = por página)", "text", ""]])
def split(f, p, t):
    d = doc(f); items = []
    ranges = p["ranges"].split(";") if p["ranges"].strip() else map(str, range(1, len(d) + 1))
    for i, r in enumerate(ranges, 1):
        out = fitz.open()
        for n in pages(r, len(d)): out.insert_pdf(d, from_page=n, to_page=n)
        items.append((f"parte_{i}.pdf", out.tobytes(garbage=3)))
    return zipped(t, items)

@tool("select", G1, "Reordenar o extraer páginas", [["pages", "Orden final (ej. 3,1,2 o 2-5)", "text", ""]], chain=True)
def select(f, p, t):
    d = doc(f); d.select(pages(p["pages"], len(d))); return save(d, t)

@tool("delete", G1, "Eliminar páginas", [["pages", "Páginas a eliminar", "text", ""]], chain=True)
def delete(f, p, t):
    d = doc(f)
    if not p["pages"].strip(): raise ValueError("Indique qué páginas eliminar.")
    drop = set(pages(p["pages"], len(d))); keep = [i for i in range(len(d)) if i not in drop]
    if not keep: raise ValueError("No puede eliminar todas las páginas.")
    d.select(keep); return save(d, t)

@tool("rotate", G1, "Girar", [["angle", "Grados", "select", ["90", "180", "270"]], PG], chain=True)
def rotate(f, p, t):
    d = doc(f)
    for n in pages(p["pages"], len(d)): d[n].set_rotation((d[n].rotation + int(p["angle"])) % 360)
    return save(d, t)

@tool("crop", G1, "Recortar", [["margin", "Margen a recortar (%)", "number", "5"], PG], chain=True)
def crop(f, p, t):
    d = doc(f); m = float(p["margin"]) / 100
    if not 0 <= m < .5: raise ValueError("El margen debe estar entre 0 y 49.")
    for n in pages(p["pages"], len(d)):
        r = d[n].cropbox; dx, dy = r.width * m, r.height * m
        d[n].set_cropbox(fitz.Rect(r.x0 + dx, r.y0 + dy, r.x1 - dx, r.y1 - dy))
    return save(d, t)

@tool("compress", G2, "Comprimir", [["q", "Calidad de imagen", "select", ["75", "50", "90"]]], chain=True)
def compress(f, p, t):
    d = doc(f); d.rewrite_images(dpi_threshold=200, dpi_target=150, quality=int(p["q"]))
    out = save(d, t, garbage=4, clean=True)
    return out if out.stat().st_size < one(f).stat().st_size else one(f)

@tool("repair", G2, "Reparar", chain=True)
def repair(f, p, t):
    import pikepdf
    with pikepdf.open(one(f)) as d: d.save(t / "reparado.pdf")
    return t / "reparado.pdf"

@tool("toword", G3, "PDF a Word")
def toword(f, p, t):
    from pdf2docx import Converter
    doc(f); c = Converter(str(one(f))); c.convert(str(t / "resultado.docx")); c.close()
    return t / "resultado.docx"

@tool("toexcel", G3, "PDF a Excel (tablas)")
def toexcel(f, p, t):
    from openpyxl import Workbook
    wb = Workbook(); wb.remove(wb.active)
    for page in doc(f):
        for tb in page.find_tables().tables:
            ws = wb.create_sheet(f"P{page.number+1}_{len(wb.sheetnames)+1}")
            for row in tb.extract():
                ws.append([v or "" for v in row])
                for c in ws[ws.max_row]: c.data_type = "s"  # evita inyección de fórmulas
    if not wb.sheetnames: raise ValueError("No se detectaron tablas. Si es un escaneo, aplique OCR.")
    wb.save(t / "resultado.xlsx"); return t / "resultado.xlsx"

@tool("toppt", G3, "PDF a PowerPoint (diapositivas como imagen)")
def toppt(f, p, t):
    from pptx import Presentation
    d = doc(f); pr = Presentation()
    pr.slide_width, pr.slide_height = int(d[0].rect.width * 12700), int(d[0].rect.height * 12700)
    for page in d:
        img = io.BytesIO(page.get_pixmap(dpi=144).tobytes("png"))
        r = page.rect; k = min(pr.slide_width / r.width, pr.slide_height / r.height)
        w, h = int(r.width * k), int(r.height * k)
        pr.slides.add_slide(pr.slide_layouts[6]).shapes.add_picture(img, (pr.slide_width - w) // 2, (pr.slide_height - h) // 2, w, h)
    pr.save(t / "resultado.pptx"); return t / "resultado.pptx"

@tool("tojpg", G3, "PDF a JPG", [PG])
def tojpg(f, p, t):
    d = doc(f)
    return zipped(t, [(f"pagina_{n+1}.jpg", d[n].get_pixmap(dpi=150).tobytes("jpg")) for n in pages(p["pages"], len(d))])

@tool("tomd", G3, "PDF a Markdown")
def tomd(f, p, t):
    import pymupdf4llm
    return text_out(t, pymupdf4llm.to_markdown(doc(f)), "resultado.md")

@tool("office", G3, "Word, Excel o PowerPoint a PDF", accept=".doc,.docx,.xls,.xlsx,.ppt,.pptx,.odt,.ods,.odp")
def office(f, p, t):
    x = one(f, tuple(TOOLS["office"]["accept"].split(",")))
    run("soffice", f"-env:UserInstallation={(t / 'lo').as_uri()}", "--headless", "--convert-to", "pdf", "--outdir", t, x)
    return x.with_suffix(".pdf")

@tool("img2pdf", G3, "Imágenes o escaneo a PDF", accept=IMG, multi=True)
def img2pdf(f, p, t):
    from PIL import Image, ImageOps
    imgs = [ImageOps.exif_transpose(Image.open(x)).convert("RGB") for x in f]
    imgs[0].save(t / "resultado.pdf", save_all=True, append_images=imgs[1:], resolution=150)
    return t / "resultado.pdf"

def public_url(u):
    q = urlparse(u)
    try:
        return q.scheme in ("http", "https") and all(ipaddress.ip_address(a[4][0]).is_global for a in socket.getaddrinfo(q.hostname, None))
    except Exception: return False

@tool("web", G3, "Página web a PDF", [["url", "Dirección https://", "text", ""]], accept="")
def web(f, p, t):
    from playwright.sync_api import sync_playwright
    if not public_url(p["url"]): raise ValueError("Use una dirección web pública (http o https).")
    with sync_playwright() as pw:
        b = pw.chromium.launch(); pg = b.new_page(java_script_enabled=False, service_workers="block")
        pg.route("**/*", lambda r: r.continue_() if public_url(r.request.url) else r.abort())
        pg.goto(p["url"], timeout=60000); pg.pdf(path=str(t / "web.pdf"), format="A4", print_background=True); b.close()
    return t / "web.pdf"

def ocrmy(f, t, *args):
    doc(f); run("ocrmypdf", "--skip-text", *args, one(f), t / "ocr.pdf"); return t / "ocr.pdf"

@tool("pdfa", G3, "PDF a PDF/A", chain=True)
def pdfa(f, p, t): return ocrmy(f, t, "--output-type", "pdfa-2", "--tesseract-timeout", "0")

@tool("ocr", G6, "OCR (hacer buscable)", [["lang", "Idioma", "select", ["spa", "eng", "spa+eng"]]], chain=True)
def ocr(f, p, t):
    if p["lang"] not in ("spa", "eng", "spa+eng"): raise ValueError("Idioma no válido.")
    return ocrmy(f, t, "-l", p["lang"])

@tool("edit", G4, "Añadir texto, imagen, forma o anotación (y firma visual)",
      [["kind", "Elemento", "select", ["texto", "imagen", "rectángulo", "elipse", "línea", "resaltar", "nota"]],
       ["text", "Texto (o texto a resaltar)", "text", ""], ["page", "Página", "number", "1"],
       ["x", "Desde la izquierda (%)", "number", "10"], ["y", "Desde arriba (%)", "number", "10"],
       ["w", "Ancho (%)", "number", "30"], ["h", "Alto (%)", "number", "10"]], accept=".pdf," + IMG, multi=True)
def edit(f, p, t):
    d = doc(f); page = d[pages(p["page"], len(d))[0]]
    W, H = page.rect.width, page.rect.height
    x, y, w, h = (float(p[k]) / 100 for k in "xywh")
    view = fitz.Rect(x * W, y * H, (x + w) * W, (y + h) * H); r = view * page.derotation_matrix; k = p["kind"]
    if k == "texto":
        if page.insert_textbox(r, p["text"], fontsize=12, rotate=page.rotation) < 0: raise ValueError("El texto no cabe: aumente ancho o alto.")
    elif k == "imagen": page.insert_image(r, filename=str(one(f, tuple(IMG.split(",")))), rotate=page.rotation)
    elif k == "rectángulo": page.draw_rect(r, color=(1, 0, 0))
    elif k == "elipse": page.draw_oval(r, color=(1, 0, 0))
    elif k == "línea": page.draw_line(view.tl * page.derotation_matrix, view.br * page.derotation_matrix, color=(1, 0, 0))
    elif k == "nota": page.add_text_annot(r.tl, p["text"])
    else:
        hits = page.search_for(p["text"])
        if not hits: raise ValueError("No se encontró ese texto en la página.")
        page.add_highlight_annot(hits)
    return save(d, t)

@tool("numbers", G4, "Números de página", [["start", "Empezar en", "number", "1"]], chain=True)
def numbers(f, p, t):
    d = doc(f)
    for i, pg in enumerate(d):
        pos = fitz.Point(pg.rect.width / 2, pg.rect.height - 20) * pg.derotation_matrix
        pg.insert_text(pos, str(int(p["start"]) + i), fontsize=11, rotate=pg.rotation)
    return save(d, t)

@tool("watermark", G4, "Marca de agua", [["text", "Texto", "text", "BORRADOR"]], chain=True)
def watermark(f, p, t):
    d = doc(f)
    for pg in d:
        c = fitz.Point(pg.rect.width / 2, pg.rect.height / 2) * pg.derotation_matrix
        start = c - (fitz.get_text_length(p["text"], fontsize=48) / 2, 0)
        pg.insert_text(start, p["text"], fontsize=48, color=(.5, .5, .5), fill_opacity=.35, morph=(c, fitz.Matrix(45 + pg.rotation)))
    return save(d, t)

PW = ["password", "Contraseña", "password", ""]

@tool("protect", G5, "Proteger con contraseña", [PW])
def protect(f, p, t):
    if len(p["password"]) < 8: raise ValueError("Use al menos 8 caracteres.")
    return save(doc(f), t, encryption=fitz.PDF_ENCRYPT_AES_256, user_pw=p["password"], owner_pw=p["password"])

@tool("unlock", G5, "Desbloquear (con su contraseña)", [PW])
def unlock(f, p, t):
    d = fitz.open(one(f))
    if d.needs_pass and not d.authenticate(p["password"]): raise ValueError("Contraseña incorrecta.")
    return save(d, t, encryption=fitz.PDF_ENCRYPT_NONE)

@tool("redact", G5, "Redactar información sensible", [["terms", "Textos a borrar, separados por ;", "text", ""]], chain=True)
def redact(f, p, t):
    d = doc(f); terms = [s.strip() for s in p["terms"].split(";") if s.strip()]; found = set()
    for pg in d:
        for s in terms:
            for r in pg.search_for(s): pg.add_redact_annot(r, fill=(0, 0, 0)); found.add(s)
        pg.apply_redactions()
    missing = [s for s in terms if s not in found]
    if not terms or missing: raise ValueError("No se encontró: " + ", ".join(missing or ["(nada indicado)"]) + ". No se generó el archivo.")
    d.scrub(); d.set_toc([])
    return save(d, t, garbage=4)

@tool("sign", G5, "Firma digital con certificado (.p12)", [PW], accept=".pdf,.p12,.pfx")
def sign(f, p, t):
    from pyhanko.sign import signers
    from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
    s = signers.SimpleSigner.load_pkcs12(str(one(f, (".p12", ".pfx"))), passphrase=p["password"].encode())
    if s is None: raise ValueError("Certificado o contraseña no válidos.")
    with open(one(f), "rb") as src, open(t / "firmado.pdf", "wb") as out:
        signers.sign_pdf(IncrementalPdfFileWriter(src), signers.PdfSignatureMetadata(field_name="Firma"), signer=s, output=out)
    return t / "firmado.pdf"

@tool("forms", G5, "Rellenar formulario", [["data", 'JSON {"campo":"valor"}; vacío = ver campos', "text", ""], ["flat", "Aplanar", "select", ["no", "sí"]]])
def forms(f, p, t):
    d = doc(f); data = json.loads(p["data"]) if p["data"].strip() else None; names = {}
    for pg in d:
        for w in pg.widgets():
            names[w.field_name] = w.field_value
            if data and w.field_name in data: w.field_value = data[w.field_name]; w.update()
    if not names: raise ValueError("Este PDF no tiene campos de formulario.")
    if data is None: return text_out(t, json.dumps(names, ensure_ascii=False, indent=2), "campos.json")
    if set(data) - set(names): raise ValueError("Campos inexistentes: " + ", ".join(set(data) - set(names)))
    if p["flat"] == "sí": d.bake()
    return save(d, t)

@tool("compare", G6, "Comparar texto (elija 2 PDF)", multi=True)
def compare(f, p, t):
    if len(f) != 2: raise ValueError("Elija exactamente dos PDF.")
    a, b = (fulltext(doc([x])).splitlines() for x in f)
    return text_out(t, difflib.HtmlDiff(wrapcolumn=70).make_file(a, b, "Original", "Nuevo", context=True), "comparacion.html")

@tool("extract", G6, "Extraer texto e imágenes")
def extract(f, p, t):
    d = doc(f); items = [("texto.txt", "\n".join(pg.get_text() for pg in d))]
    for x in {i[0] for pg in d for i in pg.get_images()}:
        im = d.extract_image(x); items.append((f"imagen_{x}.{im['ext']}", im["image"]))
    return zipped(t, items)

@tool("summary", G6, "Resumir (selecciona frases clave, sin IA)", [["n", "Número de frases", "number", "7"]])
def summary(f, p, t):
    s = [x.strip() for x in re.split(r"(?<=[.!?])\s+", " ".join(fulltext(doc(f)).split()))]
    words = lambda x: re.findall(r"\w{4,}", x.lower()); freq = collections.Counter(words(" ".join(s)))
    best = sorted(range(len(s)), key=lambda i: -sum(freq[w] for w in words(s[i])) / (len(words(s[i])) + 5))[:max(1, int(p["n"]))]
    return text_out(t, "\n\n".join(s[i] for i in sorted(best)), "resumen.txt")

@tool("translate", G6, "Traducir (resultado en texto)", [["src", "De", "select", ["en", "es", "fr", "pt"]], ["dst", "A", "select", ["es", "en", "fr", "pt"]]])
def translate(f, p, t):
    from argostranslate import translate as tr
    L = {l.code: l for l in tr.get_installed_languages()}
    m = L[p["src"]].get_translation(L[p["dst"]]) if p["src"] in L and p["dst"] in L else None
    if not m: raise ValueError("Instale ese par de idiomas (ver README).")
    return text_out(t, m.translate(fulltext(doc(f))), "traduccion.txt")

@app.before_request
def auth():
    pw = os.getenv("APP_PASS")
    if pw and (not request.authorization or request.authorization.password != pw):
        return Response("Acceso restringido", 401, {"WWW-Authenticate": "Basic"})

@app.get("/")
def index(): return send_file(Path(__file__).with_name("index.html"))

@app.get("/tools")
def tools(): return jsonify([{"id": k, **{a: b for a, b in v.items() if a != "fn"}} for k, v in TOOLS.items()])

@app.post("/run")
def process():
    if request.headers.get("X-App") != "1": return "Solicitud no permitida", 403
    try:
        with tempfile.TemporaryDirectory() as tmp:  # se borra siempre al terminar
            t = Path(tmp); files = []
            for i, u in enumerate(request.files.getlist("f")):
                files.append(t / f"in{i}{Path(u.filename).suffix.lower()}"); u.save(files[-1])
            steps = json.loads(request.form["steps"])
            if not steps: raise ValueError("Añada al menos un paso.")
            if len(steps) > 1 and not all(TOOLS[s["id"]]["chain"] for s in steps): raise ValueError("Paso no válido en un flujo.")
            for n, s in enumerate(steps, 1):
                tl = TOOLS[s["id"]]
                if tl["accept"] and not files: raise ValueError("Elija un archivo.")
                params = {x[0]: str(s["params"].get(x[0], "")) for x in tl["fields"]}
                try: out = tl["fn"](files, params, t)
                except ValueError as e: raise ValueError(f"Paso {n}: {e}" if len(steps) > 1 else str(e))
                files = [out]
            return send_file(io.BytesIO(out.read_bytes()), as_attachment=True, download_name="resultado" + out.suffix)
    except ValueError as e: return str(e), 400
    except (FileNotFoundError, ImportError) as e: return f"Falta un componente en el servidor: {e}", 500
    except subprocess.TimeoutExpired: return "La operación tardó demasiado.", 500
    except Exception:
        app.logger.exception("error")
        return "No se pudo procesar. Compruebe que el archivo no esté dañado (pruebe Reparar).", 500

@app.errorhandler(413)
def big(e): return "Los archivos superan 100 MB.", 413

if __name__ == "__main__":
    host = os.getenv("APP_HOST", "127.0.0.1")
    local = host == "127.0.0.1"
    if local: app.config["TRUSTED_HOSTS"] = ["127.0.0.1", "localhost"]
    elif len(os.getenv("APP_PASS", "")) < 12: raise SystemExit("Para usar la red defina APP_PASS (12+ caracteres).")
    app.run(host, 8000, ssl_context=None if local else "adhoc")
