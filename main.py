import os
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Optional

import fitz  # PyMuPDF
import httpx
import markdown as md_lib
import openpyxl
import pdfplumber
from docx import Document as DocxDoc
from fastapi import FastAPI, File, Form, Header, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from pdf2docx import Converter as Pdf2DocxConverter
from PIL import Image
from pptx import Presentation
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.sign import signers
from weasyprint import HTML

app = FastAPI(title="Ali Office Pro PDF Engine", version="2.0.0")
API_KEY = os.getenv("ALI_API_KEY", "")


def check_key(x_api_key: Optional[str]):
    if API_KEY and x_api_key != API_KEY:
        raise HTTPException(status_code=401, detail="Invalid API Key")


def run_cmd(args: list[str], timeout: int = 180):
    proc = subprocess.run(args, capture_output=True, text=True, timeout=timeout)
    if proc.returncode != 0:
        raise HTTPException(status_code=500, detail=(proc.stderr or proc.stdout or "Conversion failed")[:600])
    return proc


def save_upload(up: UploadFile, directory: Path) -> Path:
    suffix = Path(up.filename or "input.bin").suffix or ".bin"
    dest = directory / f"input{suffix}"
    with dest.open("wb") as f:
        shutil.copyfileobj(up.file, f)
    return dest


@app.get("/health")
def health():
    return {
        "status": "ok",
        "libreoffice": bool(shutil.which("libreoffice")),
        "ghostscript": bool(shutil.which("gs")),
        "qpdf": bool(shutil.which("qpdf")),
        "ocrmypdf": bool(shutil.which("ocrmypdf")),
        "pdf2svg": bool(shutil.which("pdf2svg")),
        "xpstopdf": bool(shutil.which("xpstopdf")),
        "dwg2dxf": bool(shutil.which("dwg2dxf")),
        "dxf2dwg": bool(shutil.which("dxf2dwg")),
    }


@app.post("/convert/to-pdf")
async def to_pdf(file: UploadFile = File(...), x_api_key: Optional[str] = Header(None)):
    check_key(x_api_key)
    tmp = Path(tempfile.mkdtemp())
    try:
        src = save_upload(file, tmp)
        ext = src.suffix.lower()
        out = tmp / "output.pdf"

        if ext in {".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".odt", ".ods", ".odp", ".rtf", ".txt", ".csv"}:
            run_cmd(["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(src)])
            out = tmp / "input.pdf"
        elif ext in {".html", ".htm"}:
            HTML(filename=str(src)).write_pdf(str(out))
        elif ext == ".md":
            html = md_lib.markdown(src.read_text(encoding="utf-8"), extensions=["tables", "fenced_code"])
            HTML(string=f"<html dir='auto'><body>{html}</body></html>").write_pdf(str(out))
        elif ext == ".svg":
            run_cmd(["inkscape", str(src), f"--export-filename={out}"])
        elif ext == ".xps":
            run_cmd(["xpstopdf", str(src), str(out)])
        elif ext in {".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif", ".gif", ".webp"}:
            Image.open(src).convert("RGB").save(out, "PDF", resolution=150.0)
        elif ext == ".dxf":
            import ezdxf
            import matplotlib.pyplot as plt
            from ezdxf.addons.drawing import Frontend, RenderContext
            from ezdxf.addons.drawing.matplotlib import MatplotlibBackend
            doc = ezdxf.readfile(str(src))
            fig = plt.figure()
            ax = fig.add_axes([0, 0, 1, 1])
            Frontend(RenderContext(doc), MatplotlibBackend(ax)).draw_layout(doc.modelspace(), finalize=True)
            fig.savefig(str(out), format="pdf")
            plt.close(fig)
        elif ext == ".dwg":
            if not shutil.which("dwg2dxf"):
                raise HTTPException(status_code=501, detail="dwg2dxf (LibreDWG) is not installed on this server image.")
            dxf = tmp / "conv.dxf"
            run_cmd(["dwg2dxf", str(src), "-o", str(dxf)])
            import ezdxf
            import matplotlib.pyplot as plt
            from ezdxf.addons.drawing import Frontend, RenderContext
            from ezdxf.addons.drawing.matplotlib import MatplotlibBackend
            doc = ezdxf.readfile(str(dxf))
            fig = plt.figure()
            ax = fig.add_axes([0, 0, 1, 1])
            Frontend(RenderContext(doc), MatplotlibBackend(ax)).draw_layout(doc.modelspace(), finalize=True)
            fig.savefig(str(out), format="pdf")
            plt.close(fig)
        else:
            raise HTTPException(status_code=400, detail=f"Unsupported extension: {ext}")

        return FileResponse(out, filename="converted.pdf", media_type="application/pdf")
    finally:
        pass


@app.post("/convert/url-to-pdf")
async def url_to_pdf(url: str = Form(...), x_api_key: Optional[str] = Header(None)):
    check_key(x_api_key)
    tmp = Path(tempfile.mkdtemp())
    out = tmp / "webpage.pdf"
    async with httpx.AsyncClient(follow_redirects=True, timeout=30) as client:
        r = await client.get(url)
        r.raise_for_status()
    HTML(string=r.text, base_url=url).write_pdf(str(out))
    return FileResponse(out, filename="webpage.pdf", media_type="application/pdf")


@app.post("/convert/pdf-to/{fmt}")
async def pdf_to_fmt(fmt: str, file: UploadFile = File(...), x_api_key: Optional[str] = Header(None)):
    check_key(x_api_key)
    fmt = fmt.lower()
    tmp = Path(tempfile.mkdtemp())
    src = save_upload(file, tmp)

    if fmt == "docx":
        out = tmp / "output.docx"
        cv = Pdf2DocxConverter(str(src))
        cv.convert(str(out))
        cv.close()
        return FileResponse(out, filename="output.docx")

    if fmt in {"doc", "odt", "rtf"}:
        docx_out = tmp / "output.docx"
        cv = Pdf2DocxConverter(str(src))
        cv.convert(str(docx_out))
        cv.close()
        run_cmd(["libreoffice", "--headless", "--convert-to", fmt, "--outdir", str(tmp), str(docx_out)])
        return FileResponse(tmp / f"output.{fmt}", filename=f"output.{fmt}")

    if fmt in {"xlsx", "xls", "ods", "csv"}:
        wb = openpyxl.Workbook()
        ws = wb.active
        with pdfplumber.open(src) as pdf:
            for p_idx, page in enumerate(pdf.pages):
                tables = page.extract_tables()
                if tables:
                    for tbl in tables:
                        for row in tbl:
                            ws.append([c or "" for c in row])
                else:
                    for line in (page.extract_text() or "").splitlines():
                        ws.append([line])
        xlsx_out = tmp / "output.xlsx"
        wb.save(xlsx_out)
        if fmt == "xlsx":
            return FileResponse(xlsx_out, filename="output.xlsx")
        run_cmd(["libreoffice", "--headless", "--convert-to", fmt, "--outdir", str(tmp), str(xlsx_out)])
        return FileResponse(tmp / f"output.{fmt}", filename=f"output.{fmt}")

    if fmt in {"pptx", "ppt", "odp"}:
        doc = fitz.open(src)
        prs = Presentation()
        prs.slide_width, prs.slide_height = 9144000, 5143500
        for i, page in enumerate(doc):
            img_path = tmp / f"s_{i}.png"
            page.get_pixmap(dpi=150).save(str(img_path))
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            slide.shapes.add_picture(str(img_path), 0, 0, width=prs.slide_width, height=prs.slide_height)
        pptx_out = tmp / "output.pptx"
        prs.save(pptx_out)
        if fmt == "pptx":
            return FileResponse(pptx_out, filename="output.pptx")
        run_cmd(["libreoffice", "--headless", "--convert-to", fmt, "--outdir", str(tmp), str(pptx_out)])
        return FileResponse(tmp / f"output.{fmt}", filename=f"output.{fmt}")

    if fmt == "svg":
        out_dir = tmp / "svgs"
        out_dir.mkdir()
        run_cmd(["pdf2svg", str(src), str(out_dir / "page_%d.svg"), "all"])
        z = tmp / "svgs.zip"
        with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
            for f in sorted(out_dir.glob("*.svg")):
                zf.write(f, f.name)
        return FileResponse(z, filename="pages_svg.zip")

    if fmt in {"jpg", "png", "bmp", "tiff", "gif"}:
        doc = fitz.open(src)
        out_dir = tmp / "imgs"
        out_dir.mkdir()
        frames = []
        for i, page in enumerate(doc):
            pix = page.get_pixmap(dpi=150)
            im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            if fmt == "gif":
                frames.append(im)
            else:
                im.save(out_dir / f"page_{i+1}.{fmt}")
        if fmt == "gif":
            gif_out = tmp / "output.gif"
            frames[0].save(gif_out, save_all=True, append_images=frames[1:], duration=900, loop=0)
            return FileResponse(gif_out, filename="output.gif")
        z = tmp / "images.zip"
        with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
            for f in sorted(out_dir.glob(f"*.{fmt}")):
                zf.write(f, f.name)
        return FileResponse(z, filename=f"images_{fmt}.zip")

    raise HTTPException(status_code=501, detail=f"Format '{fmt}' not enabled on this server image.")


@app.post("/pdf/pdfa")
async def to_pdfa(file: UploadFile = File(...), x_api_key: Optional[str] = Header(None)):
    check_key(x_api_key)
    tmp = Path(tempfile.mkdtemp())
    src, out = save_upload(file, tmp), tmp / "pdfa.pdf"
    run_cmd([
        "gs", "-dPDFA=2", "-dBATCH", "-dNOPAUSE", "-sColorConversionStrategy=UseDeviceIndependentColor",
        "-sDEVICE=pdfwrite", "-dPDFACompatibilityPolicy=1", f"-sOutputFile={out}", str(src)
    ])
    return FileResponse(out, filename="output_pdfa.pdf", media_type="application/pdf")


@app.post("/pdf/pdfx")
async def to_pdfx(file: UploadFile = File(...), x_api_key: Optional[str] = Header(None)):
    check_key(x_api_key)
    tmp = Path(tempfile.mkdtemp())
    src, out = save_upload(file, tmp), tmp / "pdfx.pdf"
    run_cmd([
        "gs", "-dPDFX", "-dBATCH", "-dNOPAUSE", "-sColorConversionStrategy=CMYK",
        "-sDEVICE=pdfwrite", f"-sOutputFile={out}", str(src)
    ])
    return FileResponse(out, filename="output_pdfx.pdf", media_type="application/pdf")


@app.post("/pdf/grayscale")
async def to_grayscale(file: UploadFile = File(...), x_api_key: Optional[str] = Header(None)):
    check_key(x_api_key)
    tmp = Path(tempfile.mkdtemp())
    src, out = save_upload(file, tmp), tmp / "gray.pdf"
    run_cmd([
        "gs", "-sDEVICE=pdfwrite", "-sColorConversionStrategy=Gray", "-dProcessColorModel=/DeviceGray",
        "-dNOPAUSE", "-dBATCH", f"-sOutputFile={out}", str(src)
    ])
    return FileResponse(out, filename="grayscale.pdf", media_type="application/pdf")


@app.post("/pdf/compress")
async def compress(file: UploadFile = File(...), preset: str = Form("ebook"), x_api_key: Optional[str] = Header(None)):
    check_key(x_api_key)
    if preset not in {"screen", "ebook", "printer", "prepress"}:
        preset = "ebook"
    tmp = Path(tempfile.mkdtemp())
    src, out = save_upload(file, tmp), tmp / "compressed.pdf"
    run_cmd([
        "gs", "-sDEVICE=pdfwrite", f"-dPDFSETTINGS=/{preset}",
        "-dNOPAUSE", "-dBATCH", f"-sOutputFile={out}", str(src)
    ])
    return FileResponse(out, filename="compressed.pdf", media_type="application/pdf")


@app.post("/pdf/linearize")
async def linearize(file: UploadFile = File(...), x_api_key: Optional[str] = Header(None)):
    check_key(x_api_key)
    tmp = Path(tempfile.mkdtemp())
    src, out = save_upload(file, tmp), tmp / "linearized.pdf"
    run_cmd(["qpdf", "--linearize", str(src), str(out)])
    return FileResponse(out, filename="linearized.pdf", media_type="application/pdf")


@app.post("/pdf/redact")
async def redact_text(file: UploadFile = File(...), phrase: str = Form(...), x_api_key: Optional[str] = Header(None)):
    check_key(x_api_key)
    tmp = Path(tempfile.mkdtemp())
    src, out = save_upload(file, tmp), tmp / "redacted.pdf"
    doc = fitz.open(src)
    for page in doc:
        for rect in page.search_for(phrase):
            page.add_redact_annot(rect, fill=(0, 0, 0))
        page.apply_redactions()
    doc.set_metadata({})
    doc.save(out, garbage=4, deflate=True)
    return FileResponse(out, filename="redacted.pdf", media_type="application/pdf")


@app.post("/pdf/ocr")
async def ocr_pdf(file: UploadFile = File(...), lang: str = Form("fas+eng"), x_api_key: Optional[str] = Header(None)):
    check_key(x_api_key)
    tmp = Path(tempfile.mkdtemp())
    src, out = save_upload(file, tmp), tmp / "searchable.pdf"
    run_cmd(["ocrmypdf", "--force-ocr", "-l", lang, str(src), str(out)], timeout=300)
    return FileResponse(out, filename="searchable_ocr.pdf", media_type="application/pdf")


@app.post("/pdf/sign-p12")
async def sign_p12(
    file: UploadFile = File(...),
    cert_p12: UploadFile = File(...),
    password: str = Form(...),
    x_api_key: Optional[str] = Header(None),
):
    check_key(x_api_key)
    tmp = Path(tempfile.mkdtemp())
    src = save_upload(file, tmp)
    pfx = tmp / "signer.p12"
    with pfx.open("wb") as f:
        shutil.copyfileobj(cert_p12.file, f)
    out = tmp / "signed.pdf"
    signer = signers.SimpleSigner.load_pkcs12(pfx_file=str(pfx), passphrase=password.encode("utf-8"))
    with src.open("rb") as inf, out.open("wb") as outf:
        w = IncrementalPdfFileWriter(inf)
        signers.sign_pdf(w, signers.PdfSignatureMetadata(field_name="AliOfficeSig"), signer=signer, output=outf)
    return FileResponse(out, filename="signed.pdf", media_type="application/pdf")
