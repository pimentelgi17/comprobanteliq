from pathlib import Path
from google.cloud import vision
import fitz  # PyMuPDF

# === Rutas seguras (no hardcodees C:\...) ===
BASE = Path(__file__).resolve().parent
PDF_PATH = BASE / "storage" / "uploads" / "pdfs" / "comprobante.pdf"
PNG_PATH = BASE / "storage" / "uploads" / "pdfs" / "tmp_primera_pagina.png"


def pdf_first_page_to_png(pdf_path: Path, out_path: Path, dpi: int = 200):
    """Exporta la página 1 del PDF a PNG."""
    if not pdf_path.exists():
        raise FileNotFoundError(
            f"No encontré el PDF en:\n{pdf_path}\n\n"
            f"Tip: revisá que el archivo esté en esa carpeta o cambiá el nombre arriba."
        )
    doc = fitz.open(pdf_path)
    if doc.page_count == 0:
        raise ValueError("El PDF no tiene páginas.")
    page = doc[0]
    pix = page.get_pixmap(dpi=dpi)
    pix.save(str(out_path))
    doc.close()
    print(f"✅ Exporté la página 1 a: {out_path}")


def ocr_image_with_vision(image_path: Path):
    """OCR con Google Vision (modo documento)."""
    client = vision.ImageAnnotatorClient()
    with open(image_path, "rb") as f:
        image = vision.Image(content=f.read())

    resp = client.document_text_detection(image=image)

    if resp.error.message:
        raise RuntimeError(f"Vision API error: {resp.error.message}")

    text = resp.full_text_annotation.text if resp.full_text_annotation else ""
    if text.strip():
        print("\n===== TEXTO OCR =====\n")
        print(text)
    else:
        print("⚠️ No se detectó texto.")


if __name__ == "__main__":
    print("Usando PDF:", PDF_PATH)
    pdf_first_page_to_png(PDF_PATH, PNG_PATH)
    ocr_image_with_vision(PNG_PATH)
