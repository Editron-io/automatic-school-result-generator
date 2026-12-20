"""HTML to PDF conversion with a swappable engine."""

import os

from config import BASE_DIR

def _weasyprint(html, path):
    from weasyprint import HTML  # imported lazily

    HTML(string=html, base_url=BASE_DIR).write_pdf(path)

def _xhtml2pdf(html, path):
    from xhtml2pdf import pisa

    def link_callback(uri, rel):
        if uri.startswith(("http://", "https://", "data:")):
            return uri
        candidate = os.path.join(BASE_DIR, uri.lstrip("/"))
        if os.path.isfile(candidate):
            return candidate
        candidate = os.path.join(BASE_DIR, "static", uri.lstrip("/"))
        if os.path.isfile(candidate):
            return candidate
        return uri

    with open(path, "wb") as handle:
        status = pisa.CreatePDF(
            src=html,
            dest=handle,
            link_callback=link_callback,
            encoding="utf-8",
        )

    if status.err:
        raise RuntimeError(f"xhtml2pdf reported {status.err} error(s).")

def html_to_pdf(html, path, engine="auto"):
    """Render HTML to a PDF file.

    engine: auto | weasyprint | xhtml2pdf
    """
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)

    if engine in ("auto", "weasyprint"):
        try:
            _weasyprint(html, path)
            return "weasyprint"
        except Exception:
            if engine == "weasyprint":
                raise

    _xhtml2pdf(html, path)
    return "xhtml2pdf"
