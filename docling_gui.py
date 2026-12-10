"""DocuMark Transformer: convert PDF, DOCX, PPTX and HTML files to Markdown with Docling.

Startup design (why it opens fast):
  * Only PySide6 is imported before the window appears. Docling (and torch under it)
    is imported in a background thread once the window has painted.
  * The UI is usable immediately. A file picked while Docling is still loading is
    queued and converts as soon as the engine is ready.
  * One DocumentConverter lives for the whole session, and its PDF models are loaded
    in the background right after start, so the first PDF does not pay for them.

Threading (why the engine is a plain Python thread):
  * Docling runs in a threading.Thread fed by a queue.Queue, never inside Qt's event
    dispatch. On Windows with PySide6 6.9, building torch models from a Qt timer or
    queued slot in a worker thread corrupted the heap and crashed the app a few
    seconds after start (Windows access violation / 0xc0000374).
  * Results come back to the window through Qt signals with queued connections.

Interface: "polar night". A minimal dark window with an aurora along the top edge;
the aurora carries the app's state (calm, converting, file dragged over, failed).
Fonts are the bundled iA Writer Duo (interface) and Mono (Markdown source).

Set DOCUMARK_TIMING=1 to print startup and conversion timings to the console.
Set DOCUMARK_REDUCED_MOTION=1 to turn off the converting animation.
"""
import os
import queue
import re
import sys
import threading
import time

# pythonw.exe (no console) sets sys.stdout/sys.stderr to None, and progress bars in
# Docling's dependencies (tqdm) then fail on write. Send output nowhere instead.
for _name in ("stdout", "stderr"):
    if getattr(sys, _name) is None:
        setattr(sys, _name, open(os.devnull, "w", encoding="utf-8"))

_T0 = time.perf_counter()
TIMING = bool(os.environ.get("DOCUMARK_TIMING"))


def mark(label: str) -> None:
    if TIMING:
        print(f"[timing] {time.perf_counter() - _T0:6.2f}s  {label}", flush=True)


# Hugging Face Hub symlinks need admin rights or Developer Mode on Windows; copy instead.
# Must be set before Docling (and huggingface_hub) is imported.
if sys.platform == "win32":
    os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS", "1")
    os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")

from PySide6.QtCore import (
    QEasingCurve, QObject, QRectF, QRegularExpression, QSettings, Qt, QTimer, QUrl,
    QVariantAnimation, Signal, Slot,
)
from PySide6.QtGui import (
    QColor, QDesktopServices, QPalette, QDragEnterEvent, QDropEvent, QFont, QFontDatabase, QFontMetrics,
    QKeySequence, QLinearGradient, QPainter, QPixmap, QShortcut,
    QBrush, QSyntaxHighlighter, QTextBlockFormat, QTextCharFormat, QTextCursor,
    QTextDocument, QTextTableFormat, QImage,
)
from PySide6.QtNetwork import QNetworkAccessManager, QNetworkReply, QNetworkRequest
from PySide6.QtWidgets import (
    QApplication, QBoxLayout, QButtonGroup, QCheckBox, QFileDialog, QFrame, QHBoxLayout, QLabel, QLineEdit,
    QMainWindow, QMenu,
    QPlainTextEdit, QPushButton, QSizePolicy, QStackedWidget,
    QTextBrowser, QVBoxLayout, QWidget,
)

mark("Qt imported")

APP_DIR = os.path.dirname(os.path.abspath(__file__))
FONT_DIR = os.path.join(APP_DIR, "fonts")

SUPPORTED = {".pdf": "PDF", ".docx": "Word", ".pptx": "PowerPoint", ".html": "HTML", ".htm": "HTML"}
OPEN_FILTERS = (
    "Documents (*.pdf *.docx *.pptx *.html *.htm);;"
    "PDF (*.pdf);;Word (*.docx);;PowerPoint (*.pptx);;HTML (*.html *.htm)"
)
SAVE_FILTERS = "Markdown Files (*.md);;Text Files (*.txt);;All Files (*)"
WEB_USER_AGENT = "Mozilla/5.0 (compatible; DocuMark Transformer)"
MAX_PAGE_BYTES = 50 * 1024 * 1024     # largest web page or linked document to download
LAST_SAVE_DIR_KEY = "last_save_dir"   # remembered between launches (QSettings)
LAST_OPEN_DIR_KEY = "last_open_dir"
INCLUDE_IMAGES_KEY = "include_images"   # images of PDF/Word/PowerPoint, saved in a folder
IMAGES_DIR_TOKEN = "DOCUMARK_IMAGES_DIR"   # replaced by the images folder name
CHECK_ICON = os.path.join(APP_DIR, "assets", "check.svg").replace("\\", "/")
GEOMETRY_KEY = "window_geometry"
VIEW_KEY = "result_view_v2"           # "markdown" (default) | "preview"

# --------------------------------------------------------------
# Design tokens: polar night, lit by an aurora.
# --------------------------------------------------------------
NIGHT = "#0A0E1A"         # window background
RAISED = "#141A2C"        # hover, messages
RAISED_2 = "#1C2440"      # selected segment
LINE = "#222B45"          # rules
EDGE = "#3A4670"          # button outlines, readable over the aurora
SELECTED = "#3B4A85"      # selected view in the Markdown / Preview switch
TEXT = "#E8ECF7"
TEXT_BODY = "#CDD3E4"     # long-form text
MUTED = "#8D96B2"
FAINT = "#737D9B"         # technical details
GREEN = "#5CF2B0"         # aurora green: primary actions, Markdown headings
GREEN_HOVER = "#7FF7C4"
GREEN_PRESS = "#43D99A"
ON_GREEN = "#05170F"
TEAL = "#3DD6E0"          # links, Markdown marks, focus ring
VIOLET = "#9D7BFF"
MAGENTA = "#E879F9"
ROSE = "#FF6B81"          # errors (a red aurora)
SELECTION = "#1F4F57"

UI_FAMILY = "iA Writer Duo S"
MONO_FAMILY = "iA Writer Mono S"
FALLBACK_UI = "Segoe UI"
FALLBACK_MONO = "Consolas"


# ==============================================================
# Sources: local files and web links
# ==============================================================
FILE_EXTENSIONS = {"pdf", "docx", "doc", "pptx", "ppt", "xlsx", "xls", "csv", "txt", "md", "html", "htm",
                   "json", "xml", "png", "jpg", "jpeg", "gif", "zip", "rtf", "odt"}


def is_web_url(source) -> bool:
    return isinstance(source, str) and source.lower().startswith(("http://", "https://"))


def as_web_url(text: str):
    """The web link in pasted or typed text, or None. A bare "example.com/page"
    becomes https://example.com/page."""
    from urllib.parse import urlsplit
    t = (text or "").strip().strip("<>\"'")
    if not t or any(c.isspace() for c in t):
        return None
    if not re.match(r"^[a-zA-Z][a-zA-Z0-9+.-]*://", t):
        bare = re.match(r"^(www\.)?[\w-]+(\.[\w-]+)*\.([a-zA-Z]{2,24})(:\d+)?(/|$)", t)
        # "report.pdf" is a file name, not a website.
        if not bare or bare.group(3).lower() in FILE_EXTENSIONS:
            return None
        t = "https://" + t
    parts = urlsplit(t)
    if parts.scheme.lower() not in ("http", "https") or not parts.netloc:
        return None
    return t


def source_name(source: str) -> str:
    """How a source is named in the window: the file name, or host and path of a link."""
    if is_web_url(source):
        from urllib.parse import urlsplit, unquote
        parts = urlsplit(source)
        host = parts.netloc[4:] if parts.netloc.lower().startswith("www.") else parts.netloc
        path = unquote(parts.path).rstrip("/")
        return host + path
    return os.path.basename(source)


IMAGE_SLOT = "<!-- documark-image -->"


def without_tracking(url: str) -> str:
    """Drop utm_* tracking parameters from an address."""
    from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode
    parts = urlsplit(url)
    query = [(k, v) for k, v in parse_qsl(parts.query, keep_blank_values=True) if not k.lower().startswith("utm_")]
    return urlunsplit(parts._replace(query=urlencode(query)))


def image_tag(i: int) -> str:
    return f"DOCUMARKIMG{i}X"


def place_images(markdown: str, images: list) -> str:
    """Put a web page's images back with their original addresses. Docling keeps an
    image's pixels or a local file, never its web address, so reader mode gives each
    image a unique tag as its description; Docling carries the tag through as the
    image's caption, and here each tag becomes ![description](address). Image slots
    that carry no tag (sounds, videos, unknown sources) are dropped."""
    for i, (alt, src) in enumerate(images):
        # Never an empty description: Qt's Markdown reader drops ![](...) images.
        alt = alt.replace("[", "(").replace("]", ")").replace("\n", " ").strip() or f"Image {i + 1}"
        markdown = markdown.replace(image_tag(i), f"![{alt}]({src.replace(' ', '%20').replace(')', '%29')})", 1)
    markdown = re.sub(r"DOCUMARKIMG\d+X", "", markdown)
    markdown = re.sub(r"[ \t]*" + re.escape(IMAGE_SLOT) + r"[ \t]*\n?", "", markdown)
    return re.sub(r"\n{3,}", "\n\n", markdown).strip() + "\n"


def attach_file_images(markdown: str, doc) -> tuple:
    """For a PDF/Word/PowerPoint: turn Docling's image slots into links to
    IMAGES_DIR_TOKEN/image-NN.png and return (markdown, [(name, PNG bytes)]).
    Slots and pictures are matched in reading order, the order both come in."""
    from io import BytesIO
    from docling_core.types.doc import PictureItem
    pictures = [item for item, _level in doc.iterate_items() if isinstance(item, PictureItem)]
    parts = markdown.split(IMAGE_SLOT)
    out, files = [parts[0]], []
    for i, rest in enumerate(parts[1:]):
        image = pictures[i].get_image(doc) if i < len(pictures) else None
        if image is not None:
            name = f"image-{len(files) + 1:02d}.png"
            buffer = BytesIO()
            image.save(buffer, "PNG")
            files.append((name, buffer.getvalue()))
            caption = (pictures[i].caption_text(doc) or "").replace("[", "(").replace("]", ")").replace("\n", " ")
            # Never an empty description: Qt's Markdown reader drops ![](...) images.
            out.append(f"![{caption.strip() or f'Image {len(files)}'}]({IMAGES_DIR_TOKEN}/{name})")
        out.append(rest)
    markdown = re.sub(r"\n{3,}", "\n\n", "".join(out)).strip() + "\n"
    return markdown, files


# --------------------------------------------------------------
# Links Docling drops
# --------------------------------------------------------------
# Docling keeps a PDF link only when it covers most of a whole paragraph, and drops
# links in plain table cells of Word, PowerPoint and Excel files. These functions
# read the links from the file itself, find each one's text in Docling's document
# and wrap it in tags (letters and digits, which Docling exports as they are);
# LinkMarks.apply then turns each tagged text into [text](address).
class LinkMarks:
    def __init__(self):
        self.urls = []

    def wrap(self, text: str, spans: list) -> str:
        """Tag the (start, end, address) spans of text; spans must not overlap."""
        for start, end, url in sorted(spans, reverse=True):
            n = len(self.urls)
            self.urls.append(url)
            words = text[start:end]
            # An address shown as the link's text, broken over two lines in a PDF,
            # comes back with a space at the break ("example.com/pa ge").
            compact = re.sub(r"\s+", "", words)
            if compact != words and compact.lower() in url.lower():
                words = compact
            text = f"{text[:start]}DOCUMARKLINK{n}A{words}DOCUMARKLINK{n}Z{text[end:]}"
        return text

    def apply(self, markdown: str) -> str:
        for n, url in enumerate(self.urls):
            address = url.strip().replace(" ", "%20").replace("(", "%28").replace(")", "%29")
            markdown = markdown.replace(f"DOCUMARKLINK{n}A", "[", 1).replace(f"DOCUMARKLINK{n}Z", f"]({address})", 1)
        return re.sub(r"DOCUMARKLINK\d+[AZ]", "", markdown)   # a tag whose partner was lost


_QUOTES = str.maketrans("‘’‚‛“”„′″", "''''\"\"\"'\"")


def _comparable(text: str) -> tuple:
    """Text as compared when looking for a link's words: case, spaces and hyphens
    ignored (Docling joins lines and words split at a line end), ligatures and curly
    quotes made plain. Returns (text, position of each character in the original)."""
    import unicodedata
    chars, where = [], []
    for i, ch in enumerate(text):
        for c in unicodedata.normalize("NFKC", ch).translate(_QUOTES).lower():
            if not c.isspace() and c not in "-­‐‑":
                chars.append(c)
                where.append(i)
    return "".join(chars), where


def _find_words(text: str, words: str, after: int = 0):
    """(start, end) of words in text, at or after position after, or None."""
    hay, where = _comparable(text)
    needle = _comparable(words)[0]
    if not needle:
        return None
    pos = hay.find(needle, next((k for k, i in enumerate(where) if i >= after), len(hay)))
    if pos < 0:
        return None
    return where[pos], where[pos + len(needle) - 1] + 1


def _link_spans(text: str, links: list, taken: list) -> list:
    """Spans of text for links [(words, address)], in order, skipping overlaps with taken."""
    spans, after = [], 0
    for words, url in links:
        found = _find_words(text, words, after) or _find_words(text, words)
        if found and not any(s < found[1] and found[0] < e for s, e, _ in taken + spans):
            spans.append((*found, url))
            after = found[1]
    return spans


def _plain_cells(doc):
    """(table, cell) for every table cell whose text Docling exports as is. A rich
    cell exports its own items, which keep their links."""
    from docling_core.types.doc import RichTableCell, TableItem
    for item, _level in doc.iterate_items():
        if isinstance(item, TableItem):
            for cell in item.data.table_cells:
                if not isinstance(cell, RichTableCell) and cell.text.strip():
                    yield item, cell


def _pdf_links(source) -> list:
    """Web links of a PDF, in reading order per page: (page number, words, address,
    box (left, bottom, right, top) in PDF points from the page's lower left corner).
    The words are the characters inside the link's area, so a link split over two
    lines comes back once."""
    import ctypes
    import pypdfium2 as pdfium
    import pypdfium2.raw as raw
    pdf = pdfium.PdfDocument(source)
    found = []
    try:
        for index in range(len(pdf)):
            page = pdf[index]
            areas = []
            for a in range(raw.FPDFPage_GetAnnotCount(page)):
                annot = raw.FPDFPage_GetAnnot(page, a)
                try:
                    if raw.FPDFAnnot_GetSubtype(annot) != raw.FPDF_ANNOT_LINK:
                        continue
                    link = raw.FPDFAnnot_GetLink(annot)
                    action = raw.FPDFLink_GetAction(link) if link else None
                    if not action or raw.FPDFAction_GetType(action) != raw.PDFACTION_URI:
                        continue   # a jump inside the PDF: no address to keep
                    size = raw.FPDFAction_GetURIPath(pdf, action, None, 0)
                    buffer = ctypes.create_string_buffer(size)
                    raw.FPDFAction_GetURIPath(pdf, action, buffer, size)
                    url = buffer.value.decode("utf-8", "replace").strip()
                    if not url:
                        continue
                    # A link over several lines may list one quadrilateral per line;
                    # its rectangle would also cover the text beside it.
                    boxes = []
                    for q in range(raw.FPDFAnnot_CountAttachmentPoints(annot)):
                        quad = raw.FS_QUADPOINTSF()
                        if raw.FPDFAnnot_GetAttachmentPoints(annot, q, quad):
                            xs, ys = (quad.x1, quad.x2, quad.x3, quad.x4), (quad.y1, quad.y2, quad.y3, quad.y4)
                            boxes.append((min(xs), min(ys), max(xs), max(ys)))
                    if not boxes:
                        rect = raw.FS_RECTF()
                        raw.FPDFAnnot_GetRect(annot, rect)
                        boxes.append((min(rect.left, rect.right), min(rect.bottom, rect.top),
                                      max(rect.left, rect.right), max(rect.bottom, rect.top)))
                    areas.append((url, boxes))
                finally:
                    raw.FPDFPage_CloseAnnot(annot)
            if not areas:
                continue
            text = page.get_textpage()
            chars = [text.get_charbox(i) for i in range(text.count_chars())]
            links = []
            for url, boxes in areas:
                inside = [i for i, (l, b, r, t) in enumerate(chars)
                          if r > l and any(x0 <= (l + r) / 2 <= x1 and y0 <= (b + t) / 2 <= y1
                                           for x0, y0, x1, y1 in boxes)]
                if inside:
                    links.append([inside[0], inside[-1], url])
            links.sort()
            merged = []
            for first, last, url in links:
                # One address over two areas (a link broken across lines): one link.
                if merged and merged[-1][2] == url and \
                        not text.get_text_range(merged[-1][1] + 1, max(first - merged[-1][1] - 1, 0)).strip():
                    merged[-1][1] = max(last, merged[-1][1])
                else:
                    merged.append([first, last, url])
            left, bottom = page.get_cropbox()[:2]
            for first, last, url in merged:
                words = text.get_text_range(first, last - first + 1)
                used = [chars[i] for i in range(first, last + 1) if chars[i][2] > chars[i][0]]
                box = (min(c[0] for c in used) - left, min(c[1] for c in used) - bottom,
                       max(c[2] for c in used) - left, max(c[3] for c in used) - bottom)
                found.append((index + 1, words, url, box))
    finally:
        pdf.close()
    return found


def restore_pdf_links(doc, source, marks: LinkMarks) -> None:
    """Put the PDF's web links back on the words they cover: each link goes to the
    paragraph, heading, list item or table cell on its page that overlaps it most
    and contains its words."""
    from docling_core.types.doc import CodeItem, CoordOrigin, FormulaItem, TextItem
    links = _pdf_links(source)
    if not links:
        return
    heights = {no: page.size.height for no, page in doc.pages.items()}

    def lower_left(bbox, page_no):
        if bbox.coord_origin == CoordOrigin.TOPLEFT:
            bbox = bbox.to_bottom_left_origin(heights.get(page_no, 0))
        return bbox.l, bbox.b, bbox.r, bbox.t

    places = []   # [page number, box, item, table cell or None]
    for item, _level in doc.iterate_items():
        if isinstance(item, TextItem) and not isinstance(item, (CodeItem, FormulaItem)) and item.text:
            places += [[p.page_no, lower_left(p.bbox, p.page_no), item, None] for p in item.prov]
    for table, cell in _plain_cells(doc):
        if cell.bbox is not None and table.prov:
            no = table.prov[0].page_no
            places.append([no, lower_left(cell.bbox, no), table, cell])

    def overlap(a, b):
        w = min(a[2], b[2]) - max(a[0], b[0])
        h = min(a[3], b[3]) - max(a[1], b[1])
        return max(w, 0) * max(h, 0) / max((a[2] - a[0]) * (a[3] - a[1]), 1e-6)

    target = lambda p: p[3] if p[3] is not None else p[2]   # what holds the text
    chosen = {}   # id(target) -> (place, [(words, address)]), links in reading order
    for page_no, words, url, box in links:
        on_page = [p for p in places if p[0] == page_no]
        ranked = sorted(on_page, key=lambda p: -overlap(box, p[1]))
        place = next((p for p in ranked if overlap(box, p[1]) > 0.2 and _find_words(target(p).text, words)), None) \
            or next((p for p in on_page if _find_words(target(p).text, words)), None)
        if place is not None:
            chosen.setdefault(id(target(place)), (place, []))[1].append((words, url))
    for place, wanted in chosen.values():
        holder = target(place)
        spans = _link_spans(holder.text, wanted, [])
        if spans:
            holder.text = marks.wrap(holder.text, spans)
            if place[3] is None:
                place[2].hyperlink = None   # Docling's guess for the whole paragraph, now precise


def restore_cell_links(doc, cell_links: dict, marks: LinkMarks) -> None:
    """cell_links: {cell text as compared: [[(words, address)], ...]} from the file,
    one list per cell, in document order. Plain Docling cells with that text get them."""
    for _table, cell in _plain_cells(doc):
        queue_ = cell_links.get(_comparable(cell.text)[0])
        if queue_:
            spans = _link_spans(cell.text, queue_.pop(0), [])
            if spans:
                cell.text = marks.wrap(cell.text, spans)


def _docx_cell_links(source) -> dict:
    import docx
    links, seen = {}, set()

    def walk(tables):
        for table in tables:
            for row in table.rows:
                for cell in row.cells:
                    if id(cell._tc) in seen:   # a merged cell repeats
                        continue
                    seen.add(id(cell._tc))
                    found = [(h.text, h.address + (f"#{h.fragment}" if h.fragment else ""))
                             for p in cell.paragraphs for h in p.hyperlinks if h.address and h.text.strip()]
                    if found:
                        links.setdefault(_comparable(cell.text)[0], []).append(found)
                    walk(cell.tables)
    walk(docx.Document(source).tables)
    return links


def _pptx_cell_links(source) -> dict:
    from pptx import Presentation
    links = {}

    def shapes(group):
        for shape in group:
            if getattr(shape, "shape_type", None) == 6:   # a group: look inside
                yield from shapes(shape.shapes)
            else:
                yield shape
    for slide in Presentation(source).slides:
        for shape in shapes(slide.shapes):
            if not getattr(shape, "has_table", False):
                continue
            for row in shape.table.rows:
                for cell in row.cells:
                    found = []
                    for paragraph in cell.text_frame.paragraphs:
                        for run in paragraph.runs:
                            url = run.hyperlink.address if run.hyperlink else None
                            if found and found[-1][1] == url:
                                found[-1] = (found[-1][0] + run.text, url)
                            elif url:
                                found.append((run.text, url))
                    found = [(w, u) for w, u in found if w.strip()]
                    if found:
                        links.setdefault(_comparable(cell.text)[0], []).append(found)
    return links


def restore_xlsx_links(doc, source, marks: LinkMarks) -> None:
    """Excel: Docling numbers sheets as pages and places a table by cell, so each
    hyperlinked cell is found by sheet and position; its whole text becomes the link."""
    import posixpath
    import zipfile
    from xml.etree import ElementTree
    from docling_core.types.doc import CoordOrigin
    main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    pkg = "{http://schemas.openxmlformats.org/package/2006/relationships}"

    def targets(z, part):
        name = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
        if name not in z.namelist():
            return {}
        return {r.get("Id"): (r.get("Target"), r.get("TargetMode"))
                for r in ElementTree.fromstring(z.read(name)).iter(pkg + "Relationship")}

    def cells(ref):
        from openpyxl.utils.cell import range_boundaries
        c0, r0, c1, r1 = range_boundaries(ref)
        return [(r - 1, c - 1) for r in range(r0, min(r1, r0 + 1000) + 1) for c in range(c0, min(c1, c0 + 100) + 1)]

    links = {}   # (page number, row, column) -> address
    with zipfile.ZipFile(source) as z:
        book = "xl/workbook.xml"
        sheets = targets(z, book)
        for page_no, sheet in enumerate(ElementTree.fromstring(z.read(book)).iter(main + "sheet"), 1):
            part = sheets.get(sheet.get(rel + "id"), ("", None))[0]
            part = part.lstrip("/") if part.startswith("/") else posixpath.normpath(posixpath.join("xl", part))
            if part not in z.namelist():
                continue
            rels = targets(z, part)
            for _event, el in ElementTree.iterparse(z.open(part)):
                if el.tag == main + "hyperlink" and el.get("ref"):
                    target, mode = rels.get(el.get(rel + "id"), (None, None))
                    if target and mode == "External":
                        for r, c in cells(el.get("ref")):
                            links[(page_no, r, c)] = target
                elif el.tag == main + "row":
                    el.clear()   # keep memory flat on big sheets
    if not links:
        return
    for table, cell in _plain_cells(doc):
        if not table.prov or table.prov[0].bbox.coord_origin != CoordOrigin.TOPLEFT:
            continue
        prov = table.prov[0]
        url = links.get((prov.page_no, int(prov.bbox.t) + cell.start_row_offset_idx,
                         int(prov.bbox.l) + cell.start_col_offset_idx))
        if url:
            cell.text = marks.wrap(cell.text, [(0, len(cell.text), url)])


def restore_links(doc, source, name: str) -> LinkMarks:
    """Put back the links Docling dropped from a PDF, Word, PowerPoint or Excel file.
    source is a path or the file's bytes; name tells its kind. Never fails a
    conversion: a link that cannot be placed is left out, as before."""
    from io import BytesIO
    marks = LinkMarks()
    kind = os.path.splitext(name.lower())[1]
    data = source if isinstance(source, str) else BytesIO(source)
    if not isinstance(source, str) and kind not in (".pdf", ".docx", ".pptx", ".xlsx", ".xlsm"):
        # A download named by its address ("/download?id=3"): tell the kind by content.
        if source[:5] == b"%PDF-":
            kind = ".pdf"
        elif source[:2] == b"PK":
            import zipfile
            try:
                names = zipfile.ZipFile(BytesIO(source)).namelist()
            except zipfile.BadZipFile:
                names = []
            kind = next((k for folder, k in (("word/", ".docx"), ("ppt/", ".pptx"), ("xl/", ".xlsx"))
                         if any(n.startswith(folder) for n in names)), kind)
    try:
        if kind == ".pdf":
            restore_pdf_links(doc, source, marks)
        elif kind == ".docx":
            restore_cell_links(doc, _docx_cell_links(data), marks)
        elif kind == ".pptx":
            restore_cell_links(doc, _pptx_cell_links(data), marks)
        elif kind in (".xlsx", ".xlsm"):
            restore_xlsx_links(doc, data, marks)
    except Exception as e:
        print(f"Restoring links failed: {type(e).__name__}: {e}", file=sys.stderr)
    return marks


def main_content_html(data: bytes, base_url: str = "") -> tuple:
    """Reader mode for a downloaded web page: keep its main content (the <main> or
    <article> element when it holds most of the text) and drop menus, sidebars,
    footers, scripts and edit links, so the Markdown is the page, not the site."""
    import html as htmllib
    from bs4 import BeautifulSoup
    soup = BeautifulSoup(data, "html.parser")
    title = soup.title.get_text(" ", strip=True) if soup.title else ""
    body = soup.body or soup
    total = len(body.get_text(" ", strip=True))
    candidates = [soup.find("main"), soup.find("article"), soup.find(attrs={"role": "main"}),
                  soup.find(id="content"), soup.find(id="main")]
    root = next((c for c in candidates
                 if c is not None and len(c.get_text(" ", strip=True)) >= max(200, total * 0.25)), body)
    junk = root.find_all(["nav", "aside", "footer", "script", "style", "noscript", "form", "button",
                          "svg", "iframe", "template"])
    junk += root.find_all(attrs={"role": ["navigation", "search", "banner", "contentinfo"]})
    junk += root.find_all(attrs={"aria-hidden": "true"})
    junk += root.select(".mw-editsection, .navbox, .vector-toc, #toc, .toc, .mw-jump-link, .skip-link, "
                        ".vector-page-toolbar, .mw-indicators, #siteSub, #contentSub, a.headerlink, a.anchor, "
                        # things a site hides when printing: banners, notices, widgets
                        ".noprint, .no-print, .d-print-none, .metadata, .ambox, .sistersitebox, .mw-empty-elt")
    junk += root.find_all(["input", "select", "label"])
    # Site chrome by name: menus, dropdowns (language lists), toolbars, share bars...
    chrome = re.compile(r"(^|[-_])(dropdown|menu|toolbar|portlet|sidebar|share|sharing|social|breadcrumbs?|"
                        r"cookie|newsletter|promo|advert|ads)([-_]|$)", re.IGNORECASE)
    junk += [t for t in root.find_all(class_=True)
             if any(chrome.search(c) for c in t.get("class", []))]
    if root is body:
        junk += [h for h in root.find_all("header") if h.find("h1") is None]
    for tag in junk:
        try:
            tag.decompose()
        except Exception:
            pass   # already removed with a parent
    # Layout tables (a quote box, a one-row banner) read better as plain text:
    # a single meaningful cell becomes a quote, several become paragraphs.
    for table in root.find_all("table"):
        rows = table.find_all("tr")
        if table.get("role") != "presentation" and len(rows) != 1:
            continue
        cells = [c for c in table.find_all(["td", "th"]) if len(c.get_text(strip=True)) > 2]
        wrapper = soup.new_tag("blockquote" if len(cells) == 1 else "div")
        for cell in cells:
            part = soup.new_tag("p")
            part.extend(list(cell.contents))
            wrapper.append(part)
        table.replace_with(wrapper)
    # Relative links would break once the Markdown leaves the site: make them absolute
    # (citations like #cite_note-1 then point at the page's footnote).
    from urllib.parse import urljoin
    if base_url:
        for a in root.find_all("a", href=True):
            if a["href"] not in ("", "#") and not a["href"].startswith(("mailto:", "javascript:")):
                a["href"] = urljoin(base_url, a["href"])
    # Figures: image first, then its caption as a plain paragraph (Docling would put
    # the caption first, and repeat it in galleries).
    for fig in root.find_all("figure"):
        block = soup.new_tag("div")
        cap = fig.find("figcaption")
        for img in fig.find_all("img"):
            if not img.get("alt") and cap is not None:
                caption = re.sub(r"\s+([.,;:!?)])", r"\1", cap.get_text(" ", strip=True))
                img["alt"] = caption[:160]   # describe it by its caption
            block.append(img.extract())
        if cap is not None and cap.get_text(strip=True):
            para = soup.new_tag("p")
            para.extend(list(cap.contents))
            block.append(para)
        fig.replace_with(block)
    # Images: drop icons, keep the rest with absolute addresses (see place_images).
    images = []
    for img in root.find_all("img"):
        src = img.get("data-src") or img.get("src") or ""
        def size(attr):
            try:
                return int(str(img.get(attr, "")).rstrip("px") or 0)
            except ValueError:
                return 0
        small = 0 < size("width") <= 48 or 0 < size("height") <= 48
        if not src or src.startswith("data:") or small:
            img.decompose()
            continue
        images.append((img.get("alt", "") or "", without_tracking(urljoin(base_url, src) if base_url else src)))
        # Docling sees only the image's tag as its description (see place_images);
        # a link or title around it would come out as a repeated caption.
        img.attrs.pop("title", None)
        img["alt"] = image_tag(len(images) - 1)
        if img.parent is not None and img.parent.name == "a":
            img.parent.unwrap()
    # Use the <title> as a heading only when the page has no headings of its own.
    heading = "" if root.find(["h1", "h2"]) is not None or not title else f"<h1>{htmllib.escape(title)}</h1>"
    inner = root.decode_contents() if root is body else str(root)
    page = (f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{htmllib.escape(title)}</title>"
            f"</head><body>{heading}{inner}</body></html>")
    return page.encode("utf-8"), images


def slug(text: str) -> str:
    text = re.sub(r"[/.:]+", " ", text)
    text = re.sub(r"[^\w\- ]+", "", text).strip()
    return re.sub(r"[\s_]+", "-", text)[:80].strip("-") or "page"


# ==============================================================
# Conversion engine: one background thread for the whole session
# ==============================================================
class Engine(QObject):
    """Owns the Docling converter. Jobs run one at a time in the engine thread, so a
    job submitted before loading finishes simply waits in the queue."""

    ready = Signal()                       # converter usable (DOCX/PPTX/HTML right away)
    load_failed = Signal(str, str)         # error type, message
    converted = Signal(int, str, list)     # job id, markdown, [(file name, PNG bytes)]
    failed = Signal(int, str, str)         # job id, error type, message

    _STOP = None

    def __init__(self):
        super().__init__()
        self._converter = None
        self._pdf_images_converter = None      # made on first use: PDFs with their images
        self._jobs = queue.Queue()
        self._thread = threading.Thread(target=self._run, name="docling-engine", daemon=True)

    def start(self):
        self._thread.start()

    def submit(self, job_id: int, source: str, include_images: bool = False):
        self._jobs.put((job_id, source, include_images))

    def stop(self):
        self._jobs.put(self._STOP)

    def _run(self):
        try:
            from docling.datamodel.base_models import InputFormat
            from docling.document_converter import DocumentConverter
            mark("docling imported")
            self._converter = DocumentConverter()
        except Exception as e:  # ImportError, or a broken install
            self.load_failed.emit(type(e).__name__, str(e))
            return
        self.ready.emit()
        # A file the user picked while Docling was loading is converted first;
        # otherwise load the PDF models now rather than on the first PDF.
        if self._jobs.empty():
            self._warm_up(InputFormat.PDF)
        while True:
            job = self._jobs.get()
            if job is self._STOP:
                return
            self._convert(*job)

    def _fetch(self, url: str):
        """Download a link with Docling's safe fetcher (it checks redirects and
        refuses private addresses). A web page is reduced to its main content,
        reader-mode style; anything else (a linked PDF, say) passes through.
        Returns (stream, images, data): the page's images as (description, address),
        and the downloaded bytes of a document that is not a web page."""
        from io import BytesIO
        from docling_core.types.io import DocumentStream
        from docling_core.utils.file import resolve_source_to_stream
        stream = resolve_source_to_stream(url, headers={"User-Agent": WEB_USER_AGENT},
                                          max_file_size=MAX_PAGE_BYTES)
        data = stream.stream.read()
        head = data[:4096].lstrip().lower()
        is_html = stream.name.lower().endswith((".html", ".htm")) or head.startswith(b"<!doctype html") \
            or b"<html" in head
        if not is_html:
            return DocumentStream(name=stream.name, stream=BytesIO(data)), [], data
        page, images = main_content_html(data, url)
        return DocumentStream(name="page.html", stream=BytesIO(page)), images, None

    def _warm_up(self, pdf_format):
        try:
            # On the very first launch this also downloads the models (one time only).
            self._converter.initialize_pipeline(pdf_format)
            mark("PDF models loaded")
        except Exception as e:
            # Not fatal: the next PDF conversion retries and reports a real error.
            print(f"PDF model warm-up failed: {type(e).__name__}: {e}", file=sys.stderr)

    def _pdf_converter_with_images(self):
        """A second converter for PDFs whose images are wanted: extracting them makes
        a PDF convert about 20% slower, so the default converter skips it."""
        if self._pdf_images_converter is None:
            from docling.datamodel.base_models import InputFormat
            from docling.datamodel.pipeline_options import PdfPipelineOptions
            from docling.document_converter import DocumentConverter, PdfFormatOption
            options = PdfPipelineOptions(generate_picture_images=True, images_scale=2.0)
            self._pdf_images_converter = DocumentConverter(
                format_options={InputFormat.PDF: PdfFormatOption(pipeline_options=options)})
        return self._pdf_images_converter

    def _convert(self, job_id: int, source: str, include_images: bool = False):
        """Convert a local file, or a web page / online document from its URL.
        Web images become links; a file's images, when asked for, come back as PNG
        data with the Markdown pointing at IMAGES_DIR_TOKEN/image-NN.png."""
        try:
            t = time.perf_counter()
            files = []
            if is_web_url(source):
                stream, links, data = self._fetch(source)
                name = stream.name
                doc = self._converter.convert(stream).document
                marks = restore_links(doc, data, name) if data is not None else LinkMarks()
                markdown = place_images(marks.apply(doc.export_to_markdown(image_placeholder=IMAGE_SLOT)), links)
            else:
                pdf = source.lower().endswith(".pdf")
                converter = self._pdf_converter_with_images() if include_images and pdf else self._converter
                doc = converter.convert(source).document
                marks = restore_links(doc, source, source)
                raw = marks.apply(doc.export_to_markdown(image_placeholder=IMAGE_SLOT))
                markdown, files = attach_file_images(raw, doc) if include_images else (place_images(raw, []), [])
            mark(f"converted {source_name(source)} in {time.perf_counter() - t:.2f}s")
            self.converted.emit(job_id, markdown, files)
        except Exception as e:
            self.failed.emit(job_id, type(e).__name__, str(e))


# ==============================================================
# Theme
# ==============================================================
def load_fonts():
    """Register the bundled iA Writer fonts; fall back to system fonts if missing."""
    global UI_FAMILY, MONO_FAMILY
    families = set()
    if os.path.isdir(FONT_DIR):
        for name in sorted(os.listdir(FONT_DIR)):
            if name.lower().endswith((".ttf", ".otf")):
                font_id = QFontDatabase.addApplicationFont(os.path.join(FONT_DIR, name))
                families.update(QFontDatabase.applicationFontFamilies(font_id))
    if UI_FAMILY not in families:
        UI_FAMILY = FALLBACK_UI
    if MONO_FAMILY not in families:
        MONO_FAMILY = FALLBACK_MONO


def stylesheet() -> str:
    return f"""
    QWidget {{ font-family: "{UI_FAMILY}"; font-size: 14px; color: {TEXT}; }}
    QMainWindow {{ background: {NIGHT}; }}
    QToolTip {{ background: {RAISED}; color: {TEXT}; border: 1px solid {LINE}; padding: 4px 8px; }}

    QLabel {{ background: transparent; }}
    QLabel[role="display"] {{ font-size: 34px; font-weight: bold; }}
    QLabel[role="heading"] {{ font-size: 24px; font-weight: bold; }}
    QLabel[role="heading"][tone="error"] {{ color: {ROSE}; }}
    QLabel[role="body"] {{ font-size: 15px; color: {MUTED}; }}
    QLabel[role="hint"] {{ font-size: 13px; color: {MUTED}; }}
    QLabel[role="details"] {{ font-size: 13px; color: {FAINT}; }}
    QLabel[role="kbd"] {{
        font-size: 12px; color: {MUTED}; border: 1px solid {LINE}; border-radius: 4px; padding: 1px 6px;
    }}
    #fileTitle {{ font-size: 15px; font-weight: bold; }}
    #fileMeta {{ font-size: 12px; color: {MUTED}; }}
    #rule {{ background: {LINE}; }}

    #toast {{ background: {RAISED}; border: 1px solid {LINE}; border-radius: 10px; }}
    #toast[tone="error"] {{ border-color: {ROSE}; }}
    #toastText {{ font-size: 14px; }}
    #toast[tone="error"] #toastText {{ color: {ROSE}; }}

    QTextBrowser, QPlainTextEdit {{
        background: transparent; color: {TEXT_BODY}; border: none;
        selection-background-color: {SELECTION}; selection-color: white;
    }}
    QPlainTextEdit {{ font-family: "{MONO_FAMILY}"; font-size: 13px; }}
    QTextBrowser {{ font-size: 15px; }}

    QScrollBar:vertical {{ background: transparent; width: 10px; margin: 4px 2px 4px 0; }}
    QScrollBar::handle:vertical {{ background: {LINE}; border-radius: 4px; min-height: 32px; }}
    QScrollBar::handle:vertical:hover {{ background: #34406A; }}
    QScrollBar::add-line, QScrollBar::sub-line, QScrollBar::add-page, QScrollBar::sub-page {{
        background: transparent; height: 0; }}
    QScrollBar:horizontal {{ height: 0; }}

    QPushButton {{
        min-height: 34px; padding: 0 16px; border-radius: 8px; font-size: 14px;
        border: 2px solid transparent; background: transparent;
    }}
    QPushButton[kind="primary"] {{ background: {GREEN}; color: {ON_GREEN}; font-weight: bold; }}
    QPushButton[kind="primary"]:hover {{ background: {GREEN_HOVER}; }}
    QPushButton[kind="primary"]:pressed {{ background: {GREEN_PRESS}; }}
    QPushButton[kind="primary"]:focus {{ border-color: {TEXT}; }}
    QPushButton[kind="ghost"] {{ color: {TEXT}; background: {RAISED}; border: 1px solid {EDGE}; }}
    QPushButton[kind="ghost"]:hover {{ background: {RAISED_2}; border-color: #4A5788; }}
    QPushButton[kind="ghost"]:focus {{ border: 2px solid {TEAL}; }}
    QPushButton[kind="ghost"][state="done"] {{ color: {GREEN}; border: 1px solid {GREEN}; font-weight: bold; }}
    QPushButton[kind="link"] {{ color: {TEAL}; padding: 0 6px; min-height: 26px; }}
    QPushButton[kind="link"]:hover {{ color: white; }}
    QPushButton[kind="link"]:focus {{ border: 2px solid {TEAL}; }}
    QPushButton[kind="segment"] {{
        color: {TEXT_BODY}; background: {RAISED}; border: 1px solid {EDGE}; min-height: 34px;
        padding: 0 14px; border-radius: 0;
    }}
    QPushButton[kind="segment"][edge="left"] {{ border-top-left-radius: 8px; border-bottom-left-radius: 8px; }}
    QPushButton[kind="segment"][edge="right"] {{ border-top-right-radius: 8px; border-bottom-right-radius: 8px; border-left: none; }}
    QPushButton[kind="segment"]:hover {{ color: {TEXT}; }}
    QPushButton[kind="segment"]:checked {{ background: {SELECTED}; color: white; font-weight: bold; border-color: {SELECTED}; }}
    QPushButton[kind="segment"]:focus {{ border: 2px solid {TEAL}; }}
    QPushButton:disabled {{ color: {FAINT}; border: 1px solid {LINE}; background: transparent; }}
    QPushButton[kind="ghost"]::menu-indicator {{ image: none; width: 0; }}

    QLineEdit {{
        background: {RAISED}; color: {TEXT}; border: 1px solid {EDGE}; border-radius: 8px;
        padding: 0 12px; min-height: 34px; font-size: 14px;
        selection-background-color: {SELECTION}; selection-color: white;
    }}
    QLineEdit:focus {{ border: 2px solid {TEAL}; padding: 0 11px; }}
    QLineEdit:disabled {{ color: {FAINT}; }}

    QCheckBox {{ spacing: 10px; font-size: 14px; color: {TEXT}; }}
    QCheckBox::indicator {{
        width: 18px; height: 18px; border: 1px solid {EDGE}; border-radius: 5px; background: {RAISED};
    }}
    QCheckBox::indicator:hover {{ border-color: #4A5788; }}
    QCheckBox::indicator:checked {{ background: {GREEN}; border-color: {GREEN}; image: url("{CHECK_ICON}"); }}
    QCheckBox:focus {{ color: white; }}
    QCheckBox::indicator:focus {{ border: 2px solid {TEAL}; }}

    QMenu {{ background: {RAISED}; border: 1px solid {EDGE}; border-radius: 8px; padding: 6px; }}
    QMenu::item {{ color: {TEXT}; padding: 7px 28px 7px 14px; border-radius: 6px; }}
    QMenu::item:selected {{ background: {SELECTED}; color: white; }}
    """


def motion_allowed() -> bool:
    """False when the OS asks for reduced motion (Windows: 'Show animations' off)."""
    if os.environ.get("DOCUMARK_REDUCED_MOTION"):
        return False
    if sys.platform == "win32":
        try:
            import ctypes
            enabled = ctypes.c_bool(True)
            SPI_GETCLIENTAREAANIMATION = 0x1042
            ctypes.windll.user32.SystemParametersInfoW(
                SPI_GETCLIENTAREAANIMATION, 0, ctypes.byref(enabled), 0)
            return bool(enabled.value)
        except Exception:
            return True
    return True


def button(text: str, kind: str, tooltip: str = "") -> QPushButton:
    b = QPushButton(text)
    b.setProperty("kind", kind)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    # Focus only from the keyboard, so the focus ring shows for keyboard users
    # without lingering on a button after a click.
    b.setFocusPolicy(Qt.FocusPolicy.TabFocus)
    if tooltip:
        b.setToolTip(tooltip)
    return b


def label(text: str = "", role: str = "", object_name: str = "", wrap: bool = False,
          center: bool = False) -> QLabel:
    lab = QLabel(text)
    if role:
        lab.setProperty("role", role)
    if object_name:
        lab.setObjectName(object_name)
    lab.setWordWrap(wrap)
    if center:
        lab.setAlignment(Qt.AlignmentFlag.AlignHCenter)
    return lab


def repolish(widget: QWidget):
    widget.style().unpolish(widget)
    widget.style().polish(widget)


# ==============================================================
# The aurora: the window background, and the app's mood
# ==============================================================
class Aurora(QWidget):
    """Polar night with an aurora along the top edge: three curtains of vertical
    rays on wavy bands, brightest at their lower edge. The aurora carries state:
    calm when idle, brighter and drifting while converting, intense while a file
    is dragged over, red when something failed.

    Curtains are rendered once per mood and size into pixmaps; animation only moves
    and cross-fades those pixmaps, so it stays cheap."""

    # (colour, strength 0..255, band height of the curtain's lower edge 0..1)
    MOODS = {
        "idle":  [(VIOLET, 70, 0.20), (TEAL, 70, 0.30), (GREEN, 96, 0.40)],
        # Behind a result: high up, behind the top bar, clear of the text.
        "quiet": [(VIOLET, 50, 0.06), (TEAL, 50, 0.09), (GREEN, 70, 0.13)],
        "busy":  [(VIOLET, 105, 0.20), (TEAL, 110, 0.30), (GREEN, 150, 0.40)],
        "drop":  [(VIOLET, 130, 0.20), (TEAL, 140, 0.30), (GREEN, 190, 0.40)],
        "error": [(MAGENTA, 60, 0.20), (VIOLET, 50, 0.30), (ROSE, 120, 0.40)],
    }
    BAND = 0.58   # share of the window height the aurora may use

    def __init__(self, animate: bool):
        super().__init__()
        self._animate = animate
        self._phase = 0.0
        self._mood = "idle"
        # What's on screen: the fading-out layers [(mood, opacity when the fade
        # began)] under the target mood, which fades in with _blend 0 -> 1.
        self._old_layers = []
        self._blend = 1.0
        self._cache = {}
        self._rebuild = QTimer(self); self._rebuild.setSingleShot(True); self._rebuild.setInterval(120)
        self._rebuild.timeout.connect(self.update)
        self._drift = QVariantAnimation(self)
        self._drift.setStartValue(0.0)
        self._drift.setEndValue(6.283185)
        self._drift.setDuration(90000)    # one cycle: rays travel 1-2 window widths
        self._drift.setLoopCount(-1)
        self._drift.valueChanged.connect(self._on_phase)
        self._fade = QVariantAnimation(self)
        self._fade.setStartValue(0.0)
        self._fade.setEndValue(1.0)
        self._fade.setDuration(700)
        self._fade.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._fade.valueChanged.connect(self._on_blend)

    def mood(self) -> str:
        return self._mood

    def set_mood(self, mood: str):
        if mood == self._mood:
            return
        # Start the new fade from exactly what's on screen, even mid-fade, so a
        # change of state never jumps.
        current = [(m, o * (1.0 - self._blend)) for m, o in self._old_layers] + [(self._mood, self._blend)]
        self._old_layers = [(m, o) for m, o in current if o > 0.01]
        self._mood = mood
        if self._animate:
            self._blend = 0.0
            self._fade.stop(); self._fade.start()
        else:
            self._old_layers, self._blend = [], 1.0
            self.update()
        # Only converting drifts: motion that says "working". It resumes from where
        # it stopped (phase .. phase + 2*pi), so curtains never snap back.
        if self._animate and mood == "busy":
            if self._drift.state() != QVariantAnimation.State.Running:
                self._drift.setStartValue(self._phase)
                self._drift.setEndValue(self._phase + 6.283185307179586)
                self._drift.start()
        else:
            self._drift.stop()

    def _on_phase(self, value):
        self._phase = float(value)
        self.update(0, 0, self.width(), int(self.height() * self.BAND))

    def _on_blend(self, value):
        self._blend = float(value)
        if self._blend >= 1.0:
            self._old_layers = []
        self.update(0, 0, self.width(), int(self.height() * self.BAND))

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._rebuild.start()   # re-render curtains once resizing settles

    def _curtains(self, mood: str, size):
        key = (mood, size.width(), size.height())
        if key not in self._cache:
            if len(self._cache) > 8:
                self._cache.clear()
            self._cache[key] = [self._render_curtain(i, *spec, size)
                                for i, spec in enumerate(self.MOODS[mood])]
        return self._cache[key]

    # Per curtain (violet, teal, green): how many window widths its rays travel per
    # drift cycle (whole numbers, so the loop is seamless; the front curtain moves
    # faster, for depth), and how many times it brightens and dims per cycle.
    SPEEDS = (1, 1, 2)
    BREATHS = (2, 3, 2)

    def _render_curtain(self, i, colour, strength, edge, size):
        """One curtain as a band of vertical rays that repeats exactly across the
        window width (every wave is a whole number of cycles per width), so it can
        scroll sideways forever without a seam."""
        import math
        w = max(1, size.width()); h = max(1, int(size.height() * self.BAND))
        tau = 2 * math.pi
        def cycles(period_px):            # keep ray spacing about the same at any width
            return max(1, round(w / period_px))
        m_ray, m_group, m_flick, m_flick2 = cycles(103), cycles(370), cycles(22), cycles(146)
        pm = QPixmap(w, h)
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setPen(Qt.PenStyle.NoPen)
        # A faint haze along the band.
        haze = QLinearGradient(0, h * edge * 0.25, 0, h * edge * 1.35)
        hc = QColor(colour)
        hc.setAlpha(0); haze.setColorAt(0.0, QColor(hc))
        hc.setAlpha(round(strength * 0.14)); haze.setColorAt(0.65, QColor(hc))
        hc.setAlpha(0); haze.setColorAt(1.0, QColor(hc))
        p.fillRect(QRectF(0, 0, w, h), haze)
        step = 3
        for x in range(0, w, step):
            t = x / w
            base = h * edge + h * 0.09 * math.sin(tau * t + i * 2.1) + h * 0.04 * math.sin(tau * 3 * t + i)
            ray = h * (0.16 + 0.22 * (0.5 + 0.5 * math.sin(tau * m_ray * t + i * 5)) *
                       (0.5 + 0.5 * math.sin(tau * m_group * t + i * 1.7)))
            flicker = 0.45 + 0.55 * (0.5 + 0.5 * math.sin(tau * m_flick * t + i * 3)) * \
                (0.6 + 0.4 * math.sin(tau * m_flick2 * t + i))
            alpha = strength * flicker
            top, bottom = base - ray, base + h * 0.07
            g = QLinearGradient(0, top, 0, bottom)
            c = QColor(colour)
            c.setAlpha(0); g.setColorAt(0.0, QColor(c))
            c.setAlpha(round(alpha * 0.35)); g.setColorAt(0.55, QColor(c))
            c.setAlpha(round(alpha)); g.setColorAt(0.78, QColor(c))
            c.setAlpha(round(alpha * 0.25)); g.setColorAt(0.9, QColor(c))
            c.setAlpha(0); g.setColorAt(1.0, QColor(c))
            p.fillRect(QRectF(x, top, min(step, w - x), bottom - top), g)
        p.end()
        # Two copies joined inside one image, so scrolling never exposes an edge
        # between them (drawing two images at fractional positions shows a seam).
        double = QPixmap(2 * w, h)
        double.fill(Qt.GlobalColor.transparent)
        p = QPainter(double)
        p.drawPixmap(0, 0, pm)
        p.drawPixmap(w, 0, pm)
        p.end()
        return double

    def paintEvent(self, event):
        import math
        p = QPainter(self)
        p.fillRect(self.rect(), QColor(NIGHT))
        size = self.size()
        w, target_h = self.width(), self.height() * self.BAND
        layers = [(m, o * (1.0 - self._blend)) for m, o in self._old_layers] + [(self._mood, self._blend)]
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        cycle = self._phase / (2 * math.pi)
        for mood, opacity in layers:
            # While resizing, stretch the last rendering instead of re-rendering every frame.
            curtains = (self._curtains(mood, size) if not self._rebuild.isActive()
                        else next((v for k, v in self._cache.items() if k[0] == mood), None)
                        or self._curtains(mood, size))
            for i, pm in enumerate(curtains):
                # The rays travel sideways along the band (the image holds the band
                # twice, end to end). Only whole cycles of the phase are used, so the
                # picture at the end of a cycle equals the one at its start.
                shift = ((cycle * self.SPEEDS[i]) % 1.0) * w
                breath = 0.86 + 0.14 * math.sin(self.BREATHS[i] * self._phase + i * 1.7)
                p.setOpacity(opacity * breath)
                p.drawPixmap(QRectF(-shift, -target_h * 0.03, 2 * w, target_h), pm, QRectF(pm.rect()))
        p.setOpacity(1.0)


class DropOverlay(QWidget):
    """Says what will happen while a file is dragged over the window (the page
    underneath is hidden, so the brightened aurora and this message are all you see)."""

    def __init__(self, parent):
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        self.title, self.subtitle, self.ok = "", "", True
        self.hide()

    def show_for(self, title: str, subtitle: str, ok: bool):
        self.title, self.subtitle, self.ok = title, subtitle, ok
        self.setGeometry(self.parentWidget().rect())
        self.raise_()
        self.show()
        self.update()

    def paintEvent(self, event):
        p = QPainter(self)
        f = QFont(UI_FAMILY); f.setPixelSize(30); f.setBold(True)
        p.setFont(f); p.setPen(QColor(TEXT if self.ok else ROSE))
        mid = self.height() / 2
        p.drawText(QRectF(40, mid - 48, self.width() - 80, 44),
                   Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignBottom, self.title)
        f.setPixelSize(15); f.setBold(False); p.setFont(f); p.setPen(QColor(MUTED))
        p.drawText(QRectF(40, mid + 6, self.width() - 80, 60),
                   Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap,
                   self.subtitle)


class FadeEdge(QWidget):
    """Fade into the night at the bottom of the text, so a cut-off line reads as
    'more below' rather than a rendering glitch."""

    def __init__(self, parent):
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)

    def paintEvent(self, event):
        p = QPainter(self)
        g = QLinearGradient(0, 0, 0, self.height())
        c = QColor(NIGHT); c.setAlpha(0); g.setColorAt(0.0, QColor(c))
        c.setAlpha(255); g.setColorAt(1.0, QColor(c))
        p.fillRect(self.rect(), g)


class PreviewBrowser(QTextBrowser):
    """The Preview. Qt only shows local images, so web images (from a converted
    page) are fetched here: only once the Preview is actually opened, once each,
    in memory only (nothing is written to disk), scaled to fit the text column."""

    MAX_IMAGE_BYTES = 15 * 1024 * 1024
    MAX_WIDTH = 680

    def __init__(self):
        super().__init__()
        self._net = QNetworkAccessManager(self)
        self._images = {}        # address -> QImage
        self._pending = set()
        self._deferred = {}      # address -> QUrl, asked for while the Preview was hidden
        self.images_enabled = False
        self._local = {}         # "folder/image-01.png" -> QImage, a converted file's images
        self._blank = QImage(1, 1, QImage.Format.Format_ARGB32)
        self._blank.fill(0)
        self._relayout = QTimer(self); self._relayout.setSingleShot(True); self._relayout.setInterval(120)
        self._relayout.timeout.connect(self._refresh)

    def loadResource(self, kind, url):
        if kind == QTextDocument.ResourceType.ImageResource.value and url.scheme() == "":
            image = self._local.get(url.toString()) or self._local.get(url.path())
            if image is not None:
                return image
        if kind == QTextDocument.ResourceType.ImageResource.value and url.scheme() in ("http", "https"):
            key = url.toString()
            if key in self._images:
                return self._images[key]
            if not self.images_enabled:
                self._deferred[key] = QUrl(url)   # fetched only if the Preview is opened
            elif key not in self._pending:
                self._download(url, key)
            return self._blank   # until it arrives (or if it can't be loaded)
        return super().loadResource(kind, url)

    def _download(self, url, key):
        self._pending.add(key)
        request = QNetworkRequest(url)
        request.setHeader(QNetworkRequest.KnownHeaders.UserAgentHeader, WEB_USER_AGENT)
        request.setAttribute(QNetworkRequest.Attribute.RedirectPolicyAttribute,
                             QNetworkRequest.RedirectPolicy.NoLessSafeRedirectPolicy)
        reply = self._net.get(request)
        reply.downloadProgress.connect(lambda received, _total, r=reply:
                                       r.abort() if received > self.MAX_IMAGE_BYTES else None)
        reply.finished.connect(lambda r=reply, k=key: self._downloaded(r, k))

    def _downloaded(self, reply, key):
        self._pending.discard(key)
        if reply.error() == QNetworkReply.NetworkError.NoError:
            image = QImage.fromData(reply.readAll())
            if not image.isNull():
                if image.width() > self.MAX_WIDTH:
                    image = image.scaledToWidth(self.MAX_WIDTH, Qt.TransformationMode.SmoothTransformation)
                self._images[key] = image
                self.document().addResource(QTextDocument.ResourceType.ImageResource.value, QUrl(key), image)
                self._relayout.start()   # one re-layout for a burst of arrivals
        reply.deleteLater()

    def _refresh(self):
        doc = self.document()
        doc.markContentsDirty(0, doc.characterCount())

    def pending_images(self) -> int:
        return len(self._pending)

    def new_document(self, local_images: dict = None):
        """Before showing a new result: web images wait until the Preview is opened;
        a file's images (already in memory) are shown straight away."""
        self.images_enabled = False
        self._deferred.clear()
        self._local = {}
        for key, data in (local_images or {}).items():
            image = QImage.fromData(data)
            if not image.isNull():
                if image.width() > self.MAX_WIDTH:
                    image = image.scaledToWidth(self.MAX_WIDTH, Qt.TransformationMode.SmoothTransformation)
                self._local[key] = image

    def show_images(self):
        """The Preview was opened: fetch the images this result asked for."""
        if self.images_enabled:
            return
        self.images_enabled = True
        for key, url in list(self._deferred.items()):
            if key not in self._images and key not in self._pending:
                self._download(url, key)
        self._deferred.clear()


class ElidedLabel(QLabel):
    """A one-line label that shortens its text in the middle to fit, so a long
    file name never squeezes the buttons beside it. The full text is the tooltip."""

    def __init__(self, object_name: str = ""):
        super().__init__()
        if object_name:
            self.setObjectName(object_name)
        self._full = ""
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.setMinimumWidth(120)

    def set_full_text(self, text: str):
        self._full = text
        self.setToolTip(text)
        self._elide()

    def full_text(self) -> str:
        return self._full

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._elide()

    def _elide(self):
        super().setText(self.fontMetrics().elidedText(self._full, Qt.TextElideMode.ElideMiddle, self.width()))


def fit_width(b: QPushButton, *texts: str, padding: int = 36):
    """Give a button room for the widest of its labels in bold, so the layout
    can never squash its text."""
    f = QFont(UI_FAMILY); f.setPixelSize(14); f.setBold(True)
    fm = QFontMetrics(f)
    b.setMinimumWidth(max(fm.horizontalAdvance(t) for t in (texts or (b.text(),))) + padding)


class Toast(QFrame):
    """Short-lived message at the bottom of the window, with an optional action."""

    def __init__(self, parent):
        super().__init__(parent)
        self.setObjectName("toast")
        row = QHBoxLayout(self)
        row.setContentsMargins(16, 8, 10, 8)
        row.setSpacing(10)
        self.text = label(object_name="toastText", wrap=True)
        self.action = button("", "link")
        row.addWidget(self.text)
        row.addWidget(self.action)
        self._timer = QTimer(self); self._timer.setSingleShot(True)
        self._timer.timeout.connect(self.hide)
        self._handler = None
        self.action.clicked.connect(self._run_action)
        self.hide()

    def show_message(self, text: str, error: bool = False, action: str = "", handler=None,
                     seconds: float = 4.0):
        self.text.setText(text)
        self.setProperty("tone", "error" if error else "")
        repolish(self); repolish(self.text)
        self.action.setText(action)
        self.action.setVisible(bool(action))
        self._handler = handler
        self.place()
        self.raise_()
        self.show()
        self._timer.start(int(seconds * 1000))

    def place(self):
        parent = self.parentWidget()
        m = self.layout().contentsMargins()
        natural = (self.text.fontMetrics().horizontalAdvance(self.text.text()) + m.left() + m.right() + 4
                   + (self.action.sizeHint().width() + self.layout().spacing() if self.action.isVisibleTo(self) else 0))
        width = min(natural, parent.width() - 40, 640)
        self.setFixedWidth(width)
        self.setFixedHeight(self.layout().totalHeightForWidth(width))
        self.move((parent.width() - width) // 2, parent.height() - self.height() - 22)

    def _run_action(self):
        if self._handler:
            self._handler()
        self.hide()


# ==============================================================
# Markdown rendering
# ==============================================================
class MarkdownHighlighter(QSyntaxHighlighter):
    """Colours Markdown syntax with the aurora palette so the structure reads at a glance."""

    def __init__(self, document):
        super().__init__(document)
        mark_fmt = QTextCharFormat(); mark_fmt.setForeground(QColor(TEAL))
        heading = QTextCharFormat(); heading.setForeground(QColor(GREEN)); heading.setFontWeight(QFont.Weight.Bold)
        quiet = QTextCharFormat(); quiet.setForeground(QColor("#56628A"))
        target = QTextCharFormat(); target.setForeground(QColor(MUTED))
        strong = QTextCharFormat(); strong.setFontWeight(QFont.Weight.Bold); strong.setForeground(QColor(TEXT))
        strong_italic = QTextCharFormat(strong); strong_italic.setFontItalic(True)
        self.emphasis = QTextCharFormat(); self.emphasis.setFontItalic(True); self.emphasis.setForeground(QColor(TEXT))
        self.mark_fmt = mark_fmt
        # *italic* and _italic_: the delimiter touches the text on the inside, so a
        # "* " list bullet or snake_case_words are not mistaken for emphasis.
        self.italic_rules = [
            QRegularExpression(r"(?<![*\w])(\*)(?=[^\s*])([^*\n]*?[^\s*])(\*)(?![*\w])"),
            QRegularExpression(r"(?<![_\w])(_)(?=[^\s_])([^_\n]*?[^\s_])(_)(?![_\w])"),
        ]
        self.rules = [
            (QRegularExpression(r"^#{1,6}\s.*$"), heading),
            (QRegularExpression(r"^\s*([-*+]|\d+\.)\s"), mark_fmt),
            (QRegularExpression(r"^\s*>"), mark_fmt),
            (QRegularExpression(r"\*\*[^*]+\*\*|__[^_]+__"), strong),
            (QRegularExpression(r"\*\*\*[^*]+\*\*\*"), strong_italic),
            (QRegularExpression(r"\*\*|__|`+"), mark_fmt),
            (QRegularExpression(r"^\s*\|?\s*:?-{3,}.*$"), quiet),    # table separator row
            (QRegularExpression(r"\|"), quiet),
            (QRegularExpression(r"\]\([^)]*\)"), target),            # link targets
            (QRegularExpression(r"[\[\]]"), mark_fmt),
        ]

    def highlightBlock(self, text):
        for pattern, fmt in self.rules:
            it = pattern.globalMatch(text)
            while it.hasNext():
                m = it.next()
                self.setFormat(m.capturedStart(), m.capturedLength(), fmt)
        if text.lstrip().startswith("#"):
            return   # headings are already styled as a whole
        for pattern in self.italic_rules:
            it = pattern.globalMatch(text)
            while it.hasNext():
                m = it.next()
                self.setFormat(m.capturedStart(2), m.capturedLength(2), self.emphasis)
                self.setFormat(m.capturedStart(1), 1, self.mark_fmt)
                self.setFormat(m.capturedStart(3), 1, self.mark_fmt)


def style_preview(document):
    """Give Qt's rendered Markdown room to breathe and the app's colours: spacing
    around headings and paragraphs, bright headings, teal links, quiet table rules."""
    heading_ink = QColor(TEXT)
    link_ink = QTextCharFormat(); link_ink.setForeground(QColor(TEAL))
    tables = []
    block = document.begin()
    first = True
    while block.isValid():
        # Links: Qt colours them from the system palette, so re-ink them here.
        it = block.begin()
        while not it.atEnd():
            fragment = it.fragment()
            if fragment.charFormat().isAnchor():
                c = QTextCursor(document)
                c.setPosition(fragment.position())
                c.setPosition(fragment.position() + fragment.length(), QTextCursor.MoveMode.KeepAnchor)
                c.mergeCharFormat(link_ink)
            it += 1
        cursor = QTextCursor(block)
        table = cursor.currentTable()
        if table is not None:
            if table not in tables:
                tables.append(table)
            block = block.next()
            continue
        fmt = block.blockFormat()
        level = fmt.headingLevel()
        if level:
            fmt.setTopMargin(0 if first else {1: 34, 2: 30, 3: 24}.get(level, 20))
            fmt.setBottomMargin(8)
            cursor.select(QTextCursor.SelectionType.BlockUnderCursor)
            ink = QTextCharFormat(); ink.setForeground(heading_ink)
            cursor.mergeCharFormat(ink)
            cursor = QTextCursor(block)
        elif block.text().strip() == "\ufffc":
            # A line holding only an image: no extra line height (on an image's
            # height it would leave a large gap), a little room below.
            fmt.setLineHeight(100, QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
            fmt.setTopMargin(4)
            fmt.setBottomMargin(10)
        elif block.textList() is not None:
            fmt.setBottomMargin(4)
            fmt.setLineHeight(130, QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
        else:
            fmt.setBottomMargin(14)
            fmt.setLineHeight(140, QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
        cursor.setBlockFormat(fmt)
        first = False
        block = block.next()
    for table in tables:
        tf = table.format()
        tf.setBorder(1)
        tf.setBorderBrush(QBrush(QColor(LINE)))
        tf.setBorderStyle(QTextTableFormat.BorderStyle.BorderStyle_Solid)
        tf.setBorderCollapse(True)
        tf.setCellPadding(7)
        tf.setTopMargin(6)
        tf.setBottomMargin(18)
        table.setFormat(tf)


# ==============================================================
# Main window
# ==============================================================
RETRYABLE = ("PermissionError", "OSError", "FileNotFoundError")
UNSUPPORTED_HINT = "Use a PDF, Word, PowerPoint or HTML file."


def unsupported_title(ext: str) -> str:
    return f"Can't convert {ext} files" if ext else "Can't convert files without an extension"


NETWORK_ERRORS = ("ConnectionError", "ConnectTimeout", "ReadTimeout", "Timeout", "SSLError",
                  "ProxyError", "ChunkedEncodingError", "TooManyRedirects")
SAVE_FROM_BROWSER = "Open it in your browser, save it as a web page (Ctrl+S), and drop that file here."


def http_status(message: str) -> str:
    m = re.search(r"\b([45]\d\d)\b", message)
    return m.group(1) if m else ""


def page_failure_kind(error_type: str, message: str) -> str:
    """'network', 'http' or '' for a failed link, also when the error arrives wrapped."""
    if error_type in NETWORK_ERRORS or re.search(
            r"Max retries|NameResolution|getaddrinfo|timed out|Connection (refused|reset|aborted)", message):
        return "network"
    if error_type == "HTTPError" or re.search(r"\b[45]\d\d (Client|Server) Error", message):
        return "http"
    return ""


def describe_page_failure(error_type: str, message: str):
    """(what happened, what to do) for a web link."""
    kind = page_failure_kind(error_type, message)
    if kind == "network":
        return ("DocuMark couldn't reach this page.",
                "Check your internet connection and the link, then try again.")
    if kind == "http":
        code = http_status(message)
        if code in ("401", "403", "429"):
            return ("The site refused the download.", "Some sites block apps from reading their pages. " + SAVE_FROM_BROWSER)
        if code == "404":
            return ("The page wasn't found (error 404).",
                    "Check the link for typos, or open it in your browser to see if it still exists.")
        return ("The site returned an error" + (f" ({code})." if code else "."),
                "Try again in a moment. If it keeps failing: " + SAVE_FROM_BROWSER)
    if error_type == "FileSizeLimitExceededError":
        return ("This page is too large to download (over 50 MB).", SAVE_FROM_BROWSER)
    if error_type == "EmptyResult":
        return ("DocuMark found no text on this page.",
                "The page may build its content with JavaScript. " + SAVE_FROM_BROWSER)
    return ("DocuMark couldn't convert this page.",
            "The link may not point to a web page or a document. " + SAVE_FROM_BROWSER)


def describe_failure(error_type: str, message: str):
    """Turn an exception into (what happened, what to do), in plain words."""
    if sys.platform == "win32" and "1314" in message:
        return ("Windows blocked the download of the conversion models.",
                "Turn on Developer Mode in Windows Settings, or run DocuMark once as administrator.")
    if error_type in ("PermissionError",):
        return ("DocuMark isn't allowed to read this file.",
                "Check that your account can open it, then try again.")
    if error_type in ("OSError", "FileNotFoundError"):
        return ("The file couldn't be read.",
                "Close it in any program that has it open, check it still exists, then try again.")
    if error_type in ("ImportError", "ModuleNotFoundError"):
        return ("A component Docling needs is missing.",
                "In the app folder, run: pip install -r requirements.txt")
    if error_type == "EmptyResult":
        return ("DocuMark found no text in this file.",
                "It may be empty, made only of images, or password protected.")
    return ("DocuMark couldn't read this file.",
            "Check that it opens in its own app. If it does, save a fresh copy and try that.")


def link_field() -> QLineEdit:
    field = QLineEdit()
    field.setPlaceholderText("https://example.com/article")
    field.setClearButtonEnabled(True)
    palette = field.palette()
    palette.setColor(QPalette.ColorRole.PlaceholderText, QColor(FAINT))
    field.setPalette(palette)
    return field


def centered_page() -> tuple:
    """A page whose content sits in a centred column; returns (page, column layout)."""
    page = QWidget()
    outer = QVBoxLayout(page)
    outer.setContentsMargins(40, 40, 40, 40)
    outer.addStretch(5)
    row = QHBoxLayout()
    row.addStretch(1)
    column = QWidget()
    column.setMaximumWidth(560)
    column.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
    v = QVBoxLayout(column)
    v.setContentsMargins(0, 0, 0, 0)
    v.setSpacing(10)
    row.addWidget(column, 100)
    row.addStretch(1)
    outer.addLayout(row)
    outer.addStretch(6)
    return page, v


def centered_row(*widgets) -> QHBoxLayout:
    row = QHBoxLayout()
    row.setSpacing(12)
    row.addStretch(1)
    for w in widgets:
        row.addWidget(w, 0, Qt.AlignmentFlag.AlignVCenter)
    row.addStretch(1)
    return row


class MarkdownConverterApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("DocuMark Transformer")
        self.setMinimumSize(640, 520)
        self.setAcceptDrops(True)

        self.engine_state = "loading"    # loading | ready | failed
        self.engine_error = ("", "")
        self.job_id = 0                  # job the UI is waiting for (0 = none)
        self.next_id = 0
        self.pending_jobs = 0            # jobs still in the engine, cancelled ones included
        self.job_started = 0.0
        self.job_path = None
        self.last_processed_file = None  # source of the Markdown on screen
        self.markdown = ""
        self.last_saved = None
        self.result_images = []          # a converted file's images: [(name, PNG bytes)]
        self.images_folder = ""
        self.page = ""

        self._build_ui()
        self._restore_geometry()
        self._set_page("empty")
        self._set_engine_status()
        self._start_engine()

    # ---------------- Layout ----------------
    def _build_ui(self):
        self.aurora = Aurora(motion_allowed())
        self.setCentralWidget(self.aurora)
        root = QVBoxLayout(self.aurora)
        root.setContentsMargins(0, 0, 0, 0)
        self.stack = QStackedWidget()
        root.addWidget(self.stack)
        self.pages = {
            "empty": self._build_empty_page(),
            "converting": self._build_converting_page(),
            "result": self._build_result_page(),
            "error": self._build_error_page(),
        }
        for page in self.pages.values():
            self.stack.addWidget(page)
        self.overlay = DropOverlay(self.aurora)
        self.toast = Toast(self.aurora)

        for keys, handler in (
            (QKeySequence.StandardKey.Open, self.open_file_dialog),
            (QKeySequence("Ctrl+L"), self.ask_for_link),
            (QKeySequence.StandardKey.Paste, self._paste),
            (QKeySequence.StandardKey.Save, self.save_markdown),
            (QKeySequence("Ctrl+Shift+C"), self.copy_markdown),
            (QKeySequence("Esc"), self._cancel),
            (QKeySequence("Ctrl+1"), lambda: self._set_view("markdown")),
            (QKeySequence("Ctrl+2"), lambda: self._set_view("preview")),
        ):
            QShortcut(keys, self, activated=handler)

    def _build_empty_page(self) -> QWidget:
        page, v = centered_page()
        v.addWidget(label("Drop a document", "display", center=True))
        v.addWidget(label("PDF, Word, PowerPoint or HTML, or a link to a web page, converted to clean Markdown.",
                          "body", wrap=True, center=True))
        v.addSpacing(18)
        self.choose_button = button("Choose a file", "primary", "Pick a document to convert (Ctrl+O)")
        self.choose_button.clicked.connect(self.open_file_dialog)
        v.addLayout(centered_row(self.choose_button, label("Ctrl+O", "kbd")))
        v.addSpacing(26)
        v.addWidget(label("or paste a link to a web page", "hint", center=True))
        link_row = QHBoxLayout(); link_row.setSpacing(10)
        self.url_field = link_field()
        self.url_field.returnPressed.connect(lambda: self.process_url(self.url_field.text()))
        self.url_button = button("Convert page", "ghost", "Convert the web page at this link (Enter)")
        fit_width(self.url_button)
        self.url_button.clicked.connect(lambda: self.process_url(self.url_field.text()))
        link_row.addWidget(self.url_field, 1); link_row.addWidget(self.url_button)
        v.addLayout(link_row)
        v.addSpacing(22)
        self.images_check = QCheckBox("Include images from PDF, Word and PowerPoint files")
        self.images_check.setCursor(Qt.CursorShape.PointingHandCursor)
        self.images_check.setChecked(QSettings().value(INCLUDE_IMAGES_KEY, False, type=bool))
        self.images_check.toggled.connect(self._set_include_images)
        v.addLayout(centered_row(self.images_check))
        v.addWidget(label("Saved in a folder next to the .md file. PDFs take about 20% longer. "
                          "Web pages always link to their images.", "hint", wrap=True, center=True))
        v.addSpacing(14)
        # Always present, so the page doesn't shift when the converter becomes ready.
        self.empty_note = label(role="hint", wrap=True, center=True)
        self.empty_note.setMinimumHeight(36)
        v.addWidget(self.empty_note)
        return page

    def _build_converting_page(self) -> QWidget:
        page, v = centered_page()
        self.converting_heading = label(role="heading", wrap=True, center=True)
        self.converting_detail = label(role="body", wrap=True, center=True)
        self.converting_elapsed = label(role="hint", center=True)
        v.addWidget(self.converting_heading)
        v.addWidget(self.converting_detail)
        v.addWidget(self.converting_elapsed)
        v.addSpacing(16)
        self.cancel_button = button("Cancel", "ghost", "Stop waiting for this file (Esc)")
        self.cancel_button.clicked.connect(self._cancel)
        v.addLayout(centered_row(self.cancel_button, label("Esc", "kbd")))
        self.elapsed_timer = QTimer(self)
        self.elapsed_timer.setInterval(1000)
        self.elapsed_timer.timeout.connect(self._tick)
        return page

    def _build_result_page(self) -> QWidget:
        page = QWidget()
        outer = QHBoxLayout(page)
        outer.setContentsMargins(28, 0, 28, 0)
        outer.addStretch(1)
        column = QWidget()
        column.setMaximumWidth(860)
        column.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        outer.addWidget(column, 100)
        outer.addStretch(1)
        col = QVBoxLayout(column)
        col.setContentsMargins(0, 22, 0, 0)
        col.setSpacing(0)

        # Top bar: what this is on the left, what you can do on the right
        # (stacked into two rows when the window is narrow, see resizeEvent)
        self.bar = bar = QBoxLayout(QBoxLayout.Direction.LeftToRight); bar.setSpacing(12)
        names = QVBoxLayout(); names.setSpacing(2)
        self.file_title = ElidedLabel("fileTitle")
        self.file_meta = label(object_name="fileMeta")
        names.addWidget(self.file_title); names.addWidget(self.file_meta)
        bar.addLayout(names, 1)
        controls = QHBoxLayout(); controls.setSpacing(10)
        controls.addStretch(1)
        self.open_another_button = button("Convert another…", "ghost", "Convert a file (Ctrl+O) or a web page (Ctrl+L)")
        menu = QMenu(self.open_another_button)
        menu.addAction("A file…\tCtrl+O", self.open_file_dialog)
        menu.addAction("A web page link…\tCtrl+L", self.ask_for_link)
        menu.addSeparator()
        self.images_action = menu.addAction("Include images from files")
        self.images_action.setCheckable(True)
        self.images_action.setChecked(QSettings().value(INCLUDE_IMAGES_KEY, False, type=bool))
        self.images_action.toggled.connect(self._set_include_images)
        self.open_another_button.setMenu(menu)
        # Markdown text first: it's what people come for. Preview is the check.
        self.source_button = button("Markdown", "segment", "Show the Markdown text (Ctrl+1)")
        self.preview_button = button("Preview", "segment", "Show how the Markdown renders (Ctrl+2)")
        self.source_button.setProperty("edge", "left"); self.preview_button.setProperty("edge", "right")
        self.view_group = QButtonGroup(self)
        for b in (self.source_button, self.preview_button):
            b.setCheckable(True); self.view_group.addButton(b)
        seg = QHBoxLayout(); seg.setSpacing(0)
        seg.addWidget(self.source_button); seg.addWidget(self.preview_button)
        self.copy_button = button("Copy Markdown", "ghost", "Copy all the Markdown (Ctrl+Shift+C)")
        self.save_button = button("Save as .md", "primary", "Save to a Markdown file (Ctrl+S)")
        fit_width(self.open_another_button)
        fit_width(self.source_button, padding=32)
        fit_width(self.preview_button, padding=32)
        fit_width(self.save_button)
        fit_width(self.copy_button, "Copy Markdown", "Copied")
        self.copy_button.setFixedWidth(self.copy_button.minimumWidth())   # "Copied" doesn't shift the row
        self.controls = controls
        controls.addWidget(self.open_another_button)
        controls.addSpacing(6)
        controls.addLayout(seg)
        controls.addSpacing(6)
        controls.addWidget(self.copy_button)
        controls.addWidget(self.save_button)
        bar.addLayout(controls)
        col.addLayout(bar)
        # Shown by "Convert another > A web page link" or Ctrl+L
        self.link_bar = QWidget()
        lb = QHBoxLayout(self.link_bar); lb.setContentsMargins(0, 14, 0, 0); lb.setSpacing(10)
        self.result_url_field = link_field()
        self.result_url_field.returnPressed.connect(lambda: self.process_url(self.result_url_field.text()))
        go = button("Convert page", "primary", "Convert the web page at this link (Enter)")
        fit_width(go)
        go.clicked.connect(lambda: self.process_url(self.result_url_field.text()))
        close = button("Cancel", "ghost", "Hide the link field (Esc)")
        fit_width(close)
        close.clicked.connect(self.link_bar_hide)
        lb.addWidget(self.result_url_field, 1); lb.addWidget(go); lb.addWidget(close)
        self.link_bar.hide()
        col.addWidget(self.link_bar)
        col.addSpacing(16)
        rule = QFrame(); rule.setObjectName("rule"); rule.setFixedHeight(1)
        col.addWidget(rule)

        self.result_views = QStackedWidget()
        self.preview = PreviewBrowser()
        self.preview.setOpenExternalLinks(True)
        self.preview.document().setDocumentMargin(28)
        self.source = QPlainTextEdit()
        self.source.setReadOnly(True)
        self.source.document().setDocumentMargin(24)
        for view in (self.preview, self.source):
            view.viewport().setAutoFillBackground(False)
            view.setFrameShape(QFrame.Shape.NoFrame)
        self.highlighter = MarkdownHighlighter(self.source.document())
        self.result_views.addWidget(self.preview)
        self.result_views.addWidget(self.source)
        col.addWidget(self.result_views, 1)
        self.fade = FadeEdge(self.result_views)

        self.copy_reset = QTimer(self); self.copy_reset.setSingleShot(True); self.copy_reset.setInterval(1800)
        self.copy_reset.timeout.connect(self._reset_copy_button)
        self.open_another_button.clicked.connect(self.open_file_dialog)
        self.copy_button.clicked.connect(self.copy_markdown)
        self.save_button.clicked.connect(self.save_markdown)
        self.preview_button.clicked.connect(lambda: self._set_view("preview"))
        self.source_button.clicked.connect(lambda: self._set_view("markdown"))
        return page

    def _build_error_page(self) -> QWidget:
        page, v = centered_page()
        self.error_heading = label(role="heading", wrap=True, center=True)
        self.error_heading.setProperty("tone", "error")
        self.error_what = label(role="body", wrap=True, center=True)
        self.error_fix = label(role="body", wrap=True, center=True)
        self.error_fix.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        for w in (self.error_heading, self.error_what, self.error_fix):
            v.addWidget(w)
        v.addSpacing(16)
        self.retry_button = button("Try again", "ghost", "Convert the same file again")
        self.error_choose_button = button("Choose another file", "primary", "Pick a different document (Ctrl+O)")
        self.retry_button.clicked.connect(self._retry)
        self.error_choose_button.clicked.connect(self._choose_after_error)
        self.error_row = centered_row(self.error_choose_button, self.retry_button)
        v.addLayout(self.error_row)
        v.addSpacing(18)
        self.error_details = label(role="details", wrap=True, center=True)
        self.error_details.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        v.addWidget(self.error_details)
        return page

    def _order_error_actions(self, retry_first: bool):
        """The likely fix is the primary action: retry for a locked or unreadable
        file, another file for one that is probably damaged."""
        first, second = ((self.retry_button, self.error_choose_button) if retry_first
                         else (self.error_choose_button, self.retry_button))
        for b, kind in ((first, "primary"), (second, "ghost")):
            self.error_row.removeWidget(b)
            b.setProperty("kind", kind)
            repolish(b)
        self.error_row.insertWidget(1, first, 0, Qt.AlignmentFlag.AlignVCenter)
        self.error_row.insertWidget(2, second, 0, Qt.AlignmentFlag.AlignVCenter)

    # ---------------- State ----------------
    def _set_page(self, name: str):
        self.page = name
        self.stack.setCurrentWidget(self.pages[name])
        self.aurora.set_mood({"converting": "busy", "error": "error", "result": "quiet"}.get(name, "idle"))
        if name == "result":
            self.result_views.currentWidget().setFocus(Qt.FocusReason.OtherFocusReason)
        else:
            self.stack.setFocus(Qt.FocusReason.OtherFocusReason)
        self._reset_copy_button()
        for w in (self.choose_button, self.url_field, self.url_button):
            w.setEnabled(self.engine_state != "failed")
        if name != "result":
            self.link_bar.hide()
        title = source_name(self.last_processed_file) if name == "result" and self.last_processed_file else ""
        self.setWindowTitle(f"{title} – DocuMark Transformer" if title else "DocuMark Transformer")

    def _set_engine_status(self):
        self.empty_note.setText(
            "Starting the converter. A file you add now converts as soon as it's ready."
            if self.engine_state == "loading" else "")

    def notify(self, text: str, error: bool = False, action: str = "", handler=None):
        self.toast.show_message(text, error=error, action=action, handler=handler,
                                seconds=6.0 if error or action else 3.0)

    def _set_view(self, view: str):
        if self.page != "result":
            return
        self.result_views.setCurrentWidget(self.preview if view == "preview" else self.source)
        if view == "preview":
            self.preview.show_images()
        (self.preview_button if view == "preview" else self.source_button).setChecked(True)
        self.result_views.currentWidget().setFocus(Qt.FocusReason.OtherFocusReason)
        QSettings().setValue(VIEW_KEY, view)

    def _restore_geometry(self):
        geometry = QSettings().value(GEOMETRY_KEY)
        if geometry is None or not self.restoreGeometry(geometry):
            self.resize(980, 760)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        # The top bar stacks into two rows when the buttons and at least ~220 px of
        # file name don't fit on one line; in very narrow windows "Open file" goes
        # (Ctrl+O and dropping a file still work).
        column = min(860, self.width() - 56)
        self.open_another_button.setVisible(column >= 600)
        needed = self.controls.sizeHint().width() + 220 + self.bar.spacing()
        self.bar.setDirection(QBoxLayout.Direction.TopToBottom if column < needed
                              else QBoxLayout.Direction.LeftToRight)
        self.overlay.setGeometry(self.aurora.rect())
        if self.toast.isVisible():
            self.toast.place()
        QTimer.singleShot(0, self, self._place_fade)

    def _place_fade(self):
        r = self.result_views
        self.fade.setGeometry(0, r.height() - 28, r.width() - 12, 28)
        self.fade.raise_()

    # ---------------- Engine lifecycle ----------------
    def _start_engine(self):
        self.engine = Engine()
        q = Qt.ConnectionType.QueuedConnection   # signals are emitted from the engine thread
        self.engine.ready.connect(self._on_engine_ready, q)
        self.engine.load_failed.connect(self._on_engine_failed, q)
        self.engine.converted.connect(self._on_converted, q)
        self.engine.failed.connect(self._on_failed, q)
        # Let the window paint before the import starts competing for the GIL.
        QTimer.singleShot(50, self, self.engine.start)

    @Slot()
    def _on_engine_ready(self):
        self.engine_state = "ready"
        mark("engine ready")
        self._set_engine_status()
        if self.job_id:
            self._update_converting_text()

    @Slot(str, str)
    def _on_engine_failed(self, error_type: str, message: str):
        self.engine_state = "failed"
        self.engine_error = (error_type, message)
        self._set_engine_status()
        self.job_id = 0
        self.pending_jobs = 0
        self.elapsed_timer.stop()
        what, fix = describe_failure(error_type, message)
        missing = error_type in ("ImportError", "ModuleNotFoundError")
        self.error_heading.setText("The converter couldn't start")
        self.error_what.setText(what if missing else
                                "The conversion engine (Docling) failed to load, so no files can be converted.")
        self.error_fix.setText(fix if missing else
                               "Reinstall the dependencies with pip install -r requirements.txt, then restart DocuMark.")
        self.error_details.setText(f"{error_type}: {message}")
        self.retry_button.hide()
        self.error_choose_button.hide()
        self._set_page("error")

    def closeEvent(self, event):
        QSettings().setValue(GEOMETRY_KEY, self.saveGeometry())
        self.engine.stop()
        event.accept()

    # ---------------- Opening files ----------------
    @staticmethod
    def _local_path(url) -> str:
        path = url.toLocalFile()
        if not path and sys.platform == "darwin":
            # Newer macOS can hand over file-reference URLs Qt cannot resolve.
            try:
                from Foundation import NSURL  # pyobjc, imported only when needed
                ns_url = NSURL.URLWithString_(url.toString())
                if ns_url and ns_url.isFileURL():
                    path = str(ns_url.path())
            except ImportError:
                pass
        return path

    def _check_file(self, path: str):
        """Return None if the file can be converted, else a reason to show."""
        name = os.path.basename(path)
        ext = os.path.splitext(name)[1].lower()
        if ext not in SUPPORTED:
            title = unsupported_title(ext)
            return f"DocuMark {title[0].lower()}{title[1:]}. {UNSUPPORTED_HINT}"
        if not os.path.isfile(path):
            return f"{name} wasn't found. It may have been moved or deleted."
        if not os.access(path, os.R_OK):
            return f"DocuMark isn't allowed to read {name}."
        return None

    def dragEnterEvent(self, event: QDragEnterEvent):
        urls = event.mimeData().urls() if event.mimeData().hasUrls() else []
        if self.job_id or self.engine_state == "failed" or not urls:
            event.ignore()
            return
        event.acceptProposedAction()
        self._mood_before_drag = self.aurora.mood()
        self.stack.hide()   # the aurora and the drop message own the window while dragging
        if len(urls) > 1:
            self.overlay.show_for("One file at a time", "Drop a single document to convert it.", False)
            self.aurora.set_mood("error")
            return
        if urls[0].scheme().lower() in ("http", "https"):
            self.overlay.show_for("Release to convert this page", source_name(urls[0].toString()), True)
            self.aurora.set_mood("drop")
            return
        path = self._local_path(urls[0])
        name = os.path.basename(path) if path else urls[0].fileName()
        ext = os.path.splitext(name)[1].lower()
        if ext in SUPPORTED:
            self.overlay.show_for("Release to convert", name, True)
            self.aurora.set_mood("drop")
        else:
            self.overlay.show_for(unsupported_title(ext), UNSUPPORTED_HINT, False)
            self.aurora.set_mood("error")

    def dragMoveEvent(self, event):
        event.acceptProposedAction()

    def _end_drag(self):
        self.overlay.hide()
        self.stack.show()
        self.aurora.set_mood(getattr(self, "_mood_before_drag", "idle"))

    def dragLeaveEvent(self, event):
        self._end_drag()
        event.accept()

    def dropEvent(self, event: QDropEvent):
        self._end_drag()
        urls = event.mimeData().urls()
        if self.job_id or not urls:
            event.ignore()
            return
        event.acceptProposedAction()
        if len(urls) > 1:
            self.notify("Drop one file at a time.", error=True)
            return
        # Start after the drop has finished, so the drag source isn't kept waiting.
        if urls[0].scheme().lower() in ("http", "https"):
            link = urls[0].toString()
            QTimer.singleShot(0, self, lambda: self.process_url(link))
            return
        path = self._local_path(urls[0])
        if not path:
            self.notify("DocuMark can convert files on this computer and web links (http or https).", error=True)
            return
        QTimer.singleShot(0, self, lambda: self.process_file(path))

    def _open_dir(self) -> str:
        """Folder the open dialog starts in: the folder of the last file opened
        (picked or dropped), else the home folder."""
        last = QSettings().value(LAST_OPEN_DIR_KEY, "")
        return last if last and os.path.isdir(last) else os.path.expanduser("~")

    @Slot()
    def open_file_dialog(self):
        if self.job_id or self.engine_state == "failed":
            return
        path, _ = QFileDialog.getOpenFileName(
            self, "Choose a document to convert", self._open_dir(), OPEN_FILTERS)
        if path:
            self.process_file(path)

    # ---------------- Conversion ----------------
    def process_file(self, path: str):
        if self.job_id:
            self.notify(f"Wait for {source_name(self.job_path)} to finish, or press Esc to cancel.", error=True)
            return
        if self.engine_state == "failed":
            return
        problem = self._check_file(path)
        if problem:
            self.notify(problem, error=True)
            return
        QSettings().setValue(LAST_OPEN_DIR_KEY, os.path.dirname(os.path.abspath(path)))
        self._start_job(path)

    def process_url(self, text: str):
        """Convert the web page (or online document) at a link."""
        if self.job_id:
            self.notify(f"Wait for {source_name(self.job_path)} to finish, or press Esc to cancel.", error=True)
            return
        if self.engine_state == "failed":
            return
        url = as_web_url(text)
        if not url:
            self.notify("That isn't a web link. Paste a link that starts with https://", error=True)
            return
        self._start_job(url)

    def _start_job(self, source: str):
        self.next_id += 1
        self.job_id = self.next_id
        self.job_path = source
        self.job_started = time.perf_counter()
        self.pending_jobs += 1
        self.toast.hide()
        self._update_converting_text()
        self._set_page("converting")
        self.elapsed_timer.start()
        self.engine.submit(self.job_id, source, self.include_images())

    def _update_converting_text(self):
        name = source_name(self.job_path)
        self.converting_heading.setText(f"Converting {name}")
        if self.engine_state == "loading":
            detail = "Starting the converter first. This wait only happens right after launch."
        elif self.pending_jobs > 1:   # a cancelled file is still in the engine
            detail = "Waiting for the cancelled file to finish first."
        elif is_web_url(self.job_path):
            detail = "Downloading the page, then converting it."
        elif name.lower().endswith(".pdf"):
            detail = "PDFs are read page by page, so long ones can take a minute."
        else:
            detail = "This usually takes a few seconds."
        self.converting_detail.setText(detail)
        self._tick()

    @Slot()
    def _tick(self):
        seconds = int(time.perf_counter() - self.job_started)
        self.converting_elapsed.setText(
            "Just started" if seconds < 1 else f"{seconds} second{'s' if seconds != 1 else ''} so far")

    @Slot()
    def _cancel(self):
        # Docling can't stop mid-document: the engine finishes it in the background
        # and the result is discarded when it arrives.
        if not self.job_id:
            if self.page == "result" and self.link_bar.isVisible():
                self.link_bar_hide()   # Esc also closes the link field
            return
        name = source_name(self.job_path)
        self.job_id = 0
        self.elapsed_timer.stop()
        self._set_page("result" if self.markdown else "empty")
        self.notify(f"Cancelled {name}")

    def _job_finished(self, job_id: int) -> bool:
        """Book-keeping for every engine reply. True if the UI was waiting for it."""
        self.pending_jobs = max(0, self.pending_jobs - 1)
        if job_id != self.job_id:
            if self.job_id:
                self._update_converting_text()   # a cancelled job finished first
            return False
        self.job_id = 0
        self.elapsed_timer.stop()
        return True

    @Slot(int, str, list)
    def _on_converted(self, job_id: int, markdown: str, files: list):
        if not self._job_finished(job_id):
            return
        if not markdown.strip():
            self._show_failure("EmptyResult", "The converted document has no text.")
            return
        seconds = time.perf_counter() - self.job_started
        # A file's images: the Markdown points at "<name>_images/"; the folder is
        # only written when the Markdown is saved (and renamed to match it).
        self.result_images = files
        self.images_folder = self.images_folder_for(self._default_stem(self.job_path, markdown))
        markdown = markdown.replace(IMAGES_DIR_TOKEN, self.images_folder)
        self.markdown = markdown
        self.last_processed_file = self.job_path
        self.url_field.clear(); self.result_url_field.clear(); self.link_bar.hide()
        self.last_saved = None
        self.preview.new_document({f"{self.images_folder}/{name}": data for name, data in files})
        self.preview.setMarkdown(markdown)
        style_preview(self.preview.document())
        self.source.setPlainText(markdown)
        self.preview.verticalScrollBar().setValue(0)
        self.source.verticalScrollBar().setValue(0)
        words = len(markdown.split())
        self.file_title.set_full_text(source_name(self.job_path))
        images = f", {len(files)} image{'s' if len(files) != 1 else ''}" if files else ""
        self.file_meta.setText(f"{words:,} words{images}, converted in {seconds:.1f} s")
        self._set_page("result")
        self._set_view(QSettings().value(VIEW_KEY, "markdown"))
        QTimer.singleShot(0, self, self._place_fade)

    @Slot(int, str, str)
    def _on_failed(self, job_id: int, error_type: str, message: str):
        if not self._job_finished(job_id):
            return
        self._show_failure(error_type, message)

    def _show_failure(self, error_type: str, message: str):
        web = is_web_url(self.job_path)
        what, fix = (describe_page_failure if web else describe_failure)(error_type, message)
        self.error_heading.setText(f"Couldn't convert {source_name(self.job_path)}")
        self.error_what.setText(what)
        self.error_fix.setText(fix)
        self.error_details.setText(f"{error_type}: {message}" if error_type != "EmptyResult" else "")
        self.error_choose_button.setText("Edit the link" if web else "Choose another file")
        self.error_choose_button.setToolTip("Fix the link and convert again" if web
                                            else "Pick a different document (Ctrl+O)")
        self.retry_button.show(); self.error_choose_button.show()
        retry_first = (page_failure_kind(error_type, message) == "network"
                       or http_status(message).startswith("5")) if web \
            else (error_type in RETRYABLE or "1314" in message)
        self._order_error_actions(retry_first)
        self._set_page("error")

    @Slot()
    def _retry(self):
        if self.job_path:
            (self.process_url if is_web_url(self.job_path) else self.process_file)(self.job_path)

    def _set_include_images(self, on: bool):
        """One setting, shown in two places: the start screen and the Convert another menu."""
        QSettings().setValue(INCLUDE_IMAGES_KEY, bool(on))
        for control in (self.images_check, self.images_action):
            if control.isChecked() != bool(on):
                control.blockSignals(True); control.setChecked(bool(on)); control.blockSignals(False)

    def include_images(self) -> bool:
        return QSettings().value(INCLUDE_IMAGES_KEY, False, type=bool)

    def _default_stem(self, source: str, markdown: str) -> str:
        """The suggested file name, without .md: a file's own name, or a page's
        first heading (else its address)."""
        if is_web_url(source):
            heading = re.search(r"^#{1,2}\s+(.+)$", markdown, re.MULTILINE)
            return slug(heading.group(1) if heading else source_name(source))
        return os.path.splitext(os.path.basename(source or "output"))[0]

    @staticmethod
    def images_folder_for(stem: str) -> str:
        """report.md -> report_images. Keeps the name, but swaps spaces and the
        characters that break file names or Markdown links for hyphens."""
        safe = re.sub(r'[\s<>:"/\\|?*()\[\]]+', "-", stem).strip("-.") or "document"
        return f"{safe}_images"

    @Slot()
    def _choose_after_error(self):
        if is_web_url(self.job_path):
            self._set_page("empty")
            self.url_field.setText(self.job_path)
            self.url_field.setFocus(); self.url_field.selectAll()
        else:
            self.open_file_dialog()

    @Slot()
    def ask_for_link(self):
        """Ctrl+L: put the cursor in a link field."""
        if self.job_id or self.engine_state == "failed":
            return
        if self.page == "result":
            self.link_bar.show()
            self.result_url_field.setFocus(); self.result_url_field.selectAll()
        else:
            self._set_page("empty")
            self.url_field.setFocus(); self.url_field.selectAll()

    def link_bar_hide(self):
        self.link_bar.hide()
        self.result_views.currentWidget().setFocus(Qt.FocusReason.OtherFocusReason)

    @Slot()
    def _paste(self):
        """Ctrl+V outside a text field: convert the pasted link or file path."""
        text = QApplication.clipboard().text().strip()
        if not text:
            return
        if os.path.isfile(text.strip('"')):
            self.process_file(text.strip('"'))
        elif as_web_url(text):
            self.process_url(text)
        else:
            self.notify("To convert a page, paste a link that starts with https://", error=True)

    # ---------------- Copy / save ----------------
    @Slot()
    def copy_markdown(self):
        if self.page != "result" or not self.markdown:
            return
        QApplication.clipboard().setText(self.markdown)
        self.copy_button.setText("Copied")
        self.copy_button.setProperty("state", "done")
        repolish(self.copy_button)
        self.copy_reset.start()
        self.notify("Markdown copied to the clipboard")

    def _reset_copy_button(self):
        self.copy_reset.stop()
        self.copy_button.setText("Copy Markdown")
        self.copy_button.setProperty("state", "")
        repolish(self.copy_button)

    def _save_dir(self) -> str:
        """Folder the save dialog opens in: the last folder saved to, else the folder
        of the converted document, else the home folder."""
        last = QSettings().value(LAST_SAVE_DIR_KEY, "")
        if last and os.path.isdir(last):
            return last
        if self.last_processed_file and not is_web_url(self.last_processed_file):
            return os.path.dirname(self.last_processed_file)
        return os.path.expanduser("~")

    @Slot()
    def save_markdown(self):
        if self.page != "result" or not self.markdown:
            return
        stem = self._default_stem(self.last_processed_file, self.markdown)
        path, chosen = QFileDialog.getSaveFileName(
            self, "Save as Markdown", os.path.join(self._save_dir(), f"{stem}.md"), SAVE_FILTERS)
        if not path:
            return
        lower = path.lower()
        if chosen.startswith("Markdown") and not lower.endswith((".md", ".markdown")):
            path += ".md"
        elif chosen.startswith("Text") and not lower.endswith(".txt"):
            path += ".txt"
        elif "." not in os.path.basename(path):
            path += ".md"
        markdown, images = self.markdown, getattr(self, "result_images", [])
        folder = ""
        if images:
            # The images folder is named after the saved file: report.md -> report_images/
            folder = self.images_folder_for(os.path.splitext(os.path.basename(path))[0])
            markdown = markdown.replace(f"]({self.images_folder}/", f"]({folder}/")
        try:
            if images:
                target = os.path.join(os.path.dirname(path), folder)
                os.makedirs(target, exist_ok=True)
                for name, data in images:
                    with open(os.path.join(target, name), "wb") as f:
                        f.write(data)
            with open(path, "w", encoding="utf-8") as f:
                f.write(markdown)
        except OSError as e:
            self.notify(f"Couldn't save {os.path.basename(path)}: {e.strerror or e}. "
                        "Check the folder's permissions and free space.", error=True)
            return
        QSettings().setValue(LAST_SAVE_DIR_KEY, os.path.dirname(path))
        self.last_saved = path
        saved = os.path.basename(path)
        if images:
            saved += f" and {len(images)} image{'s' if len(images) != 1 else ''} in {folder}"
        self.notify(f"Saved {saved}", action="Show in folder",
                    handler=self._show_saved_in_folder)

    @Slot()
    def _show_saved_in_folder(self):
        if not self.last_saved:
            return
        if sys.platform == "win32":
            import subprocess
            subprocess.Popen(["explorer", "/select,", os.path.normpath(self.last_saved)])
        else:
            QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(self.last_saved)))


def main():
    app = QApplication(sys.argv)
    app.setOrganizationName("DocuMark")             # QSettings location
    app.setApplicationName("DocuMark Transformer")
    load_fonts()
    app.setStyleSheet(stylesheet())
    window = MarkdownConverterApp()
    window.show()
    QTimer.singleShot(0, window, lambda: mark("window shown"))
    code = app.exec()
    # Exit straight away: a conversion may still be running in the engine thread
    # (Docling cannot be interrupted), and tearing down torch adds a delay on exit.
    sys.stdout.flush()
    sys.stderr.flush()
    os._exit(code)


if __name__ == "__main__":
    main()
