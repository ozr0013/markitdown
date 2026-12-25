"""Local pdfplumber/pdfminer adapters; no global library modifications.

Keep the layout construction and text-converter setup aligned with the supported
pdfplumber/pdfminer versions. Every device shares the current conversion budget.
"""

import io
import re
from contextlib import contextmanager
from typing import Any, BinaryIO, Iterator

from pdfminer.converter import PDFLayoutAnalyzer, TextConverter
from pdfminer.layout import LAParams, LTPage
from pdfminer.pdfinterp import PDFPageInterpreter, PDFResourceManager
from pdfminer.pdfpage import PDFPage
from pdfplumber.pdf import PDF
from pdfplumber.page import Page, PDFPageAggregatorWithMarkedContent

from .._pdf_limits import pdf_budget, pdf_context, PdfTextBuffer

# pdfminer inserts ASCII spaces between upright vertical CJK glyphs once they
# are grouped into a column. Join those single-character runs back together
# without changing word_margin, which would collapse ordinary horizontal gaps.
_CJK_CHAR = re.compile(
    r"[\u1100-\u11FF\u2E80-\u2FFF\u3000-\u30FF\u3100-\u312F\u3130-\u318F"
    r"\u31A0-\u31BF\u31F0-\u31FF\u3400-\u4DBF\u4E00-\u9FFF\uA960-\uA97F"
    r"\uAC00-\uD7AF\uF900-\uFAFF\uFE10-\uFE1F\uFE30-\uFE4F\uFF00-\uFFEF]"
)


def _join_spaced_vertical_cjk(text: str) -> str:
    """Join lines that pdfminer emitted as space-separated vertical CJK glyphs."""

    def join_line(line: str) -> str:
        if " " not in line:
            return line
        parts = line.split(" ")
        if len(parts) >= 2 and all(
            len(part) == 1 and _CJK_CHAR.fullmatch(part) for part in parts
        ):
            return "".join(parts)
        return line

    return "\n".join(join_line(line) for line in text.split("\n"))


class _BoundedCharacters(PDFLayoutAnalyzer):
    def __init__(self, *args: Any, **kwargs: Any) -> None:
        super().__init__(*args, **kwargs)
        self._budget = pdf_budget()
        self._page_characters = 0

    def begin_page(self, *args: Any, **kwargs: Any) -> Any:
        self._page_characters = 0
        return super().begin_page(*args, **kwargs)

    def render_char(self, *args: Any, **kwargs: Any) -> float:
        self._budget.character(self._page_characters)
        self._page_characters += 1
        # Charge before the library constructs LTChar, including Form XObjects.
        return super().render_char(*args, **kwargs)


class _BoundedAggregator(_BoundedCharacters, PDFPageAggregatorWithMarkedContent):
    pass


class _BoundedTextConverter(_BoundedCharacters, TextConverter):
    pass


class _BoundedPage(Page):
    @property
    def layout(self) -> LTPage:
        if not hasattr(self, "_layout"):
            device = _BoundedAggregator(
                self.pdf.rsrcmgr, pageno=self.page_number, laparams=self.pdf.laparams
            )
            PDFPageInterpreter(self.pdf.rsrcmgr, device).process_page(self.page_obj)
            self._layout = device.get_result()
        return self._layout


class _BoundedPDF(PDF):
    @property
    def pages(self) -> list[Page]:
        if not hasattr(self, "_pages"):
            self._pages = []
            doctop: float = 0
            for number, page in enumerate(PDFPage.create_pages(self.doc), 1):
                if (
                    self.pages_to_parse is not None
                    and number not in self.pages_to_parse
                ):
                    continue
                bounded = _BoundedPage(self, page, number, initial_doctop=doctop)
                self._pages.append(bounded)
                doctop += bounded.height
        return self._pages

    def close(self) -> None:
        # Do not construct pages during cleanup, especially following a failure.
        for page in getattr(self, "_pages", []):
            page.close()
        self.flush_cache()
        if not self.stream_is_external:
            self.stream.close()


@contextmanager
def open_pdf(stream: io.BytesIO) -> Iterator[PDF]:
    with pdf_context():
        with _BoundedPDF.open(stream) as document:
            yield document


def extract_text(stream: BinaryIO) -> str:
    """pdfminer high-level text extraction with bounded devices and output."""
    with pdf_context(), PdfTextBuffer() as output:
        manager = PDFResourceManager()
        # detect_vertical groups upright tategaki columns and keeps right-to-left
        # reading order; the default LAParams emits one character per line.
        device = _BoundedTextConverter(
            manager, output, laparams=LAParams(detect_vertical=True)
        )
        try:
            interpreter = PDFPageInterpreter(manager, device)
            for page in PDFPage.get_pages(stream):
                interpreter.process_page(page)
            return _join_spaced_vertical_cjk(output.getvalue())
        finally:
            device.close()
