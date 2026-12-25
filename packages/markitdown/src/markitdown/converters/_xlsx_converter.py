import io
import posixpath
import re
import sys
import zipfile
from contextlib import contextmanager
from typing import BinaryIO, Any, Iterator, Optional
from urllib.parse import unquote

from defusedxml import ElementTree as ET

from ._html_converter import HtmlConverter
from .._base_converter import DocumentConverter, DocumentConverterResult
from .._exceptions import MissingDependencyException, MISSING_DEPENDENCY_MESSAGE
from .._stream_info import StreamInfo
from .._archive import ArchiveLimits, archive_context, open_archive

# Try loading optional (but in this case, required) dependencies
# Save reporting of any exceptions for later
_xlsx_dependency_exc_info = None
try:
    import pandas as pd
    import openpyxl  # noqa: F401
except ImportError:
    _xlsx_dependency_exc_info = sys.exc_info()

_xls_dependency_exc_info = None
try:
    import pandas as pd  # noqa: F811
    import xlrd  # noqa: F401
except ImportError:
    _xls_dependency_exc_info = sys.exc_info()

ACCEPTED_XLSX_MIME_TYPE_PREFIXES = [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
]
ACCEPTED_XLSX_FILE_EXTENSIONS = [".xlsx"]

ACCEPTED_XLS_MIME_TYPE_PREFIXES = [
    "application/vnd.ms-excel",
    "application/excel",
]
ACCEPTED_XLS_FILE_EXTENSIONS = [".xls"]


# Some producers write the legacy attribute "showZeroes" on <sheetView>, where the
# schema calls it "showZeros". openpyxl rejects the unknown attribute outright, so the
# workbook is repaired by renaming it. The rename is confined to <sheetView> start tags.
_SHEET_VIEW_START_TAG = re.compile(rb"<sheetView(?=[\s/>])[^>]*>")
_SHOW_ZEROES_ATTRIBUTE = re.compile(rb"(?<=[\s])showZeroes(\s*=)")


@contextmanager
def _read_xlsx_sheets(
    file_stream: BinaryIO,
    *,
    archive_limits: Optional[ArchiveLimits] = None,
) -> Iterator[tuple[dict[str, Any], BinaryIO]]:
    with archive_context(archive_limits):
        start_pos = file_stream.tell()
        repaired_stream = None
        try:
            try:
                sheets = pd.read_excel(file_stream, sheet_name=None, engine="openpyxl")
            except TypeError as exc:
                if "showZeroes" not in str(exc):
                    raise
                repaired_stream = _repair_sheetview_show_zeroes(file_stream, start_pos)
                sheets = pd.read_excel(
                    repaired_stream, sheet_name=None, engine="openpyxl"
                )
            workbook_stream = (
                repaired_stream if repaired_stream is not None else file_stream
            )
            _fill_merged_xlsx_cells(sheets, workbook_stream)
            yield sheets, workbook_stream
        finally:
            if repaired_stream is not None:
                repaired_stream.close()


def _xlsx_frame_value(frame: Any, excel_row: int, excel_col: int) -> Any:
    """Return the pandas value for a 1-indexed Excel cell, or None if unmapped.

    pandas uses the first worksheet row as column headers, so data row 0 is
    Excel row 2. Columns stay aligned with Excel because read_excel keeps
    leading empty columns.
    """
    column_index = excel_col - 1
    if column_index < 0 or column_index >= frame.shape[1]:
        return None
    if excel_row == 1:
        header = frame.columns[column_index]
        # pandas invents "Unnamed: N" labels for blank header cells.
        if isinstance(header, str) and header.startswith("Unnamed:"):
            return None
        return header
    row_index = excel_row - 2
    if row_index < 0 or row_index >= frame.shape[0]:
        return None
    return frame.iat[row_index, column_index]


def _set_xlsx_frame_value(
    frame: Any, excel_row: int, excel_col: int, value: Any
) -> None:
    column_index = excel_col - 1
    row_index = excel_row - 2
    if (
        excel_row < 2
        or column_index < 0
        or column_index >= frame.shape[1]
        or row_index < 0
        or row_index >= frame.shape[0]
    ):
        return
    try:
        frame.iat[row_index, column_index] = value
    except (TypeError, ValueError):
        # Numeric columns reject labels from a horizontal merge; widen first.
        frame.isetitem(column_index, frame.iloc[:, column_index].astype(object))
        frame.iat[row_index, column_index] = value


_XLSX_NS = {
    "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
_XLSX_REL_ID = "{" + _XLSX_NS["r"] + "}id"


def _xlsx_relationships(archive: Any, part: str) -> dict[str, str]:
    directory, filename = posixpath.split(part)
    rels = posixpath.join(directory, "_rels", filename + ".rels")
    if rels not in archive.namelist():
        return {}
    root = ET.fromstring(archive.read_bytes(rels))
    return {
        rel.attrib["Id"]: posixpath.normpath(
            posixpath.join(directory, unquote(rel.attrib["Target"]))
        ).lstrip("/")
        for rel in root
        if rel.get("TargetMode") != "External"
    }


def _xlsx_merged_ranges(
    workbook_stream: BinaryIO,
) -> dict[str, list[tuple[int, int, int, int]]]:
    """Read merged-cell bounds from worksheet XML without loading drawings."""
    from openpyxl.utils.cell import range_boundaries

    position = workbook_stream.tell()
    workbook_stream.seek(0)
    ranges: dict[str, list[tuple[int, int, int, int]]] = {}
    try:
        with open_archive(workbook_stream) as archive:
            workbook_part = next(
                iter(_xlsx_relationships(archive, "").values()), "xl/workbook.xml"
            )
            workbook = ET.fromstring(archive.read_bytes(workbook_part))
            sheet_parts = _xlsx_relationships(archive, workbook_part)
            for sheet in workbook.findall("s:sheets/s:sheet", _XLSX_NS):
                sheet_name = sheet.attrib["name"]
                sheet_part = sheet_parts[sheet.attrib[_XLSX_REL_ID]]
                worksheet = ET.fromstring(archive.read_bytes(sheet_part))
                ranges[sheet_name] = [
                    range_boundaries(merge.attrib["ref"])
                    for merge in worksheet.findall("s:mergeCells/s:mergeCell", _XLSX_NS)
                    if "ref" in merge.attrib
                ]
    finally:
        workbook_stream.seek(position)
    return ranges


def _fill_merged_xlsx_cells(sheets: dict[str, Any], workbook_stream: BinaryIO) -> None:
    """Repeat each merged range's origin value across the Markdown table.

    pandas leaves non-origin cells in a merge empty, which drops the row or
    column grouping the workbook encoded. Ordinary blank cells stay empty.
    Header cells are left unchanged so column names keep their pandas labels.
    """
    merged = _xlsx_merged_ranges(workbook_stream)
    for sheet_name, frame in sheets.items():
        for min_col, min_row, max_col, max_row in merged.get(sheet_name, []):
            value = _xlsx_frame_value(frame, min_row, min_col)
            if value is None or pd.isna(value):
                continue
            for excel_row in range(min_row, max_row + 1):
                for excel_col in range(min_col, max_col + 1):
                    if excel_row == min_row and excel_col == min_col:
                        continue
                    _set_xlsx_frame_value(frame, excel_row, excel_col, value)


def _rename_show_zeroes_attribute(data: bytes) -> bytes:
    return _SHEET_VIEW_START_TAG.sub(
        lambda match: _SHOW_ZEROES_ATTRIBUTE.sub(rb"showZeros\1", match.group(0)),
        data,
    )


def _repair_sheetview_show_zeroes(
    file_stream: BinaryIO, start_pos: int = 0
) -> io.BytesIO:
    file_stream.seek(start_pos)
    repaired_stream = io.BytesIO()

    with open_archive(file_stream) as source:
        with zipfile.ZipFile(repaired_stream, "w", zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                data = source.read_bytes(item)
                if (
                    item.filename.startswith("xl/worksheets/")
                    and item.filename.endswith(".xml")
                    and b"showZeroes" in data
                ):
                    data = _rename_show_zeroes_attribute(data)
                target.writestr(item, data)

    repaired_stream.seek(0)
    return repaired_stream


class XlsxConverter(DocumentConverter):
    """
    Converts XLSX files to Markdown, with each sheet presented as a separate Markdown table.
    """

    def __init__(self):
        super().__init__()
        self._html_converter = HtmlConverter()

    def accepts(
        self,
        file_stream: BinaryIO,
        stream_info: StreamInfo,
        **kwargs: Any,  # Options to pass to the converter
    ) -> bool:
        mimetype = (stream_info.mimetype or "").lower()
        extension = (stream_info.extension or "").lower()

        if extension in ACCEPTED_XLSX_FILE_EXTENSIONS:
            return True

        for prefix in ACCEPTED_XLSX_MIME_TYPE_PREFIXES:
            if mimetype.startswith(prefix):
                return True

        return False

    def convert(
        self,
        file_stream: BinaryIO,
        stream_info: StreamInfo,
        **kwargs: Any,  # Options to pass to the converter
    ) -> DocumentConverterResult:
        # Check the dependencies
        if _xlsx_dependency_exc_info is not None:
            raise MissingDependencyException(
                MISSING_DEPENDENCY_MESSAGE.format(
                    converter=type(self).__name__,
                    extension=".xlsx",
                    feature="xlsx",
                )
            ) from _xlsx_dependency_exc_info[
                1
            ].with_traceback(  # type: ignore[union-attr]
                _xlsx_dependency_exc_info[2]
            )

        md_content = ""
        with _read_xlsx_sheets(
            file_stream, archive_limits=kwargs.pop("archive_limits", None)
        ) as (sheets, workbook_stream):
            images = None
            if type(self)._image_to_html is not XlsxConverter._image_to_html:
                from ..converter_utils._xlsx_images import _XlsxImages

                images = _XlsxImages(workbook_stream)

            for s in sheets:
                md_content += f"## {s}\n"
                html_content = sheets[s].to_html(index=False)
                md_content += (
                    self._html_converter.convert_string(
                        html_content, **kwargs
                    ).markdown.strip()
                    + "\n\n"
                )
                if images is not None:
                    image_content = images.to_html(s, self._image_to_html, kwargs)
                    if image_content:
                        md_content += (
                            self._html_converter.convert_string(
                                image_content, **kwargs
                            ).markdown.strip()
                            + "\n\n"
                        )

        return DocumentConverterResult(markdown=md_content.strip())

    def _image_to_html(
        self,
        image_stream: BinaryIO,
        stream_info: StreamInfo,
        **kwargs: Any,
    ) -> Optional[str]:
        """Override to render an embedded image as an HTML fragment.

        The stream is borrowed, seekable, and positioned at zero; do not close
        or retain it. StreamInfo describes the image, not the workbook. Existing
        conversion options are forwarded through kwargs.

        Return None or blank text to retain the native representation (no image
        output). Otherwise return HTML, escaping any literal text. Images appear
        after their sheet's table, in the existing worksheet image order. Linked
        images are not fetched. Hook failures propagate through the normal
        conversion failure path.
        """
        return None


class XlsConverter(DocumentConverter):
    """
    Converts XLS files to Markdown, with each sheet presented as a separate Markdown table.
    """

    def __init__(self):
        super().__init__()
        self._html_converter = HtmlConverter()

    def accepts(
        self,
        file_stream: BinaryIO,
        stream_info: StreamInfo,
        **kwargs: Any,  # Options to pass to the converter
    ) -> bool:
        mimetype = (stream_info.mimetype or "").lower()
        extension = (stream_info.extension or "").lower()

        if extension in ACCEPTED_XLS_FILE_EXTENSIONS:
            return True

        for prefix in ACCEPTED_XLS_MIME_TYPE_PREFIXES:
            if mimetype.startswith(prefix):
                return True

        return False

    def convert(
        self,
        file_stream: BinaryIO,
        stream_info: StreamInfo,
        **kwargs: Any,  # Options to pass to the converter
    ) -> DocumentConverterResult:
        # Load the dependencies
        if _xls_dependency_exc_info is not None:
            raise MissingDependencyException(
                MISSING_DEPENDENCY_MESSAGE.format(
                    converter=type(self).__name__,
                    extension=".xls",
                    feature="xls",
                )
            ) from _xls_dependency_exc_info[
                1
            ].with_traceback(  # type: ignore[union-attr]
                _xls_dependency_exc_info[2]
            )

        sheets = pd.read_excel(file_stream, sheet_name=None, engine="xlrd")
        md_content = ""
        for s in sheets:
            md_content += f"## {s}\n"
            html_content = sheets[s].to_html(index=False)
            md_content += (
                self._html_converter.convert_string(
                    html_content, **kwargs
                ).markdown.strip()
                + "\n\n"
            )

        return DocumentConverterResult(markdown=md_content.strip())
