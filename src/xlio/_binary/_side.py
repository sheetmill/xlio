"""The binary parts beside a sheet or the workbook as an xlsx file's: tables, notes, links."""

from __future__ import annotations

from collections.abc import Callable, Iterator

from xlio._binary._convert import guid
from xlio._binary._filters import Filters
from xlio._binary._kinds import opened, within
from xlio._binary._layout import cell_ranges
from xlio._binary._markup import HEAD, NAMESPACES, NotRead, attribute, escaped, preserved
from xlio._binary._records import Fields, limited, stored
from xlio._binary._tokens import ERRORS, UnreadError, letters
from xlio._package import PackageError

__all__ = ["comments_xml", "link_xml", "table_xml"]

Stream = Iterator[tuple[int, bytes]]
Text = Callable[[bytes, bytes, tuple[int, int]], str]

_NONE = 0xFFFFFFFF
_LAST_ROW = 1_048_575
_LAST_COLUMN = 16_383
_AT_ONCE = 1024
_ALT_TEXT = "{504A1905-F514-4f6f-8877-14C23A59335A}"
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_TOTALS = ("", "average", "count", "countNums", "max", "min", "sum", "stdDev", "var", "custom")
_BLOCKS = {35: ("extLst", 36)}


def _named(names: tuple[tuple[str, int], ...]) -> str:
    """Attributes that hold a number, left out where there is none."""
    return "".join(f' {name}="{value}"' for name, value in names if value != _NONE)


def _texts(f: Fields, *names: str) -> str:
    """Attributes that hold a string each, left out where it is empty."""
    out = ""
    for name in names:
        text = f.text()
        out += f' {name}="{attribute(text)}"' if text else ""
    return out


def table_xml(stream: Stream, part: str, text_of: Text, out: NotRead) -> Iterator[str]:
    """A table's part (``BrtBeginList``), its columns, filter and style.

    ``out``: what is said of as not read, the parts the table relates to among it.
    """
    filters = Filters(part, out)
    ended = columns = column = later = False
    started = False
    base = (0, 0)  # the first cell of a column's data
    inside: tuple[int, int, int] | None = None
    extended = 0
    yield HEAD
    for kind, data in stream:
        f = Fields(data, part)
        if inside is not None:
            inside = within(inside, kind)
        elif later and kind != 1111:
            later = False
            inside = within(opened(_BLOCKS, 35, out), kind)
        elif kind == 343:
            if started:
                raise PackageError(f"{part}: a second table")
            started = True
            head, base = _table(f)
            yield f"<table {NAMESPACES}{head}>"
        elif not started:
            if kind not in (37, 38, 3072):
                raise PackageError(f"{part}: a record of type {kind} before the table")
        elif kind in Filters.KINDS:
            if columns:
                raise PackageError(f"{part}: a filter among a table's columns")
            yield filters.take(kind, data)
        elif kind in (345, 346):
            if columns == (kind == 345) or column or filters.open:
                raise PackageError(f"{part}: a table's columns out of place")
            columns = kind == 345
            yield f'<tableColumns count="{f.u32()}">' if columns else "</tableColumns>"
        elif kind == 347:
            if not columns or column:
                raise PackageError(f"{part}: a table's column outside the list of them")
            column = True
            yield f"<tableColumn{_column(f)}>"
        elif kind == 348 and column:
            column = False
            base = base[0], base[1] + 1
            yield "</tableColumn>"
        elif kind in (351, 352) and column:
            # by the specification, not captured: a total's own formula, a column's array formula
            name = "calculatedColumnFormula" if kind == 351 else "totalsRowFormula"
            array = ' array="1"' if f.u8() & 2 else ""
            try:
                text = text_of(*f.formula(), base)
                yield f"<{name}{array}{preserved(text)}>{escaped(text)}</{name}>"
            except UnreadError:
                out.add(f"tableColumns/tableColumn/{name}")
        elif kind == 513:
            flags = f.u16()
            style = _texts(f, "name")
            for bit, name in enumerate(
                ("showFirstColumn", "showLastColumn", "showRowStripes", "showColumnStripes")
            ):
                style += f' {name}="{flags >> bit & 1}"'
            yield f"<tableStyleInfo{style}/>"
        elif kind == 1111:
            later = False
            extended += 1
            f.skip(4)
            texts = _texts(f, "altText", "altTextSummary")
            inner = f'<ext xmlns:x14="{_X14}" uri="{_ALT_TEXT}"><x14:table{texts}/></ext>'
            yield f"<extLst>{inner}</extLst>"
        elif kind == 35:
            later = True
        elif kind == 36 and extended:
            extended -= 1
        elif kind == 344:
            ended = True
        elif kind == 349:
            inside = opened({349: ("tableColumns/tableColumn/xmlColumnPr", 350)}, kind, out)
        elif kind not in (37, 38, 3072):
            out.add("record")
    if not ended or columns or column or later or filters.open or inside is not None:
        raise PackageError(f"{part}: the part ends before the table does")
    yield out.xml() + "</table>"


def _table(f: Fields) -> tuple[str, tuple[int, int]]:
    """A table's attributes, and the first cell of its data."""
    where, (row, column) = cell_ranges(f, 1)
    kind, number, header, totals, flags = f.u32(), f.u32(), f.u32(), f.u32(), f.u32()
    looks = [f.u32() for _ in range(6)]
    link = f.u32()
    names = _texts(f, "name", "displayName", "comment", "headerRowCellStyle", "dataCellStyle",
                   "totalsRowCellStyle")  # fmt: skip
    out = f' id="{number}"{names} ref="{where}"'
    if kind:
        # by the specification, not captured: tables of a query or of XML
        found = {2: "xml", 3: "queryTable"}.get(kind)
        if found is None:
            raise PackageError(f"{f.part}: a table of type {kind}")
        out += f' tableType="{found}"'
    out += ' headerRowCount="0"' if not header else ""
    # by the specification, not captured: a table's row for new data, its cell styles and borders
    out += ' insertRow="1"' if flags & 4 else ""
    out += ' insertRowShift="1"' if flags & 8 else ""
    out += ' totalsRowCount="1"' if totals else ""
    out += ' totalsRowShown="0"' if not flags & 1 else ""
    out += ' published="1"' if flags & 16 else ""
    out += _named(tuple(zip(
        ("headerRowDxfId", "dataDxfId", "totalsRowDxfId", "tableBorderDxfId",
         "headerRowBorderDxfId", "totalsRowBorderDxfId"), looks, strict=True)))  # fmt: skip
    return out + (f' connectionId="{link}"' if link else ""), (row + bool(header), column)


def _column(f: Fields) -> str:
    number, total, head, body, foot, query = (f.u32() for _ in range(6))
    # by the specification, not captured: a column of a query or of XML, its cell styles
    unique = _texts(f, "uniqueName")
    name = limited(f.text(), f.part, "a table column's name")
    label = _texts(f, "totalsRowLabel")
    styles = _texts(f, "headerRowCellStyle", "dataCellStyle", "totalsRowCellStyle")
    if total >= len(_TOTALS):
        raise PackageError(f"{f.part}: a total of type {total}")
    # a line break in a name is written _x000a_, in small letters as Excel writes it
    out = f' id="{number}"{unique} name="{attribute(name)}"'
    out += f' totalsRowFunction="{_TOTALS[total]}"' if total else ""
    out += label + (f' queryTableFieldId="{query}"' if query else "")
    looks = (("headerRowDxfId", head), ("dataDxfId", body), ("totalsRowDxfId", foot))
    return out + _named(looks) + styles


def comments_xml(stream: Stream, part: str, string: Callable[[Fields], str]) -> Iterator[str]:
    """A sheet's notes: their authors, their cells and their texts."""
    out = NotRead("comments")
    opening = {630: "<authors>", 631: "</authors>", 633: "<commentList>", 634: "</commentList>"}
    place = ""  # the list that is open
    noted = ended = False
    inside: tuple[int, int, int] | None = None
    yield f"{HEAD}<comments {NAMESPACES}>"
    for kind, data in stream:
        f = Fields(data, part)
        if inside is not None:
            inside = within(inside, kind)
        elif kind in opening:
            name = opening[kind].strip("</>")
            if noted or place != ("" if kind in (630, 633) else name):
                raise PackageError(f"{part}: a list of notes out of place")
            place = name if kind in (630, 633) else ""
            yield opening[kind]
        elif kind == 632 and place == "authors":
            text = limited(f.text(), part, "a note's author")
            yield f"<author{preserved(text)}>{escaped(text)}</author>"
        elif kind == 635 and place == "commentList" and not noted:
            author = f.u32()
            where, _ = cell_ranges(f, 1)
            noted = True
            named = f.take(16)
            # Excel names no note in an .xlsb (capture binary_twins)
            uid = f' xmlns:xr="{_XR}" xr:uid="{guid(named)}"' if any(named) else ""
            yield f'<comment ref="{where}" authorId="{author}"{uid}>'
        elif kind == 637 and noted:
            yield f"<text>{string(f)}</text>"
        elif kind == 636 and noted:
            noted = False
            yield "</comment>"
        elif kind == 629:
            ended = True
        elif kind in _BLOCKS:
            inside = opened(_BLOCKS, kind, out)
        elif kind not in (37, 38, 628, 3072):
            out.add("record")
    if not ended or place or noted or inside is not None:
        raise PackageError(f"{part}: the part ends before the notes do")
    yield out.xml() + "</comments>"


_XR = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"


def _spot(row: int, column: int, part: str) -> str:
    if row > _LAST_ROW or column > _LAST_COLUMN:
        raise PackageError(f"{part}: a cell off the sheet")
    return f"{letters(column)}{row + 1}"


def link_xml(stream: Stream, part: str) -> Iterator[str]:
    """A link to another workbook: its sheets, its names and the values kept of its cells."""
    out = NotRead("externalLink")
    yield f"{HEAD}<externalLink {NAMESPACES}>"
    sheets: list[str] = []
    names: list[list[str]] = []  # each name's own attributes
    book = data_set = table = ended = said = False
    row = -1
    metadata = ""
    held: list[str] = []
    inside: tuple[int, int, int] | None = None

    def before() -> str:
        """What stands before the cells: the sheets and the names."""
        text = "".join(f'<sheetName val="{attribute(n)}"/>' for n in sheets)
        text = f"<sheetNames>{text}</sheetNames>" if sheets else ""
        if names:
            listed = "".join(f"<definedName{''.join(n)}/>" for n in names)
            text += f"<definedNames>{listed}</definedNames>"
        return text

    for kind, data in stream:
        f = Fields(data, part)
        if inside is not None:
            inside = within(inside, kind)
        elif kind == 360:
            if book:
                raise PackageError(f"{part}: a second link in one part")
            book = True
            if f.u16():  # another program's data (DDE, OLE)
                out.add("ddeLink")
                inside = 360, 588, 1
                ended = True
                continue
            said = True
            yield f'<externalBook r:id="{attribute(f.text())}">'
        elif not book:
            if kind not in (37, 38):
                raise PackageError(f"{part}: a record of type {kind} before the link")
        elif kind == 359:
            count = f.u32()
            if 4 * count > len(data):
                raise f.short()
            sheets.extend(limited(f.text(), part, "a sheet's name") for _ in range(count))
        elif kind == 577 and not data_set:
            names.append([f' name="{attribute(limited(f.text(), part, "a name"))}"'])
        elif kind == 585 and names:
            text = _refers(f, sheets)
            names[-1].append(f' refersTo="{attribute("=" + text)}"' if text else "")
        elif kind == 586 and names:
            f.skip(2)
            scope = f.u32()
            names[-1].append(f' sheetId="{scope - 1}"' if scope else "")
        elif kind == 363:
            if table:
                raise PackageError(f"{part}: a link's cells inside others")
            if not data_set:
                yield before() + "<sheetDataSet>"
            data_set = table = True
            row = -1
            number, flags = f.u32(), f.u8()
            error = ' refreshError="1"' if flags & 1 else ""
            held.append(f'<sheetData sheetId="{number}"{error}>')
        elif kind == 364 and table:
            table = False
            yield "".join(held) + ("</row>" if row >= 0 else "") + "</sheetData>"
            held.clear()
        elif kind == 366 and table:
            held.append("</row>" if row >= 0 else "")
            row = f.u32()
            held.append(f'<row r="{row + 1}">')
            if len(held) >= _AT_ONCE:
                yield "".join(held)
                held.clear()
        elif kind == 472:
            metadata = f' vm="{f.u32()}"'
        elif 367 <= kind <= 371 and table and row >= 0:
            held.append(_kept(kind, f, row, metadata))
            metadata = ""
            if len(held) >= _AT_ONCE:
                yield "".join(held)
                held.clear()
        elif kind == 588:
            ended = True
        elif kind in _BLOCKS:
            inside = opened(_BLOCKS, kind, out)
        elif kind == 5108:
            out.add("externalBook/alternateUrls")
        elif kind not in (37, 38, 587, 3072):
            out.add("record")
    if not ended or table or inside is not None:
        raise PackageError(f"{part}: the part ends before the link does")
    if said:
        yield ("</sheetDataSet>" if data_set else before()) + "</externalBook>"
    yield out.xml() + "</externalLink>"


def _kept(kind: int, f: Fields, row: int, metadata: str) -> str:
    """The value kept of another workbook's cell."""
    head = f'<cell r="{_spot(row, f.u32(), f.part)}"'
    if kind == 367:
        return f"{head}{metadata}/>"
    if kind == 368:
        return f"{head}{metadata}><v>{stored(f.f64(), f.part)}</v></cell>"
    if kind == 369:
        return f'{head} t="b"{metadata}><v>{int(bool(f.u8()))}</v></cell>'
    if kind == 370:
        code = f.u8()
        if code not in ERRORS:
            raise PackageError(f"{f.part}: a cell holds error {code}")
        return f'{head} t="e"{metadata}><v>{ERRORS[code]}</v></cell>'
    text = f.text()
    return f'{head} t="str"{metadata}><v{preserved(text)}>{escaped(text)}</v></cell>'


def _refers(f: Fields, sheets: list[str]) -> str:
    """What a name of another workbook refers to: a cell, an area, an error."""
    if not f.u32():
        return ""
    token = f.u8()
    if token == 0x1C:
        code = f.u8()
        if code not in ERRORS:
            raise PackageError(f"{f.part}: a name refers to error {code}")
        return ERRORS[code]
    if token not in (0x3A, 0x3B, 0x3C, 0x3D):
        raise PackageError(f"{f.part}: a name refers to a token {token}")
    first, last = f.i16(), f.i16()
    if first < 0 or last < 0:
        where = "#REF!"
    elif not first <= last < len(sheets):
        raise PackageError(f"{f.part}: a name refers to a sheet there is not")
    elif first == last:
        # quoted always, as Excel writes it here (capture binary_twins)
        where = "'" + sheets[first].replace("'", "''") + "'!"
    else:
        where = "'" + f"{sheets[first]}:{sheets[last]}".replace("'", "''") + "'!"
    if token in (0x3C, 0x3D):
        return where + ("#REF!" if where != "#REF!" else "")
    rows = [f.u16() for _ in range(1 if token == 0x3A else 2)]
    columns = [f.u16() for _ in rows]
    cells = []
    for row, column in zip(rows, columns, strict=True):
        cells.append(
            ("" if column & 0x4000 else "$") + letters(column & 0x3FFF)
            + ("" if column & 0x8000 else "$") + str(row + 1)
        )  # fmt: skip
    return where + ":".join(cells)
