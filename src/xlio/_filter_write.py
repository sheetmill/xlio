"""A sheet's AutoFilter and sort state, written as Excel writes them (capture ``filter_sort``).

Both platforms write the same elements for the same criteria: ``autoFilter`` with its range and
a ``filterColumn`` per filtered column (``colId`` from 0), each holding ``filters``,
``customFilters``, ``top10``, ``dynamicFilter``, ``colorFilter`` or ``iconFilter``; a sort of a
range as the sheet's own ``sortState`` after it. Numbers are written to 17 significant digits,
as Excel writes them. Excel also gives a sheet's ``autoFilter`` an ``xr:uid``, a revision id,
which is not written; it writes the values of a values filter in an order of its own, and they
are written as given.
"""

from __future__ import annotations

import re

from xlio._hooks import ORDER, Hook, Insert, Stage
from xlio._tables import AutoFilter, FilterColumn, SortState


def _esc(text: str) -> str:
    return (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))  # fmt: skip


def _num(value: float) -> str:
    return format(value, ".17g")


def _column(p: str, column: FilterColumn) -> str:
    attrs = f' colId="{column.column_id}"'
    if column.hidden_button:
        attrs += ' hiddenButton="1"'
    if not column.show_button:
        attrs += ' showButton="0"'
    body = ""
    if column.values or column.blank or column.date_groups:
        blank = ' blank="1"' if column.blank else ""
        inner = "".join(f'<{p}filter val="{_esc(v)}"/>' for v in column.values)
        for g in column.date_groups:
            parts = [("year", g.year), ("month", g.month), ("day", g.day), ("hour", g.hour),
                     ("minute", g.minute), ("second", g.second)]  # fmt: skip
            inner += (f"<{p}dateGroupItem" + "".join(f' {k}="{v}"' for k, v in parts
                                                     if v is not None)
                      + f' dateTimeGrouping="{g.grouping}"/>')  # fmt: skip
        body += f"<{p}filters{blank}>{inner}</{p}filters>" if inner else f"<{p}filters{blank}/>"
    if column.custom:
        joined = ' and="1"' if column.custom_and else ""
        inner = ""
        for c in column.custom:
            op = "" if c.operator == "equal" else f' operator="{c.operator}"'
            val = f' val="{_esc(c.value)}"' if c.value is not None else ""
            inner += f"<{p}customFilter{op}{val}/>"
        body += f"<{p}customFilters{joined}>{inner}</{p}customFilters>"
    top = column.top10
    if top is not None:
        attrs10 = ("" if top.top else ' top="0"') + (' percent="1"' if top.percent else "")
        attrs10 += f' val="{_num(top.value)}"'
        if top.filter_value is not None:
            attrs10 += f' filterVal="{_num(top.filter_value)}"'
        body += f"<{p}top10{attrs10}/>"
    if column.dynamic is not None:
        d = column.dynamic
        extra = (f' val="{_num(d.value)}"' if d.value is not None else "") + (
            f' maxVal="{_num(d.max_value)}"' if d.max_value is not None else "")  # fmt: skip
        body += f'<{p}dynamicFilter type="{d.type}"{extra}/>'
    if column.color is not None:
        c2 = column.color
        dxf = f' dxfId="{c2.dxf_id}"' if c2.dxf_id is not None else ""
        cell = "" if c2.cell_color else ' cellColor="0"'
        body += f"<{p}colorFilter{dxf}{cell}/>"
    if column.icon is not None:
        icon = column.icon
        iid = f' iconId="{icon.icon_id}"' if icon.icon_id is not None else ""
        body += f'<{p}iconFilter iconSet="{icon.icon_set}"{iid}/>'
    return (
        f"<{p}filterColumn{attrs}>{body}</{p}filterColumn>"
        if body
        else f"<{p}filterColumn{attrs}/>"
    )


XLRD2 = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2"


def sort_state_element(p: str, state: SortState, declare: bool = False) -> str:
    """A ``sortState`` element.

    ``declare``: with the ``xlrd2`` namespace declared on it, after its attributes, as Excel
    writes a sheet's own (capture ``filter_sort``) and a table's.
    """
    attrs = (' columnSort="1"' if state.column_sort else "") + (
        ' caseSensitive="1"' if state.case_sensitive else "")  # fmt: skip
    if state.sort_method is not None:
        attrs += f' sortMethod="{state.sort_method}"'
    attrs += f' ref="{state.ref}"'
    if declare:
        attrs += f' xmlns:xlrd2="{XLRD2}"'
    body = ""
    for c in state.conditions:
        a = ' descending="1"' if c.descending else ""
        if c.sort_by != "value":
            a += f' sortBy="{c.sort_by}"'
        a += f' ref="{c.ref}"'
        if c.custom_list is not None:
            a += f' customList="{_esc(c.custom_list)}"'
        if c.dxf_id is not None:
            a += f' dxfId="{c.dxf_id}"'
        if c.icon_set is not None:
            a += f' iconSet="{c.icon_set}"'
        if c.icon_id is not None:
            a += f' iconId="{c.icon_id}"'
        body += f"<{p}sortCondition{a}/>"
    return f"<{p}sortState{attrs}>{body}</{p}sortState>"


def autofilter_element(p: str, autofilter: AutoFilter) -> str:
    """An ``autoFilter`` element, its sort state inside it where given."""
    if autofilter.ref is None:
        raise ValueError("an AutoFilter needs its range")
    body = "".join(_column(p, c) for c in autofilter.columns)
    if autofilter.sort_state is not None:
        body += sort_state_element(p, autofilter.sort_state)
    head = f'<{p}autoFilter ref="{autofilter.ref}"'
    return f"{head}>{body}</{p}autoFilter>" if body else f"{head}/>"


def _replace(name: str, make: object) -> Stage:
    after = ORDER[ORDER.index(name) + 1 :]

    def text(prefix: bytes) -> bytes:
        return make(prefix.decode()).encode() if callable(make) else b""

    hooks: dict[str, Hook] = {name: lambda element, prefix: text(prefix)}
    inserts: dict[str, Insert] = {name: (after, text)}
    return hooks, inserts


def autofilter_stage(autofilter: AutoFilter | None) -> Stage:
    """The hook and insert that set (``None``: remove) a sheet's ``autoFilter``."""
    make = None if autofilter is None else (lambda p: autofilter_element(p, autofilter))
    return _replace("autoFilter", make)


def sort_state_stage(state: SortState | None) -> Stage:
    """The hook and insert that set (``None``: remove) a sheet's own ``sortState``."""
    make = None if state is None else (lambda p: sort_state_element(p, state, declare=True))
    return _replace("sortState", make)


def table_sort_xml(data: bytes, state: SortState | None) -> bytes:
    """A table part with its own ``sortState`` set (``None``: removed).

    Placed after the table's ``autoFilter`` (before ``tableColumns`` without one), the
    namespace ``xlrd2`` declared on it, as Excel writes a table a person sorts; a sort state
    inside the ``autoFilter`` is left alone.
    """
    root = re.search(rb"<(?P<p>[\w.-]+:)?table\b[^>]*>", data)
    if root is None:
        raise ValueError("the table part is not as Excel writes it")
    prefix = root["p"] or b""
    p = re.escape(prefix)
    start = root.end()
    autofilter = re.compile(rb"\s*<" + p + rb"autoFilter\b(?:[^>]*/>|.*?</" + p
                            + rb"autoFilter>)", re.S).match(data, start)  # fmt: skip
    if autofilter is not None:
        start = autofilter.end()
    own = re.compile(rb"\s*<" + p + rb"sortState\b(?:[^>]*/>|.*?</" + p + rb"sortState>)",
                     re.S).match(data, start)  # fmt: skip
    end = own.end() if own is not None else start
    made = b"" if state is None else sort_state_element(prefix.decode(), state, True).encode()
    return data[:start] + made + data[end:]
