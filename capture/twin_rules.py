"""The sources of ``capture/binary_twins.py`` for a sheet's rules and hyperlinks, written as XML.

- ``formats``: conditional formats of every kind the format's first version has, their options one
  by one, over one range and over several.
- ``formats_2010``: those of Excel 2010: data bars with a base rule and without, their borders,
  axes, directions and negative colors, icon sets of its own and custom ones, formulas that refer
  to another sheet.
- ``validation``: every type, comparison, alert and option, texts, and lists on another sheet,
  Excel 2010's form of them included.
- ``links``: hyperlinks to a web page, a file, an e-mail address and a place in the workbook, with
  and without a tooltip and a text to display.
"""

from __future__ import annotations

from pathlib import Path

from capture.twin_layouts import ROW, Sheet, rewrite, written

X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
RULES = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"
CHECKS = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"
JOINED = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"
LOOKS = (
    '<dxfs count="3"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor '
    'rgb="FFFFC7CE"/></patternFill></fill></dxf><dxf><font><b/></font></dxf><dxf><border><left '
    'style="thin"><color rgb="FF0000FF"/></left></border></dxf></dxfs>'
)
CELLS = "".join(
    f'<row r="{r}">' + "".join(f'<c r="{c}{r}"><v>{r * k - 6}</v></c>' for k, c in
                               enumerate("ABCDEF", 1)) + "</row>" for r in range(1, 13)
)  # fmt: skip
OPERATORS = ("between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan",
             "greaterThanOrEqual", "lessThanOrEqual")  # fmt: skip
PERIODS = ("today", "yesterday", "tomorrow", "last7Days", "thisMonth", "lastMonth", "nextMonth",
           "thisWeek", "lastWeek", "nextWeek")  # fmt: skip


def _styled(path: Path) -> None:
    def looks(text: str) -> str:
        assert '<dxfs count="0"/>' in text
        return text.replace('<dxfs count="0"/>', LOOKS)

    rewrite(path, {"xl/styles.xml": looks})


def _values(*items: str) -> str:
    """``cfvo`` elements, each a type and, behind a space, its value."""
    out = ""
    for item in items:
        kind, _, value = item.partition(" ")
        out += f'<cfvo type="{kind}"' + (f' val="{value}"' if value else "") + "/>"
    return out


def formats(path: Path) -> None:
    priority = 0

    def rule(attributes: str, inside: str = "") -> str:
        nonlocal priority
        priority += 1
        return f'<cfRule {attributes} priority="{priority}">{inside}</cfRule>'

    def on(where: str, *rules: str) -> str:
        return f'<conditionalFormatting sqref="{where}">{"".join(rules)}</conditionalFormatting>'

    def f(*texts: str) -> str:
        return "".join(f"<formula>{t}</formula>" for t in texts)

    compared = "".join(
        on(f"A{k + 1}:F{k + 1}", rule(f'type="cellIs" dxfId="{k % 3}" operator="{o}"',
                                      f("1", "5") if k < 2 else f("$B$1")))
        for k, o in enumerate(OPERATORS)
    )  # fmt: skip
    formulas = "".join((
        on("B2:C5", rule('type="expression" dxfId="0" stopIfTrue="1"', f("A1&gt;$A1")),
           rule('type="expression" dxfId="1"', f("MOD(ROW(),2)=0"))),
        on("D5:D9 B7:B8 F1", rule('type="expression" dxfId="2"', f("AND(D5&gt;0,A$1&lt;D4)"))),
        on("A11 A10", rule('type="expression" dxfId="0"', f("SUM(A$10:A11)&gt;0"))),
        on("E:E", rule('type="expression" dxfId="0"', f('E1="x &amp; y"'))),
        on("A12:F12", rule('type="expression"', f("TRUE"))),
        on("XFD1048576", rule('type="expression" dxfId="1"', f("A1&gt;XFD1048576"))),
    ))  # fmt: skip
    about = "".join((
        on("A1:A9", rule('type="top10" dxfId="0" rank="10"'),
           rule('type="top10" dxfId="1" percent="1" rank="25"'),
           rule('type="top10" dxfId="2" bottom="1" rank="3"'),
           rule('type="top10" dxfId="0" percent="1" bottom="1" rank="5"')),
        on("B1:B9", rule('type="aboveAverage" dxfId="0"'),
           rule('type="aboveAverage" dxfId="1" aboveAverage="0"'),
           rule('type="aboveAverage" dxfId="0" equalAverage="1"'),
           rule('type="aboveAverage" dxfId="1" aboveAverage="0" equalAverage="1"'),
           rule('type="aboveAverage" dxfId="0" stdDev="2"'),
           rule('type="aboveAverage" dxfId="1" aboveAverage="0" stdDev="1"')),
        on("C1:C9", rule('type="duplicateValues" dxfId="0"'),
           rule('type="uniqueValues" dxfId="1"')),
        on("D1:D9", rule('type="containsText" dxfId="0" operator="containsText" text="a&amp;b"',
                         f('NOT(ISERROR(SEARCH("a&amp;b",D1)))')),
           rule('type="notContainsText" dxfId="0" operator="notContains" text="x"',
                f('ISERROR(SEARCH("x",D1))')),
           rule('type="beginsWith" dxfId="0" operator="beginsWith" text="x"',
                f('LEFT(D1,LEN("x"))="x"')),
           rule('type="endsWith" dxfId="0" operator="endsWith" text="x"',
                f('RIGHT(D1,LEN("x"))="x"'))),
        on("E1:E9", rule('type="containsBlanks" dxfId="0"', f("LEN(TRIM(E1))=0")),
           rule('type="notContainsBlanks" dxfId="0"', f("LEN(TRIM(E1))&gt;0")),
           rule('type="containsErrors" dxfId="1"', f("ISERROR(E1)")),
           rule('type="notContainsErrors" dxfId="1"', f("NOT(ISERROR(E1))"))),
        on("F1:F9", *(rule(f'type="timePeriod" dxfId="0" timePeriod="{p}"',
                           f("FLOOR(F1,1)=TODAY()")) for p in PERIODS)),
    ))  # fmt: skip
    red, blue = '<color rgb="FFF8696B"/>', '<color theme="4" tint="0.39997558519241921"/>'

    def scale(values: str, colors: str) -> str:
        return rule('type="colorScale"', f"<colorScale>{values}{colors}</colorScale>")

    def bar(attributes: str, values: str) -> str:
        return rule('type="dataBar"', f"<dataBar {attributes}>{values}{blue}</dataBar>")

    def icons(attributes: str, values: str) -> str:
        return rule('type="iconSet"', f"<iconSet {attributes}>{values}</iconSet>")

    three = _values("percent 0", "percent 33", "percent 67")
    drawn = "".join((
        on("A1:A9", scale(_values("min", "max"), red + blue)),
        on("B1:B9", scale(_values("num -1.5", "percentile 50", "percent 90"), red + blue + red)),
        on("C1:C9", scale(_values("formula $A$1", "formula $A$1+1"), red + blue)),
        on("D1:D9", bar("", _values("min", "max"))),
        on("E1:E9", bar('minLength="0" maxLength="100" showValue="0"',
                        _values("num 0", "percentile 95"))),
        on("F1:F9", icons("", three)),
        *(on(f"{c}10:{c}12", icons(f'iconSet="{name}"', _values(*(
            f"percent {round(100 * k / int(name[0]))}" for k in range(int(name[0]))))))
          for c, name in zip("ABCDEF", ("3Arrows", "4Rating", "5Quarters", "3Symbols2", "4Arrows",
                                        "5ArrowsGray"), strict=True)),
        on("J1:J9", scale(_values("num 0.1", "num 0.0001", "num 0.333333333333333"),
                          red + blue + red)),
        on("K1:K9", bar("", _values("num 1E+20", "percent 12.3"))),
        on("H1:H9", icons('showValue="0" reverse="1"', three)),
        on("I1:I9", icons('iconSet="3Flags" percent="0"', '<cfvo type="num" val="0"/>'
                          '<cfvo type="num" val="2.5" gte="0"/>'
                          '<cfvo type="formula" val="$A$3" gte="0"/>')),
    ))  # fmt: skip
    names = ("3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs",
             "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating",
             "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters")  # fmt: skip
    icon_sets = "".join(
        on(f"A{k}:F{k}", icons(f'iconSet="{name}"', _values(*(
            f"percent {20 * j}" for j in range(int(name[0]))))))
        for k, name in enumerate(names, 1)
    )  # fmt: skip
    written(
        path,
        [
            (name, "", CELLS, tail)
            for name, tail in (
                ("Icons", icon_sets),
                ("Compared", compared),
                ("Formulas", formulas),
                ("About", about),
                ("Drawn", drawn),
            )
        ],
    )
    _styled(path)  # fmt: skip


def _extension(uri: str, inside: str) -> str:
    return f'<ext xmlns:x14="{X14}" xmlns:xm="{XM}" uri="{uri}">{inside}</ext>'


def formats_2010(path: Path) -> None:
    def later(items: list[tuple[str, str, str]]) -> str:
        """The extension's formats: each its ranges, its rule's attributes and its content."""
        held = "".join(
            f"<x14:conditionalFormatting><x14:cfRule {attributes}>{inside}</x14:cfRule>"
            f"<xm:sqref>{where}</xm:sqref></x14:conditionalFormatting>"
            for where, attributes, inside in items
        )
        named = f"<x14:conditionalFormattings>{held}</x14:conditionalFormattings>"
        return f"<extLst>{_extension(RULES, named)}</extLst>"

    def value(kind: str, text: str = "", more: str = "") -> str:
        inside = f"<xm:f>{text}</xm:f>" if text else ""
        return f'<x14:cfvo type="{kind}"{more}>{inside}</x14:cfvo>'

    def bar(attributes: str, colors: str, ends: str = "") -> str:
        ends = ends or value("autoMin") + value("autoMax")
        return f"<x14:dataBar {attributes}>{ends}{colors}</x14:dataBar>"

    fill = '<x14:fillColor rgb="FF638EC6"/>'
    edge = '<x14:borderColor rgb="FF123456"/>'
    below = '<x14:negativeFillColor rgb="FFFF0000"/>'
    below_edge = '<x14:negativeBorderColor rgb="FF00B050"/>'
    axis = '<x14:axisColor rgb="FF000000"/>'
    bars = [
        ('minLength="0" maxLength="100"', below + axis, ""),
        ('minLength="0" maxLength="100" border="1" negativeBarBorderColorSameAsPositive="0"',
         edge + below + below_edge + axis, ""),
        ('gradient="0" direction="rightToLeft" axisPosition="middle"', below + axis, ""),
        ('direction="leftToRight" axisPosition="none" negativeBarColorSameAsPositive="1"', "", ""),
        ('minLength="5" maxLength="80" showValue="0"', below + axis,
         value("num", "-2.5") + value("formula", "$A$2+1")),
        ("", below + axis, value("percent", "10") + value("percentile", "90")),
    ]  # fmt: skip
    guids = [f"{{0000000{k}-1111-2222-3333-44445555666{k}}}" for k in range(len(bars))]
    joined = "".join(
        f'<conditionalFormatting sqref="{c}1:{c}9"><cfRule type="dataBar" priority="{k + 1}">'
        f'<dataBar>{_values("min", "max")}<color rgb="FF638EC6"/></dataBar><extLst><ext '
        f'xmlns:x14="{X14}" uri="{JOINED}"><x14:id>{guids[k]}</x14:id></ext></extLst></cfRule>'
        "</conditionalFormatting>"
        for k, c in enumerate("ABCDEF")
    ) + later([(f"{c}1:{c}9", f'type="dataBar" id="{guids[k]}"', bar(*bars[k]))
               for k, c in enumerate("ABCDEF")])  # fmt: skip
    own = (value("percent", "0"), value("percent", "33"), value("percent", "67", ' gte="0"'))
    look = '<x14:dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor '
    look += 'rgb="FFFFC7CE"/></patternFill></fill></x14:dxf>'
    custom = "".join(
        f'<x14:cfIcon iconSet="{name}" iconId="{k}"/>'
        for name, k in (("3Arrows", 2), ("NoIcons", 0), ("5Boxes", 4))
    )
    alone = later([
        ("A1:A9", 'type="iconSet" priority="1" id="{00000000-0000-0000-0000-00000000000A}"',
         f'<x14:iconSet iconSet="3Stars">{"".join(own)}</x14:iconSet>'),
        ("B1:B9", 'type="iconSet" priority="2" id="{00000000-0000-0000-0000-00000000000B}"',
         f'<x14:iconSet iconSet="3Triangles" showValue="0" reverse="1">{"".join(own)}'
         "</x14:iconSet>"),
        ("C1:C9 E1:E4", 'type="iconSet" priority="3" '
         'id="{00000000-0000-0000-0000-00000000000C}"',
         f'<x14:iconSet custom="1">{"".join(own)}{custom}</x14:iconSet>'),
        ("D3:D9", 'type="expression" priority="4" id="{00000000-0000-0000-0000-00000000000D}"',
         f"<xm:f>D3&gt;Joined!$A$1</xm:f>{look}"),
        ("D3:D9", 'type="cellIs" priority="5" operator="between" stopIfTrue="1" '
         'id="{00000000-0000-0000-0000-00000000000E}"',
         f"<xm:f>Joined!A1</xm:f><xm:f>Joined!$B$2</xm:f>{look}"),
        ("F1:F9", 'type="containsText" priority="6" operator="containsText" '
         'id="{00000000-0000-0000-0000-00000000000F}"',
         f"<xm:f>NOT(ISERROR(SEARCH(Joined!$A$1,F1)))</xm:f><xm:f>Joined!$A$1</xm:f>{look}"),
        ("G1:G9", 'type="colorScale" priority="7" id="{00000000-0000-0000-0000-000000000010}"',
         f"<x14:colorScale>{value('formula', 'Joined!$A$1')}{value('max')}"
         '<x14:color rgb="FFF8696B"/><x14:color theme="4"/></x14:colorScale>'),
        ("H1:H9", 'type="dataBar" priority="8" id="{00000000-0000-0000-0000-000000000011}"',
         bar('border="1"', fill + edge + below + axis,
             value("formula", "Joined!$A$1") + value("autoMax"))),
    ])  # fmt: skip
    written(path, [("Joined", "", CELLS, joined), ("Alone", "", CELLS, alone)])
    _styled(path)


def validation(path: Path) -> None:
    def check(where: str, attributes: str, *formulas: str) -> str:
        inside = "".join(f"<formula{k}>{t}</formula{k}>" for k, t in enumerate(formulas, 1))
        return f'<dataValidation {attributes} sqref="{where}">{inside}</dataValidation>'

    shown = 'allowBlank="1" showInputMessage="1" showErrorMessage="1"'
    checks = [
        *(check(f"A{k + 1}", f'type="whole" operator="{o}" {shown}',
                *(("1", "10") if k < 2 else ("5",))) for k, o in enumerate(OPERATORS)),
        *(check(f"B{k + 1}", f'type="{kind}" {shown}', "1", "2.5") for k, kind in
          enumerate(("decimal", "date", "time", "textLength"))),
        check("B5", f'type="custom" {shown}', "ISNUMBER(A5)"),
        check("B6", 'type="none" showInputMessage="1" promptTitle="Title" prompt="Say&#10;it"'),
        check("C1", f'type="list" {shown}', '"one,two &amp; three,""4"""'),
        check("C2", f'type="list" {shown} showDropDown="1"', "$A$1:$A$5"),
        check("C3", f'type="list" {shown}', "Data!$B$1:$B$4"),
        check("C4:C6 E2 F1:F1048576", f'type="custom" {shown}', "C4&gt;$A4+B$1"),
        check("D1", 'type="whole" errorStyle="warning" operator="equal" showErrorMessage="1" '
              'errorTitle="No &lt;way&gt;" error="_x0041_ &amp; more"', "1"),
        check("D2", 'type="whole" errorStyle="information" operator="equal"', "1"),
        check("D3", 'type="any" imeMode="hiragana"'.replace('type="any" ', "")),
        check("D4", f'type="whole" operator="equal" imeMode="disabled" {shown}', "A1"),
    ]  # fmt: skip
    first = f'<dataValidations count="{len(checks)}">{"".join(checks)}</dataValidations>'
    closed = '<dataValidations count="1" disablePrompts="1" xWindow="100" yWindow="200">'
    closed += check("A1", 'type="whole" operator="equal"', "1") + "</dataValidations>"
    held = (
        '<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" '
        'showErrorMessage="1" prompt="Pick"><x14:formula1><xm:f>Checks!$A$1:$A$5</xm:f>'
        "</x14:formula1><xm:sqref>A1:A5 C3</xm:sqref></x14:dataValidation>"
        '<x14:dataValidation type="decimal" operator="notBetween" errorStyle="warning">'
        "<x14:formula1><xm:f>Checks!A1</xm:f></x14:formula1><x14:formula2><xm:f>Checks!$B$1+1"
        "</xm:f></x14:formula2><xm:sqref>B2:B9</xm:sqref></x14:dataValidation>"
    )
    named = f'<x14:dataValidations count="2">{held}</x14:dataValidations>'
    later = f"<extLst>{_extension(CHECKS, named)}</extLst>"
    modes = ("on", "off", "disabled", "hiragana", "fullKatakana", "halfKatakana", "fullAlpha",
             "halfAlpha", "fullHangul", "halfHangul")  # fmt: skip
    entered = "".join(check(f"A{k}", f'type="whole" operator="equal" imeMode="{mode}"', "1")
                      for k, mode in enumerate(modes, 1))  # fmt: skip
    entered = f'<dataValidations count="{len(modes)}">{entered}</dataValidations>'
    sheets: list[Sheet] = [
        ("Data", "", CELLS, ""), ("Checks", "", CELLS, first), ("Closed", "", ROW, closed),
        ("Later", "", ROW, later), ("Input", "", ROW, entered),
    ]  # fmt: skip
    written(path, sheets)


def links(path: Path) -> None:
    import datetime

    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    wb.set_properties({"created": datetime.datetime(2026, 1, 1)})
    ws = wb.add_worksheet("Data")
    wb.add_worksheet("Two words")
    wb.define_name("Place", "=Data!$A$1")
    for row, (url, text, tip) in enumerate((
        ("https://example.com/", None, None), ("https://example.com/a?b=1&c=2#part", "A & b", None),
        ("mailto:someone@example.com", "Write", "Send a <note>"),
        ("internal:'Two words'!B2:C3", "There", None), ("internal:Place", "A name", "To A1"),
        ("external:other.xlsx", "File", None), ("external:other.xlsx#Sheet1!A1", "In a file", None),
        ("https://example.com/", "Again", "Second"),
    )):  # fmt: skip
        ws.write_url(row, 0, url, None, text, tip)
    wb.close()

    def wide(text: str) -> str:
        return text.replace('<hyperlink ref="A2"', '<hyperlink ref="A2:C2"')

    rewrite(path, {"xl/worksheets/sheet1.xml": wide})


SOURCES = {
    "formats": formats, "formats_2010": formats_2010, "validation": validation, "links": links,
}  # fmt: skip
