"""Excel's built-in cell styles, as it adds them to a workbook (generated; do not edit).

Written by ``tools/builtin_styles.py`` from captures ``cell_style_defs`` (both platforms;
``tests/test_builtin_styles.py`` checks it holds what the tool derives). A style's ``font`` is
``normal``, ``hyperlink``, or a record (``<sz/>`` and ``<name/>`` to fill in) with the theme font
it names (``minor``, ``major``); ``sizes`` gives its size per platform, ``None`` where none was
captured; ``mac`` says whether Excel for Mac's style was reached and recorded.
"""

from __future__ import annotations

from typing import Any

STYLES: dict[str, dict[str, Any]] = {
    "20% - Accent1": {
        "alignment": None,
        "border": None,
        "builtin_id": 30,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="4" '
        'tint="0.79998168889431442"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "20% - Accent2": {
        "alignment": None,
        "border": None,
        "builtin_id": 34,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="5" '
        'tint="0.79998168889431442"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "20% - Accent3": {
        "alignment": None,
        "border": None,
        "builtin_id": 38,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="6" '
        'tint="0.79998168889431442"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "20% - Accent4": {
        "alignment": None,
        "border": None,
        "builtin_id": 42,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="7" '
        'tint="0.79998168889431442"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "20% - Accent5": {
        "alignment": None,
        "border": None,
        "builtin_id": 46,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="8" '
        'tint="0.79998168889431442"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "20% - Accent6": {
        "alignment": None,
        "border": None,
        "builtin_id": 50,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="9" '
        'tint="0.79998168889431442"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "40% - Accent1": {
        "alignment": None,
        "border": None,
        "builtin_id": 31,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="4" '
        'tint="0.59999389629810485"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "40% - Accent2": {
        "alignment": None,
        "border": None,
        "builtin_id": 35,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="5" '
        'tint="0.59999389629810485"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "40% - Accent3": {
        "alignment": None,
        "border": None,
        "builtin_id": 39,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="6" '
        'tint="0.59999389629810485"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "40% - Accent4": {
        "alignment": None,
        "border": None,
        "builtin_id": 43,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="7" '
        'tint="0.59999389629810485"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "40% - Accent5": {
        "alignment": None,
        "border": None,
        "builtin_id": 47,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="8" '
        'tint="0.59999389629810485"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "40% - Accent6": {
        "alignment": None,
        "border": None,
        "builtin_id": 51,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="9" '
        'tint="0.59999389629810485"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "60% - Accent1": {
        "alignment": None,
        "border": None,
        "builtin_id": 32,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="4" '
        'tint="0.39997558519241921"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "60% - Accent2": {
        "alignment": None,
        "border": None,
        "builtin_id": 36,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="5" '
        'tint="0.39997558519241921"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "60% - Accent3": {
        "alignment": None,
        "border": None,
        "builtin_id": 40,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="6" '
        'tint="0.39997558519241921"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "60% - Accent4": {
        "alignment": None,
        "border": None,
        "builtin_id": 44,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="7" '
        'tint="0.39997558519241921"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "60% - Accent5": {
        "alignment": None,
        "border": None,
        "builtin_id": 48,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="8" '
        'tint="0.39997558519241921"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "60% - Accent6": {
        "alignment": None,
        "border": None,
        "builtin_id": 52,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="9" '
        'tint="0.39997558519241921"/><bgColor '
        'indexed="65"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "Accent1": {
        "alignment": None,
        "border": None,
        "builtin_id": 29,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="4"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="0"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "Accent2": {
        "alignment": None,
        "border": None,
        "builtin_id": 33,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="5"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="0"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "Accent3": {
        "alignment": None,
        "border": None,
        "builtin_id": 37,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="6"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="0"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "Accent4": {
        "alignment": None,
        "border": None,
        "builtin_id": 41,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="7"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="0"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "Accent5": {
        "alignment": None,
        "border": None,
        "builtin_id": 45,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="8"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="0"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "Accent6": {
        "alignment": None,
        "border": None,
        "builtin_id": 49,
        "fill": '<fill><patternFill patternType="solid"><fgColor theme="9"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="0"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": False,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": "11"},
    },
    "Bad": {
        "alignment": None,
        "border": None,
        "builtin_id": 27,
        "fill": '<fill><patternFill patternType="solid"><fgColor '
        'rgb="FFFFC7CE"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color rgb="FF9C0006"/><name/><family val="2"/><scheme '
            'val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "12", "windows": "11"},
    },
    "Calculation": {
        "alignment": None,
        "border": '<border><left style="thin"><color rgb="FF7F7F7F"/></left><right '
        'style="thin"><color rgb="FF7F7F7F"/></right><top style="thin"><color '
        'rgb="FF7F7F7F"/></top><bottom style="thin"><color '
        'rgb="FF7F7F7F"/></bottom><diagonal/></border>',
        "builtin_id": 22,
        "fill": '<fill><patternFill patternType="solid"><fgColor '
        'rgb="FFF2F2F2"/></patternFill></fill>',
        "flags": (("applyNumberFormat", "0"), ("applyAlignment", "0"), ("applyProtection", "0")),
        "font": (
            '<font><b/><sz/><color rgb="FFFA7D00"/><name/><family val="2"/><scheme '
            'val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "12", "windows": "11"},
    },
    "Check Cell": {
        "alignment": None,
        "border": '<border><left style="double"><color rgb="FF3F3F3F"/></left><right '
        'style="double"><color rgb="FF3F3F3F"/></right><top '
        'style="double"><color rgb="FF3F3F3F"/></top><bottom '
        'style="double"><color rgb="FF3F3F3F"/></bottom><diagonal/></border>',
        "builtin_id": 23,
        "fill": '<fill><patternFill patternType="solid"><fgColor '
        'rgb="FFA5A5A5"/></patternFill></fill>',
        "flags": (("applyNumberFormat", "0"), ("applyAlignment", "0"), ("applyProtection", "0")),
        "font": (
            '<font><b/><sz/><color theme="0"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "12", "windows": "11"},
    },
    "Comma": {
        "alignment": None,
        "border": None,
        "builtin_id": 3,
        "fill": None,
        "flags": (
            ("applyFont", "0"),
            ("applyFill", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": "normal",
        "mac": True,
        "number_format": (
            43,
            '<numFmt numFmtId="43" formatCode="_(* #,##0.00_);_(* '
            '\\(#,##0.00\\);_(* &quot;-&quot;??_);_(@_)"/>',
        ),
        "sizes": {"mac": None, "windows": None},
    },
    "Comma [0]": {
        "alignment": None,
        "border": None,
        "builtin_id": 6,
        "fill": None,
        "flags": (
            ("applyFont", "0"),
            ("applyFill", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": "normal",
        "mac": True,
        "number_format": (
            41,
            '<numFmt numFmtId="41" formatCode="_(* #,##0_);_(* '
            '\\(#,##0\\);_(* &quot;-&quot;_);_(@_)"/>',
        ),
        "sizes": {"mac": None, "windows": None},
    },
    "Currency": {
        "alignment": None,
        "border": None,
        "builtin_id": 4,
        "fill": None,
        "flags": (
            ("applyFont", "0"),
            ("applyFill", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": "normal",
        "mac": True,
        "number_format": (
            44,
            '<numFmt numFmtId="44" formatCode="_(&quot;$&quot;* '
            "#,##0.00_);_(&quot;$&quot;* \\(#,##0.00\\);_(&quot;$&quot;* "
            '&quot;-&quot;??_);_(@_)"/>',
        ),
        "sizes": {"mac": None, "windows": None},
    },
    "Currency [0]": {
        "alignment": None,
        "border": None,
        "builtin_id": 7,
        "fill": None,
        "flags": (
            ("applyFont", "0"),
            ("applyFill", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": "normal",
        "mac": True,
        "number_format": (
            42,
            '<numFmt numFmtId="42" formatCode="_(&quot;$&quot;* '
            "#,##0_);_(&quot;$&quot;* \\(#,##0\\);_(&quot;$&quot;* "
            '&quot;-&quot;_);_(@_)"/>',
        ),
        "sizes": {"mac": None, "windows": None},
    },
    "Explanatory Text": {
        "alignment": None,
        "border": None,
        "builtin_id": 53,
        "fill": None,
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyFill", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><i/><sz/><color rgb="FF7F7F7F"/><name/><family '
            'val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "12", "windows": "11"},
    },
    "Good": {
        "alignment": None,
        "border": None,
        "builtin_id": 26,
        "fill": '<fill><patternFill patternType="solid"><fgColor '
        'rgb="FFC6EFCE"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color rgb="FF006100"/><name/><family val="2"/><scheme '
            'val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "12", "windows": "11"},
    },
    "Heading 1": {
        "alignment": None,
        "border": '<border><left/><right/><top/><bottom style="thick"><color '
        'theme="4"/></bottom><diagonal/></border>',
        "builtin_id": 16,
        "fill": None,
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyFill", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><b/><sz/><color theme="3"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "15", "windows": "15"},
    },
    "Heading 2": {
        "alignment": None,
        "border": '<border><left/><right/><top/><bottom style="thick"><color theme="4" '
        'tint="0.499984740745262"/></bottom><diagonal/></border>',
        "builtin_id": 17,
        "fill": None,
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyFill", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><b/><sz/><color theme="3"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "13", "windows": "13"},
    },
    "Heading 3": {
        "alignment": None,
        "border": '<border><left/><right/><top/><bottom style="medium"><color theme="4" '
        'tint="0.39997558519241921"/></bottom><diagonal/></border>',
        "builtin_id": 18,
        "fill": None,
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyFill", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><b/><sz/><color theme="3"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "11", "windows": "11"},
    },
    "Heading 4": {
        "alignment": None,
        "border": None,
        "builtin_id": 19,
        "fill": None,
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyFill", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><b/><sz/><color theme="3"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "11", "windows": "11"},
    },
    "Hyperlink": {
        "alignment": None,
        "border": None,
        "builtin_id": 8,
        "fill": None,
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyFill", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": "hyperlink",
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": None},
    },
    "Input": {
        "alignment": None,
        "border": '<border><left style="thin"><color rgb="FF7F7F7F"/></left><right '
        'style="thin"><color rgb="FF7F7F7F"/></right><top style="thin"><color '
        'rgb="FF7F7F7F"/></top><bottom style="thin"><color '
        'rgb="FF7F7F7F"/></bottom><diagonal/></border>',
        "builtin_id": 20,
        "fill": '<fill><patternFill patternType="solid"><fgColor '
        'rgb="FFFFCC99"/></patternFill></fill>',
        "flags": (("applyNumberFormat", "0"), ("applyAlignment", "0"), ("applyProtection", "0")),
        "font": (
            '<font><sz/><color rgb="FF3F3F76"/><name/><family val="2"/><scheme '
            'val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "12", "windows": "11"},
    },
    "Linked Cell": {
        "alignment": None,
        "border": '<border><left/><right/><top/><bottom style="double"><color '
        'rgb="FFFF8001"/></bottom><diagonal/></border>',
        "builtin_id": 24,
        "fill": None,
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyFill", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color rgb="FFFA7D00"/><name/><family val="2"/><scheme '
            'val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "12", "windows": "11"},
    },
    "Neutral": {
        "alignment": None,
        "border": None,
        "builtin_id": 28,
        "fill": '<fill><patternFill patternType="solid"><fgColor '
        'rgb="FFFFEB9C"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color rgb="FF9C5700"/><name/><family val="2"/><scheme '
            'val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "12", "windows": "11"},
    },
    "Note": {
        "alignment": None,
        "border": '<border><left style="thin"><color rgb="FFB2B2B2"/></left><right '
        'style="thin"><color rgb="FFB2B2B2"/></right><top style="thin"><color '
        'rgb="FFB2B2B2"/></top><bottom style="thin"><color '
        'rgb="FFB2B2B2"/></bottom><diagonal/></border>',
        "builtin_id": 10,
        "fill": '<fill><patternFill patternType="solid"><fgColor '
        'rgb="FFFFFFCC"/></patternFill></fill>',
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyFont", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": "normal",
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": None, "windows": None},
    },
    "Output": {
        "alignment": None,
        "border": '<border><left style="thin"><color rgb="FF3F3F3F"/></left><right '
        'style="thin"><color rgb="FF3F3F3F"/></right><top style="thin"><color '
        'rgb="FF3F3F3F"/></top><bottom style="thin"><color '
        'rgb="FF3F3F3F"/></bottom><diagonal/></border>',
        "builtin_id": 21,
        "fill": '<fill><patternFill patternType="solid"><fgColor '
        'rgb="FFF2F2F2"/></patternFill></fill>',
        "flags": (("applyNumberFormat", "0"), ("applyAlignment", "0"), ("applyProtection", "0")),
        "font": (
            '<font><b/><sz/><color rgb="FF3F3F3F"/><name/><family val="2"/><scheme '
            'val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "12", "windows": "11"},
    },
    "Percent": {
        "alignment": None,
        "border": None,
        "builtin_id": 5,
        "fill": None,
        "flags": (
            ("applyFont", "0"),
            ("applyFill", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": "normal",
        "mac": True,
        "number_format": (9, None),
        "sizes": {"mac": None, "windows": None},
    },
    "Title": {
        "alignment": None,
        "border": None,
        "builtin_id": 15,
        "fill": None,
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyFill", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color theme="3"/><name/><family val="2"/><scheme val="major"/></font>',
            "major",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "18", "windows": "18"},
    },
    "Total": {
        "alignment": None,
        "border": '<border><left/><right/><top style="thin"><color theme="4"/></top><bottom '
        'style="double"><color theme="4"/></bottom><diagonal/></border>',
        "builtin_id": 25,
        "fill": None,
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyFill", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><b/><sz/><color theme="1"/><name/><family val="2"/><scheme val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "12", "windows": "11"},
    },
    "Warning Text": {
        "alignment": None,
        "border": None,
        "builtin_id": 11,
        "fill": None,
        "flags": (
            ("applyNumberFormat", "0"),
            ("applyFill", "0"),
            ("applyBorder", "0"),
            ("applyAlignment", "0"),
            ("applyProtection", "0"),
        ),
        "font": (
            '<font><sz/><color rgb="FFFF0000"/><name/><family val="2"/><scheme '
            'val="minor"/></font>',
            "minor",
        ),
        "mac": True,
        "number_format": (0, None),
        "sizes": {"mac": "12", "windows": "11"},
    },
}
