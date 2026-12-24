"""Binary workbooks (``.xlsb``) as the xlsx parts that hold the same thing.

:class:`~xlio._binary._xlsb.BinaryPackage` stands where a :class:`~xlio._package.Package` does and
gives each binary part as the XML part an xlsx file would hold, converted as it is read, so the
rest of xlio reads a binary workbook with the code that reads any other.

``_records`` reads the records of a binary part, ``_tokens`` turns a parsed formula into text,
``_markup`` writes the XML both need and ``_xlsb`` puts them together.
"""
