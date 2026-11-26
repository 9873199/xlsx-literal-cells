#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c) 2013-2026, John McNamara, jmcnamara@cpan.org
#
__version__ = "3.3.4"
__VERSION__ = __version__
from xlsxwriter.exceptions import (
    UntrustedCellError,
    UntrustedCellTypeError,
    UntrustedCellValueError,
)
from xlsxwriter.workbook import Workbook
from xlsxwriter.untrusted import (
    Formula,
    LiteralString,
    Marked,
    MarkedString,
    MarkedText,
    SourceMarked,
    TrustedFormula,
    Untrusted,
    UntrustedChannel,
    UntrustedDate,
    UntrustedNull,
    UntrustedNumber,
    UntrustedText,
    literal,
    mark,
)
from xlsxwriter.url import Url

__all__ = [
    "Workbook",
    "Url",
    "Formula",
    "TrustedFormula",
    "Untrusted",
    "UntrustedText",
    "UntrustedNumber",
    "UntrustedDate",
    "UntrustedNull",
    "UntrustedChannel",
    "Marked",
    "MarkedText",
    "MarkedString",
    "SourceMarked",
    "LiteralString",
    "mark",
    "literal",
    "UntrustedCellError",
    "UntrustedCellTypeError",
    "UntrustedCellValueError",
]
