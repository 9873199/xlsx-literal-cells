###############################################################################
#
# security.py - Public alias module for the safe/untrusted write channel.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c) 2013-2026, John McNamara, jmcnamara@cpan.org
#

from xlsxwriter.exceptions import (  # noqa: F401
    UntrustedCellError,
    UntrustedCellTypeError,
    UntrustedCellValueError,
)
from xlsxwriter.untrusted import (  # noqa: F401
    Formula,
    Literal,
    LiteralChannel,
    LiteralString,
    Marked,
    MarkedString,
    MarkedText,
    SafeChannel,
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
    mark_untrusted,
    validate_literal_text,
)

__all__ = [
    "Formula",
    "Literal",
    "LiteralChannel",
    "LiteralString",
    "Marked",
    "MarkedString",
    "MarkedText",
    "SafeChannel",
    "SourceMarked",
    "TrustedFormula",
    "Untrusted",
    "UntrustedCellError",
    "UntrustedCellTypeError",
    "UntrustedCellValueError",
    "UntrustedChannel",
    "UntrustedDate",
    "UntrustedNull",
    "UntrustedNumber",
    "UntrustedText",
    "literal",
    "mark",
    "mark_untrusted",
    "validate_literal_text",
]
