###############################################################################
#
# literal.py - Public alias module for the literal/untrusted write channel.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c) 2013-2026, John McNamara, jmcnamara@cpan.org
#

from xlsxwriter.untrusted import (  # noqa: F401
    Formula,
    Literal,
    LiteralString,
    Marked,
    MarkedString,
    MarkedText,
    SourceMarked,
    TrustedFormula,
    Untrusted,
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
    "LiteralString",
    "Marked",
    "MarkedString",
    "MarkedText",
    "SourceMarked",
    "TrustedFormula",
    "Untrusted",
    "UntrustedDate",
    "UntrustedNull",
    "UntrustedNumber",
    "UntrustedText",
    "literal",
    "mark",
    "mark_untrusted",
    "validate_literal_text",
]
