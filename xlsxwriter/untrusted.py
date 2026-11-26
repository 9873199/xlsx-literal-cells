###############################################################################
#
# untrusted.py - Source-marked values for the safe/literal write channel.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c) 2013-2026, John McNamara, jmcnamara@cpan.org
#

"""
Source-marked cell values and strict validation for untrusted input.

The wrapper types in this module are intentionally not ``str`` subclasses.
That prevents a marked value from silently entering XlsxWriter's historical
string auto-conversion dispatch or becoming a trusted formula/URL merely by
being passed through ``str()``.

Text policy is deliberately content-preserving: leading/trailing whitespace,
line breaks and bidirectional controls are not trimmed or rewritten. Text is
rejected before a batch is committed if it is not in the XML 1.0 character
range or if its UTF-16 length exceeds Excel's 32,767-unit cell limit.

``write_untrusted_row()`` validates the complete row before mutating the
worksheet. In normal mode an exception restores the in-memory row snapshot.
In constant-memory mode, completing a later row may already have streamed the
previous complete row to XlsxWriter's temporary row file; those flushed rows
cannot be rolled back. The failed target row itself is not left half-written.
"""

from decimal import Decimal
from fractions import Fraction
from typing import Any, Optional

from xlsxwriter.exceptions import (
    UntrustedCellTypeError,
    UntrustedCellValueError,
)
from xlsxwriter.utility import _supported_datetime, _utf16_len


EXCEL_STRING_MAX_UTF16_UNITS = 32767

_NUMBER_TYPES = (int, float, Decimal, Fraction)


class Untrusted:
    """A value carrying an external-data source marker.

    The value is retained without modification. Worksheet methods resolve the
    :attr:`kind` and validate/write it through the non-executing channel.
    """

    __slots__ = ("value", "source", "kind")

    def __init__(
        self,
        value: Any = None,
        source: Any = None,
        *,
        kind: Optional[str] = None,
        origin: Any = None,
        source_id: Any = None,
    ) -> None:
        self.value = value
        self.source = source if source is not None else (
            origin if origin is not None else source_id
        )
        self.kind = kind or "auto"

    @property
    def data(self) -> Any:
        """Alias for :attr:`value`."""
        return self.value

    @data.setter
    def data(self, value: Any) -> None:
        self.value = value

    @property
    def origin(self) -> Any:
        """Alias for :attr:`source`."""
        return self.source

    @property
    def text(self) -> str:
        """Text value for text markers."""
        return self.value

    @text.setter
    def text(self, value: str) -> None:
        self.value = value

    @classmethod
    def text(cls, value: str, source: Any = None) -> "Untrusted":
        """Create a source-marked literal text value."""
        return cls(value, source, kind="text")

    @classmethod
    def number(cls, value: Any, source: Any = None) -> "Untrusted":
        """Create a source-marked number value."""
        return cls(value, source, kind="number")

    @classmethod
    def date(cls, value: Any, source: Any = None) -> "Untrusted":
        """Create a source-marked date/time value."""
        return cls(value, source, kind="datetime")

    @classmethod
    def null(cls, source: Any = None) -> "Untrusted":
        """Create a source-marked empty/blank value."""
        return cls(None, source, kind="blank")

    @classmethod
    def blank(cls, source: Any = None) -> "Untrusted":
        """Alias for :meth:`null`."""
        return cls(None, source, kind="blank")

    def resolved_kind(self) -> str:
        """Return the concrete XlsxWriter cell kind for the wrapped value."""
        if self.kind != "auto":
            return self.kind

        value = self.value

        if value is None:
            return "blank"
        if isinstance(value, bool):
            return "boolean"
        if isinstance(value, _NUMBER_TYPES):
            return "number"
        if isinstance(value, str):
            return "text"
        if _supported_datetime(value):
            return "datetime"

        return "unsupported"

    def validate(self, max_length: int = EXCEL_STRING_MAX_UTF16_UNITS) -> str:
        """Validate the wrapped value and return its resolved kind."""
        kind = self.resolved_kind()
        value = self.value

        if kind == "text":
            validate_literal_text(value, max_length=max_length, source=self.source)
        elif kind == "number":
            validate_number(value, source=self.source)
        elif kind == "datetime":
            if not _supported_datetime(value):
                raise UntrustedCellTypeError(
                    "Untrusted date value has unsupported type "
                    f"{type(value).__name__!r}"
                )
        elif kind in ("blank", "boolean"):
            pass
        else:
            raise UntrustedCellTypeError(
                "Untrusted cell value has unsupported type "
                f"{type(value).__name__!r}"
            )

        return kind

    def __repr__(self) -> str:
        value = self.value
        length = len(value) if isinstance(value, str) else None
        return (
            f"{self.__class__.__name__}(kind={self.kind!r}, "
            f"resolved_kind={self.resolved_kind()!r}, "
            f"source={self.source!r}, value_length={length!r})"
        )

    def __str__(self) -> str:
        # Do not return the external text. This keeps accidental str()
        # conversion from stripping the marker and re-entering auto-dispatch.
        return f"<untrusted:{self.resolved_kind()}>"


class UntrustedText(Untrusted):
    """A text value that must always be written as literal text."""

    __slots__ = ()

    def __init__(
        self,
        value: str = "",
        source: Any = None,
        *,
        origin: Any = None,
        source_id: Any = None,
    ) -> None:
        super().__init__(
            value,
            source,
            kind="text",
            origin=origin,
            source_id=source_id,
        )


class UntrustedNumber(Untrusted):
    """A source-marked numeric value."""

    __slots__ = ()

    def __init__(self, value: Any = 0, source: Any = None, **kwargs: Any) -> None:
        super().__init__(value, source, kind="number", **kwargs)


class UntrustedDate(Untrusted):
    """A source-marked date/time value."""

    __slots__ = ()

    def __init__(self, value: Any = None, source: Any = None, **kwargs: Any) -> None:
        super().__init__(value, source, kind="datetime", **kwargs)


class UntrustedNull(Untrusted):
    """A source-marked null/blank value."""

    __slots__ = ()

    def __init__(self, source: Any = None, **kwargs: Any) -> None:
        super().__init__(None, source, kind="blank", **kwargs)


class Formula:
    """An explicitly trusted formula token.

    This is a composition-only marker. It is not a ``str`` subclass, so it
    cannot be accidentally reclassified as text or a URL by generic dispatch.
    """

    __slots__ = ("formula", "value")

    def __init__(self, formula: str, value: Any = 0) -> None:
        if not isinstance(formula, str):
            raise TypeError(
                "Formula formula must be a str, got "
                f"{type(formula).__name__!r}"
            )
        self.formula = formula
        self.value = value

    def __repr__(self) -> str:
        return f"Formula(formula_length={len(self.formula)}, value={self.value!r})"

    def __str__(self) -> str:
        # Avoid turning the marker back into an auto-dispatched formula string.
        return "<trusted-formula>"


# Descriptive aliases for callers and tests that use taint/provenance language.
Marked = Untrusted
MarkedValue = Untrusted
SourcedValue = Untrusted
TaintedValue = Untrusted
UnsafeValue = Untrusted
LiteralValue = Untrusted
Literal = Untrusted

MarkedText = UntrustedText
SourcedText = UntrustedText
TaintedText = UntrustedText
MarkedString = UntrustedText
SourcedString = UntrustedText
TaintedString = UntrustedText
UnsafeString = UntrustedText
LiteralString = UntrustedText
SafeString = UntrustedText

MarkedNumber = UntrustedNumber
SourcedNumber = UntrustedNumber
MarkedDate = UntrustedDate
SourcedDate = UntrustedDate
MarkedNull = UntrustedNull
MarkedBlank = UntrustedNull
SourceMarked = Untrusted
Sourced = Untrusted
Tainted = Untrusted
Unsafe = Untrusted

TrustedFormula = Formula
FormulaToken = Formula


def mark(value: Any = None, source: Any = None) -> Untrusted:
    """Attach a source marker and return an untrusted cell value."""
    return Untrusted(value, source)


def mark_untrusted(value: Any = None, source: Any = None) -> Untrusted:
    """Alias for :func:`mark`."""
    return Untrusted(value, source)


def literal(value: Any = None, source: Any = None) -> Untrusted:
    """Create a source-marked value that must be written literally."""
    return Untrusted(value, source)


class UntrustedChannel:
    """A small facade that binds a default source to safe write calls."""

    def __init__(self, worksheet: Any, source: Any = None) -> None:
        self._worksheet = worksheet
        self.source = source

    def for_source(self, source: Any) -> "UntrustedChannel":
        """Return a channel with a different default source marker."""
        return type(self)(self._worksheet, source)

    def __call__(self, *args: Any, **kwargs: Any) -> Any:
        # ``channel("source-name")`` binds a source; larger argument lists act
        # as ``channel.write(...)`` so the facade can be used as a callable.
        if not args:
            source = kwargs.pop("source", None)
            return self.for_source(source) if source is not None else self

        if len(args) == 1 and not kwargs:
            return self.for_source(args[0])

        return self.write(*args, **kwargs)

    def write(
        self,
        row: int,
        col: int,
        *args: Any,
        cell_format: Any = None,
        source: Any = None,
        **kwargs: Any,
    ) -> Any:
        return self._worksheet.write_untrusted(
            row,
            col,
            *args,
            cell_format=cell_format,
            source=source if source is not None else self.source,
            **kwargs,
        )

    def write_row(
        self,
        row: int,
        col: int,
        *args: Any,
        cell_format: Any = None,
        source: Any = None,
        **kwargs: Any,
    ) -> Any:
        return self._worksheet.write_untrusted_row(
            row,
            col,
            *args,
            cell_format=cell_format,
            source=source if source is not None else self.source,
            **kwargs,
        )

    def write_column(
        self,
        row: int,
        col: int,
        *args: Any,
        cell_format: Any = None,
        source: Any = None,
        **kwargs: Any,
    ) -> Any:
        return self._worksheet.write_untrusted_column(
            row,
            col,
            *args,
            cell_format=cell_format,
            source=source if source is not None else self.source,
            **kwargs,
        )

    def write_rich_string(
        self,
        row: int,
        col: int,
        *args: Any,
        source: Any = None,
        **kwargs: Any,
    ) -> Any:
        kwargs["source"] = source if source is not None else self.source
        return self._worksheet.write_untrusted_rich_string(
            row, col, *args, **kwargs
        )

    row = write_row
    column = write_column
    rich_string = write_rich_string


LiteralChannel = UntrustedChannel
SafeChannel = UntrustedChannel


def is_untrusted(value: Any) -> bool:
    """Return True for a source-marked untrusted value."""
    return isinstance(value, Untrusted)


def is_trusted_formula(value: Any) -> bool:
    """Return True for an explicit :class:`Formula` marker."""
    return isinstance(value, Formula)


def validate_literal_text(
    text: Any,
    max_length: int = EXCEL_STRING_MAX_UTF16_UNITS,
    *,
    source: Any = None,
) -> str:
    """Validate text for the literal channel without changing its contents.

    The accepted character range is the XML 1.0 character production. Tab,
    line feed and carriage return are accepted; XlsxWriter's XML layer uses
    the OOXML ``_xHHHH_`` convention where needed for round-tripping. Other
    C0 controls, surrogates and U+FFFE/U+FFFF are rejected before a batch is
    committed.

    Leading/trailing whitespace, interior newlines and bidirectional control
    characters are intentionally preserved.
    """
    if not isinstance(text, str):
        raise UntrustedCellTypeError(
            "Literal text must be a str, got " f"{type(text).__name__!r}"
        )

    for position, character in enumerate(text):
        codepoint = ord(character)
        if _is_valid_xml_codepoint(codepoint):
            continue

        raise UntrustedCellValueError(
            "Untrusted text contains an invalid XML character at "
            f"position {position}; codepoint U+{codepoint:04X}"
        )

    length = _utf16_len(text)
    if length > max_length:
        raise UntrustedCellValueError(
            "Untrusted text exceeds the Excel UTF-16 length limit: "
            f"length={length}, limit={max_length}"
        )

    return text


def validate_number(value: Any, *, source: Any = None) -> None:
    """Validate a number using XlsxWriter's normal numeric restrictions."""
    if isinstance(value, bool) or not isinstance(value, _NUMBER_TYPES):
        raise UntrustedCellTypeError(
            "Untrusted number has unsupported type " f"{type(value).__name__!r}"
        )


def _is_valid_xml_codepoint(codepoint: int) -> bool:
    return (
        codepoint in (0x09, 0x0A, 0x0D)
        or 0x20 <= codepoint <= 0xD7FF
        or 0xE000 <= codepoint <= 0xFFFD
        or 0x10000 <= codepoint <= 0x10FFFF
    )
