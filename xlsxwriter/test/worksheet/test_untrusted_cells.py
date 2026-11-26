import datetime
import re
import xml.etree.ElementTree as ET
import zipfile

import pytest

from xlsxwriter import Formula, Untrusted, UntrustedText, Workbook
from xlsxwriter.exceptions import UntrustedCellError
from xlsxwriter.url import Url


MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NS = {"m": MAIN_NS}

_OOXML_ESCAPE_RE = re.compile(r"_x([0-9A-Fa-f]{4})_")


def _decode_ooxml_text(text):
    return _OOXML_ESCAPE_RE.sub(
        lambda match: chr(int(match.group(1), 16)), text or ""
    )


def _shared_strings(zf):
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []

    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    return [
        _decode_ooxml_text("".join(si.itertext()))
        for si in root.findall("m:si", NS)
    ]


def _sheet_root(zf, sheet_name="xl/worksheets/sheet1.xml"):
    return ET.fromstring(zf.read(sheet_name))


def _cell_texts(zf):
    shared = _shared_strings(zf)
    root = _sheet_root(zf)
    cells = {}

    for cell in root.findall(".//m:c", NS):
        ref = cell.attrib["r"]
        cell_type = cell.attrib.get("t")

        if cell_type == "inlineStr":
            inline = cell.find("m:is", NS)
            raw = "".join(inline.itertext()) if inline is not None else ""
        elif cell_type == "s":
            value = cell.find("m:v", NS)
            raw = shared[int(value.text)] if value is not None else ""
        else:
            value = cell.find("m:v", NS)
            raw = value.text if value is not None else ""

        cells[ref] = _decode_ooxml_text(raw)

    return cells


def _external_relationship_targets(zf):
    targets = []
    for name in zf.namelist():
        if not name.endswith(".rels"):
            continue

        root = ET.fromstring(zf.read(name))
        for relationship in root:
            if relationship.attrib.get("TargetMode") == "External":
                targets.append(relationship.attrib.get("Target", ""))

    return targets


def _assert_no_executable_or_external_content(path):
    with zipfile.ZipFile(path) as zf:
        root = _sheet_root(zf)

        assert root.findall(".//m:f", NS) == []
        assert root.findall(".//m:hyperlink", NS) == []
        assert _external_relationship_targets(zf) == []

        for name in zf.namelist():
            if name.endswith(".rels"):
                data = zf.read(name).decode("utf-8")
                assert "evil.example" not in data


def test_marked_text_is_never_auto_converted(tmp_path):
    path = tmp_path / "auto-conversion.xlsx"
    workbook = Workbook(
        str(path),
        {
            "strings_to_formulas": True,
            "strings_to_urls": True,
            "strings_to_numbers": True,
        },
    )
    worksheet = workbook.add_worksheet()

    samples = [
        "=1+1",
        "{=1+1}",
        "https://evil.example/path?a=1",
        "mailto:attacker@evil.example",
        "external:../evil.xlsx",
        "12345",
        "00123",
        "1e5",
        "True",
    ]

    for row, sample in enumerate(samples):
        worksheet.write(row, 0, UntrustedText(sample, source="customer-name"))

    workbook.close()

    with zipfile.ZipFile(path) as zf:
        root = _sheet_root(zf)
        text_cells = [cell for cell in root.findall(".//m:c", NS)]
        assert all(cell.attrib.get("t") == "s" for cell in text_cells)
        assert _cell_texts(zf) == {
            f"A{row + 1}": sample for row, sample in enumerate(samples)
        }

    _assert_no_executable_or_external_content(path)


def test_whitespace_newlines_and_bidi_are_preserved(tmp_path):
    path = tmp_path / "text-rules.xlsx"
    workbook = Workbook(str(path))
    worksheet = workbook.add_worksheet()

    samples = [
        "  leading spaces",
        "trailing spaces  ",
        "\tleading tab",
        "line one\nline two",
        "crlf\r\nnext",
        "bidi \u202ereversed\u202c tail",
        "=\tleading equals stays text",
    ]

    for row, sample in enumerate(samples):
        worksheet.write_untrusted(row, 0, sample, source="notes")

    workbook.close()

    with zipfile.ZipFile(path) as zf:
        cells = _cell_texts(zf)
        assert [cells[f"A{row + 1}"] for row in range(len(samples))] == samples

        shared_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
        for text_node in shared_root.findall(".//m:si/m:t", NS)[:3]:
            assert text_node is not None
            assert text_node.attrib.get(f"{{{XML_NS}}}space") == "preserve"

    _assert_no_executable_or_external_content(path)


def test_markers_follow_write_row_and_write_column(tmp_path):
    path = tmp_path / "row-column-markers.xlsx"
    workbook = Workbook(
        str(path),
        {"strings_to_formulas": True, "strings_to_urls": True},
    )
    worksheet = workbook.add_worksheet()

    worksheet.write_row(
        0,
        0,
        [
            Untrusted("=row-formula", "source-a"),
            Untrusted("https://row.example", "source-b"),
            "ordinary",
        ],
    )
    worksheet.write_column(
        2,
        1,
        [
            Untrusted("=column-formula", "source-c"),
            Untrusted("00999", "source-d"),
        ],
    )

    workbook.close()

    with zipfile.ZipFile(path) as zf:
        cells = _cell_texts(zf)
        assert cells["A1"] == "=row-formula"
        assert cells["B1"] == "https://row.example"
        assert cells["C1"] == "ordinary"
        assert cells["B3"] == "=column-formula"
        assert cells["B4"] == "00999"

    _assert_no_executable_or_external_content(path)


def test_source_marked_number_date_and_null(tmp_path):
    path = tmp_path / "typed-values.xlsx"
    workbook = Workbook(str(path))
    worksheet = workbook.add_worksheet()
    date_format = workbook.add_format({"num_format": "yyyy-mm-dd"})
    blank_format = workbook.add_format({"bold": True})
    moment = datetime.datetime(2024, 1, 2, 3, 4, 5)

    marker = Untrusted.number(42, source="ledger")
    assert marker.source == "ledger"

    worksheet.write_untrusted(0, 0, marker)
    worksheet.write_untrusted(1, 0, Untrusted.date(moment, "erp"), date_format)
    worksheet.write_untrusted(
        2, 0, Untrusted.null("empty-feed"), blank_format
    )

    workbook.close()

    with zipfile.ZipFile(path) as zf:
        root = _sheet_root(zf)
        number_cell = root.find('.//m:c[@r="A1"]', NS)
        date_cell = root.find('.//m:c[@r="A2"]', NS)
        blank_cell = root.find('.//m:c[@r="A3"]', NS)

        assert number_cell.find("m:v", NS).text == "42"
        assert date_cell.find("m:v", NS) is not None
        assert blank_cell.find("m:v", NS) is None
        assert blank_cell.attrib.get("s") is not None

    _assert_no_executable_or_external_content(path)


def test_mixed_rich_text_markers_and_duplicate_shared_strings(tmp_path):
    path = tmp_path / "rich-and-duplicates.xlsx"
    workbook = Workbook(
        str(path),
        {"strings_to_formulas": True, "strings_to_urls": True},
    )
    worksheet = workbook.add_worksheet()
    bold = workbook.add_format({"bold": True})
    italic = workbook.add_format({"italic": True})

    worksheet.write_rich_string(
        0,
        0,
        bold,
        UntrustedText("=bold formula text; ", source="notes"),
        "plain https://not-a-link ",
        italic,
        UntrustedText("italic 00123", source="customer"),
    )

    worksheet.write_untrusted_rich_string(
        1,
        0,
        bold,
        "=all literal",
        " and https://rich.example ",
        italic,
        "tail",
        source="rich-feed",
    )

    duplicate = "重复客户名 =cmd|' /c calc'!A1"
    for row in range(3, 6):
        worksheet.write(row, 0, UntrustedText(duplicate, source="crm"))

    workbook.close()

    with zipfile.ZipFile(path) as zf:
        shared = _shared_strings(zf)
        assert "=bold formula text; plain https://not-a-link italic 00123" in shared
        assert "=all literal and https://rich.example tail" in shared
        assert duplicate in shared

        duplicate_si = [index for index, text in enumerate(shared) if text == duplicate]
        assert len(duplicate_si) == 1

        root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
        assert root.attrib["uniqueCount"] == str(len(shared))

        sheet_root = _sheet_root(zf)
        duplicate_cells = [
            cell
            for cell in sheet_root.findall(".//m:c", NS)
            if cell.attrib.get("t") == "s"
            and cell.find("m:v", NS) is not None
            and int(cell.find("m:v", NS).text) == duplicate_si[0]
        ]
        assert len(duplicate_cells) == 3

    _assert_no_executable_or_external_content(path)


@pytest.mark.parametrize(
    "bad_value",
    [
        object(),
        "bad\x00character",
        "bad\ud800surrogate",
        "x" * 32768,
    ],
)
def test_normal_mode_failed_row_has_no_half_written_cells(tmp_path, bad_value):
    path = tmp_path / "atomic-normal.xlsx"
    workbook = Workbook(str(path))
    worksheet = workbook.add_worksheet()

    secret = "TOP_SECRET_CELL_CONTENT"
    if isinstance(bad_value, str) and not bad_value.startswith("x" * 10):
        bad_value = secret + bad_value
    elif isinstance(bad_value, str):
        bad_value = secret + bad_value
    else:
        class Sensitive:
            def __str__(self):
                return secret

        bad_value = Sensitive()

    with pytest.raises(UntrustedCellError) as excinfo:
        worksheet.write_untrusted_row(
            10,
            0,
            ["SAFE_BEFORE_FAILURE", Untrusted(bad_value, "external"), "SAFE_TAIL"],
        )

    assert secret not in str(excinfo.value)
    assert "SAFE_BEFORE_FAILURE" not in str(excinfo.value)
    assert dict(worksheet.table.get(10, {})) == {}

    # The standard write_row entry point must preflight its markers too.
    with pytest.raises(UntrustedCellError):
        worksheet.write_row(
            12,
            0,
            ["MARKED_SAFE", Untrusted(object(), "external"), "TAIL"],
        )
    assert dict(worksheet.table.get(12, {})) == {}

    workbook.close()

    with zipfile.ZipFile(path) as zf:
        sheet = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert "SAFE_BEFORE_FAILURE" not in sheet
        assert "MARKED_SAFE" not in sheet
        assert secret not in sheet


def test_column_preflight_has_no_earlier_writes(tmp_path):
    path = tmp_path / "atomic-column.xlsx"
    workbook = Workbook(str(path))
    worksheet = workbook.add_worksheet()

    with pytest.raises(UntrustedCellError):
        worksheet.write_untrusted_column(
            0, 0, ["COLUMN_SAFE", Untrusted(object(), "external")]
        )

    assert dict(worksheet.table.get(0, {})) == {}
    assert dict(worksheet.table.get(1, {})) == {}
    workbook.close()


def test_constant_memory_streaming_and_failed_row_recovery(tmp_path):
    path = tmp_path / "streaming.xlsx"
    workbook = Workbook(str(path), {"constant_memory": True})
    worksheet = workbook.add_worksheet()

    for row in range(12):
        worksheet.write_untrusted_row(
            row,
            0,
            [
                f"=row-{row}",
                f"https://evil.example/{row}",
                f"{row:05d}",
                "重复流式文本",
            ],
            source="stream",
        )

    worksheet.write_untrusted_row(20, 0, ["committed-before-failure"])
    with pytest.raises(UntrustedCellError):
        worksheet.write_untrusted_row(
            21,
            0,
            [
                "partial-good",
                Untrusted("bad\x00", "stream"),
                "partial-tail",
            ],
        )

    # Preflight fails before the row streams, so the same row can be replaced.
    assert worksheet.previous_row == 20
    worksheet.write_untrusted_row(21, 0, ["replacement-row"])
    worksheet.write_untrusted_row(22, 0, ["next-row"])
    workbook.close()

    with zipfile.ZipFile(path) as zf:
        cells = _cell_texts(zf)
        assert cells["A1"] == "=row-0"
        assert cells["C6"] == "00005"
        assert cells["D12"] == "重复流式文本"
        assert cells["A21"] == "committed-before-failure"
        assert cells["A22"] == "replacement-row"
        assert cells["A23"] == "next-row"

        sheet = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert "partial-good" not in sheet
        assert "partial-tail" not in sheet

    _assert_no_executable_or_external_content(path)


def test_explicit_trusted_formula_and_url_still_work(tmp_path):
    path = tmp_path / "trusted-types.xlsx"
    workbook = Workbook(str(path), {"strings_to_formulas": True})
    worksheet = workbook.add_worksheet()

    worksheet.write(0, 0, Formula("=1+1"))
    worksheet.write_formula(1, 0, Formula("=2+2", value=4))
    worksheet.write_url(2, 0, "https://trusted.example/report", string="Report")
    worksheet.write(3, 0, Url("https://trusted.example/typed"))
    worksheet.write_url(
        4,
        0,
        "https://trusted.example/description",
        string=UntrustedText("=external description", source="crm"),
    )

    workbook.close()

    with zipfile.ZipFile(path) as zf:
        root = _sheet_root(zf)
        formulas = [node.text for node in root.findall(".//m:f", NS)]
        assert "1+1" in formulas
        assert "2+2" in formulas
        assert _cell_texts(zf)["A5"] == "=external description"

        targets = _external_relationship_targets(zf)
        assert any("https://trusted.example/report" in target for target in targets)
        assert any("https://trusted.example/typed" in target for target in targets)
        assert any(
            "https://trusted.example/description" in target for target in targets
        )

    assert not isinstance(Formula("=1+1"), str)
    assert not isinstance(Url("https://example.com"), str)
    assert "=1+1" not in str(Formula("=1+1"))


def test_source_bound_channel_and_format_signature(tmp_path):
    path = tmp_path / "channel.xlsx"
    workbook = Workbook(str(path), {"strings_to_urls": True})
    worksheet = workbook.add_worksheet()
    bold = workbook.add_format({"bold": True})

    channel = worksheet.untrusted("feed-source")
    channel.write("A1", "=1+1", bold)
    channel.write_row(1, 0, ["https://evil.example", "007"])
    worksheet.literal_channel("literal-source").write_column(4, 0, ["=x"])

    workbook.close()

    with zipfile.ZipFile(path) as zf:
        cells = _cell_texts(zf)
        assert cells["A1"] == "=1+1"
        assert cells["A2"] == "https://evil.example"
        assert cells["B2"] == "007"
        assert cells["A5"] == "=x"

    _assert_no_executable_or_external_content(path)
