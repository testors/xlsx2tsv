#!/usr/bin/env python3
"""Automated regression test suite for xlsx2tsv (stdlib only)."""

import csv
import io
import json
import os
import struct
import subprocess
import sys
import tempfile
import zipfile


def make_xlsx(
    path,
    sheets,
    shared_strings=None,
    styles_xml=None,
    workbook_pr="",
    compression=zipfile.ZIP_DEFLATED,
    zip_comment=b"",
):
    with zipfile.ZipFile(path, "w", compression) as zf:
        sheet_tags = []
        rel_tags = []
        for idx, (name_xml, state, sxml) in enumerate(sheets, 1):
            st = f' state="{state}"' if state else ""
            sheet_tags.append(
                f'<sheet name="{name_xml}" sheetId="{idx}"{st} r:id="rId{idx}"/>'
            )
            rel_tags.append(
                f'<Relationship Id="rId{idx}" '
                f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                f'Target="worksheets/sheet{idx}.xml"/>'
            )
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", sxml)

        wb = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'{workbook_pr}<sheets>{"".join(sheet_tags)}</sheets></workbook>'
        )
        rels = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'{"".join(rel_tags)}</Relationships>'
        )
        zf.writestr("xl/workbook.xml", wb)
        zf.writestr("xl/_rels/workbook.xml.rels", rels)
        if shared_strings is not None:
            zf.writestr("xl/sharedStrings.xml", shared_strings)
        if styles_xml is not None:
            zf.writestr("xl/styles.xml", styles_xml)
        if zip_comment:
            zf.comment = zip_comment


def run_tool(binary, args, expect_rc=0):
    res = subprocess.run(
        [binary] + args,
        capture_output=True,
        text=True,
        timeout=15,
    )
    if expect_rc is not None and res.returncode != expect_rc:
        raise AssertionError(
            f"Expected rc={expect_rc}, got {res.returncode}\n"
            f"cmd={[binary] + args}\nstdout={res.stdout!r}\nstderr={res.stderr!r}"
        )
    return res


def test_cli_contracts(binary, tmp):
    res = run_tool(binary, ["--version"])
    assert res.stdout.strip().startswith("xlsx2tsv "), res.stdout

    xlsx = os.path.join(tmp, "cli.xlsx")
    make_xlsx(
        xlsx,
        [
            ("Alpha", None, '<worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>'),
            ("A/B", None, '<worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>2</v></c></row></sheetData></worksheet>'),
            ("A_B", None, '<worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>3</v></c></row></sheetData></worksheet>'),
        ],
    )

    # Invalid flag combinations
    run_tool(binary, [xlsx, "--json"], expect_rc=1)
    run_tool(binary, [xlsx, "--manifest-stdout", "--stdout", "--sheet", "Alpha"], expect_rc=1)
    run_tool(binary, [xlsx, "--no-wildcard"], expect_rc=1)
    run_tool(binary, [xlsx, "--stdout"], expect_rc=1)
    run_tool(binary, [xlsx, "--sheet", "Missing", "--fail-if-no-sheet"], expect_rc=1)

    # --sheet-regex + --list-sheets --json schema
    meta = json.loads(run_tool(binary, [xlsx, "--sheet-regex", "^A", "--list-sheets", "--json", "--quiet"]).stdout)
    assert meta["schema"] == "list-sheets" and meta["schema_version"] == 1
    assert [s["selected"] for s in meta["sheets"]] == [True, True, True]

    # Output collision handling vs --fail-on-output-collision
    out_ok = os.path.join(tmp, "out_coll_ok")
    os.makedirs(out_ok)
    m = json.loads(
        run_tool(
            binary,
            [xlsx, "--sheet", "A/B", "--sheet", "A_B", "--output-dir", out_ok, "--manifest-stdout", "--quiet"],
        ).stdout
    )
    assert m["schema"] == "manifest" and m["schema_version"] == 1
    assert os.path.exists(os.path.join(out_ok, "A_B.tsv"))
    assert os.path.exists(os.path.join(out_ok, "A_B__2.tsv"))

    out_fail = os.path.join(tmp, "out_coll_fail")
    os.makedirs(out_fail)
    run_tool(
        binary,
        [xlsx, "--sheet", "A/B", "--sheet", "A_B", "--output-dir", out_fail, "--fail-on-output-collision", "--quiet"],
        expect_rc=1,
    )


def test_xml_attributes_and_shared_strings(binary, tmp):
    xlsx = os.path.join(tmp, "xml.xlsx")
    make_xlsx(
        xlsx,
        [
            (
                "Sales &amp; Ops",
                None,
                '<worksheet><dimension ref="A1:C2"/><sheetData>'
                '<row r="1"><c r=\'A1\' t=\'s\'><v>0</v></c>'
                '<c customr="Z99" r="B1" customt="s" t="str"><v>colB</v></c>'
                '<c r="C1" t="s"><v>3</v></c></row>'
                '<row r="2"><c r="A2" t="s"><v>1</v></c>'
                '<c r="B2" t="s"><v>2</v></c>'
                '<c r="C2" t="s"><v></v></c></row>'
                "</sheetData></worksheet>",
            ),
            (
                "Secret",
                "hidden",
                '<worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>99</v></c></row></sheetData></worksheet>',
            ),
        ],
        shared_strings=(
            '<sst count="4" uniqueCount="4">'
            "<si><t>colA</t></si>"
            "<si><t>&amp;lt;tag&amp;gt; &amp;amp; &amp;quot;hi&amp;quot;</t></si>"
            '<si xml:space="preserve"><t>漢字</t><rPh sb="0" eb="2"><t>かんじ</t></rPh><phoneticPr fontId="1"/></si>'
            "<si><t>colC</t></si>"
            "</sst>"
        ),
    )

    meta = json.loads(run_tool(binary, [xlsx, "--list-sheets", "--json", "--quiet"]).stdout)
    assert meta["sheets"][0]["sheet_name"] == "Sales & Ops"
    assert meta["sheets"][0]["state"] == "visible" and meta["sheets"][0]["hidden"] is False
    assert meta["sheets"][1]["sheet_name"] == "Secret"
    assert meta["sheets"][1]["state"] == "hidden" and meta["sheets"][1]["hidden"] is True

    out = run_tool(binary, [xlsx, "--sheet", "Sales & Ops", "--stdout", "--quiet"]).stdout
    assert out.splitlines() == [
        "colA\tcolB\tcolC",
        "&lt;tag&gt; &amp; &quot;hi&quot;\t漢字\t",
    ], repr(out)


def test_game_db_fast_path(binary, tmp):
    xlsx = os.path.join(tmp, "fast.xlsx")
    make_xlsx(
        xlsx,
        [
            (
                "items*",
                None,
                '<worksheet><dimension ref="A1:E3"/><sheetData>'
                '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c>'
                '<c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c>'
                '<c r="E1" t="s"><v>6</v></c><c r="XFD1"><v>ignored</v></c></row>'
                '<row r="2"><c r="A2" t="str"><f>x</f><v>A &amp; B &lt;3</v></c>'
                '<c r="B2" t="inlineStr"><is><t xml:space="preserve"> spaced </t></is></c>'
                '<c r="C2" t="s"><v></v></c>'
                '<c r="D2" t="s"><v>4</v></c>'
                '<c r="E2" t="s"><v>7</v></c>'
                '<c r="XFD2"><v>stray</v></c></row>'
                '<row r="3"><c r="A3" t="s"><v>5</v></c><c r="B3"><v>123</v></c></row>'
                "</sheetData></worksheet>",
            ),
            (
                "valid_sheet",
                None,
                '<worksheet><dimension ref="A1:B2"/><sheetData>'
                '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>8</v></c></row>'
                '<row r="2"><c r="A2"><v>7</v></c><c r="B2"><v>8</v></c></row>'
                "</sheetData></worksheet>",
            ),
        ],
        shared_strings=(
            '<sst count="9" uniqueCount="9">'
            "<si><t>id</t></si><si><t>desc*</t></si><si><t>empty_s</t></si><si><t>cjk</t></si>"
            '<si xml:space="preserve"><t>漢字</t><rPh sb="0" eb="2"><t>かんじ</t></rPh></si>'
            "<si><t>&amp;lt;ok&amp;gt;</t></si>"
            "<si><t>한글주석</t></si>"
            "<si><t>skip_me</t></si>"
            "<si><t>wild*</t></si>"
            "</sst>"
        ),
    )

    out = run_tool(binary, [xlsx, "1", "--mode", "game-db-fast", "--sheet", "items*", "--stdout", "--quiet"]).stdout
    assert out.splitlines() == [
        "id\tdesc\tempty_s\tcjk",
        "A & B <3\t spaced \t\t漢字",
        "&lt;ok&gt;\t123",
    ], repr(out)

    # --no-wildcard skips items* sheet and wild* column
    out_nw = run_tool(binary, [xlsx, "1", "--mode", "game-db-fast", "--no-wildcard", "--stdout", "--quiet"]).stdout
    assert out_nw.splitlines() == ["id", "7"], repr(out_nw)


def test_formatting_and_cjk_dates(binary, tmp):
    xlsx_1900 = os.path.join(tmp, "fmt1900.xlsx")
    make_xlsx(
        xlsx_1900,
        [
            (
                "dates",
                None,
                '<worksheet><dimension ref="A1:I1"/><sheetData>'
                '<row r="1">'
                '<c r="A1" s="0"><v>45293</v></c>'
                '<c r="B1" s="1"><v>0.5</v></c>'
                '<c r="C1" s="2"><v>0.5215277777777778</v></c>'
                '<c r="D1" s="3"><v>45293</v></c>'
                '<c r="E1" s="4"><v>60</v></c>'
                '<c r="F1" s="5"><v>0.125</v></c>'
                '<c r="G1" s="6"><v>42</v></c>'
                '<c r="H1" t="b"><v>1</v></c>'
                '<c r="I1" s="0"><v>1e30</v></c>'
                "</row></sheetData></worksheet>",
            ),
        ],
        styles_xml=(
            '<styleSheet>'
            '<numFmts count="1"><numFmt numFmtId="164" formatCode="00000"/></numFmts>'
            '<cellXfs count="7">'
            '<xf numFmtId="27"/><xf numFmtId="32"/><xf numFmtId="33"/><xf numFmtId="50"/>'
            '<xf numFmtId="14"/><xf numFmtId="10"/><xf numFmtId="164"/>'
            "</cellXfs></styleSheet>"
        ),
    )
    out = run_tool(binary, [xlsx_1900, "1", "--formatted", "--stdout", "--quiet"]).stdout.strip()
    assert out == "2024-01-02\t12:00\t12:31:00\t2024-01-02\t1900-02-29\t12.50%\t00042\tTRUE\t1e30", repr(out)

    xlsx_1904 = os.path.join(tmp, "fmt1904.xlsx")
    make_xlsx(
        xlsx_1904,
        [
            ("d1904", None, '<worksheet><sheetData><row r="1"><c r="A1" s="0"><v>0</v></c></row></sheetData></worksheet>'),
        ],
        styles_xml='<styleSheet><cellXfs count="1"><xf numFmtId="14"/></cellXfs></styleSheet>',
        workbook_pr='<workbookPr date1904="1"/>',
    )
    assert run_tool(binary, [xlsx_1904, "1", "--formatted", "--stdout", "--quiet"]).stdout.strip() == "1904-01-01"


def test_csv_and_jsonl_escaping(binary, tmp):
    long_h = "H" * 300
    xlsx = os.path.join(tmp, "formats.xlsx")
    make_xlsx(
        xlsx,
        [
            (
                "text",
                None,
                '<worksheet><dimension ref="A1:C2"/><sheetData>'
                '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>0</v></c><c r="C1" t="s"><v>0</v></c></row>'
                '<row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2" t="s"><v>2</v></c><c r="C2"><v>3</v></c></row>'
                "</sheetData></worksheet>",
            ),
        ],
        shared_strings=(
            f'<sst count="3" uniqueCount="3">'
            f"<si><t>{long_h}</t></si>"
            f"<si><t>line1\nline2\tcol</t></si>"
            f'<si><t>say "hi", ok</t></si>'
            f"</sst>"
        ),
    )

    tsv_lines = run_tool(binary, [xlsx, "1", "--stdout", "--quiet"]).stdout.splitlines()
    assert tsv_lines[1].startswith("line1 line2 col\t"), repr(tsv_lines)

    csv_out = run_tool(binary, [xlsx, "1", "--csv", "--stdout", "--quiet"]).stdout
    csv_rows = list(csv.reader(io.StringIO(csv_out)))
    assert csv_rows[1] == ["line1\nline2\tcol", 'say "hi", ok', "3"], repr(csv_rows)

    jsonl_out = run_tool(binary, [xlsx, "1", "--jsonl", "--stdout", "--quiet"]).stdout
    obj = json.loads(jsonl_out.strip())
    k1, k2, k3 = "H" * 255, "H" * 255 + "__2", "H" * 255 + "__3"
    assert obj == {k1: "line1\nline2\tcol", k2: 'say "hi", ok', k3: "3"}, obj


def test_merged_hidden_and_row_order(binary, tmp):
    xlsx = os.path.join(tmp, "complex.xlsx")
    make_xlsx(
        xlsx,
        [
            (
                "complex",
                None,
                '<worksheet><dimension ref="A1:D5"/>'
                '<cols><col min="2" max="2" hidden="1"/></cols>'
                "<sheetData>"
                '<row><c r="C1" t="s"><v>2</v></c><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="A1" t="s"><v>3</v></c></row>'
                '<row hidden="1"><c r="A2"><v>999</v></c></row>'
                '<row r="3"><c r="D3"><v>30</v></c></row>'
                "</sheetData>"
                '<mergeCells count="2"><mergeCell ref="A1:A4"/><mergeCell ref="C3:D4"/></mergeCells>'
                "</worksheet>",
            ),
        ],
        shared_strings="<sst><si><t>oldA</t></si><si><t>hidB</t></si><si><t>hdrC</t></si><si><t>newA</t></si></sst>",
    )

    out = run_tool(binary, [xlsx, "1", "--expand-merged", "--skip-hidden", "--stdout", "--quiet"]).stdout
    assert out.splitlines() == [
        "newA\thdrC\t",
        "newA\t\t30",
        "newA\t\t",
    ], repr(out)

    # Large sweep-line merge test (500 regions x 1000 rows)
    rows_xml = []
    merges_xml = []
    for r in range(1, 1001):
        if r % 2 == 1:
            rows_xml.append(f'<row r="{r}"><c r="A{r}"><v>{r}</v></c><c r="C{r}"><v>{r*2}</v></c></row>')
            merges_xml.append(f'<mergeCell ref="A{r}:B{r+1}"/>')
        else:
            rows_xml.append(f'<row r="{r}"><c r="C{r}"><v>{r*2}</v></c></row>')
    big_merge = os.path.join(tmp, "big_merge.xlsx")
    make_xlsx(
        big_merge,
        [
            (
                "m",
                None,
                f'<worksheet><dimension ref="A1:C1000"/><sheetData>{"".join(rows_xml)}</sheetData>'
                f'<mergeCells count="{len(merges_xml)}">{"".join(merges_xml)}</mergeCells></worksheet>',
            )
        ],
    )
    lines = run_tool(binary, [big_merge, "1", "--expand-merged", "--stdout", "--quiet"]).stdout.splitlines()
    assert len(lines) == 1000
    assert lines[0] == "1\t1\t2" and lines[1] == "1\t1\t4"
    assert lines[998] == "999\t999\t1998" and lines[999] == "999\t999\t2000"


def test_resource_guards(binary, tmp):
    xlsx = os.path.join(tmp, "guards.xlsx")
    make_xlsx(
        xlsx,
        [
            (
                "rows",
                None,
                '<worksheet><dimension ref="A1:B4"/><sheetData>'
                '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
                '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" t="s"><v>3</v></c></row>'
                '<row r="3"><c r="A3" t="s"><v>4</v></c><c r="B3" t="s"><v>5</v></c></row>'
                '<row r="4"><c r="A4" t="s"><v>6</v></c><c r="B4" t="s"><v>7</v></c></row>'
                "</sheetData></worksheet>",
            ),
            (
                "second",
                None,
                '<worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>',
            ),
        ],
        shared_strings=(
            '<sst count="8" uniqueCount="8">'
            "<si><t>id</t></si><si><t>name</t></si>"
            "<si><t>1</t></si><si><t>가나다라마바사</t></si>"
            "<si><t>2</t></si><si><t>아자차카타파하</t></si>"
            "<si><t>3</t></si><si><t>한글테스트문자열</t></si>"
            "</sst>"
        ),
    )

    out_dir = os.path.join(tmp, "out_guards")
    os.makedirs(out_dir)

    # --max-sheets
    m = json.loads(
        run_tool(
            binary,
            [xlsx, "1", "--output-dir", out_dir, "--max-sheets", "1", "--fail-if-truncated", "--manifest-stdout", "--quiet"],
            expect_rc=1,
        ).stdout
    )
    assert m["truncated"] is True and m["processed_sheet_count"] == 1

    # Exact row count is NOT truncated; fewer rows IS truncated
    for mode_args in [[], ["--mode", "game-db-fast"]]:
        m_ok = json.loads(
            run_tool(
                binary,
                [xlsx, "1", "--sheet", "rows"] + mode_args +
                ["--output-dir", out_dir, "--max-rows-per-sheet", "4", "--fail-if-truncated", "--manifest-stdout", "--quiet"],
                expect_rc=0,
            ).stdout
        )
        assert m_ok["truncated"] is False and m_ok["sheets"][0]["rows_emitted"] == 4

        m_tr = json.loads(
            run_tool(
                binary,
                [xlsx, "1", "--sheet", "rows"] + mode_args +
                ["--output-dir", out_dir, "--max-rows-per-sheet", "2", "--fail-if-truncated", "--manifest-stdout", "--quiet"],
                expect_rc=1,
            ).stdout
        )
        assert m_tr["truncated"] is True and m_tr["sheets"][0]["rows_emitted"] == 2

    # JSONL header row not counted in rows_emitted or max-rows-per-sheet
    m_j_ok = json.loads(
        run_tool(
            binary,
            [xlsx, "1", "--sheet", "rows", "--jsonl", "--output-dir", out_dir, "--max-rows-per-sheet", "3",
             "--fail-if-truncated", "--manifest-stdout", "--quiet"],
            expect_rc=0,
        ).stdout
    )
    assert m_j_ok["truncated"] is False and m_j_ok["sheets"][0]["rows_emitted"] == 3

    m_j_1 = json.loads(
        run_tool(
            binary,
            [xlsx, "1", "--sheet", "rows", "--jsonl", "--output-dir", out_dir, "--max-rows-per-sheet", "1",
             "--fail-if-truncated", "--manifest-stdout", "--quiet"],
            expect_rc=1,
        ).stdout
    )
    assert m_j_1["truncated"] is True and m_j_1["sheets"][0]["rows_emitted"] == 1
    with open(os.path.join(out_dir, "rows.jsonl"), encoding="utf-8") as f:
        jrows = [json.loads(ln) for ln in f]
    assert len(jrows) == 1 and jrows[0]["name"] == "가나다라마바사"

    # Atomic --max-output-bytes across TSV, CSV, JSONL, game-db-fast
    for fmt_args, ext in [([], "tsv"), (["--csv"], "csv"), (["--jsonl"], "jsonl"), (["--mode", "game-db-fast"], "tsv")]:
        for limit in (25, 45, 65, 90):
            m_b = json.loads(
                run_tool(
                    binary,
                    [xlsx, "1", "--sheet", "rows"] + fmt_args +
                    ["--output-dir", out_dir, "--max-output-bytes", str(limit), "--manifest-stdout", "--quiet"],
                    expect_rc=0,
                ).stdout
            )
            raw = open(os.path.join(out_dir, f"rows.{ext}"), "rb").read()
            assert len(raw) <= limit
            text = raw.decode("utf-8")
            lines = text.splitlines()
            assert m_b["sheets"][0]["rows_emitted"] == len(lines)
            if ext == "jsonl":
                for ln in lines:
                    json.loads(ln)
            elif ext == "csv":
                assert len(list(csv.reader(io.StringIO(text)))) == len(lines)


def test_zip_robustness(binary, tmp):
    # 1. ZIP with archive comment containing a fake EOCD signature PK\x05\x06
    xlsx_comment = os.path.join(tmp, "commented.xlsx")
    fake_comment = b"Exported by tool " + b"PK\x05\x06" + b"\x00" * 18 + b" trailing comment!"
    make_xlsx(
        xlsx_comment,
        [("Sheet1", None, '<worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData></worksheet>')],
        zip_comment=fake_comment,
    )
    assert run_tool(binary, [xlsx_comment, "1", "--stdout", "--quiet"]).stdout.strip() == "42"
    meta_c = json.loads(run_tool(binary, [xlsx_comment, "--list-sheets", "--json", "--quiet"]).stdout)
    assert meta_c["sheets"][0]["approx_rows"] == 1

    # 2. ZIP_STORED + >16KB header fallback + missing <dimension>
    xlsx_stored = os.path.join(tmp, "stored.xlsx")
    big_pad = "<!--" + ("x" * 20000) + "-->"
    make_xlsx(
        xlsx_stored,
        [
            ("late_dim", None, f'<worksheet>{big_pad}<dimension ref="A1:E42"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>'),
            ("no_dim", None, '<worksheet><sheetData><row r="1"><c r="A1"><v>2</v></c></row></sheetData></worksheet>'),
        ],
        compression=zipfile.ZIP_STORED,
    )
    meta_s = json.loads(run_tool(binary, [xlsx_stored, "--list-sheets", "--json", "--quiet"]).stdout)
    assert meta_s["sheets"][0]["approx_rows"] == 42 and meta_s["sheets"][0]["approx_cols"] == 5
    assert meta_s["sheets"][1]["approx_rows"] == -1 and meta_s["sheets"][1]["approx_cols"] == -1

    # 3. Truncated tiny file -> clean exit 1, zero stdout
    tiny = os.path.join(tmp, "tiny.xlsx")
    with open(tiny, "wb") as f:
        f.write(b"PK\x03\x04tiny")
    res = run_tool(binary, [tiny, "--list-sheets", "--json", "--quiet"], expect_rc=1)
    assert res.stdout == ""

    # 4. Corrupt Central Directory signature -> clean exit 1, zero stdout
    base_bytes = open(xlsx_comment, "rb").read()
    bad_cd = bytearray(base_bytes)
    cd_pos = bad_cd.find(b"PK\x01\x02")
    assert cd_pos >= 0
    bad_cd[cd_pos : cd_pos + 4] = b"\xef\xbe\xad\xde"
    bad_cd_path = os.path.join(tmp, "bad_cd.xlsx")
    open(bad_cd_path, "wb").write(bad_cd)
    res = run_tool(binary, [bad_cd_path, "--list-sheets", "--json", "--quiet"], expect_rc=1)
    assert res.stdout == ""

    # 5. Spoofed huge uncomp_size (600MB ZIP bomb header) on sheet1.xml -> rejected cleanly without OOM
    bomb_base = os.path.join(tmp, "bomb_base.xlsx")
    make_xlsx(
        bomb_base,
        [("Sheet1", None, '<worksheet><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>')],
    )
    raw = bytearray(open(bomb_base, "rb").read())
    # Locate Central Directory entry for xl/worksheets/sheet1.xml
    target_name = b"xl/worksheets/sheet1.xml"
    search = 0
    cd_entry_pos = -1
    while True:
        idx = raw.find(b"PK\x01\x02", search)
        if idx < 0:
            break
        name_len = struct.unpack_from("<H", raw, idx + 28)[0]
        if raw[idx + 46 : idx + 46 + name_len] == target_name:
            cd_entry_pos = idx
            break
        search = idx + 4
    assert cd_entry_pos >= 0

    bomb_uncomp = bytearray(raw)
    struct.pack_into("<I", bomb_uncomp, cd_entry_pos + 24, 600 * 1024 * 1024)  # uncomp_size = 600MB
    bomb_uncomp_path = os.path.join(tmp, "bomb_uncomp.xlsx")
    open(bomb_uncomp_path, "wb").write(bomb_uncomp)
    run_tool(binary, [bomb_uncomp_path, "1", "--stdout", "--quiet"], expect_rc=1)

    # 6. Spoofed comp_size > file size -> rejected cleanly without OOM
    bomb_comp = bytearray(raw)
    struct.pack_into("<I", bomb_comp, cd_entry_pos + 20, 600 * 1024 * 1024)  # comp_size = 600MB
    bomb_comp_path = os.path.join(tmp, "bomb_comp.xlsx")
    open(bomb_comp_path, "wb").write(bomb_comp)
    run_tool(binary, [bomb_comp_path, "1", "--stdout", "--quiet"], expect_rc=1)

    # 7. Spoofed slightly-larger uncomp_size (trailing uninitialized memory guard) -> rejected cleanly
    bomb_mismatch = bytearray(raw)
    orig_uncomp = struct.unpack_from("<I", raw, cd_entry_pos + 24)[0]
    struct.pack_into("<I", bomb_mismatch, cd_entry_pos + 24, orig_uncomp + 64)
    bomb_mismatch_path = os.path.join(tmp, "bomb_mismatch.xlsx")
    open(bomb_mismatch_path, "wb").write(bomb_mismatch)
    run_tool(binary, [bomb_mismatch_path, "1", "--stdout", "--quiet"], expect_rc=1)


def test_numeric_entities_and_ooxml_escapes(binary, tmp):
    xlsx = os.path.join(tmp, "entities.xlsx")
    make_xlsx(
        xlsx,
        [
            (
                "O&#39;Brien",
                None,
                '<worksheet><dimension ref="A1:D2"/><sheetData>'
                '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c>'
                '<c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row>'
                '<row r="2">'
                '<c r="A2" t="s"><v>4</v></c>'
                '<c r="B2" t="s"><v>5</v></c>'
                '<c r="C2" t="str"><f>x</f><v>dir&#10;tab&#x09;cr_x000D_end</v></c>'
                '<c r="D2" t="inlineStr"><is><t>emoji&#x1F600;_x005F_x000D_&#0;&#xD800;</t></is></c>'
                "</row></sheetData></worksheet>",
            ),
            (
                "fast_ent",
                None,
                '<worksheet><dimension ref="A1:D2"/><sheetData>'
                '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c>'
                '<c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row>'
                '<row r="2">'
                '<c r="A2" t="s"><v>4</v></c>'
                '<c r="B2" t="s"><v>5</v></c>'
                '<c r="C2" t="str"><f>x</f><v>dir&#10;tab&#x09;cr_x000D_end</v></c>'
                '<c r="D2" t="inlineStr"><is><t>emoji&#x1F600;_x005F_x000D_</t></is></c>'
                "</row></sheetData></worksheet>",
            ),
        ],
        shared_strings=(
            '<sst count="6" uniqueCount="6">'
            "<si><t>c1</t></si><si><t>c2</t></si><si><t>c3</t></si><si><t>c4</t></si>"
            "<si><t>hi&#39;s&#10;&#54620;&#x09;end</t></si>"
            "<si><t>win_x000D_\nlit_x005F_x000D_</t></si>"
            "</sst>"
        ),
    )

    meta = json.loads(run_tool(binary, [xlsx, "--list-sheets", "--json", "--quiet"]).stdout)
    assert meta["sheets"][0]["sheet_name"] == "O'Brien", meta

    # Generic TSV sanitizes decoded \n, \r, \t into spaces
    tsv_lines = run_tool(binary, [xlsx, "1", "--sheet", "O'Brien", "--stdout", "--quiet"]).stdout.splitlines()
    assert tsv_lines[1] == "hi's 한 end\twin  lit_x000D_\tdir tab cr end\temoji😀_x000D_&#0;&#xD800;", repr(tsv_lines[1])

    # Generic JSONL preserves decoded \n, \r, \t properly
    jrow = json.loads(run_tool(binary, [xlsx, "1", "--sheet", "O'Brien", "--jsonl", "--stdout", "--quiet"]).stdout.strip())
    assert jrow == {
        "c1": "hi's\n한\tend",
        "c2": "win\r\nlit_x000D_",
        "c3": "dir\ntab\tcr\rend",
        "c4": "emoji😀_x000D_&#0;&#xD800;",
    }, jrow

    # Generic CSV preserves decoded \n, \r, \t with quoting (check raw bytes without universal-newline translation)
    raw_csv = subprocess.run(
        [binary, xlsx, "1", "--sheet", "O'Brien", "--csv", "--stdout", "--quiet"],
        capture_output=True,
        check=True,
        timeout=15,
    ).stdout.decode("utf-8")
    csv_rows = list(csv.reader(io.StringIO(raw_csv, newline="")))
    assert csv_rows[1] == [
        "hi's\n한\tend",
        "win\r\nlit_x000D_",
        "dir\ntab\tcr\rend",
        "emoji😀_x000D_&#0;&#xD800;",
    ], csv_rows[1]

    # game-db-fast decodes entities + _xHHHH_ and sanitizes decoded whitespace for TSV
    fast_lines = run_tool(binary, [xlsx, "1", "--mode", "game-db-fast", "--sheet", "fast_ent", "--stdout", "--quiet"]).stdout.splitlines()
    assert fast_lines[1] == "hi's 한 end\twin  lit_x000D_\tdir tab cr end\temoji😀_x000D_", repr(fast_lines[1])


def test_omitted_cell_r_attributes(binary, tmp):
    xlsx = os.path.join(tmp, "no_cell_r.xlsx")
    make_xlsx(
        xlsx,
        [
            (
                "omitted_r",
                None,
                "<worksheet><sheetData>"
                '<row><c t="s"><v>0</v></c><c t="s"><v>1</v></c><c r="D1" t="s"><v>2</v></c></row>'
                '<row><c><v>10</v></c><c><v>20</v></c><c r="D2"><v>40</v></c></row>'
                '<row r="4"><c><v>100</v></c><c><v>200</v></c><c><v>300</v></c><c><v>400</v></c></row>'
                "</sheetData></worksheet>",
            ),
        ],
        shared_strings="<sst><si><t>a</t></si><si><t>b</t></si><si><t>d</t></si></sst>",
    )

    gen_lines = run_tool(binary, [xlsx, "1", "--stdout", "--quiet"]).stdout.splitlines()
    assert gen_lines == [
        "a\tb\t\td",
        "10\t20\t\t40",
        "\t\t\t",
        "100\t200\t300\t400",
    ], repr(gen_lines)

    fast_lines = run_tool(binary, [xlsx, "1", "--mode", "game-db-fast", "--stdout", "--quiet"]).stdout.splitlines()
    assert fast_lines == [
        "a\tb\td",
        "10\t20\t40",
        "100\t200\t400",
    ], repr(fast_lines)


def test_rels_paths_and_case_insensitive_zip(binary, tmp):
    xlsx = os.path.join(tmp, "quirky_paths.xlsx")
    with zipfile.ZipFile(xlsx, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId0" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/xl/Workbook2.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "xl/workbook2.xml",  # lowercase in ZIP, mixed case in _rels/.rels
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            "<sheets>"
            '<sheet name="s1" sheetId="1" r:id="rId1"/>'
            '<sheet name="s2" sheetId="2" r:id="rId2"/>'
            '<sheet name="s3" sheetId="3" r:id="rId3"/>'
            '<sheet name="s4" sheetId="4" r:id="rId4"/>'
            "</sheets></workbook>",
        )
        zf.writestr(
            "xl/_rels/Workbook2.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="./worksheets/sheet2.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="../xl/worksheets/sheet3.xml"/>'
            '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets\\sheet4.xml"/>'
            '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="SharedStrings2.xml"/>'
            '<Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="./Styles2.xml"/>'
            "</Relationships>",
        )
        zf.writestr("xl/sharedstrings2.xml", "<sst><si><t>hello</t></si></sst>")
        zf.writestr("xl/styles2.xml", '<styleSheet><cellXfs count="1"><xf numFmtId="14"/></cellXfs></styleSheet>')
        zf.writestr("xl/worksheets/sheet1.xml", '<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>')
        zf.writestr("xl/worksheets/sheet2.xml", '<worksheet><sheetData><row r="1"><c r="A1" s="0"><v>45293</v></c></row></sheetData></worksheet>')
        zf.writestr("xl/worksheets/sheet3.xml", '<worksheet><sheetData><row r="1"><c r="A1"><v>333</v></c></row></sheetData></worksheet>')
        zf.writestr("xl/worksheets/sheet4.xml", '<worksheet><sheetData><row r="1"><c r="A1"><v>444</v></c></row></sheetData></worksheet>')

    out_dir = os.path.join(tmp, "out_quirky")
    os.makedirs(out_dir)
    m = json.loads(
        run_tool(binary, [xlsx, "1", "--formatted", "--output-dir", out_dir, "--manifest-stdout", "--quiet"]).stdout
    )
    assert m["processed_sheet_count"] == 4, m
    assert open(os.path.join(out_dir, "s1.tsv")).read().strip() == "hello"
    assert open(os.path.join(out_dir, "s2.tsv")).read().strip() == "2024-01-02"
    assert open(os.path.join(out_dir, "s3.tsv")).read().strip() == "333"
    assert open(os.path.join(out_dir, "s4.tsv")).read().strip() == "444"


def test_case_insensitive_output_collision(binary, tmp):
    xlsx = os.path.join(tmp, "ci_coll.xlsx")
    make_xlsx(
        xlsx,
        [
            ("Summary", None, '<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>'),
            ("summary", None, '<worksheet><sheetData><row r="1"><c r="A1"><v>2</v></c></row></sheetData></worksheet>'),
        ],
    )

    out_ok = os.path.join(tmp, "ci_ok")
    os.makedirs(out_ok)
    m = json.loads(run_tool(binary, [xlsx, "1", "--output-dir", out_ok, "--manifest-stdout", "--quiet"]).stdout)
    assert m["sheets"][0]["output_path"].endswith("Summary.tsv"), m
    assert m["sheets"][1]["output_path"].endswith("summary__2.tsv"), m
    assert any(w["code"] == "output-collision" for w in m["sheets"][1]["warnings"]), m
    assert open(os.path.join(out_ok, "Summary.tsv")).read().strip() == "1"
    assert open(os.path.join(out_ok, "summary__2.tsv")).read().strip() == "2"

    out_fail = os.path.join(tmp, "ci_fail")
    os.makedirs(out_fail)
    run_tool(
        binary,
        [xlsx, "1", "--output-dir", out_fail, "--fail-on-output-collision", "--quiet"],
        expect_rc=1,
    )


def main():
    binary = sys.argv[1] if len(sys.argv) > 1 else "./xlsx_to_tsv"
    if not os.path.exists(binary):
        print(f"Error: binary not found: {binary}", file=sys.stderr)
        return 1

    tests = [
        test_cli_contracts,
        test_xml_attributes_and_shared_strings,
        test_game_db_fast_path,
        test_formatting_and_cjk_dates,
        test_csv_and_jsonl_escaping,
        test_merged_hidden_and_row_order,
        test_resource_guards,
        test_zip_robustness,
        test_numeric_entities_and_ooxml_escapes,
        test_omitted_cell_r_attributes,
        test_rels_paths_and_case_insensitive_zip,
        test_case_insensitive_output_collision,
    ]

    with tempfile.TemporaryDirectory(prefix="xlsx2tsv_test_") as tmp:
        for fn in tests:
            fn(binary, tmp)
            print(f"PASS: {fn.__name__}")

    print(f"\nAll {len(tests)} regression test groups passed!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
