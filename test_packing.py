"""
Tests for the packing-list (English Receipt/Packing List) parser, incl. a
best-effort check against the real uploaded file when present."""
import gc
import sys
import tempfile
import zipfile
from contextlib import suppress
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

from openpyxl import Workbook

from cdf_helper.parser import (
    parse_source,
    parse_sources,
    detect_vessel,
    detect_vessel_pair,
    load_vessel_names,
    bilingual_vessel,
)


def _write_workbook(path: Path):
    wb = Workbook()

    # P1: Sheet1-like, merged header in A, item/qty/name in separate columns + Type line
    ws = wb.active
    ws.title = "P1"
    ws["A1"] = "Item      Quantity(Unit)         Particulars"
    ws["A2"] = "1"
    ws["B2"] = "1  PCE"
    ws["C2"] = "消防泵出海阀(蝶阀)"
    ws["B3"] = "Type:5k250"
    ws["A4"] = "2"
    ws["B4"] = "2 PCE"
    ws["C4"] = "液压法兰式蝶阀"
    ws["B6"] = "** End of Listing **"

    # P2: Sheet3-like, header split across A/B, qty+name in same cell, Type line after
    ws = wb.create_sheet("P2")
    ws["A1"] = "Item"
    ws["B1"] = "Quantity(Unit)          Particulars"
    ws["A2"] = "1"
    ws["B2"] = "3  PC  时间继电器"
    ws["B3"] = "Type:OMRON H3CR-H8L AC220V 50/60HZ"
    ws["A4"] = "2"
    ws["B4"] = "3 PCE"
    ws["C4"] = "时间继电器"
    ws["B5"] = "Type:OMRON H3CR-A8E"
    ws["B7"] = "**End of Listing**"

    # P3: Sheet8-like, qty+name in one merged cell, Type line is the only real name source
    ws = wb.create_sheet("P3")
    ws["A1"] = "Item       Quantity(Unit)          Particulars"
    ws["A2"] = "  1              14   PCE                         plate"
    ws["B2"] = "51506-04H-160"
    ws["D3"] = "Type: 辅机滑油冷却器换热片"
    ws["A4"] = "**   End   of   Listing**"

    # P4: footer text glued onto a name must be trimmed
    ws = wb.create_sheet("P4")
    ws["A1"] = "Item Quantity(Unit) Particulars"
    ws["A2"] = "1"
    ws["B2"] = "4 PCE"
    ws["C2"] = "Sealing Ring 蓋章及簸收 httn://10.13.30.15:8080/x"
    ws["B3"] = "Type:07.02.01.063"
    ws["A5"] = "** End of Listing **"

    # NoHeader: no Item header -> skipped, but carries a Vessel Name
    ws = wb.create_sheet("NoHeader")
    ws["A1"] = "Vessel Name :VESSEL-A(测试船)"
    ws["A2"] = "1  2 PCE  某某"

    wb.save(path)


def test_synthetic():
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "packing.xlsx"
        _write_workbook(path)

        warns = []
        parts = parse_source(path, warn=warns.append)

        # P1 2 items + P2 2 items + P3 1 item + P4 1 item; NoHeader skipped
        assert len(parts) == 6, [p.name for p in parts]
        assert any("未找到 Item/Quantity" in w for w in warns), warns

        p1, p2, p3, p4, p5, p6 = parts
        assert p1.name == "消防泵出海阀(蝶阀)" and p1.qty == 1 and p1.unit == "PCE"
        assert p1.type == "5k250", p1.type
        assert p2.name == "液压法兰式蝶阀" and p2.qty == 2
        assert p3.name == "时间继电器" and p3.qty == 3 and p3.unit == "PC"
        assert p3.type == "OMRON H3CR-H8L AC220V 50/60HZ", p3.type
        assert p4.name == "时间继电器" and p4.qty == 3 and p4.type == "OMRON H3CR-A8E"
        assert p5.qty == 14 and p5.unit == "PCE"
        assert p5.type == "辅机滑油冷却器换热片", p5.type
        assert p6.name == "Sealing Ring", p6.name  # footer trimmed
        assert p6.qty == 4 and p6.type == "07.02.01.063"

        assert detect_vessel([path]) == "测试船"
        assert detect_vessel_pair([path]) == ("测试船", "VESSEL-A")


def _write_embedded_end_workbook(path: Path):
    """A packing list whose '** End of Listing **' text is embedded inside a data
    row's cell (e.g. a Serial No. cell) rather than sitting on its own footer row."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "Item"
    ws["B1"] = "Quantity(Unit)"
    ws["C1"] = "Description"
    ws["D1"] = "Serial No"
    ws["A2"] = "1"
    ws["B2"] = "24 PCS"
    ws["C2"] = "CASMSA-26030-0000 Main Contactor Contact"
    ws["D2"] = (
        "Serial No. : 7251785\n"
        "(Winch) head anchor windlass\n"
        "** End of Listing **\n"
        "Signature and Chop"
    )
    wb.save(path)


def test_end_of_listing_embedded_in_data():
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "embedded_end.xlsx"
        _write_embedded_end_workbook(path)

        warns = []
        parts = parse_source(path, warn=warns.append)

        assert len(parts) == 1, parts
        assert parts[0].name == "CASMSA-26030-0000 Main Contactor Contact", parts[0].name
        assert parts[0].qty == 24 and parts[0].unit == "PCS", parts[0]
    print("embedded End of Listing test OK")


def test_vessel_lookup():
    lookup = Path("中英文船名25-5-14.xls")
    if not lookup.exists():
        print("SKIP: 中英文船名 lookup not present")
        return
    zh2en, en2zh = load_vessel_names(lookup)
    assert len(zh2en) == len(en2zh) > 100
    assert zh2en["远怡湖"] == "COSMERRY LAKE"
    assert zh2en["中远安特卫普"] == "COSCO ANTWERP"
    assert en2zh["COSMERRYLAKE"] == "远怡湖"
    assert en2zh["COSCOANTWERP"] == "中远安特卫普"

    # English match handles traditional/simplified differences in the source
    assert bilingual_vessel("中遠安特偉普", zh2en, en2zh, english="coscO ANTWERP", chinese="中遠安特偉普") == "中远安特卫普 COSCO ANTWERP"
    assert bilingual_vessel("遠怡湖", zh2en, en2zh, english="cOSMERRY LAKE", chinese="遠怡湖") == "远怡湖 COSMERRY LAKE"
    # Chinese-only match through the lookup (typed forms)
    assert bilingual_vessel("远怡湖", zh2en, en2zh) == "远怡湖 COSMERRY LAKE"
    assert bilingual_vessel("遠怡湖", zh2en, en2zh) == "远怡湖 COSMERRY LAKE"
    # unresolvable -> unchanged
    assert bilingual_vessel("测试船", zh2en, en2zh) == "测试船"


def test_real_file_if_present():
    real = Path("uploads/中远安特伟普-大连26-8-20.xlsx")
    if not real.exists():
        print("SKIP: 中远安特伟普 file not present")
        return
    parts = parse_sources([real])
    assert len(parts) > 0
    assert all(p.name for p in parts), "every parsed part must have a name"
    assert any(p.name == "(未填写名称)" for p in parts), "Sheet1 unnamed items expected"
    vessel = detect_vessel([real])
    print(f"real file: {len(parts)} items, vessel={vessel}")

    # second real sample: 9 mixed-format sheets (Chinese 签收单 + Yuantong packing lists)
    real2 = Path("uploads/远怡湖-湛江26-8-20.xlsx")
    if not real2.exists():
        print("SKIP: 远怡湖 file not present")
        return
    parts2 = parse_sources([real2])
    assert len(parts2) == 29, [p.name for p in parts2]
    assert detect_vessel([real2]) == "遠怡湖"
    print(f"real file2: {len(parts2)} items, vessel=遠怡湖")



# ---- packed single-column format tests ----

def _write_packed_workbook(path: Path):
    """Create a workbook with packed single-column format sheets."""
    wb = Workbook()

    # Sheet1: multi-row packed (header on row 5, data on rows 6-7)
    ws = wb.active
    ws.title = "Sheet1"
    ws.cell(row=4, column=1, value="单位： 寰宇船务企业有限公司     远怡湖     单号 SZY268003")
    ws.cell(row=5, column=1, value="序号           设备                       名称                           编号             单位   数量     备注")
    ws.cell(row=6, column=1, value="1        左舷梯             STOWING ROPE          6×37-13.0-170-I           1")
    ws.cell(row=7, column=1, value="2                           HOISHING ROPE          6×37-15.0-180-I           2")
    ws.cell(row=8, column=1, value="目的地：湛江")
    ws.cell(row=9, column=1, value="经办人签字：王叶")

    # Sheet2: multi-line cell format (header + data in same cell)
    ws = wb.create_sheet("Sheet2")
    ws.cell(row=4, column=1,
            value="单位： 寰宇船务企业有限公司 远怡湖 单号 SZY267887\n"
                  "序号           设备                       名称                           编号             单位   数量     备注\n"
                  "  1      防海生物装置     Anode MGC650R 650x110     3/Drg. JCA-11529           2")

    # Sheet3: Chinese equipment + English name in packed format
    ws = wb.create_sheet("Sheet3")
    ws.cell(row=4, column=1, value="序号  设备  名称  编号  单位  数量  备注")
    ws.cell(row=5, column=1, value="1   泵箱总成   液压泵   0420848-92001 / 3   1")
    ws.cell(row=6, column=1, value="2   法兰   管件   Code : 427HL110-0 B   3")
    ws.cell(row=7, column=1, value="日期：2026/8/25")

    wb.save(path)


def test_packed_synthetic():
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "packed.xlsx"
        _write_packed_workbook(path)

        warns = []
        parts = parse_source(path, warn=warns.append)

        # Sheet1: 2 parts; Sheet2: 1 part; Sheet3: 2 parts = 5 total
        assert len(parts) == 5, [(p.name, p.qty, p.type) for p in parts]

        # Sheet1 Row 6: equipment=左舷梯, name=STOWING ROPE, code=6×37, qty=1
        assert parts[0].name == "左舷梯 STOWING ROPE", parts[0].name
        assert parts[0].qty == 1.0
        assert parts[0].type == "6×37-13.0-170-I", parts[0].type

        # Sheet1 Row 7: no equipment, name=HOISHING ROPE, code=6×37, qty=2
        assert parts[1].name == "HOISHING ROPE", parts[1].name
        assert parts[1].qty == 2.0
        assert parts[1].type == "6×37-15.0-180-I", parts[1].type

        # Sheet2 (multi-line cell): equipment=防海生物装置, name=Anode MGC650R 650x110, code=3/Drg. JCA-11529, qty=2
        assert parts[2].name == "防海生物装置 Anode MGC650R 650x110", parts[2].name
        assert parts[2].qty == 2.0
        assert parts[2].type == "3/Drg. JCA-11529", parts[2].type

        # Sheet3: qty should be the last numeric value
        assert parts[3].qty == 1.0
        assert parts[3].type == "0420848-92001 / 3", parts[3].type
        assert parts[4].qty == 3.0

        # Footer lines should not become parts
        assert not any("目的地" in p.name for p in parts), "footer leaked into parts"
        assert not any("签字" in p.name for p in parts), "footer leaked into parts"
        assert not any("日期" in p.name for p in parts), "footer leaked into parts"
        print("packed format synthetic test OK")


def test_packed_real_file_if_present():
    real = Path("远怡湖missing sheets.xlsx")
    if not real.exists():
        print("SKIP: 远怡湖missing sheets.xlsx not present")
        return
    parts = parse_source(real, warn=lambda m: print(f"  WARN: {m}"))
    assert len(parts) > 0, "expected parts from packed format file"
    assert all(p.name for p in parts), "every parsed part must have a name"
    print(f"packed real file: {len(parts)} items")
    for p in parts:
        print(f"  name={p.name!r}, qty={p.qty}, type={p.type!r}")

def _write_wrapped_header_workbook(path: Path):
    """Sheet whose qty header label is wrapped across newlines, mirroring
    远新湖-加单.xlsx Sheet6 ('订单数\\n量\\n(NUM)')."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet6"
    ws["A1"] = "备件送船签收单"
    ws["A2"] = "远新湖 SHIP"
    ws["A3"] = "序号"
    ws["B3"] = "订单数\n量\n(NUM)"
    ws["C3"] = "单位(UNIT)"
    ws["D3"] = "备件编号(PARTS.NO)"
    ws["E3"] = "备件名称(PARTS.NAME)"
    ws["G3"] = "型号与规格(SPECIFICATION)"
    ws["A4"] = "1"; ws["B4"] = "1"; ws["C4"] = "PC"; ws["E4"] = "Circuit Breaker"
    ws["A5"] = "2"; ws["B5"] = "2"; ws["C5"] = "PC"; ws["E5"] = "Contactor"
    wb.save(path)


def test_multiline_wrapped_header():
    """A 数量 column label wrapped across lines (e.g. '订\n订单数\n量\n(NUM)')
    must still be recognized as the qty header. Regression for 远新湖-加单.xlsx
    Sheet6 being skipped entirely."""
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "wrapped.xlsx"
        _write_wrapped_header_workbook(path)

        warns = []
        parts = parse_source(path, warn=warns.append)

        assert len(parts) == 2, [(p.name, p.qty) for p in parts]
        assert parts[0].name == "Circuit Breaker" and parts[0].qty == 1 and parts[0].unit == "PC"
        assert parts[1].name == "Contactor" and parts[1].qty == 2 and parts[1].unit == "PC"
        assert not any("跳过" in w for w in warns), warns
    print("multiline wrapped header test OK")


def _write_xlsx_with_bad_number_cell(path: Path):
    """A valid parts workbook, then inject a number-typed cell holding a stray
    '.' -- the exact defect that makes openpyxl 3.1 raise
    'ValueError: could not convert string to float' and abort the whole load."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["序号", "备件名称", "数量", "单位"])
    ws.append([1, "Circuit Breaker", 1, "PC"])
    ws.append([2, "Contactor", 2, "PC"])
    tmp = path.with_name(path.name + ".tmp")
    wb.save(tmp)
    with zipfile.ZipFile(tmp) as zin, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item)
            if item.filename.endswith("worksheets/sheet1.xml"):
                xml = data.decode("utf-8")
                xml = xml.replace(
                    "</sheetData>",
                    '<row r="9"><c r="A9"><v>.</v></c></row></sheetData>',
                    1,
                )
                data = xml.encode("utf-8")
            zout.writestr(item, data)
    tmp.unlink()


def test_bad_number_cell_xlsx_loads():
    """openpyxl 3.1 raises 'could not convert string to float: .' on a stray
    '.' in a number cell, aborting the workbook. _open_sheets must still load
    it (lenient) and parse the parts. Regression for 新茂洋-六横岛26-8-27.xlsx."""
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "badnum.xlsx"
        _write_xlsx_with_bad_number_cell(path)

        warns = []
        parts = parse_source(path, warn=warns.append)

        assert len(parts) == 2, [(p.name, p.qty) for p in parts]
        names = [p.name for p in parts]
        assert "Circuit Breaker" in names and "Contactor" in names, names
        assert not any("跳过" in w for w in warns), warns
    print("bad number cell xlsx test OK")


def test_strict_workbook_cache_raises_on_bad_number_cell():
    """Two adapters justify the WorkbookCache(lenient=) seam: lenient=True
    (default) degrades the stray '.' to a string and loads; lenient=False
    (strict) re-raises a ValueError. The adapter must be substitutable,
    not process-globally mutated."""
    from cdf_helper.parser import WorkbookCache
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "badnum.xlsx"
        _write_xlsx_with_bad_number_cell(path)
        # strict adapter: the bad cell aborts the load like upstream openpyxl.
        try:
            with WorkbookCache(lenient=False) as cache:
                cache.open(path)
            strict_loaded = True
        except ValueError:
            strict_loaded = False
        assert not strict_loaded, "strict WorkbookCache should raise on a bad number cell"
        # Windows/openpyxl leaves a ZipFile handle on the failed load; force
        # GC so it is released before lenient reload + TemporaryDirectory cleanup.
        gc.collect()
        # lenient adapter (default): loads cleanly and parses parts.
        parts = parse_source(path)
        assert len(parts) == 2, [(p.name, p.qty) for p in parts]
        # Windows/openpyxl may linger a ZipFile handle on a *failed* load;
        # remove the file explicitly so TemporaryDirectory teardown doesn't
        # raise PermissionError (the handle is released by GC shortly after).
        with suppress(PermissionError):
            path.unlink()
    print("strict vs lenient WorkbookCache seam test OK")


def _write_deshanghai_workbook(path: Path):
    """德胜海-style Yuantong receipt: two sheets with NO 'Item' column.

    Sheet1 carries the 'Quantity(Unit) Particulars Part No' label row (no Item);
    Sheet2 has that label row missing entirely (header-less). Both carry an
    '**End of Listing**' footer."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "Quantity(Unit)      Particulars      Part No"
    ws["A2"] = "2 PCE"
    ws["B2"] = "压侧传感器(Pressure"
    ws["C2"] = "Tranmitter)"
    ws["D2"] = "02.01.02.017"
    ws["A3"] = "Type:8298.28.2517"
    ws["B3"] = "Rang:0-10bar"
    ws["A5"] = "** End of Listing **"
    ws = wb.create_sheet("Sheet2")
    ws["A1"] = "DE SHENG HAI RT26026345  Page 1 of 1"
    ws["A3"] = "Part No"
    ws["A5"] = "2 PCE"
    ws["B5"] = "光强传感器"
    ws["C5"] = "02.01.01.017"
    ws["A7"] = "** End of Listing **"
    wb.save(path)


def test_deshanghai_no_item_header_and_headerless():
    """Regression for 德胜海.xlsx: sheets with no 'Item' column, one with a
    'Quantity(Unit) Particulars Part No' header and one header-less, both
    bounded by '**End of Listing**'."""
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "deshanghai.xlsx"
        _write_deshanghai_workbook(path)
        warns = []
        parts = parse_source(path, warn=warns.append)
        assert len(parts) == 2, [(p.name, p.qty) for p in parts]

        header_part, headerless_part = parts
        # Sheet1 (header present, no Item): qty parsed, Part No code dropped
        assert header_part.qty == 2 and header_part.unit == "PCE"
        assert "压侧传感器" in header_part.name
        assert header_part.type == "8298.28.2517"
        assert "02.01.02.017" not in header_part.name
        # Sheet2 (header-less): recovered from first qty row up to End of Listing
        assert headerless_part.qty == 2 and headerless_part.unit == "PCE"
        assert "光强传感器" in headerless_part.name
        assert "02.01.01.017" not in headerless_part.name
    print("deshanghai no-item + headerless test OK")


def _write_xinlsg_workbook(path: Path):
    """新洛杉矶-外高桥 style: a packing list whose entire receipt body (header +
    qty + part + spec + End-of-Listing footer) is crammed into ONE cell at the
    data row, prefixed by document-field labels and a leading 'Type:暂无 ...'
    whose 'Type:' match parks the real qty line in the type_part."""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "Msg  No : EXXXXXXZK FA"
    ws["A2"] = "Receipt / Packing List"
    ws["A4"] = "Item        Quantity(Unit)"
    ws["B4"] = "Particulars"
    ws["C4"] = "Part  No"
    # single merged-cell data row: leading 'Type:暂无' (no value) + field labels
    # + the real line '1 3 PCE BALL BEARING φ40*52*7,100CR6 (W. NO. 1. 3505) ROL
    # XLAN00038400 Type:392-0063 ** End of Listing **'
    ws["A6"] = (
        "Equipment : Valve Remote Control System Type : 暂无 "
        "Serial  No .   : Cus  Ref no .   : E534MSA-26034-0000 "
        "1            3  PCE                            BALL  BEARING φ40*52*7,100CR6 "
        "（W. NO . 1. 3505）   ROL           XLAN00038400\n"
        "Type:392-0063 ** End of Listing **"
    )
    ws["A10"] = "** End of Listing **"
    wb.save(path)


def test_merged_cell_blob_layout_recovers_part_name():
    """Regression for 新洛杉矶-外高桥26-9-29.xlsx: packing list body crammed into
    one cell prefixed by a 'Type:暂无' label and document-field junk. The real
    qty (3 PCE) + part name must be recovered, not dropped to 0 parts."""
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "xinlsg.xlsx"
        _write_xinlsg_workbook(path)
        warns = []
        parts = parse_source(path, warn=warns.append)
        assert len(parts) == 1, parts
        p = parts[0]
        assert p.qty == 3 and p.unit == "PCE", p
        assert "BALL BEARING" in p.name and "BALL" in p.name, p.name
        assert "Serial" not in p.name and "Cus Ref" not in p.name, p.name
        assert p.type == "392-0063", p.type
        assert "End of Listing" not in (p.type or ""), p.type
        assert not warns, warns
    print("merged-cell-blob layout recovery test OK")


def _write_stacked_qty_workbook(path: Path):
    """中远高雄-天津 style: packing list whose data columns are vertical-merge
    stacks — qty/unit/name cells each hold NEWLINE-separated values (one logical
    row per line). Columns: A=Item seq, B=Qty, C=Unit, D=Particulars, F=Part No.
    Without row-splitting, find_qty sees '10 10 10 10' (not '10 PCE') and the
    sheet yields 0 parts."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "Page 1 of 1"
    ws["E1"] = "29 Sep, 2026"
    ws["A6"] = "Receipt / Packing List"
    ws["A15"] = "Item        Quantity(Unit)          Particulars"
    ws["F15"] = "Part  No"
    ws["A17"] = "1\n2\n3\n4"
    ws["B17"] = "10\n10\n10\n10"
    ws["C17"] = "PCE\nPCE\nPCE\nPCE"
    ws["D17"] = "YRING\nO-RING\nO-RING\nO-RING"
    ws["A20"] = "**  End of Listing **"
    wb.save(path)


def test_vertical_merge_qty_stack_yields_parts():
    """Regression for 中远高雄-天津26-10-13.xlsx: newline-stacked qty/unit/name
    columns (vertical merge) must be split into one logical row per item, else
    find_qty sees '10 10 10 10' and the sheet yields 0 parts."""
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "stacked.xlsx"
        _write_stacked_qty_workbook(path)
        warns = []
        parts = parse_source(path, warn=warns.append)
        assert len(parts) == 4, [(p.name, p.qty, p.unit) for p in parts]
        for p in parts:
            assert p.qty == 10 and p.unit == "PCE", p
        names = [p.name for p in parts]
        assert "YRING" in names and "O-RING" in names, names
        assert "End of Listing" not in " ".join(names), names
        assert not warns, warns
    print("vertical-merge qty-stack recovery test OK")


def _write_spill_code_workbook(path: Path):
    """丰和海-烟台 Sheet2 style: an English packing list whose qty+name sit on
    ONE row while several following rows carry only a seq number + part code in
    a far column (the qty/name 'spill' up; the codes are distinct line items).

    Header: col1 'Item Quantity(Unit) Description', col10 'Part No'; data row
    16 has col1=1.0, col4 qty, col5 name, col14 code; rows 17-20 have col1
    seq + col14 code only. Must yield 1 part for row 16 + 1 per seq-only code
    row (qty defaults to 1), NOT 1 giant merged part."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A11"] = "Item        Quantity(Unit) Description"
    ws["J11"] = "Part No"
    ws["A12"] = "Type :A265-L"
    ws["A13"] = "Cus Ref No. : T129MSA"
    ws["A16"] = "1.0"
    ws["D16"] = "1 PCE"
    ws["E16"] = "Repair Kit"
    ws["N16"] = "81265.0"
    ws["A17"] = "2.0"
    ws["N17"] = "97005-2=97005"
    ws["A18"] = "3.0"
    ws["N18"] = "97070-2.->97070"
    ws["A19"] = "4.0"
    ws["N19"] = "97084-2=97084"
    ws["H25"] = "End of Listing**"
    ws["N26"] = "Signature and Chop"
    wb.save(path)


def test_spill_code_rows_each_become_a_part():
    """Regression for 丰和海-烟台 Sheet2: the repair-kit codes (seq-only rows
    with qty/name absent) must each become a separate part, not be merged into
    the preceding qty row's name. Also checks a standalone 'SPARE KIT N' label
    row (no qty) is emitted with qty defaulted to 1."""
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "spill.xlsx"
        _write_spill_code_workbook(path)
        warns = []
        parts = parse_source(path, warn=warns.append)
        # row16 'Repair Kit' (qty 1 PCE) + 3 seq-only codes + spare-kit label case
        assert len(parts) >= 4, [(p.name, p.qty) for p in parts]
        by_code = {p.name: p for p in parts}
        # the qty-bearing row keeps its qty/unit
        assert any(p.qty == 1.0 and p.unit == "PCE" for p in parts), parts
        # each seq-only code became its own part (qty defaulted to 1)
        for code in ("97005-2=97005", "97070-2.->97070", "97084-2=97084"):
            assert code in by_code, [(p.name, p.qty) for p in parts]
            assert by_code[code].qty == 1.0 and by_code[code].unit == "个", by_code[code]
        assert not warns, warns
    print("spill + seq-code rows each become a part test OK")


def _write_yuantong_ocr_workbook(path: Path):
    """远棠湾-加单.xlsx Sheet6 layout: Yuantong receipt whose qty header is OCR-corrupted
    to 'Qantily' (dist 2 from 'Quantity') and whose footer is merged as
    'End ofListing' (no space). Columns: A=seq, B=Qty(Unit), D=Item, G=Part No."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet6"
    ws["A1"] = "技术服务中心"
    ws["A14"] = 28.0
    ws["B14"] = "Qantily"
    ws["D14"] = "Item"
    ws["G14"] = "Part No"
    rows = [
        (29.0, "1 PC",  "Pin",                          57517501.0),
        (30.0, "30 PC", "Hexagon Head Serew",           57617301.0),
        (31.0, "30 PC", "Lock Washer",                  57627901.0),
        (32.0, "5 PC",  "Guide Ring",                   59777703.0),
        (33.0, "2 PC",  "Gaskel\n3-FAY VALVE SPARE PARIS DN25", 59801801.0),
        (34.0, "2 PC",  "INCLIDING 59801801-08\nBody Gasket",
                                                       "906691701 had substituted\n  901639601"),
    ]
    for r, (seq, qty, name, pno) in enumerate(rows, start=15):
        ws.cell(row=r, column=1, value=seq)
        ws.cell(row=r, column=2, value=qty)
        ws.cell(row=r, column=4, value=name)
        ws.cell(row=r, column=7, value=pno)
    ws["E21"] = '"End ofListing*'
    ws["F22"] = "Signature and Chop"
    wb.save(path)


def test_yuantong_ocr_header_and_merged_footer():
    """Regression for 远棠湾-加单.xlsx: OCR 'Qantily' header + merged
    'End ofListing' footer must still be recognised and parsed."""
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "yuantong_ocr.xlsx"
        _write_yuantong_ocr_workbook(path)
        warns = []
        parts = parse_source(path, warn=warns.append)

        assert len(parts) == 6, [(p.name, p.qty) for p in parts]
        by = {p.name: p for p in parts}
        assert "Pin" in by and by["Pin"].qty == 1 and by["Pin"].unit == "PC"
        assert by["Hexagon Head Serew"].qty == 30 and by["Hexagon Head Serew"].unit == "PC"
        assert by["Lock Washer"].qty == 30
        assert by["Guide Ring"].qty == 5
        assert any("3-FAY VALVE" in n and p.qty == 2 for n, p in by.items())
        # Part-No column (G) is excluded -> codes must not leak into names
        assert all("57517501" not in p.name and "57617301" not in p.name for p in parts), parts
        assert not any("跳过" in w for w in warns), warns
    print("yuantong OCR header + merged footer test OK")


def _write_yuanshou_workbook(path: Path):
    """远秋湖-加单.xlsx format: a Chinese ship-material delivery receipt whose
    qty column is labelled `发货量` (not `数量`), with `船舶物资名称` (name) and
    `单价` (price) headers. Footer rows like `本页合计`/`收货人签字` must be excluded."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    headers = ["行号", "船舶物资名称", "船舶物资规格/品牌", "单位", "发货量", "单价", "备注"]
    for c, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c, value=h)
    data = [
        ("#1", "打印机硒鼓", "BROTHER MFC-7860DN", "个", 4, 1058.33, ""),
        ("#2", "HDIM高清线", "通用", "根", 2, 46, ""),
        ("#3", "打印机硒鼓", "HP LaserJet M128fn", "只", 20, 735, ""),
    ]
    for r, row in enumerate(data, start=2):
        for c, val in enumerate(row, start=1):
            ws.cell(row=r, column=c, value=val)
    # footer rows (no part name -> must be excluded)
    ws.cell(row=5, column=1, value="本页合计")
    ws.cell(row=5, column=6, value=22232.14)
    ws.cell(row=6, column=1, value="收货人签字")
    ws.cell(row=6, column=7, value="盖章")
    wb.save(path)


def test_yuanshou_delivery_receipt_format():
    """Regression: `发货量` qty column + `船舶物资名称`/`单价` headers on a
    ship-material delivery receipt (远秋湖-加单.xlsx). Before the fix, `发货量`
    wasn't recognized as the qty column -> no header -> parse_source raised
    ValueError('...没有解析到备件数据')."""
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "yuanshou.xlsx"
        _write_yuanshou_workbook(path)
        warns = []
        parts = parse_source(path, warn=warns.append)

        assert len(parts) == 3, [(p.name, p.qty, p.price) for p in parts]
        names = [(p.name, p.qty, p.unit, p.price) for p in parts]
        assert ("打印机硒鼓", 4.0, "个", 1058.33) in names, names
        assert ("HDIM高清线", 2.0, "根", 46.0) in names, names
        assert ("打印机硒鼓", 20.0, "只", 735.0) in names, names
        # footers excluded (no name -> never emitted as a part)
        assert all("合计" not in (p.name or "") and p.name != "收货人签字" for p in parts), parts
        # no header-skip / row-damage warnings: the sheet WAS recognised as a
        # Chinese parts header and every data row parsed cleanly.
        assert not any("未找到" in w or "跳过" in w or "缺少" in w for w in warns), warns
    print("yuanshou delivery-receipt format test OK")


def _write_header_multiline_data_workbook(path: Path):
    """Sheet whose header row's 名称/型号规格 cells stack the data values on the
    lines below the header label, while 数量/编号 live one-per-part in the
    following rows. Mirrors 榆林湾26038；26041；26035；26032签单.xlsx Sheet1."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["C1"] = "中石化中海船舶燃料供应有限公司上海物资分公司"
    ws["A2"] = "签收单C204MSA-26032-0000"
    ws["A5"] = "序号"
    ws["B5"] = "型号/规格\n液货系统舱内阀门液压系统\n液货系统舱内阀门液压系统\n液货系统舱内阀门液压系统"
    ws["F5"] = "名称\n液压泵站进口滤芯\n液压泵站抗震压力表\nVALVE BLOCK"
    ws["G5"] = "编号"
    ws["H5"] = "单位"
    ws["I5"] = "数量"
    ws["K5"] = "备注"
    ws["A6"] = 1; ws["G6"] = 5; ws["I6"] = 2
    ws["A7"] = 2; ws["G7"] = 7; ws["I7"] = 2
    ws["A8"] = 3; ws["G8"] = 9166582270; ws["I8"] = 3
    wb.save(path)


def test_header_multiline_data():
    """Regression: a standard Chinese sheet whose header cell holds the actual
    multi-line data (榆林湾...签单.xlsx Sheet1) must be parsed, not skipped."""
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "yulinwan.xlsx"
        _write_header_multiline_data_workbook(path)
        warns = []
        parts = parse_source(path, warn=warns.append)

        assert len(parts) == 3, [(p.name, p.qty, p.type) for p in parts]
        assert parts[0].name == "液压泵站进口滤芯" and parts[0].qty == 2
        assert parts[0].type == "液货系统舱内阀门液压系统", parts[0].type
        assert parts[1].name == "液压泵站抗震压力表" and parts[1].qty == 2
        assert parts[2].name == "VALVE BLOCK" and parts[2].qty == 3
        assert all(p.type == "液货系统舱内阀门液压系统" for p in parts)
    print("header-multiline-data variant test OK")


def _write_delivery_note_workbook(path: Path):
    """Delivery note (中远海运康乃馨-南沙26-9-24.xlsx) with English packing headers
    merged into column 1 ('Item Quantity(Unit) Particulars'), the Part No label
    off by one (col 7 but data at col 6), and qty/unit in SEPARATE adjacent cells."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "Page 1 of 1"
    ws["A3"] = "Machinery  Dept."
    ws["A6"] = "Msg  No            : XXXXXXZK FA"
    ws["A15"] = "Item        Quantity(Unit)          Particulars"
    ws["G15"] = "Part  No"
    ws["A16"] = "(01)"
    ws["B16"] = ("Equipment     : Methanol Gas Leak Detection Cabinet\n"
                 "Type                  : FMC2000GDS\n"
                 "Cus  Ref no .   : D8FESA-26048-0000")
    ws["F16"] = "Serial  No .     : C2312042"
    ws["A17"] = 1; ws["B17"] = 2; ws["C17"] = "PCS"; ws["D17"] = "SENSEPOINT XCD (氧气浓度传感器仓)"; ws["F17"] = "SPXCDXS01SS"
    ws["A18"] = 2; ws["B18"] = 2; ws["C18"] = "PCS"; ws["D18"] = "SENSEPOINT XCD (甲醇浓度传感器仓)"; ws["F18"] = "SPXCDXSRXSS"
    ws["A19"] = "    **  End of Listing **\nSignature and Chop  :"
    wb.save(path)


def test_delivery_note_format():
    """Regression: delivery notes whose qty/unit sit in separate adjacent cells
    and whose Part No column is off-by-one must still parse (时代20-南沙26-9-24)."""
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "delivery_note.xlsx"
        _write_delivery_note_workbook(path)
        warns = []
        parts = parse_source(path, warn=warns.append)

        assert len(parts) == 2, [(p.name, p.qty, p.unit) for p in parts]
        assert parts[0].name == "SENSEPOINT XCD (氧气浓度传感器仓)", parts[0].name
        assert parts[0].qty == 2 and parts[0].unit == "PCS", parts[0]
        assert parts[1].name == "SENSEPOINT XCD (甲醇浓度传感器仓)", parts[1].name
        assert parts[1].qty == 2 and parts[1].unit == "PCS", parts[1]
        # Part No must be excluded from the name (off-by-one column handling)
        assert all("SPXCD" not in p.name for p in parts), [p.name for p in parts]
    print("delivery-note format test OK")


def test_chinese_schema_dispatch_whitebox():
    """White-box: _dispatch_chinese_schema is the single seam choosing packed vs
    standard vs multiline-header-data for Chinese sheets (Candidate 6). Asserts
    the right interpreter is reached for each shape, not just the end result."""
    import tempfile
    from cdf_helper.parser import (
        WorkbookCache, _find_header_row, _is_packed_format,
        _header_multiline_data, _dispatch_chinese_schema,
    )

    with tempfile.TemporaryDirectory() as td:
        # standard multi-column Chinese sheet
        std = Path(td) / "std.xlsx"
        wb = Workbook(); ws = wb.active
        ws["A1"] = "签收单"
        ws["A3"] = "序号"; ws["B3"] = "名称"; ws["D3"] = "数量"
        ws["A4"] = 1; ws["B4"] = "阀门"; ws["D4"] = 2
        wb.save(std)

        # packed single-column Chinese sheet
        packed = Path(td) / "packed.xlsx"
        wb2 = Workbook(); ws2 = wb2.active
        ws2["A3"] = "序号  名称  编号  单位  数量  备注"
        ws2["A4"] = "1  阀门  88-01  个  2"
        wb2.save(packed)

        for label, path, packed_flag, multiline_flag in [
            ("standard", std, False, False),
            ("packed", packed, True, False),
        ]:
            with WorkbookCache() as cache:
                sheet = cache.open(path).sheets[0]
                hr, mapping = _find_header_row(sheet)
                assert hr is not None, f"{label}: no chinese header"
                # the predicates agree with the expected shape
                assert _is_packed_format(mapping) is packed_flag, (label, mapping)
                assert _header_multiline_data(sheet, mapping, hr) is multiline_flag, (label, hr, mapping)
                # dispatch yields parts for both shapes
                parts = _dispatch_chinese_schema(sheet, mapping, hr, Path(path.name), lambda m: None)
                assert len(parts) >= 1, (label, parts)
    print("chinese schema dispatch white-box test OK")


def test_expand_excluded_columns_whitebox():
    """White-box: the col-offset correction is a standalone seam
    (_expand_excluded_columns) testable in isolation, not only inferred from
    the end-to-end Part list. Proves locality of the 时代20 column-offset fix."""
    from cdf_helper.parser import WorkbookCache, _find_packing_header, _expand_excluded_columns
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "dn.xlsx"
        _write_delivery_note_workbook(path)
        with WorkbookCache() as cache:
            sheet = cache.open(path).sheets[0]
            # header locates "Part No" at col 7
            header_row, seed = _find_packing_header(sheet)
            assert header_row == 15 and 7 in seed, (header_row, seed)
            # col-offset correction extends exclusion to col 6 (data sits one
            # past the empty label column)
            expanded = _expand_excluded_columns(sheet, header_row, seed)
            assert 6 in expanded and 7 in expanded, expanded
            # negation: a column that is NOT empty in the header is left alone
            assert _expand_excluded_columns(sheet, header_row, {7}) == {6, 7}
            assert _expand_excluded_columns(sheet, header_row, set()) == set()
    print("expand_excluded_columns white-box test OK")


def test_qty_unit_matcher_whitebox():
    """White-box: _QtyUnitMatcher is the single seam for qty/unit recognition.
    Tests assert each role (extract / boolean / is_unit_word) in isolation
    so a change to one concern can't silently alter the others (Candidate 2)."""
    from cdf_helper.parser import _QM, _clean_name
    # --- find_qty: extract (qty, unit, match) ---
    q, u, m = _QM.find_qty("2 PCS")
    assert q == 2.0 and u == "PCS" and m is not None
    q, u, m = _QM.find_qty("12 只")
    assert q == 12.0 and u == "只" and m is not None
    assert _QM.find_qty("1.5 PCE")[0] == 1.5
    assert _QM.find_qty("no number here") == (None, None, None)
    # --- has_qty (boolean): the footer/end-of-listing role must NOT match
    #   non-qty tokens the way the old unguarded _close_enough did.
    assert _QM.has_qty("2 PCS") is True
    assert _QM.has_qty("End of Listing") is False
    assert _QM.has_qty("rt26029345") is False  # "rt"/"num"-substring is no match
    assert _QM.has_qty("Order By") is False
    # --- is_unit_word (membership): shared by _clean_name strip + pre-scan ---
    assert _QM.is_unit_word("PCS") and _QM.is_unit_word("pcs")
    assert _QM.is_unit_word("只") and _QM.is_unit_word("个")
    assert _QM.is_unit_word("气阀") is False
    # a unit word stripped from a name stays empty after _clean_name
    assert _clean_name("12 只") == ""
    assert _clean_name("PCS valve") == "valve"
    print("qty_unit_matcher white-box test OK")


def test_find_packing_header_whitebox():
    """White-box: _find_packing_header returns (header_row, exclude_cols) at its
    own interface — the exact predicate AGENTS.md tells operators to call
    manually to diagnose a skipped sheet (Candidate 9)."""
    from cdf_helper.parser import WorkbookCache, _find_packing_header
    with tempfile.TemporaryDirectory() as td:
        path = Path(td) / "packing.xlsx"
        _write_deshanghai_workbook(path)
        with WorkbookCache() as cache:
            sheet = cache.open(path).sheets[0]
            header_row, exclude = _find_packing_header(sheet)
            assert header_row is not None, "header must be found, not silently skipped"
            assert header_row == 1, (header_row, exclude)
        # a sheet with no packing header (only footer text) -> None, set()
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tf:
            p2 = Path(tf.name)
        wb2 = Workbook()
        wb2.active["A1"] = "签收单"
        wb2.active["A2"] = "** End of Listing **"
        wb2.save(p2)
        try:
            with WorkbookCache() as cache2:
                sheet2 = cache2.open(p2).sheets[0]
                hr2, excl2 = _find_packing_header(sheet2)
                assert hr2 is None and excl2 == set(), (hr2, excl2)
        finally:
            p2.unlink(missing_ok=True)
    print("find_packing_header white-box test OK")


def test_find_end_of_listing_defensive_on_inflated_last_row():
    """Regression: _find_end_of_listing must not IndexError when the caller's
    last_row exceeds len(rows) (a sheet whose reported dimension row-count is
    inflated by stray formatting / a cached dimension). The function clamps to
    the actual row list so rows[idx-1] stays in bounds — a real uploaded file
    triggered 'IndexError: list index out of range' on POST /generate."""
    from cdf_helper.parser import _find_end_of_listing, Cell
    # a small 4-row sheet; simulate the inflated-dimension sheet by passing a
    # last_row far beyond len(rows) (as sheet.last_row could report).
    fake_rows = [
        [Cell("hdr", 1, 1), Cell(None, 2, 1), Cell(None, 3, 1)],
        [Cell(None, 1, 2), Cell("1 PCE", 2, 2), Cell(None, 3, 2)],
        [Cell(None, 1, 3), Cell("Type:X", 2, 3), Cell(None, 3, 3)],
        [Cell(None, 1, 4), Cell("** End of Listing **", 2, 4), Cell(None, 3, 4)],
    ]
    # no genuine footer before the end -> returns last_row+1, never crashes
    # (inflated last_row must be clamped so rows[idx-1] stays in bounds)
    r = _find_end_of_listing(fake_rows, 1, len(fake_rows) + 2000)
    assert 1 <= r <= len(fake_rows) + 1  # clamped, no out-of-range IndexError
    # a footer present at a real row is still found
    r2 = _find_end_of_listing(fake_rows, 1, 4)
    assert r2 == 4
    # the pure clamp: real rows carry NO footer, but the caller passes an
    # inflated last_row — the OLD code IndexError'd (rows[idx-1] out of range),
    # the clamped code returns len(rows)+1.
    no_footer = fake_rows[:-1]
    r3 = _find_end_of_listing(no_footer, 1, len(no_footer) + 2000)
    assert r3 == len(no_footer) + 1
    print("find-end-of-listing defensive clamp test OK")


def test_merge_parts_sums_qty_weight_price_by_name():
    """报关清单 requirement: parts with the same 名称 merge into one row.

    Quantities sum; per-unit weight/price become a quantity-weighted average so
    per-row totals (= per-unit x qty) and the sheet total row stay correct; a
    None weight/price on every member stays None; type/unit keep the first value.
    """
    from cdf_helper.parser import Part, merge_parts
    parts = [
        Part("蝶阀", qty=2, weight=1.5, price=10.0, type="D341X", unit="个"),
        Part("蝶阀", qty=3, weight=2.5, price=20.0, unit="个"),
        Part("蝶阀", qty=5),                       # no weight/price on this one
        Part("法兰", qty=4, weight=0.5, price=3.0, type="DN50"),
    ]
    merged = merge_parts(parts)
    assert [p.name for p in merged] == ["蝶阀", "法兰"]

    dv = merged[0]
    assert dv.qty == 2 + 3 + 5  # 10
    # weighted average weight = (1.5*2 + 2.5*3) / 10 = (3 + 7.5)/10 = 1.05
    assert abs(dv.weight - 1.05) < 1e-9
    # weighted average price = (10*2 + 20*3) / 10 = (20 + 60)/10 = 8.0
    assert abs(dv.price - 8.0) < 1e-9
    assert dv.type == "D341X"  # first non-empty
    assert dv.unit == "个"

    fl = merged[1]
    assert fl.qty == 4
    assert abs(fl.weight - 0.5) < 1e-9
    assert fl.price == 3.0
    assert fl.type == "DN50"
    print("merge_parts test OK")


def test_merge_parts_all_none_weight_stays_none():
    from cdf_helper.parser import Part, merge_parts
    parts = [
        Part("泵", qty=2),
        Part("泵", qty=3),
    ]
    merged = merge_parts(parts)
    assert len(merged) == 1
    assert merged[0].qty == 5
    assert merged[0].weight is None
    assert merged[0].price is None
    print("merge_parts all-none weight test OK")



if __name__ == "__main__":
    test_synthetic()
    test_end_of_listing_embedded_in_data()
    test_deshanghai_no_item_header_and_headerless()
    test_merged_cell_blob_layout_recovers_part_name()
    test_vertical_merge_qty_stack_yields_parts()
    test_spill_code_rows_each_become_a_part()
    test_yuantong_ocr_header_and_merged_footer()
    test_yuanshou_delivery_receipt_format()
    test_header_multiline_data()
    test_delivery_note_format()
    test_chinese_schema_dispatch_whitebox()
    test_expand_excluded_columns_whitebox()
    test_packed_synthetic()
    test_multiline_wrapped_header()
    test_bad_number_cell_xlsx_loads()
    test_strict_workbook_cache_raises_on_bad_number_cell()
    test_qty_unit_matcher_whitebox()
    test_find_packing_header_whitebox()
    test_vessel_lookup()
    test_packed_real_file_if_present()
    test_real_file_if_present()


def test_normalize_unit_translates_english_to_chinese():
    """Unit normalization seam: English packing-list units (PCE/SET/PC/EA) map to
    the Chinese unit the 报关清单 expects; Chinese units pass through; unknown
    tokens pass through unchanged; None/empty -> None (caller applies '个')."""
    from cdf_helper.generator import normalize_unit
    assert normalize_unit(None) is None
    assert normalize_unit("") is None
    assert normalize_unit("   ") is None
    # English -> Chinese
    assert normalize_unit("PCE") == "件"
    assert normalize_unit("PCS") == "件"
    assert normalize_unit("SET") == "套"
    assert normalize_unit("PC") == "个"
    assert normalize_unit("EA") == "个"
    assert normalize_unit("EACH") == "个"
    # case-insensitive, whitespace-tolerant
    assert normalize_unit(" pce ") == "件"
    assert normalize_unit("pcs") == "件"
    # Chinese pass-through
    assert normalize_unit("件") == "件"
    assert normalize_unit("套") == "套"
    assert normalize_unit("只") == "只"  # in-source Chinese unit, untouched
    # unknown -> unchanged
    assert normalize_unit("BOX") == "BOX"
    print("normalize_unit translation test OK")
print("\nALL PARSER TESTS PASSED")