import datetime as dt

import openpyxl
import pytest

import data_tools as D

KNOWN = ["الاسم الثلاثي", "الرقم الوطني", "الموبايل", "تاريخ الولادة", "مكان العمل (القسم )", "الفئة"]


def make_xlsx(path, rows, sheet="بيانات", extra_sheet=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for r in rows:
        ws.append(r)
    if extra_sheet:
        ws2 = wb.create_sheet(extra_sheet[0])
        for r in extra_sheet[1]:
            ws2.append(r)
    wb.save(path)


def test_norm_unifies_arabic_spelling():
    assert D.norm("الكنيه") == D.norm("الكنية")
    assert D.norm("إسم  الأب") == D.norm("اسم الاب")
    assert D.norm("مكان العمل (القسم)") == D.norm("مكان العمل ( القسم )")


def test_match_headers_spelling_alias_duplicates():
    headers, notes = D.match_headers(
        ["الاسم الثلاثي", "الرقم الوطني", "الجوال", "الموبايل", "الرقم الوطني", "مكان العمل (القسم)"],
        KNOWN, {"الجوال": "الموبايل"}, fuzzy=True)
    assert "الرقم الوطني (2)" in headers
    assert "الموبايل (2)" in headers                    # alias + original -> second one renamed
    assert "مكان العمل (القسم )" in headers             # spelling variant matched
    kinds = {k for k, _, _ in notes}
    assert {"alias", "spelling", "duplicate"} <= kinds


def test_header_row_is_detected_below_title_lines(tmp_path):
    p = tmp_path / "f.xlsx"
    make_xlsx(p, [["قائمة العاملين 2026"], [], ["الاسم الثلاثي", "الرقم الوطني", "الموبايل"],
                  ["سامر", "12345678901", "0933111222"]])
    t = D.load_table(str(p), known=KNOWN)
    assert t["header_row"] == 3 and t["header_auto"]
    assert len(t["workers"]) == 1 and t["workers"][0]["الاسم الثلاثي"] == "سامر"


def test_manual_header_row(tmp_path):
    p = tmp_path / "f.xlsx"
    make_xlsx(p, [["x", "y"], ["الاسم الثلاثي", "الموبايل"], ["سامر", "0933"]])
    t = D.load_table(str(p), header_row=2, known=KNOWN)
    assert t["header_row"] == 2 and t["workers"][0]["الموبايل"] == "0933"


def test_csv_cp1256_semicolon_keeps_leading_zero(tmp_path):
    p = tmp_path / "t.csv"
    p.write_bytes("الاسم الثلاثي;الموبايل\nسامر;0933111222\n".encode("cp1256"))
    t = D.load_table(str(p), known=KNOWN)
    assert t["workers"][0]["الموبايل"] == "0933111222"


def test_dates_are_formatted_and_text_dates_normalized():
    assert D.fmt(dt.datetime(1990, 3, 5)) == "1990-03-05"
    workers = [{"تاريخ الولادة": "5/3/1985", "_row": 2}]
    D.normalize_dates(workers, ["تاريخ الولادة"])
    assert workers[0]["تاريخ الولادة"] == "1985-03-05"


@pytest.mark.parametrize("expr,op", [("الفئة=أولى", "equals"), ("الفئة=أولى|ثانية", "in"),
                                     ("الفئة!=أولى", "not_equals"), ("الفئة~أو", "contains"),
                                     ("الموبايل?", "not_empty"), ("الموبايل!?", "empty")])
def test_parse_filter_expr(expr, op):
    assert D.parse_filter_expr(expr)["op"] == op


def test_filters_and_sort_and_split():
    ws = [{"الفئة": "ثانية", "الاسم": "ب10"}, {"الفئة": "أولى", "الاسم": "ب2"}, {"الفئة": "أولى", "الاسم": ""}]
    kept = D.apply_filters(ws, [D.parse_filter_expr("الفئة=أولى")])
    assert len(kept) == 2
    order = D.sort_workers(ws, ["الاسم"])
    assert [w["الاسم"] for w in order] == ["ب2", "ب10", ""]          # natural order, empty last
    parts = D.split_groups(ws, "الفئة")
    assert set(parts) == {"ثانية", "أولى"}


def test_mask_and_safe_filename():
    assert D.mask_value("12345678901", 4) == "•••••••8901"
    assert D.mask_value("123", 9) == "•23"                       # at least one character is always hidden
    assert "/" not in D.safe_filename("a/b") and ":" not in D.safe_filename('قسم: "A"')


def test_report_finds_problems():
    ws = [{"الاسم الثلاثي": "أ", "الرقم الوطني": "12345678901", "الموبايل": "933111222", "تاريخ الولادة": "؟؟", "_row": 2},
          {"الاسم الثلاثي": "ب", "الرقم الوطني": "12345678901", "الموبايل": "0933111222", "تاريخ الولادة": "1990-01-01", "_row": 3},
          {"الاسم الثلاثي": "", "الاسم الاول": "", "الرقم الوطني": "123", "_row": 4}]
    info = {"sheet": "s", "header_row": 1, "header_auto": True, "notes": []}
    text, counts = D.build_report(info, ws, lambda w: w.get("الاسم الثلاثي", ""),
                                  ["الاسم الثلاثي", "الرقم الوطني", "الموبايل", "تاريخ الولادة"])
    assert counts["الرقم الوطني: قيم مكررة"] == 2
    assert counts["صفوف بلا اسم"] == 1
    assert "تواريخ غير مقروءة" in counts and counts["تواريخ غير مقروءة"] == 1
    assert "12345678901" not in text                         # IDs are masked in the report


def test_completeness_counts_only_required_fields():
    ws = [{"الموبايل": "1", "ملاحظات": ""}, {"الموبايل": "", "ملاحظات": "x"}]
    D.completeness(ws, ["الموبايل"])
    assert ws[0]["_pct"] == 100 and ws[1]["_pct"] == 0 and ws[1]["_missing"] == ["الموبايل"]


def test_option_lists_mapping_and_check(tmp_path):
    p = tmp_path / "f.xlsx"
    make_xlsx(p, [["الاسم الثلاثي", "الفئة", "حالة العامل الوظيفية"], ["أ", "الأولى", "على رأس عمله"],
                  ["ب", "أولى", "ندب"]],
              extra_sheet=("خيارات", [["الفئة", "الحالة"], ["أولى", "على رأس عمله"], ["ثانية", "ندب"]]))
    lists = D.load_option_lists(str(p))
    mapping, info = D.map_lists(lists, ["الاسم الثلاثي", "الفئة", "حالة العامل الوظيفية"],
                                {"الحالة": "حالة العامل الوظيفية"})
    assert mapping == {"الفئة": "الفئة", "الحالة": "حالة العامل الوظيفية"}
    t = D.load_table(str(p), known=KNOWN)
    checks = dict(D.check_option_values(t["workers"], mapping, lists, lambda w: w["الاسم الثلاثي"]))
    bad = [v for k, v in checks.items() if "الفئة" in k][0]
    assert len(bad) == 1 and "الأولى" in bad[0]


def test_missing_lists_sheet_returns_none(tmp_path):
    p = tmp_path / "f.xlsx"
    make_xlsx(p, [["الاسم الثلاثي"], ["أ"]])
    assert D.load_option_lists(str(p)) is None


def test_unsupported_file_type(tmp_path):
    with pytest.raises(ValueError):
        D.file_kind(tmp_path / "x.pdf")
