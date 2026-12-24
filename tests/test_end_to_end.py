import openpyxl
import pytest

pytest.importorskip("fpdf")
pytest.importorskip("uharfbuzz")
pypdf = pytest.importorskip("pypdf")

import make_profiles as mp  # noqa: E402


@pytest.fixture()
def staff(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "حالي"
    ws.append(["الاسم الثلاثي", "الاسم الاول", "اسم الاب", "الكنية", "الرقم الوطني", "الموبايل",
               "مكان العمل (القسم )", "الفئة", "ملاحظات"])
    for i in range(7):
        ws.append([f"عامل {i}", "عامل", "أب", str(i), str(12345678900 + i), f"09331112{i}2",
                   "المخبر" if i % 2 else "الإدارة", "أولى", "ملاحظة " * 30 if i == 0 else ""])
    p = tmp_path / "staff.xlsx"
    wb.save(p)
    return str(p)


def cfg(**kw):
    return dict(mp.DEFAULTS, check_report=False, **kw)


def test_pdf_has_index_bookmarks_and_links(staff, tmp_path):
    out = tmp_path / "o.pdf"
    mp.run(staff, str(out), cfg(), log=lambda m: None)
    r = pypdf.PdfReader(str(out))
    assert len(r.outline) == 7
    assert len(r.pages[0].get("/Annots", [])) >= 7                    # index links
    assert len(r.pages) >= 1 + 7                                      # index + >=1 page/worker
    assert "فهرس" in (r.pages[0].extract_text() or "")                # page 1 is the index itself
                                                                  # (regression: old fpdf2 drew worker 1 over it)


def test_split_filter_sort(staff, tmp_path):
    res = mp.run(staff, str(tmp_path / "o.pdf"),
                 cfg(split_by="مكان العمل (القسم )", sort_by=["الاسم الثلاثي"], sort_desc=True,
                     filters=[{"field": "الفئة", "op": "equals", "value": "أولى"}]),
                 log=lambda m: None)
    assert len(res["files"]) == 2


def test_password_masking_and_summary(staff, tmp_path):
    pytest.importorskip("cryptography")
    out = tmp_path / "o.pdf"
    mp.run(staff, str(out), cfg(pdf_password="pw", mask={"الرقم الوطني": 4}, summary=True,
                                required=["الموبايل"]), log=lambda m: None)
    r = pypdf.PdfReader(str(out))
    assert r.is_encrypted and r.decrypt("pw")
    text = "".join(p.extract_text() for p in r.pages)
    assert "12345678900" not in text and "8900" in text


def test_one_page_mode_and_progress(staff, tmp_path):
    seen = []
    out = tmp_path / "o.pdf"
    mp.run(staff, str(out), cfg(one_page=True), log=lambda m: None, progress=lambda d, t: seen.append((d, t)))
    assert len(pypdf.PdfReader(str(out)).pages) == 1 + 7              # index + one page each
    assert seen[-1] == (7, 7)


def test_layout_overlay_with_group_options(staff, tmp_path):
    layout = {"groups": [{"title": "أ", "fields": ["الاسم الاول", "الكنية"], "columns": 2, "color": "#7a1f3d"}],
              "hidden": ["ملاحظات"], "labels": {"الاسم الاول": "الاسم"}}
    res = mp.run(staff, str(tmp_path / "o.pdf"), cfg(presets={"p": layout}, preset="p"), log=lambda m: None)
    assert res["files"]
    with pytest.raises(ValueError):
        mp.run(staff, str(tmp_path / "o2.pdf"), cfg(preset="missing"), log=lambda m: None)


def test_check_only_writes_report(staff, tmp_path):
    out = tmp_path / "o.pdf"
    res = mp.run(staff, str(out), dict(mp.DEFAULTS, check_only=True), log=lambda m: None)
    assert res["report"] and not out.exists()
