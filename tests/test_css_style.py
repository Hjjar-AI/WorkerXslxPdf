from css_style import DEFAULT_CSS, Style


def test_defaults_and_user_override(tmp_path):
    user = tmp_path / "my.css"
    user.write_text(":root{--primary:#7a1f3d;} .profile{columns:3;} .value{font-size:20px;}", encoding="utf-8")
    st = Style.load(str(user))
    assert st.int_(".profile", "columns", 0) == 3
    assert st.color(".section-title", "color", (0, 0, 0)) == (0x7a, 0x1f, 0x3d)     # var(--primary)
    assert round(st.pt(".value", "font-size", 0), 2) == 15.0                          # 20px = 15pt
    assert st.int_(".index", "columns", 0) == 3                                       # untouched default


def test_units_margin_and_text():
    st = Style(DEFAULT_CSS)
    assert st.mm(".header", "height", 0) == 13.5
    assert st.margin("@page") == (8, 6, 9, 6)
    assert st.text(".back-button", "content") == "العودة إلى الفهرس"
    assert Style(".a{height:1cm}").mm(".a", "height", 0) == 10
