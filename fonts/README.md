# Fonts

`style.css` uses **Tajawal** by default (SIL Open Font License, see `OFL.txt`).

Get it with:

```bash
python download_fonts.py
```

You can also use `Arial`, `Tahoma`, `Segoe UI` or any `.ttf` file: edit `body { font-family: ... }` in `style.css`.
If no font is found the program falls back to a system font that supports Arabic.
