"""Возвращает канонический регистр имён свойств/методов после точки.

VBIDE при экспорте местами переводит имена членов в нижний регистр
(Me.caption, c.width, GoTo bad). VBA регистронезависим, но файлы
читают люди, поэтому регистр восстанавливаем.
"""
import io
import os
import re
import sys

MEMBERS = [
    "Caption", "Width", "Height", "Left", "Top", "Font", "Size", "Name",
    "Text", "Value", "Style", "ListIndex", "ListCount", "List", "AddItem",
    "Clear", "Enabled", "Visible", "Locked", "MaxLength", "BackColor",
    "ForeColor", "ColumnCount", "ColumnWidths", "ControlTipText",
    "PasswordChar", "MultiLine", "ScrollBars", "AutoSize", "WordWrap",
    "Default", "Cancel", "Tag", "Alignment", "TextAlign", "SpecialEffect",
    "TakeFocusOnClick", "MousePointer", "TabIndex", "EnterFieldBehavior",
    "MatchRequired", "RowSource", "Selected", "BorderStyle", "SetFocus",
    "Controls", "Add", "Item", "Count", "Repaint", "ZOrder", "Lines",
    "DeleteLines", "AddFromString", "CodeModule", "CountOfLines",
    "EnableEvents", "ScreenUpdating", "DisplayAlerts", "Calculation",
    "Range", "Cells", "Rows", "Columns", "Offset", "Resize", "Activate",
    "Select", "Copy", "Paste", "ClearContents", "EntireRow", "Interior",
    "Pattern", "PatternColor", "ColorIndex", "Font2", "Bold", "Italic",
    "NumberFormat", "HorizontalAlignment", "VerticalAlignment",
    "WrapText", "AutoFit", "MergeCells", "Borders", "LineStyle",
    "Weight", "EdgeBottom", "Union", "Address", "Row", "Column",
]

LOOKUP = {m.lower(): m for m in MEMBERS}
PATTERN = re.compile(r"\.([A-Za-z_][A-Za-z0-9_]*)")

# Метки, которые VBIDE тоже опускает в нижний регистр.
LABELS = {"bad": "Bad", "err": "Err"}


def fix_members(text: str) -> str:
    def repl(m):
        word = m.group(1)
        return "." + LOOKUP.get(word.lower(), word)

    return PATTERN.sub(repl, text)


def fix_labels(text: str) -> str:
    for low, proper in LABELS.items():
        text = re.sub(r"(?im)^(\s*)" + low + r":", lambda m: m.group(1) + proper + ":", text)
        text = re.sub(r"(?i)\bGoTo\s+" + low + r"\b", "GoTo " + proper, text)
    return text


def main(path: str) -> None:
    with io.open(path, "r", encoding="utf-8-sig", newline="") as f:
        text = f.read()
    text = fix_members(text)
    text = fix_labels(text)
    with io.open(path, "w", encoding="utf-8", newline="") as f:
        f.write(text)


if __name__ == "__main__":
    for p in sys.argv[1:]:
        main(p)
