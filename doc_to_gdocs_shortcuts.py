import os
import sys
import time

import pyautogui
import pyperclip
from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

pyautogui.FAILSAFE = True  # move mouse to top-left corner to abort

TYPING_SPEED = 0.02
PAUSE_BEFORE_START = 5
DEFAULT_FONT_SIZE = 11  # Google Docs default body text size
MAX_FONT_SIZE_STEPS = 24
TABLE_INSERT_TEMPLATE = os.environ.get(
    "GDOCS_TABLE_CMD",
    "Insert table: {cols} columns x {rows} rows",
)

ALIGNMENT_MAP = {
    WD_ALIGN_PARAGRAPH.LEFT: "left",
    WD_ALIGN_PARAGRAPH.CENTER: "center",
    WD_ALIGN_PARAGRAPH.RIGHT: "right",
    WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
}


def iter_block_items(parent):
    """Yield paragraphs and tables in document order."""
    if isinstance(parent, DocxDocument):
        parent_elm = parent.element.body
    elif isinstance(parent, _Cell):
        parent_elm = parent._tc
    else:
        raise ValueError(f"Unsupported container: {type(parent)!r}")

    for child in parent_elm.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, parent)
        elif child.tag == qn("w:tbl"):
            yield Table(child, parent)


def _effective_bool(run_value, font_value):
    if run_value is not None:
        return bool(run_value)
    if font_value is not None:
        return bool(font_value)
    return False


def _run_font_size_pt(run, para):
    if run.font.size:
        return int(run.font.size.pt)
    style = para.style
    if style and style.font and style.font.size:
        return int(style.font.size.pt)
    return None


def _list_kind(para):
    """Return 'numbered', 'bullet', or None."""
    style_name = (para.style.name or "") if para.style else ""
    upper = style_name.upper()
    if "NUMBER" in upper or "NUM" in upper and "LIST" in upper:
        return "numbered"
    if "BULLET" in upper or "LIST" in upper:
        return "bullet"

    p_pr = para._element.pPr
    if p_pr is not None and p_pr.numPr is not None:
        # Word list item; default to bullet if style name is ambiguous
        if "NUMBER" in upper:
            return "numbered"
        return "bullet"

    return None


def _parse_paragraph(para):
    alignment = para.alignment or WD_ALIGN_PARAGRAPH.LEFT
    runs = []
    for run in para.runs:
        if not run.text:
            continue
        runs.append(
            {
                "text": run.text,
                "bold": _effective_bool(run.bold, run.font.bold),
                "italic": _effective_bool(run.italic, run.font.italic),
                "font_size": _run_font_size_pt(run, para),
            }
        )

    text = para.text
    if not text.strip():
        return {"type": "blank"}

    return {
        "type": "paragraph",
        "text": text,
        "alignment": ALIGNMENT_MAP.get(alignment, "left"),
        "runs": runs,
        "list_kind": _list_kind(para),
    }


def _parse_table(table):
    table_data = []
    for row in table.rows:
        row_data = [cell.text.strip() for cell in row.cells]
        table_data.append(row_data)

    if not table_data:
        return None

    return {
        "type": "table",
        "data": table_data,
        "rows": len(table_data),
        "cols": len(table_data[0]),
    }


def read_docx(file_path):
    """Extract paragraphs and tables from docx in document order."""
    doc = Document(file_path)
    content = []

    for block in iter_block_items(doc):
        if isinstance(block, Paragraph):
            element = _parse_paragraph(block)
            if element:
                content.append(element)
        elif isinstance(block, Table):
            element = _parse_table(block)
            if element:
                content.append(element)

    return content


def type_text(text, speed=TYPING_SPEED):
    """Insert text into the focused editor (Unicode-safe via paste)."""
    if not text:
        return

    parts = text.split("\n")
    for index, part in enumerate(parts):
        if part:
            if speed > 0 and part.isascii() and all(c.isprintable() or c == "\t" for c in part):
                for char in part:
                    pyautogui.typewrite(char, interval=speed)
            else:
                pyperclip.copy(part)
                pyautogui.hotkey("ctrl", "v")
                time.sleep(0.12)
        if index < len(parts) - 1:
            pyautogui.hotkey("shift", "enter")
            time.sleep(0.1)


def apply_font_size_change(current_size, target_size):
    """Change font size using Docs shortcuts; returns the new tracked size."""
    if current_size == target_size:
        return current_size

    size_diff = target_size - current_size
    steps = min(abs(size_diff), MAX_FONT_SIZE_STEPS)
    if abs(size_diff) > MAX_FONT_SIZE_STEPS:
        print(
            f"    ! Font step capped at {MAX_FONT_SIZE_STEPS} "
            f"(wanted {size_diff:+d} pt; Docs shortcuts are approximate)"
        )

    if size_diff > 0:
        for _ in range(steps):
            pyautogui.hotkey("ctrl", "shift", ".")
            time.sleep(0.1)
        new_size = current_size + steps
        print(f"    ✓ Font: ~{new_size}pt (↑ {steps} from {current_size}pt)")
    else:
        for _ in range(steps):
            pyautogui.hotkey("ctrl", "shift", ",")
            time.sleep(0.1)
        new_size = current_size - steps
        print(f"    ✓ Font: ~{new_size}pt (↓ {steps} from {current_size}pt)")

    time.sleep(0.2)
    return new_size


def type_with_formatting(run_data, speed=TYPING_SPEED, current_font_size=DEFAULT_FONT_SIZE):
    """Apply per-run formatting, type text, then clear run-level formatting."""
    final_font_size = current_font_size

    if run_data["bold"]:
        pyautogui.hotkey("ctrl", "b")
        print("    ✓ BOLD ON")
        time.sleep(0.3)

    if run_data["italic"]:
        pyautogui.hotkey("ctrl", "i")
        print("    ✓ ITALIC ON")
        time.sleep(0.3)

    if run_data["font_size"]:
        final_font_size = apply_font_size_change(current_font_size, run_data["font_size"])

    time.sleep(0.2)
    type_text(run_data["text"], speed)
    time.sleep(0.2)

    if run_data["italic"]:
        pyautogui.hotkey("ctrl", "i")
        print("    ✓ ITALIC OFF")
        time.sleep(0.3)

    if run_data["bold"]:
        pyautogui.hotkey("ctrl", "b")
        print("    ✓ BOLD OFF")
        time.sleep(0.3)

    return final_font_size


def apply_list_style(list_kind):
    """Apply bullet or numbered list before typing the line."""
    try:
        if list_kind == "numbered":
            pyautogui.hotkey("ctrl", "shift", "7")
            print("    ✓ Numbered list applied")
        else:
            pyautogui.hotkey("ctrl", "shift", "8")
            print("    ✓ Bullet list applied")
        time.sleep(0.3)
    except Exception as exc:
        print(f"    ✗ List style error: {exc}")


def apply_alignment(alignment):
    """Apply paragraph alignment (skip left — Docs default)."""
    if alignment == "left":
        return

    try:
        time.sleep(0.2)
        shortcuts = {
            "center": ("ctrl", "shift", "e", "CENTER"),
            "right": ("ctrl", "shift", "r", "RIGHT"),
            "justify": ("ctrl", "shift", "j", "JUSTIFY"),
        }
        if alignment in shortcuts:
            keys = shortcuts[alignment]
            pyautogui.hotkey(*keys[:3])
            print(f"    → {keys[3]}")
        time.sleep(0.3)
    except Exception as exc:
        print(f"    ✗ Alignment error: {exc}")


def insert_table(rows, cols):
    """Insert a table via the Docs command palette (Alt+/)."""
    print(f"    📊 Inserting table ({rows}x{cols})...")
    try:
        pyautogui.hotkey("alt", "/")
        time.sleep(0.8)

        command = TABLE_INSERT_TEMPLATE.format(rows=rows, cols=cols)
        type_text(command, speed=0)
        time.sleep(0.5)

        pyautogui.press("enter")
        time.sleep(1.0)
        print("    ✓ Table created")
    except Exception as exc:
        print(f"    ✗ Table error: {exc}")


def fill_table(table_data):
    """Fill table cells with data."""
    rows = len(table_data)
    cols = len(table_data[0]) if table_data else 0
    print(f"    ↳ Filling {rows} rows x {cols} columns...")

    time.sleep(0.5)

    for row_idx, row in enumerate(table_data):
        for col_idx, cell_text in enumerate(row):
            type_text(cell_text, speed=0)
            if col_idx < cols - 1 or row_idx < rows - 1:
                pyautogui.press("tab")
                time.sleep(0.2)
            time.sleep(0.1)


def _end_paragraph(current_font_size):
    """Finish a paragraph: one line break, reset font size if needed."""
    pyautogui.press("enter")
    time.sleep(0.2)

    if current_font_size != DEFAULT_FONT_SIZE:
        new_size = apply_font_size_change(current_font_size, DEFAULT_FONT_SIZE)
        print(f"    ↺ Reset to default {DEFAULT_FONT_SIZE}pt")
        return new_size
    return current_font_size


def process_docx(file_path, typing_speed=TYPING_SPEED):
    print("=" * 70)
    print("DOCX to Google Docs")
    print("=" * 70)
    print(f"\n📄 Reading file: {file_path}")

    try:
        content = read_docx(file_path)
    except Exception as exc:
        print(f"❌ Error: {exc}")
        import traceback

        traceback.print_exc()
        return

    print(f"✅ Found {len(content)} elements")
    print(f"\n⏳ Starting in {PAUSE_BEFORE_START} seconds...")
    print("   👉 Click on your Google Doc NOW!")
    print("   (Move mouse to the top-left corner to abort.)\n")

    for remaining in range(PAUSE_BEFORE_START, 0, -1):
        print(f"   {remaining}...", end="", flush=True)
        time.sleep(1)

    print("\n✍️  TYPING!\n")

    current_font_size = DEFAULT_FONT_SIZE

    for idx, element in enumerate(content):
        if element["type"] == "blank":
            print(f"[{idx + 1}] (blank line)")
            pyautogui.press("enter")
            time.sleep(0.2)
            continue

        if element["type"] == "paragraph":
            preview = (
                element["text"][:50] + "..."
                if len(element["text"]) > 50
                else element["text"]
            )
            print(f"[{idx + 1}] {preview}")

            apply_alignment(element["alignment"])

            list_kind = element.get("list_kind")
            if list_kind:
                apply_list_style(list_kind)

            if element["runs"]:
                for run in element["runs"]:
                    current_font_size = type_with_formatting(
                        run, typing_speed, current_font_size
                    )
            else:
                type_text(element["text"], typing_speed)

            current_font_size = _end_paragraph(current_font_size)

        elif element["type"] == "table":
            print(f"[{idx + 1}] Table")
            insert_table(element["rows"], element["cols"])
            fill_table(element["data"])
            pyautogui.press("enter")
            time.sleep(0.2)

    print("\n✅ DONE!\n")


if __name__ == "__main__":
    typing_speed = TYPING_SPEED

    if len(sys.argv) < 2:
        print("Usage: python doc_to_gdocs_shortcuts.py <docx_file> [typing_speed]")
        print("  typing_speed: seconds per character for ASCII (0 = paste only)")
        print("  GDOCS_TABLE_CMD: env template, e.g. 'Insert table: {cols} columns x {rows} rows'")
        sys.exit(1)

    docx_path = sys.argv[1]

    if len(sys.argv) > 2:
        try:
            typing_speed = float(sys.argv[2])
        except ValueError:
            print(f"Invalid typing speed {sys.argv[2]!r}; using default {TYPING_SPEED}")

    process_docx(docx_path, typing_speed)
