from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
import sys
import os
import json
from pathlib import Path


def validate_pptx_path(path):
    suffix = Path(path).suffix.lower()
    if suffix == ".ppt":
        print("Legacy .ppt files are not supported by python-pptx; convert/export to .pptx first.")
        sys.exit(1)
    if suffix != ".pptx":
        print(f"Expected a .pptx file, got: {path}")
        sys.exit(1)


def collect_shape_text(shape, out):
    # Normal text-bearing shapes
    if getattr(shape, "has_text_frame", False):
        text = shape.text.strip()
        if text:
            out.append(text)

    # Tables
    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                text = cell.text.strip()
                if text:
                    out.append(text)

    # Grouped shapes
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for subshape in shape.shapes:
            collect_shape_text(subshape, out)


def extract_presentation_text(path):
    validate_pptx_path(path)
    prs = Presentation(path)
    slides_text = {}

    for i, slide in enumerate(prs.slides, start=1):
        out = []
        for shape in slide.shapes:
            collect_shape_text(shape, out)
        slides_text[i] = "\n".join(out).strip()

    return slides_text


def replace_text_in_text_frame(text_frame, replacements):
    changed = False
    full_text = text_frame.text

    new_text = full_text
    for old, new in replacements.items():
        if old in new_text:
            new_text = new_text.replace(old, new)

    if new_text != full_text:
        text_frame.text = new_text
        changed = True

    return changed


def replace_text_in_shape(shape, replacements):
    changed = False

    # Normal text boxes / auto shapes
    if getattr(shape, "has_text_frame", False):
        if replace_text_in_text_frame(shape.text_frame, replacements):
            changed = True

    # Tables
    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                if cell.text_frame is not None:
                    if replace_text_in_text_frame(cell.text_frame, replacements):
                        changed = True

    # Grouped shapes
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for subshape in shape.shapes:
            if replace_text_in_shape(subshape, replacements):
                changed = True

    return changed


def replace_text_in_presentation(input_path, output_path, replacements):
    validate_pptx_path(input_path)
    prs = Presentation(input_path)
    total_changes = 0

    for slide in prs.slides:
        for shape in slide.shapes:
            if replace_text_in_shape(shape, replacements):
                total_changes += 1

    prs.save(output_path)
    return total_changes


def load_replacements(raw):
    if os.path.exists(raw):
        with open(raw, "r", encoding="utf-8-sig") as handle:
            raw = handle.read()

    try:
        replacements = json.loads(raw)
    except json.JSONDecodeError as e:
        print(f"Invalid JSON replacements: {e}")
        sys.exit(1)

    if not isinstance(replacements, dict):
        print("Replacements must be a JSON object like: {\"old\":\"new\"}")
        sys.exit(1)

    return replacements


def print_usage():
    print("Usage:")
    print("  Read mode:")
    print("    python pptx_tool.py read <file.pptx>")
    print("")
    print("  Replace mode:")
    print('    python pptx_tool.py replace <file.pptx> <output.pptx> \'{"old text":"new text"}\'')


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print_usage()
        sys.exit(1)

    mode = sys.argv[1].lower()

    if mode == "read":
        pptx_path = sys.argv[2]

        if not os.path.exists(pptx_path):
            print(f"File not found: {pptx_path}")
            sys.exit(1)

        validate_pptx_path(pptx_path)
        data = extract_presentation_text(pptx_path)

        for slide_no, text in data.items():
            print(f"\n===== Slide {slide_no} =====")
            print(text if text else "[No readable text found]")

    elif mode == "replace":
        if len(sys.argv) < 5:
            print_usage()
            sys.exit(1)

        input_path = sys.argv[2]
        output_path = sys.argv[3]
        replacements_raw = sys.argv[4]

        if not os.path.exists(input_path):
            print(f"File not found: {input_path}")
            sys.exit(1)

        validate_pptx_path(input_path)
        replacements = load_replacements(replacements_raw)

        changes = replace_text_in_presentation(input_path, output_path, replacements)
        print(f"Saved updated file: {output_path}")
        print(f"Shapes/tables changed: {changes}")

    else:
        print_usage()
        sys.exit(1)
