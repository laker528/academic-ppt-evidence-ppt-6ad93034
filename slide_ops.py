"""Inspect native PowerPoint layouts and build a deck from an evidence-bound plan."""

import argparse
import hashlib
import io
import json
import math
import os
import re
import sys
import tempfile
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


def digest(data):
    return hashlib.sha256(data).hexdigest()


def xml_digest(element):
    return digest(etree.tostring(element, method="c14n", exclusive=True))


def open_deck(path):
    if path.suffix.lower() != ".potx":
        return Presentation(path)
    buffer = io.BytesIO()
    with ZipFile(path) as source, ZipFile(buffer, "w") as target:
        for entry in source.infolist():
            data = source.read(entry)
            if entry.filename == "[Content_Types].xml":
                data = data.replace(
                    b"presentationml.template.main+xml",
                    b"presentationml.presentation.main+xml",
                )
            target.writestr(entry, data)
    buffer.seek(0)
    return Presentation(buffer)


def box(shape):
    return shape.left, shape.top, shape.width, shape.height


def inches(values):
    return [round(value / Inches(1), 4) if value is not None else None for value in values]


def describe(shape):
    item = {
        "shape_id": shape.shape_id, "name": shape.name,
        "type": str(shape.shape_type), "box_in": inches(box(shape)),
    }
    if shape.is_placeholder:
        item.update(slot=shape.placeholder_format.idx, slot_type=str(shape.placeholder_format.type))
    if shape.has_text_frame:
        item["text"] = shape.text
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        item["children"] = [describe(child) for child in shape.shapes]
    return item


def inspect(deck):
    return {
        "size_in": inches((deck.slide_width, deck.slide_height)),
        "masters": [
            {"master_index": i, "name": master.name, "layouts": [
                {"layout_index": j, "name": layout.name,
                 "placeholders": [describe(s) for s in layout.placeholders]}
                for j, layout in enumerate(master.slide_layouts)
            ]}
            for i, master in enumerate(deck.slide_masters)
        ],
        "slides": [
            {"number": i, "slide_id": slide.slide_id, "layout": slide.slide_layout.name,
             "layout_part": str(slide.slide_layout.part.partname),
             "shapes": [describe(shape) for shape in slide.shapes],
             "notes": notes_text(slide)}
            for i, slide in enumerate(deck.slides, 1)
        ],
    }


def notes_text(slide):
    if slide.has_notes_slide:
        frame = slide.notes_slide.notes_text_frame
        return frame.text if frame is not None else None
    return None


def part_signature(part):
    if part.content_type.endswith("+xml") or part.content_type == "application/xml":
        return xml_digest(etree.fromstring(part.blob))
    return digest(part.blob)


def linked_parts(part):
    return {
        rid: (rel.reltype, rel.target_ref if rel.is_external else part_signature(rel.target_part))
        for rid, rel in part.rels.items()
        if not rel.reltype.endswith(("/slide", "/slideLayout", "/slideMaster", "/notesMaster"))
    }


def slide_state(slide):
    return {
        "xml": xml_digest(slide._element),
        "layout": str(slide.slide_layout.part.partname),
        "parts": linked_parts(slide.part),
        "notes": notes_text(slide),
        "shapes": {shape.shape_id: xml_digest(shape._element) for shape in slide.shapes},
    }


def design_state(deck):
    return {
        str(part.partname): {
            "xml": part_signature(part),
            "relationships": {
                rid: (rel.reltype, rel.target_ref,
                      None if rel.is_external else part_signature(rel.target_part))
                for rid, rel in part.rels.items()
            },
        }
        for part in deck.part.package.iter_parts()
        if re.match(r"^/ppt/(slideMasters|slideLayouts|theme|notesMasters)/", str(part.partname))
        and str(part.partname).endswith(".xml")
    }


def paragraphs(frame, items):
    if not items:
        raise ValueError("paragraphs must contain at least one entry")
    originals = list(frame.paragraphs)
    baseline = deepcopy(originals[0]._p)
    for index, item in enumerate(items):
        item = {"text": item} if isinstance(item, str) else item
        if index < len(originals):
            paragraph = originals[index]
        else:
            paragraph = frame.add_paragraph()
            paragraph._p.addprevious(deepcopy(baseline))
            parent = paragraph._p.getparent()
            parent.remove(paragraph._p)
            paragraph = frame.paragraphs[index]
        runs = paragraph.runs
        old_styles = {xml_digest(run._r.rPr) if run._r.rPr is not None else None for run in runs}
        if len(old_styles) > 1 or any(child.tag == qn("a:fld") for child in paragraph._p):
            raise ValueError("mixed-format paragraph or field: use exact replacement or native run editing")
        style = deepcopy(runs[0]._r.rPr) if runs else None
        paragraph.clear()
        run = paragraph.add_run()
        if style is not None:
            run._r.insert(0, style)
        run.text = item["text"]
        if "level" in item:
            paragraph.level = item["level"]
    for surplus in originals[len(items):]:
        surplus._p.getparent().remove(surplus._p)


def exact_replace(frame, old, new):
    if not old:
        raise ValueError("old text must be nonempty")
    rendered = sum(p.text.count(old) for p in frame.paragraphs)
    runs = [r for p in frame.paragraphs for r in p.runs if old in r.text]
    if rendered != 1 or len(runs) != 1:
        raise ValueError(f"expected one match within a single editable run for {old!r}; found {rendered}")
    runs[0].text = runs[0].text.replace(old, new, 1)


def add_picture(slide, file, region, original):
    left, top, width, height = region
    with Image.open(file) as image:
        px_width, px_height = image.size
    factor = min(width / px_width, height / px_height)
    w, h = round(factor * px_width), round(factor * px_height)
    picture = slide.shapes.add_picture(str(file), left + (width - w) // 2, top + (height - h) // 2, w, h)
    if original is not None and original.shape_type == MSO_SHAPE_TYPE.PICTURE:
        original._element.addprevious(picture._element)
        original._element.getparent().remove(original._element)
    return picture


def add_table(slide, action, region):
    rows = action["rows"]
    if not rows or not rows[0] or any(len(row) != len(rows[0]) for row in rows):
        raise ValueError("rows must be a nonempty rectangular matrix")
    shape = slide.shapes.add_table(len(rows), len(rows[0]), *region)
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            cell = shape.table.cell(i, j)
            cell.text = str(value)
            p = cell.text_frame.paragraphs[0]
            if i and re.fullmatch(r"[+−-]?(?:\d[\d,.]*)(?:%|\s*±\s*[\d.]+)?", str(value)):
                p.alignment = PP_ALIGN.RIGHT
            if "font_pt" in action:
                p.font.size = Pt(action["font_pt"])
    return shape


def add_chart(slide, action, region):
    kinds = {"bar": XL_CHART_TYPE.BAR_CLUSTERED, "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
             "line": XL_CHART_TYPE.LINE_MARKERS}
    chart_type = action["chart_type"]
    categories, series = action["categories"], action["series"]
    if not categories or not series:
        raise ValueError("chart requires categories and series")
    if not str(action["unit"]).strip():
        raise ValueError("chart requires a unit, including 'unitless' where applicable")
    data = CategoryChartData()
    data.categories = [str(category) for category in categories]
    for row in series:
        values = row["values"]
        if len(values) != len(categories) or not any(value is not None for value in values):
            raise ValueError("each chart series must align with categories and include a value")
        if any(value is not None and (type(value) not in (int, float) or not math.isfinite(value))
               for value in values):
            raise ValueError("chart values must be finite numbers or null")
        data.add_series(row["name"], values, number_format=action.get("number_format", "General"))
    shape = slide.shapes.add_chart(kinds[chart_type], *region, data)
    shape.chart.has_legend = len(series) > 1
    axis = shape.chart.value_axis
    axis.has_title = True
    axis.axis_title.text_frame.text = action["unit"]
    observed = [value for row in series for value in row["values"] if value is not None]
    if chart_type in {"bar", "column"}:
        if min(observed) >= 0:
            axis.minimum_scale = 0
        elif max(observed) <= 0:
            axis.maximum_scale = 0
    return shape


def apply_action(slide, action, plan_root):
    kind = action["type"]
    selectors = [field for field in ("slot", "shape_id", "box_in") if field in action]
    if len(selectors) != 1:
        raise ValueError("select exactly one slot, shape_id, or box_in")
    selector = selectors[0]
    target = None
    if selector == "slot":
        target = slide.placeholders[action["slot"]]
    elif selector == "shape_id":
        target = next(s for s in slide.shapes if s.shape_id == action["shape_id"])
    target_id = target.shape_id if target is not None else None
    if kind in {"text", "replace_text"}:
        if target is None or not target.has_text_frame:
            raise ValueError("text action requires an editable text shape or slot")
        if kind == "text":
            paragraphs(target.text_frame, action["paragraphs"])
        else:
            exact_replace(target.text_frame, action["old"], action["new"])
        return target_id, target
    if target is not None and selector == "shape_id" and (
        kind != "picture" or target.shape_type != MSO_SHAPE_TYPE.PICTURE
    ):
        raise ValueError("shape_id for an exhibit requires authorized picture replacement")
    if target is not None and target.has_text_frame and target.text.strip():
        raise ValueError("an exhibit requires an empty slot or a verified free region")
    region = box(target) if target is not None else tuple(Inches(x) for x in action["box_in"])
    if len(region) != 4 or None in region or min(region[2:]) <= 0:
        raise ValueError("invalid exhibit region")
    if kind == "picture":
        shape = add_picture(slide, plan_root / action["path"], region, target)
    elif kind == "table":
        shape = add_table(slide, action, region)
    elif kind == "chart":
        shape = add_chart(slide, action, region)
    else:
        raise ValueError(f"unknown action {kind!r}")
    return target_id, shape


def apply_page(slide, page, plan_root, edit, deck):
    refs = page.get("evidence", [])
    for ref in refs:
        if not all(isinstance(ref.get(k), str) and ref[k].strip() for k in ("file", "locator", "supports")):
            raise ValueError("every evidence entry needs file, locator, and supports")
    if not edit and not all(page.get(k) for k in ("role", "claim", "notes", "evidence")):
        raise ValueError("each generated slide needs role, claim, notes, and evidence")
    actions, warnings = [], []
    for action in page.get("actions", []):
        source_id, shape = apply_action(slide, action, plan_root)
        actions.append({"type": action["type"], "before_id": source_id, "after_id": shape.shape_id})
        left, top, width, height = box(shape)
        if None not in (left, top, width, height) and (
            min(left, top) < 0 or left + width > deck.slide_width or top + height > deck.slide_height
        ):
            warnings.append(f"shape {shape.shape_id} extends past slide boundary")
    if "notes" in page:
        frame = slide.notes_slide.notes_text_frame
        if frame is None:
            raise ValueError("notes layout has no editable body placeholder")
        citations = [
            f"{ref['file']} · {ref['locator']} — {ref['supports']}"
            + (f" ({ref['qualification']})" if ref.get("qualification") else "")
            for ref in refs
        ]
        frame.text = "\n".join([page["notes"], "", "Evidence", *citations]) if refs else page["notes"]
    return {"slide_id": slide.slide_id, "actions": actions, "bounds_warnings": warnings,
            "notes_updated": "notes" in page, "evidence": refs, "role": page.get("role"),
            "claim": page.get("claim"), "seconds": page.get("seconds")}


def save_verified(deck, base, output, report_path, planned, original, design, edit):
    output.parent.mkdir(parents=True, exist_ok=True)
    handle, name = tempfile.mkstemp(suffix=".pptx", dir=output.parent)
    os.close(handle)
    staged = Path(name)
    try:
        deck.save(staged)
        reopened = open_deck(staged)
        checked = {slide.slide_id: slide_state(slide) for slide in reopened.slides}
        touched = {record["slide_id"]: record for record in planned}
        issues = []
        if list(checked) != [slide.slide_id for slide in deck.slides]:
            issues.append("slide count or order changed on save")
        updated_design = design_state(reopened)
        changed_design = sorted(key for key, signature in design.items()
                                if updated_design.get(key) != signature)
        if changed_design:
            issues.append("existing template parts changed")
        if edit and list(original) != list(checked):
            issues.append("edit changed slide ids or order")
        for slide_id in sorted(original.keys() & checked.keys()) if edit else ():
            before, after = original[slide_id], checked[slide_id]
            record = touched.get(slide_id)
            if record is None:
                if before != after:
                    issues.append(f"untouched slide {slide_id} differs")
                continue
            if before["layout"] != after["layout"]:
                issues.append(f"layout changed on slide {slide_id}")
            if not record["notes_updated"] and before["notes"] != after["notes"]:
                issues.append(f"unrequested notes change on slide {slide_id}")
            allowed = {a[key] for a in record["actions"] for key in ("before_id", "after_id")}
            shapes = before["shapes"].keys() | after["shapes"].keys()
            changes = sorted(i for i in shapes if before["shapes"].get(i) != after["shapes"].get(i))
            record["changed_shape_ids"] = changes
            record["before_sha256"] = before["xml"]
            record["after_sha256"] = after["xml"]
            if set(changes) - allowed:
                issues.append(f"unrequested object change on slide {slide_id}")
        for record in planned:
            record["notes_present"] = bool(checked[record["slide_id"]]["notes"])
        report = {
            "status": "failed" if issues else "structural-pass",
            "base_file": base.name, "base_sha256": digest(base.read_bytes()),
            "output_file": output.name if not issues else None, "output_sha256": digest(staged.read_bytes()),
            "slide_count": len(checked), "slide_ids": list(checked), "issues": issues,
            "changed_template_parts": changed_design, "pages": planned,
        }
        write_json(report_path, report)
        if issues:
            raise ValueError("; ".join(issues))
        staged.replace(output)
        return report
    finally:
        staged.unlink(missing_ok=True)


def build(base, plan_path, output, report_path):
    if len({p.resolve() for p in (base, plan_path, output, report_path)}) != 4:
        raise ValueError("base, plan, output, and report must use separate paths")
    plan = json.loads(plan_path.read_text(encoding="utf-8-sig"))
    mode = plan["mode"]
    if mode not in {"generate", "edit"}:
        raise ValueError("mode must be generate or edit")
    edit = mode == "edit"
    deck = open_deck(base)
    design = design_state(deck)
    originals = {slide.slide_id: slide_state(slide) for slide in deck.slides} if edit else {}
    sample_count = len(deck.slides)
    actual_count = sample_count if edit else len(plan["slides"])
    if actual_count < 1 or plan["expected_slide_count"] != actual_count:
        raise ValueError("plan does not match the required slide count")
    available = {slide.slide_id: slide for slide in deck.slides} if edit else {}
    records, seen = [], set()
    for page in plan["slides"]:
        if edit:
            slide = available[page["slide_id"]]
        else:
            master_i, layout_i = page["master_index"], page["layout_index"]
            if min(master_i, layout_i) < 0:
                raise ValueError("master and layout indices must be nonnegative")
            slide = deck.slides.add_slide(deck.slide_masters[master_i].slide_layouts[layout_i])
        if slide.slide_id in seen:
            raise ValueError("duplicate slide_id in plan")
        seen.add(slide.slide_id)
        records.append(apply_page(slide, page, plan_path.parent, edit, deck))
    if not edit:
        # Remove sample references after appending, so new slide part names cannot collide.
        for entry in list(deck.slides._sldIdLst)[:sample_count]:
            deck.part.drop_rel(entry.rId)
            deck.slides._sldIdLst.remove(entry)
    return save_verified(deck, base, output, report_path, records, originals, design, edit)


def write_json(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    info = commands.add_parser("inspect")
    info.add_argument("deck", type=Path)
    info.add_argument("--json", type=Path, required=True)
    create = commands.add_parser("build")
    for flag in ("base", "plan", "out", "report"):
        create.add_argument(f"--{flag}", type=Path, required=True)
    args = parser.parse_args()
    try:
        if args.command == "inspect":
            write_json(args.json, inspect(open_deck(args.deck)))
        else:
            result = build(args.base, args.plan, args.out, args.report)
            print(f"{result['status']}: {result['slide_count']} slide(s) -> {args.out}")
    except (ValueError, KeyError, IndexError, OSError, StopIteration, TypeError) as error:
        print(f"{args.command} failed: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
