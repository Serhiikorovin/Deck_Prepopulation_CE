# -*- coding: utf-8 -*-
"""Repeatable template updater for the standard ERM deck.

The retired stretch slide is removed, two blank section-title slides are
inserted, and the existing sufficiency/balance slides are renumbered. Changes
are located by table tokens and are safe to re-run.

For templates from before the cNOS-outlook section change - with
{{TABLE:04_SELLOUT}} / {{TABLE:03_STRETCH}} - restore
Standard_ERM_Deck_original.pptx and run prepare_template.py instead.

Run:  python update_template.py
"""
import sys
from copy import deepcopy
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

sys.stdout.reconfigure(encoding="utf-8", errors="replace")

HERE = Path(__file__).resolve().parent
TEMPLATE = HERE / "templates" / "Standard_ERM_Deck.pptx"


def iter_shapes(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(sh.shapes)
        else:
            yield sh


def find_token_slide(prs, token):
    for i, slide in enumerate(prs.slides):
        for sh in iter_shapes(slide.shapes):
            if sh.has_text_frame and f"{{{{TABLE:{token}}}}}" in sh.text_frame.text:
                return i
    return None


def delete_slide(prs, index):
    sldIdLst = prs.slides._sldIdLst
    sldId = list(sldIdLst)[index]
    prs.part.drop_rel(sldId.rId)
    sldIdLst.remove(sldId)


def duplicate_slide_before(prs, index):
    target = prs.slides[index]
    new = prs.slides.add_slide(target.slide_layout)
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    sldIdLst.remove(ids[-1])
    sldIdLst.insert(index, ids[-1])
    return new


def duplicate_slide_after(prs, index):
    source = prs.slides[index]
    new = prs.slides.add_slide(source.slide_layout)
    for rel in source.part.rels.values():
        if rel.reltype != RT.SLIDE_LAYOUT:
            new.part.rels.add_relationship(
                rel.reltype, rel._target, rel.rId, rel.is_external)
    if source._element.cSld.bg is not None:
        new._element.cSld.insert(0, deepcopy(source._element.cSld.bg))
    for shape in source.shapes:
        if shape.is_placeholder:
            continue
        new.shapes._spTree.insert_element_before(
            deepcopy(shape.element), "p:extLst")

    sld_id_list = prs.slides._sldIdLst
    slide_ids = list(sld_id_list)
    new_id = slide_ids[-1]
    sld_id_list.remove(new_id)
    sld_id_list.insert(index + 1, new_id)
    return new


def slide_title(slide):
    title = slide.shapes.title
    return title.text_frame.text.strip() if title is not None and title.has_text_frame else ""


def ensure_divider_before(prs, token, title, previous_title=None):
    target_index = find_token_slide(prs, token)
    if target_index is None:
        return False
    if target_index > 0:
        divider = prs.slides[target_index - 1]
        current_title = slide_title(divider)
        if current_title == title:
            return False
        if previous_title is not None and current_title == previous_title:
            divider.shapes.title.text_frame.text = title
            return True
    slide = duplicate_slide_before(prs, target_index)
    if slide.shapes.title is not None:
        slide.shapes.title.text_frame.text = title
    return True


def ensure_outlook_scenarios(prs):
    base_token = "03_OUTLOOK_HISTORY"
    stretch_token = "03_OUTLOOK_HISTORY_STRETCH"
    base_indices = [index for index, slide in enumerate(prs.slides)
                    if any(sh.has_text_frame
                           and f"{{{{TABLE:{base_token}}}}}" in sh.text_frame.text
                           for sh in iter_shapes(slide.shapes))]
    stretch_indices = [index for index, slide in enumerate(prs.slides)
                       if any(sh.has_text_frame
                              and f"{{{{TABLE:{stretch_token}}}}}" in sh.text_frame.text
                              for sh in iter_shapes(slide.shapes))]
    if not base_indices:
        return False

    base_index = base_indices[0]
    base = prs.slides[base_index]
    changed = False
    for index in reversed(base_indices[1:]):
        delete_slide(prs, index)
        changed = True
    for index in reversed(stretch_indices[1:]):
        delete_slide(prs, index)
        changed = True
    stretch_index = stretch_indices[0] if stretch_indices else None
    if slide_title(base) != "2. FY / SEMESTER OUTLOOK - BASE":
        base.shapes.title.text_frame.text = "2. FY / SEMESTER OUTLOOK - BASE"
        changed = True

    if stretch_index is None:
        stretch = duplicate_slide_after(prs, base_index)
        for shape in iter_shapes(stretch.shapes):
            if shape.has_text_frame:
                shape.text_frame.text = shape.text_frame.text.replace(
                    f"{{{{TABLE:{base_token}}}}}", f"{{{{TABLE:{stretch_token}}}}}")
        stretch.shapes.title.text_frame.text = "2. FY / SEMESTER OUTLOOK - STRETCH"
        return True

    stretch = prs.slides[stretch_index]
    title_shape = stretch.shapes.title
    for shape in list(stretch.shapes):
        if (shape.is_placeholder
                and shape.placeholder_format.type == PP_PLACEHOLDER.TITLE
                and shape.element is not title_shape.element):
            shape.element.getparent().remove(shape.element)
            changed = True
    if slide_title(stretch) != "2. FY / SEMESTER OUTLOOK - STRETCH":
        stretch.shapes.title.text_frame.text = "2. FY / SEMESTER OUTLOOK - STRETCH"
        changed = True
    return changed


def main():
    prs = Presentation(str(TEMPLATE))
    changed = False

    for index in reversed(range(len(prs.slides))):
        slide = prs.slides[index]
        title = slide_title(slide).upper()
        has_base_plan_token = any(
            sh.has_text_frame and "{{TABLE:04_BASE_PLAN}}" in sh.text_frame.text
            for sh in iter_shapes(slide.shapes))
        if title.startswith(("2B. BASE PLAN", "BASE PLAN")) or has_base_plan_token:
            delete_slide(prs, index)
            changed = True
            print(f"removed Base Plan slide (was slide {index + 1})")

    i_stretch = find_token_slide(prs, "05_STRETCH")
    if i_stretch is not None:
        delete_slide(prs, i_stretch)
        changed = True
        print(f"removed stretch slide (was slide {i_stretch + 1})")

    changed |= ensure_outlook_scenarios(prs)

    changed |= ensure_divider_before(
        prs, "03_OUTLOOK_HISTORY", "1. ACTUAL PERFORMANCE ANALYSIS")
    changed |= ensure_divider_before(
        prs, "01_SUFFICIENCY_OUTLOOK", "3. KEY GROWTH DRIVERS OVERVIEW",
        previous_title="3. UPDATED OUTLOOK")

    balance_detail_index = find_token_slide(prs, "02_BALANCE_BY_QUARTER")
    if balance_detail_index is not None:
        delete_slide(prs, balance_detail_index)
        changed = True

    for token in ("01_SUFFICIENCY_OUTLOOK", "02_BALANCE"):
        index = find_token_slide(prs, token)
        if index is None:
            continue
        title = slide_title(prs.slides[index])
        if token == "01_SUFFICIENCY_OUTLOOK":
            prs.slides[index].shapes.title.text_frame.text = (
                "4. Topline Outlook - H1 / H2 / FY")
            prs.slides[index]._element.set("show", "0")
            changed = True
        elif title.startswith("3."):
            prs.slides[index].shapes.title.text_frame.text = "4." + title[2:]
            changed = True
        if token == "02_BALANCE" and title.startswith("3b"):
            prs.slides[index].shapes.title.text_frame.text = "4b" + title[2:]
            changed = True

    for slide in prs.slides:
        title = slide_title(slide)
        if title.startswith("AGENDA") and slide._element.get("show") != "0":
            slide._element.set("show", "0")
            changed = True
        if title.startswith("4. HOT TOPICS / OTHER"):
            slide.shapes.title.text_frame.text = "5." + title[2:]
            changed = True

    if not changed:
        print("Template already has the requested section slides and numbering.")
        return 0

    prs.save(str(TEMPLATE))
    print(f"template saved: {TEMPLATE} ({len(prs.slides)} slides)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
