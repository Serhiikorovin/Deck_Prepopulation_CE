# -*- coding: utf-8 -*-
"""One-off/repeatable template updater: Standard_ERM_Deck.pptx -> new section set.

  * removes the Sell-out slide (section retired),
  * converts "2. FY / SEMESTER OUTLOOK" to the 5-quarter cNOS history table,
  * inserts "2b. BASE PLAN (P6M run-rate)" and "2c. STRETCH - HELP NEEDED"
    slides after it (clones of the outlook slide),
  * inserts a HIDDEN "3b DETAIL - BALANCE BY QUARTER" slide after 3b.

Safe to re-run: slides are located by their {{TABLE:...}} tokens, and the
script aborts if the expected sellout/stretch tokens are not found (i.e. it
has already been applied).

Run:  python update_template.py
"""
import copy
import sys
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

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


def replace_token(slide, old, new):
    for sh in iter_shapes(slide.shapes):
        if sh.has_text_frame and old in sh.text_frame.text:
            for para in sh.text_frame.paragraphs:
                for run in para.runs:
                    if old in run.text:
                        run.text = run.text.replace(old, new)
                        return True
            # token split across runs: fall back to whole-frame rewrite
            tf = sh.text_frame
            tf.text = tf.text.replace(old, new)
            return True
    return False


def retitle(slide, old_fragment, new_title):
    for sh in iter_shapes(slide.shapes):
        if sh.has_text_frame and old_fragment in sh.text_frame.text:
            sh.text_frame.text = sh.text_frame.text.replace(old_fragment, new_title)
            return True
    return False


def delete_slide(prs, index):
    sldIdLst = prs.slides._sldIdLst
    sldId = list(sldIdLst)[index]
    prs.part.drop_rel(sldId.rId)
    sldIdLst.remove(sldId)


def clone_slide(prs, index):
    """Deep-copy the slide's shapes onto a new slide with the same layout."""
    src = prs.slides[index]
    dest = prs.slides.add_slide(src.slide_layout)
    for shp in list(dest.shapes):           # drop layout-inherited placeholders
        shp._element.getparent().remove(shp._element)
    for shp in src.shapes:
        dest.shapes._spTree.append(copy.deepcopy(shp._element))
    return dest


def move_slide(prs, from_idx, to_idx):
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    sldIdLst.remove(ids[from_idx])
    sldIdLst.insert(to_idx, ids[from_idx])


def main():
    prs = Presentation(str(TEMPLATE))

    i_sellout = find_token_slide(prs, "04_SELLOUT")
    i_stretch = find_token_slide(prs, "03_STRETCH")
    if i_sellout is None and i_stretch is None:
        sys.exit("Template already uses the new section set - nothing to do.")
    if i_sellout is None or i_stretch is None:
        sys.exit("Template is in an unexpected state (one of 04_SELLOUT / "
                 "03_STRETCH missing) - restore Standard_ERM_Deck_original.pptx.")

    # NOTE: clones are added BEFORE the sell-out slide is deleted - python-pptx
    # names new slide parts by slide count, so deleting first would collide
    # partnames and corrupt the package.

    # 1. outlook slide -> 5-quarter history
    replace_token(prs.slides[i_stretch], "{{TABLE:03_STRETCH}}",
                  "{{TABLE:03_OUTLOOK_HISTORY}}")
    print(f"slide {i_stretch + 1}: token -> 03_OUTLOOK_HISTORY")

    # 2. two clones of the outlook slide: base plan + stretch (help needed),
    #    inserted directly after it (insert reversed to keep the order)
    for title, token in [("2c. STRETCH SCENARIO - HELP NEEDED", "{{TABLE:05_STRETCH}}"),
                         ("2b. BASE PLAN (P6M RUN-RATE)", "{{TABLE:04_BASE_PLAN}}")]:
        dest = clone_slide(prs, i_stretch)
        replace_token(dest, "{{TABLE:03_OUTLOOK_HISTORY}}", token)
        retitle(dest, "2. FY / SEMESTER OUTLOOK", title)
        move_slide(prs, len(prs.slides) - 1, i_stretch + 1)
        print(f"inserted '{title}' as slide {i_stretch + 2}")

    # 3. hidden balance-by-quarter slide after 3b
    i_balance = find_token_slide(prs, "02_BALANCE")
    if i_balance is None:
        sys.exit("02_BALANCE token not found - template unexpected.")
    dest = clone_slide(prs, i_balance)
    replace_token(dest, "{{TABLE:02_BALANCE}}", "{{TABLE:02_BALANCE_BY_QUARTER}}")
    retitle(dest, "3b. SUFFICIENCY BALANCE",
            "3b DETAIL - BALANCE BY QUARTER (hidden slide)")
    move_slide(prs, len(prs.slides) - 1, i_balance + 1)
    dest._element.set("show", "0")          # hidden slide
    print(f"inserted hidden balance-by-quarter slide as slide {i_balance + 2}")

    # 4. sell-out slide out (last - see note above)
    i_sellout = find_token_slide(prs, "04_SELLOUT")
    delete_slide(prs, i_sellout)
    print(f"removed sell-out slide (was slide {i_sellout + 1})")

    prs.save(str(TEMPLATE))
    print(f"template saved: {TEMPLATE} ({len(prs.slides)} slides)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
