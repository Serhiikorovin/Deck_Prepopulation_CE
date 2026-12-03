# -*- coding: utf-8 -*-
"""One-off/repeatable template updater: remove the retired stretch slide.

The stretch scenario slide ({{TABLE:05_STRETCH}}, '2c. STRETCH SCENARIO - HELP
NEEDED') is retired - Help needed is now a column of the base-plan table. This
script deletes that slide from Standard_ERM_Deck.pptx.

Safe to re-run: slides are located by their {{TABLE:...}} tokens; when no
05_STRETCH token is found the template is already up to date.

(For templates from before the cNOS-outlook section change - with
{{TABLE:04_SELLOUT}} / {{TABLE:03_STRETCH}} - restore
Standard_ERM_Deck_original.pptx and run prepare_template.py instead.)

Run:  python update_template.py
"""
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


def delete_slide(prs, index):
    sldIdLst = prs.slides._sldIdLst
    sldId = list(sldIdLst)[index]
    prs.part.drop_rel(sldId.rId)
    sldIdLst.remove(sldId)


def main():
    prs = Presentation(str(TEMPLATE))

    i_stretch = find_token_slide(prs, "05_STRETCH")
    if i_stretch is None:
        print("Template already has no 05_STRETCH slide - nothing to do.")
        return 0
    delete_slide(prs, i_stretch)
    print(f"removed stretch slide (was slide {i_stretch + 1})")

    prs.save(str(TEMPLATE))
    print(f"template saved: {TEMPLATE} ({len(prs.slides)} slides)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
