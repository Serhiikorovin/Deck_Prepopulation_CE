# -*- coding: utf-8 -*-
"""QBR Deck Factory - inject deckbuilder placeholders into the standard ERM template.

The user-provided Standard_ERM_Deck.pptx arrived without the {{...}} placeholder
contract (templates\\placeholder_map.md), so deck builds produced slides with no
tables. This script adds them - zero code changes needed in deckbuilder.py:

  slide 1 (Title)             subtitle '<CUSTOMER NAME>' -> {{CUSTOMER}}
                              + second line '{{QUARTER_LABEL}} | {{FY}} | {{RUN_DATE}}'
  slide 2 (EXEC SUMMARY)      + small {{SNAPSHOT_NOTE}} box at the bottom
  slide 5 (1. ACTUALS)        retitled '2. FY / SEMESTER OUTLOOK'
                              + {{TABLE:03_OUTLOOK_HISTORY}} box (sell-out retired)
  + clone after it            '2b. BASE PLAN (P6M RUN-RATE)' + {{TABLE:04_BASE_PLAN}}
  + clone after it            '2c. STRETCH SCENARIO - HELP NEEDED' + {{TABLE:05_STRETCH}}
  slide 6 (2. OUTLOOK)        -> '3. SUFFICIENCY & KEY DRIVERS' slot keeps
                              {{TABLE:01_SUFFICIENCY_OUTLOOK}} box
  + clone after it            '3b. SUFFICIENCY BALANCE' + {{TABLE:02_BALANCE}} box
  + clone after it            '3b DETAIL - BALANCE BY QUARTER' + {{TABLE:02_BALANCE_BY_QUARTER}}
                              box, slide hidden (show='0')
  slides 3 (Agenda), 4 (Objectives) and the last one (Hot topics) stay untouched
  for the KAM.

(On templates prepared before the section change - with {{TABLE:04_SELLOUT}} and
{{TABLE:03_STRETCH}} - run update_template.py instead.)

Usage:
    python prepare_template.py                 # Standard_ERM_Deck.pptx in place
                                               # (original backed up once to
                                               #  Standard_ERM_Deck_original.pptx)
    python prepare_template.py in.pptx out.pptx
"""
import copy
import shutil
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt

FACTORY_DIR = Path(__file__).resolve().parent
DEFAULT = FACTORY_DIR / "templates" / "Standard_ERM_Deck.pptx"

# content area used by the template's body placeholders (measured from the file)
CONTENT_LEFT, CONTENT_TOP, CONTENT_WIDTH = Inches(0.28), Inches(1.37), Inches(12.80)
BOX_HEIGHT = Inches(1.0)   # box height is irrelevant - builder fits to slide bottom


def add_table_box(slide, token):
    box = slide.shapes.add_textbox(CONTENT_LEFT, CONTENT_TOP, CONTENT_WIDTH, BOX_HEIGHT)
    box.text_frame.text = token
    return box


def add_note_box(slide, token, top=Inches(6.9), left=Inches(0.28), width=Inches(12.8)):
    box = slide.shapes.add_textbox(left, top, width, Inches(0.35))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = token
    run.font.size = Pt(9)
    run.font.italic = True
    return box


def duplicate_slide_after(prs, index):
    """Add a new slide with the same layout as slides[index], positioned right
    after it. Layout placeholders come in empty; the title is set by the caller."""
    src = prs.slides[index]
    new = prs.slides.add_slide(src.slide_layout)
    # move the appended slide to index+1
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    sldIdLst.remove(ids[-1])
    sldIdLst.insert(index + 1, ids[-1])
    return new


def set_title(slide, text):
    if slide.shapes.title is not None:
        slide.shapes.title.text_frame.text = text


def prepare(src_path, dst_path):
    prs = Presentation(str(src_path))
    slides = list(prs.slides)
    if len(slides) < 8:
        raise ValueError(f"expected the 8-slide standard ERM deck, got {len(slides)} slides")

    # slide 1: title slide - customer + quarter line in the subtitle
    sub = next(s for s in slides[0].shapes if s.name.startswith("Subtitle"))
    tf = sub.text_frame
    for para in tf.paragraphs:
        for run in para.runs:
            run.text = run.text.replace("<CUSTOMER NAME>", "{{CUSTOMER}}")
    p2 = tf.add_paragraph()
    p2.text = "{{QUARTER_LABEL}}  |  {{FY}}  |  data pack run {{RUN_DATE}}"

    # slide 2: executive summary - snapshot note at the bottom
    add_note_box(slides[1], "{{SNAPSHOT_NOTE}}")

    # data slides:
    # slide 5 (old 1. ACTUALS / sell-out) -> 2. FY / SEMESTER OUTLOOK (history)
    set_title(slides[4], "2. FY / SEMESTER OUTLOOK")
    add_table_box(slides[4], "{{TABLE:03_OUTLOOK_HISTORY}}")

    # base plan + stretch slides cloned from the outlook slide
    bp = duplicate_slide_after(prs, 4)
    set_title(bp, "2b. BASE PLAN (P6M RUN-RATE)")
    add_table_box(bp, "{{TABLE:04_BASE_PLAN}}")
    st = duplicate_slide_after(prs, 5)
    set_title(st, "2c. STRETCH SCENARIO - HELP NEEDED")
    add_table_box(st, "{{TABLE:05_STRETCH}}")

    # original 3. SUFFICIENCY slide (old index 6, shifted to 8 by the clones)
    add_table_box(prs.slides[8], "{{TABLE:01_SUFFICIENCY_OUTLOOK}}")

    # 3b balance slide + hidden by-quarter detail right after it
    bal = duplicate_slide_after(prs, 8)
    set_title(bal, "3b. SUFFICIENCY BALANCE")
    add_table_box(bal, "{{TABLE:02_BALANCE}}")
    bq = duplicate_slide_after(prs, 9)
    set_title(bq, "3b DETAIL - BALANCE BY QUARTER (hidden slide)")
    add_table_box(bq, "{{TABLE:02_BALANCE_BY_QUARTER}}")
    bq._element.set("show", "0")           # hidden slide

    # old 2. OUTLOOK slide (superseded by history/base/stretch) - deleted LAST:
    # python-pptx names new slide parts by slide count, so deleting before the
    # add_slide calls above would collide partnames and corrupt the package.
    sldIdLst = prs.slides._sldIdLst
    sldId = list(sldIdLst)[7]
    prs.part.drop_rel(sldId.rId)
    sldIdLst.remove(sldId)

    prs.save(str(dst_path))
    print(f"template written: {dst_path}")


def main():
    args = sys.argv[1:]
    if args:
        src, dst = Path(args[0]), Path(args[1] if len(args) > 1 else args[0])
    else:
        src = dst = DEFAULT
    if src == dst:
        backup = src.with_name(src.stem + "_original.pptx")
        if not backup.exists():
            shutil.copy2(src, backup)
            print(f"original backed up: {backup}")
    prepare(src, dst)
    return 0


if __name__ == "__main__":
    sys.exit(main())
