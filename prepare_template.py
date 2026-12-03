# -*- coding: utf-8 -*-
"""QBR Deck Factory - inject deckbuilder placeholders into the standard ERM template.

The user-provided Standard_ERM_Deck.pptx arrived without the {{...}} placeholder
contract (templates\\placeholder_map.md), so deck builds produced slides with no
tables. This script adds them - zero code changes needed in deckbuilder.py:

  slide 1 (Title)             subtitle '<CUSTOMER NAME>' -> {{CUSTOMER}}
                              + second line '{{QUARTER_LABEL}} | {{FY}} | {{RUN_DATE}}'
  slide 2 (EXEC SUMMARY)      untouched (no snapshot note)
    + clone before slide 5      '1. ACTUAL PERFORMANCE ANALYSIS' (blank)
    slide 5 (1. ACTUALS)        retitled '2. FY / SEMESTER OUTLOOK'
                                                            + {{TABLE:03_OUTLOOK_HISTORY}} box (sell-out retired)
    + clone before sufficiency '3. KEY GROWTH DRIVERS OVERVIEW' (blank)
    slide 6 (2. OUTLOOK)        -> '4. SUFFICIENCY & KEY DRIVERS' slot keeps
                                                            {{TABLE:01_SUFFICIENCY_OUTLOOK}} box
    + clone after it            '4b. SUFFICIENCY BALANCE' + {{TABLE:02_BALANCE}} box
    slides 3 (Agenda) and 4 (Objectives) stay untouched for the KAM; Hot Topics
    is renumbered to section 5.

(On templates prepared before the section change - with {{TABLE:04_SELLOUT}} and
{{TABLE:03_STRETCH}} - run update_template.py instead.)

The script also unifies all fonts (theme + runs) to Trebuchet MS, matching
deckbuilder.py. It refuses to run on a template that already contains {{...}}
placeholders, so boxes/slides can never be duplicated by a re-run.

Usage:
    python prepare_template.py                 # Standard_ERM_Deck.pptx in place
                                               # (original backed up once to
                                               #  Standard_ERM_Deck_original.pptx)
    python prepare_template.py in.pptx out.pptx
"""
import copy
import re
import shutil
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches

FACTORY_DIR = Path(__file__).resolve().parent
DEFAULT = FACTORY_DIR / "templates" / "Standard_ERM_Deck.pptx"

# content area used by the template's body placeholders (measured from the file)
CONTENT_LEFT, CONTENT_TOP, CONTENT_WIDTH = Inches(0.28), Inches(1.37), Inches(12.80)
BOX_HEIGHT = Inches(1.0)   # box height is irrelevant - builder fits to slide bottom

FONT_NAME = "Trebuchet MS"   # unified font for the whole deck (matches deckbuilder)
TOKEN_RE = re.compile(r"\{\{[^{}]+\}\}")


def iter_all_shapes(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_all_shapes(sh.shapes)
        else:
            yield sh


def already_prepared(prs):
    """True if any slide already carries {{...}} placeholders - re-running the
    prep would duplicate boxes and clone slides again (that polluted the
    template once: 18 slides, tokens x5)."""
    for slide in prs.slides:
        for sh in iter_all_shapes(slide.shapes):
            if sh.has_text_frame and TOKEN_RE.search(sh.text_frame.text):
                return True
    return False


def unify_fonts(prs):
    """Force Trebuchet MS everywhere: theme major/minor latin fonts (covers
    placeholder-inherited text) + explicit run fonts on slides/layouts/masters."""
    for part in prs.part.package.iter_parts():
        if "/theme/" in str(part.partname):
            root = etree.fromstring(part.blob)
            for latin in root.iter(qn("a:latin")):
                latin.set("typeface", FONT_NAME)
            part._blob = etree.tostring(root, xml_declaration=True,
                                        encoding="UTF-8", standalone=True)

    def set_run_fonts(shapes):
        for sh in iter_all_shapes(shapes):
            if not sh.has_text_frame:
                continue
            for para in sh.text_frame.paragraphs:
                for run in para.runs:
                    run.font.name = FONT_NAME

    for master in prs.slide_masters:
        set_run_fonts(master.shapes)
        for layout in master.slide_layouts:
            set_run_fonts(layout.shapes)
    for slide in prs.slides:
        set_run_fonts(slide.shapes)


def add_table_box(slide, token):
    box = slide.shapes.add_textbox(CONTENT_LEFT, CONTENT_TOP, CONTENT_WIDTH, BOX_HEIGHT)
    box.text_frame.text = token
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


def duplicate_slide_before(prs, index):
    """Add an empty slide using the target slide's layout, immediately before it."""
    target = prs.slides[index]
    new = prs.slides.add_slide(target.slide_layout)
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    sldIdLst.remove(ids[-1])
    sldIdLst.insert(index, ids[-1])
    return new


def set_title(slide, text):
    if slide.shapes.title is not None:
        slide.shapes.title.text_frame.text = text


def prepare(src_path, dst_path):
    prs = Presentation(str(src_path))
    if already_prepared(prs):
        raise ValueError(
            f"{src_path} already contains {{{{...}}}} placeholders - aborting to "
            "avoid duplicating slides/boxes. Start from the clean backup instead: "
            "python prepare_template.py templates\\Standard_ERM_Deck_original.pptx "
            "templates\\Standard_ERM_Deck.pptx")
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

    # data slides:
    history_slide, retired_outlook, sufficiency_slide = slides[4], slides[5], slides[6]

    # Blank section divider before the history slide; keep history as section 2.
    actuals = duplicate_slide_before(prs, 4)
    set_title(actuals, "1. ACTUAL PERFORMANCE ANALYSIS")
    set_title(history_slide, "2. FY / SEMESTER OUTLOOK")
    add_table_box(history_slide, "{{TABLE:03_OUTLOOK_HISTORY}}")

    # Blank section divider before the existing sufficiency section (renumbered 4).
    sufficiency_index = next(i for i, slide in enumerate(prs.slides)
                             if slide is sufficiency_slide)
    updated_outlook = duplicate_slide_before(prs, sufficiency_index)
    set_title(updated_outlook, "3. KEY GROWTH DRIVERS OVERVIEW")
    set_title(sufficiency_slide, "4. Topline Outlook - H1 / H2 / FY")
    sufficiency_slide._element.set("show", "0")
    add_table_box(sufficiency_slide, "{{TABLE:01_SUFFICIENCY_OUTLOOK}}")

    # 3b balance slide follows the hidden Topline Outlook slide.
    sufficiency_index = next(i for i, slide in enumerate(prs.slides)
                             if slide is sufficiency_slide)
    bal = duplicate_slide_after(prs, sufficiency_index)
    set_title(bal, "4b. SUFFICIENCY BALANCE")
    add_table_box(bal, "{{TABLE:02_BALANCE}}")
    # old 2. OUTLOOK slide (superseded by history) - deleted LAST:
    # python-pptx names new slide parts by slide count, so deleting before the
    # add_slide calls above would collide partnames and corrupt the package.
    sldIdLst = prs.slides._sldIdLst
    retired_index = next(i for i, slide in enumerate(prs.slides)
                         if slide is retired_outlook)
    sldId = list(sldIdLst)[retired_index]
    prs.part.drop_rel(sldId.rId)
    sldIdLst.remove(sldId)

    set_title(slides[-1], "5. HOT TOPICS / OTHER")

    unify_fonts(prs)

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
