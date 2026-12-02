from pathlib import Path
import json, shutil
from pptx import Presentation

ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "style2.pptx"
LOGO = ROOT / "logo.png"

def inspect_source():
    if not SOURCE.exists() or not LOGO.exists():
        raise FileNotFoundError("Expected style2.pptx and logo.png beside this script.")
    prs = Presentation(str(SOURCE))
    slides = []
    for i, slide in enumerate(prs.slides, 1):
        blocks = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                text = "\\n".join(p.text for p in shape.text_frame.paragraphs).strip()
                if text:
                    blocks.append({"type": "text", "text": text, "x": round(shape.left/914400,2), "y": round(shape.top/914400,2)})
            if getattr(shape, "has_table", False):
                blocks.append({"type":"table","rows":[[c.text for c in row.cells] for row in shape.table.rows]})
            if getattr(shape, "shape_type", None) == 13:
                blocks.append({"type":"picture","name":shape.name})
        slides.append({"slide":i,"shapes":len(slide.shapes),"content":blocks})
    Path("style2_inventory.json").write_text(json.dumps({"slide_count":len(slides),"width":prs.slide_width,"height":prs.slide_height,"slides":slides},ensure_ascii=False,indent=2),encoding="utf-8")
    shutil.copy2(SOURCE, "style2-source.pptx")
    shutil.copy2(LOGO, "logo-source.png")
    print("Inspected style2.pptx:", len(slides), "slides")
    return slides

if __name__ == "__main__":
    inspect_source()
