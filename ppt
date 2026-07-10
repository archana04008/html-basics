from pptx import Presentation
import json

prs = Presentation("Copy-of-Root-Cause-Analysis.pptx")
slides_summary = []
for i, slide in enumerate(prs.slides, start=1):
    slide_data = {"slide": i, "title": None, "text": [], "notes": "", "images": []}
    for shape in slide.shapes:
        if hasattr(shape, "text") and shape.text.strip():
            text = shape.text.strip()
            slide_data["text"].append(text)
            # Capture first non-empty text as title if none set
            if not slide_data["title"]:
                slide_data["title"] = text
        if shape.shape_type == 13 and shape.image:  # Picture shape
            img_bytes = shape.image.blob
            slide_data["images"].append({"name": shape.name, "size": len(img_bytes)})
    # Speaker notes
    if slide.has_notes_slide:
        notes = slide.notes_slide.notes_text_frame
        if notes:
            slide_data["notes"] = "\n".join([p.text for p in notes.paragraphs if p.text])
    slides_summary.append(slide_data)

print(json.dumps(slides_summary, indent=2))
