# Authoring and delivery

Use Python 3.10+ and python-pptx 1.0.x for editing. The inspection script uses the standard library. PDF sources benefit from Poppler or pypdf. Install LibreOffice, Poppler and the template fonts for export. Work in /app/work. Keep the input untouched. Confirm which template, source deck and paper apply before editing.

## Native authoring

```python
from pptx import Presentation
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn
from PIL import Image

def start(template, layout):
    prs = Presentation(template)
    ids = prs.slides._sldIdLst  # python-pptx 1.0.x private API
    for node in list(ids):
        prs.part.drop_rel(node.rId)
        ids.remove(node)
    master = prs.slide_masters[layout["master_index"]]
    return prs, prs.slides.add_slide(master.slide_layouts[layout["layout_index"]])

def move(ph, dx, dy):
    x, y, w, h = ph.left, ph.top, ph.width, ph.height
    if None in (x, y, w, h):
        raise ValueError("Use a measured fallback box")
    ph.left, ph.top, ph.width, ph.height = x+dx, y+dy, w, h

def fit(slide, path, box):
    x, y, w, h = box  # EMU, 12700 per pt
    with Image.open(path) as im:
        scale = min(w/im.width, h/im.height)
        a, b = round(im.width*scale), round(im.height*scale)
    return slide.shapes.add_picture(str(path), x+(w-a)//2, y+(h-b)//2, a, b)

def bind(run, latin, east_asian):
    run.font.name = latin
    props = run._r.get_or_add_rPr()
    ea = props.find(qn("a:ea"))
    if ea is None:
        ea = OxmlElement("a:ea")
        props.insert(props.index(props.find(qn("a:latin")))+1, ea)
    ea.set("typeface", east_asian)
```

Start with author.json for file roles, source references, layout choices, old text, notes, table cells and extracted image paths. Always read the actual paper. For exact geometry and theme data, read inspect_report.json at template_info.layouts. Use the two local indices, not a filename suffix. Geometry is in points. A null dimension needs inspection. theme_fonts lists major/minor theme choices, not a guarantee of installed or rendered fonts. Retain theme defaults where possible. Bind fonts only when necessary and record substitutions. Inspect the footer in previews. Preserve template graphics. Avoid manual bullet characters in bulleted placeholders. Use add_table for source cells and keep units in headers. Preserve meaningful merged headers, highlight comparisons and move detailed caveats into notes.

starting_deck_baseline.slides supplies source index, text, notes, tables and images with original part, digest and local path. Link each result page to exact source pages or figures, including merged pages. Check hidden slides separately. Preserve axes when fitting cropped images. Group transforms, chart data and vector objects may need manual inspection.

## Contract

Read case.json directly. Default slides.pptx and result.json are relative to /app/output. Inspect output_paths for explicit names. Keep every requested field. Lists, fields and flat examples enumerate keys. For JSON Schema use required and unconditional allOf requirements, then satisfy the applicable branch manually. Respect closed schemas and do not invent optional data. This is a top-level check only.

Default fields are case_id, status, deck, template, evidence_map, rendering, change_records, sources, uncertainty and limits. Record the actual template, master/layout choices, substitutions and page counts. A page record can look like this fictitious example:

```json
{"slide":3,"claim":"A reached 42% versus B at 37% at 298 K","source_loc":"paper.pdf p.4 Fig.2","verbatim_anchor":"A 42%, B 37% at 298 K","old_slide":5}
```

Audit exports preview/preview.pdf and preview/slide-01.png onwards at 150 dpi. Copy actual output-relative paths into rendering.pdf_path and ordered rendering.png_paths. Use rendering.page_counts with pptx, pdf and png counts for visible pages. The work report lists filenames relative to preview. Report missing previews explicitly. A successful technical check does not establish scientific correctness or visual quality. Inspect warnings for re-encoded images, renamed titles and missing notes. Rebuild from the original template when master, layout or theme content changed unexpectedly.

## Office round trips

For simple placeholder-only layouts, an XML rewrite with matching master and layout names, placeholder geometry, group transforms, theme font choices, palette and background settings produces a review warning. Compare the rendered fonts, spacing and styles. Matching these properties does not prove complete visual equivalence. Custom shapes and decorated masters retain strict comparison. The audit never rewrites result.json.
