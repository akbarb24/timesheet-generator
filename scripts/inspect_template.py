"""One-off script to dump the structure of templates/timesheet_template.docx.

Run: .venv/bin/python scripts/inspect_template.py
"""
import sys
from pathlib import Path

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn

TEMPLATE = Path(__file__).resolve().parent.parent / "templates" / "timesheet_template.docx"


def shading(cell):
    tcPr = cell._tc.tcPr
    if tcPr is None:
        return None
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        return None
    return {k.split("}")[-1]: v for k, v in shd.attrib.items()}


def dump_paragraph(p: Paragraph, indent=""):
    numPr = p._p.find(qn("w:pPr") + "/" + qn("w:numPr")) if p._p.find(qn("w:pPr")) is not None else None
    style = p.style.name if p.style else None
    drawings = p._p.findall(".//" + qn("w:drawing"))
    print(f"{indent}P style={style!r} numPr={'yes' if numPr is not None else 'no'} "
          f"drawing={'yes' if drawings else 'no'} text={p.text!r}")


def dump_table(t: Table, indent=""):
    print(f"{indent}TABLE rows={len(t.rows)} cols={len(t.columns)} style={t.style.name if t.style else None}")
    tblPr = t._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW")) if tblPr is not None else None
    if tblW is not None:
        print(f"{indent}  tblW={tblW.attrib}")
    grid = t._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        widths = [gc.get(qn("w:w")) for gc in grid.findall(qn("w:gridCol"))]
        print(f"{indent}  gridCol widths={widths}")
    for ri, row in enumerate(t.rows):
        for ci, cell in enumerate(row.cells):
            shd = shading(cell)
            texts = [p.text for p in cell.paragraphs]
            print(f"{indent}  r{ri}c{ci} shd={shd} paras={texts}")


def main():
    if not TEMPLATE.exists():
        print(f"Template not found: {TEMPLATE}", file=sys.stderr)
        sys.exit(1)
    doc = Document(str(TEMPLATE))

    print("=== styles used ===")
    seen = set()
    for p in doc.paragraphs:
        if p.style and p.style.name not in seen:
            seen.add(p.style.name)
    for t in doc.tables:
        if t.style and t.style.name not in seen:
            seen.add(t.style.name)
    for s in sorted(seen):
        print(" -", s)

    print("\n=== body sequence (paragraphs & tables, in order) ===")
    table_iter = iter(doc.tables)
    body = doc.element.body
    table_idx = 0
    for child in body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            dump_paragraph(Paragraph(child, doc))
        elif tag == "tbl":
            print(f"[TABLE #{table_idx}]")
            dump_table(Table(child, doc))
            table_idx += 1
        else:
            print(f"[{tag}]")

    print("\n=== relationships (for images/signature) ===")
    for rel_id, rel in doc.part.rels.items():
        print(" ", rel_id, rel.reltype, rel.target_ref)


if __name__ == "__main__":
    main()
