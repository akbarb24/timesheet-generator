import copy
from datetime import date, timedelta
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from .model import DayEntry
from .period import format_date_cell, format_header

NA_LABEL = "N/A"


def _set_paragraph_text_el(p_el, text: str) -> None:
    runs = p_el.findall(qn("w:r"))
    if not runs:
        return
    first = runs[0]
    for r in runs[1:]:
        p_el.remove(r)
    rpr = first.find(qn("w:rPr"))
    for child in list(first):
        if child is not rpr:
            first.remove(child)
    t_el = OxmlElement("w:t")
    t_el.set(qn("xml:space"), "preserve")
    t_el.text = text
    first.append(t_el)


def _set_cell_lines(tc, lines: list[str]) -> None:
    paras = tc.findall(qn("w:p"))
    if not paras:
        return
    proto = copy.deepcopy(paras[0])
    for p in paras:
        tc.remove(p)
    if not lines:
        lines = [""]
    for line in lines:
        new_p = copy.deepcopy(proto)
        _set_paragraph_text_el(new_p, line)
        tc.append(new_p)


def _set_paragraph_text(paragraph: Paragraph, text: str) -> None:
    _set_paragraph_text_el(paragraph._p, text)


def _cell_shd_fill(tc):
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        return None
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        return None
    return shd.get(qn("w:fill"))


def _format_hours(hours) -> str:
    if isinstance(hours, float) and hours.is_integer():
        hours = int(hours)
    return str(hours)


def _find_person_block_headings(doc) -> list[int]:
    """Indices (in doc.element.body children) of paragraphs that head a person's
    Date/Task/Effort table, identified by content signature (not hardcoded names)."""
    children = list(doc.element.body)
    headings = []
    for i, el in enumerate(children):
        if el.tag.split("}")[-1] != "p":
            continue
        text = Paragraph(el, doc).text.strip()
        if not text:
            continue
        if i + 1 >= len(children) or children[i + 1].tag.split("}")[-1] != "tbl":
            continue
        tbl_el = children[i + 1]
        first_row = tbl_el.find(qn("w:tr"))
        if first_row is None:
            continue
        first_tc = first_row.find(qn("w:tc"))
        if first_tc is None:
            continue
        header_text = "".join(t.text or "" for t in first_tc.iter(qn("w:t"))).strip()
        if header_text.lower() == "date":
            headings.append(i)
    return headings


def _fill_header_table(doc, start: date, end: date, people: list[str]) -> None:
    table = doc.tables[0]
    for row in table.rows:
        label = row.cells[0].text.strip().lower()
        if label == "period:":
            _set_cell_lines(row.cells[1]._tc, [format_header(start, end)])
        elif label == "team member:":
            _set_cell_lines(row.cells[1]._tc, people)


def _row_tcs(tr):
    return tr.findall(qn("w:tc"))


def _find_row_prototypes(table_el):
    rows = table_el.findall(qn("w:tr"))
    normal_proto = na_proto = total_proto = None
    for r in rows[1:]:
        tcs = _row_tcs(r)
        if len(tcs) == 2:
            if total_proto is None:
                total_proto = copy.deepcopy(r)
            continue
        date_fill = _cell_shd_fill(tcs[0])
        task_fill = _cell_shd_fill(tcs[1])
        if date_fill is None and task_fill is None and normal_proto is None:
            normal_proto = copy.deepcopy(r)
        elif date_fill is None and task_fill is not None and na_proto is None:
            na_proto = copy.deepcopy(r)
        if normal_proto is not None and na_proto is not None and total_proto is not None:
            break
    if normal_proto is None or na_proto is None or total_proto is None:
        raise ValueError("Could not locate normal/N-A/TOTAL row prototypes in template table")
    return normal_proto, na_proto, total_proto


def _build_data_row(proto_tr, date_text: str, task_lines: list[str], hours_text: str):
    tr = copy.deepcopy(proto_tr)
    tcs = _row_tcs(tr)
    _set_cell_lines(tcs[0], [date_text])
    _set_cell_lines(tcs[1], task_lines)
    _set_cell_lines(tcs[2], [hours_text])
    return tr


def _build_total_row(proto_tr, hours_text: str):
    tr = copy.deepcopy(proto_tr)
    tcs = _row_tcs(tr)
    _set_cell_lines(tcs[-1], [hours_text])
    return tr


def _fill_person_table(table_el, start: date, end: date, days: dict[date, DayEntry]) -> tuple[float, int, int]:
    normal_proto, na_proto, total_proto = _find_row_prototypes(table_el)
    rows = table_el.findall(qn("w:tr"))
    for r in rows[1:]:
        table_el.remove(r)

    total_hours: float = 0
    workdays = 0
    na_days = 0
    d = start
    while d <= end:
        entry = days.get(d)
        if entry is not None:
            tr = _build_data_row(normal_proto, format_date_cell(d), entry.tasks, _format_hours(entry.hours))
            total_hours += entry.hours
            workdays += 1
        else:
            tr = _build_data_row(na_proto, format_date_cell(d), [NA_LABEL], "0")
            na_days += 1
        table_el.append(tr)
        d += timedelta(days=1)

    table_el.append(_build_total_row(total_proto, _format_hours(total_hours)))
    return total_hours, workdays, na_days


def _clear_approved_by(doc) -> None:
    for table in doc.tables:
        texts = [c.text.strip().lower() for row in table.rows for c in row.cells]
        if not any("approved by" in t for t in texts):
            continue
        for row in table.rows:
            for cell in row.cells:
                if "approved by" in cell.text.strip().lower():
                    continue
                _set_cell_lines(cell._tc, [""])
        break


def render_timesheet(
    template_path: Path,
    out_path: Path,
    start: date,
    end: date,
    people: list[str],
    data: dict[str, dict[date, DayEntry]],
) -> dict[str, tuple[float, int, int]]:
    """Render the monthly timesheet .docx from the template. Returns
    {person_name: (total_hours, workdays, na_days)}."""
    doc = Document(str(template_path))
    body = doc.element.body

    _fill_header_table(doc, start, end, people)

    heading_indices = _find_person_block_headings(doc)
    if not heading_indices:
        raise ValueError("Could not locate any person block (Date/Task/Effort table) in template")

    children = list(body)
    first_idx = heading_indices[0]
    heading_proto = copy.deepcopy(children[first_idx])
    table_proto = copy.deepcopy(children[first_idx + 1])
    gap_proto = None
    if first_idx + 2 < len(children):
        candidate = children[first_idx + 2]
        if candidate.tag.split("}")[-1] == "p" and Paragraph(candidate, doc).text.strip() == "":
            gap_proto = copy.deepcopy(candidate)

    # Remove every person block after the first (by content signature, not a hardcoded count).
    for idx in heading_indices[1:]:
        h_el = children[idx]
        t_el = children[idx + 1]
        body.remove(h_el)
        body.remove(t_el)
        if idx + 2 < len(children):
            gap_el = children[idx + 2]
            if gap_el.tag.split("}")[-1] == "p" and Paragraph(gap_el, doc).text.strip() == "":
                body.remove(gap_el)

    # Re-fetch the (now sole) prototype block's live elements.
    children = list(body)
    heading_indices = _find_person_block_headings(doc)
    first_idx = heading_indices[0]
    first_heading_el = children[first_idx]
    first_table_el = children[first_idx + 1]
    anchor = children[first_idx + 2] if first_idx + 2 < len(children) else first_table_el

    person_blocks = [(first_heading_el, first_table_el)]
    for _ in people[1:]:
        new_heading = copy.deepcopy(heading_proto)
        new_table = copy.deepcopy(table_proto)
        anchor.addnext(new_heading)
        new_heading.addnext(new_table)
        anchor = new_table
        if gap_proto is not None:
            new_gap = copy.deepcopy(gap_proto)
            new_table.addnext(new_gap)
            anchor = new_gap
        person_blocks.append((new_heading, new_table))

    summary: dict[str, tuple[float, int, int]] = {}
    for name, (heading_el, table_el) in zip(people, person_blocks):
        _set_paragraph_text_el(heading_el, name)
        days = data.get(name, {})
        summary[name] = _fill_person_table(table_el, start, end, days)

    _clear_approved_by(doc)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return summary
