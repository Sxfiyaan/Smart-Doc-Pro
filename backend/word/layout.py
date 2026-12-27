"""Word section properties, explicit page blocks and running-content fields."""
from docx.enum.section import WD_ORIENT, WD_SECTION_START, WD_HEADER_FOOTER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.section import Section

from backend.tools.word_tools import _paragraph

SECTION_STARTS = {
    "next_page": WD_SECTION_START.NEW_PAGE,
    "continuous": WD_SECTION_START.CONTINUOUS,
    "odd_page": WD_SECTION_START.ODD_PAGE,
    "even_page": WD_SECTION_START.EVEN_PAGE,
}


def refresh_fields(doc):
    settings = doc.settings.element
    node = settings.find(qn("w:updateFields"))
    if node is None:
        node = OxmlElement("w:updateFields")
        settings.insert_element_before(node, "w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat",
                                       "w:docVars", "w:rsids", "m:mathPr", "w:themeFontLang", "w:clrSchemeMapping")
    node.set(qn("w:val"), "true")


def checked(items, index, label):
    if index is None or not 0 <= index < len(items):
        article = "an" if label.startswith("explicit") else "a"
        raise ValueError(f"Choose {article} {label} index from 0 to {len(items)-1}")
    return items[index]


def groups(doc):
    result, blocks = [], []
    for node in doc.element.body:
        if node.tag == qn("w:sectPr"):
            result.append((blocks, node))
            break
        blocks.append(node)
        boundary = node.xpath("./w:pPr/w:sectPr") if node.tag == qn("w:p") else []
        if boundary:
            result.append((blocks, boundary[0]))
            blocks = []
    return result


def text_of(blocks):
    return ["".join(node.itertext(qn("w:t"))) for node in blocks]


VARIANTS = {"default": WD_HEADER_FOOTER.PRIMARY, "first": WD_HEADER_FOOTER.FIRST_PAGE,
            "even": WD_HEADER_FOOTER.EVEN_PAGE}


def references(props):
    return {(node.tag, node.get(qn("w:type"))): node.get(qn("r:id"))
            for node in props if node.tag in (qn("w:headerReference"), qn("w:footerReference"))}


def bind(doc, props, key, rid):
    tag, variant = key
    is_header = tag == qn("w:headerReference")
    if rid is None:
        _, rid = doc.part.add_header_part() if is_header else doc.part.add_footer_part()
    add = props.add_headerReference if is_header else props.add_footerReference
    add(VARIANTS[variant], rid)


def running_content(doc, spec):
    sections = doc.sections
    section = checked(sections, spec.section, "section")
    key = (qn("w:" + spec.part + "Reference"), spec.variant)
    effective = None
    for previous in list(sections)[:spec.section+1]:
        effective = references(previous._sectPr).get(key, effective)
    if spec.section+1 < len(sections):
        following = sections[spec.section+1]._sectPr
        if key not in references(following):
            bind(doc, following, key, effective)
    old_text = "" if effective is None else "\n".join(doc.part.related_parts[effective].element.xpath(".//w:t/text() | .//w:fldSimple/@w:instr"))
    changes = [[f"Effective {spec.part}", old_text, spec.text + " ".join(spec.fields)]]
    props = section._sectPr
    for ref in list(props):
        if (ref.tag, ref.get(qn("w:type"))) == key:
            props.remove(ref)
    # A fresh part isolates this section even when a later section shares its old relationship.
    bind(doc, props, key, None)
    prefix = {"default": "", "first": "first_page_", "even": "even_page_"}[spec.variant]
    container = getattr(section, prefix + spec.part)
    if spec.action == "remove" and (spec.text or spec.fields):
        raise ValueError("Omit text and fields when removing running content")
    if spec.action == "set" and not (spec.text or spec.fields):
        raise ValueError("Supply text or fields for the running content")
    if spec.action == "set":
        if spec.variant == "first":
            if not section.different_first_page_header_footer:
                changes.append(["First-page headers and footers for this section", "Disabled", "Enabled"])
            section.different_first_page_header_footer = True
        if spec.variant == "even":
            if not doc.settings.odd_and_even_pages_header_footer:
                changes.append(["Document-wide odd/even headers and footers", "Disabled", "Enabled"])
            doc.settings.odd_and_even_pages_header_footer = True
        paragraph = container.paragraphs[0]
        if spec.text:
            paragraph.add_run(spec.text)
        for instruction in spec.fields:
            field = OxmlElement("w:fldSimple")
            field.set(qn("w:instr"), instruction)
            field.set(qn("w:dirty"), "true")
            paragraph._p.append(field)
        if spec.fields:
            refresh_fields(doc)
    # Drop only an unreferenced former definition, after preserving inherited links.
    if effective and effective not in doc.element.xpath(".//@r:id"):
        doc.part.drop_rel(effective)
    return {"section": spec.section, "variant": spec.variant, "text": spec.text, "fields": spec.fields, "changes": changes,
            "note": "Word refreshes fields on open and may request approval." if spec.fields else ""}


def pages(doc):
    body = doc.element.body
    result = [[]]
    for node in body:
        if node.tag == qn("w:sectPr"):
            continue
        if node.xpath(".//w:br[@w:type='page']"):
            raise ValueError("Page blocks require paragraph page-break-before boundaries; inline breaks need Word")
        if node.tag == qn("w:p") and node.xpath("./w:pPr/w:pageBreakBefore[not(@w:val='0' or @w:val='false' or @w:val='off')]") and result[-1]:
            result.append([])
        result[-1].append(node)
    return result


def keep_anchors_together(doc, nodes):
    # A range marker can enclose multiple body blocks.
    for start, end in (("bookmarkStart", "bookmarkEnd"), ("commentRangeStart", "commentRangeEnd")):
        pairs = []
        for tag in (start, end):
            pairs.append({i for node in nodes for i in node.xpath(f".//w:{tag}/@w:id")})
        if pairs[0] != pairs[1]:
            raise ValueError("Selection crosses a bookmark or comment boundary; adjust the selection")


def structure(doc, spec):
    parts = groups(doc)
    body = doc.element.body
    changes = []
    if spec.action == "inspect":
        return {"sections": [{"index": i, "blocks": len(blocks), "excerpt": text_of(blocks[:1])}
                             for i, (blocks, _) in enumerate(parts)],
                "pagination": "Only explicit page-break-before blocks can be addressed. Word calculates physical pages."}
    if spec.action == "jump":
        if (spec.page is None) == (spec.section is None):
            raise ValueError("Choose either a section or an explicit page")
        if spec.page is not None:
            blocks = checked(pages(doc), spec.page, "explicit page")
        else:
            blocks, _ = checked(parts, spec.section, "section")
        return {"section": spec.section, "explicit_page": spec.page, "excerpt": text_of(blocks[:3])}
    if spec.action == "page_break":
        if spec.paragraph is None:
            doc.add_paragraph().paragraph_format.page_break_before = True
        else:
            _paragraph(doc, spec.paragraph).paragraph_format.page_break_before = True
    elif spec.action in ("move_page", "delete_page"):
        if len(parts) != 1:
            raise ValueError("Move or delete page blocks within a single-section document")
        blocks = pages(doc)
        page = checked(blocks, spec.page, "explicit page")
        if len(blocks) < 2:
            raise ValueError("No explicit page boundary; Word determines physical pagination")
        if any(group and group[0].tag != qn("w:p") for group in blocks):
            raise ValueError("Moving page boundaries requires a leading paragraph")
        keep_anchors_together(doc, page)
        if spec.action == "move_page":
            checked(blocks, spec.destination, "destination page")
        blocks.pop(spec.page)
        if spec.action == "move_page":
            blocks.insert(spec.destination, page)
        else:
            changes.append([f"Removed explicit page {spec.page+1}", "\n".join(text_of(page)), ""])
            for node in page:
                body.remove(node)
        for i, group in enumerate(blocks):
            group[0].get_or_add_pPr().get_or_add_pageBreakBefore().val = bool(i)
            for node in group:
                body.sectPr.addprevious(node)
    elif spec.action == "append_section":
        doc.add_section(SECTION_STARTS[spec.break_type])
    elif spec.action == "section_break":
        p = _paragraph(doc, spec.paragraph)
        if p._p.xpath("./w:pPr/w:sectPr"):
            raise ValueError("This paragraph already ends a section")
        props = next(props for blocks, props in parts if p._p in blocks)
        p._p.get_or_add_pPr().append(props.clone())
        Section(props, doc.part).start_type = SECTION_STARTS[spec.break_type]
    elif spec.action == "layout":
        section = checked(doc.sections, spec.section, "section")
        if spec.orientation is None and spec.columns is None:
            raise ValueError("Supply orientation or columns")
        if spec.orientation:
            orientation = WD_ORIENT[spec.orientation.upper()]
            if section.orientation != orientation:
                section.page_height, section.page_width = section.page_width, section.page_height
                section.orientation = orientation
        if spec.columns:
            props = section._sectPr
            cols = props.find(qn("w:cols"))
            if cols is None:
                cols = OxmlElement("w:cols")
                props.insert_element_before(cols, "w:formProt", "w:vAlign", "w:titlePg", "w:docGrid")
            for col in list(cols):
                cols.remove(col)
            cols.set(qn("w:equalWidth"), "1")
            cols.set(qn("w:num"), str(spec.columns))
    else:
        blocks, props = checked(parts, spec.section, "section")
        if len(parts) == 1:
            raise ValueError("Keep at least one section")
        if spec.action == "remove_break" and spec.section == len(parts)-1:
            raise ValueError("The last section has no following section break")
        effective, previous = {}, {}
        for _, pr in parts:
            previous = {**previous, **references(pr)}
            effective[pr] = previous
        if spec.action != "remove_break":
            keep_anchors_together(doc, blocks)
        for _, pr in parts:
            pr.getparent().remove(pr)
        parts.pop(spec.section)
        if spec.action == "move_section":
            if spec.destination is None or not 0 <= spec.destination <= len(parts):
                raise ValueError(f"Choose a destination section index from 0 to {len(parts)}")
            parts.insert(spec.destination, (blocks, props))
        elif spec.action == "remove_break":
            following, next_props = parts[spec.section]
            parts[spec.section] = (blocks + following, next_props)
        else:
            changes.append([f"Removed section {spec.section+1}", "\n".join(text_of(blocks)), ""])
            for node in blocks:
                body.remove(node)
        previous = {}
        for i, (blocks, pr) in enumerate(parts):
            target = effective[pr]
            for key in previous.keys() | target.keys():
                if key not in references(pr) and previous.get(key) != target.get(key):
                    bind(doc, pr, key, target.get(key))
            previous = {**previous, **references(pr)}
            for node in blocks:
                body.append(node)
            if i == len(parts)-1:
                body.append(pr)
            else:
                last = blocks[-1] if blocks and blocks[-1].tag == qn("w:p") else body.add_p()
                last.get_or_add_pPr().append(pr)
    return {"action": spec.action, "section": spec.section, "page": spec.page, "changes": changes}
