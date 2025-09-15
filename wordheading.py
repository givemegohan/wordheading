"""
wordheading.py

Extracts heading paragraphs and their numbering from a .docx file (Word Office Open XML format).

Key Features:
- No temp files: All XML parts are extracted and parsed in memory.
- Handles both style-based and numbering-based headings.
- Reconstructs heading numbers using numbering.xml and styles.xml definitions.
- Returns a list of Heading objects (number, text, level, style).

Usage Example:
    from wordheading import extract_headings
    headings = extract_headings("sample.docx")
    for h in headings:
        print(h.number, h.text, h.level, h.style)

Design Notes & Pitfalls:
- In Word, heading numbers may be defined by paragraph styles or by explicit numbering (numPr).
- The actual numbering format (decimal, lowerLetter, roman, etc.) and pattern (e.g. "%1.", "%1.%2.") are defined in numbering.xml, not in the style name.
- Styles.xml may provide default numbering for a style, but not always; fallback logic is needed.
- Heading extraction is based on the outline level (<w:outlineLvl>) defined in styles.xml, not just style name (e.g. "Heading1").
- Only paragraph styles with an outline level are treated as headings; the heading level is taken from outlineLvl (e.g. <w:outlineLvl w:val="0"/> is level 0).
- Some headings may have no numbering at all; these are returned with number=None.
- Handling numbering resets and multi-level numbering is tricky: counters must be managed per numId and per level.
- Word's internal numbering can be customized in complex ways; this code covers the most common cases.

"""
import zipfile
from lxml import etree
import string
import io

# WordprocessingML namespace
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

class Heading:
    """
    Represents a heading paragraph in a Word document.
    number: The reconstructed heading number (e.g. '1.', 'a.', 'I.', or None)
    text: The paragraph text
    level: Heading level (0 for Heading1, 1 for Heading2, ...)
    style: The style name (e.g. 'Heading1')
    """
    def __init__(self, number, text, level, style):
        self.number = number
        self.text = text
        self.level = level
        self.style = style
    def __repr__(self):
        return f"Heading(number={self.number!r}, text={self.text!r}, level={self.level}, style={self.style!r})"

def extract_xml_from_docx(docx_path):
    """
    Extracts document.xml, styles.xml, and numbering.xml from a .docx file into memory.
    Raises KeyError if any part is missing.
    """
    with zipfile.ZipFile(docx_path, "r") as docx:
        doc_xml = docx.read("word/document.xml")
        styles_xml = docx.read("word/styles.xml")
        numbering_xml = docx.read("word/numbering.xml")
    return doc_xml, styles_xml, numbering_xml

def format_number(num, numFmt):
    """
    Converts a number to the format specified by numFmt (decimal, lowerLetter, roman, etc.).
    Handles only the most common formats; custom formats may require extension.
    """
    if numFmt == 'decimal':
        return str(num)
    elif numFmt == 'lowerLetter':
        return string.ascii_lowercase[(num-1)%26]
    elif numFmt == 'upperLetter':
        return string.ascii_uppercase[(num-1)%26]
    elif numFmt == 'lowerRoman':
        romans = ['i','ii','iii','iv','v','vi','vii','viii','ix','x']
        return romans[(num-1)%10]
    elif numFmt == 'upperRoman':
        romans = ['I','II','III','IV','V','VI','VII','VIII','IX','X']
        return romans[(num-1)%10]
    else:
        return str(num)

def get_text(p):
    """
    Extracts all text from a paragraph element.
    """
    texts = p.xpath('.//w:t', namespaces=NS)
    return ''.join([t.text for t in texts if t.text])

def extract_headings(docx_path):
    """
    Main API: Extracts heading paragraphs from a .docx file.
    Returns a list of Heading objects with numbering, text, level, and style.
    Only paragraphs whose style has an outline level (outlineLvl) defined in styles.xml are considered headings.
    The heading level is taken from outlineLvl (e.g. <w:outlineLvl w:val="0"/> is level 0).
    Numbering is reconstructed using numbering.xml and styles.xml if possible.
    If numbering info is missing, number=None is returned.
    """
    doc_xml, styles_xml, numbering_xml = extract_xml_from_docx(docx_path)
    tree = etree.parse(io.BytesIO(doc_xml))
    style_tree = etree.parse(io.BytesIO(styles_xml))
    num_tree = etree.parse(io.BytesIO(numbering_xml))

    # Parse numbering.xml: map numId -> abstractNumId, and abstractNumId/ilvl -> numFmt/lvlText
    numid_to_absnumid = {}
    for num in num_tree.xpath('//w:num', namespaces=NS):
        numId = num.get('{%s}numId' % NS['w'])
        absnum_elem = num.find('w:abstractNumId', NS)
        if numId and absnum_elem is not None:
            absnumid = absnum_elem.get('{%s}val' % NS['w'])
            numid_to_absnumid[numId] = absnumid
    absnumid_to_lvls = {}
    for absnum in num_tree.xpath('//w:abstractNum', namespaces=NS):
        absnumid = absnum.get('{%s}abstractNumId' % NS['w'])
        lvls = {}
        for lvl in absnum.xpath('./w:lvl', namespaces=NS):
            ilvl = lvl.get('{%s}ilvl' % NS['w'])
            numFmt_elem = lvl.find('w:numFmt', NS)
            lvlText_elem = lvl.find('w:lvlText', NS)
            numFmt = numFmt_elem.get('{%s}val' % NS['w']) if numFmt_elem is not None else None
            lvlText = lvlText_elem.get('{%s}val' % NS['w']) if lvlText_elem is not None else None
            lvls[ilvl] = {'numFmt': numFmt, 'lvlText': lvlText}
        absnumid_to_lvls[absnumid] = lvls

    # Parse styles.xml: map styleId -> default numPr (numId, ilvl) and outlineLvl
    style_info_map = {}
    for style in style_tree.xpath('//w:style[@w:type="paragraph"]', namespaces=NS):
        style_id = style.get('{%s}styleId' % NS['w'])
        pPr = style.find('w:pPr', NS)
        outlineLvl = None
        numId = ilvl = None
        if pPr is not None:
            outlineLvl_elem = pPr.find('w:outlineLvl', NS)
            if outlineLvl_elem is not None:
                outlineLvl = outlineLvl_elem.get('{%s}val' % NS['w'])
            numPr = pPr.find('w:numPr', NS)
            if numPr is not None:
                ilvl_elem = numPr.find('w:ilvl', NS)
                numId_elem = numPr.find('w:numId', NS)
                if numId_elem is not None:
                    numId = numId_elem.get('{%s}val' % NS['w'])
                    ilvl = ilvl_elem.get('{%s}val' % NS['w']) if ilvl_elem is not None else None
        style_info_map[style_id] = {'numId': numId, 'ilvl': ilvl, 'outlineLvl': outlineLvl}

    heading_counters = {}
    headings = []
    for p in tree.xpath('//w:p', namespaces=NS):
        pPr = p.find('w:pPr', NS)
        numPr = pPr.find('w:numPr', NS) if pPr is not None else None
        ilvl = numId = None
        pStyle = None
        outlineLvl = None
        if pPr is not None:
            pStyle_elem = pPr.find('w:pStyle', NS)
            if pStyle_elem is not None:
                pStyle = pStyle_elem.get('{%s}val' % NS['w'])
                # Get outlineLvl from style_info_map
                if pStyle in style_info_map:
                    outlineLvl = style_info_map[pStyle]['outlineLvl']
        # Get numbering info from paragraph or style
        if numPr is not None:
            ilvl_elem = numPr.find('w:ilvl', NS)
            numId_elem = numPr.find('w:numId', NS)
            if ilvl_elem is not None:
                ilvl = ilvl_elem.get('{%s}val' % NS['w'])
            if numId_elem is not None:
                numId = numId_elem.get('{%s}val' % NS['w'])
        elif pStyle is not None and pStyle in style_info_map:
            numId = style_info_map[pStyle]['numId']
            ilvl = style_info_map[pStyle]['ilvl']
        text = get_text(p)
        # Only treat as heading if outlineLvl is set
        if outlineLvl is not None:
            number = None
            level = int(outlineLvl)
            # If numbering info is available, reconstruct heading number
            if numId is not None and ilvl is not None:
                absnumid = numid_to_absnumid.get(numId)
                lvl_info = absnumid_to_lvls.get(absnumid, {}).get(ilvl) if absnumid else None
                if lvl_info:
                    if numId not in heading_counters:
                        heading_counters[numId] = {}
                    counters = heading_counters[numId]
                    for l in range(level+1, 10):
                        counters[l] = 0
                    counters.setdefault(level, 0)
                    counters[level] += 1
                    for l in range(level+1, 10):
                        counters[l] = 0
                    nums = []
                    for l in range(level+1):
                        n = counters.get(l, 1)
                        fmt = absnumid_to_lvls.get(absnumid, {}).get(str(l), {}).get('numFmt', 'decimal')
                        nums.append(format_number(n, fmt))
                    number_str = lvl_info['lvlText']
                    for i, n in enumerate(nums, 1):
                        number_str = number_str.replace(f'%{i}', n)
                    number = number_str
            headings.append(Heading(number, text, level, pStyle))
    return headings
