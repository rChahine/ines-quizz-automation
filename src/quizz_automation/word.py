"""Reading and writing the Word documents. Only used through Banque."""
import io
import re
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

import docx
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from lxml import etree
from docx.enum.text import WD_COLOR_INDEX
from docx.image.image import Image
from docx.shared import Cm, Twips
from docx.table import Table
from docx.text.paragraph import Paragraph

from .model import LETTERS, Draft, Element, Problem, Variante

NAME = re.compile(r'^(?:Ch([\d-]+)|Mix)_Q(\d+)([a-z]?)$', re.I)
IDENTIFIER_PREFIX = re.compile(r'^((?:Ch[\d-]+|Mix)_Q\d+[a-z]?)\s*:\s*(.*)$', re.I | re.S)
CHAPTER_HEADING = re.compile(r'^Chapitre\s*(\d+)\s*:\s*(.*)$', re.I | re.S)


@dataclass
class ParsedQuestion:
    section: str
    linked: tuple[int, ...]
    number: int
    variantes: list[Variante] = field(default_factory=list)


@dataclass
class ParsedDatabase:
    title: str = ''
    sections: list[tuple[str, str]] = field(default_factory=list)
    questions: list[ParsedQuestion] = field(default_factory=list)
    problems: list[Problem] = field(default_factory=list)


def _images(paragraph):
    """Pictures as their PNG/JPEG bytes. A drawing made of Word shapes (no picture inside) is kept as its
    <w:drawing> XML, which the export inserts back as is."""
    out = []
    for drawing in paragraph._p.xpath('.//w:drawing'):
        rids = drawing.xpath('.//a:blip/@r:embed')
        if rids:
            out += [paragraph.part.related_parts[rid].blob for rid in rids]
        else:
            out.append(etree.tostring(drawing))
    return out


def is_word_drawing(image: bytes):
    return image.startswith(b'<')


JFIF_HEADER = b'\xff\xe0\x00\x10JFIF\x00\x01\x01\x01\x00\x48\x00\x48\x00\x00'  # 72 dpi


def _with_jpeg_header(data: bytes):
    """python-docx rejects a valid JPEG that has no JFIF or Exif header: give it one. The pixels are untouched."""
    # shortcut: a JPEG stored as RGB (rare, Adobe) may show wrong colours, convert it with Pillow if one turns up
    if data.startswith(b'\xff\xd8\xff') and data[6:10] not in (b'JFIF', b'Exif'):
        return data[:2] + JFIF_HEADER + data[2:]
    return data


def check_image(data: bytes):
    """Refuse what the export could not write back: python-docx must be able to read the image."""
    try:
        kind = Image.from_blob(_with_jpeg_header(data)).content_type
    except Exception:  # python-docx lets various errors through on a damaged file
        kind = None
    if kind not in ('image/png', 'image/jpeg'):
        raise ValueError('Image refusée : seuls les fichiers PNG et JPEG lisibles par Word sont acceptés. '
                         'Vous pouvez aussi coller une capture d’écran de l’image.')


def _is_bold(paragraph, start=0, end=None):
    """Whether all the text is bold, or only its characters from start to end."""
    runs, pos = [], 0
    end = len(paragraph.text) if end is None else end
    for r in paragraph.runs:
        if r.text[max(0, start - pos):max(0, end - pos)].strip():
            runs.append(r)
        pos += len(r.text)
    return bool(runs) and all(r.bold for r in runs)


def _blocks(paragraphs):
    """Group paragraphs into (text, images, bold) blocks: a paragraph with text starts a block,
    an image-only paragraph belongs to the block before it."""
    blocks = []
    for p in paragraphs:
        text, images = p.text.strip(), _images(p)
        if text:
            blocks.append([text, images, _is_bold(p)])
        elif images and blocks:
            blocks[-1][1].extend(images)
        elif images:
            blocks.append(['', images, False])
    return blocks


@lru_cache(maxsize=1)  # read once per document: a database has hundreds of lists
def _lettered_levels(numbering_part):
    """The (numId, level) of the Word lists numbered A), B), C)…"""
    def lettered(parent):
        """{level: whether it is lettered}"""
        out = {}
        for lvl in parent.iter(qn('w:lvl')):
            level = int(lvl.get(qn('w:ilvl')))
            number_format, text = (lvl.find(qn(tag)) for tag in ('w:numFmt', 'w:lvlText'))
            out[level] = (number_format is not None and text is not None
                          and number_format.get(qn('w:val')) in ('upperLetter', 'lowerLetter')
                          and text.get(qn('w:val')) == f'%{level + 1})')
        return out

    numbering = numbering_part.element
    abstract = {a.get(qn('w:abstractNumId')): lettered(a) for a in numbering.iter(qn('w:abstractNum'))}
    return {(num.numId, level) for num in numbering.num_lst
            for level, ok in {**abstract.get(str(num.abstractNumId.val), {}), **lettered(num)}.items() if ok}


def _is_auto_lettered(paragraph):
    """Whether Word itself numbers the paragraph A), B), C)…: these letters are not part of its text."""
    sources = [paragraph._p]
    style = paragraph.style
    while style is not None:
        sources.append(style.element)
        style = style.base_style
    num_pr = next((found[0] for found in (s.xpath('./w:pPr/w:numPr') for s in sources) if found), None)
    if num_pr is None or num_pr.numId is None or not num_pr.numId.val:  # numId 0: numbering removed
        return False
    level = num_pr.ilvl.val if num_pr.ilvl is not None else 0
    return (num_pr.numId.val, level) in _lettered_levels(paragraph.part.numbering_part)


TYPED_LETTER = re.compile(r'\s*([A-Za-z])\)\s*')
LETTERED_LINE = re.compile(r'^[^\S\n]*[A-Za-z]\)', re.M)


def _pieces(paragraph):
    """(start, end) of each part of a paragraph whose lines (Shift+Enter) start with a typed letter."""
    starts = sorted({0, *(m.start() for m in LETTERED_LINE.finditer(paragraph.text))})
    return zip(starts, [*starts[1:], len(paragraph.text)])


def _split_lettered(paragraphs):
    """Énoncé lines, [text, bold] of each Proposition and the problem found, read from the letters A) to Z), typed or
    numbered by Word. Text without a letter continues the Proposition before it. No Proposition: no letter."""
    enonce, props, lines = [], [], []  # lines: as written, since the first letter
    enonce_bold = {}
    problem = None
    kept = 0  # empty numbered paragraphs at the end are stray ones
    for p, start, end in ((p, *piece) for p in paragraphs for piece in _pieces(p)):
        text, bold = p.text[start:end].strip(), _is_bold(p, start, end)
        typed = TYPED_LETTER.match(p.text, start, end)
        index = LETTERS.index(typed.group(1).upper()) if typed else None
        if index == 0 and props:  # the letters start again: the first ones were a list inside the Énoncé
            enonce += lines
            props, lines, problem, kept = [], [], None, 0
        if typed and index >= len(props):
            missing = index - len(props)
            if not props and 0 < missing < len(enonce):  # only the last letters are written: A) x is just x
                props = [[t, enonce_bold[t]] for t in enonce[-missing:]]
                lines, enonce = enonce[-missing:], enonce[:-missing]
                problem = f'Propositions sans lettre : {", ".join(LETTERS[:missing])}'
            else:
                props += [['', False] for _ in range(missing)]
            props.append([p.text[typed.end():end].strip(), _is_bold(p, typed.end(), end)])
            kept = len(props)
        # shortcut: takes the next letter instead of Word's own count, compute it if a list ever skips letters
        elif not typed and len(props) < len(LETTERS) and (text or props or _images(p)) and _is_auto_lettered(p):
            props.append([text, bold])
            kept = len(props) if text else kept
        elif text and props:
            if typed:
                problem = f'Lettre en double : {typed.group(1)}'
            before, was_bold = props[-1]
            props[-1] = [f'{before}\n{text}', was_bold] if before else [text, bold]
            kept = len(props)
        elif text:
            enonce.append(text)
            enonce_bold[text] = bold
        if text and props:
            lines.append(text)
    return enonce, props[:kept], problem


def split_question(paragraphs):
    """Énoncé, Propositions (at least four), the bold letter (None if no single bold one) and the problem found, if any.
    Without letters A), B)…, the last four blocks of text are the Propositions; with fewer than five blocks they are
    not written out (typically they are in the image) and all the text is the Énoncé.
    Every image of the question belongs to the Énoncé, wherever it sits."""
    images = [i for b in _blocks(paragraphs) for i in b[1]]
    enonce, props, problem = _split_lettered(paragraphs)
    lettered = bool(props)
    if not lettered:
        blocks = [b for b in _blocks(paragraphs) if b[0]]
        split = len(blocks) - 4 if len(blocks) >= 5 else len(blocks)
        enonce = [b[0] for b in blocks[:split]]
        props = [[b[0], b[2]] for b in blocks[split:]]
    props += [['', False] for _ in range(4 - len(props))]
    empty = [letter for letter, (text, _) in zip(LETTERS, props) if not text]
    if empty and not (images and len(empty) == len(props)):
        problem = f'Propositions vides : {", ".join(empty)}' if lettered else 'Moins de quatre propositions'
    bold = [letter for letter, (_, is_bold) in zip(LETTERS, props) if is_bold]
    return (Element('\n'.join(enonce), images), [Element(text) for text, _ in props],
            bold[0] if len(bold) == 1 else None, problem)


def _body_items(document):
    for child in document.element.body.iterchildren():
        tag = child.tag.rsplit('}', 1)[-1]
        if tag == 'p':
            yield Paragraph(child, document)
        elif tag == 'tbl':
            yield Table(child, document)


def read_database(path) -> ParsedDatabase:
    out = ParsedDatabase()
    section = None
    for item in _body_items(docx.Document(path)):
        if isinstance(item, Paragraph):
            text = item.text.strip()
            if not text:
                continue
            heading = CHAPTER_HEADING.match(text)
            if heading:
                section = heading.group(1)
                out.sections.append((section, heading.group(2).strip()))
            elif section is None and not out.title:
                out.title = text
            elif _is_bold(item):
                section = 'Mix'
                out.sections.append((section, text))
            continue
        if section is None:
            continue
        current = current_name = None
        for row in item.rows:
            cells = row.cells
            if cells[0].text.strip() == 'Name' or cells[1].text.strip() == 'Question':
                current = None  # header row, possibly repeated mid-table
                continue
            if not any(c.text.strip() for c in cells) and not any(_images(p) for p in cells[1].paragraphs):
                continue  # empty row
            name = cells[0].text.strip() or (None if current else _written_question(cells[1]))
            if current is None or (name and name != current_name):
                current_name = name
                current = _new_question(name or '', section, out.problems)
                out.questions.append(current)
            current.variantes.append(_read_variante(cells, current, out.problems))
    return out


def _written_question(cell):
    """Question identifier written at the start of a question cell (Ch6_Q26a : … -> Ch6_Q26), or None."""
    prefix = next((IDENTIFIER_PREFIX.match(p.text.strip()) for p in cell.paragraphs if p.text.strip()), None)
    name = prefix and NAME.match(prefix.group(1))
    return name and f"{'Ch' + name.group(1) if name.group(1) else 'Mix'}_Q{name.group(2)}"


def _new_question(name, section, problems):
    m = NAME.match(name)
    if not m:
        problems.append(Problem(name or '?', f'Nom de question illisible : « {name} »'))
        return ParsedQuestion(section, (), 0)
    linked = tuple(int(c) for c in m.group(1).split('-')) if m.group(1) and section == 'Mix' else ()
    return ParsedQuestion(section, linked, int(m.group(2)))


def _read_variante(cells, question, problems):
    paragraphs = cells[1].paragraphs
    enonce, props, bold, problem = split_question(paragraphs)
    m = IDENTIFIER_PREFIX.match(enonce.text)
    written_id = m.group(1) if m else None
    if m:
        enonce.text = m.group(2).strip()
    corr = cells[2].text.strip().upper() or None
    v = Variante(section=question.section, linked=question.linked, number=question.number,
                 enonce=enonce, props=props, correct=bold or corr,
                 year=cells[4].text.strip(), uses='\n'.join(p.text.strip() for p in cells[5].paragraphs if p.text.strip()),
                 french=cells[3].text.strip())
    question_id = Variante(section=question.section, linked=question.linked, number=question.number).identifier
    label = written_id or question_id
    if written_id and NAME.match(written_id) and NAME.match(written_id).group(2) != str(question.number):
        problems.append(Problem(label, variante=v, message=f'L’identifiant {written_id} est rangé sous la question {question_id}'))
    if problem:
        problems.append(Problem(label, variante=v, message=problem))
    if bold and corr and bold != corr:
        problems.append(Problem(label, variante=v, message=f'Colonne Corr ({corr}) différente de la réponse en gras ({bold}) : le gras est retenu'))
    if not v.correct:
        problems.append(Problem(label, variante=v, message='Aucune réponse correcte'))
    if not v.year:
        problems.append(Problem(label, variante=v, message='Année manquante'))
    return v


TEMPLATE = Path(__file__).with_name('template.docx')
COLUMN_WIDTHS = [1413, 8930, 709, 992, 992, 2126]  # twips, as in the original database
IMAGE_WIDTH = Cm(12)


def _add_element(cell, element, prefix='', bold=False, first=False):
    lines = element.text.split('\n') if element.text else ['']
    for i, line in enumerate(lines):
        p = cell.paragraphs[0] if first and i == 0 else cell.add_paragraph()
        p.add_run((prefix if i == 0 else '') + line).bold = bold
    for image in element.images:
        run = cell.add_paragraph().add_run()
        if is_word_drawing(image):
            run._r.append(parse_xml(image))
        else:
            run.add_picture(io.BytesIO(_with_jpeg_header(image)), width=IMAGE_WIDTH)


def write_database(path, title, sections, variantes):
    d = docx.Document(TEMPLATE)
    d.add_paragraph().add_run(title).font.highlight_color = WD_COLOR_INDEX.YELLOW
    for key, heading in sections:
        run = d.add_paragraph().add_run(heading if key == 'Mix' else f'Chapitre {key} : {heading}')
        run.bold = run.underline = True
        rows = [v for v in variantes if v.section == key]
        if rows:
            _write_table(d, rows)
        d.add_paragraph()
    d.save(path)


def _write_table(d, rows):
    t = d.add_table(rows=1 + len(rows), cols=6)
    t.style = d.styles['Table Grid']
    t.autofit = False
    for i, h in enumerate(['Name', 'Question', 'Corr', 'French', 'Year', 'Used?']):
        t.cell(0, i).text = h
    for r, v in enumerate(rows, start=1):
        cell = t.cell(r, 1)
        _add_element(cell, v.enonce, prefix=f'{v.identifier} : ', first=True)
        for letter, prop in zip(LETTERS, v.props):
            typed = TYPED_LETTER.match(prop.text)  # texts imported before letters were read may still have theirs
            prefix = f'{letter}) ' if prop.text and not (typed and typed.group(1).upper() == letter) else ''
            _add_element(cell, prop, prefix=prefix, bold=v.correct == letter)
        t.cell(r, 2).text = v.correct or ''
        t.cell(r, 3).text = v.french
        t.cell(r, 4).text = v.year
        uses = t.cell(r, 5)
        for i, line in enumerate(v.uses.split('\n')):
            (uses.paragraphs[0] if i == 0 else uses.add_paragraph()).text = line
    start = 1  # merge the Name cell down across each Question's Variantes
    for r in range(2, len(rows) + 2):
        if r == len(rows) + 1 or rows[r - 1].question != rows[start - 1].question:
            cell = t.cell(start, 0).merge(t.cell(r - 1, 0)) if r - 1 > start else t.cell(start, 0)
            cell.text = rows[start - 1].question
            start = r
    for row in t.rows:
        for cell, width in zip(row.cells, COLUMN_WIDTHS):
            cell.width = Twips(width)


QUESTION_START = re.compile(r'^Q\s*(\d+)$', re.I)
SECTION_TAG = re.compile(r'^new\s*q\s*chap\s*(\d+)$', re.I)


def read_new_questions(path, year) -> list[Draft]:
    blocks = []  # (n, paragraphs)
    for p in docx.Document(path).paragraphs:
        start = QUESTION_START.match(p.text.strip())
        if start:
            blocks.append((int(start.group(1)), []))
        elif blocks:
            blocks[-1][1].append(p)
    return [_read_draft(n, paragraphs, year) for n, paragraphs in blocks]


def _read_draft(n, paragraphs, year):
    flags, section, target = [], None, None
    texts = [p for p in paragraphs if p.text.strip()]
    tag = SECTION_TAG.match(texts[0].text.strip()) if texts else None
    if tag:
        section = tag.group(1)
        paragraphs = paragraphs[paragraphs.index(texts[0]) + 1:]
    enonce, props, bold, problem = split_question(paragraphs)
    prefix = IDENTIFIER_PREFIX.match(enonce.text)
    if prefix:
        enonce.text = prefix.group(2).strip()
        chapters, number = NAME.match(prefix.group(1)).group(1, 2)
        target = f"{'Ch' + chapters if chapters else 'Mix'}_Q{number}"
        section = section or (chapters if chapters and '-' not in chapters else 'Mix')
    if not tag:
        flags.append(f'Pas d’étiquette de chapitre : rattachée à {target}' if target else 'Pas d’étiquette de chapitre')
    if problem:
        flags.append(problem)
    if not bold:
        flags.append('Pas de réponse en gras')
    v = Variante(section=section, enonce=enonce, props=props,
                 correct=bold, year=year)
    return Draft(n, v, target, flags)
