"""PROTOTYPE (throwaway): variant B "Liste + fiche" of the Banque de questions app, plus a real Word export.

Questions answered: what should the app look like, and does the export match samples/current_database.docx?
Variants A (Tableur) and C (Document + tri) were dropped in favour of B.
Data is fake and in memory; nothing is saved. The Exporter tab writes a real .docx from that data.

Run:     uv run --no-project --with nicegui --with python-docx python prototypes/ui_variants_prototype.py
Export:  same command + --export out.docx  (writes the file and exits, no UI)
"""
import base64
import io
import sys
import zipfile
from pathlib import Path

import docx
from docx.enum.text import WD_COLOR_INDEX
from docx.shared import Cm, Twips

ROOT = Path(__file__).resolve().parent.parent
SAMPLE = ROOT / 'samples' / 'current_database.docx'
with zipfile.ZipFile(SAMPLE) as z:
    GRAPH, MYELIN = z.read('word/media/image1.png'), z.read('word/media/image2.png')

SECTIONS = {1: 'Notions, débats, approches & méthodes', 2: 'Histoire et biologie', 3: 'Piaget : Sources et Notions',
            4: 'Piaget : Le stade sensori-moteur', 5: 'Piaget : Le stade préopératoire',
            6: 'Piaget : Le stade opératoire concret', 7: 'Piaget : Le stade opératoire formel',
            8: 'Le développement sensoriel et psychomoteur', 9: 'D’autres théories classiques du développement cognitif',
            10: 'Des approches plus modernes', 'Mix': 'Additional mixed questions'}
SECTION_OPTIONS = {k: (f'Chapitre {k}' if k != 'Mix' else 'Mix') for k in SECTIONS}
LETTERS = 'ABCD'


def el(text='', image=None):
    """An Énoncé or a Proposition: text, an optional image, or both."""
    return dict(text=text, image=image)


def v(q, letter, section, enonce, props, correct, year, uses='', french='No'):
    return dict(q=q, letter=letter, section=section, enonce=enonce, props=[el(p) if isinstance(p, str) else p for p in props],
                correct=correct, year=year, uses=uses, french=french)


# One dict per Variante; q = Question identifier, letter = '' when it is the only Variante.
BANQUE = [
    v('Ch1_Q1', 'a', 1, el('Quel est l’objet d’étude principal de la psychologie du développement ?'),
      ['La personnalité adulte', 'Les troubles mentaux', 'Les changements psychologiques au cours de la vie', 'La mémoire'],
      'C', '2020-2021', 'Quiz Ch1 (20-21)'),
    v('Ch1_Q1', 'b', 1, el('Quelle méthode de recherche suit les mêmes enfants pendant plusieurs années, en les testant à intervalles réguliers ?'),
      ['Transversale', 'Longitudinale', 'Séquentielle', 'Expérimentale'], 'B', '2021-2022', french='Yes'),
    v('Ch1_Q2', '', 1, el('Une étude mesure la vitesse de traitement de l’information de 8 à 80 ans. '
                          'Quel graphique correspond le mieux aux résultats attendus ?', GRAPH),
      ['Graphique 1', 'Graphique 2', 'Graphique 3', 'Graphique 4'], 'C', '2020-2021', 'Exam (01/2021)', 'Yes'),
    v('Ch2_Q1', '', 2, el('L’illustration montre la gaine qui se forme autour de l’axone au fil du développement. '
                          'Quel est l’effet principal de ce processus ?', MYELIN),
      ['Il est terminé à la naissance', 'Il accélère la conduction nerveuse', 'Il ralentit l’influx nerveux',
       'Il ne concerne que la moelle épinière'], 'B', '2020-2021', 'Exam Blanc (20-21)\nExam R (08/2023)'),
    v('Ch4_Q33', 'a', 4, el('La permanence de l’objet apparaît selon Piaget vers…'),
      ['2 mois', '8 mois', '3 ans', '7 ans'], 'B', '2023-2024', 'Quiz Ch4 (23-24)'),
    v('Ch4_Q33', 'b', 4, el('Quel sous-stade du stade sensori-moteur est marqué par les réactions circulaires tertiaires ?'),
      ['Sous-stade 2', 'Sous-stade 3', 'Sous-stade 5', 'Sous-stade 6'], 'C', '2024-2025'),
    v('Ch5_Q2', '', 5, el('L’égocentrisme enfantin est illustré par l’épreuve…'),
      ['des trois montagnes', 'de conservation des liquides', 'du A-non-B', 'de sériation'], 'A', '2025-2026'),
    v('Mix_Q1', '', 'Mix', el('Quel auteur associe-t-on à la zone proximale de développement ?'),
      ['Piaget', 'Vygotski', 'Bruner', 'Wallon'], 'B', '2022-2023', 'Exam R (08/2023)', 'Yes'),
]

DRAFTS = [
    dict(n=1, number='Ch1_Q3', **v('', '', 1, el('Qu’est-ce que la plasticité cérébrale ?'),
         ['Une maladie dégénérative', 'La capacité du cerveau à se réorganiser', 'Un réflexe archaïque', 'Un stade piagétien'],
         'B', '2026-2027'), flags=[], include=True),
    dict(n=7, number='Ch4_Q33c', **v('', '', 4, el('À quel âge débute le stade sensori-moteur ?'),
         ['Naissance', '2 ans', '7 ans', '11 ans'], None, '2026-2027'),
         flags=['Pas de réponse en gras', 'Pas d’étiquette de chapitre : rattachée à Ch4_Q33'], include=True),
    dict(n=12, number='?', **v('', '', None, el('Texte de la question'),
         ['Réponse A', 'Réponse B', 'Réponse C', 'Réponse D'], 'A', '2026-2027'),
         flags=['Chapitre illisible : « newQ   chap ? »'], include=True),
]


def vid(x):
    return x['q'] + x['letter']


def data_uri(png):
    return 'data:image/png;base64,' + base64.b64encode(png).decode()


# ---------------------------------------------------------------- Export (real .docx)
def build_docx():
    """Rebuild the database document from BANQUE, reusing the sample's styles and landscape page setup."""
    d = docx.Document(SAMPLE)
    body = d.element.body
    for child in list(body):
        if not child.tag.endswith('sectPr'):
            body.remove(child)

    run = d.add_paragraph().add_run('DATABASE B1: INTRODUCTION A LA PSYCHOLOGIE DU DEVELOPPEMENT COGNITIF')
    run.font.highlight_color = WD_COLOR_INDEX.YELLOW
    widths = [1413, 8930, 709, 992, 992, 2126]

    for key, title in SECTIONS.items():
        r = d.add_paragraph().add_run(title if key == 'Mix' else f'Chapitre {key} : {title}')
        r.bold = r.underline = True
        rows = [x for x in BANQUE if x['section'] == key]
        if not rows:
            continue
        t = d.add_table(rows=1 + len(rows), cols=6)
        t.style = d.styles['Table Grid']
        t.autofit = False
        for i, h in enumerate(['Name', 'Question', 'Corr', 'French', 'Year', 'Used?']):
            t.cell(0, i).text = h
        for r_i, x in enumerate(rows, start=1):
            qcell = t.cell(r_i, 1)
            p = qcell.paragraphs[0]
            p.add_run(f'{vid(x)} : {x["enonce"]["text"]}')
            if x['enonce']['image']:
                qcell.add_paragraph().add_run().add_picture(io.BytesIO(x['enonce']['image']), width=Cm(12))
            for letter, prop in zip(LETTERS, x['props']):
                pr = qcell.add_paragraph().add_run(prop['text'])
                pr.bold = x['correct'] == letter
                if prop['image']:
                    qcell.add_paragraph().add_run().add_picture(io.BytesIO(prop['image']), width=Cm(6))
            t.cell(r_i, 2).text = x['correct'] or ''
            t.cell(r_i, 3).text = x['french']
            t.cell(r_i, 4).text = x['year']
            ucell = t.cell(r_i, 5)  # one paragraph per use, like the sample
            for k, line in enumerate(x['uses'].split('\n')):
                (ucell.paragraphs[0] if k == 0 else ucell.add_paragraph()).text = line
        # Merge the Name cell down across each Question's Variantes.
        start = 1
        for r_i in range(1, len(rows) + 2):
            if r_i == len(rows) + 1 or rows[r_i - 1]['q'] != rows[start - 1]['q']:
                cell = t.cell(start, 0).merge(t.cell(r_i - 1, 0)) if r_i - 1 > start else t.cell(start, 0)
                cell.text = rows[start - 1]['q']
                start = r_i
        for row in t.rows:
            for c, w in zip(row.cells, widths):
                c.width = Twips(w)
        d.add_paragraph()

    out = io.BytesIO()
    d.save(out)
    return out.getvalue()


if '--export' in sys.argv:
    Path(sys.argv[sys.argv.index('--export') + 1]).write_bytes(build_docx())
    sys.exit()


# ---------------------------------------------------------------- UI (variant B)
from nicegui import ui  # noqa: E402


def matches(x, f):
    blob = ' '.join([vid(x), x['enonce']['text'], *(p['text'] for p in x['props']), x['uses']]).lower()
    return ((not f['text'] or f['text'].lower() in blob)
            and (f['section'] == 'Toutes' or x['section'] == f['section'])
            and (f['year'] == 'Toutes' or x['year'] == f['year'])
            and (not f['unused'] or not x['uses']))


@ui.page('/')
def index():
    state = dict(tab='Banque', sel=BANQUE[0], i=0,
                 f=dict(text='', section='Toutes', year='Toutes', unused=False))

    with ui.left_drawer(value=True, bordered=True).props('width=88').classes('items-center gap-4 pt-6'):
        for icon, tab in [('menu_book', 'Banque'), ('upload_file', 'Importer'), ('ios_share', 'Exporter')]:
            ui.button(tab, icon=icon, on_click=lambda tab=tab: (state.update(tab=tab), body.refresh())).props(
                'flat stack no-caps color=indigo size=sm')

    def image_block(png, width):
        if png:
            ui.image(data_uri(png)).classes(f'{width} rounded border')
        ui.button('Remplacer l’image' if png else 'Ajouter une image', icon='image').props('flat dense size=sm')

    def detail_form(x, title):
        ui.label(title).classes('text-2xl font-light')
        with ui.row().classes('gap-4'):
            ui.select(SECTION_OPTIONS, value=x['section'], label='Section').classes('w-56')
            ui.input('Année', value=x['year']).classes('w-32')
        ui.label('Énoncé').classes('text-sm text-slate-500 mt-2')
        ui.textarea(value=x['enonce']['text']).classes('w-full').props('outlined autogrow')
        image_block(x['enonce']['image'], 'w-full max-w-2xl')
        ui.label('Propositions (cliquer la lettre de la bonne réponse)').classes('text-sm text-slate-500 mt-2')
        for letter, p in zip(LETTERS, x['props']):
            ok = x['correct'] == letter
            with ui.row().classes('w-full items-center gap-3 rounded-lg px-3 py-1 '
                                  + ('bg-green-100 ring-2 ring-green-500' if ok else 'bg-slate-50')):
                ui.button(letter, on_click=lambda letter=letter: (x.update(correct=letter), body.refresh())).props(
                    'round dense unelevated ' + ('color=green' if ok else 'outline color=grey'))
                ui.input(value=p['text']).classes('grow').props('borderless dense')
                if p['image']:
                    ui.image(data_uri(p['image'])).classes('w-40')
        if 'flags' not in x:
            ui.textarea('Utilisations', value=x['uses']).classes('w-full mt-2').props('outlined autogrow')

    def filters():
        f = state['f']
        set_f = lambda k: lambda e: (f.update({k: e.value}), body.refresh())
        ui.input(placeholder='Rechercher identifiant, texte, utilisation…', value=f['text'],
                 on_change=set_f('text')).props('outlined rounded dense clearable debounce=300').classes('w-full')
        with ui.row().classes('w-full gap-2 items-center no-wrap'):
            ui.select({'Toutes': 'Tous chapitres', **SECTION_OPTIONS}, value=f['section'],
                      on_change=set_f('section')).props('dense outlined').classes('grow')
            years = sorted({x['year'] for x in BANQUE if x['year']})
            ui.select({'Toutes': 'Toutes années', **{y: y for y in years}}, value=f['year'],
                      on_change=set_f('year')).props('dense outlined').classes('grow')
        ui.checkbox('Jamais utilisées', value=f['unused'], on_change=set_f('unused'))

    @ui.refreshable
    def body():
        if state['tab'] == 'Banque':
            with ui.splitter(value=38).classes('w-full h-[90vh]') as s:
                with s.before:
                    with ui.column().classes('w-full pr-4 gap-1'):
                        filters()
                        found = [x for x in BANQUE if matches(x, state['f'])]
                        ui.label(f'{len(found)} variante(s)').classes('text-xs text-slate-500')
                        current = object()
                        for x in found:
                            if x['section'] != current:
                                current = x['section']
                                ui.label(SECTION_OPTIONS[current]).classes('text-xs uppercase text-slate-400 mt-3')
                            with ui.row().classes('w-full no-wrap items-start cursor-pointer rounded px-2 py-1 '
                                                  + ('bg-indigo-100' if x is state['sel'] else 'hover:bg-slate-100')).on(
                                    'click', lambda x=x: (state.update(sel=x), body.refresh())):
                                ui.label(vid(x)).classes('font-mono text-sm w-24 shrink-0')
                                with ui.column().classes('gap-0 grow'):
                                    ui.label(x['enonce']['text']).classes('text-sm whitespace-normal')
                                    with ui.row().classes('gap-1'):
                                        if x['enonce']['image']:
                                            ui.icon('image', size='xs').classes('text-slate-400')
                                        ui.label(x['year']).classes('text-xs text-slate-400')
                                        if not x['uses']:
                                            ui.label('· jamais utilisée').classes('text-xs text-amber-600')
                with s.after:
                    with ui.column().classes('w-full pl-6 gap-2'):
                        detail_form(state['sel'], vid(state['sel']))
                        ui.button('Enregistrer', icon='save').classes('mt-2')
        elif state['tab'] == 'Importer':
            d = DRAFTS[state['i']]
            step = lambda n: (state.update(i=min(len(DRAFTS) - 1, max(0, state['i'] + n))), body.refresh())
            with ui.column().classes('w-full max-w-3xl mx-auto gap-2'):
                with ui.row().classes('w-full items-center'):
                    ui.label(f'Brouillon {state["i"] + 1} / {len(DRAFTS)}').classes('text-slate-500')
                    ui.linear_progress((state['i'] + 1) / len(DRAFTS), show_value=False).classes('grow')
                for flag in d['flags']:
                    with ui.row().classes('w-full bg-orange-50 text-orange-800 rounded px-3 py-2 items-center'):
                        ui.icon('warning')
                        ui.label(flag)
                detail_form(d, f'Q{d["n"]} → {d["number"]}')
                with ui.row().classes('w-full justify-between mt-4'):
                    ui.button('Précédent', icon='chevron_left', on_click=lambda: step(-1)).props('flat')
                    with ui.row():
                        ui.button('Ignorer', on_click=lambda: (d.update(include=False), step(1))).props('outline color=grey')
                        ui.button('Inclure et suivant', icon='check',
                                  on_click=lambda: (d.update(include=True), step(1)))
        else:
            with ui.column().classes('w-full max-w-xl mx-auto items-center gap-4 mt-16'):
                ui.icon('description', size='4rem').classes('text-slate-400')
                ui.label(f'{len(BANQUE)} variantes, {len(SECTIONS)} sections').classes('text-lg')
                ui.label('Même mise en page que current_database.docx : A4 paysage, tableau par section.').classes(
                    'text-sm text-slate-500 text-center')
                ui.button('Exporter en Word (.docx)', icon='download',
                          on_click=lambda: ui.download.content(build_docx(), 'banque_export.docx'))

    body()


ui.run(title='PROTOTYPE Banque de questions', language='fr', reload=False, port=8765)
