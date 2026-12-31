"""The NiceGUI interface: a thin layer over Banque."""
import base64
import os
import sqlite3
import sys
import tempfile
from datetime import date
from multiprocessing import freeze_support
from pathlib import Path

import webview
from nicegui import app, run, ui

from .banque import FILE_NAME, Banque, academic_year, copy_bank, count_variantes, retire_bank
from .model import LETTERS, Element, Variante
from .word import is_word_drawing

DEFAULT_SECTIONS = [(str(n), '') for n in range(1, 11)] + [('Mix', '')]


def data_dir() -> Path:
    if sys.platform == 'win32':
        base = Path(os.environ.get('LOCALAPPDATA', Path.home() / 'AppData' / 'Local'))
    else:
        base = Path(os.environ.get('XDG_DATA_HOME', Path.home() / '.local' / 'share'))
    folder = base / 'quizz-automation'
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def last_folder() -> Path:
    """The Dossier de travail of the last launch; before the first choice, where the bank always used to be."""
    note = data_dir() / 'dossier.txt'
    return Path(note.read_text(encoding='utf-8')) if note.exists() else data_dir()


banque: Banque | None = None  # None until the Dossier de travail is chosen


def section_options():
    """Chapters 1 to 10 and Mix are always offered, whether or not the database has a heading for them."""
    keys = [key for key, _ in DEFAULT_SECTIONS]
    keys += [key for key, _ in banque.sections() if key not in keys]
    return {key: ('Mix' if key == 'Mix' else f'Chapitre {key}') for key in keys}


def data_uri(image: bytes):
    kind = 'jpeg' if image[:2] == b'\xff\xd8' else 'png'
    return f'data:image/{kind};base64,' + base64.b64encode(image).decode()


async def saved_upload(e) -> Path:
    path = Path(tempfile.mkdtemp()) / Path(e.file.name).name
    await e.file.save(path)
    return path


# An image pasted anywhere goes through the upload of the open editor. Text wins: Word copies both.
PASTE_IMAGE = '''<script>
document.addEventListener('paste', (e) => {
  const upload = document.querySelector('.ajout-image');
  const images = [...e.clipboardData.files].filter((f) => f.type.startsWith('image/'));
  if (!upload || !images.length || e.clipboardData.getData('text/plain').trim()) return;
  e.preventDefault();
  getElement(upload).$refs.qRef.addFiles(images);
});
</script>'''


# Each refresh rebuilds the bank's list: remember how far it was scrolled, to put it back there.
KEEP_LIST_SCROLL = '''<script>
document.addEventListener('scroll', (e) => {
  if (e.target.matches?.('.liste-banque > .q-splitter__before')) window.listScroll = e.target.scrollTop;
}, true);
</script>'''
RESTORE_LIST_SCROLL = "document.querySelector('.liste-banque > .q-splitter__before').scrollTop = window.listScroll ?? 0"


def enonce_editor(element: Element, refresh):
    async def add(e):
        try:
            banque.add_image(element, await e.file.read())
        except ValueError as error:
            ui.notify(str(error), type='negative', multi_line=True)
        refresh()

    def remove(pos):
        del element.images[pos]
        refresh()

    ui.textarea('Énoncé').bind_value(element, 'text').classes('w-full').props('outlined autogrow')
    for pos, image in enumerate(element.images):
        if is_word_drawing(image):
            with ui.row().classes('items-center gap-2 rounded border border-dashed px-4 py-3 text-slate-600'):
                ui.icon('category')
                ui.label('Dessin Word (formes) : non affichable ici, il sera repris tel quel dans l’export Word.')
        else:
            with ui.row().classes('w-full items-start no-wrap gap-2'):
                ui.image(data_uri(image)).classes('w-full max-w-2xl rounded border')
                ui.button(icon='delete', on_click=lambda pos=pos: remove(pos)).props(
                    'flat round color=negative aria-label="Supprimer l’image"').tooltip('Supprimer l’image')
    upload = ui.upload(auto_upload=True, multiple=True, on_upload=add, on_rejected=lambda: ui.notify(
        'Image refusée : seuls les fichiers PNG et JPEG sont acceptés.', type='negative')).props(
        'accept=.png,.jpg,.jpeg').classes('ajout-image hidden')
    with ui.row().classes('items-center gap-2'):
        # opened in the browser itself: a file picker needs a direct click
        ui.button('Ajouter une image', icon='add_photo_alternate').props('outline').on(
            'click', js_handler=f'() => getElement({upload.id}).$refs.qRef.pickFiles()')
        ui.label('ou collez une capture avec Ctrl+V').classes('text-sm text-slate-500')


def linked_input(v, on_change=lambda: None):
    ui.input('Chapitres liés (ex. 6-7-9)', value='-'.join(map(str, v.linked)), on_change=lambda e: (
        setattr(v, 'linked', tuple(int(c) for c in e.value.split('-') if c.strip().isdigit())),
        on_change())).classes('w-44')


def uses_input(v):
    ui.textarea('Utilisations (une par ligne)').bind_value(v, 'uses').classes('w-full').props('outlined autogrow')


def variante_form(v, refresh, extra=None):
    """Edit form shared by the bank and the draft review. Binds straight to the Variante."""
    with ui.row().classes('gap-4 items-end'):
        if extra:
            extra()
        ui.input('Année').bind_value(v, 'year').classes('w-32')
    enonce_editor(v.enonce, refresh)
    ui.label('Propositions (cliquer la lettre de la bonne réponse)').classes('text-sm text-slate-500 mt-2')
    for i, (letter, p) in enumerate(zip(LETTERS, v.props)):
        ok = v.correct == letter
        with ui.row().classes('w-full items-start no-wrap gap-3 rounded-lg px-3 py-2 '
                              + ('bg-green-100 ring-2 ring-green-500' if ok else 'bg-slate-50')):
            ui.button(letter, on_click=lambda letter=letter: (setattr(v, 'correct', letter), refresh())).mark(
                f'lettre-{letter}').props(
                'round dense unelevated ' + ('color=green' if ok else 'outline color=grey')).tooltip(
                'Bonne réponse' if ok else 'Choisir comme bonne réponse')
            with ui.column().classes('grow gap-1'):
                ui.textarea().bind_value(p, 'text').classes('w-full').props('dense borderless autogrow rows=1')
            if i >= 4:  # A to D always stay
                ui.button(icon='delete', on_click=lambda i=i: (v.remove_proposition(i), refresh())).props(
                    f'flat round dense color=negative aria-label="Supprimer la proposition {letter}"').tooltip(
                    f'Supprimer la proposition {letter}')
    if len(v.props) < len(LETTERS):
        ui.button('Ajouter une proposition', icon='add', on_click=lambda: (
            v.props.append(Element()), refresh())).props('outline')


def folder_view():
    """Asked at every launch: which Dossier de travail to use."""
    last = last_folder()
    try:
        last_count = count_variantes(last)
    except ValueError:
        last_count = None

    async def open_folder(folder, copy=False):
        global banque
        opening.props('loading')
        try:
            if banque is None:  # else already opened from another tab
                if copy:
                    await run.io_bound(copy_bank, last, folder)
                opened = Banque(folder / FILE_NAME)
                (data_dir() / 'dossier.txt').write_text(str(folder), encoding='utf-8')
                banque = opened
                if copy:
                    try:
                        retire_bank(last)
                    except OSError:  # only its name is misleading: the copy is in use
                        ui.notify(f'L’ancienne banque n’a pas pu être renommée dans {last}', type='warning')
            ui.navigate.to('/')
        except (OSError, ValueError, sqlite3.Error) as error:
            ui.notify(f'Dossier non ouvert : {error}', type='negative', multi_line=True)
        finally:
            opening.props(remove='loading')

    def confirm(message, action, folder, copy=False):
        async def accept():
            dialog.close()
            await open_folder(folder, copy)

        with ui.dialog() as dialog, ui.card():
            ui.label(message).classes('whitespace-pre-line break-words')
            with ui.row():
                ui.button('Annuler', on_click=dialog.close).props('flat')
                ui.button(action, on_click=accept)
        dialog.open()

    async def submit():
        typed = (field.value or '').strip().strip('"')  # Windows copies a path between quotes
        folder = Path(typed)
        if not typed or not folder.is_absolute() or not folder.is_dir():
            ui.notify('Dossier introuvable : indiquer le chemin complet d’un dossier existant', type='negative')
            return
        folder = folder.resolve()
        try:
            count = count_variantes(folder)
        except ValueError as error:
            ui.notify(str(error), type='negative', multi_line=True)
            return
        if count is not None and folder == last.resolve():
            await open_folder(folder)
        elif count is not None:
            before = 'introuvable' if last_count is None else f'{last_count} variante(s)'
            confirm(f'Ce dossier contient déjà une banque : {count} variante(s).\n'
                    f'Dernière banque utilisée, dans {last} : {before}.\n'
                    'Ouvrir celle de ce dossier ? Aucune des deux n’est modifiée.', 'Ouvrir', folder)
        elif last_count is not None:
            confirm(f'Ce dossier ne contient pas de banque.\nCopier ici la banque actuelle ({last_count} variante(s)) '
                    f'et ses sauvegardes ?\nL’ancienne reste dans {last}, renommée « banque-ancienne ».',
                    'Copier et ouvrir', folder, copy=True)
        else:
            confirm('Ce dossier ne contient pas de banque. Créer une banque vide ?', 'Créer une banque vide', folder)

    async def browse():
        chosen = await app.native.main_window.create_file_dialog(webview.FileDialog.FOLDER)
        if chosen:
            field.value = chosen if isinstance(chosen, str) else chosen[0]

    with ui.column().classes('w-full max-w-2xl mx-auto gap-4 mt-16'):
        ui.label('Dossier de travail').classes('text-2xl font-light')
        ui.label('La banque de questions et ses sauvegardes sont enregistrées dans ce dossier.').classes('text-slate-500')
        if last_count is None and (data_dir() / 'dossier.txt').exists():
            with ui.row().classes('w-full bg-orange-50 text-orange-900 rounded px-3 py-2 items-center'):
                ui.icon('warning')
                ui.label(f'La dernière banque utilisée est introuvable dans {last}. Rebrancher le disque puis '
                         'réessayer, ou choisir un autre dossier.').classes('grow basis-0 break-words')
                ui.button('Réessayer', icon='refresh', on_click=lambda: ui.navigate.to('/')).props('flat')
        with ui.row().classes('w-full items-center no-wrap'):
            field = ui.input('Chemin du dossier', value=str(last)).props('outlined').classes('grow')
            if app.native.main_window is not None:  # a browser cannot give the path of a folder
                ui.button('Parcourir', icon='folder_open', on_click=browse).props('outline')
        opening = ui.button('Ouvrir', on_click=submit)


@ui.page('/')
def index():
    if banque is None:
        return folder_view()
    # edit = the Variante being edited, new = the one being created: kept across refreshes so unsaved changes survive
    state = dict(tab='Banque', sel=None, edit=None, new=None, scroll=False, drafts=[], i=0, problems=None,
                 f=dict(text='', section=None, year=None, unused=False, has_image=False))

    ui.add_body_html(PASTE_IMAGE + KEEP_LIST_SCROLL)

    def go(tab, **changes):
        state.update(tab=tab, new=None, **changes)
        body.refresh()

    with ui.left_drawer(value=True, bordered=True).props('width=96').classes('items-center gap-4 pt-6'):
        for icon, tab in [('menu_book', 'Banque'), ('upload_file', 'Importer'), ('ios_share', 'Exporter')]:
            ui.button(tab, icon=icon, on_click=lambda tab=tab: go(tab)).props('flat stack no-caps color=indigo')

    # ---------------------------------------------------------------- Banque
    def filters():
        f = state['f']
        set_f = lambda key: lambda e: (f.update({key: e.value}), body.refresh())
        ui.input(placeholder='Rechercher dans les énoncés et propositions…', value=f['text'],
                 on_change=set_f('text')).props('outlined rounded dense clearable debounce=300').classes('w-full')
        with ui.row().classes('w-full gap-2 no-wrap'):
            ui.select({None: 'Tous chapitres', **section_options()}, value=f['section'],
                      on_change=set_f('section')).props('dense outlined').classes('grow')
            years = sorted({v.year for v in banque.search() if v.year})
            ui.select({None: 'Toutes années', **{y: y for y in years}}, value=f['year'],
                      on_change=set_f('year')).props('dense outlined').classes('grow')
        with ui.row().classes('gap-4'):
            ui.checkbox('Jamais utilisées', value=f['unused'], on_change=set_f('unused'))
            ui.checkbox('Avec image', value=f['has_image'], on_change=set_f('has_image'))

    def bank_view():
        found = banque.search(**state['f'])
        if state['sel'] not in [v.id for v in found]:
            state['sel'] = found[0].id if found else None
        with ui.splitter(value=38).classes('liste-banque w-full h-[calc(100vh-2rem)]') as s:
            ui.run_javascript(RESTORE_LIST_SCROLL)
            with s.before:
                with ui.column().classes('w-full pr-4 gap-1'):
                    ui.button('Nouvelle question', icon='add', on_click=start_new).classes('w-full')
                    filters()
                    ui.label(f'{len(found)} variante(s)').classes('text-xs text-slate-500')
                    current = object()
                    for v in found:
                        active = v.id == state['sel'] and not state['new']
                        if v.section != current:
                            current = v.section
                            ui.label(section_options().get(current, current)).classes(
                                'text-xs uppercase text-slate-400 mt-3')
                        with ui.button(on_click=lambda v=v: (state.update(sel=v.id, new=None), body.refresh())).props(
                                'flat no-caps align=left ' + ('color=indigo' if active else 'color=dark')
                        ).classes('w-full ' + ('bg-indigo-50' if active else '')) as item:
                            if v.id == state['sel'] and state['scroll']:
                                state['scroll'] = False
                                ui.run_javascript(
                                    f'document.getElementById("{item.html_id}").scrollIntoView({{block: "center"}})')
                            with ui.row().classes('w-full no-wrap items-start text-left'):
                                ui.label(v.identifier).classes('font-mono text-sm w-24 shrink-0')
                                with ui.column().classes('gap-0 grow'):
                                    ui.label(v.enonce.text).classes('text-sm whitespace-normal')
                                    with ui.row().classes('gap-2 text-xs text-slate-500'):
                                        if v.has_image:
                                            ui.icon('image', size='xs')
                                        ui.label(v.year or 'année ?')
                                        if not v.uses.strip():
                                            ui.label('jamais utilisée').classes('text-amber-700')
            with s.after:
                if state['new']:
                    return new_view(state['new'])
                selected = next((v for v in found if v.id == state['sel']), None)
                if selected and state['edit'] and state['edit'].id == selected.id:
                    selected = state['edit']
                state['edit'] = selected
                with ui.column().classes('w-full pl-6 gap-2'):
                    if selected is None:
                        ui.label('Aucune variante. Importez la base depuis l’onglet Importer.').classes('text-slate-500')
                        return
                    ui.input(value=selected.identifier, on_change=lambda e: setattr(selected, 'title', e.value or '')).props(
                        'dense aria-label="Intitulé" input-class="text-2xl font-light"').classes('w-full').mark(
                        'titre').tooltip('Cliquer pour modifier l’intitulé')
                    variante_form(selected, body.refresh)
                    uses_input(selected)
                    with ui.row().classes('mt-2'):
                        ui.button('Enregistrer', icon='save', on_click=lambda: save(selected))
                        ui.button('Supprimer', icon='delete', on_click=lambda: confirm_delete(selected)).props(
                            'outline color=negative')

    def start_new():
        state.update(new=Variante(section=None, year=academic_year(date.today())))
        body.refresh()

    def new_view(v):
        def placement():
            def renumber():
                number.value = banque.next_number(v.section, v.linked)
                announce()

            def on_section(e):
                v.section, v.linked = e.value, ()
                v.number = banque.next_number(v.section)
                body.refresh()  # shows or hides the Chapitres liés

            def on_number(e):
                v.number = int(e.value) if e.value else 0
                announce()

            ui.select(section_options(), label='Section', value=v.section, on_change=on_section).classes('w-44')
            if v.section == 'Mix':
                linked_input(v, renumber)
            number = ui.number('Numéro', value=v.number or None, min=1, precision=0, on_change=on_number).classes('w-32')

        def announce():
            count = banque.variante_count(v) if v.section and v.number else 0
            renamed = f'elle deviendra {v.question}a, ' if count == 1 else ''
            notice.text = f'{v.question} existe déjà : {renamed}celle-ci sera {v.question}{LETTERS[count].lower()}' if count else ''
            notice.set_visibility(bool(count))

        def create():
            try:
                variante_id = banque.create(v)
            except ValueError as error:
                ui.notify(str(error), type='negative')
                return
            ui.notify('Question créée', type='positive')
            open_variante(variante_id)

        with ui.column().classes('w-full pl-6 gap-2'):
            ui.label('Nouvelle question').classes('text-2xl font-light').mark('titre')
            notice = ui.label().classes('w-full bg-orange-50 text-orange-900 rounded px-3 py-2')
            announce()
            variante_form(v, body.refresh, extra=placement)
            uses_input(v)
            with ui.row().classes('mt-2'):
                ui.button('Enregistrer', icon='save', on_click=create)
                ui.button('Annuler', on_click=lambda: go('Banque')).props('flat')

    def save(v):
        try:
            banque.update(v)
        except ValueError as error:
            ui.notify(str(error), type='negative')
            return
        state.update(edit=None)
        ui.notify('Enregistré', type='positive')
        body.refresh()

    def confirm_delete(v):
        with ui.dialog() as dialog, ui.card():
            ui.label(f'Supprimer {v.identifier} ? Les autres variantes seront renommées.')
            with ui.row():
                ui.button('Annuler', on_click=dialog.close).props('flat')
                ui.button('Supprimer', color='negative', on_click=lambda: (
                    banque.delete(v), dialog.close(), state.update(sel=None), body.refresh()))
        dialog.open()

    # ---------------------------------------------------------------- Importer
    async def on_new_questions(e):
        state.update(drafts=banque.read_new_questions(await saved_upload(e)), i=0)
        body.refresh()

    async def on_initial_import(e):
        path = await saved_upload(e)

        def run():
            dialog.close()
            state.update(problems=banque.import_database(path), sel=None)
            ui.notify(f'{len(banque.search())} variantes importées', type='positive')
            body.refresh()

        if not banque.search():
            dialog = ui.dialog()
            return run()
        with ui.dialog() as dialog, ui.card():
            ui.label('La banque contient déjà des questions. L’import initial va tout remplacer '
                     '(une sauvegarde est faite avant).')
            with ui.row():
                ui.button('Annuler', on_click=dialog.close).props('flat')
                ui.button('Remplacer', color='negative', on_click=run)
        dialog.open()

    def save_drafts():
        try:
            added = banque.add_drafts(state['drafts'])
        except ValueError as error:
            ui.notify(str(error), type='negative')
            return
        ui.notify(f'{len(added)} question(s) ajoutée(s) : {", ".join(added)}', type='positive', multi_line=True)
        state.update(drafts=[])
        body.refresh()

    def draft_view():
        drafts, i = state['drafts'], state['i']
        d = drafts[i]
        step = lambda n: (state.update(i=min(len(drafts) - 1, max(0, i + n))), body.refresh())
        with ui.column().classes('w-full max-w-3xl mx-auto gap-2'):
            with ui.row().classes('w-full items-center no-wrap'):
                ui.label(f'Brouillon {i + 1} / {len(drafts)}').classes('text-slate-500')
                ui.linear_progress((i + 1) / len(drafts), show_value=False).classes('grow')
                included = sum(x.include for x in drafts)
                ui.button(f'Ajouter {included} question(s) à la banque', icon='playlist_add', on_click=save_drafts)
            for flag in d.flags:
                with ui.row().classes('w-full bg-orange-50 text-orange-900 rounded px-3 py-2 items-center'):
                    ui.icon('warning')
                    ui.label(flag)
            with ui.row().classes('items-center gap-3'):
                ui.label(f'Q{d.n}').classes('text-2xl font-light')
                ui.badge('incluse' if d.include else 'ignorée', color='green' if d.include else 'grey')

            def placement():
                ui.select(section_options(), label='Section').bind_value(d.variante, 'section').classes('w-44')
                ui.input('Rattacher à (ex. Ch4_Q33)').bind_value(d, 'target').classes('w-52').tooltip(
                    'Laisser vide pour créer une nouvelle question')
                if d.variante.section == 'Mix':
                    linked_input(d.variante)

            variante_form(d.variante, body.refresh, extra=placement)
            uses_input(d.variante)
            with ui.row().classes('w-full justify-between mt-4'):
                ui.button('Précédent', icon='chevron_left', on_click=lambda: step(-1)).props('flat')
                with ui.row():
                    ui.button('Ignorer', on_click=lambda: (setattr(d, 'include', False), step(1))).props(
                        'outline color=grey')
                    ui.button('Inclure et suivant', icon='check', on_click=lambda: (setattr(d, 'include', True), step(1)))

    def import_view():
        if state['drafts']:
            return draft_view()
        with ui.column().classes('w-full max-w-3xl mx-auto gap-6'):
            with ui.card().classes('w-full'):
                ui.label('Nouvelles questions').classes('text-lg font-semibold')
                ui.label('Fichier Word reçu d’un enseignant : chaque question sera relue avant ajout.').classes(
                    'text-sm text-slate-500')
                ui.upload(label='Choisir le fichier .docx', auto_upload=True, on_upload=on_new_questions).props(
                    'accept=.docx').classes('w-full')
            with ui.card().classes('w-full'):
                ui.label('Import initial de la base').classes('text-lg font-semibold')
                ui.label('À faire une seule fois, avec le grand document Word existant.').classes(
                    'text-sm text-slate-500')
                ui.upload(label='Choisir la base .docx', auto_upload=True, on_upload=on_initial_import).props(
                    'accept=.docx').classes('w-full')
            if state['problems'] is not None:
                ui.label(f'{len(state["problems"])} problème(s) trouvé(s) lors de l’import').classes(
                    'text-lg font-semibold')
                for p in state['problems']:
                    ui.button(f'{p.identifier} : {p.message}', on_click=lambda p=p: open_variante(p.variante_id)).props(
                        'flat no-caps align=left color=dark').classes('w-full bg-orange-50')

    def open_variante(variante_id):
        state['f'].update(text='', section=None, year=None, unused=False, has_image=False)
        go('Banque', sel=variante_id, edit=None, scroll=True)

    # ---------------------------------------------------------------- Exporter
    async def export():
        window = app.native.main_window
        if window is None:  # browser mode: download
            path = Path(tempfile.mkdtemp()) / 'banque_de_questions.docx'
            banque.export(path)
            ui.download.file(path)
            return
        # native window: downloads close the window, so ask where to save and write the file directly
        chosen = await window.create_file_dialog(webview.FileDialog.SAVE, save_filename='banque_de_questions.docx',
                                                 file_types=('Document Word (*.docx)',))
        if not chosen:
            return
        path = Path(chosen if isinstance(chosen, str) else chosen[0])
        try:
            banque.export(path)
        except OSError as error:
            ui.notify(f'Export impossible : {error}. Le fichier est-il ouvert dans Word ?', type='negative',
                      multi_line=True)
            return
        ui.notify(f'Exporté : {path}', type='positive', multi_line=True)

    def export_view():
        with ui.column().classes('w-full max-w-xl mx-auto items-center gap-4 mt-16'):
            ui.icon('description', size='4rem').classes('text-slate-400')
            ui.label(f'{len(banque.search())} variantes').classes('text-lg')
            ui.label('Même mise en page que la base Word d’origine : A4 paysage, un tableau par chapitre.').classes(
                'text-sm text-slate-500 text-center')
            ui.button('Exporter en Word (.docx)', icon='download', on_click=export)

    @ui.refreshable
    def body():
        {'Banque': bank_view, 'Importer': import_view, 'Exporter': export_view}[state['tab']]()

    body()


def main():
    freeze_support()
    native = '--browser' not in sys.argv
    ui.run(title='Banque de questions', language='fr', reload=False, native=native,
           window_size=(1400, 900) if native else None, port=8770 if not native else None)


if __name__ == '__main__':
    main()
