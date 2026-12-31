"""The core: the single interface the UI and the tests use."""
import json
import re
import shutil
import sqlite3
from collections import Counter
from contextlib import closing
from datetime import date, datetime
from pathlib import Path

from . import word
from .model import LETTERS, Draft, Element, Problem, Variante

SCHEMA = """
CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS sections (key TEXT PRIMARY KEY, title TEXT, pos INTEGER);
CREATE TABLE IF NOT EXISTS questions (id INTEGER PRIMARY KEY, section TEXT, linked TEXT, number INTEGER);
CREATE TABLE IF NOT EXISTS variantes (
    id INTEGER PRIMARY KEY, question_id INTEGER REFERENCES questions(id),
    enonce TEXT, props TEXT, correct TEXT, year TEXT, uses TEXT, french TEXT);
CREATE TABLE IF NOT EXISTS images (variante_id INTEGER, slot INTEGER, pos INTEGER, data BLOB);
"""


FILE_NAME = 'banque.sqlite'


def count_variantes(folder: Path) -> int | None:
    """How many Variantes the bank of a folder has, None without a bank. Changes nothing."""
    if not (folder / FILE_NAME).is_file():
        return None
    try:
        with closing(sqlite3.connect(folder / FILE_NAME)) as db:
            return db.execute('SELECT COUNT(*) FROM variantes').fetchone()[0]
    except sqlite3.Error:
        raise ValueError(f'Le fichier {folder / FILE_NAME} n’est pas une banque lisible') from None


def copy_bank(source: Path, target: Path):
    """Copy the bank and its backups to a folder without a bank. The bank appears there only once complete."""
    if (target / FILE_NAME).exists():
        raise ValueError(f'Le dossier {target} contient déjà une banque')
    for backup in (source / 'backups').glob('*.sqlite'):
        (target / 'backups').mkdir(exist_ok=True)
        shutil.copy2(backup, target / 'backups')
    partial = target / f'{FILE_NAME}.partiel'
    partial.unlink(missing_ok=True)
    with closing(sqlite3.connect(source / FILE_NAME)) as old, closing(sqlite3.connect(partial)) as new:
        old.backup(new)
        if new.execute('PRAGMA integrity_check').fetchone()[0] != 'ok':
            raise ValueError('La copie de la banque est abîmée : l’ancienne reste utilisée')
    partial.rename(target / FILE_NAME)


def retire_bank(folder: Path):
    """Rename the bank of a folder that is no longer used, so that nobody takes it for the current one."""
    (folder / FILE_NAME).rename(folder / f'banque-ancienne-{datetime.now():%Y%m%d-%H%M%S}.sqlite')


class Banque:
    def __init__(self, db_path):
        self.db_path = Path(db_path)
        self.db = sqlite3.connect(self.db_path)
        self.db.executescript(SCHEMA)
        # Set only on a Variante whose Intitulé was typed by hand; missing from older databases
        columns = [row[1] for row in self.db.execute('PRAGMA table_info(variantes)')]
        for column in ('title', 'section'):
            if column not in columns:
                self.db.execute(f'ALTER TABLE variantes ADD COLUMN {column} TEXT')

    # ------------------------------------------------------------ import
    def import_database(self, path) -> list[Problem]:
        """Initial import: replaces the whole content with the Word database."""
        parsed = word.read_database(path)
        if self.db.execute('SELECT 1 FROM variantes LIMIT 1').fetchone():
            self.backup()
        with self.db:
            for table in ('images', 'variantes', 'questions', 'sections', 'meta'):
                self.db.execute(f'DELETE FROM {table}')
            self.db.execute('INSERT INTO meta VALUES (?, ?)', ('title', parsed.title))
            for pos, (key, title) in enumerate(parsed.sections):
                self.db.execute('INSERT OR REPLACE INTO sections VALUES (?, ?, ?)', (key, title, pos))
            for q in parsed.questions:
                qid = self._insert_question(q.section, q.linked, q.number)
                for v in q.variantes:
                    self._insert_variante(qid, v)
        return parsed.problems

    def _insert_question(self, section, linked, number):
        cur = self.db.execute('INSERT INTO questions (section, linked, number) VALUES (?, ?, ?)',
                              (section, '-'.join(map(str, linked)), number))
        return cur.lastrowid

    def _insert_variante(self, question_id, v):
        cur = self.db.execute(
            'INSERT INTO variantes (question_id, enonce, props, correct, year, uses, french) VALUES (?, ?, ?, ?, ?, ?, ?)',
            (question_id, v.enonce.text, json.dumps([p.text for p in v.props]), v.correct, v.year, v.uses, v.french))
        self._write_images(cur.lastrowid, v)
        v.id = cur.lastrowid
        return cur.lastrowid

    def _write_images(self, variante_id, v):
        self.db.execute('DELETE FROM images WHERE variante_id = ?', (variante_id,))
        for slot, element in enumerate([v.enonce, *v.props]):
            for pos, data in enumerate(element.images):
                self.db.execute('INSERT INTO images VALUES (?, ?, ?, ?)', (variante_id, slot, pos, data))

    def read_new_questions(self, path, today=None) -> list[Draft]:
        """Read a teacher's file into drafts to review; nothing is saved."""
        return word.read_new_questions(path, academic_year(today or date.today()))

    def add_drafts(self, drafts) -> list[str]:
        """Save the included drafts, all or nothing, after a backup. Returns the new identifiers."""
        drafts = [d for d in drafts if d.include]
        for d in drafts:
            if not d.variante.section:
                raise ValueError(f'Q{d.n} : choisir une section')
            if d.variante.correct not in list(LETTERS[:len(d.variante.props)]):
                raise ValueError(f'Q{d.n} : choisir la réponse correcte')
            if todo := self._empty_proposition(d.variante):
                raise ValueError(f'Q{d.n} : {todo}')
        self.backup()
        new_ids = []
        with self.db:
            for d in drafts:
                v = d.variante
                qid = self._find_question(d.target) if d.target else None
                if qid is None:
                    if d.target:
                        self._refuse_typed_title(d.target)
                    number = self._parse_number(d.target) if d.target else self.next_number(v.section, v.linked)
                    qid = self._insert_question(v.section, v.linked, number)
                new_ids.append(self._insert_variante(qid, v))
        by_id = {v.id: v.identifier for v in self.all_variantes()}
        return [by_id[i] for i in new_ids]

    def create(self, v: Variante) -> int:
        """Save a Variante typed by hand and return its id. It joins the Question that already has its number, if any."""
        if not v.section:
            raise ValueError('Choisir une section')
        if len(v.linked) == 1:  # would be named like a question of that chapter
            raise ValueError('Indiquer au moins deux chapitres liés, ou aucun')
        if not v.number or v.number < 1:
            raise ValueError('Le numéro de la question doit être un entier supérieur à 0')
        if not v.enonce.text.strip() and not v.enonce.images:
            raise ValueError('Remplir l’énoncé ou ajouter une image')
        if todo := self._empty_proposition(v):
            raise ValueError(todo[0].upper() + todo[1:])
        if v.correct not in list(LETTERS[:len(v.props)]):
            raise ValueError('Choisir la réponse correcte')
        with self.db:
            qid = self._find_question(v.question)
            if qid is None:
                self._refuse_typed_title(v.question)
                qid = self._insert_question(v.section, v.linked, v.number)
            return self._insert_variante(qid, v)

    def variante_count(self, v: Variante) -> int:
        """How many Variantes the Question that v would join already has (0: v would be a new Question)."""
        return self.db.execute('SELECT COUNT(*) FROM variantes WHERE question_id = ?',
                               (self._find_question(v.question),)).fetchone()[0]

    @staticmethod
    def _empty_proposition(v):
        """What to do about the first empty Proposition, or None. All may be empty: they are in the image."""
        empty = [letter for letter, p in zip(LETTERS, v.props) if not p.text.strip()]
        if empty and not (v.has_image and len(empty) == len(v.props)):
            return f'remplir la proposition {empty[0]}' + (' ou la supprimer' if empty[0] > 'D' else '')

    def add_image(self, enonce: Element, data: bytes):
        """Put a PNG/JPEG after the other images of an Énoncé; saved with its Variante."""
        word.check_image(data)
        enonce.images.append(data)

    def update(self, v: Variante):
        """Save an existing Variante. A new title is kept as typed and changes no other Variante; it moves this one
        to the Section it starts with, if any. A new title or the loss of an image is saved after a backup."""
        renamed = False
        if v.title is not None:
            title = v.title.strip()
            if not title:
                raise ValueError('Remplir l’intitulé')
            variantes = self.all_variantes()
            current = next(other for other in variantes if other.id == v.id)
            renamed = title != current.identifier
            if renamed and any(other.identifier.casefold() == title.casefold() for other in variantes if other.id != v.id):
                raise ValueError(f'L’intitulé {title} existe déjà')
        if todo := self._empty_proposition(v):
            raise ValueError(todo[0].upper() + todo[1:])
        # an imported Variante may have no Réponse correcte, but one that has it cannot lose it
        had_correct, = self.db.execute('SELECT correct FROM variantes WHERE id = ?', (v.id,)).fetchone()
        if had_correct and not v.correct:
            raise ValueError('Choisir la réponse correcte')
        stored = Counter(data for data, in self.db.execute('SELECT data FROM images WHERE variante_id = ?', (v.id,)))
        if renamed or stored - Counter(i for e in [v.enonce, *v.props] for i in e.images):
            self.backup()
        with self.db:
            if renamed:
                self.db.execute('UPDATE variantes SET title=?, section=? WHERE id=?',
                                (title, self._section_of(title) or current.section, v.id))
            self.db.execute('UPDATE variantes SET enonce=?, props=?, correct=?, year=?, uses=?, french=? WHERE id=?',
                            (v.enonce.text, json.dumps([p.text for p in v.props]), v.correct, v.year, v.uses,
                             v.french, v.id))
            self._write_images(v.id, v)

    def _section_of(self, title):
        """The Section a title starts with (Ch3_Q12 -> 3, Ch6-7_Q1 -> Mix), or None."""
        m = re.match(r'(?:Ch(\d+(?:-\d+)*)|Mix)(?![^\W_]|-)', title, re.I)
        if not m:
            return None
        chapter = m.group(1)
        if not chapter or '-' in chapter:
            return 'Mix'
        chapter = str(int(chapter))
        return chapter if 1 <= int(chapter) <= 10 or chapter in dict(self.sections()) else None

    def _typed_titles(self):
        return [title for title, in self.db.execute('SELECT title FROM variantes WHERE title IS NOT NULL')]

    def _refuse_typed_title(self, identifier):
        if identifier.casefold() in [title.casefold() for title in self._typed_titles()]:
            raise ValueError(f'L’intitulé {identifier} existe déjà')

    def delete(self, v: Variante):
        """Remove a Variante; its Question goes too when it was the last one."""
        with self.db:
            qid = self.db.execute('SELECT question_id FROM variantes WHERE id = ?', (v.id,)).fetchone()[0]
            self.db.execute('DELETE FROM images WHERE variante_id = ?', (v.id,))
            self.db.execute('DELETE FROM variantes WHERE id = ?', (v.id,))
            self.db.execute('DELETE FROM questions WHERE id = ? AND NOT EXISTS '
                            '(SELECT 1 FROM variantes WHERE question_id = ?)', (qid, qid))

    def _questions(self):
        for qid, section, linked, number in self.db.execute('SELECT id, section, linked, number FROM questions'):
            yield qid, Variante(section=section, linked=tuple(int(c) for c in linked.split('-') if c), number=number)

    def _find_question(self, identifier):
        """A Question whose Variantes all have a typed title no longer goes by its own name."""
        named = {qid for qid, in self.db.execute('SELECT question_id FROM variantes WHERE title IS NULL')}
        return next((qid for qid, q in self._questions() if qid in named and q.question == identifier), None)

    @staticmethod
    def _parse_number(identifier):
        return int(identifier.rsplit('_Q', 1)[1])

    def next_number(self, section, linked=()) -> int:
        same = [q.number for _, q in self._questions() if q.section == section and q.linked == tuple(linked)]
        name = re.compile(re.escape(Variante(section=section, linked=tuple(linked), number='').question) + r'(\d+)[a-z]?', re.I)
        same += [int(m.group(1)) for m in map(name.fullmatch, self._typed_titles()) if m]
        return max(same, default=0) + 1

    def backup(self):
        """Copy the database to backups/banque-<timestamp>.sqlite next to it."""
        folder = self.db_path.parent / 'backups'
        folder.mkdir(exist_ok=True)
        target = sqlite3.connect(folder / f'banque-{datetime.now():%Y%m%d-%H%M%S-%f}.sqlite')
        with target:
            self.db.backup(target)
        target.close()

    # ------------------------------------------------------------ read
    def all_variantes(self) -> list[Variante]:
        """Every Variante in document order: Section order, then Question, then Variante creation order. Those moved
        by their title come last in their Section; one renamed inside a Question comes after the others."""
        rows = self.db.execute("""
            SELECT v.id, q.id, q.section, q.linked, q.number, v.enonce, v.props, v.correct, v.year, v.uses, v.french,
                   v.title, v.section
            FROM variantes v JOIN questions q ON q.id = v.question_id
            ORDER BY q.id, v.id""").fetchall()
        images = {}
        for vid, slot, data in self.db.execute('SELECT variante_id, slot, data FROM images ORDER BY variante_id, slot, pos'):
            images.setdefault((vid, slot), []).append(data)
        counts = {}
        for r in rows:
            counts[r[1]] = counts.get(r[1], 0) + 1
        typed = {title.casefold() for title in self._typed_titles()}
        free = {}  # next letter of each Question; a typed title keeps its place, so the other letters don't move
        ranked = []
        for vid, qid, section, linked, number, enonce, props, correct, year, uses, french, title, moved_to in rows:
            v = Variante(
                id=vid, section=moved_to or section, linked=tuple(int(c) for c in linked.split('-') if c), number=number,
                title=title,
                enonce=Element(enonce, images.get((vid, 0), [])),
                props=[Element(t, images.get((vid, i + 1), [])) for i, t in enumerate(json.loads(props))],
                correct=correct, year=year, uses=uses, french=french)
            if title is None and (counts[qid] > 1 or v.question.casefold() in typed):
                while (v.question + LETTERS[free.get(qid, 0)]).casefold() in typed:
                    free[qid] = free.get(qid, 0) + 1
                v.letter = LETTERS[free.get(qid, 0)].lower()
            free[qid] = free.get(qid, 0) + 1
            moved = v.section != section
            ranked.append(((section_rank(v.section), moved, qid, title is not None), v))
        return [v for _, v in sorted(ranked, key=lambda r: r[0])]  # stable: keeps the Variante order

    def search(self, text='', section=None, year=None, uses='', unused=False, has_image=False,
               identifier='') -> list[Variante]:
        """All criteria combine (AND); text matches are case-insensitive. Empty criteria are ignored."""
        # shortcut: filters in Python over the whole bank, fine for a few thousand Variantes.
        def keep(v):
            content = ' '.join([v.enonce.text, *(p.text for p in v.props)]).casefold()
            return ((not text or text.casefold() in content)
                    and (not section or v.section == section)
                    and (not year or v.year == year)
                    and (not uses or uses.casefold() in v.uses.casefold())
                    and (not unused or not v.uses.strip())
                    and (not has_image or v.has_image)
                    and (not identifier or v.identifier.casefold().startswith(identifier.casefold())))
        return [v for v in self.all_variantes() if keep(v)]

    def sections(self) -> list[tuple[str, str]]:
        """Sections with a heading in the imported database, plus any Section holding questions without one
        (title ''). Chapters in numeric order, then Mix."""
        titles = dict(self.db.execute('SELECT key, title FROM sections'))
        for (key,) in self.db.execute('SELECT DISTINCT COALESCE(v.section, q.section) FROM variantes v '
                                      'JOIN questions q ON q.id = v.question_id'):
            titles.setdefault(key, '')
        return sorted(titles.items(), key=lambda kv: section_rank(kv[0]))

    # ------------------------------------------------------------ export
    def export(self, path):
        title = (self.db.execute("SELECT value FROM meta WHERE key = 'title'").fetchone() or [''])[0]
        word.write_database(path, title, self.sections(), self.all_variantes())


def academic_year(today):
    """September to August: 18/12/2026 -> '2026-2027'."""
    start = today.year if today.month >= 9 else today.year - 1
    return f'{start}-{start + 1}'


def section_rank(key):
    return (1, 0) if key == 'Mix' else (0, int(key))
