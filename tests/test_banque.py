from copy import deepcopy
from datetime import date
from pathlib import Path

import docx
import pytest

from quizz_automation.banque import Banque, copy_bank, count_variantes, retire_bank
from quizz_automation.model import Element, Variante

SAMPLES = Path(__file__).resolve().parent.parent / 'samples'
DATABASE = SAMPLES / 'current_database.docx'


@pytest.fixture
def banque(tmp_path):
    return Banque(tmp_path / 'banque.sqlite')


@pytest.fixture
def imported(banque):
    banque.import_database(DATABASE)
    return banque


def ids(variantes):
    return [v.identifier for v in variantes]


def test_initial_import_keeps_every_variante_in_document_order(imported):
    assert ids(imported.search()) == [
        'Ch1_Q1a', 'Ch1_Q1b', 'Ch1_Q1c', 'Ch1_Q2a', 'Ch1_Q2b', 'Ch1_Q3', 'Ch1_Q4',
        'Ch2_Q1a', 'Ch2_Q1b', 'Ch2_Q2', 'Ch2_Q3',
        'Ch6_Q26', 'Ch6_Q30', 'Mix_Q1', 'Mix_Q2', 'Ch6-7-9_Q1a', 'Ch6-7-9_Q1b',
    ]


def find(banque, identifier):
    return next(v for v in banque.search() if v.identifier == identifier)


def test_initial_import_keeps_the_fields_of_a_variante(imported):
    v = find(imported, 'Ch1_Q1c')
    assert v.enonce.text == 'Texte de la question'
    assert [p.text for p in v.props] == ['Réponse A', 'Réponse B', 'Réponse C', 'Réponse D']
    assert (v.correct, v.french, v.year, v.uses) == ('A', 'Yes', '2021-2022', 'Exam (08/2022)')


def test_initial_import_keeps_every_use_on_its_own_line(imported):
    assert find(imported, 'Mix_Q1').uses == 'Exam (01/2021)\nExam R (08/2023)'


def test_images_always_belong_to_the_enonce_even_when_they_sit_in_a_proposition(imported):
    v = find(imported, 'Ch2_Q3')
    assert len(v.enonce.images) == 1 and v.enonce.images[0][:4] == b'\x89PNG'
    assert [p.images for p in v.props] == [[], [], [], []]
    assert v.props[3].text == 'Réponse D'
    assert v.has_image and not find(imported, 'Ch2_Q2').has_image


def test_initial_import_reports_inconsistencies(banque):
    problems = banque.import_database(DATABASE)
    assert [(p.identifier, p.message) for p in problems] == [
        ('Ch1_Q2b', 'Année manquante'),
        ('Ch1_Q5', 'L’identifiant Ch1_Q5 est rangé sous la question Ch1_Q4'),
    ]


def test_each_problem_points_to_the_stored_variante(banque):
    problems = banque.import_database(DATABASE)
    by_id = {v.id: v.identifier for v in banque.search()}
    assert [by_id[p.variante_id] for p in problems] == ['Ch1_Q2b', 'Ch1_Q4']


def without_ids(variantes):
    for v in variantes:
        v.id = None
    return variantes


def test_export_then_reimport_gives_back_the_same_bank(imported, tmp_path):
    exported = tmp_path / 'export.docx'
    imported.export(exported)

    again = Banque(tmp_path / 'again.sqlite')
    problems = again.import_database(exported)
    assert [(p.identifier, p.message) for p in problems] == [('Ch1_Q2b', 'Année manquante')]
    assert without_ids(again.search()) == without_ids(imported.search())
    assert again.sections() == imported.sections()


def test_sections_come_from_the_headings_of_the_database(imported):
    assert imported.sections() == [('1', 'Notions, débats, approches & méthodes'), ('2', 'Histoire et biologie'),
                                   ('Mix', 'Additional mixed questions')]


NEW_QUESTIONS = SAMPLES / 'adding_a_new_question.docx'
TODAY = date(2026, 12, 18)


def test_new_questions_file_gives_one_draft_per_question_with_its_section(banque):
    drafts = banque.read_new_questions(NEW_QUESTIONS, today=TODAY)
    assert [d.n for d in drafts] == list(range(1, 21))
    assert [d.variante.section for d in drafts] == [str(c) for c in range(1, 11) for _ in (0, 1)]


def test_draft_takes_the_bold_proposition_as_correct_answer(banque):
    drafts = banque.read_new_questions(NEW_QUESTIONS, today=TODAY)
    assert [d.variante.correct for d in drafts][:8] == ['A', 'A', 'C', 'A', 'D', 'A', None, 'A']
    assert [p.text for p in drafts[0].variante.props] == ['Réponse A', 'Réponse B', 'Réponse C', 'Réponse D']
    assert drafts[0].variante.enonce.text == 'Texte de la question'
    assert drafts[0].flags == [] and drafts[0].target is None


def test_draft_whose_text_starts_with_an_identifier_targets_that_question(banque):
    q7 = banque.read_new_questions(NEW_QUESTIONS, today=TODAY)[6]
    assert q7.target == 'Ch4_Q33'
    assert q7.variante.enonce.text == 'Texte de la question'
    assert q7.flags == ['Pas d’étiquette de chapitre : rattachée à Ch4_Q33', 'Pas de réponse en gras']


@pytest.mark.parametrize('today, year', [(date(2026, 12, 18), '2026-2027'), (date(2027, 3, 1), '2026-2027'),
                                         (date(2027, 9, 1), '2027-2028')])
def test_draft_year_defaults_to_the_current_academic_year(banque, today, year):
    assert banque.read_new_questions(NEW_QUESTIONS, today=today)[0].variante.year == year


def drafts_of(banque, *numbers):
    drafts = banque.read_new_questions(NEW_QUESTIONS, today=TODAY)
    return [drafts[n - 1] for n in numbers]


def test_new_question_gets_the_next_free_number_in_its_section(imported):
    assert imported.add_drafts(drafts_of(imported, 1, 2)) == ['Ch1_Q5', 'Ch1_Q6']
    assert ids(imported.search())[:9] == ['Ch1_Q1a', 'Ch1_Q1b', 'Ch1_Q1c', 'Ch1_Q2a', 'Ch1_Q2b', 'Ch1_Q3', 'Ch1_Q4',
                                         'Ch1_Q5', 'Ch1_Q6']
    added = find(imported, 'Ch1_Q5')
    assert (added.correct, added.year, added.enonce.text) == ('A', '2026-2027', 'Texte de la question')


def test_attaching_a_second_variante_letters_both(imported):
    [draft] = drafts_of(imported, 1)
    draft.target = 'Ch1_Q3'
    assert imported.add_drafts([draft]) == ['Ch1_Q3b']
    assert [i for i in ids(imported.search()) if i.startswith('Ch1_Q3')] == ['Ch1_Q3a', 'Ch1_Q3b']


def test_target_question_that_does_not_exist_yet_is_created_with_that_number(imported):
    [q7] = drafts_of(imported, 7)
    q7.variante.correct = 'B'
    assert imported.add_drafts([q7]) == ['Ch4_Q33']


def test_drafts_not_included_are_skipped(imported):
    first, second = drafts_of(imported, 1, 2)
    first.include = False
    assert imported.add_drafts([first, second]) == ['Ch1_Q5']


def test_a_draft_without_correct_answer_or_section_blocks_the_whole_import(imported):
    before = ids(imported.search())
    ok, q7 = drafts_of(imported, 1, 7)
    with pytest.raises(ValueError, match='Q7'):
        imported.add_drafts([ok, q7])
    ok.variante.section = None
    with pytest.raises(ValueError, match='Q1'):
        imported.add_drafts([ok])
    assert ids(imported.search()) == before


def test_database_is_backed_up_before_drafts_are_added(imported, tmp_path):
    imported.add_drafts(drafts_of(imported, 1))
    backups = list((tmp_path / 'backups').glob('banque-*.sqlite'))
    assert len(backups) == 1
    assert 'Ch1_Q5' not in ids(Banque(backups[0]).search())


@pytest.mark.parametrize('criteria, expected', [
    (dict(section='2'), ['Ch2_Q1a', 'Ch2_Q1b', 'Ch2_Q2', 'Ch2_Q3']),
    (dict(year='2022-2023'), ['Mix_Q1', 'Mix_Q2']),
    (dict(unused=True), ['Ch1_Q1b', 'Ch1_Q2b', 'Ch1_Q3', 'Ch2_Q2', 'Ch6_Q30', 'Ch6-7-9_Q1a', 'Ch6-7-9_Q1b']),
    (dict(section='1', unused=True), ['Ch1_Q1b', 'Ch1_Q2b', 'Ch1_Q3']),
    (dict(has_image=True), ['Ch1_Q4', 'Ch2_Q3', 'Ch6_Q26', 'Ch6_Q30']),
    (dict(identifier='ch2_q1'), ['Ch2_Q1a', 'Ch2_Q1b']),
    (dict(uses='exam r'), ['Ch6_Q26', 'Mix_Q1', 'Mix_Q2']),
    (dict(section='Mix', year='2020-2021'), ['Ch6_Q26', 'Ch6-7-9_Q1a', 'Ch6-7-9_Q1b']),
])
def test_search_combines_criteria(imported, criteria, expected):
    assert ids(imported.search(**criteria)) == expected


def test_search_finds_text_in_the_enonce_and_propositions(imported):
    [draft] = drafts_of(imported, 1)
    draft.variante.enonce.text = 'Qu’est-ce que la plasticité cérébrale ?'
    draft.variante.props[2].text = 'Le stade des opérations formelles'
    imported.add_drafts([draft])
    assert ids(imported.search(text='PLASTICITÉ')) == ['Ch1_Q5']
    assert ids(imported.search(text='opérations formelles')) == ['Ch1_Q5']


def test_initial_import_over_existing_data_makes_a_backup_first(imported, tmp_path):
    imported.import_database(DATABASE)
    assert len(list((tmp_path / 'backups').glob('*.sqlite'))) == 1


def test_editing_a_variante_saves_its_fields(imported):
    v = find(imported, 'Ch2_Q2')
    v.uses = 'Exam (01/2027)'
    v.correct = 'D'
    v.props[0].text = 'Nouvelle proposition'
    imported.update(v)
    saved = find(imported, 'Ch2_Q2')
    assert (saved.uses, saved.correct, saved.props[0].text) == ('Exam (01/2027)', 'D', 'Nouvelle proposition')


def test_editing_keeps_the_images(imported):
    v = find(imported, 'Ch2_Q3')
    v.year = '2026-2027'
    imported.update(v)
    assert len(find(imported, 'Ch2_Q3').enonce.images) == 1


def test_added_image_comes_last_and_only_on_that_variante(imported, tmp_path):
    png = find(imported, 'Ch1_Q4').enonce.images[0]
    v = find(imported, 'Ch1_Q1b')
    imported.add_image(v.enonce, png)
    assert not find(imported, 'Ch1_Q1b').has_image  # nothing is saved before update
    imported.update(v)
    assert find(imported, 'Ch1_Q1b').enonce.images == [png]
    assert not find(imported, 'Ch1_Q1a').has_image
    assert not (tmp_path / 'backups').exists()
    v = find(imported, 'Ch2_Q3')
    old = list(v.enonce.images)
    imported.add_image(v.enonce, png)
    imported.update(v)
    assert find(imported, 'Ch2_Q3').enonce.images == [*old, png]
    imported.export(tmp_path / 'export.docx')
    again = Banque(tmp_path / 'again.sqlite')
    again.import_database(tmp_path / 'export.docx')
    assert find(again, 'Ch2_Q3').enonce.images == [*old, png]


def test_removing_an_image_is_saved_after_a_backup(imported, tmp_path):
    v = find(imported, 'Ch2_Q3')
    v.enonce.images.clear()
    imported.update(v)
    assert not find(imported, 'Ch2_Q3').has_image
    [backup] = (tmp_path / 'backups').glob('*.sqlite')
    assert find(Banque(backup), 'Ch2_Q3').has_image


@pytest.mark.parametrize('data', [b'', b'GIF89a' + bytes(20), b'RIFF0000WEBPVP8 ', b'\x89PNG\r\n\x1a\n', b'<svg/>'])
def test_unsupported_image_is_refused(imported, data):
    v = find(imported, 'Ch1_Q3')
    with pytest.raises(ValueError, match='PNG et JPEG'):
        imported.add_image(v.enonce, data)
    assert v.enonce.images == []


def test_jpeg_without_jfif_header_is_accepted_and_exported(imported, tmp_path):
    # smallest JPEG structure python-docx reads: size (SOF0), start of scan, end of image; no JFIF/Exif segment
    jpeg = bytes.fromhex('ffd8' 'ffc0000b080010001001011100' 'ffda0008010100003f00' '00' 'ffd9')
    v = find(imported, 'Ch1_Q1b')
    imported.add_image(v.enonce, jpeg)
    imported.update(v)
    imported.export(tmp_path / 'export.docx')
    again = Banque(tmp_path / 'again.sqlite')
    again.import_database(tmp_path / 'export.docx')
    image, = find(again, 'Ch1_Q1b').enonce.images
    assert image[6:10] == b'JFIF' and image.endswith(jpeg[2:])


def with_extra(v, *texts):
    v.props += [Element(t) for t in texts]
    return v


def test_added_propositions_are_saved_and_exported(imported, tmp_path):
    v = with_extra(find(imported, 'Ch1_Q1b'), 'Réponse E', 'Réponse F')
    v.correct = 'F'
    imported.update(v)
    saved = find(imported, 'Ch1_Q1b')
    assert [p.text for p in saved.props][4:] == ['Réponse E', 'Réponse F'] and saved.correct == 'F'
    assert len(find(imported, 'Ch1_Q1a').props) == 4
    assert ids(imported.search(text='Réponse F')) == ['Ch1_Q1b']
    imported.export(tmp_path / 'export.docx')
    row = next(r for t in docx.Document(tmp_path / 'export.docx').tables for r in t.rows
               if r.cells[1].text.startswith('Ch1_Q1b'))
    assert [(p.text, bool(p.runs[0].bold)) for p in row.cells[1].paragraphs][-3:] == [
        ('D) Réponse D', False), ('E) Réponse E', False), ('F) Réponse F', True)]
    assert row.cells[2].text == 'F'
    again = Banque(tmp_path / 'again.sqlite')
    again.import_database(tmp_path / 'export.docx')
    assert without_ids(again.search()) == without_ids(imported.search())


@pytest.mark.parametrize('correct, after', [('A', 'A'), ('E', None), ('G', 'F'), (None, None)])
def test_removing_a_proposition_moves_the_next_ones_up(imported, correct, after):
    v = with_extra(find(imported, 'Ch1_Q3'), 'e', 'f', 'g')
    v.correct = correct
    v.remove_proposition(4)
    assert [p.text for p in v.props][4:] == ['f', 'g']
    assert v.correct == after


def test_losing_the_correct_answer_is_refused(imported):
    v = with_extra(find(imported, 'Ch1_Q3'), 'e')
    v.correct = 'E'
    imported.update(v)
    v.remove_proposition(4)
    with pytest.raises(ValueError, match='réponse correcte'):
        imported.update(v)
    assert find(imported, 'Ch1_Q3').correct == 'E'


def test_empty_added_proposition_is_refused_unless_all_are_in_the_image(imported):
    with pytest.raises(ValueError, match='proposition E'):
        imported.update(with_extra(find(imported, 'Ch1_Q3'), ' '))
    imported.update(with_extra(find(imported, 'Ch1_Q4'), ''))
    assert len(find(imported, 'Ch1_Q4').props) == 5


def test_draft_with_an_added_proposition(imported):
    [d] = drafts_of(imported, 1)
    with_extra(d.variante, '')
    with pytest.raises(ValueError, match='Q1 : remplir la proposition E'):
        imported.add_drafts([d])
    d.variante.props[4].text = 'e'
    d.variante.correct = 'E'
    [identifier] = imported.add_drafts([d])
    assert find(imported, identifier).correct == 'E'


def rename(banque, old, new):
    v = find(banque, old)
    v.title = new
    banque.update(v)


def test_renaming_changes_only_that_variante(imported, tmp_path):
    before = {v.id: v.identifier for v in imported.search()}
    rename(imported, 'Ch1_Q1b', ' Ch1_Q9b ')
    after = {v.id: v.identifier for v in imported.search()}
    assert {before[i]: after[i] for i in before if after[i] != before[i]} == {'Ch1_Q1b': 'Ch1_Q9b'}
    assert len(list((tmp_path / 'backups').glob('*.sqlite'))) == 1


def test_typed_title_is_free_and_never_changes_by_itself(imported):
    rename(imported, 'Ch1_Q1c', 'Piaget, à revoir')
    imported.delete(find(imported, 'Ch1_Q1a'))
    assert ids(imported.search(section='1'))[:2] == ['Ch1_Q1a', 'Piaget, à revoir']


@pytest.mark.parametrize('title, section', [
    ('Ch3_Q12', '3'), ('ch3_Q12', '3'), ('Mix_Q8', 'Mix'), ('Ch6-7_Q1', 'Mix'), ('Ch99_Q1', '1'), ('Chat', '1')])
def test_title_moves_the_variante_to_the_section_it_names(imported, tmp_path, title, section):
    rename(imported, 'Ch1_Q3', title)
    assert find(imported, title).section == section
    assert section in dict(imported.sections())
    imported.export(tmp_path / 'export.docx')
    [names] = [[c.text for c in t.columns[0].cells] for t in docx.Document(tmp_path / 'export.docx').tables
               if title in [c.text for c in t.columns[0].cells]]
    assert names[-1] == title or section == '1'


def test_title_without_chapter_stays_in_the_current_section(imported):
    rename(imported, 'Ch1_Q3', 'Ch3_Q12')
    rename(imported, 'Ch3_Q12', 'Piaget')
    assert find(imported, 'Piaget').section == '3'


@pytest.mark.parametrize('title, message', [('Ch1_Q4', 'existe déjà'), ('ch1_q2A', 'existe déjà'), (' ', 'intitulé')])
def test_taken_or_empty_title_is_refused(imported, title, message):
    before = imported.search()
    with pytest.raises(ValueError, match=message):
        rename(imported, 'Ch1_Q3', title)
    assert imported.search() == before


def test_new_questions_take_typed_titles_into_account(imported):
    rename(imported, 'Ch1_Q3', 'Ch3_Q12')
    assert imported.next_number('3') == 13
    with pytest.raises(ValueError, match='Ch3_Q12 existe déjà'):
        imported.create(typed(section='3', number=12))
    [d] = drafts_of(imported, 1)
    d.target = 'Ch3_Q12'
    with pytest.raises(ValueError, match='Ch3_Q12 existe déjà'):
        imported.add_drafts([d])
    imported.create(typed(number=3))  # the old name is free again
    assert ids(imported.search()).count('Ch1_Q3') == 1


def test_automatic_letters_skip_typed_titles(imported):
    rename(imported, 'Ch1_Q3', 'Ch1_Q2c')
    imported.create(typed(number=2))
    names = ids(imported.search())
    assert 'Ch1_Q2d' in names and len(set(names)) == len(names)


def test_database_from_before_typed_titles_still_opens(imported):
    before = imported.search()
    for column in ('title', 'section'):
        imported.db.execute(f'ALTER TABLE variantes DROP COLUMN {column}')
    imported.db.commit()
    assert Banque(imported.db_path).search() == before


def typed(**changes):
    return Variante(**{**dict(section='1', number=50, enonce=Element('Énoncé'), correct='B', year='2026-2027',
                              uses='Quiz', props=[Element(t) for t in 'wxyz']), **changes})


def test_created_question_is_saved_with_its_fields(imported):
    v = typed()
    assert imported.variante_count(v) == 0
    created_id = imported.create(v)
    created = find(imported, 'Ch1_Q50')
    assert created.id == created_id
    assert (created.enonce.text, [p.text for p in created.props], created.correct, created.year, created.uses) == (
        'Énoncé', list('wxyz'), 'B', '2026-2027', 'Quiz')
    assert imported.next_number('1') == 51


def test_creating_with_a_number_already_taken_adds_a_variante(imported):
    imported.create(typed())
    assert imported.variante_count(typed()) == 1
    imported.create(typed(enonce=Element('Autre')))
    assert find(imported, 'Ch1_Q50a').enonce.text == 'Énoncé'
    assert find(imported, 'Ch1_Q50b').enonce.text == 'Autre'


def test_created_mix_question_is_named_after_its_linked_chapters(imported):
    imported.create(typed(section='Mix', linked=(6, 7)))
    assert find(imported, 'Ch6-7_Q50').section == 'Mix'


@pytest.mark.parametrize('changes', [
    dict(section=None), dict(number=0), dict(section='Mix', linked=(6,)), dict(enonce=Element(' ')),
    dict(props=[Element(t) for t in ('w', 'x', '', 'z')]), dict(props=[Element() for _ in range(4)]),
    dict(correct=None), dict(correct='E')])
def test_incomplete_question_is_not_created(imported, changes):
    before = len(imported.all_variantes())
    with pytest.raises(ValueError):
        imported.create(typed(**changes))
    assert len(imported.all_variantes()) == before


def test_question_with_its_propositions_in_the_image_can_be_created(imported):
    png = find(imported, 'Ch1_Q4').enonce.images[0]
    imported.create(typed(enonce=Element('', [png]), props=[Element() for _ in range(4)]))
    assert find(imported, 'Ch1_Q50').enonce.images == [png]


def test_deleting_a_variante_reletters_the_others(imported):
    imported.delete(find(imported, 'Ch1_Q1b'))
    assert [i for i in ids(imported.search()) if i.startswith('Ch1_Q1')] == ['Ch1_Q1a', 'Ch1_Q1b']
    assert find(imported, 'Ch1_Q1b').year == '2021-2022' and find(imported, 'Ch1_Q1b').correct == 'A'


def test_deleting_the_last_variante_removes_the_question(imported):
    imported.delete(find(imported, 'Ch1_Q3'))
    assert 'Ch1_Q3' not in ids(imported.search())
    imported.delete(find(imported, 'Ch2_Q2'))
    assert imported.add_drafts(drafts_of(imported, 3)) == ['Ch2_Q4']


def test_question_whose_propositions_are_in_its_image_keeps_all_its_text_as_enonce(imported):
    v = find(imported, 'Ch1_Q4')
    assert v.enonce.text.startswith('Texte de la question')
    assert len(v.enonce.images) == 1
    assert [p.text for p in v.props] == ['', '', '', '']
    assert v.correct == 'C'  # from the Corr column, as no Proposition is bold


def test_row_without_name_takes_its_question_from_the_identifier_in_its_text(imported):
    v = find(imported, 'Ch6_Q26')
    assert v.enonce.text.startswith('Dans l’image ci-dessous est présenté un ensemble d’éléments.')
    assert len(v.enonce.images) == 1
    assert [p.text for p in v.props] == ['la compréhension/l’extension', 'l’extension/la compréhension',
                                         'la transitivité/l’inclusion', 'l’inclusion/la transitivité']
    assert (v.correct, v.year, v.uses) == ('A', '2020-2021', 'Exam R (06/2021)\nExam R (06/2022)')


def test_empty_rows_and_repeated_headers_are_not_variantes(imported):
    v = find(imported, 'Ch6_Q30')
    assert [p.text for p in v.props] == ['réussite opératoire', 'intuition articulée', 'intuition simple',
                                         'réussite préopératoire']
    assert v.correct == 'A' and len(v.enonce.images) == 1


def test_question_added_to_a_chapter_without_heading_is_still_exported(imported, tmp_path):
    imported.add_drafts(drafts_of(imported, 5))  # chapter 3, absent from the sample's headings
    exported = tmp_path / 'export.docx'
    imported.export(exported)
    again = Banque(tmp_path / 'again.sqlite')
    again.import_database(exported)
    assert 'Ch3_Q1' in ids(again.search(section='3'))
    assert [key for key, _ in imported.sections()] == ['1', '2', '3', 'Mix']


def draft_from(banque, tmp_path, *lines, auto=()):
    """The draft read from one question; a line is a text or (text, bold); auto: lines lettered A) by Word itself."""
    d = docx.Document(DATABASE)
    num_pr = next(p._p.pPr.numPr for p in d.tables[0].cell(1, 1).paragraphs if p._p.pPr.numPr is not None)
    d.add_paragraph('Q1')
    d.add_paragraph('newQ chap 1')
    for line in lines:
        text, bold = line if isinstance(line, tuple) else (line, False)
        p = d.add_paragraph()
        letter = text[:3] if text[1:3] == ') ' else ''
        p.add_run(letter)  # the letter itself is not bold
        p.add_run(text[len(letter):]).bold = bold
        if text in auto:
            p._p.get_or_add_pPr().append(deepcopy(num_pr))
    d.save(tmp_path / 'new.docx')
    [draft] = banque.read_new_questions(tmp_path / 'new.docx', today=TODAY)
    return draft


@pytest.mark.parametrize('lines, auto, enonce, props, correct, flags', [
    (['Texte', 'suite', 'A) a', 'B) b', 'C) c', 'D) d', ('E) e', True)], '', 'Texte\nsuite', 'abcde', 'E', []),
    (['Texte', 'a', 'b', 'c', 'd', ('e', True)], 'abcde', 'Texte', 'abcde', 'E', []),
    (['Texte', 'a', 'b', 'c', ('d) d', True)], 'abc', 'Texte', 'abcd', 'D', []),
    (['Texte', 'A) a', ('B) b', True), 'suite', 'C) c', 'D) d'], '', 'Texte', ['a', 'b\nsuite', 'c', 'd'], 'B', []),
    (['Texte', ('A) a', True), 'B) b', 'D) d'], '', 'Texte', ['a', 'b', '', 'd'], 'A', ['Propositions vides : C']),
    (['Texte', ('A) a', True), 'B) b', 'C) c'], '', 'Texte', ['a', 'b', 'c', ''], 'A', ['Propositions vides : D']),
    (['Texte', 'a) x', 'b) y', 'Alors ?', 'A) a', 'B) b', 'C) c', ('D) d', True)], '',
     'Texte\na) x\nb) y\nAlors ?', 'abcd', 'D', []),
    (['Texte', 'a', ('b', True), 'c', 'D) d'], '', 'Texte', 'abcd', 'B', ['Propositions sans lettre : A, B, C']),
    (['Texte', ('A) a', True), 'B) b', 'C) c', 'D) d', 'D) e'], '', 'Texte', ['a', 'b', 'c', 'd\nD) e'], 'A',
     ['Lettre en double : D']),
    (['Texte\nA) a\nB) b\nC) c', ('D) d\nsuite', True)], '', 'Texte', ['a', 'b', 'c', 'd\nsuite'], 'D', []),
])
def test_propositions_are_read_from_their_letters(banque, tmp_path, lines, auto, enonce, props, correct, flags):
    d = draft_from(banque, tmp_path, *lines, auto=auto)
    assert d.variante.enonce.text == enonce
    assert [p.text for p in d.variante.props] == list(props)
    assert (d.variante.correct, d.flags) == (correct, flags)


def test_draft_with_a_missing_proposition_is_refused(imported, tmp_path):
    d = draft_from(imported, tmp_path, 'Texte', ('A) a', True), 'B) b', 'D) d')
    with pytest.raises(ValueError, match='Q1 : remplir la proposition C$'):
        imported.add_drafts([d])


def test_emptying_a_proposition_is_refused(imported):
    v = find(imported, 'Ch1_Q3')
    v.props[1].text = ' '
    with pytest.raises(ValueError, match='Remplir la proposition B$'):
        imported.update(v)


def test_letter_already_in_the_text_is_not_exported_twice(imported, tmp_path):
    v = find(imported, 'Ch1_Q3')
    v.props[3].text = 'd) Réponse D'
    imported.update(v)
    imported.export(tmp_path / 'export.docx')
    again = Banque(tmp_path / 'again.sqlite')
    again.import_database(tmp_path / 'export.docx')
    assert [p.text for p in find(again, 'Ch1_Q3').props] == ['Réponse A', 'Réponse B', 'Réponse C', 'Réponse D']


def test_bank_is_copied_with_its_backups_to_a_new_folder(imported, tmp_path):
    imported.backup()
    [backup] = (tmp_path / 'backups').iterdir()
    target = tmp_path / 'nouveau'
    target.mkdir()
    assert count_variantes(target) is None
    copy_bank(tmp_path, target)
    assert Banque(target / 'banque.sqlite').search() == imported.search()
    assert (target / 'backups' / backup.name).read_bytes() == backup.read_bytes()
    assert sorted(f.name for f in target.iterdir()) == ['backups', 'banque.sqlite']
    imported.db.close()
    retire_bank(tmp_path)
    assert count_variantes(tmp_path) is None and len(list(tmp_path.glob('banque-ancienne-*.sqlite'))) == 1


def test_copy_never_overwrites_a_bank(imported, tmp_path):
    target = tmp_path / 'autre'
    target.mkdir()
    Banque(target / 'banque.sqlite')
    with pytest.raises(ValueError, match='contient déjà une banque'):
        copy_bank(tmp_path, target)
    assert count_variantes(target) == 0


def test_unreadable_bank_is_reported(tmp_path):
    (tmp_path / 'banque.sqlite').write_bytes(b'pas une base' * 100)
    with pytest.raises(ValueError, match='lisible'):
        count_variantes(tmp_path)
