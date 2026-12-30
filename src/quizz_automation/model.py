import re
from dataclasses import dataclass, field
from string import ascii_uppercase as LETTERS  # of the Propositions


@dataclass
class Element:
    """An Énoncé (text then zero or more images, PNG/JPEG bytes) or a Proposition (text only)."""
    text: str = ''
    images: list[bytes] = field(default_factory=list)


@dataclass
class Variante:
    section: str  # '1'..'10' or 'Mix'
    linked: tuple[int, ...] = ()  # Chapitres liés, Mix only
    number: int = 0
    letter: str = ''  # derived from the Question's Variante count
    enonce: Element = field(default_factory=Element)
    props: list[Element] = field(default_factory=lambda: [Element() for _ in range(4)])
    correct: str | None = None
    year: str = ''
    uses: str = ''
    french: str = ''  # meaning undecided: stored and exported unchanged
    id: int | None = None
    title: str | None = None  # Intitulé typed by hand, else the identifier is derived from the fields above

    @property
    def question(self):
        if self.title is not None:
            return re.sub(r'(?<=\d)[a-z]$', '', self.title)
        if self.section != 'Mix':
            prefix = f'Ch{self.section}'
        elif self.linked:
            prefix = 'Ch' + '-'.join(map(str, self.linked))
        else:
            prefix = 'Mix'
        return f'{prefix}_Q{self.number}'

    @property
    def identifier(self):
        return self.question + self.letter if self.title is None else self.title

    def remove_proposition(self, i):
        """The next Propositions move up one letter; the Réponse correcte follows its text, or is None if removed."""
        del self.props[i]
        if self.correct == LETTERS[i]:
            self.correct = None
        elif self.correct in list(LETTERS[i + 1:]):
            self.correct = LETTERS[LETTERS.index(self.correct) - 1]

    @property
    def has_image(self):
        return any(e.images for e in [self.enonce, *self.props])


@dataclass
class Problem:
    identifier: str  # as written in the document
    message: str
    variante: Variante | None = field(default=None, repr=False, compare=False)

    @property
    def variante_id(self):
        """Id of the stored Variante, once the import has saved it."""
        return self.variante.id if self.variante else None


@dataclass
class Draft:
    """A question read from a teacher's file, waiting for the assistant's review."""
    n: int  # its number in the teacher's file (Q7)
    variante: Variante
    target: str | None = None  # identifier of an existing Question to attach to, else a new Question
    flags: list[str] = field(default_factory=list)
    include: bool = True
