"""
Same Questions mode

Every student gets every question in the bank. What differs between sets is the
order of the questions and the order of each question's A-D options, so copying a
neighbour's letters does not work.

build_same_question_sets returns a Set Map: for each set, the questions in printed
order, with the bank's option letters in printed slot order and the letter that is
correct in that set. Options that only make sense in place ("All of the above",
"Both A and B") are held in their slots so they keep their meaning.
"""

import math
import random
import re
from dataclasses import dataclass
from itertools import permutations
from typing import Dict, FrozenSet, List, Optional, Tuple

import pandas as pd

from excel_handler import SET_LABEL_RE, FullQuestion, FullQuestionBank, set_label


SET_MAP_SHEET = "Set_Map"

LETTERS = "ABCD"

# Only checked up to here; a bank of more questions never has too few orders.
MAX_FACTORIAL_CHECK = 10

# Option texts (normalised) that refer to the other options and so must not move.
REFERENCE_PHRASES = (
    "all of the above", "all the above", "none of the above", "none of these",
    "all of these", "both of the above", "neither of the above",
)

# An option names other options only when it is nothing but letters and these words
# ("Both A and B", "Only C is correct"), so "A dog and a cat" does not count.
_CONNECTIVES = frozenset((
    "both", "only", "neither", "nor", "and", "or", "option", "options",
    "answer", "answers", "is", "are", "correct", "true",
))


def _names_other_options(text: str) -> bool:
    tokens = re.findall(r"[a-z0-9]+", text.lower())
    return (any(t in "abcd" and len(t) == 1 for t in tokens)
            and all((len(t) == 1 and t in "abcd") or t in _CONNECTIVES for t in tokens))


@dataclass(frozen=True)
class SetPosition:
    question_no: int   # bank Question Number at this position
    slots: str         # bank's original letter printed in slots A-D, e.g. "CABD"
    answer: str        # this set's correct letter at this position


# "S-01" -> positions 1..n in order
SetMap = Dict[str, List[SetPosition]]


def _normalise(text) -> str:
    """Lower case, punctuation (except &) removed, spaces collapsed."""
    text = re.sub(r"[^a-z0-9& ]", " ", str(text).lower())
    return " ".join(text.split())


def fixed_slots(q: FullQuestion) -> FrozenSet[int]:
    """
    The slots (0-3) whose option must stay where it is. If any option names a letter
    ("both A and B"), every slot is fixed; otherwise just the options such as
    "All of the above".
    """
    options = [_normalise(o) for o in (q.option_a, q.option_b, q.option_c, q.option_d)]
    if any(_names_other_options(o) for o in options):
        return frozenset(range(4))
    return frozenset(
        slot for slot, text in enumerate(options)
        if any(re.search(rf"\b{phrase}\b", text) for phrase in REFERENCE_PHRASES)
    )


def held_in_place(bank: FullQuestionBank) -> List[int]:
    """Question numbers of the questions that have any fixed slot."""
    return [q.question_no for q in bank.get_all() if fixed_slots(q)]


def _rotation_plan(questions: List[FullQuestion], fixed: Dict[int, FrozenSet[int]],
                   rng: random.Random) -> Dict[int, List[int]]:
    """
    For the next block of four sets, the slot each freely movable question's answer takes
    in each of them.

    The questions are dealt starting offsets 0-3 in turn, so every set in the block gets
    floor(n/4) of every slot, and each question steps through all four slots over the
    block. A random relabelling of the slots per block keeps blocks from looking alike.
    """
    free = [q for q in questions if not fixed[q.question_no]]
    rng.shuffle(free)
    relabel = rng.sample(range(4), 4)
    return {
        q.question_no: [relabel[(i + step) % 4] for step in range(4)]
        for i, q in enumerate(free)
    }


def _target_letters(questions: List[FullQuestion], fixed: Dict[int, FrozenSet[int]],
                    plan: Dict[int, List[int]], step: int,
                    across: Dict[int, List[int]], rng: random.Random) -> Dict[int, int]:
    """
    Choose the slot (0-3) the correct option goes to for each question number in one set.

    Freely movable questions follow the block's rotation plan. A question whose correct
    option is in a fixed slot keeps it. A question with only some slots held takes the
    allowed slot it has used least across the sets, ties going to the slot this set has
    used least, then at random. across[question_no][slot] is updated in place.
    """
    targets, counts = {}, [0] * 4
    partly_held = []
    for q in questions:
        current = LETTERS.index(q.answer.strip().upper())
        if q.question_no in plan:
            targets[q.question_no] = plan[q.question_no][step]
        elif current in fixed[q.question_no]:
            targets[q.question_no] = current
        else:
            partly_held.append(q)
            continue
        counts[targets[q.question_no]] += 1

    rng.shuffle(partly_held)
    for q in partly_held:
        used = across[q.question_no]
        allowed = [s for s in range(4) if s not in fixed[q.question_no]]
        best = min((used[s], counts[s]) for s in allowed)
        slot = rng.choice([s for s in allowed if (used[s], counts[s]) == best])
        targets[q.question_no] = slot
        counts[slot] += 1
        used[slot] += 1
    return targets


def build_same_question_sets(bank: FullQuestionBank, num_sets: int,
                             seed: Optional[int] = None) -> SetMap:
    """
    Build the Set Map: num_sets sets, each holding every question exactly once.

    No two sets share a question order. Across the sets each question's correct answer
    is spread evenly over A-D (within a set too, as far as that allows), and each
    question's options are shuffled except the fixed ones.
    """
    questions = bank.get_all()
    n = len(questions)
    if n <= MAX_FACTORIAL_CHECK and num_sets > math.factorial(n):
        raise ValueError(
            f"A bank of {n} questions has only {math.factorial(n)} different orders; "
            f"asked for {num_sets} sets."
        )

    rng = random.Random(seed)
    fixed = {q.question_no: fixed_slots(q) for q in questions}
    across = {q.question_no: [0] * 4 for q in questions}
    used_orders = set()
    sets: SetMap = {}

    for number in range(1, num_sets + 1):
        order = questions[:]
        rng.shuffle(order)
        while tuple(q.question_no for q in order) in used_orders:
            rng.shuffle(order)
        used_orders.add(tuple(q.question_no for q in order))

        if (number - 1) % 4 == 0:
            plan = _rotation_plan(questions, fixed, rng)
        targets = _target_letters(questions, fixed, plan, (number - 1) % 4, across, rng)
        positions = []
        for q in order:
            current = LETTERS.index(q.answer.strip().upper())
            target = targets[q.question_no]
            # order[slot] is the bank slot whose option is printed in that slot.
            choices = [
                p for p in permutations(range(4))
                if p[target] == current and all(p[s] == s for s in fixed[q.question_no])
            ]
            chosen = rng.choice(choices)
            positions.append(SetPosition(
                question_no=q.question_no,
                slots="".join(LETTERS[s] for s in chosen),
                answer=LETTERS[target],
            ))
        sets[set_label(number)] = positions

    return sets


def variant_papers(bank: FullQuestionBank,
                   set_map: SetMap) -> Tuple[FullQuestionBank, List[List[str]]]:
    """
    One FullQuestion per set per position, options in printed order and the answer
    the set's own letter, so the existing paper writer can print any set. Ids are
    f"{label}:{original_id}"; the matrix lists each set's ids in printed order.
    """
    by_no = {q.question_no: q for q in bank.get_all()}
    variants, matrix = [], []
    for label, positions in set_map.items():
        ids = []
        for p in positions:
            q = by_no[p.question_no]
            options = {"A": q.option_a, "B": q.option_b, "C": q.option_c, "D": q.option_d}
            a, b, c, d = (options[letter] for letter in p.slots)
            variant = FullQuestion(
                question_no=q.question_no, question_id=f"{label}:{q.question_id}",
                question_text=q.question_text, option_a=a, option_b=b, option_c=c,
                option_d=d, answer=p.answer, difficulty=q.difficulty,
            )
            variants.append(variant)
            ids.append(variant.question_id)
        matrix.append(ids)
    return FullQuestionBank(variants), matrix


def read_set_map(papers_path: str) -> Optional[SetMap]:
    """Read the Set_Map sheet back from a papers file; None if it has none."""
    try:
        raw = pd.read_excel(papers_path, sheet_name=SET_MAP_SHEET, header=None)
    except ValueError:
        return None   # no such sheet

    header_row = next(
        (i for i, row in raw.iterrows()
         if str(row[0]).strip() == "Set"
         and str(row[1]).strip() in ("Position", "Set Position")),   # old and new headers
        None,
    )
    if header_row is None:
        return None

    rows: Dict[str, List[Tuple[int, SetPosition]]] = {}
    for idx, row in raw.iloc[header_row + 1:].iterrows():
        sheet_row = idx + 1
        label = _cell_text(row[0])
        if not SET_LABEL_RE.match(label):
            continue   # blank rows and notes typed below the table
        try:
            position = _whole_number(row[1])
            question_no = _whole_number(row[2])
            slots = "".join(_cell_text(row[i]) for i in (3, 4, 5, 6))
            answer = _cell_text(row[7])
            if sorted(slots) != list("ABCD") or answer not in list("ABCD"):
                raise ValueError("option letters must be A-D")
        except ValueError as exc:
            raise ValueError(f"{SET_MAP_SHEET} row {sheet_row}: invalid data "
                             f"for set {label} ({exc})") from None
        rows.setdefault(label, []).append((position, SetPosition(question_no, slots, answer)))

    set_map: SetMap = {}
    for label, entries in rows.items():
        if sorted(p for p, _ in entries) != list(range(1, len(entries) + 1)):
            raise ValueError(f"{SET_MAP_SHEET}: positions for set {label} must be "
                             f"exactly 1 to {len(entries)}, each once")
        set_map[label] = [sp for _, sp in sorted(entries, key=lambda e: e[0])]
    if len({len(v) for v in set_map.values()}) > 1:
        raise ValueError(f"{SET_MAP_SHEET}: all sets must have the same number of questions")
    return set_map


def _cell_text(value) -> str:
    return "" if pd.isna(value) else str(value).strip()


def _whole_number(value) -> int:
    if pd.isna(value) or float(value) != int(float(value)):
        raise ValueError("expected a whole number")
    return int(float(value))
