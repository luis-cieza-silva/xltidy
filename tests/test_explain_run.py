from dataclasses import replace

import pytest

from driftmend.check import Check, Finding, Guess, Kind, ScriptError, Verdict
from driftmend.explain_run import explain_check, explain_history, explain_run
from driftmend.outcome import BrokenExample, LastDelivery, Outcome, Run

from .test_human import draw

RENAMED = Finding(
    Kind.NAME,
    '"Product" is now "Products" (8 of 8 texts are the same).',
    (6, 7),
    is_clear=True,
)
DOUBT = Finding(Kind.CONTENT, '"Store" has other texts.', is_sure=False)
ERROR = ScriptError("KeyError", "['Product'] not in index", 6)
FAILS = Check(Verdict.AFFECTED, [RENAMED], ERROR, runs=11)
STOPPED = Run(
    2,
    Outcome.STOPPED,
    "february.xlsx",
    "table.csv",
    compared_with="january.xlsx",
    check=FAILS,
    folder=".driftmend/transform.py",
    last_delivery=LastDelivery("january.xlsx", "2026-12-30T10:00:00", 1),
)


def show(page, width=100):
    text = draw(lambda screen: screen.show_page(page), width)
    return "\n".join(line.rstrip() for line in text.split("\n"))


def test_a_stop_says_what_happened_and_what_to_do():
    assert (
        show(explain_run(STOPPED))
        == """
table.csv was not updated: in february.xlsx, \
the column "Product" is now called "Products".
  Where:    transform.py, lines 6 and 7

  Fix:      add --fix to the command

"""
    )


def test_a_wrong_table_can_be_accepted():
    moved = Finding(
        Kind.PLACE,
        '"Total" moved from B to C, and the script now takes "Store".',
        (7,),
    )
    run = replace(STOPPED, check=Check(Verdict.AFFECTED, [moved]), has_table=True)

    text = show(explain_run(run))

    assert (
        'in february.xlsx, "Total" moved from column B to C, and the script now takes '
        '"Store".'
    ) in " ".join(text.split())
    assert "Fix" not in text
    assert "  If the new table is right:\n  Review:   .driftmend/transform.py/" in text
    assert "  Approve:  drm accept transform.py" in text


def test_several_problems_have_a_number_and_what_is_sure_goes_first():
    check = Check(Verdict.AFFECTED, [DOUBT, RENAMED])

    text = show(explain_run(replace(STOPPED, check=check), "clean()", "etl.py"))

    assert "there are 2 problems with february.xlsx" in text
    assert '\n1. The column "Product" is now called "Products".\n  Where:  ' in text
    assert "\n\n  Fix:      df = df.rename(" in text
    assert '\n2. "Store" has other texts. It may not matter.' in text


def test_an_effect_that_repeats_the_cause_is_not_said():
    moved = Finding(Kind.PLACE, '"A" moved from B to C, and the script now takes "B".')
    effects = [
        Finding(Kind.TABLE, 'The table of the script has a new column "B".'),
        Finding(Kind.TABLE, 'The table of the script has a new column "C".'),
    ]

    page = explain_check(Check(Verdict.AFFECTED, [*effects, moved]), "t.py", "a.xlsx")

    assert "there are 2 problems" in page.answer
    assert '2. The new table has a new column "C".' in show(page)
    assert 'new column "B"' not in show(page)


def test_a_question_has_its_command():
    guess = Guess("Data", "Total", "B", "Total income", "B", "D")
    renamed = Finding(
        Kind.NAME,
        '"Total" is now "Total income". Check that it is the same data.',
        (6,),
    )
    check = Check(Verdict.AFFECTED, [renamed], ERROR)
    run = replace(STOPPED, check=check, guesses=[guess])

    text = show(explain_run(run))

    assert 'the column "Total" may now be called "Total income".' in text
    assert "  Fix:      drm confirm transform.py\n" in text
    assert "Careful: the old name is now in column D." in text
    assert "Use the fix only if it is the same data." in text

    text = show(explain_run(run, "clean()", "etl.py"))

    assert '  Fix:      df = df.rename(columns={"Total income": "Total"})\n' in text
    assert "drm" not in text
    assert "Use the fix only if it is the same data." in text


def test_the_error_of_python_is_only_said_if_the_cause_is_not_known():
    unknown = replace(STOPPED, check=Check(Verdict.AFFECTED, [], ERROR))

    text = show(explain_run(unknown, "clean()", "etl.py"))

    assert "table.csv was not updated: clean() fails with february.xlsx" in text
    assert "  Where:    etl.py, line 6\n  Error:    KeyError: ['Product']" in text
    assert "KeyError" not in show(explain_run(STOPPED))


def test_a_repair_only_says_what_changed():
    run = replace(
        STOPPED,
        outcome=Outcome.REPAIRED,
        rows=8,
        changed=["transform.py", "transform_forms.py"],
    )

    text = show(explain_run(run))

    assert "Script repaired, and table.csv was updated: 8 rows of february.xlsx" in text
    assert 'What changed\n  The column "Product" is now called "Products".' in text
    assert "KeyError" not in text and "to review" not in text
    assert "drm undo transform.py" in text


@pytest.mark.parametrize(
    ("outcome", "answer"),
    [
        (Outcome.FIRST, "table.csv was updated: 1 row of a.xlsx"),
        (Outcome.DELIVERED, "table.csv was updated: 1 row of a.xlsx"),
        (Outcome.WITH_DOUBTS, "table.csv was updated, with doubts"),
        (Outcome.ACCEPTED, "Accepted, and table.csv was updated"),
        (Outcome.UNDONE, "transform.py is as it was before the repair"),
    ],
)
def test_every_outcome_has_its_answer(outcome, answer):
    run = Run(1, outcome, "a.xlsx", "table.csv", rows=1, changed=["transform.py"])

    assert explain_run(run).answer.startswith(answer)


def test_what_else_a_run_can_say():
    run = replace(
        STOPPED,
        broken=[BrokenExample(1, "2020.xlsx", ERROR)],
        earlier=2,
        first_earlier="2021.xlsx",
        left_out=[("2019.xlsx", "it has no table")],
        repair_problem="It has two sheets.",
        last_delivery=LastDelivery("a.xlsx", "2026-12-30", 3),
    )

    text = show(explain_run(run))

    for part in (
        "the script does not work with an earlier file any more",
        "2020.xlsx: line 6: KeyError",
        "The script made the table of 2 earlier files",
        "2019.xlsx: it has no table",
        "It was not repaired. It has two sheets.",
    ):
        assert part in text


def test_every_kind_of_finding_is_explained():
    for kind in Kind:
        finding = Finding(kind, "Something.")
        page = explain_check(Check(Verdict.AFFECTED, [finding]), "t.py", "a.xlsx")
        assert page.answer.startswith("t.py gives a wrong table: "), kind
        assert "something." in page.answer, kind
        assert all(part.lines for part in page.parts), kind


def test_check_says_the_answer_first():
    def answer(check):
        return explain_check(check, "t.py", "a.xlsx").answer

    assert answer(Check(Verdict.NOT_AFFECTED)) == "a.xlsx does not affect t.py"
    assert answer(FAILS) == (
        't.py fails: in a.xlsx, the column "Product" is now called "Products".'
    )
    assert answer(Check(Verdict.AFFECTED, [RENAMED])) == (
        "t.py gives a wrong table: in a.xlsx, the column "
        '"Product" is now called "Products".'
    )
    assert "t.py may give a wrong table: " in answer(Check(Verdict.NOT_SURE, [DOUBT]))
    page = explain_check(Check(Verdict.NOT_SURE, problem="No pandas."), "t.py", "a")
    assert "could not be checked" in page.answer
    assert "No pandas." in show(page)


def test_changes_without_effect_are_counted():
    check = Check(Verdict.NOT_AFFECTED, harmless=[f"change {n}" for n in range(11)])

    text = show(explain_check(check, "t.py", "a.xlsx"))

    assert "change 7" in text and "change 8" not in text
    assert "And 3 more." in text


def test_the_history():
    assert "no runs" in explain_history([]).answer
    record = {"number": 1, "when": "2026-12-30T10:11:12", "outcome": "stopped"}
    assert "1  2026-12-30 10:11  stopped" in explain_history([record]).lines[0]


def test_texts_of_the_file_cannot_control_the_terminal():
    finding = replace(RENAMED, text="[red]a[/red]\x1b[2J\nb")

    text = show(explain_run(replace(STOPPED, check=Check(Verdict.AFFECTED, [finding]))))

    assert "\x1b" not in text
    assert "[red]a[/red]\\x1b[2J b" in text


def explain_function(finding, **changes):
    run = replace(STOPPED, check=Check(Verdict.AFFECTED, [finding], ERROR), **changes)
    return show(explain_run(run, "clean()", "etl.py"), 40)


def test_the_line_to_add_is_never_cut():
    name = "Total sales of all the stores of the country"
    finding = Finding(Kind.NAME, f'"Sales" is now "{name}".', (6,), is_clear=True)

    text = explain_function(finding)

    assert f'  Fix:      df = df.rename(columns={{"{name}": "Sales"}})\n' in text


@pytest.mark.parametrize(
    ("shown", "written"),
    [
        ("Sales[space]", '"Sales "'),
        ("Net[2 spaces]sales", '"Net  sales"'),
        ("Net[line break]sales", r'"Net\nsales"'),
    ],
)
def test_the_line_to_add_has_the_characters_that_nobody_sees(shown, written):
    text = explain_function(Finding(Kind.NAME, f'"Sales" is now "{shown}".', (6,)))

    assert f'{{{written}: "Sales"}}' in text


@pytest.mark.parametrize(
    "text",
    [
        '"Sales" is now "Net[special space]sales".',
        '"Sales" is now "Sales" (they look the same, but some letters are saved in '
        "another way).",
    ],
)
def test_there_is_no_line_if_the_name_is_not_known(text):
    text = explain_function(Finding(Kind.NAME, text, (6,)))

    assert "rename" not in text
    assert "Fix" not in text


def test_a_table_that_does_not_exist_was_not_created(tmp_path):
    run = replace(STOPPED, out=str(tmp_path / "new.csv"), last_delivery=None)
    assert "new.csv was not created: " in explain_run(run).answer

    (tmp_path / "new.csv").touch()
    assert "new.csv was not updated: " in explain_run(run).answer


def test_a_table_that_can_be_right_is_not_called_wrong():
    finding = Finding(Kind.TABLE, "The table has a new column.")
    run = replace(STOPPED, check=Check(Verdict.AFFECTED, [finding]), has_table=True)

    text = show(explain_run(run, "clean()", "etl.py"))

    assert "table.csv was not updated: the table has a new column. Is the new" in text
    assert "wrong" not in text
    assert "  Approve:  result = result.accept()" in text


def test_from_python_the_repair_is_asked_for_in_python():
    text = show(explain_run(STOPPED, in_python=True))

    assert "  Fix:      add fix=True to drm.run" in text
    assert "--fix" not in text


def test_the_same_file_with_new_data():
    run = replace(STOPPED, file="sales.xlsx", compared_with="sales.xlsx")
    done = replace(run, outcome=Outcome.DELIVERED, check=None, rows=8)

    assert "table.csv was not updated: " in show(explain_run(run))
    assert "compared" not in show(explain_run(done))


def test_run_does_not_say_what_does_not_affect_the_script():
    check = replace(FAILS, harmless=['"Store" is gone: the script does not use it.'])

    assert "Store" not in show(explain_run(replace(STOPPED, check=check)))
    assert "Store" in show(explain_check(check, "t.py", "a.xlsx"))


def test_it_says_if_the_table_is_new():
    run = replace(STOPPED, outcome=Outcome.DELIVERED, check=None, rows=8)

    assert "table.csv was updated: 8 rows" in show(explain_run(run))
    new = replace(run, is_new_table=True)
    assert "table.csv was created: 8 rows" in show(explain_run(new))
