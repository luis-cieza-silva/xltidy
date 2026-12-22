from xltidy.report import Report


def test_examples_without_weight_keep_their_order():
    report = Report()
    for number in range(7):
        report.fail("Wrong.", str(number))

    assert report.failures["Wrong."].count == 7
    assert report.failures["Wrong."].examples == ["0", "1", "2", "3", "4"]


def test_the_examples_with_more_weight_go_first():
    report = Report()
    for weight in (1, 5, 3, 9, 2, 7, 5):
        report.warn("Different.", str(weight), weight=weight)

    assert report.warnings["Different."].examples == ["9", "7", "5", "5", "3"]


def test_doubtful_warnings_go_first():
    report, other = Report(), Report()
    report.warn("Common.", "a")
    other.warn("Serious.", "b", is_doubtful=True)
    assert not report.has_doubts

    report.add(other)

    assert report.has_doubts
    assert list(report.warnings) == ["Serious.", "Common."]
