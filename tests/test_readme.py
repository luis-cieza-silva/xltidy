import html
import re
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).parent.parent
LANGUAGES = {
    "en": ("README.md", "january", "february", "table"),
    "es": ("README.es.md", "enero", "febrero", "tabla"),
}


def run(folder, code):
    (folder / "quickstart.py").write_text(code, "utf-8")
    done = subprocess.run(
        [sys.executable, "-X", "utf8", "quickstart.py"],
        cwd=folder,
        capture_output=True,
        encoding="utf-8",
    )
    assert done.returncode == 0, done.stderr
    return done.stdout


@pytest.mark.parametrize("language", LANGUAGES)
def test_the_code_of_the_readme(tmp_path, language):
    name, before, after, table = LANGUAGES[language]
    text = (ROOT / name).read_text("utf-8")
    images = re.findall(r"!\[.*?\]\((.*?)\)", text)
    assert len(images) == 3 and all((ROOT / image).is_file() for image in images)
    quickstart, fixed, template = re.findall(r"```python\n(.*?)```", text, re.S)
    first, second = (tmp_path / f"{month}_{table}.csv" for month in (before, after))

    output = run(tmp_path, quickstart)

    assert first.exists() and not second.exists()
    image = (ROOT / "assets" / f"message.{language}.svg").read_text("utf-8")
    shown = re.findall(r"<text [^>]*>(.*?)</text>", image)
    assert "\n".join(map(html.unescape, shown)) in output

    function = re.search(r"def .*?\n\n", quickstart, re.S)[0]
    run(tmp_path, quickstart.replace(function, f"{fixed}\n"))

    rows = [line.split(",") for line in second.read_text("utf-8").split()[:3]]
    for row in rows:
        assert f"| {' | '.join(row)} |" in text

    first.unlink()
    assert run(tmp_path, template) == ""
    assert first.exists()
