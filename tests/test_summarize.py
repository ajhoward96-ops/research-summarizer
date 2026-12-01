"""Tests run on the sample dataset - no network or API key needed."""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import summarize  # noqa: E402


def run(tmp_path, *extra):
    code = summarize.main(["--input", str(ROOT / "data/articles.csv"),
                           "--output", str(tmp_path), "--local-only", *extra])
    return code, json.loads((tmp_path / "summaries.json").read_text())


def test_every_article_is_summarized(tmp_path):
    code, data = run(tmp_path)
    assert code == 0
    assert len(data) == 4
    assert all(not s["error"] for s in data)


def test_structure_is_consistent(tmp_path):
    _, data = run(tmp_path)
    for s in data:
        assert s["title"] and s["main_idea"]
        assert len(s["supporting_points"]) == 3
        assert len(s["key_takeaways"]) == 2


def test_output_is_student_friendly(tmp_path):
    _, data = run(tmp_path)
    for s in data:
        assert not s["main_idea"].endswith("?")          # no headline questions
        assert s["title"] not in s["main_idea"]          # headline not glued to sentence
        for b in s["supporting_points"] + s["key_takeaways"]:
            assert len(b.split()) <= summarize.MAX_BULLET_WORDS + 1


def test_no_duplicate_bullets(tmp_path):
    _, data = run(tmp_path)
    for s in data:
        bullets = [s["main_idea"], *s["supporting_points"], *s["key_takeaways"]]
        assert len(bullets) == len(set(bullets))


def test_exports_created(tmp_path):
    run(tmp_path)
    for name in ("summaries.docx", "summaries.md", "summaries.json"):
        assert (tmp_path / name).stat().st_size > 0


def test_xlsx_input(tmp_path):
    code, data = summarize.main(["--input", str(ROOT / "data/articles.xlsx"),
                                 "--output", str(tmp_path), "--local-only"]), None
    assert code == 0


def test_bad_row_does_not_crash(tmp_path):
    csv_path = tmp_path / "bad.csv"
    csv_path.write_text("title,url,local_file\nMissing,https://x.invalid/a,texts/nope.txt\n")
    (tmp_path / "texts").mkdir()
    out = tmp_path / "out"
    code = summarize.main(["--input", str(csv_path), "--output", str(out), "--local-only"])
    data = json.loads((out / "summaries.json").read_text())
    assert code == 1 and data[0]["error"]


def test_redaction():
    text = "Contact jane.doe@school.edu or call (702) 555-0142 for details."
    red = summarize.redact(text)
    assert "jane.doe" not in red and "555-0142" not in red
