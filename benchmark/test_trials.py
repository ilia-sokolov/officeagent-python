"""Self-tests of the evaluator, independent of any model or engine."""
import json
import shutil
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).parent))
import trials  # noqa: E402


@pytest.mark.parametrize("task", trials.TASKS)
def test_scoring(task, tmp_path):
    folder = tmp_path / "task"
    prompt = trials.prepare(task, "open", folder)
    assert "officeagent" not in prompt.lower()
    assert not all(trials.score(task, folder).values())
    outputs = trials.SAMPLES.parent / "outputs"
    if task == "payment":
        shutil.copy(outputs / "reviewed.docx", folder)
    elif task == "quotes":
        for path in outputs.glob("Q-*.docx"):
            shutil.copy(path, folder)
    else:
        # The chart guide output changes the whole presentation, so it must fail the slides check.
        shutil.copy(outputs / "quarterly-review-q4.pptx", folder / "updated.pptx")
        checks = trials.score(task, folder)
        assert checks["chart"] and checks["workbook"] and not checks["slides"]
        shutil.copy(outputs / "updated.pptx", folder)
    assert all(trials.score(task, folder).values())
    (folder / trials.TASKS[task][0][0]).write_bytes(b"changed")
    assert not all(trials.score(task, folder).values())


def test_unknown_is_excluded(tmp_path, capsys):
    log = tmp_path / "log.jsonl"
    log.write_text("\n".join(json.dumps(dict(agent="test", task="chart", condition="open", selected=value))
                             for value in (True, False, None)))
    trials.summarize(log)
    assert json.loads(capsys.readouterr().out)["selected"] == {"yes": 1, "observed": 2}
