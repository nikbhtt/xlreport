from tests.conftest import BASIC
from xlreport.cli import main


def test_cli_build_check_and_errors(project, capsys):
    root, write = project
    spec = write(BASIC)
    out = root / "out" / "report.xlsx"
    assert main(["build", str(spec), "--out", str(out), "--as-of", "2026-12-01"]) == 0
    assert out.exists()
    assert main(["check", str(spec), "--param", "month=2026-10"]) == 0
    assert "By region: 1 rows" in capsys.readouterr().out
    assert main(["check", str(spec), "--param", "month"]) == 2
    assert main(["check", str(root / "missing.yml")]) == 2
    bad = write("sources: {sales: nope.csv}\nsheets: [{name: S, query: SELECT 1}]\n")
    assert main(["check", str(bad)]) == 2
    assert "file not found" in capsys.readouterr().err
