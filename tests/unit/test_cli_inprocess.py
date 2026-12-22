import json

import pytest
from docx import Document

from conftest import body_text
from docform import __main__ as cli


def run_main(monkeypatch, *args):
    monkeypatch.setattr("sys.argv", ["docform", *map(str, args)])
    cli.main()


@pytest.fixture
def files(make_docx, tmp_path):
    tpl = make_docx(["Hello {{ name }}"])
    data = tmp_path / "data.json"
    data.write_text(json.dumps({"name": "World"}), encoding="utf-8")
    return tpl, data, tmp_path / "out.docx"


def test_main_renders_and_reports(monkeypatch, capsys, files):
    tpl, data, out = files
    run_main(monkeypatch, tpl, data, out)
    assert body_text(Document(str(out))) == ["Hello World"]
    printed = capsys.readouterr().out
    assert "successfully generated" in printed
    assert "Exiting program!" in printed


def test_main_quiet_prints_nothing(monkeypatch, capsys, files):
    tpl, data, out = files
    run_main(monkeypatch, tpl, data, out, "-q")
    assert capsys.readouterr().out == ""


def test_main_unsafe_uses_plain_environment(monkeypatch, make_docx, tmp_path):
    tpl = make_docx(["{{ 2 + 3 }}"])
    data = tmp_path / "d.json"
    data.write_text("{}", encoding="utf-8")
    out = tmp_path / "o.docx"
    run_main(monkeypatch, tpl, data, out, "-q", "--unsafe")
    assert body_text(Document(str(out))) == ["5"]


def test_help_exits_cleanly(monkeypatch):
    with pytest.raises(SystemExit) as info:
        run_main(monkeypatch, "-h")
    assert info.value.code in (0, None)


def test_missing_arguments_raise_runtime_error(monkeypatch):
    with pytest.raises(RuntimeError, match="Correct usage"):
        run_main(monkeypatch)


@pytest.mark.parametrize("which", ["template", "json"])
def test_invalid_input_path_exits_with_error(monkeypatch, capsys, files, which):
    tpl, data, out = files
    args = [tpl, data, out, "-q"]
    args[0 if which == "template" else 1] = out.parent / "missing.docx"
    with pytest.raises(SystemExit) as info:
        run_main(monkeypatch, *args)
    assert info.value.code == 1
    assert "not valid" in capsys.readouterr().err


def test_output_must_be_docx(monkeypatch, capsys, files):
    tpl, data, out = files
    with pytest.raises(SystemExit):
        run_main(monkeypatch, tpl, data, out.with_suffix(".txt"), "-q")
    assert "not valid" in capsys.readouterr().err


def test_existing_output_asks_and_overwrites_on_y(monkeypatch, files):
    tpl, data, out = files
    out.write_bytes(b"old")
    monkeypatch.setattr("builtins.input", lambda msg: "y")
    run_main(monkeypatch, tpl, data, out, "-q")
    assert body_text(Document(str(out))) == ["Hello World"]


def test_existing_output_refused_on_n(monkeypatch, capsys, files):
    tpl, data, out = files
    out.write_bytes(b"old")
    monkeypatch.setattr("builtins.input", lambda msg: "n")
    with pytest.raises(SystemExit) as info:
        run_main(monkeypatch, tpl, data, out, "-q")
    assert info.value.code == 1
    assert "already exists" in capsys.readouterr().err
    assert out.read_bytes() == b"old"


def test_overwrite_flag_skips_the_question(monkeypatch, files):
    tpl, data, out = files
    out.write_bytes(b"old")

    def no_input(msg):
        raise AssertionError("should not ask")

    monkeypatch.setattr("builtins.input", no_input)
    run_main(monkeypatch, tpl, data, out, "-o", "-q")
    assert body_text(Document(str(out))) == ["Hello World"]


def test_json_with_a_bom_is_read(tmp_path):
    path = tmp_path / "bom.json"
    path.write_bytes(b"\xef\xbb\xbf" + json.dumps({"a": "é"}).encode("utf-8"))
    assert cli.get_json_data(str(path)) == {"a": "é"}


def test_json_syntax_error_names_the_line(tmp_path, capsys):
    path = tmp_path / "bad.json"
    path.write_text('{"a": 1,\n "b": }', encoding="utf-8")
    with pytest.raises(RuntimeError, match="Failed to get json data"):
        cli.get_json_data(str(path))
    assert "line 2" in capsys.readouterr().out


def test_json_not_utf8_is_reported(tmp_path, capsys):
    path = tmp_path / "latin.json"
    path.write_bytes(b'{"a": "\xe9"}')
    with pytest.raises(RuntimeError, match="Failed to get json data"):
        cli.get_json_data(str(path))
    assert "not UTF-8" in capsys.readouterr().out


def test_template_errors_become_runtime_errors(monkeypatch, make_docx, tmp_path, capsys):
    tpl = make_docx(["{% if %}"])
    data = tmp_path / "d.json"
    data.write_text("{}", encoding="utf-8")
    with pytest.raises(SystemExit) as info:
        run_main(monkeypatch, tpl, data, tmp_path / "o.docx", "-q")
    assert info.value.code == 1
    assert "Error:" in capsys.readouterr().err


def test_save_failure_is_reported(monkeypatch, capsys, files):
    tpl, data, out = files
    bad = out.parent / "no_such_dir" / "o.docx"
    with pytest.raises(SystemExit) as info:
        run_main(monkeypatch, tpl, data, bad, "-q")
    assert info.value.code == 1
    assert "Could not save file" in capsys.readouterr().out
