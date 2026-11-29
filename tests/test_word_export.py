import json
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

import pytest

from md2word import word_com


def test_word_unavailable_exports_only_pdf(tmp_path, monkeypatch):
    source = tmp_path / "_stage2.docx"
    source.touch()
    target = tmp_path / "成稿.docx"
    pdf = tmp_path / "成稿.pdf"
    monkeypatch.setattr(word_com.shutil, "which", lambda name: "soffice" if name == "soffice" else None)

    def run(command, **kwargs):
        if command[0] == "soffice":
            assert "--headless" in command and command[command.index("--convert-to") + 1] == "pdf"
            directory = Path(command[command.index("--outdir") + 1])
            (directory / "_stage2.pdf").write_bytes(b"%PDF-1.7")
            return SimpleNamespace(returncode=0, stderr="", stdout="")
        return SimpleNamespace(returncode=word_com._WORD_UNAVAILABLE, stderr="", stdout="")

    monkeypatch.setattr(word_com.subprocess, "run", run)
    assert word_com.export(source, target, pdf) is False
    assert pdf.is_file() and not target.exists()


def test_word_timeout_checks_process_creation_before_terminating(tmp_path, monkeypatch):
    api = pytest.importorskip("win32api")
    process = pytest.importorskip("win32process")
    event = pytest.importorskip("win32event")
    identity = tmp_path / "process.json"
    identity.write_text(json.dumps({"pid": 12345, "created": "本次启动时间"}), encoding="utf-8")
    handle = Mock()
    monkeypatch.setattr(api, "OpenProcess", Mock(return_value=handle))
    terminate = Mock()
    monkeypatch.setattr(api, "TerminateProcess", terminate)
    creation = Mock()
    monkeypatch.setattr(process, "GetProcessTimes", Mock(return_value={"CreationTime": creation}))
    monkeypatch.setattr(event, "WaitForSingleObject", Mock(side_effect=(event.WAIT_TIMEOUT, event.WAIT_OBJECT_0)))

    creation.isoformat.return_value = "另一个进程的时间"
    assert "已被复用" in word_com._terminate_owned(identity)
    terminate.assert_not_called()
    creation.isoformat.return_value = "本次启动时间"
    assert "已结束" in word_com._terminate_owned(identity)
    terminate.assert_called_once_with(handle, 1)
