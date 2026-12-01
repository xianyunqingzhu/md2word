import json

import pytest

from md2word import timing


def test_timing_combines_child_steps_and_records_lf_json(tmp_path, monkeypatch, capsys):
    clock = iter((0, 1, 2, 3, 4, 6, 8, 10))
    monkeypatch.setattr(timing, "perf_counter", lambda: next(clock))
    with timing.collect("build") as result:
        with timing.step("检查"):
            for _ in range(2):
                with timing.step("截图", detail="2 页", combine=True):
                    pass
            timing.record_size(lambda: {"PDF 页数": 2})

    path = tmp_path / timing.TIMING_FILE
    result.write(path)
    data = json.loads(path.read_bytes())
    assert b"\r\n" not in path.read_bytes()
    assert data["total_seconds"] == 10
    assert data["size"]["PDF 页数"] == 2
    assert [(row["name"], row["depth"], row["seconds"]) for row in data["steps"]] == [
        ("检查", 0, 7), ("截图", 1, 3),
    ]
    result.show()
    assert "| 　截图（2 页） | 3.00 | 30.00% |" in capsys.readouterr().out


def test_timing_failures_warn_and_preserve_the_command_error(tmp_path, monkeypatch, capsys):
    def broken_clock():
        raise RuntimeError("模拟计时器故障")

    monkeypatch.setattr(timing, "perf_counter", broken_clock)
    with pytest.raises(ValueError, match="原始错误"):
        with timing.collect("build") as result:
            with timing.step("Pandoc 调用"):
                raise ValueError("原始错误")
    (tmp_path / timing.TIMING_FILE).mkdir()
    result.write(tmp_path / timing.TIMING_FILE)
    result.show()
    log = capsys.readouterr()
    assert log.err.count("模拟计时器故障") == 1
    assert "写入 耗时.json 失败" in log.err
    assert "整条命令总耗时" in log.out
