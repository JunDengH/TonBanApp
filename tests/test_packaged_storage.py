import sys
from pathlib import Path

from src.modules import data_manager


def test_packaged_data_survive_a_new_extraction_directory(tmp_path, monkeypatch):
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "user"))
    for launch in ("first", "second"):
        module_file = tmp_path / launch / "src" / "modules" / "data_manager.py"
        monkeypatch.setattr(data_manager, "__file__", str(module_file))
        manager = data_manager.DataManager()
        if launch == "first":
            manager.add_name("张三")
            report = Path(manager.get_output_dir()) / "report.txt"
            report.parent.mkdir(parents=True)
            report.write_text("saved", encoding="utf-8")
        else:
            assert manager.get_name_list() == ["张三"]
            assert (Path(manager.get_output_dir()) / "report.txt").read_text(encoding="utf-8") == "saved"
