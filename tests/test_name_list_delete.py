from types import SimpleNamespace
from unittest.mock import Mock

import pytest
import customtkinter as ctk

from src.modules.data_manager import DataManager
from src.ui.name_list_tab import NameListTab


@pytest.fixture
def delete_page(tmp_path):
    manager = DataManager(config_path=tmp_path / "config.json")
    manager.add_name("张三", grade="22级", major="新闻", department="行政部")
    manager.add_name("李四", grade="24级", major="法学", department="义工部")
    manager.set_senior_assistants(["张三", "李四"])
    manager.set_long_term_leave_assistants(["张三", "李四"])
    return SimpleNamespace(
        data_mgr=manager,
        _editor_alive=Mock(return_value=False),
        _editor_refresh=Mock(),
        _editor_set_add_mode=Mock(),
        _after_name_data_changed=Mock(),
    )


@pytest.mark.parametrize("answer", [False, None])
def test_cancel_or_close_confirmation_keeps_saved_data(delete_page, monkeypatch, answer):
    manager = delete_page.data_mgr
    before = manager.config_path.read_bytes()
    confirmation = Mock(return_value=answer)
    monkeypatch.setattr("src.ui.name_list_tab.mb.askyesno", confirmation)

    NameListTab._delete_name(delete_page, "张三")

    assert manager.config_path.read_bytes() == before
    assert manager.get_name_list() == ["张三", "李四"]
    delete_page._after_name_data_changed.assert_not_called()
    _, message = confirmation.call_args.args
    assert "张三" in message
    assert confirmation.call_args.kwargs["default"] == "no"
    assert confirmation.call_args.kwargs["parent"] is delete_page


def test_confirm_deletes_only_target_and_persists_cleanup(delete_page, monkeypatch):
    monkeypatch.setattr("src.ui.name_list_tab.mb.askyesno", Mock(return_value=True))

    NameListTab._delete_name(delete_page, "张三")

    saved = DataManager(config_path=delete_page.data_mgr.config_path)
    assert saved.get_name_list() == ["李四"]
    assert saved.get_total_count() == 1
    assert saved.get_name_departments() == {"李四": "义工部"}
    assert saved.get_name_majors() == {"李四": "法学"}
    assert saved.get_name_grades() == {"李四": "24级"}
    assert saved.get_senior_assistants() == ["李四"]
    assert saved.get_long_term_leave_assistants() == ["李四"]
    delete_page._after_name_data_changed.assert_called_once_with("已删除助理 张三")


def test_delete_last_name_leaves_empty_persisted_roster(delete_page, monkeypatch):
    monkeypatch.setattr("src.ui.name_list_tab.mb.askyesno", Mock(return_value=True))
    NameListTab._delete_name(delete_page, "张三")
    NameListTab._delete_name(delete_page, "李四")

    saved = DataManager(config_path=delete_page.data_mgr.config_path)
    assert saved.get_name_list() == []
    assert saved.get_total_count() == 0
    assert saved.get_senior_assistants() == []
    assert saved.get_long_term_leave_assistants() == []


@pytest.mark.parametrize("selected", ["张三", "李四", None])
def test_delete_updates_open_editor(delete_page, monkeypatch, selected):
    dialog = object()
    confirmation = Mock(return_value=True)
    monkeypatch.setattr("src.ui.name_list_tab.mb.askyesno", confirmation)
    delete_page._editor_alive.return_value = True
    delete_page._editor_original = selected

    NameListTab._delete_name(delete_page, "张三", parent=dialog)

    delete_page._editor_refresh.assert_called_once_with(
        select=selected if selected != "张三" else None
    )
    assert delete_page._editor_set_add_mode.call_count == (1 if selected == "张三" else 0)
    assert confirmation.call_args.kwargs["parent"] is dialog


def test_missing_name_does_not_prompt_or_report_success(delete_page, monkeypatch):
    confirmation = Mock(return_value=True)
    monkeypatch.setattr("src.ui.name_list_tab.mb.askyesno", confirmation)

    NameListTab._delete_name(delete_page, "王五")

    confirmation.assert_not_called()
    delete_page._after_name_data_changed.assert_not_called()


def test_editor_delete_targets_saved_selection():
    page = SimpleNamespace(
        _editor_original="张三", _editor_dialog=object(), _delete_name=Mock()
    )

    NameListTab._editor_delete(page)

    page._delete_name.assert_called_once_with("张三", parent=page._editor_dialog)


def test_filtered_row_button_deletes_correct_name_and_refreshes_page(delete_page, monkeypatch):
    root = ctk.CTk()
    root.withdraw()
    changed = Mock()
    monkeypatch.setattr("src.ui.name_list_tab.mb.askyesno", Mock(side_effect=[False, True]))
    try:
        page = NameListTab(root, delete_page.data_mgr, on_name_list_changed=changed)
        page.search_var.set("李四")
        root.update_idletasks()
        row = page.names_frame.winfo_children()[0]
        button = next(child for child in row.winfo_children() if isinstance(child, ctk.CTkButton))

        button.invoke()
        assert delete_page.data_mgr.get_name_list() == ["张三", "李四"]
        changed.assert_not_called()

        button.invoke()
        assert delete_page.data_mgr.get_name_list() == ["张三"]
        assert page.total_value.cget("text") == "1 人"
        assert page.visible_value.cget("text") == "1 / 1 人"
        changed.assert_called_once_with()
    finally:
        root.destroy()
