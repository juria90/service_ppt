"""Tests for command_ui module.

These tests cover loading service definitions and editing commands in the UI.
"""

from collections.abc import Iterator
from pathlib import Path
from typing import TYPE_CHECKING

import pytest

if TYPE_CHECKING:
    import wx

    from service_ppt.command_ui import OpenFileUI, UIManager


@pytest.fixture
def sample_sdf_path():
    """Return the path to the sample service.sdf file."""
    # Get the tests directory
    tests_dir = Path(__file__).parent
    return tests_dir / "data" / "service.sdf"


@pytest.fixture
def uimgr(wx_app: "wx.App") -> "UIManager":
    """Create a UIManager instance for testing.

    :param wx_app: wx application instance (ensures wx is initialized)
    :returns: UIManager instance
    """
    # Import UIManager after wx is initialized
    from service_ppt.command_ui import UIManager

    return UIManager()


class TestUIManagerOpen:
    """Test UIManager.open() method."""

    def test_open_sample_service_sdf(self, uimgr: "UIManager", sample_sdf_path: Path) -> None:
        """Test opening the sample service.sdf file."""
        # Verify the sample file exists
        assert sample_sdf_path.exists(), f"Sample file not found: {sample_sdf_path}"

        # Initialize empty dir_dict
        dir_dict = {}

        # Open the file
        uimgr.open(str(sample_sdf_path), dir_dict)

        # Verify that command_ui_list is populated
        assert len(uimgr.command_ui_list) > 0, "command_ui_list should not be empty after opening file"

        # Verify the expected number of commands (based on the sample file)
        # The sample file has 13 command entries
        assert len(uimgr.command_ui_list) == 13, f"Expected 13 commands, got {len(uimgr.command_ui_list)}"

        # Verify that modified flag is set to False after opening
        assert not uimgr.get_modified(), "modified flag should be False after opening file"

        # Verify the first command is OpenFile
        first_ui = uimgr.command_ui_list[0]
        assert first_ui.__class__.__name__ == "OpenFileUI", f"First command should be OpenFileUI, got {first_ui.__class__.__name__}"
        assert first_ui.name == "New File", f"First command name should be 'New File', got '{first_ui.name}'"
        assert first_ui.command.enabled is True, "First command should be enabled"

        # Verify the last command is ExportSlides
        last_ui = uimgr.command_ui_list[-1]
        assert last_ui.__class__.__name__ == "ExportSlidesUI", f"Last command should be ExportSlidesUI, got {last_ui.__class__.__name__}"
        assert last_ui.name == "Export ending announcement to image files", "Last command name mismatch"

        # Verify uimgr is set on all UI objects
        for ui in uimgr.command_ui_list:
            assert ui.uimgr is uimgr, "Each UI object should have uimgr reference set"

    def test_open_sample_service_sdf_command_types(self, uimgr: "UIManager", sample_sdf_path: Path) -> None:
        """Test that all expected command types are loaded from sample file."""
        dir_dict = {}
        uimgr.open(str(sample_sdf_path), dir_dict)

        # Expected command types in order
        expected_types = [
            "OpenFileUI",
            "InsertSlidesUI",
            "DuplicateWithTextUI",
            "SetVariablesUI",
            "DuplicateWithTextUI",
            "GenerateBibleVerseUI",
            "DuplicateWithTextUI",
            "PopupMessageUI",
            "SaveFilesUI",
            "ExportSlidesUI",
            "ExportShapesUI",
            "ExportShapesUI",
            "ExportSlidesUI",
        ]

        assert len(uimgr.command_ui_list) == len(expected_types), "Command count mismatch"

        for i, (ui, expected_type) in enumerate(zip(uimgr.command_ui_list, expected_types, strict=True)):
            assert ui.__class__.__name__ == expected_type, (
                f"Command {i} type mismatch: expected {expected_type}, got {ui.__class__.__name__}"
            )

    def test_open_sample_service_sdf_command_data(self, uimgr: "UIManager", sample_sdf_path: Path) -> None:
        """Test that command data is correctly loaded from sample file."""
        dir_dict = {}
        uimgr.open(str(sample_sdf_path), dir_dict)

        # Test OpenFile command data
        open_file_ui = uimgr.command_ui_list[0]
        assert open_file_ui.command.filename == "", "OpenFile filename should be empty"
        # notes_filename has variable substitution applied, so it will be a full path
        assert open_file_ui.command.notes_filename.endswith("service-notes-template.txt"), (
            f"OpenFile notes_filename should end with 'service-notes-template.txt', got '{open_file_ui.command.notes_filename}'"
        )

        # Test InsertSlides command data
        insert_slides_ui = uimgr.command_ui_list[1]
        assert insert_slides_ui.command.enabled is True, "InsertSlides should be enabled"
        # filelist also has variable substitution applied
        assert any("Service-Template.pptx" in file for file in insert_slides_ui.command.filelist), (
            "InsertSlides filelist should contain Service-Template.pptx"
        )

        # Test GenerateBibleVerse command data
        bible_verse_ui = uimgr.command_ui_list[5]
        # bible_version1 in the file is "개역개정" (Korean), not "ESV"
        # bible_version2 is "ESV"
        assert bible_verse_ui.command.bible_version2 == "ESV", "Bible version2 should be ESV"
        assert bible_verse_ui.command.main_verses == "Genesis 1:1", "Main verses should be Genesis 1:1"
        assert bible_verse_ui.command.additional_verses == "Genesis 1:2", "Additional verses should be Genesis 1:2"

        # Test PopupMessage command data
        popup_ui = uimgr.command_ui_list[7]
        assert popup_ui.command.message == "Please check the slides before continue.", "Popup message mismatch"


@pytest.fixture
def settings_panel(wx_app: "wx.App") -> Iterator["wx.Panel"]:
    """Host command editors in a hidden frame."""
    import wx

    frame = wx.Frame(None)
    try:
        panel = wx.Panel(frame, size=(640, 480))
        panel.SetSizer(wx.BoxSizer(wx.VERTICAL))
        yield panel
    finally:
        frame.Destroy()


class TestPropertyGridEdits:
    """Check edits made without pressing Enter in the property editor."""

    @staticmethod
    def edit_notes(uimgr: "UIManager", panel: "wx.Panel") -> "OpenFileUI":
        from service_ppt.command_ui import OpenFileUI

        ui = OpenFileUI(uimgr, "Open")
        uimgr.activate(panel, ui)
        assert ui.ui.SelectProperty(ui.ui.GetProperty(ui.NOTES_FILE), True)
        ui.ui.GetEditorTextCtrl().SetValue("notes.txt")
        return ui

    def test_switch_commands_before_focus_changes(self, uimgr: "UIManager", settings_panel: "wx.Panel") -> None:
        from service_ppt.command_ui import OpenFileUI

        first = self.edit_notes(uimgr, settings_panel)
        second = OpenFileUI(uimgr, "Second")
        uimgr.activate(settings_panel, second)

        assert first.command.notes_filename == "notes.txt"
        assert uimgr.get_modified()
        assert second.ui is first.ui
        assert second.ui.GetPropertyValueAsString(second.NOTES_FILE) == ""
        uimgr.activate(settings_panel, first)
        assert first.ui.GetPropertyValueAsString(first.NOTES_FILE) == "notes.txt"

    def test_grid_focus_loss_updates_active_command(self, uimgr: "UIManager", settings_panel: "wx.Panel") -> None:
        import wx

        ui = self.edit_notes(uimgr, settings_panel)
        grid = ui.ui
        # Exercise the native focus handlers without moving desktop focus.
        for event_type, other in ((wx.wxEVT_SET_FOCUS, None), (wx.wxEVT_KILL_FOCUS, settings_panel)):
            event = wx.FocusEvent(event_type, grid.GetId())
            event.SetEventObject(grid)
            event.SetWindow(other)
            grid.GetEventHandler().ProcessEvent(event)

        assert ui.command.notes_filename == "notes.txt"
        assert uimgr.get_modified()

    def test_save_with_editor_still_active(self, uimgr: "UIManager", settings_panel: "wx.Panel", tmp_path: Path) -> None:
        from service_ppt.command_ui import UIManager

        ui = self.edit_notes(uimgr, settings_panel)
        uimgr.command_ui_list.append(ui)
        path = str(tmp_path / "edited.sdf")
        uimgr.save(path, {})

        loaded = UIManager()
        loaded.open(path, {})
        assert loaded.command_ui_list[0].command.notes_filename == "notes.txt"

    def test_find_text_marks_document_modified(self, uimgr: "UIManager", settings_panel: "wx.Panel") -> None:
        from service_ppt.command_ui import DuplicateWithTextUI

        ui = DuplicateWithTextUI(uimgr, "Replace")
        uimgr.activate(settings_panel, ui)
        assert not uimgr.check_modified()
        assert ui.ui.SelectProperty(ui.ui.GetProperty(ui.FIND_TEXT), True)
        ui.ui.GetEditorTextCtrl().SetValue("placeholder")
        assert uimgr.check_modified()
        assert ui.command.find_text == "placeholder"

    def test_dynamic_row_timer_does_not_follow_shared_grid(self, uimgr: "UIManager", settings_panel: "wx.Panel") -> None:
        from service_ppt.command_ui import InsertSlidesUI

        first = InsertSlidesUI(uimgr, "Insert")
        uimgr.activate(settings_panel, first)
        grid = first.ui
        assert grid.SelectProperty(grid.GetProperty(first.get_dynamic_label(0)), True)
        grid.GetEditorTextCtrl().SetValue("deck.pptx")
        grid.CommitChangesFromEditor()
        assert first.timer.IsRunning()

        uimgr.activate(settings_panel, InsertSlidesUI(uimgr, "Other"))
        assert first.command.filelist == ["deck.pptx"]
        assert not first.timer.IsRunning()

    def test_editing_export_range_preserves_cleanup_choice(self, uimgr: "UIManager", settings_panel: "wx.Panel") -> None:
        from service_ppt.cmd.cmd import ExportFlag
        from service_ppt.command_ui import ExportShapesUI, ExportSlidesUI

        for ui, flags in (
            (ExportSlidesUI(uimgr, "Slides"), ExportFlag.TRANSPARENT),
            (ExportSlidesUI(uimgr, "Opaque"), ExportFlag.CLEANUP_FILES),
            (ExportShapesUI(uimgr, "Shapes"), ExportFlag.NONE),
        ):
            ui.command.flags = flags
            uimgr.activate(settings_panel, ui)
            assert ui.ui.SelectProperty(ui.ui.GetProperty(ui.SLIDE_RANGE), True)
            ui.ui.GetEditorTextCtrl().SetValue("1")
            ui.ui.CommitChangesFromEditor()
            assert ui.command.slide_range == "1"
            assert ui.command.flags == flags
