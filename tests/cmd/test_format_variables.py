"""Regression tests for formatted variables in filenames and templates."""

import re

from service_ppt.cmd.cmd import DateTimeFormat, FormatObj
from service_ppt.cmd.cmdmgr import CommandManager


def test_filename_keeps_drive_and_expands_date():
    manager = CommandManager()
    manager.add_global_variables({}, {"datetime": DateTimeFormat(value="2026-02-08")})
    template = r"C:\Services\{datetime;%Y-%m%d}.pptx"

    assert manager.replace_format_vars(template) == r"C:\Services\2026-0208.pptx"


def test_new_and_legacy_formats_in_one_template():
    manager = CommandManager()
    manager.add_global_variables({}, {"date": DateTimeFormat(value="2026-02-08")})

    assert manager.replace_format_vars("{date;%#m/%#d} ({date:%Y})") == "2/8 (2026)"


def test_single_name_preserves_separators_in_format():
    pattern = FormatObj.build_format_pattern("verse")
    matches = re.findall(pattern, "{verse;%c:%v} {verse:%c:%v}")

    assert matches == [("verse", ";%c:%v"), ("verse", ":%c:%v")]
