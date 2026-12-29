"""全局测试隔离：所有测试的用户配置/缓存目录指向临时目录，绝不读写真实 %LOCALAPPDATA% 配置。"""
from __future__ import annotations

import os

import pytest


@pytest.fixture(autouse=True)
def isolate_user_data_dir(tmp_path_factory, monkeypatch):
    fake_local_appdata = tmp_path_factory.mktemp("isolated_local_appdata")
    fake_template_backup = tmp_path_factory.mktemp("isolated_template_backup")
    monkeypatch.setenv("LOCALAPPDATA", str(fake_local_appdata))
    monkeypatch.setenv("EXCEL_ENTRY_TEMPLATE_BACKUP_DIR", str(fake_template_backup))
    from excel_entry import runtime

    real_root = os.path.normcase(str(runtime.user_root()))
    assert real_root.startswith(os.path.normcase(str(fake_local_appdata))), "测试未正确隔离用户目录"
    yield
