from pathlib import Path

from excel_entry import fonts


def test_bundled_official_font_ships_with_app():
    """官方原版字体（STSong-Light = Adobe 宋体 Std L）随包内置，模板字体族名与之一致。"""
    path = fonts.bundled_font_path()
    assert path.is_file() and path.stat().st_size > 10_000_000
    assert path.name == "AdobeSongStd-Light.otf"
    assert fonts.FONT_FAMILY == "Adobe 宋体 Std L"


def test_ensure_bundled_font_installs_then_only_activates(tmp_path, monkeypatch):
    target_dir = tmp_path / "Fonts"
    registered = []
    monkeypatch.setattr(fonts, "_is_windows", lambda: True)
    monkeypatch.setattr(fonts, "user_fonts_directory", lambda: target_dir)
    monkeypatch.setattr(
        fonts, "_register_font",
        lambda target, rewrite=False: registered.append((Path(target), rewrite)) or False)

    assert fonts.ensure_bundled_font() == "installed"
    copied = target_dir / fonts.FONT_FILENAME
    assert copied.is_file() and copied.stat().st_size == fonts.bundled_font_path().stat().st_size
    assert registered == [(copied, True)]
    # 再次调用：文件已在，不重复复制/写注册表，只重新激活，返回 present
    assert fonts.ensure_bundled_font() == "present"
    assert registered[-1] == (copied, False)


def test_ensure_bundled_font_handles_missing_source_and_non_windows(tmp_path, monkeypatch):
    monkeypatch.setattr(fonts, "_is_windows", lambda: True)
    monkeypatch.setattr(fonts, "bundled_font_path", lambda: tmp_path / "missing.otf")
    assert fonts.ensure_bundled_font() == "missing"
    monkeypatch.setattr(fonts, "_is_windows", lambda: False)
    assert fonts.ensure_bundled_font() == "skipped"
