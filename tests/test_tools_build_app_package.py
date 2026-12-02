"""Offline tests for tools/build_app_package.py: the zip contents, the manifest's bot id, the PNG
writer, and the --bot-id / M365_BOT_CLIENT_ID handling. Everything is written under tmp_path."""
from __future__ import annotations

import json
import struct
import sys
import zlib
import zipfile

import pytest

from tools_helpers import load

pkg = load("tools/build_app_package.py", "tools_build_app_package")

BOT = "00000000-0000-0000-0000-0000000000c1"
OTHER_BOT = "00000000-0000-0000-0000-0000000000c2"


def _run(monkeypatch, *args):
    monkeypatch.setattr(sys, "argv", ["build_app_package.py", *args])
    return pkg.main()


def _png_chunks(data: bytes):
    """Yield (tag, body, crc_ok) for each chunk of a PNG byte string, after checking the signature."""
    assert data[:8] == b"\x89PNG\r\n\x1a\n"
    pos = 8
    while pos < len(data):
        (length,) = struct.unpack(">I", data[pos:pos + 4])
        tag = data[pos + 4:pos + 8]
        body = data[pos + 8:pos + 8 + length]
        (crc,) = struct.unpack(">I", data[pos + 8 + length:pos + 12 + length])
        yield tag, body, crc == (zlib.crc32(tag + body) & 0xFFFFFFFF)
        pos += 12 + length


def _decode_rgba(data: bytes):
    """Return (width, height, colour_type, rows) where rows are lists of RGBA tuples."""
    chunks = {tag: body for tag, body, _ in _png_chunks(data)}
    width, height, depth, ctype, _, _, _ = struct.unpack(">IIBBBBB", chunks[b"IHDR"])
    raw = zlib.decompress(chunks[b"IDAT"])
    stride = 1 + width * 4
    rows = []
    for y in range(height):
        line = raw[y * stride:(y + 1) * stride]
        assert line[0] == 0  # filter type None on every row
        pixels = [tuple(line[1 + x * 4:1 + x * 4 + 4]) for x in range(width)]
        rows.append(pixels)
    return width, height, ctype, depth, rows


@pytest.mark.parametrize("width,height", [(1, 1), (2, 3), (4, 1)])
def test_write_png_emits_a_decodable_rgba_image_with_valid_crcs(tmp_path, width, height):
    target = tmp_path / "x.png"
    pkg.write_png(target, width, height, lambda x, y: (x * 10, y * 20, 7, 255))
    data = target.read_bytes()
    assert all(ok for _, _, ok in _png_chunks(data))
    got_w, got_h, ctype, depth, rows = _decode_rgba(data)
    assert (got_w, got_h, ctype, depth) == (width, height, 6, 8)
    assert rows[height - 1][width - 1] == ((width - 1) * 10, (height - 1) * 20, 7, 255)


def test_write_png_header_and_end_chunk(tmp_path):
    target = tmp_path / "h.png"
    pkg.write_png(target, 5, 2, lambda x, y: (0, 0, 0, 0))
    tags = [tag for tag, _, _ in _png_chunks(target.read_bytes())]
    assert tags == [b"IHDR", b"IDAT", b"IEND"]


def test_package_contains_manifest_and_both_icons(tmp_path, monkeypatch):
    out = tmp_path / "pkg"
    assert _run(monkeypatch, "--bot-id", BOT, "--out", str(out)) == 0
    with zipfile.ZipFile(out / "fortisoar-lab-bot.zip") as zf:
        assert sorted(zf.namelist()) == ["icon-color.png", "icon-outline.png", "manifest.json"]
        manifest = json.loads(zf.read("manifest.json"))
        color = zf.read("icon-color.png")
        outline = zf.read("icon-outline.png")
    assert manifest["id"] == BOT
    assert manifest["bots"][0]["botId"] == BOT
    assert manifest["manifestVersion"] == "1.25"
    assert manifest["supportsChannelFeatures"] == "tier1"
    assert "supportedChannelTypes" not in manifest
    assert manifest["bots"][0]["scopes"] == ["personal", "team", "groupChat"]
    assert manifest["bots"][0]["isNotificationOnly"] is False
    assert manifest["icons"] == {"color": "icon-color.png", "outline": "icon-outline.png"}
    assert _decode_rgba(color)[:2] == (192, 192)
    assert _decode_rgba(outline)[:2] == (32, 32)


def test_icons_are_placeholders_with_a_transparent_outline_centre(tmp_path, monkeypatch):
    out = tmp_path / "pkg"
    _run(monkeypatch, "--bot-id", BOT, "--out", str(out))
    _, _, _, _, rows = _decode_rgba((out / "icon-outline.png").read_bytes())
    assert rows[16][16] == (0, 0, 0, 0)  # centre is transparent
    assert rows[0][0] == (255, 255, 255, 255)  # border is white


def test_bot_id_comes_from_the_environment_when_no_flag_is_given(tmp_path, monkeypatch):
    monkeypatch.setenv("M365_BOT_CLIENT_ID", BOT)
    out = tmp_path / "env"
    _run(monkeypatch, "--out", str(out))
    with zipfile.ZipFile(out / "fortisoar-lab-bot.zip") as zf:
        assert json.loads(zf.read("manifest.json"))["id"] == BOT


def test_flag_wins_over_the_environment(tmp_path, monkeypatch):
    monkeypatch.setenv("M365_BOT_CLIENT_ID", BOT)
    out = tmp_path / "flag"
    _run(monkeypatch, "--bot-id", OTHER_BOT, "--out", str(out))
    manifest = json.loads(zipfile.ZipFile(out / "fortisoar-lab-bot.zip").read("manifest.json"))
    assert manifest["id"] == OTHER_BOT


@pytest.mark.parametrize("argv_extra", [[], ["--bot-id", ""]])
def test_missing_bot_id_exits_with_a_hint(tmp_path, monkeypatch, argv_extra):
    monkeypatch.delenv("M365_BOT_CLIENT_ID", raising=False)
    with pytest.raises(SystemExit, match="pass --bot-id or set M365_BOT_CLIENT_ID"):
        _run(monkeypatch, *argv_extra, "--out", str(tmp_path / "none"))
    assert not (tmp_path / "none" / "fortisoar-lab-bot.zip").exists()


def test_out_is_required(monkeypatch, capsys):
    monkeypatch.setenv("M365_BOT_CLIENT_ID", BOT)
    with pytest.raises(SystemExit) as err:
        _run(monkeypatch)
    assert err.value.code == 2
    assert "--out" in capsys.readouterr().err


def test_rebuild_replaces_the_bot_id_without_mutating_the_template(tmp_path, monkeypatch):
    before = json.loads(json.dumps(pkg.MANIFEST))
    _run(monkeypatch, "--bot-id", BOT, "--out", str(tmp_path / "a"))
    _run(monkeypatch, "--bot-id", OTHER_BOT, "--out", str(tmp_path / "a"))
    manifest = json.loads(zipfile.ZipFile(tmp_path / "a" / "fortisoar-lab-bot.zip").read("manifest.json"))
    assert manifest["id"] == OTHER_BOT and manifest["bots"][0]["botId"] == OTHER_BOT
    assert pkg.MANIFEST == before
    assert pkg.MANIFEST["bots"][0]["botId"] is None
    assert "id" not in pkg.MANIFEST


def test_icon_flag_ships_the_given_colour_icon_instead_of_the_placeholder(tmp_path, monkeypatch):
    icon = tmp_path / "logo.png"
    pkg.write_png(icon, 192, 192, lambda x, y: (250, 5, 5, 255))
    out = tmp_path / "pkg"
    assert _run(monkeypatch, "--bot-id", BOT, "--out", str(out), "--icon", str(icon)) == 0
    with zipfile.ZipFile(out / "fortisoar-lab-bot.zip") as zf:
        assert zf.read("icon-color.png") == icon.read_bytes()


def test_icon_flag_rejects_an_icon_of_the_wrong_size(tmp_path, monkeypatch):
    icon = tmp_path / "tiny.png"
    pkg.write_png(icon, 80, 80, lambda x, y: (0, 0, 0, 255))
    with pytest.raises(SystemExit, match="192x192"):
        _run(monkeypatch, "--bot-id", BOT, "--out", str(tmp_path / "pkg"), "--icon", str(icon))
    assert not (tmp_path / "pkg" / "fortisoar-lab-bot.zip").exists()


def test_version_flag_lands_in_the_manifest(tmp_path, monkeypatch):
    out = tmp_path / "pkg"
    _run(monkeypatch, "--bot-id", BOT, "--out", str(out), "--version", "1.0.1")
    manifest = json.loads(zipfile.ZipFile(out / "fortisoar-lab-bot.zip").read("manifest.json"))
    assert manifest["version"] == "1.0.1"
    assert manifest["id"] == BOT
