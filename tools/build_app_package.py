#!/usr/bin/env python3
"""Build the Teams app package (manifest.json, two icons, one zip) for the bot.

The bot's Entra application (client) ID becomes the Teams app id and the bot id. It is
read from --bot-id or M365_BOT_CLIENT_ID; nothing is hard-coded. Write the output to a
directory outside the repository (for example a scratch folder that is git-ignored).

Manifest 1.25: the single readiness flag `supportsChannelFeatures: tier1` replaces
supportedChannelTypes, which the upload now rejects. Bot scopes are personal, team and
groupChat. The icons are generated placeholders: fine for an organisation-catalogue
upload, replace them before any real publish. Pass --icon with a 192x192 colour PNG
(the connector's images/small.png upscaled) to ship the real logo; --version sets the
manifest version for a re-upload.

Usage:
  M365_BOT_CLIENT_ID=<bot-client-id> python3 tools/build_app_package.py --out /path/outside/repo
  M365_BOT_CLIENT_ID=<bot-client-id> python3 tools/build_app_package.py --out /path/outside/repo \
      --icon /path/icon-color-192.png --version 1.0.1
"""
import argparse
import json
import os
import shutil
import struct
import sys
import zipfile
import zlib
from pathlib import Path

MANIFEST = {
    "$schema": "https://developer.microsoft.com/en-us/json-schemas/teams/v1.25/MicrosoftTeams.schema.json",
    "manifestVersion": "1.25",
    "version": "1.0.0",
    "developer": {
        "name": "FortiSOAR Lab",
        "websiteUrl": "https://fortisoar.example.com",
        "privacyUrl": "https://fortisoar.example.com/privacy",
        "termsOfUseUrl": "https://fortisoar.example.com/terms",
    },
    "name": {
        "short": "FortiSOAR Lab Bot",
        "full": "FortiSOAR lab bot (approval cards and manual input)",
    },
    "description": {
        "short": "FortiSOAR lab bot: approval cards and manual input in Teams.",
        "full": "Lab bot. Delivers FortiSOAR approval and manual-input cards into Teams and "
                "receives card clicks. Remove after the test window.",
    },
    "icons": {"color": "icon-color.png", "outline": "icon-outline.png"},
    "accentColor": "#152646",
    "bots": [{
        "botId": None,
        "scopes": ["personal", "team", "groupChat"],
        "supportsFiles": False,
        "isNotificationOnly": False,
    }],
    "supportsChannelFeatures": "tier1",
    "validDomains": [],
}


def write_png(path: Path, width: int, height: int, pixel_fn) -> None:
    def chunk(tag: bytes, data: bytes) -> bytes:
        body = tag + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body) & 0xFFFFFFFF)

    raw = bytearray()
    for y in range(height):
        raw.append(0)  # filter type 0
        for x in range(width):
            raw.extend(pixel_fn(x, y))
    header = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)  # 8-bit RGBA
    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header)
                     + chunk(b"IDAT", zlib.compress(bytes(raw))) + chunk(b"IEND", b""))


def png_size(path: Path) -> tuple[int, int]:
    """The image's (width, height) from its IHDR chunk - the header only, no pixel decoding."""
    header = path.read_bytes()[:33]
    if header[:8] != b"\x89PNG\r\n\x1a\n" or header[12:16] != b"IHDR":
        sys.exit(f"{path}: not a PNG")
    return struct.unpack(">II", header[16:24])


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--bot-id", default=os.environ.get("M365_BOT_CLIENT_ID", ""))
    parser.add_argument("--out", required=True, help="output directory, outside the repository")
    parser.add_argument("--icon", default="",
                        help="colour icon PNG to ship instead of the generated placeholder; must be 192x192")
    parser.add_argument("--version", default=MANIFEST["version"], help="manifest version of the package")
    args = parser.parse_args()
    if not args.bot_id:
        sys.exit("pass --bot-id or set M365_BOT_CLIENT_ID")

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    manifest = dict(MANIFEST, id=args.bot_id, version=args.version,
                    bots=[dict(MANIFEST["bots"][0], botId=args.bot_id)])
    (out / "manifest.json").write_text(json.dumps(manifest, indent=2) + "\n")
    if args.icon:
        icon = Path(args.icon)
        width, height = png_size(icon)
        if (width, height) != (192, 192):
            sys.exit(f"{icon}: Teams needs a 192x192 colour icon (this one is {width}x{height})")
        shutil.copyfile(icon, out / "icon-color.png")
    else:
        write_png(out / "icon-color.png", 192, 192,
                  lambda x, y: (35, 60, 110, 255) if (16 <= x < 176 and 16 <= y < 176) else (21, 38, 70, 255))
    write_png(out / "icon-outline.png", 32, 32,
              lambda x, y: (255, 255, 255, 255) if (x < 2 or x >= 30 or y < 2 or y >= 30) else (0, 0, 0, 0))

    package = out / "fortisoar-lab-bot.zip"
    with zipfile.ZipFile(package, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in ("manifest.json", "icon-color.png", "icon-outline.png"):
            zf.write(out / name, name)
    print(f"wrote {package} (manifest 1.25, {package.stat().st_size} bytes)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
