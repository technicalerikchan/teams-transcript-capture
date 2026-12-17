"""Install the native writer for this user, without modifying browser profiles."""
import argparse
import json
from pathlib import Path
import re
import shlex
import shutil
import sys

HOST_NAME = "com.teams_transcript_capture.writer"
DEFAULT_GECKO_ID = "teams-transcript-capture@erikchan"


def write_json(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, indent=2) + "\n")
    path.chmod(0o600)


def install(extension_ids, home, zen=False, gecko_id=DEFAULT_GECKO_ID):
    for value in extension_ids:
        if not re.fullmatch(r"[a-p]{32}", value):
            raise ValueError("Pass unpacked extension ID(s), 32 letters a-p")
    if not extension_ids and not zen:
        raise ValueError("Nothing to do: pass --extension-id (Chromium) and/or --zen")
    home = home.resolve()
    root = home / ".local/share/teams-transcript-capture"
    root.mkdir(parents=True, exist_ok=True, mode=0o700)
    shutil.copyfile(Path(__file__).with_name("host.py"), root / "host.py")
    (root / "host.py").chmod(0o600)
    routes = {
        "cdk": str(home / "Library/CloudStorage/OneDrive-CDKGlobalLLC/transcript"),
        "tao": str(home / "Library/CloudStorage/OneDrive-TaoDigitalSolutionsInc/transcript"),
    }
    write_json(root / "routes.json", routes)
    launcher = root / "run-host"
    launcher.write_text(f"#!/bin/sh\nexec {shlex.quote(sys.executable)} {shlex.quote(str(root / 'host.py'))} \"$@\"\n")
    launcher.chmod(0o700)

    # host.py checks every argv identifier against this list: Chromium sends
    # "chrome-extension://<id>/", Firefox/Zen sends the manifest path plus the
    # bare extension ID (Gecko: arguments = [manifest path, extension id]).
    allowed_path = root / "allowed_origins.json"
    allowed = []
    if allowed_path.exists():
        try:
            allowed = json.loads(allowed_path.read_text())
        except ValueError:
            allowed = []
    for value in extension_ids:
        origin = f"chrome-extension://{value}/"
        if origin not in allowed:
            allowed.append(origin)
    if zen and gecko_id not in allowed:
        allowed.append(gecko_id)
    write_json(allowed_path, allowed)

    if extension_ids:
        manifest = {"name": HOST_NAME, "description": "Teams transcript local OneDrive writer", "path": str(launcher), "type": "stdio", "allowed_origins": [f"chrome-extension://{value}/" for value in extension_ids]}
        # Arc builds have used different Chromium user-data/native-host locations.
        for relative in ("Arc/User Data", "Arc", "Google/Chrome"):
            location = home / "Library/Application Support" / relative / "NativeMessagingHosts" / f"{HOST_NAME}.json"
            write_json(location, manifest)
            print(f"Registered: {location}")

    if zen:
        manifest = {"name": HOST_NAME, "description": "Teams transcript local OneDrive writer", "path": str(launcher), "type": "stdio", "allowed_extensions": [gecko_id]}
        # Zen is a Firefox fork: register in its app dir and the Mozilla-wide dir.
        for relative in ("Zen", "Mozilla"):
            location = home / "Library/Application Support" / relative / "NativeMessagingHosts" / f"{HOST_NAME}.json"
            write_json(location, manifest)
            print(f"Registered: {location}")

    print(f"Writer: {launcher}")
    print(f"Allowed callers: {allowed}")
    for key, path in routes.items():
        print(f"{key}: {path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--extension-id", action="append", default=[], help="Unpacked Chromium extension ID (32 letters a-p); repeatable")
    parser.add_argument("--zen", action="store_true", help="Also register for Zen/Firefox native messaging")
    parser.add_argument("--gecko-id", default=DEFAULT_GECKO_ID, help="Firefox/Zen extension ID")
    parser.add_argument("--home", type=Path, default=Path.home())
    args = parser.parse_args()
    install(args.extension_id, args.home, zen=args.zen, gecko_id=args.gecko_id)
