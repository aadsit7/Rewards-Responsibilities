#!/usr/bin/env python3
"""Extract / inject the page source that lives inside the bundled index.html.

index.html is a self-unpacking artifact bundle: the real page — markup, styles
and the <script type="text/x-dc"> logic — is a JSON-encoded string on a single
line inside <script type="__bundler/template">. A one-line 110 KB diff is
unreviewable, so that page is kept in src/page.html and index.html is treated
as a build artifact:

    python3 tools/bundle.py extract   # bundle -> src/page.html
    python3 tools/bundle.py inject    # src/page.html -> bundle
    python3 tools/bundle.py check     # exit 1 if the two have drifted

Edit src/page.html, run inject, commit both. The JSON re-encoding is
byte-for-byte identical to the bundler's own (ensure_ascii=False plus "</"
escaped as "<\\u002F" so the embedded text cannot terminate the surrounding
<script> tag), so injecting an unmodified source leaves index.html untouched.

The uuid-looking strings in src/page.html are asset placeholders: the runtime
in index.html swaps each for a blob: URL of the matching fonts/scripts in the
bundler manifest. Leave them alone.
"""

import json
import pathlib
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
BUNDLE = ROOT / "index.html"
SOURCE = ROOT / "src" / "page.html"

TEMPLATE_TAG = '<script type="__bundler/template">'


def encode(template: str) -> str:
    """Re-encode a template string exactly the way the bundler wrote it."""
    return json.dumps(template, ensure_ascii=False).replace("</", "<\\u002F")


def read_bundle():
    lines = BUNDLE.read_text(encoding="utf-8").split("\n")
    for i, line in enumerate(lines):
        if line.strip() == TEMPLATE_TAG:
            return lines, i + 1
    raise SystemExit("could not find the __bundler/template script tag")


def extract() -> str:
    lines, idx = read_bundle()
    return json.loads(lines[idx])


def inject() -> bool:
    lines, idx = read_bundle()
    new = SOURCE.read_text(encoding="utf-8")
    if new == json.loads(lines[idx]):
        return False
    lines[idx] = encode(new)
    BUNDLE.write_text("\n".join(lines), encoding="utf-8")
    return True


def main(argv):
    cmd = argv[1] if len(argv) > 1 else "check"
    if cmd == "extract":
        SOURCE.parent.mkdir(parents=True, exist_ok=True)
        SOURCE.write_text(extract(), encoding="utf-8")
        print("wrote", SOURCE.relative_to(ROOT))
    elif cmd == "inject":
        print("index.html updated" if inject() else "index.html already current")
    elif cmd == "check":
        same = SOURCE.read_text(encoding="utf-8") == extract()
        print("in sync" if same else "DRIFT: run tools/bundle.py inject")
        return 0 if same else 1
    else:
        raise SystemExit(__doc__)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
