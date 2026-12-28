import asyncio
import json
import os

import docx
import pytest
from docx.enum.text import WD_COLOR_INDEX

from documents_mcp.server import build
from documents_mcp.store import Store, load_roots


@pytest.fixture
def env(tmp_path):
    class Env:
        root = tmp_path / "Lists"
        outside = tmp_path / "Private"
        data = tmp_path / "data"

        def store(self):
            return Store(load_roots(self.data / "allowed_roots.txt"), self.data)

        def call(self, tool, **args):
            """Call a tool the way a client does and return its JSON."""
            res = asyncio.run(build(self.data).call_tool(tool, args))
            text = res.content[0].text if hasattr(res, "content") else res[0][0].text if isinstance(res, tuple) \
                else res[0].text
            return json.loads(text.split("<untrusted_document_content>\n")[1].rsplit("\n</untrusted", 1)[0])

    e = Env()
    for d in (e.root, e.outside, e.data):
        d.mkdir()
    (e.data / "allowed_roots.txt").write_text(f"# comment\nLists = {e.root}\n", encoding="utf-8")
    return e


def packing_list(path, when=None):
    d = docx.Document()

    def head(text):
        d.add_paragraph().add_run(text).bold = True

    def item(text, strike=False, yellow=False):
        run = d.add_paragraph(style="List Bullet").add_run(text)
        run.font.strike = strike or None
        run.font.highlight_color = WD_COLOR_INDEX.YELLOW if yellow else None

    head("For the car")
    item("Snacks")
    item("Water")
    d.add_paragraph("")
    head("For the house")
    item("Set the alarm")
    item("Close the blinds", strike=True)
    d.add_paragraph("")
    head("Sam suitcase")
    item("Toothbrush", yellow=True)
    item("Socks", yellow=True)
    d.save(path)
    if when:
        os.utime(path, (when, when))
    return path
