"""Small helpers for writing notebooks with nbformat."""
import inspect
import textwrap
from pathlib import Path

import nbformat as nbf

ROOT = Path(__file__).resolve().parent.parent.parent   # repo root
NB_DIR = ROOT / "instructor"


class NB:
    def __init__(self):
        self.nb = nbf.v4.new_notebook()
        self.nb.metadata["kernelspec"] = {"name": "python3", "display_name": "Python 3", "language": "python"}
        self.nb.metadata["language_info"] = {"name": "python"}

    def md(self, text):
        self.nb.cells.append(nbf.v4.new_markdown_cell(textwrap.dedent(text).strip("\n")))

    def code(self, text):
        self.nb.cells.append(nbf.v4.new_code_cell(textwrap.dedent(text).strip("\n")))

    def source(self, *funcs, note=None):
        """Put the exact source of functions from qc_pipeline into a cell (single source of truth)."""
        body = "\n\n".join(inspect.getsource(f) for f in funcs)
        if note:
            body = f"# {note}\n" + body
        self.nb.cells.append(nbf.v4.new_code_cell(body.rstrip("\n")))

    def save(self, name):
        path = NB_DIR / name
        nbf.write(self.nb, path)
        return path


SETUP = """
import sys
from pathlib import Path
import pandas as pd
pd.set_option("display.max_columns", 60)
pd.set_option("display.width", 200)

DATA = Path("../data")          # shared dataset
OUT = Path("outputs")        # everything we write goes here
OUT.mkdir(exist_ok=True)
"""
