import sys
from pathlib import Path
import nbformat
from nbclient import NotebookClient
NB = Path(__file__).resolve().parent.parent   # instructor/
for name in sys.argv[1:]:
    p = NB / name
    nb = nbformat.read(p, as_version=4)
    NotebookClient(nb, timeout=600, kernel_name="python3", resources={"metadata": {"path": str(NB)}}).execute()
    nbformat.write(nb, p)
    print("executed", name)
