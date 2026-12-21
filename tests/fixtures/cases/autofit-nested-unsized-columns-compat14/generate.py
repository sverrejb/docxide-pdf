"""Generate autofit-nested-unsized-columns-compat14

The cases of autofit-nested-unsized-columns (its generate.py builds both) in
compatibility mode 14, where a nested table's room in its host cell has no
compat-15 border overhang, plus S: both tables in a table style with margins.
"""

import pathlib
import runpy

runpy.run_path(
    str(pathlib.Path(__file__).parent.parent / "autofit-nested-unsized-columns" / "generate.py"),
    run_name="compat14",
)
