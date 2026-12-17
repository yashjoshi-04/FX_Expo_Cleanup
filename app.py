"""Streamlit front end for fx_cleanup.ipynb.

No cleanup logic lives here: the app runs the notebook's own code cells.
To change the logic, edit the notebook and commit it.
"""
import contextlib
import io
import json
import os
import tempfile
import time
from datetime import datetime
from pathlib import Path

import streamlit as st

# The notebook uses datetime.now(); Streamlit servers run on UTC.
os.environ["TZ"] = "Asia/Kolkata"
if hasattr(time, "tzset"):  # not available on Windows
    time.tzset()

NOTEBOOK = Path(__file__).with_name("fx_cleanup.ipynb")


def load_notebook(deal_in_id, trade_date):
    """Execute the notebook's code cells, without its final interactive call."""
    # The date you pick, stamped with the current time as the notebook does.
    namespace = {"TRADE_DATE": datetime.combine(trade_date, datetime.now().time())}
    for cell in json.loads(NOTEBOOK.read_text(encoding="utf-8"))["cells"]:
        if cell["cell_type"] == "code":
            source = "".join(cell["source"]).rstrip()
            if source.endswith("\nrun_cleanup()"):
                source = source.removesuffix("run_cleanup()")
            # Swap in the two sidebar inputs (in memory; the notebook file is unchanged).
            for old, new in (
                ("value=627080", f"value={int(deal_in_id)}"),
                ("today = datetime.now()", "today = TRADE_DATE"),
            ):
                source = source.replace(old, new)
            exec(compile(source, NOTEBOOK.name, "exec"), namespace)
    return namespace


st.set_page_config(page_title="FX Deal ID Cleanup", page_icon="💱")
st.title("💱 FX Deal ID Cleanup")
with st.sidebar:
    st.header("Settings")
    deal_in_id = st.number_input("Deal In ID (main internal deal)", value=627080, step=1, format="%d")
    trade_date = st.date_input("Trade Date", value=datetime.now().date(), format="DD/MM/YYYY")

uploaded = st.file_uploader("Upload the workbook", type=["xlsx", "xlsm"])

if uploaded is None:
    st.stop()

with tempfile.TemporaryDirectory() as folder:
    name = Path(uploaded.name).name
    Path(folder, name).write_bytes(uploaded.getvalue())
    log = io.StringIO()
    try:
        with contextlib.redirect_stdout(log):
            load_notebook(deal_in_id, trade_date)["run_cleanup"](folder, name)
    except Exception as exc:
        st.error(f"The notebook code failed: {exc}")
        st.stop()

    base, ext = os.path.splitext(name)
    out = Path(folder, f"{base}_output{ext}")
    st.code(log.getvalue().replace(folder + os.sep, ""), language=None)
    if out.exists():
        st.download_button(f"Download {out.name}", out.read_bytes(), out.name, type="primary")
