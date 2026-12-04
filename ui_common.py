import io
import streamlit as st, openpyxl


@st.cache_data(show_spinner=False)
def load(raw: bytes, data_only: bool):
    return openpyxl.load_workbook(io.BytesIO(raw), data_only=data_only)


def pick(label, options: dict, default_letter, col, allow_none=False):
    """Selectbox of {label: column letter}; preselects default_letter."""
    labels = list(options)
    if allow_none:
        labels = ["(none)"] + labels
    idx = 0
    for i, l in enumerate(labels):
        if options.get(l) == default_letter:
            idx = i
    choice = col.selectbox(label, labels, index=idx)
    return None if choice == "(none)" else options[choice]
