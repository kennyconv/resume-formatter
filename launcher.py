"""Optional Streamlit entry point, v1.1. Run 'streamlit run launcher.py'.

app.py stays the production entry point. Never import it as a cached Python
module. Its authentication, forms, generation and downloads run first on
every full rerun. Search interactions rerun only the separate UI fragment.
"""
from hashlib import sha256
from pathlib import Path
import runpy

import streamlit as st

LAUNCHER_VERSION = "1.1"
APP = Path(__file__).resolve().with_name("app.py")
# Update only after testing the adapter against a new production baseline.
V111_SHA256 = "396977caeb7c8878a685190d195f96c8ee80fe7990e146c658e695b4aa17448c"


def _show_optional_search(formatter):
    if not st.session_state.get("password_correct"):
        return
    if (formatter.get("_FORMATTER_BUILD_VERSION") != "v111" or
            sha256(APP.read_bytes().replace(b"\r\n", b"\n")).hexdigest() != V111_SHA256):
        st.sidebar.caption("Job search is off until this formatter version is verified.")
        return
    import cross_submit_ui
    # Pass only the active client, the agreed read-only interfaces and sheet locations.
    client = formatter["client_selection"]
    prefix = formatter["_DIAGNOSTIC_CLIENT_PREFIXES"].get(client.casefold(), "")
    st.sidebar.caption(f"Launcher {LAUNCHER_VERSION} · Job search UI {cross_submit_ui.VERSION}")
    cross_submit_ui.show(
        client=client, prefix=prefix, result_key=formatter["_V98_RESULT"],
        fingerprint=formatter["_v98_fingerprint"],
        read_docx=formatter["_extract_docx_source"],
        read_sheet=formatter["_private_gsheet_read"],
        bullhorn=formatter["BULLHORN_FORMATTER_SHEET_URL"],
        fieldglass=formatter["FANNIE_FORMATTER_SHEET_URL"],
    )


def main():
    # Authentication stops and formatter errors must propagate normally.
    # Keep the optional imports and their error handling strictly below this line.
    formatter = runpy.run_path(str(APP))
    try:
        _show_optional_search(formatter)
    except Exception:
        st.warning("Additional job search is unavailable. You can still use the formatter.")


if __name__ == "__main__":
    main()
