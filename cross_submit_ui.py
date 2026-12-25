"""Convergenz read-only cross-submittal panel v1.0 for the v110 launcher.

Only the shared job catalog is cached. Candidate state is local to the
current Streamlit session. This module has no form, mail or generation API.
"""
from __future__ import annotations

from datetime import datetime
import hashlib
from html import escape
from io import BytesIO
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
from zoneinfo import ZoneInfo

import streamlit as st

VERSION = "1.0"
_RESULTS = "_xs_readonly_v1_cards"
_VNDLY = ("https://docs.google.com/spreadsheets/d/"
          "1yMQmqYRl_wa6ynXZrORCMOFwHRPwC2GVFKCTGzMfAe4/edit?gid=0")


def _active(client, prefix, result_key, fingerprint):
    """Read the v110 completion marker. Do not infer readiness from an uploaded file."""
    s = st.session_state
    if not prefix or not s.get("password_correct"):
        return None
    upload = s.get(prefix + "_res")
    if upload is None:
        return None
    if client == "Capital One":
        pending = s.get("_v95_capital_pending") or {}
        result = pending.get("result") or {}
        if not result.get("pdf") or pending.get("run_id") != result.get("run_id"):
            return None
        saved = pending.get("fingerprint")
    else:
        result = s.get(result_key) or {}
        saved = result.get("fingerprint")
    if result.get("client") != client or not result.get("data") or not result.get("run_id"):
        return None
    # v110 stamps this after the education, skill and matrix gates. Mail failures
    # do not change whether a document was generated. Preserve the download gate.
    state = (result.get("delivery") or {}).get("state") or {}
    review = (state.get("v86_qa_details") or {}).get("v109_delivery_review") or {}
    if review.get("required") != 0 or review.get("status") not in {
            "no_visible_review_items", "review_pending"}:
        return None
    if not saved or saved != fingerprint(client, upload):
        return None
    run = str(result["run_id"])
    token = hashlib.sha256((client + "|" + run + "|" + saved).encode()).hexdigest()
    return token, upload, result.get("confirmed_name", "")


def _selected_job(prefix):
    # v110 uses the native key in session state. Its extra Bullhorn prefix for
    # Fannie and Freddie is display-only. Never infer a job from manual JD text.
    label = str(st.session_state.get(prefix + "_req_selector") or "")
    first = label.partition(" - ")[0].strip().upper()
    if prefix == "fm" and re.fullmatch(r"(?:FNMAJP)?\d+", first):
        return "fg:" + first
    if first.isdigit():
        return ("vn:" if prefix == "fred" else "bh:") + first
    return ""


def _display_name(prefix, confirmed):
    if confirmed:
        return str(confirmed).strip()
    s = st.session_state
    if prefix == "per":
        return " ".join(str(s.get(k) or "") for k in ("per_first_name", "per_last_name")).strip()
    key = {"del": "del_legal", "navy": "navy_full_name"}.get(prefix, prefix + "_name")
    return str(s.get(key) or "").strip()


def _original_text(upload, read_docx):
    """Read only the original bytes, preserving the upload's position. No remote OCR."""
    raw = upload.getvalue()
    ext = Path(upload.name).suffix.casefold()
    if ext == ".pdf" or raw.startswith(b"%PDF-"):
        try:
            import pymupdf
            with pymupdf.open(stream=raw, filetype="pdf") as doc:
                text = "\n".join(page.get_text("text", sort=True) for page in doc)
            if len(text.split()) >= 8:
                return text
        except Exception:
            pass
        from pypdf import PdfReader
        return "\n".join(page.extract_text() or "" for page in PdfReader(BytesIO(raw)).pages)
    if ext == ".doc" and not raw.startswith(b"PK"):
        # Isolated profile prevents collisions with the formatter's PDF conversion.
        program = shutil.which("libreoffice") or shutil.which("soffice")
        if not program:
            raise ValueError("Local conversion unavailable")
        with tempfile.TemporaryDirectory(prefix="xs_doc_") as td:
            folder = Path(td).resolve()
            src = folder / "source.doc"
            src.write_bytes(raw)
            subprocess.run([program, "-env:UserInstallation=" + (folder / "profile").as_uri(),
                            "--headless", "--convert-to", "docx", "--outdir", str(folder), str(src)],
                           timeout=60, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            raw = src.with_suffix(".docx").read_bytes()
    if ext in (".docx", ".doc") or raw.startswith(b"PK"):
        # v110's pure Word reader preserves order and table content. Avoid its
        # full ingestion pipeline, which can update processing and QA state.
        return read_docx(BytesIO(raw), converted_from_pdf=False)[0]
    raise ValueError("Unsupported upload")


@st.cache_resource(show_spinner=False, max_entries=2)
def _job_index(engine_version, sheet_urls):
    import cross_submit
    return cross_submit.JobIndex()


def _search(upload, origin, name, read_docx, read_sheet, urls):
    import cross_submit as xs
    try:
        text = _original_text(upload, read_docx)
    except Exception:
        raise xs.SearchIssue("Could not read the original resume locally. Try a text-based PDF or Word file.") from None
    if len(text.split()) < 8:
        raise xs.SearchIssue("There is too little readable text for matching. Scanned images need a text-based resume.")
    bh, fg, vn = urls

    def read(url, source):
        tab = xs.TABS[source]
        try:
            # Reuse the authenticated v110 connection and its ten-minute read cache.
            return read_sheet(url, tab, tab, raise_on_error=True)
        except Exception:
            if source == "chat":
                return None
            raise xs.SearchIssue(f"Could not load {tab}. Check sheet access and try again.") from None

    frames = [read(bh, "bh"), read(fg, "fg"), read(vn, "vn")]
    activity = read(fg, "chat")
    if activity is not None:
        try:
            xs.frame_rows(activity, "chat")
        except xs.SearchIssue:
            activity = None
    snapshot = _job_index(xs.VERSION, urls).refresh(*frames, activity)
    excluded = []
    if origin:
        try:
            excluded = sorted(xs.exclusion(snapshot["jobs"], [origin]))
        except ValueError:
            pass  # Closed, missing or manual posting. Disclose the uncertainty below.
    groups = xs.search(snapshot, text, excluded=excluded, limit=5)
    return dict(groups=groups, count=len(snapshot["index"]["keys"]), name=name,
                excluded=bool(excluded), chat=snapshot["chat_available"], engine=xs.VERSION,
                time=datetime.now(ZoneInfo("America/New_York")).strftime("%b %d, %I:%M %p ET"))


# Static component code only. Strings from the sheets and resume are passed as
# data, never as HTML/JS. No component value is sent back to the Python process.
_COPY_JS = """
export default function({parentElement, data}) {
    const area = parentElement.querySelector(".tools");
    const message = parentElement.querySelector(".message");
    const manual = parentElement.querySelector("textarea");
    area.replaceChildren();
    manual.hidden = true;
    manual.value = "";
    message.textContent = "";
    for (const item of data.items) {
        const b = document.createElement("button");
        b.type = "button";
        b.textContent = item.label;
        b.disabled = !item.value;
        if (!item.value) b.title = "No Bullhorn ID on this posting";
        b.onclick = async () => {
            manual.hidden = true;
            manual.value = "";
            try {
                await navigator.clipboard.writeText(item.value);
                message.textContent = item.label.replace(/^Copy /, "") + " copied.";
            } catch (err) {
                manual.value = item.value;
                manual.hidden = false;
                manual.focus();
                manual.select();
                message.textContent = "Automatic copy is unavailable. Press Ctrl+C or Command+C to copy the selected text.";
            }
        };
        area.appendChild(b);
    }
}
"""
_COPY_HTML = ('<div class="tools"></div><div class="message" role="status" aria-live="polite"></div>'
              '<textarea hidden readonly aria-label="Selected text for manual copy"></textarea>')
_COPY_CSS = """
.tools {display:flex;gap:.45rem;flex-wrap:wrap}
button {padding:.42rem .75rem;font:inherit;font-size:.88rem;font-weight:550;
 background:transparent;color:inherit;border:1px solid #7c93a999;border-radius:.5rem;cursor:pointer}
button:enabled:hover {background:#558dc91a;border-color:#4984bb}
button:focus-visible {outline:2px solid #478aca;outline-offset:-3px}
button:disabled {cursor:default;opacity:.6}
.message:not(:empty) {font-size:.85rem;margin:.45rem 0}
textarea {width:100%;height:7rem;background:transparent;color:inherit;border-radius:.45rem}
"""


def _copy_text(row, name):
    title = f"{row['client']} | {row['title']}"
    loc = " · ".join(x for x in (row["location"], row["arrangement"]) if x)
    header = "\n".join(filter(None, [title, row["ids"], loc, " · ".join(row["tags"])]))
    job = header + "\n\n" + (row["full_jd"] or "No job description in the source sheet.")
    if row["possible_truncation"]:
        job += "\n\nCheck the original posting. The Bullhorn export may be incomplete."
    who = f"{name} | " if name else ""
    summary = [who + header, row["why"]]
    if row["experience"]:
        summary.append("Matching experience\n" + ", ".join(row["experience"]))
    summary.append("Confirm with the account manager\n" + "\n".join("- " + q for q in row["checks"]))
    return [
        {"label": "Copy Job Details", "value": job},
        {"label": "Copy Bullhorn Job ID" if len(row["bh"]) < 2 else "Copy Bullhorn Job IDs",
         "value": ", ".join(row["bh"])},
        {"label": "Copy Candidate Match Summary", "value": "\n\n".join(summary)},
    ]


def _actions(row, name, key):
    items = _copy_text(row, name)
    try:
        buttons = st.components.v2.component(
            "xs_readonly_clipboard_v1", html=_COPY_HTML, css=_COPY_CSS, js=_COPY_JS)
        buttons(data={"items": items}, key=key)
    except Exception:
        # Streamlit's native code-block toolbar also supports copying.
        with st.expander("Copy options"):
            for item in items:
                st.caption(item["label"])
                if item["value"]:
                    st.code(item["value"], language=None, wrap_lines=True, height=120)
                else:
                    st.text("No Bullhorn ID on this posting.")


def _chips(values, status=False):
    bg, fg = ("#fff0cf", "#71430b") if status else ("#e1f3ef", "#105a51")
    return "".join(
        f'<span style="display:inline-block;border-radius:.4rem;padding:.17rem .5rem;'
        f'margin:.15rem .3rem .12rem 0;background:{bg};color:{fg};font-size:.88rem;'
        f'font-weight:550">{escape(str(v))}</span>' for v in values if v
    )


def _card(group, name, key):
    with st.container(border=True):
        row = group[0]
        if len(group) > 1:
            choices = {r["id"]: r for r in group}
            selected = st.selectbox("Related postings", list(choices),
                                    format_func=lambda k: choices[k]["ids"] or k, key=key + "_related")
            row = choices[selected]
        job_key = key + "_" + hashlib.sha256(row["id"].encode()).hexdigest()[:16]
        # All content from the source sheets and candidate is rendered as text.
        esc = lambda x: escape(str(x or ""))
        loc = " · ".join(filter(None, [row["location"], row["arrangement"]]))
        related = " · ".join(filter(None, row["related"]))
        details = (f'<div style="overflow-wrap:anywhere;line-height:1.5">'
                   f'<div style="font-weight:600;font-size:.93rem">{esc(row["client"])}'
                   f' &nbsp; / &nbsp; {esc(row["ids"])}</div>'
                   f'<div style="margin:.22rem 0;font-size:1.25rem;font-weight:650">'
                   f'{esc(row["title"] or "Job title unavailable")}</div>'
                   f'<div style="font-size:.93rem">{esc(loc)}</div>{_chips(row["tags"], True)}')
        if related:
            details += f'<div style="font-size:.9rem;margin-top:.35rem">Related IDs &nbsp; {esc(related)}</div>'
        details += ('<div style="margin-top:.8rem"><strong>Why this candidate fits</strong></div>'
                    f'<div>{esc(row["why"])}</div>')
        if row["experience"]:
            details += ('<div style="margin-top:.65rem"><strong>Key matching experience</strong></div>'
                        + _chips(row["experience"]))
        details += ('<div style="margin-top:.65rem"><strong>Confirm with the account manager</strong></div>'
                    '<ul style="margin:.15rem 0;padding-left:1.4rem">'
                    + "".join(f'<li style="margin:0">{esc(x)}</li>' for x in row["checks"]) + '</ul></div>')
        st.html(details)
        with st.expander("View Full Job Description"):
            if row["possible_truncation"]:
                st.caption("The Bullhorn export may be incomplete. Check the original posting.")
            st.text(row["full_jd"] or "No job description in the source sheet.")
        with st.expander("View Matching Experience"):
            st.caption("Original resume excerpts · Verify ownership, scope and duration.")
            for quote in row["evidence"]:
                st.text(quote)
            if not row["evidence"]:
                st.text("No separate excerpts available. Review the original resume.")
            for label, field in [("Supplier call", "manager_excerpt"), ("Job update", "update")]:
                if row[field]:
                    st.caption(label)
                    st.text(row[field])
        if not row["bh"]:
            st.caption("No Bullhorn ID linked. Use the VMS ID in the job details.")
        _actions(row, name, job_key + "_copy")


def _render(info, token):
    n = len(info["groups"])
    label = "opportunity" if n == 1 else "opportunities"
    st.caption(f"{n} {label} to review across {info['count']} searchable jobs · "
               f"{info['time']} · Local engine {info['engine']} · Sheet reads cached for 10 minutes")
    if not info["excluded"]:
        st.caption("The original job could not be identified in the index. Check for duplicate submissions.")
    if not info["chat"]:
        st.caption("Fieldglass activity was unavailable. Confirm any recent manager updates.")
    if not n:
        st.info("No additional jobs met the matching threshold.")
        return
    st.caption("For internal review. Job details may contain rates or internal notes. "
               "The match summary may include the candidate’s name.")
    for i, group in enumerate(info["groups"]):
        _card(group, info["name"], f"_xs_readonly_{token}_{i}")


@st.fragment
def _panel(token, context, read_docx, read_sheet, urls):
    s = st.session_state
    try:
        st.divider()
        clicked = st.button("Find Additional Open Jobs for This Candidate",
                            key="_xs_readonly_find_" + token)
        st.caption("Optional local search · No extra AI charge. Searches the original resume only.")
        if clicked:
            s.pop(_RESULTS, None)
            active = _active(*context)
            if not active or active[0] != token:
                st.warning("The original submission changed. Return to the current generated document.")
                return
            _, upload, confirmed = active
            prefix = context[1]
            with st.spinner("Checking open jobs across all clients..."):
                info = _search(upload, _selected_job(prefix), _display_name(prefix, confirmed),
                               read_docx, read_sheet, urls)
            s[_RESULTS] = dict(token=token, **info)
        info = s.get(_RESULTS)
        if info and info.get("token") == token:
            _render(info, token)
    except Exception as exc:
        # This guard must also run on fragment-only reruns, outside the launcher.
        s.pop(_RESULTS, None)
        from sys import modules
        issue = getattr(modules.get("cross_submit"), "SearchIssue", None)
        if issue and isinstance(exc, issue):
            st.warning(str(exc))
        else:
            st.warning("Additional job search is unavailable. Check the search files and Google Sheets access, then retry. Your generated document is unchanged.")


def show(*, client, prefix, result_key, fingerprint, read_docx, read_sheet, bullhorn, fieldglass):
    context = (client, prefix, result_key, fingerprint)
    active = _active(*context)
    old = st.session_state.get(_RESULTS)
    if old and (not active or old.get("token") != active[0]):
        st.session_state.pop(_RESULTS, None)
    if active:
        _panel(active[0], context, read_docx, read_sheet, (bullhorn, fieldglass, _VNDLY))
