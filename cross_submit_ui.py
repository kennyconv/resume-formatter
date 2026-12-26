"""Convergenz read-only cross-submittal panel v1.2 for the v111 launcher.

Only the shared job catalog is cached. Candidate state is local to the
current Streamlit session. This module has no formatter generation API. Separate search QA mail is opt-out.
"""
from __future__ import annotations

from datetime import datetime
import hashlib
import logging
from collections import Counter
from email.message import EmailMessage
import smtplib
from uuid import uuid4
import json
import time
from html import escape
from io import BytesIO
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
from zoneinfo import ZoneInfo

import streamlit as st

VERSION = "1.2"
_REVIEW = "_xs_readonly_v13_review"
_RESULTS = "_xs_readonly_v1_cards"
_VNDLY = ("https://docs.google.com/spreadsheets/d/"
          "1yMQmqYRl_wa6ynXZrORCMOFwHRPwC2GVFKCTGzMfAe4/edit?gid=0")


def _active(client, prefix, result_key, fingerprint):
    """Read only the v111 source-processing contract, NOT download readiness."""
    s=st.session_state
    if not prefix or not s.get("password_correct"):return None
    upload=s.get(prefix+"_res")
    if upload is None:return None
    if client=="Capital One":
        record=s.get("_v95_capital_pending") or {}
        result=record.get("result") or {}
        if result and (result.get("run_id")!=record.get("run_id") or result.get("client")!=client):return None
        # Successful preprocessing/mapping is enough for optional search,
        # regardless of pending skill answers or an outstanding PDF conversion.
        if not record.get("mapping") or not record.get("raw_text"):return None
    else:
        record=s.get(result_key) or {}
        result=record
        if result.get("client")!=client or not result.get("data"):return None
    marker=record.get("search_ready") or {}
    saved=record.get("fingerprint")
    run=str(record.get("run_id") or "")
    if not run or not saved or marker!={"version":1,"client":client,"run_id":run,"source_fingerprint":saved,"processed":True}:return None
    if saved!=fingerprint(client,upload):return None
    token=hashlib.sha256((client+"|"+run+"|"+saved).encode()).hexdigest()
    return token,upload,result.get("confirmed_name","")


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
    started = time.monotonic()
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
    diagnostics={}
    groups = xs.search(snapshot, text, excluded=excluded, limit=xs.AI_LIMIT,diagnostics=diagnostics)
    # Capture the actual family expansion used by search, not merely the selector's linked IDs.
    skip = set()
    for k in excluded:
        try:
            linked = {k} | set(xs.exclusion(snapshot["jobs"], [k]))
        except ValueError:
            linked = {k}
        for item in linked:
            skip.update(snapshot["families"].get(item, ()))
    inventory = Counter(snapshot["jobs"][k]["client"] for k in snapshot["index"]["keys"])
    return dict(seconds=time.monotonic()-started, extracted_text_chars=len(text),
                extracted_text_sha256=hashlib.sha256(text.encode("utf-8", errors="replace")).hexdigest(),
                selected_origin=origin or None, excluded_ids=sorted(skip),
                catalog=dict(snapshot_id=snapshot["token"], asof=snapshot["asof"],
                             total_records=len(snapshot["jobs"]), searchable_by_client=dict(inventory),
                             index_delta=snapshot["delta"], projection_reused=snapshot["projection_reused"],
                             sheet_rows={k: len(f) for k,f in zip(("bh","fg","vn"), frames)}),
                groups=groups, matching_diagnostics=diagnostics, searched_at=time.monotonic(), count=len(snapshot["index"]["keys"]), name=name,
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
    origin = "AI-assisted review" if row.get("analysis") else "Local comparison"
    score = _score_label(row) + " · " + row.get("fit",{}).get("level","Review fit and gaps")
    summary = [who + header, score + " · " + origin, row["why"]]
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
        fit=row.get("fit",{})
        label=fit.get("level","Review fit and gaps")
        if fit.get("confidence")=="limited":
            label += " · limited evidence"
        details += ('<div style="margin-top:.55rem;display:flex;gap:.5rem;align-items:center;flex-wrap:wrap">'
                    '<strong style="padding:.24rem .62rem;border-radius:.5rem;background:#e5effb;color:#163f70">'
                    + esc(_score_label(row)) + '</strong><span style="font-size:.88rem">' + esc(label)
                    + (' · AI reviewed' if row.get("analysis") else ' · Local') + '</span></div>')
        if row.get("availability")=="Confirm with account manager":
            details += '<div style="font-size:.9rem;margin-top:.3rem;color:#87530a">Confirm current submission availability with the account manager.</div>'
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
            review = row.get("analysis")
            if review:
                st.markdown("**Evidence cited in the AI review**")
                st.caption("Manager excerpt" if review["source"]["source"] == "manager" else "Job excerpt")
                st.text(review["source"]["text"])
                st.caption("Cited work examples")
                for q in review["quotes"]:
                    st.text(q)
            _coverage_details(row)
            st.caption("Original resume excerpts · Verify ownership, scope and duration.")
            for e in row.get("source_evidence",[]):
                scope=e.get("scope",{})
                context=" · ".join(str(x) for x in (scope.get("section"),scope.get("role"),scope.get("last_used_context"),e.get("capacity")) if x and x!="unknown")
                if context:st.caption(context)
                st.text(e["quote"])
            if not row.get("source_evidence"):
                for quote in row["evidence"]:st.text(quote)
            if not row["evidence"]:
                st.text("No separate excerpts available. Review the original resume.")
            for label, field in [("Supplier call", "manager_excerpt"), ("Job update", "update")]:
                if row[field]:
                    st.caption(label)
                    st.text(row[field])
        if not row["bh"]:
            st.caption("No Bullhorn ID linked. Use the VMS ID in the job details.")
        _actions(row, name, job_key + "_copy")


def _score_label(row):
    n = row.get("match_score")
    return "Fit score unavailable" if n is None else f"{n}% documented fit"


def _coverage_details(row):
    units=row.get("coverage",[])
    fit=row.get("fit",{})
    if not units:return
    st.markdown("**Documented fit breakdown**")
    st.caption("Job-related evidence only. The score does not predict hiring or verify exact skill tenure. Unknown details require confirmation.")
    labels={"core_role":"Role and responsibilities","essentials":"Essential skills","hands_on":"Hands-on evidence","relevance":"Relevant dated work","preferred":"Preferred skills"}
    for k,v in fit.get("components",{}).items():
        st.text(f"{labels.get(k,k)}: {v:.0f}/100 · {fit.get('weights',{}).get(k,0)}% weight")
    for cap in fit.get("caps",[]):st.caption(cap["reason"])
    for a in fit.get("review_requirements",[]):
        st.text(f"{a['status'].title()}: {a['text']}")
    if fit.get("joint_gaps"):st.text("Combined project experience to confirm: "+"; ".join(fit["joint_gaps"]))

def _reviewed_group(group,pick):
    """Only modify the reviewed representative, never its sister postings."""
    first=group[0]
    if not pick or first["id"]!=pick["id"]:return group
    import cross_submit as xs
    fit=xs.review_fit(first,pick)
    checks=list(dict.fromkeys([pick["confirm"],*first["checks"][:1],first["checks"][-1]]))
    return [dict(first,why=pick["why"],checks=checks[:3],analysis=pick,fit=fit,match_score=fit.get("score",first.get("match_score"))),*group[1:]]

def _reviewed_order(groups,picks):
    by_id={g[0]["id"]:g for g in groups}
    reviewed=[_reviewed_group(by_id[p["id"]],p) for p in picks if p["id"] in by_id]
    return sorted(reviewed,key=lambda g:-(g[0].get("match_score") if g[0].get("match_score") is not None else -1))


def _ai_credentials():
    try:
        flag = st.secrets.get("CROSS_SUBMIT_AI_ENABLED", True)
        if str(flag).strip().lower() in {"0", "off", "false", "no"}:
            return None
        return str(st.secrets.get("OPENAI_API_KEY") or "").strip()
    except Exception:
        return ""


# Cross-submittal QA only. Same approved mailbox as normal formatter QA.
# Separate state, messages, and SMTP delivery; never call formatter generation.
_QA = "_xs_readonly_qa_v1"
_QA_SCHEMA = "3"


def _qa_secret(name, default=""):
    try:
        return st.secrets.get(name, default)
    except Exception:
        return default


def _qa_config():
    if str(_qa_secret("CROSS_SUBMIT_QA_EMAIL_ENABLED", True)).strip().casefold() in {
            "0", "false", "no", "off", "disabled"}:
        return None
    sender = str(_qa_secret("FORMATTER_DIAGNOSTIC_EMAIL_SENDER",
                            _qa_secret("FREDDIE_EMAIL_SENDER", "kennyconv@gmail.com")) or "").strip()
    recipient = str(_qa_secret("CROSS_SUBMIT_QA_EMAIL_RECIPIENT",
                               _qa_secret("FORMATTER_QA_EMAIL_RECIPIENT", "kennyconv@gmail.com")
                               or "kennyconv@gmail.com") or "").strip()
    password = str(_qa_secret("FORMATTER_DIAGNOSTIC_EMAIL_APP_PASSWORD",
                              _qa_secret("FREDDIE_EMAIL_APP_PASSWORD", "")) or "").replace(" ", "").strip()
    if not sender or not recipient or not password:
        return None
    return dict(sender=sender, recipient=recipient, password=password)


def _qa_now():
    return datetime.now(ZoneInfo("America/New_York")).isoformat(timespec="seconds")


def _qa_base(token, context, upload, name, origin):
    client, _, result_key, _ = context
    s = st.session_state
    if client == "Capital One":
        record = s.get("_v95_capital_pending") or {}
    else:
        record = s.get(result_key) or {}
    raw = upload.getvalue()
    return dict(schema_version=_QA_SCHEMA, formatter="v111", ui_version=VERSION,
                search_id=uuid4().hex[:12], formatter_run_id=str(record.get("run_id") or ""),
                started_at=_qa_now(), client=client, candidate=name,
                selected_job=origin or None, upload={
                    "filename": Path(upload.name).name, "bytes": len(raw),
                    "sha256": hashlib.sha256(raw).hexdigest()})


def _qa_ai_report(info, packet, result, *, status, attempt=None, review_id=None, reused=False):
    import cross_submit as xs
    eligible = list(packet.get("refs", {}))
    # Keep the actual redacted excerpts and internal job-reference mapping;
    # never include credentials, full API responses, or the original upload.
    detail = dict(status=status, cached_review=reused, model=xs.AI_MODEL,
                  review_version=xs.AI_VERSION, reasoning_effort="low",
                  eligible_group_count=len(eligible), request_ref=review_id,
                  attempt=attempt, usage=result.get("usage", {}),
                  diagnostics=result.get("diagnostics", {}),
                  packet=packet["payload"], references=packet["refs"],
                  token_budget={"max_output_tokens": xs.AI_OUTPUT_LIMIT},
                  estimate=xs.estimate(packet) if eligible else None,
                  cost_note="USD estimate from token usage; not an invoice. Missing usage is not proof of zero charge.")
    if "picks" in result:
        detail["picks"] = result["picks"]
        by_id = {g[0]["id"]: g for g in info["groups"]}
        detail["highlighted_groups"] = _reviewed_order(info["groups"], result["picks"])
        detail["remaining_local_ids"] = [k for k in by_id if k not in {p["id"] for p in result["picks"]}]
    if result.get("error"):
        detail["error"] = result["error"]
    return detail


def _qa_body(report):
    meta = report["run"]
    ai = report.get("ai_review") or {}
    local = report.get("local") or {}
    lines = [
        "Cross-Submittal QA | Internal review only",
        f"Candidate: {meta['candidate'] or 'Not entered'}",
        f"Original submission: {meta['client']} | {meta['selected_job'] or 'Manual/unidentified requisition'}",
        f"Formatter run ID: {meta['formatter_run_id']}",
        f"Search ID: {meta['search_id']} | {report['stage']} | {report['timestamp']}",
        f"Versions: Formatter {meta['formatter']} | Engine {report.get('engine_version', 'unknown')} | UI {meta['ui_version']}",
        f"Original upload: {meta['upload']['filename']}",
        f"Search trigger: {meta.get('trigger', 'manual')}",
        f"Local search status: {local.get('status', 'unknown')}",
    ]
    if report["stage"] == "ai":
        state = ai.get("status", "unknown")
        lines.insert(1, "AI RESULT: " + state.upper() +
                     (" | LOCAL RESULTS ONLY; no validated AI matches." if state == "failed" else
                      " | Only independently validated selections are shown." if state == "partial" else ""))
        diagnostics = ai.get("diagnostics") or {}
        if diagnostics:
            lines.insert(2, f"Diagnostic: {diagnostics.get('stage', 'unknown')} / {diagnostics.get('reason', 'unknown')}")
        if meta.get("previous_search_id"):
            lines.insert(3, "Refreshed from search: " + meta["previous_search_id"])
    if local.get("error"):
        lines.append("Local search issue: " + local["error"])
    if local.get("status") == "completed":
        lines.extend([
            f"Searchable jobs: {local['count']} | Groups returned: {len(local['groups'])}",
            f"Original/sister IDs excluded: {', '.join(local.get('excluded_ids', [])) or 'None identified'}",
            f"Fieldglass activity available: {local['chat']} | Local seconds: {local['seconds']:.3f}",
            "Local API cost: $0.00",
            "",
            "LOCAL ORDER (all returned groups; the first five are shown initially):",
        ])
        for rank, group in enumerate(local["groups"], 1):
            row = group[0]
            lines.extend([
                f"{rank}. {row['client']} | {row['title']} | {row['ids'] or row['id']} | {_score_label(row)}",
                "    Location: " + " / ".join(filter(None, [row["location"], row["arrangement"]])),
                "    Status: " + ("; ".join(row["tags"]) or "No additional badges"),
                "    Why: " + row["why"],
                "    Matching: " + ", ".join(row["experience"]),
                "    Fit: "+str(row.get("fit",{}).get("components",{})),
                "    Original hybrid rank: "+str(row.get("local_rank_before","?"))+
                " | Role alignment: "+str(row.get("fit",{}).get("alignment","unknown")),
                "    Gaps: "+", ".join(row.get("fit",{}).get("gaps",[])+row.get("fit",{}).get("joint_gaps",[])),
                "    Confirm: " + " | ".join(row["checks"]),
            ])
            if len(group) > 1 or row["related"]:
                lines.append("    Related: " + " | ".join(row["related"] or [r["ids"] for r in group[1:]]))
        if not local["groups"]:
            lines.append("No additional jobs met the matching threshold.")
    lines.extend(["", "AI REVIEW: " + ai.get("status", "not requested")])
    if ai:
        if ai.get("cached_review"):
            lines.append("Reused the existing session review; no new AI request for this search.")
        if ai.get("error"):
            lines.append("Review issue: " + ai["error"])
        for rejected in (ai.get("diagnostics") or {}).get("rejected_picks", []):
            lines.append(f"Discarded AI choice #{rejected['position']}: {rejected['reason']}")
        if ai.get("usage"):
            u = ai["usage"]
            lines.append(f"Usage: {u.get('input_tokens', 0)} input / {u.get('output_tokens', 0)} output tokens; estimated ${u.get('usd', 0):.6f}")
        if "picks" in ai:
            for rank, group in enumerate(ai.get("highlighted_groups", []), 1):
                row = group[0]
                lines.extend([f"{rank}. {row['client']} | {row['title']} | {row['ids']} | {_score_label(row)}",
                              "    Why: " + row["why"],
                              "    AI reviewed fit breakdown: "+str(row.get("fit",{}).get("components",{})),
                              "    Requirement review: "+", ".join(a["requirement"]+"="+a["status"] for a in row.get("fit",{}).get("review_requirements",[])),
                              "    Confirm: " + " | ".join(row["checks"])])
            if not ai["picks"]:
                lines.append("No clear additional project fit selected by Luna; local results remain available.")
    lines.extend(["", "The attached JSON contains the original ranking, complete result cards, sibling options,",
                  "weighted coverage and source evidence, and any AI review, excerpts and token usage.",
                  "Match percentage is documented role/skill/project fit, not a hiring probability.",
                  "No original resume or credentials are reattached. Handle as confidential candidate/client data."])
    return "\n".join(lines)


def _qa_bytes(report):
    return json.dumps(report, ensure_ascii=False, indent=2, default=str).encode("utf-8")


def _qa_send(report, filename):
    config = _qa_config()
    if config is None:
        return "disabled or not configured"
    try:
        meta = report["run"]
        msg = EmailMessage()
        msg["From"], msg["To"] = config["sender"], config["recipient"]
        # Header values come from recruiter inputs; strip all embedded newlines.
        title = re.sub(r"[\r\n]+", " ", meta["candidate"] or "Candidate")[:120]
        client = re.sub(r"[\r\n]+", " ", meta["client"])[:80]
        stage = report["stage"].upper()
        if stage == "AI":
            status = (report.get("ai_review") or {}).get("status", "")
            stage += {"failed": " FAILED", "partial": " PARTIAL", "completed": " SUCCESS"}.get(status, "")
        elif (report.get("local") or {}).get("status") == "failed":
            stage += " FAILED"
        msg["Subject"] = f"Cross-Submittal QA [{stage}] - {client} - {title} - {meta['search_id']}"
        msg.set_content(_qa_body(report))
        msg.add_attachment(_qa_bytes(report), maintype="application", subtype="json", filename=filename)
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=12) as smtp:
            smtp.login(config["sender"], config["password"])
            refused = smtp.send_message(msg)
        return "sent" if not refused else "unconfirmed"
    except Exception:
        # Failure is isolated and never re-sent on reruns. Use the fallback download.
        return "unconfirmed"


def _qa_publish(token, report):
    # Mark each explicit event before attempting SMTP; rerenders never send.
    state = st.session_state.get(_QA) or {}
    if state.get("token") != token or state.get("search_id") != report["run"]["search_id"]:
        state = dict(token=token, search_id=report["run"]["search_id"], events={})
    event = report["stage"] + (f"-{report['ai_review']['attempt']}" if report["stage"] == "ai" else "")
    if event in state["events"]:
        return
    filename = f"Cross_Submittal_QA_{state['search_id']}_{event}.json"
    entry = dict(report=report, filename=filename, delivery="unconfirmed")
    state["events"][event] = entry
    st.session_state[_QA] = state
    entry["delivery"] = _qa_send(report, filename)
    if entry["delivery"] == "unconfirmed":
        logging.getLogger(__name__).warning("Cross-submittal QA delivery unconfirmed; search %s event %s", state["search_id"], event)
    st.session_state[_QA] = state


def _qa_local(token, base, info=None, error=None):
    import cross_submit as xs
    report = dict(run=base, stage="local", timestamp=_qa_now(), engine_version=xs.VERSION,
                  local=dict(info or {}, status="completed" if info is not None else "failed"))
    report["local"].pop("searched_at", None)
    if error:
        report["local"]["error"] = error
    if info is not None:
        try:
            packet = xs.review_packet(info["groups"], info["name"])
            key = xs.review_key(packet)
            saved = st.session_state.get(_REVIEW) or {}
            if saved.get("token") == token and saved.get("review_id") == key and "picks" in saved.get("result", {}):
                report["ai_review"] = _qa_ai_report(info, packet, saved["result"],
                    status="partial (cached)" if saved["result"].get("partial") else "completed (cached)", review_id=key, attempt=saved.get("attempt"), reused=True)
                report["ai_review"]["original_search_id"] = saved.get("search_id")
            else:
                ai_key = _ai_credentials()
                status = ("disabled" if ai_key is None else "key unavailable" if not ai_key else
                          "no eligible excerpts" if not packet["refs"] else "not requested")
                report["ai_review"] = dict(status=status, model=xs.AI_MODEL,
                    eligible_group_count=len(packet["refs"]),
                    estimate=xs.estimate(packet) if packet["refs"] else None)
        except Exception:
            report["ai_review"] = dict(status="preview unavailable")
    _qa_publish(token, report)


def _qa_review(token, info, packet, result, saved):
    import cross_submit as xs
    base = info["qa_run"]
    local = dict(info, status="completed")
    local.pop("qa_run", None)
    local.pop("searched_at", None)
    detail = _qa_ai_report(info, packet, result, status=("partial" if result.get("partial") else "completed") if "picks" in result else "failed",
                           attempt=saved["attempt"], review_id=saved["review_id"])
    detail["seconds"] = saved.get("seconds")
    _qa_publish(token, dict(run=base, stage="ai", timestamp=_qa_now(), engine_version=xs.VERSION,
                           local=local, ai_review=detail))


def _record_search(token, context, active, read_docx, read_sheet, urls, previous=None):
    """A manual search or automatic stale-review refresh; one separate local QA per event."""
    _, upload, confirmed = active
    prefix = context[1]
    origin = _selected_job(prefix)
    name = _display_name(prefix, confirmed)
    base = _qa_base(token, context, upload, name, origin)
    base["trigger"] = "review_refresh" if previous else "manual"
    if previous:
        base["previous_search_id"] = previous["qa_run"]["search_id"]
    try:
        with st.spinner("Refreshing job matches..." if previous else "Checking open jobs across all clients..."):
            info = _search(upload, origin, name, read_docx, read_sheet, urls)
    except Exception as exc:
        import cross_submit as xs
        error = str(exc) if isinstance(exc, xs.SearchIssue) else "Additional job search failed."
        try:
            _qa_local(token, base, error=error)
        except Exception:
            logging.getLogger(__name__).warning("Cross-submittal local QA preparation failed.")
        raise
    result = dict(token=token, qa_run=base, **info)
    st.session_state[_RESULTS] = result
    try:
        _qa_local(token, base, info)
    except Exception:
        logging.getLogger(__name__).warning("Cross-submittal local QA preparation failed.")
    return result


def _qa_downloads(token):
    # Hidden in normal use. Owner may temporarily enable this via a Streamlit
    # secret for troubleshooting; there is no recruiter-facing control.
    if str(_qa_secret("CROSS_SUBMIT_QA_DEBUG_DOWNLOADS", False)).strip().casefold() not in {"1", "true", "yes", "on"}:
        return
    state = st.session_state.get(_QA) or {}
    if state.get("token") != token or not state.get("events"):
        return
    with st.expander("Cross-submittal QA reports (internal)"):
        for event, entry in state["events"].items():
            st.caption(f"{event.title()} · Email {entry['delivery']}")
            st.download_button("Download QA report", data=_qa_bytes(entry["report"]),
                               file_name=entry["filename"], mime="application/json",
                               key="_xs_qa_download_" + state["search_id"] + "_" + event,
                               on_click="ignore")


def _review_controls(info, token, context, refresh):
    """An explicit click may refresh an old catalog, then make at most one AI request."""
    import cross_submit as xs
    key = _ai_credentials()
    if not key:
        return info, None
    s = st.session_state
    packet = xs.review_packet(info["groups"], info["name"])
    if not packet["refs"]:
        return info, None
    review_id = xs.review_key(packet)
    saved = s.get(_REVIEW) or {}
    if saved.get("token") != token or saved.get("review_id") != review_id:
        saved = {}
    result = saved.get("result", {})
    if "picks" not in result:
        prefix = "Retry AI review" if result.get("error") else "Review with GPT-6 Luna"
        control = st.empty()
        if control.button(prefix, key="_xs_review_" + token):
            active = _active(*context)
            if not active or active[0] != token:
                st.warning("The submission changed. Run a new local search.")
                return info, None
            if time.monotonic() - info["searched_at"] > 600:
                try:
                    info = refresh(active, info)
                except Exception:
                    st.warning("Job matches could not be refreshed. Your earlier matches are still available. Try again.")
                    return info, None
                packet = xs.review_packet(info["groups"], info["name"])
                if not packet["refs"]:
                    control.empty()
                    return info, None
                review_id = xs.review_key(packet)
                saved = s.get(_REVIEW) or {}
                if saved.get("token") != token or saved.get("review_id") != review_id:
                    saved = {}
                result = saved.get("result", {})
            if "picks" not in result:
                attempt = int(saved.get("attempt", 0)) + 1 if saved.get("search_id") == info["qa_run"]["search_id"] else 1
                saved = dict(token=token, review_id=review_id, search_id=info["qa_run"]["search_id"], attempt=attempt, result={
                    "error": "The last review was interrupted.", "usage": {}})
                s[_REVIEW] = saved
                started = time.monotonic()
                with st.spinner("Reviewing work examples and job requirements..."):
                    result = xs.request_review(packet, key)
                saved["seconds"] = time.monotonic() - started
                s[_REVIEW] = dict(saved, result=result)
                try:
                    _qa_review(token, info, packet, result, saved)
                except Exception:
                    logging.getLogger(__name__).warning("Cross-submittal AI QA preparation failed.")
            if "picks" in result:
                control.empty()
    if result.get("error"):
        st.warning("The AI review could not be completed. Your local matches are still available.")
    if "picks" in result:
        return info, result["picks"]
    return info, None


def _render(info, token, context, refresh):
    picks = None
    if info["groups"]:
        try:
            info, picks = _review_controls(info, token, context, refresh)
        except Exception:
            st.warning("AI review is unavailable. You can still review the local results.")
            info = st.session_state.get(_RESULTS) or info
    groups = info["groups"]
    if not info["excluded"]:
        st.caption("The original job could not be identified in the index. Check for duplicate submissions.")
    if not info["chat"]:
        st.caption("Fieldglass activity was unavailable. Confirm any recent manager updates.")
    if not groups:
        st.info("No additional jobs met the matching threshold.")
        return
    if picks is not None:
        if picks:
            st.caption(f"{len(picks)} matches highlighted by AI review.")
        else:
            st.info("Luna found no clear additional project fit. All local results remain available for your review.")
    st.caption("Scores describe documented fit. Review the evidence and confirm outstanding requirements.")
    if picks is not None and st.toggle("Compare original local order", key="_xs_compare_" + token):
        picks=None
    if picks is not None:
        highlighted=_reviewed_order(groups,picks)
        selected={g[0]["id"] for g in highlighted}
        remaining=[g for g in groups if g[0]["id"] not in selected]
        if highlighted:st.markdown("**AI-reviewed opportunities**")
    else:
        highlighted=groups[:5]
        remaining=groups[5:]
        if highlighted:st.markdown("**Local matches**")
    for group in highlighted:
        jid=group[0]["id"]
        key="_xs_readonly_"+token+"_"+hashlib.sha256(jid.encode()).hexdigest()[:16]
        _card(group,info["name"],key)
    if remaining and st.toggle(f"Show {'other local matches' if picks is not None else 'remaining matches'} ({len(remaining)})",
                                key="_xs_more_"+token+("_ai" if picks is not None else "_local")):
        for group in remaining:
            jid=group[0]["id"]
            key="_xs_readonly_"+token+"_"+hashlib.sha256(jid.encode()).hexdigest()[:16]
            _card(group,info["name"],key)


@st.fragment
def _panel(token, context, read_docx, read_sheet, urls):
    s = st.session_state
    try:
        st.divider()
        clicked = st.button("Find Additional Open Jobs for This Candidate",
                            key="_xs_readonly_find_" + token)
        if clicked:
            s.pop(_RESULTS, None)
            s.pop(_QA, None)
            active = _active(*context)
            if not active or active[0] != token:
                st.warning("The original submission changed. Return to the current generated document.")
                return
            _record_search(token, context, active, read_docx, read_sheet, urls)
        info = s.get(_RESULTS)
        if info and info.get("token") == token:
            _render(info, token, context,
                    lambda active, prior: _record_search(token, context, active, read_docx, read_sheet, urls, prior))
    except Exception as exc:
        # This guard must also run on fragment-only reruns, outside the launcher.
        s.pop(_RESULTS, None)
        from sys import modules
        issue = getattr(modules.get("cross_submit"), "SearchIssue", None)
        if issue and isinstance(exc, issue):
            st.warning(str(exc))
        else:
            st.warning("Additional job search is unavailable. Check the search files and Google Sheets access, then retry. Your generated document is unchanged.")
    # QA reports are emailed separately by the search lifecycle; no recruiter download controls.


def show(*, client, prefix, result_key, fingerprint, read_docx, read_sheet, bullhorn, fieldglass):
    context = (client, prefix, result_key, fingerprint)
    active = _active(*context)
    old = st.session_state.get(_RESULTS)
    if old and (not active or old.get("token") != active[0]):
        st.session_state.pop(_RESULTS, None)
    prior_review = st.session_state.get(_REVIEW)
    if prior_review and (not active or prior_review.get("token") != active[0]):
        st.session_state.pop(_REVIEW, None)
    prior_qa = st.session_state.get(_QA)
    if prior_qa and (not active or prior_qa.get("token") != active[0]):
        st.session_state.pop(_QA, None)
    if active:
        _panel(active[0], context, read_docx, read_sheet, (bullhorn, fieldglass, _VNDLY))
