"""Benchmark of word-mcp-live tool calls against a private, invisible Word instance.

Usage (Windows Python with pywin32):
    set PYTHONPATH=<dir containing word_document_server>
    python bench.py <label> <paragraphs> [only_test]

Never touches an already running Word: the document is created in a separate
Word process that is quit without saving at the end.
"""
import asyncio
import json
import os
import statistics
import sys
import time

label = sys.argv[1]
N = int(sys.argv[2])
ONLY = sys.argv[3] if len(sys.argv) > 3 else None
os.environ.setdefault("MCP_WORD_TIMEOUT", "1800")

import word_document_server.core.word_com as wc
import word_document_server.tools.live_read_tools as lr
import word_document_server.tools.live_tools as lt

PATCHED = hasattr(wc, "on_com_thread")
state = {}


def private_app():
    app = state.get("app")
    if app is None:
        import win32com.client

        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        state["app"] = app
    return app


wc.get_word_app = private_app


def on_com(fn):
    return wc.on_com_thread(fn) if PATCHED else fn


@on_com
async def setup():
    app = private_app()
    doc = app.Documents.Add()
    parts = []
    for i in range(1, N + 1):
        if i % 100 == 1:
            parts.append(f"Hoofdstuk {i // 100 + 1} titel")
        else:
            parts.append(
                f"Dit is alinea {i} met wat gewone tekst om de lengte realistisch te maken, "
                "zodat elke alinea een paar regels beslaat en het document groeit."
            )
    parts[N - 6] = "ZEBRA marker paragraaf voor de insert test"
    doc.Content.Text = "\r".join(parts)
    for i in range(1, N + 1, 100):
        doc.Paragraphs(i).Style = doc.Styles(-2)
    middle = doc.Paragraphs(N // 2).Range
    table = doc.Tables.Add(middle, 10, 3)
    for r in range(1, 11):
        for c in range(1, 4):
            table.Cell(r, c).Range.Text = f"Hoofdstuk cel {r}.{c}"
    doc.TablesOfContents.Add(doc.Range(0, 0), UseHeadingStyles=True, UpperHeadingLevel=1, LowerHeadingLevel=1)
    doc.TrackRevisions = True
    end = doc.Content.End
    step = max(end // 250, 500)
    for pos in range(2000, end - 200, step):
        doc.Range(pos, pos + 3).Text = "XYZ"
    doc.TrackRevisions = False
    doc.Repaginate()
    state["name"] = doc.Name
    return json.dumps({
        "paragraphs": doc.Paragraphs.Count,
        "pages": doc.ComputeStatistics(2),
        "revisions": doc.Revisions.Count,
        "tables": doc.Tables.Count,
        "word_version": app.Version,
    })


def timed(coro_fn, reps, **kwargs):
    times = []
    last = None
    for _ in range(reps):
        t0 = time.perf_counter()
        last = asyncio.run(coro_fn(filename=state["name"], **kwargs))
        times.append(time.perf_counter() - t0)
    return times, json.loads(last)


def main():
    info = json.loads(asyncio.run(setup()))
    print(json.dumps({"label": label, "setup": info}), flush=True)
    pages = info["pages"]
    tests = {
        "paragraph_format_50_near_end": (lr.word_live_get_paragraph_format, 3,
            dict(start_paragraph=info["paragraphs"] - 49, end_paragraph=info["paragraphs"])),
        "page_text_last_page": (lr.word_live_get_page_text, 3, dict(page=pages)),
        "insert_paragraph_by_target_text": (lt.word_live_insert_paragraphs, 3,
            dict(paragraphs=["bench"], target_text="ZEBRA marker", position="after")),
        "find_text_in_table_and_toc": (lr.word_live_find_text, 1,
            dict(search_text="Hoofdstuk", max_results=60)),
        "snapshot_whole_document": (lr.word_live_take_snapshot, 1, {}),
    }
    for name, (fn, reps, kwargs) in tests.items():
        if ONLY and ONLY != name:
            continue
        times, result = timed(fn, int(os.environ.get('BENCH_REPS', reps)), **kwargs)
        row = {
            "label": label,
            "paragraphs": info["paragraphs"],
            "test": name,
            "seconds": [round(t, 3) for t in times],
            "median": round(statistics.median(times), 3),
        }
        if name == "find_text_in_table_and_toc":
            starts = [m["start"] for m in result.get("matches", [])]
            row["hits_returned"] = len(starts)
            row["distinct_hits"] = len(set(starts))
        if "error" in result:
            row["error"] = str(result["error"])[:120]
        print(json.dumps(row), flush=True)


@on_com
async def teardown():
    app = state.get("app")
    if app is not None:
        app.Quit(SaveChanges=0)
    return "{}"


try:
    main()
finally:
    try:
        asyncio.run(teardown())
    except Exception:
        pass
